## Executive Summary ##

Rubberduck processes the code in all unprotected modules in a five-step process. First, in the parser state `Pending`, the projects and modules to parse are determined. Then, in the parser state `LoadingReferences`, the references currently used by the projects, e.g. the Excel object model, and some built-in declarations are loaded into Rubberduck. Following this, the actual processing of the code begins. Between the parser states `Parsing` and `Parsed` the code gets parsed into parse trees with the help of [Antlr4](https://github.com/antlr/antlr4). Following this, between the states `ResolvingDeclarations` and `ResolvedDeclarations` the module, method and variable declarations are generated based on the parse tree. Finally, between the states `ResolvingReferences` and `Ready` the parse trees are walked a second time to determine the references to the declarations within the code.

At each state change, an event is fired which can be handled by any feature subscribing to it, e.g. the `CodeExplorer`, which listens for the state change to `ResolvedDeclarations`.


## A More Detailed Story ##

The entry point for the parsing process is the `ParseCoordinator` inside the `Rubberduck.Parsing` assembly. It coordinates the parsing process and is responsible for triggering the appropriate state changes at the right time, for which it uses a `IParserStateManager` passed to it. To trigger the different stages of the parsing process, the `ParseCoordinator` uses a `IParsingStageService`. This is a facade passed to it providing a unified interface for calling the individual stages, which are all implemented in an individual set of classes. Each has a concurrent version for production and a synchronous one for testing. The latter was needed because of concurrency problems of the mocking framework.

### General Logistics ###

Every parsing run gets executed in fresh background task. Moreover, to always be in a consistent state, we allow only one parsing run to execute at a time. This is achieved by acquiring a lock in a top level method. This top level method is also the point at which any cancellation or unexpected exception will be caught and logged.

The first step of the actual parsing process is to set the overall parser state to `Pending`. This signals to all components of Rubberduck that we left a fully usable state. Afterwards, we refresh the projects cache on the `RubberduckParserState` asking the VBE for the loaded projects and then acquire a collection of the modules currenlty present.

### Loading References ###

After setting the overall parser state to `LoadingReferences`, the declarations for the project references, i.e. the references selected in `Tools` --> `References...` , get loaded into Rubberduck. This is done using the `ReferencedDeclarationsCollector` in the `Rubberduck.Parsing.ComReflection` namespace, which reads the appropriate type libraries and generates the corresponding declarations. 

Note that the order in the `References` dialog determins what procedure or field an identifier resolves to in VBA if two or more references define a procedure or field of the same name. This priorisation is taken into account when loading the references.

Unfortunately, we are currently not able to load all built-in declarations from the type libraries: there are some hidden members of the MSforms library, some special syntax declarations like `LBound` and everything related to `Debug`, and aliases for built-in functions like `Left`, where `Left` is the alias for the actual hidden function defined in the VBA type library. These get loaded as a set of hand-crafted declarations defined in the `Rubberduck.Parsing.Symbols.DeclarationLoaders` namespace.

### Parsing the Code ###

At the start of the processing of the actual code, the parser state is set to `Parsing`. However, this time this is achieved by setting the individual modules states of the modules to be parsed and then evaluating the overall state.

Each module gets parsed separately using an individual `ComponentParseTask` from the `Rubberduck.Parsing.VBA` namespace, which is powered by the [Antlr4](https://github.com/antlr/antlr4) parser generator. The end result is a pair of two parse trees providing a structured representation of the code one time as seen in the VBE and one time as exported to file.

The general process using Antlr is to provide the code to a _lexer_ that turns the code into a stream of _tokens_ based on _lexer rules_. (The lexer rules used in Rubberduck can be found in the file `VBALexer.g4` in the `Rubberduck.Parsing.Grammar` namespace.) Then this tokenstream gets processed by a _parser_ that generates a _parse tree_ based on the stream and a set of _parser rules_ describing the syntactic rules of the language. (The VBA parser rules used in Rubberduck can be found in the file `VBAParser.g4` in the `Rubberduck.Parsing.Grammar` namespace. However, there are more specialised rules in the project.) The parse tree then consists of nodes of various types corresponding to the rules in the _parser rules_.

Even when counting the Antlr workflow described above as one step, the actual parsing process in the `ComponentParseTask` is a multi stage process in itself. This has two reasons: there are precompiler directives in VBA and some information regarding modules is hidden from the user inside the VBE, namely attributes. 

The precompiler directives in VBA allow to conditionally select which code is alive. This allows to write code that would only be legal VBA after evaluating the conditional compilation directives. Accordingly, this has to be done before the code reaches the parser. To achieve this, we parse each module first with a specialized grammar for the precompiler directives and then hide all tokens that are dead after the evaluation from the VBA parser, including the precompiler directived themselves, by sending the tokens to a hidden channel in the tokenstream. Afterwards, the dead code is still part of the text representation of the tokenstream by disregarded by the parser.

To cover both the attributes, which are only present in the exported modules, and provide meaningful linenumbers in inspection results, errors and the command bar, we parse both the attributes and the code as seen in the VBE code pane into a separate parse tree and save both on the `ModuleState` belonging to the module on the `RubberduckParserState`.

One thing of note is that Antlr provides two different kinds of parsers: the _LL_ parser that basically parses all valid input for every not indireclty left-recursive grammar (Our VBA grammar satisfies this.) and the _SLL_ parser, which is considerably faster but cannot necessarily parse all valid input for all such grammars. Both parsers are guaranteed to yield the same result whenever the parse succeeds at all. Since the _SLL_ parser works for next to all commonly encountered code, we first parse using it and fall back to the _LL_ parser if there is a parser error.

Following the parse, the state of the module is set to `Parsed` on a successful parse and to `ParserError`, otherwise. After all modules have finished parsing, the overall parser state is evaluated. If there has been any parser error, the parsing process ends here. 

### Resolving Declarations ###

After parsing the code into parse trees, it is time to generate the declarations for the procedures, functions, properties, variables and arguments in the code. 

First, the state of all modules gets set to `ResolvingDeclarations`, analogous to the start of parsing the code. Then the _tree walker_ and _listener_ infrastructure of Antlr is used to traverse the parse trees and generate declarations whenever the appropriate grammar constructs are encountered. This is done inside the implementations of `IDeclarationResolveRunner` in the `Rubberduck.Parsing.VBA` namespace.

Note that there is still some information missing on the declarations at this point that cannot be determined in this first pass over the parse trees. E.g. the supertypes of classes implementing the interface of another class are not known yet and, although the name of the type of each declaration is already known, the actual type might not be known yet. For both cases we first have to know all declarations.

After the parse trees of all modules have been walked, the overall parser state gets set to `ResolvedDeclarations`, unless there has been an error, which would result in the state `ResolverError` and an immediate stop of the parsing run. 

### Resolving References ### 

After all declarations are known, it is possible to resolve all references to these declarations within the code, beit as types, supertypes or in expressions. This is done using the implementations of `IReferenceResolveRunner` in the `Rubberduck.Parsing.VBA` namespace.

First, the state of the modules for which to resolve the references gets set to `ResolvingReferences` and the overall state gets evaluated. Then the `CompilationPasses` run. In these the type names found when resolving the declarations get resolved to the actual types. Moreover, the type hierarchy gets determined, i.e. super- and and subtypes get added to the declarations based on the implements statements in the code.

After that, the parse trees get walked again to find all references to the declarations. This is a slightly complicated process because of the various language constructs in VBA. As a side effect, the variables not resolving to any declaration get collected. Based on these, new declarations get created, which get marked as undeclared. These form the basis for the inspection for undeclared variables.

After all references in a module got resolved, the module state gets set to `Ready`. If there is some error, the module state gets set to `ResolverError`. Finally, the overall state gets evaluated and the parsing run ends.


## Doing Only What Is Necessary ##

When reparsing again after a successful parsing run, the easiest way to proceed is to throw away all information you got from the last parsing run and start from scratch. However, this is quite wasteful since typically only a few modules change between parsing runs. So, we try to reuse as much information as possible from prior parsing runs. Since our VBA grammar is build for parsing entire modules the smallest unit of reuse of information we can work with is a module.

We only reparse modules that satisfy one of three conditions: they are new, modified, or not in the state `Ready`. For the first two conditions it should be obvious why we have to reparse such modules. The question is rather how we evaluate these conditions. 

To be able to determine whether a module has changed, we save a hash of the code contained in the module whenever the module gets parsed successfully. At the start of the parsing run, we compare the saved hash with the hash of the corresponding freshly loaded component to find those modules with modifed content. In addition we save a flag on the module telling us whether the content hash has ever been saved. If this is not the case, the module is regarded as new.     

For the third condition the question is rather why we also reparse such modules. The reason is that such modules might be in an invalid state although the content hash had been written in the last parsing run. E.g. they might have encountered a resolver error or they got parsed successfully in the last parsing run, but the parsing run got cancelled before the declarations got resolved. In these cases the content hash has already been saved so that the module is neither considered to be new nor modified. Consequently, it would not be considered for parsing and resolving if only modules satifying one of the first two conditions were considered. Because of the possibility of such problems, we rather err on the save side and reparse every module that has not reached the success state `Ready`.

Since reparsing makes all information we previously acquired about the module invalid, we have to resolve the declarations anew for the modules we reparse. Fortunately, the base characteristics of a declaration only depend on the module it is defined in. So, we only have to resolve declarations for those modules that get reparsed. For references the situation is more complicated.

Since all declarations from the modules we reparse get replaced with new ones, all references to them, all super- and subtypes involving the reparsed modules and all variable and method types involving the reparsed modules are invalid. So, we have to reresolve the references for all modules that reference the reparsed modules. To allow us to know which modules these are we save the information which module refereces which other modules in an implementation of `IModuleToModuleReferenceManager` accessed in the `ParseCoordinator` via the `IParsingCacheService` facade. This information gets saved whenever the references for all modules have been resolved successfully, even before evaluating the overall parser state.

In addition to the modules that reference modules that got reparsed, we also reresolve those modules that referenced modules or project references having just been removed. This is necessary because the references might now point to differnet declarations. In particular, a renamed module is treated as unrelated to the old one. This means that renaming a module looks to Rubberduck like the removal of the old module and the addition of a new module with a new name.      


## Caching and Cache Invalidation ## 


