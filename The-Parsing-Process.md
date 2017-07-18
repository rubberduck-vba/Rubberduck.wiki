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


### Handling State Changes ###

On each change of the overall state, an event is raised to which other features can subscribe. Examples are the `CodeExplorer`, which refreshes on the change to `ResolvedDeclarations`, and the inspections, which run on the change to `Ready`. 

Handling any state change but the two above is discouraged, except maybe for the change to `Pending` or the error states if done to disable things. The problem with the other states is that they may never be encounterd during a parsing run due to optimizations. Moreover, Rubberduck is generally not in a stable state between `Pending` and `ResolvedDeclarations`. Features requiring access to references should generally only handle the `Ready` state.

Events also get raised for changes of individual module states. However, it should be preferred to handle overall state changes because module states change a lot, especially in large projects. 

**IMPORTANT:** Never request a parse from a state change handler! That will cancel the current parse right after the handlers for this state in favor of the newly requested one.


## Doing Only What Is Necessary ##

When reparsing again after a successful parsing run, the easiest way to proceed is to throw away all information you got from the last parsing run and start from scratch. However, this is quite wasteful since typically only a few modules change between parsing runs. So, we try to reuse as much information as possible from prior parsing runs. Since our VBA grammar is build for parsing entire modules the smallest unit of reuse of information we can work with is a module.

We only reparse modules that satisfy one of three conditions: they are new, modified, or not in the state `Ready`. For the first two conditions it should be obvious why we have to reparse such modules. The question is rather how we evaluate these conditions. 

To be able to determine whether a module has changed, we save a hash of the code contained in the module whenever the module gets parsed successfully. At the start of the parsing run, we compare the saved hash with the hash of the corresponding freshly loaded component to find those modules with modifed content. In addition we save a flag on the module telling us whether the content hash has ever been saved. If this is not the case, the module is regarded as new.     

For the third condition the question is rather why we also reparse such modules. The reason is that such modules might be in an invalid state although the content hash had been written in the last parsing run. E.g. they might have encountered a resolver error or they got parsed successfully in the last parsing run, but the parsing run got cancelled before the declarations got resolved. In these cases the content hash has already been saved so that the module is neither considered to be new nor modified. Consequently, it would not be considered for parsing and resolving if only modules satifying one of the first two conditions were considered. Because of the possibility of such problems, we rather err on the save side and reparse every module that has not reached the success state `Ready`.

Since reparsing makes all information we previously acquired about the module invalid, we have to resolve the declarations anew for the modules we reparse. Fortunately, the base characteristics of a declaration only depend on the module it is defined in. So, we only have to resolve declarations for those modules that get reparsed. For references the situation is more complicated.

Since all declarations from the modules we reparse get replaced with new ones, all references to them, all super- and subtypes involving the reparsed modules and all variable and method types involving the reparsed modules are invalid. So, we have to reresolve the references for all modules that reference the reparsed modules. To allow us to know which modules these are we save the information which module references which other modules in an implementation of `IModuleToModuleReferenceManager` accessed in the `ParseCoordinator` via the `IParsingCacheService` facade. This information gets saved whenever the references for all modules have been resolved successfully, even before evaluating the overall parser state.

In addition to the modules that reference modules that got reparsed, we also reresolve those modules that referenced modules or project references having just been removed. This is necessary because the references might now point to differnet declarations. In particular, a renamed module is treated as unrelated to the old one. This means that renaming a module looks to Rubberduck like the removal of the old module and the addition of a new module with a new name.      

The final optiization in place on a reparse is that we do not reload the referenced type libraries or the special built-in declarations every time. We just reload those we have not loaded before.


## Caching and Cache Invalidation ## 

If you have read the previous paragraph, you might have already realized that the additional speed due to only doing what is necessary comes at a cost: various types of cached data get invalid after parsing and resolving only some modules. So we have to remove the data at a suitable place in the parsing process. To achieve this the `ParseCoordinator` primarily calls different methods from the `IParsingCacheService` facade handed to it.

In the next sections we will work our way up from cache data for which you would probably seldom realize that we forgot to remove it to data for which forgetting to remove it sends the parser down in flames. After that, we will finish with a few words about refreshing the `DeclarationFinder` on the `RubberduckParserState`.  

### Invalid Type Declarations ###

The kind of cache invalidation problem you would probably not realize is that the type as which a variable is defined has to be replaced in case it is a user defined class and the class module gets reparsed; it now has a different declaration. This would probably just cause some issues with some inspections because the actual `IdentifierReference` tying the identifier to the class declaration is not related to the type declaration we save. Fortunately, the `TypeAnnotationPass` works by replacing the type declaration anyway. So, we just have to do that for all modules for which we resolve references. 

### Invalid Super- and Subtypes ###

As mentioned in the section about [resolving references](https://github.com/rubberduck-vba/Rubberduck/wiki/The-Parsing-Process/_edit#resolving-references), we run a `TypeHierarchyPass` to determine the super- and subtypes of each class module (and built-in library). After reparsing a module, we have to reresolve its supertypes. However, we also have to remove the old declaration of the module itself from the supertypes of its subtypes and from the subtypes of its supertypes, which has some further data invalidation consequences. Otherwise, the "Find all Implementations" dialog or the rename refactoring might produce interesting results for the affected modules. 

The removal of the super- and subtypes is performed via an implementation of `ISupertypeClearer` on all modules we reresolve, including the modules we reparse, _before_ clearing the state of the modules to be reparsed. Here, a removal of the supertypes is sufficient because everything is wired up such that manipulating the supertypes automatically triggers the corresponding change on the subtypes.


### Invalid Module-To-Module References ###

As with all other reference caches, part of our cache saving which module references which other modules can become invalid when we reresolve a module; it might just be that the the part referencing another module is gone. Fortunately, the way these references are saved does not depend on the actual declarations. So reparsing alone does not cause problems. This allows us to defer the removal of the module-to-module references to the reference resolver. 

Being able to postpone the removal until we resolve references is fortunate because of potential problems with cancellations. We use the module-to-module references to determine which modules need to be reresolved. If they got removed and the parsing run got cancelled before they got filled again in the reference resolver, we would potentially miss modules we have to reresolve. Then the user would need to modify the affected modules in order to force Rubberduck to reresolve them. 

To handle this problem, the reference resolver itself has a cache of the modules to resolve, which is only cleared at the very end of its work. This is safe because the reference resolver only ever processes modules for which it can find a parse tree on the `RupperduckParserState`.


### Invalid References ###

Invalid `IndentifierReferences` to declarations from previous parsing runs can cause any number of strange behaviours. This can range from selections refering to references that have once been at that line and column but having been removed in the meantime to refactorings changing things they really should not change. 

It is rather clear that the references from all modules to be reresolved should be removed. However, this is not as straight forward as it seems. The problem is that the references live in a collection on the referenced declaration and not in a collection attached to the module whose code is referencing the declaration. In particular, this makes it easy to forget to remove references from built-in declarations. To avoid such issues, we extracted the logic for removing references _by_ a module into implementations of `IReferenceRemover`, which is hidden behind the `IParsingCacheService` facade.


### Modules And Projects That No Longer Exist ###

Now we come to the piece where everything falls to pieces if we are not doing our job, modules and projects that get removed from the VBE. The problem is that some functionality like the `CodeExplorer` has to query information from the  components in the VBE via COM interop. If a component does no longer exist when the infomation gets queried, the parsing run will die with a `COMException` and there is little we can do about that. So we have to be careful to remove all declarations for no longer existing components right at the start of the parsing run.

To find out which modules no longer exist, we simply collect all the modules on the declarations we have cached and compare these to the modules we get from the VBE. More precisely, we compare the identifiers we use for modules, the `QualifiedModuleName`s. This will also find modules that got renamed. Projects are bit more tricky since they are usually treated as equal if their `projectId`s are the same; we save these in the project help file. Thus, we have to take special care for renamed projects. Knowing the removed projects, their modules get added to the removed modules as well.

Removing the data for removed modules and projects is a bit more complicated than for modules that still exist. After their declarations got removed, there is no sign anymore that they ever existed. So, we have to take special care to remove everything in the right order to guarantee that all information is gone already when we erase the declaration; after each step, the parsing run might be cancelled. 

The final effect of removing modules is that the modules referencing the removed modules need to be reresolved. Intuitively one might think that this will always result in a resolver error. However, keep in mind that renaming is handled as removing a module and adding another. Then the references will simply point to the new renamed module. Because of possible cancellations on the way to resolving the references, we immediately set the state of the modules to be reresolved to `ResolvingReferences`. This has the effect that they will be reparsed in case of a cancellation.

Note that basically the same procedure is also necessary whenever we reload project references. Accordingly, we do this right after unloading the references, without allowing cancellations in between.


### Refreshing the DeclarationFinder ###

Since declarations and references change in nearly all steps of the parsing process, we have to refresh our primary cached source of declarations, the `DeclarationFinder`, quite regularly when parsing. Unfortunately, this is a rather computation intensive thing to do; a lot of dictionaries get populated. So, we refresh only if we need to. E.g. we do not refresh after loading and unloading project references in case nothing changed. However, there are two points in each parsing run where we always have to refresh it: before setting the state to `ResolvedDeclarations` and before evaluating the overall state at the end of the parsing run, which results in the `Ready` state in the success path.

Refreshing before the change to `ResolvedDeclarations` is necessary to ensure that removed modules vanish from the `DeclarationFinder` before the handlers of this state change event run, including the `CodeExplorer`. We have to refresh again at the end because, from inside the `ParseCoordinator`, we can never be sure that the reference resolver did not do anything; it has its own cache of modules that need to be resolved. 

One optimization done in the `DeclarationFinder` itself is that some collections are populated lazily, in particular those dealing only with built-in declarations. This saves the time to rebuild the collections multiple times on each parsing run. However, there is a price to pay. The primary users of the `DeclarationFinder` are the reference resolver and the inspections, both of which are paralellized. Accordingly, it can happen that multiple threads race to populate the collections. This is bad for the performance of the corresponding features. So, we make compromises by immediately populating the most used collections.  

