Seeing how the RD parser understands a piece of code can be helpful in contributing to the rubberduck, especially when creating inspections, quickfixes or implementing a new command that deals with reading or modifying the VBA source code. It is possible to view the resulting parse tree via the **Locals** or **Watch** windows, but going through the nodes can be tedious and does not give you a high-level picture.

For that, we recommend using the [ANTLR 4 Visualizer](https://github.com/zspitz/ANTLR4ParseTreeVisualizer) which is a Visual Studio debug visualizer and can be used in a debug session. Refer to its [Installing](https://github.com/zspitz/ANTLR4ParseTreeVisualizer#installation) section for instructions on how to install it and [Usage](https://github.com/zspitz/ANTLR4ParseTreeVisualizer#usage) section for using it.

![Screenshot of ANTLR4 Visualizer](https://raw.githubusercontent.com/zspitz/ANTLR4ParseTreeVisualizer/master/choose-parser.gif)

It allows you to choose a `string`, token stream, or parse tree; select (where appropriate) the lexer, parser and parser method; and shows you the list of tokens and the parse tree.

![Beginning with a string, and selecting a lexer, parser and parse method](https://raw.githubusercontent.com/zspitz/ANTLR4ParseTreeVisualizer/master/visualize-string.gif)