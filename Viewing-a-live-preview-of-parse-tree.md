Understanding the shape of the parse tree can be helpful in contributing to the rubberduck, especially when creating inspections, quickfixes or implementing a new command that deals with reading or modifying the VBA source code. It is possible to view the parse via the `Locals` windows but going through the nodes can be tedious and does not give you a high-level picture.

For that, we recommend using the [ANTLR 4 Visualizer](https://github.com/zspitz/ANTLR4ParseTreeVisualizer) which is a Visual Studio debug visualizer and can be used in a debug session. Refer to its [Installing](https://github.com/zspitz/ANTLR4ParseTreeVisualizer#installation) section for instructions on how to install it and [Usage](https://github.com/zspitz/ANTLR4ParseTreeVisualizer#usage) section for using it.

![Preview of ANTLR4 Visualizer](https://raw.githubusercontent.com/zspitz/ANTLR4ParseTreeVisualizer/master/choose-parser.gif)
