# User Interface

##Menus

Rubberduck integrates (seamlessly?) with the VBE and exposes its functionality mainly through menus.

In the main commandbar:

!['Rubberduck >> Refactor' menu](http://i.stack.imgur.com/XPpof.png)

In the code pane context menu:

!['Rubberduck >> Refactor' code pane context menu](http://i.stack.imgur.com/DpkRp.png)

In the VBE's own Project Explorer context menu:

!['Rubberduck' menu in Project Explorer context menu](http://i.stack.imgur.com/bX6vM.png)

In the UserForm designer's context menu:

!['Rubberduck' menu in form designer context menu](http://i.stack.imgur.com/1r5Zn.png)

Which commands are available when, depends on the current state of the parser, and sometimes the current selection.

## Rubberduck command bar

The Rubberduck command bar displays the current parser state and various information about the current selection:

!['Ready' state](http://i.stack.imgur.com/w7NYo.png)

!['Assert.Inconclusive' info](http://i.stack.imgur.com/AbfQm.png)

!['Err.Description' info](http://i.stack.imgur.com/S3e7t.png)

The Rubberduck command bar can be docked at the top or bottom of the IDE, and serve as some kind of status bar.

!['Parser Error' state](http://i.stack.imgur.com/q1H0k.png)

If Rubberduck can't parse the code, parser state will be "Parse Error". When this happens, clicking the status label (which is actually a button) will bring up a *Search Results* toolwindow and add a *Parser Errors* tab.

## Toolbars

Most toolwindows have a toolbar.

![Rubberduck toolbars](http://i.stack.imgur.com/3noce.png)

The *Source Control* refresh works differently, but otherwise the **refresh** button in all toolbars synchronizes Rubberduck with the actual code in the IDE.

When present, the **copy** button copies the data in the grid in various formats that can be pasted in Notepad just as well as in Excel.

When present, the **settings** button brings up the corresponding tab in the settings dialog.

A **grouping** menu allows choosing how items are grouped together; by category, or by location/module:

![Grouping by location](http://i.stack.imgur.com/bp0dF.png)

