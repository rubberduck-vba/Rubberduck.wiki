### Why Rubberduck?

Because we want a pet project, and this one is fun, and challenging. The idea is to do everything we can to make programming in VBA and refactoring legacy VBA code, as enjoyable as in the modern-day versions of Visual Studio. The VBE has had its VB6 feel for as long as I can remember, Rubberduck takes it... elsewhere.

It all started on Code Review, with [a post about *unit testing in VBA*](http://codereview.stackexchange.com/q/62781/23788). It grew into a 100% VBA working solution, and then we wanted to have this unit testing functionality built into the IDE - the COM add-in solution started with it.

Having access to the entire VBE object model in a COM add-in that can add custom menus, toolbars and dockable windows, we wanted to parse and inspect the code, and fix issues - or at least point them out.

Then we just thought *let's pack everything we want to implement to extend the VBE*. We added ways to navigate the code more easily, a list of todo items, and then we had ideas like integrating source control, implementing some refactorings, using the Stack Exchange API to create and post your VBA code as a [Code Review](http://codereview.stackexchange.com) question.

Where is this going to take us? No idea. But it's a fun ride. [Fork us!](https://github.com/rubberduck-vba/Rubberduck/fork)

---

### TOC

**Using Rubberduck**

- [**Installing**](https://github.com/rubberduck-vba/Rubberduck/wiki/Installing)
How to install the latest release build, and information about system requirements.
- [**Contributing /Building the project**](https://github.com/rubberduck-vba/Rubberduck/wiki/Contributing): How to set up your build and manually register the components.
- [**Unit Testing**](https://github.com/rubberduck-vba/Rubberduck/wiki/Unit-Testing), or *understanding the Test Explorer inside out*.
 - [Quick Start](https://github.com/rubberduck-vba/Rubberduck/wiki/Unit-Testing#quickstart)
 - [AssertClass wiki](https://github.com/rubberduck-vba/Rubberduck/wiki/Unit-Testing#the-assert-class)
- [**ToDo Explorer**](https://github.com/rubberduck-vba/Rubberduck/wiki/Todo-Explorer): browse your todo list.
- [**Code Explorer**](https://github.com/rubberduck-vba/Rubberduck/wiki/Code-Explorer): a pimped-up *Project Explorer*.
- [**Code Inspections Wiki**](https://github.com/rubberduck-vba/Rubberduck/wiki/Code-Inspections): describes how we intended these inspections to work.

**To Do**

- [**Tag Wiki**](https://github.com/rubberduck-vba/Rubberduck/wiki/Tag-Wiki): Everything you ever wanted to know about the tags/labels we use in this repository.
