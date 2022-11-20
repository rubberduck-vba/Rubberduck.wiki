This page features a list of useful references regarding the VBA programming language and how it gets interpreted by the VBE. Moreover, this is the home of several references regarding COM. For books on these topics, see [Books on VBA and the VBE](https://github.com/rubberduck-vba/Rubberduck/wiki/Books-on-Programming/_edit#books-on-vba-and-the-vbe).

## VBA ##

### VBA Language Specification ###
The [VBA language Specification](https://interoperability.blob.core.windows.net/files/MS-VBAL/[MS-VBAL].pdf) (PDF) from Microsoft.

### Office VBA File Format Structure ###
The [Office VBA File Format Structure](https://interoperability.blob.core.windows.net/files/MS-OVBA/[MS-OVBA].pdf) (PDF) from Microsoft.

### Articles by Tony Jollans (former Word MVP) on VBA storage and decompression ###
[Structured Storage](https://wordarticles.com/Articles/Formats/StructuredStorage.php) and [part 2](https://wordarticles.com/Articles/Formats/VBAStorage.php) and [Stream Decompression](https://wordarticles.com/Articles/Formats/StreamCompression.php).

### P-Code, ExCode and VBA ###
A nice overview in PCodeDmp's [ReadMe.md](https://github.com/bontchev/pcodedmp/blob/master/README.md) file that describes the p-code storage and decoding of a module.

## VBA SDK / APC ##

### Integrating VBA into your application ###
A Tech Ed 2000 [presentation](https://archive.adaic.com/ase/ase02_01/bookcase/sprpts/microsoft_reports/tech_ed_2000/talks/4-307.ppt) giving an overview of the VBA SDK and APC.

## Office VBA ##

### Offline Office VBA Help Files ###
Help (.chm) files for Access, Excel, PowerPoint and Word are available from the [OfficeDev GitHub account](https://github.com/OfficeDev/VBA-content/tree/3738bb94c93009e52e44ee1b9337f4dfdc419572/VBA/Offline-Docs)

### Microsoft OfficeDev VBA Content ###
The official [GitHub repo](https://github.com/OfficeDev/VBA-content) for *all* Office VBA documentation

## The Component Object Model (COM) and Type Libraries ##

### Online COM Guide ###
[docs.microsoft.com](https://docs.microsoft.com/en-us/windows/win32/com/guide) has a handy guide that covers several stuff about COM and extra you wish you didn't know. In case the URL doesn't work, here's the ([Wayback machine URL](https://web.archive.org/web/20190806032122/https://docs.microsoft.com/en-us/windows/win32/com/guide))

### The Component Object Model Specification ###
Long since taken down by Microsoft, a cached copy of _The Component Object Model Specification_ can be found [here](http://www.daimi.au.dk/~datpete/COT/COM_SPEC/pdf/com_spec.pdf) ([Wayback machine URL](https://web.archive.org/web/20100401035729/http://www.daimi.au.dk/~datpete/COT/COM_SPEC/pdf/com_spec.pdf))

### Visual Basic: Inspect COM Components Using the TypeLib Information Object Library ###
An archived [MSDN article from December 2000](https://web.archive.org/web/20060203061843/http://msdn.microsoft.com:80/msdnmag/issues/1200/TypeLib/) on using TlbInf32.dll to inspect a Type Library.

### Articles on COM and OLE Controls by Sean Baxter ###
An archive of enlightening and entertaining articles about the innards of COM and OLE. Full listing [here](https://web.archive.org/web/20121114051347/http://spec.winprog.org/):
- [COM Automation: Type Information (Part I)](https://web.archive.org/web/20120729023054/http://spec.winprog.org:80/typeinfo/)
- [COM Automation: Type Information (Part II)](https://web.archive.org/web/20120720070940/http://spec.winprog.org:80/typeinf2) - Highly Recommended
- [COM Automation: Type Information (Part III)](https://web.archive.org/web/20120822134022/http://spec.winprog.org:80/typeinf3)

### Articles on COM by Michael Dunn ###
- [Introduction to COM - What It Is and How to Use It.](https://www.codeproject.com/Articles/633/Introduction-to-COM-What-It-Is-and-How-to-Use-It)
- [Introduction to COM Part II - Behind the Scenes of a COM Server](https://www.codeproject.com/Articles/901/Introduction-to-COM-Part-II-Behind-the-Scenes-of-a)

### Implementing indirect method and property calls on ActiveX/COM objects by Dan Appleman ###
A nicely written article by VB and Win32 author Daniel Appleman with an overview of [calling members through IDispatch](http://www.desaware.com/tech/indirect.aspx).

### VBForums - threads on IDispatch and memory layouts of VB class instances ###
Two related posts on VBForums.com, with great detail on the memory layout of interfaces and VB object instances, and how to call hidden members of such objects. [[VB6] Call Functions By Pointer (Universall DLL Calls)](http://www.vbforums.com/showthread.php?781595-VB6-Call-Functions-By-Pointer-(Universall-DLL-Calls)) by LaVolpe, and [VB6 LightWeight COM and vbFriendly-BaseInterfaces](http://www.vbforums.com/showthread.php?807263-VB6-LightWeight-COM-and-vbFriendly-BaseInterfaces) by Schmidt.

### The Object that came in from the Code by Dan Appleman ###
An [amusing article](http://www.desaware.com/tech/ipersiststream.aspx) about controls, sub-objects and implementing IPersistStream and IPersistPropertyBag, by VB and Win32 author Daniel Appleman.

### The Unofficial TypeLib Format Specification by Theircorp ###
The _The Unofficial TypeLib Format Specification_ is available for download from [TheirCorp](http://theircorp.byethost11.com/index.php?vw=TypeLib)

### Inside COM+: Base Services by Guy Eddon and Henry Eddon ###
This is available in an HTML edition [at this link](https://thrysoee.dk/InsideCOM+/).

## VBA Project and Legacy Office File Format: OLE Structured Storage / Compound Binary File Format ##

See the first 2 articles by Tony Jollans referred to earlier in this document.

### [MS-CFB]: Compound File Binary File Format ###
Microsoft's official documentation for the [Compound Binary File Format](https://msdn.microsoft.com/en-us/library/dd942138.aspx)

### The Microsoft Compound Document File Format by OpenOffice.org ###
An nice overview of [structured storage (PDF)](https://www.openoffice.org/sc/compdocfileformat.pdf), written more clearly than the official Microsoft documentation, and with examples.

### Persistence of Data Whitepaper by Dan Appleman ###
An overview [whitepaper](http://www.desaware.com/tech/persist.aspx) on persistence/serialization formats, with an emphasis on OLE Structured Storage, by Dan Appleman

### Classic COM and .NET interop comparison ###

Provides [a detailed explanation](https://www.codeproject.com/Articles/990/Understanding-Classic-COM-Interoperability-With-NE) on how things are done in classic COM and then show how it is done in the interop for .NET.
## WordBasic ##

### The WordBasic Help file ##
The *[WordBasic Help file](http://wordmvp.com/Downloads/WrdbasicHelp.zip)* hosted by [WordMVP.com](http://wordmvp.com/FAQs/MacrosVBA/WordDlgHelp.htm) contains details on arguments for various Word dialogs when using VBA, that are missing from newer VBA documentation.