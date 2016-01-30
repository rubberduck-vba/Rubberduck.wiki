The easiest way to use Rubberduck is to [download the latest installer from our releases page](https://github.com/rubberduck-vba/Rubberduck/releases).
If you want to contribute to the project, please see the [Contributing](https://github.com/rubberduck-vba/Rubberduck/wiki/Contributing) page.

##System Requirements

 - Microsoft Windows Vista or higher
 - Microsoft .NET Framework 4.5

Rubberduck is "officially" supported in the following VBE hosts:

 - Microsoft Office 2007 or higher

The add-in has been reported to work in a number of other non-Office hosts, however the unit testing feature will only work in the following supported applications:

 - Microsoft Office Excel
 - Microsoft Office Access
 - Microsoft Office Word
 - Microsoft Office PowerPoint

Future versions may extend support to other host applications.

---

##Installing for non-admin users

The Rubberduck installer **requires** administrative privileges, notably to register the COM types that enable the unit testing feature. Because VBE add-ins need to be registered under the HKCU registry hive, the installer will create the `Addins` key for the admin user that is running the installer.

To register the add-in for a non-admin user, you need to run the following PowerShell commands:

    Set-ExecutionPolicy -ExecutionPolicy RemoteSigned
    New-Item -Path 'HKCU:\Software\Microsoft\VBA\VBE\6.0\AddIns\Rubberduck.Extension' -Force
    New-ItemProperty -Path 'HKCU:\Software\Microsoft\VBA\VBE\6.0\AddIns\Rubberduck.Extension' -Name Description -PropertyType String -Value 'Rubberduck'
    New-ItemProperty -Path 'HKCU:\Software\Microsoft\VBA\VBE\6.0\AddIns\Rubberduck.Extension' -Name FriendlyName -PropertyType String -Value 'Rubberduck'
    New-ItemProperty -Path 'HKCU:\Software\Microsoft\VBA\VBE\6.0\AddIns\Rubberduck.Extension' -Name LoadBehavior -PropertyType DWord -Value 3

