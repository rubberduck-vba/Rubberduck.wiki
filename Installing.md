The easiest way to use Rubberduck is to download the latest installer from our releases page.  You can choose:

 - [The latest stable release](https://github.com/rubberduck-vba/Rubberduck/releases/latest)
 - [The most recent development release](https://github.com/rubberduck-vba/Rubberduck/releases)

If you want to contribute to the project, please see the [Contributing](https://github.com/rubberduck-vba/Rubberduck/wiki/Contributing) page.

## System Requirements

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

## Installing for non-admin users

The Rubberduck installer **requires** administrative privileges, notably to register the COM types that enable the unit testing feature. Because VBE add-ins need to be registered under the HKCU registry hive, the installer will create the `Addins` key for the admin user that is running the installer.

To register the add-in for a non-admin user, you need to run the following PowerShell commands:

    Set-ExecutionPolicy -ExecutionPolicy RemoteSigned
    New-Item -Path 'HKCU:\Software\Microsoft\VBA\VBE\6.0\AddIns\Rubberduck.Extension' -Force
    New-ItemProperty -Path 'HKCU:\Software\Microsoft\VBA\VBE\6.0\AddIns\Rubberduck.Extension' -Name Description -PropertyType String -Value 'Rubberduck'
    New-ItemProperty -Path 'HKCU:\Software\Microsoft\VBA\VBE\6.0\AddIns\Rubberduck.Extension' -Name FriendlyName -PropertyType String -Value 'Rubberduck'
    New-ItemProperty -Path 'HKCU:\Software\Microsoft\VBA\VBE\6.0\AddIns\Rubberduck.Extension' -Name LoadBehavior -PropertyType DWord -Value 3

    New-Item -Path 'HKCU:\Software\Microsoft\VBA\VBE\6.0\AddIns64\Rubberduck.Extension' -Force
    New-ItemProperty -Path 'HKCU:\Software\Microsoft\VBA\VBE\6.0\AddIns64\Rubberduck.Extension' -Name Description -PropertyType String -Value 'Rubberduck'
    New-ItemProperty -Path 'HKCU:\Software\Microsoft\VBA\VBE\6.0\AddIns64\Rubberduck.Extension' -Name FriendlyName -PropertyType String -Value 'Rubberduck'
    New-ItemProperty -Path 'HKCU:\Software\Microsoft\VBA\VBE\6.0\AddIns64\Rubberduck.Extension' -Name LoadBehavior -PropertyType DWord -Value 3

---

### Troubleshooting: Rubberduck Add-In could not be loaded

There's the odd chance that, despite following all of the above steps, you bring up the VBE and see this after installing:

![HRESULT E_FAIL error at startup](https://cloud.githubusercontent.com/assets/17600327/13480876/e7db76e0-e0ae-11e5-9955-9835fee336ca.png)

It seems *sometimes*, the installer fails to correctly register Rubberduck's COM types, for a reason that remains to be found.

There's an easy fix though:

**Note: the bitness of your OS is irrelevant**.

Bring up an administrative command prompt (`cmd.exe`), and execute one of the following commands:

> 32-bit host:
>
>     c:\windows\microsoft.net\framework\v4.0.30319\regasm.exe "(path to install folder)\rubberduck.api.dll" /codebase /tlb

<!-- -->

> 64-bit host:
>
>     c:\windows\microsoft.net\framework64\v4.0.30319\regasm.exe "(path to install folder)\rubberduck.api.dll" /codebase /tlb

You should see these output messages:

> Microsoft .NET Framework Assembly Registration Utility version 4.6.1038.0
> for Microsoft .NET Framework version 4.6.1038.0  Copyright (C) Microsoft Corporation. All rights reserved. 
> 
> RegAsm : warning RA0000 : Registering an unsigned assembly with
> /codebase can cause your assembly to interfere with other applications
> that may be installed on the same computer. The /codebase switch is
> intended to be used only with signed assemblies. Please give your
> assembly a strong name and re-register it.
>
> **Types registered successfully**
