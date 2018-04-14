The easiest way to use Rubberduck is to download the latest installer from our releases page.  You can choose:

 - [The latest stable release](https://github.com/rubberduck-vba/Rubberduck/releases/latest)
 - [The most recent development release](https://github.com/rubberduck-vba/Rubberduck/releases)

If you want to contribute to the project, please see the [Contributing](https://github.com/rubberduck-vba/Rubberduck/wiki/Contributing) page.

## System Requirements

 - Microsoft Windows Vista or higher
 - Microsoft .NET Framework 4.5

Rubberduck is "officially" supported in the following VBE hosts:

 - Microsoft Office 2007 or higher

The add-in has been reported to work in a number of other non-Office hosts and we try to not restrict the add-in to any particular host. That said, we regularly test and develop against one of those host application:

 - Microsoft Office Excel
 - Microsoft Office Access
 - Microsoft Office Word
 - Microsoft Office PowerPoint

For that reason, we can't guarantee 100% compatibility with all hosts. If you do find an issue, by all means, please [share on GitHub](https://github.com/rubberduck-vba/Rubberduck/issues)!

---

## Installing for non-admin users

NOTE: Not all VBA hosts may support per-user installation. This has been tested on most VBA hosts but there are at least one known case where this doesn't work and requires an admin install (Sage in this case). However, Office hosts should work.

The Rubberduck installer does not require administrative privileges to install if you use the per user mode. ADministrative privileges is only required if you want to install for all users on the same machine, notably to register the COM types that enable the unit testing feature. Because VBE add-ins need to be registered under the HKCU registry hive, the installer will create the `Addins` key for the admin user that is running the installer.

When running the installer for per-user mode, the installer will register the add-in for you. However, it cannot register for other users on the machine. Therefore, to register the add-in for a non-admin user who didn't install the Rubberduck but can access it on the same machine, the user needs to run `Register VBE Add-in` under the start menu to enable the user of Rubberduck for their profile. 

If you want to create a login script and use it as a company-wide policy, the following PowerShell commands may be helpful in doing the equivalent:

    Set-ExecutionPolicy -ExecutionPolicy RemoteSigned
    New-Item -Path 'HKCU:\Software\Microsoft\VBA\VBE\6.0\AddIns\Rubberduck.Extension' -Force
    New-ItemProperty -Path 'HKCU:\Software\Microsoft\VBA\VBE\6.0\AddIns\Rubberduck.Extension' -Name Description -PropertyType String -Value 'Rubberduck'
    New-ItemProperty -Path 'HKCU:\Software\Microsoft\VBA\VBE\6.0\AddIns\Rubberduck.Extension' -Name FriendlyName -PropertyType String -Value 'Rubberduck'
    New-ItemProperty -Path 'HKCU:\Software\Microsoft\VBA\VBE\6.0\AddIns\Rubberduck.Extension' -Name LoadBehavior -PropertyType DWord -Value 3

    New-Item -Path 'HKCU:\Software\Microsoft\VBA\VBE\6.0\AddIns64\Rubberduck.Extension' -Force
    New-ItemProperty -Path 'HKCU:\Software\Microsoft\VBA\VBE\6.0\AddIns64\Rubberduck.Extension' -Name Description -PropertyType String -Value 'Rubberduck'
    New-ItemProperty -Path 'HKCU:\Software\Microsoft\VBA\VBE\6.0\AddIns64\Rubberduck.Extension' -Name FriendlyName -PropertyType String -Value 'Rubberduck'
    New-ItemProperty -Path 'HKCU:\Software\Microsoft\VBA\VBE\6.0\AddIns64\Rubberduck.Extension' -Name LoadBehavior -PropertyType DWord -Value 3

This is now included in the release as a shortcut in the start menu folder or at `C:\ProgramData\Rubberduck\Rubberduck.RegisterAddIn.bat`

---

### Troubleshooting: Rubberduck Add-In could not be loaded

There's the odd chance that, despite following all of the above steps, you bring up the VBE and see this after installing:

![HRESULT E_FAIL error at startup](https://cloud.githubusercontent.com/assets/17600327/13480876/e7db76e0-e0ae-11e5-9955-9835fee336ca.png)

It seems *sometimes*, the installer fails to correctly register Rubberduck's COM types, for a reason that remains to be found.

There's an easy fix though. **NOTE:** This requires *admin privilege* because it will write to the HKLM hive:

**Note: the bitness of your OS is irrelevant**.

Bring up an administrative command prompt (`cmd.exe`), and execute one of the following commands:

> 32-bit host:
>
>     c:\windows\microsoft.net\framework\v4.0.30319\regasm.exe "(path to install folder)\rubberduck.dll" /codebase /tlb

<!-- -->

> 64-bit host:
>
>     c:\windows\microsoft.net\framework64\v4.0.30319\regasm.exe "(path to install folder)\rubberduck.dll" /codebase /tlb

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
---

### Troubleshooting: Rubberduck settings in Registry 

There is another method available to verify your Rubberduck settings on your local PC/Laptop's registry. 
We have a Powershell script is available at 'https://raw.githubusercontent.com/PeterMTaylor/RDVBAUtility/master/Search-Registry.ps1' which can be saved on your PC/Laptop.
By running this command '.\Search-Registry.ps1 -StartKey HKLM:\SOFTWARE -Pattern Rubberduck -MatchData' will list all settings associated with Rubberduck that are recorded in your registry.
The following output shows some examples.
'PS C:\Users\Peter\Source\Repos\RDUtility> .\Search-Registry.ps1 -StartKey HKLM:\SOFTWARE -Pattern Rubberduck -MatchData 

ComputerName Key                                                                              Value    Data                                                                                    
------------ ---                                                                              -----    ----                                                                                    
MY-PC        HKLM\SOFTWARE\Classes\Record\{0322CB26-883A-31C7-950A-BC7E34F31195}\2.0.0.38498  Class    Rubberduck.API.DeclarationType                                                          
MY-PC        HKLM\SOFTWARE\Classes\Record\{0322CB26-883A-31C7-950A-BC7E34F31195}\2.0.0.38498  Assembly Rubberduck, Version=2.0.0.38498, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\Record\{0322CB26-883A-31C7-950A-BC7E34F31195}\2.0.0.38498  CodeBase file:///C:/Users/Peter/Dropbox/Doing/Github/Rubberduck/RetailCoder.VBE/bin/Debug/Rubb...
MY-PC        HKLM\SOFTWARE\Classes\Record\{053F04C0-BC7F-39B0-A76A-2C446215D06E}\2.0.0.30907  Class    Rubberduck.API.DeclarationType                                                          
MY-PC        HKLM\SOFTWARE\Classes\Record\{053F04C0-BC7F-39B0-A76A-2C446215D06E}\2.0.0.30907  Assembly Rubberduck, Version=2.0.0.30907, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\Record\{053F04C0-BC7F-39B0-A76A-2C446215D06E}\2.0.0.30907  CodeBase file:///C:/Users/Peter/Dropbox/Doing/Github/Rubberduck/RetailCoder.VBE/bin/Debug/Rubb...
MY-PC        HKLM\SOFTWARE\Classes\Record\{15967827-ED07-34BC-AB87-8EDA81C264CB}\2.0.0.24758  Class    Rubberduck.API.Accessibility                                                            
MY-PC        HKLM\SOFTWARE\Classes\Record\{15967827-ED07-34BC-AB87-8EDA81C264CB}\2.0.0.24758  Assembly Rubberduck, Version=2.0.0.24758, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\Record\{15967827-ED07-34BC-AB87-8EDA81C264CB}\2.0.0.24758  CodeBase file:///C:/Users/Peter/Source/Repos/Test1696/RetailCoder.VBE/bin/Debug/Rubberduck.dll   
MY-PC        HKLM\SOFTWARE\Classes\Record\{1E4DC645-7A2E-3DB9-B264-ACC9888A6FC0}\2.0.0.24758  Class    Rubberduck.API.DeclarationType                                                          
MY-PC        HKLM\SOFTWARE\Classes\Record\{1E4DC645-7A2E-3DB9-B264-ACC9888A6FC0}\2.0.0.24758  Assembly Rubberduck, Version=2.0.0.24758, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\Record\{1E4DC645-7A2E-3DB9-B264-ACC9888A6FC0}\2.0.0.24758  CodeBase file:///C:/Users/Peter/Source/Repos/Test1696/RetailCoder.VBE/bin/Debug/Rubberduck.dll   
MY-PC        HKLM\SOFTWARE\Classes\Record\{287A811A-A065-3B35-9F28-A5CC446E2E6D}\2.0.14.24139 Class    Rubberduck.API.VBA.DeclarationType                                                      
MY-PC        HKLM\SOFTWARE\Classes\Record\{287A811A-A065-3B35-9F28-A5CC446E2E6D}\2.0.14.24139 Assembly Rubberduck, Version=2.0.14.24139, Culture=neutral, PublicKeyToken=null                  
MY-PC        HKLM\SOFTWARE\Classes\Record\{287A811A-A065-3B35-9F28-A5CC446E2E6D}\2.0.14.24139 CodeBase file:///C:/Users/Peter/Source/Repos/RD5fc0039/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\Record\{48C9EAD6-50D3-3CA5-86ED-E3D5627280B3}\2.0.0.36182  Class    Rubberduck.API.DeclarationType                                                          
MY-PC        HKLM\SOFTWARE\Classes\Record\{48C9EAD6-50D3-3CA5-86ED-E3D5627280B3}\2.0.0.36182  Assembly Rubberduck, Version=2.0.0.36182, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\Record\{48C9EAD6-50D3-3CA5-86ED-E3D5627280B3}\2.0.0.36182  CodeBase file:///C:/Users/Peter/Source/Repos/Test1649/RetailCoder.VBE/bin/Debug/Rubberduck.dll   
MY-PC        HKLM\SOFTWARE\Classes\Record\{4DDA743E-E3A7-440A-A030-92DF616B2C7B}\1.0.0.0      Class    Rubberduck.SourceControl.FileStatus                                                     
MY-PC        HKLM\SOFTWARE\Classes\Record\{4DDA743E-E3A7-440A-A030-92DF616B2C7B}\1.0.0.0      Assembly Rubberduck.SourceControl, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null         
MY-PC        HKLM\SOFTWARE\Classes\Record\{4DDA743E-E3A7-440A-A030-92DF616B2C7B}\1.0.0.0      CodeBase file:///C:/Users/Peter/Source/Repos/Test1696/Rubberduck.SourceControl/bin/Debug/Rubbe...
MY-PC        HKLM\SOFTWARE\Classes\Record\{4DDA743E-E3A7-440A-A030-92DF616B2C7B}\2.0.0.0      Class    Rubberduck.SourceControl.FileStatus                                                     
MY-PC        HKLM\SOFTWARE\Classes\Record\{4DDA743E-E3A7-440A-A030-92DF616B2C7B}\2.0.0.0      Assembly Rubberduck.SourceControl, Version=2.0.0.0, Culture=neutral, PublicKeyToken=null         
MY-PC        HKLM\SOFTWARE\Classes\Record\{4DDA743E-E3A7-440A-A030-92DF616B2C7B}\2.0.0.0      CodeBase file:///C:/Users/Peter/Source/Repos/Rubberduck/Rubberduck.SourceControl/bin/Debug/Rub...
MY-PC        HKLM\SOFTWARE\Classes\Record\{5D75FFCB-02C2-3731-8EDD-BFF66260EABB}\2.0.0.40700  Class    Rubberduck.API.Accessibility                                                            
MY-PC        HKLM\SOFTWARE\Classes\Record\{5D75FFCB-02C2-3731-8EDD-BFF66260EABB}\2.0.0.40700  Assembly Rubberduck, Version=2.0.0.40700, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\Record\{5D75FFCB-02C2-3731-8EDD-BFF66260EABB}\2.0.0.40700  CodeBase file:///C:/Users/Peter/Source/Repos/RD1ae5631/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\Record\{61308D86-076C-3FBA-B0C1-BCEC84CE753F}\2.0.13.37586 Class    Rubberduck.API.DeclarationType                                                          
MY-PC        HKLM\SOFTWARE\Classes\Record\{61308D86-076C-3FBA-B0C1-BCEC84CE753F}\2.0.13.37586 Assembly Rubberduck, Version=2.0.13.37586, Culture=neutral, PublicKeyToken=null                  
MY-PC        HKLM\SOFTWARE\Classes\Record\{61308D86-076C-3FBA-B0C1-BCEC84CE753F}\2.0.13.37586 CodeBase file:///C:/Users/Peter/Source/Repos/RD5fc0039/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\Record\{636548E4-4C0C-3666-9B27-3BFE256F542C}\2.0.13.37586 Class    Rubberduck.API.Accessibility                                                            
MY-PC        HKLM\SOFTWARE\Classes\Record\{636548E4-4C0C-3666-9B27-3BFE256F542C}\2.0.13.37586 Assembly Rubberduck, Version=2.0.13.37586, Culture=neutral, PublicKeyToken=null                  
MY-PC        HKLM\SOFTWARE\Classes\Record\{636548E4-4C0C-3666-9B27-3BFE256F542C}\2.0.13.37586 CodeBase file:///C:/Users/Peter/Source/Repos/RD5fc0039/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\Record\{89C82BFD-022F-3EAA-9E5F-555233D260CC}\2.0.0.37375  Class    Rubberduck.API.DeclarationType                                                          
MY-PC        HKLM\SOFTWARE\Classes\Record\{89C82BFD-022F-3EAA-9E5F-555233D260CC}\2.0.0.37375  Assembly Rubberduck, Version=2.0.0.37375, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\Record\{89C82BFD-022F-3EAA-9E5F-555233D260CC}\2.0.0.37375  CodeBase file:///C:/Users/Peter/Source/Repos/RD1ae5631/RetailCoder.VBE/bin/Debug/Rubberduck.DLL  
MY-PC        HKLM\SOFTWARE\Classes\Record\{8A286DDE-0B63-3370-91C8-56A61D649AC0}\2.0.0.37375  Class    Rubberduck.API.Accessibility                                                            
MY-PC        HKLM\SOFTWARE\Classes\Record\{8A286DDE-0B63-3370-91C8-56A61D649AC0}\2.0.0.37375  Assembly Rubberduck, Version=2.0.0.37375, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\Record\{8A286DDE-0B63-3370-91C8-56A61D649AC0}\2.0.0.37375  CodeBase file:///C:/Users/Peter/Source/Repos/RD1ae5631/RetailCoder.VBE/bin/Debug/Rubberduck.DLL  
MY-PC        HKLM\SOFTWARE\Classes\Record\{AE70C370-2C48-3059-96D6-14DABD60DF4B}\2.1.2.2693   Class    Rubberduck.API.VBA.DeclarationType                                                      
MY-PC        HKLM\SOFTWARE\Classes\Record\{AE70C370-2C48-3059-96D6-14DABD60DF4B}\2.1.2.2693   Assembly Rubberduck, Version=2.1.2.2693, Culture=neutral, PublicKeyToken=null                    
MY-PC        HKLM\SOFTWARE\Classes\Record\{AE70C370-2C48-3059-96D6-14DABD60DF4B}\2.1.2.2693   CodeBase file:///C:/ProgramData/Rubberduck/Rubberduck.DLL                                        
MY-PC        HKLM\SOFTWARE\Classes\Record\{BADCA329-2182-39A5-900B-67079F9F38D9}\2.0.0.30907  Class    Rubberduck.API.Accessibility                                                            
MY-PC        HKLM\SOFTWARE\Classes\Record\{BADCA329-2182-39A5-900B-67079F9F38D9}\2.0.0.30907  Assembly Rubberduck, Version=2.0.0.30907, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\Record\{BADCA329-2182-39A5-900B-67079F9F38D9}\2.0.0.30907  CodeBase file:///C:/Users/Peter/Dropbox/Doing/Github/Rubberduck/RetailCoder.VBE/bin/Debug/Rubb...
MY-PC        HKLM\SOFTWARE\Classes\Record\{CBA004A8-A664-3FB1-B620-E1671F904D0D}\2.0.14.24139 Class    Rubberduck.API.VBA.Accessibility                                                        
MY-PC        HKLM\SOFTWARE\Classes\Record\{CBA004A8-A664-3FB1-B620-E1671F904D0D}\2.0.14.24139 Assembly Rubberduck, Version=2.0.14.24139, Culture=neutral, PublicKeyToken=null                  
MY-PC        HKLM\SOFTWARE\Classes\Record\{CBA004A8-A664-3FB1-B620-E1671F904D0D}\2.0.14.24139 CodeBase file:///C:/Users/Peter/Source/Repos/RD5fc0039/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\Record\{D34265D4-0D63-3016-BA29-8C84B3373048}\2.0.0.36182  Class    Rubberduck.API.Accessibility                                                            
MY-PC        HKLM\SOFTWARE\Classes\Record\{D34265D4-0D63-3016-BA29-8C84B3373048}\2.0.0.36182  Assembly Rubberduck, Version=2.0.0.36182, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\Record\{D34265D4-0D63-3016-BA29-8C84B3373048}\2.0.0.36182  CodeBase file:///C:/Users/Peter/Source/Repos/Test1649/RetailCoder.VBE/bin/Debug/Rubberduck.dll   
MY-PC        HKLM\SOFTWARE\Classes\Record\{E6A9272A-AA69-314C-A3EA-7826D788CDF9}\2.0.0.38498  Class    Rubberduck.API.Accessibility                                                            
MY-PC        HKLM\SOFTWARE\Classes\Record\{E6A9272A-AA69-314C-A3EA-7826D788CDF9}\2.0.0.38498  Assembly Rubberduck, Version=2.0.0.38498, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\Record\{E6A9272A-AA69-314C-A3EA-7826D788CDF9}\2.0.0.38498  CodeBase file:///C:/Users/Peter/Dropbox/Doing/Github/Rubberduck/RetailCoder.VBE/bin/Debug/Rubb...
MY-PC        HKLM\SOFTWARE\Classes\Record\{ECFD0E8D-0350-36C7-986D-FDFE71D9050D}\2.0.0.40700  Class    Rubberduck.API.DeclarationType                                                          
MY-PC        HKLM\SOFTWARE\Classes\Record\{ECFD0E8D-0350-36C7-986D-FDFE71D9050D}\2.0.0.40700  Assembly Rubberduck, Version=2.0.0.40700, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\Record\{ECFD0E8D-0350-36C7-986D-FDFE71D9050D}\2.0.0.40700  CodeBase file:///C:/Users/Peter/Source/Repos/RD1ae5631/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\Record\{F7B1C678-2328-3F28-8686-224E71C23C8A}\2.1.2.2693   Class    Rubberduck.API.VBA.Accessibility                                                        
MY-PC        HKLM\SOFTWARE\Classes\Record\{F7B1C678-2328-3F28-8686-224E71C23C8A}\2.1.2.2693   Assembly Rubberduck, Version=2.1.2.2693, Culture=neutral, PublicKeyToken=null                    
MY-PC        HKLM\SOFTWARE\Classes\Record\{F7B1C678-2328-3F28-8686-224E71C23C8A}\2.1.2.2693   CodeBase file:///C:/ProgramData/Rubberduck/Rubberduck.DLL                                        
MY-PC        HKLM\SOFTWARE\Classes\Rubberduck.AssertClass                                              Rubberduck.UnitTesting.AssertClass                                                      
MY-PC        HKLM\SOFTWARE\Classes\Rubberduck.Credentials                                              Rubberduck.SourceControl.Interop.Credentials                                            
MY-PC        HKLM\SOFTWARE\Classes\Rubberduck.Extension                                                Rubberduck._Extension                                                                   
MY-PC        HKLM\SOFTWARE\Classes\Rubberduck.FakesProvider                                            Rubberduck.UnitTesting.FakesProvider                                                    
MY-PC        HKLM\SOFTWARE\Classes\Rubberduck.ParserState                                              Rubberduck.API.VBA.ParserState                                                          
MY-PC        HKLM\SOFTWARE\Classes\Rubberduck.PermissiveAssertClass                                    Rubberduck.UnitTesting.PermissiveAssertClass                                            
MY-PC        HKLM\SOFTWARE\Classes\Rubberduck.Repository                                               Rubberduck.SourceControl.Repository                                                     
MY-PC        HKLM\SOFTWARE\Classes\Rubberduck.SourceControlClassFactory                                Rubberduck.SourceControl.Interop.SourceControlClassFactory                              
MY-PC        HKLM\SOFTWARE\Classes\Rubberduck.UI.DockableWindowHost                                    Rubberduck.UI._DockableWindowHost                                                       
MY-PC        HKLM\SOFTWARE\Classes\TypeLib\{41382441-E6FC-473B-91EB-CDD2A515AC8D}\1.0                  Rubberduck Source Control 1.0                                                           
MY-PC        HKLM\SOFTWARE\Classes\TypeLib\{41382441-E6FC-473B-91EB-CDD2A515AC8D}\1.0\0\win32          C:\Users\Peter\Source\Repos\Test1696\Rubberduck.SourceControl\bin\Debug\Rubberduck.So...
MY-PC        HKLM\SOFTWARE\Classes\TypeLib\{41382441-E6FC-473B-91EB-CDD2A515AC8D}\1.0\HELPDIR          C:\Users\Peter\Dropbox\Doing\Github\Rubberduck\Rubberduck.SourceControl\bin\Debug       
MY-PC        HKLM\SOFTWARE\Classes\TypeLib\{41382441-E6FC-473B-91EB-CDD2A515AC8D}\2.0                  Rubberduck Source Control 2.0                                                           
MY-PC        HKLM\SOFTWARE\Classes\TypeLib\{41382441-E6FC-473B-91EB-CDD2A515AC8D}\2.0\0\win32          C:\Users\Peter\Source\Repos\Rubberduck\Rubberduck.SourceControl\bin\Debug\Rubberduck....
MY-PC        HKLM\SOFTWARE\Classes\TypeLib\{41382441-E6FC-473B-91EB-CDD2A515AC8D}\2.0\HELPDIR          C:\Users\Peter\Source\Repos\Rubberduck\Rubberduck.SourceControl\bin\Debug               
MY-PC        HKLM\SOFTWARE\Classes\TypeLib\{E07C841C-14B4-4890-83E9-8C80B06DD59D}\2.0                  Rubberduck                                                                              
MY-PC        HKLM\SOFTWARE\Classes\TypeLib\{E07C841C-14B4-4890-83E9-8C80B06DD59D}\2.0\0\win32          C:\Users\Peter\Source\Repos\RD5fc0039\RetailCoder.VBE\bin\Debug\Rubberduck.tlb          
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A}            Rubberduck.API.VBA.ParserState                                                          
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... Class    Rubberduck.API.ParserState                                                              
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... Assembly Rubberduck, Version=2.0.0.24758, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... CodeBase file:///C:/Users/Peter/Source/Repos/Test1696/RetailCoder.VBE/bin/Debug/Rubberduck.dll   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... Class    Rubberduck.API.ParserState                                                              
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... Assembly Rubberduck, Version=2.0.0.30907, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... CodeBase file:///C:/Users/Peter/Dropbox/Doing/Github/Rubberduck/RetailCoder.VBE/bin/Debug/Rubb...
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... Class    Rubberduck.API.ParserState                                                              
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... Assembly Rubberduck, Version=2.0.0.36182, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... CodeBase file:///C:/Users/Peter/Source/Repos/Test1649/RetailCoder.VBE/bin/Debug/Rubberduck.dll   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... Class    Rubberduck.API.ParserState                                                              
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... Assembly Rubberduck, Version=2.0.0.37375, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... CodeBase file:///C:/Users/Peter/Source/Repos/RD1ae5631/RetailCoder.VBE/bin/Debug/Rubberduck.DLL  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... Class    Rubberduck.API.ParserState                                                              
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... Assembly Rubberduck, Version=2.0.0.38498, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... CodeBase file:///C:/Users/Peter/Dropbox/Doing/Github/Rubberduck/RetailCoder.VBE/bin/Debug/Rubb...
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... Class    Rubberduck.API.ParserState                                                              
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... Assembly Rubberduck, Version=2.0.0.40700, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... CodeBase file:///C:/Users/Peter/Source/Repos/RD1ae5631/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... Class    Rubberduck.API.ParserState                                                              
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... Assembly Rubberduck, Version=2.0.13.37586, Culture=neutral, PublicKeyToken=null                  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... CodeBase file:///C:/Users/Peter/Source/Repos/RD5fc0039/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... Class    Rubberduck.API.VBA.ParserState                                                          
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... Assembly Rubberduck, Version=2.0.14.24139, Culture=neutral, PublicKeyToken=null                  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... CodeBase file:///C:/Users/Peter/Source/Repos/RD5fc0039/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... Class    Rubberduck.API.VBA.ParserState                                                          
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... Assembly Rubberduck, Version=2.1.2.2693, Culture=neutral, PublicKeyToken=null                    
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A... CodeBase file:///C:/ProgramData/Rubberduck/Rubberduck.DLL                                        
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{28754D11-10CC-45FD-9F6A-525A65412B7A...          Rubberduck.ParserState                                                                  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{29FB0A0E-F113-458F-823B-1CD1B60D2CA7}            Rubberduck.SourceControl.Interop.SourceControlClassFactory                              
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{29FB0A0E-F113-458F-823B-1CD1B60D2CA7... Class    Rubberduck.SourceControl.Interop.SourceControlClassFactory                              
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{29FB0A0E-F113-458F-823B-1CD1B60D2CA7... Assembly Rubberduck.SourceControl, Version=2.0.0.0, Culture=neutral, PublicKeyToken=null         
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{29FB0A0E-F113-458F-823B-1CD1B60D2CA7... CodeBase file:///C:/Users/Peter/Source/Repos/Rubberduck/Rubberduck.SourceControl/bin/Debug/Rub...
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{29FB0A0E-F113-458F-823B-1CD1B60D2CA7... Class    Rubberduck.SourceControl.Interop.SourceControlClassFactory                              
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{29FB0A0E-F113-458F-823B-1CD1B60D2CA7... Assembly Rubberduck.SourceControl, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null         
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{29FB0A0E-F113-458F-823B-1CD1B60D2CA7... CodeBase file:///C:/Users/Peter/Source/Repos/Test1696/Rubberduck.SourceControl/bin/Debug/Rubbe...
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{29FB0A0E-F113-458F-823B-1CD1B60D2CA7... Class    Rubberduck.SourceControl.Interop.SourceControlClassFactory                              
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{29FB0A0E-F113-458F-823B-1CD1B60D2CA7... Assembly Rubberduck.SourceControl, Version=2.0.0.0, Culture=neutral, PublicKeyToken=null         
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{29FB0A0E-F113-458F-823B-1CD1B60D2CA7... CodeBase file:///C:/Users/Peter/Source/Repos/Rubberduck/Rubberduck.SourceControl/bin/Debug/Rub...
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{29FB0A0E-F113-458F-823B-1CD1B60D2CA7...          Rubberduck.SourceControlClassFactory                                                    
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501}            Rubberduck.UnitTesting.PermissiveAssertClass                                            
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... Class    Rubberduck.UnitTesting.PermissiveAssertClass                                            
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... Assembly Rubberduck, Version=2.0.0.24758, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... CodeBase file:///C:/Users/Peter/Source/Repos/Test1696/RetailCoder.VBE/bin/Debug/Rubberduck.dll   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... Class    Rubberduck.UnitTesting.PermissiveAssertClass                                            
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... Assembly Rubberduck, Version=2.0.0.30907, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... CodeBase file:///C:/Users/Peter/Dropbox/Doing/Github/Rubberduck/RetailCoder.VBE/bin/Debug/Rubb...
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... Class    Rubberduck.UnitTesting.PermissiveAssertClass                                            
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... Assembly Rubberduck, Version=2.0.0.36182, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... CodeBase file:///C:/Users/Peter/Source/Repos/Test1649/RetailCoder.VBE/bin/Debug/Rubberduck.dll   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... Class    Rubberduck.UnitTesting.PermissiveAssertClass                                            
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... Assembly Rubberduck, Version=2.0.0.37375, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... CodeBase file:///C:/Users/Peter/Source/Repos/RD1ae5631/RetailCoder.VBE/bin/Debug/Rubberduck.DLL  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... Class    Rubberduck.UnitTesting.PermissiveAssertClass                                            
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... Assembly Rubberduck, Version=2.0.0.38498, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... CodeBase file:///C:/Users/Peter/Dropbox/Doing/Github/Rubberduck/RetailCoder.VBE/bin/Debug/Rubb...
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... Class    Rubberduck.UnitTesting.PermissiveAssertClass                                            
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... Assembly Rubberduck, Version=2.0.0.40700, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... CodeBase file:///C:/Users/Peter/Source/Repos/RD1ae5631/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... Class    Rubberduck.UnitTesting.PermissiveAssertClass                                            
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... Assembly Rubberduck, Version=2.0.13.37586, Culture=neutral, PublicKeyToken=null                  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... CodeBase file:///C:/Users/Peter/Source/Repos/RD5fc0039/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... Class    Rubberduck.UnitTesting.PermissiveAssertClass                                            
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... Assembly Rubberduck, Version=2.0.14.24139, Culture=neutral, PublicKeyToken=null                  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... CodeBase file:///C:/Users/Peter/Source/Repos/RD5fc0039/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... Class    Rubberduck.UnitTesting.PermissiveAssertClass                                            
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... Assembly Rubberduck, Version=2.1.2.2693, Culture=neutral, PublicKeyToken=null                    
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501... CodeBase file:///C:/ProgramData/Rubberduck/Rubberduck.DLL                                        
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{40F71F29-D63F-4481-8A7D-E04A4B054501...          Rubberduck.PermissiveAssertClass                                                        
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040}            Rubberduck.UnitTesting.AssertClass                                                      
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... Class    Rubberduck.UnitTesting.AssertClass                                                      
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... Assembly Rubberduck, Version=2.0.0.24758, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... CodeBase file:///C:/Users/Peter/Source/Repos/Test1696/RetailCoder.VBE/bin/Debug/Rubberduck.dll   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... Class    Rubberduck.UnitTesting.AssertClass                                                      
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... Assembly Rubberduck, Version=2.0.0.30907, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... CodeBase file:///C:/Users/Peter/Dropbox/Doing/Github/Rubberduck/RetailCoder.VBE/bin/Debug/Rubb...
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... Class    Rubberduck.UnitTesting.AssertClass                                                      
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... Assembly Rubberduck, Version=2.0.0.36182, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... CodeBase file:///C:/Users/Peter/Source/Repos/Test1649/RetailCoder.VBE/bin/Debug/Rubberduck.dll   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... Class    Rubberduck.UnitTesting.AssertClass                                                      
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... Assembly Rubberduck, Version=2.0.0.37375, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... CodeBase file:///C:/Users/Peter/Source/Repos/RD1ae5631/RetailCoder.VBE/bin/Debug/Rubberduck.DLL  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... Class    Rubberduck.UnitTesting.AssertClass                                                      
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... Assembly Rubberduck, Version=2.0.0.38498, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... CodeBase file:///C:/Users/Peter/Dropbox/Doing/Github/Rubberduck/RetailCoder.VBE/bin/Debug/Rubb...
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... Class    Rubberduck.UnitTesting.AssertClass                                                      
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... Assembly Rubberduck, Version=2.0.0.40700, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... CodeBase file:///C:/Users/Peter/Source/Repos/RD1ae5631/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... Class    Rubberduck.UnitTesting.AssertClass                                                      
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... Assembly Rubberduck, Version=2.0.13.37586, Culture=neutral, PublicKeyToken=null                  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... CodeBase file:///C:/Users/Peter/Source/Repos/RD5fc0039/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... Class    Rubberduck.UnitTesting.AssertClass                                                      
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... Assembly Rubberduck, Version=2.0.14.24139, Culture=neutral, PublicKeyToken=null                  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... CodeBase file:///C:/Users/Peter/Source/Repos/RD5fc0039/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... Class    Rubberduck.UnitTesting.AssertClass                                                      
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... Assembly Rubberduck, Version=2.1.2.2693, Culture=neutral, PublicKeyToken=null                    
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040... CodeBase file:///C:/ProgramData/Rubberduck/Rubberduck.DLL                                        
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DA-43F0-3B33-B105-9B8188A6F040...          Rubberduck.AssertClass                                                                  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DD-43F0-3B33-B105-9B8188A6F040}            Rubberduck.UnitTesting.FakesProvider                                                    
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DD-43F0-3B33-B105-9B8188A6F040... Class    Rubberduck.UnitTesting.FakesProvider                                                    
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DD-43F0-3B33-B105-9B8188A6F040... Assembly Rubberduck, Version=2.0.14.24139, Culture=neutral, PublicKeyToken=null                  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DD-43F0-3B33-B105-9B8188A6F040... CodeBase file:///C:/Users/Peter/Source/Repos/RD5fc0039/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DD-43F0-3B33-B105-9B8188A6F040... Class    Rubberduck.UnitTesting.FakesProvider                                                    
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DD-43F0-3B33-B105-9B8188A6F040... Assembly Rubberduck, Version=2.1.2.2693, Culture=neutral, PublicKeyToken=null                    
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DD-43F0-3B33-B105-9B8188A6F040... CodeBase file:///C:/ProgramData/Rubberduck/Rubberduck.DLL                                        
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{69E194DD-43F0-3B33-B105-9B8188A6F040...          Rubberduck.FakesProvider                                                                
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66}            Rubberduck._Extension                                                                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... Class    Rubberduck._Extension                                                                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... Assembly Rubberduck, Version=2.0.0.24758, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... CodeBase file:///C:/Users/Peter/Source/Repos/Test1696/RetailCoder.VBE/bin/Debug/Rubberduck.dll   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... Class    Rubberduck._Extension                                                                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... Assembly Rubberduck, Version=2.0.0.30907, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... CodeBase file:///C:/Users/Peter/Dropbox/Doing/Github/Rubberduck/RetailCoder.VBE/bin/Debug/Rubb...
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... Class    Rubberduck._Extension                                                                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... Assembly Rubberduck, Version=2.0.0.36182, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... CodeBase file:///C:/Users/Peter/Source/Repos/Test1649/RetailCoder.VBE/bin/Debug/Rubberduck.dll   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... Class    Rubberduck._Extension                                                                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... Assembly Rubberduck, Version=2.0.0.37375, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... CodeBase file:///C:/Users/Peter/Source/Repos/RD1ae5631/RetailCoder.VBE/bin/Debug/Rubberduck.DLL  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... Class    Rubberduck._Extension                                                                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... Assembly Rubberduck, Version=2.0.0.38498, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... CodeBase file:///C:/Users/Peter/Dropbox/Doing/Github/Rubberduck/RetailCoder.VBE/bin/Debug/Rubb...
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... Class    Rubberduck._Extension                                                                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... Assembly Rubberduck, Version=2.0.0.40700, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... CodeBase file:///C:/Users/Peter/Source/Repos/RD1ae5631/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... Class    Rubberduck._Extension                                                                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... Assembly Rubberduck, Version=2.0.13.37586, Culture=neutral, PublicKeyToken=null                  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... CodeBase file:///C:/Users/Peter/Source/Repos/RD5fc0039/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... Class    Rubberduck._Extension                                                                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... Assembly Rubberduck, Version=2.0.14.24139, Culture=neutral, PublicKeyToken=null                  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... CodeBase file:///C:/Users/Peter/Source/Repos/RD5fc0039/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... Class    Rubberduck._Extension                                                                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... Assembly Rubberduck, Version=2.1.2.2693, Culture=neutral, PublicKeyToken=null                    
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66... CodeBase file:///C:/ProgramData/Rubberduck/Rubberduck.DLL                                        
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{8D052AD8-BBD2-4C59-8DEC-F697CA1F8A66...          Rubberduck.Extension                                                                    
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608}            Rubberduck.UI._DockableWindowHost                                                       
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... Class    Rubberduck.UI._DockableWindowHost                                                       
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... Assembly Rubberduck, Version=2.0.0.24758, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... CodeBase file:///C:/Users/Peter/Source/Repos/Test1696/RetailCoder.VBE/bin/Debug/Rubberduck.dll   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... Class    Rubberduck.UI._DockableWindowHost                                                       
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... Assembly Rubberduck, Version=2.0.0.30907, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... CodeBase file:///C:/Users/Peter/Dropbox/Doing/Github/Rubberduck/RetailCoder.VBE/bin/Debug/Rubb...
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... Class    Rubberduck.UI._DockableWindowHost                                                       
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... Assembly Rubberduck, Version=2.0.0.36182, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... CodeBase file:///C:/Users/Peter/Source/Repos/Test1649/RetailCoder.VBE/bin/Debug/Rubberduck.dll   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... Class    Rubberduck.UI._DockableWindowHost                                                       
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... Assembly Rubberduck, Version=2.0.0.37375, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... CodeBase file:///C:/Users/Peter/Source/Repos/RD1ae5631/RetailCoder.VBE/bin/Debug/Rubberduck.DLL  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... Class    Rubberduck.UI._DockableWindowHost                                                       
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... Assembly Rubberduck, Version=2.0.0.38498, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... CodeBase file:///C:/Users/Peter/Dropbox/Doing/Github/Rubberduck/RetailCoder.VBE/bin/Debug/Rubb...
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... Class    Rubberduck.UI._DockableWindowHost                                                       
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... Assembly Rubberduck, Version=2.0.0.40700, Culture=neutral, PublicKeyToken=null                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... CodeBase file:///C:/Users/Peter/Source/Repos/RD1ae5631/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... Class    Rubberduck.UI._DockableWindowHost                                                       
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... Assembly Rubberduck, Version=2.0.13.37586, Culture=neutral, PublicKeyToken=null                  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... CodeBase file:///C:/Users/Peter/Source/Repos/RD5fc0039/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... Class    Rubberduck.UI._DockableWindowHost                                                       
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... Assembly Rubberduck, Version=2.0.14.24139, Culture=neutral, PublicKeyToken=null                  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... CodeBase file:///C:/Users/Peter/Source/Repos/RD5fc0039/RetailCoder.VBE/bin/Debug/Rubberduck.dll  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... Class    Rubberduck.UI._DockableWindowHost                                                       
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... Assembly Rubberduck, Version=2.1.2.2693, Culture=neutral, PublicKeyToken=null                    
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608... CodeBase file:///C:/ProgramData/Rubberduck/Rubberduck.DLL                                        
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{9CF1392A-2DC9-48A6-AC0B-E601A9802608...          Rubberduck.UI.DockableWindowHost                                                        
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{AE54B926-49EB-4FB1-9F8A-AFE504A5A569}            Rubberduck.SourceControl.Interop.Credentials                                            
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{AE54B926-49EB-4FB1-9F8A-AFE504A5A569... Class    Rubberduck.SourceControl.Interop.Credentials                                            
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{AE54B926-49EB-4FB1-9F8A-AFE504A5A569... Assembly Rubberduck.SourceControl, Version=2.0.0.0, Culture=neutral, PublicKeyToken=null         
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{AE54B926-49EB-4FB1-9F8A-AFE504A5A569... CodeBase file:///C:/Users/Peter/Source/Repos/Rubberduck/Rubberduck.SourceControl/bin/Debug/Rub...
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{AE54B926-49EB-4FB1-9F8A-AFE504A5A569... Class    Rubberduck.SourceControl.Interop.Credentials                                            
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{AE54B926-49EB-4FB1-9F8A-AFE504A5A569... Assembly Rubberduck.SourceControl, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null         
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{AE54B926-49EB-4FB1-9F8A-AFE504A5A569... CodeBase file:///C:/Users/Peter/Source/Repos/Test1696/Rubberduck.SourceControl/bin/Debug/Rubbe...
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{AE54B926-49EB-4FB1-9F8A-AFE504A5A569... Class    Rubberduck.SourceControl.Interop.Credentials                                            
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{AE54B926-49EB-4FB1-9F8A-AFE504A5A569... Assembly Rubberduck.SourceControl, Version=2.0.0.0, Culture=neutral, PublicKeyToken=null         
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{AE54B926-49EB-4FB1-9F8A-AFE504A5A569... CodeBase file:///C:/Users/Peter/Source/Repos/Rubberduck/Rubberduck.SourceControl/bin/Debug/Rub...
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{AE54B926-49EB-4FB1-9F8A-AFE504A5A569...          Rubberduck.Credentials                                                                  
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{B2965961-7240-40CD-BE16-9425E2FB003C}            Rubberduck.SourceControl.Repository                                                     
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{B2965961-7240-40CD-BE16-9425E2FB003C... Class    Rubberduck.SourceControl.Repository                                                     
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{B2965961-7240-40CD-BE16-9425E2FB003C... Assembly Rubberduck.SourceControl, Version=2.0.0.0, Culture=neutral, PublicKeyToken=null         
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{B2965961-7240-40CD-BE16-9425E2FB003C... CodeBase file:///C:/Users/Peter/Source/Repos/Rubberduck/Rubberduck.SourceControl/bin/Debug/Rub...
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{B2965961-7240-40CD-BE16-9425E2FB003C... Class    Rubberduck.SourceControl.Repository                                                     
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{B2965961-7240-40CD-BE16-9425E2FB003C... Assembly Rubberduck.SourceControl, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null         
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{B2965961-7240-40CD-BE16-9425E2FB003C... CodeBase file:///C:/Users/Peter/Source/Repos/Test1696/Rubberduck.SourceControl/bin/Debug/Rubbe...
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{B2965961-7240-40CD-BE16-9425E2FB003C... Class    Rubberduck.SourceControl.Repository                                                     
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{B2965961-7240-40CD-BE16-9425E2FB003C... Assembly Rubberduck.SourceControl, Version=2.0.0.0, Culture=neutral, PublicKeyToken=null         
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{B2965961-7240-40CD-BE16-9425E2FB003C... CodeBase file:///C:/Users/Peter/Source/Repos/Rubberduck/Rubberduck.SourceControl/bin/Debug/Rub...
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\CLSID\{B2965961-7240-40CD-BE16-9425E2FB003C...          Rubberduck.Repository                                                                   
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\TypeLib\{41382441-E6FC-473B-91EB-CDD2A515AC...          Rubberduck Source Control 1.0                                                           
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\TypeLib\{41382441-E6FC-473B-91EB-CDD2A515AC...          C:\Users\Peter\Source\Repos\Test1696\Rubberduck.SourceControl\bin\Debug\Rubberduck.So...
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\TypeLib\{41382441-E6FC-473B-91EB-CDD2A515AC...          C:\Users\Peter\Dropbox\Doing\Github\Rubberduck\Rubberduck.SourceControl\bin\Debug       
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\TypeLib\{41382441-E6FC-473B-91EB-CDD2A515AC...          Rubberduck Source Control 2.0                                                           
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\TypeLib\{41382441-E6FC-473B-91EB-CDD2A515AC...          C:\Users\Peter\Source\Repos\Rubberduck\Rubberduck.SourceControl\bin\Debug\Rubberduck....
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\TypeLib\{41382441-E6FC-473B-91EB-CDD2A515AC...          C:\Users\Peter\Source\Repos\Rubberduck\Rubberduck.SourceControl\bin\Debug               
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\TypeLib\{E07C841C-14B4-4890-83E9-8C80B06DD5...          Rubberduck                                                                              
MY-PC        HKLM\SOFTWARE\Classes\WOW6432Node\TypeLib\{E07C841C-14B4-4890-83E9-8C80B06DD5...          C:\Users\Peter\Source\Repos\RD5fc0039\RetailCoder.VBE\bin\Debug\Rubberduck.tlb          
search-registrykey : Exception calling "OpenSubKey" with "2" argument(s): "Requested registry access is not allowed." - HKLM\SOFTWARE\Microsoft\AllUserInstallAgent
At C:\Users\Peter\Source\Repos\RDUtility\Search-Registry.ps1:184 char:9
+         search-registrykey $computerName $rootKey $subkeyPath $matchC ...
+         ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~
    + CategoryInfo          : NotSpecified: (:) [Write-Error], WriteErrorException
    + FullyQualifiedErrorId : Microsoft.PowerShell.Commands.WriteErrorException,search-registrykey'




