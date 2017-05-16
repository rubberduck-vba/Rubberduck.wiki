- [Overview][overview]
- [Example Usage][example]
- Classes
  * [SourceControlClassFactory][factory]
    - [Methods][factory-methods]
      * [CreateGitProvider][factory-creategitprovider]
      * [CreateRepository][factory-createRepository]
  * [ISourceControlProvider][provider]
    - [Members][provider-members]
      * [CurrentRepository][provider-currentrepository]
      * [CurrentBranch][provider-currentbranch]
      * [Branches][provider-branches]
    - [Methods][provider-methods]
      * [Clone][provider-clone]
      * [Init][provider-init]
      * [InitVBAProject][provider-initvbaproject]
      * [Push][provider-push]
      * [Fetch][provider-fetch]
      * [Pull][provider-pull]
      * [Commit][provider-commit]
      * [Merge][provider-merge]
      * [Checkout][provider-checkout]
      * [CreateBranch][provider-createbranch]
      * [DeleteBranch][provider-deletebranch]
      * [Undo][provider-undo]
      * [Revert][provider-revert]
      * [AddFile][provider-addfile]
      * [RemoveFile][provider-removefile]
      * [Status][provider-status]
  * [IRepository][repo]
    - [Members][repo-members]
      * [Name][repo-name]
      * [LocalLocation][repo-locallocation]
      * [RemoteLocation][repo-remotelocation]
  * [Branch][branch]
  * [Credentials][creds]
  * [FileStatusEntry][filestat]
    - [Members][filestat-members]
      * [FilePath][filestat-filepath]
      * [FileStatus][filestat-filestatus]
- Enums
  * [FileStatus][filestatus]
    - [Values][filestatus-values]

# Overview v1.0

The source control library not only gives you the ability to interact with Git repositories by cloning, branching, committing, pushing, etc., but also takes care of the ugly business of getting your code modules into and out of your VBA Project for you. The concept of this library is not to provide full source control functionality, but an easy way to expose your VBA Projects to basic source control functionality.

*It is recommended that you not pass the Active [VBProject][vbproject] to the [SourceControlProvider][provider].* It becomes a race condition of sorts where you're actively modifying the very code that is currently executing. 

## Old Versions

Documentation for older versions of the library can be found below.

 - [Beta (RD v1.22)](https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API/4e33e703c5f098012ad72bcdbc4191dad7e0aa4c)

# Example Usage

    Dim factory As New Rubberduck_SourceControl.SourceControlClassFactory
    Dim repo As Rubberduck_SourceControl.IRepository
    Dim git As Rubberduck_SourceControl.ISourceControlProvider

    Dim xl As New Excel.Application
    xl.Visible = true
    Dim wb As Excel.Workbook

    Set wb = xl.Workbooks.Open("C:\Path\to\workbook.xlsm")
    
    Dim creds As Credentials
    Set creds = factory.CreateCredentials("userName", "passWord")

    ' create class instances to work with
    Set repo = factory.CreateRepository(wb.VBProject.Name, "C:\Path\to\local\repository\SourceControlTest", "https://github.com/ckuhn203/SourceControlTest.git")
    Set git = factory.CreateGitProvider(wb.VBProject, repo, creds)

    ' Create new branch to modify.
    git.CreateBranch "NewBranchName"

    ' It is automatically checked out.
    Debug.Print "Current Branch: " & git.CurrentBranch

    ' add a new standard (.bas) code module and a comment to that file
    wb.VBProject.VBComponents.Add(vbext_ct_StdModule).CodeModule.AddFromString "' Hello There"

    ' add any new files to tracking
    Dim fileStat As Rubberduck.FileStatusEntry
    For Each fileStat In git.Status
        ' fileStat.FileStatus is a bitwise enumeration, so we use bitwise AND to test for equality here
        If fileStat.FileStatus And Rubberduck.FileStatus.Added Then
            git.AddFile fileStat.FilePath
        End If
    Next

    git.Commit "commit all modified files" 
    
    ' Revert the last commit, throwing away the changes we just made.
    git.Revert

    git.Checkout "master"

    ' delete our test branch
    git.DeleteBranch "NewBranchName"

# SourceControlClassFactory

Exposes the ability to create new instances of classes in the API.

## Methods

### CreateGitProvider

**Returns:**

A new GitProvider of type [`ISourceControlProvider`][provider].

**Params:**
 - [`VBProject project`][vbproject]
 - [`[Optional] [IRepository] repository`][repo]
 - [`[Optional] ICredential credentials`][creds]

**Example:**

    Dim factory As New Rubberduck.SourceControlClassFactory
    Dim git as New ISourceControlProvider

    ' These are all valid ways to create a GitProvider.
    Set git = factory.CreateGitProvider(wb.VBProject)
    Set git = factory.CreateGitProvider(wb.VBProject, repo)

    Dim creds As Credentials
    Set creds = factory.CreateCredentials("username", "password")

    Set git = factory.CreateGitProvider(wb.VBProject, repo, creds)

---

### CreateRepository

**Returns:**

A new [`IRepository`][repo].

**Params:**
 - `string name`: Repository name. Should correspond to the `VBProject.Name`.

 - `string localDirectory`: Path to the location of the local repository.
   * `"C:\Path\to\repository\"`

 - `[Optional] string remotePathOrUrl`
   * Url or file path to the remote repository. 
     - `"https://github.com/username/repository.git"`
     - `"C:\Path\to\remote\repository\"`
     - `"\\server\share\path\to\remote\repository\`"

**Example:**

    Set repo = factory.CreateRepository("SourceControlTest", "C:\Path\to\local\repository\SourceControlTest", "https://github.com/ckuhn203/SourceControlTest.git")

---

# ISourceControlProvider

The bread and butter. This exposes all of the functionality of implemented providers to your VBA Project. Implementations of this interface take care of importing/exporting code to/from the VBA Project to/from the local repository. New instances of providers are created via the [`SourceControlClassFactory`][factory].

## Members

### CurrentRepository

The [`IRepository`][repo] object representing the repository currently being worked with.

---

### CurrentBranch

The name of the current branch. 

---

### Branches

Collection of all Local [Branch][branch]es.

**Example:**

    dim br as Branch
    For Each br In git.Branches
        Debug.Print br.Name
    Next

---

## Methods

### Clone

Clones a remote repository to the local file system.

**Returns:**

  A new [IRepository][repo] object.

**Params:**
 - `string remotePathOrUrl` 
   * Url or file path to the remote repository. 
     - `"https://github.com/username/repository.git"`
     - `"C:\Path\to\remote\repository\"`
     - `"\\server\share\path\to\remote\repository\`"

 - `string workingDirectory`: File path to the directory where the repo should be cloned to.

**Remarks:**

The [`CurrentRepository`][provider-currentrepository] and [`VBProject`][vbproject] have no affect on the results of this method. It is semantically equivalent to calling 

    $ cd C:\path\to\new\repo
    $ git Clone https://github.com/username/repository.git

---

### Init

Creates and returns a new [`IRepository`][repo] in/from the given directory.

**Params:**
 - `string directory`: File path where the repository will be initialized.
 - `[Optional] bool bare`: Specifies whether or not to create a [bare](http://www.saintsjd.com/2011/01/what-is-a-bare-git-repository/) directory. Defaults to false.

---

### InitVBAProject

Creates a new [`IRepository`[repo] and sets the [`CurrentRepository`][provider-currentrepository] property from the [`VBProject`][vbproject] passed to the `ISourceControlProvider` upon creation.

**Returns:**

   A new [`IRepository`][repo] object.

**Params:**
 - `string directory`: File path where the repository will be initialized.

**Remarks:**
 - Copies all of the code from the [`VBProject`][vbproject] into the destination directory and then initializes a new non-bare repository. Also creates a master branch and performs an initial commit, adding all of the files from the [`VBProject`][vbproject].

**Example:**

    'initialize a new repo from an existing VBA Project in an existing workbook

    Dim factory As New Rubberduck.SourceControlClassFactory
    Dim repo As Rubberduck.IRepository
    Dim git As ISourceControlProvider

    Dim xl As New Excel.Application
    xl.Visible = true
    Dim wb As Excel.Workbook

    Set wb = xl.Workbooks.Open("C:\Path\to\workbook.xlsm")
    set git = factory.CreateGitProvider(wb.VBProject)

    Dim repo As IRepository
    Set repo = git.InitVBAProject("C:\path\to\new\repository\")
   
    ' IntiVBAProject also initializes the SourceControlProvider's repository.
    Debug.Print repo.LocalLocation
    Debug.Print git.CurrentRepository.LocalLocation

    ' so now we can work with the repo as if we passed it a IRepository object to begin with

    '...

---

### Push

Pushes local commits on the [`CurrentBranch`][provider-currentbranch] to the equivalent branch of the tracking remote.

Equivalent to 

    $ git push origin branchName

Where `branchName` is the current branch.

---

### Fetch

Fetches the specified remote for tracking. 

**Params:**
  - `[Optional] string remoteName`

**Remarks:**
  - If `remoteName` is not supplied, `Fetch` default to the `"origin"` remote.

---

### Pull

Performs a `$ git pull` operation, then refreshes the code files in the IDE from the local repository.

---

### Commit

Refreshes the local repository with the code files from the IDE, stages all modified files, and then commits to the local repository.

**Params:**
 - `string message`: The commit message.

**Remarks:**

Semantically equivalent to calling `git status`, staging each modified file with `git stage C:\path\to\file.txt`, and then committing with `git commit -m "some message"`.

---

### Merge

Checks out the destination branch then attempts to merges the source branch *into* the destination branch. Finally, refreshes the IDE with the resulting files in the local repository.

**Params:**
 - `string sourceBranch`
 - `string destinationBranch`

**Remarks:**
 - If the merge results in a conflict, the merge is aborted with `git reset --hard HEAD~1` semantics. Uncommitted changes will be lost.

---

### Checkout

Checks out the specified branch from the local repository and refreshes the IDE.

**Params:**
 - `string branch`: Name of the branch to be checked out.

---

### CreateBranch

Creates a new branch as a copy of the current branch.

**Params:**
 - `string branch`: Name of the new branch.

**Example:** 

Assume a repository with two branches, `master` and `dev` where the current branch is `dev` and we want to create a new branch `test` based off of `master`.

    Debug.Print git.CurrentBranch ' => dev

    ' first check out the branch we want to copy
    git.Checkout "master"

    ' then create the new branch
    git.CreateBranch "test"

---

### DeleteBranch

Deletes the specified local branch.

**Params:**
 - `string branch`: Name of the branch to be deleted.

**Remarks:**
 
The API does not support deletion of remote branches.

**Example:** 
    
    ' deletes all branches except master from local repository
    dim branch as variant
    For Each branch In git.Branches
        If branch <> "master" Then
            git.DeleteBranch branch
        End If
    Next

### Undo

Undoes all uncommitted changes to the specified file and refreshes the IDE.

**Params:**
 - `string filePath`: Full file path to the file to undo.

**Example:**

    ' undoes all changes made to modified files
    Dim fileStat As Rubberduck.FileStatusEntry
    For Each fileStat In git.Status
        If fileStat.FileStatus And Rubberduck.FileStatus.Modified Then
            git.Undo fileStat.FilePath
        End If
    Next

---

### Revert

Creates a new commit reverting the last commit.

**Remarks:**
 - Raises an error if the revert action results in a conflict.

---

### AddFile

Adds unstaged/untracked file to tracking.

**Params:**
 - `string filePath` : File path of the file to be added.

**Example:**

    ' add any new files to tracking
    Dim fileStat As Rubberduck.FileStatusEntry
    For Each fileStat In git.Status
        If fileStat.FileStatus And Rubberduck.FileStatus.Added Then
            git.AddFile fileStat.FilePath
        End If
    Next

### RemoveFile

Removes file from staging area, but leaves the file in the working directory.

**Params:**
 - `string filePath`: Name of the file to be unstaged.

**Example:**

    Dim fileStat As Rubberduck.FileStatusEntry
    For Each fileStat In git.Status
        If fileStat.FileStatus And Rubberduck.FileStatus.Untracked Then
            git.RemoveFile fileStat.FilePath
        End If
    Next

---

### Status

Returns a collection of [`FileStatusEntries`][filestat] representing the current state of the current repository.

**Example:**

    Dim fileStat As Rubberduck.FileStatusEntry
    For Each fileStat In git.Status
        ' FileStatusEntry.FileStatus is a bitwise enumeration, 
        '     so we use bitwise `AND` to test for equality here.

        If fileStat.FileStatus And Rubberduck.FileStatus.Ignored Then
            Debug.Print "Ignored File: " & fileStat.FilePath
        End If
    Next

---

# IRepository

A structure representing some basic, but necessary, information about a repository.

## Members

### Name

The name of the repository. **Default property**

---

### LocalLocation

File path to the location of the local repository. i.e.

    C:\path\to\local\repository\repoName\

---

### RemoteLocation

File path or Url of the remote repository. 

**Examples:**

- `"https://github.com/username/repository.git"`
- `"C:\Path\to\remote\repository\"`
- `"\\server\share\path\to\remote\repository\`"

---

# Branch

Represents a git branch object.

## Members

### Name

`String` name of the branch. **Default Property.**

### IsRemote

`Boolean`. Returns `False` if the branch is local, true if the branch belongs to a remote.

---

# Credentials

Username and Password Credentials.

## Members

### Username

### Password

---
# FileStatusEntry

Represents the status of a given file in a repository.

## Members

### FilePath

Full file path of repository file. **Default Property**

### FileStatus

[FileStatus][filestatus] value representing the state of file.

---

# FileStatus

Enumeration of possible states for a file.

**Remarks:**
 - `FileStatus` is a bitwise enumeration. This means you must must use [Bitwise `And`][bitwise-and] and [Bitwise `Or`][bitwise-or] when checking for equality because a single `FileStatus` can represent several file states.

**Example:**

    Dim fileStat As FileStatusEntry
    For Each fileStat In git.Status
        ' test if one of the states for the file is modified
        If fileStat.FileStatus And Rubberduck.FileStatus.Modified Then
            Debug.Print "File " & fileStat.FilePath & " was modified."
        End If
        
        ' test for files that were NOT renamed
        If fileStat.FileStatus Or Rubberduck.FileStatus.RenamedInWorkDir
            Debug.Print "File " & fileStat.FilePath & " was not renamed."
        End If
    Next

**Special Note:**

This enumeration is from the [Lib2GitSharp][lib2gitsharp-filestatus] project and is being used under the [MIT License][lib2gitshaarp-mit].

## Values

<table>
    <tr>
        <th>Name</th>
        <th>Description</th>
        <th>Value</th>
    <tr>
    <tr>
        <td>Unaltered</td>
        <td>The file hasn't been modified</td>
        <td>0</td>
    <tr>
    <tr>
        <td>Added</td>
        <td>New file has been added.</td>
        <td>1</td>
    <tr>
    <tr>
        <td>Staged</td>
        <td>New version of a file has been staged to the index.</td>
        <td>2</td>
    <tr>
    <tr>
        <td>Removed</td>
        <td>The deletion of a file has been promoted from the working directory to the index.</td>
        <td>4</td>
    <tr>
    <tr>
        <td>RenamedInIndex</td>
        <td>The renaming of a file has been promoted from the working directory to the index.</td>
        <td>8</td>
    <tr>
    <tr>
        <td>StagedTypeChange</td>
        <td>A change in type for a file has been promoted from the working directory to the index.</td>
        <td>16</td>
    <tr>
    <tr>
        <td>Untracked</td>
        <td>New file in the working directory is unknown to the index.</td>
        <td>128</td>
    <tr>
    <tr>
        <td>Modified</td>
        <td>The file has been updated in the working directory.</td>
        <td>256</td>
    <tr>
    <tr>
        <td>Missing</td>
        <td>The file has been deleted from the working directory.</td>
        <td>512</td>
    <tr>
    <tr>
        <td>TypeChanged</td>
        <td>The file type has been changed in the working directory.</td>
        <td>1024</td>
    <tr>
    <tr>
        <td>RenamedInWorkDir</td>
        <td>The file has been renamed in the working directory.</td>
        <td>2048</td>
    <tr>
    <tr>
        <td>Unreadable</td>
        <td>The file is unreadable in the working directory.</td>
        <td>4096</td>
    <tr>
    <tr>
        <td>Ignored</td>
        <td>The file is untracked, but it's name and/or path matches an exclude pattern in a `.gitignore` file.</td>
        <td>16384</td>
    <tr>
    <tr>
        <td>Nonexistent</td>
        <td>The file doesn't exist.</td>
        <td>2147483648</td>
    <tr>
</table>

[overview]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#overview
[example]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#example-usage

[factory]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#sourcecontrolclassfactory
[factory-methods]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#methods
[factory-creategitprovider]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#creategitprovider
[factory-createRepository]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#createrepository

[provider]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#isourcecontrolprovider
[provider-members]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#members
[provider-currentrepository]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#currentrepository
[provider-currentbranch]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#currentbranch
[provider-branches]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#branches
[provider-methods]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#methods-1
[provider-clone]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#clone
[provider-init]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#init
[provider-initvbaproject]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#initvbaproject
[provider-push]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#push
[provider-fetch]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#fetch
[provider-pull]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#pull
[provider-commit]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#commit
[provider-merge]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#merge
[provider-checkout]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#checkout
[provider-createbranch]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#createbranch
[provider-undo]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#undo
[provider-revert]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#revert
[provider-addfile]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#addfile
[provider-removefile]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#removefile
[provider-status]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#status
[provider-deletebranch]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#deletebranch

[repo]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#irepository
[repo-members]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#members-1
[repo-name]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#name
[repo-locallocation]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#locallocation
[repo-remotelocation]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#remotelocation

[branch]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#branch
[creds]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#credentials

[filestat]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#filestatusentry
[filestat-members]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#members-2
[filestat-filepath]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#filepath
[filestat-filestatus]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#filestatus

[filestatus]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#filestatus-1
[filestatus-values]:https://github.com/rubberduck-vba/Rubberduck/wiki/Source-Control-API#values

[vbproject]:https://msdn.microsoft.com/en-us/library/office/gg264191.aspx
[bitwise-and]:https://msdn.microsoft.com/en-us/library/office/gg251591.aspx
[bitwise-or]:https://msdn.microsoft.com/en-us/library/office/gg264205.aspx

[lib2gitsharp-filestatus]:https://github.com/libgit2/libgit2sharp/blob/9e05f8d2d02aa033683c81e27d098e94c1072a65/LibGit2Sharp/FileStatus.cs
[lib2gitshaarp-mit]:https://github.com/libgit2/libgit2sharp/blob/9e05f8d2d02aa033683c81e27d098e94c1072a65/LICENSE.md