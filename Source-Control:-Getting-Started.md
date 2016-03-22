> This content is applicable to Rubberduck 2.x, which hasn't released yet.

##Initial Setup

First step is to configure the default settings, in the [Settings] tab:

![image](https://cloud.githubusercontent.com/assets/5751684/13902418/1645a688-ee1d-11e5-847d-4dba994d643d.png)

Select a local folder for your "default repository location" - Rubberduck will create all new repositories under that folder.

---

Next, create your remote repository. If you have a GitHub account, create yourself a GitHub repository.

> **Naming**
>
> Give your repository a name that is a valid VBA identifier (< 30 characters, no spaces, starting with a letter).
>
> This will make the next few steps easier.

Initialize the repository with a `readme.md` file, so that it's immediately created with a **master** branch.

![image](https://cloud.githubusercontent.com/assets/5751684/13902383/db9a48c8-ee1b-11e5-9b85-040ee0f9ba82.png)

Now that you have a remote, clone it from the Source Control panel, using the *Clone* (![clone icon](http://i.stack.imgur.com/VCXBr.png)) button:

![image](https://cloud.githubusercontent.com/assets/5751684/13902388/356cfa3a-ee1c-11e5-9349-27c2d6ac236e.png)

Copy the URL of your repository, and paste it into the *remote path* box - Rubberduck will infer the *local directory* from the URL and the *default repository location* you configured in the [Settings] tab.

![image](https://cloud.githubusercontent.com/assets/5751684/13902433/a35fcb98-ee1d-11e5-917c-528651d81b6c.png)

When you click [Ok], Rubberduck will clone the remote repository and checkout the [Master] branch - if you browse to your working directory at that point, you'll see that your file system mirrors what's on GitHub now:

![image](https://cloud.githubusercontent.com/assets/5751684/13902440/161b56de-ee1e-11e5-9502-4098244be4d5.png)

Now write some code, import modules, do your thing. Save you macro-enabled document.

**Name the project after the repository**. Rubberduck will create an entry for each repository, in a dedicated XML configuration file:

    <Repository>
      <Name>TestRepo2</Name>
      <LocalLocation>C:\Dev\VBA\Rubberduck-Repos\TestRepo2</LocalLocation>
      <RemoteLocation>https://github.com/retailcoder/TestRepo2</RemoteLocation>
    </Repository>

It will be easier to resume working from that same project later, if you've named the project after the repository.

---

###Committing changes

Refreshing the source control panel will export the VBA modules to your working directory. If the files aren't tracked, they will appear under *Untracked files*:

![image](https://cloud.githubusercontent.com/assets/5751684/13903160/f9eeaac4-ee45-11e5-8c47-3d1a643397af.png)

Select a file and click the [Include] button to move it to the *Included changes* box. Then enter a *commit message*, and select one of the following:

 - **Commit** to commit the changes locally
 - **Commit and Push** to commit the changes and push them to the remote repository
 - **Commit and Sync** to commit the changes, push to remote, and pull/merge any remote changes

![image](https://cloud.githubusercontent.com/assets/5751684/13903176/d873d71a-ee46-11e5-9716-51efc382904a.png)

If Rubberduck doesn't have your remote credentials (e.g. your GitHub account) in memory (they're stored in a `SecureString`), you'll be prompted to enter them when you click [Go], if you're pushing to remote:

![image](https://cloud.githubusercontent.com/assets/5751684/13903177/02266690-ee47-11e5-99df-cb5691cbbca9.png)

Click [Ok] to proceed, and then go to the *unsynced commits* tab - refresh and you'll see your commits in the "Outgoing commits" box; click [Sync]. You can now see your commits on GitHub:

![image](https://cloud.githubusercontent.com/assets/5751684/13903198/c4038ef0-ee47-11e5-960d-90ec6f1f9c6e.png)

---

