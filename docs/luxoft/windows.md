# The fork on Windows

The fork can be put on a Windows machine in three ways: with Scoop, which adds the command `ari-luxoft`; with an installer, which adds an entry named ARI Luxoft to the Start menu; or as a zip that is unpacked anywhere. All three start the same guided run. This page describes the guided run, then each way of installing, what Windows says about a file that is not signed and how to get past it, and what has and has not been tested.

## The guided run

Azure Resource Inventory is a PowerShell module, not a program with a window. The Start menu entry and the command are small wrappers around it that start a guided run in a console window. The guided run asks for the tenant, optionally for a list of subscriptions, whether to include tags and Defender for Cloud assessments, and whether to sign in with a device code. If the report folder already holds a snapshot of the same tenant, it offers to compare with the newest one. Then it runs `Invoke-ARI` without the Excel workbook, verifies the evidence manifest of the run, and opens the HTML report in the default browser. Reports go to `AzureResourceInventory` in your user profile.

The guided run never asks for a password or a secret. Sign-in is the browser or device-code sign-in of the Az module, the same as when the module is used directly. Every question can be answered in advance with a parameter, and `-NonInteractive` asks nothing, so the same command serves scripted runs; `Get-Help` on `app\Start-ARILuxoft.ps1` in the installation folder lists the parameters.

The six Az modules the inventory uses are installed at the first run, for your user only, in exactly the versions of `dependencies.lock.psd1`, from the PowerShell Gallery, and only after you answer yes to the question. That first run therefore needs internet access to the gallery and takes a few minutes longer.

## What it needs

PowerShell 7.4 or later has to be installed; Windows PowerShell 5.1, which comes with Windows, is not enough. Scoop installs it as a dependency. For the installer and the zip, `winget install --id Microsoft.PowerShell --source winget` installs it, and so does the package from the PowerShell releases page, https://aka.ms/powershell-release?tag=stable. Neither the installer nor the zip contains PowerShell or the Az modules, which keeps the installer at about 2.5 MB and the zip at about 0.6 MB and means they do not carry copies of other people's code that would need updating. If PowerShell 7 is missing, the launcher says so, names the command above, and stops.

The launcher looks for `pwsh.exe` in `PATH` first and then in `Program Files\PowerShell\7`. It starts PowerShell without a profile and does not pass an execution policy, so the policy of the machine applies. Under RemoteSigned, the default of PowerShell 7 on Windows, the installed files run because the installer writes them as local files. Under AllSigned, which some organisations set by group policy, they do not run, since the scripts are not signed, and under Restricted no script runs at all. That is the policy doing what it was set to do; for AllSigned the way through is a signed build, described in [release.md](release.md), not a switch in the launcher.

## With Scoop

```powershell
scoop bucket add ari-luxoft https://github.com/laroy-sh/ari-luxoft
scoop install ari-luxoft
ari-luxoft
```

The manifest is `bucket/ari-luxoft.json` in this repository, which is why the bucket command names the repository's address; Scoop clones the repository to read it. It installs PowerShell from Scoop's main bucket as a dependency, unpacks a copy of the repository under Scoop's own folder in your user profile, adds the command `ari-luxoft`, and adds an entry named ARI Luxoft under Scoop Apps in the Start menu. Nothing needs administrator rights. The manifest runs no script of its own and sets no environment variable.

The manifest names the source archive of one commit of this repository, with the SHA-256 hash of that archive, and not a branch, so what gets installed is a version someone chose and Scoop refuses a download that differs from it. `scoop update` followed by `scoop update ari-luxoft` brings a newer one only after the manifest has been changed to name it. One consequence of naming a source archive is worth knowing: GitHub builds such an archive when it is asked for, and although the bytes have been the same from one request to the next, GitHub does not promise that for all time. If they ever change, the installation stops with a hash mismatch, which is the safe direction, and the manifest needs the new hash.

What Scoop unpacks is the repository as it is, so the folder also holds the documentation and the tests, about 9 MB in all. The files it writes are not marked as downloaded, so they run under the RemoteSigned policy, and no installer program is started, so the SmartScreen warning for the installer, described below, does not apply to this route. `scoop uninstall ari-luxoft` removes it.

## With the installer

The installer is `ARI-Luxoft-<version>-setup.exe`. Every run of the CI workflow on the main branch builds it and keeps it, with the zip, as a workflow artifact named `ari-luxoft-windows`; it is on the page of the workflow run under Actions and needs a GitHub sign-in to download. A release, which anyone can download without signing in, is published by starting the workflow "Luxoft fork release" by hand; it attaches the installer, the zip and a file with their SHA-256 hashes next to the Mac files.

Started with a double-click, the installer first asks whether to install for you only or for all users. For you only is the default and needs no administrator rights; the files go to `%LOCALAPPDATA%\Programs\ARI Luxoft`. For all users asks for administrator rights and puts them under `Program Files`. It then shows the licence, asks for the folder, offers a desktop shortcut, copies the files and adds the Start menu entry. It does not change `PATH`, does not write registry values beyond the entry Windows needs to list and remove the program, and starts nothing when it finishes.

The Start menu entry opens a console window with the guided run and keeps the window open at the end until a key is pressed, so that a message is not lost. From a terminal the same thing is started, without the pause, by the command file itself, and it passes its arguments on:

```powershell
& "$env:LOCALAPPDATA\Programs\ARI Luxoft\app\windows\ari-luxoft.cmd" -TenantID contoso.onmicrosoft.com -NonInteractive
```

For an unattended installation the installer takes the usual switches of Inno Setup, the tool it is built with: `/VERYSILENT /SUPPRESSMSGBOXES /NORESTART /CURRENTUSER`, or `/ALLUSERS` from an elevated prompt, and `/DIR="..."` for another folder.

To remove it, use Installed apps in the Windows settings, or run `unins000.exe` in the installation folder. The reports and the Az modules are not touched by that; the modules are in the PowerShell module folder of your user profile and can stay or go independently.

To build the installer yourself, install Inno Setup 6 and run, on Windows:

```powershell
./tools/New-ARIWindowsApp.ps1 -OutDir ./out
```

On Linux and macOS the same command writes the zip only, because the Inno Setup compiler exists only for Windows.

## As a zip

`ARI-Luxoft-<version>-windows.zip` holds one folder, ARI Luxoft, with the same content the installer copies. Unpack it anywhere and start `app\windows\ari-luxoft-window.cmd` with a double-click, or `app\windows\ari-luxoft.cmd` from a terminal. Nothing is registered with Windows, and removing it means deleting the folder.

One thing has to be done first with a zip that was downloaded. Windows marks a downloaded file, and File Explorer passes the mark on to every file it unpacks from it. PowerShell under the RemoteSigned policy then refuses the scripts, with the message that the file is not digitally signed. Take the mark off the zip before unpacking it, after you have compared its hash with the published one: in the Properties of the file, tick Unblock, or run

```powershell
Unblock-File .\ARI-Luxoft-<version>-windows.zip
```

## What Windows says about an unsigned installer

The installer is not signed, because the project has no code-signing certificate. What follows from that depends on the machine.

Microsoft Defender SmartScreen checks a downloaded program when it is started and, for one it has no reputation for, shows a blue panel headed "Windows protected your PC". Choosing More info and then Run anyway starts the installer. That is a warning and not a verdict, and it is the same for every unsigned program downloaded for the first time. Compare the hash of the file with the published one before you choose Run anyway. An organisation can configure SmartScreen so that the warning cannot be passed; then the installer does not start on that machine.

Smart App Control, on Windows 11 machines where it is switched on, goes further: it blocks a program that is unsigned and unknown to Microsoft's cloud service, and it offers no exception for a single program. On such a machine the installer cannot be used as long as it is unsigned. Smart App Control is off on machines managed by an organisation.

Application control set by an organisation, such as App Control for Business or AppLocker, may refuse the installer, the command files or the scripts regardless of all of the above. The fork does nothing to get around such a policy.

## What has been tested

The build of the folder and the zip runs on Linux, Windows and macOS in the test suite, which checks that the folder is complete, that the version is the module's, that the command files have Windows line endings, no labels and no multi-line blocks and download nothing, that the zip holds exactly one folder, that every file the installer script names exists, that the installer script asks for no administrator rights by default and has no section that runs a program or a script, and that the licensed typeface is not in the folder. On Windows the suite also starts the launcher from a folder whose name contains a space: it reports the version, passes an argument with spaces on intact, returns the exit code of the guided run, starts PowerShell with the resolved path of the script, and stops with a message when PowerShell is neither in `PATH` nor in its usual folder.

A job of the CI workflow on a Windows runner compiles the installer with Inno Setup 6.7.1 and then runs `tests/Invoke-ARIWindowsInstallerTest.ps1`. That script marks a copy of the installer as downloaded, installs it without questions for the current user into a folder with a space in its name, and checks the installed files, the entry in the list of installed programs with its version, and the Start menu entry and its target. It checks that none of the installed files carries the download mark, starts the installed launcher under the RemoteSigned policy, and finally runs the uninstaller and checks that the folder, the Start menu entry and the list entry are gone.

Another job installs Scoop on a Windows runner, adds the checkout as a bucket and runs `tests/Invoke-ARIScoopTest.ps1`. Scoop fetches the archive of the commit the manifest names from GitHub, compares the hash and installs PowerShell as a dependency. The script checks the installed version and files, that none of them carries the download mark, and the Start menu entry; it runs the command from PowerShell and from the classic command prompt, checks the version it reports and the exit code it returns, and uninstalls. The runner has a PowerShell 7 of its own earlier in `PATH`, which is the one the launcher finds there, so the script starts the launcher once more with the PowerShell that Scoop installed. The machine's execution policy in that job is RemoteSigned.

Four things have not been observed, because they need a person at a Windows machine. The first is the installer with its pages shown, including the choice between one user and all users and the installation for all users, which the CI job does not make. The second is the SmartScreen panel for this particular file; the CI job starts the installer directly, which does not involve SmartScreen. The third is the Start menu entry started with a click and the console window it opens. The fourth is the guided run with questions answered at the keyboard and a real sign-in. Treat the first installation as a test and report what you see.
