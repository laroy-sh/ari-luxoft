# Releasing and maintaining the Luxoft fork

The fork does not update itself. That was the point of fixing review finding F-01, and it moves a responsibility from the tool to its maintainers: a new version reaches operators only when someone has merged it, read it, tested it and built it. This document describes that procedure, and says which parts of it have been exercised and which have not.

## Versions

The fork keeps the upstream module version and adds a prerelease label, so 3.6.16-luxoft1 is the first fork build on top of upstream 3.6.16. A second fork build on the same upstream version is 3.6.16-luxoft2. After a merge of upstream 3.6.17 the fork becomes 3.6.17-luxoft1. The version is in `AzureResourceInventory.psd1`: `ModuleVersion` for the upstream part and `PrivateData.PSData.Prerelease` for the label. The HTML report, the manifest of each run and the release manifest all print the full version.

## Taking a new upstream version

```powershell
git remote add upstream https://github.com/microsoft/ARI.git   # once
git fetch upstream
git checkout -b merge/upstream-3.6.17
git merge upstream/main
```

Conflicts will be in the upstream files the fork changed. There are twenty-nine of them, and each change is marked with a comment that begins with "Luxoft fork", so `git grep "Luxoft fork"` shows what has to survive the merge. The files that conflict most easily are `Invoke-ARI.ps1`, `Connect-ARILoginSession.ps1` and `Start-ARIGraphExtraction.ps1`.

Then read the upstream diff. This is the review that the self-update used to skip. Look in particular at anything that touches sign-in, token handling, REST calls, file deletion and process handling, and at any new call that installs or downloads something.

```powershell
git diff 9378d2c upstream/main -- Modules AzureResourceInventory.psm1 AzureResourceInventory.psd1
./tests/Invoke-ARITests.ps1
./tools/New-ARIRoleDefinition.ps1
```

The test suite catches several kinds of regression a merge can bring: an update or install call coming back, a sign-in setting changed without the process scope, the neutraliser dropped from the Excel path, a module whose columns can no longer be read, and a check that points at a column upstream renamed. The role generator has to be run again because a new inventory module may refer to a resource provider the role does not yet cover; the suite fails if the committed role file differs from what the generator produces.

If upstream changed the columns of a sheet, review `Modules/Private/5.LuxoftFunctions/Data/checks.json` and the default list of ignored drift columns in `Snapshot.ps1`.

Finally, do a supervised run against a test subscription, with the workbook and with `-SkipExcel`, and compare its snapshot with the last one from the previous version.

## Dependencies

`dependencies.lock.psd1` pins the six Az modules and ImportExcel. To move to newer versions, install them on a test machine, do a supervised run, and commit the lock file together with a note of that run. `Invoke-ARI` warns when the loaded versions differ from the lock file and records the loaded versions in the manifest of every run.

For anything beyond a personal workstation, mirror the pinned packages into an internal PowerShell repository and install from there with `tools/Install-ARIDependencies.ps1 -Repository <name>`. That removes the PowerShell Gallery from the path between a reviewed version and a running one. The install script has been run against the PowerShell Gallery on Linux, Windows and macOS, and not yet against an internal repository.

## Building a release

```powershell
./tools/New-ARIRelease.ps1 -OutDir ./out
```

The script runs the test suite and stops if it fails. It then copies the module manifest, the root module, the lock file, the licence, the README and the `Modules` folder into `out/AzureResourceInventory/<version>/`, which is the layout PowerShell expects for an installed module. The licensed GT Standard typeface is left out unless `-IncludeBrandFont` is given; decide that with whoever holds the font licence. Last, it writes `out/AzureResourceInventory-<version>.release.json`, which lists every file with its size and SHA-256 hash and records the source commit and whether the working tree had uncommitted changes.

```powershell
./tools/Test-ARIRelease.ps1 -Manifest ./out/AzureResourceInventory-3.6.16-luxoft1.release.json -Path ./out/AzureResourceInventory/3.6.16
```

This recomputes the hashes of an installed or unpacked copy and reports files that are missing, changed or not in the manifest. Run it on a jump host before a client engagement to confirm that what is installed there is what was released.

Building and verifying are covered by the test suite.

## The Mac app and the Homebrew formula

`tools/New-ARIMacApp.ps1` builds the Mac app; on macOS it also writes the disk image. The workflow "Luxoft fork release", started by hand from the Actions page on the main branch, runs the unit suite, builds the app and publishes a GitHub release tagged with the version, with the disk image, the zip, the Windows files described below and a file of their SHA-256 hashes attached. A version that has been released already is refused, so raise the version first.

The Homebrew formula, `Formula/ari-luxoft.rb`, names a commit. After a change that should reach Homebrew users, set `revision` to the commit on main that contains the change and `version` to the version in the module manifest, in a pull request of its own; the CI job installs the formula from a tap and runs its test before it can be merged. The formula always trails the commit it names by one commit, since it cannot name the commit it is part of.

## The Windows installer

`tools/New-ARIWindowsApp.ps1` builds the Windows package: a folder laid out like the repository, a zip of it, and, on Windows with Inno Setup 6 installed, the installer from `app/windows/installer.iss`. The release workflow builds and tests the installer in a job of its own on a Windows runner and hands it to the publishing job, which attaches it and the zip to the release next to the Mac files and lists all four in the file of hashes.

The installer identifies the program to Windows by the `AppId` in the installer script. It must stay the same from version to version, since it is what makes a newer installer update an existing installation and not install a second one.

The installer is not signed. With a code-signing certificate, sign `ARI-Luxoft-<version>-setup.exe` after the build with `signtool sign /fd SHA256 /tr <timestamp server> /td SHA256`, and build the folder from a signed release so that the scripts inside carry Authenticode signatures too; the build script does neither on its own.

## The Scoop manifest

The Scoop manifest, `bucket/ari-luxoft.json`, names the source archive of a commit and the hash of that archive. After a change that should reach Scoop users, set the commit in `url` and in `extract_dir`, set `hash`, and set `version` to the version in the module manifest, in a pull request of its own; the CI job installs the manifest from a bucket, which downloads the archive and compares the hash, before it can be merged. Like the Homebrew formula, the manifest always trails the commit it names. The hash is the SHA-256 of the file GitHub serves:

```powershell
$Commit = '<full commit hash on main>'
Invoke-WebRequest "https://github.com/laroy-sh/ari-luxoft/archive/$Commit.zip" -OutFile archive.zip
(Get-FileHash archive.zip -Algorithm SHA256).Hash.ToLower()
```

## Signing

With a code-signing certificate the same script signs every `.ps1`, `.psm1` and `.psd1` file with Authenticode, with a timestamp, and signs the release manifest with a detached CMS signature.

```powershell
$Certificate = Get-Item Cert:\CurrentUser\My\<thumbprint>
./tools/New-ARIRelease.ps1 -OutDir .\out -CodeSigningCertificate $Certificate
./tools/Test-ARIRelease.ps1 -Manifest .\out\AzureResourceInventory-3.6.16-luxoft1.release.json -Path .\out\AzureResourceInventory\3.6.16 -TrustedThumbprint <thumbprint>
```

Authenticode signing needs Windows. With signed scripts, hosts can run under the AllSigned execution policy, and Windows Defender Application Control or AppLocker rules can name the publisher.

This part has not been run. No code-signing certificate has been assigned to the project, so releases are unsigned for now, and the signing branch of the script is untested. Until that changes, the release manifest gives integrity against accidental change and against a third party who cannot also alter the manifest, and nothing more. Keep the manifest somewhere the installed copy's administrators cannot write.

## Publishing to an internal repository

```powershell
./tools/New-ARIRelease.ps1 -OutDir ./out -Repository LuxoftInternal
```

`-Repository` publishes the staged folder with `Publish-PSResource`. This has not been run either.

The fork keeps the module name `AzureResourceInventory`, which is also the name of the upstream package on the public PowerShell Gallery. A machine that has both the internal repository and the public gallery registered can resolve the name to either. Where the internal repository is used, unregister the public gallery on those machines or give the internal repository the higher priority, and install with an explicit `-Repository`. This is the dependency-confusion pattern, and it is the same class of problem as the finding that started this work. Renaming the module would remove it for good; that was not done because the name is referred to throughout the upstream code and renaming would make every merge from upstream a conflict.

## Repository settings worth switching on

These are settings of the GitHub repository and cannot be set from the code.

Secret scanning and push protection, which the review asked for and which the CI workflow does not replace.

Branch protection on `main` with the two CI jobs as required checks and at least one review, so that a merge from upstream cannot land unread.

Dependabot is already configured by upstream for GitHub Actions with a seven-day cooldown. Keep it; the test suite checks that actions stay pinned to commit hashes.

## Reporting to upstream

The ten findings apply to microsoft/ARI as well. Upstream's security policy asks for private reports to the Microsoft Security Response Center. F-01 and F-02 are the ones to report. Fixes for the low findings, and the loader fix for Linux and macOS, could go upstream as ordinary pull requests once the two reports have been handled, which would also shrink the difference this fork has to carry.
