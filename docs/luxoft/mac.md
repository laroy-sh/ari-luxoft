# The Mac app

The fork can be put on a Mac as an app, ARI Luxoft, that is started with a double-click. This page says what the app is, what it needs, how to get past the one-time approval macOS asks for, and what has and has not been tested.

## What the app is

Azure Resource Inventory is a PowerShell module, not a program with a window. The app is a small wrapper around it. When it is started it opens a Terminal window and runs a guided run there: it asks for the tenant, optionally for a list of subscriptions, whether to include tags and Defender for Cloud assessments, and whether to sign in with a device code. If the report folder already holds a snapshot of the same tenant, it offers to compare with the newest one. Then it runs `Invoke-ARI` without the Excel workbook, verifies the evidence manifest of the run, and opens the HTML report in the browser. Reports go to `AzureResourceInventory` in your home folder.

The app never asks for a password or a secret. Sign-in is the browser or device-code sign-in of the Az module, the same as when the module is used directly.

The app contains a copy of the module and nothing else. It does not contain PowerShell and it does not contain the Az modules, which keeps it at well under a megabyte and means it does not carry copies of other people's code that would need updating.

## What it needs

PowerShell 7.4 or later has to be installed. Microsoft's own package for macOS is on the PowerShell releases page, https://aka.ms/powershell-release?tag=stable; with Homebrew, `brew install powershell` does the same. If PowerShell is missing, the app says so in a dialog and stops.

The six Az modules the inventory uses are installed at the first run, for your user only, in exactly the versions of `dependencies.lock.psd1`, from the PowerShell Gallery, and only after you answer yes to the question. That first run therefore needs internet access to the gallery and takes a few minutes longer.

## Getting it

Every run of the CI workflow on the main branch builds the app and keeps a disk image and a zip as a workflow artifact named `ari-luxoft-mac`; it is on the page of the workflow run under Actions and needs a GitHub sign-in to download. A release, which anyone can download without signing in, is published by starting the workflow "Luxoft fork release" by hand; it attaches the disk image, the zip and a file with their SHA-256 hashes.

To build it yourself from a checkout:

```powershell
./tools/New-ARIMacApp.ps1 -OutDir ./out
```

On macOS this writes a disk image and a zip. On Linux it writes the zip only, because disk images can only be made on a Mac.

Open the disk image and drag ARI Luxoft to Applications.

## The one-time approval

The app is not signed with an Apple Developer ID and is not notarized by Apple, because the project has no Developer ID. macOS therefore refuses to open it the first time it is started after a download. There are two ways past that, and you need one of them once.

The first is the one macOS offers. Start the app; macOS says it cannot be opened. Then open System Settings, go to Privacy and Security, scroll to the Security section, and choose Open Anyway next to the note about ARI Luxoft. Since macOS 15 this is the only route through the interface; holding Control while clicking the app no longer offers it.

The second works in Terminal and does not depend on what a given macOS version offers:

```sh
xattr -dr com.apple.quarantine "/Applications/ARI Luxoft.app"
```

This removes the mark macOS puts on downloaded files, after which the app is treated like one you built yourself. Run it only on a copy whose hash you have compared with the one published with the release or printed by the build.

If you would rather not deal with this at all, use the Homebrew installation described in the README. A command installed by Homebrew is not subject to this check.

## What the app writes on your Mac

Apart from the reports, the app writes one file: `Run ARI Luxoft.command` in `~/Library/Application Support/ARI Luxoft`. It is the three-line script Terminal runs, it is written again at every start, and it is readable by your user only. The app writes it there, and does not ship it inside itself, because a file inside a downloaded app carries the download mark and Terminal would refuse to run it.

To remove the app, delete it from Applications and delete that folder. The Az modules installed at the first run are in `~/.local/share/powershell/Modules` and can stay or go independently.

## What has been tested

The build runs on Linux, Windows and macOS in the test suite, which checks that the bundle is complete, that its property list is well formed and names files that exist, that the version matches the module, that the launcher is executable and has Unix line endings, and that the licensed typeface is not in it. On Linux and macOS the launcher is run in a dry-run mode with a PowerShell path that contains a space and a quote, and the command file it writes is executed against a stand-in to confirm PowerShell would be started with the right script and intact paths.

The guided run is started from inside a freshly built app bundle in the simulated run, on all three systems, without questions: it runs the real `Invoke-ARI` against invented data, finds the earlier snapshot of the same tenant, compares, verifies its manifest and writes the report.

On a macOS runner the CI workflow additionally checks the property list with `plutil`, verifies the disk image, mounts it the way a user would open it, runs the launcher from the mounted image in dry-run mode, and asks the guided run inside it for its version.

Three things have not been observed, because they need a person at a Mac. The first is the double-click itself: Finder starting the launcher and Terminal opening the command file. The second is the approval dialog of macOS for this particular bundle; an app whose executable is a script is a less common case, and if Open Anyway is not offered, the `xattr` command above is the way through. The third is the guided run with questions answered at the keyboard and a real sign-in, since the simulation answers everything in advance. Treat the first start as a test and report what you see.
