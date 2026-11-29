#!/bin/bash
# Launcher of the "ARI Luxoft" Mac app. It is the executable inside the app bundle.
#
# An app started from Finder has no terminal, and the guided run asks questions on one. So the launcher finds
# PowerShell, writes a small command file into the user's Application Support folder and opens that file with
# Terminal. Opening a command file needs no permission to control Terminal, and a file written here does not
# carry the quarantine mark of a downloaded app.
#
# ARI_LUXOFT_DRYRUN=1 prints what would be opened and opens nothing. The tests use it.

set -u

CONTENTS="$(cd "$(dirname "$0")/.." && pwd)"
SCRIPT="$CONTENTS/Resources/module/app/Start-ARILuxoft.ps1"
TITLE="ARI Luxoft"

tell_user() {
    if [ "${ARI_LUXOFT_DRYRUN:-}" = "1" ] || ! command -v osascript >/dev/null 2>&1; then
        echo "$1" >&2
    else
        # The text is passed as an argument, not pasted into the script.
        osascript -e 'on run argv' -e 'display dialog (item 1 of argv) with title (item 2 of argv) buttons {"OK"} default button 1' -e 'end run' "$1" "$TITLE" >/dev/null 2>&1
    fi
}

# Finder starts apps with a short PATH, so the usual places are checked by name.
PWSH=""
for CANDIDATE in "${ARI_LUXOFT_PWSH:-}" "$(command -v pwsh 2>/dev/null)" /opt/homebrew/bin/pwsh /usr/local/bin/pwsh /usr/local/microsoft/powershell/7/pwsh; do
    if [ -n "$CANDIDATE" ] && [ -x "$CANDIDATE" ]; then PWSH="$CANDIDATE"; break; fi
done
if [ -z "$PWSH" ]; then
    tell_user "PowerShell 7 was not found. Install it first: download the macOS package from https://aka.ms/powershell-release?tag=stable, or run 'brew install powershell' in Terminal. Then start $TITLE again."
    exit 1
fi
if [ ! -f "$SCRIPT" ]; then
    tell_user "The app is incomplete: $SCRIPT is missing. Download it again."
    exit 1
fi

SUPPORT="${ARI_LUXOFT_SUPPORT:-$HOME/Library/Application Support/ARI Luxoft}"
mkdir -p "$SUPPORT" && chmod 700 "$SUPPORT"
COMMAND_FILE="$SUPPORT/Run ARI Luxoft.command"
{
    echo '#!/bin/bash'
    echo '# Written by the ARI Luxoft app at every start. Changes made here are overwritten.'
    echo 'clear'
    printf '%q -NoLogo -NoProfile -File %q\n' "$PWSH" "$SCRIPT"
    echo 'echo'
    echo 'read -n 1 -s -r -p "Press any key to close this window."'
    echo 'echo'
} > "$COMMAND_FILE"
chmod 700 "$COMMAND_FILE"

if [ "${ARI_LUXOFT_DRYRUN:-}" = "1" ]; then
    echo "$COMMAND_FILE"
    cat "$COMMAND_FILE"
    exit 0
fi
exec /usr/bin/open -a Terminal "$COMMAND_FILE"
