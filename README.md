# WindowsPS_ChangeLog

Two scripts that run at Windows startup and shutdown to record software that was installed, updated or removed while the machine was on, and save the changes to a CSV for tracking and reporting.

## How it works

- **`startup_changelog.ps1`** saves a list of all installed software to `<computer>.startup.<date>.csv`.
- **`shutdown_changelog.ps1`** finds that machine's newest startup CSV, compares it with the software installed now, and writes any difference (new install, update, removal) to `<computer>.changelog.<date>.csv`. If nothing changed, it writes an empty `<computer>.changelog.<date>.nochanges` file. It then removes that machine's startup CSVs.
- If no startup CSV is found, the shutdown script looks back over the last 3 days instead: software with a recent install date, and Windows event 1034 (software removed) in the Application log.

## Setup

1. Pick a folder or share for the files. In both scripts, replace `SOMEPATH` with that path.
2. Give the computer accounts permission to write there. Users don't need access to it.
3. In a GPO, add `startup_changelog.ps1` as a computer startup script and `shutdown_changelog.ps1` as a computer shutdown script (Computer Configuration > Policies > Windows Settings > Scripts).

To change how far back the fallback looks, edit `AddDays(-3)` in the shutdown script.

## Ideas

The shutdown script could also send the list by email or to an API.

## License

Copyright (C) 2025 [Richamillion](https://github.com/Richamillion). Licensed under the [GNU General Public License v3.0](LICENSE): you can use, share and change it, as long as you keep this credit and share your changes under the same license.
