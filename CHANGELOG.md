# Changelog

Each release on GitHub uses the matching section below as its release notes.

## [1.5.2] - 2026-12-29

### Fixed

- You are now warned if folders or emails added or moved in the PST during the export may have been missed. Before, a whole folder could be left out without a warning.
- **Security:** "Open folder" always opens the folder. Before, if a program or script beside the folder had the same name, such as `archive.exe` beside `archive`, Windows ran that instead.
- Double-clicking Export no longer cancels the export straight away, and clicking Cancel as an export ends no longer starts another.
- **Security:** a PST folder whose name ends in a Windows ID can no longer make File Explorer show something else, such as the Recycle Bin, instead of the exported files.
- When contacts or calendar items share a name, the extra `.msg` copy now always has the same number as its `.vcf` or `.ics` file.
- Files with very long paths now get the output folder's permissions, so other people can open them in a shared folder.
- Changing what to export or where no longer clears the last result and its list of errors.
- The window no longer grows past the bottom of a small screen, and no longer freezes when there are thousands of errors. It lists the first 500.
- Progress no longer jumps to 100% early when a folder can't be read.
- Assistive software that presses Export twice no longer crashes the app.
- If Outlook reports an error while opening the PST but opens it anyway, the PST is now closed or you are told.
- Command line: a mistyped option, such as `--inlcude`, is now an error. Before, it could be used as the output folder.
- Command line: closing the console window now closes the PST in Outlook first, if Outlook answers in time.

### Changed

- If Outlook stops responding during an export, you now get a hint after 10 seconds to check it for an open dialog.
- The PC no longer goes to sleep by itself during an export, unless it is running on battery.

## [1.5.1] - 2026-12-28

### Fixed

- The exported PST is now closed in Outlook even if you close another PST or remove an account there during the export. Before, it could stay open without telling you.
- If you close the exported PST and open a different one during the export, the app no longer closes the wrong one in Outlook.
- The window no longer freezes when you choose or drag in a PST from a slow or unreachable network drive.
- Exporting thousands of emails whose long subjects start the same way is much faster in deeply nested folders.
- Emails and folders with names that some Windows versions reserve, such as `NUL.txt` or `Con. notes`, now get an underscore, for example `NUL_.txt`.

## [1.5.0] - 2026-12-28

### Added

- **Contacts**, saved as `.vcf` files. Contact groups are saved as `.msg`.
- **Calendar items**, saved as `.ics` files that start with the date. Repeating events, time zones and attached files are kept.
- **Meeting invites, replies, cancellations and sharing invites**, saved as `.msg` files. Earlier versions skipped them.
- A full `.msg` copy as well when a contact or calendar item has an attachment that `.vcf` or `.ics` can't hold.
- Tick boxes in the app to choose what to export. Everything is on by default.
- `--include` on the command line, for example `--include emails,contacts,calendar`.

### Changed

- The app now exports contacts and calendar items as well as emails unless you untick them. The command line still exports only emails unless you use `--include`.

## [1.4.1] - 2026-12-28

### Changed

- The project has moved to [OutlookPSTExtractor](https://github.com/Swi7chb1ade/OutlookPSTExtractor) on GitHub. The links in the About window and README now use the new address.

Nothing else has changed since 1.4.0.

## [1.4.0] - 2026-12-28

### Added

- A real progress bar showing the percentage, items done and current folder. It also shows on the taskbar button.
- Progress on the command line. It is left out when the output goes to a file or another program.

### Fixed

- Emails are no longer marked as failed while Outlook is busy, for example when it has a dialog open. The export waits and tries again.
- If the PST has been moved or deleted, you now get an error. Before, the Windows app let Outlook create an empty PST and reported 0 emails.
- Dropping a PST onto the file box now works. Before, only the space around it accepted files.
- Cancelling, closing the window or pressing Ctrl+C now closes the PST in Outlook before stopping. If that isn't possible, you are told.
- You are now warned if a folder changes in Outlook during the export, as some emails may be missing.
- A subfolder is no longer skipped when its name matches an exported email file.
- PSTs opened through a mapped drive are now recognised when Outlook reports their network path.
- Folders with thousands of emails that share a subject export much faster.
- Screen readers announce when an export starts, finishes or stops.
- The command line shows folder names in any language.
- Clearer messages when Outlook is slow to respond, when a path is invalid, when the app can't connect to Outlook, or when the PST can't be closed afterwards.

## [1.3.0] - 2026-12-28

### Added

- An About window, opened from the info button in the top-right corner. It shows the version and links to GitHub, the change notes, problem reports and the licence.

## [1.2.0] - 2026-12-28

### Added

- **A Windows app**, `OutlookPstExtractor.exe`. Choose a PST and an output folder, then export. You can also drop a PST onto the window.
- Light and dark mode, following your Windows setting.
- Password detection. The app tells you as soon as you choose a protected PST, and brings Outlook's password prompt to the front.
- **Two downloads.** `standalone` has .NET built in, so there's nothing else to install. `needs-dotnet10` is much smaller, but uses the .NET 10 Desktop Runtime on your PC.
- Live progress, a cancel button and a list of anything that couldn't be exported.

### Changed

- The command-line version, `PSTExporterApp.exe`, is still included and works as before. It now mentions passwords only when the PST might have one.

### Upgrading

If you're not sure which download to choose, use `standalone`. The `needs-dotnet10` version needs the [.NET 10 Desktop Runtime](https://dotnet.microsoft.com/download/dotnet/10.0) (x64); the plain .NET 10 Runtime used by 1.1.0 isn't enough for the new Windows app.

## [1.1.0] - 2026-12-28

### Changed

- **Now runs on .NET 10 (LTS)**, supported until November 2028. .NET 8 reached end of support in November 2026.
- Rewrote the README with download steps, exit codes and known limitations.

### Fixed

- A PST that was already open in Outlook now stays open after the export.
- One unreadable email or folder no longer stops the whole export. It is reported and skipped.
- Emails with long subjects or in deeply nested folders no longer fail because of the Windows path limit.
- Error messages now show the actual cause reported by Outlook.

### Added

- Exit code `2` when an export finishes but some items or folders failed.
- Releases are now built, zipped and published automatically by GitHub Actions.
- The release zip includes the README and licence.

### Removed

- Compiled `bin` and `obj` files are no longer stored in the repository.

### Upgrading

Install the [.NET 10 Runtime](https://dotnet.microsoft.com/download/dotnet/10.0) before running this version. Command-line usage is unchanged. Scripts that check the exit code should also handle `2`.

## [1.0.0] - 2026-03-24

- Initial release.

[1.5.2]: https://github.com/Swi7chb1ade/OutlookPSTExtractor/compare/v1.5.1...v1.5.2
[1.5.1]: https://github.com/Swi7chb1ade/OutlookPSTExtractor/compare/v1.5.0...v1.5.1
[1.5.0]: https://github.com/Swi7chb1ade/OutlookPSTExtractor/compare/v1.4.1...v1.5.0
[1.4.1]: https://github.com/Swi7chb1ade/OutlookPSTExtractor/compare/v1.4.0...v1.4.1
[1.4.0]: https://github.com/Swi7chb1ade/OutlookPSTExtractor/compare/v1.3.0...v1.4.0
[1.3.0]: https://github.com/Swi7chb1ade/OutlookPSTExtractor/compare/v1.2.0...v1.3.0
[1.2.0]: https://github.com/Swi7chb1ade/OutlookPSTExtractor/compare/v1.1.0...v1.2.0
[1.1.0]: https://github.com/Swi7chb1ade/OutlookPSTExtractor/compare/Release...v1.1.0
[1.0.0]: https://github.com/Swi7chb1ade/OutlookPSTExtractor/releases/tag/Release
