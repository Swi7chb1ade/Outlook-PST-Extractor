# Changelog

Each release on GitHub uses the matching section below as its release notes.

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

[1.1.0]: https://github.com/Swi7chb1ade/Outlook-PST-Extractor/compare/Release...v1.1.0
[1.0.0]: https://github.com/Swi7chb1ade/Outlook-PST-Extractor/releases/tag/Release
