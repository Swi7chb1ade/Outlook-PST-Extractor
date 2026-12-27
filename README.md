# Outlook PST Extractor

[![Latest release](https://img.shields.io/github/v/release/Swi7chb1ade/Outlook-PST-Extractor?display_name=release)](https://github.com/Swi7chb1ade/Outlook-PST-Extractor/releases/latest)
[![.NET 10 LTS](https://img.shields.io/badge/.NET-10_LTS-512BD4?logo=dotnet&logoColor=white)](https://dotnet.microsoft.com/download/dotnet/10.0)
![Windows](https://img.shields.io/badge/platform-Windows-0078D4)
[![License: Unlicense](https://img.shields.io/badge/license-Unlicense-blue)](LICENSE)

Export every email in an Outlook `.pst` file to individual `.msg` files, with the original folder structure intact.

```powershell
.\PSTExporterApp.exe "C:\Mail\archive.pst" "C:\Exports\archive"
```

```text
C:\Exports\archive
└── Archive
    ├── Inbox
    │   ├── Quarterly Update.msg
    │   ├── Quarterly Update (1).msg
    │   └── Projects
    │       └── Kick-off notes.msg
    └── Sent Items
        └── Re_ Budget.msg
```

## Requirements

- Windows 11
- Classic Outlook for Windows, installed and set up. The new Outlook does not support the COM automation this app uses.
- [.NET 10 Runtime](https://dotnet.microsoft.com/download/dotnet/10.0)

## Get started

1. Download the zip from the [latest release](https://github.com/Swi7chb1ade/Outlook-PST-Extractor/releases/latest) and extract it.
2. Open a terminal in the extracted folder.
3. Run the app with the PST file and an output folder:

   ```powershell
   .\PSTExporterApp.exe <path-to-pst> <output-folder>
   ```

The output folder is created if it doesn't exist. Use `--help` to see usage.

| Exit code | Meaning |
| --- | --- |
| `0` | Everything was exported |
| `1` | The export could not start or was stopped by an error |
| `2` | The export finished, but some items or folders failed; the errors are listed in the output |

### Password-protected PSTs

Outlook shows its own password prompt when it opens the file. If the export seems stuck, look for the prompt behind other windows. The app never sees the password and doesn't accept one on the command line.

## What gets exported

| In the PST | In the output |
| --- | --- |
| Folders and subfolders | Matching folders |
| Emails | One Unicode `.msg` file each, named after the subject |
| Emails with the same subject | Numbered: `Subject.msg`, `Subject (1).msg` |
| Emails with no subject | `No Subject.msg` |
| Calendar items, contacts, tasks and other non-mail items | Skipped and counted in the summary |

Characters that Windows doesn't allow in file names become `_`, and long names are shortened. An item that can't be read is reported and skipped, and the export carries on.

## Known limitations

- **Very deep folders can produce long paths.** These emails are still exported, but some apps can't open files whose full path is longer than 259 characters. A short output folder such as `C:\Exports` helps.
- **Running again makes a second copy.** Existing exports aren't overwritten; a new numbered folder is created beside them.
- **Large PSTs take time.** Speed depends on Outlook.

## Build from source

You need the [.NET 10 SDK](https://dotnet.microsoft.com/download/dotnet/10.0).

```powershell
git clone https://github.com/Swi7chb1ade/Outlook-PST-Extractor.git
cd Outlook-PST-Extractor
dotnet run -- "C:\Mail\archive.pst" "C:\Exports\archive"
```

## Publish a release

1. Set `<Version>` in `PSTExporterApp.csproj`.
2. Add a matching section to [CHANGELOG.md](CHANGELOG.md).
3. Commit, then push a tag with the same version:

   ```powershell
   git tag v1.1.0
   git push origin v1.1.0
   ```

GitHub Actions builds the app, zips it and publishes the release with those notes. It stops if the tag, project version and changelog don't match.

## License

Released into the public domain under the [Unlicense](LICENSE).
