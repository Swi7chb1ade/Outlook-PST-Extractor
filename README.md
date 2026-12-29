<div align="center">

# 📧 Outlook PST Extractor

**Turn an Outlook `.pst` file into separate email, contact and calendar files, with your folder structure intact.**

[![Release](https://img.shields.io/github/v/release/Swi7chb1ade/OutlookPSTExtractor?style=for-the-badge&display_name=tag&label=release&color=2ea44f)](https://github.com/Swi7chb1ade/OutlookPSTExtractor/releases/latest)
[![.NET 10 LTS](https://img.shields.io/badge/.NET-10_LTS-512BD4?style=for-the-badge)](https://dotnet.microsoft.com/download/dotnet/10.0)
![Windows 11](https://img.shields.io/badge/Windows-11-0078D4?style=for-the-badge)
![Classic Outlook](https://img.shields.io/badge/Outlook-Classic-0f6cbd?style=for-the-badge)
[![License](https://img.shields.io/badge/license-Unlicense-blue?style=for-the-badge)](LICENSE)

[Features](#-features) • [Installation](#-installation) • [Usage](#-usage) • [Output](#-output) • [Limitations](#-limitations) • [Building](#-building-and-releasing)

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/app-dark.png">
  <img src="docs/app-light.png" width="560" alt="The app with a password-protected PST and an output folder selected, ready to export">
</picture>

</div>

---

## ✨ Features

| | Feature | What it does |
|:---:|---|---|
| 🪟 | **Simple app** | Choose a PST, choose a folder, export. Follows your Windows light or dark mode. |
| 📊 | **Live progress** | Shows the percentage, items done and current folder while it exports. |
| 📨 | **Every email exported** | Saves each email as its own Unicode `.msg` file, named after its subject. |
| 👤 | **Contacts** | Saves each contact as a `.vcf` file. |
| 📅 | **Calendar and invites** | Saves calendar items as `.ics` files, including repeating events, and meeting invites as `.msg`. |
| 📁 | **Folders preserved** | Recreates the PST's folders and subfolders on disk. |
| 🔢 | **Duplicate names** | Numbers items that share a name, so nothing is overwritten. |
| 🧹 | **Safe file names** | Replaces characters Windows doesn't allow and shortens long names. |
| 🩹 | **Keeps going** | Reports and skips an email or folder it can't read, then carries on. |
| 🔐 | **Password-protected PSTs** | Detects a password as soon as you choose the file. Outlook then asks for it, and the app never sees it. |
| ⌨️ | **Command line too** | Includes a separate command-line version for scripts. |
| 🔌 | **Leaves Outlook as it was** | A PST you already had open in Outlook stays open afterwards. |

---

## 📦 Installation

**You'll need**

- Windows 11
- Classic Outlook for Windows, installed and set up

**Then**

1. Download one of these from the [**latest release**](https://github.com/Swi7chb1ade/OutlookPSTExtractor/releases/latest):

   | Download | Size | Needs .NET installed? |
   |---|---|---|
   | **`standalone`** (recommended) | About 90 MB | No |
   | **`needs-dotnet10`** | Under 1 MB | Yes, the [.NET 10 Desktop Runtime](https://dotnet.microsoft.com/download/dotnet/10.0) (x64) |

2. Extract the zip to a folder of your choice.

Both do exactly the same thing. If you're not sure, choose `standalone`.

> [!IMPORTANT]
> The new Outlook for Windows won't work. It doesn't support the COM automation this app relies on.

---

## 🚀 Usage

1. Open `OutlookPstExtractor.exe`.
2. Choose your PST file, or drop it onto the window.
3. Choose an output folder.
4. Choose what to export: emails, contacts, calendar and invites, or all of them.
5. Select **Export**.

If the PST has a password, Outlook asks for it when the export starts. You can cancel at any time; items already exported are kept.

> [!TIP]
> If the export seems stuck, Outlook may be asking for the PST's password. Look for the prompt behind your other windows.

### Command line

For scripts, use `PSTExporterApp.exe` from the same folder:

```powershell
.\PSTExporterApp.exe "C:\Mail\archive.pst" "C:\Exports\archive"
```

The output folder is created if it doesn't exist. Use `--help` to see the usage text.

Only emails are exported unless you add `--include`:

```powershell
.\PSTExporterApp.exe "C:\Mail\archive.pst" "C:\Exports\archive" --include emails,contacts,calendar
```

`--include all` does the same.

Press Ctrl+C to cancel. If PowerShell is piping or saving the output, it ends the program at once, so the PST may stay open in Outlook and you can close it there yourself. The same can happen if you close the console window while Outlook is busy.

<details>
<summary><b>Exit codes for scripts</b></summary>

<br>

| Code | Meaning |
|:---:|---|
| `0` | Everything was exported |
| `1` | The export couldn't start, or an error stopped it, or you cancelled |
| `2` | The export finished, but some items or folders failed; the errors are listed in the output |

</details>

---

## 📂 Output

```text
C:\Exports\archive
└── Archive
    ├── Inbox
    │   ├── Quarterly Update.msg
    │   ├── Quarterly Update (1).msg
    │   └── Projects
    │       └── Kick-off notes.msg
    ├── Sent Items
    │   └── Re_ Budget.msg
    ├── Calendar
    │   └── 2026-03-09 Project kick-off.ics
    └── Contacts
        └── Ann Lee.vcf
```

| In the PST | On disk |
|---|---|
| **Folders and subfolders** | Matching folders |
| **Emails** | One `.msg` file each |
| **Emails with the same subject** | `Subject.msg`, `Subject (1).msg`, `Subject (2).msg` |
| **Emails with no subject** | `No Subject.msg` |
| **Contacts** | One `.vcf` file each, named after the person or company |
| **Contact groups** | One `.msg` file each, as `.vcf` has no widely supported way to hold a group |
| **Calendar items** | One `.ics` file each, named with the start date and subject |
| **Repeating events** | One `.ics` file for the whole series |
| **Contacts and calendar items with attachments** | A `.msg` copy as well, if `.vcf` or `.ics` can't hold the attachment |
| **Meeting invites, replies, cancellations and sharing invites** | One `.msg` file each |
| **Tasks, notes, delivery reports and other items** | Skipped and counted in the summary |

---

## 📌 Limitations

- **Very deep folders.** These emails are exported, but some apps can't open files whose full path is longer than 259 characters. A short output folder such as `C:\Exports` helps.
- **Leave the PST alone while it exports.** Moving or deleting its emails in Outlook during an export can cause others to be missed. The app warns you if a folder changed.
- **Accented and non-Latin names in contacts.** Outlook chooses the text encoding of `.vcf` files, and some apps may show these names wrongly when you import them.
- **Running it again makes a second copy.** Existing exports aren't overwritten; a new numbered folder is created beside them.
- **Large PSTs take time.** Speed depends on Outlook. The app stops the PC going to sleep by itself during an export, but a laptop can still sleep on battery or with its lid closed, which pauses the export until it wakes.

---

## 🔧 Building and releasing

You need the [.NET 10 SDK](https://dotnet.microsoft.com/download/dotnet/10.0).

```powershell
git clone https://github.com/Swi7chb1ade/OutlookPSTExtractor.git
cd OutlookPSTExtractor
dotnet run --project src/Gui
```

<details>
<summary><b>Publishing a release</b></summary>

<br>

1. Set `<Version>` in `Directory.Build.props`.
2. Add a matching section to [CHANGELOG.md](CHANGELOG.md).
3. Commit and push to `main`, then push a tag with the same version:

   ```powershell
   git tag v1.2.3
   git push origin v1.2.3
   ```

GitHub Actions builds both versions, zips them and publishes the release with those notes. It stops if the tag, project version and changelog don't match.

</details>

---

## 🐛 Reporting a bug

Please [open an issue](https://github.com/Swi7chb1ade/OutlookPSTExtractor/issues) and include:

- what you expected and what happened
- the error text and exit code
- your Outlook version

Please don't attach your PST or exported emails, as issues are public.

---

## 🤖 AI disclaimer

This app's code and documentation were written with the help of AI (Anthropic's Claude), directed by a human. It may contain mistakes, so please [report anything that looks wrong](https://github.com/Swi7chb1ade/OutlookPSTExtractor/issues) and keep your original PST.

---

## 📜 License

**Free for anyone to use, change, share or sell.**

Released into the public domain under the [Unlicense](LICENSE).

---

<div align="center">

*Outlook PST Extractor is not affiliated with or endorsed by Microsoft.*

</div>
