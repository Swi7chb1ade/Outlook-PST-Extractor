<div align="center">

# 📧 Outlook PST Extractor

**Turn an Outlook `.pst` file into individual `.msg` emails, with your folder structure intact.**

[![Release](https://img.shields.io/github/v/release/Swi7chb1ade/Outlook-PST-Extractor?style=for-the-badge&display_name=tag&label=release&color=2ea44f)](https://github.com/Swi7chb1ade/Outlook-PST-Extractor/releases/latest)
[![.NET 10 LTS](https://img.shields.io/badge/.NET-10_LTS-512BD4?style=for-the-badge)](https://dotnet.microsoft.com/download/dotnet/10.0)
![Windows 11](https://img.shields.io/badge/Windows-11-0078D4?style=for-the-badge)
![Classic Outlook](https://img.shields.io/badge/Outlook-Classic-0f6cbd?style=for-the-badge)
[![License](https://img.shields.io/badge/license-Unlicense-blue?style=for-the-badge)](LICENSE)

[Features](#-features) • [Installation](#-installation) • [Usage](#-usage) • [Output](#-output) • [Limitations](#-limitations) • [Building](#-building-and-releasing)

</div>

---

## ✨ Features

| | Feature | What it does |
|:---:|---|---|
| 📨 | **Every email exported** | Saves each email as its own Unicode `.msg` file, named after its subject. |
| 📁 | **Folders preserved** | Recreates the PST's folders and subfolders on disk. |
| 🔢 | **Duplicate subjects** | Numbers emails that share a subject, so nothing is overwritten. |
| 🧹 | **Safe file names** | Replaces characters Windows doesn't allow and shortens long names. |
| 🩹 | **Keeps going** | Reports and skips an email or folder it can't read, then carries on. |
| 🔐 | **Password-protected PSTs** | Lets Outlook ask for the password. The app never sees it. |
| 🔌 | **Leaves Outlook as it was** | A PST you already had open in Outlook stays open afterwards. |

---

## 📦 Installation

**You'll need**

- Windows 11
- Classic Outlook for Windows, installed and set up
- [.NET 10 Runtime](https://dotnet.microsoft.com/download/dotnet/10.0)

**Then**

1. Download the zip from the [**latest release**](https://github.com/Swi7chb1ade/Outlook-PST-Extractor/releases/latest).
2. Extract it to a folder of your choice.

> [!IMPORTANT]
> The new Outlook for Windows won't work. It doesn't support the COM automation this app relies on.

---

## 🚀 Usage

Open a terminal in the extracted folder, then give the app your PST file and an output folder:

```powershell
.\PSTExporterApp.exe "C:\Mail\archive.pst" "C:\Exports\archive"
```

The output folder is created if it doesn't exist. Use `--help` to see the usage text.

> [!TIP]
> If the export seems stuck, Outlook may be asking for the PST's password. Look for the prompt behind your other windows.

<details>
<summary><b>Exit codes for scripts</b></summary>

<br>

| Code | Meaning |
|:---:|---|
| `0` | Everything was exported |
| `1` | The export couldn't start, or an error stopped it |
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
    └── Sent Items
        └── Re_ Budget.msg
```

| In the PST | On disk |
|---|---|
| **Folders and subfolders** | Matching folders |
| **Emails** | One `.msg` file each |
| **Emails with the same subject** | `Subject.msg`, `Subject (1).msg`, `Subject (2).msg` |
| **Emails with no subject** | `No Subject.msg` |
| **Calendar items, contacts, tasks and other items** | Skipped and counted in the summary |

---

## 📌 Limitations

- **Very deep folders.** These emails are exported, but some apps can't open files whose full path is longer than 259 characters. A short output folder such as `C:\Exports` helps.
- **Running it again makes a second copy.** Existing exports aren't overwritten; a new numbered folder is created beside them.
- **Large PSTs take time.** Speed depends on Outlook.

---

## 🔧 Building and releasing

You need the [.NET 10 SDK](https://dotnet.microsoft.com/download/dotnet/10.0).

```powershell
git clone https://github.com/Swi7chb1ade/Outlook-PST-Extractor.git
cd Outlook-PST-Extractor
dotnet run -- "C:\Mail\archive.pst" "C:\Exports\archive"
```

<details>
<summary><b>Publishing a release</b></summary>

<br>

1. Set `<Version>` in `PSTExporterApp.csproj`.
2. Add a matching section to [CHANGELOG.md](CHANGELOG.md).
3. Commit and push to `main`, then push a tag with the same version:

   ```powershell
   git tag v1.2.3
   git push origin v1.2.3
   ```

GitHub Actions builds the app, zips it and publishes the release with those notes. It stops if the tag, project version and changelog don't match.

</details>

---

## 🐛 Reporting a bug

Please [open an issue](https://github.com/Swi7chb1ade/Outlook-PST-Extractor/issues) and include:

- what you expected and what happened
- the error text and exit code
- your Outlook version

Please don't attach your PST or exported emails, as issues are public.

---

## 🤖 AI disclaimer

This app's code and documentation were written with the help of AI (Anthropic's Claude), directed by a human. It may contain mistakes, so please [report anything that looks wrong](https://github.com/Swi7chb1ade/Outlook-PST-Extractor/issues) and keep your original PST.

---

## 📜 License

**Free for anyone to use, change, share or sell.**

Released into the public domain under the [Unlicense](LICENSE).

---

<div align="center">

*Outlook PST Extractor is not affiliated with or endorsed by Microsoft.*

</div>
