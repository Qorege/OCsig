# OC Sig Installer

A standalone, portable Windows tool (`OCSigInstaller.exe`) for installing, previewing, and assigning email signatures in **Outlook Classic (2016, 2019, 2021, 2024, and Microsoft 365)**.

![OC Sig Installer](Screenshot.png)

## Features
- **Zero dependencies**: Single portable `.exe` built on `.NET Framework 4.x` (built into Windows 10/11). No installation or external DLLs required.
- **Full Outlook Classic version support (2016–latest)**: Automatically detects Office version (`16.0`+ and Click-to-Run / App Paths build version), custom or default signatures folder, and default Outlook profile.
- **Per-account signature assignment**: Lists all email accounts in any Outlook profile (Exchange / M365, IMAP/SMTP, POP3/SMTP), filters out Address Book and duplicate store entries, and lets you assign separate **New Messages** and **Replies / Forwards** signatures per account or in bulk.
- **Smart signature installer**: Drag-and-drop or browse an `.htm` / `.html` signature file. Copies any sibling `_files` image folder (rewriting relative links when renamed) and automatically generates matching `.txt` and `.rtf` files when not provided.
- **Built-in preview**: Preview both HTML and Plain Text versions of staged or installed signatures.
- **Roaming Signatures & Global Override controls**: Toggle `DisableRoamingSignatures` / `DisableRoamingSignaturesTemporaryToggle` for Outlook 2021 / 2024 / 365 so local per-account registry assignments stick reliably, and clear global `MailSettings` overrides if present.

## Usage

### GUI
Double-click `OCSigInstaller.exe`.
1. **Accounts & Assignments**: Pick an Outlook profile, set **New Messages** / **Replies / Forwards** signatures per account (or use **Quick Assign to All**), and click **Save Assignments**. Restart Outlook Classic for changes to take full effect.
2. **Install & Manage Signatures**: Drag-and-drop or browse an `.htm` / `.html` file, set the desired signature name, and click **Install Signature**. You can also preview, delete, or open the Outlook Signatures folder.

### CLI
`OCSigInstaller.exe` also supports non-interactive CLI commands:

```powershell
.\OCSigInstaller.exe --info
.\OCSigInstaller.exe --list-profiles
.\OCSigInstaller.exe --list-accounts [--profile <name>]
.\OCSigInstaller.exe --list-signatures [--dir <path>]
.\OCSigInstaller.exe --install <file.htm> [--name <SigName>] [--out-dir <dir>] [--no-autogen]
.\OCSigInstaller.exe --assign --email <email> [--profile <name>] [--new <SigName>] [--reply <SigName>]
.\OCSigInstaller.exe --assign-all [--profile <name>] [--new <SigName>] [--reply <SigName>]
.\OCSigInstaller.exe --disable-roaming <true|false>
.\OCSigInstaller.exe --help
```

> Pass `--new "(none)"` or `--reply "(none)"` to clear an account's signature assignment.

## Building from Source
Run `build.ps1` using Windows PowerShell:

```powershell
powershell -ExecutionPolicy Bypass -File .\build.ps1
```
