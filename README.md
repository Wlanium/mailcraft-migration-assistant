<p align="center"><img src="docs/mailmule.png" alt="MailMule" width="220"></p>

# 🫏 MailMule

> *Carries your mail accounts over the mountain. Stubbornly refuses to carry your passwords.*

**MailMule** moves the accounts of a classic Outlook profile into MailCraft: servers, ports,
encryption, user names and root folders. You tick the accounts, the mule does the walking, and
MailCraft asks for each password itself.

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
![PowerShell 5.1](https://img.shields.io/badge/PowerShell-5.1-blue.svg)
![Windows](https://img.shields.io/badge/Windows-10%20%7C%2011-0078D6.svg)
![Tests](https://img.shields.io/badge/tests-77%20passing-brightgreen.svg)

*Deutsche Anleitung: [README.de.md](README.de.md)*

This is an independent community tool and not part of MailCraft itself.

## 🚨 The Problem

Switching mail clients means typing every account again: IMAP server, port, TLS or STARTTLS, SMTP
server, port, user name, root folder. With 13 accounts that is about a hundred fields, and one
wrong port costs you an evening.

Outlook already knows all of it. **MailMule reads it and hands it to MailCraft.**

## 🎯 Features

- **🔍 Reads Outlook, read-only**: finds your profiles and every account in them
- **📋 Editable table**: check and correct every setting before anything is added
- **🚦 Colour-coded status**: red = error, yellow = worth a look, grey = will not be added
- **♻️ Duplicate detection**: accounts MailCraft already has are marked and skipped
- **🔐 No passwords, ever**: none read, stored, logged or passed on
- **🐄 Mailcow/SOGo helper**: sets the root folder and CalDAV/CardDAV addresses in one go
- **👀 Preview**: see what would be added, skipped or rejected before you confirm
- **💾 Automatic backup** of MailCraft's account list before the first new account
- **🌍 English and German** interface, switchable while it runs
- **📦 Nothing to install**: one PowerShell file, no admin rights, no extra packages

## 📸 What it looks like

![MailMule with example accounts](docs/screenshot.png)

The preview in the log:

```
Profile "Outlook" read: 9 accounts, 7 of them IMAP. 2 are already in MailCraft.
4 valid IMAP accounts selected.
Preview: 4 selected → 4 will be added (1 with a note), 0 skipped, 0 not importable.
  anna@example.com                   OK
  office@example.com                 OK
  anna@example.org                   OK
  archive@example.com                OK - check: SMTP security is only a guess
```

## 🚀 Usage

Download or clone the repository, then double-click `Start.cmd`, or:

```
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\MailCraft-OutlookMigration.ps1
```

| Option | What it does |
|---|---|
| `-Demo` | Shows made-up example accounts. Nothing is read, the import button is disabled. |
| `-Language en` / `-Language de` | Forces a language. Default: German on a German Windows, English otherwise. |

### Step by step

1. **Read Outlook accounts.** Outlook may be running.
2. **Check the table.** Every field except type, status and profile can be edited.
3. **Tick the accounts**, by hand or with "Select all valid IMAP accounts".
4. **Mailcow/SOGo for selection…** (optional) sets the root folder `INBOX` and, if you want, the
   CalDAV/CardDAV address.
5. **Check / preview** lists what would happen.
6. **Quit MailCraft completely** (File › Exit – closing the window is not enough).
7. **Add to MailCraft** and confirm.
8. Start MailCraft and enter the password for each account.

## 🔧 What gets carried over

| Outlook | MailCraft (`account.add`) |
|---|---|
| `Email`, `Display Name` | `email`, `name` |
| `IMAP User` | `username` |
| `IMAP Server`, `IMAP Port` (missing = 143) | `imapHost`, `imapPort` |
| `IMAP Use SSL` 1 / 2 | `imapSecurity: tls` / `starttls` |
| `SMTP Server`, `SMTP Port` | `smtpHost`, `smtpPort` |
| `SMTP Secure Connection` 1 / 2 | `smtpSecurity: tls` / `starttls` |
| `SMTP User` (if different) | `smtpUsername` |
| `SMTP Use Auth` = 0 | `smtpSignIn: none` |
| `IMAP Folder Path` | `rootFolder` |
| – (by hand or the Mailcow dialog) | `caldav`, `carddav` |

`deferSignIn` is always `true`, so MailCraft asks for the password on its next start.

## 🔐 Safety

- Only the registry values in `$script:AllowedValues` are read. Passwords, tokens and entry IDs are
  not on that list.
- Accounts are created only through `mailcraft-cli.exe run account.add`. `accounts.json` is only
  read (duplicate check and result check).
- Existing MailCraft accounts are never changed. An address MailCraft already has is skipped,
  whatever protocol it uses there.
- Unencrypted connections (`none`) are not carried over; set them to `tls` or `starttls` in the
  table by hand.
- While MailCraft is running the import is refused.

Backups and the log are in `%LOCALAPPDATA%\MailCraft-OutlookMigration\` (`backups\`, `logs\`).
To undo: remove the account in MailCraft under File › Accounts.

## 💡 Limits

- **Only IMAP is added automatically.** Exchange, ActiveSync (EAS) and POP3 are shown but not
  carried over – set those up in MailCraft by hand.
- **Classic Outlook on Windows only.** No COM access; only the registry is read.
- **Security derived from the port** (when Outlook stored nothing about it) and a missing SMTP
  port (taken as 25) are marked as a guess and should be checked.
- **Outlook does not know DAV addresses.** They come from the Mailcow dialog or are typed in.
  "Derive from the IMAP server" is a guess.
- **Outlook's "Display Name"** is often just the address; change the sender name in the table if
  needed.

## 🐛 Troubleshooting

### "MailCraft is running"
The CLI needs MailCraft's data folder to itself. Quit MailCraft with File › Exit; closing the
window leaves it running in the background.

### An account is red
The status column says which field is missing or wrong. Fix it in the table; the row changes
colour as soon as it is valid.

### An account is grey
Either MailCraft already has that address, or it is Exchange, ActiveSync or POP3.

### The CLI does not answer
After 180 seconds MailMule reports it and leaves the process running rather than stopping it in
the middle of a write. Check MailCraft's account list before trying again.

### Umlauts look broken after editing the script
The script must stay UTF-8 **with BOM**, otherwise PowerShell 5.1 misreads non-ASCII text.

## 🧪 Tests

```
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tests\Run-Tests.ps1
```

77 checks, no Pester needed. The import tests work in a fresh folder under `%TEMP%` with
`example.invalid` accounts and remove it afterwards; the real Outlook registry and the real
MailCraft data folder are not written to.

Checked with MailCraft 0.46.0, Outlook 16.0 (classic), Windows PowerShell 5.1.26100.

## 🗺️ Roadmap

- Thunderbird as a second source
- A portable build

## 🤝 Contributing

Bug reports, ideas and pull requests are welcome. Especially useful: what your Outlook stores for
account types or settings the mule has not seen yet.

## 🙏 Acknowledgments

- The MailCraft project, for a mail client with a CLI clean enough to build on

## ⚠️ Disclaimer

MailMule adds accounts to your MailCraft installation. Use the preview first and keep the backup
it writes. **Use at your own risk.**

## 📄 License

MIT, see [LICENSE](LICENSE).

---

**Mule won't move?** 🫏 [Open an issue](../../issues).
