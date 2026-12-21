# Outlook → MailCraft Migration Assistant

Reads the accounts of a classic Outlook profile (read-only) and adds the ones you tick to
MailCraft – without passwords. MailCraft asks for each password itself the next time it starts.

A single PowerShell file with a WinForms window. Runs on the Windows PowerShell 5.1 that ships with
Windows; no admin rights, no extra packages. English and German interface.

*Deutsche Anleitung: [README.de.md](README.de.md)*

![The assistant with example accounts](docs/screenshot.png)

This is an independent community tool and not part of MailCraft itself.

## Start

Double-click `Start.cmd`, or:

```
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\MailCraft-OutlookMigration.ps1
```

Add `-Demo` to look at the window with made-up example accounts: nothing is read and the import
button is disabled.

The language follows Windows (German on a German system, English otherwise). Switch it in the top
right corner, or force it with `-Language en` / `-Language de`.

## Steps

1. **Read Outlook accounts.** Reads the chosen profile. Outlook may be running.
   The column "Already in MailCraft?" shows `No`, or `Yes – IMAP <server>` / `Yes – JMAP` and so on.
   The match is on the email address, whatever the protocol.
2. **Check and correct the table.** Every field except type, status and profile can be edited.
   Red = error, yellow = note (for example a guessed value), grey = will not be added.
3. **Tick the accounts.** By hand, or with "Select all valid IMAP accounts".
4. **Mailcow/SOGo for selection…** (optional) sets the root folder `INBOX` for the ticked accounts
   and, if you want, the CalDAV/CardDAV address.
5. **Check / preview** lists in the log what would be added, skipped or rejected.
6. **Quit MailCraft completely** (File › Exit – closing the window is not enough).
7. **Add to MailCraft**, confirm the question.
8. Start MailCraft and enter the password for each account.

## What is carried over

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

`deferSignIn` is always `true`.

## Safety

- Only the registry values in `$script:AllowedValues` are read. Passwords, tokens and entry IDs are
  not on that list.
- No password is ever passed on, stored or logged.
- Accounts are created only through `mailcraft-cli.exe run account.add`. `accounts.json` is only
  read (duplicate check and result check).
- Existing MailCraft accounts are not changed. An address MailCraft already has is skipped,
  whatever protocol it uses there.
- Unencrypted connections (`none`) are not carried over; set them to `tls` or `starttls` in the
  table by hand.
- While MailCraft is running the import is refused.
- The account list is backed up before the first new account.

Backups and the log are in `%LOCALAPPDATA%\MailCraft-OutlookMigration\` (`backups\`, `logs\`).
To undo: remove the account in MailCraft under File › Accounts.

## Tests

```
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tests\Run-Tests.ps1
```

77 checks, no Pester needed. The import tests work in a fresh folder under `%TEMP%` with
`example.invalid` accounts and remove it afterwards; the real Outlook registry and the real
MailCraft data folder are not written to.

Checked with MailCraft 0.46.0, Outlook 16.0 (classic), Windows PowerShell 5.1.26100.

## Limits

- **Only IMAP is added automatically.** Exchange, ActiveSync (EAS) and POP3 are shown but not
  carried over – set those up in MailCraft by hand.
- **Security derived from the port** (when Outlook stored nothing about it) and a missing SMTP
  port (taken as 25) are marked as a guess and should be checked.
- **Outlook does not know DAV addresses.** They come from the Mailcow dialog or are typed in.
  "Derive from the IMAP server" is a guess.
- **Outlook's "Display Name"** is often just the address; change the sender name in the table if
  needed.
- **No COM access** to a running Outlook; only the registry is read.
- If the CLI hangs for more than 180 seconds the assistant reports it and leaves the process
  running rather than stopping it in the middle of a write.
- The script must stay UTF-8 **with BOM**, otherwise PowerShell 5.1 misreads non-ASCII text.

## License

MIT, see [LICENSE](LICENSE).
