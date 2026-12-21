# 🫏 MailMule – Outlook → MailCraft Migrationsassistent

Liest die Konten eines klassischen Outlook-Profils aus (nur lesend) und legt die angehakten
Konten in MailCraft an – ohne Passwörter. MailCraft fragt das Passwort beim nächsten Start selbst ab.

Eine einzelne PowerShell-Datei mit WinForms-Fenster. Läuft mit dem Windows PowerShell 5.1, das in
Windows steckt; keine Adminrechte, keine Zusatzpakete. Oberfläche auf Deutsch und Englisch.

*English: [README.md](README.md)*

## Start

Doppelklick auf `Start.cmd`, oder:

```
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\MailCraft-OutlookMigration.ps1
```

Die Sprache richtet sich nach Windows. Umschalten oben rechts, oder mit `-Language de` /
`-Language en` festlegen.

## Ablauf

1. **Outlook-Konten einlesen.** Liest das gewählte Profil. Outlook darf dabei laufen.
   Die Spalte „Schon in MailCraft?“ zeigt `Nein` oder `Ja – IMAP <Server>` / `Ja – JMAP` usw.
   Verglichen wird die Mailadresse, unabhängig vom Protokoll.
2. **Tabelle prüfen und korrigieren.** Alle Felder außer Typ, Status und Profil sind bearbeitbar.
   Rot = Fehler, gelb = Hinweis (z. B. vermuteter Wert), grau = wird nicht angelegt.
3. **Konten anhaken.** Von Hand, oder über „Alle gültigen IMAP-Konten auswählen“.
4. **Mailcow/SOGo für Auswahl…** (optional) setzt für die angehakten Konten den Stammordner
   `INBOX` und auf Wunsch die CalDAV/CardDAV-Adresse.
5. **Prüfen / Vorschau** zeigt im Protokoll, was angelegt, übersprungen oder abgelehnt würde.
6. **MailCraft vollständig beenden** (File › Exit – Fenster schließen reicht nicht).
7. **In MailCraft übernehmen**, Rückfrage bestätigen.
8. MailCraft starten und je Konto das Passwort eingeben.

## Sicherheit

- Aus der Registry werden nur die Werte der Liste `$script:AllowedValues` gelesen. Passwörter,
  Tokens und EntryIDs stehen nicht darauf.
- Es wird nie ein Passwort übergeben, gespeichert oder protokolliert.
- Konten entstehen ausschließlich über `mailcraft-cli.exe run account.add`. `accounts.json` wird
  nur gelesen.
- Bestehende MailCraft-Konten werden nicht verändert; schon vorhandene Adressen werden übersprungen.
- Unverschlüsselte Verbindungen (`none`) werden nicht übernommen.
- Läuft MailCraft, wird der Import verweigert.
- Vor dem ersten neuen Konto wird die Kontenliste gesichert.

Sicherungen und Protokoll liegen unter `%LOCALAPPDATA%\MailCraft-OutlookMigration\`.
Rückgängig machen: Konto in MailCraft unter File › Accounts entfernen.

Feld-Zuordnung, Tests und Einschränkungen stehen in der englischen [README.md](README.md).
