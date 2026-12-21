#requires -Version 5.1
<#
.SYNOPSIS
  Outlook -> MailCraft migration assistant: reads the accounts of a classic Outlook profile
  (read-only) and adds the selected IMAP accounts to MailCraft without passwords.

.DESCRIPTION
  Start the GUI:    powershell.exe -STA -ExecutionPolicy Bypass -File .\MailCraft-OutlookMigration.ps1
  Functions only:   . .\MailCraft-OutlookMigration.ps1 -NoGui      (for tests)

  Only the registry values listed in $script:AllowedValues are ever read. Passwords, tokens and
  entry IDs are never read. Accounts are created through the official engine command
  "account.add" with deferSignIn=true; MailCraft asks for the password itself afterwards.

.NOTES
  This file must stay UTF-8 WITH BOM, otherwise Windows PowerShell 5.1 misreads non-ASCII text.
#>
[CmdletBinding()]
param(
    [switch]$NoGui,
    # 'en' or 'de'. Default: German on a German Windows, English everywhere else.
    [ValidateSet('', 'en', 'de')][string]$Language = '',
    # Show made-up example accounts instead of reading Outlook and MailCraft (for screenshots and
    # for trying out the window). Nothing is read and the import button is disabled.
    [switch]$Demo,
    # Build the GUI, read Outlook, save a picture of the window to -SmokeShot, close again.
    [switch]$SmokeTest,
    [string]$SmokeShot
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$script:AppName      = 'MailCraft-OutlookMigration'
$script:AppVersion   = '1.4.0'
$script:WorkDir      = Join-Path $env:LOCALAPPDATA $script:AppName
$script:AccountsGuid = '9375CFF0413111d3B88A00104B2A6676'

# The only registry values that are ever read. Deliberately no "... Password" values.
$script:AllowedValues = @(
    'Account Name', 'Display Name', 'Email', 'Service Name',
    'IMAP Server', 'IMAP User', 'IMAP User Name', 'IMAP Port', 'IMAP Use SSL', 'IMAP Secure Connection',
    'IMAP Folder Path', 'IMAP Root Folder', 'IMAP Root Folder Path', 'Root Folder',
    'SMTP Server', 'SMTP User', 'SMTP User Name', 'SMTP Port', 'SMTP Use SSL', 'SMTP Secure Connection',
    'SMTP Use Auth', 'SMTP Auth Method',
    'POP3 Server', 'POP3 User', 'POP3 Port',
    'EAS Server URL', 'EAS User'
)

$script:SecurityValues = @('tls', 'starttls', 'none')

# ---------------------------------------------------------------------------------------------
# Texts (English and German). "\n" in a text becomes a line break. No typographic quotes here:
# PowerShell treats them as string delimiters.
# ---------------------------------------------------------------------------------------------

$script:Strings = @{
    en = @{
        'title'            = 'MailMule {0} - Outlook → MailCraft migration assistant'
        'lbl.profile'      = 'Outlook profile:'
        'lbl.cli'          = 'mailcraft-cli.exe:'
        'lbl.data'         = 'MailCraft data folder:'
        'lbl.lang'         = 'Language:'
        'btn.read'         = 'Read Outlook accounts'
        'btn.browse'       = 'Browse…'
        'btn.all'          = 'Select all valid IMAP accounts'
        'btn.none'         = 'Clear selection'
        'btn.add'          = 'Add manually'
        'btn.mailcow'      = 'Mailcow/SOGo for selection…'
        'btn.check'        = 'Check / preview'
        'btn.export'       = 'Export configuration…'
        'btn.import'       = 'Add to MailCraft'
        'col.Import'       = 'Import'
        'col.Email'        = 'Email'
        'col.InMailCraft'  = 'Already in MailCraft?'
        'col.Type'         = 'Type'
        'col.Status'       = 'Status'
        'col.Name'         = 'Display name'
        'col.Username'     = 'User name'
        'col.ImapHost'     = 'IMAP server'
        'col.ImapPort'     = 'IMAP port'
        'col.ImapSecurity' = 'IMAP security'
        'col.SmtpHost'     = 'SMTP server'
        'col.SmtpPort'     = 'SMTP port'
        'col.SmtpSecurity' = 'SMTP security'
        'col.SmtpUsername' = 'SMTP user'
        'col.SmtpSignIn'   = 'SMTP sign-in'
        'col.RootFolder'   = 'Root folder'
        'col.CalDav'       = 'CalDAV'
        'col.CardDav'      = 'CardDAV'
        'col.Profile'      = 'Outlook profile'
        'yes'              = 'Yes – {0}'
        'no'               = 'No'
        'how.present'      = 'present'
        'manual'           = '(manual)'
        'st.ok'            = 'OK'
        'st.exists'        = 'Already in MailCraft - will be skipped'
        'st.unsupported'   = 'Not automatic: {0} - set it up in MailCraft by hand'
        'st.error'         = 'Error: {0}'
        'st.warn'          = 'OK - check: {0}'
        'e.type'           = 'Type "{0}" is not migrated automatically - set it up in MailCraft by hand'
        'e.email'          = 'Email address is missing or invalid'
        'e.host.missing'   = '{0} server is missing'
        'e.host.invalid'   = '{0} server "{1}" is not a valid host name'
        'e.port.missing'   = '{0} port is missing'
        'e.port.invalid'   = '{0} port "{1}" is invalid'
        'e.sec.missing'    = '{0} security is missing'
        'e.sec.unknown'    = '{0} security "{1}" is unknown (tls, starttls)'
        'e.sec.none'       = '{0} is unencrypted - change it to tls or starttls'
        'e.signin'         = 'SMTP sign-in "{0}" is unknown'
        'e.dav'            = '{0} address must be an https:// URL'
        'w.nouser'         = 'no user name (MailCraft uses the address)'
        'w.noauth'         = 'SMTP without sign-in (as set in Outlook)'
        'w.guess'          = '{0} is only a guess'
        'g.ImapSecurity'   = 'IMAP security'
        'g.SmtpSecurity'   = 'SMTP security'
        'g.SmtpPort'       = 'SMTP port'
        'g.CalDav'         = 'CalDAV'
        'g.CardDav'        = 'CardDAV'
        'x.cli'            = 'mailcraft-cli.exe not found: {0}'
        'x.data'           = 'MailCraft data folder not found: {0}'
        'x.running'        = 'MailCraft is still running. Quit it completely with File > Exit and try again.'
        'x.timeout'        = 'Timed out after {0} s (process {1} is still running)'
        'd.exists'         = 'already in MailCraft'
        'd.root'           = 'Note: the root folder in MailCraft is "{0}" instead of "{1}"'
        'd.fail'           = 'Exit code {0}, in the account list: {1}x. {2}'
        'log.backup'       = 'Backup of the account list: {0}'
        'result.imported'  = 'added'
        'result.skipped'   = 'skipped'
        'result.invalid'   = 'not importable'
        'result.error'     = 'error'
        'm.ready'          = 'Ready. Outlook profiles: {0}. Nothing is changed until "Add to MailCraft" is confirmed.'
        'm.nocli'          = 'mailcraft-cli.exe not found - please select it above.'
        'm.noprofile'      = 'No Outlook profile found.'
        'm.read'           = 'Profile "{0}" read: {1} accounts, {2} of them IMAP. {3} are already in MailCraft. {4} entries without a mail account (address book, data file) left out.'
        'm.unreadable'     = 'MailCraft account list is not readable: {0}'
        'm.selected'       = '{0} valid IMAP accounts selected.'
        'm.preview'        = 'Preview: {0} selected → {1} will be added ({2} with a note), {3} skipped, {4} not importable.'
        'm.dupsel'         = 'Address appears twice in the selection - only the first account is added'
        'm.mailcow'        = 'Mailcow/SOGo settings applied to {0} selected accounts.'
        'm.exported'       = '{0} accounts exported to {1} (no passwords).'
        'm.cancelled'      = 'Cancelled.'
        'm.done'           = 'Done: {0} added, {1} errors, {2} not added. Log and backup: {3}'
        'm.abort'          = 'Aborted: {0}'
        'b.mailcow.title'  = 'Mailcow/SOGo'
        'b.mailcow.none'   = 'First tick the Mailcow accounts in the "Import" column.'
        'dlg.title'        = 'Mailcow/SOGo for {0} selected accounts'
        'dlg.root'         = 'Set the IMAP root folder to INBOX'
        'dlg.nodav'        = 'Leave CalDAV/CardDAV unchanged'
        'dlg.one'          = 'One DAV address for all selected accounts:'
        'dlg.host'         = 'Derive per account from the IMAP server: https://<IMAP server>/SOGo/dav/'
        'dlg.hint'         = 'Derived addresses are marked as a guess - check them against SOGo.'
        'dlg.apply'        = 'Apply'
        'dlg.cancel'       = 'Cancel'
        'b.dav.invalid'    = 'The DAV address must be a complete https:// URL. Nothing was changed.'
        'b.export.title'   = 'Export'
        'b.export.none'    = 'No account is selected.'
        'b.data.pick'      = 'Choose the MailCraft data folder'
        'b.import.nothing' = 'None of the selected accounts can be added. Details are in the log below.'
        'b.import.nocli'   = 'mailcraft-cli.exe was not found:\n{0}'
        'b.import.nodata'  = 'The MailCraft data folder does not exist:\n{0}'
        'b.running.title'  = 'MailCraft is running'
        'b.running.text'   = 'MailCraft is still running.\n\nQuit it completely with File › Exit (closing the window is not enough), then click "Add to MailCraft" again.'
        'b.import.confirm' = '{0} accounts will now be added to MailCraft.\n\nTarget: {1}\n\nNo passwords are transferred and no existing accounts are changed. MailCraft asks for the passwords itself the next time it starts.\n\nContinue?'
        'b.import.done'    = '{0} accounts added, {1} errors.\n\nNow start MailCraft and enter the password for each account.'
    }
    de = @{
        'title'            = 'MailMule {0} - Outlook → MailCraft Migrationsassistent'
        'lbl.profile'      = 'Outlook-Profil:'
        'lbl.cli'          = 'mailcraft-cli.exe:'
        'lbl.data'         = 'MailCraft-Datenordner:'
        'lbl.lang'         = 'Sprache:'
        'btn.read'         = 'Outlook-Konten einlesen'
        'btn.browse'       = 'Wählen…'
        'btn.all'          = 'Alle gültigen IMAP-Konten auswählen'
        'btn.none'         = 'Auswahl aufheben'
        'btn.add'          = 'Manuell hinzufügen'
        'btn.mailcow'      = 'Mailcow/SOGo für Auswahl…'
        'btn.check'        = 'Prüfen / Vorschau'
        'btn.export'       = 'Konfiguration exportieren…'
        'btn.import'       = 'In MailCraft übernehmen'
        'col.Import'       = 'Importieren'
        'col.Email'        = 'E-Mail'
        'col.InMailCraft'  = 'Schon in MailCraft?'
        'col.Type'         = 'Typ'
        'col.Status'       = 'Status'
        'col.Name'         = 'Anzeigename'
        'col.Username'     = 'Benutzername'
        'col.ImapHost'     = 'IMAP-Server'
        'col.ImapPort'     = 'IMAP-Port'
        'col.ImapSecurity' = 'IMAP-Sicherheit'
        'col.SmtpHost'     = 'SMTP-Server'
        'col.SmtpPort'     = 'SMTP-Port'
        'col.SmtpSecurity' = 'SMTP-Sicherheit'
        'col.SmtpUsername' = 'SMTP-Benutzer'
        'col.SmtpSignIn'   = 'SMTP-Anmeldung'
        'col.RootFolder'   = 'Stammordner'
        'col.CalDav'       = 'CalDAV'
        'col.CardDav'      = 'CardDAV'
        'col.Profile'      = 'Outlook-Profil'
        'yes'              = 'Ja – {0}'
        'no'               = 'Nein'
        'how.present'      = 'vorhanden'
        'manual'           = '(manuell)'
        'st.ok'            = 'OK'
        'st.exists'        = 'Schon in MailCraft vorhanden - wird übersprungen'
        'st.unsupported'   = 'Nicht automatisch: {0} - manuell in MailCraft einrichten'
        'st.error'         = 'Fehler: {0}'
        'st.warn'          = 'OK - prüfen: {0}'
        'e.type'           = 'Typ »{0}« wird nicht automatisch übernommen - in MailCraft manuell einrichten'
        'e.email'          = 'E-Mail-Adresse fehlt oder ist ungültig'
        'e.host.missing'   = '{0}-Server fehlt'
        'e.host.invalid'   = '{0}-Server »{1}« ist kein gültiger Hostname'
        'e.port.missing'   = '{0}-Port fehlt'
        'e.port.invalid'   = '{0}-Port »{1}« ist ungültig'
        'e.sec.missing'    = '{0}-Sicherheit fehlt'
        'e.sec.unknown'    = '{0}-Sicherheit »{1}« ist unbekannt (tls, starttls)'
        'e.sec.none'       = '{0} ist unverschlüsselt - bitte auf tls oder starttls korrigieren'
        'e.signin'         = 'SMTP-Anmeldung »{0}« ist unbekannt'
        'e.dav'            = '{0}-Adresse muss eine https://-URL sein'
        'w.nouser'         = 'kein Benutzername (MailCraft nimmt die Adresse)'
        'w.noauth'         = 'SMTP ohne Anmeldung (so in Outlook eingestellt)'
        'w.guess'          = '{0} ist nur vermutet'
        'g.ImapSecurity'   = 'IMAP-Sicherheit'
        'g.SmtpSecurity'   = 'SMTP-Sicherheit'
        'g.SmtpPort'       = 'SMTP-Port'
        'g.CalDav'         = 'CalDAV'
        'g.CardDav'        = 'CardDAV'
        'x.cli'            = 'mailcraft-cli.exe nicht gefunden: {0}'
        'x.data'           = 'MailCraft-Datenordner nicht gefunden: {0}'
        'x.running'        = 'MailCraft läuft noch. Bitte in MailCraft über File > Exit vollständig beenden und erneut versuchen.'
        'x.timeout'        = 'Zeitüberschreitung nach {0} s (Prozess {1} läuft noch)'
        'd.exists'         = 'schon in MailCraft vorhanden'
        'd.root'           = 'Achtung: Stammordner in MailCraft ist »{0}« statt »{1}«'
        'd.fail'           = 'Exitcode {0}, in der Kontenliste: {1}x. {2}'
        'log.backup'       = 'Sicherung der Kontenliste: {0}'
        'result.imported'  = 'angelegt'
        'result.skipped'   = 'übersprungen'
        'result.invalid'   = 'nicht importierbar'
        'result.error'     = 'Fehler'
        'm.ready'          = 'Bereit. Outlook-Profile: {0}. Es wird nichts verändert, bis »In MailCraft übernehmen« bestätigt ist.'
        'm.nocli'          = 'mailcraft-cli.exe nicht gefunden - bitte oben auswählen.'
        'm.noprofile'      = 'Kein Outlook-Profil gefunden.'
        'm.read'           = 'Profil »{0}« gelesen: {1} Konten, davon {2} IMAP. {3} davon sind schon in MailCraft. {4} Einträge ohne Mailkonto (Adressbuch, Datendatei) ausgelassen.'
        'm.unreadable'     = 'Kontenliste von MailCraft nicht lesbar: {0}'
        'm.selected'       = '{0} gültige IMAP-Konten ausgewählt.'
        'm.preview'        = 'Vorschau: {0} ausgewählt → {1} werden angelegt ({2} mit Hinweis), {3} übersprungen, {4} nicht importierbar.'
        'm.dupsel'         = 'Adresse ist in der Auswahl doppelt - nur das erste Konto wird angelegt'
        'm.mailcow'        = 'Mailcow/SOGo-Einstellungen auf {0} ausgewählte Konten angewendet.'
        'm.exported'       = '{0} Konten exportiert nach {1} (ohne Passwörter).'
        'm.cancelled'      = 'Abgebrochen.'
        'm.done'           = 'Fertig: {0} angelegt, {1} Fehler, {2} nicht angelegt. Protokoll und Sicherung: {3}'
        'm.abort'          = 'Abbruch: {0}'
        'b.mailcow.title'  = 'Mailcow/SOGo'
        'b.mailcow.none'   = 'Bitte zuerst die Mailcow-Konten in der Spalte »Importieren« anhaken.'
        'dlg.title'        = 'Mailcow/SOGo für {0} ausgewählte Konten'
        'dlg.root'         = 'IMAP-Stammordner auf INBOX setzen'
        'dlg.nodav'        = 'CalDAV/CardDAV nicht ändern'
        'dlg.one'          = 'Eine gemeinsame DAV-Adresse für alle ausgewählten Konten:'
        'dlg.host'         = 'Je Konto aus dem IMAP-Server ableiten: https://<IMAP-Server>/SOGo/dav/'
        'dlg.hint'         = 'Abgeleitete Adressen werden als Vermutung markiert - bitte gegen SOGo prüfen.'
        'dlg.apply'        = 'Anwenden'
        'dlg.cancel'       = 'Abbrechen'
        'b.dav.invalid'    = 'Die DAV-Adresse muss eine vollständige https://-URL sein. Es wurde nichts geändert.'
        'b.export.title'   = 'Export'
        'b.export.none'    = 'Es ist kein Konto ausgewählt.'
        'b.data.pick'      = 'MailCraft-Datenordner wählen'
        'b.import.nothing' = 'Unter den ausgewählten Konten ist keines, das angelegt werden kann. Details stehen im Protokoll unten.'
        'b.import.nocli'   = 'mailcraft-cli.exe wurde nicht gefunden:\n{0}'
        'b.import.nodata'  = 'Der MailCraft-Datenordner existiert nicht:\n{0}'
        'b.running.title'  = 'MailCraft läuft'
        'b.running.text'   = 'MailCraft läuft noch.\n\nBitte in MailCraft über File › Exit vollständig beenden (Fenster schließen reicht nicht) und dann erneut auf »In MailCraft übernehmen« klicken.'
        'b.import.confirm' = '{0} Konten werden jetzt in MailCraft angelegt.\n\nZiel: {1}\n\nEs werden keine Passwörter übertragen und keine bestehenden Konten verändert. MailCraft fragt die Passwörter beim nächsten Start selbst ab.\n\nFortfahren?'
        'b.import.done'    = '{0} Konten angelegt, {1} Fehler.\n\nJetzt MailCraft starten und je Konto das Passwort eingeben.'
    }
}

if ($Language) { $script:Lang = $Language }
elseif ((Get-UICulture).TwoLetterISOLanguageName -eq 'de') { $script:Lang = 'de' }
else { $script:Lang = 'en' }

# Text for a key in the current language, with {0}.. filled in. Falls back to English, then to the key.
function T {
    # No [Parameter()] attribute here on purpose: it would turn this into an advanced function without $args.
    param([string]$Key)
    $text = $null
    if ($script:Strings.ContainsKey($script:Lang) -and $script:Strings[$script:Lang].ContainsKey($Key)) { $text = $script:Strings[$script:Lang][$Key] }
    elseif ($script:Strings['en'].ContainsKey($Key)) { $text = $script:Strings['en'][$Key] }
    else { return $Key }
    $text = $text.Replace('\n', [Environment]::NewLine)
    if ($args.Count) { return [string]::Format($text, [object[]]$args) }
    return $text
}

# ---------------------------------------------------------------------------------------------
# Decoding values
# ---------------------------------------------------------------------------------------------

# Depending on the version, Outlook stores text as REG_SZ or as a NUL-terminated UTF-16LE binary value.
function Get-OutlookText {
    param($Raw)
    if ($null -eq $Raw) { return $null }
    if ($Raw -is [byte[]]) {
        if ($Raw.Length -eq 0) { return $null }
        $text = [System.Text.Encoding]::Unicode.GetString($Raw)
    } else {
        $text = [string]$Raw
    }
    $nul = $text.IndexOf([char]0)
    if ($nul -ge 0) { $text = $text.Substring(0, $nul) }
    $text = $text.Trim()
    if ($text.Length -eq 0) { return $null }
    return $text
}

# Numbers arrive as DWORD (int), as a 4-byte binary value or as text.
function Get-OutlookInt {
    param($Raw)
    if ($null -eq $Raw) { return $null }
    if ($Raw -is [int] -or $Raw -is [long] -or $Raw -is [uint32]) { return [int]$Raw }
    if ($Raw -is [byte[]]) {
        if ($Raw.Length -eq 4) { return [System.BitConverter]::ToInt32($Raw, 0) }
        $Raw = Get-OutlookText $Raw
    }
    $n = 0
    if ([int]::TryParse([string]$Raw, [ref]$n)) { return $n }
    return $null
}

function Get-FirstText {
    param([hashtable]$Values, [string[]]$Names)
    foreach ($name in $Names) {
        if ($Values.ContainsKey($name)) {
            $t = Get-OutlookText $Values[$name]
            if ($t) { return $t }
        }
    }
    return $null
}

# Only ever used as a visibly marked guess, never as a fact read from Outlook.
function Get-SecurityGuessFromPort {
    param([string]$Protocol, $Port)
    if ($null -eq $Port) { return '' }
    switch ("$Protocol`:$Port") {
        'imap:993' { return 'tls' }
        'imap:143' { return 'starttls' }
        'smtp:465' { return 'tls' }
        'smtp:587' { return 'starttls' }
    }
    return ''
}

# ---------------------------------------------------------------------------------------------
# Account model
# ---------------------------------------------------------------------------------------------

function New-MigrationAccount {
    [pscustomobject]@{
        Import       = $false
        Profile      = ''
        SourceId     = ''
        Type         = 'IMAP'       # IMAP | POP3 | EAS (ActiveSync) | Exchange | Unknown
        Email        = ''
        Name         = ''
        Username     = ''
        ImapHost     = ''
        ImapPort     = $null
        ImapSecurity = ''
        SmtpHost     = ''
        SmtpPort     = $null
        SmtpSecurity = ''
        SmtpUsername = ''
        SmtpSignIn   = ''
        RootFolder   = ''
        CalDav       = ''
        CardDav      = ''
        Guessed      = @()          # names of fields whose value is only a guess
    }
}

# Turns the (allowed) values of one Outlook account key into an account.
# Returns $null for entries that are not a mail account (address book, data file).
function Convert-OutlookAccount {
    param(
        [Parameter(Mandatory)][hashtable]$Values,
        [string]$Profile = '',
        [string]$SourceId = ''
    )
    $service = Get-FirstText $Values @('Service Name')
    $email   = Get-FirstText $Values @('Email')
    $hasImap = [bool](Get-FirstText $Values @('IMAP Server'))
    $hasPop  = [bool](Get-FirstText $Values @('POP3 Server'))
    $hasEas  = [bool](Get-FirstText $Values @('EAS Server URL'))

    $type = $null
    if     ($hasImap)             { $type = 'IMAP' }
    elseif ($hasPop)              { $type = 'POP3' }
    elseif ($hasEas)              { $type = 'EAS (ActiveSync)' }
    elseif ($service -eq 'MSEMS') { $type = 'Exchange' }
    elseif ($email)               { $type = 'Unknown' }
    if (-not $type) { return $null }

    $a = New-MigrationAccount
    $a.Profile  = $Profile
    $a.SourceId = $SourceId
    $a.Type     = $type
    $a.Email    = if ($email) { $email } else { [string](Get-FirstText $Values @('Account Name')) }
    $a.Name     = [string](Get-FirstText $Values @('Display Name', 'Account Name'))
    $guessed    = New-Object System.Collections.Generic.List[string]

    if ($type -eq 'EAS (ActiveSync)') {
        $a.Username = [string](Get-FirstText $Values @('EAS User'))
        $a.ImapHost = [string](Get-FirstText $Values @('EAS Server URL'))   # for display only
    }
    if ($type -eq 'POP3') {
        $a.Username = [string](Get-FirstText $Values @('POP3 User'))
        $a.ImapHost = [string](Get-FirstText $Values @('POP3 Server'))      # for display only
        $a.ImapPort = Get-OutlookInt $Values['POP3 Port']
    }
    if ($type -ne 'IMAP') { return $a }

    $a.Username = [string](Get-FirstText $Values @('IMAP User', 'IMAP User Name'))
    $a.ImapHost = [string](Get-FirstText $Values @('IMAP Server'))
    $a.ImapPort = Get-OutlookInt $Values['IMAP Port']
    $a.SmtpHost = [string](Get-FirstText $Values @('SMTP Server'))
    $a.SmtpPort = Get-OutlookInt $Values['SMTP Port']
    $a.RootFolder = [string](Get-FirstText $Values @('IMAP Folder Path', 'IMAP Root Folder', 'IMAP Root Folder Path', 'Root Folder'))

    # Outlook leaves "IMAP Port" out when it is the default 143. Confirmed on a real profile:
    # an account set to port 143 with STARTTLS has no "IMAP Port" value at all.
    if ($null -eq $a.ImapPort) { $a.ImapPort = 143 }

    # IMAP security, confirmed on a real profile: "IMAP Use SSL" 1 = SSL/TLS (port 993),
    # 2 = STARTTLS (port 143). 0 = none. Despite its name the value is not a yes/no flag.
    # "IMAP Secure Connection" was never seen there; it is only used when "IMAP Use SSL" is missing.
    $imapSc  = Get-OutlookInt $Values['IMAP Secure Connection']
    $imapSsl = Get-OutlookInt $Values['IMAP Use SSL']
    if     ($imapSsl -eq 1) { $a.ImapSecurity = 'tls' }
    elseif ($imapSsl -eq 2) { $a.ImapSecurity = 'starttls' }
    elseif ($imapSsl -eq 0) { $a.ImapSecurity = 'none' }
    elseif ($null -eq $imapSsl -and $imapSc -eq 1) { $a.ImapSecurity = 'tls' }
    elseif ($null -eq $imapSsl -and $imapSc -eq 2) { $a.ImapSecurity = 'starttls' }
    elseif ($null -eq $imapSsl -and $imapSc -eq 0) { $a.ImapSecurity = 'none' }
    else {
        $a.ImapSecurity = Get-SecurityGuessFromPort 'imap' $a.ImapPort
        if ($a.ImapSecurity) { $guessed.Add('ImapSecurity') }
    }

    # By analogy with IMAP a missing "SMTP Port" is taken as Outlook's default 25. Not seen on a
    # real profile, so it is marked as a guess.
    if ($null -eq $a.SmtpPort -and $a.SmtpHost) { $a.SmtpPort = 25; $guessed.Add('SmtpPort') }

    # SMTP security. Confirmed on a real profile: "SMTP Secure Connection" 1 = port 465 (TLS),
    # 2 = port 587 (STARTTLS).
    $smtpSc  = Get-OutlookInt $Values['SMTP Secure Connection']
    $smtpSsl = Get-OutlookInt $Values['SMTP Use SSL']
    if     ($smtpSc -eq 1) { $a.SmtpSecurity = 'tls' }
    elseif ($smtpSc -eq 2) { $a.SmtpSecurity = 'starttls' }
    elseif ($smtpSc -eq 0) { $a.SmtpSecurity = 'none' }
    elseif ($null -eq $smtpSc -and $smtpSsl -eq 1) { $a.SmtpSecurity = 'tls' }
    elseif ($null -eq $smtpSc -and $smtpSsl -eq 0) { $a.SmtpSecurity = 'none' }
    else {
        $a.SmtpSecurity = Get-SecurityGuessFromPort 'smtp' $a.SmtpPort
        if ($a.SmtpSecurity) { $guessed.Add('SmtpSecurity') }
    }

    $smtpUser = Get-FirstText $Values @('SMTP User', 'SMTP User Name')
    if ($smtpUser -and $smtpUser -ne $a.Username) { $a.SmtpUsername = $smtpUser }
    if ((Get-OutlookInt $Values['SMTP Use Auth']) -eq 0) { $a.SmtpSignIn = 'none' }

    $a.Guessed = @($guessed)
    return $a
}

# ---------------------------------------------------------------------------------------------
# Outlook registry (read-only)
# ---------------------------------------------------------------------------------------------

function Get-OutlookProfiles {
    $result = New-Object System.Collections.Generic.List[object]
    $sources = @(
        @{ Label = 'Office 16.0'; Profiles = 'Software\Microsoft\Office\16.0\Outlook\Profiles'; Default = 'Software\Microsoft\Office\16.0\Outlook' },
        @{ Label = 'Office 15.0'; Profiles = 'Software\Microsoft\Office\15.0\Outlook\Profiles'; Default = 'Software\Microsoft\Office\15.0\Outlook' },
        @{ Label = 'Windows Messaging'; Profiles = 'Software\Microsoft\Windows NT\CurrentVersion\Windows Messaging Subsystem\Profiles'; Default = 'Software\Microsoft\Windows NT\CurrentVersion\Windows Messaging Subsystem\Profiles' }
    )
    foreach ($s in $sources) {
        $key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($s.Profiles, $false)
        if (-not $key) { continue }
        try {
            $default = $null
            $dk = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($s.Default, $false)
            if ($dk) { try { $default = Get-OutlookText $dk.GetValue('DefaultProfile') } finally { $dk.Close() } }
            foreach ($name in $key.GetSubKeyNames()) {
                $result.Add([pscustomobject]@{
                    Label     = "$name ($($s.Label))"
                    Name      = $name
                    KeyPath   = "$($s.Profiles)\$name\$($script:AccountsGuid)"
                    IsDefault = ($name -eq $default)
                })
            }
        } finally { $key.Close() }
    }
    return @($result | Sort-Object @{ Expression = 'IsDefault'; Descending = $true }, Label)
}

# Reads the accounts of one profile. Returns @{ Accounts = ...; Skipped = number of non-mail entries }.
function Read-OutlookProfileAccounts {
    param([Parameter(Mandatory)]$OutlookProfile)
    $accounts = New-Object System.Collections.Generic.List[object]
    $skipped = 0
    $key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($OutlookProfile.KeyPath, $false)
    if (-not $key) { return @{ Accounts = @(); Skipped = 0 } }
    try {
        foreach ($sub in ($key.GetSubKeyNames() | Sort-Object)) {
            $k = $key.OpenSubKey($sub, $false)
            if (-not $k) { continue }
            try {
                $present = $k.GetValueNames()
                $values = @{}
                foreach ($name in $script:AllowedValues) {
                    if ($present -contains $name) { $values[$name] = $k.GetValue($name) }
                }
            } finally { $k.Close() }
            $acc = Convert-OutlookAccount -Values $values -Profile $OutlookProfile.Name -SourceId $sub
            if ($acc) { $accounts.Add($acc) } else { $skipped++ }
        }
    } finally { $key.Close() }
    # .ToArray(), not @(): @() around a List[object] of PSObjects throws an ArgumentException in Windows PowerShell 5.1.
    return @{ Accounts = $accounts.ToArray(); Skipped = $skipped }
}

# ---------------------------------------------------------------------------------------------
# Validation
# ---------------------------------------------------------------------------------------------

function Test-PortValue { param($Port) return ($Port -is [int] -and $Port -ge 1 -and $Port -le 65535) }

function Test-MigrationAccount {
    param([Parameter(Mandatory)]$Account)
    $errors = New-Object System.Collections.Generic.List[string]
    $warnings = New-Object System.Collections.Generic.List[string]
    $a = $Account

    if ($a.Type -ne 'IMAP') {
        $errors.Add((T 'e.type' $a.Type))
        return @{ Errors = @($errors); Warnings = @($warnings) }
    }
    if ($a.Email -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { $errors.Add((T 'e.email')) }
    foreach ($side in @(@('IMAP', 'ImapHost', 'ImapPort', 'ImapSecurity'), @('SMTP', 'SmtpHost', 'SmtpPort', 'SmtpSecurity'))) {
        $label = $side[0]
        $hostName = [string]$a.($side[1]); $port = $a.($side[2]); $sec = [string]$a.($side[3])
        if (-not $hostName) { $errors.Add((T 'e.host.missing' $label)) }
        elseif ($hostName -notmatch '^[A-Za-z0-9]([A-Za-z0-9.\-]*[A-Za-z0-9])?$') { $errors.Add((T 'e.host.invalid' $label $hostName)) }
        if ($null -eq $port) { $errors.Add((T 'e.port.missing' $label)) }
        elseif (-not (Test-PortValue $port)) { $errors.Add((T 'e.port.invalid' $label $port)) }
        if (-not $sec) { $errors.Add((T 'e.sec.missing' $label)) }
        elseif ($script:SecurityValues -notcontains $sec) { $errors.Add((T 'e.sec.unknown' $label $sec)) }
        elseif ($sec -eq 'none') { $errors.Add((T 'e.sec.none' $label)) }
    }
    if ($a.SmtpSignIn -and @('automatic', 'password', 'ntlm', 'none') -notcontains $a.SmtpSignIn) { $errors.Add((T 'e.signin' $a.SmtpSignIn)) }
    foreach ($dav in @(@('CalDAV', $a.CalDav), @('CardDAV', $a.CardDav))) {
        $url = [string]$dav[1]
        if (-not $url) { continue }
        $uri = $null
        if (-not [System.Uri]::TryCreate($url, [System.UriKind]::Absolute, [ref]$uri) -or $uri.Scheme -ne 'https') {
            $errors.Add((T 'e.dav' $dav[0]))
        }
    }
    if (-not $a.Username) { $warnings.Add((T 'w.nouser')) }
    if ($a.SmtpSignIn -eq 'none') { $warnings.Add((T 'w.noauth')) }
    foreach ($g in @($a.Guessed)) { $warnings.Add((T 'w.guess' (T "g.$g"))) }
    return @{ Errors = @($errors); Warnings = @($warnings) }
}

# Status for the table. Level: ok | warn | error | skip | unsupported
function Get-AccountStatus {
    param([Parameter(Mandatory)]$Account, [string[]]$ExistingEmails = @())
    # An address MailCraft already has is skipped whatever its type or protocol.
    if ($Account.Email -and (@($ExistingEmails) -contains $Account.Email.ToLowerInvariant())) {
        return @{ Level = 'skip'; Text = (T 'st.exists') }
    }
    if ($Account.Type -ne 'IMAP') {
        return @{ Level = 'unsupported'; Text = (T 'st.unsupported' $Account.Type) }
    }
    $check = Test-MigrationAccount $Account
    if (@($check.Errors).Count) { return @{ Level = 'error'; Text = (T 'st.error' (@($check.Errors) -join '; ')) } }
    if (@($check.Warnings).Count) { return @{ Level = 'warn'; Text = (T 'st.warn' (@($check.Warnings) -join '; ')) } }
    return @{ Level = 'ok'; Text = (T 'st.ok') }
}

# ---------------------------------------------------------------------------------------------
# MailCraft
# ---------------------------------------------------------------------------------------------

function Find-MailCraftCli {
    $candidates = @(
        (Join-Path $env:ProgramFiles 'MailCraft\mailcraft-cli.exe'),
        (Join-Path $env:LOCALAPPDATA 'Programs\MailCraft\mailcraft-cli.exe')
    )
    foreach ($c in $candidates) { if (Test-Path -LiteralPath $c) { return $c } }
    $cmd = Get-Command 'mailcraft-cli.exe' -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    return ''
}

function Get-DefaultMailCraftDataDir { return (Join-Path $env:APPDATA 'MailCraft') }

function Test-MailCraftRunning { return [bool](Get-Process -Name 'mailcraft' -ErrorAction SilentlyContinue) }

# accounts.json is only ever read (duplicate check and result check).
function Get-MailCraftAccounts {
    param([Parameter(Mandatory)][string]$DataDir)
    $file = Join-Path $DataDir 'accounts.json'
    if (-not (Test-Path -LiteralPath $file)) { return @() }
    $text = [System.IO.File]::ReadAllText($file, [System.Text.Encoding]::UTF8)
    if (-not $text.Trim()) { return @() }
    # Windows PowerShell 5.1 returns a JSON array as ONE object; enumerate it explicitly,
    # otherwise the caller sees a single element as soon as there are two accounts.
    $parsed = ConvertFrom-Json -InputObject $text
    return @($parsed | ForEach-Object { $_ })
}

function Get-MailCraftEmails {
    param([Parameter(Mandatory)][string]$DataDir)
    $list = New-Object System.Collections.Generic.List[string]
    foreach ($acc in (Get-MailCraftAccounts $DataDir)) {
        if ($acc.PSObject.Properties['email'] -and $acc.email) { $list.Add(([string]$acc.email).ToLowerInvariant()) }
    }
    return $list.ToArray()
}

# Address (lower case) -> short note on how the account is set up in MailCraft ('' if unknown).
function Get-MailCraftAccountIndex {
    param([Parameter(Mandatory)][string]$DataDir)
    $index = @{}
    foreach ($acc in (Get-MailCraftAccounts $DataDir)) {
        if (-not ($acc.PSObject.Properties['email'] -and $acc.email)) { continue }
        $has = { param($n) $p = $acc.PSObject.Properties[$n]; [bool]($p -and $p.Value) }
        $how = ''
        if     (& $has 'jmap')  { $how = 'JMAP' }
        elseif (& $has 'graph') { $how = 'Microsoft Graph' }
        elseif (& $has 'ews')   { $how = 'Exchange (EWS)' }
        elseif (& $has 'pop')   { $how = 'POP3' }
        elseif ((& $has 'imap') -and $acc.imap.PSObject.Properties['host'] -and $acc.imap.host) { $how = "IMAP $($acc.imap.host)" }
        $index[([string]$acc.email).ToLowerInvariant()] = $how
    }
    return $index
}

# Quotes one argument so that CommandLineToArgvW returns it as exactly one argument again.
function ConvertTo-NativeArgument {
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Value)
    if ($Value.Length -gt 0 -and $Value -notmatch '[\s"]') { return $Value }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('"')
    $backslashes = 0
    foreach ($ch in $Value.ToCharArray()) {
        if ($ch -eq '\') { $backslashes++; continue }
        if ($ch -eq '"') {
            [void]$sb.Append([char]'\', $backslashes * 2 + 1)
            [void]$sb.Append('"')
        } else {
            if ($backslashes) { [void]$sb.Append([char]'\', $backslashes) }
            [void]$sb.Append($ch)
        }
        $backslashes = 0
    }
    if ($backslashes) { [void]$sb.Append([char]'\', $backslashes * 2) }
    [void]$sb.Append('"')
    return $sb.ToString()
}

function Invoke-MailCraftCli {
    param(
        [Parameter(Mandatory)][string]$Cli,
        [Parameter(Mandatory)][string[]]$Arguments,
        [int]$TimeoutSeconds = 180
    )
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $Cli
    $psi.Arguments = (@($Arguments | ForEach-Object { ConvertTo-NativeArgument $_ }) -join ' ')
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.StandardOutputEncoding = [System.Text.Encoding]::UTF8
    $psi.StandardErrorEncoding = [System.Text.Encoding]::UTF8
    $p = New-Object System.Diagnostics.Process
    $p.StartInfo = $psi
    [void]$p.Start()
    $outTask = $p.StandardOutput.ReadToEndAsync()
    $errTask = $p.StandardError.ReadToEndAsync()
    if (-not $p.WaitForExit($TimeoutSeconds * 1000)) {
        # Do not kill it: a run stopped in the middle of a write could damage MailCraft's data.
        return [pscustomobject]@{ ExitCode = $null; StdOut = ''; StdErr = (T 'x.timeout' $TimeoutSeconds $p.Id) }
    }
    $p.WaitForExit()
    return [pscustomobject]@{ ExitCode = $p.ExitCode; StdOut = $outTask.Result; StdErr = $errTask.Result }
}

# Parameters for account.add. Never contains a password; deferSignIn is always true.
function New-AccountAddArgs {
    param([Parameter(Mandatory)]$Account)
    $a = $Account
    $o = [ordered]@{ email = $a.Email }
    if ($a.Name)     { $o.name = $a.Name }
    if ($a.Username) { $o.username = $a.Username }
    $o.imapHost = $a.ImapHost; $o.imapPort = [int]$a.ImapPort; $o.imapSecurity = $a.ImapSecurity
    $o.smtpHost = $a.SmtpHost; $o.smtpPort = [int]$a.SmtpPort; $o.smtpSecurity = $a.SmtpSecurity
    if ($a.SmtpUsername) { $o.smtpUsername = $a.SmtpUsername }
    if ($a.SmtpSignIn)   { $o.smtpSignIn = $a.SmtpSignIn }
    if ($a.RootFolder)   { $o.rootFolder = $a.RootFolder }
    if ($a.CalDav)       { $o.caldav = $a.CalDav }
    if ($a.CardDav)      { $o.carddav = $a.CardDav }
    $o.deferSignIn = $true
    return $o
}

function Write-MigrationLog {
    param([string]$Message)
    $dir = Join-Path $script:WorkDir 'logs'
    if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    $file = Join-Path $dir ('migration-' + (Get-Date -Format 'yyyy-MM-dd') + '.log')
    $line = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + '  ' + ($Message -replace '[\r\n]+', ' | ')
    [System.IO.File]::AppendAllText($file, $line + [Environment]::NewLine, (New-Object System.Text.UTF8Encoding($false)))
}

function Backup-MailCraftAccounts {
    param([Parameter(Mandatory)][string]$DataDir)
    $src = Join-Path $DataDir 'accounts.json'
    if (-not (Test-Path -LiteralPath $src)) { return '' }
    $dir = Join-Path $script:WorkDir 'backups'
    if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    $dst = Join-Path $dir ('accounts-' + (Get-Date -Format 'yyyyMMdd-HHmmss-fff') + '.json')
    Copy-Item -LiteralPath $src -Destination $dst
    return $dst
}

# Adds the given accounts one after the other. Existing accounts are never changed.
# Result per account: Status = imported | skipped | invalid | error  (language-neutral codes)
function Import-MigrationAccounts {
    param(
        [Parameter(Mandatory)][object[]]$Accounts,
        [Parameter(Mandatory)][string]$Cli,
        [Parameter(Mandatory)][string]$DataDir,
        # Meant for tests against a separate data folder only.
        [switch]$AllowRunningMailCraft,
        [scriptblock]$OnProgress
    )
    if (-not (Test-Path -LiteralPath $Cli)) { throw (T 'x.cli' $Cli) }
    if (-not (Test-Path -LiteralPath $DataDir -PathType Container)) { throw (T 'x.data' $DataDir) }
    if (-not $AllowRunningMailCraft -and (Test-MailCraftRunning)) { throw (T 'x.running') }

    $results = New-Object System.Collections.Generic.List[object]
    $backup = $null
    foreach ($acc in $Accounts) {
        $r = [pscustomobject]@{ Email = $acc.Email; Status = ''; Detail = '' }
        $results.Add($r)
        $existing = Get-MailCraftEmails $DataDir
        $state = Get-AccountStatus -Account $acc -ExistingEmails $existing
        if ($state.Level -eq 'unsupported' -or $state.Level -eq 'error') {
            $r.Status = 'invalid'; $r.Detail = $state.Text
        } elseif ($state.Level -eq 'skip') {
            $r.Status = 'skipped'; $r.Detail = (T 'd.exists')
        } else {
            if ($null -eq $backup) {
                $backup = Backup-MailCraftAccounts $DataDir
                if ($backup) { Write-MigrationLog (T 'log.backup' $backup) }
            }
            $json = (New-AccountAddArgs $acc) | ConvertTo-Json -Compress
            $run = Invoke-MailCraftCli -Cli $Cli -Arguments @('--data', $DataDir, 'run', 'account.add', $json)
            $after = Get-MailCraftAccounts $DataDir
            $entry = @($after | Where-Object { $_.PSObject.Properties['email'] -and ([string]$_.email).ToLowerInvariant() -eq $acc.Email.ToLowerInvariant() })
            if ($run.ExitCode -eq 0 -and $entry.Count -eq 1) {
                $r.Status = 'imported'
                $stored = $entry[0]
                if ($acc.RootFolder) {
                    $rf = if ($stored.PSObject.Properties['root_folder']) { [string]$stored.root_folder } else { '' }
                    if ($rf -ne $acc.RootFolder) { $r.Detail = (T 'd.root' $rf $acc.RootFolder) }
                }
            } else {
                $r.Status = 'error'
                $msg = ([string]$run.StdErr).Trim()
                if (-not $msg) { $msg = ([string]$run.StdOut).Trim() }
                if ($msg.Length -gt 300) { $msg = $msg.Substring(0, 300) + '...' }
                $r.Detail = (T 'd.fail' $run.ExitCode $entry.Count $msg)
            }
        }
        Write-MigrationLog "$($r.Email): $($r.Status) $($r.Detail)"
        if ($OnProgress) { & $OnProgress $r }
    }
    return $results.ToArray()
}

function Export-MigrationConfig {
    param([Parameter(Mandatory)][object[]]$Accounts, [Parameter(Mandatory)][string]$Path)
    $rows = @($Accounts | ForEach-Object {
        [pscustomobject][ordered]@{
            profile = $_.Profile; type = $_.Type; email = $_.Email; name = $_.Name; username = $_.Username
            imapHost = $_.ImapHost; imapPort = $_.ImapPort; imapSecurity = $_.ImapSecurity
            smtpHost = $_.SmtpHost; smtpPort = $_.SmtpPort; smtpSecurity = $_.SmtpSecurity
            smtpUsername = $_.SmtpUsername; smtpSignIn = $_.SmtpSignIn
            rootFolder = $_.RootFolder; caldav = $_.CalDav; carddav = $_.CardDav
            guessed = (@($_.Guessed) -join ',')
        }
    })
    if ([System.IO.Path]::GetExtension($Path) -eq '.csv') {
        $rows | Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding UTF8 -Delimiter ';'
    } else {
        $json = ConvertTo-Json -InputObject $rows -Depth 4
        [System.IO.File]::WriteAllText($Path, $json, (New-Object System.Text.UTF8Encoding($false)))
    }
}

# Made-up accounts for -Demo: one of every kind the table can show. Uses reserved example domains only.
function Get-DemoData {
    $make = {
        param($type, $email, $name, $server, $imapPort, $imapSec, $smtpPort, $smtpSec, $root)
        $a = New-MigrationAccount
        $a.Profile = 'Outlook'; $a.Type = $type; $a.Email = $email; $a.Name = $name; $a.Username = $email
        $a.ImapHost = $server; $a.ImapPort = $imapPort; $a.ImapSecurity = $imapSec
        if ($type -eq 'IMAP') { $a.SmtpHost = $server; $a.SmtpPort = $smtpPort; $a.SmtpSecurity = $smtpSec; $a.RootFolder = $root }
        $a
    }
    $accounts = @(
        (& $make 'IMAP' 'anna@example.com' 'Anna Example' 'mail.example.com' 993 'tls' 465 'tls' 'INBOX'),
        (& $make 'IMAP' 'office@example.com' 'Example Office' 'mail.example.com' 993 'tls' 587 'starttls' 'INBOX'),
        (& $make 'IMAP' 'anna@example.org' 'Anna Example' 'imap.example.org' 143 'starttls' 587 'starttls' ''),
        (& $make 'IMAP' 'support@example.net' 'Support' 'mx.example.net' 993 'tls' 465 'tls' ''),
        (& $make 'IMAP' 'news@example.net' 'Newsletter' 'mx.example.net' 993 'tls' 587 'starttls' ''),
        (& $make 'IMAP' 'old@example.org' 'Old mailbox' 'imap.example.org' 143 'none' 25 'none' ''),
        (& $make 'IMAP' 'archive@example.com' 'Archive' 'mail.example.com' 993 'tls' 587 'starttls' ''),
        (& $make 'EAS (ActiveSync)' 'phone@example.com' 'Phone sync' 'mail.example.com' $null '' $null '' ''),
        (& $make 'Exchange' 'anna@corp.example' 'Anna Example' '' $null '' $null '' '')
    )
    $accounts[6].Guessed = @('SmtpSecurity')
    $index = @{ 'support@example.net' = 'IMAP mx.example.net'; 'news@example.net' = 'JMAP' }
    return @{ Accounts = $accounts; Index = $index }
}

# ---------------------------------------------------------------------------------------------
# GUI
# ---------------------------------------------------------------------------------------------

function Show-MigrationGui {
    param([switch]$SmokeTest, [string]$SmokeShot, [switch]$Demo)
    $demoData = if ($Demo) { Get-DemoData } else { $null }

    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $font = New-Object System.Drawing.Font('Segoe UI', 9)
    $form = New-Object System.Windows.Forms.Form
    $form.Font = $font
    # Window icon from the logo, when the picture is there. The tool works the same without it.
    $logoPath = Join-Path (Join-Path $PSScriptRoot 'docs') 'mailmule.png'
    if (Test-Path -LiteralPath $logoPath) {
        try {
            $logo = [System.Drawing.Image]::FromFile($logoPath)
            $small = New-Object System.Drawing.Bitmap($logo, 64, 64)
            $form.Icon = [System.Drawing.Icon]::FromHandle($small.GetHicon())
            $logo.Dispose()
        } catch { }
    }
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::Dpi
    $form.StartPosition = 'CenterScreen'
    $form.Size = New-Object System.Drawing.Size(1280, 760)
    $form.MinimumSize = New-Object System.Drawing.Size(980, 560)

    # --- Data model behind the table. Text columns carry the same names as the account fields. ---
    $textFields = @('Profile', 'Type', 'Email', 'Name', 'Username', 'ImapHost', 'ImapPort', 'ImapSecurity', 'SmtpHost', 'SmtpPort',
        'SmtpSecurity', 'SmtpUsername', 'SmtpSignIn', 'RootFolder', 'CalDav', 'CardDav')
    $table = New-Object System.Data.DataTable
    [void]$table.Columns.Add('Import', [bool])
    foreach ($c in ($textFields + @('Status', 'Level', 'Guessed', 'SourceId', 'InMailCraft'))) { [void]$table.Columns.Add($c, [string]) }
    $script:ExistingEmails = @()
    $script:ExistingIndex = @{}
    $script:Updating = $false
    $script:Bulk = $false

    # Re-reads MailCraft's account list (read-only).
    $loadExisting = {
        if ($Demo) { $script:ExistingIndex = $demoData.Index; $script:ExistingEmails = @($demoData.Index.Keys); return }
        try {
            $script:ExistingIndex = Get-MailCraftAccountIndex $txtData.Text
            $script:ExistingEmails = @($script:ExistingIndex.Keys)
        } catch {
            $script:ExistingIndex = @{}; $script:ExistingEmails = @()
            & $say (T 'm.unreadable' $_.Exception.Message)
        }
    }

    $rowToAccount = {
        param($row)
        $a = New-MigrationAccount
        $a.Import = [bool]$row['Import']
        $a.SourceId = [string]$row['SourceId']
        foreach ($f in $textFields) {
            $txt = ([string]$row[$f]).Trim()
            if ($f -eq 'ImapPort' -or $f -eq 'SmtpPort') {
                $n = 0
                if ($txt -eq '') { $a.$f = $null }
                elseif ([int]::TryParse($txt, [ref]$n)) { $a.$f = $n }
                else { $a.$f = $txt }       # kept as text so that validation can report it
            } else { $a.$f = $txt }
        }
        $a.Guessed = @(([string]$row['Guessed']).Split(',') | Where-Object { $_ })
        return $a
    }

    $refreshRow = {
        param($row)
        $acc = & $rowToAccount $row
        $state = Get-AccountStatus -Account $acc -ExistingEmails $script:ExistingEmails
        $mail = $acc.Email.ToLowerInvariant()
        $inMc = ''
        if ($mail) {
            if ($script:ExistingIndex.ContainsKey($mail)) {
                $how = $script:ExistingIndex[$mail]
                if (-not $how) { $how = (T 'how.present') }
                $inMc = (T 'yes' $how)
            } else { $inMc = (T 'no') }
        }
        $script:Updating = $true
        try { $row['Status'] = $state.Text; $row['Level'] = $state.Level; $row['InMailCraft'] = $inMc } finally { $script:Updating = $false }
    }

    $addAccountRow = {
        param($acc)
        $row = $table.NewRow()
        # Fill the row without triggering a status calculation for every single assignment.
        $script:Updating = $true
        try {
            $row['Import'] = $false
            foreach ($f in $textFields) { $row[$f] = [string]$acc.$f }
            $row['Guessed'] = (@($acc.Guessed) -join ','); $row['SourceId'] = $acc.SourceId
            $row['Status'] = ''; $row['Level'] = ''; $row['InMailCraft'] = ''
            $table.Rows.Add($row)
        } finally { $script:Updating = $false }
        & $refreshRow $row
    }

    # --- Header area ---
    $top = New-Object System.Windows.Forms.TableLayoutPanel
    $top.Dock = 'Top'; $top.AutoSize = $true; $top.ColumnCount = 5; $top.Padding = '8,8,8,4'
    [void]$top.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('AutoSize')))
    [void]$top.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
    [void]$top.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('AutoSize')))
    [void]$top.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('AutoSize')))
    [void]$top.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('AutoSize')))

    $newLabel = { $l = New-Object System.Windows.Forms.Label; $l.AutoSize = $true; $l.Anchor = 'Left'; $l.Margin = '0,6,8,0'; $l }
    $newButton = { $b = New-Object System.Windows.Forms.Button; $b.AutoSize = $true; $b.AutoSizeMode = 'GrowAndShrink'; $b.Padding = '6,2,6,2'; $b.Margin = '0,2,6,2'; $b }

    $lblProfile = & $newLabel; $lblCli = & $newLabel; $lblData = & $newLabel; $lblLang = & $newLabel
    $lblLang.Margin = '12,6,6,0'
    $cmbProfile = New-Object System.Windows.Forms.ComboBox
    $cmbProfile.DropDownStyle = 'DropDownList'; $cmbProfile.Dock = 'Fill'; $cmbProfile.DisplayMember = 'Label'
    $btnRead = & $newButton
    $txtCli = New-Object System.Windows.Forms.TextBox; $txtCli.Dock = 'Fill'; $txtCli.Text = (Find-MailCraftCli)
    $btnCli = & $newButton
    $txtData = New-Object System.Windows.Forms.TextBox; $txtData.Dock = 'Fill'; $txtData.Text = (Get-DefaultMailCraftDataDir)
    $btnData = & $newButton
    $cmbLang = New-Object System.Windows.Forms.ComboBox
    $cmbLang.DropDownStyle = 'DropDownList'; $cmbLang.Width = 90; $cmbLang.Margin = '0,3,0,0'
    [void]$cmbLang.Items.AddRange(@('English', 'Deutsch'))

    $top.Controls.Add($lblProfile, 0, 0); $top.Controls.Add($cmbProfile, 1, 0); $top.Controls.Add($btnRead, 2, 0)
    $top.Controls.Add($lblLang, 3, 0); $top.Controls.Add($cmbLang, 4, 0)
    $top.Controls.Add($lblCli, 0, 1); $top.Controls.Add($txtCli, 1, 1); $top.Controls.Add($btnCli, 2, 1)
    $top.Controls.Add($lblData, 0, 2); $top.Controls.Add($txtData, 1, 2); $top.Controls.Add($btnData, 2, 2)

    # --- Buttons ---
    $bar = New-Object System.Windows.Forms.FlowLayoutPanel
    $bar.Dock = 'Top'; $bar.AutoSize = $true; $bar.Padding = '8,2,8,4'; $bar.WrapContents = $true
    $btnAll = & $newButton; $btnNone = & $newButton; $btnAdd = & $newButton; $btnMailcow = & $newButton
    $btnCheck = & $newButton; $btnExport = & $newButton; $btnImport = & $newButton
    $btnImport.Font = New-Object System.Drawing.Font($font, [System.Drawing.FontStyle]::Bold)
    $bar.Controls.AddRange([System.Windows.Forms.Control[]]@($btnAll, $btnNone, $btnAdd, $btnMailcow, $btnCheck, $btnExport, $btnImport))

    # --- Table ---
    $grid = New-Object System.Windows.Forms.DataGridView
    $grid.Dock = 'Fill'; $grid.AutoGenerateColumns = $false; $grid.AllowUserToAddRows = $false; $grid.AllowUserToDeleteRows = $false
    $grid.RowHeadersVisible = $false; $grid.SelectionMode = 'CellSelect'; $grid.BackgroundColor = [System.Drawing.SystemColors]::Window
    $grid.AutoSizeRowsMode = 'None'; $grid.ColumnHeadersHeightSizeMode = 'AutoSize'; $grid.BorderStyle = 'None'
    $grid.EditMode = 'EditOnEnter'

    $addText = {
        param($prop, $width, $readOnly)
        $col = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
        $col.DataPropertyName = $prop; $col.Name = $prop; $col.Width = $width; $col.ReadOnly = [bool]$readOnly
        [void]$grid.Columns.Add($col); $col
    }
    $addCombo = {
        param($prop, $width, $items)
        $col = New-Object System.Windows.Forms.DataGridViewComboBoxColumn
        $col.DataPropertyName = $prop; $col.Name = $prop; $col.Width = $width; $col.FlatStyle = 'Flat'
        [void]$col.Items.AddRange($items)
        [void]$grid.Columns.Add($col); $col
    }
    $chk = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn
    $chk.DataPropertyName = 'Import'; $chk.Name = 'Import'; $chk.Width = 78; $chk.Frozen = $true
    [void]$grid.Columns.Add($chk)
    $colEmail = & $addText 'Email' 200 $false; $colEmail.Frozen = $true
    [void](& $addText 'InMailCraft' 170 $true)
    [void](& $addText 'Type' 70 $true)
    [void](& $addText 'Status' 330 $true)
    [void](& $addText 'Name' 140 $false)
    [void](& $addText 'Username' 170 $false)
    [void](& $addText 'ImapHost' 150 $false)
    [void](& $addText 'ImapPort' 70 $false)
    [void](& $addCombo 'ImapSecurity' 100 @('', 'tls', 'starttls', 'none'))
    [void](& $addText 'SmtpHost' 150 $false)
    [void](& $addText 'SmtpPort' 70 $false)
    [void](& $addCombo 'SmtpSecurity' 100 @('', 'tls', 'starttls', 'none'))
    [void](& $addText 'SmtpUsername' 130 $false)
    [void](& $addCombo 'SmtpSignIn' 105 @('', 'automatic', 'password', 'ntlm', 'none'))
    [void](& $addText 'RootFolder' 90 $false)
    [void](& $addText 'CalDav' 230 $false)
    [void](& $addText 'CardDav' 230 $false)
    [void](& $addText 'Profile' 100 $true)
    $grid.DataSource = $table

    # --- Log ---
    $log = New-Object System.Windows.Forms.TextBox
    $log.Multiline = $true; $log.ReadOnly = $true; $log.ScrollBars = 'Vertical'; $log.Dock = 'Bottom'; $log.Height = 150
    $log.BackColor = [System.Drawing.SystemColors]::Window; $log.Font = New-Object System.Drawing.Font('Consolas', 9)
    $say = { param($text) $log.AppendText((Get-Date -Format 'HH:mm:ss') + '  ' + $text + [Environment]::NewLine) }

    $form.Controls.Add($grid); $form.Controls.Add($log); $form.Controls.Add($bar); $form.Controls.Add($top)

    # --- Helpers ---
    $rowsOf = { param([switch]$Selected) @($table.Rows | Where-Object { -not $Selected -or [bool]$_['Import'] }) }
    $refreshAll = {
        & $loadExisting
        foreach ($row in @($table.Rows)) { & $refreshRow $row }
        $grid.Invalidate()
    }
    $applyLanguage = {
        $form.Text = (T 'title' $script:AppVersion)
        $lblProfile.Text = (T 'lbl.profile'); $lblCli.Text = (T 'lbl.cli'); $lblData.Text = (T 'lbl.data'); $lblLang.Text = (T 'lbl.lang')
        $btnRead.Text = (T 'btn.read'); $btnCli.Text = (T 'btn.browse'); $btnData.Text = (T 'btn.browse')
        $btnAll.Text = (T 'btn.all'); $btnNone.Text = (T 'btn.none'); $btnAdd.Text = (T 'btn.add'); $btnMailcow.Text = (T 'btn.mailcow')
        $btnCheck.Text = (T 'btn.check'); $btnExport.Text = (T 'btn.export'); $btnImport.Text = (T 'btn.import')
        foreach ($col in $grid.Columns) { $col.HeaderText = (T "col.$($col.Name)") }
        & $refreshAll      # status texts are language-dependent
    }
    $loadOutlook = {
        $p = $cmbProfile.SelectedItem
        if (-not $p) { & $say (T 'm.noprofile'); return }
        $table.Rows.Clear()
        & $loadExisting
        $read = if ($Demo) { @{ Accounts = $demoData.Accounts; Skipped = 2 } } else { Read-OutlookProfileAccounts $p }
        foreach ($acc in @($read.Accounts)) { & $addAccountRow $acc }
        $imap = @($read.Accounts | Where-Object { $_.Type -eq 'IMAP' }).Count
        $known = @($table.Rows | Where-Object { $script:ExistingIndex.ContainsKey(([string]$_['Email']).ToLowerInvariant()) }).Count
        $total = @($read.Accounts).Count
        & $say (T 'm.read' $p.Name $total $imap $known $read.Skipped)
    }

    # --- Events ---
    $grid.Add_CurrentCellDirtyStateChanged({
        if ($grid.IsCurrentCellDirty -and ($grid.CurrentCell -is [System.Windows.Forms.DataGridViewCheckBoxCell] -or $grid.CurrentCell -is [System.Windows.Forms.DataGridViewComboBoxCell])) {
            [void]$grid.CommitEdit([System.Windows.Forms.DataGridViewDataErrorContexts]::Commit)
        }
    })
    $grid.Add_DataError({ param($s, $e) $e.ThrowException = $false })
    $table.Add_ColumnChanged({
        param($s, $e)
        if ($script:Updating) { return }
        $name = $e.Column.ColumnName
        if (@('Status', 'Level', 'Import', 'InMailCraft', 'Guessed') -contains $name) { return }
        # A value changed by hand is no longer a guess.
        if (@('ImapSecurity', 'SmtpSecurity', 'SmtpPort', 'CalDav', 'CardDav') -contains $name -and -not $script:Bulk) {
            $script:Updating = $true
            try { $e.Row['Guessed'] = (@(([string]$e.Row['Guessed']).Split(',') | Where-Object { $_ -and $_ -ne $name }) -join ',') } finally { $script:Updating = $false }
        }
        & $refreshRow $e.Row
    })
    $grid.Add_CellFormatting({
        param($s, $e)
        if ($e.RowIndex -lt 0) { return }
        $view = $grid.Rows[$e.RowIndex].DataBoundItem
        if (-not $view) { return }
        switch ([string]$view.Row['Level']) {
            'error'       { $e.CellStyle.BackColor = [System.Drawing.Color]::FromArgb(255, 228, 225) }
            'warn'        { $e.CellStyle.BackColor = [System.Drawing.Color]::FromArgb(255, 248, 220) }
            'skip'        { $e.CellStyle.ForeColor = [System.Drawing.Color]::Gray }
            'unsupported' { $e.CellStyle.ForeColor = [System.Drawing.Color]::Gray; $e.CellStyle.BackColor = [System.Drawing.Color]::FromArgb(242, 242, 242) }
        }
    })

    $cmbLang.Add_SelectedIndexChanged({
        $new = if ($cmbLang.SelectedIndex -eq 1) { 'de' } else { 'en' }
        if ($new -ne $script:Lang) { $script:Lang = $new; & $applyLanguage }
    })
    $btnRead.Add_Click({ & $loadOutlook })
    $btnCli.Add_Click({
        $d = New-Object System.Windows.Forms.OpenFileDialog
        $d.Filter = 'mailcraft-cli.exe|mailcraft-cli.exe|*.exe|*.exe'
        if ($d.ShowDialog($form) -eq 'OK') { $txtCli.Text = $d.FileName }
    })
    $btnData.Add_Click({
        $d = New-Object System.Windows.Forms.FolderBrowserDialog
        $d.Description = (T 'b.data.pick'); $d.SelectedPath = $txtData.Text
        if ($d.ShowDialog($form) -eq 'OK') { $txtData.Text = $d.SelectedPath; & $refreshAll }
    })
    $btnAll.Add_Click({
        $n = 0
        foreach ($row in @($table.Rows)) {
            $ok = @('ok', 'warn') -contains [string]$row['Level']
            $row['Import'] = $ok
            if ($ok) { $n++ }
        }
        & $say (T 'm.selected' $n)
    })
    $btnNone.Add_Click({ foreach ($row in @($table.Rows)) { $row['Import'] = $false } })
    $btnAdd.Add_Click({
        $acc = New-MigrationAccount
        $acc.Profile = (T 'manual')
        & $addAccountRow $acc
        $grid.CurrentCell = $grid.Rows[$grid.Rows.Count - 1].Cells['Email']
        [void]$grid.BeginEdit($true)
    })

    $btnMailcow.Add_Click({
        $targets = @(& $rowsOf -Selected | Where-Object { [string]$_['Type'] -eq 'IMAP' })
        if (-not $targets.Count) { [void][System.Windows.Forms.MessageBox]::Show($form, (T 'b.mailcow.none'), (T 'b.mailcow.title'), 'OK', 'Information'); return }
        $dlg = New-Object System.Windows.Forms.Form
        $dlg.Text = (T 'dlg.title' $targets.Count); $dlg.Font = $font; $dlg.FormBorderStyle = 'FixedDialog'
        $dlg.StartPosition = 'CenterParent'; $dlg.MinimizeBox = $false; $dlg.MaximizeBox = $false; $dlg.ClientSize = New-Object System.Drawing.Size(560, 250)
        $cbRoot = New-Object System.Windows.Forms.CheckBox; $cbRoot.Text = (T 'dlg.root'); $cbRoot.Checked = $true; $cbRoot.SetBounds(16, 14, 520, 24)
        $rbNo = New-Object System.Windows.Forms.RadioButton; $rbNo.Text = (T 'dlg.nodav'); $rbNo.Checked = $true; $rbNo.SetBounds(16, 52, 520, 24)
        $rbOne = New-Object System.Windows.Forms.RadioButton; $rbOne.Text = (T 'dlg.one'); $rbOne.SetBounds(16, 80, 520, 24)
        $txtDav = New-Object System.Windows.Forms.TextBox; $txtDav.SetBounds(36, 106, 500, 24); $txtDav.Text = 'https://'
        $rbHost = New-Object System.Windows.Forms.RadioButton; $rbHost.Text = (T 'dlg.host'); $rbHost.SetBounds(16, 140, 530, 24)
        $hint = New-Object System.Windows.Forms.Label; $hint.Text = (T 'dlg.hint'); $hint.ForeColor = [System.Drawing.Color]::Gray; $hint.SetBounds(36, 164, 510, 20)
        $ok = New-Object System.Windows.Forms.Button; $ok.Text = (T 'dlg.apply'); $ok.SetBounds(350, 204, 90, 30); $ok.DialogResult = 'OK'
        $cancel = New-Object System.Windows.Forms.Button; $cancel.Text = (T 'dlg.cancel'); $cancel.SetBounds(450, 204, 90, 30); $cancel.DialogResult = 'Cancel'
        $dlg.Controls.AddRange([System.Windows.Forms.Control[]]@($cbRoot, $rbNo, $rbOne, $txtDav, $rbHost, $hint, $ok, $cancel)); $dlg.AcceptButton = $ok; $dlg.CancelButton = $cancel
        if ($dlg.ShowDialog($form) -ne 'OK') { return }
        $common = $txtDav.Text.Trim()
        if ($rbOne.Checked) {
            $uri = $null
            if (-not [System.Uri]::TryCreate($common, [System.UriKind]::Absolute, [ref]$uri) -or $uri.Scheme -ne 'https') {
                [void][System.Windows.Forms.MessageBox]::Show($form, (T 'b.dav.invalid'), (T 'b.mailcow.title'), 'OK', 'Warning'); return
            }
        }
        $script:Bulk = $true
        try {
            foreach ($row in $targets) {
                if ($cbRoot.Checked) { $row['RootFolder'] = 'INBOX' }
                $guess = @(([string]$row['Guessed']).Split(',') | Where-Object { $_ -and $_ -ne 'CalDav' -and $_ -ne 'CardDav' })
                if ($rbOne.Checked) { $row['CalDav'] = $common; $row['CardDav'] = $common }
                elseif ($rbHost.Checked -and [string]$row['ImapHost']) {
                    $u = "https://$([string]$row['ImapHost'])/SOGo/dav/"
                    $row['CalDav'] = $u; $row['CardDav'] = $u; $guess += @('CalDav', 'CardDav')
                }
                if ($rbOne.Checked -or $rbHost.Checked) { $row['Guessed'] = ($guess -join ',') }
                & $refreshRow $row
            }
        } finally { $script:Bulk = $false }
        & $say (T 'm.mailcow' $targets.Count)
    })

    $preview = {
        & $refreshAll
        $sel = @(& $rowsOf -Selected)
        $lines = New-Object System.Collections.Generic.List[string]
        $counts = @{ ok = 0; warn = 0; error = 0; skip = 0; unsupported = 0 }
        $seen = @{}
        foreach ($row in $sel) {
            $lvl = [string]$row['Level']; $mail = ([string]$row['Email']).ToLowerInvariant()
            $text = [string]$row['Status']
            if (@('ok', 'warn') -contains $lvl -and $seen.ContainsKey($mail)) { $lvl = 'skip'; $text = (T 'm.dupsel') }
            $seen[$mail] = $true
            $counts[$lvl]++
            $lines.Add(('  {0,-34} {1}' -f [string]$row['Email'], $text))
        }
        & $say (T 'm.preview' $sel.Count ($counts.ok + $counts.warn) $counts.warn $counts.skip ($counts.error + $counts.unsupported))
        foreach ($l in $lines) { $log.AppendText($l + [Environment]::NewLine) }
        return @{ Selected = $sel; Importable = ($counts.ok + $counts.warn); Counts = $counts }
    }
    $btnCheck.Add_Click({ [void](& $preview) })

    $btnExport.Add_Click({
        $sel = @(& $rowsOf -Selected)
        if (-not $sel.Count) { [void][System.Windows.Forms.MessageBox]::Show($form, (T 'b.export.none'), (T 'b.export.title'), 'OK', 'Information'); return }
        $d = New-Object System.Windows.Forms.SaveFileDialog
        $d.Filter = 'JSON (*.json)|*.json|CSV (*.csv)|*.csv'; $d.FileName = 'mailcraft-migration.json'
        if ($d.ShowDialog($form) -ne 'OK') { return }
        Export-MigrationConfig -Accounts @($sel | ForEach-Object { & $rowToAccount $_ }) -Path $d.FileName
        & $say (T 'm.exported' $sel.Count $d.FileName)
    })

    $btnImport.Add_Click({
        $title = (T 'btn.import')
        $p = & $preview
        if (-not $p.Importable) { [void][System.Windows.Forms.MessageBox]::Show($form, (T 'b.import.nothing'), $title, 'OK', 'Information'); return }
        if (-not (Test-Path -LiteralPath $txtCli.Text)) { [void][System.Windows.Forms.MessageBox]::Show($form, (T 'b.import.nocli' $txtCli.Text), $title, 'OK', 'Warning'); return }
        if (-not (Test-Path -LiteralPath $txtData.Text -PathType Container)) { [void][System.Windows.Forms.MessageBox]::Show($form, (T 'b.import.nodata' $txtData.Text), $title, 'OK', 'Warning'); return }
        if (Test-MailCraftRunning) { [void][System.Windows.Forms.MessageBox]::Show($form, (T 'b.running.text'), (T 'b.running.title'), 'OK', 'Warning'); return }
        if ([System.Windows.Forms.MessageBox]::Show($form, (T 'b.import.confirm' $p.Importable $txtData.Text), $title, 'YesNo', 'Question', 'Button2') -ne 'Yes') { & $say (T 'm.cancelled'); return }
        $form.UseWaitCursor = $true; $btnImport.Enabled = $false
        try {
            $accounts = @($p.Selected | ForEach-Object { & $rowToAccount $_ })
            $results = Import-MigrationAccounts -Accounts $accounts -Cli $txtCli.Text -DataDir $txtData.Text -OnProgress {
                param($r)
                & $say ("{0}: {1} {2}" -f $r.Email, (T "result.$($r.Status)"), $r.Detail)
                [System.Windows.Forms.Application]::DoEvents()
            }
            $done = @($results | Where-Object { $_.Status -eq 'imported' }).Count
            $fail = @($results | Where-Object { $_.Status -eq 'error' }).Count
            & $say (T 'm.done' $done $fail (@($results).Count - $done - $fail) $script:WorkDir)
            & $refreshAll
            [void][System.Windows.Forms.MessageBox]::Show($form, (T 'b.import.done' $done $fail), $title, 'OK', 'Information')
        } catch {
            & $say (T 'm.abort' $_.Exception.Message)
            [void][System.Windows.Forms.MessageBox]::Show($form, $_.Exception.Message, $title, 'OK', 'Error')
        } finally { $form.UseWaitCursor = $false; $btnImport.Enabled = $true }
    })

    # --- Start ---
    # @() around the whole if: an if-expression unrolls a one-element array into a single object.
    $profiles = @(if ($Demo) { [pscustomobject]@{ Label = 'Outlook (Office 16.0)'; Name = 'Outlook'; KeyPath = ''; IsDefault = $true } } else { Get-OutlookProfiles })
    if ($Demo) {
        $txtCli.Text = 'C:\Program Files\MailCraft\mailcraft-cli.exe'; $txtData.Text = 'C:\Users\you\AppData\Roaming\MailCraft'
        $btnImport.Enabled = $false
    }
    foreach ($p in $profiles) { [void]$cmbProfile.Items.Add($p) }
    if ($profiles.Count) { $cmbProfile.SelectedIndex = 0 }
    $cmbLang.SelectedIndex = if ($script:Lang -eq 'de') { 1 } else { 0 }
    & $applyLanguage
    & $say (T 'm.ready' $profiles.Count)
    if (-not $txtCli.Text) { & $say (T 'm.nocli') }

    if ($SmokeTest) {
        $form.Add_Shown({
            & $loadOutlook
            $btnAll.PerformClick()
            [void](& $preview)
            [System.Windows.Forms.Application]::DoEvents()
            if ($SmokeShot) {
                $bmp = New-Object System.Drawing.Bitmap($form.Width, $form.Height)
                $form.DrawToBitmap($bmp, (New-Object System.Drawing.Rectangle(0, 0, $form.Width, $form.Height)))
                $bmp.Save($SmokeShot, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
            }
            $script:SmokeResult = "lang=$($script:Lang) rows=$($table.Rows.Count) selected=$(@(& $rowsOf -Selected).Count)"
            $form.Close()
        })
    }
    [void]$form.ShowDialog()
    if ($SmokeTest) { Write-Output "SMOKE OK $($script:SmokeResult)" }
}

if (-not $NoGui) { Show-MigrationGui -SmokeTest:$SmokeTest -SmokeShot $SmokeShot -Demo:$Demo }
