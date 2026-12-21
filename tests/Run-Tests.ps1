#requires -Version 5.1
# Tests for MailCraft-OutlookMigration.ps1. No Pester needed, runs under Windows PowerShell 5.1:
#   powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tests\Run-Tests.ps1
# Writes nothing to the Outlook registry and nothing to the real MailCraft data folder.
# The CLI tests work in a fresh folder under %TEMP% and are skipped when mailcraft-cli.exe is missing.

$ErrorActionPreference = 'Stop'
$main = Join-Path (Split-Path -Parent $PSScriptRoot) 'MailCraft-OutlookMigration.ps1'
. $main -NoGui -Language en

$script:Pass = 0; $script:Fail = 0
function Check {
    param([string]$Name, [scriptblock]$Test)
    try {
        $ok = & $Test
        if ($ok -eq $true) { $script:Pass++; Write-Host "  ok    $Name" }
        else { $script:Fail++; Write-Host "  FAIL  $Name  (result: $ok)" -ForegroundColor Red }
    } catch { $script:Fail++; Write-Host "  FAIL  $Name  ($($_.Exception.Message))" -ForegroundColor Red }
}
# The comma keeps PowerShell from unrolling the byte array into single objects on return.
function U16([string]$s) { return , ([byte[]]([System.Text.Encoding]::Unicode.GetBytes($s + [char]0))) }

$tmp = Join-Path $env:TEMP ('MailCraft-Migration-Test-' + [guid]::NewGuid().ToString())
[void](New-Item -ItemType Directory -Path $tmp)
$script:WorkDir = Join-Path $tmp 'work'      # backups and logs of the tests go here, not into the user profile

Write-Host "`n== 1. Decoding values and recognising Outlook accounts"
Check 'UTF-16LE binary value with NUL terminator' { (Get-OutlookText (U16 'mail.example.invalid')) -eq 'mail.example.invalid' }
Check 'text after the first NUL is dropped' { (Get-OutlookText ([byte[]]([System.Text.Encoding]::Unicode.GetBytes("abc`0junk")))) -eq 'abc' }
Check 'REG_SZ is trimmed' { (Get-OutlookText '  host  ') -eq 'host' }
Check 'empty value is $null' { $null -eq (Get-OutlookText '') -and $null -eq (Get-OutlookText ([byte[]]@())) }
Check 'DWORD port' { (Get-OutlookInt 993) -eq 993 }
Check 'port as 4-byte binary value' { (Get-OutlookInt ([byte[]](0xE1, 0x03, 0, 0))) -eq 993 }
Check 'port as text' { (Get-OutlookInt '587') -eq 587 }
Check 'no port is $null' { $null -eq (Get-OutlookInt $null) -and $null -eq (Get-OutlookInt 'abc') }

$imapBinary = @{
    'Account Name' = (U16 'a@example.invalid'); 'Display Name' = (U16 'Tom Test'); 'Email' = (U16 'a@example.invalid')
    'IMAP Server' = (U16 'imap.example.invalid'); 'IMAP User' = (U16 'a-user'); 'IMAP Port' = 993; 'IMAP Use SSL' = 1
    'IMAP Folder Path' = (U16 'INBOX'); 'SMTP Server' = (U16 'smtp.example.invalid'); 'SMTP Port' = 587
    'SMTP Use SSL' = 1; 'SMTP Secure Connection' = 2; 'SMTP Use Auth' = 1; 'SMTP User' = (U16 'smtp-user')
}
$a = Convert-OutlookAccount -Values $imapBinary -Profile 'Test' -SourceId '00000003'
Check 'IMAP account from binary values' { $a.Type -eq 'IMAP' -and $a.Email -eq 'a@example.invalid' -and $a.Name -eq 'Tom Test' -and $a.Username -eq 'a-user' }
Check 'IMAP 993 + Use SSL=1 -> tls' { $a.ImapHost -eq 'imap.example.invalid' -and $a.ImapPort -eq 993 -and $a.ImapSecurity -eq 'tls' }
Check 'SMTP Secure Connection=2 -> starttls' { $a.SmtpPort -eq 587 -and $a.SmtpSecurity -eq 'starttls' }
Check 'separate SMTP user and root folder' { $a.SmtpUsername -eq 'smtp-user' -and $a.RootFolder -eq 'INBOX' }
Check 'values that were read are not marked as a guess' { @($a.Guessed).Count -eq 0 }

$imapStrings = @{ 'Email' = 'b@example.invalid'; 'IMAP Server' = 'mx.example.invalid'; 'IMAP User' = 'b@example.invalid'; 'IMAP Port' = 993
    'IMAP Use SSL' = 1; 'SMTP Server' = 'mx.example.invalid'; 'SMTP Port' = 465; 'SMTP Use SSL' = 1; 'SMTP Secure Connection' = 1; 'SMTP Use Auth' = 1; 'SMTP User' = 'b@example.invalid' }
$b = Convert-OutlookAccount -Values $imapStrings
Check 'IMAP account from REG_SZ, SMTP=1 -> tls' { $b.SmtpSecurity -eq 'tls' -and $b.SmtpPort -eq 465 }
Check 'identical SMTP user is not set twice' { $b.SmtpUsername -eq '' -and $b.RootFolder -eq '' }

# Exactly what classic Outlook 16.0 stores for IMAP on port 143 with STARTTLS: "IMAP Use SSL" = 2 and no "IMAP Port".
$starttls = Convert-OutlookAccount -Values @{ 'Email' = 's@example.invalid'; 'IMAP Server' = 'mx.example.invalid'; 'IMAP Use SSL' = 2
    'SMTP Server' = 'mx.example.invalid'; 'SMTP Port' = 587; 'SMTP Use SSL' = 1; 'SMTP Secure Connection' = 2; 'SMTP Use Auth' = 1 }
Check 'IMAP Use SSL=2 without a port -> 143 + starttls (as stored by a real profile)' { $starttls.ImapPort -eq 143 -and $starttls.ImapSecurity -eq 'starttls' -and @($starttls.Guessed).Count -eq 0 }
Check 'IMAP Secure Connection is only used when IMAP Use SSL is missing' {
    (Convert-OutlookAccount -Values @{ 'Email' = 'q@example.invalid'; 'IMAP Server' = 'mx.example.invalid'; 'IMAP Secure Connection' = 2 }).ImapSecurity -eq 'starttls' -and
    (Convert-OutlookAccount -Values @{ 'Email' = 'q@example.invalid'; 'IMAP Server' = 'mx.example.invalid'; 'IMAP Use SSL' = 1; 'IMAP Secure Connection' = 0 }).ImapSecurity -eq 'tls'
}

$missing = Convert-OutlookAccount -Values @{ 'Email' = 'c@example.invalid'; 'IMAP Server' = 'mx.example.invalid'; 'SMTP Server' = 'mx.example.invalid'; 'SMTP Port' = 587 }
Check 'missing IMAP port is Outlook default 143; with nothing stored the security is a marked guess' { $missing.ImapPort -eq 143 -and $missing.ImapSecurity -eq 'starttls' -and (@($missing.Guessed) -contains 'ImapSecurity') }
$noSmtpPort = Convert-OutlookAccount -Values @{ 'Email' = 'n@example.invalid'; 'IMAP Server' = 'mx.example.invalid'; 'IMAP Port' = 993; 'IMAP Use SSL' = 1; 'SMTP Server' = 'mx.example.invalid'; 'SMTP Secure Connection' = 2 }
Check 'missing SMTP port -> 25, marked as a guess' { $noSmtpPort.SmtpPort -eq 25 -and (@($noSmtpPort.Guessed) -contains 'SmtpPort') -and (Get-AccountStatus $noSmtpPort).Text -match 'SMTP port is only a guess' }
Check 'security derived from the port only -> marked as a guess' { $missing.SmtpSecurity -eq 'starttls' -and (@($missing.Guessed) -contains 'SmtpSecurity') }

$plain = Convert-OutlookAccount -Values @{ 'Email' = 'd@example.invalid'; 'IMAP Server' = 'mx.example.invalid'; 'IMAP Port' = 143; 'IMAP Use SSL' = 0
    'SMTP Server' = 'mx.example.invalid'; 'SMTP Port' = 25; 'SMTP Secure Connection' = 0; 'SMTP Use Auth' = 0 }
Check 'unencrypted stays unencrypted (no silent upgrade)' { $plain.ImapSecurity -eq 'none' -and $plain.SmtpSecurity -eq 'none' }
Check 'SMTP Use Auth=0 -> smtpSignIn none' { $plain.SmtpSignIn -eq 'none' }

$eas = Convert-OutlookAccount -Values @{ 'Account Name' = 'a@example.invalid (1)'; 'Email' = 'a@example.invalid'; 'EAS Server URL' = 'mail.example.invalid'; 'EAS User' = 'a@example.invalid' }
$exch = Convert-OutlookAccount -Values @{ 'Account Name' = 'x@example.invalid'; 'Service Name' = 'MSEMS' }
$pop = Convert-OutlookAccount -Values @{ 'Email' = 'p@example.invalid'; 'POP3 Server' = 'pop.example.invalid'; 'POP3 Port' = 995 }
Check 'EAS account recognised' { $eas.Type -eq 'EAS (ActiveSync)' -and $eas.Email -eq 'a@example.invalid' }
Check 'Exchange account recognised (address from the account name)' { $exch.Type -eq 'Exchange' -and $exch.Email -eq 'x@example.invalid' }
Check 'POP3 account recognised' { $pop.Type -eq 'POP3' }
Check 'address book and data file are not accounts' {
    $null -eq (Convert-OutlookAccount -Values @{ 'Account Name' = 'Outlook Address Book'; 'Service Name' = 'CONTAB' }) -and
    $null -eq (Convert-OutlookAccount -Values @{ 'Account Name' = 'Outlook Data File'; 'Service Name' = 'MSPST MS' })
}
Check 'password values are not on the read list' { @($script:AllowedValues | Where-Object { $_ -match 'pass|token|secret|EID|EntryID' }).Count -eq 0 }
Check 'source: no Invoke-Expression' { -not ((Get-Content -LiteralPath $main -Raw) -match '(?i)\bInvoke-Expression\b|\biex\b') }

Write-Host "`n== 2. Validation"
Check 'a complete account is ok' { (Get-AccountStatus $a).Level -eq 'ok' }
Check 'missing port -> error' { $x = $a.PSObject.Copy(); $x.ImapPort = $null; (Get-AccountStatus $x).Level -eq 'error' -and (Get-AccountStatus $x).Text -match 'IMAP port is missing' }
Check 'guessed security -> note, not an error' { (Get-AccountStatus $missing).Level -eq 'warn' -and (Get-AccountStatus $missing).Text -match 'IMAP security is only a guess' }
Check 'unencrypted -> error' { (Get-AccountStatus $plain).Level -eq 'error' -and (Get-AccountStatus $plain).Text -match 'unencrypted' }
Check 'IMAP over STARTTLS is accepted' { (Get-AccountStatus $starttls).Level -eq 'warn' -and (Get-AccountStatus $starttls).Text -match 'no user name' -and -not ((Get-AccountStatus $starttls).Text -match 'guess') }
Check 'EAS/Exchange/POP3 -> not automatic' { (Get-AccountStatus $eas).Level -eq 'unsupported' -and (Get-AccountStatus $exch).Level -eq 'unsupported' -and (Get-AccountStatus $pop).Level -eq 'unsupported' }
Check 'address already present -> skipped (case-insensitive)' { $x = $a.PSObject.Copy(); $x.Email = 'A@Example.Invalid'; (Get-AccountStatus $x -ExistingEmails @('a@example.invalid')).Level -eq 'skip' }
Check 'Exchange/EAS whose address MailCraft already has -> skipped, not "set up by hand"' { (Get-AccountStatus $exch -ExistingEmails @('x@example.invalid')).Level -eq 'skip' -and (Get-AccountStatus $eas -ExistingEmails @('a@example.invalid')).Level -eq 'skip' }
Check 'invalid port' { $x = $a.PSObject.Copy(); $x.ImapPort = 70000; (Get-AccountStatus $x).Level -eq 'error' }
Check 'port as text from the table' { $x = $a.PSObject.Copy(); $x.SmtpPort = 'abc'; (Get-AccountStatus $x).Level -eq 'error' }
Check 'DAV over http is rejected' { $x = $a.PSObject.Copy(); $x.CalDav = 'http://mail.example.invalid/SOGo/dav/'; (Get-AccountStatus $x).Level -eq 'error' }
Check 'guessed DAV address -> note' { $x = $a.PSObject.Copy(); $x.CalDav = 'https://mail.example.invalid/SOGo/dav/'; $x.Guessed = @('CalDav'); $s = Get-AccountStatus $x; $s.Level -eq 'warn' -and $s.Text -match 'CalDAV is only a guess' }
Check 'account.add parameters: no password, deferSignIn=true' {
    $o = New-AccountAddArgs $a
    $o.deferSignIn -eq $true -and @($o.Keys | Where-Object { $_ -match 'pass' }).Count -eq 0 -and $o.rootFolder -eq 'INBOX' -and $o.smtpUsername -eq 'smtp-user' -and $o.imapPort -is [int]
}

Check 'demo data covers every status and uses reserved example domains only' {
    $d = Get-DemoData
    $levels = @($d.Accounts | ForEach-Object { (Get-AccountStatus $_ -ExistingEmails @($d.Index.Keys)).Level } | Sort-Object -Unique)
    ($levels -join ',') -eq 'error,ok,skip,unsupported,warn' -and @($d.Accounts | Where-Object { $_.Email -notmatch '(@|\.)example(\.com|\.org|\.net)?$' }).Count -eq 0
}

Write-Host "`n== 3. Languages"
Check 'both languages have exactly the same keys' {
    $en = @($script:Strings.en.Keys | Sort-Object); $de = @($script:Strings.de.Keys | Sort-Object)
    $en.Count -eq $de.Count -and -not (Compare-Object $en $de)
}
Check 'every text uses the same placeholders in both languages' {
    $bad = @($script:Strings.en.Keys | Where-Object {
        $pe = @([regex]::Matches($script:Strings.en[$_], '\{\d\}') | ForEach-Object { $_.Value } | Sort-Object -Unique) -join ''
        $pd = @([regex]::Matches($script:Strings.de[$_], '\{\d\}') | ForEach-Object { $_.Value } | Sort-Object -Unique) -join ''
        $pe -ne $pd
    })
    if ($bad.Count) { "differs: $($bad -join ', ')" } else { $true }
}
Check 'no typographic quotes in the source (PowerShell reads them as delimiters)' { -not ((Get-Content -LiteralPath $main -Raw -Encoding UTF8) -match "[\u201C\u201D\u201E\u2018\u2019]") }
Check 'every key used in the source exists' {
    $src = Get-Content -LiteralPath $main -Raw -Encoding UTF8
    $used = @([regex]::Matches($src, "\(T '([a-zA-Z.]+)'") | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique)
    $gone = @($used | Where-Object { -not $script:Strings.en.ContainsKey($_) })
    if ($gone.Count) { "missing: $($gone -join ', ')" } else { $used.Count -gt 50 }
}
Check 'placeholders and line breaks are filled in' { (T 'e.port.invalid' 'IMAP' 70000) -eq 'IMAP port "70000" is invalid' -and (T 'b.import.nocli' 'X') -eq ('mailcraft-cli.exe was not found:' + [Environment]::NewLine + 'X') }
Check 'unknown key falls back to the key' { (T 'does.not.exist') -eq 'does.not.exist' }
$script:Lang = 'de'
Check 'German: status texts switch with the language' { (Get-AccountStatus $plain).Text -match 'unverschlüsselt' -and (Get-AccountStatus $eas).Text -match 'manuell in MailCraft einrichten' }
$script:Lang = 'en'
Check 'result codes have a text in each language' { @('imported', 'skipped', 'invalid', 'error' | Where-Object { -not $script:Strings.en.ContainsKey("result.$_") -or -not $script:Strings.de.ContainsKey("result.$_") }).Count -eq 0 }

Write-Host "`n== 4. Passing arguments to the CLI"
Add-Type -Namespace MigTest -Name Native -MemberDefinition @'
[DllImport("shell32.dll", SetLastError = true)]
public static extern System.IntPtr CommandLineToArgvW([MarshalAs(UnmanagedType.LPWStr)] string lpCmdLine, out int pNumArgs);
[DllImport("kernel32.dll")]
public static extern System.IntPtr LocalFree(System.IntPtr hMem);
'@
function Split-NativeCommandLine([string]$line) {
    $n = 0; $ptr = [MigTest.Native]::CommandLineToArgvW($line, [ref]$n)
    try { $r = @(); for ($i = 0; $i -lt $n; $i++) { $r += [System.Runtime.InteropServices.Marshal]::PtrToStringUni([System.Runtime.InteropServices.Marshal]::ReadIntPtr($ptr, $i * [IntPtr]::Size)) }; return $r }
    finally { [void][MigTest.Native]::LocalFree($ptr) }
}
$nasty = @('{"name":"Tom \"the\" Test","dir":"C:\\x\\"}', 'C:\path with space\', 'simple', '', 'a\\"b', 'Müller & Söhne <x>')
foreach ($arg in $nasty) {
    Check "argument arrives unchanged: $arg" {
        $line = 'prog.exe ' + (ConvertTo-NativeArgument $arg) + ' end'
        $parts = Split-NativeCommandLine $line
        $parts.Count -eq 3 -and $parts[1] -ceq $arg -and $parts[2] -eq 'end'
    }
}

Write-Host "`n== 5. Export"
$exportFile = Join-Path $tmp 'export.json'
Export-MigrationConfig -Accounts @($a) -Path $exportFile
Check 'JSON export has the root folder but no password field' {
    $t = Get-Content -LiteralPath $exportFile -Raw
    $j = @($t | ConvertFrom-Json)
    $j[0].rootFolder -eq 'INBOX' -and $j[0].email -eq 'a@example.invalid' -and -not ($t -match '(?i)pass')
}
$csvFile = Join-Path $tmp 'export.csv'
Export-MigrationConfig -Accounts @($a, $b) -Path $csvFile
Check 'CSV export has two rows' { @(Import-Csv -LiteralPath $csvFile -Delimiter ';').Count -eq 2 }

Write-Host "`n== 6. Import into a separate test data folder"
$cli = Find-MailCraftCli
if (-not $cli) {
    Write-Host '  (skipped: mailcraft-cli.exe not found)' -ForegroundColor Yellow
} else {
    $data = Join-Path $tmp 'data'
    [void](New-Item -ItemType Directory -Path $data)
    $accA = $a.PSObject.Copy(); $accA.Email = 'account-a@example.invalid'
    $accA.CalDav = 'https://mail.example.invalid/SOGo/dav/'; $accA.CardDav = 'https://mail.example.invalid/SOGo/dav/'
    $accA.Name = 'Tom "Test" Müller'
    $accB = $b.PSObject.Copy(); $accB.Email = 'account-b@example.invalid'
    $accS = $starttls.PSObject.Copy(); $accS.Email = 'account-s@example.invalid'

    $r1 = @(Import-MigrationAccounts -Accounts @($accA) -Cli $cli -DataDir $data -AllowRunningMailCraft)
    Check 'account A is added' { $r1.Count -eq 1 -and $r1[0].Status -eq 'imported' }
    if ($r1[0].Status -ne 'imported') { Write-Host "        detail: $($r1[0].Detail)" -ForegroundColor Yellow }
    $stored = @(Get-MailCraftAccounts $data)
    Check 'only A is present, B is not' { $stored.Count -eq 1 -and $stored[0].email -eq 'account-a@example.invalid' }
    Check 'root folder INBOX stored' { $stored[0].root_folder -eq 'INBOX' }
    Check 'separate SMTP user stored' { $stored[0].smtp_username -eq 'smtp-user' }
    Check 'CalDAV/CardDAV stored' { $stored[0].dav.caldav -eq 'https://mail.example.invalid/SOGo/dav/' -and $stored[0].dav.carddav -eq 'https://mail.example.invalid/SOGo/dav/' }
    Check 'servers, ports and security stored' { $stored[0].imap.host -eq 'imap.example.invalid' -and $stored[0].imap.port -eq 993 -and $stored[0].imap.security -eq 'tls' -and $stored[0].smtp.port -eq 587 -and $stored[0].smtp.security -eq 'starttls' }
    Check 'name with quotes and umlaut arrives intact' { $stored[0].name -ceq 'Tom "Test" Müller' }
    Check 'no password in accounts.json' { -not ((Get-Content -LiteralPath (Join-Path $data 'accounts.json') -Raw) -match '(?i)"[a-z_]*pass[a-z_]*"\s*:\s*"[^"]') }

    $incomplete = $a.PSObject.Copy(); $incomplete.Email = 'incomplete@example.invalid'; $incomplete.SmtpHost = ''
    $r2 = @(Import-MigrationAccounts -Accounts @($accA, $eas, $plain, $incomplete) -Cli $cli -DataDir $data -AllowRunningMailCraft)
    Check 'second run: A is skipped' { $r2[0].Status -eq 'skipped' }
    Check 'EAS, unencrypted and incomplete accounts are not added' { $r2[1].Status -eq 'invalid' -and $r2[2].Status -eq 'invalid' -and $r2[3].Status -eq 'invalid' }
    Check 'still exactly one account afterwards' { @(Get-MailCraftAccounts $data).Count -eq 1 }

    $before = Get-Content -LiteralPath (Join-Path $data 'accounts.json') -Raw
    $r3 = @(Import-MigrationAccounts -Accounts @($accB) -Cli $cli -DataDir $data -AllowRunningMailCraft)
    $after = @(Get-MailCraftAccounts $data)
    Check 'account B is added, A stays unchanged' {
        # A is byte-identical at the start of the new file: "[{A}]" -> "[{A},{B}]"
        $afterText = Get-Content -LiteralPath (Join-Path $data 'accounts.json') -Raw
        $r3[0].Status -eq 'imported' -and $after.Count -eq 2 -and $afterText.StartsWith(($before.TrimEnd().TrimEnd(']') + ','), [System.StringComparison]::Ordinal)
    }
    Check 'an account list with two accounts is read as two accounts' { @(Get-MailCraftEmails $data).Count -eq 2 -and (@(Get-MailCraftEmails $data) -contains 'account-b@example.invalid') }
    Check 'third run: A and B are both skipped' { $r4 = @(Import-MigrationAccounts -Accounts @($accA, $accB) -Cli $cli -DataDir $data -AllowRunningMailCraft); $r4[0].Status -eq 'skipped' -and $r4[1].Status -eq 'skipped' -and @(Get-MailCraftAccounts $data).Count -eq 2 }
    Check 'the index says how an account is set up in MailCraft' { $ix = Get-MailCraftAccountIndex $data; $ix.Count -eq 2 -and $ix['account-a@example.invalid'] -eq 'IMAP imap.example.invalid' -and -not $ix.ContainsKey('missing@example.invalid') }
    Check 'IMAP over STARTTLS on port 143 is stored as starttls' {
        $r5 = @(Import-MigrationAccounts -Accounts @($accS) -Cli $cli -DataDir $data -AllowRunningMailCraft)
        $s = @(Get-MailCraftAccounts $data | Where-Object { $_.email -eq 'account-s@example.invalid' })
        $r5[0].Status -eq 'imported' -and $s.Count -eq 1 -and $s[0].imap.port -eq 143 -and $s[0].imap.security -eq 'starttls'
    }
    Check 'the account list was backed up before it was changed' { @(Get-ChildItem -LiteralPath (Join-Path $script:WorkDir 'backups') -Filter 'accounts-*.json').Count -ge 1 }
    Check 'the log has no password and no JSON arguments' { $l = Get-Content -LiteralPath (Get-ChildItem (Join-Path $script:WorkDir 'logs') | Select-Object -First 1).FullName -Raw; ($l -match 'account-a@example.invalid: imported') -and -not ($l -match '(?i)pass|deferSignIn') }
    Check 'a running MailCraft blocks the import without the test switch' {
        if (-not (Test-MailCraftRunning)) { return $true }
        try { [void](Import-MigrationAccounts -Accounts @($accB) -Cli $cli -DataDir $data); $false } catch { $_.Exception.Message -match 'MailCraft is still running' }
    }
}

if ($script:Fail) {
    Write-Host "`n$($script:Pass) passed, $($script:Fail) failed.  Test folder kept for inspection: $tmp"
    exit 1
}
Remove-Item -LiteralPath $tmp -Recurse -Force
Write-Host "`n$($script:Pass) passed, 0 failed."
