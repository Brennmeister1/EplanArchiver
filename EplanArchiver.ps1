# ============================================================================
# EPLAN Archiver - Projekte je Benutzer per E-Mail
# ============================================================================
# Durchsucht die eingestellten Verzeichnisse nach EPLAN-Projekten (.elk/.edb
# und .zw1), liest die ProjectInfo.xml und verschickt per SMTP:
#   - an jeden Benutzer (letzter Bearbeiter) eine Mail mit SEINEN Projekten,
#     egal in welchem der durchsuchten Ordner sie liegen
#   - eine Übersichtsmail mit ALLEN Projekten (Mail.OverviewTo)
#
# Es werden KEINE Projekte verschoben, kopiert oder verändert (nur Lesezugriff).
# Alle Einstellungen: EplanArchiver.config.psd1 neben dem Skript.
#
# Version: 3.0
# ============================================================================

#Requires -Version 5.1

[CmdletBinding()]
param(
    # Einstellungsdatei. Leer = EplanArchiver.config.psd1 neben dem Skript.
    [string]$ConfigFile = "",

    # Suchpfad(e) statt der Einstellungsdatei. Mehrere mit Komma oder ';'.
    [Alias('Pfad')]
    [string[]]$SearchPath,

    # Auszunehmende Pfade statt der Einstellungsdatei
    [Alias('Ausnehmen')]
    [string[]]$ExcludePath,

    # Nur anzeigen: keine E-Mails senden, keine CSV-Datei schreiben
    [switch]$DryRun,

    # SMTP-Passwort abfragen und verschlüsselt speichern, dann beenden
    [switch]$SetSmtpPassword,

    # Nur eine Testmail an diese Adresse senden (prüft den SMTP-Zugang), dann beenden
    [string]$TestMail = ""
)

# ============================================================================
# EINSTELLUNGEN
# ============================================================================

$ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Path }
if (-not $ConfigFile) { $ConfigFile = Join-Path $ScriptDir "EplanArchiver.config.psd1" }

if (-not (Test-Path -LiteralPath $ConfigFile)) {
    Write-Host "Einstellungsdatei nicht gefunden: $ConfigFile" -ForegroundColor Red
    return
}
try   { $Cfg = Import-PowerShellDataFile -LiteralPath $ConfigFile }
catch { Write-Host "Einstellungsdatei '$ConfigFile' ist fehlerhaft: $($_.Exception.Message)" -ForegroundColor Red; return }

# Relative Pfade gelten ab dem Skriptordner
function Resolve-ScriptPath {
    param([string]$Path)
    if (-not $Path) { return "" }
    if ([System.IO.Path]::IsPathRooted($Path)) { return $Path }
    return Join-Path $ScriptDir $Path
}

# Mehrere Einträge per Komma (Array) oder ';'
function Split-List {
    param($Values)
    return @($Values | ForEach-Object { "$_" -split ';' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
}

# Unterbereich (Smtp, Mail) mit Standardwerten ergänzen
function Merge-Section {
    param([hashtable]$Defaults, $Values)
    $Result = @{} + $Defaults
    if ($Values -is [hashtable]) { foreach ($K in $Values.Keys) { $Result[$K] = $Values[$K] } }
    return $Result
}

$OutputPath = if ($Cfg.OutputPath) { $Cfg.OutputPath } else { 'C:\Temp' }

$Config = @{
    SearchPath   = Split-List $(if ($PSBoundParameters.ContainsKey('SearchPath'))  { $SearchPath }  else { $Cfg.SearchPath })
    ExcludePath  = Split-List $(if ($PSBoundParameters.ContainsKey('ExcludePath')) { $ExcludePath } else { $Cfg.ExcludePath })
    SevenZipPath = Resolve-ScriptPath $Cfg.SevenZipPath
    DryRun       = [bool]$DryRun

    Smtp = Merge-Section @{
        Server         = ''
        Port           = 587
        UseSsl         = $true
        From           = ''
        FromName       = 'EPLAN'
        User           = ''
        PasswordFile   = 'EplanArchiver.smtp.pwd'
        Password       = ''
        TimeoutSeconds = 60
    } $Cfg.Smtp

    Mail = Merge-Section @{
        Subject         = 'Please review your EPLAN projects ({Count})'
        Greeting        = 'Hello {Name},'
        Intro           = 'the following EPLAN projects were last edited by you. Please review them and delete any projects that are no longer needed.'
        Closing         = 'This is an automatically generated email.'
        RedirectTo      = ''
        OverviewTo      = @()
        OverviewSubject = 'EPLAN-Projekte - Übersicht vom {Datum}'
    } $Cfg.Mail

    CsvPath = Join-Path $OutputPath "EPLAN_Projekte.csv"
    LogPath = Join-Path $OutputPath "EPLAN_Archiver.log"
}
$Config.Smtp.PasswordFile = Resolve-ScriptPath $Config.Smtp.PasswordFile
$Config.Mail.OverviewTo   = Split-List $Config.Mail.OverviewTo

# Dateinamen der Projektinfo (beide Schreibweisen werden akzeptiert)
$InfoFileNames = @('ProjectInfo.xml', 'ProjektInfo.xml')

# EPLAN Property-IDs (sprachunabhängig, gleiche IDs in DE und EN)
$PropId = @{
    EditorName   = '3011'   # Letzter Bearbeiter: Name        / Last editor: Name
    EditorEmail  = '3013'   # Letzter Bearbeiter: E-Mail      / Last editor: E-mail
    EditorLogin  = '10022'  # Letzter Bearbeiter: Anmeldename / Last editor: Sign-in name
    ModDate      = '10023'  # Änderungsdatum                  / Modification date
}

# ============================================================================
# HILFSFUNKTIONEN
# ============================================================================

function Write-LogMessage {
    param([string]$Message, [string]$Level = "INFO")

    $LogEntry = "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] [$Level] $Message"
    switch ($Level) {
        "ERROR" { Write-Host $LogEntry -ForegroundColor Red }
        "WARN"  { Write-Host $LogEntry -ForegroundColor Yellow }
        "SKIP"  { Write-Host $LogEntry -ForegroundColor DarkGray }
        default { Write-Host $LogEntry -ForegroundColor Green }
    }
    try   { Add-Content -Path $Config.LogPath -Value $LogEntry -Encoding UTF8 }
    catch { Write-Host "Fehler beim Schreiben in Log-Datei: $_" -ForegroundColor Red }
}

function Format-Date {
    param($Date)
    if ($Date) { return $Date.ToString('dd.MM.yyyy HH:mm') }
    return ""
}

# Normalisiert einen Pfad für Vergleiche (Trennzeichen, kein abschließendes \)
function Format-PathKey {
    param([string]$Path)
    return ($Path -replace '[\\/]+', '\').TrimEnd('\')
}

# Prüft, ob ein Ordner unter einen ausgenommenen Pfad fällt (Platzhalter * ? erlaubt).
# Liefert die greifende Regel oder $null.
function Test-PathExcluded {
    param([string]$Path, [string[]]$Rules)

    $Key = Format-PathKey $Path
    foreach ($Rule in $Rules) {
        if ($Rule -match '[\*\?]') {
            if ($Key -like $Rule -or $Key -like "$Rule\*") { return $Rule }
        }
        elseif ($Key -eq $Rule -or $Key.StartsWith("$Rule\", [System.StringComparison]::OrdinalIgnoreCase)) {
            return $Rule
        }
    }
    return $null
}

# Liest den Wert einer Property über ihre ID (index="0").
# Bewusst per Regex statt XML-Parser: robust gegen nicht wohlgeformte Inhalte
# und unabhängig von der Sprache.
function Get-PropValue {
    param([string]$Text, [string]$Id)

    $Pattern = '<Property\b(?=[^>]*\bid="' + $Id + '")(?=[^>]*\bindex="0")[^>]*?(?:/>|>(?<v>.*?)</Property>)'
    $M = [regex]::Match($Text, $Pattern, 'Singleline')
    if ($M.Success -and $M.Groups['v'].Success) {
        return [System.Net.WebUtility]::HtmlDecode($M.Groups['v'].Value).Trim()
    }
    return ""
}

function Get-ProjectInfoFromText {
    param([string]$Text)

    if ($Text -notmatch '<Property\b') { throw "Keine EPLAN-Properties in der Datei gefunden" }

    $Modified = Get-PropValue $Text $PropId.ModDate
    $ModDate  = $null
    if ($Modified) {
        # EPLAN speichert Unix-Zeit in UTC -> lokale Zeit
        try { $ModDate = [DateTimeOffset]::FromUnixTimeSeconds([long]$Modified).LocalDateTime } catch { }
    }
    return @{
        EditorName       = Get-PropValue $Text $PropId.EditorName
        EditorEmail      = (Get-PropValue $Text $PropId.EditorEmail).ToLowerInvariant()
        EditorLogin      = Get-PropValue $Text $PropId.EditorLogin
        ModificationDate = $ModDate
    }
}

function Read-InfoFile {
    param([string]$Path)
    return [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
}

# Sucht 7z.exe: Einstellung -> Programme -> PATH
function Find-SevenZip {
    $Candidates = @(
        $Config.SevenZipPath,
        (Join-Path $env:ProgramFiles '7-Zip\7z.exe'),
        $(if (${env:ProgramFiles(x86)}) { Join-Path ${env:ProgramFiles(x86)} '7-Zip\7z.exe' })
    ) | Where-Object { $_ }

    foreach ($C in $Candidates) {
        if (Test-Path -LiteralPath $C -PathType Leaf) { return (Resolve-Path -LiteralPath $C).Path }
    }
    foreach ($Name in @('7z', '7za', '7zz')) {
        $Cmd = Get-Command $Name -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($Cmd) { return $Cmd.Source }
    }
    return $null
}

# Erkennt das Archivformat an den ersten Bytes (nicht an der Endung)
function Get-ArchiveFormat {
    param([string]$Path)

    $Buffer = New-Object byte[] 6
    $Stream = [System.IO.File]::OpenRead($Path)
    try   { $Read = $Stream.Read($Buffer, 0, 6) }
    finally { $Stream.Dispose() }

    if ($Read -ge 6 -and $Buffer[0] -eq 0x37 -and $Buffer[1] -eq 0x7A -and $Buffer[2] -eq 0xBC -and
        $Buffer[3] -eq 0xAF -and $Buffer[4] -eq 0x27 -and $Buffer[5] -eq 0x1C) { return '7z' }
    if ($Read -ge 2 -and $Buffer[0] -eq 0x50 -and $Buffer[1] -eq 0x4B) { return 'zip' }
    return 'unbekannt'
}

# ZIP: ProjectInfo.xml direkt aus dem Archiv lesen (ohne Entpacken)
function Read-InfoFromZip {
    param([string]$ArchivePath)

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $Zip = [System.IO.Compression.ZipFile]::OpenRead($ArchivePath)
    try {
        $Entry = $Zip.Entries | Where-Object { $InfoFileNames -contains $_.Name } |
            Sort-Object { $_.FullName.Length } | Select-Object -First 1
        if (-not $Entry) { return $null }

        $Reader = New-Object System.IO.StreamReader($Entry.Open(), [System.Text.Encoding]::UTF8, $true)
        try { return $Reader.ReadToEnd() }
        finally { $Reader.Dispose() }
    }
    finally { $Zip.Dispose() }
}

# 7z: nur die ProjectInfo.xml in einen Temp-Ordner entpacken und lesen
function Read-InfoFrom7z {
    param([string]$ArchivePath)

    if (-not $Script:SevenZipExe) {
        throw "7z-Archiv, aber 7-Zip wurde nicht gefunden (SevenZipPath in der Einstellungsdatei angeben)"
    }

    $Tmp = Join-Path ([System.IO.Path]::GetTempPath()) "EPLAN_Info_$([guid]::NewGuid())"
    New-Item -Path $Tmp -ItemType Directory -Force | Out-Null
    try {
        # e = ohne Ordnerstruktur, -r = auch in Unterordnern, -y = nicht nachfragen
        $Args7z = @('e', $ArchivePath, "-o$Tmp", '-y', '-r', '-bso0', '-bsp0') + $InfoFileNames
        $Err = & $Script:SevenZipExe @Args7z 2>&1
        if ($LASTEXITCODE -gt 1) {
            throw "7-Zip Fehler ($LASTEXITCODE): $(($Err | Out-String).Trim())"
        }

        $XmlFile = Get-ChildItem -LiteralPath $Tmp -File | Select-Object -First 1
        if (-not $XmlFile) { return $null }
        return Read-InfoFile $XmlFile.FullName
    }
    finally {
        Remove-Item -LiteralPath $Tmp -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Read-InfoFromArchive {
    param([string]$ArchivePath)

    switch (Get-ArchiveFormat $ArchivePath) {
        '7z'    { return Read-InfoFrom7z  $ArchivePath }
        'zip'   { return Read-InfoFromZip $ArchivePath }
        default { throw "Unbekanntes Archivformat" }
    }
}

# ============================================================================
# PROJEKTE SUCHEN
# ============================================================================

# Durchläuft die Verzeichnisse selbst, damit ausgenommene Ordner gar nicht
# erst betreten werden (wichtig bei großen Netzlaufwerken). In .edb-Ordner
# wird ebenfalls nicht hineingesucht.
function Get-EplanFiles {
    param([string]$Root, [string[]]$Rules)

    $Files = New-Object System.Collections.Generic.List[System.IO.FileInfo]
    $Stack = New-Object System.Collections.Generic.Stack[System.IO.DirectoryInfo]
    $Stack.Push((Get-Item -LiteralPath $Root))

    while ($Stack.Count -gt 0) {
        $Dir = $Stack.Pop()

        $Rule = Test-PathExcluded $Dir.FullName $Rules
        if ($Rule) {
            Write-LogMessage "Ordner übersprungen (ausgenommen '$Rule'): $($Dir.FullName)" "SKIP"
            continue
        }

        try {
            foreach ($F in $Dir.EnumerateFiles()) {
                if ($F.Extension -eq '.elk' -or $F.Extension -eq '.zw1') { $Files.Add($F) }
            }
            foreach ($Sub in $Dir.EnumerateDirectories()) {
                if ($Sub.Name -notlike '*.edb') { $Stack.Push($Sub) }
            }
        }
        catch {
            Write-LogMessage "Kein Zugriff auf '$($Dir.FullName)': $($_.Exception.Message)" "WARN"
        }
    }
    return $Files
}

function Read-EplanProject {
    param([System.IO.FileInfo]$File)

    $Name = [System.IO.Path]::GetFileNameWithoutExtension($File.Name)
    $Type = if ($File.Extension -eq '.zw1') { "Archiv" } else { "Projekt" }
    $P    = [PSCustomObject]@{
        Projekt = $Name; Typ = $Type; Pfad = $File.FullName
        Name = ""; Email = ""; Anmeldename = ""; Geaendert = $File.LastWriteTime; Hinweis = ""
    }

    try {
        if ($Type -eq "Projekt") {
            $EdbDir  = Join-Path $File.Directory.FullName "$Name.edb"
            $XmlPath = $InfoFileNames | ForEach-Object { Join-Path $EdbDir $_ } |
                Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
            if (-not $XmlPath) { throw "ProjectInfo.xml fehlt" }
            $Text = Read-InfoFile $XmlPath
        }
        else {
            $Text = Read-InfoFromArchive $File.FullName
            if (-not $Text) { throw "ProjectInfo.xml fehlt im Archiv" }
        }

        $Info          = Get-ProjectInfoFromText $Text
        $P.Name        = $Info.EditorName
        $P.Email       = $Info.EditorEmail
        $P.Anmeldename = $Info.EditorLogin
        if ($Info.ModificationDate) { $P.Geaendert = $Info.ModificationDate }
        if (-not $P.Email) { $P.Hinweis = "Keine E-Mail hinterlegt" }
        Write-LogMessage "$Type '$Name': $($P.Name) <$($P.Email)>"
    }
    catch {
        $P.Hinweis = $_.Exception.Message
        Write-LogMessage "$Type '$($File.FullName)': $($_.Exception.Message)" "WARN"
    }
    return $P
}

function Find-EplanProjects {
    $Rules = @($Config.ExcludePath | ForEach-Object { Format-PathKey $_ })
    foreach ($R in $Rules) {
        # Tippfehler früh erkennen: ein ausgenommener Pfad ohne Platzhalter sollte existieren
        if ($R -notmatch '[\*\?]' -and -not (Test-Path -LiteralPath $R)) {
            Write-LogMessage "Ausgenommener Pfad existiert nicht (Tippfehler?): $R" "WARN"
        }
    }

    $Results = New-Object System.Collections.Generic.List[object]
    $Seen    = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($Root in $Config.SearchPath) {
        if (-not (Test-Path -LiteralPath $Root -PathType Container)) {
            Write-LogMessage "Suchpfad existiert nicht: $Root" "ERROR"
            continue
        }
        Write-LogMessage "Durchsuche: $Root"
        foreach ($File in (Get-EplanFiles -Root $Root -Rules $Rules)) {
            if ($Seen.Add($File.FullName)) { $Results.Add((Read-EplanProject $File)) }   # überlappende Suchpfade
        }
    }
    return $Results
}

# ============================================================================
# E-MAIL
# ============================================================================

function Format-MailText {
    param([string]$Text, [hashtable]$Values)
    foreach ($K in $Values.Keys) { $Text = $Text.Replace("{$K}", [string]$Values[$K]) }
    return $Text
}

# Text -> HTML (maskiert, Zeilenumbrüche bleiben erhalten)
function ConvertTo-HtmlText {
    param([string]$Text)
    return ([System.Net.WebUtility]::HtmlEncode($Text) -replace "\r?\n", "<br>")
}

function New-HtmlTable {
    param([string[]]$Header, $Rows)

    $Th = '<th style="text-align:left;padding:4px 10px;border-bottom:2px solid #999;background:#f0f0f0">'
    $Td = '<td style="padding:4px 10px;border-bottom:1px solid #ddd;vertical-align:top">'
    $Sb = New-Object System.Text.StringBuilder
    [void]$Sb.Append('<table style="border-collapse:collapse;font-family:Segoe UI,Arial,sans-serif;font-size:10pt"><tr>')
    foreach ($H in $Header) { [void]$Sb.Append($Th + (ConvertTo-HtmlText $H) + '</th>') }
    [void]$Sb.Append('</tr>')
    foreach ($R in $Rows) {
        [void]$Sb.Append('<tr>')
        foreach ($C in $R) { [void]$Sb.Append($Td + (ConvertTo-HtmlText ([string]$C)) + '</td>') }
        [void]$Sb.Append('</tr>')
    }
    [void]$Sb.Append('</table>')
    return $Sb.ToString()
}

function New-HtmlMail {
    param([string[]]$Paragraphs, [string]$TableHtml = "", [string]$Footer = "")

    $Body = foreach ($P in $Paragraphs) { if ($P) { "<p>$(ConvertTo-HtmlText $P)</p>" } }
    $Foot = if ($Footer) { "<p style=""color:#777;font-size:9pt"">$(ConvertTo-HtmlText $Footer)</p>" } else { "" }
    return "<html><body style=""font-family:Segoe UI,Arial,sans-serif;font-size:10pt"">" +
           ($Body -join '') + $TableHtml + $Foot + "</body></html>"
}

# Vollständige Fehlermeldung inkl. innerer Ausnahmen (SmtpClient verpackt die Ursache)
function Get-ErrorText {
    param($Exception)
    if ($Exception -is [System.Management.Automation.MethodInvocationException] -and $Exception.InnerException) {
        $Exception = $Exception.InnerException
    }
    $Parts = @()
    while ($Exception) {
        if ($Parts -notcontains $Exception.Message) { $Parts += $Exception.Message }
        $Exception = $Exception.InnerException
    }
    return ($Parts -join ' -> ')
}

function Test-MailAddress {
    param([string]$Address)
    try   { return ((New-Object System.Net.Mail.MailAddress($Address)).Address -eq $Address.Trim()) }
    catch { return $false }
}

# Prüft die SMTP-Einstellungen und lädt das Passwort. $true = es kann gesendet werden.
function Initialize-Smtp {
    $S = $Config.Smtp
    $Script:SmtpCredential = $null

    if (-not $S.Server) { Write-LogMessage "SMTP: kein Server eingestellt (Smtp.Server)" "ERROR"; return $false }
    if (-not (Test-MailAddress $S.From)) {
        Write-LogMessage "SMTP: ungültige oder fehlende Absenderadresse (Smtp.From): '$($S.From)'" "ERROR"; return $false
    }
    if ([int]$S.Port -eq 465) {
        Write-LogMessage "SMTP: Port 465 (implizites SSL) wird nicht unterstützt - bitte Port 587 mit UseSsl = `$true verwenden" "WARN"
    }

    if ($S.User) {
        if ($S.PasswordFile -and (Test-Path -LiteralPath $S.PasswordFile)) {
            try {
                $Secure = ConvertTo-SecureString -String (Get-Content -LiteralPath $S.PasswordFile -Raw).Trim()
                $Script:SmtpCredential = New-Object System.Net.NetworkCredential($S.User, $Secure)
            }
            catch {
                Write-LogMessage ("SMTP: Passwortdatei '$($S.PasswordFile)' nicht lesbar (nur der Windows-Benutzer, " +
                    "der sie angelegt hat, kann sie lesen). Neu anlegen mit -SetSmtpPassword.") "ERROR"
                return $false
            }
        }
        elseif ($S.Password) {
            $Script:SmtpCredential = New-Object System.Net.NetworkCredential($S.User, [string]$S.Password)
        }
        else {
            Write-LogMessage "SMTP: Benutzer '$($S.User)' eingestellt, aber kein Passwort (-SetSmtpPassword oder Smtp.Password)" "ERROR"
            return $false
        }
    }

    # PS 5.1 / .NET Framework bietet TLS 1.2 nicht immer von selbst an
    [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor
        [System.Net.SecurityProtocolType]::Tls12

    $Auth = if ($S.User) { "Anmeldung als $($S.User)" } else { "ohne Anmeldung" }
    Write-LogMessage "SMTP: $($S.Server):$($S.Port), TLS: $($S.UseSsl), $Auth, Absender: $($S.From)"
    return $true
}

function Send-EplanMail {
    param([string[]]$To, [string]$Subject, [string]$HtmlBody, [string[]]$Attachments = @())

    $S      = $Config.Smtp
    $Utf8   = [System.Text.Encoding]::UTF8
    $Msg    = New-Object System.Net.Mail.MailMessage
    $Client = $null
    try {
        $Msg.From = New-Object System.Net.Mail.MailAddress($S.From, $S.FromName, $Utf8)
        foreach ($A in $To) { if ($A) { $Msg.To.Add($A) } }
        $Msg.Subject         = $Subject
        $Msg.SubjectEncoding = $Utf8
        $Msg.Body            = $HtmlBody
        $Msg.BodyEncoding    = $Utf8
        $Msg.IsBodyHtml      = $true
        foreach ($F in $Attachments) {
            if ($F -and (Test-Path -LiteralPath $F)) { $Msg.Attachments.Add((New-Object System.Net.Mail.Attachment($F))) }
        }

        $Client           = New-Object System.Net.Mail.SmtpClient($S.Server, [int]$S.Port)
        $Client.EnableSsl = [bool]$S.UseSsl
        $Client.Timeout   = [int]$S.TimeoutSeconds * 1000
        if ($Script:SmtpCredential) {
            $Client.UseDefaultCredentials = $false
            $Client.Credentials           = $Script:SmtpCredential
        }
        $Client.Send($Msg)
    }
    finally {
        $Msg.Dispose()
        if ($Client) { $Client.Dispose() }
    }
}

# Sendet oder protokolliert eine Mail. Liefert "Gesendet", "Fehler: ..." oder "Dry-Run".
function Invoke-Mail {
    param([string[]]$To, [string]$Subject, [string]$HtmlBody, [string[]]$Attachments = @(), [string]$What)

    if ($Config.DryRun) {
        Write-LogMessage "[DRY-RUN] $What an $($To -join ', '): $Subject"
        return "Dry-Run"
    }
    try {
        Send-EplanMail -To $To -Subject $Subject -HtmlBody $HtmlBody -Attachments $Attachments
        Write-LogMessage "$What gesendet an $($To -join ', ')"
        return "Gesendet"
    }
    catch {
        $Err = Get-ErrorText $_.Exception
        Write-LogMessage "$What an $($To -join ', ') fehlgeschlagen: $Err" "ERROR"
        return "Fehler: $Err"
    }
}

# Eine Mail pro Benutzer mit allen seinen Projekten (über alle Suchpfade).
# Liefert eine Zeile pro Benutzer mit dem Versandstatus.
function Send-UserMails {
    param($Projects)

    $Redirect = $Config.Mail.RedirectTo
    if ($Redirect) { Write-LogMessage "TESTBETRIEB: alle Benutzer-Mails gehen an $Redirect (Mail.RedirectTo)" "WARN" }

    $Groups = $Projects | Where-Object { $_.Email } | Group-Object Email | Sort-Object Name
    foreach ($G in $Groups) {
        $List   = @($G.Group | Sort-Object Projekt, Pfad)
        $Name   = ($List | Where-Object { $_.Name } | Select-Object -First 1).Name
        if (-not $Name) { $Name = $G.Name }
        $Today  = Get-Date
        $Values = @{ Name = $Name; Count = $List.Count; Date = $Today.ToString('yyyy-MM-dd')
                     Anzahl = $List.Count; Datum = $Today.ToString('dd.MM.yyyy') }

        # Die Mail an die Benutzer ist englisch (Tabellenkopf, Typ, Datum im ISO-Format)
        $Rows  = @(foreach ($P in $List) {
            $Type = if ($P.Typ -eq 'Archiv') { 'Archive' } else { 'Project' }
            , @($P.Projekt, $P.Geaendert.ToString('yyyy-MM-dd HH:mm'), $Type, $P.Pfad)
        })
        $Table = New-HtmlTable -Header 'Project', 'Last modified', 'Type', 'Path' -Rows $Rows
        $Body  = New-HtmlMail -Paragraphs @(
                     (Format-MailText $Config.Mail.Greeting $Values),
                     (Format-MailText $Config.Mail.Intro $Values)
                 ) -TableHtml $Table -Footer (Format-MailText $Config.Mail.Closing $Values)
        $Subject = Format-MailText $Config.Mail.Subject $Values

        if (-not (Test-MailAddress $G.Name)) {
            Write-LogMessage "Ungültige E-Mail-Adresse '$($G.Name)' - keine Mail" "WARN"
            $Status = "Ungültige Adresse"
        }
        elseif ($Redirect) {
            $Status = Invoke-Mail -To $Redirect -Subject "[TEST an $($G.Name)] $Subject" -HtmlBody $Body -What "Mail ($($List.Count) Projekte)"
        }
        else {
            $Status = Invoke-Mail -To $G.Name -Subject $Subject -HtmlBody $Body -What "Mail ($($List.Count) Projekte)"
        }

        [PSCustomObject]@{ Email = $G.Name; Name = $Name; Anzahl = $List.Count; Status = $Status }
    }
}

# Eine Übersichtsmail mit allen Projekten, gruppiert nach Benutzer
function Send-Overview {
    param($Projects, $Sent)

    $Values = @{ Datum = (Get-Date).ToString('dd.MM.yyyy'); Anzahl = @($Projects).Count }

    $SentRows = @(foreach ($R in $Sent) { , @($R.Email, $R.Name, $R.Anzahl, $R.Status) })
    $ProjRows = @(foreach ($P in ($Projects | Sort-Object { if ($_.Email) { 0 } else { 1 } }, Email, Projekt)) {
        , @($(if ($P.Email) { $P.Email } else { '(keine)' }), $P.Name, $P.Projekt, (Format-Date $P.Geaendert), $P.Typ, $P.Pfad, $P.Hinweis)
    })

    $Table = "<h3>Mails an die Benutzer</h3>" +
             (New-HtmlTable -Header 'E-Mail', 'Name', 'Projekte', 'Status' -Rows $SentRows) +
             "<h3>Alle Projekte</h3>" +
             (New-HtmlTable -Header 'E-Mail', 'Name', 'Projekt', 'Letzte Änderung', 'Typ', 'Pfad', 'Hinweis' -Rows $ProjRows)

    $Body = New-HtmlMail -Paragraphs @(
        ("Durchsucht: $($Config.SearchPath -join '; ')" +
         $(if ($Config.ExcludePath) { "`nAusgenommen: $($Config.ExcludePath -join '; ')" } else { "" })),
        "Projekte: $(@($Projects).Count), Benutzer: $(@($Sent).Count), ohne E-Mail: $(@($Projects | Where-Object { -not $_.Email }).Count)"
    ) -TableHtml $Table -Footer "Liste auch als CSV im Anhang."

    [void](Invoke-Mail -To $Config.Mail.OverviewTo -Subject (Format-MailText $Config.Mail.OverviewSubject $Values) `
        -HtmlBody $Body -Attachments @($Config.CsvPath) -What "Übersicht")
}

# -SetSmtpPassword: Passwort abfragen und verschlüsselt speichern
function Save-SmtpPassword {
    $File   = $Config.Smtp.PasswordFile
    $Secure = Read-Host "SMTP-Passwort für '$($Config.Smtp.User)' ($($Config.Smtp.Server))" -AsSecureString
    if ($Secure.Length -eq 0) { Write-Host "Kein Passwort eingegeben - nichts gespeichert." -ForegroundColor Yellow; return }

    ConvertFrom-SecureString -SecureString $Secure | Set-Content -LiteralPath $File -Encoding ASCII
    Write-Host "Passwort verschlüsselt gespeichert: $File" -ForegroundColor Green
    Write-Host "Lesbar nur für $env:USERDOMAIN\$env:USERNAME auf $env:COMPUTERNAME." -ForegroundColor Green
}

# ============================================================================
# HAUPTPROGRAMM
# ============================================================================

function Start-EplanArchiver {
    $OutDir = Split-Path $Config.LogPath
    if (-not (Test-Path -LiteralPath $OutDir)) { New-Item -Path $OutDir -ItemType Directory -Force | Out-Null }

    if ($SetSmtpPassword) { Save-SmtpPassword; return }

    Write-LogMessage "EPLAN Archiver gestartet$(if ($Config.DryRun) { ' (DRY-RUN: keine Mails, keine Dateien)' })"

    if ($TestMail) {
        if (Initialize-Smtp) {
            $Body = New-HtmlMail -Paragraphs @("Testmail des EPLAN Archivers.", "Server: $($Config.Smtp.Server):$($Config.Smtp.Port)")
            [void](Invoke-Mail -To $TestMail -Subject "EPLAN Archiver - Testmail" -HtmlBody $Body -What "Testmail")
        }
        return
    }

    if (-not $Config.SearchPath) { Write-LogMessage "Kein Suchpfad eingestellt (SearchPath)" "ERROR"; return }
    Write-LogMessage "Suchpfade:   $($Config.SearchPath -join '; ')"
    Write-LogMessage "Ausgenommen: $(if ($Config.ExcludePath) { $Config.ExcludePath -join '; ' } else { '-' })"

    # SMTP vor der (langen) Suche prüfen, damit Fehler sofort auffallen
    if (-not $Config.DryRun -and -not (Initialize-Smtp)) {
        Write-LogMessage "SMTP-Einstellungen unvollständig. Abbruch." "ERROR"
        return
    }

    $Script:SevenZipExe = Find-SevenZip
    if (-not $Script:SevenZipExe) { Write-LogMessage "7-Zip nicht gefunden - .zw1-Archive im 7z-Format können nicht gelesen werden" "WARN" }

    $Projects = @(Find-EplanProjects)
    Write-LogMessage "Gefunden: $($Projects.Count) Projekte/Archive"

    # CSV mit allen Projekten (Anhang der Übersichtsmail)
    $Csv = $Projects | Sort-Object Email, Projekt |
        Select-Object @{ n = 'E-Mail'; e = { $_.Email } }, Name, Projekt,
                      @{ n = 'Letzte Änderung'; e = { Format-Date $_.Geaendert } }, Typ, Pfad, Hinweis
    if (-not $Config.DryRun) {
        $Csv | Export-Csv -Path $Config.CsvPath -Delimiter ';' -Encoding UTF8 -NoTypeInformation
        Write-LogMessage "Liste erstellt: $($Config.CsvPath)"
    }

    $Sent = @(Send-UserMails -Projects $Projects)

    if ($Config.Mail.OverviewTo) { Send-Overview -Projects $Projects -Sent $Sent }
    else { Write-LogMessage "Keine Übersichtsmail (Mail.OverviewTo ist leer)" "WARN" }

    if ($Config.DryRun) {
        Write-Host ""
        Write-Host "=== Mails an die Benutzer ===" -ForegroundColor Cyan
        $Sent | Format-Table Email, Name, Anzahl -AutoSize | Out-String -Width 4096 | Write-Host
        Write-Host "=== Alle Projekte ===" -ForegroundColor Cyan
        $Csv | Format-Table 'E-Mail', Name, Projekt, 'Letzte Änderung', Hinweis -AutoSize | Out-String -Width 4096 | Write-Host
    }

    Write-LogMessage ("Fertig: $($Projects.Count) Projekte, $($Sent.Count) Benutzer, " +
        "$(@($Sent | Where-Object { $_.Status -eq 'Gesendet' }).Count) Mails gesendet, " +
        "$(@($Sent | Where-Object { $_.Status -like 'Fehler*' }).Count) Fehler")
}

Start-EplanArchiver

# ============================================================================
# VERWENDUNG
# ============================================================================
# Einrichtung (einmalig):
#   1. EplanArchiver.config.psd1 anpassen: SearchPath, ExcludePath, Smtp, Mail.OverviewTo
#   2. SMTP-Passwort verschlüsselt speichern:
#        .\EplanArchiver.ps1 -SetSmtpPassword
#   3. SMTP prüfen:
#        .\EplanArchiver.ps1 -TestMail "ich@firma.de"
#
# Aufruf:
#   .\EplanArchiver.ps1 -DryRun     nur anzeigen, was verschickt würde
#   .\EplanArchiver.ps1             Mails an alle Benutzer + Übersichtsmail
#
#   Suchpfade einmalig abweichend:
#   .\EplanArchiver.ps1 -Pfad "F:\Eplan" -Ausnehmen "F:\Eplan\Projekte2025"
#
# Probebetrieb: Mail.RedirectTo = 'ich@firma.de' -> alle Benutzer-Mails
# kommen bei dir an (Betreff enthält den eigentlichen Empfänger).
#
# Die E-Mail ist die des letzten Bearbeiters (Property-ID 3013). Als "letzte
# Änderung" zählt das Änderungsdatum aus der ProjectInfo.xml (ID 10023),
# ersatzweise das Dateidatum. .zw1-Archive (7z) brauchen 7-Zip.
#
# Nur Lesezugriff auf die Projekte. PowerShell 5.1+.
# ============================================================================
