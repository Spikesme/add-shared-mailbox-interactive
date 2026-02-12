<#
.SYNOPSIS
    Interaktives PowerShell‑Skript zum Anlegen und Konfigurieren einer Shared Mailbox in Exchange Online.

.DESCRIPTION
    – Erstellt eine Shared Mailbox (New-Mailbox -Shared)
    – Validiert SMTP‑Adresse & Alias, prüft Accepted Domains
    – Optional: zusätzliche Proxy‑Adressen
    – Optional: Mitglieder für FullAccess (mit/ohne AutoMapping)
    – Optional: Berechtigungen SendAs & SendOnBehalf
    – Optional: Regional-/Spracheinstellungen (z. B. de-DE, Zeitzone)
    – Optional: Ausblenden aus Adresslisten (GAL)
    – Ausführliches Logging & Zusammenfassung

.REQUIREMENTS
    – PowerShell 5.1 oder 7.x
    – Modul ExchangeOnlineManagement (EXO V3+)
    – Berechtigungen in Exchange Online

.NOTES
    Autor: (füge dich hier ein)
    Datum: 2025‑08‑25
#>

# -------------------------- Hilfsfunktionen --------------------------
function Ensure-Module {
    param(
        [Parameter(Mandatory)] [string]$Name,
        [Version]$MinimumVersion = [Version]'3.0.0'
    )
    $mod = Get-Module -ListAvailable -Name $Name | Sort-Object Version -Descending | Select-Object -First 1
    if (-not $mod -or $mod.Version -lt $MinimumVersion) {
        Write-Host "Installiere Modul '$Name' (mind. $MinimumVersion) für aktuellen Benutzer..." -ForegroundColor Yellow
        try {
            Install-Module -Name $Name -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
        } catch {
            Write-Error "Installation des Moduls '$Name' fehlgeschlagen: $($_.Exception.Message)"
            throw
        }
    }
    Import-Module $Name -ErrorAction Stop
}

function Read-NonEmpty {
    param([string]$Prompt)
    do {
        $v = Read-Host $Prompt
    } until (-not [string]::IsNullOrWhiteSpace($v))
    $v.Trim()
}

function Read-YesNo {
    param(
        [string]$Prompt,
        [bool]$Default = $true
    )
    $suffix = if ($Default) { '[J/n]' } else { '[j/N]' }
    while ($true) {
        $a = Read-Host "$Prompt $suffix"
        if ([string]::IsNullOrWhiteSpace($a)) { return $Default }
        switch ($a.Trim().ToLowerInvariant()) {
            'j' { return $true }
            'y' { return $true }
            'ja' { return $true }
            'n' { return $false }
            'nein' { return $false }
            default { Write-Host 'Bitte j oder n eingeben.' -ForegroundColor Yellow }
        }
    }
}

function Read-List {
    param(
        [string]$Prompt,
        [string]$Separator = ','
    )
    $raw = Read-Host "$Prompt (getrennt durch '$Separator', leer = keine)"
    if ([string]::IsNullOrWhiteSpace($raw)) { return @() }
    $raw.Split($Separator) | ForEach-Object { $_.Trim() } | Where-Object { $_ }
}

function Test-IsValidSmtp {
    param([string]$Address)
    try {
        [void]([System.Net.Mail.MailAddress]::new($Address))
        return $true
    } catch { return $false }
}

function Resolve-Recipients {
    <#
        Nimmt eine Liste von UPNs/Aliasen/SMTPs/DisplayNames und versucht passende Empfänger zu finden.
        Gibt gefundene Identitäten (PrimarySmtpAddress) zurück. Nicht gefundene werden geloggt.
    #>
    param([string[]]$Inputs)
    $results = @()
    foreach ($i in $Inputs) {
        $ident = $null
        try { $ident = (Get-ExoRecipient -Identity $i -ErrorAction Stop).PrimarySmtpAddress } catch {}
        if (-not $ident) {
            try {
                $ident = (Get-ExoRecipient -Filter "PrimarySmtpAddress -eq '$i'" -ErrorAction Stop | Select-Object -First 1).PrimarySmtpAddress
            } catch {}
        }
        if (-not $ident) {
            try { $ident = (Get-ExoRecipient -Filter "Alias -eq '$i'" -ErrorAction Stop | Select-Object -First 1).PrimarySmtpAddress } catch {}
        }
        if (-not $ident) {
            try { $ident = (Get-ExoRecipient -Filter "DisplayName -eq '$($i.Replace("'","''"))'" -ErrorAction Stop | Select-Object -First 1).PrimarySmtpAddress } catch {}
        }
        if ($ident) { $results += $ident } else { Write-Warning "Empfänger nicht gefunden: $i" }
    }
    $results | Select-Object -Unique
}

function Add-FullAccess {
    param(
        [Parameter(Mandatory)] [string]$MailboxIdentity,
        [Parameter(Mandatory)] [string[]]$Trustees,
        [bool]$AutoMapping = $true
    )
    foreach ($t in $Trustees) {
        try {
            Write-Host "➕ FullAccess: $t" -ForegroundColor Cyan
            Add-MailboxPermission -Identity $MailboxIdentity -User $t -AccessRights FullAccess -AutoMapping:$AutoMapping -InheritanceType All -Confirm:$false -ErrorAction Stop | Out-Null
        } catch {
            Write-Warning "FullAccess für $t fehlgeschlagen: $($_.Exception.Message)"
        }
    }
}

function Add-SendAs {
    param(
        [Parameter(Mandatory)] [string]$MailboxIdentity,
        [Parameter(Mandatory)] [string[]]$Trustees
    )
    foreach ($t in $Trustees) {
        try {
            Write-Host "➕ SendAs: $t" -ForegroundColor Cyan
            Add-RecipientPermission -Identity $MailboxIdentity -Trustee $t -AccessRights SendAs -Confirm:$false -ErrorAction Stop | Out-Null
        } catch {
            Write-Warning "SendAs für $t fehlgeschlagen: $($_.Exception.Message)"
        }
    }
}

function Set-SendOnBehalf {
    param(
        [Parameter(Mandatory)] [string]$MailboxIdentity,
        [Parameter(Mandatory)] [string[]]$Trustees
    )
    try {
        Write-Host "⚙️  GrantSendOnBehalfTo setzen..." -ForegroundColor Cyan
        Set-Mailbox -Identity $MailboxIdentity -GrantSendOnBehalfTo $Trustees -ErrorAction Stop
    } catch {
        Write-Warning "GrantSendOnBehalfTo fehlgeschlagen: $($_.Exception.Message)"
    }
}

function Add-ProxyAddresses {
    param(
        [Parameter(Mandatory)] [string]$MailboxIdentity,
        [Parameter(Mandatory)] [string[]]$Addresses
    )
    if (-not $Addresses -or $Addresses.Count -eq 0) { return }
    $toAdd = @()
    foreach ($a in $Addresses) {
        if (-not (Test-IsValidSmtp $a)) { Write-Warning "Ungültige Adresse übersprungen: $a"; continue }
        $toAdd += "smtp:$a"
    }
    if ($toAdd.Count -gt 0) {
        try {
            Write-Host "➕ Proxy‑Adressen hinzufügen..." -ForegroundColor Cyan
            Set-Mailbox -Identity $MailboxIdentity -EmailAddresses @{add=$toAdd} -ErrorAction Stop
        } catch {
            Write-Warning "Proxy‑Adressen konnten nicht gesetzt werden: $($_.Exception.Message)"
        }
    }
}

# -------------------------- Start Transcript --------------------------
$logDir = Join-Path $env:USERPROFILE 'Documents'
$logPath = Join-Path $logDir ("SharedMailbox_Create_" + (Get-Date -Format 'yyyyMMdd_HHmmss') + '.log')
Start-Transcript -Path $logPath -Append | Out-Null

try {
    # -------------------------- Vorbereitungen --------------------------
    Ensure-Module -Name ExchangeOnlineManagement -MinimumVersion '3.0.0'
    try {
        if (-not (Get-ConnectionInformation 2>$null)) {
            Write-Host 'Verbinde zu Exchange Online...' -ForegroundColor Green
            Connect-ExchangeOnline -ShowBanner:$false | Out-Null
        }
    } catch {
        Write-Host 'Verbinde zu Exchange Online...' -ForegroundColor Green
        Connect-ExchangeOnline -ShowBanner:$false | Out-Null
    }

    $acceptedDomains = @()
    try { $acceptedDomains = (Get-AcceptedDomain | Where-Object {$_.DomainType -ne 'Authoritative' -or $_.DomainName -ne 'onmicrosoft.com'}).DomainName } catch {}
    if (-not $acceptedDomains -or $acceptedDomains.Count -eq 0) {
        # Fallback: trotzdem weiter – Validierung fällt dann milder aus.
        Write-Warning 'Konnte keine Accepted Domains ermitteln. Domain-Validierung wird übersprungen.'
    }

    # -------------------------- Eingaben --------------------------
    Write-Host "\n=== Shared Mailbox anlegen ===" -ForegroundColor Green

    $displayName = Read-NonEmpty 'Anzeigename der Shared Mailbox'
    $name        = Read-NonEmpty 'Name (Mailbox-Objektname)'

    do {
        $primarySmtp = Read-NonEmpty 'Primäre SMTP-Adresse (z. B. shared@firma.de)'
        if (-not (Test-IsValidSmtp $primarySmtp)) { Write-Host 'Ungültige SMTP‑Adresse.' -ForegroundColor Yellow; continue }
        $domain = $primarySmtp.Split('@')[-1]
        if ($acceptedDomains -and ($acceptedDomains -notcontains $domain)) {
            Write-Host "Warnung: $domain ist nicht in den Accepted Domains." -ForegroundColor Yellow
            if (-not (Read-YesNo 'Trotzdem verwenden?')) { $primarySmtp = $null }
        }
    } until ($primarySmtp)

    $alias = Read-NonEmpty 'Alias (mailNickname, ohne @)'

    $addProxies = Read-YesNo 'Zusätzliche Proxy‑Adressen hinzufügen?'
    $proxyAddresses = @()
    if ($addProxies) {
        $proxyAddresses = Read-List 'Zusätzliche SMTP‑Adressen eingeben'
    }

    $setRegional = Read-YesNo 'Regionaleinstellungen setzen (Sprache/Zeitzone)?'
    $language = 'de-DE'; $timeZone = 'W. Europe Standard Time'
    if ($setRegional) {
        $language = Read-NonEmpty 'Sprache (z. B. de-DE)'
        $timeZone = Read-NonEmpty 'Zeitzone (z. B. W. Europe Standard Time)'
    }

    $hideFromGal = Read-YesNo 'Mailbox aus Adresslisten (GAL) ausblenden?'

    $doFullAccess = Read-YesNo 'FullAccess-Berechtigungen vergeben?'
    $faUsers = @(); $faAutoMap = $true
    if ($doFullAccess) {
        $faInputs = Read-List 'Benutzer/Gruppen für FullAccess (UPN/Alias/SMTP/Name)'
        $faUsers = Resolve-Recipients -Inputs $faInputs
        $faAutoMap = Read-YesNo 'AutoMapping aktivieren?' $true
    }

    $doSendAs = Read-YesNo 'SendAs-Berechtigungen vergeben?'
    $saUsers = @()
    if ($doSendAs) {
        $saInputs = Read-List 'Benutzer/Gruppen für SendAs'
        $saUsers = Resolve-Recipients -Inputs $saInputs
    }

    $doSendOnBehalf = Read-YesNo 'SendOnBehalf (Senden im Auftrag von) setzen?'
    $sobUsers = @()
    if ($doSendOnBehalf) {
        $sobInputs = Read-List 'Benutzer/Gruppen für SendOnBehalf'
        $sobUsers = Resolve-Recipients -Inputs $sobInputs
    }

    # -------------------------- Erstellung --------------------------
    Write-Host "\nErstelle Shared Mailbox..." -ForegroundColor Green
    try {
        $exists = $null
        try { $exists = Get-ExoMailbox -Identity $primarySmtp -ErrorAction Stop } catch {}
        if ($exists) { throw "Es existiert bereits eine Mailbox mit $primarySmtp" }

        New-Mailbox -Shared -Name $name -DisplayName $displayName -PrimarySmtpAddress $primarySmtp -Alias $alias -ErrorAction Stop | Out-Null
        Write-Host 'Mailbox erstellt.' -ForegroundColor Green
    } catch {
        Write-Error "Erstellung fehlgeschlagen: $($_.Exception.Message)"
        throw
    }

    # Kurze Wartezeit, bis Objekt bereit ist
    Start-Sleep -Seconds 5

    # -------------------------- Konfiguration --------------------------
    if ($proxyAddresses.Count -gt 0) { Add-ProxyAddresses -MailboxIdentity $primarySmtp -Addresses $proxyAddresses }

    if ($hideFromGal) {
        try {
            Write-Host 'Ausblenden aus Adresslisten...' -ForegroundColor Cyan
            Set-Mailbox -Identity $primarySmtp -HiddenFromAddressListsEnabled $true -ErrorAction Stop
        } catch { Write-Warning "Hide from GAL fehlgeschlagen: $($_.Exception.Message)" }
    }

    if ($setRegional) {
        try {
            Write-Host 'Regionaleinstellungen setzen...' -ForegroundColor Cyan
            Set-MailboxRegionalConfiguration -Identity $primarySmtp -Language $language -TimeZone $timeZone -LocalizeDefaultFolderName -ErrorAction Stop
        } catch { Write-Warning "Regionaleinstellungen fehlgeschlagen: $($_.Exception.Message)" }
    }

    if ($faUsers.Count -gt 0) { Add-FullAccess -MailboxIdentity $primarySmtp -Trustees $faUsers -AutoMapping:$faAutoMap }
    if ($saUsers.Count -gt 0) { Add-SendAs -MailboxIdentity $primarySmtp -Trustees $saUsers }
    if ($sobUsers.Count -gt 0) { Set-SendOnBehalf -MailboxIdentity $primarySmtp -Trustees $sobUsers }

    # -------------------------- Zusammenfassung --------------------------
    Write-Host "\n=== Zusammenfassung ===" -ForegroundColor Green
    $summary = [PSCustomObject]@{
        DisplayName   = $displayName
        Name          = $name
        PrimarySMTP   = $primarySmtp
        Alias         = $alias
        Proxies       = ($proxyAddresses -join ', ')
        HiddenFromGAL = $hideFromGal
        Regional      = if ($setRegional) { "$language, $timeZone" } else { '—' }
        FullAccess    = if ($faUsers)  { $faUsers -join ', ' } else { '—' }
        AutoMapping   = if ($doFullAccess) { $faAutoMap } else { '—' }
        SendAs        = if ($saUsers)  { $saUsers -join ', ' } else { '—' }
        SendOnBehalf  = if ($sobUsers) { $sobUsers -join ', ' } else { '—' }
        Logfile       = $logPath
    }
    $summary | Format-List | Out-Host

    Write-Host "\nFertig. Log: $logPath" -ForegroundColor Green

    Write-Host "\nHinweis:" -ForegroundColor DarkGray
    Write-Host " – Shared Mailboxes benötigen i. d. R. keine Lizenz (<50 GB, kein mobiles Login)." -ForegroundColor DarkGray
    Write-Host " – Für Archiv / >50 GB / In‑Place Hold ggf. Lizenz zuweisen." -ForegroundColor DarkGray

} finally {
    Stop-Transcript | Out-Null
}
