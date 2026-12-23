#Requires -Version 5.1
#Requires -RunAsAdministrator
<#
.SYNOPSIS
    Installiert oder aktualisiert owui-documents-mcp im IIS.

.DESCRIPTION
    Auszuführen als lokaler Administrator auf einem Windows Server. Das Skript
    ist idempotent: Mit einem neueren Stand erneut ausgeführt, aktualisiert es
    die Programmdateien. Einstellungen und Vorlagen bleiben erhalten.

    Schritte:

    1. IIS mit Anwendungsinitialisierung und Verwaltungsskripten installieren
       (Windows-Features), ASP.NET Core Module V2 (Hosting Bundle) prüfen.
    2. Programmdateien nach <InstallDir> kopieren (App-Pool dafür kurz anhalten).
    3. appsettings.Production.json schreiben (Adresse von Open WebUI,
       Vorlagenordner). Weitere Einstellungen darin bleiben unverändert.
    4. App-Pool "owui-documents-mcp": ohne .NET-CLR, startet mit dem Server,
       kein Leerlauf-Timeout. Er läuft unter seiner eigenen Identität
       (ApplicationPoolIdentity) und braucht keine besonderen Rechte.
    5. Vorlagenordner mit den Beispielvorlagen anlegen, falls er fehlt. Ändern
       dürfen ihn Administratoren, der App-Pool darf nur lesen.
    6. Entweder als Anwendung in einer vorhandenen Website (-SiteName, z. B.
       https://server.firma.local/owui-documents/mcp): Bindungen und Zertifikat
       der Site bleiben unverändert.
       Oder als eigene Website "owui-documents-mcp" (-HostName) mit
       HTTPS-Bindung (Zertifikat aus "Eigene Zertifikate" des Computers).
       Beides mit anonymer Anmeldung im IIS, denn die Anmeldung prüft der Server
       selbst mit dem Token, das Open WebUI mitschickt.
    7. Aufruf prüfen: Läuft der Server, findet er die Vorlagen und erreicht er
       Open WebUI?

    Das Skript baut den Server nicht selbst. Den fertigen Stand enthält das
    Artefakt "owui-documents-mcp" aus GitHub Actions, zusammen mit diesem Skript.

.PARAMETER OpenWebUiUrl
    Adresse, unter der dieser Server Open WebUI erreicht, z. B.
    https://openwebui.firma.local. Nur bei der ersten Installation nötig.

.PARAMETER SiteName
    Vorhandene Website im IIS, in der der Server als Anwendung angelegt wird,
    z. B. "Default Web Site". Ohne -SiteName legt das Skript eine eigene
    Website an (-HostName).

.PARAMETER AppPath
    Mit -SiteName: Pfad der Anwendung in der Site. Vorgabe: /owui-documents.

.PARAMETER HostName
    Ohne -SiteName: DNS-Name der eigenen Website, z. B. "owui-documents.firma.local".
    Mit -SiteName optional: Name für die Adresse am Ende (Vorgabe: Hostname aus
    der Bindung der Site, sonst der FQDN des Servers).

.PARAMETER CertificateThumbprint
    Nur eigene Website: Fingerabdruck des Zertifikats für HostName
    (Cert:\LocalMachine\My). Ohne Angabe nur mit -AllowHttp (Test-Server).

.PARAMETER Port
    Nur eigene Website: Port der Bindung. Vorgabe: 443 (mit -AllowHttp: 80).

.PARAMETER AllowHttp
    Nur eigene Website, nur für Test-Server: HTTP-Bindung statt HTTPS.

.PARAMETER TemplatesDirectory
    Eigener Vorlagenordner, auch als UNC-Pfad. Er muss vorhanden sein, und der
    App-Pool braucht dort Leserechte (auf einer Freigabe das Computerkonto).
    Vorgabe: C:\ProgramData\owui-documents-mcp\templates.

.PARAMETER ProgramPath
    Ordner mit dem veröffentlichten Server (enthält OwuiDocumentsMcp.dll).
    Vorgabe: der Ordner "app" neben diesem Skript, wie im Artefakt.

.PARAMETER InstallDir
    Programmordner. Vorgabe: C:\Program Files\owui-documents-mcp.

.PARAMETER SkipTest
    Den Aufruf am Ende nicht prüfen.

.EXAMPLE
    .\Install-OwuiDocumentsMcp.ps1 -SiteName 'Default Web Site' -OpenWebUiUrl https://openwebui.firma.local

    Als Anwendung in einer vorhandenen Website.

.EXAMPLE
    .\Install-OwuiDocumentsMcp.ps1 -HostName owui-documents.firma.local -CertificateThumbprint 3A1F... `
        -OpenWebUiUrl https://openwebui.firma.local

    Als eigene Website mit eigenem DNS-Namen.
#>
[CmdletBinding()]
param(
    [string] $OpenWebUiUrl,

    [string] $SiteName,

    [string] $AppPath = '/owui-documents',

    [string] $HostName,

    [string] $CertificateThumbprint,

    [int] $Port = 0,

    [switch] $AllowHttp,

    [string] $TemplatesDirectory,

    [string] $ProgramPath,

    [string] $InstallDir = (Join-Path $env:ProgramFiles 'owui-documents-mcp'),

    [switch] $SkipTest
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

$name = 'owui-documents-mcp'  # App-Pool, eigene Website und Quelle im Ereignisprotokoll
$poolPath = "IIS:\AppPools\$name"
$defaultTemplates = Join-Path $env:ProgramData "$name\templates"
$settingsFile = Join-Path $InstallDir 'appsettings.Production.json'

function Write-Step([string] $Message) {
    Write-Host ''
    Write-Host "==> $Message" -ForegroundColor Cyan
}

function Write-Info([string] $Message) { Write-Host "    $Message" }

function Write-Ok([string] $Message) { Write-Host "    OK: $Message" -ForegroundColor Green }

function Get-Answer([string] $Url) {
    # Liefert Status und Text der Antwort, auch bei einem Fehlerstatus wie 503.
    try {
        $response = Invoke-WebRequest -Uri $Url -UseBasicParsing -TimeoutSec 60
        return [pscustomobject]@{ Status = [int]$response.StatusCode; Text = [string]$response.Content }
    }
    catch [System.Net.WebException] {
        if (-not $_.Exception.Response) { throw }
        $reader = New-Object System.IO.StreamReader ($_.Exception.Response.GetResponseStream())
        return [pscustomobject]@{ Status = [int]$_.Exception.Response.StatusCode; Text = $reader.ReadToEnd() }
    }
}

# 0. Angaben prüfen -----------------------------------------------------------
if ($SiteName) {
    if ($CertificateThumbprint -or $AllowHttp -or $Port) {
        throw ('-CertificateThumbprint, -AllowHttp und -Port gelten nur für eine eigene Website. ' +
            'Mit -SiteName bleiben Bindungen und Zertifikat der Site unverändert.')
    }
    $appName = $AppPath.Trim('/')
    if ($appName -notmatch '^[A-Za-z0-9._-]+$') {
        throw "-AppPath '$AppPath' ist ungültig. Erlaubt ist ein Pfadteil wie /owui-documents."
    }
}
else {
    if (-not $HostName) {
        throw 'Entweder -SiteName (Anwendung in einer vorhandenen Website) oder -HostName (eigene Website) angeben.'
    }
    if (-not $CertificateThumbprint -and -not $AllowHttp) {
        throw 'Ohne -CertificateThumbprint nur mit -AllowHttp (Test-Server). Im Betrieb immer HTTPS verwenden.'
    }
    if ($CertificateThumbprint -and -not (Test-Path -LiteralPath "Cert:\LocalMachine\My\$CertificateThumbprint")) {
        throw "Zertifikat $CertificateThumbprint nicht in Cert:\LocalMachine\My gefunden."
    }
    if ($Port -eq 0) { $Port = if ($CertificateThumbprint) { 443 } else { 80 } }
}

if (-not $ProgramPath) { $ProgramPath = Join-Path $PSScriptRoot 'app' }
if (-not (Test-Path -LiteralPath (Join-Path $ProgramPath 'OwuiDocumentsMcp.dll'))) {
    throw ("In '$ProgramPath' fehlt OwuiDocumentsMcp.dll. Bitte das Skript aus dem entpackten Artefakt starten " +
        'oder mit -ProgramPath den Ordner aus "dotnet publish" angeben.')
}
$ProgramPath = (Resolve-Path -LiteralPath $ProgramPath).Path

# Vorhandene Einstellungen lesen, bevor sich etwas ändert.
$settings = [pscustomobject]@{}
if (Test-Path -LiteralPath $settingsFile) {
    $settings = Get-Content -LiteralPath $settingsFile -Raw -Encoding UTF8 | ConvertFrom-Json
}
if (-not $settings.PSObject.Properties['Documents']) {
    $settings | Add-Member -NotePropertyName Documents -NotePropertyValue ([pscustomobject]@{})
}
$documents = $settings.Documents
$oldUrl = if ($documents.PSObject.Properties['OpenWebUiUrl']) { $documents.OpenWebUiUrl }
$oldTemplates = if ($documents.PSObject.Properties['TemplatesDirectory']) { $documents.TemplatesDirectory }

if (-not $OpenWebUiUrl) { $OpenWebUiUrl = $oldUrl }
if ($OpenWebUiUrl -notmatch '^https?://[^/\s]+') {
    throw 'Bitte mit -OpenWebUiUrl die Adresse von Open WebUI angeben, z. B. https://openwebui.firma.local.'
}
if (-not $TemplatesDirectory) { $TemplatesDirectory = if ($oldTemplates) { $oldTemplates } else { $defaultTemplates } }
if ($TemplatesDirectory -ne $defaultTemplates -and -not (Test-Path -LiteralPath $TemplatesDirectory)) {
    throw "Den Vorlagenordner '$TemplatesDirectory' gibt es nicht. Bitte zuerst anlegen."
}

# 1. IIS ----------------------------------------------------------------------
Write-Step 'IIS und ASP.NET Core Module'
if (Get-Command Install-WindowsFeature -ErrorAction SilentlyContinue) {
    # Web-AppInit: Anwendungsinitialisierung (preloadEnabled), damit schon der erste Aufruf schnell ist.
    $features = 'Web-Server', 'Web-AppInit', 'Web-Scripting-Tools', 'Web-Mgmt-Console'
    $missing = @($features | Where-Object { -not (Get-WindowsFeature -Name $_).Installed })
    if ($missing) {
        Write-Info "Installiere Windows-Features: $($missing -join ', ') (dauert oft einige Minuten) ..."
        # Fortschrittsbalken hier zeigen, sonst sieht die Installation wie ein Hänger aus.
        $ProgressPreference = 'Continue'
        $result = Install-WindowsFeature -Name $missing
        $ProgressPreference = 'SilentlyContinue'
        if (-not $result.Success) { throw "Install-WindowsFeature ist fehlgeschlagen ($($result.ExitCode))." }
        if ($result.RestartNeeded -eq 'Yes') {
            Write-Warning 'Windows meldet: Neustart nötig, damit die Features vollständig aktiv sind.'
        }
    }
    Write-Ok 'IIS mit Anwendungsinitialisierung ist installiert.'
}
else {
    Write-Warning ('Install-WindowsFeature fehlt (kein Windows Server?). IIS, Anwendungsinitialisierung ' +
        'und die IIS-Verwaltungsskripte müssen installiert sein.')
}
$ancm = Join-Path $env:ProgramFiles 'IIS\Asp.Net Core Module\V2\aspnetcorev2.dll'
if (-not (Test-Path -LiteralPath $ancm)) {
    throw ('Das ASP.NET Core Module V2 fehlt. Bitte das ".NET 10 Hosting Bundle" installieren ' +
        '(https://dotnet.microsoft.com/download/dotnet/10.0, "Hosting Bundle") und das Skript erneut starten.')
}
Write-Ok 'ASP.NET Core Module V2 ist installiert.'
Import-Module WebAdministration

if ($SiteName) {
    if (-not (Test-Path "IIS:\Sites\$SiteName")) {
        $names = (Get-Website | ForEach-Object { $_.Name }) -join ', '
        throw "Die Website '$SiteName' gibt es nicht. Vorhanden: $names"
    }
    if (Get-WebVirtualDirectory -Site $SiteName -Name $appName) {
        throw "In '$SiteName' gibt es '/$appName' schon als virtuelles Verzeichnis. Bitte anderen -AppPath wählen."
    }
}
# Ein App-Pool kann nur eine ASP.NET-Core-Anwendung ausführen. Nach einem Wechsel der Adresse muss die alte weg.
$target = if ($SiteName) { "$SiteName/$appName" } else { "$name/" }
$others = @(Get-Website | ForEach-Object {
        $site = $_
        if ($site.applicationPool -eq $name) { "$($site.name)/" }
        Get-WebApplication -Site $site.name | Where-Object { $_.applicationPool -eq $name } |
            ForEach-Object { "$($site.name)$($_.path)" }
    } | Where-Object { $_ -ne $target })
if ($others) {
    throw ("Der Server ist schon unter '$($others -join "', '")' eingerichtet. Bitte dieselben Angaben wie bei der " +
        'Installation verwenden oder den alten Eintrag zuerst im IIS-Manager entfernen.')
}

# 2. Programmdateien ----------------------------------------------------------
Write-Step "Programmdateien nach $InstallDir"
$poolExists = Test-Path $poolPath
if ($poolExists -and (Get-WebAppPoolState -Name $name).Value -ne 'Stopped') {
    Stop-WebAppPool -Name $name -ErrorAction SilentlyContinue
    for ($i = 0; $i -lt 60 -and (Get-WebAppPoolState -Name $name).Value -ne 'Stopped'; $i++) { Start-Sleep -Seconds 1 }
}
if (-not (Test-Path -LiteralPath $InstallDir)) { New-Item -ItemType Directory -Path $InstallDir | Out-Null }
# /MIR ohne die Einstellungen des Servers und ohne Logs
& robocopy.exe $ProgramPath $InstallDir /MIR /R:10 /W:1 /NFL /NDL /NJH /NJS /NP /XF appsettings.Production.json /XD logs | Out-Null
if ($LASTEXITCODE -ge 8) { throw "robocopy ist fehlgeschlagen (Exit-Code $LASTEXITCODE)." }
Write-Ok 'kopiert.'

# 3. Einstellungen ------------------------------------------------------------
Write-Step 'Einstellungen (appsettings.Production.json)'
if ($OpenWebUiUrl -eq $oldUrl -and $TemplatesDirectory -eq $oldTemplates) {
    Write-Ok "$settingsFile bleibt unverändert."
}
else {
    $documents | Add-Member -NotePropertyName OpenWebUiUrl -NotePropertyValue $OpenWebUiUrl -Force
    $documents | Add-Member -NotePropertyName TemplatesDirectory -NotePropertyValue $TemplatesDirectory -Force
    [IO.File]::WriteAllText($settingsFile, ($settings | ConvertTo-Json -Depth 10), (New-Object Text.UTF8Encoding $false))
    Write-Ok "$settingsFile geschrieben."
}
if (-not [Diagnostics.EventLog]::SourceExists($name)) { [Diagnostics.EventLog]::CreateEventSource($name, 'Application') }
Write-Ok "Warnungen und Fehler stehen im Ereignisprotokoll 'Anwendung' unter der Quelle $name."

# 4. App-Pool -----------------------------------------------------------------
Write-Step "App-Pool '$name'"
# Die Identität bleibt bei Updates unverändert, falls dort ein eigenes Dienstkonto eingetragen wurde.
if (-not $poolExists) { New-WebAppPool -Name $name | Out-Null }
Set-ItemProperty $poolPath -Name managedRuntimeVersion -Value ''
Set-ItemProperty $poolPath -Name autoStart -Value $true
Set-ItemProperty $poolPath -Name startMode -Value 'AlwaysRunning'
Set-ItemProperty $poolPath -Name processModel.idleTimeout -Value ([TimeSpan]::Zero)
Write-Ok 'ohne .NET-CLR, startet mit dem Server, kein Leerlauf-Timeout.'

# 5. Vorlagen -----------------------------------------------------------------
Write-Step 'Vorlagenordner'
if (Test-Path -LiteralPath $TemplatesDirectory) {
    Write-Ok "$TemplatesDirectory ist vorhanden und bleibt unverändert."
}
else {
    # Das Konto des App-Pools ist gleich nach dem Anlegen manchmal noch nicht bekannt.
    $poolSid = $null
    for ($i = 0; -not $poolSid; $i++) {
        try {
            $account = New-Object System.Security.Principal.NTAccount 'IIS AppPool', $name
            $poolSid = $account.Translate([System.Security.Principal.SecurityIdentifier]).Value
        }
        catch {
            if ($i -ge 20) { throw }
            Start-Sleep -Seconds 1
        }
    }
    New-Item -ItemType Directory -Path $TemplatesDirectory | Out-Null
    # Vererbung aus: SYSTEM und Administratoren Vollzugriff, der App-Pool nur Lesen. Sonst dürfte unter
    # C:\ProgramData jedes Konto des Servers Vorlagen ablegen.
    $grants = '*S-1-5-18:(OI)(CI)F', '*S-1-5-32-544:(OI)(CI)F', "*${poolSid}:(OI)(CI)RX"
    & icacls.exe $TemplatesDirectory /inheritance:r /grant:r @grants | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "icacls ist fehlgeschlagen (Exit-Code $LASTEXITCODE)." }
    Copy-Item -Path (Join-Path $InstallDir 'templates\*') -Destination $TemplatesDirectory -Recurse
    Write-Ok "$TemplatesDirectory mit den Beispielvorlagen angelegt."
}

# 6. Website bzw. Anwendung ---------------------------------------------------
if ($SiteName) {
    Write-Step "Anwendung '/$appName' in der Website '$SiteName'"
    $location = "$SiteName/$appName"
    $appItem = "IIS:\Sites\$SiteName\$appName"
    if (-not (Get-WebApplication -Site $SiteName -Name $appName)) {
        New-WebApplication -Site $SiteName -Name $appName -PhysicalPath $InstallDir -ApplicationPool $name | Out-Null
        Write-Ok "Anwendung /$appName angelegt."
    }
    else {
        Set-ItemProperty $appItem -Name physicalPath -Value $InstallDir
        Set-ItemProperty $appItem -Name applicationPool -Value $name
        Write-Ok "Anwendung /$appName ist vorhanden, Pfad und App-Pool gesetzt."
    }
    # Anwendung beim Start des App-Pools laden, nicht erst beim ersten Aufruf.
    Set-ItemProperty $appItem -Name preloadEnabled -Value $true

    # Adresse aus der Bindung der Site (HTTPS bevorzugt)
    $binding = @(Get-WebBinding -Name $SiteName | Where-Object { $_.protocol -in 'https', 'http' } |
            Sort-Object { $_.protocol -ne 'https' }) | Select-Object -First 1
    if (-not $binding) { throw "Die Website '$SiteName' hat keine HTTP- oder HTTPS-Bindung." }
    $protocol = $binding.protocol
    $parts = $binding.bindingInformation.Split(':')
    $Port = [int]$parts[-2]
    if (-not $HostName) {
        $HostName = if ($parts[-1]) { $parts[-1] } else { [Net.Dns]::GetHostEntry($env:COMPUTERNAME).HostName }
    }
    Write-Ok "Bindungen und Zertifikat der Site bleiben unverändert ($protocol, Port $Port)."
}
else {
    Write-Step "Website '$name'"
    $location = $name
    $protocol = if ($CertificateThumbprint) { 'https' } else { 'http' }
    if (-not (Test-Path "IIS:\Sites\$name")) {
        # SslFlags 1 = SNI: Der Port 443 bleibt für andere Websites mit eigenen Zertifikaten frei.
        New-Website -Name $name -PhysicalPath $InstallDir -ApplicationPool $name -HostHeader $HostName -Port $Port `
            -Ssl:($protocol -eq 'https') -SslFlags ([int]($protocol -eq 'https')) | Out-Null
    }
    else {
        Set-ItemProperty "IIS:\Sites\$name" -Name physicalPath -Value $InstallDir
        Set-ItemProperty "IIS:\Sites\$name" -Name applicationPool -Value $name
    }
    $binding = Get-WebBinding -Name $name -Protocol $protocol -HostHeader $HostName -Port $Port
    if (-not $binding) {
        New-WebBinding -Name $name -Protocol $protocol -HostHeader $HostName -Port $Port `
            -SslFlags ([int]($protocol -eq 'https')) | Out-Null
        $binding = Get-WebBinding -Name $name -Protocol $protocol -HostHeader $HostName -Port $Port
    }
    if ($protocol -eq 'https') { $binding.AddSslCertificate($CertificateThumbprint, 'My') }
    Set-ItemProperty "IIS:\Sites\$name" -Name applicationDefaults.preloadEnabled -Value $true
    Write-Ok "Bindung $protocol, $HostName, Port $Port."
}
if ($protocol -ne 'https') {
    Write-Warning 'Die Adresse beginnt mit http://. Anmeldung und Dokumente gehen dann unverschlüsselt durchs Netz.'
}

# Die Anmeldung prüft der Server selbst. Windows-Anmeldung würde Open WebUI aussperren.
$authentication = 'system.webServer/security/authentication'
$psPath = 'MACHINE/WEBROOT/APPHOST'
Set-WebConfigurationProperty -PSPath $psPath -Location $location -Name enabled -Value $true `
    -Filter "$authentication/anonymousAuthentication"
$windows = Get-WebConfigurationProperty -PSPath $psPath -Location $location -Name enabled `
    -Filter "$authentication/windowsAuthentication"
if ($windows -and $windows.Value) {
    Set-WebConfigurationProperty -PSPath $psPath -Location $location -Name enabled -Value $false `
        -Filter "$authentication/windowsAuthentication"
}
Write-Ok 'Anonyme Anmeldung im IIS, die Sitzung aus Open WebUI prüft der Server selbst.'

$startedAt = Get-Date
Start-WebAppPool -Name $name
$ownerSite = if ($SiteName) { $SiteName } else { $name }
if ((Get-Website -Name $ownerSite).State -ne 'Started') {
    if ($SiteName) { Write-Warning "Die Website '$SiteName' läuft nicht. Der Server ist erst mit ihr erreichbar." }
    else { Start-Website -Name $name }
}

# 7. Aufruf prüfen ------------------------------------------------------------
$isDefaultPort = ($protocol -eq 'https' -and $Port -eq 443) -or ($protocol -eq 'http' -and $Port -eq 80)
$baseUrl = "${protocol}://$HostName" + $(if (-not $isDefaultPort) { ":$Port" }) + $(if ($SiteName) { "/$appName" })
$isWorking = $true
if (-not $SkipTest) {
    Write-Step 'Aufruf prüfen'
    $isWorking = $false
    $url = "$baseUrl/health/ready"
    $health = $null
    try {
        $answer = Get-Answer $url
        # Eine andere Anwendung kann dieselbe Adresse abfangen, dann kommt kein JSON oder keines von diesem Server.
        try { $health = $answer.Text | ConvertFrom-Json } catch { $health = $null }
        if (-not $health -or -not $health.PSObject.Properties['templates']) {
            $health = $null
            Write-Warning "$url antwortet mit Status $($answer.Status), aber nicht als owui-documents-mcp."
        }
    }
    catch {
        Write-Warning "$url antwortet nicht: $($_.Exception.Message)"
    }
    if ($health) {
        Write-Ok "Version $($health.version) läuft."
        if ($health.openWebUi) { Write-Ok "Open WebUI $($health.openWebUi) unter $OpenWebUiUrl ist erreichbar." }
        else { Write-Warning "Open WebUI ist unter $OpenWebUiUrl nicht erreichbar. Bitte Adresse, Firewall und Zertifikat prüfen." }
        if ($null -ne $health.templates) { Write-Ok "$($health.templates) Vorlagen gefunden." }
        else { Write-Warning "Der App-Pool kann $TemplatesDirectory nicht lesen. Bitte die Rechte prüfen." }
        $isWorking = $health.openWebUi -and $null -ne $health.templates
    }
    if (-not $isWorking) {
        $providers = $name, 'IIS AspNetCore Module V2', '.NET Runtime'
        $events = @(Get-WinEvent -FilterHashtable @{ LogName = 'Application'; StartTime = $startedAt } `
                -ErrorAction SilentlyContinue | Where-Object { $_.ProviderName -in $providers -and $_.Level -in 1, 2, 3 } |
                Select-Object -First 3)
        foreach ($entry in $events) {
            Write-Info ''
            Write-Info "Ereignisprotokoll, $($entry.ProviderName), $($entry.TimeCreated):"
            Write-Info (($entry.Message -split "`r?`n" | Select-Object -First 12) -join "`n    ")
        }
    }
}

Write-Step $(if ($isWorking) { 'Fertig' } else { 'Installiert, aber noch nicht einsatzbereit (siehe Warnungen)' })
Write-Info "URL für Open WebUI: $baseUrl/mcp"
Write-Info "Programm:           $InstallDir"
Write-Info "Einstellungen:      $settingsFile"
Write-Info "Vorlagen:           $TemplatesDirectory"

# Exit-Code von robocopy nicht an den Aufrufer durchreichen
if ($isWorking) { exit 0 } else { exit 1 }
