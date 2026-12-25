# Installation auf Windows Server

Der Server läuft als ASP.NET-Core-Anwendung im IIS, entweder in einer vorhandenen Website oder als eigene Website. Er
kann auf demselben Server wie Open WebUI laufen oder auf einem anderen. Für den Betrieb als Container gibt es eine
eigene Anleitung: [installation-docker.md](installation-docker.md).

## Voraussetzungen

- Windows Server mit einem lokalen Administratorkonto für die Installation
- IIS. Fehlende Windows-Features installiert das Skript nach.
- [.NET 10 Hosting Bundle](https://dotnet.microsoft.com/download/dotnet/10.0), **nach** dem IIS installiert (sonst
  das Hosting Bundle einmal reparieren)
- Netzwerk: Open WebUI erreicht den IIS per HTTPS, und der IIS erreicht Open WebUI.
- für eine eigene Website: ein DNS-Name (z. B. `owui-documents.firma.local`) und ein Zertifikat dafür im Speicher
  „Computer → Eigene Zertifikate“

Ein Dienstkonto, eine Datenbank oder Microsoft Office sind nicht nötig.

## Schritt 1: Programm holen

Das Artefakt `owui-documents-mcp` aus dem letzten erfolgreichen Lauf der „PR-Checks“ auf `main` herunterladen (GitHub →
Actions) und nach `C:\Install\owui-documents-mcp` entpacken. Es enthält das Installationsskript und im Ordner `app` das
Programm.

Oder selbst bauen, mit dem .NET SDK 10 im Repository:

```powershell
dotnet publish src/OwuiDocumentsMcp -c Release -r win-x64 -o C:\Install\owui-documents-mcp\app
Copy-Item deploy\windows\Install-OwuiDocumentsMcp.ps1 C:\Install\owui-documents-mcp
```

## Schritt 2: Installieren

PowerShell oder PowerShell ISE als Administrator öffnen und die Sperre der heruntergeladenen Dateien aufheben:

```powershell
Get-ChildItem -Recurse C:\Install\owui-documents-mcp | Unblock-File
Set-Location C:\Install\owui-documents-mcp
```

**In einer vorhandenen Website.** Bindungen, Zertifikat und die übrigen Anwendungen der Site bleiben unverändert:

```powershell
.\Install-OwuiDocumentsMcp.ps1 -SiteName 'Default Web Site' -AppPath /owui-documents `
    -OpenWebUiUrl https://openwebui.firma.local
```

**Als eigene Website** mit eigenem Namen und Zertifikat:

```powershell
.\Install-OwuiDocumentsMcp.ps1 -HostName owui-documents.firma.local -CertificateThumbprint <Fingerabdruck> `
    -OpenWebUiUrl https://openwebui.firma.local
```

`-OpenWebUiUrl` ist die Adresse, unter der **dieser Server** Open WebUI erreicht. Alle Parameter erklärt
`Get-Help .\Install-OwuiDocumentsMcp.ps1 -Detailed`.

Das Skript kopiert das Programm nach `C:\Program Files\owui-documents-mcp`, schreibt die Einstellungen, legt den App-Pool
`owui-documents-mcp` und den Vorlagenordner `C:\ProgramData\owui-documents-mcp\templates` an und ruft den Server zur Probe
auf. Am Ende nennt es die **URL für Open WebUI**, zum Beispiel `https://server.firma.local/owui-documents/mcp`. Findet die
Prüfung ein Problem, zeigt es die passenden Einträge aus dem Ereignisprotokoll und endet mit Exit-Code 1.

Der App-Pool läuft unter seiner eigenen Identität (`ApplicationPoolIdentity`) und darf nur das Programm und die Vorlagen
lesen. Wer dort von Hand ein Dienstkonto einträgt, behält es bei Updates.

## Schritt 3: Konnektor in Open WebUI anlegen

1. Als Admin **Einstellungen > Integrationen** öffnen, bei **Konnektoren** auf **+** klicken und **MCP** wählen.
2. Ausfüllen:
   - **Name:** zum Beispiel `Dokumente`
   - **Verbindungs-ID:** zum Beispiel `docs`. Sie steht vor jedem Werkzeugnamen, etwa `docs_read_xlsx`.
   - **URL:** die Adresse aus Schritt 2, mit `/mcp` am Ende
   - **Authentifizierung: Sitzung** (englisch „Session“)
3. Über **Zugriff** festlegen, wer den Konnektor benutzen darf, dann speichern.
4. Im Chat unter **+ > Werkzeuge** einschalten. Dauerhaft geht das in den Einstellungen des jeweiligen Modells.

Mit „Sitzung“ gibt Open WebUI die Anmeldung der jeweiligen Person weiter. Mit einer anderen Einstellung lehnt der Server
alle Aufrufe ab.

**Zertifikat einer internen Zertifizierungsstelle:** Open WebUI prüft Zertifikate nicht mit dem Windows-Speicher, sondern
mit seiner eigenen Liste. Stammt das Zertifikat des IIS von einer internen Stelle, bekommt Open WebUI deren
Stammzertifikat als PEM-Datei über die Umgebungsvariable `AIOHTTP_CLIENT_SSL_CERT_FILE` und wird neu gestartet. Die Datei
gilt dann für alle ausgehenden Verbindungen von Open WebUI. Gehen dort auch Verbindungen ins Internet, muss sie die
öffentlichen Stammzertifikate ebenfalls enthalten.

## Schritt 4: Abnahme

- `https://server.firma.local/owui-documents/health/ready` zeigt `"status":"ok"`, die Version von Open WebUI und die Zahl der
  Vorlagen.
- Im Chat „Welche Vorlagen gibt es?“ fragen. Das Modell nennt die drei Beispiele.
- Eine Excel-Datei mit Formeln anhängen und nach einer Formel fragen.
- „Erstelle mit der Vorlage Angebot ein Angebot über zwei Tage Beratung zu je 1.000 €.“ Die Datei erscheint zum
  Herunterladen und lässt sich in Excel öffnen.

## Einstellungen

`C:\Program Files\owui-documents-mcp\appsettings.Production.json`, Abschnitt `Documents`. Das Installationsskript schreibt die
ersten beiden Werte. Alles andere trägt man bei Bedarf von Hand ein, ein Update lässt es stehen.

| Einstellung | Vorgabe | Bedeutung |
| --- | --- | --- |
| `OpenWebUiUrl` | – | Adresse von Open WebUI aus Sicht dieses Servers |
| `TemplatesDirectory` | `C:\ProgramData\owui-documents-mcp\templates` | Vorlagenordner |
| `PublicUrl` | leer | Adresse von Open WebUI im Browser. Ohne sie sind Download-Links relativ, was im Chat genügt. |
| `Language` | `de-DE` | Sprache für die Rechtschreibprüfung in neuen Dokumenten |
| `ReviewAuthor` | `KI-Assistent` | Name, unter dem Kommentare und markierte Änderungen in Word erscheinen |
| `MaxFileMegabytes` | `50` | größte Datei, die geladen wird |
| `MaxUnpackedMegabytes` | `500` | größter Inhalt nach dem Entpacken, Schutz vor präparierten Dateien |
| `MaxOutputCharacters` | `40000` | längste Antwort eines Lesewerkzeugs. Bei Modellen mit kleinem Kontext verringern. |
| `MaxParallelDocuments` | `4` | so viele Dokumente werden gleichzeitig bearbeitet, weitere warten |
| `ProcessUploads` | `false` | neue Dateien in Open WebUI zusätzlich für die Suche (RAG) aufbereiten |
| `UseProxy` | `false` | Open WebUI über den Proxy des Systems ansprechen |

```json
{
  "Documents": {
    "OpenWebUiUrl": "https://openwebui.firma.local",
    "TemplatesDirectory": "C:\\ProgramData\\owui-documents-mcp\\templates",
    "MaxFileMegabytes": 100
  }
}
```

Nach einer Änderung den App-Pool neu starten: `Restart-WebAppPool owui-documents-mcp`.

### Vorlagen auf einem Fileserver

Mit `-TemplatesDirectory \\fs01\Vorlagen\OpenWebUI` liest der Server die Vorlagen von einer Freigabe. Leserechte braucht dort das
Computerkonto des Servers (`FIRMA\SERVER$`), auf der Freigabe und im Dateisystem. So können Fachbereiche ihre Vorlagen
selbst pflegen, ohne Rechte auf dem Server.

## Update

Das neue Artefakt wie in Schritt 1 und 2 holen (alten Inhalt von `C:\Install\owui-documents-mcp` vorher löschen) und das
Skript mit derselben Website erneut starten:

```powershell
.\Install-OwuiDocumentsMcp.ps1 -SiteName 'Default Web Site' -AppPath /owui-documents
```

Bei einer eigenen Website `-HostName` und `-CertificateThumbprint` wie bei der Installation angeben. Einstellungen und Vorlagen
bleiben erhalten. Während das Skript die Dateien austauscht, sind die Werkzeuge einige Sekunden nicht erreichbar.

Ein erneuertes Zertifikat trägt man genauso ein: Skript mit dem neuen Fingerabdruck starten.

## Fehlersuche

Warnungen und Fehler stehen im Ereignisprotokoll „Anwendung“ unter der Quelle `owui-documents-mcp`, Startfehler unter
`IIS AspNetCore Module V2` und `.NET Runtime`:

```powershell
Get-WinEvent -FilterHashtable @{ LogName = 'Application'; ProviderName = 'owui-documents-mcp' } -MaxEvents 10 | Format-List TimeCreated, Message
```

| Ereignis | Bedeutung |
| --- | --- |
| 2001 | Open WebUI ist nicht erreichbar. |
| 2002 | Open WebUI hat eine Anfrage abgelehnt oder weitergeleitet. |
| 2003 | Eine Vorlage oder ihre YAML-Datei ist fehlerhaft. Die Meldung nennt den Grund. |
| 2004, 2005 | Der Vorlagenordner oder eine Vorlage ist nicht lesbar. |
| 2006 | Unerwarteter Fehler in einem Werkzeug, bitte als Issue melden (ohne interne Angaben). |

| Symptom | Ursache und Abhilfe |
| --- | --- |
| HTTP 500.19 beim Aufruf | Das Hosting Bundle fehlt oder kam vor dem IIS auf den Server: reparieren, dann `iisreset`. |
| HTTP 500.30 oder 503 | Der Server startet nicht, meist wegen einer ungültigen Einstellung. Das Ereignisprotokoll nennt sie. |
| `/health/ready` meldet `"openWebUi":null` | Open WebUI ist von diesem Server aus nicht erreichbar: Adresse, Firewall und Zertifikat prüfen. |
| `/health/ready` meldet `"templates":null` | Der Vorlagenordner fehlt, oder der App-Pool darf ihn nicht lesen. |
| Statt des Servers antwortet eine andere Anwendung | Die Website leitet alles weiter (URL Rewrite). Den Pfad `/owui-documents` dort ausnehmen oder eine eigene Website verwenden. |
| Der Konnektor lässt sich in Open WebUI nicht speichern oder zeigt keine Werkzeuge | URL ohne `/mcp` am Ende, oder Open WebUI vertraut dem Zertifikat nicht (Schritt 3). |
| Das Modell meldet, dass keine Anmeldedaten ankommen | Im Konnektor steht die Authentifizierung nicht auf „Sitzung“. |
| Das Modell meldet mitten in einer langen Antwort eine abgelaufene Sitzung | Eine Sitzung gilt 15 Minuten. Nachricht erneut senden oder in Open WebUI `ACCESS_TOKEN_MAX_AGE` erhöhen. `ENABLE_BEARER_SESSIONS` darf dort nicht auf `false` stehen. |
| Das Modell sagt, es könne Bilder oder Folien nicht sehen | Das Modell versteht keine Bilder, oder in Open WebUI ist bei ihm die Fähigkeit „Vision“ ausgeschaltet. |
| Eine Präsentation sieht in der Vorschau von Open WebUI falsch aus, etwa mit schwarzer Schrift auf dunklem Grund | Die Vorschau zeigt Folien nur vereinfacht. Die Datei herunterladen und in PowerPoint ansehen. |
| Folien sehen im Bild anders aus als in PowerPoint, und das Modell nennt eine fehlende Schrift | Die Schrift auf dem Server installieren, und zwar „für alle Benutzer“. Danach den App-Pool neu starten. |
| Das Modell benutzt die Werkzeuge nicht | Im Chat unter **+ > Werkzeuge** einschalten. „Function Calling“ darf nicht auf „Legacy“ stehen, und das Modell muss Werkzeuge beherrschen. |
| Ein lokal betriebenes Modell ruft Werkzeuge falsch oder gar nicht auf, obwohl sie eingeschaltet sind | Das Kontextfenster des Modells ist zu klein eingestellt, der Anfang der Anfrage mit den Werkzeugen geht verloren. Das Fenster vergrößern oder in Open WebUI die „Werkzeugsuche“ einschalten, siehe [Benutzen](../README.md#benutzen). |

## Deinstallation

```powershell
Import-Module WebAdministration
Remove-WebApplication -Site 'Default Web Site' -Name owui-documents   # eigene Website: Remove-Website owui-documents-mcp
Remove-WebAppPool owui-documents-mcp
Remove-Item -Recurse 'C:\Program Files\owui-documents-mcp'
Remove-EventLog -Source owui-documents-mcp
# Vorlagen nur löschen, wenn sie nicht mehr gebraucht werden:
# Remove-Item -Recurse C:\ProgramData\owui-documents-mcp
```

Den Konnektor in Open WebUI unter **Einstellungen > Integrationen** entfernen.
