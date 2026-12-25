# Installation mit Docker

Der Server läuft als Container unter Linux, am einfachsten neben Open WebUI auf demselben Docker-Host. Die Werkzeuge
sind dieselben wie unter Windows. Was im Betrieb anders ist, steht unter
[Unterschiede zu Windows](#unterschiede-zu-windows).

## Voraussetzungen

- Docker Engine mit Docker Compose, oder Docker Desktop, auf x64 oder ARM64
- Open WebUI ab 0.14.3
- Netzwerk: Open WebUI erreicht den Container, und der Container erreicht Open WebUI. Im selben Docker-Netz geht
  beides über die Namen der Container.
- Zugriff auf `ghcr.io`, um das Image zu laden

## Schritt 1: Image holen

Das Image liegt öffentlich in der Registry von GitHub, für x64 und ARM64:

```bash
docker pull ghcr.io/t3chsynergy/owui-documents-mcp:latest
```

`latest` ist der Stand von `main`. Eine Nummer wie `:0.6.0` hält eine Version fest. Das Image enthält das Programm,
die drei Beispielvorlagen und freie Schriften, siehe [Schriften](#schriften). Wer es lieber selbst baut, findet den Weg
unter [Image selbst bauen](#image-selbst-bauen).

## Schritt 2: Starten

Welcher der drei Wege passt, hängt davon ab, wie Open WebUI läuft. `Documents__OpenWebUiUrl` ist immer die Adresse,
unter der **dieser Container** Open WebUI erreicht. Im selben Docker-Netz sind das der Name des Containers von Open
WebUI und der Port im Container, nicht der nach außen veröffentlichte.

**Open WebUI läuft mit Docker Compose.** Der Dienst kommt in die vorhandene Datei, danach `docker compose up -d`:

```yaml
  owui-documents-mcp:
    image: ghcr.io/t3chsynergy/owui-documents-mcp:latest
    restart: unless-stopped
    environment:
      Documents__OpenWebUiUrl: http://open-webui:8080
      TZ: Europe/Berlin
```

Einen eigenen Port braucht der Server nicht, Open WebUI spricht ihn im Docker-Netz an. Wer beides neu aufsetzt oder es
erst ausprobieren will, nimmt das Beispiel [deploy/docker/compose.yaml](../deploy/docker/compose.yaml) aus dem
Repository:

```bash
git clone https://github.com/T3chSynergy/owui-documents-mcp.git
cd owui-documents-mcp
docker compose -f deploy/docker/compose.yaml up -d
```

**Open WebUI läuft als einzelner Container (`docker run`).** Container im Standardnetz von Docker finden sich nicht
über ihre Namen. Beide kommen deshalb in ein eigenes Netz:

```bash
docker network create owui
docker network connect owui open-webui
docker run -d --name owui-documents-mcp --restart unless-stopped --network owui \
    -e Documents__OpenWebUiUrl=http://open-webui:8080 -e TZ=Europe/Berlin \
    ghcr.io/t3chsynergy/owui-documents-mcp:latest
```

`open-webui` ist hier der Name des Containers von Open WebUI. Wird dieser Container neu angelegt, etwa bei einem
Update, gehört er wieder in das Netz: mit `--network owui` in seinem `docker run` oder erneut mit
`docker network connect`.

**Open WebUI läuft auf einem anderen Rechner.**

```bash
docker run -d --name owui-documents-mcp --restart unless-stopped -p 127.0.0.1:8080:8080 \
    -e Documents__OpenWebUiUrl=https://openwebui.firma.local -e TZ=Europe/Berlin \
    ghcr.io/t3chsynergy/owui-documents-mcp:latest
```

Der Container spricht nur HTTP, und der Port ist so nur auf dem Docker-Host selbst erreichbar. Davor gehört ein
Reverse Proxy mit HTTPS, denn jeder Aufruf trägt die Anmeldung einer Person.

In allen drei Fällen läuft der Server im Container ohne Rechte von root, als Benutzer mit der Nummer 1654. Er bewahrt
nichts auf und braucht kein eigenes Volume.

## Schritt 3: Konnektor in Open WebUI anlegen

Wie in [Schritt 3 der Anleitung für Windows](installation-windows.md#schritt-3-konnektor-in-open-webui-anlegen). Die
URL ist `http://owui-documents-mcp:8080/mcp`, wenn beide im selben Docker-Netz laufen, sonst die Adresse des Reverse
Proxys mit `/mcp` am Ende. `localhost` geht nicht: Im Container von Open WebUI meint das Open WebUI selbst.

## Schritt 4: Abnahme

- Aus dem Container von Open WebUI heraus den Zustand abfragen. Das prüft zugleich, dass Open WebUI den Server
  erreicht:

  ```bash
  # Docker Compose, hier mit dem Beispiel
  docker compose -f deploy/docker/compose.yaml exec open-webui curl -s http://owui-documents-mcp:8080/health/ready
  # einzelner Container
  docker exec open-webui curl -s http://owui-documents-mcp:8080/health/ready
  ```

  Die Antwort zeigt `"status":"ok"`, die Version von Open WebUI und die Zahl der Vorlagen. Läuft Open WebUI auf einem
  anderen Rechner, dieselbe Adresse über den Reverse Proxy abfragen.
- `docker ps` zeigt den Container als `healthy`.
- Im Chat prüfen wie in [Schritt 4 der Anleitung für Windows](installation-windows.md#schritt-4-abnahme).

## Einstellungen

Jede Einstellung aus der [Tabelle der Anleitung für Windows](installation-windows.md#einstellungen) lässt sich als
Umgebungsvariable setzen: `Documents__` und der Name, zum Beispiel `Documents__MaxFileMegabytes=100`. Dazu kommen:

| Variable | Vorgabe | Bedeutung |
| --- | --- | --- |
| `Documents__TemplatesDirectory` | `/templates` | Vorlagenordner im Container |
| `TZ` | UTC | Zeitzone, etwa `Europe/Berlin`. Kommentare und markierte Änderungen in Word tragen ihre Uhrzeit. |
| `ASPNETCORE_HTTP_PORTS` | `8080` | Port, auf dem der Server im Container horcht |

Eine Änderung gilt erst für einen neu angelegten Container: mit Docker Compose durch `docker compose up -d`, sonst
durch `docker rm -f owui-documents-mcp` und das `docker run` aus Schritt 2.

## Vorlagen

Ohne weitere Angabe sieht das Modell die drei Beispielvorlagen aus dem Image. Eigene Vorlagen liegen in einem Ordner
des Hosts, der nur lesbar nach `/templates` eingehängt wird, bei `docker run` mit `-v /pfad/vorlagen:/templates:ro`:

```yaml
    volumes:
      - ./vorlagen:/templates:ro
```

Dann gelten nur die Dateien aus diesem Ordner. Wer die Beispiele behalten will, kopiert `templates/beispiele` aus dem
Repository hinein. Der Ordner muss für den Benutzer 1654 lesbar sein. Änderungen gelten sofort, ohne Neustart. Wie eine
Vorlage aufgebaut ist, steht in [vorlagen.md](vorlagen.md).

## Schriften

Für Bilder von Folien und für Schaubilder aus Mermaid und SVG braucht der Server Schriften. Die Schriften von Office
sind nicht frei verfügbar. Das Image bringt deshalb freie Schriften mit denselben Maßen mit, damit Zeilen wie in Office
laufen:

| Schrift im Dokument | Schrift im Image |
| --- | --- |
| Calibri, Calibri Light | Carlito |
| Cambria | Caladea |
| Arial | Liberation Sans |
| Arial Narrow | Liberation Sans Narrow |
| Times New Roman | Liberation Serif |
| Courier New | Liberation Mono |

Die Buchstaben sehen etwas anders aus als im Original. Für Calibri Light gibt es keine eigene Entsprechung, sie
erscheint wie Calibri. Fehlt eine andere Schrift, etwa Segoe UI, Aptos oder die Hausschrift, nimmt der Server eine
ähnliche und sagt das dem Modell. Eigene Schriften kommen als Ordner mit `.ttf`- oder `.otf`-Dateien dazu, danach den
Container neu starten:

```yaml
    volumes:
      - ./schriften:/usr/local/share/fonts:ro
```

Die erzeugten Dateien selbst betrifft das nicht. Sie nennen nur den Namen der Schrift, und Office nimmt beim Öffnen
die echte.

## Update

```bash
docker compose -f deploy/docker/compose.yaml pull owui-documents-mcp
docker compose -f deploy/docker/compose.yaml up -d
```

Ohne Docker Compose: `docker pull ghcr.io/t3chsynergy/owui-documents-mcp:latest`, dann `docker rm -f owui-documents-mcp`
und das `docker run` aus Schritt 2. Der Server hat keinen eigenen Zustand. Einstellungen und Vorlagen liegen außerhalb
des Images und bleiben erhalten. Während des Wechsels sind die Werkzeuge einige Sekunden nicht erreichbar.

Das Image entsteht bei jeder Änderung auf `main` neu und enthält die .NET-Laufzeit von Microsoft vom Tag seines Baus.
Sicherheitsupdates dafür erscheinen monatlich. Wer darauf nicht bis zur nächsten Änderung warten will, baut das Image
selbst.

## Image selbst bauen

```bash
git clone https://github.com/T3chSynergy/owui-documents-mcp.git
cd owui-documents-mcp
docker build --pull -t owui-documents-mcp .
```

Dafür braucht es Docker Engine ab Version 23 und Zugriff auf `mcr.microsoft.com`, `api.nuget.org` und die Paketquellen
von Ubuntu. `--pull` holt die aktuelle .NET-Laufzeit. In den Beispielen steht dann `owui-documents-mcp` statt
`ghcr.io/t3chsynergy/owui-documents-mcp:latest`.

## Fehlersuche

Warnungen und Fehler stehen im Protokoll des Containers, mit denselben Nummern wie in der
[Tabelle der Anleitung für Windows](installation-windows.md#fehlersuche), etwa `OpenWebUiClient[2001]`:

```bash
docker logs --timestamps --tail 50 owui-documents-mcp
```

Mit Docker Compose heißt der Container anders, dort hilft `docker compose logs owui-documents-mcp`.

| Symptom | Ursache und Abhilfe |
| --- | --- |
| Der Container startet immer wieder neu | Eine Einstellung fehlt oder ist ungültig, meist `Documents__OpenWebUiUrl`. Die erste Zeile im Protokoll nennt sie. |
| `/health/ready` meldet `"openWebUi":null` | Der Container erreicht Open WebUI nicht. Stimmen der Name des Containers und der Port im Container? Laufen beide im selben Docker-Netz? |
| `/health/ready` meldet `"templates":null` | Der eingehängte Vorlagenordner ist für den Benutzer 1654 nicht lesbar. |
| `/health/ready` meldet `"templates":0` | Der eingehängte Ordner ist leer. Docker legt ihn leer an, wenn es ihn auf dem Host nicht gibt. |
| Der Konnektor lässt sich in Open WebUI nicht speichern oder zeigt keine Werkzeuge | In der URL steht `localhost` statt des Namens des Containers, oder `/mcp` fehlt am Ende. |
| Kommentare in Word tragen eine falsche Uhrzeit | `TZ` ist nicht gesetzt, der Container rechnet dann in UTC. |
| Folien sehen im Bild anders aus als in PowerPoint, und das Modell nennt eine fehlende Schrift | Die Schrift einhängen, siehe [Schriften](#schriften). |

Alles, was Open WebUI und das Modell betrifft, steht in der
[Fehlersuche der Anleitung für Windows](installation-windows.md#fehlersuche).

## Unterschiede zu Windows

- Warnungen und Fehler stehen im Protokoll des Containers statt im Ereignisprotokoll.
- Bilder von Folien und Schaubilder entstehen mit den freien Schriften aus dem Image, nicht mit denen von Windows.
- HTTPS übernimmt ein Reverse Proxy, wenn die Verbindung das Docker-Netz verlässt.
- Vorlagen von einem Fileserver hängt der Docker-Host ein und gibt sie als Ordner an den Container weiter.
- Ein Installationsskript gibt es nicht. Ein Update ist ein neues Image.

## Entfernen

```bash
docker compose -f deploy/docker/compose.yaml down    # einzeln gestartet: docker rm -f owui-documents-mcp
docker image rm ghcr.io/t3chsynergy/owui-documents-mcp:latest
```

`down` entfernt im Beispiel auch den Container von Open WebUI, dessen Daten im Volume bleiben erhalten. Den Konnektor in
Open WebUI unter **Einstellungen > Integrationen** entfernen.
