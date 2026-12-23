# owui-documents-mcp

Ein MCP-Server für [Open WebUI](https://github.com/open-webui/open-webui) ab Version 0.14.3. Er gibt dem
Sprachmodell Werkzeuge, um Word-, Excel- und PowerPoint-Dateien (`.docx`, `.xlsx`, `.pptx`) wirklich zu lesen, neu
zu erstellen und dabei Vorlagen zu verwenden.

- **Lesen, was im Dokument steckt.** Bei Excel sieht das Modell Formeln und ihre Ergebnisse, Tabellen, Namen,
  Diagramme, bedingte Formate, Eingaberegeln, Kommentare und Fehlerwerte. Bei Word kommen Gliederung,
  Formatvorlagen, Listen, Tabellen, Kopf- und Fußzeilen, Felder, Fußnoten, Kommentare und nachverfolgte Änderungen
  dazu, bei PowerPoint Layouts, Platzhalter, Tabellen, Diagrammdaten und Notizen.
- **Erstellen mit echten Office-Elementen.** Es entstehen Formeln, Formatvorlagen, Listen, Inhaltsverzeichnisse und
  bearbeitbare Diagramme statt Bildern oder nachgebautem Text. Excel-Formeln werden geprüft und mit LibreOffice
  berechnet, damit das Modell Fehler sofort sieht und korrigieren kann.
- **Vorlagen anwenden.** Eine Vorlage kommt aus dem Vorlagenordner des Servers oder als Datei aus dem Chat.
- **Vorhandene Dateien bearbeiten.** Das Ergebnis ist immer eine neue Datei, das Original bleibt unverändert.

Die Dateien liegen in Open WebUI. Der Server holt und speichert sie über dessen API im Namen der Person, die gerade
chattet, und bewahrt selbst nichts auf.

## Starten

Voraussetzung ist Docker mit Compose.

```bash
git clone https://github.com/T3chSynergy/owui-documents-mcp.git
cd owui-documents-mcp
OWUI_BASE_URL=http://host.docker.internal:3000 docker compose up -d --build
curl http://localhost:8000/health
```

`OWUI_BASE_URL` ist die Adresse von Open WebUI **aus Sicht des MCP-Containers**:

| Open WebUI läuft | `OWUI_BASE_URL` | URL des MCP-Servers in Open WebUI |
|---|---|---|
| in einem eigenen Container mit `-p 3000:8080` | `http://host.docker.internal:3000` | `http://host.docker.internal:8000/mcp` |
| im selben Docker-Netz unter dem Namen `open-webui` | `http://open-webui:8080` | `http://owui-documents-mcp:8000/mcp` |
| auf einem anderen Rechner | `https://chat.example.com` | `http://<dieser-rechner>:8000/mcp` |

`host.docker.internal` gibt es unter Linux nur, wenn der Open-WebUI-Container mit
`--add-host=host.docker.internal:host-gateway` gestartet wurde. Im selben Docker-Netz ist die Freigabe von Port 8000
in der `docker-compose.yml` nicht nötig und kann entfallen.

Ein kleineres Image ohne LibreOffice baut `docker compose build --build-arg LIBREOFFICE=false`. Neue Excel-Dateien
enthalten dann nur die Formeln. Excel berechnet sie beim Öffnen, die Vorschau in Open WebUI zeigt aber keine
Ergebnisse, und das Modell erfährt nichts von Formelfehlern.

## In Open WebUI einbinden

1. Als Admin **Einstellungen > Integrationen** öffnen, bei **Konnektoren** auf **+** klicken und **MCP** wählen.
2. Ausfüllen:
   - **Name:** zum Beispiel `Dokumente`
   - **Verbindungs-ID:** zum Beispiel `docs`. Sie steht vor jedem Werkzeugnamen, etwa `docs_read_xlsx`.
   - **URL:** siehe Tabelle oben, mit `/mcp` am Ende
   - **Authentifizierung: Sitzung** (englisch „Session“)
3. Über **Zugriff** festlegen, wer den Konnektor benutzen darf, dann speichern.
4. Im Chat unter **+ > Werkzeuge** einschalten. Dauerhaft geht das in den Einstellungen des jeweiligen Modells.

Mit „Sitzung“ gibt Open WebUI die Anmeldung der jeweiligen Person weiter. Dadurch sieht das Modell genau die Dateien,
die diese Person auch selbst öffnen darf.

Das Modell muss Werkzeuge aufrufen können. Der Parameter „Function Calling“ des Modells sollte auf dem Standard
stehen und nicht auf „Legacy“.

Danach genügen normale Bitten im Chat, zum Beispiel:

- „Erkläre mir, wie in der angehängten Kalkulation der Deckungsbeitrag berechnet wird. Stimmen die Formeln?“
- „Erstelle ein Angebot für die Müller AG über zwei Tage Beratung zu je 1.200 €. Nimm unsere Vorlage.“
- „Mach aus dem Protokoll eine Präsentation mit fünf Folien im Design der angehängten Datei.“

## Werkzeuge

| Werkzeug | Aufgabe |
|---|---|
| `list_templates` | Vorlagen des Servers mit Beschreibung und benötigten Angaben |
| `inspect_document` | Aufbau einer Datei oder Vorlage, immer der erste Schritt |
| `read_xlsx` | Zellen mit Werten, Formeln und Ergebnissen, auf Wunsch mit Formaten |
| `read_docx` | Text Block für Block mit Formatvorlagen, Tabellen, Kommentaren und Änderungen |
| `read_pptx` | Folien mit allen Formen, Tabellen, Diagrammdaten und Notizen |
| `create_docx` | Word-Datei aus Markdown, aus einer Vorlage oder als bearbeitete Kopie |
| `create_xlsx` | Excel-Datei mit Formeln, Tabellen und Diagrammen, aus einer Vorlage oder als bearbeitete Kopie |
| `create_pptx` | Präsentation mit Text, Tabellen, Diagrammen und Bildern, aus einer Vorlage oder als bearbeitete Kopie |

## Vorlagen

Jede Office-Datei im Ordner `templates/` ist eine Vorlage, auch `.dotx`, `.xltx` und `.potx`. Unterordner sind erlaubt.
Änderungen gelten sofort, ein Neustart ist nicht nötig. Drei Beispiele liegen in `templates/beispiele/`: ein Angebot
in Excel, ein Geschäftsbrief in Word und ein Foliendesign in PowerPoint.

Alternativ hängt man eine eigene Datei an den Chat an und bittet das Modell, sie als Vorlage zu verwenden.

### Platzhalter

Platzhalter schreibt man direkt in die Datei. Sie behalten die Formatierung ihrer Umgebung.

| Schreibweise | Bedeutung |
|---|---|
| `{{datum}}` | ein einzelner Wert |
| `{{kunde.name}}` | ein Wert aus einer Gruppe |
| `{{positionen.preis}}` | in einer Tabellenzeile: Die Zeile wird für jeden Eintrag der Liste wiederholt |
| `{{positionen.#}}` | laufende Nummer des Eintrags |
| `{{content}}` | nur Word: Hier kommt der frei formulierte Text hin |

In Excel wandern Formeln, Summen, Diagramme und bedingte Formate mit, wenn Zeilen dazukommen. Steht ein Platzhalter
allein in einer Zelle, werden Zahlen und Daten als echte Werte eingetragen. In Word lassen sich außerdem
Inhaltssteuerelemente über ihren Titel oder ihr Tag füllen.

Eine Vorlage ohne Platzhalter liefert nur das Design: Formatvorlagen, Kopf- und Fußzeilen, Seitenränder oder
Folienlayouts. Ihr Inhalt gilt in Word und PowerPoint als Beispieltext und wird ersetzt.

### Beschreibung für das Modell

Eine YAML-Datei mit demselben Namen neben der Vorlage hilft dem Modell bei der Auswahl und beim Ausfüllen. Alle
Angaben sind freiwillig:

```yaml
# templates/angebot.yaml gehört zu templates/angebot.xlsx
title: Angebot
description: Angebot mit Positionen und Mehrwertsteuer, für Neukunden.
usage: Einzelpreise netto eintragen. Summen rechnet die Vorlage selbst.
placeholders:
  kunde.name: Firma des Kunden
  positionen: Liste mit leistung, menge, einheit und einzelpreis
# Nur nötig, wenn die Automatik falsch liegt: true behält den Inhalt der Vorlage, false ersetzt ihn.
keep_content: true
# Nur Word: eigene Formatvorlagen für einzelne Elemente. Möglich sind title, heading1 bis heading6, paragraph,
# bullet, number, quote, code, table und tabletext.
styles:
  table: Firmentabelle
```

## Konfiguration

Alle Einstellungen sind Umgebungsvariablen.

| Variable | Standard | Bedeutung |
|---|---|---|
| `OWUI_BASE_URL` | – | Adresse von Open WebUI aus Sicht des Servers, **erforderlich** |
| `OWUI_PUBLIC_URL` | leer | Adresse von Open WebUI im Browser. Ohne sie sind Download-Links relativ, was im Chat genügt |
| `TEMPLATES_DIR` | `/templates` | Vorlagenordner |
| `DOCUMENT_LANGUAGE` | `de-DE` | Sprache für die Rechtschreibprüfung in neuen Dokumenten |
| `MAX_FILE_MB` | `50` | größte Datei, die geladen wird |
| `MAX_UNPACKED_MB` | `500` | größte entpackte Datei, Schutz vor Zip-Bomben |
| `MAX_OUTPUT_CHARS` | `40000` | längste Antwort eines Lesewerkzeugs. Bei Modellen mit kleinem Kontext verringern |
| `RECALCULATE` | `true` | Formeln mit LibreOffice berechnen |
| `RECALC_TIMEOUT` | `60` | Sekunden, nach denen die Berechnung abbricht |
| `SOFFICE_PATH` | automatisch | Pfad zu LibreOffice |
| `OWUI_PROCESS_UPLOADS` | `false` | neue Dateien in Open WebUI zusätzlich für die Suche (RAG) aufbereiten |
| `HOST`, `PORT` | `0.0.0.0`, `8000` | Adresse des Servers |
| `OWUI_API_KEY`, `MCP_API_KEY` | leer | festes Dienstkonto statt Sitzung, siehe unten |

### Festes Dienstkonto

Ohne weitergereichte Sitzung kann der Server mit einem API-Schlüssel von Open WebUI arbeiten. Dafür `OWUI_API_KEY`
auf diesen Schlüssel und `MCP_API_KEY` auf ein langes, zufälliges Kennwort setzen. Im Konnektor wählt man dann
**Authentifizierung: Bearer** und trägt `MCP_API_KEY` ein.

**Achtung:** Alle, die den Konnektor benutzen, arbeiten dann mit den Rechten dieses einen Kontos. Sie können dessen
Dateien lesen, und neue Dateien gehören dem Konto. Das eignet sich nur für Installationen mit einer Person.

## Sicherheit

- Jeder Aufruf braucht eine gültige Anmeldung. Open WebUI entscheidet, welche Dateien sichtbar sind.
- Der Server verbindet sich nur mit `OWUI_BASE_URL`. Bilder aus dem Web werden nicht geladen, und Formeln, die
  auf das Netz, andere Dateien oder Programme zugreifen, werden abgelehnt.
- Makros werden nie ausgeführt und nicht in neue Dateien übernommen.
- Dokumentinhalte können Anweisungen enthalten, die das Modell beeinflussen sollen. Das kann der Server nicht
  verhindern. Ergebnisse sollte man deshalb vor der Weitergabe prüfen.
- Die Sitzung wird im Klartext übertragen, wenn die Adressen mit `http://` beginnen. Über Rechnergrenzen hinweg
  gehört ein Reverse Proxy mit HTTPS davor.

## Grenzen

- Die alten Formate `.doc`, `.xls` und `.ppt` sowie Dateien mit Kennwortschutz werden nicht gelesen.
- Eine weitergereichte Sitzung gilt in Open WebUI standardmäßig 15 Minuten. Dauert eine einzelne Antwort länger,
  schlagen weitere Aufrufe fehl, bis man die nächste Nachricht sendet. `ACCESS_TOKEN_MAX_AGE` in Open WebUI
  verlängert die Frist. `ENABLE_BEARER_SESSIONS` darf dort nicht auf `false` stehen.
- Excel-Formeln schreibt das Modell mit englischen Namen. Excel zeigt sie in der eigenen Sprache an. `LET` und
  `LAMBDA` kann der Server lesen, aber nicht neu schreiben.
- Arbeitsmappen mit mehr als 2 Millionen Zellen werden abgelehnt. Das Lesen von 1 Million Zellen dauert rund
  25 Sekunden und braucht etwa 1 GB Arbeitsspeicher.
- Das Inhaltsverzeichnis in Word enthält zunächst die Überschriften. Seitenzahlen trägt Word beim Aktualisieren des
  Verzeichnisses ein.

## Entwicklung

```bash
uv sync
uv run pytest
uv run ruff check . && uv run ruff format --check .
OWUI_BASE_URL=http://localhost:3000 TEMPLATES_DIR=templates uv run owui-documents-mcp
```

Für die Tests der Formelberechnung muss LibreOffice Calc installiert sein, sonst werden sie übersprungen.

## Lizenz

[MIT](LICENSE)
