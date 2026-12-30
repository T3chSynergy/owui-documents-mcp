# Hinweise für Claude

## Öffentliches Repository

Dieses Repository ist **öffentlich**. Nichts darf hinein, was über die Organisation dahinter etwas Internes verrät oder
vertraulich ist:

- keine Zugangsdaten, API-Keys, Kennwörter, Zertifikate oder Fingerabdrücke,
- keine echten Server-, Domänen-, Freigabe- oder Kontonamen, keine IP-Adressen, URLs oder Pfade aus dem Betrieb,
- keine echten Dokumente oder Vorlagen, auch nicht als Testdaten,
- keine E-Mail-Adressen oder sonstigen persönlichen Daten.

Das gilt für Code, Doku, Tests, Commit-Nachrichten, PR-Texte und Kommentare. Beispiele nutzen Platzhalter (`FIRMA`,
`fs01`, `firma.local`).

## Projekt

MCP-Server für Open WebUI ab 0.14.3, mit dem ein Sprachmodell Word-, Excel- und PowerPoint-Dateien liest und erstellt.
Einstieg: [README.md](README.md), Installation: [docs/installation-windows.md](docs/installation-windows.md) und
[docs/installation-docker.md](docs/installation-docker.md), Vorlagen: [docs/vorlagen.md](docs/vorlagen.md). Technik,
Betrieb und Arbeitsweise folgen dem Schwesterprojekt
[owui-folder-sync](https://github.com/T3chSynergy/owui-folder-sync).

| Teil | Ort |
| --- | --- |
| Einstieg, Einstellungen, Zustandsprüfung | `src/OwuiDocumentsMcp/Program.cs`, `DocumentsOptions.cs` |
| Werkzeuge, wie das Modell sie sieht | `src/OwuiDocumentsMcp/Tools/` |
| Lesen und Schreiben der Formate | `src/OwuiDocumentsMcp/Excel/`, `Word/`, `PowerPoint/`, gemeinsam: `Office/` |
| Mermaid und SVG zeichnen, Bilder für das Modell umwandeln | `src/OwuiDocumentsMcp/Images/` |
| Folien als Bild oder PDF zeichnen | `src/OwuiDocumentsMcp/PowerPoint/Drawing/`, Formen: `Resources/shapes.xml` |
| Zugriff auf Open WebUI | `src/OwuiDocumentsMcp/OpenWebUi/` |
| Installation unter Windows | `deploy/windows/` (Windows PowerShell 5.1) |
| Docker-Image | `Dockerfile`, `deploy/docker/` (Schriften, Beispiel für Docker Compose) |
| Prüfungen und Veröffentlichen des Images | `.github/workflows/pr-checks.yml` |

Entscheidungen, die man dem Code nicht ansieht:

- Dateien werden als Paket aus XML-Teilen bearbeitet. Was der Server nicht kennt, bleibt beim Bearbeiten unverändert.
  Eine Bibliothek, die das Dokument neu schreibt, würde Diagramme, Formen oder Makro-Verweise verlieren. ClosedXML dient
  nur zum Rechnen.
- Ersetzt das Modell einen Absatz oder den Text einer Form, vergleicht der Server alt und neu Wort für Wort. Nur so
  behalten unveränderte Wörter Format, Kommentare und Felder. Die Lesewerkzeuge zeigen deshalb alles so an, dass der
  zurückgegebene Text nichts verändert.
- Mermaid und SVG kommen als PNG ins Dokument. Office versteht vieles aus SVG nicht und braucht ohnehin ein PNG daneben.
  Das SVG gilt als nicht vertrauenswürdig: `SvgImage` entfernt alles, was etwas nachladen könnte.
- Office legt SmartArt doppelt ab: als Daten und als fertige Zeichnung. Kommen Felder hinzu oder fallen weg, löscht der
  Server die Zeichnung, und Office ordnet die Grafik beim Öffnen neu an. Die Anordnung selbst nachzurechnen wäre ein
  eigenes Projekt.
- Zahlen eines Diagramms stehen im Diagramm und in einer eingebetteten Arbeitsmappe. Der Server ändert immer beides.
  Widersprechen sie sich, gilt, was das Diagramm zeigt.
- Ein dunkles Design vertauscht im Master nur, welche Designfarbe für Text und welche für Hintergrund steht. Office und
  viele Tabellenformate erwarten unter „dunkel“ eine dunkle Farbe. Trüge der Server dort eine helle ein, würden sie
  unlesbar.
- Folien zeichnet der Server mit eigenem Code. LibreOffice müsste auf dem Server installiert sein, und die freie
  Bibliothek ShapeCrawler lässt Hintergründe aus Layout und Master weg. Kann der Code etwas nicht zeichnen, sagt er es dem
  Modell, statt es wegzulassen.
- Beim Wechsel des Folienformats bleibt die Höhe, nur die Breite ändert sich. So passen Schriftgrößen und Abstände von
  oben nach unten weiter. Was auf einem Bild oder einer Karte liegt, rechnet `SlideResize` mit dieser Fläche um, sonst
  verrutschten Markierungen und Logos.
- Schriften nennt der Server dem System so, wie sie im Dokument stehen. Unter Linux antwortet die Schriftverwaltung
  für Calibri oder Arial mit freien Schriften derselben Maße, das Docker-Image bringt sie mit. Windows führt
  „Calibri Light“ als Schnitt von Calibri, deshalb sucht `FontBook` solche Namen in der Familie. Fehlt eine Schrift,
  erfährt es das Modell.
- Meldungen und Beschreibungen für das Modell sind **englisch** und sagen, wie der Aufruf richtig geht. Alles für
  Menschen (Doku, Protokoll, Skriptausgaben, Kommentare) ist **deutsch**.
- Der Server hat keinen eigenen Zustand und keine eigenen Rechte. Jeder Aufruf trägt die Sitzung der Person.

## Arbeitsweise

- **Sprache:** Antworten, Doku, Commit-Nachrichten und PR-Texte auf Deutsch. Kurz und verständlich für Admins.
- **Änderungen** immer über einen Pull Request mit der Vorlage aus `.github/pull_request_template.md`. Doku im selben PR
  anpassen, wenn sich Verhalten oder Konfiguration ändert.
- **Mergen nur, wenn der Maintainer es ausdrücklich sagt** und die CI auf dem aktuellen Stand grün ist.
- **Ein Merge auf `main` veröffentlicht das Docker-Image** als `ghcr.io/t3chsynergy/owui-documents-mcp`, unter der
  Version aus `OwuiDocumentsMcp.csproj` und als `latest`. Die Version deshalb im selben PR erhöhen, wenn sich das
  Verhalten ändert. Den Workflow von Hand auf `main` zu starten, baut und veröffentlicht das Image neu, etwa für
  Sicherheitsupdates der .NET-Laufzeit.

## Prüfungen vor jedem Push

```bash
dotnet test
dotnet format --verify-no-changes
uvx pre-commit run --all-files          # Markdown, YAML, gitleaks …
```

Erstellte Dateien prüfen die Tests gegen das Schema von Office. Die CI installiert den Server zusätzlich im IIS, baut
das Docker-Image für x64 und ARM64 und testet alle mit einem echten Open WebUI (`OpenWebUiTests`, lokal mit
`OWUI_TEST_URL` und `MCP_TEST_URL`).

## Dateiformate

- PowerShell (`.ps1`, `.psd1`): **UTF-8 mit BOM und CRLF**, sonst liest Windows PowerShell 5.1 Umlaute falsch.
- Alles andere: UTF-8 ohne BOM, LF (siehe `.editorconfig`).
