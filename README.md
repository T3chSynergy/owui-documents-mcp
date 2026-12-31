# owui-documents-mcp

Ein MCP-Server für [Open WebUI](https://openwebui.com) ab Version 0.14.3. Er gibt dem Sprachmodell Werkzeuge, um
Word-, Excel- und PowerPoint-Dateien (`.docx`, `.xlsx`, `.pptx`) wirklich zu lesen, neu zu erstellen und dabei
Vorlagen zu verwenden. Er läuft als ASP.NET-Core-App (.NET 10) im IIS auf einem Windows Server oder als Container
mit Docker.

- **Lesen, was im Dokument steckt.** Bei Excel sieht das Modell Formeln und ihre Ergebnisse, Tabellen, Namen,
  Diagramme, bedingte Formate, Eingaberegeln, Kommentare und Fehlerwerte. Bei Word kommen Gliederung,
  Formatvorlagen, Listen, Tabellen, Kopf- und Fußzeilen, Felder, Fußnoten, Kommentare und nachverfolgte Änderungen
  dazu, bei PowerPoint Layouts, Platzhalter, Tabellen, Diagrammdaten, SmartArt und Notizen. Bilder im Dokument, etwa
  Bildschirmfotos, sieht sich ein Modell mit Bildverständnis selbst an.
- **Erstellen mit echten Office-Elementen.** Es entstehen Formeln, Formatvorlagen, Listen, Inhaltsverzeichnisse und
  bearbeitbare Diagramme statt Bildern oder nachgebautem Text. Excel-Formeln prüft und berechnet der Server, damit
  das Modell Fehler sofort sieht und korrigieren kann.
- **Bilder und Schaubilder einfügen.** In Word und PowerPoint kommen hochgeladene oder in Open WebUI erzeugte Bilder.
  Ablaufdiagramme und andere Schaubilder schreibt das Modell als Mermaid oder SVG, und der Server zeichnet sie.
- **Folien ansehen.** Der Server zeichnet Folien als Bild. Ein Modell mit Bildverständnis prüft damit, wie seine
  Präsentation aussieht, und bessert nach, wenn etwa Text nicht in seinen Rahmen passt. Ändert das Modell eine
  vorhandene Folie und passt ein Text danach nicht mehr, steht das gleich in der Antwort des Servers. So erfährt es auch
  ein Modell ohne Bildverständnis.
- **Präsentationen gestalten.** Das Modell gibt Farben, Schriften und Hintergrund für die ganze Präsentation vor, und der
  Server trägt sie ins Design der Datei ein. Diagramme, Tabellen und Texte wechseln mit und bleiben bearbeitbar. Einzelne
  Folien bekommen auf Wunsch einen eigenen Hintergrund, Formen eine eigene Farbe. Neue Präsentationen sind im Format 16:9
  oder 4:3.
- **Folienformat wechseln.** Aus 16:9 wird 4:3 oder umgekehrt. Der Server passt Master, Layouts und Folien an. Bilder und
  Logos verzerren sich dabei nicht. Was nicht mehr passt oder sich überlappt, nennt er dem Modell, das die Folien dann
  neu aufteilt und sich ansieht.
- **Als PDF ausgeben.** Auf Wunsch legt der Server zur Präsentation ein PDF ab, auch von einer vorhandenen Datei. Text
  lässt sich darin suchen und kopieren, Links funktionieren. PowerPoint braucht der Server dafür nicht.
- **Vorlagen anwenden.** Eine Vorlage kommt aus dem Vorlagenordner des Servers oder als Datei aus dem Chat.
- **Vorhandene Dateien bearbeiten.** In Word ergänzt, ersetzt, verschiebt, löscht und formatiert das Modell einzelne
  Absätze, Tabellenzeilen und Bilder und setzt Fußnoten. In Excel ändert es Zellen, fügt Zeilen, Spalten und Blätter
  ein oder löscht sie, und alle Formeln, Diagramme und Regeln passen sich an. In PowerPoint ordnet, verdoppelt und
  löscht es Folien, ändert einzelne Formen und Tabellen und setzt neue Textfelder, Karten, Pfeile, Tabellen, Diagramme
  und Bilder auf eine vorhandene Folie. Zahlen in Diagrammen und Felder in SmartArt ändert es in PowerPoint und Word.
  Neuer Text sieht aus wie seine Umgebung. Alles andere bleibt, wie es war, auch Kommentare, Querverweise und
  Animationen. Das Ergebnis ist immer eine neue Datei, das Original bleibt unverändert.
- **Word-Dokumente gemeinsam überarbeiten.** Auf Wunsch markiert das Modell seine Änderungen als Überarbeitung, die man
  in Word einzeln annimmt oder ablehnt. Überarbeitungen, die schon im Dokument stehen, nimmt es an oder lehnt sie ab,
  alle auf einmal oder Absatz für Absatz. Es liest Kommentare, beantwortet sie und schreibt eigene an den Rand.

## Funktionsweise

```text
Chat in Open WebUI  ──►  MCP-Server                      ──►  Dateien in Open WebUI
Modell ruft ein          prüft die Sitzung, liest oder        im Namen der Person,
Werkzeug auf             erstellt das Dokument                die gerade chattet
```

Microsoft Office muss auf dem Server nicht installiert sein. Der Server bewahrt keine Dokumente auf: Er holt und
speichert sie über Open WebUI, und zwar mit der Anmeldung der jeweiligen Person. Das Modell sieht deshalb genau die
Dateien, die diese Person auch selbst öffnen darf.

## Installation

**Windows Server mit IIS:** Das Artefakt `owui-documents-mcp` aus GitHub Actions entpacken und in einer PowerShell als
Administrator:

```powershell
.\Install-OwuiDocumentsMcp.ps1 -SiteName 'Default Web Site' -OpenWebUiUrl https://openwebui.firma.local
```

Das Skript richtet den Server als Anwendung in der vorhandenen Website ein, prüft ihn und nennt die Adresse für Open
WebUI, zum Beispiel `https://server.firma.local/owui-documents/mcp`. Schritt für Schritt, mit eigener Website, dem
Konnektor in Open WebUI, Einstellungen, Update und Fehlersuche:
[docs/installation-windows.md](docs/installation-windows.md).

**Docker:** Das Image liegt für x64 und ARM64 auf ghcr.io. Als Dienst neben Open WebUI in Docker Compose:

```yaml
  owui-documents-mcp:
    image: ghcr.io/t3chsynergy/owui-documents-mcp:latest
    restart: unless-stopped
    environment:
      Documents__OpenWebUiUrl: http://open-webui:8080
      TZ: Europe/Berlin
```

Open WebUI erreicht den Server dann unter `http://owui-documents-mcp:8080/mcp`. Ein vollständiges Beispiel steht in
[deploy/docker/compose.yaml](deploy/docker/compose.yaml). Start mit `docker run`, Einstellungen, eigene Vorlagen,
Schriften und Fehlersuche: [docs/installation-docker.md](docs/installation-docker.md).

## Benutzen

Danach genügen normale Bitten im Chat, zum Beispiel:

- „Erkläre mir, wie in der angehängten Kalkulation der Deckungsbeitrag berechnet wird. Stimmen die Formeln?“
- „Erstelle ein Angebot für die Müller AG über zwei Tage Beratung zu je 1.200 €. Nimm unsere Vorlage.“
- „Ergänze im angehängten Konzept nach dem Kapitel Datensicherung einen Abschnitt zur Wiederherstellung.“
- „Prüfe den angehängten Vertragsentwurf. Schreib Rückfragen als Kommentar und markiere deine Korrekturen.“
- „Was zeigen die Bildschirmfotos in der angehängten Anleitung? Ergänze danach ein Ablaufdiagramm der Schritte.“
- „Nimm im Vertragsentwurf alle Änderungen an. Nur die im Abschnitt Haftung lehnst du ab.“
- „Kürze im Konzept das Kapitel Betrieb auf die Hälfte, schieb es hinter die Kosten und lösche den Anhang.“
- „Mach aus dem Protokoll eine Präsentation mit fünf Folien im Design der angehängten Datei.“
- „Sieh dir die Folien an. Wo ist zu viel Text, und was ist schlecht lesbar? Korrigiere das.“
- „Lösche Folie 4, zieh die Zeitplanung nach vorn und tausche das alte Logo gegen das angehängte.“
- „Entferne in der Kalkulation die Spalte Rabatt und das Blatt Entwurf. Rechnet danach noch alles richtig?“
- „Verdopple die Folie mit den Umsätzen und trag im Diagramm der Kopie die Zahlen für 2026 ein.“
- „Belege im Konzept die Zahlen im Kapitel Kosten mit Fußnoten zur Quelle.“
- „Setz auf die Folie mit dem Zeitplan neben den Text ein Diagramm mit den Quartalszahlen.“

| Werkzeug | Aufgabe |
| --- | --- |
| `list_templates` | Vorlagen des Servers mit Beschreibung und benötigten Angaben |
| `inspect_document` | Aufbau einer Datei oder Vorlage, immer der erste Schritt |
| `read_xlsx` | Zellen mit Werten, Formeln und Ergebnissen, auf Wunsch mit Formaten |
| `read_docx` | Text Block für Block mit Formatvorlagen, Tabellen, Fußnoten, Kommentaren und Änderungen |
| `read_pptx` | Folien mit allen Formen, Tabellen, Diagrammdaten, SmartArt und Notizen |
| `view_images` | Bilder aus einer Datei, damit das Modell sie selbst erkennt |
| `view_slides` | Folien als Bild, damit das Modell ihr Aussehen prüft, mit Hinweis auf Text, der nicht passt |
| `create_docx` | Word-Datei aus Markdown, aus einer Vorlage oder als bearbeitete Kopie: Blöcke einfügen, ersetzen, verschieben, löschen und formatieren, Tabellen, Diagramme, SmartArt und Bilder ändern, Fußnoten setzen und ändern, Änderungen markieren, vorhandene Überarbeitungen annehmen oder ablehnen, Kommentare schreiben |
| `create_xlsx` | Excel-Datei mit Formeln, Tabellen und Diagrammen, aus einer Vorlage oder als bearbeitete Kopie: Zellen ändern, Zeilen, Spalten und Blätter einfügen und löschen, Blätter umbenennen und ordnen |
| `create_pptx` | Präsentation mit Text, Tabellen, Diagrammen, Bildern und Schaubildern, aus einer Vorlage oder als bearbeitete Kopie: Folien einfügen, verdoppeln, ordnen und löschen, Formen verschieben, beschriften und löschen, neue Textfelder, Tabellen, Diagramme und Bilder auf vorhandene Folien setzen, Tabellen, Diagramme und SmartArt ändern, Bilder tauschen |

Das Modell muss Werkzeuge aufrufen können. Der Parameter „Function Calling“ des Modells sollte in Open WebUI auf dem
Standard stehen und nicht auf „Legacy“. Für `view_images` und `view_slides` braucht es ein Modell, das Bilder versteht. In
Open WebUI muss bei diesem Modell die Fähigkeit „Vision“ eingeschaltet sein.

Die Beschreibungen der zehn Werkzeuge sind zusammen rund 35.000 Zeichen lang, je nach Modell 6.000 bis 10.000 Token.
Open WebUI schickt sie dem Modell mit jeder Anfrage mit, zusammen mit seinen eigenen Werkzeugen. Im Test begann eine
Anfrage so mit 14.000 bis 20.000 Token und wuchs mit den gelesenen Dateien auf bis zu 32.000. Bei lokal betriebenen
Modellen muss das Kontextfenster dafür groß genug eingestellt sein. 64.000 Token sind eine sichere Wahl.

Wird der Kontext knapp, hilft in Open WebUI die „Werkzeugsuche“ (englisch „Tool Search“, in den Admin-Einstellungen
unter „Benutzeroberfläche“, Abschnitt „Werkzeuge“). Das Modell bekommt große Werkzeuge dann nur als eine Zeile und lädt
ihre Beschreibung bei Bedarf nach. Im Test lösten ein großes und ein kleines Modell damit weiter alle Aufgaben, und eine
einfache Anfrage zum Lesen sank auf etwa ein Viertel der Token. Billiger wurde es bei Modellen über eine API nicht:
Anbieter rechnen den wiederkehrenden Anfang einer Anfrage meist ohnehin verbilligt ab.

## Vorlagen

Jede Office-Datei im Vorlagenordner des Servers ist eine Vorlage, auch `.dotx`, `.xltx` und `.potx`. Platzhalter wie
`{{kunde.name}}` schreibt man direkt in die Datei. Die Installation legt drei Beispiele an: ein Angebot in Excel,
einen Geschäftsbrief in Word und ein Foliendesign in PowerPoint. Eigene Vorlagen bauen:
[docs/vorlagen.md](docs/vorlagen.md).

Alternativ hängt man eine Datei an den Chat an und bittet das Modell, sie als Vorlage zu verwenden.

## Grenzen

- Die alten Formate `.doc`, `.xls` und `.ppt`, Dateien mit Kennwortschutz und die seltene Variante „Strict Open XML“
  werden nicht gelesen.
- **Formeln:** Einige Funktionen rechnet der Server nicht selbst, darunter `MAXIFS`, `MINIFS`, `PERCENTILE`,
  `QUARTILE`, `NPV`, `IRR`, `OFFSET`, `INDIRECT` und `AGGREGATE`. Die Formeln stehen trotzdem richtig in der Datei, und
  Excel berechnet sie beim Öffnen. Bis dahin zeigen Vorschau und Modell dort kein Ergebnis. Dasselbe gilt für `TEXT`
  mit seltenen Zahlenformaten, für `SUBTOTAL` über ausgeblendete Zeilen und für Arbeitsmappen mit mehr als 20.000
  Formeln oder 500.000 Zellen.
- Excel-Formeln schreibt das Modell mit englischen Namen. Excel zeigt sie in der eigenen Sprache an. `LET` und
  `LAMBDA` kann der Server lesen, aber nicht neu schreiben.
- Arbeitsmappen mit mehr als 2 Millionen Zellen werden abgelehnt.
- Ein neues Inhaltsverzeichnis in Word enthält zunächst nur die Überschriften. Wird ein Dokument ergänzt, zeigen
  Verzeichnis und Querverweise zunächst den alten Stand. Word fragt beim Öffnen, ob es die Felder aktualisieren soll.
- Ob Änderungen in Word markiert sind, entscheidet das Modell nach der Bitte oder es fragt nach. Ohne Angabe gilt, was im
  Dokument unter „Änderungen nachverfolgen“ eingestellt ist. Gefüllte Platzhalter sind nie markiert.
- Hat ein Absatz oder Wort in Word schon eine markierte Formatänderung einer anderen Person, wird eine weitere
  Formatänderung daran nicht eigens markiert. Word kennt je Stelle nur eine.
- **Excel bearbeiten:** Braucht eine Formel eine gelöschte Zelle, steht dort danach `#REF!`, wie in Excel auch. Der Server
  nennt dem Modell jede solche Formel. Nicht löschen oder einfügen kann das Modell Zeilen und Spalten, die eine
  Pivot-Tabelle, eine Datentabelle oder eine mehrzellige Matrixformel zerschneiden würden. Zahlen vorhandener Diagramme
  ändern sich in Excel über ihre Zellen. SmartArt in Excel-Dateien ändert das Modell nicht.
- **Diagramme in Word und PowerPoint:** Holt ein Diagramm seine Zahlen aus einer verknüpften Excel-Datei, ändert der
  Server sie nicht. In Punkt-, Blasen- und Kursdiagrammen ändert das Modell Werte, fügt aber keine Reihen hinzu. Typ
  und Achsen eines vorhandenen Diagramms bleiben, wie sie sind, die Farben ändern sich nur mit dem Design der
  Präsentation.
- **SmartArt:** Fügt das Modell Felder hinzu oder entfernt welche, ordnet Office die Grafik beim Öffnen neu an. Bis man
  die Datei in Word oder PowerPoint gespeichert hat, zeigen `view_slides` und andere Vorschauen sie nicht. Neue SmartArt
  legt das Modell nicht an.
- **Folien verdoppeln:** Kommentare zur Folie bleiben beim Original.
- **Überarbeitungen in Word:** Änderungen an Diagrammen und SmartArt kann Word nicht nachverfolgen. Der Server schreibt
  sie direkt ins Dokument und sagt das dem Modell.
- **Überarbeitungen annehmen und ablehnen:** Das Modell entscheidet über ganze Absätze und Tabellen, nicht über einzelne
  Wörter darin. Eine Verschiebung gilt als Ganzes. Überarbeitungen in Kopf- und Fußzeilen erreicht es nur mit „alle“.
  Überarbeitungen an verbundenen Tabellenzellen und in Formeln lässt der Server stehen und nennt sie dem Modell, über
  sie entscheidet man in Word.
- **Fußnoten in Word:** Das Modell setzt neue Fußnoten und ändert den Text vorhandener Fuß- und Endnoten. Eine neue
  Fußnote besteht aus einem Absatz. Neue Endnoten legt es nicht an. In Kopf- und Fußzeilen und in Textfeldern gibt es
  keine Fußnoten, das ist in Word auch so. Enthält eine vorhandene Fußnote eine Tabelle, ändert das Modell darin nur
  einzelne Wörter. Das Modell sieht die Fußnoten mit der Nummer, die Word anzeigt, und zählt dafür von 1 an durch das
  ganze Dokument. Zeigt Word etwas anderes, sagt der Server das dem Modell: wenn die Zählung auf jeder Seite oder in
  jedem Abschnitt neu beginnt, nicht bei 1 anfängt, Buchstaben verwendet oder eine Fußnote in Text steht, der als
  gelöscht markiert ist. Endnoten zeigt Word als i, ii, iii. In diesen Fällen nennt man dem Modell am besten die Stelle
  im Text.
- **Word bearbeiten:** Kopf- und Fußzeilen ändert das Modell nur über Platzhalter und das Ersetzen von Wörtern.
  Seitenränder, Hoch- und Querformat und die Formatvorlagen selbst bleiben, wie sie sind. Bekommt eine Tabelle eine
  Spalte mehr oder weniger, baut der Server sie neu. Ihre Formatvorlage bleibt, eigene Rahmen, Farben und
  Spaltenbreiten gehen verloren. Neue Diagramme kommen in Word als Bild.
- **Neues auf vorhandenen Folien:** Das Modell setzt Textfelder, Tabellen, Diagramme, Bilder und Schaubilder auf eine
  vorhandene Folie. Nennt es keine Stelle, nimmt der Server einen leeren Platzhalter oder die größte freie Fläche. Ein
  Text, der im selben Aufruf auf ein Diagramm, eine Tabelle oder ein Bild folgt, kommt direkt darunter, etwa als
  Quellenangabe. Der Server misst dafür, was auf der Folie zu sehen ist, und rechnet bei Text einen Zuschlag ein, weil
  Schriften auf anderen Rechnern breiter laufen können. Ist nichts frei, lehnt er ab, statt etwas zu überdecken. Das
  Modell nennt dann eine Stelle, schafft Platz oder legt eine neue Folie an. An Formen gibt es Rechteck, Ellipse, Dreieck,
  Raute, Blockpfeil, Linie und Pfeil, für sie nennt das Modell immer die Stelle. Neue SmartArt legt es nicht an. Auf
  Folien, die erst im selben Aufruf entstehen, ergänzt es nichts.
- **PowerPoint gestalten:** Das Modell ändert die Farben und Schriften des Designs, nicht den Aufbau der Layouts. Fest
  eingetragene Farben, etwa in Logos, folgen dem Design nicht. Der Server nennt sie dem Modell, und es kann sie gezielt
  ersetzen. Auch Text, der danach schlecht zu lesen ist, nennt er. Das Design einer Hausvorlage soll das Modell nur
  ändern, wenn man es ausdrücklich verlangt. Der Server weist darauf hin, verhindert es aber nicht.
- **PowerPoint bearbeiten:** Welches Layout eine vorhandene Folie verwendet, ändert das Modell nicht, Notizen nur über
  das Ersetzen von Wörtern. Mit einer Vorlage gilt deren Format, solange man kein anderes verlangt.
- **Folienformat wechseln:** Es gibt 16:9 und 4:3. Die Höhe der Folien bleibt gleich, nur die Breite ändert sich. Bilder,
  die bis an den Rand reichen, beschneidet der Server, statt sie zu verzerren. Steht darin Text, kann er am Rand
  abgeschnitten sein. Wird die Folie schmaler, verkleinert der Server Text um höchstens 30 %, damit er passt. Wie eine
  volle Folie danach aufgeteilt ist, entscheidet das Modell. Man sollte das Ergebnis durchsehen.
- **Excel gestalten:** Es gibt Zahlenformate, Spaltenbreiten und sechs feste Formate wie Kopfzeile oder Summe. Freie
  Farben und Rahmen, verbundene Zellen, bedingte Formate, Eingaberegeln und Namen legt das Modell nicht an. Es sortiert
  nicht und kopiert kein Blatt. Ein vorhandenes Diagramm löscht es nur zusammen mit seinem Blatt.
- **Mehrere Dateien:** Folien, Blätter oder Kapitel aus einer zweiten Datei übernimmt das Modell nicht. Es liest sie und
  schreibt sie neu.
- **PDF:** Es entsteht aus derselben Zeichnung wie die Folienbilder, für sie gilt also dasselbe wie unter „Folien als
  Bild“. Fehlende Schriften und nicht gezeichnete Elemente nennt der Server dem Modell. Für ein PDF, das genau wie in
  PowerPoint aussieht, exportiert man dort. Ausgeblendete Folien, Notizen und Links auf andere Folien fehlen im PDF. Word-
  und Excel-Dateien gibt der Server nicht als PDF aus.
- Jede Änderung ergibt eine neue Datei in Open WebUI. Nach mehreren Korrekturen liegen dort auch die Zwischenstände.
- Neue Kommentare und markierte Änderungen gibt es nur in Word. In Excel und PowerPoint liest das Modell Kommentare,
  schreibt aber keine.
- **Bilder:** Bilder in den Windows-Formaten EMF und WMF und als TIFF kann der Server dem Modell nicht zeigen. In
  Excel-Dateien fügt er keine Bilder ein.
- **Schaubilder:** Aus Mermaid und SVG wird ein Bild. In Word und PowerPoint lässt es sich nicht mehr in Teilen ändern.
  Nicht jede Schreibweise von Mermaid wird erkannt, das Modell bekommt dann die fehlerhafte Zeile genannt. Einen Canvas
  aus Open WebUI überträgt das Modell, indem es ihn als Mermaid oder SVG nachzeichnet.
- **Folien als Bild:** Der Server zeichnet sie selbst, ohne PowerPoint. Layout, Farben, Text, Tabellen und Diagramme sind
  nah am Original, Zeilenumbrüche können leicht abweichen. Es fehlen Animationen, 3D und die meisten Effekte. Was der
  Server auf einer Folie nicht zeichnen kann, etwa EMF-Bilder oder Netzdiagramme, nennt er dem Modell. Fehlt ihm eine
  Schrift, nimmt er eine ähnliche und sagt das dem Modell. Im Docker-Image stehen für die Schriften von Office freie
  Schriften mit denselben Maßen. Word und Excel zeigt er nicht als Bild.
- **Vorschau in Open WebUI:** Sie zeigt Präsentationen nur vereinfacht. Farben und Ausrichtung aus dem Folienmaster,
  Aufzählungszeichen und manche Diagramme fehlen dort, lange Überschriften sind abgeschnitten. Maßgeblich ist die
  heruntergeladene Datei in PowerPoint.
- Animationen und Pivot-Tabellen kann das Modell nicht neu anlegen. In bearbeiteten Dateien bleiben vorhandene
  erhalten.
- Eine Sitzung gilt in Open WebUI standardmäßig 15 Minuten. Dauert eine einzelne Antwort länger, schlagen weitere
  Aufrufe fehl, bis man die nächste Nachricht sendet (siehe
  [Fehlersuche](docs/installation-windows.md#fehlersuche)).

## Sicherheit

- Jeder Aufruf braucht eine gültige Sitzung. Welche Dateien sichtbar sind, entscheidet Open WebUI.
- Der Server verbindet sich nur mit der eingestellten Adresse von Open WebUI. Bilder aus dem Web lädt er nicht, auch
  nicht aus einem SVG. Formeln, die auf das Netz, andere Dateien oder Programme zugreifen, lehnt er ab.
- Makros werden nie ausgeführt und nicht in neue Dateien übernommen.
- Dokumente können versteckte Anweisungen an das Modell enthalten. Das kann der Server nicht verhindern. Ergebnisse
  sollte man deshalb vor der Weitergabe prüfen.

Sicherheitslücken bitte nicht öffentlich melden, siehe [SECURITY.md](SECURITY.md).

## Entwicklung

Voraussetzung ist das [.NET SDK 10](https://dotnet.microsoft.com/download/dotnet/10.0), auch unter Linux oder macOS.

```bash
dotnet test
dotnet format --verify-no-changes
Documents__OpenWebUiUrl=http://localhost:3000 dotnet run --project src/OwuiDocumentsMcp
```

Der Server läuft dann unter `http://localhost:8000/mcp` und nimmt die Vorlagen aus `templates/`. Die CI installiert
jeden Stand mit dem Installationsskript in einen IIS, baut das Docker-Image für x64 und ARM64 und prüft alle mit einem
echten Open WebUI. Nach einem Merge auf `main` veröffentlicht sie das Image auf ghcr.io.

## Lizenz

[MIT](LICENSE). Verwendete Bibliotheken und ihre Lizenzen: [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).
