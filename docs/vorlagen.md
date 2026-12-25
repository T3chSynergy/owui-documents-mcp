# Vorlagen

Jede Office-Datei im Vorlagenordner ist eine Vorlage, auch `.dotx`, `.xltx` und `.potx`. Unterordner sind erlaubt.
Änderungen gelten sofort, ein Neustart ist nicht nötig. Der Ordner heißt nach der Installation
`C:\ProgramData\owui-documents-mcp\templates` und enthält unter `beispiele` ein Angebot in Excel, einen Geschäftsbrief in
Word und ein Foliendesign in PowerPoint. Die Beispiele kann man ändern oder löschen, ein Update legt sie nicht neu an.

Der Name einer Vorlage ist ihr Pfad im Ordner ohne Endung. Vorlagen sieht jede Person, die den Konnektor in Open WebUI
benutzen darf. Vertrauliches gehört deshalb nicht hinein.

## Platzhalter

Platzhalter schreibt man direkt in die Datei. Sie behalten die Formatierung ihrer Umgebung. In Word stehen sie im
Text, in Kopf- und Fußzeilen oder in Fußnoten.

| Schreibweise | Bedeutung |
| --- | --- |
| `{{datum}}` | ein einzelner Wert |
| `{{kunde.name}}` | ein Wert aus einer Gruppe |
| `{{positionen.preis}}` | in einer Tabellenzeile: Die Zeile wird für jeden Eintrag der Liste wiederholt |
| `{{positionen.#}}` | laufende Nummer des Eintrags |
| `{{content}}` | nur Word: Hier kommt der frei formulierte Text hin |

Den Wert für `{{kunde.name}}` gibt das Modell als Gruppe `kunde` mit dem Eintrag `name` an oder direkt unter dem
ganzen Namen `kunde.name`. Beides gilt.

In Excel wandern Formeln, Summen, Diagramme und bedingte Formate mit, wenn Zeilen dazukommen. Steht ein Platzhalter
allein in einer Zelle, werden Zahlen und Daten als echte Werte eingetragen. In Word lassen sich außerdem
Inhaltssteuerelemente über ihren Titel oder ihr Tag füllen.

Eine Vorlage ohne Platzhalter liefert nur das Design: Formatvorlagen, Kopf- und Fußzeilen, Seitenränder oder
Folienlayouts. Ihr Inhalt gilt in Word und PowerPoint als Beispieltext und wird ersetzt.

## Beschreibung für das Modell

Eine YAML-Datei mit demselben Namen neben der Vorlage hilft dem Modell bei der Auswahl und beim Ausfüllen. Alle
Angaben sind freiwillig:

```yaml
# angebot.yaml gehört zu angebot.xlsx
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

## Eigene Vorlage ausprobieren

1. Datei mit Platzhaltern in den Vorlagenordner legen, YAML-Datei daneben.
2. Im Chat fragen: „Welche Vorlagen gibt es?“ Die neue Vorlage muss mit allen Platzhaltern erscheinen.
3. Ein Dokument damit erstellen lassen. Platzhalter ohne Wert nennt das Werkzeug in seiner Antwort.

Kann der Server eine Vorlage nicht lesen, steht der Grund im Ereignisprotokoll „Anwendung“ unter der Quelle
`owui-documents-mcp`.
