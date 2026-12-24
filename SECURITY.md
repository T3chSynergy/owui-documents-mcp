# Sicherheitsrichtlinie

## Sicherheitslücken melden

Bitte melde Sicherheitslücken **nicht** über öffentliche Issues oder Pull Requests.

Nutze stattdessen die private Meldefunktion von GitHub: **Security → Report a vulnerability** in diesem Repository
([Privately reporting a security vulnerability](https://docs.github.com/de/code-security/security-advisories/guidance-on-reporting-and-writing-information-about-vulnerabilities/privately-reporting-a-security-vulnerability)).

Hilfreich sind:

- eine Beschreibung der Lücke und ihrer möglichen Auswirkungen,
- Schritte zum Nachstellen,
- betroffene Version bzw. Commit,
- falls vorhanden, ein Vorschlag zur Behebung.

## Unterstützte Versionen

Das Projekt befindet sich in einer frühen Phase. Sicherheitskorrekturen erfolgen ausschließlich auf dem Branch `main`.

## Sicherheitsgrundsätze für dieses Projekt

- **Keine eigenen Rechte.** Der Server arbeitet nur mit der Sitzung, die Open WebUI bei jedem Aufruf mitschickt. Ohne
  gültige Sitzung verrät er nichts, auch keine Vorlagen.
- **Keine Ablage.** Dokumente werden im Arbeitsspeicher verarbeitet und nur in Open WebUI gespeichert.
- **Keine fremden Ziele.** Der Server verbindet sich nur mit der eingestellten Adresse von Open WebUI und folgt keinen
  Weiterleitungen.
- **Dokumente sind nicht vertrauenswürdig.** Größe, Zahl der Teile und Verschachtelung sind begrenzt, externe Verweise
  und Makros werden nie geladen oder ausgeführt.
- **Protokolle ohne Inhalte.** Im Ereignisprotokoll stehen Fehler, Pfade von Vorlagen und die Adresse von Open WebUI, aber
  keine Dokumentinhalte und keine Sitzungen.
- **Keine Geheimnisse im Repository.** Jeder Pull Request wird automatisch auf eingecheckte Geheimnisse geprüft. Ein
  versehentlich eingechecktes Geheimnis gilt als kompromittiert und muss sofort geändert werden.
