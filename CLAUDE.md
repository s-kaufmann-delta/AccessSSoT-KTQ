# AccessSSoT-KTQ

## Ziel

Kostenverfolgung eines Brandschutz-Sanierungsprogramms in einer Microsoft Access-Datenbank: von der Budgetzuteilung je Standort über die geschätzte Maßnahme und die Vergabe bis zur bezahlten Rechnung. Dieses Repo ist die versionierte Quelle der SQL-Abfragen und VBA-Module — Access selbst liegt nicht in Git.

Alle Dateien ohne Datumspräfix, Versionshistorie liegt in Git.

## Hintergrund

@docs/Datenmodell.md
@docs/VBA-Module.md

Das Abfrage-Inventar ist bewusst **nicht** eingebunden, sondern bei Bedarf zu lesen: [docs/Abfragen.md](docs/Abfragen.md) — Inventar `Abfragen/` und `Abfragen/Berichte/`, KV-Kette, Maßnahmen Status 2, Statusbericht Workflow. **Vor jeder Arbeit an einer Abfrage lesen.**

Feldliste mit Typ, Länge und Beschreibung: `Feldnamen_Übersicht.txt` · offene Punkte: `backlog.md` · Verlauf: `Sessions.md`

Wie Memory, `@`-Importe, Backlog, Modelle und Subagenten in diesem Projekt zusammenspielen: [docs/Claude-Code-Memory.md](docs/Claude-Code-Memory.md)

## Stimme

Kurz und knackig antworten. **Ein Problem auf einmal** zu Ende bringen, keine Nebenbaustellen aufreißen. Deutsch. Keine Zusammenfassungen von Selbstverständlichem, kein Ausschmücken.

## Aufbau

```
Abfragen/           Reine Berechnungsabfragen (Valorisierung, Standort, KG)
Abfragen/Berichte/  Berichtsbezogene Abfragen (QB-, Rechnungsdeckblatt, Status, RV-Abruf)
Abfragen/Kostenverfolgung_KG_NEU/  Nur Doku zur Kostenverfolgung
VBA/                VBA-Module und Formular-Code (automatisiert aus Access exportiert)
Makros/             Access-Makros (aktuell leer)
docs/               Projektdoku (Datenmodell, Abfragen, VBA-Module)
Diagnose/           Ausgabe der Diagnose-Makros
.claude/skills/     Projekt-Skills (z. B. end-session)
```

## Regeln

### Kodierung

Die `.txt`-Abfragen und die `.bas`/`.cls`-Dateien sind **CP1252**, nicht UTF-8 — VBA-Datei-I/O (`Print #` / `Line Input`) ist ANSI. Beim Bearbeiten die Kodierung erhalten, sonst zerfallen `01_Maßnahmenliste`, `KBfürVV` und Access findet die Objekte nicht mehr. Die `.md`-Dateien und `Feldnamen_Übersicht.txt` sind UTF-8.

### Ablage der Abfragen

`modGitSync.ImportQueries` liest beim Pull **nur** `Abfragen/` selbst, keine Unterordner. Abfragen in `Abfragen/Berichte/` müssen über ein Setup-Modul importiert werden (`modSetupFelder`, `modSetupKostenverfolgung`, `modBerichtStatusDashboard`, `modSetupStatus2`). Keine flachen Kopien von Berichte-Abfragen in `Abfragen/` liegen lassen — beim Pull gewinnen sie gegen das Original.

### Berichte und Formulare

`modGitSync` synchronisiert **keine** Berichte und Formulare. Was versioniert sein soll, muss per Code in einem Setup-Modul erzeugt werden (Muster: `modBerichtStatusDashboard.CreateBerichtStatusDashboard`). Layoutänderungen daher immer im Modul, nie nur im Access-Entwurf.

### VBA-Codierungsstandard

Jede Public Sub braucht einen vollständigen Error-Handler mit `Debug.Print` — damit der Fehler sofort im Direktbereich sichtbar ist. Setup-Routinen sind idempotent zu schreiben.

```vba
Public Sub MeinMakro()
    On Error GoTo ErrHandler
    ' ... Code ...
    Debug.Print "OK: MeinMakro abgeschlossen"
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in MeinMakro"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub
```

Diagnose-Dateien gehören immer in `Diagnose/` (wird automatisch angelegt), nie in den Projektstamm.

### Doku-Pflicht — gilt für jeden Task, ohne Nachfragen

Die Doku ist Teil der Änderung, nicht ein Schritt danach. **Eine Aufgabe ist erst fertig, wenn die zugehörige Zeile in der Tabelle unten miterledigt ist.** Nicht „am Ende der Session nachtragen", nicht fragen, ob es gewünscht ist — mitliefern.

| Was du geändert hast | Was du im selben Durchgang mitziehst |
|---|---|
| Abfrage neu, umbenannt, gelöscht | Zeile in [docs/Abfragen.md](docs/Abfragen.md) (richtiger Abschnitt: `Abfragen/`, KV-Kette oder `Berichte/`) |
| Feld einer Abfrage neu/umbenannt/entfernt | `Feldnamen_Übersicht.txt` unter `ABFRAGE: <Name>` — `Feldname \| Typ \| Beschreibung` |
| Tabellenfeld neu/geändert | `Feldnamen_Übersicht.txt` unter `TABELLE: <Name>` — `Feldname \| Typ \| Länge \| Beschreibung`, **und** die Beschreibung gleichlautend in der Access-Entwurfsansicht |
| Tabelle, Beziehung oder Join-Key | [docs/Datenmodell.md](docs/Datenmodell.md) — Diagramm **und** Tabellenzeile |
| VBA-Modul, Formular- oder Berichtsklasse | [docs/VBA-Module.md](docs/VBA-Module.md) |
| Etwas bewusst offen gelassen | Eintrag in `backlog.md` mit nächster freier ID `B-nn` und Priorität |

Zwei Regeln dazu:

- **Neue Objekte ASCII benennen** — kein `ß`, keine Umlaute, keine Leerzeichen. Sonst braucht das Setup-Modul `Chr()`-Krücken.
- **Beschreibung ist Pflicht, nicht optional.** Ein Feldname ohne Beschreibung ist in einem Schema mit `Maßnahme_PPBD6_StandortRisiko` und `PB01_24GeprueftAngebotssummeDifferenzPreCheck` wertlos. Weißt du die fachliche Bedeutung nicht, frag nachdem der Rest steht — trag sie nicht erfunden ein.

Der Stop-Hook `.claude/hooks/check-doku.ps1` prüft am Ende jedes Turns, ob Abfrage-, Modul- oder Setup-Dateien ohne die passende Doku-Änderung im Arbeitsbaum liegen, und meldet es.

## Session-Workflow

**Start:** In Access das Makro **Pull** ausführen (`modGitSync.ImportAll`) — lädt den Repo-Stand in Access.

**Ende, in dieser Reihenfolge:**

1. Skill **`/end-session`** aufrufen (→ [.claude/skills/end-session/SKILL.md](.claude/skills/end-session/SKILL.md)) — schreibt `Sessions.md` (Protokoll, neueste Session oben) und `backlog.md` fort
2. In Access das Makro **Push** ausführen (`modGitSync.ExportAll`) — exportiert Abfragen, Makros und Module zurück in die Repo-Dateien
3. `git commit` + `git push`

Backlog-Prioritäten: **P1** blockiert oder etwas ist aktiv falsch · **P2** soll gemacht werden, blockiert nicht · **P3** Nice-to-have, Aufräumen. IDs laufen fort als `B-nn`.
