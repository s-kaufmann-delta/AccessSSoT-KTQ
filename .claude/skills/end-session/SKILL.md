---
name: end-session
description: Beendet eine Arbeitssession im Projekt AccessSSoT-KTQ. Fasst zusammen, was in der Session passiert ist, schreibt die Zusammenfassung nach Sessions.md und trägt alle offenen Punkte nach Priorität P1/P2/P3 in backlog.md ein. Aufrufen, wenn der Nutzer /end-session eingibt oder die Session beenden will.
---

# Session beenden

Zweck: Am Ende einer Arbeitssession festhalten, was passiert ist und was offen
blieb – damit die nächste Session ohne Rückfragen anschließen kann.

Es werden genau zwei Dateien gepflegt, beide Markdown im Projektstamm:

| Datei | Inhalt |
|---|---|
| `Sessions.md` | Chronologisches Protokoll, neueste Session oben |
| `backlog.md` | Offene Punkte, nach Priorität P1/P2/P3 |

Markdown, nicht JSON oder eine Access-Tabelle: Der Nutzer liest und bearbeitet
diese Dateien direkt in VS Code, und Git zeigt Änderungen daran als lesbaren
Diff. `backlog.md` existiert bereits in diesem Format – dessen Struktur ist
verbindlich, nicht neu erfinden.

## Ablauf

### 1. Session auswerten

Den Gesprächsverlauf dieser Session durchgehen und sammeln:

- Was wurde tatsächlich fertig (Abfragen, Module, Felder, Doku)?
- Was wurde begonnen, ist aber unfertig?
- Welche Fehler traten auf, welche sind noch nicht behoben?
- Welche Entscheidungen wurden getroffen, die man später nicht mehr herleiten kann?
- Was muss der Nutzer noch in Access selbst tun (Setup-Prozeduren, Feldbeschreibungen,
  Berichtsanpassungen, Push)?

Nur berichten, was wirklich passiert ist. Nicht abgeschlossene Arbeit nie als
erledigt darstellen, und nichts erfinden, was nicht im Verlauf steht.

### 2. Prioritäten vergeben

Für jeden offenen Punkt genau eine Stufe:

| Stufe | Bedeutung | Kriterium |
|---|---|---|
| **P1** | hoch wichtig | Blockiert die Arbeit oder etwas ist aktiv falsch: fehlerhafte Abfrage, falsche Zahlen in einem Bericht, Datenverlustrisiko |
| **P2** | normal | Soll gemacht werden, blockiert aber nichts: fehlende Datenerfassung, offene Berichtsanpassung, unklare fachliche Frage |
| **P3** | Backlog | Nice-to-have, Aufräumarbeiten, Ideen ohne Termin |

Bei Zweifel zwischen zwei Stufen die niedrigere Dringlichkeit wählen und die
Begründung in die Spalte `Details` schreiben. Falsche P1-Einträge entwerten die
Kategorie.

### 3. `backlog.md` fortschreiben

- Bestehende Struktur beibehalten: Abschnitte `P1` / `P2` / `P3` / `Erledigt`,
  Tabellen mit `ID | Titel | Details | Status`.
- Neue IDs fortlaufend im Schema `B-nn` vergeben, höchste vorhandene Nummer + 1.
  Nie eine vergebene ID wiederverwenden, auch nicht für erledigte Punkte.
- Punkte, die in dieser Session erledigt wurden, aus P1/P2/P3 entfernen und mit
  Datum in `Erledigt` eintragen (Format `YYYY-MM-DD`).
- Ändert sich die Einschätzung eines bestehenden Punktes, ihn in den passenden
  Abschnitt verschieben und im `Details`-Text begründen, warum.
- Status-Symbole wie in der Datei: 🔴 P1, 🟡 P2, ⚪ P3.
- Keine Duplikate anlegen: vor dem Eintragen prüfen, ob der Punkt schon existiert –
  dann den bestehenden Eintrag ergänzen.

### 4. `Sessions.md` fortschreiben

Neuen Abschnitt **oben** einfügen (nach der Überschrift der Datei). Existiert die
Datei nicht, mit Überschrift `# Session-Protokoll – AccessSSoT-KTQ` anlegen.

```markdown
## YYYY-MM-DD

**Thema:** <ein Satz, worum es ging>

**Erledigt**
- <Punkt mit Dateibezug, z. B. `Abfragen/Berichte/X.txt`>

**Offen** (→ backlog.md)
- P1 B-nn <Titel>
- P2 B-nn <Titel>

**Erkenntnisse**
- <Dinge, die man ohne diese Session nicht mehr wüsste – z. B. Feldnamen, die
  anders heißen als dokumentiert, oder Fallen im Access-Verhalten>
```

Datum aus der Umgebung nehmen, nicht schätzen.

### 5. Abschluss melden

Dem Nutzer knapp ausgeben:

- Anzahl neuer Backlog-Einträge je Priorität
- Was er noch selbst in Access tun muss
- Erinnerung an den Session-Ende-Workflow aus `CLAUDE.md`: in Access **Push**
  ausführen (`modGitSync.ExportAll`), danach `git commit`

Den Commit nicht selbst ausführen, außer der Nutzer verlangt es ausdrücklich.

## Projektspezifische Fallen

- `Abfragen/Berichte/` wird beim Pull **nicht** importiert – offene Punkte, die
  eine Abfrage dort betreffen, brauchen im Backlog den Hinweis auf die passende
  Setup-Prozedur (`CreateAbfrageRVAbruf` o. Ä.).
- Ein Push aus Access überschreibt die Repo-Dateien mit dem Access-Stand. Wenn in
  dieser Session Dateien im Repo geändert wurden, die noch nicht in Access
  importiert sind, das im Backlog als P1 vermerken – sonst gehen die Änderungen
  beim nächsten Push verloren.
