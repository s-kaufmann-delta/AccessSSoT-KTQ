# Claude Code Memory — Grenzen, Fallstricke, Korrekturen

Ergänzung zu [Claude-Code-Memory.md](Claude-Code-Memory.md). Diese Datei ist Recherchestand für die Tutorial-Vorbereitung — Quelle: offizielle Claude-Code-Doku (`code.claude.com/docs/en/memory`, `.../context-window`, `.../sub-agents`), Stand 2026-08-10.

Fokus: **was schiefgeht**, nicht wie man es benutzt. Für die Grundlagen siehe den Hauptbericht.

---

## Korrekturen zum ersten Bericht

| Im ersten Bericht stand | Tatsächlich | Konsequenz |
|---|---|---|
| „CLAUDE.md steht im Systemprompt" | CLAUDE.md wird als **User-Message nach dem Systemprompt** eingespielt | Erklärt, warum Befolgung nicht garantiert ist — es ist Kontext, keine erzwungene Konfiguration. Nur Hooks erzwingen wirklich etwas. |
| „MEMORY.md: Index, kein Inhalt" | Hartes Limit: **200 Zeilen oder 25 KB**, je nachdem was zuerst erreicht ist | Über dem Limit: Schreiben gelingt, aber alles danach wird beim nächsten Laden verworfen — mit Fehlermeldung an Claude, die Datei zu kürzen |
| „`@`-Import bis 5 Ebenen tief" | Maximal **4 Hops** rekursiv | Kleinigkeit, aber falsch zitiert |
| „Änderung an CLAUDE.md mitten in der Session → Cache futsch, sonst nichts" | Nach `/compact` wird **nur** die Root-`CLAUDE.md` automatisch neu eingelesen. Unterordner-`CLAUDE.md` und pfadgebundene Rules (`.claude/rules/*.md` mit `paths:`) laden erst wieder, wenn Claude eine passende Datei liest | Wenn eine Regel nach `/compact` „verschwunden" wirkt, prüfen: kam sie aus einer Unterordner-Datei? |
| „Subagent sieht CLAUDE.md, aber kein Memory" | Bestätigt — **mit Ausnahme**: die eingebauten `Explore`- und `Plan`-Agenten laden **auch kein CLAUDE.md** (für schnellere, günstigere Recherche) | Ein `abfragen-pruefer`-Subagent (custom) sieht CLAUDE.md; wenn man stattdessen `Explore` nutzt, sieht der es nicht |
| „Ein Subagent gibt einen Bericht zurück" | Korrekt, aber: seit v2.1.198 laufen Subagenten **standardmäßig im Hintergrund** und ein reduziertes Tool-Set gilt dann automatisch (kein `EnterPlanMode`, `AskUserQuestion` etc., je nach Modus) | Für dieses Projekt kaum relevant, aber erklärt, warum ein Subagent manchmal nicht das erwartete Tool nutzen kann |

---

## Was CLAUDE.md nicht kann

### 1. Es ist kein Constraint-System, sondern Kontext

> „Claude treats them as context, not enforced configuration. To block an action regardless of what Claude decides, use a PreToolUse hook instead."

Das ist der wichtigste Satz der ganzen Doku. Eine Regel wie „Ändere niemals `Modul1.bas`" in `CLAUDE.md` ist eine **Bitte**, kein Zaun. Sie kann übergangen werden — durch Unachtsamkeit, durch eine widersprüchliche Anweisung im Chat, durch schlichtes Vergessen bei langen Sessions. Was wirklich verhindert werden muss, gehört in einen **Hook** (`PreToolUse`), der als Shell-Skript läuft und unabhängig von Claudes Entscheidung greift.

**Für dieses Projekt:** Der Stop-Hook `check-doku.ps1` ist genau richtig eingesetzt — er *meldet* nur, verhindert aber nichts. Wer tatsächlich verhindern will, dass z. B. `Modul1.bas` bearbeitet wird (siehe `backlog.md` B-14, veraltete Dublette), bräuchte einen `PreToolUse`-Hook, der Schreibzugriffe auf diese Datei blockiert.

### 2. Widersprüche werden nicht erkannt, sondern zufällig aufgelöst

> „If two rules contradict each other, Claude may pick one arbitrarily."

Keine Fehlermeldung, keine Warnung — bei zwei widersprüchlichen Regeln (z. B. eine in `~/.claude/CLAUDE.md`, eine im Projekt) entscheidet sich Claude für eine, ohne dass sichtbar wird, welche und warum. Das ist ein Grund, `CLAUDE.md`-Dateien **periodisch gegeneinander zu prüfen**, nicht nur einzeln zu pflegen.

### 3. Größenlimit ist eine Empfehlung, kein Fehler — aber mit Konsequenz

CLAUDE.md-Dateien werden **komplett geladen, egal wie groß** — es gibt keinen Hard Cutoff wie bei `MEMORY.md`. Die offizielle Empfehlung ist **unter 200 Zeilen pro Datei**. Darüber hinaus:

> „Longer files consume more context and reduce adherence."

Das ist der entscheidende Punkt, der über reine Tokenkosten hinausgeht: Nicht nur wird mehr bezahlt, die **Befolgungsrate sinkt messbar**. Eine 400-Zeilen-`CLAUDE.md` wird nicht nur teurer gelesen, sondern schlechter beachtet als zwei fokussierte 150-Zeilen-Dateien.

**Für dieses Projekt:** `CLAUDE.md` hat aktuell ca. 115 Zeilen (5,9 KB) — komfortabel unter dem Richtwert.

### 4. `MEMORY.md` hat ein hartes Limit — mit Fehlermeldung, nicht nur Kürzung

> „If the file is over a limit, the write still succeeds, but Claude Code returns an error telling Claude to rewrite the index, because everything past the limit is dropped on the next load."

Das bedeutet konkret: Wenn Claude in `MEMORY.md` einen 30. Eintrag schreibt und die Datei dadurch über 25 KB wächst, bekommt Claude beim nächsten Schreibvorgang einen Fehler zurückgemeldet und muss die Datei selbst eindampfen (Details in Themendateien verschieben, alte Einträge zusammenfassen oder löschen). **YAML-Frontmatter und HTML-Kommentare zählen nicht zum Limit** — die werden vor der Zählung entfernt.

### 5. `AGENTS.md` wird nicht gelesen

Falls dieses oder ein anderes Projekt jemals mit einem anderen Agenten-Tool (z. B. Cursor, Windsurf) parallel genutzt wird und dort eine `AGENTS.md` existiert: Claude Code liest sie **nicht** automatisch. Lösung laut Doku: `CLAUDE.md` erstellen, die `AGENTS.md` per `@`-Import einbindet, plus Claude-spezifische Ergänzungen darunter. Für dieses reine Access/VBA-Projekt aktuell nicht relevant, aber gut zu wissen für zukünftige Multi-Tool-Situationen.

### 6. Externe Imports lösen einen Zustimmungsdialog aus — genau einmal

Ein `@`-Import, dessen Pfad **außerhalb** des Arbeitsverzeichnisses liegt (z. B. `@~/.claude/my-project-instructions.md` in einer Projekt-`CLAUDE.md`), zeigt beim ersten Mal einen Bestätigungsdialog. Lehnt man ab, bleibt der Import **dauerhaft deaktiviert und der Dialog erscheint nicht wieder** — das ist eine Falle: Wer versehentlich „Nein" klickt, hat einen stillschweigend toten Import, ohne erneute Warnung.

### 7. HTML-Kommentare in CLAUDE.md werden entfernt, bevor Claude sie sieht

> „Block-level HTML comments (`<!-- maintainer notes -->`) in CLAUDE.md files are stripped before the content is injected into Claude's context."

Nützlich für Notizen an menschliche Mitpfleger, die keine Tokens kosten sollen. Aber: Kommentare **innerhalb von Codeblöcken** bleiben erhalten — Vorsicht bei Beispiel-Code, der HTML-Kommentare demonstrieren soll.

---

## Was Auto-Memory nicht kann

### 1. Es ist nicht deterministisch, was gespeichert wird

> „Claude doesn't save something every session. It decides what's worth remembering based on whether the information would be useful in a future conversation."

Man kann nicht davon ausgehen, dass jede Korrektur automatisch gespeichert wird. Wer sicherstellen will, dass ein Fakt persistiert, sollte es **explizit** sagen („merke dir, dass…") statt sich auf die automatische Erkennung zu verlassen.

### 2. Themendateien werden nicht beim Sessionstart geladen

Nur `MEMORY.md` (der Index) lädt automatisch, und nur bis zum 200-Zeilen/25-KB-Limit. Themendateien wie `debugging.md` liest Claude **nur bei Bedarf**, über normale Datei-Tools. Wenn ein Fakt in einer Themendatei „verloren" wirkt: Er ist nicht verloren, aber Claude muss aktiv wissen, dass er dort nachsehen soll — meist über einen Verweis in `MEMORY.md`.

### 3. Maschinengebunden, nicht projektgebunden über Rechner hinweg

> „Auto memory is machine-local. [...] Files are not shared across machines or cloud environments."

Wer an diesem Access-Projekt von zwei Rechnern aus arbeitet (Büro-PC, Notebook), hat **zwei getrennte Memory-Verzeichnisse**. Das committete Wissen in `docs/` und `CLAUDE.md` ist der einzige Kanal, der garantiert auf beiden Rechnern gleich ist.

### 4. Kein Sharing zwischen Subagenten und Hauptsession — außer bei Fork

Bestätigt aus dem ersten Bericht, aber mit der Fork-Ausnahme: Ein **Fork** (`/subtask`, vormals `/fork`) erbt die **komplette** Konversation der Hauptsession inklusive Systemprompt und Tool-Zugriff — im Gegensatz zu einem normalen benannten Subagenten, der bei null anfängt. Für dieses Projekt bislang nicht genutzt, aber relevant, falls eine Aufgabe „im Kontext der laufenden Unterhaltung, aber ausgelagert" gebraucht wird (z. B. während man weiterarbeitet, parallel Testfälle für eine gerade geänderte Abfrage schreiben lassen).

---

## Was bei Kontext-Kompaktierung (`/compact`) tatsächlich passiert

Aus der offiziellen Kontextfenster-Simulation:

- `/compact` **ersetzt die gesamte bisherige Konversation** durch eine strukturierte Zusammenfassung. Was bleibt: deine Anfragen und Absichten, Schlüsselkonzepte, untersuchte/geänderte Dateien mit wichtigen Codeausschnitten, Fehler und ihre Behebung, offene Aufgaben, aktueller Arbeitsstand.
- **Was verloren geht:** der wörtliche Gesprächsverlauf, vollständige Tool-Ausgaben, Zwischenüberlegungen. Claude kann sich noch auf die *Arbeit* beziehen, aber nicht mehr auf den *exakten Code*, den es vorher gelesen hat.
- **Was automatisch neu geladen wird:** Systemprompt, Auto-Memory, MCP-Tools, Root-`CLAUDE.md` (inkl. `~/.claude/CLAUDE.md`).
- **Was nicht neu geladen wird:** die Skill-Beschreibungsliste (nur tatsächlich genutzte Skills bleiben erhalten), Unterordner-`CLAUDE.md`, pfadgebundene Rules.
- **Subagenten-Transkripte sind unabhängig** — eine Kompaktierung der Hauptsession betrifft sie nicht, sie liegen in eigenen Dateien.

**Praktische Konsequenz für diese Session (jetzt gerade relevant):** Wir haben gerade das Modell von Opus auf Sonnet gewechselt — das hat den Prompt-Cache invalidiert, aber den *Gesprächsverlauf* nicht angetastet. Eine `/compact` wäre etwas anderes: Sie würde den bisherigen Verlauf (inkl. der Feinheiten aus dem ersten Bericht) zusammenfassen. Für ein Tutorial, das den *Prozess* der Recherche zeigen soll, lieber vermeiden, solange die Details noch gebraucht werden.

---

## Subagenten — die Grenzen im Detail

### Was ein Subagent *nicht* erbt

Bestätigt und präzisiert:

| | Erbt ein normaler Subagent? |
|---|---|
| Gesprächsverlauf der Hauptsession | ❌ Nein (außer Fork) |
| Auto-Memory der Hauptsession | ❌ Nein — nur eigenes Memory über `memory:`-Feld |
| Output-Style (z. B. eigene Tonvorgaben) | ❌ Nein (außer Fork) |
| CLAUDE.md (alle Ebenen) | ✅ Ja — außer bei `Explore`/`Plan` |
| Git-Status-Snapshot | ✅ Ja — außer bei `Explore`/`Plan` |
| Kontextfenstergröße | Richtet sich nach **seinem eigenen** Modell, nicht dem der Hauptsession |

Der letzte Punkt ist leicht zu übersehen: Ein Subagent mit `model: haiku` hat nur 200K Kontext, selbst wenn die Hauptsession auf Opus mit 1 Mio. läuft.

### Verschachtelungstiefe ist begrenzt

Ein Subagent kann eigene Subagenten starten — standardmäßig bis **3 Ebenen** unterhalb der Hauptsession (`CLAUDE_CODE_MAX_SUBAGENT_SPAWN_DEPTH`). An der Grenze wird dem Subagenten das `Agent`-Werkzeug entzogen; er muss die Arbeit selbst erledigen. Für dieses Projekt praktisch nie relevant (ein `abfragen-pruefer` braucht keine eigenen Subagenten), aber gut zu wissen, falls man mal einen Koordinator-Agenten baut, der mehrere Prüf-Agenten aufruft.

### Gleichzeitigkeitslimit

Maximal **20 gleichzeitig laufende Subagenten** pro Session (`CLAUDE_CODE_MAX_CONCURRENT_SUBAGENTS`). Kein Limit für die *Gesamtzahl* über eine Session hinweg — nur wie viele gerade gleichzeitig laufen dürfen.

### Subagenten-Ausgaben werden auf Prompt-Injection gescannt

> „Claude Code scans each subagent's final report before Claude reads it. [...] text from those sources can carry instructions aimed at the main conversation."

Ein Subagent, der z. B. eine Webseite oder eine fremde Datei liest, könnte darin eingebettete Anweisungen zurückbringen, die wie eine Systemnachricht aussehen. Claude Code markiert solche Muster (z. B. `<system-reminder>`-Imitationen) automatisch, **ohne den Inhalt zu verändern oder zu bewerten** — der Scan ist ein Hinweis, kein Schutzwall. Tool-Aufrufe, die aus einem manipulierten Bericht folgen, laufen trotzdem durch die normale Berechtigungsprüfung.

**Für dieses Projekt:** Kaum relevant, solange Subagenten nur im eigenen Repo lesen (Abfragen, VBA, Feldliste). Relevant würde es, wenn ein Subagent z. B. eine ÖNORM-Referenz von einer Webseite holen sollte.

### Fehlerverhalten bei API-Fehlern

Ein Subagent, der wegen Rate-Limit oder Serverfehler abbricht, meldet das jetzt **als Fehler**, nicht als vermeintliches Ergebnis — das war früher (vor v2.1.199) nicht garantiert. Praktisch: Wenn ein Subagenten-Aufruf mitten in einer API-Störung abbricht, bekommt man eine klare Fehlermeldung statt eines Berichts, der wie ein valides (aber falsches) Ergebnis aussieht.

---

## Zusammengefasste Regel für das Tutorial

Wenn ein einziger Satz übrigbleiben soll, aus dem sich alles andere ableiten lässt:

> **CLAUDE.md und Memory sind Kontext, den Claude liest und versucht zu befolgen — keine Konfiguration, die etwas erzwingt. Was wirklich garantiert sein muss, gehört in einen Hook.**

Daraus folgt fast alles andere in diesem Dokument: warum Widersprüche nicht auffallen, warum Größe die Befolgung senkt statt nur Geld zu kosten, warum ein Subagent eine Regel „vergessen" kann, wenn sie nicht in seinem eigenen Kontext steht, und warum der Stop-Hook in diesem Projekt (`check-doku.ps1`) bewusst als *Meldung* und nicht als *Blockade* gebaut ist — Letzteres wäre mit einem `PreToolUse`-Hook möglich, ist hier aber nicht umgesetzt.

---

## Offene Fragen für das Tutorial-Publikum

Diese Punkte lohnen sich, um im Tutorial aktiv nachzufragen bzw. vorzubereiten:

1. **„Was passiert, wenn zwei CLAUDE.md-Dateien sich widersprechen?"** → Keine Warnung, zufällige Wahl. Gute Live-Demo: zwei widersprüchliche Regeln in `~/.claude/CLAUDE.md` und `./CLAUDE.md` anlegen und beobachten.
2. **„Kann ich verhindern, dass Claude eine bestimmte Datei ändert?"** → Nein, nicht mit CLAUDE.md allein. Nur mit einem `PreToolUse`-Hook. Guter Aufhänger, um Hooks als „echte" Kontrolle von „weicher" Instruktion abzugrenzen.
3. **„Wie groß darf `MEMORY.md` werden, bevor was kaputtgeht?"** → 200 Zeilen/25 KB, danach Fehlermeldung statt stillem Datenverlust — aber nur beim *nächsten* Schreibvorgang sichtbar.
4. **„Sieht ein Subagent, was ich gerade mit Claude besprochen habe?"** → Nein, außer bei Fork. Guter Punkt, um die Kosten/Nutzen-Abwägung Subagent vs. Fork vs. Hauptsession zu zeigen.
