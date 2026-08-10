# Claude Code Memory — Bericht und Tutorial

Stand: 2026-08-10. Beispiele stammen aus diesem Repo (`AccessSSoT-KTQ`).

Kurzfassung: Es gibt **drei getrennte Gedächtnisse**. Sie unterscheiden sich in Lebensdauer, Ladezeitpunkt und Tokenkosten. Wer sie verwechselt, bezahlt entweder zu viel Kontext oder verliert Wissen zwischen Sessions.

Der wichtigste Satz vorweg, belegt aus der offiziellen Doku: **CLAUDE.md und Memory sind Kontext, den Claude zu befolgen versucht — keine erzwungene Konfiguration.** Was garantiert gelten muss, gehört in einen Hook. Details, Grenzen und Fallstricke dazu: [Claude-Code-Memory-Grenzen.md](Claude-Code-Memory-Grenzen.md).

---

## 1. Die drei Gedächtnisse

| | `CLAUDE.md` (+ Imports) | Memory-Verzeichnis | Session-Kontext |
|---|---|---|---|
| **Wo** | `./CLAUDE.md`, `~/.claude/CLAUDE.md`, Unterordner-`CLAUDE.md` | `~/.claude/projects/<projekt-slug>/memory/` + `MEMORY.md` | Nur im laufenden Chat |
| **Wann geladen** | Bei Sessionstart, komplett, immer | `MEMORY.md` als Index immer; einzelne Dateien bei Bedarf | Wächst mit jedem Turn |
| **Lebensdauer** | Bis jemand die Datei ändert | Dauerhaft, sessionübergreifend | Weg beim `/clear` |
| **Wer schreibt** | Du, per Editor oder `#` | Claude (auf deine Anweisung) | Der Gesprächsverlauf |
| **Tokenkosten** | Fix, in **jeder** Anfrage | Index fix, Rest on demand | Steigend |
| **Wofür** | Regeln, Konventionen, Projektaufbau | Fakten über dich, Feedback, Warum-Wissen | Nur der aktuelle Task |

### Hierarchie von `CLAUDE.md`

Geladen wird von oben nach unten, spätere Ebenen ergänzen (und überschreiben bei Konflikt) die früheren:

1. Enterprise-Policy (falls die IT eine ausgerollt hat)
2. `~/.claude/CLAUDE.md` — **du** über alle Projekte hinweg („Antworte auf Deutsch", „keine Emojis")
3. `./CLAUDE.md` — **dieses Projekt**, liegt in Git, gilt für alle im Team
4. `unterordner/CLAUDE.md` — wird erst geladen, wenn Claude eine Datei aus diesem Ordner liest

Punkt 4 ist der unterschätzte Hebel: Ein `Abfragen/CLAUDE.md` mit SQL-Konventionen kostet nichts, solange nur an VBA gearbeitet wird.

> `CLAUDE.local.md` ist veraltet. Persönliche Ergänzungen gehören in `~/.claude/CLAUDE.md` oder in eine per `@` importierte, gitignorierte Datei.

### Das Memory-Verzeichnis

Eine Datei = ein Fakt. Frontmatter, dann der Fakt im Klartext:

```markdown
---
name: preisbasis-pb0124
description: Warum alle Vergleiche auf PB 01/24 valorisiert werden
metadata:
  type: project
---

Sämtliche Kostenvergleiche laufen auf Preisbasis 01/2024, weil das
Programmbudget 2024 beschlossen wurde. Angebots- und Auftragssummen sind
**nicht** valorisiert und müssen über `125,2 / BKI_2020` zurückgerechnet
werden. Siehe [[valorisierung-abfragen]].
```

Dazu eine Zeile in `MEMORY.md`:

```markdown
- [Preisbasis PB 01/24](preisbasis-pb0124.md) — warum alles auf 01/2024 valorisiert wird
```

`MEMORY.md` ist der Index und wird jede Session geladen — deshalb dort **nie** Inhalt, nur Zeiger. In diesem Projekt ist das Verzeichnis aktuell leer; das Wissen steckt komplett in `CLAUDE.md` und `docs/`. Das ist legitim: Was ins Repo gehört, gehört ins Repo.

**Faustregel für die Abgrenzung:** Memory ist für Wissen, das *nicht* aus dem Code hervorgeht — warum eine Entscheidung so fiel, welche Zahl fachlich abgesegnet ist, wie du arbeiten willst. Alles, was man durch Lesen des Repos herausfindet, gehört nicht hinein.

---

## 2. `CLAUDE.md` richtig schreiben

Das Ziel ist nicht Vollständigkeit, sondern **Entscheidungshilfe**. Jede Zeile muss eine Frage beantworten, die sonst falsch beantwortet würde.

### Gut vs. schlecht

```markdown
❌ Das Projekt verwaltet Kosten in einer Access-Datenbank.
   Es gibt Abfragen und VBA-Module. Bitte sauber arbeiten.
```

Das weiß Claude nach einem Blick ins Verzeichnis. Kostet Tokens, ändert nichts.

```markdown
✅ Die `.txt`-Abfragen und `.bas`/`.cls`-Dateien sind **CP1252**, nicht UTF-8 —
   VBA-Datei-I/O (`Print #` / `Line Input`) ist ANSI. Beim Bearbeiten die
   Kodierung erhalten, sonst zerfallen `01_Maßnahmenliste` und `KBfürVV`
   und Access findet die Objekte nicht mehr.
```

Das ist nicht ableitbar, es hat eine Begründung, und ohne die Zeile geht garantiert etwas kaputt. Genau so sieht eine gute Regel aus.

### Was rein gehört

- **Fallen**, die man nicht sieht (Kodierung, `modGitSync` liest keine Unterordner)
- **Konventionen**, die Konsequenzen haben (ASCII-Namen, weil sonst `Chr()`-Krücken nötig sind)
- **Workflow-Reihenfolgen** (Pull → arbeiten → `/end-session` → Push → commit)
- **Stil** — kurz halten, nicht ausufern (siehe „Stimme" in unserer `CLAUDE.md`)

### Was nicht rein gehört

- Verzeichnisstrukturen, die `ls` zeigt
- Allgemeinwissen („schreibe sauberen Code", „sei gründlich")
- Historie („früher hieß das anders") — das steht in Git
- Feldlisten, Datenkataloge, alles Große → **verlinken statt einbetten**

### Ein häufiger Fehler: zu laute Sprache

Aktuelle Modelle folgen dem Systemprompt sehr genau. Formulierungen, die für ältere Modelle nötig waren, führen heute zu Übersteuerung:

| Alt (für ältere Modelle geschrieben) | Heute |
|---|---|
| `KRITISCH: Du MUSST immer zuerst docs/Abfragen.md lesen!!` | `Vor jeder Arbeit an einer Abfrage lesen.` |
| `Im Zweifel IMMER nachfragen` | *(streichen — führt zu ständigen Rückfragen)* |
| `Sei gründlich, arbeite nicht schlampig` | *(streichen)* |

Wenn fünf Regeln „KRITISCH" sind, ist keine mehr kritisch. Betonung ist ein gezielter Fix für eine nachweislich untergewichtete Regel, kein Grundton.

### Einträge schnell ergänzen

- `#` am Zeilenanfang eintippen → Claude Code fragt, in welche Memory-Datei der Satz soll
- `/memory` → öffnet die Memory-Dateien zum Bearbeiten
- `/init` → erzeugt eine erste `CLAUDE.md` aus dem Codebestand

Nach größeren Umbauten an `CLAUDE.md` die Session neu starten — verlass dich nicht darauf, dass eine Änderung mitten in der Session sofort greift.

---

## 3. `@`-Import vs. Markdown-Link — der wichtigste Hebel

Zwei Schreibweisen, die gleich aussehen und völlig verschieden wirken:

| Schreibweise | Wirkung | Kosten |
|---|---|---|
| `@docs/Datenmodell.md` | Datei wird **eingebettet**, Inhalt landet im Systemprompt | Voller Umfang, in **jeder** Anfrage |
| `[docs/Abfragen.md](docs/Abfragen.md)` | Nur ein **Hinweis**, dass es die Datei gibt | Fast null, bis Claude sie liest |

Regeln für `@`:
- Rekursiv bis **4 Hops** tief (eine importierte Datei darf selbst importieren)
- Wird **nicht** ausgewertet innerhalb von Code-Blöcken oder Backticks — genau deshalb steht `@docs/…` in diesem Dokument teilweise in Backticks
- Funktioniert auch mit absoluten Pfaden und `~/`
- Zeigt der Pfad **außerhalb** des Arbeitsverzeichnisses (z. B. `@~/.claude/eigene-notizen.md`), erscheint beim ersten Mal ein Zustimmungsdialog. Lehnt man ab, bleibt der Import dauerhaft deaktiviert — **ohne erneute Nachfrage**.

### Wie dieses Projekt es macht

In unserer `CLAUDE.md`:

```markdown
## Hintergrund

@docs/Datenmodell.md
@docs/VBA-Module.md

Das Abfrage-Inventar ist bewusst **nicht** eingebunden, sondern bei Bedarf
zu lesen: [docs/Abfragen.md](docs/Abfragen.md)
```

Das ist die richtige Aufteilung, und zwar aus einem konkreten Grund:

- **Datenmodell** (3,2 KB) braucht man bei *jeder* Aufgabe — welche Tabelle über welchen Key hängt, ist immer relevant. → `@`
- **VBA-Module** (2,8 KB) klein genug, und die Setup-Modul-Logik ist eine ständige Stolperfalle. → `@`
- **Abfragen-Inventar** (8,7 KB) braucht man nur, wenn man an einer Abfrage arbeitet. Das ist vielleicht jede zweite Session. → Link
- **`Feldnamen_Übersicht.txt`** (106 KB, ~30.000 Token) → **niemals** `@`. Das wäre ein Drittel eines 100k-Kontexts für eine Nachschlagetabelle.

### Tote Verweise

`CLAUDE.md` verweist auf `Sessions.md` — die Datei existiert aktuell nicht. Bei einem Markdown-Link ist das harmlos (Claude merkt es beim Lesen). Bei `@Sessions.md` wäre es ein Import ins Leere. Prüfe Verweise beim Aufräumen mit:

```powershell
Select-String -Path CLAUDE.md -Pattern '@[\w./-]+\.md' -AllMatches |
  ForEach-Object { $_.Matches.Value }
```

---

## 4. Token-Ökonomie

### Was dieses Repo kostet

| Datei | Größe | ≈ Token | Wann geladen |
|---|---:|---:|---|
| `CLAUDE.md` | 5,9 KB | ~1.700 | immer |
| `docs/Datenmodell.md` (via `@`) | 3,2 KB | ~950 | immer |
| `docs/VBA-Module.md` (via `@`) | 2,8 KB | ~800 | immer |
| **Summe Systemprompt-Anteil** | **11,9 KB** | **~3.500** | **immer** |
| `docs/Abfragen.md` | 8,7 KB | ~2.400 | bei Bedarf |
| `backlog.md` | 6,6 KB | ~1.900 | bei Bedarf |
| `Feldnamen_Übersicht.txt` | 106 KB | ~30.000 | bei Bedarf, besser per Grep |

Token sind grob geschätzt (deutscher Text, ~3,4 Zeichen/Token). Die echten Zahlen zeigt `/context` in Claude Code.

~3.500 Token Grundlast bei 1 Mio. Kontextfenster sind 0,35 % — völlig unproblematisch. Das Problem entsteht erst, wenn jemand `@Feldnamen_Übersicht.txt` einträgt.

### Prompt-Caching: warum Geld nicht das Problem ist

Der Systemprompt (inklusive `CLAUDE.md` und aller `@`-Importe) steht ganz oben in der Anfrage und wird deshalb **gecacht**:

- **Cache-Schreiben:** 1,25× Normalpreis (5-Minuten-TTL) bzw. 2× (1-Stunden-TTL)
- **Cache-Lesen:** ~0,1× Normalpreis
- **Break-even:** ab der zweiten Anfrage (5-min-TTL)

Caching ist ein **Präfix-Abgleich**: Ändert sich ein einziges Byte an Position N, ist alles ab N ungültig. Praktische Folgen:

1. **`CLAUDE.md` mitten in der Session ändern → Cache futsch.** Die nächste Anfrage zahlt alles neu. Kein Drama, aber sammle Änderungen lieber und starte danach neu.
2. **Modellwechsel → Cache futsch.** Caches sind modellgebunden. `/model` mitten in einer langen Session kostet einen vollen Neuaufbau. (Genau das ist in dieser Session gerade passiert: Wechsel von Opus 5 auf Sonnet 5 — der bisherige Cache ist weg, der Gesprächsverlauf aber nicht.)
3. **Mindestgröße:** Unter ~512 Token (Opus 5) bzw. ~1024 Token (Opus 4.8, Sonnet 5) wird gar nicht erst gecacht. Unsere 3.500 Token liegen komfortabel darüber.

**Der eigentliche Kostenfaktor ist also nicht Geld, sondern Aufmerksamkeit.** Eine 40-KB-`CLAUDE.md` mit 200 Regeln wird gelesen, aber jede einzelne Regel wiegt weniger. Zwölf präzise Regeln schlagen zweihundert vage.

### Faustregeln

- `CLAUDE.md` unter ~8 KB halten
- Alles über 10 KB verlinken statt importieren
- Große Nachschlagewerke gar nicht laden — Claude soll `Grep` benutzen:
  ```markdown
  Feldliste: `Feldnamen_Übersicht.txt` — nicht komplett lesen,
  gezielt mit Grep nach `ABFRAGE: <Name>` oder `TABELLE: <Name>` suchen.
  ```
- Einmal pro Quartal ausmisten: Welche Regel hat in den letzten zehn Sessions etwas verhindert?

---

## 5. Backlog, Ticketing, Priorisierung

Hier trennen sich drei Dinge, die oft vermischt werden:

| Werkzeug | Lebensdauer | Sichtbar für | Wofür |
|---|---|---|---|
| **TodoWrite** (Session-Todos) | Nur dieser Turn/diese Session | Nur dich, live | Schrittliste für die aktuelle Aufgabe |
| **`backlog.md`** | Dauerhaft, in Git | Team | Offene Punkte, priorisiert |
| **Memory** | Dauerhaft, lokal | Nur dich | *Warum* etwas so entschieden wurde |

Ein Beispiel aus diesem Repo, alle drei Ebenen an derselben Sache:

- **Todo (flüchtig):** „`KV_Prognose_Offen` öffnen → Feldbindung prüfen → SQL anpassen → testen"
- **Backlog (dauerhaft):** `B-18 | Kostenverfolgung auf Status 2 umstellen | P2`
- **Memory (Warum):** „Die Prognosekette wurde bewusst nicht auf Status 2 umgestellt, weil das Zusammenspiel mit `04_Massnahme_Vergabe` fachlich ungeklärt ist. Entscheidung liegt bei der Programmleitung."

### Warum der Backlog Tokens spart

Das ist der unterschätzte Nebeneffekt. Ohne Backlog:

> „Kannst du dir mal die Prognose ansehen? Da rechnet irgendwas noch mit der alten Schätzung statt mit den erfassten Positionen, glaube ich in einer der KV-Abfragen, aber ich weiß nicht mehr welcher…"

Mit Backlog:

> „Mach B-18."

Claude liest eine Zeile und weiß: welche Abfrage, welches Feld, welches Problem, welche Abhängigkeit (B-04). Eine **ID ist ein Kontext-Anker** — sie ersetzt drei Absätze Erklärung und, wichtiger, ersetzt sie *korrekt*.

### Priorisierung

Unser Schema in `backlog.md`:

- **P1** — blockiert, oder etwas ist aktiv falsch (`B-02`: Formular wirft Fehler)
- **P2** — soll gemacht werden, blockiert aber nichts (`B-07`: Duplikatprüfung `Genehmigungszahl`)
- **P3** — Nice-to-have, Aufräumen (`B-14`: `Modul1.bas` entfernen)

Damit das funktioniert, müssen zwei Dinge stimmen:

1. **IDs laufen fort und werden nie recycelt.** `B-15` bleibt `B-15`, auch nach dem Erledigen — sonst zeigen Sessions.md-Einträge und Commit-Messages ins Leere.
2. **Der Detailgrad muss reichen, um wieder einzusteigen.** Vergleiche:
   ```markdown
   ❌ | B-99 | Prognose fixen | | 🟡 Offen |
   ✅ | B-18 | Kostenverfolgung auf Status 2 umstellen |
        `KV_Prognose_Offen` rechnet weiter mit `Massnahme_PPBD6_Projektrisiko`,
        also mit der Schätzung — auch wenn für die Maßnahme längst Positionen
        erfasst sind. Bewusst unangetastet gelassen, weil die Prognosekette
        fachlich zu klären ist (Zusammenspiel mit B-04) | 🟡 Offen |
   ```
   Die zweite Zeile kostet 40 Wörter und spart eine halbe Stunde Wiedereinstieg.

### Der Schließ-Mechanismus

Ein Backlog ohne Prozess verrottet. In diesem Projekt hängt er an zwei Stellen:

- Die Doku-Pflicht in `CLAUDE.md`: *„Etwas bewusst offen gelassen → Eintrag in `backlog.md` mit nächster freier ID"*
- Der Skill `/end-session`, der am Sessionende `Sessions.md` und `backlog.md` fortschreibt

Dazu kommt der Stop-Hook `.claude/hooks/check-doku.ps1`: Er läuft nach jedem Turn und meldet, wenn Abfrage- oder Moduldateien ohne passende Doku-Änderung im Arbeitsbaum liegen. **Ein Hook ist verlässlicher als eine Regel im Prompt** — er wird von der Umgebung ausgeführt, nicht vom Modell erinnert. Was sich als Hook erzwingen lässt, gehört nicht in `CLAUDE.md`.

---

## 6. Modelle

### Was aktuell verfügbar ist

| Modell | Kontext | Input / Output je 1 Mio. Token | Wofür |
|---|---:|---|---|
| Claude Opus 5 | 1 Mio. | 5 $ / 25 $ | Standard für alles Anspruchsvolle |
| Claude Sonnet 5 | 1 Mio. | 3 $ / 15 $ | Hohes Volumen, gutes Preis-Leistungs-Verhältnis |
| Claude Haiku 4.5 | 200 K | 1 $ / 5 $ | Einfach, schnell, mechanisch |
| Claude Fable 5 | 1 Mio. | 10 $ / 50 $ | Härteste Langläufer-Aufgaben |

Umschalten mit `/model`. Zusätzlich gibt es `/fast` (Fast Mode) — dasselbe Opus-Modell mit höherer Ausgabegeschwindigkeit, zu Aufpreis; **kein** Downgrade auf ein kleineres Modell.

### Wie ich die Wahl treffen würde

Der Reflex „immer das Größte" ist teuer und selten nötig. Der bessere Reflex ist: **an der Fehlerkosten orientieren.**

| Aufgabe in diesem Projekt | Modell | Warum |
|---|---|---|
| SQL-Kette umbauen (`KV_*` → `Kostenverfolgung_KG`) | Opus | Viele Abhängigkeiten, Fehler fällt erst im Bericht auf |
| Neues Setup-Modul entwerfen | Opus | Idempotenz + Fehlerbehandlung + Doku-Pflicht gleichzeitig |
| Feldbeschreibungen in `Feldnamen_Übersicht.txt` nachtragen | Sonnet | Mechanisch, Ergebnis sofort prüfbar |
| Umlaute in einer `.txt` korrigieren | Haiku | Rein mechanisch |
| Backlog aufräumen, Duplikate finden | Sonnet | Textarbeit, geringe Fehlerkosten |

Zwei Dinge, die man dabei wissen muss:

1. **Modellwechsel invalidiert den Prompt-Cache.** Nicht mitten in einer langen Session hin- und herschalten. Besser: Für die mechanische Teilaufgabe einen Subagenten mit kleinerem Modell starten (siehe unten) und die Hauptsession auf einem Modell lassen.
2. **Kontextfenster ist nicht alles.** Haiku hat 200 K statt 1 Mio. — für die Aufgaben, für die man Haiku nimmt, reicht das immer.

---

## 7. Subagenten

Ein Subagent ist eine **eigene Session mit eigenem Kontextfenster**, die parallel läuft und am Ende nur ihr Ergebnis zurückgibt.

### Was er sieht und was nicht

| | Sieht der Subagent? |
|---|---|
| `CLAUDE.md` + `@`-Importe | ✅ Ja — er läuft im selben Projektverzeichnis |
| Der bisherige Gesprächsverlauf | ❌ Nein — er startet leer |
| Dateien im Repo | ✅ Ja, über seine Werkzeuge |
| Sein eigener Systemprompt aus `.claude/agents/*.md` | ✅ Ja |
| Was zurückkommt | Nur der **Abschlussbericht**, nicht der Weg dorthin |

Der letzte Punkt ist der eigentliche Zweck. Ein Subagent, der 40 Dateien durchsucht, verbrennt 60.000 Token — aber im Hauptkontext landen davon nur die zehn Zeilen Ergebnis. **Subagenten sind in erster Linie ein Kontext-Sparhebel, nicht ein Parallelisierungs-Hebel.**

### Ein Subagent für dieses Projekt

`.claude/agents/abfragen-pruefer.md`:

```markdown
---
name: abfragen-pruefer
description: Prüft eine SQL-Abfrage gegen Datenmodell und Preisbasis-Regel. Aufrufen, bevor eine geänderte Abfrage nach Access zurückgeht.
tools: Read, Grep, Glob
model: sonnet
---

Du prüfst genau eine Abfrage aus `Abfragen/` oder `Abfragen/Berichte/`.

Prüfe in dieser Reihenfolge:
1. Sind alle Feldnamen mit Umlauten, `ß`, Leerzeichen, `-` oder `+`
   in eckige Klammern gesetzt?
2. Sind alle referenzierten Felder in `Feldnamen_Übersicht.txt` vorhanden?
   (Gezielt greppen, Datei nicht komplett lesen — sie ist 106 KB groß.)
3. Preisbasis: Werden Angebots- oder Auftragssummen ohne Valorisierung
   auf PB 01/24 mit `Maßnahme_PP-BD6` oder `PB01_24_*` verglichen?
4. Joins: Läuft die Kette über `TypStandortname` bzw. `Genehmigungszahl`?
   Gibt es einen unbeabsichtigten Cross Join?

Antworte als Liste `BEFUND: <Zeile> — <Problem> — <Vorschlag>`.
Wenn nichts zu beanstanden ist: `OK: <Abfragename> geprüft, keine Befunde.`
Ändere keine Dateien.
```

Aufruf: `Prüfe KV_Prognose_Offen mit dem abfragen-pruefer.`

Beachte drei Entwurfsentscheidungen:

- **`tools:` ist auf Lesen beschränkt** — der Prüfer soll prüfen, nicht reparieren.
- **`model: sonnet`** — Regelabgleich, keine tiefe Planung. Spart Geld, ohne dass die Qualität leidet.
- **Das Feldnamen-Verbot ist explizit** — der Subagent kennt zwar `CLAUDE.md`, aber die 106-KB-Falle steht dort nicht, also steht sie hier.

### Wann kein Subagent

- Einzelner bekannter Fakt („in welcher Zeile steht X") → direkt greppen, ein Subagent ist teurer als die Frage
- Aufgabe braucht den Gesprächsverlauf („mach das eben Besprochene jetzt für Region Süd") → der Subagent kennt das Besprochene nicht
- Iteratives Vorgehen mit Zwischenrückfragen → der Subagent kann nicht nachfragen, er liefert einmal ab

### Zusammenspiel mit den anderen Ebenen

- **`CLAUDE.md`** ist die gemeinsame Basis — jeder Subagent bekommt sie. Deshalb: Regeln, die für *alle* gelten, gehören dorthin, nicht in jede Agentendatei.
- **Memory** liest ein Subagent **nicht** automatisch. Wenn er einen Fakt braucht, muss er im Agentenprompt stehen oder er muss die Datei lesen können.
- **Backlog** ist perfektes Subagenten-Futter: „Arbeite B-13 ab" ist ein vollständig spezifizierter Auftrag ohne Gesprächskontext.

---

## 8. Einrichtungs-Checkliste

Für ein neues Projekt, in dieser Reihenfolge:

1. **`/init`** ausführen → erste `CLAUDE.md`
2. Diese zusammenstreichen auf das, was **nicht ableitbar** ist
3. Große Hintergrunddokumente nach `docs/` auslagern
4. Pro Dokument entscheiden: `@`-Import (jede Session gebraucht, klein) oder Link (situativ oder groß)
5. **`backlog.md`** anlegen mit ID-Schema und Prioritätsdefinition
6. **Hooks** für alles, was sich erzwingen lässt (Doku-Pflicht, Formatierung, Tests)
7. **Skills** für wiederkehrende Abläufe (`/end-session`)
8. **Subagenten** für wiederkehrende Prüfungen, mit eingeschränkten `tools:` und passendem `model:`
9. Erst danach: **Memory-Dateien** für Wissen, das nirgends im Repo Platz hat

Und laufend: `/context` ansehen, wenn sich eine Session zäh anfühlt. Meistens ist etwas geladen, das nicht geladen sein müsste.

---

## Verweise

- Projektregeln: [CLAUDE.md](../CLAUDE.md)
- Datenmodell: [docs/Datenmodell.md](Datenmodell.md) · VBA: [docs/VBA-Module.md](VBA-Module.md) · Abfragen: [docs/Abfragen.md](Abfragen.md)
- Offene Punkte: [backlog.md](../backlog.md)
- Session-Skill: [.claude/skills/end-session/SKILL.md](../.claude/skills/end-session/SKILL.md)
- Doku-Hook: [.claude/hooks/check-doku.ps1](../.claude/hooks/check-doku.ps1)
