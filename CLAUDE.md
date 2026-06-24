# AccessSSoT-KTQ

> **TOP PRIORITÄT – WIP:** Die Abfrage `Abfragen/Kostenverfolgung_KG_NEU/QB_Kostenverfolgung_nach_KG.txt` ist **Work in Progress** und enthält bekannte Fehler. Nächste Arbeitssession startet hier. Details und Zielarchitektur → [Abfragen/Kostenverfolgung_KG_NEU/claude.md](Abfragen/Kostenverfolgung_KG_NEU/claude.md).

## Aufbau

SQL-Abfragen und VBA-Module für eine Microsoft Access-Datenbank (AccessSSoT-KTQ). Alle Dateien sind ohne Datumspräfix gespeichert – Versionshistorie liegt in Git.

```
VBA/                VBA-Module und Formular-Code (automatisiert aus Access exportiert)
Abfragen/           Reine Berechnungsabfragen (Valorisierung, Standort, KG)
Abfragen/Berichte/  Berichtsbezogene Abfragen (QB-, Rechnungsdeckblatt, Vergabe, Warnschreiben)
Abfragen/Kostenverfolgung_KG_NEU/  WIP – neue Kostenverfolgung nach KG
Makros/             Access-Makros (aktuell leer)
Feldnamen_Übersicht.txt  Dokumentation aller Feldnamen
```

## VBA/

| Datei | Inhalt |
|---|---|
| `Form_Eingabe ANG_VV_ATS_RG_RGDB_ANW.cls` | Formular-Code Eingabemaske |
| `Report_Rechnungsdeckblatt TR.cls` | Berichts-Code Rechnungsdeckblatt TR |
| `Modul1.bas` | Allgemeines Modul |
| `modGitSync.bas` | Modul für Git-Synchronisation |

## Abfragen/ (reine Abfragen)

Basisabfragen als Datenquelle für Berichte und weiterführende Abfragen.

| Datei | Inhalt |
|---|---|
| `Valorisierung ANG_VV_ATS` / `.txt` | Valorisierung Angebote, VV, Aufträge je KG |
| `Valorisierung RG_RGDB_ANW.txt` | Valorisierung Rechnungen, RGDB, Anweisungen je KG |
| `KG Einteilung bei valorisierte eingetragene Kosten` / `.txt` | KG-Einteilung für valorisierte Kosten |
| `Kostenverfolgung_Standortbezogen` / `.txt` | Kostenverfolgung standortbezogen |
| `Standortbezogen Budgets und Maßnahmen` / `.txt` | Budget + Maßnahmen standortbezogen |
| `Standortbezogen Budgets und Reserven` / `.txt` | Budget + Reserven standortbezogen |
| `Standortbezogen Maßnahmen_StandortRisiko` / `.txt` | Maßnahmen + StandortRisiko |

## Abfragen/Berichte/ (berichtsbezogene Abfragen)

Abfragen, die direkt als Datensatzquelle für Access-Berichte oder Dokumente dienen.

| Datei | Inhalt |
|---|---|
| `QB - Prognose BAK nach Kategorie.txt` | Prognose BAK nach Kostengruppe |
| `QB - Prognose BAK nach Region und Capex.txt` | Prognose BAK nach Region + CAPEX |
| `QB - Ueberblick Budget nach Regionen.txt` | Übersichts-Budget nach Regionen |
| `WIP-QB - Kostenverfolgung nach KG.txt` | **WIP** – QB Kostenverfolgung nach KG (Access-Export) |
| `Rechnungsdeckblatt SR.txt` | Rechnungsdeckblatt SR |
| `Rechnungsdeckblatt TR.txt` | Rechnungsdeckblatt TR |
| `Vergabevorschläge.txt` | Vergabevorschläge |
| `Warnschreiben - Prognose BAK nach Region und Capex.txt` | Warnschreiben BAK nach Region + CAPEX |

## Felddokumentation pflegen

Wenn ein neues Feld in einer Tabelle oder Abfrage angelegt wird:
1. Feld sofort in `Feldnamen_Übersicht.txt` eintragen
2. Pflichtangaben Tabellenfeld: `Feldname | Typ | Länge | Beschreibung`
3. Pflichtangaben Abfragefeld: `Feldname | Typ | Beschreibung`
4. Beschreibung **gleichzeitig** in Access-Entwurfsansicht unter „Beschreibung" eintragen (Single Source of Truth für nächste Extraktion)
