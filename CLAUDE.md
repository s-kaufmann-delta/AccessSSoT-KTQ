# AccessSSoT-KTQ

> **TOP PRIORITÄT – WIP:** Die Abfrage `Abfragen/Kostenverfolgung_KG_NEU/QB_Kostenverfolgung_nach_KG.txt` ist **Work in Progress** und enthält bekannte Fehler. Nächste Arbeitssession startet hier. Details und Zielarchitektur → [Abfragen/Kostenverfolgung_KG_NEU/claude.md](Abfragen/Kostenverfolgung_KG_NEU/claude.md).

## Aufbau

SQL-Abfragen und VBA-Steuerfelder für eine Microsoft Access-Datenbank (AccessSSoT-KTQ). Alle Dateien sind ohne Datumspräfix gespeichert – Versionshistorie liegt in Git.

```
VBA/          VBA-Code (Formular-Steuerfelder, Module)
Abfragen/     SQL-Abfragen und Berichte
Makros/       Access-Makros (aktuell leer)
Feldnamen_Übersicht.txt   Dokumentation aller Feldnamen
```

## VBA/

| Datei | Inhalt |
|---|---|
| `Steuerfelder Form Eingabe ANG_VV_ATS_RG_RGDB_ANG` | VBA-Steuerfelder Eingabeformular |

## Abfragen/

| Datei | Inhalt |
|---|---|
| `Valorisierung ANG_VV_ATS` | Valorisierung Angebote, VV, Aufträge je KG |
| `Valorisierung RG_RGDB_ANW.txt` | Valorisierung Rechnungen, RGDB, Anweisungen je KG |
| `QB - Kostenverfolgung nach KG` | Alte Kostenverfolgung (Referenz) – abgelöst durch `Kostenverfolgung_KG_NEU/` |
| `QB - BAK nach Kategorie` | BAK-Auswertung nach Kostengruppe |
| `QB - BAK nach Region und CAPEX` | BAK-Auswertung nach Region + CAPEX |
| `QB - BAK nach Region` | BAK-Auswertung nach Region |
| `QB - Budgets nach Region` | Budget-Auswertung nach Region |
| `QB - Ueberblick Budget nach Regionen` | Übersichts-Budget nach Regionen |
| `QB - Aufträge und Rechnungen nach Kostengruppen.txt` | Aufträge und Rechnungen je KG |
| `KG Einteilung bei valorisierte eingetragene Kosten` | KG-Einteilung für valorisierte Kosten |
| `Kostenverfolgung_Standortbezogen` | Kostenverfolgung standortbezogen |
| `Vergabevorschlag.txt` | Vergabevorschlag-Abfrage |
| `Hinweisschreiben_BAK nach Region und CAPEX` | Hinweisschreiben BAK |
| `Rechnungsdeckblatt SR` | Rechnungsdeckblatt SR |
| `Übersichtsbericht_Standorte.txt` | Übersichtsbericht Standorte |
| `Standortbezogen Budgets und Maßnahmen` | Budget + Maßnahmen standortbezogen |
| `Standortbezogen Budgets und Reserven` | Budget + Reserven standortbezogen |
| `Standortbezogen Maßnahmen_StandortRisiko` | Maßnahmen + StandortRisiko |
| `Bericht Leistung-Projekt mit Nebenkosten SQL.txt` | Bericht Leistung-Projekt mit Nebenkosten |
| `Kostenverfolgung_KG_NEU/` | **WIP** – neue Kostenverfolgungsabfrage nach KG |

## Felddokumentation pflegen

Wenn ein neues Feld in einer Tabelle oder Abfrage angelegt wird:
1. Feld sofort in `Feldnamen_Übersicht.txt` eintragen
2. Pflichtangaben Tabellenfeld: `Feldname | Typ | Länge | Beschreibung`
3. Pflichtangaben Abfragefeld: `Feldname | Typ | Beschreibung`
4. Beschreibung **gleichzeitig** in Access-Entwurfsansicht unter „Beschreibung" eintragen (Single Source of Truth für nächste Extraktion)
