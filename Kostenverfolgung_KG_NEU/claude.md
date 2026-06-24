# Kostenverfolgung nach KG (NEU) – Zielsetzung

## Zweck

Eine Access-Abfrage liefert **pro Standort (`TypStandortname`) genau eine Zeile** mit aggregierten Budget-, Vergeben-, Reserve- und Zahlungskennzahlen. Datenbasis sind die gespeicherten Valorisierungsabfragen und die Tabelle `[01_Budgets und Reserven]`, nicht mehr die veraltete Abfrage `[QB - Valorisierung VV + Aufträge + Rechnungen + Anweisungen]`.

## Gemeinsamer Schlüssel

- Join und Gruppierung über **`Trim([TypStandortname])`**.
- Zeilenkorn: **`00_Standortbezeichnung`** (`SELECT DISTINCT` mit nicht leerem Standortnamen).
- Sortierung: **`Sortierungsnummer_Region`**.

## Gespeicherte Abfragen in Access (Namen anpassen, falls abweichend)

| Rolle | Erwarteter Objektname in Access | SQL-Archiv-Referenz |
|--------|----------------------------------|----------------------|
| Vergeben (Auftrag je KG) | `[Valorisierung ANG_VV_ATS]` | `20260413_Valorisierung ANG_VV_ATS` |
| Bereits bezahlt (Anweisung je KG) | `[Valorisierung RG_RGDB_ANW]` | `20260302_Valorisierung RG_RGDB_ANW.txt` |

Wenn Ihre gespeicherten Abfragen **andere Namen** haben, in `20260413_QB_Kostenverfolgung_nach_KG.txt` die beiden `FROM […]`-Zeilen in den Unterabfragen `vergeben` und `bezahlt` anpassen.

**Tabelle Budget:** `[01_Budgets und Reserven]` – Feld **`RechtHonorar`** (mit „t“).

## Berichtskompatibilität

Die Datensatzquelle muss **exakt diese Spaltennamen** liefern, damit bestehende Berichtsausdrücke mit `Summe([Feldname])` funktionieren:

- **Reserve (Budget):** `StandortReserve`, `UebergeordneteLeistungenReserve`, `RegionaleProgrammReserve`
- **Vergeben:** `KG02_PB01_24Auftragssumme` … `KG08_PB01_24Auftragssumme` (kein KG01, kein KG09)
- **Bereits bezahlt:** `KG02_PB01_24AnweisungZahlungSumme` … `KG08_PB01_24AnweisungZahlungSumme`

**Alias-Regel:** Die Abfrage `Valorisierung ANG_VV_ATS` liefert `KGxx_PB01_24GesamtAuftragssumme`. Die Kostenverfolgung summiert diese Werte pro Standort und benennt das Ergebnis **`KGxx_PB01_24Auftragssumme`** (gleiche inhaltliche Logik wie PB01_24-Auftrag je KG).

## Weitere Budget-Spalten (vorgesehenes Budget)

Zusätzlich zu den Reserven: `BudgetStandortbezogen`, `StandortHonorare`, `BudgetUebergeordneteLeistungen`, `PSHonorar`, `RechtHonorar`.

## Prognose (Roadmap, noch nicht gebunden)

- **Aktuell:** Spalte `Prognose_Platzhalter` = `Null` in der Hauptabfrage.
- **Geplant:** KG 2–6 gesamt aus `01_Maßnahmenliste`.`Massnahme_PPBD6_Projektrisiko` (Summe pro Standort, ohne KG-Split).
- **Geplant:** KG 7 aus Valorisierung, gefiltert auf `GewerkecodeELAK`, das mit **7** beginnt.
- Offen: Differenz Grobkostenschätzung vs. feinere Kostenschätzung.

## Mehrere LEFT JOIN in Access (Klammern)

Access/Jet erwartet bei **mehr als einem JOIN** eine **verschachtelte** Form, z. B.  
`FROM ( ( ( … ) AS combined LEFT JOIN … AS vergeben ON … ) LEFT JOIN … AS bezahlt ON … )`.  
Ohne diese Klammern meldet Access oft einen **Syntaxfehler (fehlender Operator)** an der ersten oder zweiten `ON`-Klausel. Die Datei `20260413_QB_Kostenverfolgung_nach_KG.txt` ist entsprechend geklammert.

## Lange SQL in Access

Access begrenzt die SQL-Länge einer Abfrage. Falls die gesamte Anweisung zu lang wird, die Unterabfragen `vergeben` und `bezahlt` (und optional `budgets`) als **eigene gespeicherte Abfragen** anlegen und in der Hauptabfrage darauf verweisen.

## Validierung

- Ergebnis: eine Zeile pro Standort aus `00_Standortbezeichnung` (keine doppelten `TypStandortname`).
- Stichprobe: Summen `KG02_PB01_24Auftragssumme` vs. Summe der zugrunde liegenden `KG02_PB01_24GesamtAuftragssumme` in `Valorisierung ANG_VV_ATS` pro Standort; Zahlungen analog gegen `Valorisierung RG_RGDB_ANW`.

## Datei

- `20260413_QB_Kostenverfolgung_nach_KG.txt` – vollständige SQL zum Einfügen in Access (Abfrageentwurf → SQL-Ansicht). Beim Kopieren die **gesamte** Anweisung bis einschließlich `ORDER BY` übernehmen, damit die letzte `ON`-Zeile nicht abgeschnitten wird.
