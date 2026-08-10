# Datenmodell

Fachlich ist das die Kostenverfolgung eines Brandschutz-Sanierungsprogramms: von der Budgetzuteilung je Standort über die geschätzte Maßnahme bis zur bezahlten Rechnung. Die Kette läuft **Standort → Maßnahme → Vergabe → Rechnung**.

```
00_Standortbezeichnung ──TypStandortname──┬── 01_Budgets und Reserven
   (Programm/Region/Typ/Standort)         ├── 01_Maßnahmenliste ──ID──┐
                                          └── 02_ANG_VV_ATS           │
                                                    │ ANGVVATS_ID     │
                                                    │        04_Massnahme_Vergabe (n:m, Anteil_Prozent)
                                                    │ Genehmigungszahl
                                                    └── 03_RG_RGDB_ANW
GewerkecodeELAK ──> 00_ELAK Codes.Kostengruppe ──> 00_Kostengruppen (KG-Achse)
01_Maßnahmenliste.ID ──Massnahme_ID──> 01a_MassnahmenlisteStatus2 (Positionen)
```

| Tabelle | Rolle | Schlüssel |
|---|---|---|
| `00_Standortbezeichnung` | Stammdaten Standort, Programm, Region | `TypStandortname` — **der zentrale Join-Key im ganzen Projekt** |
| `00_Standortdaten`, `01_Vollschutz/Teilschutz` | Ergänzende Standortattribute | `TypStandortname` |
| `01_Budgets und Reserven` | Budget + Reserven je Standort | `TypStandortname` |
| `01_Maßnahmenliste` | Geschätzte Maßnahme (`Maßnahme_PP-BD6`, PB 01/24) | `ID`, `TypStandortname` |
| `01a_MassnahmenlisteStatus2` | Verfeinerte Positionen, **ersetzen** die Schätzung | `Massnahme_ID` → `01_Maßnahmenliste.ID` |
| `02_ANG_VV_ATS` | Angebot / Vergabevorschlag / Auftrag | `ANGVVATS_ID`, `Genehmigungszahl`, `GewerkecodeELAK` |
| `03_RG_RGDB_ANW` | Rechnung / Rechnungsdeckblatt / Anweisung | `Genehmigungszahl` → Tabelle 02 (1:n) |
| `04_Massnahme_Vergabe` | n:m Maßnahme ↔ Auftrag mit `Anteil_Prozent` (Summe ≤ 100) | `Massnahme_ID` + `ANGVVATS_ID` |
| `00_Kostengruppen` | KG-Achse (12 Zeilen), Sonderwerte `0-8` und `##` | `KG_Code` = `[00_ELAK Codes].Kostengruppe` |
| `00_ELAK Codes` | Gewerkecode → Kostengruppe (ÖNORM 1501-1) | `Gewerkecode` |
| `00_Baukostenindex` | BKI-Werte für die Valorisierung | `Datum` |

Vollständige Feldliste mit Typ, Länge und Beschreibung: `Feldnamen_Übersicht.txt` (UTF-8, im Projektstamm).

## Zwei Regeln, die jede Abfrage betreffen

**Preisbasis.** Alles Vergleichbare wird auf **PB 01/24** valorisiert (Muster `125,2 / BKI_2020` in den `Valorisierung *`-Abfragen). `Maßnahme_PP-BD6` und `PB01_24_*` sind schon PB 01/24; Angebots- und Auftragssummen sind es nicht. Ein Einheitspreis aus einem aktuellen Angebot verfälscht den Vergleich unbemerkt.

**Feldnamen.** Umlaute, `ß`, Leerzeichen, `-` und `+` kommen in Feldnamen vor → in SQL immer `[Feldname]`. Neue Objekte deshalb ASCII benennen (`04_Massnahme_Vergabe`, `01a_MassnahmenlisteStatus2`), damit die Setup-Module ohne `Chr()`-Krücken auskommen.

Berechnete Felder wie `PP` (= `Menge × PB01_24_EHP`) oder `Positionssumme` sind **keine Tabellenfelder**, sondern Abfrage- bzw. Steuerelementausdrücke: berechnete Tabellenfelder versioniert `modGitSync` nicht.
