# Kostenverfolgung nach KG

## Zweck

Feststellen, ob das Programm noch im Budget liegt — **gesamt, je Region und je Standort**, aufgeschlüsselt nach Kostengruppe. Fünf Stati in einer Datensatzquelle: **Vorgesehenes Budget, Vergeben, Reserve, Prognose, Bereits bezahlt**.

Eine Abfrage (`Kostenverfolgung_KG`), drei Berichte — die Berichte unterscheiden sich ausschließlich in ihren Gruppierungsebenen.

## Kornung

Eine Zeile je `Region × TypStandortname × Kostengruppe`. Alle Beträge sind **Zahlen**, nicht `Format(...,"Currency")` — sonst ist `Summe([Feld])` im Gruppenfuß nicht möglich. Formatiert wird im Berichtssteuerelement.

Preisbasis durchgehend **PB 01/24**. Maßnahmenlisten-Werte sind bereits PB 01/24; Auftrags- und Zahlungswerte werden ausschließlich über die bestehenden Valorisierungsabfragen zurückgerechnet (`125,2 / BKI_2020`). Nirgends wird doppelt valorisiert.

## KG-Achse

Das Budget ist bewusst **nicht** je Kostengruppe aufgedröselt — es wurde für KG 0–8 gesammelt definiert, KG 9 trägt die Reserven. Ist-Kosten sind dagegen über `GewerkecodeELAK → [00_ELAK Codes].Kostengruppe` je KG bekannt. Beides wird über die Dimensionstabelle `00_Kostengruppen` (12 Zeilen) in **einer** Achse geführt, sodass jeder Betrag genau eine Zeile trägt und `Summe()` auf jeder Ebene ohne Doppelzählung stimmt:

| `KG_Sort` | `KG_Code` | trägt |
|---|---|---|
| 0 | `0-8` | `Budget_Vorgesehen`, `Reserve_Standort`, `Reserve_UebLeistungen`, `Prognose_Offen` |
| 1–10 | `00` … `09` | `Vergeben`, `Rechnung_Geprueft`, `Bezahlt`, `Prognose_Vergeben` |
| 10 | `09` | zusätzlich `Budget_Vorgesehen` = `regionaleProgrammReserve` |
| 99 | `##` | Auffangzeile: ELAK-Code ohne Treffer in `[00_ELAK Codes]` |

Die Sammelzeile `0-8` nimmt auch den **noch nicht vergebenen Prognoseanteil** auf — eine unvergebene Maßnahme hat keinen ELAK-Code und damit keine KG.

Die Auffangzeile `##` existiert, damit Ist-Kosten mit unbekanntem ELAK-Code nicht stillschweigend aus dem Bericht fallen. Sie sollte leer bleiben; `KV_Pruefung_Zuordnung` listet die Verursacher.

## Budget und Reserven

- Zeile `0-8`: `Budget_Vorgesehen` = `BudgetStandortbezogen + BudgetUebergeordneteLeistungen`
- Zeile `09`: `Budget_Vorgesehen` = `regionaleProgrammReserve`
- `Reserve_Standort` / `Reserve_UebLeistungen` sind **nachrichtlich** — sie sind im Budget der Zeile `0-8` bereits enthalten und dürfen nicht dazuaddiert werden.
- `BauherrenReserve` bleibt außen vor (laut Felddoku „wird nicht angegriffen").

Quelle ist die bestehende Abfrage `[Standortbezogen Budgets und Reserven]`, unverändert eingebunden.

## Prognose-Kaskade

Je Auftrag, `LF` = `Leistungsfortschritt_Prozent` der jüngsten Rechnung:

| Fall | Prognose |
|---|---|
| `LF > 0` und geprüfte Rechnung > 0 | `Kum_Geprueft_PB01_24 / LF` — Hochrechnung, kann über **und** unter der Auftragssumme liegen |
| Auftrag erteilt (`AuftragvonAGam` gesetzt) | `PB01_24GesamtAuftragssumme` |
| nur Vergabevorschlag | `PB01_24GeprueftNeueAngebotssumme` |

`KV_Prognose_Auftrag.Prognose_Quelle` zeigt an, welcher Ast gegriffen hat.

Der **offene** Anteil kommt aus der Maßnahmenliste: `Massnahme_PPBD6_Projektrisiko × (1 − Anteil_Summe/100)`, gefiltert auf `[Maßnahme_Priorisierung_PS+BD6] In ("J","J-P","SM","E")` — analog den bestehenden BAK-Abfragen.

Gesamtprognose je Standort = `Summe(Prognose_Vergeben) + Summe(Prognose_Offen)` über alle Zeilen.

## Neue Objekte

| Objekt | Zweck |
|---|---|
| Tabelle `00_Kostengruppen` | KG-Dimension, 12 Zeilen. `KG_Text` ist nach dem Setup ein Platzhalter und muss auf die ÖNORM-Bezeichnungen gesetzt werden. |
| Tabelle `04_Massnahme_Vergabe` | n:m Maßnahme ↔ Auftrag. `Anteil_Prozent` = Anteil **der Maßnahme**, den dieser Auftrag abdeckt. Summe je Maßnahme ≤ 100. |
| Feld `03_RG_RGDB_ANW.Leistungsfortschritt_Prozent` | Bruchwert 0–1, bei der Rechnungsprüfung erfasst. |
| Formular `sfrm_Massnahme_Vergabe` | Unterformular zur Zuordnung, mit 100-%-Prüfung im `BeforeUpdate`. |

## Änderungen an bestehenden Abfragen

Beide Valorisierungsabfragen wurden **rein additiv** erweitert — bestehende `KGxx_…`-Spalten sind unangetastet, damit `RV-Abruf …`, `Vergabevorschläge` und die Rechnungsdeckblätter weiterlaufen.

`Valorisierung ANG_VV_ATS`: `ANGVVATS_ID`, `AuftragvonAGam`.

`Valorisierung RG_RGDB_ANW`: `ANGVVATS_ID`, `Rechnungsdatum`, `GeprueftRechnungam`, `Pruefdatum`, `Leistungsfortschritt_Prozent`, `PB01_24GeprueftRechnungAnweisungSumme` sowie `TypStandortname_Effektiv`. Letzteres wendet `UeberschreibungTypStandortname` endlich an — bisher wurde das Feld nur mitgeführt, überschriebene Rechnungen landeten am Standort des Auftrags.

## Inbetriebnahme

1. In Access **Pull** (`modGitSync.ImportAll`) — lädt die `KV_*`-Abfragen und die VBA-Module.
2. `modSetupKostenverfolgung.SetupKostenverfolgungKomplett` ausführen (Direktbereich Strg+G beobachten).
3. In `00_Kostengruppen` die Spalte `KG_Text` auf die ÖNORM-Bezeichnungen setzen. Vorher prüfen, welche Codes real vorkommen:
   `SELECT DISTINCT Kostengruppe FROM [00_ELAK Codes] ORDER BY 1;`
4. Unterformular `sfrm_Massnahme_Vergabe` im Auftragsformular einbinden, *Verknüpfen von / nach* = `ANGVVATS_ID`.
5. Zuordnungen Maßnahme ↔ Auftrag erfassen, Fortschritt über `KV_Pruefung_Zuordnung` messen.
6. Die drei Berichte auf `Kostenverfolgung_KG` anlegen.

## Berichte

| Bericht | Gruppierungsebenen |
|---|---|
| `KV - Kostenverfolgung Gesamtprogramm` | `KG_Sort` |
| `KV - Kostenverfolgung nach Region` | `Sortierungsnummer_Region` / `Region` → `KG_Sort` |
| `KV - Kostenverfolgung nach Standort` | `Region` → `TypStandortname` → `KG_Sort` |

Abweichung als berechnetes Steuerelement im Gruppenfuß — die eigentliche Antwort auf „sind wir noch im Budget":

```
= Summe([Budget_Vorgesehen]) - Summe([Prognose_Gesamt])
```

## Fallstricke

**Mehrere LEFT JOIN brauchen Klammern.** Access/Jet erwartet die verschachtelte Form `FROM (((A LEFT JOIN B ON …) LEFT JOIN C ON …) …)`. Ohne sie kommt „Syntaxfehler (fehlender Operator)" an der ersten oder zweiten `ON`-Klausel.

**Ausdrücke in `ON` vermeiden.** Deshalb der Zweischritt `KV_LF_Basis` → `KV_LF_Aktuell`: `Pruefdatum` wird in der Valorisierungsabfrage als Feld materialisiert, damit der Join Feld gegen Feld läuft.

**`ImportQueries` liest nur `Abfragen/` selbst.** `Kostenverfolgung_KG` liegt in `Abfragen/Berichte/` und wird über `modSetupKostenverfolgung.ImportAbfrageKostenverfolgung` importiert.

**Kodierung CP1252.** Alle `.txt`/`.bas`/`.cls` sind ANSI, weil VBA-Datei-I/O ANSI ist. Als UTF-8 gespeichert zerfallen `01_Maßnahmenliste` und `KBfürVV`.

## Bekannte Einschränkungen

- **`RechtHonorar` und `PSHonorar` sind laut Felddoku „nicht valorisiert PB01/24"**, gehen aber über `BudgetUebergeordneteLeistungen` in das vorgesehene Budget ein. Der Vergleich ist an dieser Stelle nicht preisbasisgleich. Offen, ob nachvalorisiert werden soll.
- **`Valorisierung RG_RGDB_ANW` filtert nicht auf `Entscheidungsart <> "EV"`**, `Valorisierung ANG_VV_ATS` schon. Über den `Genehmigungszahl`-Join sollten EV-Zeilen nicht durchschlagen — geprüft ist es nicht.
- **Der Join `03_RG_RGDB_ANW.Genehmigungszahl = 02_ANG_VV_ATS.Genehmigungszahl` ist nicht eindeutigkeitsgesichert.** Bei doppelten Genehmigungszahlen vervielfachen sich Rechnungen:
  `SELECT Genehmigungszahl, Count(*) FROM 02_ANG_VV_ATS GROUP BY Genehmigungszahl HAVING Count(*)>1;`
- **Solange `04_Massnahme_Vergabe` leer ist**, laufen alle Aufträge als „nicht gemappt" mit voller Prognose und alle Maßnahmen als voll offen — die Prognose ist dann zu hoch (Schätzung *und* Vergabe gezählt). Das ist absichtlich sichtbar und nicht kaschiert; `KV_Pruefung_Zuordnung` misst den Nacherfassungsstand.

## Validierung

| Prüfung | Erwartung |
|---|---|
| `SELECT TypStandortname, KG_Code, Count(*) … HAVING Count(*)>1` | leer |
| `Summe(Vergeben)` gegen `Summe(PB01_24GesamtAuftragssumme)` aus `[Valorisierung ANG_VV_ATS]` | gleich, Differenz nur über Zeile `##` |
| `Summe(Budget_Vorgesehen)` gegen `Summe(BudgetStandortbezogen + BudgetUebergeordneteLeistungen + regionaleProgrammReserve)` | exakt gleich |
| `KV_Pruefung_Anteile` | leer |
| Gesamtsumme Standort-Bericht vs. Programm-Bericht | gleich |
| Rechnung mit gesetztem `UeberschreibungTypStandortname` | landet am überschriebenen Standort |
