# Abfragen

`Abfragen/` enthält reine Berechnungsabfragen, `Abfragen/Berichte/` die Datensatzquellen von Berichten und Dokumenten. Datenmodell → [Datenmodell.md](Datenmodell.md).

## Abfragen/ (reine Abfragen)

| Datei | Inhalt |
|---|---|
| `Valorisierung ANG_VV_ATS` / `.txt` | Valorisierung Angebote, VV, Aufträge je KG |
| `Valorisierung RG_RGDB_ANW.txt` | Valorisierung Rechnungen, RGDB, Anweisungen je KG |
| `Status2_Massnahme_Summe.txt` | Positionssumme je Maßnahme — Grundlage für `PP_Aktuell_Wert` |
| `KG Einteilung bei valorisierte eingetragene Kosten` / `.txt` | KG-Einteilung für valorisierte Kosten |
| `Kostenverfolgung_Standortbezogen` / `.txt` | Kostenverfolgung standortbezogen (fachlich abgelöst, siehe `backlog.md` B-08) |
| `Standortbezogen Budgets und Maßnahmen` / `.txt` | Budget + Maßnahmen standortbezogen; führt zusätzlich `Projektstart`/`Projektende` aus `00_Standortdaten` für den Zeitbalken (siehe unten) |
| `Standortbezogen Budgets und Reserven` / `.txt` | Budget + Reserven standortbezogen |
| `Standortbezogen Maßnahmen_StandortRisiko` / `.txt` | Maßnahmen + StandortRisiko |

## Kostenverfolgung nach KG – Abfragekette

Ersetzt den alten WIP. Kornung: eine Zeile je Region × Standort × Kostengruppe. Alle Beträge sind **Zahlen**, damit `Summe([Feld])` im Berichtsfuß funktioniert — formatiert wird im Steuerelement, nicht in der Abfrage.

Inbetriebnahme: **Pull** → `modSetupKostenverfolgung.SetupKostenverfolgungKomplett` → Zuordnungen in `04_Massnahme_Vergabe` nacherfassen → **Push**. Details → [../Abfragen/Kostenverfolgung_KG_NEU/claude.md](../Abfragen/Kostenverfolgung_KG_NEU/claude.md).

| Datei | Inhalt |
|---|---|
| `KV_Standorte.txt` | Genau eine Zeile je Standort (ohne „Übergeordnet"-Ausschluss) |
| `KV_Basis_Standort_KG.txt` | Zeilenskelett: Kreuzprodukt Standorte × `00_Kostengruppen` |
| `KV_Vergeben_KG.txt` | Auftrags- und Angebotssummen PB 01/24 je Standort und KG |
| `KV_Bezahlt_KG.txt` | Geprüfte Rechnungen + Zahlungsanweisungen PB 01/24 je Standort und KG |
| `KV_LF_Basis.txt` / `KV_LF_Aktuell.txt` | Leistungsfortschritt der jüngsten Rechnung je Auftrag |
| `KV_Prognose_Auftrag.txt` | Prognose-Kaskade je Auftrag (Hochrechnung → Auftragssumme → Angebot) |
| `KV_Anteil_Massnahme.txt` | Summe `Anteil_Prozent` je Maßnahme |
| `KV_Prognose_KG.txt` | Prognose aus vergebenen Aufträgen je Standort und KG |
| `KV_Prognose_Offen.txt` | Noch nicht vergebener Schätzanteil je Standort |
| `KV_Pruefung_Anteile.txt` | **Diagnose** – Maßnahmen über 100 % zugeordnet (muss leer sein) |
| `KV_Pruefung_Zuordnung.txt` | **Diagnose** – Aufträge ohne KG-Treffer oder ohne Maßnahmenzuordnung |

## Abfragen/Berichte/ (berichtsbezogene Abfragen)

| Datei | Inhalt |
|---|---|
| `QB - Prognose BAK nach Kategorie.txt` | Prognose BAK nach Kostengruppe |
| `QB - Prognose BAK nach Region und Capex.txt` | Prognose BAK nach Region + CAPEX |
| `QB - Ueberblick Budget nach Regionen.txt` | Übersichts-Budget nach Regionen |
| `Kostenverfolgung_KG.txt` | Datensatzquelle der drei Kostenverfolgungs-Berichte (Gesamtprogramm / Region / Standort) |
| `RV-Abruf Grundlagendarstellung.txt` | Analog QB Region/CAPEX, ohne CAPEX-Spalten, mit `Menge_Qualität` + `Dienstleistung` + `Abrufpaket`. LEFT JOIN auf `Status2_Massnahme_Summe` liefert zusätzlich `Risiko_Status2_Wert`. Feld heißt `AktuellsterKostenstand` (vormals `Kostenstand`); keine Format-Textfelder mehr für `PP_BD6_Wert`/`PPBD6_Projektrisiko_Wert` — Currency-Darstellung läuft über die Formateigenschaft des Steuerelements im Bericht. `ORDER BY` sortiert nach dem vollen `IIf(...)`-Ausdruck, nicht nach dem Alias `Dienstleistung_Sort`: per DAO (`qd.SQL = ...`) geschriebene QueryDefs lösen einen Alias im `ORDER BY` nicht zuverlässig auf und fragen ihn stattdessen als Parameter ab — betrifft ebenso ARP-01/UEGARP-02 (dort `x.Dienstleistung` statt `x.Dienstleistung_Sort`) |
| `RV-Abruf Grundlagendarstellung - nur Baumaßnahmen.txt` | Wie oben, gefiltert auf leere `Dienstleistung` (= Baumaßnahmen) |
| `ARP-01 - RV-Abruf Grundlagendarstellung.txt` | Filtert auf `Abrufpaket="ARP-01"`, Gruppierung nur noch über `Dienstleistung_Sort`/`Dienstleistung_Gruppe` (3 Stufen: ÖBA+/Andere/Baumaßnahmen) — `Block_Sort`/`Block_Text` (2 Stufen) entfernt, da redundant. Status-1-Block direkt neben `PP_BD6_Wert`: `Risiko_Prozentsatz`, `Status1_Risiko_Wert`/`Status1_inkl_Risiko_Wert` (vormals `Risiko_Wert`/`PP_BD6_inkl_Risiko_Wert`) — `Risiko_Prozentsatz` ist ein reiner Status-1-Wert (aus `ProjektrisikoProzentsatz` der Maßnahmenliste, nur normiert), unabhängig von Status2-Positionen. Ehemals `RV-Abruf Grundlagendarstellung - Bau und Dienstleistung.txt`; „- Bau und Dienstleistung" im Namen entfernt, da Access-Objektnamen auf 64 Zeichen begrenzt sind (Fehler 3125). `Risiko_Aktuell_Wert` schaltet auf `Risiko_Status2_Wert` um, sobald Status2_Anzahl > 0 (analog `PP_Aktuell_Wert`) |
| `UEGARP-02 - RV-Abruf Grundlagendarstellung.txt` | Wie ARP-01 (gleicher Spaltenaufbau, `Block_Sort`/`Block_Text` entfernt, `Status1_Risiko_Wert`/`Status1_inkl_Risiko_Wert`), gefiltert auf `Abrufpaket="UEARP-02"`. Abfragename ASCII (`UEGARP-02`) und ohne „- Bau und Dienstleistung" (Längenlimit); der Filterwert im Feld `Abrufpaket` ist ebenfalls ASCII (`UEARP-02`), nicht `ÜGARP-02` — Access-Textvergleich ist exakt, ein Ü/E-Tippfehler lieferte zunächst 0 Zeilen (`backlog.md`). Zugehöriger Bericht ist eine Kopie des ARP-01-Berichts mit umgehängter Datensatzquelle |
| `RV-Abruf Status2 Positionen.txt` | Granular: eine Zeile je Status-2-Position (`01a_MassnahmenlisteStatus2`) mit Standort-/Maßnahmenkontext und Risikobetrag je Position |
| `RV-Abruf Status2 Vergleich.txt` | Maßnahmenebene: Schätzung vs. Positionssumme inkl. Risiko nebeneinander, nur Maßnahmen mit `Status2_Anzahl > 0` |
| `Rechnungsdeckblatt SR.txt` / `Rechnungsdeckblatt TR.txt` | Rechnungsdeckblätter |
| `Vergabevorschläge.txt` | Vergabevorschläge |
| `Warnschreiben - Prognose BAK nach Region und Capex.txt` | Warnschreiben BAK nach Region + CAPEX |
| `Status - Workflow Basis.txt` | Detailzeilen Statusbericht: Schritt 0–6, Betragskette, Ampel |
| `Status - Workflow Summen.txt` | Sechs Zeilen für die Säulengrafik (Anzahl + Summe + Ampelverteilung je Schritt) |
| `Status - Workflow Auftragsstand.txt` | Eine Zeile je Auftrag: Zahlungsfortschritt, offener Restbetrag, offen/abgeschlossen |
| `Status - Workflow Waisen.txt` | **Diagnose** – Rechnungen ohne gültige Auftragszuordnung (muss leer sein) |

## Maßnahmen Status 2 – Positionen unter einer Maßnahme

Eine grobe Maßnahme aus `01_Maßnahmenliste` (z. B. „Brandschutztore") wird zu ~50 genauen Positionen verfeinert. **Die Positionen ersetzen die Schätzung `Maßnahme_PP-BD6` ihrer Maßnahme, sie treten nicht dazu.**

| Objekt | Zweck |
|---|---|
| Tabelle `01a_MassnahmenlisteStatus2` | Positionen, 1:n über `Massnahme_ID`. Je Position zusätzlich `Risiko_Prozentsatz` (0–1, Standard 0%), `Menge_Qualitaet`, `AnmerkungQualitaet` (vormals `Anmerkung`) |
| Abfrage `Status2_Massnahme_Summe` | `Status2_Anzahl`, `Summe_Status2_Wert` und `Risiko_Status2_Wert` (Summe der positionsbezogenen Risikobeträge) je Maßnahme |
| Felder `PP_Aktuell_Wert` / `Risiko_Aktuell_Wert` / `AktuellsterKostenstand` | In `RV-Abruf Grundlagendarstellung`: schalten je Maßnahme automatisch um, sobald Positionen existieren |
| Abfrage `RV-Abruf Status2 Positionen` | Granulare Sicht: eine Zeile je Position mit Standortkontext und Risikobetrag |
| Abfrage `RV-Abruf Status2 Vergleich` | Maßnahmenebene: Schätzung vs. Positionssumme inkl. Risiko nebeneinander |
| Formular `frm_Massnahmen_Status2` | Auswahl Region → Standort → Maßnahme, darunter das Positions-Datenblatt mit Live-Summe und Abweichung |

> **Menge_Qualitaet/AnmerkungQualitaet bleiben Positionsdetail.** Anders als `Risiko_Prozentsatz` werden sie in `Status2_Massnahme_Summe` NICHT aggregiert (keine sinnvolle Zusammenfassung von Freitext zu einer Zeile je Maßnahme) und fließen deshalb nicht in `RV-Abruf Grundlagendarstellung` ein — dort zeigen die gleichnamigen Felder weiterhin den Maßnahmen-Wert (Status 1), auch wenn Status 2 existiert. Sichtbar sind die Positionswerte nur im Unterformular bzw. in `RV-Abruf Status2 Positionen`.

> **Risiko wird bei Status 2 je Position erfasst, nicht mehr als ein Satz auf die Maßnahme.** Einzelne Positionen tragen meist kein oder ein geringeres Risiko als die grobe Schätzung — der Maßnahmenwert `ProjektrisikoProzentsatz` ist dann nicht mehr aktuell. `Status2_Massnahme_Summe.Risiko_Status2_Wert` ist deshalb bewusst ein **absoluter Betrag** (Summe der positionsbezogenen Risikobeträge), kein Satz — ein gewichteter Durchschnittssatz über Positionen mit stark unterschiedlichem Risiko wäre irreführend.

> **Die Berichte schalten nicht von selbst um.** `PP_BD6_Wert` bleibt die reine Schätzung; wer Status 2 im Bericht sehen will, bindet die Steuerelemente auf `PP_Aktuell_Wert` (bzw. `Risiko_Aktuell_Wert`) um. Ebenso rechnet `KV_Prognose_Offen` weiter mit `Massnahme_PPBD6_Projektrisiko` — bewusst unangetastet, siehe `backlog.md` B-17/B-18.

Inbetriebnahme: **Pull** → `modSetupStatus2.SetupStatus2Komplett` → Direktbereich (Strg+G) prüfen → **Push**.

## Statusbericht Workflow

Ampel-Dashboard über `02_ANG_VV_ATS` + `03_RG_RGDB_ANW`. Sechs Workflow-Schritte: 1–3 aus Tabelle 02, ab Schritt 3 verzweigt es 1:n über `Genehmigungszahl` in die Schritte 4–6 aus Tabelle 03.

| Schritt | Bedeutung | Ampelbasis |
|---|---|---|
| 1 | VV in Ausarbeitung | Liegedauer seit Angebotsprüfung |
| 2 | VV beim AG zur Beauftragung | Liegedauer seit VV-Versand |
| 3 | Auftrag offen (ohne Rechnung) | keine – grau |
| 4 | Rechnung in Prüfung | `RechnungZahlungszielDatumbis` |
| 5 | RGDB beim AG zur Anweisung | `RechnungZahlungszielDatumbis` |
| 6 | Bezahlt / angewiesen | keine – grau, erledigt |

Ampelränge: 1 rot (überfällig oder Zahlungsziel fehlt) · 2 gelb (≤ 14 Tage) · 3 grün · 4 grau (läuft/erledigt) · 5 grau (Zahlungsziel ausgesetzt). Ist `RechnungZahlungszielDatumbis` leer und `RechnungZahlungszielKommentar` gefüllt, gilt das Ziel als ausgesetzt; sind beide leer, ist das ein roter Pflichteingabe-Fehler.

Aufträge, die bereits Rechnungen haben, erscheinen **nicht** in Schritt 3 — die vollständige Auftragssicht liefert `Status - Workflow Auftragsstand`.

> **Der Bericht wird per Code erzeugt, nicht von Hand gebaut.** `modGitSync` synchronisiert keine Berichte, deshalb ist `modBerichtStatusDashboard.CreateBerichtStatusDashboard` die einzige versionierte Quelle des Layouts. Layoutänderungen also immer im Modul vornehmen — ein erneuter Lauf verwirft den bestehenden Bericht.

## Zeitbalken im Standortbericht

Der Bericht *Factsheet – Standortbericht* zeigt den Projektzeitraum als Balken auf einer festen Quartalsachse **Q1/2026 – Q4/2032** (28 Quartale). Quelle sind `00_Standortdaten.Projektstart` / `.Projektende`, die über den `LEFT JOIN` in `Standortbezogen Budgets und Maßnahmen` in den Bericht kommen. Der Balken **schnappt auf Quartalsgrenzen ein** — ein Start am 15.11. füllt Q4 komplett.

Achse und Balken liegen im **Gruppenkopf der `TypStandortname`-Gruppierung**, nicht im Detailbereich: so gibt es je Standort genau einen Balken, unabhängig von der Zahl der Detailzeilen. Das Modul findet die Sektion über `GroupLevel(n).ControlSource` selbst; fehlt die Gruppierung oder ihr Kopfbereich, bricht es mit Klartexthinweis ab.

| Objekt | Zweck |
|---|---|
| `modGanttStandort.SetupGanttStandort` | Baut Achsenraster, Jahres- und Quartalsbeschriftung, die zwei Balkenrechtecke und die zwei unsichtbaren Datumsfelder im Gruppenkopf auf. Idempotent: alle `gantt*`-Elemente außer `ganttRahmen` werden bei jedem Lauf neu erzeugt |
| `modGanttStandort.GanttZeichnen` | Setzt `Left`/`Width`/`Visible` des Balkens je Standort; Aufruf `GanttZeichnen Me` im `GroupHeaderN_Format` |
| `modGanttStandort.GanttPositionenAusgeben` | Diagnose – gibt die Twips-Grenze jedes Quartals im Direktbereich aus |

**Die Geometrie steuert das Rechteck `ganttRahmen` im Bericht.** Existiert es, gelten dessen `Left`/`Top`/`Width`/`Height` als Achse — es darf im Entwurf frei verschoben und skaliert werden, ein erneuter `SetupGanttStandort`-Lauf richtet Raster, Beschriftung und Balken danach aus. Fehlt es, wird es aus den Konstanten im Modul angelegt. Raster und Balken rechnen beide mit `XPos()`, deshalb können Beschriftung und Balken nicht gegeneinander verdriften.

**Die Beschriftung passt sich der Achsenbreite an.** Unter 260 Twips je Quartal entfallen die Quartalsziffern ganz — unlesbar gequetschte Ziffern sind schlechter als keine. Für die volle Beschriftung braucht die Achse mindestens **7280 Twips ≈ 12,8 cm**; darunter erscheinen nur die Jahre, unter 620 Twips je Jahr zweistellig als `'26`. Verschwundene Quartalsziffern heißen also: Achse zu schmal, nicht Beschriftung verloren — `ganttRahmen` breiter ziehen und `SetupGanttStandort` erneut laufen lassen.

**Rasterlinien nur an den Jahresgrenzen.** Bei 28 Slots war eine Linie je Quartal dichter als die Information, die sie trägt; die Quartalsteilung liest sich über die Ziffern im Band darüber. Die Sollbreite der Achse ist **18480 Twips ≈ 32,6 cm** — das braucht Querformat und ein Blatt über A4 hinaus. `PapierPruefen` meldet im Direktbereich, wenn die Achse über die Entwurfsbreite des Berichts hinausragt; Papierformat und Ränder bleiben eine Entscheidung am Bericht.

Leere Datumsfelder blenden den Balken aus; ist nur eines gefüllt, erscheint ein graues Quartal statt eines blauen Zeitraums. Daten vor 2026 oder nach 2032 werden am Achsenrand geklammert und im Direktbereich gemeldet.

> **Die Datumswerte brauchen gebundene Steuerelemente.** `rpt("Projektstart")` liefert im Format-Ereignis **Fehler 2465**, solange das Feld nur in der Datensatzquelle steht — nicht `Null`. `SetupGanttStandort` legt dafür die unsichtbaren Textfelder `ganttWertProjektstart` und `ganttWertProjektende` an. Fehlen sie, steht jeder Balken im ersten Quartal, obwohl Abfrage und Daten stimmen; `GanttZeichnen` meldet diesen Fall inzwischen im Direktbereich.

> **`OnFormat` muss auf `[Event Procedure]` stehen**, sonst feuert Access das Format-Ereignis nicht und der Balken bleibt in seiner Entwurfslage stehen — Code allein im Berichtsmodul genügt nicht. `SetupGanttStandort` setzt die Eigenschaft mit.

Inbetriebnahme: **Pull** → `Projektstart`/`Projektende` in `00_Standortdaten` pflegen → `modGanttStandort.SetupGanttStandort` → Direktbereich (Strg+G) prüfen → **Push**.
