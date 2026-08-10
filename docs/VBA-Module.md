# VBA-Module

Alle Dateien in `VBA/` werden von `modGitSync` automatisiert aus Access exportiert und importiert. **CP1252**, nicht UTF-8.

| Datei | Inhalt |
|---|---|
| `modGitSync.bas` | Git-Synchronisation: `ExportAll` (Push) / `ImportAll` (Pull). Beim Import eines Formular-/Berichtsmoduls wird `Attribute VB_Name` der Datei gegen das Zielmodul geprüft und bei Abweichung mit `SKIP` übersprungen; lässt sich das Modul nicht leeren (Formular geöffnet), wird ebenfalls übersprungen statt angehängt |
| `modDiagnostics.bas` | Diagnose-Makros (Ausgabe → `Diagnose/`), u. a. `ExportModulDublettenDiag` — listet alle Module mit Zeilenzahl und Prozeduren und zeigt Prozedurnamen, die in mehreren Modulen `Public` sind |
| `modSetupFelder.bas` | Einmal-Setup neuer Felder + Import der Abfragen aus `Abfragen/Berichte/` (`CreateAbfrageRVAbruf`) |
| `modSetupKostenverfolgung.bas` | Einmal-Setup Kostenverfolgung: Tabellen `00_Kostengruppen` + `04_Massnahme_Vergabe`, Feld `Leistungsfortschritt_Prozent`, Unterformular, Import `Kostenverfolgung_KG` (`SetupKostenverfolgungKomplett`) |
| `modBerichtStatusDashboard.bas` | Einmal-Setup Statusbericht: Felder `RechnungZahlungsziel*`, Import der `Status - Workflow *`-Abfragen, **Erzeugung des Berichts per Code** (`SetupStatusDashboardKomplett`) |
| `modGanttStandort.bas` | Zeitbalken im Standortbericht: baut Quartalsachse Q1/26–Q4/32 im **Gruppenkopf der `TypStandortname`-Gruppierung** auf (`SetupGanttStandort`, findet die Sektion über `GroupLevel(n).ControlSource` selbst) und positioniert den Balken je Standort (`GanttZeichnen Me` aus `GroupHeaderN_Format`). Setzt `OnFormat` der Sektion auf `[Event Procedure]` und entfernt einen Handler aus einem früheren Lauf an anderer Sektion. Legt zwei **unsichtbare gebundene Textfelder** `ganttWertProjektstart`/`ganttWertProjektende` an — ohne sie liefert `rpt("Projektstart")` Fehler 2465 und jeder Balken bleibt im ersten Quartal stehen. Rasterlinien nur an den Jahresgrenzen; Quartalsziffern entfallen automatisch, wenn ein Slot unter 260 Twips fällt (`PapierPruefen` meldet, wenn die Achse über die Berichtsbreite hinausragt) |
| `modSetupStatus2.bas` | Einmal-Setup Maßnahmen Status 2: Felder der Tabelle `01a_MassnahmenlisteStatus2`, Beziehung, Import `Status2_Massnahme_Summe` + der drei RV-Abruf-Abfragen, Erzeugung beider Formulare (`SetupStatus2Komplett`) |
| `Form_Eingabe ANG_VV_ATS_RG_RGDB_ANW.cls` | Formular-Code Eingabemaske |
| `Form_sfrm_Massnahme_Vergabe.cls` | Unterformular Zuordnung Maßnahme ↔ Auftrag: 100-%-Prüfung der `Anteil_Prozent`-Summe in `Form_BeforeUpdate` (eigener Datensatz per `ID <> …` ausgeklammert), Dublettenprüfung auf `(Massnahme_ID, ANGVVATS_ID)` gegen den eindeutigen Index. Wird von `modSetupKostenverfolgung.InsertFormCode` aus dieser Datei ins Formular geschrieben |
| `Form_frm_Massnahmen_Status2.cls` | Hauptformular Positionserfassung: kaskadierende Auswahl, Summenfelder |
| `Form_sfrm_Massnahme_Status2.cls` | Unterformular Positionen (Datenblatt), inkl. Pflicht- und Dublettenprüfung |
| `Report_Rechnungsdeckblatt TR.cls` | Berichts-Code Rechnungsdeckblatt TR |

> **Setup-Module halten ihre Helfer privat.** `modSetupFelder`, `modSetupKostenverfolgung`, `modBerichtStatusDashboard` und `modSetupStatus2` tragen jeweils eine eigene private Kopie von `SetFieldProp`, `Uml`/`U` und dem Berichte-Ordner-Importer, `modGanttStandort` eine von `U`. Das ist bewusst so: die Module bleiben unabhängig voneinander einspielbar, und ein `Public` in einem Modul würde mit den gleichnamigen `Private` in den anderen kollidieren, sobald jemand dort ebenfalls auf `Public` wechselt. Zusammenführen nur gemeinsam (`backlog.md` B-13).

> **„Mehrdeutiger Name" beim Kompilieren heißt: doppelte `Public Sub` im Projekt.** Access nennt dabei eine beliebige Fundstelle — meist ein Formular-Handler, der nichts damit zu tun hat. Statt zu raten `modDiagnostics.ExportModulDublettenDiag` laufen lassen: nennt jede kollidierende Prozedur mit allen Modulen, in denen sie steht. Ursache waren `Modul1`/`Modul2`, Volldubletten von `modGitSync` bzw. `modSetupFelder` (beide am 2026-08-10 entfernt, `backlog.md` B-14). Ein aus `VBA/` gelöschtes Modul muss **auch in Access gelöscht** werden — sonst schreibt der nächste `ExportAll` die Datei zurück.

> **`rpt("Feldname")` liest nur gebundene Felder.** Ein Feld, das bloß in der Datensatzquelle steht, aber an kein Steuerelement gebunden ist, gibt in einem Berichtsereignis **Fehler 2465** — nicht `Null`. Steckt der Zugriff in einem `On Error Resume Next`, wird daraus stillschweigend `Null` und das Ereignis rechnet mit leeren Werten weiter: der Zeitbalken stand deshalb auf jeder Seite im ersten Quartal, obwohl Abfrage und Daten stimmten. Wer im Bericht auf ein Feld zugreift, das kein sichtbares Steuerelement hat, legt ein unsichtbares gebundenes Textfeld dafür an (Muster `modGanttStandort.BauDatumsfelder`).

> **Module ohne sprechenden Namen gibt es nicht.** `Modul3`/`Modul4`/`Modul5` waren nur in Access und in keinem Export — was nicht `mod<Zweck>` heißt, ist entweder Wegwerfcode und wird gelöscht, oder es wird umbenannt und hier eingetragen (`backlog.md` B-24).

Setup-Module sind **idempotent**: was schon existiert, wird übersprungen oder aktualisiert. Ein erneuter Lauf ist immer erlaubt — Ausnahme: per Code erzeugte Berichte und Formulare werden verworfen und neu gebaut.
