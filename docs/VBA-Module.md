# VBA-Module

Alle Dateien in `VBA/` werden von `modGitSync` automatisiert aus Access exportiert und importiert. **CP1252**, nicht UTF-8.

| Datei | Inhalt |
|---|---|
| `modGitSync.bas` | Git-Synchronisation: `ExportAll` (Push) / `ImportAll` (Pull) |
| `modDiagnostics.bas` | Diagnose-Makros (Ausgabe → `Diagnose/`) |
| `Modul1.bas` | Veraltete Volldublette von `modGitSync` — nicht verwenden, siehe `backlog.md` B-14 |
| `Modul2.bas` | Einmal-Setup Feld `Dienstleistung` + Abfrage `RV-Abruf Grundlagendarstellung` (`SetupDienstleistungKomplett`) |
| `modSetupFelder.bas` | Einmal-Setup neuer Felder + Import der Abfragen aus `Abfragen/Berichte/` (`CreateAbfrageRVAbruf`) |
| `modSetupKostenverfolgung.bas` | Einmal-Setup Kostenverfolgung: Tabellen `00_Kostengruppen` + `04_Massnahme_Vergabe`, Feld `Leistungsfortschritt_Prozent`, Unterformular, Import `Kostenverfolgung_KG` (`SetupKostenverfolgungKomplett`) |
| `modBerichtStatusDashboard.bas` | Einmal-Setup Statusbericht: Felder `RechnungZahlungsziel*`, Import der `Status - Workflow *`-Abfragen, **Erzeugung des Berichts per Code** (`SetupStatusDashboardKomplett`) |
| `modGanttStandort.bas` | Zeitbalken im Standortbericht: baut Quartalsachse Q1/26–Q4/32 per Code auf (`SetupGanttStandort`) und positioniert den Balken je Datensatz (`GanttZeichnen Me` aus `Detail_Format`) |
| `modSetupStatus2.bas` | Einmal-Setup Maßnahmen Status 2: Felder der Tabelle `01a_MassnahmenlisteStatus2`, Beziehung, Import `Status2_Massnahme_Summe` + der drei RV-Abruf-Abfragen, Erzeugung beider Formulare (`SetupStatus2Komplett`) |
| `Form_Eingabe ANG_VV_ATS_RG_RGDB_ANW.cls` | Formular-Code Eingabemaske |
| `Form_sfrm_Massnahme_Vergabe.cls` | Unterformular Zuordnung Maßnahme ↔ Auftrag, inkl. 100-%-Prüfung |
| `Form_frm_Massnahmen_Status2.cls` | Hauptformular Positionserfassung: kaskadierende Auswahl, Summenfelder |
| `Form_sfrm_Massnahme_Status2.cls` | Unterformular Positionen (Datenblatt), inkl. Pflicht- und Dublettenprüfung |
| `Report_Rechnungsdeckblatt TR.cls` | Berichts-Code Rechnungsdeckblatt TR |

> **Setup-Module halten ihre Helfer privat.** `modSetupFelder`, `modSetupKostenverfolgung`, `modBerichtStatusDashboard` und `modSetupStatus2` tragen jeweils eine eigene private Kopie von `SetFieldProp`, `Uml`/`U` und dem Berichte-Ordner-Importer. Das ist bewusst so: die Module bleiben unabhängig voneinander einspielbar, und ein `Public` in einem Modul würde mit den gleichnamigen `Private` in den anderen kollidieren, sobald jemand dort ebenfalls auf `Public` wechselt. Zusammenführen nur gemeinsam (`backlog.md` B-13).

Setup-Module sind **idempotent**: was schon existiert, wird übersprungen oder aktualisiert. Ein erneuter Lauf ist immer erlaubt — Ausnahme: per Code erzeugte Berichte und Formulare werden verworfen und neu gebaut.
