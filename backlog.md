# Backlog – AccessSSoT-KTQ

Prioritäten: **P1** = Blocker | **P2** = Important | **P3** = Nice-to-have

---

## P1 – Blocker / Aktive Fehler

| ID | Titel | Details | Status |
|----|-------|---------|--------|
| B-02 | NurListeneinträge-Fehler im Eingabeformular | Combo Box: BoundColumn ≠ erste sichtbare Spalte → `ExportFormControlDiag` ausführen und `diag_formcontrols.txt` analysieren | 🔴 Offen |

---

## P2 – Important

| ID | Titel | Details | Status |
|----|-------|---------|--------|
| B-03 | Setup Kostenverfolgung in Access ausführen | `modSetupKostenverfolgung.SetupKostenverfolgungKomplett`, danach `KG_Text` in `00_Kostengruppen` auf ÖNORM-Bezeichnungen setzen und Unterformular einbinden | 🟡 Offen |
| B-04 | Zuordnungen `04_Massnahme_Vergabe` nacherfassen | Bis dahin ist die Prognose zu hoch (Schätzung + Vergabe doppelt). Stand messbar über `KV_Pruefung_Zuordnung` | 🟡 Offen |
| B-05 | Drei Kostenverfolgungs-Berichte anlegen | Datensatzquelle `Kostenverfolgung_KG`, Gruppierung Gesamtprogramm / Region / Standort → `Abfragen/Kostenverfolgung_KG_NEU/claude.md` | 🟡 Offen |
| B-06 | Preisbasis `RechtHonorar` / `PSHonorar` klären | Laut Felddoku „nicht valorisiert PB01/24", fließen aber über `BudgetUebergeordneteLeistungen` in das Budget – Vergleich dort nicht preisbasisgleich | 🟡 Offen |
| B-07 | Eindeutigkeit `Genehmigungszahl` in `02_ANG_VV_ATS` prüfen | Bei Duplikaten vervielfacht der Join in `Valorisierung RG_RGDB_ANW` die Rechnungen. Betrifft genauso `Status - Workflow Basis` — dort erschiene jede Rechnung mehrfach | 🟡 Offen |
| B-09 | Setup Statusbericht in Access ausführen | `modBerichtStatusDashboard.SetupStatusDashboardKomplett` — legt Felder `RechnungZahlungsziel*` an, importiert die vier `Status - Workflow *`-Abfragen und erzeugt den Bericht. Danach Verifikation laut Sessions-Notiz | 🟡 Offen |
| B-10 | Zahlungsziel-Felder ins Eingabeformular aufnehmen | `RechnungZahlungszielDatumbis` + `RechnungZahlungszielKommentar` im Rechnungsbereich von `Eingabe ANG_VV_ATS_RG_RGDB_ANW` platzieren. Formulare sind nicht git-synchronisiert → Handgriff im Entwurf. Ohne das Feld steht jede Rechnung im Statusbericht auf rot „Zahlungsziel fehlt" | 🟡 Offen |
| B-11 | Zahlungsziel für Bestandsrechnungen nachtragen | Neues Feld ist bei allen vorhandenen Rechnungen leer → Ampel meldet flächendeckend „Zahlungsziel fehlt", bis nacherfasst ist | 🟡 Offen |
| B-16 | Setup Maßnahmen Status 2 in Access ausführen | `modSetupStatus2.SetupStatus2Komplett` — ergänzt die Felder in `01a_MassnahmenlisteStatus2`, legt die Beziehung an, importiert `Status2_Massnahme_Summe` und die drei RV-Abruf-Abfragen, erzeugt beide Formulare. Danach `ExportFelderStatus2Diag` als Nachweis | 🟡 Offen |
| B-17 | RV-Abruf-Berichte auf `PP_Aktuell_Wert` umbinden | Die Berichte zeigen weiter `PP_BD6_Wert`, also die reine Schätzung. Steuerelemente umbinden und Spalte `Kostenstand` aufnehmen. Berichte sind nicht git-synchronisiert (B-12) → Handgriff im Entwurf | 🟡 Offen |
| B-18 | Kostenverfolgung auf Status 2 umstellen | `KV_Prognose_Offen` rechnet weiter mit `Massnahme_PPBD6_Projektrisiko`, also mit der Schätzung — auch wenn für die Maßnahme längst Positionen erfasst sind. Bewusst unangetastet gelassen, weil die Prognosekette fachlich zu klären ist (Zusammenspiel mit `04_Massnahme_Vergabe`/B-04) | 🟡 Offen |
| B-19 | `ProjektrisikoProzentsatz` für Status-2-Maßnahmen festlegen | Laut Felddoku „PreCheck 30 %, sonst 20 %, bei Angebot 10 %". Ein Positionskatalog ist genauer als eine Schätzung, der Satz müsste sinken. Fachliche Entscheidung, keine technische — bis dahin rechnet `Risiko_Aktuell_Wert` mit dem alten Satz | 🟡 Offen |
| B-20 | Türmaßnahmen-Katalog auf Preisbasis prüfen | `PB01_24_EHP` fordert PB 01/24 im Feldnamen ein, erzwingt es aber nicht. Stammt der Katalog aus einer anderen Preisbasis, vor dem Erfassen zurückrechnen (Muster `125,2 / BKI_2020` aus den Valorisierungsabfragen) — sonst ist der Vergleich mit `Maßnahme_PP-BD6` unbemerkt falsch | 🟡 Offen |
| B-29 | `04_Abwicklungspakete` ins Repo aufnehmen | Neue Nachschlagetabelle in Access (Felder `BenennungAbrufpaket`, `BeschreibungAbrufpaket` zu den Kürzeln in `01_Maßnahmenliste.Abrufpaket`), noch ohne Setup-Modul, ohne Eintrag in `Datenmodell.md`. Existiert bisher nur in Access — bei einem `git clone` fehlt sie komplett | 🟡 Offen |
| B-30 | ARP-01/UEGARP-02-Berichte an SQL-Umbau anpassen | Abfragen wurden umgebaut: `Block_Sort`/`Block_Text` entfernt (nur noch `Dienstleistung_Sort`/`Dienstleistung_Gruppe`), `Risiko_Wert`→`Status1_Risiko_Wert`, `PP_BD6_inkl_Risiko_Wert`→`Status1_inkl_Risiko_Wert`, `Kostenstand`→`AktuellsterKostenstand`, Format-Textfelder für `PP_BD6_Wert`/`PPBD6_Projektrisiko_Wert` entfernt (Currency-Formatierung stattdessen über Steuerelement-Eigenschaft). Im Bericht mind. eine Formel `=Wenn([Block_Sort]=1;...)` auf `=Wenn([Dienstleistung_Gruppe]="Baumaßnahmen";...)` umstellen, sowie alle gebundenen Steuerelemente auf die entfernten/umbenannten Feldnamen neu binden. Berichte sind nicht git-synchronisiert (B-12) → Handgriff im Entwurf | 🟡 Offen |

---

## P3 – Nice-to-have / Feature Requests

| ID | Titel | Details | Status |
|----|-------|---------|--------|
| B-08 | `Kostenverfolgung_Standortbezogen` bereinigen oder entfernen | Nutzt noch `[Typ+Standortname]`, hat einen unbeabsichtigten Cross Join und liefert nur `*0`-Nullspalten – durch `Kostenverfolgung_KG` fachlich abgelöst | ⚪ Offen |
| B-12 | `modGitSync` um Berichte erweitern | `SaveAsText acReport` / `LoadFromText acReport` in einen Ordner `Berichte/`. Bisher sind Berichtslayouts nur versioniert, wenn sie wie `Statusbericht Workflow` per Code erzeugt werden | ⚪ Offen |
| B-13 | Setup-Helfer konsolidieren | `SetFieldProp`, `Uml`/`U` und der Berichte-Importer liegen vierfach privat in `modSetupFelder`, `modSetupKostenverfolgung`, `modBerichtStatusDashboard`, `modSetupStatus2`. Zusammenführen in ein `modSetupCommon` — nur gemeinsam umstellen, sonst kollidieren Public und Private gleichen Namens | ⚪ Offen |
| B-27 | Papierformat des Standortberichts an die 32,6-cm-Achse anpassen | Die Gantt-Achse ist jetzt 18480 Twips ≈ 32,6 cm breit, plus linker Rand mehr als A4 quer (29,7 cm) hergibt. `PapierPruefen` meldet den Überstand im Direktbereich, stellt aber bewusst nichts um. Entweder Querformat auf A3 wechseln oder die Achse über `ganttRahmen` schmaler ziehen — solange offen, wird rechts abgeschnitten | ⚪ Offen |
| B-24 | `Modul3`/`Modul4`/`Modul5` benennen oder entfernen | Liegen nur in Access, in keinem Export — Inhalt ist von außen unbekannt. `ExportModulDublettenDiag` zeigt ihre Prozeduren; danach entweder löschen (Wegwerfcode) oder auf `mod<Zweck>` umbenennen und in `docs/VBA-Module.md` eintragen. Solange sie unbenannt sind, weiß niemand, ob sie noch gebraucht werden | ⚪ Offen |
| B-21 | Excel-Import für Status-2-Positionen | 50 Positionen je Maßnahme von Hand zu tippen skaliert nicht, und der Türkatalog wächst. VBA-Routine mit fester Spaltenfolge (Positionsnummer, Kurztext, Langtext, Menge, Einheit, EHP, Nebenkosten) und Dublettenprüfung auf Positionsnummer | ⚪ Offen |
| B-22 | Bericht „Positionsliste Status 2" | Je Maßnahme alle Positionen mit Summe, als LV-artige Grundlage für den RV-Abruf. Per Code erzeugen wie `modBerichtStatusDashboard`, sonst ist das Layout nicht versioniert | ⚪ Offen |
| B-23 | `GewerkecodeELAK` je Position | Ohne ihn erben Positionen die KG-Zuordnung ihrer Maßnahme bzw. landen in der Sammelzeile `0-8`. Erst relevant, wenn die Kostenverfolgung auf Status 2 umgestellt ist (B-18) | ⚪ Offen |

---

## Erledigt

| ID | Titel | Erledigt am |
|----|-------|-------------|
| B-28 | Gantt-Balken bewegte sich nicht mit den Daten: `GanttZeichnen` las `rpt("Projektstart")`, aber das Feld war an kein Steuerelement gebunden — das gibt **Fehler 2465**, nicht `Null`. Unter `On Error Resume Next` wurde daraus stillschweigend `Null`, der Balken blieb auf jeder Seite im ersten Quartal. `SetupGanttStandort` legt jetzt die unsichtbaren gebundenen Textfelder `ganttWertProjektstart`/`ganttWertProjektende` an, `GanttZeichnen` meldet ihr Fehlen im Direktbereich | 2026-08-10 |
| B-26 | `ImportVBAModules` verdoppelte Formularmodule: das `On Error Resume Next` der Existenzprüfung galt die ganze Schleife weiter, ein fehlgeschlagenes `DeleteLines` wurde verschluckt und `InsertLines` hängte den Code an den bestehenden an — bei jedem Pull einmal mehr, Ergebnis „Mehrdeutiger Name". Jetzt wird `On Error GoTo 0` je Zweig scharf gestellt und nach dem Leeren geprüft, ob das Modul wirklich leer ist | 2026-08-10 |
| B-25 | Code von `sfrm_Massnahme_Vergabe` neu geschrieben: `Form_sfrm_Massnahme_Vergabe.cls` enthielt in **allen** Commits den Code der Eingabemaske (bytegleich bis auf `VB_Name`), in Access lag er dort zusätzlich doppelt → „Mehrdeutiger Name". Neu: 100-%-Prüfung der `Anteil_Prozent`-Summe in `Form_BeforeUpdate` und Dublettenprüfung gegen `idx_MV_Eindeutig`. Gegenprobe für Altlasten bleibt `KV_Pruefung_Anteile` | 2026-08-10 |
| B-14 | `Modul1.bas` und `Modul2.bas` entfernt: Volldubletten von `modGitSync` bzw. `modSetupFelder` mit denselben `Public Sub` → „Mehrdeutiger Name" beim Kompilieren, gemeldet an beliebiger Stelle (hier `Form_sfrm_Massnahme_Vergabe.cboTypStandortname_AfterUpdate`). Beide enthielten keine eigene Prozedur. In Access von Hand löschen, sonst bringt `ExportAll` sie zurück | 2026-08-10 |
| B-15 | `modGitSync` gehärtet: `ExportQueries` schrieb alle Abfragen flach nach `Abfragen/` und hätte beim nächsten Push Wurzel-Duplikate der Berichte-Abfragen erzeugt (die beim Pull gewinnen); `ImportQueries` verschluckte Importfehler unter `On Error Resume Next` und meldete trotzdem „U:"/„N:" — eine gescheiterte Aktualisierung ließ die alte SQL in Access stehen | 2026-08-10 |
| B-01 | WIP: QB_Kostenverfolgung_nach_KG → ersetzt durch Abfragekette `KV_*` + `Kostenverfolgung_KG` | 2026-08-06 |
