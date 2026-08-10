Attribute VB_Name = "modBerichtStatusDashboard"
Option Compare Database
Option Explicit

' ==============================================================================
'  Statusbericht Workflow - Ampel-Dashboard ueber 02_ANG_VV_ATS + 03_RG_RGDB_ANW
'
'  Erzeugt reproduzierbar aus den Repo-Dateien:
'    1) die zwei neuen Felder RechnungZahlungsziel* in 03_RG_RGDB_ANW
'    2) die vier Abfragen aus Abfragen\Berichte\Status - Workflow *.txt
'    3) den Bericht "Statusbericht Workflow" inkl. Ampelfarben und Saeulengrafik
'
'  Alle Prozeduren sind wiederholbar (idempotent). Der Bericht wird bei jedem
'  Lauf neu aufgebaut - manuelle Layoutaenderungen am Bericht gehen dabei
'  verloren, deshalb Aenderungen immer hier im Code vornehmen.
'
'  Modul ist absichtlich rein ASCII - Umlaute per Chr() (siehe U()).
' ==============================================================================

Private Const REPO_PATH As String = "C:\Users\s.kaufmann\OneDrive - Delta Group\91_Prototypen\12_AccessSSoT-KTQ\"

Private Const TAB_RG As String = "03_RG_RGDB_ANW"
Private Const Q_BASIS As String = "Status - Workflow Basis"
Private Const Q_SUMMEN As String = "Status - Workflow Summen"
Private Const Q_WAISEN As String = "Status - Workflow Waisen"
Private Const Q_AUFTRAG As String = "Status - Workflow Auftragsstand"
Private Const RPT_NAME As String = "Statusbericht Workflow"

' --- Ampelfarben (Excel-Standardpalette, druck- und PDF-tauglich) -------------
Private Const CLR_ROT_BG   As Long = 13551615   ' RGB(255,199,206)
Private Const CLR_ROT_FG   As Long = 393372     ' RGB(156,0,6)
Private Const CLR_GELB_BG  As Long = 10284031   ' RGB(255,235,156)
Private Const CLR_GELB_FG  As Long = 26012      ' RGB(156,101,0)
Private Const CLR_GRUEN_BG As Long = 13561798   ' RGB(198,239,206)
Private Const CLR_GRUEN_FG As Long = 24832      ' RGB(0,97,0)
Private Const CLR_GRAU_BG  As Long = 14277081   ' RGB(217,217,217)
Private Const CLR_GRAU_FG  As Long = 5855577    ' RGB(89,89,89)

' --- Layout in Twips (1440 = 1 Zoll, 567 = 1 cm) ------------------------------
Private Const RPT_BREITE As Long = 15600
Private Const Z1_TOP     As Long = 30
Private Const Z1_HOEHE   As Long = 240
Private Const Z2_TOP     As Long = 300
Private Const Z2_HOEHE   As Long = 200
Private Const Z3_TOP     As Long = 500
Private Const KETTE_LEFT As Long = 1850
Private Const KETTE_BR   As Long = 1450


' ==============================================================================
'  HAUPTEINSTIEG
' ==============================================================================
Public Sub SetupStatusDashboardKomplett()
    On Error GoTo ErrHandler

    SetupFelderZahlungsziel
    CreateAbfragenStatusDashboard
    CreateBerichtStatusDashboard

    Debug.Print "OK: SetupStatusDashboardKomplett abgeschlossen"
    MsgBox "Statusbericht Workflow eingerichtet." & vbCrLf & vbCrLf & _
           "Details im Direktbereich (Strg+G).", vbInformation
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in SetupStatusDashboardKomplett"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub


' ==============================================================================
'  SCHRITT 1: neue Felder in 03_RG_RGDB_ANW
' ==============================================================================
Public Sub SetupFelderZahlungsziel()
    ' Legt Zahlungsziel-Datum und -Kommentar an und setzt die Beschreibungen.
    ' Die Beschreibungen sind wortgleich mit Feldnamen_Uebersicht.txt zu halten.
    On Error GoTo ErrHandler

    Dim db As DAO.Database
    Dim td As DAO.TableDef
    Dim sDesc As String

    Set db = CurrentDb()

    AddFieldIfMissing db, TAB_RG, "RechnungZahlungszielDatumbis", "DATETIME"
    AddFieldIfMissing db, TAB_RG, "RechnungZahlungszielKommentar", "TEXT(255)"

    db.TableDefs.Refresh
    Set td = db.TableDefs(TAB_RG)

    sDesc = "Zahlungsziel der Rechnung; bei Rechnungseingang immer einzugeben. " & _
            "Basis f" & U("ue") & "r die Ampel im Statusbericht Workflow."
    SetFieldProp td.Fields("RechnungZahlungszielDatumbis"), "Description", dbText, sDesc

    sDesc = "Anmerkung zum Zahlungsziel, z.B. wenn das Ziel ausgesetzt oder gehemmt ist " & _
            "(R" & U("ue") & "ckfrage an AN, Mangel). Ist das Datum leer und hier ein Text " & _
            "hinterlegt, wertet die Ampel den Posten als 'Zahlungsziel ausgesetzt'."
    SetFieldProp td.Fields("RechnungZahlungszielKommentar"), "Description", dbText, sDesc

    Debug.Print "OK: SetupFelderZahlungsziel abgeschlossen"
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in SetupFelderZahlungsziel"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

Private Sub AddFieldIfMissing(db As DAO.Database, sTabelle As String, _
                              sFeld As String, sTyp As String)
    ' Legt ein Feld per ALTER TABLE an, wenn es noch nicht existiert.
    On Error GoTo ErrHandler

    Dim td As DAO.TableDef
    Dim f As DAO.Field
    Dim gefunden As Boolean

    Set td = db.TableDefs(sTabelle)
    For Each f In td.Fields
        If StrComp(f.name, sFeld, vbTextCompare) = 0 Then gefunden = True
    Next f

    If gefunden Then
        Debug.Print "  Feld war schon vorhanden: " & sTabelle & "." & sFeld
    Else
        db.Execute "ALTER TABLE [" & sTabelle & "] ADD COLUMN [" & sFeld & "] " & sTyp & ";", _
                   dbFailOnError
        db.TableDefs.Refresh
        Debug.Print "  Feld angelegt: " & sTabelle & "." & sFeld & " (" & sTyp & ")"
    End If
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in AddFieldIfMissing (" & sTabelle & "." & sFeld & ")"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub


' ==============================================================================
'  SCHRITT 2: Abfragen aus Abfragen\Berichte\ importieren
' ==============================================================================
Public Sub CreateAbfragenStatusDashboard()
    ' Reihenfolge ist wichtig: Summen, Waisen und Auftragsstand setzen auf der
    ' Basisabfrage auf, diese muss also zuerst existieren.
    On Error GoTo ErrHandler

    ImportQueryFromBerichte Q_BASIS
    ImportQueryFromBerichte Q_SUMMEN
    ImportQueryFromBerichte Q_WAISEN
    ImportQueryFromBerichte Q_AUFTRAG

    Debug.Print "OK: CreateAbfragenStatusDashboard abgeschlossen"
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in CreateAbfragenStatusDashboard"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub


' ==============================================================================
'  SCHRITT 3: Bericht erzeugen
' ==============================================================================
Public Sub CreateBerichtStatusDashboard()
    On Error GoTo ErrHandler

    Dim rpt As Report
    Dim sTmp As String

    ' --- vorhandenen Bericht verwerfen (idempotent) --------------------------
    On Error Resume Next
    DoCmd.Close acReport, RPT_NAME, acSaveNo
    DoCmd.DeleteObject acReport, RPT_NAME
    Err.Clear
    On Error GoTo ErrHandler

    Set rpt = CreateReport()
    sTmp = rpt.name

    rpt.RecordSource = Q_BASIS
    rpt.Width = RPT_BREITE
    rpt.HasModule = True
    On Error Resume Next
    rpt.Printer.Orientation = 2          ' acPRORLandscape
    Err.Clear
    On Error GoTo ErrHandler

    ' --- Gruppierung: Ampel_Rang mit Kopf, darin nach Dringlichkeit sortiert --
    SafeCreateGroupLevel sTmp, "Ampel_Rang", True, False
    SafeCreateGroupLevel sTmp, "Sort_Dringlichkeit", False, False

    BauBerichtskopf sTmp
    BauSeitenkopf sTmp
    BauGruppenkopf sTmp
    BauDetail sTmp
    BauBerichtsfuss sTmp
    BauSeitenfuss sTmp

    ' --- Abschnittshoehen ----------------------------------------------------
    rpt.Section(acHeader).Height = 800
    rpt.Section(acPageHeader).Height = 500
    rpt.Section(acGroupLevel1Header).Height = 400
    rpt.Section(acDetail).Height = 760
    rpt.Section(acFooter).Height = 4200
    rpt.Section(acPageFooter).Height = 360

    ' Ans Modulende anhaengen - eine feste Zeilennummer waere unsicher, weil je
    ' nach Access-Einstellung "Option Explicit" schon in Zeile 2 steht.
    rpt.Module.InsertLines rpt.Module.CountOfLines + 1, BerichtsModulCode()

    DoCmd.Save acReport, RPT_NAME
    DoCmd.Close acReport, RPT_NAME, acSaveYes

    Debug.Print "OK: CreateBerichtStatusDashboard - Bericht '" & RPT_NAME & "' erstellt"
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in CreateBerichtStatusDashboard"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
    Select Case Err.Number
        Case 1004
            Debug.Print "  Hinweis: Im Trust Center 'Zugriff auf das " & _
                        "VBA-Projektobjektmodell vertrauen' aktivieren."
        Case 2154
            Debug.Print "  Hinweis: In Access den Bereich 'Gruppieren, Sortieren und " & _
                        "Summe' schliessen (Registerkarte Berichtsentwurf) und erneut starten."
    End Select
    ' Halbfertigen Temp-Bericht verwerfen, sonst bleibt bei jedem Fehlversuch
    ' eine Waise wie "Bericht1" in der Datenbank zurueck.
    If Len(sTmp) > 0 Then
        On Error Resume Next
        DoCmd.Close acReport, sTmp, acSaveNo
        Err.Clear
    End If
End Sub

Private Sub SafeCreateGroupLevel(sRpt As String, sExpr As String, _
                                 iHeader As Integer, iFooter As Integer)
    ' CreateGroupLevel scheitert mit Fehler 2154, solange in Access der Bereich
    ' "Gruppieren, Sortieren und Summe" geoeffnet ist. Dann den Bereich einmal
    ' zuklappen und erneut versuchen. Das Zuklappen passiert bewusst NUR im
    ' Fehlerfall - acCmdSortingAndGrouping schaltet um, wuerde den Bereich bei
    ' geschlossenem Zustand also oeffnen und das Problem erst erzeugen.
    On Error GoTo ErrHandler
    CreateGroupLevel sRpt, sExpr, iHeader, iFooter
    Exit Sub
ErrHandler:
    If Err.Number <> 2154 Then Err.Raise Err.Number, Err.Source, Err.Description
    Err.Clear
    On Error Resume Next
    DoCmd.RunCommand 393                ' acCmdSortingAndGrouping - Bereich zuklappen
    Err.Clear
    On Error GoTo 0
    CreateGroupLevel sRpt, sExpr, iHeader, iFooter
    Debug.Print "  Hinweis: Bereich 'Gruppieren, Sortieren und Summe' wurde geschlossen."
End Sub


' --- Berichtskopf -------------------------------------------------------------
Private Sub BauBerichtskopf(sRpt As String)
    Dim c As Control

    Set c = NeuLabel(sRpt, acHeader, "Statusbericht Workflow", 0, 30, 7000, 340)
    c.FontSize = 16
    c.FontBold = True

    Set c = NeuText(sRpt, acHeader, "=""Stand: "" & Format(Date(),""dd.mm.yyyy"")", _
                    RPT_BREITE - 3000, 60, 3000, 260)
    c.TextAlign = 3
    c.FontSize = 9

    Set c = NeuLabel(sRpt, acHeader, _
            "Vergaben und Rechnungen nach Workflow-Schritt, sortiert nach Handlungsbedarf. " & _
            "Ampel Schritt 4-6 nach Zahlungsziel, Schritt 1-2 nach Liegedauer.", _
            0, 400, RPT_BREITE - 100, 240)
    c.FontSize = 8
    c.ForeColor = CLR_GRAU_FG
End Sub

' --- Seitenkopf: Spaltenueberschriften ---------------------------------------
Private Sub BauSeitenkopf(sRpt As String)
    Dim c As Control

    KopfLabel sRpt, "Ampel", 0, 1750
    KopfLabel sRpt, "Standort", 1850, 2150
    KopfLabel sRpt, "Leistung / Projekt", 4050, 2900
    KopfLabel sRpt, "Auftragnehmer", 7000, 2100
    KopfLabel sRpt, "Schritt", 9150, 2350
    KopfLabel sRpt, "Frist", 11550, 900
    KopfLabel sRpt, "Rest", 12500, 550
    Set c = KopfLabel(sRpt, "aktueller Betrag", 13100, 1450)
    c.TextAlign = 3
    KopfLabel sRpt, "Fortschritt", 14600, 950

    ' Trennlinie
    Set c = CreateReportControl(sRpt, 101, acPageHeader, , "", 0, 420, RPT_BREITE - 100, 20)
    c.BackStyle = 1
    c.BackColor = CLR_GRAU_FG
    c.BorderStyle = 0
End Sub

Private Function KopfLabel(sRpt As String, sText As String, _
                           lLeft As Long, lBreite As Long) As Control
    Dim c As Control
    Set c = NeuLabel(sRpt, acPageHeader, sText, lLeft, 150, lBreite, 240)
    c.FontBold = True
    c.FontSize = 8
    Set KopfLabel = c
End Function

' --- Gruppenkopf je Ampel_Rang ------------------------------------------------
Private Sub BauGruppenkopf(sRpt As String)
    Dim c As Control

    Set c = CreateReportControl(sRpt, 101, acGroupLevel1Header, , "", 0, 60, RPT_BREITE - 100, 280)
    c.name = "rctGruppeBalken"
    c.BackStyle = 1
    c.BackColor = CLR_GRAU_BG
    c.BorderStyle = 0

    Set c = NeuText(sRpt, acGroupLevel1Header, _
            "=Switch([Ampel_Rang]=1,""HANDLUNGSBEDARF - UEBERFAELLIG / OFFEN""," & _
            "[Ampel_Rang]=2,""DEMNAECHST FAELLIG""," & _
            "[Ampel_Rang]=3,""IM PLAN""," & _
            "[Ampel_Rang]=4,""LAEUFT / ERLEDIGT""," & _
            "True,""OHNE FRIST / AUSGESETZT"")", _
            120, 110, 6000, 240)
    c.name = "txtGruppeTitel"
    c.FontBold = True
    c.FontSize = 10

    Set c = NeuText(sRpt, acGroupLevel1Header, "=Count(*) & "" Vorgang(e)""", _
                    6200, 110, 2000, 240)
    c.FontSize = 9

    Set c = NeuText(sRpt, acGroupLevel1Header, "=Sum(Nz([Betrag_Aktuell],0))", _
                    13100, 110, 1450, 240)
    c.Format = "Currency"
    c.TextAlign = 3
    c.FontBold = True
    c.FontSize = 9
End Sub

' --- Detailbereich: Zeile 1 Status, Zeile 2 Betragskette, Zeile 3 Deltas ------
Private Sub BauDetail(sRpt As String)
    Dim c As Control

    ' ---- Zeile 1: Status + Termin ------------------------------------------
    Set c = NeuText(sRpt, acDetail, "Ampel_Text", 0, Z1_TOP, 1750, Z1_HOEHE)
    c.name = "txtAmpel"
    c.FontSize = 8
    c.FontBold = True
    c.BackStyle = 1
    c.BackColor = CLR_GRAU_BG
    c.ForeColor = CLR_GRAU_FG
    SetzeAmpelBedingungen c

    NeuText sRpt, acDetail, "TypStandortname", 1850, Z1_TOP, 2150, Z1_HOEHE
    NeuText sRpt, acDetail, "Leistung-Projekt", 4050, Z1_TOP, 2900, Z1_HOEHE
    NeuText sRpt, acDetail, "BetroffenePartei", 7000, Z1_TOP, 2100, Z1_HOEHE
    NeuText sRpt, acDetail, "Schritt_Text", 9150, Z1_TOP, 2350, Z1_HOEHE

    Set c = NeuText(sRpt, acDetail, "Frist_Datum", 11550, Z1_TOP, 900, Z1_HOEHE)
    c.Format = "dd.mm.yy"

    Set c = NeuText(sRpt, acDetail, "Resttage", 12500, Z1_TOP, 550, Z1_HOEHE)
    c.TextAlign = 3

    Set c = NeuText(sRpt, acDetail, "Betrag_Aktuell", 13100, Z1_TOP, 1450, Z1_HOEHE)
    c.Format = "#,##0"
    c.TextAlign = 3
    c.FontBold = True

    ' Fortschrittsbalken: Rahmen + Fuellung, Breite wird im Format-Ereignis gesetzt
    Set c = CreateReportControl(sRpt, 101, acDetail, , "", 14600, Z1_TOP + 30, 900, 160)
    c.name = "rctFortschrittRahmen"
    c.BackStyle = 0
    c.BorderColor = CLR_GRAU_FG

    Set c = CreateReportControl(sRpt, 101, acDetail, , "", 14600, Z1_TOP + 30, 900, 160)
    c.name = "rctFortschritt"
    c.BackStyle = 1
    c.BackColor = CLR_GRUEN_FG
    c.BorderStyle = 0

    Set c = NeuText(sRpt, acDetail, "Fortschritt_Prozent", 14600, Z1_TOP + 200, 900, 200)
    c.name = "txtFortschritt"
    c.Format = "0%"
    c.TextAlign = 2
    c.FontSize = 7

    ' ---- Zeile 2: Betragskette ---------------------------------------------
    KetteText sRpt, "Betrag_0_Grobkosten", 0
    KetteText sRpt, "Betrag_1_Angebot", 1
    KetteText sRpt, "Betrag_1_AngebotGeprueft", 2
    KetteText sRpt, "Betrag_2_VVGesamt", 3
    KetteText sRpt, "Betrag_3_Auftrag", 4
    KetteText sRpt, "Betrag_4_Rechnung", 5
    KetteText sRpt, "Betrag_5_RechnungGeprueft", 6
    KetteText sRpt, "Betrag_6_Angewiesen", 7

    Set c = NeuLabel(sRpt, acDetail, "Kette:", 120, Z2_TOP, 1600, Z2_HOEHE)
    c.FontSize = 7
    c.ForeColor = CLR_GRAU_FG

    ' ---- Zeile 3: Abweichungen ---------------------------------------------
    DeltaText sRpt, "Delta_Angebot_Grobkosten", 2
    DeltaText sRpt, "Delta_Auftrag_VV", 4
    DeltaText sRpt, "Delta_Geprueft_Rechnung", 6
    DeltaText sRpt, "Delta_Angewiesen_Geprueft", 7
End Sub

Private Sub KetteText(sRpt As String, sFeld As String, iPos As Integer)
    ' Ein Glied der Betragskette. Nullwerte werden ausgeblendet, damit die
    ' Zeile nicht mit Nullen zugestellt wird.
    Dim c As Control
    Set c = NeuText(sRpt, acDetail, "=IIf(Nz([" & sFeld & "],0)=0,Null,[" & sFeld & "])", _
                    KETTE_LEFT + iPos * KETTE_BR, Z2_TOP, KETTE_BR - 30, Z2_HOEHE)
    c.name = "txt" & sFeld
    c.Format = "#,##0"
    c.TextAlign = 3
    c.FontSize = 7
    c.ForeColor = CLR_GRAU_FG
End Sub

Private Sub DeltaText(sRpt As String, sFeld As String, iPos As Integer)
    ' Abweichung unter dem jeweiligen Kettenglied. Positive Werte = teurer
    ' geworden, werden rot dargestellt (gleiche Semantik wie die Ampel).
    Dim c As Control
    Set c = NeuText(sRpt, acDetail, sFeld, _
                    KETTE_LEFT + iPos * KETTE_BR, Z3_TOP, KETTE_BR - 30, Z2_HOEHE)
    c.name = "txt" & sFeld
    c.Format = "+#,##0;-#,##0"
    c.TextAlign = 3
    c.FontSize = 7
    c.ForeColor = CLR_GRAU_FG

    With c.FormatConditions.Add(acExpression, , "[" & sFeld & "]>0")
        .ForeColor = CLR_ROT_FG
        .FontBold = True
    End With
    With c.FormatConditions.Add(acExpression, , "[" & sFeld & "]<0")
        .ForeColor = CLR_GRUEN_FG
    End With
End Sub

Private Sub SetzeAmpelBedingungen(c As Control)
    ' Access erlaubt max. 3 Bedingungen je Steuerelement - Rang 4/5 (grau)
    ' bleibt deshalb bewusst das Standardformat des Feldes.
    With c.FormatConditions.Add(acExpression, , "[Ampel_Rang]=1")
        .BackColor = CLR_ROT_BG
        .ForeColor = CLR_ROT_FG
        .FontBold = True
    End With
    With c.FormatConditions.Add(acExpression, , "[Ampel_Rang]=2")
        .BackColor = CLR_GELB_BG
        .ForeColor = CLR_GELB_FG
        .FontBold = True
    End With
    With c.FormatConditions.Add(acExpression, , "[Ampel_Rang]=3")
        .BackColor = CLR_GRUEN_BG
        .ForeColor = CLR_GRUEN_FG
        .FontBold = False
    End With
End Sub

' --- Berichtsfuss: Saeulengrafik je Status ------------------------------------
Private Sub BauBerichtsfuss(sRpt As String)
    Dim c As Control
    Dim i As Integer
    Dim lLeft As Long
    Dim sKurz(1 To 6) As String

    sKurz(1) = "1 VV in Arbeit"
    sKurz(2) = "2 beim AG"
    sKurz(3) = "3 Auftrag offen"
    sKurz(4) = "4 RG in Pruefung"
    sKurz(5) = "5 RGDB beim AG"
    sKurz(6) = "6 bezahlt"

    Set c = NeuLabel(sRpt, acFooter, U("Ue") & "bersicht - Spalten je Status", _
                     0, 200, 6000, 300)
    c.FontSize = 12
    c.FontBold = True

    Set c = NeuLabel(sRpt, acFooter, _
            "Saeulenhoehe = Anzahl Vorgaenge, Segmente von unten: rot / gelb / gruen / neutral.", _
            0, 500, 8000, 220)
    c.FontSize = 8
    c.ForeColor = CLR_GRAU_FG

    ' Grundlinie
    Set c = CreateReportControl(sRpt, 101, acFooter, , "", 300, SAEULE_BASIS(), 13800, 20)
    c.BackStyle = 1
    c.BackColor = CLR_GRAU_FG
    c.BorderStyle = 0

    For i = 1 To 6
        lLeft = 400 + (i - 1) * 2300

        ' Segmente. Top/Height werden in ReportFooter_Format gesetzt.
        SaeulenSegment sRpt, "rctS" & i & "Neutral", lLeft, CLR_GRAU_BG
        SaeulenSegment sRpt, "rctS" & i & "Gruen", lLeft, CLR_GRUEN_BG
        SaeulenSegment sRpt, "rctS" & i & "Gelb", lLeft, CLR_GELB_BG
        SaeulenSegment sRpt, "rctS" & i & "Rot", lLeft, CLR_ROT_BG

        Set c = NeuLabel(sRpt, acFooter, sKurz(i), lLeft - 150, SAEULE_BASIS() + 60, 1900, 220)
        c.FontSize = 8
        c.FontBold = True
        c.TextAlign = 2

        Set c = NeuLabel(sRpt, acFooter, "", lLeft - 150, SAEULE_BASIS() + 290, 1900, 240)
        c.name = "lblS" & i & "Anzahl"
        c.FontSize = 11
        c.FontBold = True
        c.TextAlign = 2

        Set c = NeuLabel(sRpt, acFooter, "", lLeft - 150, SAEULE_BASIS() + 540, 1900, 220)
        c.name = "lblS" & i & "Summe"
        c.FontSize = 8
        c.ForeColor = CLR_GRAU_FG
        c.TextAlign = 2
    Next i
End Sub

Private Function SAEULE_BASIS() As Long
    ' Y-Position der Grundlinie im Berichtsfuss.
    SAEULE_BASIS = 3000
End Function

Private Sub SaeulenSegment(sRpt As String, sName As String, lLeft As Long, lFarbe As Long)
    Dim c As Control
    Set c = CreateReportControl(sRpt, 101, acFooter, , "", lLeft, SAEULE_BASIS() - 20, 1600, 20)
    c.name = sName
    c.BackStyle = 1
    c.BackColor = lFarbe
    c.BorderColor = CLR_GRAU_FG
End Sub

' --- Seitenfuss ---------------------------------------------------------------
Private Sub BauSeitenfuss(sRpt As String)
    Dim c As Control
    Set c = NeuText(sRpt, acPageFooter, _
            "=""Seite "" & [Page] & "" von "" & [Pages]", RPT_BREITE - 2500, 60, 2400, 240)
    c.TextAlign = 3
    c.FontSize = 8
    c.ForeColor = CLR_GRAU_FG
End Sub


' ==============================================================================
'  Code des Berichts-Klassenmoduls
' ==============================================================================
Private Function BerichtsModulCode() As String
    Dim s As String
    Dim nl As String
    nl = vbCrLf

    s = "Private Const SAEULE_MAXHOEHE As Long = 2000" & nl
    s = s & "Private Const SAEULE_BASIS As Long = " & SAEULE_BASIS() & nl & nl

    s = s & "Private Sub Detail_Format(Cancel As Integer, FormatCount As Integer)" & nl
    s = s & "    ' Fortschrittsbalken: Breite proportional zum Zahlungsfortschritt." & nl
    s = s & "    On Error GoTo ErrHandler" & nl
    s = s & "    Dim d As Double" & nl
    s = s & "    d = Nz(Me![Fortschritt_Prozent], 0)" & nl
    s = s & "    If d < 0 Then d = 0" & nl
    s = s & "    If d > 1 Then d = 1" & nl
    s = s & "    If IsNull(Me![Fortschritt_Prozent]) Then" & nl
    s = s & "        Me!rctFortschritt.Visible = False" & nl
    s = s & "        Me!rctFortschrittRahmen.Visible = False" & nl
    s = s & "    Else" & nl
    s = s & "        Me!rctFortschritt.Visible = True" & nl
    s = s & "        Me!rctFortschrittRahmen.Visible = True" & nl
    s = s & "        Me!rctFortschritt.Width = CLng(900 * d) + 1" & nl
    s = s & "        Select Case Nz(Me![Ampel_Rang], 9)" & nl
    s = s & "            Case 1: Me!rctFortschritt.BackColor = " & CLR_ROT_FG & nl
    s = s & "            Case 2: Me!rctFortschritt.BackColor = " & CLR_GELB_FG & nl
    s = s & "            Case 3: Me!rctFortschritt.BackColor = " & CLR_GRUEN_FG & nl
    s = s & "            Case Else: Me!rctFortschritt.BackColor = " & CLR_GRAU_FG & nl
    s = s & "        End Select" & nl
    s = s & "    End If" & nl
    s = s & "    Exit Sub" & nl
    s = s & "ErrHandler:" & nl
    s = s & "    Debug.Print ""FEHLER in Detail_Format""" & nl
    s = s & "    Debug.Print ""  Err.Number:      "" & Err.Number" & nl
    s = s & "    Debug.Print ""  Err.Description: "" & Err.Description" & nl
    s = s & "    Debug.Print ""  Err.Source:      "" & Err.Source" & nl
    s = s & "End Sub" & nl & nl

    s = s & "Private Sub ReportFooter_Format(Cancel As Integer, FormatCount As Integer)" & nl
    s = s & "    ' Zeichnet die sechs Statussaeulen aus [" & Q_SUMMEN & "]." & nl
    s = s & "    On Error GoTo ErrHandler" & nl
    s = s & "    Dim db As DAO.Database" & nl
    s = s & "    Dim rs As DAO.Recordset" & nl
    s = s & "    Dim lMax As Long, i As Integer, n As Integer" & nl
    s = s & "    Dim lTop As Long, lH As Long" & nl & nl
    s = s & "    Set db = CurrentDb()" & nl
    s = s & "    lMax = Nz(DMax(""Anzahl"", ""[" & Q_SUMMEN & "]""), 0)" & nl
    s = s & "    If lMax < 1 Then lMax = 1" & nl & nl
    s = s & "    For i = 1 To 6" & nl
    s = s & "        Me(""lblS"" & i & ""Anzahl"").Caption = """"" & nl
    s = s & "        Me(""lblS"" & i & ""Summe"").Caption = """"" & nl
    s = s & "        Me(""rctS"" & i & ""Rot"").Height = 0" & nl
    s = s & "        Me(""rctS"" & i & ""Gelb"").Height = 0" & nl
    s = s & "        Me(""rctS"" & i & ""Gruen"").Height = 0" & nl
    s = s & "        Me(""rctS"" & i & ""Neutral"").Height = 0" & nl
    s = s & "    Next i" & nl & nl
    s = s & "    Set rs = db.OpenRecordset(""SELECT * FROM [" & Q_SUMMEN & "]"")" & nl
    s = s & "    Do While Not rs.EOF" & nl
    s = s & "        n = Nz(rs!Schritt_Nr, 0)" & nl
    s = s & "        If n >= 1 And n <= 6 Then" & nl
    s = s & "            Me(""lblS"" & n & ""Anzahl"").Caption = Format(Nz(rs!Anzahl, 0), ""#,##0"")" & nl
    s = s & "            Me(""lblS"" & n & ""Summe"").Caption = Format(Nz(rs!Summe_EUR, 0), ""#,##0"") & "" " & U("Eur") & """" & nl
    s = s & "            lTop = SAEULE_BASIS" & nl
    s = s & "            lH = StapelSegment(Me(""rctS"" & n & ""Rot""), Nz(rs!Anzahl_Rot, 0), lMax, lTop)" & nl
    s = s & "            lTop = lTop - lH" & nl
    s = s & "            lH = StapelSegment(Me(""rctS"" & n & ""Gelb""), Nz(rs!Anzahl_Gelb, 0), lMax, lTop)" & nl
    s = s & "            lTop = lTop - lH" & nl
    s = s & "            lH = StapelSegment(Me(""rctS"" & n & ""Gruen""), Nz(rs!Anzahl_Gruen, 0), lMax, lTop)" & nl
    s = s & "            lTop = lTop - lH" & nl
    s = s & "            lH = StapelSegment(Me(""rctS"" & n & ""Neutral""), Nz(rs!Anzahl_Neutral, 0), lMax, lTop)" & nl
    s = s & "        End If" & nl
    s = s & "        rs.MoveNext" & nl
    s = s & "    Loop" & nl
    s = s & "    rs.Close" & nl
    s = s & "    Exit Sub" & nl
    s = s & "ErrHandler:" & nl
    s = s & "    Debug.Print ""FEHLER in ReportFooter_Format""" & nl
    s = s & "    Debug.Print ""  Err.Number:      "" & Err.Number" & nl
    s = s & "    Debug.Print ""  Err.Description: "" & Err.Description" & nl
    s = s & "    Debug.Print ""  Err.Source:      "" & Err.Source" & nl
    s = s & "    On Error Resume Next" & nl
    s = s & "    If Not rs Is Nothing Then rs.Close" & nl
    s = s & "End Sub" & nl & nl

    s = s & "Private Function StapelSegment(c As Control, lWert As Long, lMax As Long, lUnterkante As Long) As Long" & nl
    s = s & "    ' Setzt Hoehe und Position eines Saeulensegments und liefert die" & nl
    s = s & "    ' belegte Hoehe zurueck, damit das naechste Segment darauf aufsetzt." & nl
    s = s & "    Dim lH As Long" & nl
    s = s & "    If lWert <= 0 Then" & nl
    s = s & "        c.Visible = False" & nl
    s = s & "        StapelSegment = 0" & nl
    s = s & "        Exit Function" & nl
    s = s & "    End If" & nl
    s = s & "    lH = CLng(SAEULE_MAXHOEHE * (lWert / lMax))" & nl
    s = s & "    If lH < 40 Then lH = 40" & nl
    s = s & "    c.Visible = True" & nl
    s = s & "    c.Height = lH" & nl
    s = s & "    c.Top = lUnterkante - lH" & nl
    s = s & "    StapelSegment = lH" & nl
    s = s & "End Function" & nl

    BerichtsModulCode = s
End Function


' ==============================================================================
'  HILFSFUNKTIONEN
' ==============================================================================
Private Function NeuText(sRpt As String, iSection As Integer, sSource As String, _
                         lLeft As Long, lTop As Long, lBreite As Long, _
                         lHoehe As Long) As Control
    ' Textfeld ohne Bezeichnungsfeld. sSource ist entweder ein Feldname oder
    ' ein Ausdruck mit fuehrendem "=".
    Dim c As Control
    If Left$(sSource, 1) = "=" Then
        Set c = CreateReportControl(sRpt, 109, iSection, , "", lLeft, lTop, lBreite, lHoehe)
        c.ControlSource = sSource
    Else
        Set c = CreateReportControl(sRpt, 109, iSection, , sSource, lLeft, lTop, lBreite, lHoehe)
    End If
    c.FontSize = 8
    c.BorderStyle = 0
    c.CanGrow = False
    Set NeuText = c
End Function

Private Function NeuLabel(sRpt As String, iSection As Integer, sText As String, _
                          lLeft As Long, lTop As Long, lBreite As Long, _
                          lHoehe As Long) As Control
    Dim c As Control
    Set c = CreateReportControl(sRpt, 100, iSection, , "", lLeft, lTop, lBreite, lHoehe)
    If Len(sText) = 0 Then
        c.Caption = " "
    Else
        c.Caption = sText
    End If
    c.FontSize = 8
    Set NeuLabel = c
End Function

Private Sub ImportQueryFromBerichte(sQName As String)
    ' Liest Abfragen\Berichte\<sQName>.txt und legt die Abfrage an bzw. ueberschreibt sie.
    ' modGitSync.ImportQueries durchsucht nur Abfragen\ selbst und erfasst den
    ' Unterordner Berichte\ nicht - deshalb dieser eigene Importer.
    ' Bewusst modullokal: modSetupFelder und modSetupKostenverfolgung halten je eine
    ' eigene private Kopie, damit die Setup-Module unabhaengig voneinander bleiben.
    On Error GoTo ErrHandler

    Dim db As DAO.Database
    Dim qd As DAO.QueryDef
    Dim fPath As String
    Dim iFile As Integer
    Dim zeile As String
    Dim sql As String
    Dim fso As Object

    fPath = REPO_PATH & "Abfragen\Berichte\" & sQName & ".txt"

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(fPath) Then
        Debug.Print "  FEHLER: Datei nicht gefunden -> " & fPath
        Exit Sub
    End If

    iFile = FreeFile
    Open fPath For Input As #iFile
    Do While Not EOF(iFile)
        Line Input #iFile, zeile
        sql = sql & zeile & vbCrLf
    Loop
    Close #iFile
    sql = Trim(sql)

    Set db = CurrentDb()

    On Error Resume Next
    Set qd = db.QueryDefs(sQName)
    If Err.Number = 0 Then
        On Error GoTo ErrHandler
        qd.sql = sql
        Debug.Print "  Abfrage aktualisiert: " & sQName
    Else
        Err.Clear
        On Error GoTo ErrHandler
        db.CreateQueryDef sQName, sql
        Debug.Print "  Abfrage neu erstellt:  " & sQName
    End If
    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in ImportQueryFromBerichte (" & sQName & ")"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
    If iFile > 0 Then Close #iFile
End Sub

Private Sub SetFieldProp(fld As DAO.Field, sName As String, iType As Integer, vValue As Variant)
    ' Setzt eine Feldeigenschaft; legt sie an, falls sie noch nicht existiert.
    On Error Resume Next
    fld.Properties(sName) = vValue
    If Err.Number <> 0 Then
        Err.Clear
        fld.Properties.Append fld.CreateProperty(sName, iType, vValue)
        If Err.Number <> 0 Then
            Debug.Print "  WARNUNG: Eigenschaft '" & sName & "' konnte nicht gesetzt werden (" & _
                        Err.Number & " " & Err.Description & ")"
            Err.Clear
        Else
            Debug.Print "  Eigenschaft angelegt: " & sName
        End If
    Else
        Debug.Print "  Eigenschaft gesetzt:  " & sName
    End If
End Sub

Private Function U(sKuerzel As String) As String
    ' Liefert Umlaute als Zeichencode, damit dieses Modul reines ASCII bleibt.
    Select Case sKuerzel
        Case "ss":  U = Chr(223)
        Case "Ae":  U = Chr(196)
        Case "Oe":  U = Chr(214)
        Case "Ue":  U = Chr(220)
        Case "ae":  U = Chr(228)
        Case "oe":  U = Chr(246)
        Case "ue":  U = Chr(252)
        Case "Eur": U = Chr(128)
        Case Else:  U = ""
    End Select
End Function
