Attribute VB_Name = "modGanttStandort"
Option Compare Database
Option Explicit

' ==============================================================================
'  Zeitbalken (Gantt) im Standortbericht
'
'  Zeigt je Standort den Projektzeitraum aus 00_Standortdaten.Projektstart /
'  .Projektende als Balken auf einer festen Quartalsachse Q1/2026 - Q4/2032.
'  Der Balken schnappt auf Quartalsgrenzen ein (kein tagesgenauer Anteil).
'
'  Zwei Einstiegspunkte:
'    SetupGanttStandort        einmalig - baut Achse, Raster und Balken im
'                              Bericht auf und haengt den Aufruf ins
'                              Berichtsmodul (idempotent, wiederholbar).
'    GanttZeichnen(Me)         je Datensatz - wird aus Detail_Format des
'                              Berichts gerufen und setzt Left/Width/Visible.
'
'  Achse und Balken rechnen beide mit XPos() aus derselben Geometrie, deshalb
'  koennen Raster, Beschriftung und Balken nicht gegeneinander verdriften.
'  Die Geometrie stammt aus dem Steuerelement "ganttRahmen": ist es vorhanden,
'  gelten dessen Left/Top/Width/Height - der Rahmen darf also im Entwurf frei
'  verschoben und in der Groesse geaendert werden, ein erneuter Setup-Lauf
'  richtet alles andere danach aus. Fehlt er, wird er aus den Konstanten unten
'  angelegt.
'
'  Modul ist absichtlich rein ASCII - Umlaute per Chr() (siehe U()).
' ==============================================================================

Private Const RPT_NAME As String = "Factsheet - Standortbericht"
Private Const TAB_STANDORTDATEN As String = "00_Standortdaten"

' --- Achsenbereich ------------------------------------------------------------
Private Const ACHSE_JAHR_START As Long = 2026
Private Const ACHSE_JAHRE      As Long = 7            ' 2026 bis 2032
Private Const Q_ANZAHL         As Long = ACHSE_JAHRE * 4

' --- Startgeometrie in Twips (1440 = 1 Zoll, 567 = 1 cm) ----------------------
'  Gilt nur, solange "ganttRahmen" noch nicht existiert. 13440 = 28 * 480,
'  damit die Achse beim ersten Lauf glatt auf den Quartalen sitzt.
Private Const GANTT_LEFT   As Long = 1200
Private Const GANTT_TOP    As Long = 5000
Private Const GANTT_BREITE As Long = 13440
Private Const GANTT_HOEHE  As Long = 340

' --- Bandhoehen und Abstaende -------------------------------------------------
Private Const JAHR_HOEHE    As Long = 220
Private Const QUARTAL_HOEHE As Long = 180
Private Const BALKEN_RAND   As Long = 50    ' Luft zwischen Rahmen und Balken
Private Const GRID_BREITE   As Long = 20    ' Rasterlinie als flaches Rechteck
Private Const MIN_BALKEN    As Long = 40    ' damit ein Balken nie unsichtbar wird

' --- Farben (Palette wie modBerichtStatusDashboard) ---------------------------
Private Const CLR_GRAU_BG As Long = 14277081   ' RGB(217,217,217)
Private Const CLR_GRAU_FG As Long = 5855577    ' RGB(89,89,89)
Private Const CLR_WEISS   As Long = 16777215   ' RGB(255,255,255)
Private Const CLR_BALKEN  As Long = 12874308   ' RGB(68,114,196)

' --- Steuerelementtypen fuer CreateReportControl ------------------------------
Private Const CTL_LABEL     As Integer = 100
Private Const CTL_RECHTECK  As Integer = 101

' --- Namenspraefix: alles damit wird bei jedem Lauf neu gebaut ----------------
Private Const PRAEFIX As String = "gantt"


' ==============================================================================
'  SETUP: Achse, Raster, Beschriftung und Balken im Bericht aufbauen
' ==============================================================================
Public Sub SetupGanttStandort()
    On Error GoTo ErrHandler

    Dim rpt As Report
    Dim cRahmen As Control
    Dim lL As Long, lT As Long, lB As Long, lH As Long
    Dim bOffen As Boolean

    ' --- Vorbedingungen ------------------------------------------------------
    If Not BerichtExistiert(RPT_NAME) Then
        Debug.Print "ABBRUCH: Bericht '" & RPT_NAME & "' nicht gefunden."
        Debug.Print "  Vorhandene Berichte:"
        BerichteAuflisten
        Debug.Print "  Den richtigen Namen in modGanttStandort.RPT_NAME eintragen."
        Exit Sub
    End If

    If Not FeldExistiert(TAB_STANDORTDATEN, "Projektstart") Or _
       Not FeldExistiert(TAB_STANDORTDATEN, "Projektende") Then
        Debug.Print "ABBRUCH: In " & TAB_STANDORTDATEN & " fehlt Projektstart oder Projektende."
        Debug.Print "  Beide Felder als Datum/Uhrzeit anlegen, dann erneut starten."
        Exit Sub
    End If

    DatenquellePruefen

    ' --- Bericht im Entwurf oeffnen ------------------------------------------
    DoCmd.OpenReport RPT_NAME, acViewDesign
    bOffen = True
    Set rpt = Reports(RPT_NAME)

    ' --- Geometrie: bestehenden Rahmen uebernehmen oder neu anlegen ----------
    Set cRahmen = RahmenHolen(rpt)
    lL = cRahmen.Left
    lT = cRahmen.Top
    lB = cRahmen.Width
    lH = cRahmen.Height
    Debug.Print "  Achse: Left=" & lL & " Top=" & lT & " Breite=" & lB & " Hoehe=" & lH & _
                " (" & Q_ANZAHL & " Quartale, je " & CLng(lB / Q_ANZAHL) & " Twips)"

    ' --- alten Stand wegraeumen (ohne den Rahmen selbst) --------------------
    AlteElementeLoeschen rpt

    ' Reihenfolge = Z-Order: Raster zuerst, Balken darueber.
    BauRaster rpt, lL, lT, lB, lH
    BauBeschriftung rpt, lL, lT, lB, lH
    BauBalken rpt, lL, lT, lB, lH

    ' --- Aufruf ins Berichtsmodul haengen -----------------------------------
    ModulAufrufSicherstellen rpt

    DoCmd.Save acReport, RPT_NAME
    DoCmd.Close acReport, RPT_NAME, acSaveYes
    bOffen = False

    Debug.Print "OK: SetupGanttStandort abgeschlossen"
    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in SetupGanttStandort"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
    If Err.Number = 1004 Then
        Debug.Print "  Hinweis: Im Trust Center 'Zugriff auf das " & _
                    "VBA-Projektobjektmodell vertrauen' aktivieren."
    End If
    ' Halbfertigen Entwurf nicht speichern, sonst bleibt der Bericht kaputt zurueck.
    If bOffen Then
        On Error Resume Next
        DoCmd.Close acReport, RPT_NAME, acSaveNo
        Err.Clear
    End If
End Sub


' ==============================================================================
'  LAUFZEIT: Balken je Datensatz positionieren
'  Aufruf im Berichtsmodul:  Private Sub Detail_Format(...)  ->  GanttZeichnen Me
' ==============================================================================
Public Sub GanttZeichnen(rpt As Report)
    On Error GoTo ErrHandler

    Dim cBalken As Control, cRand As Control, cAchse As Control
    Dim vStart As Variant, vEnde As Variant
    Dim iVon As Long, iBis As Long
    Dim lL As Long, lB As Long
    Dim bTeilweise As Boolean

    Set cBalken = rpt.Controls(PRAEFIX & "Balken")
    Set cRand = rpt.Controls(PRAEFIX & "BalkenRand")
    Set cAchse = rpt.Controls(PRAEFIX & "Rahmen")

    vStart = FeldWert(rpt, "Projektstart")
    vEnde = FeldWert(rpt, "Projektende")

    ' Beide Zweige immer vollstaendig setzen - Eigenschaften bleiben im
    ' Berichtslauf sonst vom vorigen Datensatz stehen.
    If IsNull(vStart) And IsNull(vEnde) Then
        cBalken.Visible = False
        cRand.Visible = False
        Exit Sub
    End If

    If IsNull(vStart) Then
        vStart = vEnde
        bTeilweise = True
    ElseIf IsNull(vEnde) Then
        vEnde = vStart
        bTeilweise = True
    End If

    iVon = QuartalIndex(CDate(vStart), rpt)
    iBis = QuartalIndex(CDate(vEnde), rpt)
    If iBis < iVon Then
        Debug.Print "WARNUNG Gantt: Projektende liegt vor Projektstart bei '" & _
                    Nz(FeldWert(rpt, "TypStandortname"), "?") & "'"
        iBis = iVon
    End If

    lL = XPos(cAchse.Left, cAchse.Width, iVon)
    lB = XPos(cAchse.Left, cAchse.Width, iBis + 1) - lL
    If lB < MIN_BALKEN Then lB = MIN_BALKEN

    cBalken.Visible = True
    cBalken.Left = lL
    cBalken.Width = lB
    ' Nur ein Datum erfasst: gedeckte Farbe, damit der Balken nicht wie ein
    ' vollstaendig geplanter Zeitraum aussieht.
    If bTeilweise Then
        cBalken.BackColor = CLR_GRAU_FG
    Else
        cBalken.BackColor = CLR_BALKEN
    End If
    cRand.Visible = True
    cRand.Left = lL
    cRand.Width = lB
    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in GanttZeichnen"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
    If Err.Number = 2465 Then
        Debug.Print "  Hinweis: modGanttStandort.SetupGanttStandort ausfuehren - " & _
                    "die " & PRAEFIX & "*-Steuerelemente fehlen im Bericht."
    End If
End Sub


' ==============================================================================
'  DIAGNOSE: Achsenpositionen im Direktbereich ausgeben
' ==============================================================================
Public Sub GanttPositionenAusgeben()
    ' Listet die Twips-Grenze jedes Quartals - fuer den Fall, dass doch etwas
    ' von Hand nachjustiert werden muss.
    On Error GoTo ErrHandler

    Dim rpt As Report
    Dim c As Control
    Dim lL As Long, lB As Long
    Dim i As Long
    Dim bOffen As Boolean

    lL = GANTT_LEFT
    lB = GANTT_BREITE

    If BerichtExistiert(RPT_NAME) Then
        DoCmd.OpenReport RPT_NAME, acViewDesign
        bOffen = True
        Set rpt = Reports(RPT_NAME)
        On Error Resume Next
        Err.Clear
        Set c = rpt.Controls(PRAEFIX & "Rahmen")
        If Err.Number = 0 Then
            lL = c.Left
            lB = c.Width
        Else
            Err.Clear
            Debug.Print "  Hinweis: '" & PRAEFIX & "Rahmen' fehlt - Ausgabe aus den Konstanten."
        End If
        On Error GoTo ErrHandler
    Else
        Debug.Print "  Hinweis: Bericht fehlt - Ausgabe aus den Konstanten."
    End If

    Debug.Print "Achse Left=" & lL & " Breite=" & lB & " (" & Q_ANZAHL & " Quartale)"
    For i = 0 To Q_ANZAHL
        Debug.Print "  Grenze " & Format(i, "00") & "  " & QuartalText(i) & "  Left=" & _
                    XPos(lL, lB, i)
    Next i

    If bOffen Then
        DoCmd.Close acReport, RPT_NAME, acSaveNo
        bOffen = False
    End If
    Debug.Print "OK: GanttPositionenAusgeben abgeschlossen"
    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in GanttPositionenAusgeben"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
    If bOffen Then
        On Error Resume Next
        DoCmd.Close acReport, RPT_NAME, acSaveNo
        Err.Clear
    End If
End Sub


' ==============================================================================
'  RECHENKERN
' ==============================================================================
Private Function XPos(lAchseLeft As Long, lAchseBreite As Long, i As Long) As Long
    ' Linke Kante des Quartalsslots i (i = 0 bis Q_ANZAHL, also inkl. rechtem
    ' Achsenrand). Bewusst aus dem Gesamtbreiten-Bruch gerechnet und nicht als
    ' i * Slotbreite - sonst summiert sich der Rundungsrest ueber 28 Slots auf
    ' und die letzte Rasterlinie trifft den Achsenrand nicht.
    XPos = lAchseLeft + CLng(CDbl(lAchseBreite) * i / Q_ANZAHL)
End Function

Private Function QuartalIndex(d As Date, rpt As Report) As Long
    ' 0 = Q1/2026 ... Q_ANZAHL-1 = Q4/2032. Ausserhalb wird geklammert.
    Dim i As Long
    i = (Year(d) - ACHSE_JAHR_START) * 4 + Int((Month(d) - 1) / 3)
    If i < 0 Then
        Debug.Print "WARNUNG Gantt: " & Format(d, "dd.mm.yyyy") & " liegt vor der Achse bei '" & _
                    Nz(FeldWert(rpt, "TypStandortname"), "?") & "' - links geklammert"
        i = 0
    ElseIf i > Q_ANZAHL - 1 Then
        Debug.Print "WARNUNG Gantt: " & Format(d, "dd.mm.yyyy") & " liegt nach der Achse bei '" & _
                    Nz(FeldWert(rpt, "TypStandortname"), "?") & "' - rechts geklammert"
        i = Q_ANZAHL - 1
    End If
    QuartalIndex = i
End Function

Private Function QuartalText(i As Long) As String
    ' Beschriftung einer Achsengrenze, nur fuer die Diagnoseausgabe.
    If i >= Q_ANZAHL Then
        QuartalText = "Ende  "
    Else
        QuartalText = "Q" & ((i Mod 4) + 1) & "/" & (ACHSE_JAHR_START + (i \ 4))
    End If
End Function

Private Function FeldWert(rpt As Report, sFeld As String) As Variant
    ' Liefert Null, wenn das Feld nicht in der Datensatzquelle steckt - sonst
    ' wuerde ein fehlendes Feld den ganzen Berichtslauf abbrechen.
    On Error Resume Next
    FeldWert = rpt(sFeld)
    If Err.Number <> 0 Then
        Err.Clear
        FeldWert = Null
    End If
End Function


' ==============================================================================
'  AUFBAU DER STEUERELEMENTE
' ==============================================================================
Private Function RahmenHolen(rpt As Report) As Control
    ' Nimmt den vorhandenen Rahmen als Geometriequelle oder legt ihn an.
    Dim c As Control

    On Error Resume Next
    Err.Clear                ' sonst entscheidet ein Altfehler ueber den Zweig
    Set c = rpt.Controls(PRAEFIX & "Rahmen")
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Set c = CreateReportControl(rpt.name, CTL_RECHTECK, acDetail, , "", _
                                    GANTT_LEFT, GANTT_TOP, GANTT_BREITE, GANTT_HOEHE)
        c.name = PRAEFIX & "Rahmen"
        Debug.Print "  '" & PRAEFIX & "Rahmen' neu angelegt."
        Debug.Print "  Er darf im Entwurf frei verschoben und in der Groesse geaendert"
        Debug.Print "  werden - danach SetupGanttStandort erneut ausfuehren, dann"
        Debug.Print "  richten sich Raster, Beschriftung und Balken neu daran aus."
        Debug.Print "  Die bisherigen losen Quartalstexte koennen dann geloescht werden."
    Else
        On Error GoTo 0
        Debug.Print "  '" & PRAEFIX & "Rahmen' vorhanden - Geometrie wird uebernommen."
    End If

    c.BackStyle = 1
    c.BackColor = CLR_GRAU_BG
    c.BorderStyle = 1
    c.BorderColor = CLR_GRAU_FG
    Set RahmenHolen = c
End Function

Private Sub AlteElementeLoeschen(rpt As Report)
    ' Loescht alle gantt*-Steuerelemente ausser dem Rahmen. Erst die Namen
    ' sammeln - beim Loeschen aus der laufenden Auflistung springt der Index.
    Dim c As Control
    Dim sNamen() As String
    Dim n As Long, i As Long

    ReDim sNamen(0 To rpt.Controls.count)
    For Each c In rpt.Controls
        If StrComp(Left$(c.name, Len(PRAEFIX)), PRAEFIX, vbTextCompare) = 0 Then
            If StrComp(c.name, PRAEFIX & "Rahmen", vbTextCompare) <> 0 Then
                sNamen(n) = c.name
                n = n + 1
            End If
        End If
    Next c

    For i = 0 To n - 1
        DeleteReportControl rpt.name, sNamen(i)
    Next i
    If n > 0 Then Debug.Print "  " & n & " Steuerelement(e) aus dem Vorlauf entfernt."
End Sub

Private Sub BauRaster(rpt As Report, lL As Long, lT As Long, lB As Long, lH As Long)
    ' Senkrechte Trennlinien zwischen den Quartalen als flache Rechtecke.
    ' Die Achsengrenzen 0 und Q_ANZAHL liefert der Rahmen selbst.
    Dim c As Control
    Dim i As Long

    For i = 1 To Q_ANZAHL - 1
        Set c = CreateReportControl(rpt.name, CTL_RECHTECK, acDetail, , "", _
                                    XPos(lL, lB, i), lT, GRID_BREITE, lH)
        c.name = PRAEFIX & "Grid" & Format(i, "00")
        c.BackStyle = 1
        c.BorderStyle = 0
        If i Mod 4 = 0 Then
            c.BackColor = CLR_GRAU_FG      ' Jahresgrenze
        Else
            c.BackColor = CLR_WEISS        ' Quartalsgrenze
        End If
    Next i
End Sub

Private Sub BauBeschriftung(rpt As Report, lL As Long, lT As Long, lB As Long, lH As Long)
    ' Zwei Baender oberhalb der Achse: Jahre gross, Quartale klein.
    ' Bei 28 Slots ist fuer "Q1/26" im Slot kein Platz, deshalb steht das Jahr
    ' im Band darueber und im Slot nur die Quartalsziffer.
    Dim c As Control
    Dim i As Long, j As Long
    Dim lTopQ As Long, lTopJ As Long

    lTopQ = lT - QUARTAL_HOEHE
    lTopJ = lTopQ - JAHR_HOEHE
    If lTopJ < 0 Then
        ' Zu wenig Luft oberhalb der Achse - Baender unter die Achse legen,
        ' statt sie am oberen Abschnittsrand uebereinanderzuschieben.
        lTopQ = lT + lH
        lTopJ = lTopQ + QUARTAL_HOEHE
        Debug.Print "  Hinweis: oberhalb der Achse ist zu wenig Platz - " & _
                    "Beschriftung liegt unter der Achse."
    End If

    For j = 0 To ACHSE_JAHRE - 1
        Set c = CreateReportControl(rpt.name, CTL_LABEL, acDetail, , "", _
                                    XPos(lL, lB, j * 4), lTopJ, _
                                    XPos(lL, lB, (j + 1) * 4) - XPos(lL, lB, j * 4), JAHR_HOEHE)
        c.name = PRAEFIX & "LblJahr" & (ACHSE_JAHR_START + j)
        c.Caption = CStr(ACHSE_JAHR_START + j)
        c.FontSize = 8
        c.FontBold = True
        c.TextAlign = 2
        c.ForeColor = CLR_GRAU_FG
    Next j

    For i = 0 To Q_ANZAHL - 1
        Set c = CreateReportControl(rpt.name, CTL_LABEL, acDetail, , "", _
                                    XPos(lL, lB, i), lTopQ, _
                                    XPos(lL, lB, i + 1) - XPos(lL, lB, i), QUARTAL_HOEHE)
        c.name = PRAEFIX & "LblQ" & Format(i, "00")
        c.Caption = CStr((i Mod 4) + 1)
        c.FontSize = 6
        c.TextAlign = 2
        c.ForeColor = CLR_GRAU_FG
    Next i
End Sub

Private Sub BauBalken(rpt As Report, lL As Long, lT As Long, lB As Long, lH As Long)
    ' Fuellung plus duenner Rand darueber. Left und Width sind hier nur
    ' Startwerte - GanttZeichnen setzt sie je Datensatz neu.
    Dim c As Control
    Dim lTop As Long, lHoehe As Long

    lTop = lT + BALKEN_RAND
    lHoehe = lH - 2 * BALKEN_RAND
    If lHoehe < MIN_BALKEN Then
        lTop = lT
        lHoehe = lH
    End If

    Set c = CreateReportControl(rpt.name, CTL_RECHTECK, acDetail, , "", _
                                XPos(lL, lB, 0), lTop, XPos(lL, lB, 1) - XPos(lL, lB, 0), lHoehe)
    c.name = PRAEFIX & "Balken"
    c.BackStyle = 1
    c.BackColor = CLR_BALKEN
    c.BorderStyle = 0

    Set c = CreateReportControl(rpt.name, CTL_RECHTECK, acDetail, , "", _
                                XPos(lL, lB, 0), lTop, XPos(lL, lB, 1) - XPos(lL, lB, 0), lHoehe)
    c.name = PRAEFIX & "BalkenRand"
    c.BackStyle = 0
    c.BorderStyle = 1
    c.BorderColor = CLR_GRAU_FG
End Sub


' ==============================================================================
'  BERICHTSMODUL
' ==============================================================================
Private Sub ModulAufrufSicherstellen(rpt As Report)
    ' Haengt Detail_Format mit dem Aufruf von GanttZeichnen an. Existiert dort
    ' schon ein Detail_Format, wird nichts angefasst - ein Eingriff in einen
    ' fremden Handler waere nicht verlaesslich wiederholbar.
    On Error GoTo ErrHandler

    Dim md As Object
    Dim sCode As String
    Dim nl As String

    nl = vbCrLf
    rpt.HasModule = True
    Set md = rpt.Module

    If md.CountOfLines > 0 Then sCode = md.Lines(1, md.CountOfLines)

    If InStr(1, sCode, "GanttZeichnen", vbTextCompare) > 0 Then
        Debug.Print "  Berichtsmodul ruft GanttZeichnen bereits auf."
        Exit Sub
    End If

    If InStr(1, sCode, "Sub Detail_Format", vbTextCompare) > 0 Then
        Debug.Print "  ACHTUNG: Im Bericht existiert schon ein Detail_Format."
        Debug.Print "  Dort bitte von Hand diese Zeile ergaenzen:"
        Debug.Print "      GanttZeichnen Me"
        Exit Sub
    End If

    sCode = "Private Sub Detail_Format(Cancel As Integer, FormatCount As Integer)" & nl & _
            "    ' Zeitbalken positionieren - Logik liegt in modGanttStandort." & nl & _
            "    GanttZeichnen Me" & nl & _
            "End Sub"
    ' Ans Modulende anhaengen - eine feste Zeilennummer waere unsicher, weil je
    ' nach Access-Einstellung "Option Explicit" schon in Zeile 2 steht.
    md.InsertLines md.CountOfLines + 1, sCode
    Debug.Print "  Detail_Format mit 'GanttZeichnen Me' angelegt."
    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in ModulAufrufSicherstellen"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
    Debug.Print "  Ersatzweise im Berichtsmodul von Hand anlegen:"
    Debug.Print "      Private Sub Detail_Format(Cancel As Integer, FormatCount As Integer)"
    Debug.Print "          GanttZeichnen Me"
    Debug.Print "      End Sub"
End Sub


' ==============================================================================
'  HILFSFUNKTIONEN
' ==============================================================================
Private Function BerichtExistiert(sName As String) As Boolean
    Dim ao As Object
    For Each ao In CurrentProject.AllReports
        If StrComp(ao.name, sName, vbTextCompare) = 0 Then
            BerichtExistiert = True
            Exit Function
        End If
    Next ao
End Function

Private Sub BerichteAuflisten()
    Dim ao As Object
    For Each ao In CurrentProject.AllReports
        Debug.Print "    " & ao.name
    Next ao
End Sub

Private Function FeldExistiert(sTabelle As String, sFeld As String) As Boolean
    Dim f As DAO.Field
    On Error Resume Next
    Err.Clear                ' sonst entscheidet ein Altfehler ueber das Ergebnis
    Set f = CurrentDb().TableDefs(sTabelle).Fields(sFeld)
    FeldExistiert = (Err.Number = 0)
    Err.Clear
End Function

Private Sub DatenquellePruefen()
    ' Warnt, wenn die Abfrage die zwei Datumsfelder noch nicht mitfuehrt -
    ' dann fehlt der Pull (modGitSync.ImportAll) nach der Abfrageaenderung.
    On Error Resume Next

    Dim qd As DAO.QueryDef
    Dim f As DAO.Field
    Dim sQ As String
    Dim bStart As Boolean, bEnde As Boolean

    sQ = "Standortbezogen Budgets und Ma" & U("ss") & "nahmen"
    Err.Clear
    Set qd = CurrentDb().QueryDefs(sQ)
    If Err.Number <> 0 Then
        Err.Clear
        Debug.Print "  WARNUNG: Abfrage '" & sQ & "' nicht gefunden."
        Exit Sub
    End If

    For Each f In qd.Fields
        If StrComp(f.name, "Projektstart", vbTextCompare) = 0 Then bStart = True
        If StrComp(f.name, "Projektende", vbTextCompare) = 0 Then bEnde = True
    Next f
    Err.Clear

    If bStart And bEnde Then
        Debug.Print "  Datenquelle '" & sQ & "' fuehrt Projektstart und Projektende."
    Else
        Debug.Print "  WARNUNG: '" & sQ & "' fuehrt Projektstart/Projektende noch nicht."
        Debug.Print "  Erst Pull (modGitSync.ImportAll) ausfuehren, sonst bleibt der Balken leer."
    End If
End Sub

Private Function U(sKuerzel As String) As String
    ' Liefert Umlaute als Zeichencode, damit dieses Modul reines ASCII bleibt.
    ' Bewusst modullokal - wie in modBerichtStatusDashboard und modSetupStatus2.
    Select Case sKuerzel
        Case "ss":  U = Chr(223)
        Case "Ae":  U = Chr(196)
        Case "Oe":  U = Chr(214)
        Case "Ue":  U = Chr(220)
        Case "ae":  U = Chr(228)
        Case "oe":  U = Chr(246)
        Case "ue":  U = Chr(252)
        Case Else:  U = ""
    End Select
End Function
