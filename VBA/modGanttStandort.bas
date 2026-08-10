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
'  Achse und Balken liegen im Gruppenkopf der TypStandortname-Gruppierung -
'  je Standort genau ein Balken, egal wie viele Detailzeilen darunter haengen.
'
'  Zwei Einstiegspunkte:
'    SetupGanttStandort        einmalig - baut Achse, Raster und Balken im
'                              Bericht auf und haengt den Aufruf ins
'                              Berichtsmodul (idempotent, wiederholbar).
'    GanttZeichnen(Me)         je Standort - wird aus dem Format-Ereignis des
'                              Gruppenkopfs gerufen und setzt Left/Width/Visible.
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

' Achse und Balken liegen im Gruppenkopf dieser Gruppierung, nicht im
' Detailbereich - je Standort genau ein Balken, unabhaengig davon wie viele
' Detailzeilen darunter haengen.
Private Const GRUPPE_FELD As String = "TypStandortname"

' --- Achsenbereich ------------------------------------------------------------
Private Const ACHSE_JAHR_START As Long = 2026
Private Const ACHSE_JAHRE      As Long = 7            ' 2026 bis 2032
Private Const Q_ANZAHL         As Long = ACHSE_JAHRE * 4

' --- Startgeometrie in Twips (1440 = 1 Zoll, 567 = 1 cm) ----------------------
'  Gilt nur, solange "ganttRahmen" noch nicht existiert. 18480 = 28 * 660,
'  damit die Achse beim ersten Lauf glatt auf den Quartalen sitzt (32,6 cm -
'  das braucht Querformat und ein breites Papier, siehe PapierPruefen).
'  GANTT_TOP laesst oben Platz fuer Jahres- und Quartalsband.
Private Const GANTT_LEFT   As Long = 1200
Private Const GANTT_TOP    As Long = 460
Private Const GANTT_BREITE As Long = 18480
Private Const GANTT_HOEHE  As Long = 340

' Um diesen Betrag wird ein schon vorhandener, schmalerer Rahmen einmalig
' verbreitert (9 cm = 5103 Twips). Nur bis GANTT_BREITE - ein wiederholter Lauf
' schiebt die Achse also nicht immer weiter nach rechts.
Private Const VERBREITERN  As Long = 5103

' --- Bandhoehen und Abstaende -------------------------------------------------
Private Const JAHR_HOEHE    As Long = 220
Private Const QUARTAL_HOEHE As Long = 180
Private Const BALKEN_RAND   As Long = 50    ' Luft zwischen Rahmen und Balken
Private Const GRID_BREITE   As Long = 20    ' Rasterlinie als flaches Rechteck
Private Const MIN_BALKEN    As Long = 40    ' damit ein Balken nie unsichtbar wird

' --- Mindestbreiten, ab denen eine Beschriftung noch lesbar ist ---------------
Private Const MIN_LBL_QUARTAL As Long = 260   ' je Quartalsslot fuer eine Ziffer
Private Const MIN_LBL_JAHR4   As Long = 620   ' je Jahr fuer "2026" statt "'26"

' --- Farben (Palette wie modBerichtStatusDashboard) ---------------------------
Private Const CLR_GRAU_BG As Long = 14277081   ' RGB(217,217,217)
Private Const CLR_GRAU_FG As Long = 5855577    ' RGB(89,89,89)
Private Const CLR_WEISS   As Long = 16777215   ' RGB(255,255,255)
Private Const CLR_BALKEN  As Long = 12874308   ' RGB(68,114,196)

' --- Steuerelementtypen fuer CreateReportControl ------------------------------
Private Const CTL_LABEL     As Integer = 100
Private Const CTL_RECHTECK  As Integer = 101
Private Const CTL_TEXTFELD  As Integer = 109

' Namen der beiden unsichtbaren Datumsfelder. Sie muessen als gebundene
' Steuerelemente im Bericht liegen: rpt("Projektstart") liefert nur Werte von
' Feldern, die an ein Steuerelement gebunden sind - ein Feld, das bloss in der
' Datensatzquelle steht, laeuft in Fehler 2465. Genau daran lag es, dass der
' Balken auf jeder Seite im ersten Quartal stehen blieb.
Private Const FLD_START As String = "Projektstart"
Private Const FLD_ENDE  As String = "Projektende"

' --- Namenspraefix: alles damit wird bei jedem Lauf neu gebaut ----------------
Private Const PRAEFIX As String = "gantt"

' Erkennungsmarke im erzeugten Format-Handler. Nur ein Handler mit dieser Marke
' und genau der erzeugten vierzeiligen Form wird bei einem Sektionswechsel
' wieder entfernt - handgeschriebener Code im Berichtsmodul bleibt unangetastet.
' Absichtlich nur der Modulname, damit auch Handler aus aelteren Laeufen mit
' abweichendem Kommentartext erkannt werden.
Private Const MARKE As String = "modGanttStandort"


' ==============================================================================
'  SETUP: Achse, Raster, Beschriftung und Balken im Bericht aufbauen
' ==============================================================================
Public Sub SetupGanttStandort()
    On Error GoTo ErrHandler

    Dim rpt As Report
    Dim cRahmen As Control
    Dim lL As Long, lT As Long, lB As Long, lH As Long
    Dim iSek As Integer
    Dim sSek As String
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
    ' Schrittprotokoll: bei "Methode oder Datenobjekt nicht gefunden" (Fehler
    ' 2465 / 461) steht sonst nicht fest, welche Zeile gestolpert ist.
    Debug.Print "  Schritt: Bericht im Entwurf oeffnen"
    DoCmd.OpenReport RPT_NAME, acViewDesign
    bOffen = True
    Set rpt = Reports(RPT_NAME)
    Debug.Print "  Schritt: Bericht offen, Sektionen werden gesucht"

    ' --- Zielsektion: Gruppenkopf der TypStandortname-Gruppierung -----------
    iSek = ZielSektion(rpt, sSek)
    If iSek < 0 Then
        DoCmd.Close acReport, RPT_NAME, acSaveNo
        bOffen = False
        Exit Sub
    End If
    Debug.Print "  Zielsektion: " & sSek & " (Section " & iSek & ")"

    ' --- Geometrie: bestehenden Rahmen uebernehmen oder neu anlegen ----------
    Set cRahmen = RahmenHolen(rpt, iSek)
    lL = cRahmen.Left
    lT = cRahmen.Top
    lB = cRahmen.Width
    lH = cRahmen.Height
    Debug.Print "  Achse: Left=" & lL & " Top=" & lT & " Breite=" & lB & " Hoehe=" & lH & _
                " (" & Q_ANZAHL & " Quartale, je " & CLng(lB / Q_ANZAHL) & " Twips)"

    ' --- alten Stand wegraeumen (ohne den Rahmen selbst) --------------------
    AlteElementeLoeschen rpt

    ' Reihenfolge = Z-Order: Raster zuerst, Balken darueber.
    BauRaster rpt, iSek, lL, lT, lB, lH
    BauBeschriftung rpt, iSek, lL, lT, lB, lH
    BauBalken rpt, iSek, lL, lT, lB, lH
    BauDatumsfelder rpt, iSek, lL, lT
    SektionshoeheSichern rpt, iSek, lT, lH
    PapierPruefen rpt, lL, lB

    ' --- Aufruf ins Berichtsmodul haengen -----------------------------------
    ModulAufrufSicherstellen rpt, iSek, sSek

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
    Select Case Err.Number
        Case 1004
            Debug.Print "  Hinweis: Im Trust Center 'Zugriff auf das " & _
                        "VBA-Projektobjektmodell vertrauen' aktivieren."
        Case 2465, 2462, 461, 438
            Debug.Print "  Hinweis: 'Methode oder Datenobjekt nicht gefunden'."
            Debug.Print "  Haeufigste Ursache: die Gruppierung nach " & GRUPPE_FELD & _
                        " hat keinen Kopfbereich,"
            Debug.Print "  oder der Bericht war noch in der Seitenansicht geoeffnet."
            Debug.Print "  Bericht schliessen, in 'Gruppieren, Sortieren und Summe' den"
            Debug.Print "  Gruppenkopf einschalten, dann erneut starten."
        Case 2046
            Debug.Print "  Hinweis: Bericht laesst sich nicht im Entwurf oeffnen - " & _
                        "vorher in Access schliessen."
    End Select
    ' Halbfertigen Entwurf nicht speichern, sonst bleibt der Bericht kaputt zurueck.
    If bOffen Then
        On Error Resume Next
        DoCmd.Close acReport, RPT_NAME, acSaveNo
        Err.Clear
    End If
End Sub


' ==============================================================================
'  LAUFZEIT: Balken je Standort positionieren
'  Aufruf im Berichtsmodul:  Private Sub GroupHeaderN_Format(...) -> GanttZeichnen Me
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

    vStart = FeldWert(rpt, FLD_START)
    vEnde = FeldWert(rpt, FLD_ENDE)

    ' Beide Werte leer kann fachlich stimmen (Standort ohne Termine) - es ist
    ' aber auch das Bild, das ein fehlendes gebundenes Steuerelement erzeugt.
    ' Beim ersten Formatierungslauf einmal ausgeben, damit die Unterscheidung
    ' im Direktbereich moeglich ist statt am stillen Balken zu raten.
    If IsNull(vStart) And IsNull(vEnde) Then
        If Not FeldGebunden(rpt, FLD_START) Then
            Debug.Print "WARNUNG Gantt: '" & PRAEFIX & "Wert" & FLD_START & _
                        "' fehlt im Bericht - alle Balken bleiben unsichtbar."
            Debug.Print "  modGanttStandort.SetupGanttStandort ausfuehren."
        End If
    End If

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

Private Function FeldGebunden(rpt As Report, sFeld As String) As Boolean
    ' Existiert das gebundene Hilfssteuerelement zu sFeld? Trennt "kein Datum
    ' erfasst" von "Setup nicht gelaufen" - im Bericht sehen beide gleich aus.
    Dim c As Control
    On Error Resume Next
    Err.Clear
    Set c = rpt.Controls(PRAEFIX & "Wert" & sFeld)
    FeldGebunden = (Err.Number = 0)
    Err.Clear
End Function

Private Function FeldWert(rpt As Report, sFeld As String) As Variant
    ' Zuerst das von BauDatumsfelder angelegte gebundene Steuerelement lesen,
    ' dann den Feldnamen direkt. Der Umweg ist notwendig: rpt("Projektstart")
    ' liefert nur Werte fuer Felder, die im Bericht an ein Steuerelement
    ' gebunden sind - steht das Feld bloss in der Datensatzquelle, gibt es
    ' Fehler 2465. Liefert Null, wenn beide Wege scheitern, damit ein fehlendes
    ' Feld nicht den ganzen Berichtslauf abbricht.
    On Error Resume Next

    Err.Clear
    FeldWert = rpt(PRAEFIX & "Wert" & sFeld)
    If Err.Number = 0 Then Exit Function

    Err.Clear
    FeldWert = rpt(sFeld)
    If Err.Number <> 0 Then
        Err.Clear
        FeldWert = Null
    End If
End Function


' ==============================================================================
'  AUFBAU DER STEUERELEMENTE
' ==============================================================================
Private Function RahmenHolen(rpt As Report, iSek As Integer) As Control
    ' Nimmt den vorhandenen Rahmen als Geometriequelle oder legt ihn an.
    ' Liegt er in der falschen Sektion, wird er dort mit gleicher Breite und
    ' Hoehe neu angelegt - ein Steuerelement laesst sich nicht zwischen
    ' Sektionen verschieben, und Top waere in der neuen Sektion ohnehin
    ' bedeutungslos (Top zaehlt ab Sektionsoberkante).
    Dim c As Control
    Dim lL As Long, lB As Long, lH As Long
    Dim bNeu As Boolean

    lL = GANTT_LEFT
    lB = GANTT_BREITE
    lH = GANTT_HOEHE

    On Error Resume Next
    Err.Clear                ' sonst entscheidet ein Altfehler ueber den Zweig
    Set c = rpt.Controls(PRAEFIX & "Rahmen")
    If Err.Number <> 0 Then
        Err.Clear
        bNeu = True
    ElseIf c.Section <> iSek Then
        ' Waagrechte Lage und Groesse retten, Rahmen in der Zielsektion neu bauen.
        lL = c.Left
        lB = c.Width
        lH = c.Height
        DeleteReportControl rpt.name, PRAEFIX & "Rahmen"
        bNeu = True
        Debug.Print "  '" & PRAEFIX & "Rahmen' lag in einer anderen Sektion - " & _
                    "in die Zielsektion uebernommen (Left/Breite/Hoehe bleiben)."
    End If
    On Error GoTo 0

    If bNeu Then
        Set c = CreateReportControl(rpt.name, CTL_RECHTECK, iSek, , "", _
                                    lL, GANTT_TOP, lB, lH)
        c.name = PRAEFIX & "Rahmen"
        Debug.Print "  Er darf im Entwurf frei verschoben und in der Groesse geaendert"
        Debug.Print "  werden - danach SetupGanttStandort erneut ausfuehren, dann"
        Debug.Print "  richten sich Raster, Beschriftung und Balken neu daran aus."
    Else
        Debug.Print "  '" & PRAEFIX & "Rahmen' vorhanden - Geometrie wird uebernommen."
    End If

    ' Schmaleren Bestandsrahmen auf die Sollbreite ziehen. Gedeckelt auf
    ' GANTT_BREITE, damit ein zweiter Lauf nichts weiter aufzieht (Idempotenz).
    If c.Width < GANTT_BREITE Then
        lB = c.Width + VERBREITERN
        If lB > GANTT_BREITE Then lB = GANTT_BREITE
        c.Width = lB
        Debug.Print "  Achse verbreitert: " & lB & " Twips (" & _
                    Format(lB / 567, "0.0") & " cm)."
    End If

    c.BackStyle = 1
    c.BackColor = CLR_GRAU_BG
    c.BorderStyle = 1
    c.BorderColor = CLR_GRAU_FG
    Set RahmenHolen = c
End Function

Private Function ZielSektion(rpt As Report, ByRef sName As String) As Integer
    ' Sucht den Gruppenkopf der GRUPPE_FELD-Gruppierung. Section(5) ist der Kopf
    ' von GroupLevel(0), je Ebene zwei weiter (5 Kopf / 6 Fuss / 7 Kopf / ...).
    ' Liefert -1, wenn es die Gruppierung oder ihren Kopfbereich nicht gibt.
    Dim n As Integer
    Dim sQuelle As String
    Dim iSek As Integer
    Dim bHatKopf As Boolean

    ZielSektion = -1

    For n = 0 To 9
        On Error Resume Next
        Err.Clear
        sQuelle = rpt.GroupLevel(n).ControlSource
        If Err.Number <> 0 Then
            Err.Clear
            On Error GoTo 0
            Exit For
        End If
        On Error GoTo 0
        Debug.Print "    GroupLevel(" & n & ") = " & sQuelle

        If StrComp(sQuelle, GRUPPE_FELD, vbTextCompare) = 0 Then
            iSek = 5 + 2 * n

            ' Existiert der Kopfbereich? Nicht ueber GroupLevel pruefen, sondern
            ' direkt an der Sektion: ist HeaderSection ausgeschaltet, gibt es
            ' Section(iSek) nicht und der Zugriff laeuft in Fehler 2462/2465.
            On Error Resume Next
            Err.Clear
            sName = rpt.Section(iSek).name
            bHatKopf = (Err.Number = 0)
            Err.Clear
            On Error GoTo 0

            If Not bHatKopf Then
                Debug.Print "ABBRUCH: Die Gruppierung nach " & GRUPPE_FELD & _
                            " hat keinen Kopfbereich (Section " & iSek & " fehlt)."
                Debug.Print "  In Access unter 'Gruppieren, Sortieren und Summe' bei " & _
                            GRUPPE_FELD & " den Gruppenkopf einschalten"
                Debug.Print "  ('mit einem Kopfbereich'), dann erneut starten."
                Exit Function
            End If

            If Len(sName) = 0 Then sName = "GroupHeader" & n
            ZielSektion = iSek
            Exit Function
        End If
    Next n

    Debug.Print "ABBRUCH: Im Bericht gibt es keine Gruppierung nach " & GRUPPE_FELD & "."
    Debug.Print "  Vorhandene Gruppierungen:"
    For n = 0 To 9
        On Error Resume Next
        Err.Clear
        sQuelle = rpt.GroupLevel(n).ControlSource
        If Err.Number <> 0 Then
            Err.Clear
            On Error GoTo 0
            Exit For
        End If
        On Error GoTo 0
        Debug.Print "    GroupLevel(" & n & ") = " & sQuelle
    Next n
End Function

Private Sub PapierPruefen(rpt As Report, lL As Long, lB As Long)
    ' Passt die Achse ueberhaupt aufs Blatt? 18480 Twips sind 32,6 cm - mehr als
    ' A4 quer (29,7 cm) hergibt. Access schneidet stillschweigend ab bzw. druckt
    ' den Rest auf eine zweite Seite, und im Entwurf sieht alles richtig aus.
    ' Nur melden, nicht selbst umstellen: Papierformat und Raender sind eine
    ' Entscheidung am Bericht, keine Nebenwirkung dieses Setups.
    On Error Resume Next

    Dim lBreite As Long
    Dim lNutz As Long

    lBreite = rpt.Width                  ' Entwurfsbreite des Berichts
    If Err.Number <> 0 Then
        Err.Clear
        Exit Sub
    End If

    lNutz = lL + lB
    If lBreite > 0 And lNutz > lBreite Then
        Debug.Print "  WARNUNG: Achse endet bei " & lNutz & " Twips (" & _
                    Format(lNutz / 567, "0.0") & " cm), der Bericht ist aber nur " & _
                    Format(lBreite / 567, "0.0") & " cm breit."
        Debug.Print "  Rechts wird abgeschnitten. Im Bericht die Entwurfsbreite und"
        Debug.Print "  das Papierformat anpassen (Querformat, ggf. A3), oder"
        Debug.Print "  ganttRahmen schmaler ziehen und erneut starten."
    End If
    Err.Clear
End Sub

Private Sub SektionshoeheSichern(rpt As Report, iSek As Integer, lT As Long, lH As Long)
    ' Der Gruppenkopf ist meist niedriger als Achse plus Beschriftung braucht.
    ' Nur vergroessern, nie verkleinern - sonst zerlegt es ein bestehendes Layout.
    On Error Resume Next
    Dim lNoetig As Long
    lNoetig = lT + lH + 60
    If rpt.Section(iSek).Height < lNoetig Then
        rpt.Section(iSek).Height = lNoetig
        Debug.Print "  Sektionshoehe auf " & lNoetig & " Twips vergroessert."
    End If
    Err.Clear
End Sub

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

Private Sub BauRaster(rpt As Report, iSek As Integer, lL As Long, lT As Long, _
                      lB As Long, lH As Long)
    ' Senkrechte Trennlinien als flache Rechtecke - nur an den Jahresgrenzen
    ' (i Mod 4 = 0), also zwischen Q4 des einen und Q1 des naechsten Jahres.
    ' Quartalslinien wurden bewusst herausgenommen: bei 28 Slots war das Raster
    ' dichter als die Information, die es tragen soll. Die Quartalsteilung
    ' bleibt ueber die Quartalsziffern im Band darueber lesbar.
    ' Die Achsengrenzen 0 und Q_ANZAHL liefert der Rahmen selbst.
    Dim c As Control
    Dim i As Long

    For i = 4 To Q_ANZAHL - 1 Step 4
        Set c = CreateReportControl(rpt.name, CTL_RECHTECK, iSek, , "", _
                                    XPos(lL, lB, i), lT, GRID_BREITE, lH)
        c.name = PRAEFIX & "Grid" & Format(i, "00")
        c.BackStyle = 1
        c.BorderStyle = 0
        c.BackColor = CLR_GRAU_FG
    Next i
End Sub

Private Sub BauBeschriftung(rpt As Report, iSek As Integer, lL As Long, lT As Long, _
                            lB As Long, lH As Long)
    ' Zwei Baender oberhalb der Achse: Jahre gross, Quartale klein. Fuer "Q1/26"
    ' ist im Slot kein Platz, deshalb steht das Jahr im Band darueber und im
    ' Slot nur die Quartalsziffer.
    ' Ist ein Slot zu schmal fuer eine Ziffer, entfallen die Quartalsziffern
    ' ganz - dann bleibt das Raster als Quartalsteilung und nur die Jahre sind
    ' beschriftet. Unlesbar gequetschte Ziffern sind schlechter als keine.
    Dim c As Control
    Dim i As Long, j As Long
    Dim lTopQ As Long, lTopJ As Long
    Dim lSlot As Long, lJahr As Long
    Dim bQuartale As Boolean

    lSlot = XPos(lL, lB, 1) - XPos(lL, lB, 0)
    lJahr = XPos(lL, lB, 4) - XPos(lL, lB, 0)
    bQuartale = (lSlot >= MIN_LBL_QUARTAL)

    If bQuartale Then
        lTopQ = lT - QUARTAL_HOEHE
        lTopJ = lTopQ - JAHR_HOEHE
    Else
        ' Ohne Quartalsband rutschen die Jahre direkt an die Achse.
        lTopQ = lT
        lTopJ = lT - JAHR_HOEHE
        Debug.Print "  Hinweis: " & lSlot & " Twips je Quartal - zu schmal fuer die " & _
                    "Quartalsziffern, nur die Jahre werden beschriftet."
        Debug.Print "  Die Ziffern sind nicht verloren, sie werden unterdrueckt: ab " & _
                    (MIN_LBL_QUARTAL * Q_ANZAHL) & " Twips Achsenbreite (" & _
                    Format(MIN_LBL_QUARTAL * Q_ANZAHL / 567, "0.0") & " cm) kommen sie"
        Debug.Print "  von selbst zurueck. ganttRahmen breiter ziehen und erneut starten."
    End If

    If lTopJ < 0 Then
        ' Zu wenig Luft oberhalb der Achse - Baender unter die Achse legen,
        ' statt sie am oberen Abschnittsrand uebereinanderzuschieben.
        lTopQ = lT + lH
        lTopJ = lTopQ + QUARTAL_HOEHE
        Debug.Print "  Hinweis: oberhalb der Achse ist zu wenig Platz - " & _
                    "Beschriftung liegt unter der Achse."
    End If

    For j = 0 To ACHSE_JAHRE - 1
        Set c = CreateReportControl(rpt.name, CTL_LABEL, iSek, , "", _
                                    XPos(lL, lB, j * 4), lTopJ, _
                                    XPos(lL, lB, (j + 1) * 4) - XPos(lL, lB, j * 4), JAHR_HOEHE)
        c.name = PRAEFIX & "LblJahr" & (ACHSE_JAHR_START + j)
        c.FontBold = True
        c.TextAlign = 2
        c.ForeColor = CLR_GRAU_FG
        ' Vierstellige Jahreszahl oder zweistellig, je nachdem was hineinpasst.
        If lJahr >= MIN_LBL_JAHR4 Then
            c.Caption = CStr(ACHSE_JAHR_START + j)
            c.FontSize = 8
        Else
            c.Caption = "'" & Format((ACHSE_JAHR_START + j) Mod 100, "00")
            c.FontSize = 7
        End If
        ' Breite nach dem Setzen der Schrift noch einmal festnageln - Access
        ' zieht Bezeichnungsfelder beim Zuweisen von Caption/FontSize gern auf
        ' die Textbreite zusammen, dann sitzt die Zentrierung nicht mehr im Slot.
        c.Left = XPos(lL, lB, j * 4)
        c.Width = lJahr
        c.Height = JAHR_HOEHE
    Next j

    If Not bQuartale Then Exit Sub

    For i = 0 To Q_ANZAHL - 1
        Set c = CreateReportControl(rpt.name, CTL_LABEL, iSek, , "", _
                                    XPos(lL, lB, i), lTopQ, _
                                    XPos(lL, lB, i + 1) - XPos(lL, lB, i), QUARTAL_HOEHE)
        c.name = PRAEFIX & "LblQ" & Format(i, "00")
        c.Caption = CStr((i Mod 4) + 1)
        c.FontSize = 6
        c.TextAlign = 2
        c.ForeColor = CLR_GRAU_FG
        c.Left = XPos(lL, lB, i)
        c.Width = XPos(lL, lB, i + 1) - XPos(lL, lB, i)
        c.Height = QUARTAL_HOEHE
    Next i
End Sub

Private Sub BauDatumsfelder(rpt As Report, iSek As Integer, lL As Long, lT As Long)
    ' Zwei unsichtbare, an Projektstart/Projektende gebundene Textfelder.
    ' Ohne sie gibt rpt("Projektstart") Fehler 2465, GanttZeichnen bekommt Null
    ' und laesst den Balken auf dem Startwert stehen - der Balken sah dann auf
    ' jeder Seite gleich aus. Sie muessen in derselben Sektion liegen wie der
    ' Balken, damit sie beim Formatieren des Gruppenkopfs schon Werte tragen.
    Dim c As Control
    Dim v As Variant
    Dim i As Long

    For i = 0 To 1
        If i = 0 Then v = FLD_START Else v = FLD_ENDE

        Set c = CreateReportControl(rpt.name, CTL_TEXTFELD, iSek, , CStr(v), _
                                    lL, lT, 500, 200)
        c.name = PRAEFIX & "Wert" & CStr(v)
        c.ControlSource = CStr(v)
        c.Visible = False
    Next i

    Debug.Print "  Datumsfelder gebunden: " & PRAEFIX & "Wert" & FLD_START & _
                ", " & PRAEFIX & "Wert" & FLD_ENDE & " (unsichtbar)"
End Sub

Private Sub BauBalken(rpt As Report, iSek As Integer, lL As Long, lT As Long, _
                      lB As Long, lH As Long)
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

    Set c = CreateReportControl(rpt.name, CTL_RECHTECK, iSek, , "", _
                                XPos(lL, lB, 0), lTop, XPos(lL, lB, 1) - XPos(lL, lB, 0), lHoehe)
    c.name = PRAEFIX & "Balken"
    c.BackStyle = 1
    c.BackColor = CLR_BALKEN
    c.BorderStyle = 0

    Set c = CreateReportControl(rpt.name, CTL_RECHTECK, iSek, , "", _
                                XPos(lL, lB, 0), lTop, XPos(lL, lB, 1) - XPos(lL, lB, 0), lHoehe)
    c.name = PRAEFIX & "BalkenRand"
    c.BackStyle = 0
    c.BorderStyle = 1
    c.BorderColor = CLR_GRAU_FG
End Sub


' ==============================================================================
'  BERICHTSMODUL
' ==============================================================================
Private Sub ModulAufrufSicherstellen(rpt As Report, iSek As Integer, sSek As String)
    ' Haengt <Sektion>_Format mit dem Aufruf von GanttZeichnen an. Ein von einem
    ' frueheren Lauf erzeugter Handler an einer anderen Sektion wird vorher
    ' entfernt (Erkennung ueber MARKE) - handgeschriebener Code bleibt stehen,
    ' ein Eingriff in einen fremden Handler waere nicht verlaesslich wiederholbar.
    On Error GoTo ErrHandler

    Dim md As Object
    Dim sCode As String
    Dim sSoll As String
    Dim nl As String

    nl = vbCrLf
    sSoll = "Sub " & sSek & "_Format"
    rpt.HasModule = True
    Set md = rpt.Module

    ' Ohne das feuert Access das Format-Ereignis nicht - Code allein im Modul
    ' genuegt nicht, die Sektion muss auch darauf verweisen.
    rpt.Section(iSek).OnFormat = "[Event Procedure]"

    AltenAufrufEntfernen md, sSoll

    sCode = ""
    If md.CountOfLines > 0 Then sCode = md.Lines(1, md.CountOfLines)

    If InStr(1, sCode, "GanttZeichnen", vbTextCompare) > 0 Then
        If InStr(1, sCode, sSoll, vbTextCompare) > 0 Then
            Debug.Print "  Berichtsmodul ruft GanttZeichnen bereits in " & sSek & "_Format auf."
        Else
            Debug.Print "  ACHTUNG: 'GanttZeichnen Me' steht in einem anderen Handler."
            Debug.Print "  Diesen Aufruf von Hand nach " & sSek & "_Format verschieben."
        End If
        Exit Sub
    End If

    If InStr(1, sCode, sSoll, vbTextCompare) > 0 Then
        Debug.Print "  ACHTUNG: Im Bericht existiert schon ein " & sSek & "_Format."
        Debug.Print "  Dort bitte von Hand diese Zeile ergaenzen:"
        Debug.Print "      GanttZeichnen Me"
        Exit Sub
    End If

    sCode = "Private Sub " & sSek & "_Format(Cancel As Integer, FormatCount As Integer)" & nl & _
            "    ' Zeitbalken - " & MARKE & ", nicht von Hand aendern." & nl & _
            "    GanttZeichnen Me" & nl & _
            "End Sub"
    ' Ans Modulende anhaengen - eine feste Zeilennummer waere unsicher, weil je
    ' nach Access-Einstellung "Option Explicit" schon in Zeile 2 steht.
    md.InsertLines md.CountOfLines + 1, sCode
    Debug.Print "  " & sSek & "_Format mit 'GanttZeichnen Me' angelegt."
    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in ModulAufrufSicherstellen"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
    Debug.Print "  Ersatzweise im Berichtsmodul von Hand anlegen:"
    Debug.Print "      Private Sub " & sSek & "_Format(Cancel As Integer, FormatCount As Integer)"
    Debug.Print "          GanttZeichnen Me"
    Debug.Print "      End Sub"
End Sub

Private Sub AltenAufrufEntfernen(md As Object, sSoll As String)
    ' Entfernt einen selbst erzeugten Format-Handler, der nicht mehr zur
    ' Zielsektion passt. Nur der exakte vierzeilige Block wird geloescht:
    ' Sub-Kopf, Kommentar mit MARKE, Aufruf, End Sub. Passt die Form nicht,
    ' bleibt alles stehen und der Fall wird nur gemeldet.
    On Error GoTo ErrHandler

    Dim i As Long
    Dim sKopf As String, sEnde As String

    For i = 2 To md.CountOfLines - 2
        If InStr(1, md.Lines(i, 1), MARKE, vbTextCompare) > 0 Then
            sKopf = md.Lines(i - 1, 1)
            sEnde = Trim$(md.Lines(i + 2, 1))
            If InStr(1, sKopf, sSoll, vbTextCompare) > 0 Then Exit Sub   ' passt schon
            If InStr(1, sKopf, "Sub ", vbTextCompare) > 0 And _
               StrComp(sEnde, "End Sub", vbTextCompare) = 0 Then
                md.DeleteLines i - 1, 4
                Debug.Print "  Alten Handler aus dem Vorlauf entfernt: " & Trim$(sKopf)
            Else
                Debug.Print "  ACHTUNG: Handler mit der Marke gefunden, aber nicht in der"
                Debug.Print "  erwarteten Form - bitte von Hand pruefen: " & Trim$(sKopf)
            End If
            Exit Sub
        End If
    Next i
    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in AltenAufrufEntfernen"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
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
    ' Bewusst ueber die Feldauflistung statt ueber "Zugriff versuchen und Fehler
    ' abfangen": ein Fehler aus einer anderen Ursache (Tabelle gesperrt, Backend
    ' nicht erreichbar) waere sonst als "Feld fehlt" gemeldet worden und haette
    ' die echte Ursache verdeckt.
    Dim db As DAO.Database
    Dim td As DAO.TableDef
    Dim f As DAO.Field

    On Error GoTo ErrHandler
    ' db in einer Variablen halten: CurrentDb() liefert jedes Mal ein neues
    ' temporaeres Database-Objekt. Wird es nicht referenziert gehalten, raeumt
    ' VBA es waehrend der Schleife ab und td zeigt ins Leere -> Fehler 3420.
    Set db = CurrentDb()
    Set td = db.TableDefs(sTabelle)
    For Each f In td.Fields
        If StrComp(f.name, sFeld, vbTextCompare) = 0 Then
            FeldExistiert = True
            Exit Function
        End If
    Next f
    Exit Function

ErrHandler:
    Debug.Print "  WARNUNG: " & sTabelle & " nicht lesbar (" & Err.Number & " " & _
                Err.Description & ")"
End Function

Private Sub DatenquellePruefen()
    ' Warnt, wenn die Abfrage die zwei Datumsfelder noch nicht mitfuehrt -
    ' dann fehlt der Pull (modGitSync.ImportAll) nach der Abfrageaenderung.
    On Error Resume Next

    Dim db As DAO.Database
    Dim qd As DAO.QueryDef
    Dim f As DAO.Field
    Dim sQ As String
    Dim bStart As Boolean, bEnde As Boolean

    sQ = "Standortbezogen Budgets und Ma" & U("ss") & "nahmen"
    Err.Clear
    ' db festhalten - siehe Kommentar in FeldExistiert (Fehler 3420).
    Set db = CurrentDb()
    Set qd = db.QueryDefs(sQ)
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
