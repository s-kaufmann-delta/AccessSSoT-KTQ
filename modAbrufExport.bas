Attribute VB_Name = "modAbrufExport"
Option Explicit

Private Const ZIELORDNER As String = "Export"
Private Const SHEET_KAT4 As String = "Abrufformular RV bis Kat. IV"
Private Const SHEET_KAT5 As String = "Abrufformular RV ab KAT. V"
Private Const SHEET_UEGARP As String = "Abrufformular RV UEGARP-02"

' Valorisierung PB 08/25: Access liefert PP_Aktuell_inkl_Risiko_Wert noch auf alter Preisbasis,
' die Umrechnung auf die aktuelle Preisbasis erfolgt sonst erst im Access-Bericht (siehe
' docs/Datenmodell.md, Muster BKI_aktuell/BKI_alt). Hier fest als Faktor hinterlegt, da die
' Formulare selbst keinen BKI-Bezug haben.
Private Const BKI_AKTUELL As Double = 130.6
Private Const BKI_ALT As Double = 125.2

Public Sub SetupDatenlisteKomplett()
    On Error GoTo ErrHandler

    EnsureSheet "Rohdaten_ARP01"
    EnsureSheet "Rohdaten_UEGARP02"
    EnsureDatenlisteSheet

    Debug.Print "OK: SetupDatenlisteKomplett abgeschlossen"
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in SetupDatenlisteKomplett"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

Private Sub EnsureSheet(sheetName As String)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = sheetName
        ws.Range("A1").Value = "Programmname"
        ws.Range("B1").Value = "Region"
        ws.Range("C1").Value = "TypStandortname"
        ws.Range("D1").Value = "Abrufpaket"
        ws.Range("E1").Value = "PP_Aktuell_inkl_Risiko_Wert"
    End If
    ' Wenn das Blatt bereits mit Access-Abfragespalten befuellt wurde (beliebige Reihenfolge),
    ' bleibt die vorhandene Kopfzeile unangetastet - FindeSpalte sucht die benoetigten Spalten dynamisch.
End Sub

Private Function FindeSpalte(ws As Worksheet, spaltenName As String) As Long
    Dim letzteSpalte As Long
    Dim c As Long
    letzteSpalte = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To letzteSpalte
        If Trim(ws.Cells(1, c).Value) = spaltenName Then
            FindeSpalte = c
            Exit Function
        End If
    Next c
    FindeSpalte = 0
End Function

Private Function SpaltenBuchstabe(spaltenNummer As Long) As String
    SpaltenBuchstabe = Split(ThisWorkbook.Worksheets(1).Cells(1, spaltenNummer).Address(True, False), "$")(0)
End Function

Private Function LokalerWorkbookOrdner() As String
    ' ThisWorkbook.Path liefert bei einer ueber SharePoint/OneDrive im Browser-Kontext
    ' geoeffneten Datei eine https-URL statt eines lokalen Pfads - MkDir/Dir/SaveAs
    ' scheitern dann mit Fehler 52. Fallback: URL-Pfadteil ab "/Documents/" auf den
    ' lokalen OneDrive-Sync-Ordner (Umgebungsvariable OneDriveCommercial/OneDrive) umlegen.
    Dim p As String
    p = ThisWorkbook.Path

    If Left(p, 4) <> "http" Then
        LokalerWorkbookOrdner = p
        Exit Function
    End If

    Dim basis As String
    basis = Environ("OneDriveCommercial")
    If Len(basis) = 0 Then basis = Environ("OneDrive")
    If Len(basis) = 0 Then
        LokalerWorkbookOrdner = ""
        Exit Function
    End If

    Dim marker As String
    Dim pos As Long
    marker = "/Documents/"
    pos = InStr(1, p, marker, vbTextCompare)
    If pos = 0 Then
        LokalerWorkbookOrdner = ""
        Exit Function
    End If

    Dim relativerPfad As String
    relativerPfad = Mid(p, pos + Len(marker))
    relativerPfad = Replace(relativerPfad, "/", Application.PathSeparator)
    relativerPfad = Replace(relativerPfad, "%20", " ")

    Dim kandidat As String
    kandidat = basis & Application.PathSeparator & relativerPfad
    If Len(Dir(kandidat, vbDirectory)) = 0 Then
        LokalerWorkbookOrdner = ""
        Exit Function
    End If

    LokalerWorkbookOrdner = kandidat
End Function

Private Function ExistiertBlatt(sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
    ExistiertBlatt = Not (ws Is Nothing)
End Function

Private Sub EnsureDatenlisteSheet()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Datenliste")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = "Datenliste"
    End If

    ws.Range("A1").Value = "Standort"
    ws.Range("B1").Value = "Abrufpaket"
    ws.Range("C1").Value = "PP_Aktuell_inkl_Risiko_Wert"
    ws.Range("D1").Value = "PP_Valorisiert_PB0825"
    ws.Range("E1").Value = "Zielblatt"
    ws.Range("F1").Value = "Kategoriespalte"
    ws.Range("G1").Value = "Dateiname"
    ws.Range("H1").Value = "Honorar_Hauptleistung"
    ws.Range("I1").Value = "Honorar_Optional"

    ' Alte Zeilen komplett entfernen, bevor neu aufgebaut wird - sonst haengt ein erneuter
    ' Lauf von SetupDatenlisteKomplett immer weitere (teils veraltete) Zeilen an Row 2..letzte an.
    ' H/I (Honorar) werden mitgeleert, da die Zeilenreihenfolge beim Neuaufbau (Dictionary-Iteration)
    ' nicht garantiert stabil ist - ein erneuter ExportAbrufformulare-Lauf befuellt sie wieder.
    Dim letzteAlteZeile As Long
    letzteAlteZeile = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If letzteAlteZeile >= 2 Then
        ws.Range("A2:I" & letzteAlteZeile).ClearContents
    End If

    BuildDatenlisteFormulas ws, "Rohdaten_UEGARP02", "UEGARP-02"
    BuildDatenlisteFormulas ws, "Rohdaten_ARP01", "ARP-01"
End Sub

Private Sub BuildDatenlisteFormulas(zielWs As Worksheet, rohSheetName As String, abrufpaket As String)
    Dim rohWs As Worksheet
    Dim letzteRohZeile As Long
    Dim letzteZielZeile As Long
    Dim standorte As Object
    Dim r As Long
    Dim standort As String
    Dim spalteStandort As Long
    Dim spalteWert As Long
    Dim bstStandort As String
    Dim bstWert As String

    Set rohWs = ThisWorkbook.Worksheets(rohSheetName)

    spalteStandort = FindeSpalte(rohWs, "TypStandortname")
    spalteWert = FindeSpalte(rohWs, "PP_Aktuell_inkl_Risiko_Wert")
    If spalteStandort = 0 Or spalteWert = 0 Then
        Debug.Print "FEHLER in BuildDatenlisteFormulas (" & rohSheetName & "): Spalte 'TypStandortname' oder 'PP_Aktuell_inkl_Risiko_Wert' nicht in Kopfzeile gefunden"
        Exit Sub
    End If
    bstStandort = SpaltenBuchstabe(spalteStandort)
    bstWert = SpaltenBuchstabe(spalteWert)

    letzteRohZeile = rohWs.Cells(rohWs.Rows.Count, spalteStandort).End(xlUp).Row
    If letzteRohZeile < 2 Then Exit Sub

    Set standorte = CreateObject("Scripting.Dictionary")
    For r = 2 To letzteRohZeile
        standort = Trim(rohWs.Cells(r, spalteStandort).Value)
        If Len(standort) > 0 Then
            If Not standorte.Exists(standort) Then standorte.Add standort, True
        End If
    Next r

    Dim key As Variant
    For Each key In standorte.Keys
        letzteZielZeile = zielWs.Cells(zielWs.Rows.Count, "A").End(xlUp).Row + 1
        zielWs.Cells(letzteZielZeile, "A").Value = key
        zielWs.Cells(letzteZielZeile, "B").Value = abrufpaket

        ' SUMPRODUCT statt SUMIF, weil aus Access exportierte Zahlen oft als Text in der Zelle
        ' stehen (linksbuendig) - SUMIF ignoriert Text stillschweigend und liefert dann 0,
        ' was in Spalte D zu einem ungueltigen Zielblattnamen und Fehler 53 beim Copy fuehrt.
        ' IFERROR(VALUE(...),0) faengt leere Zellen/echte Textwerte ab, damit SUMPRODUCT nicht
        ' insgesamt auf #VALUE! kippt.
        zielWs.Cells(letzteZielZeile, "C").FormulaArray = _
            "=SUMPRODUCT((" & rohSheetName & "!$" & bstStandort & "$2:$" & bstStandort & "$" & letzteRohZeile & "=A" & letzteZielZeile & ")*" & _
            "IFERROR(VALUE(" & rohSheetName & "!$" & bstWert & "$2:$" & bstWert & "$" & letzteRohZeile & "),0))"

        ' Valorisierung auf aktuelle Preisbasis PB 08/25 (siehe docs/Datenmodell.md) -
        ' Access liefert PP_Aktuell_inkl_Risiko_Wert noch auf der alten Preisbasis,
        ' die Umrechnung erfolgt sonst erst im Access-Bericht.
        zielWs.Cells(letzteZielZeile, "D").Formula = _
            "=C" & letzteZielZeile & "*" & Replace(CStr(BKI_AKTUELL), ",", ".") & "/" & Replace(CStr(BKI_ALT), ",", ".")

        zielWs.Cells(letzteZielZeile, "E").Formula = _
            "=IF(B" & letzteZielZeile & "=""UEGARP-02"",""" & SHEET_UEGARP & """," & _
            "IF(D" & letzteZielZeile & ">1000000,""" & SHEET_KAT5 & """,""" & SHEET_KAT4 & """))"

        zielWs.Cells(letzteZielZeile, "F").Formula = _
            "=IF(D" & letzteZielZeile & "<=50000,""AC""," & _
            "IF(D" & letzteZielZeile & "<=100000,""AE""," & _
            "IF(D" & letzteZielZeile & "<=500000,""AG""," & _
            "IF(D" & letzteZielZeile & "<=1000000,""AI""," & _
            "IF(D" & letzteZielZeile & "<=5000000,""AK"",""AM"")))))"

        ' Datum als VBA-Literal statt TEXT(TODAY(),"YYYYMMDD") in der Formel:
        ' der Formatstring wird von Excel je nach Gebietsschema unzuverlaessig geparst
        ' (beobachtet: "MM" wurde durch den aktuellen Monat ersetzt statt als Formatcode zu gelten).
        ' Abrufpaket-ID steht jetzt vor "Abrufformular-RV" im Dateinamen.
        zielWs.Cells(letzteZielZeile, "G").Formula = _
            "=""BSNOE_""&B" & letzteZielZeile & "&""_Abrufformular-RV_""&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(A" & letzteZielZeile & _
            ",""/"",""-""),""\"",""-""),"":"",""-"")&""_""&""" & Format(Date, "YYYYMMDD") & """&"".xlsx"""
    Next key
End Sub

Public Sub ExportAbrufformulare()
    On Error GoTo ErrHandler

    Dim aktuellerStandort As String
    Dim aktuelleAktion As String
    aktuelleAktion = "Start"

    Dim lokalerOrdner As String
    lokalerOrdner = LokalerWorkbookOrdner()
    If Len(lokalerOrdner) = 0 Then
        Debug.Print "FEHLER in ExportAbrufformulare: kein lokaler Ordnerpfad ermittelbar (ThisWorkbook.Path=" & ThisWorkbook.Path & ")"
        Debug.Print "  Datei ist evtl. nur als SharePoint/OneDrive-Weblink geoeffnet - lokal synchronisierte Kopie oeffnen (Datei -> In Explorer anzeigen) und erneut versuchen"
        Exit Sub
    End If

    aktuelleAktion = "Datenliste oeffnen"
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Datenliste")

    aktuelleAktion = "letzte Zeile ermitteln"
    Dim letzteZeile As Long
    letzteZeile = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If letzteZeile < 2 Then
        Debug.Print "FEHLER in ExportAbrufformulare: Datenliste ist leer"
        Exit Sub
    End If

    aktuelleAktion = "Zielordner anlegen (" & lokalerOrdner & ")"
    Dim zielPfad As String
    zielPfad = lokalerOrdner & Application.PathSeparator & ZIELORDNER
    If Len(Dir(zielPfad, vbDirectory)) = 0 Then MkDir zielPfad

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Dim r As Long
    Dim anzahl As Long

    For r = 2 To letzteZeile
        aktuellerStandort = ws.Cells(r, "A").Value
        aktuelleAktion = "ExportEineZeile Zeile " & r
        ExportEineZeile ws, r, zielPfad
        anzahl = anzahl + 1
    Next r

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    Debug.Print "OK: ExportAbrufformulare abgeschlossen - " & anzahl & " Dateien erzeugt"
    Exit Sub
ErrHandler:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Debug.Print "FEHLER in ExportAbrufformulare"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
    Debug.Print "  Aktion:          " & aktuelleAktion
    Debug.Print "  Zeile/Standort:  " & aktuellerStandort
End Sub

Private Sub ExportEineZeile(datenWs As Worksheet, zeile As Long, zielPfad As String)
    On Error GoTo ErrHandler
    Dim aktion As String
    Dim standort As String
    Dim zielblatt As String
    Dim katSpalte As String
    Dim dateiname As String
    Dim wert As Double

    Dim abrufpaket As String
    aktion = "Werte aus Datenliste lesen"
    standort = datenWs.Cells(zeile, "A").Value
    abrufpaket = datenWs.Cells(zeile, "B").Value
    wert = datenWs.Cells(zeile, "D").Value ' valorisierter Wert (PB0825), nicht die Access-Rohsumme
    zielblatt = datenWs.Cells(zeile, "E").Value
    katSpalte = datenWs.Cells(zeile, "F").Value
    dateiname = datenWs.Cells(zeile, "G").Value

    If Not ExistiertBlatt(zielblatt) Then
        Err.Raise 53, , "Zielblatt '" & zielblatt & "' existiert nicht (Datenliste!E" & zeile & ", Standort '" & standort & "')"
    End If
    If Len(Trim(dateiname)) = 0 Then
        Err.Raise 53, , "Dateiname ist leer (Datenliste!F" & zeile & ", Standort '" & standort & "')"
    End If

    aktion = "Blatt '" & zielblatt & "' kopieren"
    ThisWorkbook.Worksheets(zielblatt).Copy
    Dim neueMappe As Workbook
    Set neueMappe = ActiveWorkbook
    Dim zielWs As Worksheet
    Set zielWs = neueMappe.Worksheets(1)

    aktion = "Blattschutz aufheben"
    zielWs.Unprotect

    Dim spalten As Variant
    spalten = Array("AC", "AE", "AG", "AI", "AK", "AM")

    aktion = "Baukosten-Zellen befuellen"
    Dim i As Long
    For i = LBound(spalten) To UBound(spalten)
        If abrufpaket = "UEGARP-02" Then
            ' Bei UEGARP-02 werden keine Baukosten automatisch eingetragen -
            ' nur der Standortname wird gesetzt.
            zielWs.Range(spalten(i) & "11").Value = 0
        ElseIf spalten(i) = katSpalte Then
            zielWs.Range(spalten(i) & "11").Value = wert
        Else
            zielWs.Range(spalten(i) & "11").Value = 0
        End If
    Next i

    zielWs.Range("AC12").Value = standort

    aktion = "Honorar auslesen und in Datenliste zurueckschreiben"
    ' AG16/AG17 (Honorar Hauptleistung / optionale Leistung) berechnen sich per Formel
    ' automatisch aus den soeben gesetzten Baukosten. Ohne explizites Calculate liest
    ' Value hier teils noch den alten (leeren) Formelstand der frischen Blattkopie aus.
    zielWs.Calculate
    datenWs.Cells(zeile, "H").Value = zielWs.Range("AG16").Value
    datenWs.Cells(zeile, "I").Value = zielWs.Range("AG17").Value

    aktion = "Blattschutz aktivieren"
    zielWs.Cells.Locked = True
    zielWs.Range("AQ22:AQ30").Locked = False
    zielWs.Protect

    aktion = "SaveAs nach '" & zielPfad & Application.PathSeparator & dateiname & "'"
    neueMappe.SaveAs Filename:=zielPfad & Application.PathSeparator & dateiname, _
        FileFormat:=xlOpenXMLWorkbook
    neueMappe.Close SaveChanges:=False
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in ExportEineZeile"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Aktion:          " & aktion
    Debug.Print "  Zeile/Standort:  " & zeile & " / " & standort
    Debug.Print "  Zielblatt:       " & zielblatt
    Debug.Print "  Dateiname:       " & dateiname
    Err.Raise Err.Number, "ExportEineZeile", Err.Description
End Sub
