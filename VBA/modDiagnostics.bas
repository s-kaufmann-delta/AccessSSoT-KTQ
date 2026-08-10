Attribute VB_Name = "modDiagnostics"
Option Compare Database
Option Explicit

Private Const REPO_PATH As String = "C:\Users\s.kaufmann\OneDrive - Delta Group\91_Prototypen\12_AccessSSoT-KTQ\"
Private Const DIAG_PATH As String = "C:\Users\s.kaufmann\OneDrive - Delta Group\91_Prototypen\12_AccessSSoT-KTQ\Diagnose\"

' HINWEIS: Die jeweils AKTUELL interessierende Diagnose steht bewusst als erste
' Prozedur im Modul - F5 im VBA-Editor startet immer die Prozedur, in der der
' Cursor steht, bei Cursor am Modulanfang also diese hier.

Public Sub ExportModulDublettenDiag()
    ' Findet Prozedurnamen, die in mehr als einem Modul Public sind - genau das
    ' loest beim Kompilieren "Mehrdeutiger Name" aus, und Access meldet den
    ' Fehler an einer beliebigen Fundstelle, meist in einem Formularmodul, das
    ' nichts damit zu tun hat.
    ' Listet zusaetzlich alle Module mit Zeilenzahl und den Prozeduren, damit
    ' unbenannte Reste wie Modul3/4/5 einen erkennbaren Inhalt bekommen.
    ' Ausgabe -> Diagnose\diag_modul_dubletten.txt
    On Error GoTo ErrHandler

    Dim comp As Object
    Dim md As Object
    Dim fso As Object
    Dim ts As Object
    Dim outPath As String
    Dim namen As Object          ' Scripting.Dictionary: Prozedur -> Modulliste
    Dim schluessel As Variant
    Dim i As Long
    Dim zeile As String
    Dim proc As String
    Dim anzDub As Long

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(DIAG_PATH) Then fso.CreateFolder DIAG_PATH
    outPath = DIAG_PATH & "diag_modul_dubletten.txt"
    Set ts = fso.CreateTextFile(outPath, True, False)
    Set namen = CreateObject("Scripting.Dictionary")
    namen.CompareMode = 1        ' TextCompare - VBA-Namen sind nicht case-sensitiv

    ts.WriteLine "=== Modulinventur und Public-Dubletten ==="
    ts.WriteLine "Datum: " & Now()
    ts.WriteLine ""

    ' --- Durchlauf 1: alle Module auflisten und Public-Prozeduren sammeln ----
    For Each comp In Application.VBE.ActiveVBProject.VBComponents
        Set md = comp.CodeModule
        ts.WriteLine "--- " & comp.name & "  (Typ " & comp.Type & ", " & _
                     md.CountOfLines & " Zeilen, " & _
                     md.CountOfDeclarationLines & " Deklarationszeilen)"

        For i = 1 To md.CountOfLines
            zeile = Trim$(md.Lines(i, 1))
            proc = ProcNameAusZeile(zeile)
            If Len(proc) > 0 Then
                ts.WriteLine "      " & zeile
                ' Nur Public zaehlt - Private kollidiert modulweit nicht.
                If Left$(zeile, 8) <> "Private " Then
                    If namen.Exists(proc) Then
                        namen(proc) = namen(proc) & ", " & comp.name
                    Else
                        namen(proc) = comp.name
                    End If
                End If
            End If
        Next i
        ts.WriteLine ""
    Next comp

    ' --- Durchlauf 2: nur die Kollisionen -----------------------------------
    ts.WriteLine "=== PUBLIC-DUBLETTEN (Ursache 'Mehrdeutiger Name') ==="
    For Each schluessel In namen.Keys
        If InStr(1, namen(schluessel), ",") > 0 Then
            ts.WriteLine "  " & schluessel & "  ->  " & namen(schluessel)
            Debug.Print "  DUBLETTE: " & schluessel & "  ->  " & namen(schluessel)
            anzDub = anzDub + 1
        End If
    Next schluessel

    If anzDub = 0 Then
        ts.WriteLine "  keine - das Projekt sollte fehlerfrei kompilieren"
        Debug.Print "  Keine Public-Dubletten gefunden."
    End If

    ts.Close
    Debug.Print "OK: ExportModulDublettenDiag - " & anzDub & " Dublette(n), Datei: " & outPath
    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in ExportModulDublettenDiag"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
    If Err.Number = 1004 Then
        Debug.Print "  Hinweis: Im Trust Center 'Zugriff auf das " & _
                    "VBA-Projektobjektmodell vertrauen' aktivieren."
    End If
    On Error Resume Next
    If Not ts Is Nothing Then ts.Close
End Sub

Private Function ProcNameAusZeile(zeile As String) As String
    ' Liefert den Prozedurnamen, wenn die Zeile eine Sub/Function/Property-
    ' Deklaration ist, sonst "". Fortsetzungs- und Kommentarzeilen fallen durch.
    Dim s As String
    Dim p As Long

    s = zeile
    If Left$(s, 1) = "'" Then Exit Function

    If Left$(s, 8) = "Private " Then
        s = Mid$(s, 9)
    ElseIf Left$(s, 7) = "Public " Then
        s = Mid$(s, 8)
    ElseIf Left$(s, 7) = "Friend " Then
        s = Mid$(s, 8)
    End If
    If Left$(s, 7) = "Static " Then s = Mid$(s, 8)

    If Left$(s, 4) = "Sub " Then
        s = Mid$(s, 5)
    ElseIf Left$(s, 9) = "Function " Then
        s = Mid$(s, 10)
    ElseIf Left$(s, 13) = "Property Get " Then
        s = Mid$(s, 14)
    ElseIf Left$(s, 13) = "Property Let " Then
        s = Mid$(s, 14)
    ElseIf Left$(s, 13) = "Property Set " Then
        s = Mid$(s, 14)
    Else
        Exit Function
    End If

    p = InStr(s, "(")
    If p > 1 Then
        ProcNameAusZeile = Trim$(Left$(s, p - 1))
    Else
        ProcNameAusZeile = Trim$(s)
    End If
End Function

Public Sub ExportFelderStatus2Diag()
    ' Inventur von 01a_MassnahmenlisteStatus2: Feldnamen, Typen, Laengen,
    ' Pflichtfelder und Indizes. Zweck: nachweisen, dass
    ' modSetupStatus2.SetupStatus2Komplett wirklich gegriffen hat - die
    ' ALTER-TABLE-Schritte melden Fehler nur in den Direktbereich.
    ' Ausgabe -> Diagnose\diag_felder_status2.txt
    On Error GoTo ErrHandler

    Const TABELLE As String = "01a_MassnahmenlisteStatus2"

    Dim db As DAO.Database
    Dim td As DAO.TableDef
    Dim fld As DAO.Field
    Dim ix As DAO.Index
    Dim fso As Object
    Dim ts As Object
    Dim outPath As String
    Dim gesamt As Long
    Dim gefuellt As Long

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(DIAG_PATH) Then fso.CreateFolder DIAG_PATH
    outPath = DIAG_PATH & "diag_felder_status2.txt"
    Set ts = fso.CreateTextFile(outPath, True, False)

    Set db = CurrentDb()
    Set td = db.TableDefs(TABELLE)

    ts.WriteLine "=== Feldinventur " & TABELLE & " ==="
    ts.WriteLine "Datum: " & Now()
    ts.WriteLine ""
    ts.WriteLine "Erwartet nach dem Setup: 10 Felder."
    ts.WriteLine "Typcodes: 4=Long  5=Currency  7=Double  10=Text  12=LongText/Memo"
    ts.WriteLine "'gefuellt' zeigt, in wie vielen Datensaetzen ein Wert steht."
    ts.WriteLine ""

    gesamt = DCount("*", "[" & TABELLE & "]")
    ts.WriteLine "Anzahl Felder:  " & td.Fields.count
    ts.WriteLine "Datensaetze:    " & gesamt
    ts.WriteLine ""

    For Each fld In td.Fields
        ts.WriteLine ">" & fld.Name & "<"
        ts.WriteLine "    Typ: " & fld.Type & "   Size: " & fld.Size & _
                     "   Required: " & fld.Required

        gefuellt = -1
        On Error Resume Next
        gefuellt = DCount("*", "[" & TABELLE & "]", "[" & fld.Name & "] Is Not Null")
        If Err.Number <> 0 Then Err.Clear
        On Error GoTo ErrHandler
        If gefuellt >= 0 Then
            ts.WriteLine "    gefuellt: " & gefuellt & " von " & gesamt
        Else
            ts.WriteLine "    gefuellt: nicht ermittelbar"
        End If
    Next fld

    ts.WriteLine ""
    ts.WriteLine "--- Indizes ---"
    For Each ix In td.Indexes
        ts.WriteLine ">" & ix.Name & "<  Felder=" & ix.Fields & _
                     "  Primary=" & ix.Primary & "  Unique=" & ix.Unique
    Next ix

    ts.WriteLine ""
    ts.WriteLine "--- Waisenpruefung (muss 0 sein) ---"
    On Error Resume Next
    ts.WriteLine "Positionen ohne gueltige Massnahme: " & _
        DCount("*", "[" & TABELLE & "] AS z LEFT JOIN [01_Ma" & Chr(223) & "nahmenliste] AS m " & _
               "ON z.Massnahme_ID = m.ID", "m.ID Is Null")
    If Err.Number <> 0 Then
        ts.WriteLine "  nicht ermittelbar (" & Err.Number & " " & Err.Description & ")"
        Err.Clear
    End If
    On Error GoTo ErrHandler

    ts.Close
    Debug.Print "OK: ExportFelderStatus2Diag -> " & outPath
    MsgBox "Diagnose gespeichert: " & outPath, vbInformation
    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in ExportFelderStatus2Diag"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
    If Not ts Is Nothing Then ts.Close
End Sub

Public Sub ExportTabellenfelderDiag()
    ' Listet ALLE Feldnamen von 01_Massnahmenliste zeichengenau auf.
    ' Zweck: klaeren, wie ein Feld wirklich heisst, wenn Access beim Oeffnen
    ' einer Abfrage nach einem Parameterwert fragt (= Feldname existiert nicht).
    ' Ausgabe -> Diagnose\diag_felder_massnahmenliste.txt
    On Error GoTo ErrHandler

    Dim db As DAO.Database
    Dim td As DAO.TableDef
    Dim fld As DAO.Field
    Dim fso As Object
    Dim ts As Object
    Dim outPath As String
    Dim tabelle As String
    Dim i As Long
    Dim ch As String
    Dim codes As String
    Dim gesamt As Long
    Dim gefuellt As Long

    tabelle = "01_Ma" & Chr(223) & "nahmenliste"

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(DIAG_PATH) Then fso.CreateFolder DIAG_PATH
    outPath = DIAG_PATH & "diag_felder_massnahmenliste.txt"
    Set ts = fso.CreateTextFile(outPath, True, False)

    Set db = CurrentDb()
    Set td = db.TableDefs(tabelle)

    ts.WriteLine "=== Feldnamen " & tabelle & " ==="
    ts.WriteLine "Datum: " & Now()
    ts.WriteLine "Anzahl Felder: " & td.Fields.count
    ts.WriteLine ""
    ts.WriteLine "Name wird in > < eingefasst, damit fuehrende/haengende"
    ts.WriteLine "Leerzeichen sichtbar werden. Bei Sonderzeichen folgen die"
    ts.WriteLine "Zeichencodes, damit Umlaut vs. ae unterscheidbar ist."
    ts.WriteLine "'gefuellt' zeigt, in wie vielen Datensaetzen ueberhaupt ein"
    ts.WriteLine "Wert steht - 0 bedeutet: Feld existiert, ist aber leer."
    ts.WriteLine ""

    gesamt = DCount("*", "[" & tabelle & "]")
    ts.WriteLine "Datensaetze in der Tabelle: " & gesamt
    ts.WriteLine ""

    For Each fld In td.Fields
        ts.WriteLine ">" & fld.Name & "<"
        ts.WriteLine "    Typ: " & fld.Type & "   Size: " & fld.Size

        codes = ""
        For i = 1 To Len(fld.Name)
            ch = Mid(fld.Name, i, 1)
            If Asc(ch) > 127 Or ch = " " Then
                codes = codes & "  Pos " & i & ": '" & ch & "' = Chr(" & Asc(ch) & ")"
            End If
        Next i
        If Len(codes) > 0 Then ts.WriteLine "    Sonderzeichen:" & codes

        gefuellt = -1
        On Error Resume Next
        gefuellt = DCount("*", "[" & tabelle & "]", "[" & fld.Name & "] Is Not Null")
        If Err.Number <> 0 Then Err.Clear
        On Error GoTo ErrHandler
        If gefuellt >= 0 Then
            ts.WriteLine "    gefuellt: " & gefuellt & " von " & gesamt
        Else
            ts.WriteLine "    gefuellt: nicht ermittelbar"
        End If
    Next fld

    ts.Close
    Debug.Print "OK: ExportTabellenfelderDiag -> " & outPath
    MsgBox "Diagnose gespeichert: " & outPath, vbInformation
    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in ExportTabellenfelderDiag"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
    If Not ts Is Nothing Then ts.Close
End Sub

Public Sub ExportFeldDienstleistungDiag()
    ' Prueft Feld 'Dienstleistung' in 01_Massnahmenliste:
    ' existiert es, welche Nachschlage-Eigenschaften hat es, wie viele
    ' Datensaetze sind gefuellt. Ausgabe -> Diagnose\diag_dienstleistung.txt
    On Error GoTo ErrHandler

    Const FELD As String = "Dienstleistung"
    Dim TABELLE As String
    Dim db As DAO.Database
    Dim td As DAO.TableDef
    Dim fld As DAO.Field
    Dim rs As DAO.Recordset
    Dim fso As Object
    Dim ts As Object
    Dim outPath As String
    Dim gefunden As Boolean
    Dim f As DAO.Field

    TABELLE = "01_Ma" & Chr(223) & "nahmenliste"   ' 01_Massnahmenliste mit scharfem S

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(DIAG_PATH) Then fso.CreateFolder DIAG_PATH
    outPath = DIAG_PATH & "diag_dienstleistung.txt"
    Set ts = fso.CreateTextFile(outPath, True, False)

    ts.WriteLine "=== Diagnose Feld " & FELD & " ==="
    ts.WriteLine "Tabelle: " & TABELLE
    ts.WriteLine "Datum:   " & Now()
    ts.WriteLine ""

    Set db = CurrentDb()
    Set td = db.TableDefs(TABELLE)

    ' --- 1) Existiert das Feld ueberhaupt? -----------------------------------
    For Each f In td.Fields
        If StrComp(f.Name, FELD, vbTextCompare) = 0 Then gefunden = True
    Next f

    ts.WriteLine "1) Feld vorhanden: " & gefunden
    If Not gefunden Then
        ts.WriteLine "   -> ALTER TABLE noch nicht ausgefuehrt. Abbruch."
        ts.Close
        Debug.Print "OK: Diagnose gespeichert -> " & outPath
        MsgBox "Feld '" & FELD & "' existiert nicht in " & TABELLE, vbExclamation
        Exit Sub
    End If

    Set fld = td.Fields(FELD)
    ts.WriteLine "   Typ:  " & fld.Type & " (10 = dbText / kurzer Text)"
    ts.WriteLine "   Size: " & fld.Size
    ts.WriteLine ""

    ' --- 2) Nachschlage-Eigenschaften (Auswahlliste) -------------------------
    ts.WriteLine "2) Nachschlage-Eigenschaften:"
    ts.WriteLine "   Description:    " & PropOrMissing(fld, "Description")
    ts.WriteLine "   DisplayControl: " & PropOrMissing(fld, "DisplayControl") & _
                 "   (109 = Textfeld, 111 = Kombinationsfeld)"
    ts.WriteLine "   RowSourceType:  " & PropOrMissing(fld, "RowSourceType")
    ts.WriteLine "   RowSource:      " & PropOrMissing(fld, "RowSource")
    ts.WriteLine "   LimitToList:    " & PropOrMissing(fld, "LimitToList")
    ts.WriteLine ""

    ' --- 3) Wie viele Datensaetze sind gefuellt? -----------------------------
    ts.WriteLine "3) Datenbestand:"
    ts.WriteLine "   Datensaetze gesamt: " & _
        DCount("*", "[" & TABELLE & "]")
    ts.WriteLine "   davon leer (Null):  " & _
        DCount("*", "[" & TABELLE & "]", "[" & FELD & "] Is Null")
    ts.WriteLine "   davon gefuellt:     " & _
        DCount("*", "[" & TABELLE & "]", "[" & FELD & "] Is Not Null And [" & FELD & "]<>''")
    ts.WriteLine ""

    ' --- 4) Welche Werte kommen tatsaechlich vor? ---------------------------
    ts.WriteLine "4) Vorkommende Werte:"
    Set rs = db.OpenRecordset( _
        "SELECT [" & FELD & "] AS Wert, Count(*) AS Anzahl FROM [" & TABELLE & "] " & _
        "GROUP BY [" & FELD & "] ORDER BY Count(*) DESC")
    Do While Not rs.EOF
        ts.WriteLine "   " & Nz(rs!Wert, "<leer/Null>") & "  ->  " & rs!Anzahl
        rs.MoveNext
    Loop
    rs.Close

    ts.Close
    Debug.Print "OK: ExportFeldDienstleistungDiag -> " & outPath
    MsgBox "Diagnose gespeichert: " & outPath
    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in ExportFeldDienstleistungDiag"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
    If Not ts Is Nothing Then ts.Close
End Sub

Public Sub ExportFormControlDiag()
    ' Schreibt Eigenschaften aller Kombinationsfelder des Eingabeformulars
    ' in DIAG_PATH & "diag_formcontrols.txt"
    On Error GoTo ErrHandler

    Dim frm As Form
    Dim ctl As Control
    Dim fso As Object
    Dim ts  As Object
    Dim outPath As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(DIAG_PATH) Then fso.CreateFolder DIAG_PATH

    outPath = DIAG_PATH & "diag_formcontrols.txt"
    Set ts = fso.CreateTextFile(outPath, True, False)

    DoCmd.OpenForm "Eingabe ANG_VV_ATS_RG_RGDB_ANW", acNormal, , , , acHidden
    Set frm = Forms("Eingabe ANG_VV_ATS_RG_RGDB_ANW")

    ts.WriteLine "=== Combo-Box Diagnose ==="
    ts.WriteLine "Formular: " & frm.Name
    ts.WriteLine "Datum: " & Now()
    ts.WriteLine ""

    For Each ctl In frm.Controls
        If ctl.ControlType = acComboBox Then
            ts.WriteLine "--- " & ctl.Name & " ---"
            ts.WriteLine "  RowSource:      " & ctl.RowSource
            ts.WriteLine "  ColumnCount:    " & ctl.ColumnCount
            ts.WriteLine "  ColumnWidths:   " & ctl.ColumnWidths
            ts.WriteLine "  BoundColumn:    " & ctl.BoundColumn
            ts.WriteLine "  LimitToList:    " & ctl.LimitToList
            ts.WriteLine ""
        End If
    Next ctl

    DoCmd.Close acForm, "Eingabe ANG_VV_ATS_RG_RGDB_ANW", acSaveNo
    ts.Close
    Debug.Print "OK: Diagnose gespeichert -> " & outPath
    MsgBox "Diagnose gespeichert: " & outPath
    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in ExportFormControlDiag"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
    If Not ts Is Nothing Then ts.Close
End Sub

Private Function PropOrMissing(fld As DAO.Field, sName As String) As String
    On Error GoTo Fehlt
    PropOrMissing = CStr(fld.Properties(sName))
    Exit Function
Fehlt:
    PropOrMissing = "<Eigenschaft nicht gesetzt>"
End Function
