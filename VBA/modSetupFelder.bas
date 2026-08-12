Attribute VB_Name = "modSetupFelder"
Option Compare Database
Option Explicit

' ==============================================================================
'  Einmalige Setup-Routinen fuer neue Felder und Abfragen.
'  Alle Prozeduren sind wiederholbar (idempotent): was schon existiert,
'  wird uebersprungen bzw. aktualisiert.
'  Modul ist absichtlich rein ASCII - Umlaute per Chr() (siehe Uml()).
' ==============================================================================

Private Const REPO_PATH As String = "C:\Users\s.kaufmann\OneDrive - Delta Group\91_Prototypen\12_AccessSSoT-KTQ\"

' --- HAUPTEINSTIEG ------------------------------------------------------------

Public Sub SetupDienstleistungKomplett()
    ' Fuehrt alle drei Schritte aus: Feld anlegen, Auswahlliste setzen, Abfrage erzeugen.
    On Error GoTo ErrHandler

    SetupFeldDienstleistung
    CreateAbfrageRVAbruf

    Debug.Print "OK: SetupDienstleistungKomplett abgeschlossen"
    MsgBox "Setup abgeschlossen. Details im Direktbereich (Strg+G).", vbInformation
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in SetupDienstleistungKomplett"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

' --- SCHRITT 1 + 2: Feld 'Dienstleistung' -------------------------------------

Public Sub SetupFeldDienstleistung()
    ' Legt das Feld 01_Massnahmenliste.Dienstleistung an (falls nicht vorhanden)
    ' und setzt Beschreibung + Auswahlliste ("OEBA+"; "Andere").
    On Error GoTo ErrHandler

    Const FELD As String = "Dienstleistung"
    Dim db As DAO.Database
    Dim td As DAO.TableDef
    Dim fld As DAO.Field
    Dim f As DAO.Field
    Dim tabelle As String
    Dim gefunden As Boolean
    Dim sDesc As String
    Dim sListe As String

    tabelle = "01_Ma" & Uml("ss") & "nahmenliste"

    Set db = CurrentDb()
    Set td = db.TableDefs(tabelle)

    For Each f In td.Fields
        If StrComp(f.Name, FELD, vbTextCompare) = 0 Then gefunden = True
    Next f

    If Not gefunden Then
        db.Execute "ALTER TABLE [" & tabelle & "] ADD COLUMN [" & FELD & "] TEXT(255);", dbFailOnError
        db.TableDefs.Refresh
        Set td = db.TableDefs(tabelle)
        Debug.Print "  Feld angelegt: " & tabelle & "." & FELD
    Else
        Debug.Print "  Feld war schon vorhanden: " & tabelle & "." & FELD
    End If

    Set fld = td.Fields(FELD)

    sDesc = "Wenn hier ein Wert gesetzt ist, dann ist zuordenbar, ob die Ma" & Uml("ss") & _
            "nahme eine Dienstleistung ist oder eine Bauma" & Uml("ss") & "nahme. BSP: BS-Konzepte"
    sListe = """" & Uml("Oe") & "BA+"";""Andere"""

    SetFieldProp fld, "Description", dbText, sDesc
    SetFieldProp fld, "DisplayControl", dbInteger, acComboBox
    SetFieldProp fld, "RowSourceType", dbText, "Value List"
    SetFieldProp fld, "RowSource", dbText, sListe
    SetFieldProp fld, "LimitToList", dbBoolean, True

    Debug.Print "OK: SetupFeldDienstleistung abgeschlossen (RowSource: " & sListe & ")"
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in SetupFeldDienstleistung"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

' --- SCHRITT 3: Abfrage 'RV-Abruf Grundlagendarstellung' ----------------------

Public Sub CreateAbfrageRVAbruf()
    ' Liest die RV-Abruf-Abfragen aus Abfragen\Berichte\*.txt und erzeugt bzw.
    ' aktualisiert sie in Access. Reihenfolge ist wichtig: die gefilterte
    ' Variante baut auf der Basisabfrage auf, also muss diese zuerst existieren.
    On Error GoTo ErrHandler

    ' Vorbedingung: die Basisabfrage joint seit "Massnahmen Status 2" auf
    ' Status2_Massnahme_Summe. Fehlt die, scheitert der Import mit Fehler 3078
    ' und die alte SQL bliebe in Access stehen - deshalb hier abbrechen statt
    ' halb importieren.
    If Not QueryExists("Status2_Massnahme_Summe") Then
        Debug.Print "ABBRUCH in CreateAbfrageRVAbruf: Abfrage 'Status2_Massnahme_Summe' fehlt."
        Debug.Print "  Die Basisabfrage RV-Abruf joint darauf."
        Debug.Print "  Zuerst modSetupStatus2.SetupStatus2Komplett ausfuehren -"
        Debug.Print "  das legt Tabelle und Abfrage an und importiert die RV-Abruf-Abfragen mit."
        Exit Sub
    End If

    ImportQueryFromFile "RV-Abruf Grundlagendarstellung"
    ImportQueryFromFile "RV-Abruf Grundlagendarstellung - nur Bauma" & Uml("ss") & "nahmen"
    ImportQueryFromFile "ARP-01 - RV-Abruf Grundlagendarstellung"
    ImportQueryFromFile "UEGARP-02 - RV-Abruf Grundlagendarstellung"

    Debug.Print "OK: CreateAbfrageRVAbruf abgeschlossen"
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in CreateAbfrageRVAbruf"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

Private Sub ImportQueryFromFile(sQName As String)
    ' Liest Abfragen\Berichte\<sQName>.txt und legt die Abfrage an bzw. ueberschreibt sie.
    ' Nur fuer Abfragen im Unterordner Berichte\ - modGitSync.ImportQueries
    ' durchsucht ausschliesslich Abfragen\ selbst und erfasst diese Dateien nicht.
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
    Debug.Print "FEHLER in ImportQueryFromFile (" & sQName & ")"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
    If iFile > 0 Then Close #iFile
End Sub

' --- HILFSFUNKTIONEN ----------------------------------------------------------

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

Private Function QueryExists(sName As String) As Boolean
    On Error Resume Next
    Dim qd As DAO.QueryDef
    Set qd = CurrentDb().QueryDefs(sName)
    QueryExists = (Err.Number = 0)
    Err.Clear
End Function

Private Function Uml(sKuerzel As String) As String
    ' Liefert Umlaute als Zeichencode, damit dieses Modul reines ASCII bleibt.
    Select Case sKuerzel
        Case "ss": Uml = Chr(223)   ' scharfes S
        Case "Oe": Uml = Chr(214)   ' O-Umlaut gross
        Case "oe": Uml = Chr(246)   ' o-Umlaut klein
        Case "ae": Uml = Chr(228)   ' a-Umlaut klein
        Case "ue": Uml = Chr(252)   ' u-Umlaut klein
        Case Else: Uml = ""
    End Select
End Function
