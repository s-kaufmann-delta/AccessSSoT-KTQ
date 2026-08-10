Option Compare Database
Option Explicit

' ==============================================================================
'  Hauptformular: Positionen (Status 2) zu einer Maßnahme erfassen.
'
'  Ungebundenes Formular. Die drei Kombis sind reine Auswahl; das Unterformular
'  sfrmStatus2 hängt per LinkMasterFields an cboMassnahme und füllt dadurch
'  Massnahme_ID in neuen Zeilen automatisch.
'
'  Die Summenfelder werden per VBA befüllt, NICHT über ControlSource:
'  "=DSum(...)" ergibt bei leerer Maßnahmenauswahl das Kriterium
'  "Massnahme_ID=" und damit Jet-Fehler 3075, sichtbar als #Fehler.
'  Ein Fuß im Unterformular ist ebenfalls keine Option - in Datenblattansicht
'  zeichnet Access ausschließlich den Detailbereich.
'
'  Die RowSource-Bausteine liegen in modSetupStatus2 (SqlRegionen,
'  SqlStandorte, SqlMassnahmen), damit Setup und Laufzeit dieselbe Definition
'  verwenden.
' ==============================================================================

Private Const T_S2 As String = "[01a_MassnahmenlisteStatus2]"

Private Sub Form_Load()
    On Error GoTo ErrHandler

    Me!cboStandort.RowSource = SqlStandorte("")
    Me!cboMassnahme.RowSource = SqlMassnahmen("")
    SummenAktualisieren
    UnterformularFreigeben
    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in frm_Massnahmen_Status2.Form_Load"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

Private Sub cboRegion_AfterUpdate()
    ' Nachgelagerte Kombis erst leeren, dann neu füllen: ein Restwert, der in
    ' der neuen Liste nicht mehr vorkommt, wird ohne Fehlermeldung leer
    ' angezeigt und verwirrt.
    On Error GoTo ErrHandler

    Me!cboStandort = Null
    Me!cboMassnahme = Null
    Me!cboStandort.RowSource = SqlStandorte(Trim(Nz(Me!cboRegion, "")))
    Me!cboMassnahme.RowSource = SqlMassnahmen("")
    Me!sfrmStatus2.Form.Requery
    SummenAktualisieren
    UnterformularFreigeben
    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in frm_Massnahmen_Status2.cboRegion_AfterUpdate"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

Private Sub cboStandort_AfterUpdate()
    On Error GoTo ErrHandler

    Me!cboMassnahme = Null
    Me!cboMassnahme.RowSource = SqlMassnahmen(Trim(Nz(Me!cboStandort, "")))
    Me!sfrmStatus2.Form.Requery
    SummenAktualisieren
    UnterformularFreigeben
    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in frm_Massnahmen_Status2.cboStandort_AfterUpdate"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

Private Sub cboMassnahme_AfterUpdate()
    ' Requery ist nötig, weil die Verknüpfung nur bei einer Benutzerauswahl
    ' automatisch nachzieht - ein per Code gesetzter Wert löst sie nicht aus.
    On Error GoTo ErrHandler

    Me!sfrmStatus2.Form.Requery
    SummenAktualisieren
    UnterformularFreigeben
    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in frm_Massnahmen_Status2.cboMassnahme_AfterUpdate"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

Public Sub SummenAktualisieren()
    ' Public, weil das Unterformular sie nach jeder Eingabe und nach jedem
    ' Löschen über Me.Parent aufruft.
    On Error GoTo ErrHandler

    Dim lID As Long
    Dim dSchaetzung As Double
    Dim dSumme As Double

    If IsNull(Me!cboMassnahme) Then
        Me!txtSchaetzung = Null
        Me!txtSummePositionen = Null
        Me!txtAbweichung = Null
        Exit Sub
    End If

    lID = CLng(Me!cboMassnahme)

    dSchaetzung = Nz(DLookup("[Maßnahme_PP-BD6]", "01_Maßnahmenliste", "ID=" & lID), 0)

    ' Nz() innen ist nicht Kosmetik: ohne es macht eine Zeile mit leerer Menge
    ' den ganzen Ausdruck zu Null und verschluckt auch ihre Nebenkosten.
    ' Das Kriterium enthält nur eine Long-ID, deshalb greift das Dezimalkomma-
    ' Problem hier nicht (CStr(1,5) würde Jet als Argumenttrenner lesen).
    dSumme = Nz(DSum("Nz([Menge],0)*Nz([PB01_24_EHP],0)+Nz([PB01_24_Nebenkosten],0)", _
                     T_S2, "Massnahme_ID=" & lID), 0)

    Me!txtSchaetzung = dSchaetzung
    Me!txtSummePositionen = dSumme

    If dSchaetzung = 0 Then
        Me!txtAbweichung = Null          ' keine Division durch 0
    Else
        Me!txtAbweichung = dSumme / dSchaetzung - 1
    End If

    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in frm_Massnahmen_Status2.SummenAktualisieren"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

Private Sub UnterformularFreigeben()
    ' Solange keine Maßnahme gewählt ist, keine Eingabe zulassen. Sonst
    ' entstehen Zeilen mit leerer Massnahme_ID, die sofort aus der Ansicht
    ' verschwinden - stille Datenmüll-Erzeugung. Die eigentliche Bremse ist
    ' Required=True auf dem Feld; das hier verhindert nur, dass der Nutzer
    ' die Systemmeldung überhaupt zu sehen bekommt.
    On Error Resume Next

    Dim bOK As Boolean
    bOK = Not IsNull(Me!cboMassnahme)

    With Me!sfrmStatus2.Form
        .AllowAdditions = bOK
        .AllowEdits = bOK
        .AllowDeletions = bOK
    End With

    Err.Clear
End Sub
