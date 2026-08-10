Option Compare Database
Option Explicit

' ==============================================================================
'  Unterformular: Positionen einer Maßnahme (01a_MassnahmenlisteStatus2).
'
'  Fachliche Regel: die Positionen ERSETZEN die Schätzung Maßnahme_PP-BD6
'  ihrer Maßnahme, sie treten nicht dazu. Deshalb ist eine Position ohne
'  Massnahme_ID wertlos und wird hier hart abgewiesen.
'
'  Einbindung: als Unterformular in frm_Massnahmen_Status2,
'  Verknüpfen von = cboMassnahme / nach = Massnahme_ID.
'
'  PP und Positionssumme sind ungebundene Steuerelemente, keine Tabellenfelder -
'  berechnete Tabellenfelder werden von modGitSync nicht versioniert.
' ==============================================================================

Private Const T_S2 As String = "[01a_MassnahmenlisteStatus2]"

Private Sub Form_BeforeInsert(Cancel As Integer)
    ' Massnahme_ID nachziehen, falls die Verknüpfung sie nicht gesetzt hat.
    ' Das passiert, wenn cboMassnahme per Code gesetzt wurde: dann feuert kein
    ' AfterUpdate und Access baut die Verknüpfung nicht neu auf.
    On Error Resume Next
    If IsNull(Me!Massnahme_ID) Then Me!Massnahme_ID = Me.Parent!cboMassnahme
    Err.Clear
End Sub

Private Sub Form_BeforeUpdate(Cancel As Integer)
    ' Zwei Prüfungen: Zuordnung vorhanden, Positionsnummer je Maßnahme eindeutig.
    On Error GoTo ErrHandler

    Dim sPos As String
    Dim sKrit As String

    ' --- 1) Ohne Maßnahme ist die Position wertlos ---------------------------
    ' Referentielle Integrität schützt hier NICHT: eine Beziehung erlaubt
    ' Null-Fremdschlüssel, sie verbietet nur nicht existierende Werte.
    If IsNull(Me!Massnahme_ID) Then
        MsgBox "Bitte oben zuerst eine Maßnahme auswählen." & vbCrLf & vbCrLf & _
               "Ohne Zuordnung würde die Position aus allen Auswertungen fallen.", _
               vbExclamation, "Zuordnung fehlt"
        Cancel = True
        Exit Sub
    End If

    ' --- 2) Positionsnummer innerhalb der Maßnahme eindeutig ----------------
    ' Bewusst hier und nicht als eindeutiger Index auf
    ' (Massnahme_ID, Positionsnummer): der Index würde die Eingabe blockieren,
    ' solange mehrere neue Zeilen noch keine Nummer tragen.
    sPos = Trim(Nz(Me!Positionsnummer, ""))
    If Len(sPos) > 0 Then
        sKrit = "Massnahme_ID=" & CLng(Me!Massnahme_ID) & _
                " AND [Positionsnummer]=""" & Replace(sPos, """", """""") & """"
        If Not Me.NewRecord Then
            sKrit = sKrit & " AND ID<>" & Nz(Me!ID, 0)
        End If

        If Nz(DCount("*", T_S2, sKrit), 0) > 0 Then
            MsgBox "Die Positionsnummer """ & sPos & """ ist in dieser Maßnahme " & _
                   "schon vergeben.", vbExclamation, "Positionsnummer doppelt"
            Cancel = True
            Exit Sub
        End If
    End If

    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in sfrm_Massnahme_Status2.Form_BeforeUpdate"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
    Cancel = True
End Sub

Private Sub Form_AfterUpdate()
    ' Feuert nach dem Schreiben in die Tabelle - DSum im Hauptformular sieht den
    ' neuen Wert also. Deckt Neuanlage und Änderung ab, Form_AfterInsert wäre
    ' redundant.
    ParentSummen
End Sub

Private Sub Form_AfterDelConfirm(Status As Integer)
    ' Nur wenn wirklich gelöscht wurde. Form_Delete und Form_BeforeDelConfirm
    ' wären falsch: dort existiert der Datensatz noch und die Summe bliebe
    ' zu hoch. Bei Mehrfachlöschung feuert dieses Ereignis genau einmal.
    If Status = acDeleteOK Then ParentSummen
End Sub

Private Sub ParentSummen()
    ' Me.Parent wirft 2452, wenn das Unterformular allein geöffnet ist -
    ' dann gibt es keine Summe zu aktualisieren und das ist kein Fehler.
    On Error Resume Next
    Me.Parent.SummenAktualisieren
    Err.Clear
End Sub
