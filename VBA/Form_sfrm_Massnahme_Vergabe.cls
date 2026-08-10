Attribute VB_Name = "Form_sfrm_Massnahme_Vergabe"
Option Compare Database
Option Explicit

' ==============================================================================
'  Unterformular sfrm_Massnahme_Vergabe - Zuordnung Massnahme <-> Auftrag
'
'  Datensatzquelle 04_Massnahme_Vergabe, eingebunden im Auftragsformular
'  ueber ANGVVATS_ID. Steuerelemente: Massnahme_ID, Anteil_Prozent, Anmerkung.
'
'  Fachliche Regel: Anteil_Prozent ist der Anteil DER MASSNAHME, den dieser
'  Auftrag abdeckt. Die Summe je Massnahme darf 100 nicht ueberschreiten -
'  sonst zaehlt die Kostenverfolgung dieselbe Massnahme mehrfach und die
'  Prognose laeuft zu hoch. Geprueft wird vor dem Speichern, weil danach die
'  Summe schon falsch in der Tabelle steht.
'
'  Die serverseitige Gegenprobe ueber alle Datensaetze ist
'  Abfragen\KV_Pruefung_Anteile.txt (HAVING Sum(...) > 100) - diese Pruefung
'  hier verhindert den Fehler bei der Eingabe, die Abfrage findet Altlasten.
' ==============================================================================

Private Const TAB_MV As String = "04_Massnahme_Vergabe"


Private Sub Form_BeforeUpdate(Cancel As Integer)
    ' Pflichtfelder und die 100-Prozent-Regel vor dem Speichern pruefen.
    On Error GoTo ErrHandler

    Dim dNeu As Double
    Dim dAndere As Double
    Dim dSumme As Double
    Dim lMassnahme As Long
    Dim sWo As String

    If IsNull(Me!Massnahme_ID) Then
        MsgBox "Bitte eine Ma" & U("ss") & "nahme ausw" & U("ae") & "hlen.", _
               vbExclamation, "Zuordnung unvollst" & U("ae") & "ndig"
        Cancel = True
        Me!Massnahme_ID.SetFocus
        Exit Sub
    End If

    If IsNull(Me!ANGVVATS_ID) Then
        ' Kommt vor, wenn das Unterformular ohne Auftragsdatensatz bedient wird.
        MsgBox "Kein Auftrag zugeordnet. Bitte zuerst den Auftrag speichern.", _
               vbExclamation, "Zuordnung unvollst" & U("ae") & "ndig"
        Cancel = True
        Exit Sub
    End If

    dNeu = Nz(Me!Anteil_Prozent, 0)

    If dNeu <= 0 Or dNeu > 100 Then
        MsgBox "Anteil_Prozent muss zwischen 0 und 100 liegen." & vbCrLf & _
               "Eingegeben: " & dNeu, _
               vbExclamation, "Anteil ung" & U("ue") & "ltig"
        Cancel = True
        Me!Anteil_Prozent.SetFocus
        Exit Sub
    End If

    lMassnahme = CLng(Me!Massnahme_ID)

    ' Summe der ANDEREN Zuordnungen derselben Massnahme. Beim Bearbeiten muss
    ' der eigene Datensatz ausgeklammert werden, sonst zaehlt der alte Wert mit
    ' und eine Korrektur von 60 auf 70 waere faelschlich blockiert.
    sWo = "Massnahme_ID = " & lMassnahme
    If Not Me.NewRecord Then
        If Not IsNull(Me!ID) Then sWo = sWo & " AND ID <> " & CLng(Me!ID)
    End If

    dAndere = Nz(DSum("Anteil_Prozent", TAB_MV, sWo), 0)
    dSumme = dAndere + dNeu

    If dSumme > 100 Then
        MsgBox "Die Summe der Anteile dieser Ma" & U("ss") & "nahme w" & U("ue") & "rde " & _
               Format(dSumme, "0.##") & " % ergeben." & vbCrLf & vbCrLf & _
               "Bereits zugeordnet: " & Format(dAndere, "0.##") & " %" & vbCrLf & _
               "Hier eingetragen:   " & Format(dNeu, "0.##") & " %" & vbCrLf & _
               "Noch m" & U("oe") & "glich:       " & Format(100 - dAndere, "0.##") & " %" & vbCrLf & vbCrLf & _
               "Summe je Ma" & U("ss") & "nahme max. 100 % - sonst z" & U("ae") & "hlt die " & _
               "Kostenverfolgung dieselbe Ma" & U("ss") & "nahme mehrfach.", _
               vbExclamation, "Anteil " & U("ue") & "berschritten"
        Cancel = True
        Me!Anteil_Prozent.SetFocus
        Exit Sub
    End If
    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in Form_BeforeUpdate (sfrm_Massnahme_Vergabe)"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
    ' Im Zweifel nicht speichern - eine stillschweigend falsche Anteilssumme
    ' ist schlimmer als eine abgebrochene Eingabe.
    Cancel = True
End Sub


Private Sub Massnahme_ID_AfterUpdate()
    ' Dublettenpruefung sofort bei der Auswahl, nicht erst beim Speichern:
    ' die Tabelle hat einen eindeutigen Index auf (Massnahme_ID, ANGVVATS_ID)
    ' und wuerde sonst mit Fehler 3022 abbrechen.
    On Error GoTo ErrHandler

    Dim sWo As String
    Dim vTreffer As Variant

    If IsNull(Me!Massnahme_ID) Or IsNull(Me!ANGVVATS_ID) Then Exit Sub

    sWo = "Massnahme_ID = " & CLng(Me!Massnahme_ID) & _
          " AND ANGVVATS_ID = " & CLng(Me!ANGVVATS_ID)
    If Not Me.NewRecord Then
        If Not IsNull(Me!ID) Then sWo = sWo & " AND ID <> " & CLng(Me!ID)
    End If

    vTreffer = DLookup("ID", TAB_MV, sWo)

    If Not IsNull(vTreffer) Then
        MsgBox "Diese Ma" & U("ss") & "nahme ist diesem Auftrag schon zugeordnet." & vbCrLf & _
               "Statt einer zweiten Zeile den bestehenden Anteil " & U("ae") & "ndern.", _
               vbExclamation, "Zuordnung existiert bereits"
        Me!Massnahme_ID.Undo
    End If
    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in Massnahme_ID_AfterUpdate (sfrm_Massnahme_Vergabe)"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub


Private Sub Anteil_Prozent_AfterUpdate()
    ' Frueher Hinweis noch waehrend der Eingabe. Verbindlich geprueft wird in
    ' Form_BeforeUpdate - hier soll nur nichts unbemerkt auflaufen.
    On Error GoTo ErrHandler

    Dim dAndere As Double
    Dim sWo As String

    If IsNull(Me!Massnahme_ID) Or IsNull(Me!Anteil_Prozent) Then Exit Sub

    sWo = "Massnahme_ID = " & CLng(Me!Massnahme_ID)
    If Not Me.NewRecord Then
        If Not IsNull(Me!ID) Then sWo = sWo & " AND ID <> " & CLng(Me!ID)
    End If

    dAndere = Nz(DSum("Anteil_Prozent", TAB_MV, sWo), 0)

    If dAndere + Nz(Me!Anteil_Prozent, 0) > 100 Then
        Debug.Print "Hinweis Anteile: Ma" & U("ss") & "nahme " & Me!Massnahme_ID & _
                    " kaeme auf " & Format(dAndere + Nz(Me!Anteil_Prozent, 0), "0.##") & " %"
    End If
    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in Anteil_Prozent_AfterUpdate (sfrm_Massnahme_Vergabe)"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
End Sub


Private Function U(sKuerzel As String) As String
    ' Liefert Umlaute als Zeichencode, damit dieses Modul reines ASCII bleibt -
    ' die .cls-Dateien sind CP1252, ein Umlaut hier wuerde beim Export/Import
    ' zerfallen. Bewusst modullokal (wie in den Setup-Modulen).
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
