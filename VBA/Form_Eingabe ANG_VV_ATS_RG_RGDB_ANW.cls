VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_Eingabe ANG_VV_ATS_RG_RGDB_ANW"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboTypStandortname_AfterUpdate()
    ' Beim Auswählen des Standortnamens wird die Aktenzahl aus Spalte 1 uebernommen.
    If Not IsNull(Me!cboTypStandortname) Then
        Me!AktenzahlStandortnummer_BD6 = Me!cboTypStandortname.Column(1)
    Else
        Me!AktenzahlStandortnummer_BD6 = Null
    End If
End Sub

Private Sub cboSuche_AfterUpdate()
    DoCmd.SearchForRecord , , acFirst, "[ANGVVATS_ID]=" & Me.cboSuche
End Sub

Private Sub cmdVVneu_Click()
    DoCmd.GoToRecord , , acNewRec
    Me!Entscheidungsart.SetFocus
End Sub

Private Sub NeuesteRechnungButton_Click()

    Me!SteuerelementsfrmRG_RGDB_ANW.SetFocus
    
    With Me!SteuerelementsfrmRG_RGDB_ANW.Form
        .OrderBy = "[Rechnungsdatum] DESC, [RGRGDBANW_ID] DESC"
        .OrderByOn = True
    End With
    
    DoCmd.GoToRecord , , acFirst

End Sub

Private Sub NeueRechnungButton_Click()

    Me!SteuerelementsfrmRG_RGDB_ANW.SetFocus
    
    With Me!SteuerelementsfrmRG_RGDB_ANW.Form
        .OrderBy = "[Rechnungsdatum] DESC, [ID] DESC"
        .OrderByOn = True
    End With
    
    DoCmd.GoToRecord , , acNewRec

End Sub

Private Sub RechnungKopierenButton_Click()
    ' Kopiert alle Felder der aktuellen Rechnung (Subformular) in einen neuen Datensatz.
    ' AutoWert (RGRGDBANW_ID) und berechnete Felder werden ausgelassen.
    Dim frmSub As Form
    Set frmSub = Me!SteuerelementsfrmRG_RGDB_ANW.Form

    If frmSub.RecordsetClone.RecordCount = 0 Then
        MsgBox "Keine Rechnung ausgewählt.", vbExclamation
        Exit Sub
    End If

    If MsgBox("Aktuelle Rechnung wirklich kopieren?", vbYesNo + vbQuestion, "Rechnung kopieren") <> vbYes Then
        Exit Sub
    End If

    ' Felder zum Kopieren (ohne RGRGDBANW_ID und ohne Berechnet-Felder)
    Dim copyFields As Variant
    copyFields = Array( _
        "Genehmigungszahl", "UeberschreibungTypStandortname", "RechnungsEingangbeiPruefer", _
        "RechnungChronologie", "RechnungTyp", "Rechnungsnummer", "RechnungLeistungszeitraum", _
        "Rechnungsdatum", "RechnungSumme", "RechnungSummeUstProzent", "RechnungSummeSkontoProzent", _
        "RechnungSummeSkontoDatumbis", "AblageDPRechnung", "GeprueftRechnungam", "GeprueftRechnungKorrektur", _
        "GeprueftRechnungPreisgleitung", "GeprueftRechnungSummeNachlassProzent", _
        "GeprueftRechnungSummeAbzugBauschadenProzent", "GeprueftRechnungSummeAbzugReinigungProzent", _
        "GeprueftRechnungSummeDeckungsruecklassProzent", "GeprueftRechnungSummeSkontoProzent", _
        "GeprueftRechnungSummeEinbehalt", "GeprueftRechnungSummeEinbehaltGrund", _
        "GeprueftRechnungSummeHaftruecklassProzent", "GeprueftRechnungHaftruecklassbisDatum", _
        "GeprueftRechnungAbzugAkontierungen", "GeprueftRechnungAbzugzuordenbareBauschaeden", _
        "GeprueftRechnungKommentar", "GeprueftRechnungVersandtanAGam", "AblageDPgeprueftRechnung", _
        "AnweisungZahlungam", "AnweisungZahlungSumme", "AnweisungZahlungKommentar")

    Dim values() As Variant
    ReDim values(LBound(copyFields) To UBound(copyFields))
    Dim i As Long

    On Error Resume Next
    For i = LBound(copyFields) To UBound(copyFields)
        values(i) = frmSub(copyFields(i)).Value
    Next i
    On Error GoTo 0

    Me!SteuerelementsfrmRG_RGDB_ANW.SetFocus
    With frmSub
        .OrderBy = "[Rechnungsdatum] DESC, [RGRGDBANW_ID] DESC"
        .OrderByOn = True
    End With
    DoCmd.GoToRecord , , acNewRec

    On Error Resume Next
    For i = LBound(copyFields) To UBound(copyFields)
        frmSub(copyFields(i)) = values(i)
    Next i
    On Error GoTo 0

    MsgBox "Rechnung wurde kopiert. Bitte alle Eingaben noch einmal kontrollieren!", vbInformation
End Sub

Private Sub NaechsteRechnungButton_Click()

    On Error Resume Next
    Me!SteuerelementsfrmRG_RGDB_ANW.SetFocus
    DoCmd.GoToRecord , , acNext

End Sub

Private Sub SRRDBLPrint_Click()

    Dim frmSub As Form
    Set frmSub = Me!SteuerelementsfrmRG_RGDB_ANW.Form

    If frmSub.RecordsetClone.RecordCount = 0 Then
        MsgBox "Keine Rechnung ausgewählt.", vbExclamation
        Exit Sub
    End If

    If frmSub!RechnungTyp <> "Schlussrechnung" Then
        MsgBox "Es ist keine Schlussrechnung ausgewählt.", vbInformation
        Exit Sub
    End If

    Dim gz As String
    Dim strWhere As String

    gz = Nz(Me!Genehmigungszahl, "")

    If gz = "" Then
        MsgBox "Genehmigungszahl fehlt.", vbExclamation
        Exit Sub
    End If

    strWhere = "[Genehmigungszahl] = '" & Replace(gz, "'", "''") & "'" & _
               " AND [RechnungTyp] = 'Schlussrechnung'"

    DoCmd.OpenReport "Rechnungsdeckblatt SR", acViewPreview, , strWhere

End Sub

Private Sub TRRDBLPrint_Click()
    ' Öffnet den Bericht "Rechnungsdeckblatt TR" für den aktuell angezeigten
    ' Datensatz (Hauptformular + Subformular). Match über RechnungTyp,
    ' Genehmigungszahl, Rechnungsnummer und RechnungChronologie.

    Dim frmSub As Form
    Set frmSub = Me!SteuerelementsfrmRG_RGDB_ANW.Form

    If frmSub.RecordsetClone.RecordCount = 0 Then
        MsgBox "Keine Rechnung ausgewählt.", vbExclamation
        Exit Sub
    End If

    If frmSub!RechnungTyp <> "Teilrechnung" And frmSub!RechnungTyp <> "Wertsicherung" Then
        MsgBox "Es ist keine Teilrechnung oder Wertsicherung ausgewählt.", vbInformation
        Exit Sub
    End If

    Dim gz As String
    Dim rt As String
    Dim rnr As Variant
    Dim rchrono As Variant

    gz = Nz(Me!Genehmigungszahl, "")
    If gz = "" Then
        MsgBox "Genehmigungszahl fehlt.", vbExclamation
        Exit Sub
    End If

    rt = Nz(frmSub!RechnungTyp, "")
    rnr = frmSub!Rechnungsnummer
    rchrono = frmSub!RechnungChronologie

    ' Filter: RechnungTyp, Genehmigungszahl, Rechnungsnummer, RechnungChronologie
    ' Alle Kriterien als Text-Vergleich, um Datentypkonflikt (3464) zu vermeiden
    Dim strWhere As String
    strWhere = "[Genehmigungszahl] = '" & Replace(gz, "'", "''") & "'" & _
               " AND [RechnungTyp] = '" & Replace(rt, "'", "''") & "'"

    If IsNull(rnr) Or Trim(Nz(rnr, "")) = "" Then
        strWhere = strWhere & " AND ([Rechnungsnummer] Is Null OR [Rechnungsnummer] = '')"
    Else
        strWhere = strWhere & " AND [Rechnungsnummer] = '" & Replace(CStr(rnr), "'", "''") & "'"
    End If

    If IsNull(rchrono) Then
        strWhere = strWhere & " AND [RechnungChronologie] Is Null"
    Else
        strWhere = strWhere & " AND [RechnungChronologie] = '" & Replace(CStr(rchrono), "'", "''") & "'"
    End If

    DoCmd.OpenReport "Rechnungsdeckblatt TR", acViewPreview, , strWhere

End Sub

Private Sub VergabevorschlagPrint_Click()

    If IsNull(Me!Aktenzahl_Chronologie) Then
        MsgBox "Keine Aktenzahl vorhanden.", vbExclamation
        Exit Sub
    End If

    DoCmd.OpenReport _
        "Vergabevorschläge", _
        acViewPreview, _
        , _
        "Aktenzahl_Chronologie = '" & Replace(Me!Aktenzahl_Chronologie, "'", "''") & "'"

End Sub

Private Sub VorherigeRechnungButton_Click()

    On Error Resume Next
    Me!SteuerelementsfrmRG_RGDB_ANW.SetFocus
    DoCmd.GoToRecord , , acPrevious

End Sub




