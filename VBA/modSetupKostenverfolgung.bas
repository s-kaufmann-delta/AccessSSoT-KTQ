Attribute VB_Name = "modSetupKostenverfolgung"
Option Compare Database
Option Explicit

' ==============================================================================
'  Einmal-Setup fuer die Kostenverfolgung nach Kostengruppen.
'
'  Legt an:
'    - Tabelle 00_Kostengruppen      (Dimensionstabelle, 12 Zeilen)
'    - Tabelle 04_Massnahme_Vergabe  (n:m Massnahme <-> Auftrag)
'    - Feld   03_RG_RGDB_ANW.Leistungsfortschritt_Prozent
'    - Formular sfrm_Massnahme_Vergabe (Unterformular zur Zuordnung)
'    - Abfrage Kostenverfolgung_KG    (aus Abfragen\Berichte\)
'
'  Alle Prozeduren sind wiederholbar (idempotent): was schon existiert,
'  wird uebersprungen bzw. aktualisiert.
'  Modul ist absichtlich rein ASCII - Umlaute per Chr() (siehe Uml()).
' ==============================================================================

Private Const REPO_PATH As String = "C:\Users\s.kaufmann\OneDrive - Delta Group\91_Prototypen\12_AccessSSoT-KTQ\"

Private Const T_KG As String = "00_Kostengruppen"
Private Const T_MV As String = "04_Massnahme_Vergabe"
Private Const T_RG As String = "03_RG_RGDB_ANW"
Private Const F_SUB As String = "sfrm_Massnahme_Vergabe"

' --- HAUPTEINSTIEG ------------------------------------------------------------

Public Sub SetupKostenverfolgungKomplett()
    ' Fuehrt alle Setup-Schritte in der richtigen Reihenfolge aus.
    On Error GoTo ErrHandler

    CreateTabelleKostengruppen
    CreateTabelleMassnahmeVergabe
    SetupFeldLeistungsfortschritt
    CreateFormMassnahmeVergabe
    ImportAbfrageKostenverfolgung

    Debug.Print "OK: SetupKostenverfolgungKomplett abgeschlossen"
    MsgBox "Setup Kostenverfolgung abgeschlossen." & vbCrLf & vbCrLf & _
           "Naechste Schritte:" & vbCrLf & _
           "1. In " & T_KG & " die Spalte KG_Text auf die " & Uml("Oe") & "NORM-Bezeichnungen setzen." & vbCrLf & _
           "2. Unterformular " & F_SUB & " im Auftragsformular einbinden." & vbCrLf & _
           "3. Zuordnungen Massnahme <-> Auftrag erfassen." & vbCrLf & vbCrLf & _
           "Details im Direktbereich (Strg+G).", vbInformation
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in SetupKostenverfolgungKomplett"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

' --- SCHRITT 1: Dimensionstabelle 00_Kostengruppen ----------------------------

Public Sub CreateTabelleKostengruppen()
    ' Legt die KG-Dimensionstabelle an und befuellt sie mit dem Zeilenskelett.
    ' KG_Code muss exakt den Werten aus [00_ELAK Codes].Kostengruppe entsprechen.
    ' Sonderzeilen:  "0-8" = Sammelzeile Budget    "##" = ohne KG-Zuordnung
    On Error GoTo ErrHandler

    Dim db As DAO.Database
    Dim i As Integer

    Set db = CurrentDb()

    If Not TableExists(T_KG) Then
        db.Execute "CREATE TABLE [" & T_KG & "] (" & _
                   "KG_Sort LONG CONSTRAINT PK_" & T_KG & " PRIMARY KEY, " & _
                   "KG_Code TEXT(10), " & _
                   "KG_Text TEXT(255));", dbFailOnError
        db.TableDefs.Refresh
        Debug.Print "  Tabelle angelegt: " & T_KG
    Else
        Debug.Print "  Tabelle war schon vorhanden: " & T_KG
    End If

    SeedKG db, 0, "0-8", "Kostengruppen 0-8 gesamt (Budget, nicht KG-aufgeteilt)"
    For i = 0 To 9
        SeedKG db, i + 1, Format(i, "00"), KGText(i)
    Next i
    SeedKG db, 99, "##", "ohne KG-Zuordnung (ELAK-Code nicht in 00_ELAK Codes)"

    ' Texte auch bei bestehenden Zeilen angleichen - SeedKG fasst vorhandene
    ' Zeilen bewusst nicht an, sonst blieben alte Platzhalter stehen.
    UpdateKGTexte db

    SetTableFieldDesc T_KG, "KG_Sort", "Sortierreihenfolge der KG-Achse im Bericht"
    SetTableFieldDesc T_KG, "KG_Code", "Kostengruppenschluessel, identisch zu [00_ELAK Codes].Kostengruppe; " & _
                                       "Sonderwerte: '0-8' Sammelzeile Budget, '##' ohne Zuordnung"
    SetTableFieldDesc T_KG, "KG_Text", "Klartextbezeichnung der Kostengruppe laut " & Uml("Oe") & "NORM"

    Debug.Print "OK: CreateTabelleKostengruppen abgeschlossen"
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in CreateTabelleKostengruppen"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

Private Function KGText(iKG As Integer) As String
    ' Bezeichnungen der Kostengruppen 0 bis 9.
    Select Case iKG
        Case 0: KGText = "Grundst" & Uml("ue") & "ck"
        Case 1: KGText = "Aufschlie" & Uml("ss") & "ung"
        Case 2: KGText = "Rohbau"
        Case 3: KGText = "Technik"
        Case 4: KGText = "Ausbau"
        Case 5: KGText = "Einrichtung"
        Case 6: KGText = "Au" & Uml("ss") & "enanlagen"
        Case 7: KGText = "Planungsleistungen"
        Case 8: KGText = "Nebenleistungen"
        Case 9: KGText = "Reserven"
        Case Else: KGText = "KG " & iKG
    End Select
End Function

Private Sub UpdateKGTexte(db As DAO.Database)
    ' Schreibt die KG-Bezeichnungen in bereits bestehende Zeilen zurueck.
    ' Quelle bleibt damit dieses Modul, nicht die Handeingabe in der Tabelle.
    On Error GoTo ErrHandler

    Dim i As Integer

    For i = 0 To 9
        db.Execute "UPDATE [" & T_KG & "] SET KG_Text = '" & _
                   Replace(KGText(i), "'", "''") & "' WHERE KG_Sort = " & (i + 1) & ";", _
                   dbFailOnError
    Next i

    Debug.Print "  KG-Bezeichnungen aktualisiert (KG 0 bis 9)"
    Exit Sub
ErrHandler:
    Debug.Print "  WARNUNG: KG-Bezeichnungen konnten nicht aktualisiert werden (" & _
                Err.Number & " " & Err.Description & ")"
End Sub

Private Sub SeedKG(db As DAO.Database, lSort As Long, sCode As String, sText As String)
    ' Fuegt eine KG-Zeile ein, falls KG_Sort noch nicht existiert.
    ' Bestehende Zeilen bleiben unveraendert - manuell gepflegter KG_Text
    ' wird dadurch bei einem erneuten Lauf nicht ueberschrieben.
    On Error GoTo ErrHandler

    If Nz(DCount("*", T_KG, "KG_Sort=" & lSort), 0) > 0 Then Exit Sub

    db.Execute "INSERT INTO [" & T_KG & "] (KG_Sort, KG_Code, KG_Text) VALUES (" & _
               lSort & ", '" & sCode & "', '" & Replace(sText, "'", "''") & "');", dbFailOnError
    Debug.Print "    KG-Zeile eingefuegt: " & lSort & " / " & sCode
    Exit Sub
ErrHandler:
    Debug.Print "  WARNUNG: KG-Zeile " & lSort & " konnte nicht eingefuegt werden (" & _
                Err.Number & " " & Err.Description & ")"
End Sub

' --- SCHRITT 2: Verknuepfungstabelle 04_Massnahme_Vergabe ---------------------

Public Sub CreateTabelleMassnahmeVergabe()
    ' Legt die n:m-Verknuepfung Massnahme <-> Auftrag an.
    ' Anteil_Prozent = Anteil DER MASSNAHME, der durch diesen Auftrag abgedeckt ist.
    ' Ueber alle Auftraege einer Massnahme darf die Summe 100 nicht ueberschreiten
    ' (geprueft im Formular sfrm_Massnahme_Vergabe und in KV_Pruefung_Anteile).
    On Error GoTo ErrHandler

    Dim db As DAO.Database
    Dim td As DAO.TableDef

    Set db = CurrentDb()

    If Not TableExists(T_MV) Then
        db.Execute "CREATE TABLE [" & T_MV & "] (" & _
                   "ID COUNTER CONSTRAINT PK_" & T_MV & " PRIMARY KEY, " & _
                   "Massnahme_ID LONG, " & _
                   "ANGVVATS_ID LONG, " & _
                   "Anteil_Prozent DOUBLE, " & _
                   "Anmerkung TEXT(255));", dbFailOnError
        db.TableDefs.Refresh
        Debug.Print "  Tabelle angelegt: " & T_MV

        On Error Resume Next
        db.Execute "CREATE UNIQUE INDEX idx_MV_Eindeutig ON [" & T_MV & "] " & _
                   "(Massnahme_ID, ANGVVATS_ID);", dbFailOnError
        If Err.Number <> 0 Then
            Debug.Print "  WARNUNG: eindeutiger Index nicht angelegt (" & Err.Number & " " & Err.Description & ")"
            Err.Clear
        Else
            Debug.Print "  Eindeutiger Index angelegt: idx_MV_Eindeutig"
        End If
        On Error GoTo ErrHandler
    Else
        Debug.Print "  Tabelle war schon vorhanden: " & T_MV
    End If

    Set td = db.TableDefs(T_MV)
    SetFieldProp td.Fields("Anteil_Prozent"), "DefaultValue", dbText, "100"

    SetTableFieldDesc T_MV, "ID", "Automatisch vergebene Datensatz-ID"
    SetTableFieldDesc T_MV, "Massnahme_ID", "Verweis auf 01_Ma" & Uml("ss") & "nahmenliste.ID"
    SetTableFieldDesc T_MV, "ANGVVATS_ID", "Verweis auf 02_ANG_VV_ATS.ANGVVATS_ID"
    SetTableFieldDesc T_MV, "Anteil_Prozent", "Anteil der Ma" & Uml("ss") & "nahme, der durch diesen Auftrag " & _
                                              "abgedeckt ist (0-100). Summe je Ma" & Uml("ss") & "nahme max. 100."
    SetTableFieldDesc T_MV, "Anmerkung", "Freitext zur Zuordnung"

    AddRelation "rel_MV_Massnahme", "01_Ma" & Uml("ss") & "nahmenliste", "ID", T_MV, "Massnahme_ID"
    AddRelation "rel_MV_Auftrag", "02_ANG_VV_ATS", "ANGVVATS_ID", T_MV, "ANGVVATS_ID"

    Debug.Print "OK: CreateTabelleMassnahmeVergabe abgeschlossen"
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in CreateTabelleMassnahmeVergabe"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

Private Sub AddRelation(sName As String, sPrimary As String, sPrimFld As String, _
                        sForeign As String, sForFld As String)
    ' Legt eine Beziehung mit referentieller Integritaet an, falls noch nicht vorhanden.
    ' Schlaegt das fehl (z.B. weil das Primaerfeld kein eindeutiger Index ist),
    ' wird nur gewarnt - die Abfragen funktionieren auch ohne Beziehung.
    On Error GoTo ErrHandler

    Dim db As DAO.Database
    Dim rel As DAO.Relation

    Set db = CurrentDb()

    On Error Resume Next
    Set rel = db.Relations(sName)
    If Err.Number = 0 Then
        Debug.Print "  Beziehung war schon vorhanden: " & sName
        Exit Sub
    End If
    Err.Clear
    On Error GoTo ErrHandler

    Set rel = db.CreateRelation(sName, sPrimary, sForeign, dbRelationDeleteCascade)
    rel.Fields.Append rel.CreateField(sPrimFld)
    rel.Fields(sPrimFld).ForeignName = sForFld
    db.Relations.Append rel
    db.Relations.Refresh
    Debug.Print "  Beziehung angelegt: " & sName
    Exit Sub
ErrHandler:
    Debug.Print "  WARNUNG: Beziehung '" & sName & "' nicht angelegt (" & _
                Err.Number & " " & Err.Description & ")"
End Sub

' --- SCHRITT 3: Feld Leistungsfortschritt_Prozent -----------------------------

Public Sub SetupFeldLeistungsfortschritt()
    ' Legt 03_RG_RGDB_ANW.Leistungsfortschritt_Prozent an.
    ' Konvention: Bruchwert 0 bis 1 mit Format "Prozentzahl" - identisch zu
    ' ProjektrisikoProzentsatz. Wird bei der Rechnungspruefung erfasst.
    On Error GoTo ErrHandler

    Const FELD As String = "Leistungsfortschritt_Prozent"
    Dim db As DAO.Database
    Dim td As DAO.TableDef
    Dim fld As DAO.Field
    Dim fldTest As DAO.Field
    Dim lErr As Long
    Dim sErr As String

    ' Kein FieldExists() davor: die Auflistungspruefung hat sich als unzuverlaessig
    ' erwiesen (meldete das Feld als vorhanden, obwohl es fehlte). Stattdessen
    ' ALTER TABLE ausfuehren und ein bereits vorhandenes Feld am Fehlercode
    ' erkennen - 3380 bzw. 3191 sind hier kein Fehlerfall.
    Set db = CurrentDb()

    On Error Resume Next
    db.Execute "ALTER TABLE [" & T_RG & "] ADD COLUMN [" & FELD & "] DOUBLE;", dbFailOnError
    lErr = Err.Number
    sErr = Err.Description
    Err.Clear
    On Error GoTo ErrHandler

    Select Case lErr
        Case 0
            Debug.Print "  Feld angelegt: " & T_RG & "." & FELD
        Case 3380, 3191
            Debug.Print "  Feld war schon vorhanden: " & T_RG & "." & FELD
        Case Else
            Debug.Print "FEHLER in SetupFeldLeistungsfortschritt (ALTER TABLE)"
            Debug.Print "  Err.Number:      " & lErr
            Debug.Print "  Err.Description: " & sErr
            Debug.Print "  Haeufigste Ursache: " & T_RG & " ist geoeffnet oder " & _
                        "durch ein Formular gesperrt - alles schliessen und erneut ausfuehren."
            Exit Sub
    End Select

    ' Database-Instanz bewusst neu holen: eine vor dem ALTER TABLE geholte
    ' Instanz liefert eine veraltete Fields-Auflistung (Fehler 3265).
    Set db = CurrentDb()
    Set td = db.TableDefs(T_RG)

    On Error Resume Next
    Set fld = td.Fields(FELD)
    On Error GoTo ErrHandler

    If fld Is Nothing Then
        ' Nicht abbrechen - die Feldeigenschaften sind Kosmetik, das Feld selbst
        ' ist da. Feldliste ausgeben, damit ein abweichender Name sichtbar wird.
        Err.Clear
        Debug.Print "  WARNUNG: " & FELD & " ist ueber DAO nicht erreichbar."
        Debug.Print "           Beschreibung, Format und Gueltigkeitsregel wurden NICHT gesetzt."
        Debug.Print "           Vorhandene Felder in " & T_RG & ":"
        For Each fldTest In td.Fields
            Debug.Print "             [" & fldTest.name & "]"
        Next fldTest
        Exit Sub
    End If

    SetFieldProp fld, "Description", dbText, _
        "Geschaetzter Leistungsfortschritt zum Rechnungsstichtag (0 bis 1). " & _
        "Basis der Prognose-Hochrechnung: kumulierte gepruefte Rechnungssumme PB01/24 / Leistungsfortschritt."
    SetFieldProp fld, "Format", dbText, "Percent"
    SetFieldProp fld, "DecimalPlaces", dbByte, 0
    SetFieldProp fld, "ValidationRule", dbText, "Is Null Or (>=0 And <=1)"
    SetFieldProp fld, "ValidationText", dbText, "Bitte einen Wert zwischen 0 % und 100 % eingeben."

    Debug.Print "OK: SetupFeldLeistungsfortschritt abgeschlossen"
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in SetupFeldLeistungsfortschritt"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

' --- SCHRITT 4: Unterformular sfrm_Massnahme_Vergabe --------------------------

Public Sub CreateFormMassnahmeVergabe()
    ' Erzeugt das Unterformular zur Zuordnung Massnahme <-> Auftrag.
    ' Der Code des Formularmoduls kommt aus VBA\Form_sfrm_Massnahme_Vergabe.cls,
    ' damit das Repository die einzige Quelle bleibt.
    On Error GoTo ErrHandler

    Dim frm As Form
    Dim ctl As Control
    Dim sTemp As String
    Dim sRowSrc As String

    If FormExists(F_SUB) Then
        Debug.Print "  Formular war schon vorhanden: " & F_SUB & " (Code wird aktualisiert)"
        DoCmd.OpenForm F_SUB, acDesign, , , , acHidden
        Set frm = Forms(F_SUB)
        InsertFormCode frm
        DoCmd.Close acForm, F_SUB, acSaveYes
        Debug.Print "OK: CreateFormMassnahmeVergabe abgeschlossen (Code aktualisiert)"
        Exit Sub
    End If

    Set frm = CreateForm()
    sTemp = frm.name

    frm.RecordSource = T_MV
    frm.DefaultView = 2               ' Datenblatt - passt als Unterformular
    frm.ViewsAllowed = 3              ' Formular + Datenblatt

    ' Kombinationsfeld Massnahme. BoundColumn 1 auf die verborgene ID-Spalte,
    ' LimitToList True - das ist die von Access unterstuetzte Kombination
    ' (siehe Backlog B-02: LimitToList False waere hier unzulaessig).
    sRowSrc = "SELECT ID, [Ma" & Uml("ss") & "nahme_Chronologisch], [Ma" & Uml("ss") & "nahme_Ma" & Uml("ss") & "nahme] " & _
              "FROM 01_Ma" & Uml("ss") & "nahmenliste ORDER BY [Ma" & Uml("ss") & "nahme_Chronologisch];"

    Set ctl = CreateControl(sTemp, acComboBox, acDetail, "", "Massnahme_ID", 200, 200, 6000, 300)
    ctl.name = "Massnahme_ID"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = sRowSrc
    ctl.ColumnCount = 3
    ctl.ColumnWidths = "0;850;5670"   ' Twips - locale-unabhaengig
    ctl.BoundColumn = 1
    ctl.LimitToList = True

    Set ctl = CreateControl(sTemp, acTextBox, acDetail, "", "Anteil_Prozent", 6300, 200, 1200, 300)
    ctl.name = "Anteil_Prozent"

    Set ctl = CreateControl(sTemp, acTextBox, acDetail, "", "Anmerkung", 7600, 200, 4000, 300)
    ctl.name = "Anmerkung"

    InsertFormCode frm

    DoCmd.Close acForm, sTemp, acSaveYes
    DoCmd.Rename F_SUB, acForm, sTemp

    Debug.Print "  Formular angelegt: " & F_SUB
    Debug.Print "OK: CreateFormMassnahmeVergabe abgeschlossen"
    Debug.Print "  HINWEIS: Unterformular noch manuell in das Auftragsformular einbinden."
    Debug.Print "           Verknuepfen von / nach: ANGVVATS_ID"
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in CreateFormMassnahmeVergabe"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

Private Sub InsertFormCode(frm As Form)
    ' Ersetzt den Code des Formularmoduls durch den Inhalt der .cls-Datei.
    ' Attribute-Zeilen der VBE werden dabei uebersprungen (wie in modGitSync).
    On Error GoTo ErrHandler

    Dim fPath As String
    Dim iFile As Integer
    Dim zeile As String
    Dim codeStr As String
    Dim skipHeader As Boolean
    Dim fso As Object

    fPath = REPO_PATH & "VBA\Form_" & F_SUB & ".cls"

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(fPath) Then
        Debug.Print "  WARNUNG: Formularcode nicht gefunden -> " & fPath
        Exit Sub
    End If

    skipHeader = True
    iFile = FreeFile
    Open fPath For Input As #iFile
    Do While Not EOF(iFile)
        Line Input #iFile, zeile
        If skipHeader And Left(Trim(zeile), 9) = "Attribute" Then
            ' VBE-Kopfzeilen ueberspringen (gleiche Logik wie modGitSync)
        Else
            skipHeader = False
            codeStr = codeStr & zeile & vbCrLf
        End If
    Loop
    Close #iFile

    With frm.Module
        If .CountOfLines > 0 Then .DeleteLines 1, .CountOfLines
        .InsertLines 1, codeStr
    End With

    Debug.Print "  Formularcode eingespielt aus: " & fPath
    Exit Sub
ErrHandler:
    Debug.Print "  WARNUNG: Formularcode nicht eingespielt (" & Err.Number & " " & Err.Description & ")"
    If iFile > 0 Then Close #iFile
End Sub

' --- SCHRITT 5: Abfrage aus Abfragen\Berichte\ --------------------------------

Public Sub ImportAbfrageKostenverfolgung()
    ' Liest Abfragen\Berichte\Kostenverfolgung_KG.txt und legt die Abfrage an.
    ' modGitSync.ImportQueries durchsucht nur Abfragen\ selbst, nicht Berichte\.
    On Error GoTo ErrHandler

    ImportQueryFromBerichte "Kostenverfolgung_KG"

    Debug.Print "OK: ImportAbfrageKostenverfolgung abgeschlossen"
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in ImportAbfrageKostenverfolgung"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

Private Sub ImportQueryFromBerichte(sQName As String)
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

' --- HILFSFUNKTIONEN ----------------------------------------------------------

Private Function TableExists(sName As String) As Boolean
    ' CurrentDb() bewusst in einer Variablen halten: das Ergebnis direkt weiter
    ' zu dereferenzieren gibt das temporaere Database-Objekt frei, waehrend noch
    ' auf dessen Auflistungen zugegriffen wird.
    Dim db As DAO.Database
    Dim td As DAO.TableDef
    On Error Resume Next
    Set db = CurrentDb()
    Set td = db.TableDefs(sName)
    TableExists = (Err.Number = 0)
    Err.Clear
End Function

Private Function FieldExists(sTable As String, sField As String) As Boolean
    ' Siehe Hinweis in TableExists - db und td muessen fuer die Dauer der
    ' Iteration referenziert bleiben.
    Dim db As DAO.Database
    Dim td As DAO.TableDef
    Dim f As DAO.Field
    On Error Resume Next
    Set db = CurrentDb()
    Set td = db.TableDefs(sTable)
    If td Is Nothing Then
        Err.Clear
        Exit Function
    End If
    For Each f In td.Fields
        If StrComp(f.name, sField, vbTextCompare) = 0 Then
            FieldExists = True
            Exit For
        End If
    Next f
    Err.Clear
End Function

Private Function FormExists(sName As String) As Boolean
    Dim obj As AccessObject
    For Each obj In CurrentProject.AllForms
        If StrComp(obj.name, sName, vbTextCompare) = 0 Then
            FormExists = True
            Exit Function
        End If
    Next obj
End Function

Private Sub SetTableFieldDesc(sTable As String, sField As String, sDesc As String)
    On Error Resume Next
    SetFieldProp CurrentDb().TableDefs(sTable).Fields(sField), "Description", dbText, sDesc
    Err.Clear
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
        End If
    End If
    Err.Clear
End Sub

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
