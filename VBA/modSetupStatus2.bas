Attribute VB_Name = "modSetupStatus2"
Option Compare Database
Option Explicit

' ==============================================================================
'  Einmal-Setup fuer "Massnahmen Status 2" - Positionen unter einer Massnahme.
'
'  Fachliche Regel: eine grobe Massnahme aus 01_Massnahmenliste wird durch
'  genaue Positionen ERSETZT, nicht ergaenzt. Sobald fuer eine Massnahme
'  Positionen erfasst sind, gilt deren Summe statt Massnahme_PP-BD6.
'  Umgesetzt in der Abfrage Status2_Massnahme_Summe und den Feldern
'  PP_Aktuell_Wert / AktuellsterKostenstand in RV-Abruf Grundlagendarstellung.
'
'  Legt an bzw. ergaenzt:
'    - Tabelle   01a_MassnahmenlisteStatus2  (Felder, Beschreibungen, PK)
'    - Beziehung rel_Status2_Massnahme       (1:n unter 01_Massnahmenliste)
'    - Abfrage   Status2_Massnahme_Summe     (aus Abfragen\)
'    - Abfragen  RV-Abruf ...                (aus Abfragen\Berichte\)
'    - Formular  sfrm_Massnahme_Status2      Datenblatt der Positionen
'    - Formular  frm_Massnahmen_Status2      Auswahl + Summen
'
'  Alle Prozeduren sind wiederholbar (idempotent): was schon existiert,
'  wird uebersprungen bzw. aktualisiert.
'  Modul ist absichtlich rein ASCII - Umlaute per Chr() (siehe Uml()).
' ==============================================================================

Private Const REPO_PATH As String = "C:\Users\s.kaufmann\OneDrive - Delta Group\91_Prototypen\12_AccessSSoT-KTQ\"

Private Const T_S2 As String = "01a_MassnahmenlisteStatus2"
Private Const Q_SUMME As String = "Status2_Massnahme_Summe"
Private Const F_SUB As String = "sfrm_Massnahme_Status2"
Private Const F_MAIN As String = "frm_Massnahmen_Status2"

' --- Layout in Twips (locale-unabhaengig, nie cm verwenden) -------------------

Private Const ZH As Long = 300           ' Zeilenhoehe Steuerelement
Private Const LBL_L As Long = 100        ' linke Spalte Bezeichnungsfelder
Private Const CTL_L As Long = 1650       ' linke Spalte Eingabefelder

' ==============================================================================
'  HAUPTEINSTIEG
' ==============================================================================

Public Sub SetupStatus2Komplett()
    ' Fuehrt alle Setup-Schritte in der richtigen Reihenfolge aus.
    ' Reihenfolge ist nicht beliebig:
    '   - die Abfragen brauchen die Tabellenspalten (sonst Fehler 3078),
    '   - das Hauptformular braucht das Unterformular unter seinem Endnamen.
    On Error GoTo ErrHandler

    PruefeIndexMassnahmenliste
    CreateTabelleStatus2
    CreateBeziehungStatus2
    ImportAbfragenStatus2
    CreateFormStatus2Unter
    CreateFormStatus2Haupt

    Debug.Print "OK: SetupStatus2Komplett abgeschlossen"
    MsgBox "Setup Ma" & Uml("ss") & "nahmen Status 2 abgeschlossen." & vbCrLf & vbCrLf & _
           "N" & Uml("ae") & "chste Schritte:" & vbCrLf & _
           "1. Formular " & F_MAIN & " " & Uml("oe") & "ffnen und eine Testposition erfassen." & vbCrLf & _
           "2. Pr" & Uml("ue") & "fen, dass " & Q_SUMME & " die Summe liefert." & vbCrLf & _
           "3. In RV-Abruf Grundlagendarstellung pr" & Uml("ue") & "fen, dass AktuellsterKostenstand" & vbCrLf & _
           "   fuer die Testma" & Uml("ss") & "nahme auf 'Status 2 (Positionen)' springt." & vbCrLf & vbCrLf & _
           "Die RV-Abruf-Berichte zeigen weiterhin PP_BD6_Wert. Das Umbinden" & vbCrLf & _
           "auf PP_Aktuell_Wert / Risiko_Aktuell_Wert ist ein eigener Schritt im Berichtsentwurf." & vbCrLf & vbCrLf & _
           "Details im Direktbereich (Strg+G).", vbInformation
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in SetupStatus2Komplett"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

' ==============================================================================
'  SCHRITT 1: Diagnose - traegt 01_Massnahmenliste.ID einen eindeutigen Index?
' ==============================================================================

Public Sub PruefeIndexMassnahmenliste()
    ' Ein Autowert-Feld ist inhaltlich eindeutig, hat aber NICHT automatisch
    ' einen eindeutigen Index. Ohne ihn scheitert db.Relations.Append mit
    ' "Kein eindeutiger Index fuer das Bezugsfeld der primaeren Tabelle".
    ' Diese Prozedur misst nur und gibt die Nachruest-Anweisung aus - sie
    ' aendert die Produktivtabelle NICHT.
    On Error GoTo ErrHandler

    Dim db As DAO.Database
    Dim td As DAO.TableDef
    Dim ix As DAO.Index
    Dim hatEindeutig As Boolean

    Set db = CurrentDb()
    Set td = db.TableDefs(ML())

    Debug.Print "--- Index-Diagnose " & ML() & " ---"
    Debug.Print "  Datensaetze:  " & td.RecordCount
    Debug.Print "  ID Autowert:  " & CBool(td.Fields("ID").Attributes And dbAutoIncrField)

    For Each ix In td.Indexes
        Debug.Print "  Index '" & ix.Name & "'  Felder=" & ix.Fields & _
                    "  Primary=" & ix.Primary & "  Unique=" & ix.Unique
        If ix.Unique And InStr(ix.Fields, "ID") > 0 Then hatEindeutig = True
    Next ix

    If hatEindeutig Then
        Debug.Print "  OK: eindeutiger Index auf ID vorhanden, Beziehung ist moeglich."
    Else
        Debug.Print "  ACHTUNG: kein eindeutiger Index auf ID gefunden."
        Debug.Print "  Die Beziehung rel_Status2_Massnahme wird scheitern."
        Debug.Print "  Nachruesten (bewusst NICHT automatisch, da Produktivtabelle):"
        Debug.Print "    CurrentDb.Execute ""CREATE UNIQUE INDEX idx_ML_ID ON [" & ML() & "] (ID) WITH PRIMARY;"""
        Debug.Print "  Scheitert das, gibt es Duplikate oder Nullwerte in ID - dann"
        Debug.Print "  erst bereinigen. Ohne Beziehung fehlt nur die Loeschweitergabe;"
        Debug.Print "  Required=True auf Massnahme_ID schuetzt den Datenbestand trotzdem."
    End If

    Debug.Print "OK: PruefeIndexMassnahmenliste abgeschlossen"
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in PruefeIndexMassnahmenliste"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

' ==============================================================================
'  SCHRITT 2: Tabelle 01a_MassnahmenlisteStatus2
' ==============================================================================

Public Sub CreateTabelleStatus2()
    ' Legt die Tabelle an, falls sie fehlt, und ergaenzt in jedem Fall die
    ' fehlenden Felder. Ausgangslage im Projekt: die Tabelle existiert bereits,
    ' traegt aber noch keine Fachfelder.
    On Error GoTo ErrHandler

    Dim db As DAO.Database
    Dim td As DAO.TableDef

    Set db = CurrentDb()

    If Not TableExists(T_S2) Then
        ' TEXT ohne Laengenangabe bedeutet in der Jet-DDL MEMO, nicht Text(255) -
        ' deshalb steht bei jedem Kurztextfeld eine Laenge.
        db.Execute "CREATE TABLE [" & T_S2 & "] (" & _
                   "ID COUNTER CONSTRAINT PK_Status2 PRIMARY KEY);", dbFailOnError
        db.TableDefs.Refresh
        Debug.Print "  Tabelle angelegt: " & T_S2
    Else
        Debug.Print "  Tabelle war schon vorhanden: " & T_S2
    End If

    EnsureIDSpalte

    ' Kein FieldExists() als Vorpruefung: die Auflistungspruefung hat sich im
    ' Projekt als unzuverlaessig erwiesen (meldete Felder als vorhanden, obwohl
    ' sie fehlten). Stattdessen ALTER TABLE ausfuehren und ein bereits
    ' vorhandenes Feld am Fehlercode erkennen - 3380 bzw. 3191 sind kein Fehler.
    AddSpalte "Massnahme_ID", "LONG"
    AddSpalte "Positionsnummer", "TEXT(50)"
    AddSpalte "Kurztext", "TEXT(255)"
    AddSpalte "Langtext", "LONGTEXT"
    AddSpalte "Menge", "DOUBLE"
    AddSpalte "Einheit", "TEXT(20)"
    AddSpalte "PB01_24_EHP", "CURRENCY"
    AddSpalte "PB01_24_Nebenkosten", "CURRENCY"
    AddSpalte "Risiko_Prozentsatz", "DOUBLE"
    AddSpalte "Menge_Qualitaet", "TEXT(255)"
    RenameSpalteAnmerkung
    AddSpalte "AnmerkungQualitaet", "TEXT(255)"

    EnsurePrimaerschluessel

    ' Database-Instanz bewusst neu holen: eine vor dem ALTER TABLE geholte
    ' Instanz liefert eine veraltete Fields-Auflistung (Fehler 3265).
    Set db = CurrentDb()
    Set td = db.TableDefs(T_S2)

    SetzeFeldeigenschaften td

    Debug.Print "OK: CreateTabelleStatus2 abgeschlossen"
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in CreateTabelleStatus2"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

Private Sub SetzeFeldeigenschaften(td As DAO.TableDef)
    ' Beschreibungen und Anzeigeeigenschaften. Die Beschreibungen sind
    ' wortgleich zu Feldnamen_Uebersicht.txt - Access ist die Quelle fuer die
    ' naechste Extraktion, deshalb muessen beide uebereinstimmen.
    Dim sM As String
    sM = "Ma" & Uml("ss") & "nahme"

    SetFeldBeschreibung td, "ID", "Automatisch vergebene Datensatz-ID"

    SetFeldBeschreibung td, "Massnahme_ID", _
        "Verweis auf " & ML() & ".ID. Pflichtfeld - eine Position ohne " & sM & " ist ung" & Uml("ue") & "ltig."
    SetFeldPflicht td, "Massnahme_ID"

    SetFeldBeschreibung td, "Positionsnummer", _
        "LV-Positionsnummer innerhalb der " & sM & ". F" & Uml("ue") & "hrende Nullen verwenden, " & _
        "sonst sortiert Text 10 vor 9."

    SetFeldBeschreibung td, "Kurztext", _
        "Kurzbezeichnung der Position (Spalte im Datenblatt)."

    SetFeldBeschreibung td, "Langtext", _
        "Ausf" & Uml("ue") & "hrliche Leistungsbeschreibung."

    SetFeldBeschreibung td, "Menge", "Menge der Position."
    SetFeldProp2 td, "Menge", "DecimalPlaces", dbByte, 2

    SetFeldBeschreibung td, "Einheit", _
        "Mengeneinheit (Stk, m" & Uml("2") & ", m" & Uml("3") & ", lfm, kg, t, psch, h)."
    SetFeldProp2 td, "Einheit", "DisplayControl", dbInteger, acComboBox
    SetFeldProp2 td, "Einheit", "RowSourceType", dbText, "Value List"
    SetFeldProp2 td, "Einheit", "RowSource", dbText, EinheitenListe()
    ' LimitToList bewusst False: neue Einheiten muessen ohne Setup-Lauf moeglich
    ' bleiben. Zulaessig, weil die Werteliste nur eine Spalte hat (vgl. B-02).
    SetFeldProp2 td, "Einheit", "LimitToList", dbBoolean, False

    SetFeldBeschreibung td, "PB01_24_EHP", _
        "Einheitshauptpreis der Position, Preisbasis 01/24. Andere Preisbasis vorher " & _
        "zur" & Uml("ue") & "ckrechnen - sonst ist der Vergleich mit " & sM & "_PP-BD6 falsch."
    SetFeldProp2 td, "PB01_24_EHP", "Format", dbText, "Currency"

    SetFeldBeschreibung td, "PB01_24_Nebenkosten", _
        "Nebenkosten der Position als absoluter Betrag, Preisbasis 01/24."
    SetFeldProp2 td, "PB01_24_Nebenkosten", "Format", dbText, "Currency"

    SetFeldBeschreibung td, "Risiko_Prozentsatz", _
        "Risikosatz der Position (0-1), analog " & sM & "_ProjektrisikoProzentsatz. Standard 0%."
    SetFeldProp2 td, "Risiko_Prozentsatz", "DefaultValue", dbText, "0"
    SetFeldProp2 td, "Risiko_Prozentsatz", "Format", dbText, "Percent"

    SetFeldBeschreibung td, "Menge_Qualitaet", _
        "Qualitative Einschaetzung der Mengenangabe dieser Position (analog " & sM & "_Menge_Qualitaet)."

    SetFeldBeschreibung td, "AnmerkungQualitaet", _
        "Freitext zu Annahmen und R" & Uml("ue") & "ckfragen zu Menge/Qualit" & Uml("ae") & "t dieser Position."
End Sub

Private Sub RenameSpalteAnmerkung()
    ' Anmerkung -> AnmerkungQualitaet, analog zum gleichnamigen Feld in
    ' 01_Massnahmenliste. Idempotent: laeuft nur, wenn das alte Feld noch da
    ' ist und das neue noch nicht - sonst waere ein zweiter Lauf ein Fehler.
    ' DAO-Rename statt "ALTER TABLE ... RENAME COLUMN": Letzteres liefert in
    ' dieser Jet-Engine Fehler 3293 (Syntaxfehler) - RENAME COLUMN wird nicht
    ' von jeder Access-/Jet-Version unterstuetzt.
    Dim db As DAO.Database
    Dim td As DAO.TableDef
    Dim hatAlt As Boolean
    Dim hatNeu As Boolean
    Dim hatNeuMitDaten As Boolean
    Dim f As DAO.Field

    Set db = CurrentDb()
    Set td = db.TableDefs(T_S2)

    For Each f In td.Fields
        If StrComp(f.Name, "Anmerkung", vbTextCompare) = 0 Then hatAlt = True
        If StrComp(f.Name, "AnmerkungQualitaet", vbTextCompare) = 0 Then hatNeu = True
    Next f

    If Not hatAlt Then
        ' Kein Altfeld (mehr) vorhanden - nichts umzubenennen. AddSpalte legt
        ' AnmerkungQualitaet an, falls sie noch fehlt.
        Exit Sub
    End If

    If hatNeu Then
        ' AnmerkungQualitaet existiert bereits UND Anmerkung ist noch da: das
        ' ist der Rest eines fehlgeschlagenen Rename-Versuchs (3293), bei dem
        ' AddSpalte die Zielspalte leer nachgelegt hat. Erst pruefen, ob sie
        ' wirklich leer ist - sonst wuerden echte Daten durch das Umbenennen
        ' unten stillschweigend verworfen.
        If Nz(DCount("*", "[" & T_S2 & "]", "[AnmerkungQualitaet] Is Not Null And [AnmerkungQualitaet]<>''"), 0) > 0 Then
            Debug.Print "  WARNUNG: Anmerkung UND AnmerkungQualitaet mit Daten vorhanden - " & _
                        "manuell pruefen, kein automatisches Zusammenfuehren."
            Exit Sub
        End If
        db.TableDefs.Refresh
        Set td = db.TableDefs(T_S2)
        On Error Resume Next
        db.Execute "ALTER TABLE [" & T_S2 & "] DROP COLUMN [AnmerkungQualitaet];", dbFailOnError
        If Err.Number <> 0 Then
            Debug.Print "  WARNUNG: leere AnmerkungQualitaet konnte nicht entfernt werden (" & _
                        Err.Number & " " & Err.Description & ") - Rename wird uebersprungen."
            Err.Clear
            On Error GoTo 0
            Exit Sub
        End If
        On Error GoTo 0
        db.TableDefs.Refresh
    End If

    Set td = db.TableDefs(T_S2)
    On Error Resume Next
    td.Fields("Anmerkung").Name = "AnmerkungQualitaet"
    If Err.Number <> 0 Then
        Debug.Print "  WARNUNG: Umbenennen Anmerkung -> AnmerkungQualitaet fehlgeschlagen (" & _
                    Err.Number & " " & Err.Description & ")"
        Err.Clear
    Else
        Debug.Print "  Feld umbenannt:           Anmerkung -> AnmerkungQualitaet"
    End If
    On Error GoTo 0
End Sub

Private Function EinheitenListe() As String
    ' Werteliste fuer Einheit. Trennzeichen ist das Semikolon - das ist eine
    ' Eigenschaftsliste, kein Ausdruck (dort gilt weiterhin das Komma).
    EinheitenListe = "Stk;m" & Uml("2") & ";m" & Uml("3") & ";lfm;m;kg;t;psch;h;pa"
End Function

Private Sub EnsureIDSpalte()
    ' Stellt sicher, dass ein Feld ID existiert. Bewusst kein AddSpalte:
    ' ein zweiter COUNTER in derselben Tabelle liefert einen anderen
    ' Fehlercode als 3380 und wuerde als Warnung durchrauschen.
    Dim db As DAO.Database
    Dim td As DAO.TableDef
    Dim f As DAO.Field
    Dim gefunden As Boolean

    Set db = CurrentDb()
    Set td = db.TableDefs(T_S2)

    For Each f In td.Fields
        If StrComp(f.Name, "ID", vbTextCompare) = 0 Then gefunden = True
    Next f

    If gefunden Then
        Debug.Print "  Feld war schon vorhanden: ID"
        Exit Sub
    End If

    On Error Resume Next
    db.Execute "ALTER TABLE [" & T_S2 & "] ADD COLUMN [ID] COUNTER;", dbFailOnError
    If Err.Number <> 0 Then
        Debug.Print "  WARNUNG: Feld 'ID' nicht angelegt (" & Err.Number & " " & Err.Description & ")"
        Err.Clear
    Else
        Debug.Print "  Feld angelegt:            ID (COUNTER)"
    End If
    On Error GoTo 0
End Sub

Private Sub AddSpalte(sFeld As String, sTyp As String)
    ' Ergaenzt eine Spalte. 3380/3191 = Feld war schon vorhanden, kein Fehler.
    Dim db As DAO.Database
    Dim lErr As Long
    Dim sErr As String

    Set db = CurrentDb()

    On Error Resume Next
    db.Execute "ALTER TABLE [" & T_S2 & "] ADD COLUMN [" & sFeld & "] " & sTyp & ";", dbFailOnError
    lErr = Err.Number
    sErr = Err.Description
    Err.Clear
    On Error GoTo 0

    Select Case lErr
        Case 0
            Debug.Print "  Feld angelegt:            " & sFeld & " (" & sTyp & ")"
        Case 3380, 3191
            Debug.Print "  Feld war schon vorhanden: " & sFeld
        Case Else
            Debug.Print "  WARNUNG: Feld '" & sFeld & "' nicht angelegt (" & lErr & " " & sErr & ")"
    End Select
End Sub

Private Sub EnsurePrimaerschluessel()
    ' Legt den Primaerschluessel auf ID an, falls die Tabelle keinen hat
    ' (Fall: Tabelle wurde von Hand ohne PK angelegt). Unkritisch, weil die
    ' Tabelle beim Setup leer ist.
    Dim db As DAO.Database
    Dim td As DAO.TableDef
    Dim ix As DAO.Index
    Dim hatPK As Boolean

    Set db = CurrentDb()
    Set td = db.TableDefs(T_S2)

    For Each ix In td.Indexes
        If ix.Primary Then hatPK = True
    Next ix

    If hatPK Then
        Debug.Print "  Primaerschluessel war schon vorhanden"
        Exit Sub
    End If

    On Error Resume Next
    db.Execute "CREATE UNIQUE INDEX PK_Status2 ON [" & T_S2 & "] (ID) WITH PRIMARY;", dbFailOnError
    If Err.Number <> 0 Then
        Debug.Print "  WARNUNG: Primaerschluessel nicht angelegt (" & Err.Number & " " & Err.Description & ")"
        Err.Clear
    Else
        Debug.Print "  Primaerschluessel angelegt: PK_Status2 (ID)"
    End If
    On Error GoTo 0
End Sub

' ==============================================================================
'  SCHRITT 3: Beziehung 1:n
' ==============================================================================

Public Sub CreateBeziehungStatus2()
    ' Loeschweitergabe ist hier gewollt: eine Position ohne ihre Massnahme
    ' hat keine Bedeutung.
    On Error GoTo ErrHandler

    AddRelation "rel_Status2_Massnahme", ML(), "ID", T_S2, "Massnahme_ID"

    Debug.Print "OK: CreateBeziehungStatus2 abgeschlossen"
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in CreateBeziehungStatus2"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

' ==============================================================================
'  SCHRITT 4: Abfragen
' ==============================================================================

Public Sub ImportAbfragenStatus2()
    ' Status2_Massnahme_Summe liegt in Abfragen\ und wird vom Pull erfasst -
    ' beim ERSTEN Pull scheitert der Import aber, weil die Tabellenspalten noch
    ' fehlen. Deshalb hier erneut, nachdem CreateTabelleStatus2 gelaufen ist.
    '
    ' Die RV-Abruf-Abfragen liegen in Abfragen\Berichte\ und werden vom
    ' Pull grundsaetzlich nicht erfasst. Sie muessen hier mit, weil die
    ' Basisabfrage jetzt auf Status2_Massnahme_Summe joint - ein Alleinlauf von
    ' modSetupFelder.CreateAbfrageRVAbruf wuerde sonst an Fehler 3078 scheitern.
    On Error GoTo ErrHandler

    ImportQueryFromRepo Q_SUMME, ""
    ImportQueryFromRepo "RV-Abruf Grundlagendarstellung", "Berichte"
    ImportQueryFromRepo "RV-Abruf Grundlagendarstellung - nur Bauma" & Uml("ss") & "nahmen", "Berichte"
    ImportQueryFromRepo "ARP-01 - RV-Abruf Grundlagendarstellung", "Berichte"
    ImportQueryFromRepo "UEGARP-02 - RV-Abruf Grundlagendarstellung", "Berichte"
    ImportQueryFromRepo "RV-Abruf Status2 Positionen", "Berichte"
    ImportQueryFromRepo "RV-Abruf Status2 Vergleich", "Berichte"

    Debug.Print "OK: ImportAbfragenStatus2 abgeschlossen"
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in ImportAbfragenStatus2"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

Private Sub ImportQueryFromRepo(sQName As String, sUnterordner As String)
    ' Liest Abfragen\[<sUnterordner>\]<sQName>.txt und legt die Abfrage an bzw.
    ' ueberschreibt sie. Anders als modGitSync.ImportQueries wird ein Fehler
    ' hier NICHT verschluckt - ein stiller Nicht-Import waere hier fatal.
    ' Bewusst modullokal: die Setup-Module halten je eine eigene private Kopie,
    ' damit sie unabhaengig voneinander einspielbar bleiben.
    On Error GoTo ErrHandler

    Dim db As DAO.Database
    Dim qd As DAO.QueryDef
    Dim fPath As String
    Dim iFile As Integer
    Dim zeile As String
    Dim sql As String
    Dim fso As Object
    Dim lErr As Long
    Dim sErr As String

    If Len(sUnterordner) > 0 Then
        fPath = REPO_PATH & "Abfragen\" & sUnterordner & "\" & sQName & ".txt"
    Else
        fPath = REPO_PATH & "Abfragen\" & sQName & ".txt"
    End If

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
    iFile = 0
    sql = Trim(sql)

    Set db = CurrentDb()

    On Error Resume Next
    Set qd = db.QueryDefs(sQName)
    If Err.Number = 0 Then
        Err.Clear
        qd.sql = sql
        lErr = Err.Number
        sErr = Err.Description
        Err.Clear
        On Error GoTo ErrHandler
        If lErr = 0 Then
            Debug.Print "  Abfrage aktualisiert: " & sQName
        Else
            Debug.Print "  FEHLER beim Aktualisieren von '" & sQName & "': " & lErr & " " & sErr
            Debug.Print "           Die ALTE SQL steht weiterhin in Access."
        End If
    Else
        Err.Clear
        db.CreateQueryDef sQName, sql
        lErr = Err.Number
        sErr = Err.Description
        Err.Clear
        On Error GoTo ErrHandler
        If lErr = 0 Then
            Debug.Print "  Abfrage neu erstellt:  " & sQName
        Else
            Debug.Print "  FEHLER beim Erstellen von '" & sQName & "': " & lErr & " " & sErr
        End If
    End If
    Exit Sub

ErrHandler:
    Debug.Print "FEHLER in ImportQueryFromRepo (" & sQName & ")"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
    If iFile > 0 Then Close #iFile
End Sub

' ==============================================================================
'  SCHRITT 5: Unterformular sfrm_Massnahme_Status2 (Datenblatt der Positionen)
' ==============================================================================

Public Sub CreateFormStatus2Unter()
    ' Datenblatt-Unterformular. Die Spaltenreihenfolge im Datenblatt folgt der
    ' Erstellungsreihenfolge der Steuerelemente, deshalb werden sie in genau
    ' der gewuenschten Reihenfolge und mit aufsteigendem Left erzeugt.
    On Error GoTo ErrHandler

    Dim frm As Form
    Dim ctl As Control
    Dim sTemp As String

    If FormExists(F_SUB) Then
        Debug.Print "  Formular war schon vorhanden: " & F_SUB & " (Code wird aktualisiert)"
        DoCmd.OpenForm F_SUB, acDesign, , , , acHidden
        Set frm = Forms(F_SUB)
        ErgaenzeFelderStatus2Unter frm
        InsertFormCode frm, F_SUB
        DoCmd.Close acForm, F_SUB, acSaveYes
        Debug.Print "OK: CreateFormStatus2Unter abgeschlossen (Code aktualisiert)"
        Exit Sub
    End If

    Set frm = CreateForm()
    sTemp = frm.Name

    frm.RecordSource = T_S2
    frm.DefaultView = 2               ' Datenblatt - richtig fuer 50 Positionen
    frm.ViewsAllowed = 3              ' Formular + Datenblatt
    frm.HasModule = True
    frm.OrderBy = "Positionsnummer"
    frm.OrderByOn = True

    NeuFeld sTemp, "Positionsnummer", 100, 1400
    NeuFeld sTemp, "Kurztext", 1550, 4000
    NeuFeld sTemp, "Menge", 5600, 900

    Set ctl = CreateControl(sTemp, acComboBox, acDetail, "", "Einheit", 6550, 100, 900, ZH)
    ctl.Name = "Einheit"
    ctl.RowSourceType = "Value List"
    ctl.RowSource = EinheitenListe()
    ctl.LimitToList = False

    NeuFeld sTemp, "PB01_24_EHP", 7500, 1300

    ' Berechnet, nicht gespeichert. Der Steuerelementname ist im Datenblatt die
    ' Spaltenueberschrift (es gibt kein Bezeichnungsfeld) - deshalb "PP" und
    ' "Positionssumme", nicht txtPP.
    ' Funktionsnamen englisch, Argumenttrenner Komma: aus VBA gesetzte Ausdruecke
    ' erwartet Access in der englischen Kanonform.
    Set ctl = CreateControl(sTemp, acTextBox, acDetail, "", "", 8850, 100, 1400, ZH)
    ctl.Name = "PP"
    ctl.ControlSource = "=Nz([Menge],0)*Nz([PB01_24_EHP],0)"
    ctl.Format = "Currency"
    ctl.Locked = True

    NeuFeld sTemp, "PB01_24_Nebenkosten", 10300, 1400

    Set ctl = CreateControl(sTemp, acTextBox, acDetail, "", "", 11750, 100, 1500, ZH)
    ctl.Name = "Positionssumme"
    ctl.ControlSource = "=Nz([Menge],0)*Nz([PB01_24_EHP],0)+Nz([PB01_24_Nebenkosten],0)"
    ctl.Format = "Currency"
    ctl.Locked = True

    NeuFeld sTemp, "Langtext", 13300, 4000

    Set ctl = CreateControl(sTemp, acTextBox, acDetail, "", "Risiko_Prozentsatz", 17350, 100, 1200, ZH)
    ctl.Name = "Risiko_Prozentsatz"
    ctl.Format = "Percent"

    NeuFeld sTemp, "Menge_Qualitaet", 18600, 2000
    NeuFeld sTemp, "AnmerkungQualitaet", 20650, 3000

    ' Massnahme_ID muss als Steuerelement existieren, damit der Formularcode
    ' sie lesen und im BeforeInsert setzen kann. Im Datenblatt ausgeblendet.
    Set ctl = NeuFeld(sTemp, "Massnahme_ID", 23700, 900)
    On Error Resume Next
    ctl.ColumnHidden = True
    Err.Clear
    On Error GoTo ErrHandler

    frm.Section(acDetail).Height = 400

    InsertFormCode frm, F_SUB

    DoCmd.Close acForm, sTemp, acSaveYes
    DoCmd.Rename F_SUB, acForm, sTemp

    Debug.Print "  Formular angelegt: " & F_SUB
    Debug.Print "OK: CreateFormStatus2Unter abgeschlossen"
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in CreateFormStatus2Unter"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

Private Sub ErgaenzeFelderStatus2Unter(frm As Form)
    ' Ergaenzt die drei neuen Felder in einem bereits bestehenden Formular,
    ' ohne die vorhandenen Steuerelemente (und damit erfasste Daten) anzutasten.
    ' Reihenfolge/Position ist hier zweitrangig - Access haengt neue
    ' Datenblattspalten ans Ende, das reicht fuer ein Nachruesten.
    On Error GoTo ErrHandler

    Dim ctl As Control
    Dim sForm As String
    sForm = frm.Name

    If ControlExists(frm, "Anmerkung") And Not ControlExists(frm, "AnmerkungQualitaet") Then
        frm.Controls("Anmerkung").Name = "AnmerkungQualitaet"
        Debug.Print "  Steuerelement umbenannt: Anmerkung -> AnmerkungQualitaet"
    End If

    If Not ControlExists(frm, "Risiko_Prozentsatz") Then
        Set ctl = CreateControl(sForm, acTextBox, acDetail, "", "Risiko_Prozentsatz", 17350, 100, 1200, ZH)
        ctl.Name = "Risiko_Prozentsatz"
        ctl.Format = "Percent"
        Debug.Print "  Steuerelement angelegt:  Risiko_Prozentsatz"
    End If

    If Not ControlExists(frm, "Menge_Qualitaet") Then
        NeuFeld sForm, "Menge_Qualitaet", 18600, 2000
        Debug.Print "  Steuerelement angelegt:  Menge_Qualitaet"
    End If

    If Not ControlExists(frm, "AnmerkungQualitaet") Then
        NeuFeld sForm, "AnmerkungQualitaet", 20650, 3000
        Debug.Print "  Steuerelement angelegt:  AnmerkungQualitaet"
    End If

    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in ErgaenzeFelderStatus2Unter"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

Private Function ControlExists(frm As Form, sName As String) As Boolean
    Dim ctl As Control
    On Error Resume Next
    Set ctl = frm.Controls(sName)
    ControlExists = (Err.Number = 0)
    Err.Clear
End Function

Private Function NeuFeld(sForm As String, sFeld As String, lLeft As Long, _
                         lBreite As Long) As Control
    ' Gebundenes Textfeld ohne Bezeichnungsfeld; Name = Feldname, damit die
    ' Spaltenueberschrift im Datenblatt stimmt.
    Dim c As Control
    Set c = CreateControl(sForm, acTextBox, acDetail, "", sFeld, lLeft, 100, lBreite, ZH)
    c.Name = sFeld
    Set NeuFeld = c
End Function

' ==============================================================================
'  SCHRITT 6: Hauptformular frm_Massnahmen_Status2 (Auswahl + Summen)
' ==============================================================================

Public Sub CreateFormStatus2Haupt()
    ' Ungebundenes Formular: die drei Kombis sind reine Auswahl, das
    ' Unterformular haengt per LinkMasterFields an cboMassnahme.
    ' Alle Steuerelemente liegen in acDetail - CreateForm() liefert einen
    ' Kopfbereich mit Hoehe 0 und Visible=False, und bei einem ungebundenen
    ' Formular gibt es genau einen "Datensatz". Das spart die Abschnitts-
    ' Akrobatik ohne funktionalen Verlust.
    On Error GoTo ErrHandler

    Dim frm As Form
    Dim ctl As Control
    Dim sTemp As String

    If FormExists(F_MAIN) Then
        Debug.Print "  Formular war schon vorhanden: " & F_MAIN & " (Code wird aktualisiert)"
        DoCmd.OpenForm F_MAIN, acDesign, , , , acHidden
        Set frm = Forms(F_MAIN)
        InsertFormCode frm, F_MAIN
        DoCmd.Close acForm, F_MAIN, acSaveYes
        Debug.Print "OK: CreateFormStatus2Haupt abgeschlossen (Code aktualisiert)"
        Exit Sub
    End If

    Set frm = CreateForm()
    sTemp = frm.Name

    frm.HasModule = True
    frm.RecordSelectors = False
    frm.NavigationButtons = False
    frm.Caption = "Ma" & Uml("ss") & "nahmen Status 2 - Positionen erfassen"

    ' --- Auswahlkaskade ------------------------------------------------------
    NeuLabel sTemp, "Region", LBL_L, 120, 1450
    Set ctl = NeuKombi(sTemp, "cboRegion", CTL_L, 120, 3000)
    ctl.RowSource = SqlRegionen()

    NeuLabel sTemp, "Standort", LBL_L, 480, 1450
    Set ctl = NeuKombi(sTemp, "cboStandort", CTL_L, 480, 4600)
    ctl.RowSource = SqlStandorte("")

    NeuLabel sTemp, "Ma" & Uml("ss") & "nahme", LBL_L, 840, 1450
    Set ctl = NeuKombi(sTemp, "cboMassnahme", CTL_L, 840, 7000)
    ctl.RowSource = SqlMassnahmen("")
    ctl.ColumnCount = 3
    ctl.ColumnWidths = "0;850;5670"   ' Twips - locale-unabhaengig
    ctl.BoundColumn = 1
    ' LimitToList True ist bei verborgener gebundener Spalte zwingend -
    ' False waere unzulaessig, sobald die gebundene nicht die erste sichtbare
    ' Spalte ist (Fehlerklasse aus Backlog B-02).
    ctl.LimitToList = True

    ' --- Summenzeile ---------------------------------------------------------
    NeuLabel sTemp, "Sch" & Uml("ae") & "tzung BD6", LBL_L, 1280, 1450
    NeuAnzeige sTemp, "txtSchaetzung", CTL_L, 1280, 1800, "Currency"

    NeuLabel sTemp, "Summe Positionen", 3550, 1280, 1900
    NeuAnzeige sTemp, "txtSummePositionen", 5500, 1280, 1800, "Currency"

    NeuLabel sTemp, "Abweichung", 7400, 1280, 1300
    NeuAnzeige sTemp, "txtAbweichung", 8750, 1280, 1200, "Percent"

    Set ctl = NeuLabel(sTemp, "Positionen ersetzen die Sch" & Uml("ae") & "tzung: sobald hier Zeilen " & _
                              "stehen, rechnen die Auswertungen mit der Positionssumme.", _
                       LBL_L, 1660, 12000)
    ctl.Name = "lblHinweis"

    ' --- Unterformular -------------------------------------------------------
    Set ctl = CreateControl(sTemp, acSubform, acDetail, "", "", LBL_L, 2000, 14000, 6000)
    ctl.Name = "sfrmStatus2"
    ' Reihenfolge zwingend: SourceObject zuerst. Das Zuweisen loest Access'
    ' automatische Verknuepfungserkennung aus und wuerde vorher gesetzte
    ' Link-Eigenschaften ueberschreiben.
    ctl.SourceObject = F_SUB
    ctl.LinkMasterFields = "cboMassnahme"
    ctl.LinkChildFields = "Massnahme_ID"

    frm.Section(acDetail).Height = 8100
    frm.Width = 14300

    InsertFormCode frm, F_MAIN

    DoCmd.Close acForm, sTemp, acSaveYes
    DoCmd.Rename F_MAIN, acForm, sTemp

    Debug.Print "  Formular angelegt: " & F_MAIN
    Debug.Print "OK: CreateFormStatus2Haupt abgeschlossen"
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in CreateFormStatus2Haupt"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub

' --- RowSource-Bausteine, auch vom Formularcode genutzt -----------------------
'     Public, weil der Formularcode in Form_frm_Massnahmen_Status2 dieselben
'     Abfragen zum Requeryen braucht und sie nicht doppelt tragen soll.

Public Function SqlRegionen() As String
    SqlRegionen = "SELECT DISTINCT s.Region FROM 00_Standortbezeichnung AS s " & _
                  "WHERE s.Region Is Not Null And Trim(s.Region)<>"""" " & _
                  "And Trim(s.Region)<>""" & Uml("Ue") & "bergeordnete Positionen"" " & _
                  "ORDER BY s.Region;"
End Function

Public Function SqlStandorte(sRegion As String) As String
    ' Ohne Region: alle Standorte. Das Formular bleibt so auch bedienbar, wenn
    ' die Region noch nicht gewaehlt ist.
    Dim s As String
    s = "SELECT DISTINCT Trim(s.[TypStandortname]) AS TypStandortname " & _
        "FROM 00_Standortbezeichnung AS s " & _
        "WHERE s.TypStandortname Is Not Null And Trim(s.TypStandortname)<>"""" " & _
        "And InStr(Trim(s.TypStandortname),""" & Uml("Ue") & "bergeordnet"")=0 "
    If Len(sRegion) > 0 Then
        s = s & "And Trim(s.Region)=""" & Replace(sRegion, """", """""") & """ "
    End If
    SqlStandorte = s & "ORDER BY Trim(s.[TypStandortname]);"
End Function

Public Function SqlMassnahmen(sStandort As String) As String
    ' Spalte 1 ist die numerische ID und wird per ColumnWidths "0;..." verborgen.
    Dim s As String
    s = "SELECT p.ID, p.[Ma" & Uml("ss") & "nahme_Chronologisch], " & _
        "p.[Ma" & Uml("ss") & "nahme_Ma" & Uml("ss") & "nahme] FROM " & ML() & " AS p "
    If Len(sStandort) > 0 Then
        s = s & "WHERE Trim(p.[TypStandortname])=""" & Replace(sStandort, """", """""") & """ "
    End If
    SqlMassnahmen = s & "ORDER BY p.[Ma" & Uml("ss") & "nahme_Chronologisch];"
End Function

' --- Steuerelement-Fabriken --------------------------------------------------

Private Function NeuLabel(sForm As String, sText As String, lLeft As Long, _
                          lTop As Long, lBreite As Long) As Control
    ' Ein Bezeichnungsfeld ohne Caption wirft beim Speichern eine Warnung -
    ' deshalb notfalls ein Leerzeichen.
    Dim c As Control
    Set c = CreateControl(sForm, acLabel, acDetail, "", "", lLeft, lTop, lBreite, 240)
    If Len(sText) = 0 Then
        c.Caption = " "
    Else
        c.Caption = sText
    End If
    Set NeuLabel = c
End Function

Private Function NeuKombi(sForm As String, sName As String, lLeft As Long, _
                          lTop As Long, lBreite As Long) As Control
    Dim c As Control
    Set c = CreateControl(sForm, acComboBox, acDetail, "", "", lLeft, lTop, lBreite, ZH)
    c.Name = sName
    c.RowSourceType = "Table/Query"
    Set NeuKombi = c
End Function

Private Function NeuAnzeige(sForm As String, sName As String, lLeft As Long, _
                            lTop As Long, lBreite As Long, sFormat As String) As Control
    ' Ungebundenes Anzeigefeld. Wird per VBA befuellt, NICHT per ControlSource:
    ' "=DSum(...)" liefert bei leerer Massnahmenauswahl das Kriterium
    ' "Massnahme_ID=" und damit Jet-Fehler 3075 als #Fehler im Steuerelement.
    Dim c As Control
    Set c = CreateControl(sForm, acTextBox, acDetail, "", "", lLeft, lTop, lBreite, ZH)
    c.Name = sName
    c.Locked = True
    c.Format = sFormat
    Set NeuAnzeige = c
End Function

' ==============================================================================
'  HILFSFUNKTIONEN
'  Bewusst modullokal: modSetupFelder, modSetupKostenverfolgung und
'  modBerichtStatusDashboard tragen je eine eigene private Kopie, damit die
'  Setup-Module unabhaengig voneinander einspielbar bleiben.
' ==============================================================================

Private Function ML() As String
    ' "01_Massnahmenliste" mit scharfem S. Als Funktion, weil eine Const
    ' kein Chr() enthalten kann und das Modul reines ASCII bleiben soll.
    ML = "01_Ma" & Uml("ss") & "nahmenliste"
End Function

Private Sub InsertFormCode(frm As Form, sFormName As String)
    ' Ersetzt den Code des Formularmoduls durch den Inhalt der .cls-Datei.
    ' Attribute-Zeilen der VBE werden dabei uebersprungen (wie in modGitSync).
    ' Gegenueber der Vorlage in modSetupKostenverfolgung parametrisiert, weil
    ' hier zwei Formulare zu befuellen sind.
    On Error GoTo ErrHandler

    Dim fPath As String
    Dim iFile As Integer
    Dim zeile As String
    Dim codeStr As String
    Dim skipHeader As Boolean
    Dim fso As Object

    fPath = REPO_PATH & "VBA\Form_" & sFormName & ".cls"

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
            ' VBE-Kopfzeilen ueberspringen
        Else
            skipHeader = False
            codeStr = codeStr & zeile & vbCrLf
        End If
    Loop
    Close #iFile
    iFile = 0

    With frm.Module
        If .CountOfLines > 0 Then .DeleteLines 1, .CountOfLines
        .InsertLines 1, codeStr
    End With

    Debug.Print "  Formularcode eingespielt aus: " & fPath
    Exit Sub
ErrHandler:
    Debug.Print "  WARNUNG: Formularcode nicht eingespielt (" & Err.Number & " " & Err.Description & ")"
    Debug.Print "           Bei Fehler 1004: Trust Center > Makroeinstellungen >"
    Debug.Print "           'Zugriff auf das VBA-Projektobjektmodell vertrauen' aktivieren."
    If iFile > 0 Then Close #iFile
End Sub

Private Sub AddRelation(sName As String, sPrimary As String, sPrimFld As String, _
                        sForeign As String, sForFld As String)
    ' Legt eine Beziehung mit referentieller Integritaet an, falls noch nicht
    ' vorhanden. Schlaegt das fehl (z.B. weil das Primaerfeld kein eindeutiger
    ' Index ist), wird nur gewarnt - die Abfragen funktionieren auch ohne.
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
    Debug.Print "           Siehe Hinweise von PruefeIndexMassnahmenliste."
End Sub

Private Sub SetFeldBeschreibung(td As DAO.TableDef, sFeld As String, sDesc As String)
    On Error Resume Next
    SetFieldProp td.Fields(sFeld), "Description", dbText, sDesc
    If Err.Number <> 0 Then
        Debug.Print "  WARNUNG: Beschreibung fuer '" & sFeld & "' nicht gesetzt (" & _
                    Err.Number & " " & Err.Description & ")"
        Err.Clear
    End If
End Sub

Private Sub SetFeldProp2(td As DAO.TableDef, sFeld As String, sName As String, _
                         iType As Integer, vValue As Variant)
    ' Wie SetFieldProp, loest das Feld aber defensiv auf. Fehlt es (weil ein
    ' ALTER TABLE scheiterte), wird nur gewarnt - sonst wuerde ein einzelnes
    ' fehlendes Feld alle folgenden Eigenschaften mit abbrechen.
    Dim fld As DAO.Field

    On Error Resume Next
    Set fld = td.Fields(sFeld)
    If Err.Number <> 0 Then
        Debug.Print "  WARNUNG: Feld '" & sFeld & "' nicht gefunden, Eigenschaft '" & _
                    sName & "' uebersprungen"
        Err.Clear
        Exit Sub
    End If
    On Error GoTo 0

    SetFieldProp fld, sName, iType, vValue
End Sub

Private Sub SetFeldPflicht(td As DAO.TableDef, sFeld As String)
    ' Required ist eine eingebaute DAO-Eigenschaft, kein benutzerdefiniertes
    ' Property - deshalb direkte Zuweisung statt SetFieldProp.
    ' Das ist der eigentliche Schutz gegen Waisen: referentielle Integritaet
    ' erlaubt Null-Fremdschluessel, verbietet nur nicht existierende Werte.
    On Error Resume Next
    td.Fields(sFeld).Required = True
    If Err.Number <> 0 Then
        Debug.Print "  WARNUNG: Pflichtfeld '" & sFeld & "' nicht gesetzt (" & _
                    Err.Number & " " & Err.Description & ")"
        Err.Clear
    Else
        Debug.Print "  Pflichtfeld gesetzt:      " & sFeld
    End If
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

Private Function TableExists(sName As String) As Boolean
    On Error Resume Next
    Dim td As DAO.TableDef
    Set td = CurrentDb().TableDefs(sName)
    TableExists = (Err.Number = 0)
    Err.Clear
End Function

Private Function FormExists(sName As String) As Boolean
    Dim obj As AccessObject
    For Each obj In CurrentProject.AllForms
        If StrComp(obj.Name, sName, vbTextCompare) = 0 Then
            FormExists = True
            Exit Function
        End If
    Next obj
End Function

Private Function Uml(sKuerzel As String) As String
    ' Liefert Sonderzeichen als Zeichencode, damit dieses Modul reines ASCII bleibt.
    Select Case sKuerzel
        Case "ss": Uml = Chr(223)   ' scharfes S
        Case "Ae": Uml = Chr(196)   ' A-Umlaut gross
        Case "Oe": Uml = Chr(214)   ' O-Umlaut gross
        Case "Ue": Uml = Chr(220)   ' U-Umlaut gross
        Case "ae": Uml = Chr(228)   ' a-Umlaut klein
        Case "oe": Uml = Chr(246)   ' o-Umlaut klein
        Case "ue": Uml = Chr(252)   ' u-Umlaut klein
        Case "2": Uml = Chr(178)    ' hochgestellte 2
        Case "3": Uml = Chr(179)    ' hochgestellte 3
        Case Else: Uml = ""
    End Select
End Function
