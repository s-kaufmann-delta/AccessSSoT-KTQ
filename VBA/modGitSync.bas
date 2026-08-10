Attribute VB_Name = "modGitSync"
Option Compare Database
Option Explicit

' ==============================================================================
'  KONFIGURATION — anpassen falls der Pfad sich aendert
' ==============================================================================
Private Const REPO_PATH As String = _
    "C:\Users\s.kaufmann\OneDrive - Delta Group\91_Prototypen\12_AccessSSoT-KTQ\"
' ==============================================================================

Private Function BasePath() As String
    BasePath = REPO_PATH
End Function

Private Function RepoExists() As Boolean
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    RepoExists = fso.FolderExists(REPO_PATH)
End Function

Private Sub AssertRepoExists()
    If Not RepoExists() Then
        MsgBox "Repo-Pfad nicht gefunden:" & vbCrLf & vbCrLf & _
               REPO_PATH & vbCrLf & vbCrLf & _
               "Moegliche Ursache: Pfad umbenannt oder OneDrive-Sync nicht aktiv." & vbCrLf & _
               "Bitte den Pfad in Modul 'modGitSync' (Konstante REPO_PATH) anpassen.", _
               vbCritical, "Pfad nicht gefunden"
        Err.Raise 9999
    End If
End Sub

' ─── PUBLIC ENTRY POINTS ──────────────────────────────────────────────────────

Public Sub ExportAll()
    On Error GoTo Abbruch
    AssertRepoExists

    Dim log As String
    log = "=== EXPORT " & Format(Now, "YYYY-MM-DD HH:MM:SS") & " ===" & vbCrLf & vbCrLf
    log = log & ExportQueries()
    log = log & ExportMacros()
    log = log & ExportVBAModules()
    MsgBox log, vbInformation, "Export abgeschlossen"
    Exit Sub
Abbruch:
    If Err.Number = 9999 Then Exit Sub   ' Pfad fehlt, Meldung kam schon
    Debug.Print "FEHLER in ExportAll"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
    MsgBox "Export abgebrochen:" & vbCrLf & vbCrLf & _
           Err.Number & " - " & Err.Description, vbCritical, "Fehler"
End Sub

Public Sub ImportAll()
    On Error GoTo Abbruch
    AssertRepoExists

    Dim msg As String
    msg = "Alle Abfragen, Makros und VBA-Module aus den Dateien importieren?" & vbCrLf & _
          "Bestehende Access-Objekte werden ueberschrieben!"
    If MsgBox(msg, vbYesNo + vbExclamation, "Import bestaetigen") <> vbYes Then Exit Sub

    Dim log As String
    log = "=== IMPORT " & Format(Now, "YYYY-MM-DD HH:MM:SS") & " ===" & vbCrLf & vbCrLf
    log = log & ImportQueries()
    log = log & ImportMacros()
    log = log & ImportVBAModules()
    MsgBox log, vbInformation, "Import abgeschlossen"
    Exit Sub
Abbruch:
    If Err.Number = 9999 Then Exit Sub   ' Pfad fehlt, Meldung kam schon
    Debug.Print "FEHLER in ImportAll"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
    MsgBox "Import abgebrochen:" & vbCrLf & vbCrLf & _
           Err.Number & " - " & Err.Description & vbCrLf & vbCrLf & _
           "Bei Fehler 1004 / 'Der programmgesteuerte Zugriff auf das Visual Basic-Projekt " & _
           "ist nicht sicher': Datei > Optionen > Trust Center > Einstellungen fuer das " & _
           "Trust Center > Makroeinstellungen > 'Zugriff auf das VBA-Projektobjektmodell " & _
           "vertrauen' aktivieren.", vbCritical, "Fehler"
End Sub

' ─── QUERIES ──────────────────────────────────────────────────────────────────

Private Function ExportQueries() As String
    Dim db As DAO.Database
    Dim qd As DAO.QueryDef
    Dim fso As Object
    Dim fPath As String
    Dim berPath As String
    Dim iFile As Integer
    Dim count As Integer
    Dim log As String

    Set db = CurrentDb()
    Set fso = CreateObject("Scripting.FileSystemObject")
    EnsureFolder BasePath() & "Abfragen"

    For Each qd In db.QueryDefs
        If Left(qd.name, 1) <> "~" And Left(qd.name, 4) <> "MSys" Then
            ' Liegt die Datei bereits unter Abfragen\Berichte\, dorthin zurueck-
            ' schreiben. Sonst entstuende hier eine zweite Kopie im Wurzelordner;
            ' beim naechsten Pull gewinnt die Wurzelkopie und Berichte\ driftet
            ' still ab.
            berPath = BasePath() & "Abfragen\Berichte\" & SafeName(qd.name) & ".txt"
            If fso.FileExists(berPath) Then
                fPath = berPath
                log = log & "  Q: " & qd.name & "   (Berichte\)" & vbCrLf
            Else
                fPath = BasePath() & "Abfragen\" & SafeName(qd.name) & ".txt"
                log = log & "  Q: " & qd.name & vbCrLf
            End If

            iFile = FreeFile
            Open fPath For Output As #iFile
            Print #iFile, qd.sql
            Close #iFile
            count = count + 1
        End If
    Next qd

    ExportQueries = count & " Abfrage(n) exportiert:" & vbCrLf & log & vbCrLf
End Function

Private Function ImportQueries() As String
    Dim db As DAO.Database
    Dim fso As Object
    Dim folder As Object
    Dim file As Object
    Dim qName As String
    Dim sql As String
    Dim line As String
    Dim iFile As Integer
    Dim count As Integer
    Dim fehler As Integer
    Dim lErr As Long
    Dim sErr As String
    Dim log As String
    Dim qd As DAO.QueryDef

    Set db = CurrentDb()
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folder = fso.GetFolder(BasePath() & "Abfragen")

    For Each file In folder.Files
        If LCase(Right(file.name, 4)) = ".txt" Then
            qName = Left(file.name, Len(file.name) - 4)

            sql = ""
            iFile = FreeFile
            Open file.path For Input As #iFile
            Do While Not EOF(iFile)
                Line Input #iFile, line
                sql = sql & line & vbCrLf
            Loop
            Close #iFile
            sql = Trim(sql)

            ' Fehler beim Setzen der SQL duerfen NICHT verschluckt werden:
            ' scheitert qd.sql (z.B. Fehler 3078, weil eine Basistabelle fehlt),
            ' bleibt die ALTE SQL in Access stehen. Wuerde hier trotzdem "U:"
            ' gemeldet, sieht der Pull erfolgreich aus und tut in Wahrheit nichts.
            On Error Resume Next
            Set qd = db.QueryDefs(qName)
            If Err.Number = 0 Then
                Err.Clear
                qd.sql = sql
                lErr = Err.Number
                sErr = Err.Description
                Err.Clear
                If lErr = 0 Then
                    log = log & "  U: " & qName & vbCrLf
                Else
                    log = log & "  FEHLER: " & qName & " NICHT aktualisiert (" & lErr & ")" & vbCrLf
                    Debug.Print "FEHLER beim Aktualisieren der Abfrage '" & qName & "'"
                    Debug.Print "  Err.Number:      " & lErr
                    Debug.Print "  Err.Description: " & sErr
                    Debug.Print "  Die ALTE SQL steht weiterhin in Access."
                    fehler = fehler + 1
                End If
            Else
                Err.Clear
                db.CreateQueryDef qName, sql
                lErr = Err.Number
                sErr = Err.Description
                Err.Clear
                If lErr = 0 Then
                    log = log & "  N: " & qName & vbCrLf
                Else
                    log = log & "  FEHLER: " & qName & " NICHT erstellt (" & lErr & ")" & vbCrLf
                    Debug.Print "FEHLER beim Erstellen der Abfrage '" & qName & "'"
                    Debug.Print "  Err.Number:      " & lErr
                    Debug.Print "  Err.Description: " & sErr
                    fehler = fehler + 1
                End If
            End If
            On Error GoTo 0
            count = count + 1
        End If
    Next file

    If fehler > 0 Then
        log = log & "  >>> " & fehler & " Abfrage(n) NICHT importiert - Details im Direktbereich (Strg+G)." & vbCrLf
    End If

    ImportQueries = count & " Abfrage(n) importiert:" & vbCrLf & log & vbCrLf
End Function

' ─── MAKROS ───────────────────────────────────────────────────────────────────

Private Function ExportMacros() As String
    Dim obj As AccessObject
    Dim fPath As String
    Dim count As Integer
    Dim log As String

    EnsureFolder BasePath() & "Makros"

    For Each obj In CurrentProject.AllMacros
        fPath = BasePath() & "Makros\" & SafeName(obj.name) & ".txt"
        Application.SaveAsText acMacro, obj.name, fPath
        count = count + 1
        log = log & "  M: " & obj.name & vbCrLf
    Next obj

    ExportMacros = count & " Makro(s) exportiert:" & vbCrLf & log & vbCrLf
End Function

Private Function ImportMacros() As String
    Dim fso As Object
    Dim folder As Object
    Dim file As Object
    Dim mName As String
    Dim count As Integer
    Dim log As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folder = fso.GetFolder(BasePath() & "Makros")

    For Each file In folder.Files
        If LCase(Right(file.name, 4)) = ".txt" Then
            mName = Left(file.name, Len(file.name) - 4)
            Application.LoadFromText acMacro, mName, file.path
            count = count + 1
            log = log & "  M: " & mName & vbCrLf
        End If
    Next file

    ImportMacros = count & " Makro(s) importiert:" & vbCrLf & log & vbCrLf
End Function

' ─── VBA MODULE ───────────────────────────────────────────────────────────────

Private Function ExportVBAModules() As String
    Dim proj As Object
    Dim comp As Object
    Dim fPath As String
    Dim ext As String
    Dim count As Integer
    Dim log As String

    EnsureFolder BasePath() & "VBA"
    Set proj = Application.VBE.ActiveVBProject

    For Each comp In proj.VBComponents
        ext = ""
        Select Case comp.Type
            Case 1: ext = ".bas"
            Case 2: ext = ".cls"
            Case 100
                If comp.CodeModule.CountOfLines > 0 Then ext = ".cls"
        End Select

        If ext <> "" Then
            fPath = BasePath() & "VBA\" & SafeName(comp.name) & ext
            comp.Export fPath
            count = count + 1
            log = log & "  V: " & comp.name & ext & vbCrLf
        End If
    Next comp

    ExportVBAModules = count & " VBA-Modul(e) exportiert:" & vbCrLf & log & vbCrLf
End Function

Private Function ImportVBAModules() As String
    Dim fso As Object
    Dim folder As Object
    Dim file As Object
    Dim proj As Object
    Dim existingComp As Object
    Dim modName As String
    Dim count As Integer
    Dim log As String
    Dim ext As String
    Dim codeStr As String
    Dim vbName As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folder = fso.GetFolder(BasePath() & "VBA")
    Set proj = Application.VBE.ActiveVBProject

    For Each file In folder.Files
        ext = LCase(Right(file.name, 4))
        If ext = ".bas" Or ext = ".cls" Then
            modName = Left(file.name, Len(file.name) - 4)

            If modName = "modGitSync" Then
                log = log & "  SKIP (aktiv): " & modName & vbCrLf
            Else
                ' Nur die Existenzpruefung braucht Resume Next. Jeder Zweig
                ' darunter stellt die Fehlerbehandlung selbst wieder scharf,
                ' damit kein echter Importfehler stillschweigend durchrutscht.
                Set existingComp = Nothing
                On Error Resume Next
                Err.Clear
                Set existingComp = proj.VBComponents(modName)
                If Err.Number = 0 And Not existingComp Is Nothing Then
                    If existingComp.Type = 100 Then
                        ' Form-/Report-Modul: Code in-place ersetzen.
                        ' Vorher pruefen, dass die Datei wirklich zu diesem Modul
                        ' gehoert: Form_sfrm_Massnahme_Vergabe.cls enthielt den
                        ' Code der Eingabemaske und hat beim Import das echte
                        ' Unterformular ueberschrieben - der Compilerfehler zeigte
                        ' dann auf eine Prozedur, die dort nie hingehoerte.
                        vbName = VBNameAusDatei(file.path)
                        If Len(vbName) > 0 And StrComp(vbName, modName, vbTextCompare) <> 0 Then
                            log = log & "  SKIP (VB_Name '" & vbName & "' passt nicht zu '" & _
                                        modName & "'): " & file.name & vbCrLf
                        Else
                            ' Fehlerbehandlung hier scharf stellen: das
                            ' "On Error Resume Next" der Existenzpruefung galt
                            ' bisher weiter. Schlug DeleteLines fehl, wurde das
                            ' verschluckt und InsertLines haengte den Code an den
                            ' bestehenden an - das Formularmodul verdoppelte sich
                            ' bei jedem Pull ("Mehrdeutiger Name").
                            On Error GoTo 0
                            codeStr = ReadModuleCode(file.path)
                            If existingComp.CodeModule.CountOfLines > 0 Then
                                existingComp.CodeModule.DeleteLines 1, _
                                    existingComp.CodeModule.CountOfLines
                            End If
                            If existingComp.CodeModule.CountOfLines > 0 Then
                                ' Leeren hat nicht gegriffen - nicht anhaengen,
                                ' sonst steht der Code danach doppelt drin.
                                log = log & "  SKIP (Modul liess sich nicht leeren, " & _
                                            "Formular geoeffnet?): " & modName & vbCrLf
                            Else
                                existingComp.CodeModule.InsertLines 1, codeStr
                                log = log & "  U: " & modName & vbCrLf
                            End If
                        End If
                    Else
                        On Error GoTo 0
                        proj.VBComponents.Remove existingComp
                        proj.VBComponents.Import file.path
                        log = log & "  R: " & modName & vbCrLf
                    End If
                ElseIf Left(modName, 5) = "Form_" Or Left(modName, 7) = "Report_" Then
                    ' Zugehoeriges Formular/Bericht existiert noch nicht. Ein Import
                    ' wuerde ein freistehendes Klassenmodul anlegen, das spaeter mit
                    ' dem echten Formularmodul kollidiert - deshalb ueberspringen.
                    Err.Clear
                    On Error GoTo 0
                    log = log & "  SKIP (Objekt fehlt): " & modName & vbCrLf
                Else
                    Err.Clear
                    On Error GoTo 0
                    proj.VBComponents.Import file.path
                    log = log & "  N: " & modName & vbCrLf
                End If
                On Error GoTo 0
                count = count + 1
            End If
        End If
    Next file

    ImportVBAModules = count & " VBA-Modul(e) importiert:" & vbCrLf & log & vbCrLf
End Function

' ─── HILFSFUNKTIONEN ──────────────────────────────────────────────────────────

Private Function VBNameAusDatei(fPath As String) As String
    ' Liest 'Attribute VB_Name = "..."' aus dem Dateikopf. Liefert "", wenn die
    ' Zeile fehlt - dann kann der Name nicht geprueft werden und der Aufrufer
    ' verlaesst sich wie bisher auf den Dateinamen.
    Dim iFile As Integer
    Dim line As String
    Dim trimmed As String
    Dim p As Long
    Dim n As Long

    On Error GoTo Fertig
    iFile = FreeFile
    Open fPath For Input As #iFile
    Do While Not EOF(iFile) And n < 20      ' der Kopf steht immer ganz oben
        Line Input #iFile, line
        n = n + 1
        trimmed = Trim(line)
        If UCase(Left(trimmed, 17)) = "ATTRIBUTE VB_NAME" Then
            p = InStr(trimmed, """")
            If p > 0 Then
                trimmed = Mid(trimmed, p + 1)
                p = InStr(trimmed, """")
                If p > 1 Then VBNameAusDatei = Left(trimmed, p - 1)
            End If
            Exit Do
        End If
    Loop

Fertig:
    If iFile > 0 Then Close #iFile
End Function

Private Function ReadModuleCode(fPath As String) As String
    ' Liest eine .cls/.bas-Datei und liefert nur den Code ohne VBE-Dateikopf.
    ' Von Access exportierte Klassenmodule beginnen mit
    '     VERSION 1.0 CLASS
    '     BEGIN
    '       MultiUse = -1  'True
    '     END
    '     Attribute VB_Name = "..."
    ' Wird dieser Kopf nicht entfernt, landet er als Code im Modul und das
    ' Projekt laesst sich nicht mehr kompilieren.
    Dim iFile As Integer
    Dim line As String
    Dim trimmed As String
    Dim imKopf As Boolean
    Dim imBeginBlock As Boolean
    Dim code As String

    imKopf = True
    iFile = FreeFile
    Open fPath For Input As #iFile
    Do While Not EOF(iFile)
        Line Input #iFile, line
        If imKopf Then
            trimmed = Trim(line)
            If imBeginBlock Then
                If UCase(trimmed) = "END" Then imBeginBlock = False
            ElseIf UCase(Left(trimmed, 8)) = "VERSION " Then
                ' Versionszeile ueberspringen
            ElseIf UCase(trimmed) = "BEGIN" Then
                imBeginBlock = True
            ElseIf Left(trimmed, 9) = "Attribute" Then
                ' Attribut-Zeile ueberspringen
            ElseIf trimmed = "" Then
                ' Leerzeile im Kopf ueberspringen
            Else
                imKopf = False
                code = code & line & vbCrLf
            End If
        Else
            code = code & line & vbCrLf
        End If
    Loop
    Close #iFile

    ReadModuleCode = code
End Function

Private Function SafeName(name As String) As String
    Dim r As String
    r = name
    r = Replace(r, "\", "_"): r = Replace(r, "/", "_")
    r = Replace(r, ":", "_"): r = Replace(r, "*", "_")
    r = Replace(r, "?", "_"): r = Replace(r, """", "_")
    r = Replace(r, "<", "_"): r = Replace(r, ">", "_")
    r = Replace(r, "|", "_")
    SafeName = r
End Function

Private Sub EnsureFolder(path As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(path) Then fso.CreateFolder path
End Sub
