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
End Sub

' ─── QUERIES ──────────────────────────────────────────────────────────────────

Private Function ExportQueries() As String
    Dim db As DAO.Database
    Dim qd As DAO.QueryDef
    Dim fPath As String
    Dim iFile As Integer
    Dim count As Integer
    Dim log As String

    Set db = CurrentDb()
    EnsureFolder BasePath() & "Abfragen"

    For Each qd In db.QueryDefs
        If Left(qd.Name, 1) <> "~" And Left(qd.Name, 4) <> "MSys" Then
            fPath = BasePath() & "Abfragen\" & SafeName(qd.Name) & ".txt"
            iFile = FreeFile
            Open fPath For Output As #iFile
            Print #iFile, qd.SQL
            Close #iFile
            count = count + 1
            log = log & "  Q: " & qd.Name & vbCrLf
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
    Dim log As String
    Dim qd As DAO.QueryDef

    Set db = CurrentDb()
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folder = fso.GetFolder(BasePath() & "Abfragen")

    For Each file In folder.Files
        If LCase(Right(file.Name, 4)) = ".txt" Then
            qName = Left(file.Name, Len(file.Name) - 4)

            sql = ""
            iFile = FreeFile
            Open file.Path For Input As #iFile
            Do While Not EOF(iFile)
                Line Input #iFile, line
                sql = sql & line & vbCrLf
            Loop
            Close #iFile
            sql = Trim(sql)

            On Error Resume Next
            Set qd = db.QueryDefs(qName)
            If Err.Number = 0 Then
                qd.SQL = sql
                log = log & "  U: " & qName & vbCrLf
            Else
                Err.Clear
                db.CreateQueryDef qName, sql
                log = log & "  N: " & qName & vbCrLf
            End If
            On Error GoTo 0
            count = count + 1
        End If
    Next file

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
        fPath = BasePath() & "Makros\" & SafeName(obj.Name) & ".txt"
        Application.SaveAsText acMacro, obj.Name, fPath
        count = count + 1
        log = log & "  M: " & obj.Name & vbCrLf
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
        If LCase(Right(file.Name, 4)) = ".txt" Then
            mName = Left(file.Name, Len(file.Name) - 4)
            Application.LoadFromText acMacro, mName, file.Path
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
            fPath = BasePath() & "VBA\" & SafeName(comp.Name) & ext
            comp.Export fPath
            count = count + 1
            log = log & "  V: " & comp.Name & ext & vbCrLf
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

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folder = fso.GetFolder(BasePath() & "VBA")
    Set proj = Application.VBE.ActiveVBProject

    For Each file In folder.Files
        ext = LCase(Right(file.Name, 4))
        If ext = ".bas" Or ext = ".cls" Then
            modName = Left(file.Name, Len(file.Name) - 4)

            If modName = "modGitSync" Then
                log = log & "  SKIP (aktiv): " & modName & vbCrLf
            Else
                On Error Resume Next
                Set existingComp = proj.VBComponents(modName)
                If Err.Number = 0 Then
                    If existingComp.Type = 100 Then
                        ' Form-/Report-Modul: Code in-place ersetzen
                        existingComp.CodeModule.DeleteLines 1, existingComp.CodeModule.CountOfLines
                        Dim iFile As Integer
                        Dim codeStr As String
                        Dim line As String
                        iFile = FreeFile
                        Open file.Path For Input As #iFile
                        Dim skipHeader As Boolean: skipHeader = True
                        Do While Not EOF(iFile)
                            Line Input #iFile, line
                            If skipHeader And Left(Trim(line), 9) = "Attribute" Then
                                ' VBE-Header ueberspringen
                            Else
                                skipHeader = False
                                codeStr = codeStr & line & vbCrLf
                            End If
                        Loop
                        Close #iFile
                        existingComp.CodeModule.InsertLines 1, codeStr
                        log = log & "  U: " & modName & vbCrLf
                    Else
                        proj.VBComponents.Remove existingComp
                        proj.VBComponents.Import file.Path
                        log = log & "  R: " & modName & vbCrLf
                    End If
                Else
                    Err.Clear
                    proj.VBComponents.Import file.Path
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

Private Function SafeName(name As String) As String
    Dim r As String
    r = name
    r = Replace(r, "\", "_") : r = Replace(r, "/", "_")
    r = Replace(r, ":", "_") : r = Replace(r, "*", "_")
    r = Replace(r, "?", "_") : r = Replace(r, """", "_")
    r = Replace(r, "<", "_") : r = Replace(r, ">", "_")
    r = Replace(r, "|", "_")
    SafeName = r
End Function

Private Sub EnsureFolder(path As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(path) Then fso.CreateFolder path
End Sub
