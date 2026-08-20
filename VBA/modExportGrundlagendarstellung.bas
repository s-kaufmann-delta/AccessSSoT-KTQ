Attribute VB_Name = "modExportGrundlagendarstellung"
Option Compare Database
Option Explicit

' ==============================================================================
'  Export Grundlagendarstellung ARP-01 / UEGARP-02 - ein PDF je Standort
'
'  Die beiden Berichte "ARP-01 RV-Abruf Grundlagendarstellung" und
'  "UEGARP-02 RV-Abruf Grundlagendarstellung" (Datenquelle: die gleichnamigen
'  Abfragen MIT Bindestrich nach der Paketkennung) sind nach TypStandortname
'  gruppiert und liefern in einem Rutsch alle Standorte auf einmal (30+ Seiten).
'  Dieses Modul exportiert stattdessen je Standort ein eigenes PDF, mit
'  Dateinamen passend zu den Excel-Abrufformularen aus modAbrufExport.
'
'  Falls Berichts- oder Abfragenamen in Access von den Konstanten
'  RPT_ARP01/RPT_UEGARP/QRY_ARP01/QRY_UEGARP abweichen, hier anpassen.
' ==============================================================================

Private Const REPO_PATH As String = _
    "C:\Users\s.kaufmann\OneDrive - Delta Group\91_Prototypen\12_AccessSSoT-KTQ\"
Private Const ZIELORDNER As String = "Export"

Private Const RPT_ARP01 As String = "ARP-01 RV-Abruf Grundlagendarstellung"
Private Const RPT_UEGARP As String = "UEGARP-02 RV-Abruf Grundlagendarstellung"

Private Const QRY_ARP01 As String = "ARP-01 - RV-Abruf Grundlagendarstellung"
Private Const QRY_UEGARP As String = "UEGARP-02 - RV-Abruf Grundlagendarstellung"

Private Const FILTER_FELD As String = "TypStandortname"


' ==============================================================================
'  HAUPTEINSTIEG
' ==============================================================================
Public Sub ExportGrundlagendarstellungen()
    On Error GoTo ErrHandler

    Dim zielPfad As String
    zielPfad = REPO_PATH & ZIELORDNER
    If Dir(zielPfad, vbDirectory) = "" Then MkDir zielPfad

    Dim n As Long
    n = 0
    n = n + ExportBerichtJeStandort(RPT_ARP01, QRY_ARP01, "ARP-01", zielPfad)
    n = n + ExportBerichtJeStandort(RPT_UEGARP, QRY_UEGARP, "UEGARP-02", zielPfad)

    Debug.Print "OK: ExportGrundlagendarstellungen abgeschlossen - " & n & " PDFs erzeugt"
    MsgBox n & " PDFs erzeugt in:" & vbCrLf & zielPfad, vbInformation
    Exit Sub
ErrHandler:
    Debug.Print "FEHLER in ExportGrundlagendarstellungen"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Err.Source:      " & Err.Source
End Sub


' ==============================================================================
'  Exportiert einen Bericht einmal je eindeutigem TypStandortname
' ==============================================================================
Private Function ExportBerichtJeStandort(berichtName As String, abfrageName As String, abrufpaket As String, zielPfad As String) As Long
    On Error GoTo ErrHandler

    Dim aktion As String
    Dim aktuellerStandort As String
    Dim anzahl As Long
    anzahl = 0

    aktion = "Standortliste ermitteln"
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Set db = CurrentDb
    Set rs = db.OpenRecordset( _
        "SELECT DISTINCT [" & FILTER_FELD & "] AS Standort FROM [" & abfrageName & "] " & _
        "WHERE [" & FILTER_FELD & "] Is Not Null ORDER BY [" & FILTER_FELD & "]", dbOpenSnapshot)

    Do While Not rs.EOF
        aktuellerStandort = rs!Standort
        aktion = "Bericht filtern und exportieren"

        Dim dateiname As String
        dateiname = "BSNOE_" & abrufpaket & "_Grundlagendarstellung_" & _
                    DateinameBereinigen(aktuellerStandort) & "_" & Format(Date, "YYYYMMDD") & ".pdf"

        DoCmd.OpenReport berichtName, acViewPreview, , _
            "[" & FILTER_FELD & "] = " & StandortLiteral(aktuellerStandort), acHidden
        DoCmd.OutputTo acOutputReport, berichtName, acFormatPDF, zielPfad & "\" & dateiname
        DoCmd.Close acReport, berichtName

        anzahl = anzahl + 1
        rs.MoveNext
    Loop
    rs.Close

    ExportBerichtJeStandort = anzahl
    Exit Function
ErrHandler:
    Debug.Print "FEHLER in ExportBerichtJeStandort (" & berichtName & ")"
    Debug.Print "  Err.Number:      " & Err.Number
    Debug.Print "  Err.Description: " & Err.Description
    Debug.Print "  Aktion:          " & aktion
    Debug.Print "  Standort:        " & aktuellerStandort
    On Error Resume Next
    DoCmd.Close acReport, berichtName
    On Error GoTo 0
    Err.Raise Err.Number, "ExportBerichtJeStandort", Err.Description
End Function


' ==============================================================================
'  Hilfsfunktionen
' ==============================================================================
Private Function StandortLiteral(wert As String) As String
    ' Einfache Hochkommas im Standortnamen fuer den SQL-Filter verdoppeln
    StandortLiteral = "'" & Replace(wert, "'", "''") & "'"
End Function

Private Function DateinameBereinigen(wert As String) As String
    Dim s As String
    s = wert
    s = Replace(s, "/", "-")
    s = Replace(s, "\", "-")
    s = Replace(s, ":", "-")
    s = Replace(s, "*", "-")
    s = Replace(s, "?", "-")
    s = Replace(s, """", "-")
    s = Replace(s, "<", "-")
    s = Replace(s, ">", "-")
    s = Replace(s, "|", "-")
    DateinameBereinigen = s
End Function
