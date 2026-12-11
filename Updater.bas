Attribute VB_Name = "Updater"
Option Explicit
Option Private Module
Private Const VERSION As String = "1.2"

Public Function InstalledUpdaterVersion() As String
    InstalledUpdaterVersion = VERSION
End Function

' Called with Application.OnTime, after UniversalReport has returned.
Public Sub DoUpdate(Optional ByVal unused As Variant)
    Dim tag As String, project As Object, component As Object, oldModule As Object
    Dim staged As Object, backup As String, path As String, oldName As String
    Dim source As String, count As Long, startLine As Long, savedError As String
    Dim scheduled As String, section As String
    On Error GoTo Failed
    tag = FetchLatestTag()
    If tag = "" Or StrComp(Mid$(tag, 2), VERSION, vbTextCompare) <> 0 Then _
        Err.Raise vbObjectError + 200, , "Релиз изменился или версия Updater не соответствует тегу."
    Set project = ThisWorkbook.VBProject
    ' Find the actual module by its entry point, including older installations.
    For Each component In project.VBComponents
        If component.Type = 1 Then
            startLine = 0
            On Error Resume Next
            startLine = component.CodeModule.ProcStartLine("UniversalReport", 0)
            On Error GoTo Failed
            If startLine > 0 Then
                count = count + 1
                Set oldModule = component
            End If
        End If
    Next component
    If count <> 1 Then Err.Raise vbObjectError + 201, , "Нужен ровно один модуль с процедурой UniversalReport."
    oldName = oldModule.Name
    backup = Environ$("TEMP") & "\UniversalReport_report_backup_" & Format$(Now, "yyyymmdd_hhnnss") & ".bas"
    path = Environ$("TEMP") & "\UniversalReport_report_download.bas"
    DownloadFile tag, "UniversalReport.bas", path
    source = ReadFile1251(path)
    If InStr(1, source, "Attribute VB_Name = ""ReportModule""", vbTextCompare) = 0 Or _
       InStr(1, source, "Sub UniversalReport()", vbTextCompare) = 0 Or _
       InStr(1, source, "VERSION As String = """ & Mid$(tag, 2) & """", vbTextCompare) = 0 Then _
        Err.Raise vbObjectError + 202, , "Некорректный модуль UniversalReport."
    oldModule.Export backup
    Set staged = project.VBComponents.Import(path)
    project.VBComponents.Remove oldModule
    Set oldModule = Nothing
    staged.Name = oldName
    section = UpdateSettingsSection()
    SaveSetting "UniversalReport", section, "Pending", VERSION
    ' A previous version may not have recorded the source workbook and sheet.
    If GetSetting("UniversalReport", section, "ContextFor", "") <> VERSION Or _
       GetSetting("UniversalReport", section, "ReportWorkbook", "") = "" Or _
       GetSetting("UniversalReport", section, "ReportSheet", "") = "" Then
        MsgBox "Обновление до " & tag & " установлено. Сохраните книгу с макросами и запустите отчёт вручную: исходный лист не был записан предыдущей версией.", vbInformation, "UniversalReport"
        Exit Sub
    End If
    ' The new report module must only run after this updater has returned.
    On Error GoTo ScheduleFailed
    SaveSetting "UniversalReport", section, "ResumePending", "1"
    scheduled = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & oldName & ".UniversalReport"
    Application.OnTime Now + TimeSerial(0, 0, 2), scheduled
    Exit Sub
ScheduleFailed:
    On Error Resume Next
    SaveSetting "UniversalReport", section, "ResumePending", ""
    On Error GoTo 0
    MsgBox "Обновление установлено, но автоматический запуск не удалось назначить: " & Err.Description & vbCrLf & _
           "Сохраните книгу с макросами и запустите отчёт вручную.", vbExclamation, "UniversalReport"
    Exit Sub
Failed:
    savedError = Err.Description
    On Error Resume Next
    If Not staged Is Nothing Then project.VBComponents.Remove staged
    If oldModule Is Nothing And backup <> "" Then
        If Dir$(backup) <> "" Then project.VBComponents.Import backup
    End If
    On Error GoTo 0
    MsgBox "Обновление не завершено: " & savedError & vbCrLf & _
           "Не сохраняйте книгу, если восстановление не удалось. Резервная копия: " & backup, vbExclamation, "UniversalReport"
End Sub

Private Function FetchLatestTag() As String
    Dim http As Object, re As Object, matches As Object
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.setTimeouts 3000, 3000, 5000, 5000
    http.Open "GET", "https://api.github.com/repos/KvaDRxniKuS/report_helper/releases/latest", False
    http.setRequestHeader "User-Agent", "UniversalReport-VBA"
    http.Send
    If http.Status <> 200 Then Err.Raise vbObjectError + 203, , "GitHub API: HTTP " & http.Status
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = """tag_name""\s*:\s*""(v[0-9]+\.[0-9]+(\.[0-9]+)?)"""
    re.IgnoreCase = True
    Set matches = re.Execute(http.responseText)
    If matches.Count > 0 Then FetchLatestTag = matches(0).SubMatches(0)
End Function

Private Sub DownloadFile(ByVal tag As String, ByVal fileName As String, ByVal path As String)
    Dim http As Object, stream As Object
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.setTimeouts 3000, 3000, 5000, 5000
    http.Open "GET", "https://raw.githubusercontent.com/KvaDRxniKuS/report_helper/" & tag & "/" & fileName, False
    http.Send
    If http.Status <> 200 Then Err.Raise vbObjectError + 204, , "HTTP " & http.Status & " при загрузке " & fileName
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1: stream.Open
    stream.Write http.responseBody
    stream.SaveToFile path, 2
    stream.Close
End Sub

Private Function ReadFile1251(ByVal path As String) As String
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2: stream.Charset = "windows-1251": stream.Open
    stream.LoadFromFile path
    ReadFile1251 = stream.ReadText
    stream.Close
End Function

Private Function UpdateSettingsSection() As String
    Dim i As Long, h As Double, name As String
    name = LCase$(ThisWorkbook.FullName)
    For i = 1 To Len(name)
        h = h * 31 + AscW(Mid$(name, i, 1)) + 65536: h = h - Int(h / 2147483629#) * 2147483629#
    Next i
    UpdateSettingsSection = "Update_" & Format$(h, "0")
End Function
