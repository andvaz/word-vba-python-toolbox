Public Sub RunSplitSchedule()
    Dim pythonExe As String
    Dim scriptPath As String
    Dim inputPath As String
    Dim folderPath As String
    Dim dateStr As String
    Dim baseOutName As String
    Dim outPath As String
    Dim cmd As String
    Dim wsh As Object
    Dim fso As Object
    Dim exitCode As Long

    scriptPath = "C:\Scripts\split_schedule.py"

    If Documents.Count = 0 Then
        MsgBox "Нет открытого документа Word.", vbExclamation, "Разделение графика"
        Exit Sub
    End If

    If Len(Trim$(ActiveDocument.Path)) = 0 Then
        MsgBox "Сначала сохраните документ на диск.", vbExclamation, "Разделение графика"
        Exit Sub
    End If

    If Not ActiveDocument.Saved Then
        ActiveDocument.Save
    End If

    inputPath = ActiveDocument.FullName
    folderPath = ActiveDocument.Path
    If Right$(folderPath, 1) <> "\" Then folderPath = folderPath & "\"

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set wsh = CreateObject("WScript.Shell")

    If Not fso.FileExists(inputPath) Then
        MsgBox "Исходный файл не найден на диске:" & vbCrLf & inputPath, vbCritical, "Разделение графика"
        Exit Sub
    End If

    If Not fso.FileExists(scriptPath) Then
        MsgBox "Не найден скрипт:" & vbCrLf & scriptPath, vbCritical, "Разделение графика"
        Exit Sub
    End If

    pythonExe = ResolvePythonExe(wsh, fso)
    If Len(pythonExe) = 0 Then
        MsgBox "Не найден интерпретатор Python (проверялись 'python' и 'py')." & vbCrLf & _
               "Укажите полный путь к python.exe в функции ResolvePythonExe.", vbCritical, "Разделение графика"
        Exit Sub
    End If

    dateStr = ExtractScheduleDate(ActiveDocument.Name, ActiveDocument.Content.Text)
    baseOutName = "График операций на " & dateStr & " (по операционным)"
    outPath = folderPath & baseOutName & ".docx"

    ' Прямой запуск python.exe без cmd /c избавляет от проблемы обрезки кавычек при пробелах в пути
    cmd = QuoteArg(pythonExe) & " " & QuoteArg(scriptPath) & " " & QuoteArg(inputPath)

    Application.StatusBar = "Выполняется разделение графика операций..."
    exitCode = wsh.Run(cmd, 0, True)
    Application.StatusBar = False

    If exitCode <> 0 Then
        MsgBox "Ошибка при выполнении скрипта (код " & exitCode & ")." & vbCrLf & _
               "Проверьте путь к файлу и скрипту:" & vbCrLf & cmd, _
               vbCritical, "Разделение графика"
        Exit Sub
    End If

    outPath = FindLatestOutputFile(fso, folderPath, baseOutName, outPath)
    If Len(outPath) > 0 And fso.FileExists(outPath) Then
        Documents.Open FileName:=outPath, ReadOnly:=False
    Else
        MsgBox "Скрипт выполнен, но выходной файл не найден в папке:" & vbCrLf & folderPath, _
               vbInformation, "Разделение графика"
    End If
End Sub

Private Function ResolvePythonExe(ByVal wsh As Object, ByVal fso As Object) As String
    Dim candidates As Variant
    Dim cand As Variant
    Dim code As Long

    ' При необходимости укажите первым элементом точный путь к python.exe
    candidates = Array("python", "py")

    For Each cand In candidates
        If InStr(CStr(cand), "\") > 0 Then
            If fso.FileExists(CStr(cand)) Then
                ResolvePythonExe = CStr(cand)
                Exit Function
            End If
        Else
            code = wsh.Run("cmd /c where " & CStr(cand) & " >nul 2>&1", 0, True)
            If code = 0 Then
                ResolvePythonExe = CStr(cand)
                Exit Function
            End If
        End If
    Next cand

    ResolvePythonExe = ""
End Function

Private Function FindLatestOutputFile(ByVal fso As Object, ByVal folderPath As String, _
                                      ByVal baseOutName As String, ByVal defaultPath As String) As String
    Dim folder As Object
    Dim file As Object
    Dim bestPath As String
    Dim bestDate As Date
    Dim hasBest As Boolean

    Set folder = fso.GetFolder(folderPath)
    For Each file In folder.Files
        If LCase$(fso.GetExtensionName(file.Name)) = "docx" Then
            If Left$(file.Name, Len(baseOutName)) = baseOutName Then
                If Not hasBest Or file.DateLastModified >= bestDate Then
                    bestDate = file.DateLastModified
                    bestPath = file.Path
                    hasBest = True
                End If
            End If
        End If
    Next file

    If hasBest Then
        FindLatestOutputFile = bestPath
    ElseIf fso.FileExists(defaultPath) Then
        FindLatestOutputFile = defaultPath
    Else
        FindLatestOutputFile = ""
    End If
End Function

Private Function ExtractScheduleDate(ByVal fileNameText As String, ByVal bodyText As String) As String
    Dim re As Object
    Dim matches As Object

    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "\b\d{2}\.\d{2}\.\d{4}\b"
    re.Global = False

    Set matches = re.Execute(fileNameText)
    If matches.Count > 0 Then
        ExtractScheduleDate = matches(0).Value
        Exit Function
    End If

    Set matches = re.Execute(bodyText)
    If matches.Count > 0 Then
        ExtractScheduleDate = matches(0).Value
        Exit Function
    End If

    ExtractScheduleDate = "ДД.ММ.ГГГГ"
End Function

Private Function QuoteArg(ByVal argText As String) As String
    QuoteArg = """" & Replace(argText, """", """""") & """"
End Function