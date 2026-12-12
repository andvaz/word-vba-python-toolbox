Attribute VB_Name = "CountMedicalPhrases"
Option Explicit

' ==============================================================================
' Макрос: CountMedicalPhrases
' Назначение: Подсчет словосочетаний "ОМС", "ВМП ОМС", "ВМП бюджет" (включая "ВМП2")
'             в документе Word с выводом результата (количество минус 1)
'             в немодальное плавающее окно поверх текста документа.
' Зависимости: Нет (самодостаточный модуль, 32-bit / 64-bit)
' ==============================================================================

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

#If VBA7 Then
    Private Declare PtrSafe Function CreateWindowExW Lib "user32" ( _
        ByVal dwExStyle As Long, ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr, _
        ByVal dwStyle As Long, ByVal x As Long, ByVal y As Long, _
        ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As LongPtr, _
        ByVal hMenu As LongPtr, ByVal hInstance As LongPtr, ByVal lpParam As LongPtr) As LongPtr
    Private Declare PtrSafe Function DestroyWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
    Private Declare PtrSafe Function FindWindowW Lib "user32" ( _
        ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr) As LongPtr
    Private Declare PtrSafe Function IsWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
    Private Declare PtrSafe Function SetWindowTextW Lib "user32" ( _
        ByVal hWnd As LongPtr, ByVal lpString As LongPtr) As Long
    Private Declare PtrSafe Function SendMessageW Lib "user32" ( _
        ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    Private Declare PtrSafe Function GetWindowRect Lib "user32" ( _
        ByVal hWnd As LongPtr, ByRef lpRect As RECT) As Long
    Private Declare PtrSafe Function SetWindowPos Lib "user32" ( _
        ByVal hWnd As LongPtr, ByVal hWndInsertAfter As LongPtr, _
        ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, _
        ByVal uFlags As Long) As Long
    Private Declare PtrSafe Function CreateFontW Lib "gdi32" ( _
        ByVal nHeight As Long, ByVal nWidth As Long, ByVal nEscapement As Long, _
        ByVal nOrientation As Long, ByVal fnWeight As Long, ByVal fdwItalic As Long, _
        ByVal fdwUnderline As Long, ByVal fdwStrikeOut As Long, ByVal fdwCharSet As Long, _
        ByVal fdwOutputPrecision As Long, ByVal fdwClipPrecision As Long, _
        ByVal fdwQuality As Long, ByVal fdwPitchAndFamily As Long, _
        ByVal lpszFace As LongPtr) As LongPtr
    Private g_hWndResults As LongPtr
    Private g_hFont As LongPtr
#Else
    Private Declare Function CreateWindowExW Lib "user32" ( _
        ByVal dwExStyle As Long, ByVal lpClassName As Long, ByVal lpWindowName As Long, _
        ByVal dwStyle As Long, ByVal x As Long, ByVal y As Long, _
        ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As Long, _
        ByVal hMenu As Long, ByVal hInstance As Long, ByVal lpParam As Long) As Long
    Private Declare Function DestroyWindow Lib "user32" (ByVal hWnd As Long) As Long
    Private Declare Function FindWindowW Lib "user32" ( _
        ByVal lpClassName As Long, ByVal lpWindowName As Long) As Long
    Private Declare Function IsWindow Lib "user32" (ByVal hWnd As Long) As Long
    Private Declare Function SetWindowTextW Lib "user32" ( _
        ByVal hWnd As Long, ByVal lpString As Long) As Long
    Private Declare Function SendMessageW Lib "user32" ( _
        ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Private Declare Function GetWindowRect Lib "user32" ( _
        ByVal hWnd As Long, ByRef lpRect As RECT) As Long
    Private Declare Function SetWindowPos Lib "user32" ( _
        ByVal hWnd As Long, ByVal hWndInsertAfter As Long, _
        ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, _
        ByVal uFlags As Long) As Long
    Private Declare Function CreateFontW Lib "gdi32" ( _
        ByVal nHeight As Long, ByVal nWidth As Long, ByVal nEscapement As Long, _
        ByVal nOrientation As Long, ByVal fnWeight As Long, ByVal fdwItalic As Long, _
        ByVal fdwUnderline As Long, ByVal fdwStrikeOut As Long, ByVal fdwCharSet As Long, _
        ByVal fdwOutputPrecision As Long, ByVal fdwClipPrecision As Long, _
        ByVal fdwQuality As Long, ByVal fdwPitchAndFamily As Long, _
        ByVal lpszFace As Long) As Long
    Private g_hWndResults As Long
    Private g_hFont As Long
#End If

Private Const WS_POPUP As Long = &H80000000
Private Const WS_CAPTION As Long = &HC00000
Private Const WS_SYSMENU As Long = &H80000
Private Const WS_THICKFRAME As Long = &H40000
Private Const WS_EX_TOOLWINDOW As Long = &H80&
Private Const ES_MULTILINE As Long = &H4&
Private Const ES_READONLY As Long = &H800&

Private Const WM_SETFONT As Long = &H30&
Private Const EM_SETSEL As Long = &HB1&
Private Const EM_SETMARGINS As Long = &HD3&
Private Const EC_LEFTMARGIN As Long = &H1&
Private Const EC_RIGHTMARGIN As Long = &H2&

Private Const SWP_NOSIZE As Long = &H1&
Private Const SWP_NOMOVE As Long = &H2&
Private Const SWP_NOACTIVATE As Long = &H10&
Private Const SWP_SHOWWINDOW As Long = &H40&

Public Sub CountMedicalPhrases()
    Dim regEx As Object
    Dim docText As String
    Dim rngStory As Range
    Dim matches As Object
    
    Dim cntOms As Long
    Dim cntVmpOms As Long
    Dim cntVmpBud As Long
    Dim totalCnt As Long
    
    If Documents.Count = 0 Then Exit Sub
    
    ' 1. Сбор текста со всего документа (основной текст, таблицы, колонтитулы, сноски)
    docText = ""
    For Each rngStory In ActiveDocument.StoryRanges
        Do
            docText = docText & vbCrLf & rngStory.Text
            Set rngStory = rngStory.NextStoryRange
        Loop Until rngStory Is Nothing
    Next rngStory
    
    ' 2. Удаление мягких переносов и невидимых разделителей из строковой копии
    ' Chr(31)   - условный перенос Word
    ' ChrW(173) - мягкий перенос Unicode (Soft Hyphen)
    ' ChrW(8203)- пробел нулевой ширины (Zero-Width Space)
    docText = Replace(docText, Chr(31), "")
    docText = Replace(docText, ChrW(173), "")
    docText = Replace(docText, ChrW(8203), "")
    
    ' 3. Настройка регулярных выражений
    Set regEx = CreateObject("VBScript.RegExp")
    regEx.Global = True
    regEx.IgnoreCase = True
    
    ' Набор букв и цифр для контроля границ слова
    ' (стандартный метасимвол \b в VBScript.RegExp не поддерживает кириллицу)
    Dim L As String
    L = "a-zA-Zа-яА-ЯёЁ0-9"
    
    ' Допустимые разделители между частями словосочетания:
    ' пробелы, переносы строк (\s), неразрывные пробелы (\u00A0),
    ' дефисы и тире (\-, \u2010-\u2015), неразрывные дефисы (\x1E)
    Dim sep As String
    sep = "[\s\-\u00A0\u2010-\u2015\x1E]*"
    
    ' Шаблоны с поддержкой кириллицы и латинских букв-двойников (O, M, C, B)
    Dim vmp As String, oms As String
    vmp = "(?:[вb][мm]п)"
    oms = "(?:[оo][мm][сc])"
    
    ' 4. Поиск "ВМП ОМС" (выполняется первым, чтобы "ОМС" внутри не дублировалось)
    regEx.Pattern = "(^|[^" & L & "])" & vmp & sep & oms & "(?=[^" & L & "]|$)"
    Set matches = regEx.Execute(docText)
    cntVmpOms = matches.Count
    docText = regEx.Replace(docText, "$1 ###VMP_OMS### ")
    
    ' 5. Поиск "ВМП бюджет" и "ВМП 2" / "ВМП2"
    regEx.Pattern = "(^|[^" & L & "])" & vmp & sep & "(?:бюджет|2)(?=[^" & L & "]|$)"
    Set matches = regEx.Execute(docText)
    cntVmpBud = matches.Count
    docText = regEx.Replace(docText, "$1 ###VMP_BUD### ")
    
    ' 6. Поиск изолированного "ОМС" (исключая части других слов: "комсомол", "Томск" и т.п.)
    regEx.Pattern = "(^|[^" & L & "])" & oms & "(?=[^" & L & "]|$)"
    Set matches = regEx.Execute(docText)
    cntOms = matches.Count
    
    totalCnt = cntOms + cntVmpOms + cntVmpBud
    
    ' 7. Формирование отчета (вывод на экран количества минус 1)
    Dim msg As String
    msg = vbCrLf & _
          "Результаты поиска (количество минус 1):" & vbCrLf & vbCrLf & _
          "  • ОМС: " & (cntOms - 1) & "   (фактически найдено: " & cntOms & ")" & vbCrLf & _
          "  • ВМП ОМС: " & (cntVmpOms - 1) & "   (фактически найдено: " & cntVmpOms & ")" & vbCrLf & _
          "  • ВМП бюджет / ВМП 2: " & (cntVmpBud - 1) & "   (фактически найдено: " & cntVmpBud & ")" & vbCrLf & _
          vbCrLf & "  --------------------------------------------" & vbCrLf & _
          "  • Всего найдено минус 1: " & (totalCnt - 1) & "   (всего: " & totalCnt & ")"
    
    ' 8. Вывод результата в немодальное плавающее окно поверх документа Word
    ShowFloatingResults "Результаты подсчета", msg
End Sub

#If VBA7 Then
Private Function GetWordDocumentHwnd() As LongPtr
    Dim hWnd As LongPtr
    On Error Resume Next
    If Not Application.ActiveWindow Is Nothing Then
        hWnd = CLngPtr(CallByName(Application.ActiveWindow, "Hwnd", VbGet))
    End If
    On Error GoTo 0
    
    If hWnd = 0 Then
        hWnd = FindWindowW(StrPtr("OpusApp"), 0)
    End If
    GetWordDocumentHwnd = hWnd
End Function
#Else
Private Function GetWordDocumentHwnd() As Long
    Dim hWnd As Long
    On Error Resume Next
    If Not Application.ActiveWindow Is Nothing Then
        hWnd = CLng(CallByName(Application.ActiveWindow, "Hwnd", VbGet))
    End If
    On Error GoTo 0
    
    If hWnd = 0 Then
        hWnd = FindWindowW(StrPtr("OpusApp"), 0)
    End If
    GetWordDocumentHwnd = hWnd
End Function
#End If

Private Sub ShowFloatingResults(ByVal titleText As String, ByVal bodyText As String)
    Dim winW As Long, winH As Long
    Dim posX As Long, posY As Long
    Dim rc As RECT
    Dim dwStyle As Long
    
    #If VBA7 Then
        Dim hOwner As LongPtr
    #Else
        Dim hOwner As Long
    #End If
    
    ' Получаем окно самого документа Word (не окно Alt+F11 и не диалог Alt+F8)
    hOwner = GetWordDocumentHwnd()
    
    ' Закрываем предыдущее окно, если оно было привязано к другому окну
    If g_hWndResults <> 0 Then
        If IsWindow(g_hWndResults) <> 0 Then
            DestroyWindow g_hWndResults
        End If
        g_hWndResults = 0
    End If
    
    winW = 430
    winH = 240
    posX = 160
    posY = 160
    
    If hOwner <> 0 Then
        If GetWindowRect(hOwner, rc) <> 0 Then
            If (rc.Right - rc.Left) > winW + 60 Then
                posX = rc.Right - winW - 40
                posY = rc.Top + 150
            End If
        End If
    End If
    
    ' WS_POPUP с владельцем hOwner гарантирует, что окно всегда находится поверх документа Word
    dwStyle = WS_POPUP Or WS_CAPTION Or WS_SYSMENU Or WS_THICKFRAME Or ES_MULTILINE Or ES_READONLY
    g_hWndResults = CreateWindowExW( _
        WS_EX_TOOLWINDOW, _
        StrPtr("EDIT"), _
        StrPtr(titleText), _
        dwStyle, _
        posX, posY, winW, winH, _
        hOwner, 0, 0, 0)
        
    If g_hWndResults <> 0 Then
        If g_hFont = 0 Then
            g_hFont = CreateFontW(-15, 0, 0, 0, 400, 0, 0, 0, 204, 0, 0, 5, 0, StrPtr("Segoe UI"))
        End If
        If g_hFont <> 0 Then
            SendMessageW g_hWndResults, WM_SETFONT, g_hFont, 1
        End If
        SendMessageW g_hWndResults, EM_SETMARGINS, EC_LEFTMARGIN Or EC_RIGHTMARGIN, (16 * &H10000) Or 16
        SetWindowTextW g_hWndResults, StrPtr(bodyText)
        SendMessageW g_hWndResults, EM_SETSEL, -1, 0
        SetWindowPos g_hWndResults, 0, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOACTIVATE Or SWP_SHOWWINDOW
    Else
        MsgBox Trim$(bodyText), vbInformation, titleText
    End If
End Sub
