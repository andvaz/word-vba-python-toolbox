Attribute VB_Name = "CountMedicalPhrases"
Option Explicit

' ==============================================================================
' Макрос: CountMedicalPhrases
' Назначение: Подсчет словосочетаний "ОМС", "ВМП ОМС", "ВМП бюджет" (включая "ВМП2")
'             в документе Word с выводом результата (количество минус 1)
'             в немодальное всплывающее окно (CountResultsForm).
' Зависимости: Форма CountResultsForm (файл CountResultsForm.frm)
' ==============================================================================
Public Sub CountMedicalPhrases()
    Dim regEx As Object
    Dim docText As String
    Dim rngStory As Range
    Dim matches As Object
    
    Dim cntOms As Long
    Dim cntVmpOms As Long
    Dim cntVmpBud As Long
    Dim totalCnt As Long
    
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
    msg = "Результаты поиска (количество минус 1):" & vbCrLf & vbCrLf & _
          "• ОМС: " & (cntOms - 1) & "   (фактически найдено: " & cntOms & ")" & vbCrLf & _
          "• ВМП ОМС: " & (cntVmpOms - 1) & "   (фактически найдено: " & cntVmpOms & ")" & vbCrLf & _
          "• ВМП бюджет / ВМП 2: " & (cntVmpBud - 1) & "   (фактически найдено: " & cntVmpBud & ")" & vbCrLf & _
          vbCrLf & "--------------------------------------------" & vbCrLf & _
          "• Всего найдено минус 1: " & (totalCnt - 1) & "   (всего: " & totalCnt & ")"
    
    ' 8. Вывод результата в немодальное окно (документ остается доступным для правки)
    CountResultsForm.Show vbModeless
    CountResultsForm.ShowResults msg
End Sub
