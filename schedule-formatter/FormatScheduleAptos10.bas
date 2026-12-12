Attribute VB_Name = "FormatScheduleAptos10"
Option Explicit

' ==============================================================================
' Ќастройки форматировани€ графика (при необходимости измените значени€ здесь)
' ==============================================================================
Private Const TARGET_FONT_NAME As String = "Aptos"
Private Const TARGET_FONT_SIZE As Single = 10
Private Const TARGET_ALIGNMENT As Long = wdAlignParagraphCenter
Private Const TARGET_BORDER_STYLE As Long = wdLineStyleSingle
Private Const TARGET_BORDER_WIDTH As Long = wdLineWidth050pt

Public Sub FormatScheduleAptos10()
    Dim tbl As Table
    Dim cel As Cell
    Dim p As Paragraph
    
    Application.ScreenUpdating = False
    On Error GoTo ErrHandler
    
    ' 1. ‘орматируем абзацы вне таблиц
    For Each p In ActiveDocument.Paragraphs
        If Not p.Range.Information(wdWithInTable) Then
            FormatSingleParagraph p, TARGET_ALIGNMENT
        End If
    Next p
    
    ' 2. ѕримен€ем стандартное обрамление, формат текста и очищаем пустые абзацы в таблицах
    For Each tbl In ActiveDocument.Tables
        ApplyStandardBorders tbl
        
        For Each cel In tbl.Range.Cells
            For Each p In cel.Range.Paragraphs
                FormatSingleParagraph p, TARGET_ALIGNMENT
            Next p
            CleanCellEmptyParagraphs cel
        Next cel
    Next tbl
    
    ' 3. ”дал€ем пустые знаки абзаца вне таблиц, после которых нет текста
    CleanEmptyParagraphsOutsideTables
    
CleanExit:
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "ќшибка при форматировании графика: " & Err.Description, vbExclamation, "VBA"
End Sub

Private Sub FormatSingleParagraph(ByVal p As Paragraph, ByVal alignMode As WdParagraphAlignment)
    On Error Resume Next
    p.Range.Font.Name = TARGET_FONT_NAME
    p.Range.Font.Size = TARGET_FONT_SIZE
    p.Alignment = alignMode
    With p.Range.ParagraphFormat
        .SpaceBefore = 0
        .SpaceAfter = 0
        .LineSpacingRule = wdLineSpaceSingle
        .FirstLineIndent = 0
    End With
    On Error GoTo 0
End Sub

Private Sub ApplyStandardBorders(ByVal tbl As Table)
    On Error Resume Next
    With tbl.Borders
        .Enable = True
        .OutsideLineStyle = TARGET_BORDER_STYLE
        .OutsideLineWidth = TARGET_BORDER_WIDTH
        .OutsideColor = wdColorAutomatic
        
        .InsideLineStyle = TARGET_BORDER_STYLE
        .InsideLineWidth = TARGET_BORDER_WIDTH
        .InsideColor = wdColorAutomatic
    End With
    On Error GoTo 0
End Sub

Private Sub CleanCellEmptyParagraphs(ByVal cel As Cell)
    Dim i As Long
    Dim rngCellText As Range
    Dim rngDel As Range
    
    On Error Resume Next
    
    ' ”дал€ем пустые абзацы внутри €чейки (кроме последнего перед маркером конца €чейки)
    For i = cel.Range.Paragraphs.Count - 1 To 1 Step -1
        If Len(Trim$(NormalizeParagraphText(cel.Range.Paragraphs(i).Range.Text))) = 0 Then
            Set rngDel = cel.Range.Paragraphs(i).Range
            If InStr(rngDel.Text, Chr(12)) = 0 Then
                rngDel.Delete
            End If
        End If
    Next i
    
    ' ”бираем лишний знак абзаца перед пустой хвостовой строкой в €чейке
    If cel.Range.Paragraphs.Count > 1 Then
        If Len(Trim$(NormalizeParagraphText(cel.Range.Paragraphs(cel.Range.Paragraphs.Count).Range.Text))) = 0 Then
            Set rngCellText = cel.Range.Duplicate
            rngCellText.MoveEnd Unit:=wdCharacter, Count:=-1
            If rngCellText.Characters.Count > 0 Then
                If rngCellText.Characters.Last.Text = vbCr Then
                    rngCellText.Characters.Last.Delete
                End If
            End If
        End If
    End If
    
    On Error GoTo 0
End Sub

Private Sub CleanEmptyParagraphsOutsideTables()
    Dim i As Long
    Dim p As Paragraph
    Dim rngDel As Range
    
    For i = ActiveDocument.Paragraphs.Count - 1 To 1 Step -1
        Set p = ActiveDocument.Paragraphs(i)
        If Not p.Range.Information(wdWithInTable) Then
            If Len(Trim$(NormalizeParagraphText(p.Range.Text))) = 0 Then
                Set rngDel = p.Range
                If InStr(rngDel.Text, Chr(12)) = 0 Then
                    On Error Resume Next
                    rngDel.Delete
                    On Error GoTo 0
                End If
            End If
        End If
    Next i
End Sub

Private Function NormalizeParagraphText(ByVal rawText As String) As String
    Dim s As String
    s = rawText
    s = Replace(s, vbCr, "")
    s = Replace(s, vbLf, "")
    s = Replace(s, Chr(7), "")    ' маркер конца €чейки/строки таблицы
    s = Replace(s, Chr(11), "")   ' принудительный перенос строки (Shift+Enter)
    s = Replace(s, Chr(160), " ")  ' неразрывный пробел -> обычный пробел
    NormalizeParagraphText = s
End Function