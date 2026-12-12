Attribute VB_Name = "FormatPrescriptionSheet"
Option Explicit

Private rxChangedCount As Long
Private rxDoctorSearch As String
Private rxOnceWord As String
Private rxRegExTime As Object
Private rxRegExNum As Object

Sub FormatPrescriptionSheet()
    Dim tbl As Object
    
    ' "ВАЗАНОВА.А."
    rxDoctorSearch = ChrW(1042) & ChrW(1040) & ChrW(1047) & ChrW(1040) & ChrW(1053) & ChrW(1054) & ChrW(1042) & ChrW(1040) & "." & ChrW(1040) & "."
    ' "однократно"
    rxOnceWord = ChrW(1086) & ChrW(1076) & ChrW(1085) & ChrW(1086) & ChrW(1082) & ChrW(1088) & ChrW(1072) & ChrW(1090) & ChrW(1085) & ChrW(1086)
    
    Set rxRegExTime = CreateObject("VBScript.RegExp")
    rxRegExTime.Pattern = "\b([01]?[0-9]|2[0-3]):[0-5][0-9]\b"
    rxRegExTime.Global = False
    
    Set rxRegExNum = CreateObject("VBScript.RegExp")
    rxRegExNum.Pattern = "^\d+$"
    rxRegExNum.Global = False
    
    rxChangedCount = 0
    
    For Each tbl In ActiveDocument.Tables
        ProcessPrescriptionTable tbl
    Next tbl
    
    MsgBox "Done! Modified cells: " & rxChangedCount, vbInformation
End Sub

Private Sub ProcessPrescriptionTable(tbl As Object)
    Dim subTbl As Object
    Dim rw As Object
    Dim col1 As String, col2 As String, col3 As String, col8 As String
    Dim timeStr As String
    Dim dtTime As Date
    Dim hasTime As Boolean
    Dim matches As Object
    
    For Each subTbl In tbl.Tables
        ProcessPrescriptionTable subTbl
    Next subTbl
    
    For Each rw In tbl.Rows
        If rw.Cells.Count >= 8 Then
            col1 = RxCleanCellText(rw.Cells(1).Range.Text)
            
            ' Проверяем, что в 1-м столбце стоит порядковый номер (число)
            If rxRegExNum.Test(col1) Then
                col2 = RxCleanCellText(rw.Cells(2).Range.Text)
                col3 = RxCleanCellText(rw.Cells(3).Range.Text)
                col8 = RxCleanCellText(rw.Cells(8).Range.Text)
                
                hasTime = False
                timeStr = ""
                
                ' Берем время из 3-го столбца ("Дата назначения"), при отсутствии — из 2-го ("Назначение врача")
                If rxRegExTime.Test(col3) Then
                    Set matches = rxRegExTime.Execute(col3)
                    timeStr = matches(0).Value
                ElseIf rxRegExTime.Test(col2) Then
                    Set matches = rxRegExTime.Execute(col2)
                    timeStr = matches(0).Value
                End If
                
                If timeStr <> "" And IsDate(timeStr) Then
                    dtTime = TimeValue(timeStr)
                    hasTime = True
                End If
                
                ' 1. Удаляем слово "однократно" из 2-го столбца ("Назначение врача")
                If InStr(1, col2, rxOnceWord, vbTextCompare) > 0 Then
                    col2 = Replace(col2, " " & rxOnceWord, "", , , vbTextCompare)
                    col2 = Replace(col2, rxOnceWord, "", , , vbTextCompare)
                    col2 = Replace(col2, " ;", ";")
                    rw.Cells(2).Range.Text = Trim(col2)
                    rxChangedCount = rxChangedCount + 1
                End If
                
                ' 2. Удаляем ВАЗАНОВ А. А. из 8-го столбца, если время строго до 08:00 или строго после 17:00
                If hasTime And col8 <> "" Then
                    If InStr(1, Replace(col8, " ", ""), rxDoctorSearch, vbTextCompare) > 0 Then
                        If dtTime < TimeSerial(8, 0, 0) Or dtTime > TimeSerial(17, 0, 0) Then
                            rw.Cells(8).Range.Text = ""
                            rxChangedCount = rxChangedCount + 1
                        End If
                    End If
                End If
            End If
        End If
    Next rw
End Sub

Private Function RxCleanCellText(txt As String) As String
    txt = Replace(txt, Chr(13), "")
    txt = Replace(txt, Chr(7), "")
    txt = Replace(txt, Chr(160), " ")
    RxCleanCellText = Trim(txt)
End Function