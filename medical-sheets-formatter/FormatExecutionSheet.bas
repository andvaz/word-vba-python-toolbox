Attribute VB_Name = "FormatExecutionSheet"
Option Explicit

Private changedCount As Long
Private doctorSearch As String
Private onceWord As String
Private mlWord As String
Private regExTime As Object
Private regExDate As Object

Sub FormatExecutionSheet()
    Dim tbl As Object
    
    doctorSearch = ChrW(1042) & ChrW(1040) & ChrW(1047) & ChrW(1040) & ChrW(1053) & ChrW(1054) & ChrW(1042) & ChrW(1040) & "." & ChrW(1040) & "."
    onceWord = ChrW(1086) & ChrW(1076) & ChrW(1085) & ChrW(1086) & ChrW(1082) & ChrW(1088) & ChrW(1072) & ChrW(1090) & ChrW(1085) & ChrW(1086)
    mlWord = "1 " & ChrW(1084) & ChrW(1083)
    
    Set regExTime = CreateObject("VBScript.RegExp")
    regExTime.Pattern = "\b([01]?[0-9]|2[0-3]):[0-5][0-9]\b"
    regExTime.Global = False
    
    Set regExDate = CreateObject("VBScript.RegExp")
    regExDate.Pattern = "^\d{2}\.\d{2}\.\d{4}$"
    regExDate.Global = False
    
    changedCount = 0
    
    For Each tbl In ActiveDocument.Tables
        ProcessTable tbl
    Next tbl
    
    MsgBox "Done! Modified cells: " & changedCount, vbInformation
End Sub

Private Sub ProcessTable(tbl As Object)
    Dim subTbl As Object
    Dim rw As Object
    Dim col1 As String, col2 As String, col3 As String, col4 As String, col7 As String
    Dim timeStr As String
    Dim dtTime As Date
    Dim hasTime As Boolean
    Dim matches As Object
    
    For Each subTbl In tbl.Tables
        ProcessTable subTbl
    Next subTbl
    
    For Each rw In tbl.Rows
        If rw.Cells.Count >= 7 Then
            col1 = CleanCellText(rw.Cells(1).Range.Text)
            
            If regExDate.Test(col1) Then
                col2 = CleanCellText(rw.Cells(2).Range.Text)
                col3 = CleanCellText(rw.Cells(3).Range.Text)
                col4 = CleanCellText(rw.Cells(4).Range.Text)
                col7 = CleanCellText(rw.Cells(7).Range.Text)
                
                hasTime = False
                timeStr = ""
                
                If regExTime.Test(col2) Then
                    Set matches = regExTime.Execute(col2)
                    timeStr = matches(0).Value
                ElseIf regExTime.Test(col3) Then
                    Set matches = regExTime.Execute(col3)
                    timeStr = matches(0).Value
                End If
                
                If timeStr <> "" And IsDate(timeStr) Then
                    dtTime = TimeValue(timeStr)
                    hasTime = True
                End If
                
                If hasTime And col7 <> "" Then
                    If InStr(1, Replace(col7, " ", ""), doctorSearch, vbTextCompare) > 0 Then
                        If dtTime < TimeSerial(8, 0, 0) Or dtTime > TimeSerial(17, 0, 0) Then
                            rw.Cells(7).Range.Text = ""
                            changedCount = changedCount + 1
                        End If
                    End If
                End If
                
                If InStr(1, col3, onceWord, vbTextCompare) > 0 Then
                    col3 = Replace(col3, " " & onceWord, "", , , vbTextCompare)
                    col3 = Replace(col3, onceWord, "", , , vbTextCompare)
                    col3 = Replace(col3, " ;", ";")
                    rw.Cells(3).Range.Text = Trim(col3)
                    changedCount = changedCount + 1
                End If
                
                If col2 <> "" Then
                    rw.Cells(2).Range.Text = ""
                    changedCount = changedCount + 1
                End If
                
                If col4 = "1" Or col4 = "1" & ChrW(1084) & ChrW(1083) Then
                    If col4 <> mlWord Then
                        rw.Cells(4).Range.Text = mlWord
                        changedCount = changedCount + 1
                    End If
                End If
            End If
        End If
    Next rw
End Sub

Private Function CleanCellText(txt As String) As String
    txt = Replace(txt, Chr(13), "")
    txt = Replace(txt, Chr(7), "")
    txt = Replace(txt, Chr(160), " ")
    CleanCellText = Trim(txt)
End Function