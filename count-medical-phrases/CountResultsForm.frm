VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} CountResultsForm 
   Caption         =   "Результаты подсчета"
   ClientHeight    =   3600
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6600
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "CountResultsForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub UserForm_Initialize()
    Me.Caption = "Результаты подсчета"
    Me.Width = 340
    Me.Height = 230
End Sub

Public Sub ShowResults(ByVal msgText As String)
    Dim lbl As Object
    On Error Resume Next
    Set lbl = Me.Controls("lblData")
    On Error GoTo 0
    
    If lbl Is Nothing Then
        Set lbl = Me.Controls.Add("Forms.Label.1", "lblData", True)
        lbl.Left = 15
        lbl.Top = 15
        lbl.Width = Me.InsideWidth - 30
        lbl.Height = Me.InsideHeight - 30
        lbl.Font.Name = "Segoe UI"
        lbl.Font.Size = 10
    End If
    
    lbl.Caption = msgText
    Me.Repaint
End Sub
