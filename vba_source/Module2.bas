Attribute VB_Name = "Module2"
Option Explicit

Public Sub ReadData()
    ' データ読み取り
    Dim path As String
    path = GetFilePath()
    Call ProcessData(path)
End Sub

Public Function GetFilePath() As String
    GetFilePath = "C:\data\input.csv"
End Function

Public Sub ProcessData(ByVal filePath As String)
    ' データ処理
    Call Module1.ShowResult(100)
    ValidateInput filePath
End Sub

Private Sub ValidateInput(ByVal input As String)
    If Len(input) = 0 Then
        MsgBox "入力が空です"
    End If
End Sub
