Attribute VB_Name = "Module1"
Option Explicit

Public Sub Main()
    ' エントリーポイント
    Dim result As Long
    result = CalcTotal(10, 20)
    Call ShowResult(result)
    Module2.ReadData
    Application.Run "DynamicProc"
End Sub

Public Sub ShowResult(ByVal value As Long)
    MsgBox "合計: " & value
End Sub

Public Function CalcTotal(ByVal a As Long, ByVal b As Long) As Long
    CalcTotal = a + b
    Call HelperFunc
End Function

Private Sub HelperFunc()
    ' 内部ヘルパー
    Debug.Print "HelperFunc called"
End Sub
