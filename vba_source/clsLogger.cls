Attribute VB_Name = "clsLogger"
Option Explicit

Private m_logPath As String

Public Sub Initialize(ByVal logPath As String)
    m_logPath = logPath
End Sub

Public Sub LogMessage(ByVal msg As String)
    ' ログ出力
    Debug.Print Now & " - " & msg
End Sub

Public Function GetLogPath() As String
    GetLogPath = m_logPath
End Function
