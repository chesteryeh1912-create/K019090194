Attribute VB_Name = "ScreenSaverControlModule"
Option Explicit

Private m_blnRefreshFlag As Boolean

' スクリーンセーバーへのリフレッシュ要求
Public Sub ScreenSaverRefresh()
    
    m_blnRefreshFlag = True
    
End Sub

Public Sub ScreenSaverRefreshMain()

    Dim strSend     As String
    Dim intResult   As Integer
    
    If m_blnRefreshFlag Then
        
        m_blnRefreshFlag = False
    
    End If

End Sub
