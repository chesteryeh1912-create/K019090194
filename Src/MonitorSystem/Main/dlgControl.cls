VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "DlgControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Enum E_TermSend      ' ﾀｰﾐﾅﾙ共通ﾀﾞｲｱﾛｸﾞ列挙値
    ets_TerminalSend = 0    ' ﾀｰﾐﾅﾙ送信ﾀﾞｲｱﾛｸﾞ
    ets_DiagSend            ' ﾙｰﾌﾟﾊﾞｯｸ送信
    ets_DiagRecv            ' ﾙｰﾌﾟﾊﾞｯｸ受信
    ets_EndPos              ' ｶｳﾝﾀ
End Enum

Public WithEvents SlaveTermDlg  As frmTermSendForm
Attribute SlaveTermDlg.VB_VarHelpID = -1
Private m_intTermDlgIndex       As Integer

' ﾀﾞｲｱﾛｸﾞのﾊﾞｲﾝﾄﾞとｲﾝﾃﾞｯｸｽ番号の保持
Public Sub BindTermDlg(SlaveTermDlg As frmTermSendForm, intIndex As Integer)
   
    Set Me.SlaveTermDlg = SlaveTermDlg
    m_intTermDlgIndex% = intIndex%
   
End Sub

' ﾀﾞｲｱﾛｸﾞのﾊﾞｲﾝﾄﾞとｲﾝﾃﾞｯｸｽ番号の保持
Private Sub SlaveTermDlg_ResponseSet(ByVal intResNo As Integer, ByVal strSendMsg As String)
    
    Dim pList   As New StringListClass
    Dim lngRet  As Long
    
    Select Case m_intTermDlgIndex%
        Case E_TermSend.ets_TerminalSend
            ' HostTerminalMsgSend
            If intResNo% = 0 Then
                ' Exit
            ElseIf intResNo% = 1 Then
                ' Send
                
                If g_typSystemParam.typFunction.intHsmsSuport% <> 0 Or _
                   g_typSystemParam.typFunction.intSecsSuport% <> 0 Then
                    Call pList.Clear
                    Call pList.Add&("1")
                    Call pList.Add&(strSendMsg$)
                    lngRet& = g_clsTerminalCtrl.CreateTerminalRequest(pList)
                    If lngRet& < 0 Then
                        'log
                    End If
                End If
                
            End If
        Case E_TermSend.ets_DiagSend
            ' HostLoopbackMsgSend
            If intResNo% = 0 Then
                ' Exit
            ElseIf intResNo% = 1 Then
                ' Send
                If g_typSystemParam.typFunction.intHsmsSuport% <> 0 Or _
                   g_typSystemParam.typFunction.intSecsSuport% <> 0 Then
                    Call pList.Clear
                    Call pList.Add&(strSendMsg$)
                    lngRet& = g_clsSemiControl.CreateStdSequence&(E_SemiCtrlEVTID.escd_LoopBackFromEq, pList)
                    If lngRet& < 0 Then
                        'log
                    End If
                End If
            End If
        Case E_TermSend.ets_DiagRecv
            ' HostLoopbackMsgRecv
            If intResNo% = 0 Then
                ' Exit
            ElseIf intResNo% = 1 Then
                ' Send
            End If
    End Select
    
End Sub
