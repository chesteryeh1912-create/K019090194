Attribute VB_Name = "CommunicationCommonModule"
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           CommunicationCommonModule    CommunicationCommon.bas
'
'           通信操作全般に関する標準関数Module
'
'
'                               First Revision  Hideharu Tozawa  1999/09/18
'                                 2nd Revision  Hideharu Tozawa  2002/04/16
'
' =============================================================================
Option Explicit

'==================================================================
' 通信履歴の設定
'==================================================================
Public Sub CommHistorySave(uHistory As CommHistoryType, lpMsg As String, nColor As Integer, lpTime As String)
    
    Dim nCount      As Integer
    Dim Ip1         As Integer
    Dim S1          As String
    Dim lpString    As String
    '
    nCount% = uHistory.nPushCount% + 1
    If nCount% > UBound(uHistory.lpMessage$) Then
        nCount% = 1
    End If
    '
    lpString$ = "[" & Trim$(lpTime$) & "] : "
    For Ip1% = 1 To Len(lpMsg$)
        S1$ = Mid$(lpMsg$, Ip1%, 1)
        Select Case S1$
            Case Chr$(&HD):  S1$ = "[CR]"
            Case Chr$(&HA):  S1$ = "[LF]"
            Case Chr$(&H5):  S1$ = "[ENQ]"
            Case Chr$(&H4):  S1$ = "[EOT]"
            Case Chr$(&H2):  S1$ = "[STX]"
            Case Chr$(&H3):  S1$ = "[ETX]"
            Case Chr$(&H6):  S1$ = "[ACK]"
            Case Chr$(&H15): S1$ = "[NAK]"
        End Select
        lpString$ = lpString$ & S1$
    Next Ip1%
    uHistory.lpMessage$(nCount%) = lpString$
    '
    If nColor% = 0 Then
        uHistory.nColor&(nCount%) = RGB(255, 255, 255)
    Else
        uHistory.nColor&(nCount%) = RGB(255, 0, 0)
    End If
    '
    uHistory.nPushCount% = nCount%
    uHistory.nDrawReq% = 1
    '
End Sub

'==================================================================
' 通信履歴の表示
'==================================================================
Public Sub CommHistoryDraw(nMode As Integer, uHistory As CommHistoryType, picHistory As Control)

    Dim Ip1     As Integer
    Dim intMax  As Integer
    Dim nCount  As Integer

    If uHistory.nDrawReq% <> 0 Or nMode% <> 0 Then
        picHistory.Cls
        picHistory.CurrentX = 1
        picHistory.CurrentY = 1

        nCount% = uHistory.nPushCount%
        If nCount% > 0 Then
            intMax% = UBound(uHistory.lpMessage$)
            For Ip1% = 1 To intMax%
                picHistory.ForeColor = uHistory.nColor&(nCount%)
                picHistory.Print uHistory.lpMessage$(nCount%)
                nCount% = nCount% - 1
                If nCount% = 0 Then
                    nCount% = UBound(uHistory.lpMessage$)
                End If
            Next Ip1%
        End If
        uHistory.nDrawReq% = 0
    End If
End Sub

