Attribute VB_Name = "MonitorCommonModule"
'============================================================================
'
'       Line Control Monitor
'
'           [ Monitor Common Module ]
'
'           モニタシステム限定 共通関数
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2001/04/18
'                                  Code-By  H.Tozawa
'
'============================================================================
Option Explicit


' Ascii データ チェック
'   ※ LOT-ID, OPERATOR-ID なんかをチェックする
Public Function CheckAsciiInput(strData As String) As Boolean
    
    Dim blnResult   As Boolean
    Dim strWork     As String

    strWork$ = Trim$(strData$)

    blnResult = False
    If Len(strWork$) > 0 _
    And CheckKeyBuff%(strWork$, eCheckKeyParam.CheckKeyOther) = 0 Then
        If InStr(strWork$, ",") = 0 Then
            blnResult = True
        End If
    End If

    CheckAsciiInput = blnResult

End Function
'----------------------------------------------------------------------------

' フォームの 読込み状況を 確認する。
Public Function fncGetFormLoaded(ByVal strTagName As String) As Boolean

    Dim bFindResult As Boolean
    Dim intIp1      As Integer

    bFindResult = False
    
    For intIp1% = 1 To Forms.Count - 1
        
        If Forms(intIp1%).Tag = strTagName$ Then
            bFindResult = True
            Exit For
        End If
    Next intIp1%

    fncGetFormLoaded = bFindResult

End Function
'----------------------------------------------------------------------------

