Attribute VB_Name = "PictureBoxCommonModule"
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           PictureBoxCommonModule    PictureBoxCommon.bas
'
'           Window内表示 操作全般に関する標準関数Module
'
'
'                               First Revision  Hideharu Tozawa  1999/09/18
'                               3rd   Revision  Hideharu Tozawa  2001/08/06
'
' =============================================================================
Option Explicit

'==================================================================
' PictureにText表示
'==================================================================
Public Sub DrawPictureString( _
    ByRef YouPicture As Object, ByRef lpString() As String, _
    Optional intMargin As Integer = 0, _
    Optional blnMargin As Boolean = False)
    
    Dim Ip1     As Integer
    Dim intMin  As Integer
    Dim intMax  As Integer
    Dim strData As String
    
    YouPicture.Cls
    YouPicture.CurrentX = 1
    YouPicture.CurrentY = 1
    
    intMin% = LBound(lpString$)
    intMax% = UBound(lpString$)
    
    For Ip1% = intMin% To intMax%
        strData$ = lpString$(Ip1%) & vbCrLf
        Call DrawPictureStringSng(YouPicture, strData$, intMargin%, blnMargin)
    Next Ip1%
    
End Sub

'==================================================================
' PictureにText表示(全角対応)
'==================================================================
Public Sub DrawPictureStringSng( _
    ByRef YouPicture As Object, ByVal lpString As String, _
    Optional intMargin As Integer = 0, _
    Optional blnMargin As Boolean = False)

    Dim lngLp1          As Long
    Dim lngWidth        As Long
    Dim lngTextWidth    As Long
    Dim lngLen          As Long
    Dim lngXaxis        As Long
    Dim strWorkText     As String
    Dim strDrawText     As String

    lngLen& = Len(lpString$)
    lngWidth& = YouPicture.TextWidth("#")
    If blnMargin Then
        lngXaxis& = CLng(intMargin%) * lngWidth&
        YouPicture.CurrentX = lngXaxis&
    Else
        lngXaxis& = YouPicture.CurrentX
    End If
    
    strDrawText$ = ""
    
    For lngLp1& = 1& To lngLen&
        
        strWorkText$ = Mid$(lpString$, lngLp1&, 1)
        strDrawText$ = strDrawText$ & strWorkText$
        
        lngTextWidth& = LenB(StrConv(strWorkText$, vbFromUnicode))
        lngXaxis& = lngXaxis& + (lngTextWidth& * lngWidth&)
        
        If lngTextWidth& > 1& Then
            ' 全角文字発見時 再描写
            
            YouPicture.Print strDrawText$;
            YouPicture.CurrentX = lngXaxis&
            
            strDrawText$ = ""
        
        End If
    
    Next lngLp1&
    
    YouPicture.Print strDrawText$;

End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'３Ｄ枠を構成する基本枠の描画
'引数   hDC                 描画対象デバイスコンテキスト
'       lngX                左端位置
'       lngY                上端位置
'       lngX2               右端位置
'       lngY2               下端位置
'       lngEdgeType         枠の種類
'       lngFlags            描画フラグ
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub vbDrawEdge(hDC As Long, lngX As Long, lngY As Long, lngX2 As Long, lngY2 As Long, lngEdgeType As Long, Optional lngFlags As Long = BF_RECT)

    Dim r           As RECT
    
    With r
    .Left = lngX
    .Top = lngY
    .Right = lngX2 + 1&
    .Bottom = lngY2 + 1&
    End With
    
    Call DrawEdge(hDC, r, lngEdgeType, lngFlags)
    
End Sub
