Attribute VB_Name = "modLoopbackControl"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ループバック画面制御モジュール
' ﾌｧｲﾙ正式名：modLoopbackControl.mod
' ﾌｧｲﾙの説明：ホストから受信したループバックにより画面表示する機能を提供するﾓｼﾞｭｰﾙ
'
'                       FirstRev.   2009/04/23 By T.Tometsuka. 設計
'                       Rev 00      2009/04/23 By T.Tometsuka. ﾘﾘｰｽ
'
' ===========================================================================
'
' +--------------------------------------------------------------------+
' |                                                                    |
' | このソフトウェアの著作権は、セファテクノロジー株式会社にあります。 |
' | セファテクノロジー株式会社の書面による許諾を受けることなく、       |
' | 複写・転載・転用すること、複製する事、及び配布する事は禁止します。 |
' | このソフトウェアに搭載された機能・情報の使用による第三者の         |
' | 特許権・実用新案権・意匠権・著作権の侵害について、                 |
' | 弊社はその責任を負いません。                                       |
' | このソフトウェアに搭載された機能・内容は、特に理由を定める事や 、  |
' | 予告する事なく将来変更する場合があります。                         |
' |                                                                    |
' +--------------------------------------------------------------------+
'
Option Explicit

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RecvLoopback
' 機  能：ﾎｽﾄからのﾙｰﾌﾟﾊﾞｯｸを処理する
' 引  数：StringListClass : ﾙｰﾌﾟﾊﾞｯｸﾃﾞｰﾀ (pListは 0:RECV-ABS 1:SEND-ABS である)
' 戻り値：Long : 結果(0:了解  n:不正)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RecvLoopback(ByRef pArgList As StringListClass) As Long

    Dim lngRet  As Long
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    If pArgList Is Nothing Then
        ' ﾘｽﾄ異常
        GoTo ExitFunc
    End If
    
    If pArgList.Count < 2 Then
        ' ﾘｽﾄｱｲﾃﾑ数異常
        GoTo ExitFunc
    End If
    
    If Not zfunIsLoaded("frmLoopback") Then
        Call Load(frmLoopback)
    End If
    Call frmLoopback.ShowLoopback(pArgList.Strings(0), pArgList.Strings(1), frmMonitorMain)
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    RecvLoopback = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
    Call GS_LogError("modLoopbackControl.RecvLoopback:exception", Err.Number, Err.Source, Err.Description)
GoTo ExitFunc

End Function


' ---------------------------------------------------------------------------
' 関数名：zfunIsLoaded
' 機  能：目的のﾌｫｰﾑがﾛｰﾄﾞ済みか調べる
' 引  数：String : ﾌｫｰﾑのNameﾌﾟﾛﾊﾟﾃｨ文字列
' 戻り値：Boolean : ﾛｰﾄﾞ済みか否か
' ---------------------------------------------------------------------------
Private Function zfunIsLoaded(ByVal strFormName As String) As Boolean
    
    Dim blnRet  As Boolean
    Dim pForm   As Form

    Call Err.Clear
    On Error GoTo ExitFunc
    
    blnRet = False
    
    For Each pForm In Forms
        If pForm.Name = strFormName Then
            blnRet = True
            Exit For
        End If
    Next pForm
    
    Set pForm = Nothing
    
ExitFunc:
    On Error GoTo 0
    zfunIsLoaded = blnRet
End Function

