Attribute VB_Name = "SgnlTowerFileControl"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：Signal Tower File Control Module (ｼｸﾞﾅﾙﾀﾜｰ制御ﾌｧｲﾙ管理ﾓｼﾞｭｰﾙ)
' ﾌｧｲﾙ正式名：SgnlTowerFileControl.mod
' ﾌｧｲﾙの説明：ｼｸﾞﾅﾙﾀﾜｰ制御ﾌｧｲﾙの管理ﾓｼﾞｭｰﾙ
'
'                       FirstRev.   2009/02/21 By H.Tokieda 設計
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
' 内部宣言
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' 定数
Private Const MDEF_SGNLTOWER_FILE As String = "SgnlTower.DAT"
Private Const MDEF_SGNLTOWER_ADR     As Long = 1190&
Private Const MDEF_SGNLTOWER_CNT     As Long = 10&

' 変数
Private mstrFileName    As String
Private mclsSigMap      As SignalTowerMap

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetSgnlTowerMap
' 機  能：ﾏｯﾌﾟﾃﾞｰﾀの授受を行う
' 引  数：SignalTowerMap : ｺﾋﾟｰ先
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetSgnlTowerMap(ByRef pMap As SignalTowerMap) As Long
    
    Dim lngRet  As Long
    
    lngRet& = -1
    If pMap Is Nothing Then
        Exit Function
    End If
    
    lngRet& = pMap.ListCopy&(mclsSigMap)
    
    GetSgnlTowerMap& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetSgnlTowerMap
' 機  能：ﾏｯﾌﾟﾃﾞｰﾀの授受を行う
' 引  数：SignalTowerMap : ｺﾋﾟｰ元
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SetSgnlTowerMap(ByRef pMap As SignalTowerMap) As Long
    
    Dim lngRet  As Long
    
    Call Err.Clear
    On Error GoTo ExitFunc

    lngRet& = -1
    If pMap Is Nothing Then
        GoTo ExitFunc
    End If
    
    lngRet& = mclsSigMap.ListCopy&(pMap)
    
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog("SetSgnlTowerMap", "ListCopy - Ans:[" & lngRet& & "]", True)
    End If
    On Error GoTo 0
    SetSgnlTowerMap& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：InitSgnlTowerMap
' 機  能：ﾏｯﾌﾟﾃﾞｰﾀの初期化を行う
' 引  数：Boolean : True : 開始、False : 終了
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function InitSgnlTowerMap(ByVal blnSet As Boolean) As Long
    
    Dim strFile As String
    Dim lngRet  As Long
    
    Call Err.Clear
    On Error GoTo ErrExit

    lngRet& = -1
    
    If blnSet Then
        Set mclsSigMap = New SignalTowerMap
        Call mclsSigMap.ListClear
        lngRet& = LoadSgnlTowerMap&
    Else
        Call mclsSigMap.ListClear
        Set mclsSigMap = Nothing
        lngRet& = 0
    End If
    
ErrExit:
    On Error GoTo 0
    InitSgnlTowerMap = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SaveSgnlTowerMap
' 機  能：ﾏｯﾌﾟﾃﾞｰﾀのﾌｧｲﾙ保存を行う
' 引  数：なし
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SaveSgnlTowerMap() As Long
    
    Dim lngErr  As Long
    Dim lngRet  As Long
    Dim strFile As String
    Dim strLog  As String
    Dim strDesc As String
    
    Call Err.Clear
    On Error Resume Next
    
    lngErr = Err.Number
    strLog$ = "SaveSgnlTowerMap"
    
    On Error GoTo 0
    
    If lngErr <> 0 Then
        Exit Function
    End If
    
    strFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_DATABASE_DIR$ & MDEF_SGNLTOWER_FILE$
    
    lngRet& = mclsSigMap.FileSave&(strFile$)
    If lngRet& <> 0 Then
        strDesc$ = "Ans: [" & lngRet& & "], FileName: [" & strFile$ & "]"
        Exit Function
    End If
    
    SaveSgnlTowerMap& = lngRet&

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LoadSgnlTowerMap
' 機  能：ﾏｯﾌﾟﾃﾞｰﾀのﾌｧｲﾙ読込を行う
' 引  数：なし
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LoadSgnlTowerMap() As Long
    
    Dim lngErr  As Long
    Dim lngRet  As Long
    Dim strFile As String
    Dim strLog  As String
    Dim strDesc As String
    
    Call Err.Clear
    On Error Resume Next
    
    lngErr = Err.Number
    strLog$ = "LoadSgnlTowerMap"
    
    On Error GoTo 0
    
    If lngErr <> 0 Then
        Exit Function
    End If
    
    strFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_DATABASE_DIR$ & MDEF_SGNLTOWER_FILE$
    
    lngRet& = mclsSigMap.FileLoad&(strFile$)
    If lngRet& <> 0 Then
        strDesc$ = "Ans: [" & lngRet& & "], FileName: [" & strFile$ & "]"
        Exit Function
    End If
    
    LoadSgnlTowerMap& = lngRet&
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SendSgnlTowerMap
' 機  能：ﾏｯﾌﾟﾃﾞｰﾀのPlc送信を行う
' 引  数：なし
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SendSgnlTowerMap() As Long
    
    Dim intAns              As Integer
    Dim lngAddr             As Long
    Dim lngStatLp           As Long
    Dim lngStatMax          As Long
    Dim lngUnitLp           As Long
    Dim lngUnitMax          As Long
    Dim lngWordCount        As Long
    Dim lngWordLen          As Long
    Dim lngRet              As Long
    Dim strCommand          As String
    Dim strComMsg           As String
    Dim strLog              As String
    Dim strDesc             As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "SendSgnlTowerMap"
    lngRet& = -1
    
    ' 書込先のｾｯﾄ
    strComMsg$ = "SgnlTowerDataWrite"
    lngAddr& = MDEF_SGNLTOWER_ADR&          ' 先頭ｱﾄﾞﾚｽ
    lngStatMax& = mclsSigMap.StatusCount&   ' ｽﾃｰﾀｽ数
    
    strCommand$ = ""
    lngUnitMax& = mclsSigMap.StatusUnit%    ' ｼｸﾞﾅﾙ数
    
    lngWordLen& = lngUnitMax& \ 4           ' ﾜｰﾄﾞ長
    If lngUnitMax& Mod 4 <> 0 Then
        lngWordLen& = lngWordLen& + 1       ' 余りがあればﾜｰﾄﾞ長修正
        Call zsubLog(strLog$, "WordLen:[" & lngWordLen& & "]", True) ' そんなハズはない
    End If
    ' 4ｼｸﾞﾅﾙ分
    lngWordCount& = lngWordLen& * lngStatMax&  ' ﾜｰﾄﾞ数
    lngUnitMax& = lngWordLen& * 4          ' ｽﾃｰﾀｽあたりのﾋﾞｯﾄ数
    '
    lngStatLp& = 0                          ' ｽﾃｰﾀｽｶｳﾝﾀ
    Do While lngStatLp& < lngStatMax&
        lngUnitLp& = 0
        Do While lngUnitLp& < lngUnitMax&
            ' ｽﾃｰﾀｽﾃﾞｰﾀをﾜｰﾄﾞ単位で取得
            strCommand$ = strCommand$ & Right$("0" & Hex$(mclsSigMap.StatusValue(lngStatLp&, lngUnitLp&)), 1)
            lngUnitLp& = lngUnitLp& + 1
        Loop
        lngStatLp& = lngStatLp& + 1
    Loop
    
    ' 直接書込み
    intAns% = WriteMelsecDynamicAccessCommand%(strComMsg$, lngAddr&, lngWordCount&, strCommand$)
    If intAns% <> 0 Then
        strDesc$ = "WriteMelsecDynamicAccessCommand - Ans:[" & intAns% & "], ComMsg:[" & strComMsg$ & "], Addr:[" & lngAddr& & "], Count:[" & lngWordCount& & "], Command:[" & strCommand$ & "]"
        GoTo ExitFunc
    End If
    
    lngRet& = 0
        
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, strDesc$, True)
    End If
    SendSgnlTowerMap& = lngRet&
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

' ---------------------------------------------------------------------------
' 関数名：zsubErrLog
' 機  能：ﾓｼﾞｭｰﾙ専用ｴﾗｰﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
' status：新規作成
' ---------------------------------------------------------------------------
Private Sub zsubErrLog(ByVal strModName As String, _
                       ByVal lngErrNum As Long, _
                       ByVal strErrSrc As String, _
                       ByVal strErrDesc As String)

    Dim strLog  As String
    
    If strModName$ = "" Then Exit Sub          ' 対象ﾃﾞｰﾀ無し
    
        strLog$ = strModName$ & ": Error Occured "
    
    Call GS_LogError("SgnlTowerFileControl." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLog
' 機  能：ﾓｼﾞｭｰﾙ専用ﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：String  : ﾛｸﾞ文字列(詳細)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
' status：新規作成
' ---------------------------------------------------------------------------
Private Sub zsubLog(ByVal strModName As String, _
                    Optional ByVal strDesc As String = "", _
                    Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' 対象ﾃﾞｰﾀ無し
    
    If blnErr Then
        strFail$ = ": ProcessFail "
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    Call GS_LogEvt("SgnlTowerFileControl." & strLog$, blnErr)
    
End Sub

