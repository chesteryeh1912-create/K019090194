Attribute VB_Name = "modRecipeCommandControl"


' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：リモートコマンド制御モジュール
' ﾌｧｲﾙ正式名：modRemoteCommandControl.mod
' ﾌｧｲﾙの説明：ホストから受信したリモートコマンドを制御する機能を提供するﾓｼﾞｭｰﾙ
'
'                       FirstRev.   2009/04/13 By H.Tokieda.   設計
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
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

Private Enum E_PPPStatus    ' ProcessProgramPermissionStatus応答列挙値
    epppst_Success = 0      ' OK
    epppst_Ng_Exist         ' 既に持っている
    epppst_Ng_RcpFull       ' Space 無し
    epppst_Ng_Ppid          ' 無効 PPID
    epppst_Ng_Busy          ' Busy,Retry要求
    epppst_Ng_NotAllow      ' 不許可
End Enum

Private Enum E_RecipeAckc7  ' Stream7系受信応答Ackc列挙値
    erak07_Success = 0      ' 許可された
    erak07_Ng_NotAllow      ' 不許可
    erak07_Ng_Length        ' Length Error
    erak07_Ng_Array         ' 配列 Over Flow
    erak07_Ng_Ppid          ' PPID 未定義
    erak07_Ng_Mode          ' Mode Err
End Enum

Private Const MDEF_ITEMCOUNT_01 As Integer = 2

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Fm_strInqPpid           As String       ' Recipe ID (Infineon Dresden special specification)
Private m_clsOpal               As New OpalClass

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RecvRecipeCommand_0701(S07F01)
' 機  能：ﾎｽﾄからのﾚｼﾋﾟｺﾏﾝﾄﾞ(S07F01)を処理する
' 引  数：StringListClass : ｱｲﾃﾑﾘｽﾄ (PPID,LENGTH)
' 戻り値：Long : 結果 成功時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RecvRecipeCommand_0701(ByRef pList As StringListClass, ByVal blnCheck As Boolean) As Long

    Dim lngAns      As Long
    Dim lngLength   As Long
    Dim intMax      As Integer
    Dim intLp       As Integer
    Dim intRcpType  As Integer
    Dim strPPID     As String
    Dim strLog      As String
    Dim blnForce    As Boolean
    Dim pErrInfo    As RecipeErrInfo
    Dim enmRet      As E_PPPStatus
    Dim pRcpList    As New StringListClass

    Call Err.Clear
    On Error GoTo ErrExit

    strLog$ = "RecvRecipeCommand_0701"
    enmRet = E_PPPStatus.epppst_Ng_Ppid ' PPID不正 (ﾃﾞﾌｫﾙﾄAckc)

    If Not fncGetOnLineStat(True) Then
        ' ｵﾝﾗｲﾝﾘﾓｰﾄでなかったら,現在実行できない
        enmRet = E_PPPStatus.epppst_Ng_NotAllow
        GoTo ExitFunc
    End If

    If pList Is Nothing Then
        ' ﾘｽﾄ異常
        enmRet = E_PPPStatus.epppst_Ng_Ppid
        GoTo ExitFunc
    End If

    If pList.Count& <> MDEF_ITEMCOUNT_01% Then
        ' ﾘｽﾄ異常(ｱｲﾃﾑ数)
        enmRet = E_PPPStatus.epppst_Ng_Ppid
        GoTo ExitFunc
    End If

    ' ﾚｼﾋﾟIDﾁｪｯｸ
    strPPID$ = Trim$(pList.Strings$(0))
    If strPPID$ = "" Then
        ' PPID異常
        enmRet = E_PPPStatus.epppst_Ng_Ppid
        GoTo ExitFunc
    End If

    ' PPID duplication check
    If Not fncSaveCheckPpid(strPPID$, pErrInfo) Then
        ' 重複PPID有り
        enmRet = E_PPPStatus.epppst_Ng_Exist
        GoTo ExitFunc
    End If

    ' ﾚﾝｸﾞｽﾁｪｯｸ
    lngLength& = m_clsOpal.CLngDef&(pList.Strings$(1), -1)
    If lngLength& < 1 Then
        ' ﾚﾝｸﾞｽ値異常
        enmRet = E_PPPStatus.epppst_Ng_NotAllow
        GoTo ExitFunc
    End If

    If Not blnCheck Then
        Call zsubSetInquirePpid(strPPID$)   ' Set InquiredPpid
    End If

    enmRet = E_PPPStatus.epppst_Success  ' 許可(正常Ackc)

ExitFunc:
    If enmRet <> E_PPPStatus.epppst_Success Then
        ' Error Log
        Call zsubLogEx(strLog$, pList, "Ret:[" & enmRet & "]", True)
    End If
    On Error GoTo 0
    RecvRecipeCommand_0701& = enmRet
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function
' <***

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RecvRecipeCommand_0717(S07F17)
' 機  能：ﾎｽﾄからのﾚｼﾋﾟｺﾏﾝﾄﾞ(S07F17)を処理する
' 引  数：StringListClass : ｱｲﾃﾑ値ﾘｽﾄ
' 戻り値：Long : 結果 成功時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RecvRecipeCommand_0717(ByRef pList As StringListClass) As Long
    
    Dim enmRet      As E_RecipeAckc7
    Dim blnAns      As Boolean
    Dim intCount    As Integer
    Dim intLp       As Integer
    Dim intMax      As Integer
    Dim intRcpType  As Integer
    Dim intRcpNum   As Integer
    Dim lngAns      As Long
    Dim lngRcpNum   As Long
    Dim strPPID     As String
    Dim strLog      As String
    Dim pCurRcp     As New NumericListClass
    Dim pWork       As New NumericListClass
    Dim pErrInfo    As RecipeErrInfo
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "RecvRecipeCommand_0717"
    enmRet = E_RecipeAckc7.erak07_Ng_Ppid ' PPID不正 (ﾃﾞﾌｫﾙﾄAckc)

    If pList Is Nothing Then
        ' ﾘｽﾄが無効
        enmRet = E_RecipeAckc7.erak07_Ng_Ppid
        GoTo ExitFunc
    End If

    ' 受信ﾘｽﾄのｶｳﾝﾄﾁｪｯｸ(下限)
    If pList.Count& < 1 Then
        ' ﾘｽﾄ数が無効
        enmRet = E_RecipeAckc7.erak07_Ng_Ppid
        GoTo ExitFunc
    End If
    
    ' 受信ﾘｽﾄのｶｳﾝﾄﾁｪｯｸ(上限)
'    intRcpType% = g_intWaferMode%
    If 0 < intRcpType% Then
        ' 指定(または現在ﾓｰﾄﾞ)種別のﾚｼﾋﾟのみｾｯﾄ
        intCount% = DEFP_RECIPE_MAX%
    Else
        ' 全てｾｯﾄ
        intCount% = DEFP_RECIPE_MAX% * g_typSystemParam.typRecipe.intRecipeTypeCount%
    End If
    If intCount% < pList.Count& Then
        ' ｶｳﾝﾄｵｰﾊﾞｰ
        enmRet = E_RecipeAckc7.erak07_Ng_Array
        GoTo ExitFunc
    End If
    
    ' 着工中は実行しない　(fix_op)
    If zfunGetEditNgFlag Then
        enmRet = E_RecipeAckc7.erak07_Ng_Mode
        GoTo ExitFunc
    End If
    
    ' 削除除外ﾘｽﾄの作成
    lngAns& = zfunMakeCurUseRcpList(pCurRcp, False)
    If lngAns& <> 0 Then
        ' 着工中は無条件NG(ﾎｽﾄ仕様に併せて適宜変更する)
        enmRet = E_RecipeAckc7.erak07_Ng_NotAllow
        GoTo ExitFunc
    End If
    
    ' 受信PPIDの整合性ﾁｪｯｸを行う
    intMax% = pList.Count&
    intLp% = 0
    Do While intLp% < intMax%
        strPPID$ = pList.Strings$(intLp%)
        If strPPID$ = "" Then
            ' ﾚｼﾋﾟIDが無効
            enmRet = E_RecipeAckc7.erak07_Ng_Ppid
            GoTo ExitFunc
        End If
                
        blnAns = fncSaveCheckPpid(strPPID$, pErrInfo)
        If blnAns Then
            ' ﾚｼﾋﾟIDが無効(該当無し)
            enmRet = E_RecipeAckc7.erak07_Ng_Ppid
            GoTo ExitFunc
        ElseIf pErrInfo.lngErrRowPos& < 1 Then
            ' 内部ｴﾗｰ(不要?)
            enmRet = E_RecipeAckc7.erak07_Ng_Ppid
            GoTo ExitFunc
        End If
        
        If 0 < pCurRcp.Count& Then
            ' 削除不許可ﾘｽﾄが有効
            lngAns& = pCurRcp.CountMatch(pErrInfo.lngErrRowPos&, E_NumericCompareType.enct_Equal)
            If -1 < lngAns& Then
                ' 現在使用中(ﾚｼﾋﾟ番号が削除不許可ﾘｽﾄにﾏｯﾁした)
                enmRet = E_RecipeAckc7.erak07_Ng_NotAllow
                GoTo ExitFunc
            End If
        End If
        ' 削除RcpIDﾘｽﾄに登録する
        Call pWork.Add&(pErrInfo.lngErrRowPos&)
        intLp% = intLp% + 1
    Loop
    
    ' 削除実行
    intMax% = pWork.Count&
    intLp% = 0
    Do While intLp% < intMax%
        lngRcpNum& = pWork.Numeric&(intLp%)
        Call RecipeDataFileDelete(lngRcpNum&)
        intLp% = intLp% + 1
    Loop
        
    enmRet = E_RecipeAckc7.erak07_Success ' 許可(正常Ackc)

ExitFunc:
    If enmRet <> E_RecipeAckc7.erak07_Success Then
        Call zsubLog(strLog$, "Ret:[" & enmRet & "]", True)
    End If
    On Error GoTo 0
    RecvRecipeCommand_0717& = enmRet
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RecvRecipeCommand_0719(S07F19)
' 機  能：ﾎｽﾄからのﾚｼﾋﾟｺﾏﾝﾄﾞ(S07F19)を処理する
' 引  数：StringListClass : ｱｲﾃﾑ値ﾘｽﾄ
' 戻り値：Long : 結果 成功時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RecvRecipeCommand_0719(ByRef pList As StringListClass) As Long
    
    
    Dim lngRet      As Long
    Dim intLp       As Integer
    Dim intEnd      As Integer
    Dim intRcpType  As Integer
    Dim strPPID     As String
    Dim strLog      As String
    
    Call Err.Clear
    On Error GoTo ErrExit

    strLog$ = "RecvRecipeCommand_0719"
    lngRet& = -1
    
    If pList Is Nothing Then
        lngRet& = -3
        GoTo ExitFunc
    End If
    Call pList.Clear

    ' ﾘｽﾄ範囲をｾｯﾄ
    If 0 < intRcpType% Then
        ' 指定(または現在ﾓｰﾄﾞ)種別のﾚｼﾋﾟのみｾｯﾄ
        intLp% = (intRcpType% - 1) * DEFP_RECIPE_MAX% + 1
        intEnd% = intRcpType% * DEFP_RECIPE_MAX%
    Else
        ' 全てｾｯﾄ
        intLp% = 1
        intEnd% = DEFP_RECIPE_MAX% * g_typSystemParam.typRecipe.intRecipeTypeCount%
    End If
    
    Do While intLp% <= intEnd%
        strPPID$ = g_typRecipeData(intLp%).strRecipeID$
        If strPPID$ <> "" Then
            ' ﾚｼﾋﾟ登録有り
            Call pList.Add&(strPPID$)
        End If
        intLp% = intLp% + 1
    Loop
        
    lngRet& = 0 ' 許可(正常Ackc)

ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "]", True)
    End If
    On Error GoTo 0
    RecvRecipeCommand_0719& = lngRet&
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RecvRecipeCommand_0723(S07F23)
' 機  能：ﾎｽﾄからのﾚｼﾋﾟｺﾏﾝﾄﾞ(S07F23)を処理する
' 引  数：String          : PPID
' 　  　：Long            : CCode番号
' 　  　：StringListClass : ｱｲﾃﾑ値ﾘｽﾄ
' 戻り値：Long : 結果 0:許可, 1:不許可, 2:Length無効, 3:配列Over, 4:PPID不正, 5:ModeErr(CCODE Err?)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RecvRecipeCommand_0723(ByVal strPPID As String, _
                                       ByVal lngCcode As Long, _
                                       ByRef pList As StringListClass) As Long
    
    Dim enmRet      As E_RecipeAckc7
    Dim blnAns      As Boolean
    Dim intCheckNum As Integer
    Dim lngRcpLp    As Long
    Dim lngRcpMax   As Long
    Dim lngRcpType  As Long
    Dim lngAns      As Long
    Dim lngRcp      As Long
    Dim strWork     As String
    Dim strLog      As String
    Dim pErrInfo    As RecipeErrInfo
    Dim pData       As RecipeDataType
    Dim pRcpList    As New StringListClass
    Dim pLine       As New StringListClass
    Dim pWork       As New StringListClass
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "RecvRecipeCommand_0723"
    enmRet = E_RecipeAckc7.erak07_Ng_Ppid ' PPID不正 (ﾃﾞﾌｫﾙﾄAckc)
    
    ' 着工中は実行しない　(fix_op)
    If zfunGetEditNgFlag Then
        enmRet = E_RecipeAckc7.erak07_Ng_Mode
        GoTo ExitFunc
    End If
    
    ' CCodeをﾚｼﾋﾟ種別番号に変換
    lngAns& = zfunConvCcode2RcpTypeNum&(lngCcode&, lngRcpType&)
    If lngAns& <> 0 Then
        ' CCode異常
        enmRet = E_RecipeAckc7.erak07_Ng_Mode
        GoTo ExitFunc
    End If
    
    ' ﾚｼﾋﾟIDﾁｪｯｸ
    If Trim(strPPID$) = "" Then
        ' PPID異常(ﾚｼﾋﾟID無し)
        enmRet = E_RecipeAckc7.erak07_Ng_Ppid
        GoTo ExitFunc
    End If
'<--- del. 2018/11/19 J.Hsieh---> ' 20210811 allen mark
''    If Trim(strPPID$) <> Fm_strInqPpid$ Then
''        ' PPID異常(InquireされていないPPIDをｾｯﾄしようとした)
''        enmRet = E_RecipeAckc7.erak07_Ng_Ppid
''        GoTo ExitFunc
''    End If
    
    ' Infineon Dresden特殊仕様 (S7F1が必要)
    ' S07F01で再ﾁｪｯｸ
    Call pWork.Clear
    Call pWork.Add&(Trim(strPPID$))
    Call pWork.Add&(CStr(pList.Count&))
    lngAns& = RecvRecipeCommand_0701(pWork, True)
    If lngAns& <> 0 Then
        ' 既に持っている,Space無し,無効PPID
        enmRet = E_RecipeAckc7.erak07_Ng_NotAllow
        GoTo ExitFunc
    End If
    
    ' PPID重複ﾁｪｯｸ
    If Not fncSaveCheckPpid(strPPID$, pErrInfo) Then
        ' 重複PPID有り
        enmRet = E_RecipeAckc7.erak07_Ng_NotAllow
        GoTo ExitFunc
    End If
    
    ' PPIDﾘｽﾄから空きﾚｼﾋﾟIDを取得
    blnAns = False
    lngRcpLp = (lngRcpType - 1) * DEFP_RECIPE_MAX% + 1
    lngRcpMax = lngRcpType * DEFP_RECIPE_MAX%
    Do While lngRcpLp <= lngRcpMax
        
        strWork = g_typRecipeData(lngRcpLp).strRecipeID
        If strWork = "" Then
            ' 空き番号発見
            blnAns = True
            Exit Do
        End If
        lngRcpLp = lngRcpLp + 1
    Loop
    If Not blnAns Then
        ' 対象ﾚｼﾋﾟ種別用の空き番号が無い
        enmRet = E_RecipeAckc7.erak07_Ng_NotAllow
        GoTo ExitFunc
    End If
    
    intCheckNum% = m_typRecipeListIndex.intItemTotal%(lngRcpType&)
    
    If intCheckNum% < pList.Count& Then
        ' 配列数ｵｰﾊﾞｰ
        enmRet = E_RecipeAckc7.erak07_Ng_Array
        GoTo ExitFunc
    ElseIf pList.Count& < intCheckNum% Then
        ' 配列数不足
        enmRet = E_RecipeAckc7.erak07_Ng_Length
        GoTo ExitFunc
    Else ' pList.Count& = intCount%
        ' 値のﾁｪｯｸ
        blnAns = False  ' 初期化
        '
        ' 受信ｱｲﾃﾑﾘｽﾄをﾚｼﾋﾟ型ﾃﾞｰﾀにｾｯﾄする

        lngAns& = zfunConvList2RcpData&(lngRcpType&, pList, pData)
        If lngAns& = 0 Then
            ' ﾚｼﾋﾟ型ﾃﾞｰﾀの個別ｱｲﾃﾑ範囲をﾁｪｯｸする
            blnAns = fncRecipeDataCheck(lngRcpType&, pData, pErrInfo)
        End If
        If Not blnAns Then
            ' 無効なﾃﾞｰﾀを含む(ﾚｼﾋﾟ型ﾃﾞｰﾀ範囲ｴﾗｰ有り)
            enmRet = E_RecipeAckc7.erak07_Ng_NotAllow
            Call zsubLog(strLog$, "Ans:[" & lngAns& & "], ErrMsg:[" & pErrInfo.strErrMessage$ & "]")
            GoTo ExitFunc
        End If
        
        pData.strRecipeID$ = Trim(strPPID$)
        lngAns& = RecipeDataSaveFunction&(lngRcpLp&, pData, False)
        If lngAns& <> 0 Then
            Call zsubLog(strLog$, "RecipeDataSaveFunction-NG, Ans:[" & lngAns& & "]", True)
        End If
        
        ' Infineon Dresden 特殊仕様 (S7F1が必要)
        Call zsubSetInquirePpid ' 問い合わせPPIDをｸﾘｱ
    End If
    
    enmRet = E_RecipeAckc7.erak07_Success ' 許可(正常Ackc)

ExitFunc:
    If enmRet <> E_RecipeAckc7.erak07_Success Then
        Call zsubLog(strLog$, "Ret:[" & enmRet & "], PPID:[" & strPPID & "], CCode:[" & lngCcode& & "]", True)
    End If
    On Error GoTo 0
    RecvRecipeCommand_0723& = enmRet
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RecvRecipeCommand_0725(S07F25)
' 機  能：ﾎｽﾄからのﾚｼﾋﾟｺﾏﾝﾄﾞ(S07F25)を処理する
' 引  数：String          : PPID
' 　  　：Long            : CCode番号
' 　  　：StringListClass : ｱｲﾃﾑ値ﾘｽﾄ
' 戻り値：Long : 結果 成功時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RecvRecipeCommand_0725(ByVal strPPID As String, _
                                       ByRef lngCcode As Long, _
                                       ByRef pList As StringListClass) As Long
    
    Dim blnAns      As Boolean
    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim lngRcpType  As Long
    Dim lngWork     As Long
    Dim pErrInfo    As RecipeErrInfo
    Dim pWork       As New StringListClass
    Dim intRcp      As Integer
    Dim strLog      As String
    
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "RecvRecipeCommand_0725"
    lngRet& = -1
    
    If pList Is Nothing Then
        ' ﾘｽﾄが無効
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    If strPPID$ = "" Then
        ' ﾚｼﾋﾟIDが無効
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    blnAns = fncSaveCheckPpid(strPPID$, pErrInfo, intRcp%)
    If blnAns Then
        ' ﾚｼﾋﾟIDが無効(該当無し)
        lngRet& = -4
        GoTo ExitFunc
    End If
    
    If 0 < pErrInfo.lngErrRowPos& Then
        
        ' ﾚｼﾋﾟ番号のｱｲﾃﾑをﾘｽﾄにｾｯﾄする
        Call pWork.Clear
        lngAns& = zfunGetRcpItemList&(pErrInfo.lngErrRowPos&, lngRcpType&, pWork)
        If lngAns& <> 0 Then
            ' ｱｲﾃﾑﾘｽﾄ作成失敗
            lngRet& = -5
            GoTo ExitFunc
        End If
        
        ' ﾚｼﾋﾟ種別番号をCcodeに変換する
        lngAns& = zfunConvRcpTypeNum2Ccode(lngRcpType&, lngWork&)
        If lngAns& <> 0 Then
            ' Ccode変換失敗
            lngRet& = -6
            GoTo ExitFunc
        End If
        
        Call pList.CopyFrom(pWork)
        lngCcode& = lngWork&
        lngRet& = 0 ' 許可(正常Ackc)
    
    End If
    
ExitFunc:
    If lngRet& <> 0 Then
        Call pList.Clear
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], PPID:[" & strPPID & "], CCode:[" & lngCcode& & "]", True)
    End If
    On Error GoTo 0
    RecvRecipeCommand_0725& = lngRet&
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

' Infineon Dresden特殊仕様
' ---------------------------------------------------------------------------
' 関数名：zsubSetInquirePpid
' 機  能：PPID文字列をﾓｼﾞｭｰﾙ変数にｾｯﾄする
' 引  数：String : PPID文字列
' ---------------------------------------------------------------------------
Private Sub zsubSetInquirePpid(Optional ByVal strPPID As String = "")

    Fm_strInqPpid$ = strPPID$

End Sub

' ---------------------------------------------------------------------------
' 関数名：zfunConvList2RcpData
' 機  能：ﾚｼﾋﾟｱｲﾃﾑﾘｽﾄをﾚｼﾋﾟﾃﾞｰﾀにｾｯﾄする
' 引  数：Integer         : ﾚｼﾋﾟ種別番号
' 　  　：StringListClass : ﾚｼﾋﾟｱｲﾃﾑ値ﾘｽﾄ
' 　  　：RecipeDataType  : ﾚｼﾋﾟﾃﾞｰﾀ
' 戻り値：Long : 結果 , 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Private Function zfunConvList2RcpData(ByVal intRcpType As Integer, ByRef pList As StringListClass, ByRef pData As RecipeDataType) As Long
    
    Dim lngRet      As Long
    Dim intMax      As Integer
    Dim intRcpFileLp As Integer
    Dim intRcpItemLp As Integer
    Dim intCount    As Integer
    Dim intDigit    As Integer
    Dim intWordNum  As Integer
    Dim lngValue    As Long
    Dim strValue    As String
    Dim intDiff     As Integer
    Dim intPos      As Integer
    
    lngRet& = -1
    
    If intRcpType < 1 Then
        ' ﾚｼﾋﾟ種別異常
        lngRet& = -2
        
    End If
    
    intDiff% = 0
    intCount% = 0
    Call RecipeDataInit(pData)
    
    intMax% = m_typRecipeListIndex.intFileMaxCount%
    For intRcpFileLp% = 1 To intMax%
        If m_typRecipeListIndex.intTypeNo%(intRcpFileLp%) = intRcpType% Then
            intDiff% = intDiff% + 1
            For intRcpItemLp% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
                If m_typRecipeListText(intRcpFileLp%, intRcpItemLp%).strNo$ = "" Then
                    ' 以降ﾃﾞｰﾀ無し
                    Exit For
                End If
                    
                strValue$ = pList.Strings$(intCount%)
                
                intDigit% = m_typRecipeListText(intRcpFileLp%, intRcpItemLp%).intDigit%

                If 0 < intDigit% Then
                    ' 小数点を受信ﾃﾞｰﾀに反映させる
                    strValue$ = Left(strValue$, Len(strValue) - intDigit%) & "." & Right(strValue, intDigit%)
                End If
                
                pData.strRecipeData$(intDiff%, intRcpItemLp%) = strValue$
                intCount% = intCount% + 1
                
            Next intRcpItemLp%
        End If
    Next intRcpFileLp%
    
    lngRet& = 0
    
zfunConvList2RcpData& = lngRet&

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunMakeCurUseRcpList
' 機  能：現在使用中のﾚｼﾋﾟIDﾘｽﾄを作成する
' 引  数：NumericListClass : 現在使用中のﾚｼﾋﾟIDﾘｽﾄ
' 　  　：Boolean          : NGﾌﾗｸﾞ(着工時は全てNGにする場合にTrue)
' 戻り値：Long             : 結果 , 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Private Function zfunMakeCurUseRcpList(ByRef pList As NumericListClass, _
                                       ByVal blnAllNG As Boolean) As Long

    Dim lngRet      As Long
    Dim lngRcpNum   As Long
    Dim intMax      As Integer
    Dim intLp       As Integer
    Dim intBatNum   As Integer
    Dim strLog      As String
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    strLog$ = "zfunMakeCurUseRcpList"
    lngRet& = -1

    If pList Is Nothing Then
        lngRet& = -2
        GoTo ExitFunc
    End If
    Call pList.Clear

    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    intLp% = 1
    Do While intLp% <= intMax%
        ' 着工中取得
        If fncGetProStart(intLp%) Then
            If blnAllNG Then
                ' 着工中は無条件NG(ﾎｽﾄ仕様に併せて適宜変更する)
                lngRet& = -3
                GoTo ExitFunc
            Else
                ' 着工中は,実行中ﾚｼﾋﾟの削除を許可しない
                intBatNum% = GetCarrierBatchNumber(intLp%)
                If 0 < intBatNum% And intBatNum% <= MDEF_BAT_MAX% Then
                    ' ﾊﾞｯﾁ番号正常
                    lngRcpNum& = g_typBatData(intBatNum%).intRecipeNo%
                    Call pList.Add&(lngRcpNum&)
                End If
            End If
        End If
        intLp% = intLp% + 1
    Loop
    
    lngRet& = 0

ExitFunc:
    On Error GoTo 0
    zfunMakeCurUseRcpList& = lngRet&
End Function


' ---------------------------------------------------------------------------
' 関数名：zfunConvCcode2RcpTypeNum
' 機  能：CCODE番号をﾚｼﾋﾟ種別番号に変換する
' 引  数：Long : CCODE番号
' 　  　：Long : ﾚｼﾋﾟ種別番号
' 戻り値：Long : 結果 , 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Private Function zfunConvCcode2RcpTypeNum(ByVal lngCcode As Long, _
                                          ByRef lngRcpTypeNum As Long) As Long
    Dim lngRet  As Long
    Dim lngVal  As Long
    Dim intType As Integer
    
    lngVal& = -1
    lngRet& = lngVal&

    ' Rep. 2015/11/13 by Y.Tanabe ***>
    'Select Case lngCcode&
    '    Case 8
    '        lngVal& = 1
    '    Case 12
    '        lngVal& = 2
    '    Case Else
    '        lngVal& = -1
    'End Select
    intType% = g_typSystemParam.typRecipe.intRecipeTypeCount
    Select Case intType%
    Case 1
        lngVal& = 1
    Case 2
        Select Case lngCcode&
            Case 8
                lngVal& = 1
            Case 12
                lngVal& = 2
            Case Else
                lngVal& = -1
        End Select
    End Select
    ' <***
    
    If -1 < lngVal& Then
        lngRcpTypeNum& = lngVal&
        lngRet& = 0
    End If
    
    zfunConvCcode2RcpTypeNum& = lngRet&
        
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunGetEditNgFlag
' 機  能：現在ﾚｼﾋﾟ編集可能かﾁｪｯｸする(True:EditNgの時)
' 引  数：なし
' 戻り値：Boolean : 結果 , 正常時:EditNG, 失敗時:EditOK
' ---------------------------------------------------------------------------
Private Function zfunGetEditNgFlag() As Boolean
    
    Dim intMax  As Integer
    Dim intLp   As Integer
    Dim blnAns  As Boolean
    Dim blnRet  As Boolean
    
    blnRet = False
    
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    
    intLp% = 1
    Do While intLp% <= intMax%
    
        ' 1501:&H1,&H2
        blnAns = fncGetProStart(intLp%)
        If blnAns Then
            Exit Do
        End If
        intLp = intLp + 1
        
    Loop
        
    zfunGetEditNgFlag = blnAns
        
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunConvRcpTypeNum2Ccode
' 機  能：ﾚｼﾋﾟ種別番号をCCODE番号に変換する
' 引  数：Long : CCODE番号
' 　  　：Long : ﾚｼﾋﾟ種別番号
' 戻り値：Long : 結果 , 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Private Function zfunConvRcpTypeNum2Ccode(ByVal lngRcpTypeNum As Long, _
                                          ByRef lngCcode As Long) As Long
    Dim lngRet  As Long
    Dim lngVal  As Long
    
    lngVal& = -1
    lngRet& = lngVal&
'<--- ins 2018/11/20 J.Hsieh Only 12 inch--->
    lngRcpTypeNum = 2
    
    Select Case lngRcpTypeNum&
        Case 1
            lngVal& = 8
        Case 2
            lngVal& = 12
        Case Else
            lngVal& = -1
    End Select
    
    If -1 < lngVal& Then
        lngCcode& = lngVal&
        lngRet& = 0
    End If
    
    zfunConvRcpTypeNum2Ccode& = lngRet&
        
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunGetRcpItemList
' 機  能：ﾚｼﾋﾟｱｲﾃﾑﾘｽﾄを取得する
' 引  数：Long            : ﾚｼﾋﾟ番号
' 　  　：Long            : ﾚｼﾋﾟ種別番号
' 　  　：StringListClass : ﾚｼﾋﾟｱｲﾃﾑﾘｽﾄ
' 戻り値：Long : 結果 , 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Private Function zfunGetRcpItemList(ByVal lngRcpNum As Long, _
                                    ByRef lngRcpType As Long, _
                                    ByRef pList As StringListClass) As Long

    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim intMax      As Integer
    Dim intRcpFileLp As Integer
    Dim intRcpItemLp As Integer
    Dim intCount    As Integer
    Dim intDigit    As Integer
    Dim intWordNum  As Integer
    Dim lngValue    As Long
    Dim strValue    As String
    Dim intDiff     As Integer
    Dim intDataPos  As Integer
    Dim pData       As RecipeDataType
    
    lngRet& = -1
    
    If pList Is Nothing Then
        lngRet& = -2
        GoTo ExitFunc
    End If
    Call pList.Clear
    
    If lngRcpNum& < 1 Then
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    intCount% = 0
    pData = g_typRecipeData(lngRcpNum&)
    
    lngAns& = RecipeTypeGetByRcpNum(lngRcpNum&, lngRcpType&)
    If lngAns& <> 0 Then
        lngRet& = -4
        GoTo ExitFunc
    End If
    
    intMax% = m_typRecipeListIndex.intFileMaxCount%
    For intRcpFileLp% = 1 To intMax%
        If m_typRecipeListIndex.intTypeNo%(intRcpFileLp%) <> lngRcpType& Then
            intDiff% = intDiff% + 1
        Else
            intDataPos% = intRcpFileLp% - intDiff%
            If intDataPos% < 0 Then
                lngRet& = -5
                GoTo ExitFunc
            End If
            For intRcpItemLp% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
                If m_typRecipeListText(intRcpFileLp%, intRcpItemLp%).strNo$ = "" Then
                    ' 以降ﾃﾞｰﾀ無し
                    Exit For
                
                Else
                    ' 有効ｱｲﾃﾑの場合,ﾘｽﾄに保存する
                    strValue$ = pData.strRecipeData$(intDataPos%, intRcpItemLp%)
                    
                    If strValue Like "*.*" Then
                        ' 小数点を削除
                        intDigit% = InStr(strValue, ".")
                        strValue = Left(strValue, intDigit - 1) & Mid(strValue, intDigit + 1, Len(strValue) - intDigit)
                    End If
                    
                    Call pList.Add&(strValue$)
                End If
            Next intRcpItemLp%
        End If
    Next intRcpFileLp%
    
    lngRet& = 0
    
ExitFunc:
    zfunGetRcpItemList& = lngRet&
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
    
    Call GS_LogError("modRecipeCommandControl." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLogEx
' 機  能：ﾓｼﾞｭｰﾙ専用ﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String           : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：StringListClass  : ﾛｸﾞ文字列ﾘｽﾄ(詳細)
' 　  　：Boolean          : ｴﾗｰ用ﾌﾗｸﾞ
' status：新規作成
' ---------------------------------------------------------------------------
Private Sub zsubLogEx(ByVal strModName As String, _
                      ByRef pList As StringListClass, _
             Optional ByVal strDesc As String = "", _
             Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' 対象ﾃﾞｰﾀ無し
    If pList Is Nothing Then Exit Sub         ' 対象ﾘｽﾄ無し
    
    If strModName$ = "" Then Exit Sub         ' 対象ﾃﾞｰﾀ無し
    
    If blnErr Then
            strFail$ = ": ProcessFail "
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    strLog$ = "modRecipeCommandControl." & strLog$
    Call pList.Insert&(0, strLog$)
    
    Call GS_LogEvtEx(pList, blnErr)
    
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
    
    Call GS_LogEvt("modRecipeCommandControl." & strLog$, blnErr)
    
End Sub


