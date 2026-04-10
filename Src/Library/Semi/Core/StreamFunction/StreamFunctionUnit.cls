VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "StreamFunctionUnit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：StreamFunctionUnit
' ﾌｧｲﾙ正式名：StreamFunctionUnit.cls
' ﾌｧｲﾙの説明：ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝの持つ機能を提供する
'
'                       FirstRev.   2007/10/30 By T.Tometsuka. 設計
'                       Rev 00      2007/11/09 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2007/11/20 By T.Tometsuka. ｴﾗｰ処理統合化
'                       Rev 02      2009/02/03 By T.Tometsuka. SEMIｼﾘｰｽﾞとして標準ｸﾗｽ化
'                       Rev 03      2009/02/07 By T.Tometsuka. ｴﾗｰ検出強化
'                       Rev 04      2009/02/10 By T.Tometsuka. ｱｲﾃﾑ評価時の参照開放ﾊﾞｸﾞ修正
'                       Rev 05      2009/02/18 By T.Tometsuka. ｽﾃｰﾀｽ設定関数の追加
'                       Rev 06      2009/02/20 By T.Tometsuka. ExecAnalyze関数の判定追加
'                       Rev 07      2009/02/25 By T.Tometsuka. 遷移ｽﾃｰﾀｽの強化
'                       Rev 08      2009/02/27 By T.Tometsuka. zfunSubstituteItemのｱｲﾃﾑ判定ﾊﾞｸﾞ修正
'                       Rev 09      2009/03/11 By T.Tometsuka. ExecDynamicStruct関数追加
'                       Rev 10      2009/03/13 By T.Tometsuka. zfunSubstituteItem関数のｱｲﾃﾑ代入規制を少し緩めた
'                       Rev 11      2009/03/19 By T.Tometsuka. zfunConvertMsgText修正
'                       Rev 12      2009/03/23 By T.Tometsuka. ﾕﾆｯﾄｽﾃｰﾀｽ追加
'                       Rev 13      2009/03/25 By T.Tometsuka. zfunSubstituteList修正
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
' 外部提供用 列挙定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Enum E_SFStatus      ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ状態列挙体
    est_Void                '  無効状態(未定義だとか)
    
    est_Ready               '  待機中(使える状態だが、何もしていない)
                            '   ｱｲﾃﾑ設定 → 送信要求時期にest_SendWaitへ
    
    est_SendWait            '  送信待機中(DLLへのﾁｬｰｼﾞ待ち)
                            '   ﾋﾞﾙﾄﾞ → DLLﾁｬｰｼﾞでest_SendExecへ
                            
    est_SendExec            '  送信処理中(DLLにﾁｬｰｼﾞした直後～送信完了までの期間)
                            '   送信失敗ならest_SendAbortへ
                            '   成功かつ完了ならest_Completeへ
                            '   成功かつ応答待ちならest_WaitReplyへ
                            
    est_WaitReply           '  送信完了して返信がある場合、それをT3まで待機している状態
                            '   応答受信完了ならest_Completeへ
                            '   応答T3切れならest_ReplyTimeOutへ
                            
    est_RecvWait            '  受信待機中(ﾌﾟﾗｲﾏﾘの受信待ち)
                            '   受信完了でest_Completeへ
                            '   T9切れならest_RecvTimeOutへ
                            
    est_Complete            '  送受信正常終了 (ﾄﾗﾝｻﾞｸｼｮﾝが完結した)
                            
    est_SendAbort           '  送信失敗(DLLにﾁｬｰｼﾞした後、何らかの失敗があり、送信完了を保障できない状態)
                            '   以後の処理は個別に対応が必要
                            
    est_ReplyTimeOut        '  返信T3切れ (送信は完了しているが必要な応答が得られなかった場合)
                            '   S9F9対応後、est_TransactionFailへ
    
    est_RecvAbort           '  受信不正 (1次ﾒｯｾｰｼﾞを受けた場合、或いは応答を受けた場合に不正だった)
                            '   S9F7対応後、est_TransactionFailへ
                            
    est_RecvTimeOut         '  T9異常
                            '   適切な処理を行ってest_TransactionFailへ
                            
    est_TransactionFail     '  異常終了 (ﾄﾗﾝｻﾞｸｼｮﾝは失敗終了した)
                            '   以後の処理は個別に対応が必要
                            
End Enum

Public Enum E_SFResult                              ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ操作結果列挙体
    esr_Other = (DEF_SEMILIB_ERRCODE_BASE + 400)    '  その他のｴﾗｰ
    esr_FileIllegal                                 '  ﾌｧｲﾙ不正
    esr_SFNumIllegal                                '  ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ番号不正
    esr_NameIllegal                                 '  定義名不正
    esr_ItemPart                                    '  ｱｲﾃﾑ関係ｴﾗｰ
    esr_VarPart                                     '  変数関係ｴﾗｰ
    esr_DListPart                                   '  ﾀﾞｲﾅﾐｯｸﾘｽﾄ関係ｴﾗｰ
    esr_StructPart                                  '  ｽﾄﾗｸﾁｬ関係ｴﾗｰ
    esr_NestLevelOver                               '  ﾈｽﾃｨﾝｸﾞﾚﾍﾞﾙｴﾗｰ
    esr_NestIllegal                                 '  ﾈｽﾃｨﾝｸﾞ構造不正
    esr_Syntax                                      '  他のｴﾗｰ表現で表現できない場合に使用
End Enum


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ﾌﾟﾛﾊﾟﾃｨ変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private FmclsItem           As New ItemFolder           ' ｱｲﾃﾑﾘｽﾄ
Private FmclsVar            As New VariableFolder       ' 変数ﾘｽﾄ
Private FmclsDList          As New DynamicList          ' ﾀﾞｲﾅﾐｯｸﾘｽﾄ
Private FmclsStruct         As New StringListClass      ' ｽﾄﾗｸﾁｬﾘｽﾄ
Private FmclsStructDisp     As New StringListClass      ' 表示用ｽﾄﾗｸﾁｬﾘｽﾄ
Private FmclsMsgText        As New StringListClass      ' ﾒｯｾｰｼﾞﾃｷｽﾄﾘｽﾄ
Private FmclsNestLevel      As New NumericListClass     ' ﾈｽﾃｨﾝｸﾞﾚﾍﾞﾙ管理ﾘｽﾄ
Private FmclsHead           As New StreamFunctionHead   ' ﾒｯｾｰｼﾞﾍｯﾀﾞｸﾗｽ
Private FmclsT3Timer        As New TimeScaleClass       ' T3ﾀｲﾏｰ管理
Private FmenmStatus         As E_SFStatus               ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝｽﾃｰﾀｽ
Private FmstrDefineName     As String                   ' 定義名(一意な名称)
Private FmlngMsgHandle      As Long                     ' ﾒｯｾｰｼﾞﾊﾝﾄﾞﾙ
Private FmblnMedia          As Boolean                  ' SECS:False、HSMS:True
Private FmlngLMode          As Long                     ' 言語ﾓｰﾄﾞ 0:日本語
Private FmlngErrNum         As Long                     ' 最新ｴﾗｰ番号
Private FmintErrLine        As Integer                  ' 最新ｴﾗｰ行
Private FmstrErrMsg         As String                   ' 最新ｴﾗｰﾒｯｾｰｼﾞ
Private FmstrErrProc        As String                   ' 最新ｴﾗｰ機能名


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部宣言
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' 定数
Private Const MDEF_STR_DESCRIPTION  As String = "DESCRIPTION"   ' 属性定義ｾｸｼｮﾝ
Private Const MDEF_STR_ITEM         As String = "ITEM"          ' ｱｲﾃﾑ定義ｾｸｼｮﾝ
Private Const MDEF_STR_VAR          As String = "VARIABLE"      ' 変数定義ｾｸｼｮﾝ
Private Const MDEF_STR_DLIST        As String = "DLIST"         ' ﾀﾞｲﾅﾐｯｸﾘｽﾄ定義ｾｸｼｮﾝ
Private Const MDEF_STR_STRUCTURE    As String = "STRUCTURE"     ' ｽﾄﾗｸﾁｬ定義ｾｸｼｮﾝ
Private Const MDEF_STR_REMARK       As String = ";"             ' ｺﾒﾝﾄ記号
Private Const MDEF_STR_DELIMITER1   As String = """"            ' 括り記号1
Private Const MDEF_STR_DELIMITER2   As String = "'"             ' 括り記号1
Private Const MDEF_STR_PREFIX_DARAY As String = "*"             ' 動的配列ｱｲﾃﾑのﾌﾟﾘﾌｨｯｸｽ
Private Const MDEF_STR_PREFIX_DLIST As String = "%*%"           ' 動的ﾘｽﾄのﾌﾟﾘﾌｨｯｸｽ
Private Const MDEF_STR_PREFIX_INC   As String = "#"             ' 参照回数増分ｶｳﾝﾀのﾌﾟﾘﾌｨｯｸｽ
Private Const MDEF_STR_PREFIX_LOOP  As String = "@"             ' ﾙｰﾌﾟ回数ｶｳﾝﾀのﾌﾟﾘﾌｨｯｸｽ
Private Const MDEF_STR_PREFIX_HEX   As String = "0x"            ' 16進表現のﾌﾟﾘﾌｨｯｸｽ
Private Const MDEF_STR_PREFIX_OCT   As String = "0c"            ' 8進表現のﾌﾟﾘﾌｨｯｸｽ
Private Const MDEF_NUM_NESTLEVELMAX As Integer = 32             ' ﾘｽﾄ構造の許容深さ

' 変数
Private mblnDefined                 As Boolean                  ' 定義の有効性ﾌﾗｸﾞ
Private mblnEvaluateMode            As Boolean                  ' 評価ﾓｰﾄﾞ
Private mlngItemCount               As Long                     ' ｱｲﾃﾑ数管理用
Private mlngItemPosSrc              As Long                     ' ｱｲﾃﾑ位置管理用
Private mlngNestStep                As Long                     ' ﾈｽﾃｨﾝｸﾞ位置管理用
Private mstrDfString                As String                   ' DF文字列
Private mclsOpal                    As New OpalClass            ' 最適化ｸﾗｽ
Private mclsNestCount               As New NumericListClass     ' ﾈｽﾃｨﾝｸﾞﾚﾍﾞﾙ管理用
Private mclsIncNumList              As New NumericListClass     ' 参照増分回数管理用
Private mclsListOrderCount          As New DynamicList          ' 動的ﾘｽﾄ参照回数管理用
Private mclsItemOrderList           As New StringListClass      ' DF文字列ｱｲﾃﾑ管理用

#If (DEBUGSW <> 0) Then
    Private mclsRefCheck As New StringListClass
#End If

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecDynamicStruct
' 機  能：動的にｽﾄﾗｸﾁｬを登録する
' 引  数：StringListClass : ｽﾄﾗｸﾁｬﾘｽﾄ
' 戻り値：Long : 結果 0:正常 0未満:自己検出NG 1～:ｴﾗｰとなった行番号
' 備  考：この関数はｽﾄﾗｸﾁｬ本体のみを実行時に動的登録する目的で使う
'         従って、ﾍｯﾀﾞｰ情報やｱｲﾃﾑ情報は予めﾌｧｲﾙから登録しておく必要がある。
'         また、ｽﾄﾗｸﾁｬで参照しているｱｲﾃﾑや変数が基本定義に存在しない場合は、
'         ｽﾄﾗｸﾁｬの文法が正しくても結果はNGとなる
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecDynamicStruct(ByRef pStruct As StringListClass) As Long

    Dim lngRet  As Long
    Dim lngLp   As Long
    Dim lngErr  As Long
    Dim intAns  As Integer
    Dim pList   As New StringListClass
    
    
    lngRet = -1
    
    If (pStruct Is Nothing) Then
        lngRet = -2     ' 引数のﾘｽﾄ参照不可
        GoTo ExitFunc
    End If
    
    Call pList.CopyFrom(pStruct)
    
    If pList.Count < 1 Then
        lngRet = -3     ' 引数のﾘｽﾄなし
        GoTo ExitFunc
    End If
    
    Call pList.SetTrim(True)  ' 行中の空白も除去
    Call pList.SetUCase
    
    ' 行番号を付与
    lngLp = 0
    Do While (lngLp < pList.Count)
        pList.Strings(lngLp) = Trim(CStr(lngLp + 1)) & "," & pList.Strings(lngLp)
        lngLp = lngLp + 1
    Loop
    
    ' ﾘｽﾄを評価
    Call Err.Clear
    On Error Resume Next
    intAns = zfunStructureEvaluate(pList)
    lngErr = Err.Number
    On Error GoTo 0
    
    If lngErr <> 0 Then
        If FmintErrLine <> 0 Then
            lngRet = FmintErrLine   ' ←の行で評価ｴﾗｰあり
        Else
            lngRet = pStruct.Count + 1
        End If
        GoTo ExitFunc
    End If
    
    If intAns <> 0 Then
        lngRet = (pList.Count + 1)  ' ﾘｽﾄの構造が不正な場合などは、最終行をｴﾗｰ行とする
        GoTo ExitFunc
    End If
    
    ' ここまでこれたら評価OKとして採用する
    Call FmclsStructDisp.CopyFrom(pStruct)
    Call FmclsStruct.CopyFrom(pList)
    
    lngRet = 0

ExitFunc:
    ExecDynamicStruct = lngRet
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunCnvTextLogHead
' 機  能：ﾃｷｽﾄﾛｸﾞのﾍｯﾀﾞ行のS/F番号を3桁から2桁へ書式変換する
' 引  数：String : 変換対象ﾍｯﾀﾞ文字列
' 戻り値：String : 変換結果ﾍｯﾀﾞ文字列
' ---------------------------------------------------------------------------
Private Function zfunCnvTextLogHead(ByVal strHead As String) As String

    Dim intPos      As Integer
    Dim strRet      As String
    Dim strSNum     As String
    Dim strFNum     As String
    Dim blnFlag     As Boolean


    ' 変換できない場合を想定して戻り値を引数と同じ値にしておく
    strRet = strHead

    If Not FmblnMedia Then
        ' sXXXfXXX Wbit:X H>E BlockCount:X (Single) Device:XXXX SysByte:XXXXXXXX MsgSize:X･･byte.
        blnFlag = (strHead Like "s*f* Wbit:* H*E BlockCount:* (* Device:* SysByte:* MsgSize:*byte.")
        If blnFlag Then
            intPos = InStr(1, strHead, "Device:", vbTextCompare)
            strSNum = Format(mclsOpal.CIntDef(Mid(strHead, 2, 3)), "00")
            strFNum = Format(mclsOpal.CIntDef(Mid(strHead, 6, 3)), "00")
            strRet = "s" & strSNum & "f" & strFNum & Mid(strHead, 9, 8) & Mid(strHead, intPos)
        End If
    Else
        ' sXXXfXXX Wbit:X Session:XXXX SysByte:XXXXXXXX MsgSize:X･･byte.
        blnFlag = (strHead Like "s*f* Wbit:* Session:* SysByte:* MsgSize:*byte.")
        If blnFlag Then
            strSNum = Format(mclsOpal.CIntDef(Mid(strHead, 2, 3)), "00")
            strFNum = Format(mclsOpal.CIntDef(Mid(strHead, 6, 3)), "00")
            strRet = "s" & strSNum & "f" & strFNum & Mid(strHead, 9)
        End If
    End If
    
    zfunCnvTextLogHead = strRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecMakeText
' 機  能：ﾒｯｾｰｼﾞからﾃｷｽﾄを構築する
' 引  数：なし
' 戻り値：Long : 結果  0:正常  n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecMakeText() As Long

    Dim lngRet  As Long
    
    
    ' 変換はzfunConvertMsgText関数で(DLLを呼び出して)やってます
    lngRet = zfunConvertMsgText(FmclsMsgText)
    
    ExecMakeText = lngRet
    
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Head
' 出   力：ﾒｯｾｰｼﾞﾍｯﾀﾞへの参照
' ===========================================================================
Public Property Get Head() As StreamFunctionHead

    Set Head = FmclsHead
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ListText
' 出   力：ﾒｯｾｰｼﾞﾃｷｽﾄへの参照
' ===========================================================================
Public Property Get ListText() As StringListClass

    Set ListText = FmclsMsgText
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：MediaType
' 入   力：接続ﾀｲﾌﾟ
' ===========================================================================
Public Property Let MediaType(ByVal blnType As Boolean)

    FmblnMedia = blnType
    
    If blnType Then
        Call FmclsHead.SetHsmsMode
    Else
        Call FmclsHead.SetSecsMode
    End If
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：MediaType
' 出   力：接続ﾀｲﾌﾟ
' ===========================================================================
Public Property Get MediaType() As Boolean

    ' SECS:False、HSMS:True
    MediaType = FmblnMedia
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：MsgHandle
' 出   力：ﾒｯｾｰｼﾞﾗｲﾌﾞﾗﾘ用のﾒｯｾｰｼﾞﾊﾝﾄﾞﾙ値
' ===========================================================================
Public Property Get MsgHandle() As Long

    MsgHandle = FmlngMsgHandle
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：StatusSet
' 機  能：ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝの状態を外部から操作する
' 引  数：E_SFStatus : 状態値
' 戻り値：なし
' 備  考：非常に重要なﾌﾟﾛﾊﾟﾃｨ変数のため、操作は要注意！
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub StatusSet(ByVal enmStatus As E_SFStatus)

    FmenmStatus = enmStatus
    
End Sub

#If (DEBUGSW <> 0) Then
' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：zDebugList
' 引   数：Integer : 0:ﾘﾌｧﾚﾝｽﾘｽﾄ 1:ｱｲﾃﾑｵｰﾀﾞｰﾘｽﾄ
' 出   力：ﾃﾞﾊﾞｯｸﾞｵﾌﾟｼｮﾝのﾘﾌｧﾚﾝｽｽﾄﾗｸﾁｬ参照
'
' 注意：本ﾌﾟﾛﾊﾟﾃｨはｺﾝﾊﾟｲﾗｵﾌﾟｼｮﾝで無効化できる為、利用する場合は
'       同じｺﾝﾊﾟｲﾗｵﾌﾟｼｮﾝにて無効化できるようにする事
'
' ===========================================================================
Public Property Get zDebugList(ByVal intType As Integer) As StringListClass

    Select Case intType
    
        Case 0
            Set zDebugList = mclsRefCheck
            
        Case 1
            Set zDebugList = mclsItemOrderList
            
        Case Else
            Set zDebugList = Nothing
            
    End Select
    
End Property
#End If

' ---------------------------------------------------------------------------
' 関数名：zfunIsComment
' 機  能：譲渡された文字列に正しく解釈できるｺﾒﾝﾄが位置するか判定して位置を返す
' 引  数：String : 通常行
' 戻り値：Integer : ｺﾒﾝﾄが発見できた場合、先頭位置を返す
' 備  考：ﾃﾞﾘﾐﾀで囲まれた範囲内のｺﾒﾝﾄ文字はｺﾒﾝﾄとして扱わない
' ---------------------------------------------------------------------------
Private Function zfunIsComment(strValue As String) As Integer

    Dim intIn   As Integer
    Dim intPos  As Integer
    Dim intLen  As Integer
    Dim strChr  As String
    Dim RMode   As Integer
    
    
    RMode = 0
    intIn = 0
    intPos = 1
    intLen = Len(strValue)
    
    Do While intPos <= intLen
    
        strChr = Mid(strValue, intPos, 1)
        
        If RMode = 0 Then
            If strChr = MDEF_STR_DELIMITER1 Then
                RMode = 1
            ElseIf strChr = MDEF_STR_DELIMITER2 Then
                RMode = 2
            ElseIf strChr = MDEF_STR_REMARK Then
                intIn = intPos
                Exit Do
            End If
            
        ElseIf RMode = 1 Then
            If strChr = MDEF_STR_DELIMITER1 Then
                RMode = 0
            End If
        
        ElseIf RMode = 2 Then
            If strChr = MDEF_STR_DELIMITER2 Then
                RMode = 0
            End If
        End If
        
        intPos = intPos + 1
    Loop
    
    zfunIsComment = intIn

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunIsTieString
' 機  能：譲渡された文字列が指定文字で括られているか検査する
' 引  数：String : 対象文字列
'         String : 括り文字
' 戻り値：Boolean : 括られているか否か
' ---------------------------------------------------------------------------
Private Function zfunIsTieString(strValue As String, strTieChar As String) As Boolean

    Dim intPos  As Integer
    Dim intLen  As Integer
    Dim intSet  As Integer
    Dim strChr  As String
    Dim RMode   As Integer
    
    
    RMode = 0
    intSet = 0
    intPos = 1
    intLen = Len(strValue)
    
    Do While intPos <= intLen
    
        strChr = Mid(strValue, intPos, 1)
        
        If RMode = 0 Then
            If strChr = strTieChar Then
                RMode = 1
            End If
            
        ElseIf RMode = 1 Then
            If strChr = strTieChar Then
                RMode = 0
                intSet = intSet + 1
            End If
        End If
        
        intPos = intPos + 1
    Loop
    
    zfunIsTieString = ((intSet <> 0) And (RMode = 0))
    
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LanguageMode
' 出   力：言語ﾓｰﾄﾞ値
' ===========================================================================
Public Property Get LanguageMode() As Long

    LanguageMode = FmlngLMode
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LanguageMode
' 入   力：言語ﾓｰﾄﾞ値
' ===========================================================================
Public Property Let LanguageMode(ByVal lngMode As Long)

    FmlngLMode = lngMode
    
    mclsListOrderCount.LanguageMode = FmlngLMode
    FmclsItem.LanguageMode = FmlngLMode
    FmclsVar.LanguageMode = FmlngLMode
    FmclsDList.LanguageMode = FmlngLMode
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Copy
' 機  能：自身の実体をｺﾋﾟｰする
' 引  数：StreamFunctionUnit : ｺﾋﾟｰ元への参照
'         String             : ｵﾌﾟｼｮﾝ、強制名
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Copy(pSrc As StreamFunctionUnit, Optional ByVal strName As String = "")

    Dim lngErr  As Long
    Dim strErr  As String
    Dim strWork As String
    Dim strChr  As String
    Dim intLp   As Integer
    
    ' Del. GEM300対応 ===>
    'If FmstrDefineName <> "" Then
    '    ' 重複定義ｴﾗｰ
    '    Call zsubErrorRaise(E_SFResult.esr_NameIllegal, _
    '                        "重複定義", _
    '                        "Duplicate define.", _
    '                        "Copy")
    '    Exit Sub
    'End If
    ' <===
    
    If (pSrc Is Nothing) Then
        ' ｺﾋﾟｰ元 参照不可
        Call zsubErrorRaise(E_SFResult.esr_NameIllegal, _
                            "Copy source reference error.", _
                            "Copy source reference error.", _
                            "Copy")
        Exit Sub
    End If
    
    If (pSrc Is Me) Then
        ' ｺﾋﾟｰ元は自身
        Call zsubErrorRaise(E_SFResult.esr_NameIllegal, _
                            "Copy source illegal.", _
                            "Copy source illegal.", _
                            "Copy")
        Exit Sub
    End If
    
    
    Call Me.Release
    
    Me.LanguageMode = pSrc.LanguageMode
    
    ' 基本属性ｺﾋﾟｰ
    If strName = "" Then
        FmstrDefineName = pSrc.Name
    Else
        strWork = UCase(Trim(strName))
        
        If Trim(strWork) = "" Then
            ' 不正な名前の定義ｴﾗｰ (短い)
            Call zsubErrorRaise(E_SFResult.esr_NameIllegal, _
                                "Illegal Name", _
                                "Illegal Name", _
                                "Copy")
            Exit Sub
        End If
        
        If 32767 < Len(Trim(strWork)) Then
            ' 不正な名前の定義ｴﾗｰ (長い)
            Call zsubErrorRaise(E_SFResult.esr_NameIllegal, _
                                "Illegal Name", _
                                "Illegal Name", _
                                "Copy")
            Exit Sub
        End If
            
        intLp = 1
        Do While (intLp <= Len(strWork))
        
            strChr = Mid(strWork, intLp, 1)
            
            If InStr(1, " !%&-=\|{};+:*,./?^#$'()[]<>@~""", strChr) <> 0 Then
                ' 不正な名前の定義ｴﾗｰ(禁止文字)
                Call zsubErrorRaise(E_SFResult.esr_NameIllegal, _
                                    "Illegal Name", _
                                    "Illegal Name", _
                                    "Copy")
                Exit Sub
            End If
            
            If Asc(strChr) < &H20 And &H7E < Asc(strChr) Then
                ' 不正な名前の定義ｴﾗｰ(英数字以外)
                Call zsubErrorRaise(E_SFResult.esr_NameIllegal, _
                                    "Illegal Name", _
                                    "Illegal Name", _
                                    "Copy")
                Exit Sub
            End If
            
            If intLp = 1 Then
                If &H30 <= Asc(strChr) And Asc(strChr) <= &H39 Then
                    ' 不正な名前の定義ｴﾗｰ(先頭が数字)
                    Call zsubErrorRaise(E_SFResult.esr_NameIllegal, _
                                        "Illegal Name", _
                                        "Illegal Name", _
                                        "Copy")
                    Exit Sub
                End If
            End If
            
            intLp = intLp + 1
        Loop
        FmstrDefineName = strWork
    End If
    
    
    ' ｺﾋﾟｰ元からﾌﾟﾛﾊﾟﾃｨ類を継承
    Call Err.Clear
    On Error Resume Next
    
    With pSrc
        
        Call FmclsHead.Copy(.Head)
        
        Call FmclsItem.Copy(.ListItem)
        lngErr = Err.Number
        If lngErr <> 0 Then
            strErr = FmclsItem.ErrMsg
            GoTo ErrSub
        End If
        
        Call FmclsVar.Copy(.ListVar)
        lngErr = Err.Number
        If lngErr <> 0 Then
            strErr = FmclsVar.ErrMsg
            GoTo ErrSub
        End If
        
        Call FmclsDList.Copy(.ListDynamic)
        lngErr = Err.Number
        If lngErr <> 0 Then
            strErr = FmclsDList.ErrMsg
            GoTo ErrSub
        End If
        
        Call FmclsStruct.CopyFrom(.ListStruct)
        Call FmclsStructDisp.CopyFrom(.ListDisp)
        Call FmclsNestLevel.CopyFrom(.ListNesting)
        Call FmclsMsgText.CopyFrom(.ListText)
        
        Call mclsNestCount.Reserve(FmclsNestLevel.Count)
        
        FmclsT3Timer.Limit = .ReplyTimer.Limit
        FmlngMsgHandle = .MsgHandle
        FmblnMedia = .MediaType
        FmintErrLine = .ErrLine
        FmlngErrNum = .ErrNum
        FmstrErrMsg = .ErrMsg
        FmstrErrProc = .ErrProc
    
    End With
    
    FmenmStatus = E_SFStatus.est_Ready
    
    mblnDefined = True

    On Error GoTo 0
    
Exit Sub

ErrSub:
    On Error GoTo 0
    Call zsubErrorRaise(lngErr, _
                        strErr, _
                        strErr, _
                        "Copy")
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ErrLine
' 出   力：最新ｴﾗｰ行番号
' ===========================================================================
Public Property Get ErrLine() As Integer

    ErrLine = FmintErrLine
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ErrMsg
' 出   力：最新ｴﾗｰﾒｯｾｰｼﾞ
' ===========================================================================
Public Property Get ErrMsg() As String

    ErrMsg = FmstrErrMsg
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ErrNum
' 出   力：最新ｴﾗｰ番号
' ===========================================================================
Public Property Get ErrNum() As Long

    ErrNum = FmlngErrNum
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ErrProc
' 出   力：最新ｴﾗｰ機能名
' ===========================================================================
Public Property Get ErrProc() As String

    ErrProc = FmstrErrProc
    
End Property

' ---------------------------------------------------------------------------
' 関数名：zfunEvaluateDList
' 機  能：動的ﾘｽﾄ参照の評価
' 引  数：String : 動的ﾘｽﾄ参照
' 戻り値：Long   : 動的ﾘｽﾄ値
' ---------------------------------------------------------------------------
Private Function zfunEvaluateDList(ByVal strDList As String) As Long

    Dim lngErr      As Long
    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim strWork     As String


    lngRet = -1
    
    strWork = Trim(Replace(strDList, " ", "", , , vbTextCompare))
    strWork = Replace(strWork, Left(MDEF_STR_PREFIX_DLIST, 1), "", , , vbTextCompare)
    strWork = Replace(strWork, Right(MDEF_STR_PREFIX_DLIST, 2), "", , , vbTextCompare)
    
    If 0 < InStr(1, strWork, "[") Or 0 < InStr(1, strWork, "]") Then
        ' '[' または ']' あり(ｽﾄﾗｸﾁｬﾘｽﾄ内の動的ﾘｽﾄ表記に配列指定は矛盾している)
        Call zsubErrorRaise(E_SFResult.esr_DListPart, _
                            "Array is included in the dynamic list.", _
                            "Array is included in the dynamic list.", _
                            "zfunEvaluateDList")
        GoTo ExitFunc
    End If
    
    
    ' ﾓｰﾄﾞごとに処理
    If Not mblnEvaluateMode Then
    
        ' 評価ﾓｰﾄﾞ
        
        ' 動的ﾘｽﾄ変数の存在有無を評価
        Call Err.Clear
        On Error Resume Next
        lngAns = FmclsDList.ListStep(strWork)
        lngErr = Err.Number
        On Error GoTo 0
        If lngErr <> 0 Then
            ' ない
            Call zsubErrorRaise(FmclsDList.ErrNum, _
                                FmclsDList.ErrMsg, _
                                FmclsDList.ErrMsg, _
                                "zfunEvaluateDList")
        Else
            ' ある(評価用なので値は固定値で良い)
            lngRet = 1
        End If
        
    Else
    
        ' 参照ﾓｰﾄﾞ
        
        ' 動的ﾘｽﾄ変数の存在有無を評価
        Call Err.Clear
        On Error Resume Next
        lngAns = FmclsDList.ListStep(strWork)
        lngErr = Err.Number
        On Error GoTo 0
        If lngErr <> 0 Then
            ' ない
            Call zsubErrorRaise(FmclsDList.ErrNum, _
                                FmclsDList.ErrMsg, _
                                FmclsDList.ErrMsg, _
                                "zfunEvaluateDList")
            GoTo ExitFunc
        End If
        
        ' 参照回数管理へ加算
        Call Err.Clear
        On Error Resume Next
        Call mclsListOrderCount.Append(strWork)
        lngErr = Err.Number
        On Error GoTo 0
        If lngErr <> 0 Then
            ' 失敗
            Call zsubErrorRaise(mclsListOrderCount.ErrNum, _
                                mclsListOrderCount.ErrMsg, _
                                mclsListOrderCount.ErrMsg, _
                                "zfunEvaluateDList")
            GoTo ExitFunc
        End If
    
        ' 参照回数を判定
        Call Err.Clear
        On Error Resume Next
        lngAns = mclsListOrderCount.ListStep(strWork)
        lngErr = Err.Number
        On Error GoTo 0
        If lngErr <> 0 Then
            ' 失敗
            Call zsubErrorRaise(mclsListOrderCount.ErrNum, _
                                mclsListOrderCount.ErrMsg, _
                                mclsListOrderCount.ErrMsg, _
                                "zfunEvaluateDList")
            GoTo ExitFunc
        End If
    
        ' 実際のﾘｽﾄ数を抽出
        Call Err.Clear
        On Error Resume Next
        lngRet = FmclsDList.ListVal(strWork, (lngAns - 1))
        lngErr = Err.Number
        On Error GoTo 0
        If lngErr <> 0 Then
            ' 失敗
            Call zsubErrorRaise(FmclsDList.ErrNum, _
                                FmclsDList.ErrMsg, _
                                FmclsDList.ErrMsg, _
                                "zfunEvaluateDList")
            GoTo ExitFunc
        End If
    End If
        
   
ExitFunc:
    zfunEvaluateDList = lngRet
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunEvaluateExp
' 機  能：算術演算式の評価
' 引  数：String : 式
' 戻り値：Double : 値
' ---------------------------------------------------------------------------
Private Function zfunEvaluateExp(strExp As String) As Double

    Const mPrecNone     As Integer = 10
    Const mPrecPower    As Integer = 9
    Const mPrecTimes    As Integer = 8
    Const mPrecDiv      As Integer = 7
    Const mPrecIntDiv   As Integer = 6
    Const mPrecMod      As Integer = 5
    Const mPrecLogic    As Integer = 4
    Const mPrecPlus     As Integer = 3

    Dim strWorkExp      As String
    Dim strCh           As String
    Dim strLExp         As String
    Dim strRExp         As String
    Dim intWorkLen      As Integer
    Dim intParentheses  As Integer
    Dim blnMonomial     As Boolean
    Dim blnNextMonomial As Boolean
    Dim intPrecedence   As Integer
    Dim intPrecPos      As Integer
    Dim intPos          As Integer
    Dim intDMode        As Integer
    Dim strVariable     As String
    Dim lngErr          As Long
    Dim dblRet          As Double
    Dim vntAns1         As Variant
    Dim vntAns2         As Variant
    
    
    ' 空白除去
    strWorkExp = Trim(Replace(strExp, " ", "", , , vbTextCompare))
    
    ' 式の長さを評価
    intWorkLen = Len(strWorkExp)
    If intWorkLen < 1 Then
        dblRet = 0
        GoTo ExitFunc
    End If

    ' 文字列ﾃﾞﾘﾐﾀﾓｰﾄﾞを初期化
    intDMode = 0
    
    ' 単項式ﾌﾗｸﾞをｾｯﾄ(演算の過程でFalseに戻される場合もある)
    blnMonomial = True
    
    ' 前項式状態を初期化
    intPrecedence = mPrecNone

    ' 演算子の抽出と展開
    For intPos = 1 To intWorkLen
    
        ' 次ｷｬﾗｸﾀの抽出
        strCh = Mid(strWorkExp, intPos, 1)

        If intDMode = 0 Then
            If strCh = MDEF_STR_DELIMITER1 Then
                intDMode = 1
            ElseIf strCh = MDEF_STR_DELIMITER2 Then
                intDMode = 2
            End If
        ElseIf intDMode = 1 Then
            If strCh = MDEF_STR_DELIMITER1 Then
                intDMode = 0
            End If
        ElseIf intDMode = 2 Then
            If strCh = MDEF_STR_DELIMITER2 Then
                intDMode = 0
            End If
        End If
        
        ' 空白以外で文字列ﾃﾞﾘﾐﾀの外側のみ処理する
        If strCh <> " " And intDMode = 0 Then
        
            Select Case strCh
            
                Case "("
                    ' 括弧のﾈｽﾃｨﾝﾝｸﾞ開始
                    intParentheses = intParentheses + 1
    
                    ' 次回参照用の単項式ﾌﾗｸﾞをｾｯﾄ
                    blnNextMonomial = True
                    
                    
                Case ")"
                    ' 括弧のﾈｽﾃｨﾝｸﾞ終了
                    intParentheses = intParentheses - 1
    
                    ' 次回参照用の単項式ﾌﾗｸﾞをﾘｾｯﾄ
                    blnNextMonomial = False
    
                    ' 括弧数が不等号 ")" が多い
                    If intParentheses < 0 Then
                        Call zsubErrorRaise(E_SFResult.esr_Syntax, _
                                            "Illegal expression '" & strWorkExp & "'", _
                                            "Illegal expression '" & strWorkExp & "'", _
                                            "zfunEvaluateExp")
                        GoTo ExitFunc
                    End If
    
                
                Case Else
                    
                    ' 次回参照用の単項式ﾌﾗｸﾞを初期化
                    blnNextMonomial = False

                    If intParentheses = 0 Then
    
                        ' 演算子かどうかﾁｪｯｸ
                        If strCh = "^" Or _
                           strCh = "*" Or _
                           strCh = "/" Or _
                           strCh = "\" Or _
                           strCh = "%" Or _
                           strCh = "&" Or _
                           strCh = "|" Or _
                           strCh = "+" Or _
                           strCh = "-" Then
    
                            ' 次回参照用の単項式ﾌﾗｸﾞをｾｯﾄ
                            blnNextMonomial = True
    
                            ' 四則優先度を判定
                            Select Case strCh
                                
                                Case "^"
                                    If mPrecPower <= intPrecedence Then
                                        intPrecedence = mPrecPower
                                        intPrecPos = intPos
                                    End If
            
                                Case "*", "/"
                                    If mPrecTimes <= intPrecedence Then
                                        intPrecedence = mPrecTimes
                                        intPrecPos = intPos
                                    End If
            
                                Case "\"
                                    If mPrecIntDiv <= intPrecedence Then
                                        intPrecedence = mPrecIntDiv
                                        intPrecPos = intPos
                                    End If
            
                                Case "%"
                                    If mPrecMod <= intPrecedence Then
                                        intPrecedence = mPrecMod
                                        intPrecPos = intPos
                                    End If
            
                                Case "&", "|"
                                    If mPrecLogic <= intPrecedence Then
                                        intPrecedence = mPrecLogic
                                        intPrecPos = intPos
                                    End If
                                    
                                Case "+", "-"
                                    If mPrecPlus <= intPrecedence Then
                                        If (Not blnMonomial) Then
                                            intPrecedence = mPrecPlus
                                            intPrecPos = intPos
                                        End If
                                    End If
                            End Select
                        End If
                    End If
            End Select
            
        End If
        
        blnMonomial = blnNextMonomial
    
    Next intPos


    ' ﾃﾞﾘﾐﾀ位置の不正
    If intDMode <> 0 Then
        Call zsubErrorRaise(E_SFResult.esr_Syntax, _
                            "Illegal expression '" & strWorkExp & "'", _
                            "Illegal expression '" & strWorkExp & "'", _
                            "zfunEvaluateExp")
        GoTo ExitFunc
    End If
    

    ' 括弧が不等号の場合の例外
    If intParentheses <> 0 Then
        Call zsubErrorRaise(E_SFResult.esr_Syntax, _
                            "Illegal expression '" & strWorkExp & "'", _
                            "Illegal expression '" & strWorkExp & "'", _
                            "zfunEvaluateExp")
        GoTo ExitFunc
    End If


    ' 前項式との接合が演算子の場合(演算子の右辺と左辺で新たな演算ｲﾝｽﾀﾝｽを呼び出す)
    If intPrecedence < mPrecNone Then
    
        strLExp = Left(strWorkExp, intPrecPos - 1)
        strRExp = Mid(strWorkExp, intPrecPos + 1)
        
        vntAns1 = zfunEvaluateExp(strLExp)
        vntAns2 = zfunEvaluateExp(strRExp)
        If VarType(vntAns1) = vbString Or VarType(vntAns2) = vbString Then
            Call zsubErrorRaise(E_SFResult.esr_Syntax, _
                                "Expression exist string in '" & strWorkExp & "'", _
                                "Expression exist string in '" & strWorkExp & "'", _
                                "zfunEvaluateExp")
            GoTo ExitFunc
        End If
        
        Call Err.Clear
        On Error Resume Next
        vntAns1 = CDbl(vntAns1)
        lngErr = Err.Number
        If lngErr = 0 Then
            vntAns2 = CDbl(vntAns2)
            lngErr = Err.Number
        End If
        On Error GoTo 0
        If lngErr <> 0 Then
            Call zsubErrorRaise(E_SFResult.esr_Syntax, _
                                "Expression not evaluate part in '" & strWorkExp & "'", _
                                "Expression not evaluate part in '" & strWorkExp & "'", _
                                "zfunEvaluateExp")
            GoTo ExitFunc
        End If
        
        Call Err.Clear
        On Error Resume Next
        
        Select Case Mid(strWorkExp, intPrecPos, 1)
        
            Case "^"
                dblRet = vntAns1 ^ vntAns2
                
            Case "*"
                dblRet = vntAns1 * vntAns2
                
            Case "/"
                dblRet = vntAns1 / vntAns2
            
            Case "\"
                dblRet = vntAns1 \ vntAns2
            
            Case "%"
                dblRet = vntAns1 Mod vntAns2
                
            Case "&"
                dblRet = vntAns1 And vntAns2
                
            Case "|"
                dblRet = vntAns1 Or vntAns2
                
            Case "+"
                dblRet = vntAns1 + vntAns2
            
            Case "-"
                dblRet = vntAns1 - vntAns2
                
            Case Else
                On Error GoTo 0
                Call zsubErrorRaise(E_SFResult.esr_Syntax, _
                                    "Unrecognized operator exist in '" & strWorkExp & "'", _
                                    "Unrecognized operator exist in '" & strWorkExp & "'", _
                                    "zfunEvaluateExp")
        End Select
        
        lngErr = Err.Number
        On Error GoTo 0
        If lngErr <> 0 Then
            Call zsubErrorRaise(E_SFResult.esr_Other, _
                                Err.Description, _
                                Err.Description, _
                                "zfunEvaluateExp")
        End If
        
        GoTo ExitFunc
        
    End If

    Call Err.Clear
    
    ' 「(式)」的な表現
    If Left(strWorkExp, 1) = "(" And Right(strWorkExp, 1) = ")" Then
        ' 括弧の除去と式の評価（更に演算ｲﾝｽﾀﾝｽへ送り込む)
        On Error Resume Next
        dblRet = zfunEvaluateExp(Mid(strWorkExp, 2, intWorkLen - 2))
        lngErr = Err.Number
        On Error GoTo 0
        If lngErr <> 0 Then
            Call zsubErrorRaise(FmlngErrNum, _
                                FmstrErrMsg, _
                                FmstrErrMsg, _
                                "zfunEvaluateExp")
        End If
        GoTo ExitFunc
    End If

    ' 「+式」的な表現
    If Left(strWorkExp, 1) = "+" Then
        ' 「+」の除去と式の評価（更に演算ｲﾝｽﾀﾝｽへ送り込む)
        On Error Resume Next
        dblRet = zfunEvaluateExp(Mid(strWorkExp, 2))
        lngErr = Err.Number
        On Error GoTo 0
        If lngErr <> 0 Then
            Call zsubErrorRaise(FmlngErrNum, _
                                FmstrErrMsg, _
                                FmstrErrMsg, _
                                "zfunEvaluateExp")
        End If
        GoTo ExitFunc
    End If

    ' 「-式」的な表現
    If Left(strWorkExp, 1) = "-" Then
        ' 「-」の除去と式の評価（更に演算ｲﾝｽﾀﾝｽへ送り込む)
        On Error Resume Next
        dblRet = -zfunEvaluateExp(Mid(strWorkExp, 2))
        lngErr = Err.Number
        On Error GoTo 0
        If lngErr <> 0 Then
            Call zsubErrorRaise(FmlngErrNum, _
                                FmstrErrMsg, _
                                FmstrErrMsg, _
                                "zfunEvaluateExp")
        End If
        GoTo ExitFunc
    End If


    ' 変数値としての評価（ここで試して例外が出ない場合、その語句は変数名である）
    On Error Resume Next
    strVariable = zfunEvaluateVar(strWorkExp)
    lngErr = Err.Number
    On Error GoTo 0
    If lngErr = 0 Then
        dblRet = CDbl(strVariable)
        GoTo ExitFunc
    End If
    
    
    ' 参照増分ｶｳﾝﾀとしての評価
    If Left(strWorkExp, 1) = MDEF_STR_PREFIX_INC Then
        intPos = mclsOpal.CIntDef(Mid(strWorkExp, 2))
        If 0 < intPos Then
            If intPos <= (mclsIncNumList.Count + 1) Then
                If mclsIncNumList.Count < intPos Then
                    Call mclsIncNumList.Add(0)
                End If
                mclsIncNumList.Numeric(intPos - 1) = mclsIncNumList.Numeric(intPos - 1) + 1
                dblRet = mclsIncNumList.Numeric(intPos - 1)
                GoTo ExitFunc
            Else
                ' ｶｳﾝﾀ範囲外
                Call zsubErrorRaise(E_SFResult.esr_Syntax, _
                                    "Expression not evaluate INC counter in '" & strWorkExp & "'", _
                                    "Expression not evaluate INC counter in '" & strWorkExp & "'", _
                                    "zfunEvaluateExp")
                GoTo ExitFunc
            End If
        Else
            ' 誤ったｶｳﾝﾀ番号
            Call zsubErrorRaise(E_SFResult.esr_Syntax, _
                                "Expression not evaluate INC counter in '" & strWorkExp & "'", _
                                "Expression not evaluate INC counter in '" & strWorkExp & "'", _
                                "zfunEvaluateExp")
            GoTo ExitFunc
        End If
    End If
    
    
    ' ﾙｰﾌﾟｶｳﾝﾀとしての評価（ﾘｽﾄ構造内での評価の場合に使用可能なｼｽﾃﾑ変数)
    If Left(strWorkExp, 1) = MDEF_STR_PREFIX_LOOP Then
        intPos = mclsOpal.CIntDef(Mid(strWorkExp, 2))
        If 0 < intPos Then
            If mclsNestCount.Count < intPos Then
                Call zsubErrorRaise(E_SFResult.esr_Syntax, _
                                    "Expression not evaluate LOOP counter in '" & strWorkExp & "'", _
                                    "Expression not evaluate LOOP counter in '" & strWorkExp & "'", _
                                    "zfunEvaluateExp")
                GoTo ExitFunc
            Else
                dblRet = mclsNestCount.Numeric(intPos - 1) ' ←このｶｳﾝﾀはList評価時にﾀﾞｲﾅﾐｯｸに値が変わる為、結果は一定しない。
                GoTo ExitFunc
            End If
        Else
            Call zsubErrorRaise(E_SFResult.esr_Syntax, _
                                "Expression not evaluate LOOP counter in '" & strWorkExp & "'", _
                                "Expression not evaluate LOOP counter in '" & strWorkExp & "'", _
                                "zfunEvaluateExp")
            GoTo ExitFunc
        End If
    End If
    
    
    ' ﾘﾃﾗﾙ値としての評価 (ﾘﾃﾗﾙに記述された "1.23" なども数値化して式評価する)
    On Error Resume Next
    If (strWorkExp Like (MDEF_STR_PREFIX_HEX & "*")) Then
        dblRet = CDbl("&H" & Mid(strWorkExp, (Len(MDEF_STR_PREFIX_HEX) + 1)))
    ElseIf (strWorkExp Like (MDEF_STR_PREFIX_OCT & "*")) Then
        dblRet = CDbl("&O" & Mid(strWorkExp, (Len(MDEF_STR_PREFIX_OCT) + 1)))
    Else
        dblRet = CDbl(strWorkExp)   ' ここではｴﾗｰによる判定を利用している
    End If
    lngErr = Err.Number
    On Error GoTo 0
    If lngErr <> 0 Then
        Call zsubErrorRaise(E_SFResult.esr_Syntax, _
                            "Expression not evaluate '" & strWorkExp & "'", _
                            "Expression not evaluate '" & strWorkExp & "'", _
                            "zfunEvaluateExp")
        GoTo ExitFunc
    End If


    ' 無事にここまで到達した場合、dblRetが評価結果である
    
ExitFunc:
    zfunEvaluateExp = dblRet
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunEvaluateItem
' 機  能：ｱｲﾃﾑ参照式の評価
' 引  数：String  : ｱｲﾃﾑ参照式
'         Boolean : 文字型の場合に長さをｱｲﾃﾑ長で固定して取得するｵﾌﾟｼｮﾝ
' 戻り値：Variant : ｱｲﾃﾑ値
' ---------------------------------------------------------------------------
Private Function zfunEvaluateItem(ByVal strItem As String, Optional blnFix As Boolean = True) As Variant

    Dim vntRet      As Variant
    Dim lngVal      As Long
    Dim intLp       As Integer
    Dim intFp       As Integer
    Dim intTp       As Integer
    Dim intNest     As Integer
    Dim lngErr      As Long
    Dim strWork     As String
    Dim strCh       As String
    Dim strName     As String
    Dim strSub      As String
    Dim pUnit       As ItemUnit
    
    
    strWork = Trim(Replace(strItem, " ", "", , , vbTextCompare))
    strSub = ""
    
    intFp = 0
    intTp = 0
    intNest = 0
    intLp = 1
    
    Do While intLp <= Len(strWork)
    
        strCh = Mid(strWork, intLp, 1)
        
        If strCh = "[" Then
            intNest = intNest + 1
            If intFp = 0 Then
                intFp = intLp
            End If
                
        ElseIf strCh = "]" Then
            intNest = intNest - 1
            intTp = intLp
            If intNest < 0 Then
                ' []の数が合わない
                Call zsubErrorRaise(E_SFResult.esr_ItemPart, _
                                    "Array expression error", _
                                    "Array expression error", _
                                    "zfunEvaluateItem")
                Exit Function
            End If
        End If
        
        intLp = intLp + 1
    Loop
    
    If intNest <> 0 Then
        ' []の数が合わない
        Call zsubErrorRaise(E_SFResult.esr_ItemPart, _
                            "Array expression error", _
                            "Array expression error", _
                            "zfunEvaluateItem")
        Exit Function
    End If
        
    If intFp <> 0 Then
        ' 配列評価
        If (intTp - 1) <= intFp Then
            ' []の関係が合わない
            Call zsubErrorRaise(E_SFResult.esr_ItemPart, _
                                "Array expression error", _
                                "Array expression error", _
                                "zfunEvaluateItem")
            Exit Function
        End If
        
        strName = Left(strWork, (intFp - 1))
        strSub = Mid(strWork, (intFp + 1), ((intTp - intFp) - 1))
        
        ' 配列式を評価
        lngErr = 0
        Call Err.Clear
        On Error Resume Next
        lngVal = CLng(zfunEvaluateExp(strSub))
        lngErr = Err.Number
        On Error GoTo 0
        If lngErr <> 0 Then
            Call zsubErrorRaise(FmlngErrNum, _
                                FmstrErrMsg, _
                                FmstrErrMsg, _
                                "zfunEvaluateItem")
            Exit Function
        End If

        #If (DEBUGSW <> 0) Then
            Call mclsRefCheck.Add(strName & "[" & Trim(CStr(lngVal)) & "]")
        #End If

    Else
        strName = strWork
        lngVal = 0
    
        #If (DEBUGSW <> 0) Then
            Call mclsRefCheck.Add(strName)
        #End If

    End If
        
        
    ' ｱｲﾃﾑ存在評価
    lngErr = 0
    Call Err.Clear
    On Error Resume Next
    Set pUnit = FmclsItem.UnitByName(strName)
    lngErr = Err.Number
    On Error GoTo 0
    If lngErr <> 0 Then
        Set pUnit = Nothing
        Call zsubErrorRaise(FmclsItem.ErrNum, _
                            FmclsItem.ErrMsg, _
                            FmclsItem.ErrMsg, _
                            "zfunEvaluateItem")
        Exit Function
    End If
    
    If (pUnit Is Nothing) Then
        Set pUnit = Nothing
        Call zsubErrorRaise(E_SFResult.esr_ItemPart, _
                            "Item not exist", _
                            "Item not exist", _
                            "zfunEvaluateItem")
        Exit Function
    End If
    
    ' ｱｲﾃﾑ配列評価
    Call Err.Clear
    On Error Resume Next
    If Not mblnEvaluateMode And pUnit.DynamicMode Then
        ' 評価時で動的配列の場合は、1個でも存在すれば良い
        vntRet = pUnit.Value(0)
    Else
        ' 参照時もしくは固定長の場合は、物理ｲﾝﾃﾞｯｸｽにｱｸｾｽできないとﾀﾞﾒ
        vntRet = pUnit.Value(lngVal)
    End If
        
    lngErr = Err.Number
    On Error GoTo 0
    If lngErr <> 0 Then
        lngErr = pUnit.ErrNum
        strWork = pUnit.ErrMsg
        Set pUnit = Nothing
        Call zsubErrorRaise(lngErr, _
                            strWork, _
                            strWork, _
                            "zfunEvaluateItem")
        Exit Function
    End If
    
    ' ｱｲﾃﾑ長に従って取得
    If pUnit.LengthZero Then
        vntRet = Empty
    Else
        If blnFix Then
            If pUnit.IsString Then
                vntRet = Trim$(CStr(vntRet))
            End If
        End If
    End If
    
    Set pUnit = Nothing
    
    zfunEvaluateItem = vntRet
    
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunEvaluateList
' 機  能：ﾘｽﾄ構造の評価
' 引  数：StringListClass : 構造文字ﾘｽﾄ(行番号付き)
' 戻り値：Integer : 実際のﾘｽﾄ項目数
' 備　考：本評価では、List構造の'L.xxx{'～'}'の範囲を評価して内側の項目数を返す
'         すなわち、
'           L.2 {           ← この行から この行までの内側の項目数(この例では2)を返す
'             1.<ItemA>                  |
'             2.<ItemB>                  |
'           }               ←-----------+
'
'         また、以下のような可変構造の場合
'           L.VarName {     ← この行から この行までの内側の項目数を変数VarNameの値を基準に計数する
'             *.<Item[n]>                |
'           }               ←-----------+
' ---------------------------------------------------------------------------
Private Function zfunEvaluateList(pSrcList As StringListClass) As Integer

    Dim vntRet      As Variant
    Dim intRet      As Integer
    Dim intLp       As Integer
    Dim intCt       As Integer
    Dim intNest     As Integer
    Dim intFp       As Integer
    Dim intTp       As Integer
    Dim intLCount   As Integer
    Dim intLNum     As Integer
    Dim strLine     As String
    Dim lngErr      As Long
    Dim blnAstrsk   As Boolean
    Dim pLine       As New StringListClass
    Dim pSubList    As New StringListClass
    
    
    If pSrcList.Count < 1 Then
        ' L.0 { ～ }
        intRet = 0
        GoTo ExitFunc
    End If
    
    
    ' List構造の内側を判定
    mclsNestCount.Numeric(mlngNestStep - 1) = 1
    blnAstrsk = False
    intNest = 0
    intFp = -1
    intTp = -1
    intLp = 0
    Do While intLp < pSrcList.Count
        
        intRet = (intLp + 1)
        
        ' 評価対象行を取り出して評価
        pLine.CommaText = pSrcList.Strings(intLp)
        strLine = pLine.Strings((pLine.Count - 1))
        
        If Left(strLine, 1) = "L" And Right(strLine, 1) = "{" Then
        
            ' ﾈｽﾄﾚﾍﾞﾙ増加 検証
            intNest = intNest + 1
            If MDEF_NUM_NESTLEVELMAX < intNest Then
                ' List構造の構成ｴﾗｰ  ('L.xxx{'が深すぎる)
                intLNum = mclsOpal.CIntDef(pLine.Strings(0))
                Call zsubErrorRaise(E_SFResult.esr_NestLevelOver, _
                                    "List nesting level over", _
                                    "List nesting level over", _
                                    "zfunEvaluateList", _
                                    intLNum)
                GoTo ExitFunc
            End If
            
            ' 起点 記憶
            If intFp = -1 Then
                intFp = intLp
            End If
        
        ElseIf strLine = "}" Then
        
            ' ﾈｽﾄﾚﾍﾞﾙ現象 検証
            intNest = intNest - 1
            If intNest < 0 Then
                ' List構造の構成ｴﾗｰ ('}'が多い)
                intLNum = mclsOpal.CIntDef(pLine.Strings(0))
                Call zsubErrorRaise(E_SFResult.esr_NestIllegal, _
                                    "List structure without '}'が出現", _
                                    "List structure without '}'", _
                                    "zfunEvaluateList", _
                                    intLNum)
                GoTo ExitFunc
            End If
            
            ' 終点 記憶
            intTp = intLp
            
        End If
        
        
        ' 'L.xxx{～}'ﾈｽﾃｨﾝｸﾞ外にあるときの判定
        If intNest = 0 Then
        
            If intFp <> -1 Then
            
                ' 'L.xxx{～}'構造が既出していた場合
                
                If intTp <= intFp Then
                    ' List構造の構成ｴﾗｰ ('L.xxx{'より'}'が前方？)
                    pLine.CommaText = pSrcList.Strings(intFp)
                    intLNum = mclsOpal.CIntDef(pLine.Strings(0))
                    Call zsubErrorRaise(E_SFResult.esr_NestIllegal, _
                                        "List structure is not correct.", _
                                        "List structure is not correct.", _
                                        "zfunEvaluateList", _
                                        intLNum)
                    GoTo ExitFunc
                End If
                
                ' 項目番号の判定  ( 'x,L.nnn{'の'x'部を判定 )
                pLine.CommaText = pSrcList.Strings(intFp)
                strLine = pLine.Strings(1)
                If strLine <> "*" Then
                    ' '*'以外の場合、項目ｶｳﾝﾄと当該番号が一致しているか判定
                    If mclsOpal.CIntDef(strLine) <> mclsNestCount.Numeric(mlngNestStep - 1) Then
                        ' List構造の構成ｴﾗｰ
                        intLNum = mclsOpal.CIntDef(pLine.Strings(0))
                        Call zsubErrorRaise(E_SFResult.esr_NestIllegal, _
                                            "List structure illegal.", _
                                            "List structure illegal.", _
                                            "zfunEvaluateList", _
                                            intLNum)
                        GoTo ExitFunc
                    End If
                Else
                    blnAstrsk = True
                End If
                    
                ' List内部解析用に複製
                Call pSubList.Clear
                intCt = intFp
                Do While intCt <= intTp
                    Call pSubList.Add(pSrcList.Strings(intCt))
                    intCt = intCt + 1
                Loop
                
                ' 再帰的Listﾚﾍﾞﾙの判定  (最初にｽﾄﾗｸﾁｬ調査した際の最大ﾈｽﾃｨﾝｸﾞﾚﾍﾞﾙ以下か判定)
                If mlngNestStep < FmclsNestLevel.Count Then
                    mlngNestStep = mlngNestStep + 1
                
                    ' 先頭行 ('L.xxxx{')を判定
                    pLine.CommaText = pSubList.Strings(0)
                    strLine = Mid(pLine.Strings(2), 3, (Len(pLine.Strings(2)) - 3))
                
                    ' ﾘｽﾄ数の評価
                    intLCount = mclsOpal.CIntDef(strLine, -1)   ' 'L.nn{' という場合のnn評価
                    If intLCount < 0 Then
                        Call Err.Clear
                        On Error Resume Next
                        If Not (strLine Like MDEF_STR_PREFIX_DLIST) Then
                            intLCount = zfunEvaluateVar(strLine)    ' 'L.変数{' という場合の変数評価
                        Else
                            intLCount = zfunEvaluateDList(strLine)  ' 'L.%動的ﾘｽﾄ%{' という場合の値を評価
                        End If
                        lngErr = Err.Number
                        On Error GoTo 0
                        If lngErr <> 0 Then
                            ' 'L.nn{' でも 'L.変数{' でもない
                            intLNum = mclsOpal.CIntDef(pLine.Strings(0))
                            Call zsubErrorRaise(FmlngErrNum, _
                                                FmstrErrMsg, _
                                                FmstrErrMsg, _
                                                FmstrErrProc, _
                                                intLNum)
                            GoTo ExitFunc
                        End If
                    End If
                
                    FmclsNestLevel.Numeric(mlngNestStep - 1) = intLCount
                
                    #If (DEBUGSW <> 0) Then
                        Call mclsRefCheck.Add(pLine.Strings(0) & " " & String(((mlngNestStep - 1) * 4), " ") & _
                                              Trim(CStr(mclsNestCount.Numeric(mlngNestStep - 2))) & ",L." & Trim(CStr(intLCount)))
                    #End If
    
                    Call pSubList.Delete(0)
                    Call pSubList.Delete((pSubList.Count - 1))
                
                    ' 'L.xxx{ ～ }'を評価
                    '  → List構文の内側をEvaluateListへ渡して判定  (EvaluateList内でListを検出すると更にその内側を次のEvaluateListへ渡す)
                    Call Err.Clear
                    On Error Resume Next
                    intCt = zfunEvaluateList(pSubList)
                    lngErr = Err.Number
                    On Error GoTo 0
                    If lngErr <> 0 Then
                        ' List解釈中にｴﾗｰ
                        Call zsubErrorRaise(FmlngErrNum, _
                                            FmstrErrMsg, _
                                            FmstrErrMsg, _
                                            FmstrErrProc, _
                                            FmintErrLine)
                        GoTo ExitFunc
                    End If
                    If intCt <> intLCount Then
                        pLine.CommaText = pSubList.Strings(pSubList.Count - 1)
                        intLNum = mclsOpal.CIntDef(pLine.Strings(0))
                        Call zsubErrorRaise(E_SFResult.esr_NestIllegal, _
                                            "List structure illegal.", _
                                            "List structure illegal.", _
                                            "zfunEvaluateList", _
                                            intLNum)
                        GoTo ExitFunc
                    End If
                    
                    #If (DEBUGSW <> 0) Then
                        Call mclsRefCheck.Add("")
                    #End If
    
                    mlngNestStep = mlngNestStep - 1
                Else
                    ' List構造の構成ｴﾗｰ  (最初にｽﾄﾗｸﾁｬ調査した際の最大ﾈｽﾃｨﾝｸﾞﾚﾍﾞﾙを超えている)
                    ' → 動的にｽﾄﾗｸﾁｬﾃﾞｰﾀを操作しない限り、この結果にはならない
                    intLNum = mclsOpal.CIntDef(pLine.Strings(0))
                    Call zsubErrorRaise(E_SFResult.esr_NestIllegal, _
                                        "List structure illegal.", _
                                        "List structure illegal.", _
                                        "zfunEvaluateList", _
                                        intLNum)
                    GoTo ExitFunc
                End If
            
                ' 'x,L.xxx{ ～ }'の'x'が'*'以外の場合
                If Not blnAstrsk Then
                    intFp = -1          ' 繰り返す必要無いのでList範囲の記憶を消す
                    intTp = -1
                End If
            
            Else
            
                ' 'L.xxx{～}'構造が既出してない場合  ('x,<Item>'構造と考えられる)
                
                ' 項目番号の判定  ( 'x,<Item>'の'x'部を判定 )
                pLine.CommaText = pSrcList.Strings(intLp)
                strLine = pLine.Strings(1)
                If strLine <> "*" Then
                    ' '*'以外の場合、項目ｶｳﾝﾄと当該番号が一致しているか判定
                    If mclsOpal.CIntDef(strLine) <> mclsNestCount.Numeric(mlngNestStep - 1) Then
                        ' List構造の構成ｴﾗｰ
                        intLNum = mclsOpal.CIntDef(pLine.Strings(0))
                        Call zsubErrorRaise(E_SFResult.esr_NestIllegal, _
                                            "List structure illegal.", _
                                            "List structure illegal.", _
                                            "zfunEvaluateList", _
                                            intLNum)
                        GoTo ExitFunc
                    End If
                Else
                    blnAstrsk = True
                End If
                    
                strLine = pLine.Strings(2)
            
                If Not (strLine Like "<*>") Then
                    ' ｱｲﾃﾑ表記とは異なるList以外の項目
                    intLNum = mclsOpal.CIntDef(pLine.Strings(0))
                    Call zsubErrorRaise(E_SFResult.esr_StructPart, _
                                        "Structure error", _
                                        "Structure error", _
                                        "zfunEvaluateList", _
                                        intLNum)
                    GoTo ExitFunc
                End If
                    
                Call Err.Clear
                On Error Resume Next
                vntRet = zfunEvaluateItem(Mid(strLine, 2, (Len(strLine) - 2)))    ' '<Item[xx]>'のうちの'Item[nn]'部分の評価
                lngErr = Err.Number
                On Error GoTo 0
                If lngErr <> 0 Then
                    ' 評価できないｱｲﾃﾑ (未定義、配列範囲外、ｼﾝﾀｯｸｽ表現不正など)
                    intLNum = mclsOpal.CIntDef(pLine.Strings(0))
                    Call zsubErrorRaise(FmlngErrNum, _
                                        FmstrErrMsg, _
                                        FmstrErrMsg, _
                                        FmstrErrProc, _
                                        intLNum)
                    GoTo ExitFunc
                End If
                
                #If (DEBUGSW <> 0) Then
                    mclsRefCheck.Strings(mclsRefCheck.Count - 1) = pLine.Strings(0) & " " & String((mlngNestStep * 4), " ") & _
                                         Trim(CStr(mclsNestCount.Numeric(mlngNestStep - 1))) & "," & mclsRefCheck.Strings(mclsRefCheck.Count - 1)
                #End If
            
            End If
        
            ' 項目数未満ならば項目ｶｳﾝﾄを加算して次の行を評価する
            If mclsNestCount.Numeric(mlngNestStep - 1) < FmclsNestLevel.Numeric(mlngNestStep - 1) Then
                mclsNestCount.Numeric(mlngNestStep - 1) = mclsNestCount.Numeric(mlngNestStep - 1) + 1
            Else
                Exit Do     ' 項目数に達したという事は、今ﾚﾍﾞﾙのﾈｽﾃｨﾝｸﾞは展開終了とする
            End If
        End If
        
        
        ' 1ﾚﾍﾞﾙ全体の評価後の判定
        
        ' 'x,項目'の'x'が'*'以外の場合
        If Not blnAstrsk Then
            intLp = intLp + 1       ' 次評価対象を次の行へ
        Else
            ' '*'記憶を消し、繰り返す為に繰返範囲記憶の先頭行をintLpへｾｯﾄして次評価対象を繰返範囲の先頭行へ
            blnAstrsk = False
            If intFp <> -1 Then
                intLp = intFp
                intFp = -1
                intTp = -1
            End If
        End If
    Loop
    
    ' 評価範囲内の全ての展開が終了した時点で、評価対称位置が最終行に達したか判定
    If (intLp + 1) <> pSrcList.Count Then
        If (intLp + 1) < pSrcList.Count Then
            pLine.CommaText = pSrcList.Strings(intLp + 1)
        Else
            pLine.CommaText = pSrcList.Strings(pSrcList.Count - 1)
        End If
        intLNum = mclsOpal.CIntDef(pLine.Strings(0))
        Call zsubErrorRaise(E_SFResult.esr_NestIllegal, _
                            "List structure illegal.", _
                            "List structure illegal.", _
                            "zfunEvaluateList", _
                            intLNum)
        GoTo ExitFunc
    End If
    
    intRet = mclsNestCount.Numeric(mlngNestStep - 1)
    
    ' ここまで正常に到達すれば、引き渡された評価範囲の構造についてはOKである。
    ' 呼び出し元には評価範囲に検出した項目の項目ｶｳﾝﾄを返す。
    ' 呼び出し元では項目ｶｳﾝﾄとListｱｲﾃﾑ値が一致するか判定する事でList構造内側の妥当性を検査する。
    
ExitFunc:
    zfunEvaluateList = intRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ListDynamic
' 出   力：ﾀﾞｲﾅﾐｯｸﾘｽﾄｸﾗｽへの参照
' ===========================================================================
Public Property Get ListDynamic() As DynamicList

    Set ListDynamic = FmclsDList
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ListItem
' 出   力：ｱｲﾃﾑﾌｫﾙﾀﾞｸﾗｽへの参照
' ===========================================================================
Public Property Get ListItem() As ItemFolder

    Set ListItem = FmclsItem
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ListNesting
' 出   力：ﾈｽﾃｨﾝｸﾞﾚﾍﾞﾙ管理ｸﾗｽへの参照
' ===========================================================================
Public Property Get ListNesting() As NumericListClass

    Set ListNesting = FmclsNestLevel
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LoadFromFile
' 機  能：ﾒｯｾｰｼﾞ定義ﾌｧｲﾙの読み込み
' 引  数：String : 定義ﾌｧｲﾙへのﾌﾙﾊﾟｽ
' 戻り値：Boolean : 実行結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LoadFromFile(strFilename As String) As Boolean

    Dim lngErr      As Long
    Dim blnRet      As Boolean
    Dim blnFlag     As Boolean
    Dim intLp1      As Integer
    Dim intLp2      As Integer
    Dim intPos      As Integer
    Dim strLine     As String
    Dim strWork1    As String
    Dim strWork2    As String
    Dim intList     As Integer
    Dim lngCount    As Long
    Dim lngVal      As Long
    Dim dblVal      As Double
    Dim pFile       As New StringListClass
    Dim pDesc       As New StringListClass
    Dim pITEM       As New StringListClass
    Dim pVar        As New StringListClass
    Dim pDlist      As New StringListClass
    Dim pStruct     As New StringListClass
    Dim pLine       As New StringListClass
    
    
    Call Me.Release
    
    blnRet = False
    
    ' ﾌｧｲﾙの存在確認
    If Not mclsOpal.ExistFile(strFilename) Then
        Call zsubErrorRaise(E_SFResult.esr_FileIllegal, _
                            "File Illegal.", _
                            "File Illegal.", _
                            "LoadFromFile")
        GoTo ExitFunc
    End If

    ' ﾜｰｸ領域に読み込み
    If Not pFile.LoadFromFile(strFilename, True) Then
        Call zsubErrorRaise(E_SFResult.esr_FileIllegal, _
                            "File Illegal.", _
                            "File Illegal.", _
                            "LoadFromFile")
        GoTo ExitFunc
    End If
    
    ' 物理的に大きすぎるﾌｧｲﾙ
    If &H7FFF& < pFile.Count Then
        Call zsubErrorRaise(E_SFResult.esr_FileIllegal, _
                            "File Illegal.", _
                            "File Illegal.", _
                            "LoadFromFile")
        GoTo ExitFunc
    End If
    
    Call FmclsStructDisp.CopyFrom(pFile)
    
    ' 無効行の排除と行番号の付加
    Call pFile.SetTrim
    
    intLp1 = 0
    intPos = 1
    Do While intLp1 < pFile.Count
        strLine = pFile.Strings(intLp1)
        If strLine = "" Or Left(strLine, 1) = MDEF_STR_REMARK Then
            Call pFile.Delete(intLp1)
        Else
            intLp2 = InStr(1, strLine, MDEF_STR_REMARK, vbTextCompare)
            If 0 < intLp2 Then
                ' 行の中程以降からｺﾒﾝﾄ(の可能性)
                intLp2 = zfunIsComment(strLine)         ' ←詳細検査
                If 0 < intLp2 Then
                    strLine = Trim(Left(strLine, (intLp2 - 1)))
                End If
            End If
            
            pFile.Strings(intLp1) = Trim(CStr(intPos)) & "," & strLine
    
            strLine = UCase(Trim(strLine))
            If (strLine Like "[[]*[]]") Then
                strLine = Mid(strLine, 2, Len(strLine) - 2)
                Select Case strLine
                    Case MDEF_STR_DESCRIPTION:      Call pDesc.Add(pFile.Strings(intLp1))
                    Case MDEF_STR_ITEM:             Call pITEM.Add(pFile.Strings(intLp1))
                    Case MDEF_STR_VAR:              Call pVar.Add(pFile.Strings(intLp1))
                    Case MDEF_STR_DLIST:            Call pDlist.Add(pFile.Strings(intLp1))
                    Case MDEF_STR_STRUCTURE:        Call pStruct.Add(pFile.Strings(intLp1))
                End Select
            End If
        
            intLp1 = intLp1 + 1
        End If
        intPos = intPos + 1
    Loop
    
    
    ' ﾚｺｰﾄﾞ数判定
    If pFile.Count < 1 Then
        Call zsubErrorRaise(E_SFResult.esr_FileIllegal, _
                            "File Illegal.", _
                            "File Illegal.", _
                            "LoadFromFile")
        GoTo ExitFunc
    End If
    
    
    ' 不正ｾｸｼｮﾝ判定
    If pDesc.Count <> 1 Or _
       1 < pITEM.Count Or _
       1 < pVar.Count Or _
       pStruct.Count <> 1 Or _
       1 < pDlist.Count Then
        Call zsubErrorRaise(E_SFResult.esr_FileIllegal, _
                            "File Illegal.", _
                            "File Illegal.", _
                            "LoadFromFile")
        GoTo ExitFunc
    End If
    
    
    ' Descriptionｾｸｼｮﾝ抽出
    intLp1 = 0
    Call pDesc.Clear
    Do While intLp1 < pFile.Count
        pLine.CommaText = pFile.Strings(intLp1)
        strLine = pLine.Strings(1)
        If pDesc.Count = 0 Then
            If UCase(strLine) = "[" & MDEF_STR_DESCRIPTION & "]" Then
                Call pDesc.Add(pFile.Strings(intLp1))
                intLp1 = intLp1 + 1
            Else
                intPos = mclsOpal.CIntDef(pLine.Strings(0))
                Call zsubErrorRaise(E_SFResult.esr_FileIllegal, _
                                    "File Illegal.", _
                                    "File Illegal.", _
                                    "LoadFromFile", _
                                    intPos)
                GoTo ExitFunc
            End If
        Else
            If Left(strLine, 1) <> "[" Then
                Call pDesc.Add(pFile.Strings(intLp1))
                intLp1 = intLp1 + 1
            Else
                Exit Do
            End If
        End If
    Loop
    Call pDesc.Delete(0)
    Call pDesc.SetTrim(True)    ' 行中の空白も除去
    
    ' Description行数確認
    If pDesc.Count <> 2 Then
        pLine.CommaText = pFile.Strings(intLp1)
        intPos = mclsOpal.CIntDef(pLine.Strings(0))
        Call zsubErrorRaise(E_SFResult.esr_FileIllegal, _
                            "File Illegal.ー", _
                            "File Illegal.", _
                            "LoadFromFile", _
                            intPos)
        GoTo ExitFunc
    End If
    
    
    ' Itemｾｸｼｮﾝ抽出(Itemｾｸｼｮﾝが無い場合は検査しない)
    If 0 < pITEM.Count Then
        Call pITEM.Clear
        Do While intLp1 < pFile.Count
            pLine.CommaText = pFile.Strings(intLp1)
            strLine = pLine.Strings(1)
            If pITEM.Count = 0 Then
                If UCase(strLine) = "[" & MDEF_STR_ITEM & "]" Then
                    Call pITEM.Add(pFile.Strings(intLp1))
                    intLp1 = intLp1 + 1
                Else
                    intPos = mclsOpal.CIntDef(pLine.Strings(0))
                    Call zsubErrorRaise(E_SFResult.esr_FileIllegal, _
                                        "File Illegal.", _
                                        "File Illegal.", _
                                        "LoadFromFile", _
                                        intPos)
                    GoTo ExitFunc
                End If
            Else
                If Left(strLine, 1) <> "[" Then
                    Call pITEM.Add(pFile.Strings(intLp1))
                    intLp1 = intLp1 + 1
                Else
                    Exit Do
                End If
            End If
        Loop
        Call pITEM.Delete(0)
        Call pITEM.SetTrim(True)    ' 行中の空白も除去
    
        ' Item数確認
        If pITEM.Count < 1 Then
            pLine.CommaText = pFile.Strings(intLp1)
            intPos = mclsOpal.CIntDef(pLine.Strings(0))
            Call zsubErrorRaise(E_SFResult.esr_ItemPart, _
                                "Item define error.", _
                                "Item define error.", _
                                "LoadFromFile", _
                                intPos)
            GoTo ExitFunc
        End If
    End If


    ' Variableｾｸｼｮﾝ抽出(Variableｾｸｼｮﾝが無い場合は検査しない)
    If 0 < pVar.Count Then
        Call pVar.Clear
        Do While intLp1 < pFile.Count
            pLine.CommaText = pFile.Strings(intLp1)
            strLine = pLine.Strings(1)
            If pVar.Count = 0 Then
                If UCase(strLine) = "[" & MDEF_STR_VAR & "]" Then
                    Call pVar.Add(pFile.Strings(intLp1))
                    intLp1 = intLp1 + 1
                Else
                    intPos = mclsOpal.CIntDef(pLine.Strings(0))
                    Call zsubErrorRaise(E_SFResult.esr_FileIllegal, _
                                        "File Illegal.", _
                                        "File Illegal.", _
                                        "LoadFromFile", _
                                        intPos)
                    GoTo ExitFunc
                End If
            Else
                If Left(strLine, 1) <> "[" Then
                    Call pVar.Add(pFile.Strings(intLp1))
                    intLp1 = intLp1 + 1
                Else
                    Exit Do
                End If
            End If
        Loop
        Call pVar.Delete(0)
    
        ' Variable数確認
        If pVar.Count < 1 Then
            pLine.CommaText = pFile.Strings(intLp1)
            intPos = mclsOpal.CIntDef(pLine.Strings(0))
            Call zsubErrorRaise(E_SFResult.esr_VarPart, _
                                "Variable define error.", _
                                "Variable define error.", _
                                "LoadFromFile", _
                                intPos)
            GoTo ExitFunc
        End If
    End If


    ' DListｾｸｼｮﾝ抽出(Variableｾｸｼｮﾝが無い場合は検査しない)
    If 0 < pDlist.Count Then
        Call pDlist.Clear
        Do While intLp1 < pFile.Count
            pLine.CommaText = pFile.Strings(intLp1)
            strLine = pLine.Strings(1)
            If pDlist.Count = 0 Then
                If UCase(strLine) = "[" & MDEF_STR_DLIST & "]" Then
                    Call pDlist.Add(pFile.Strings(intLp1))
                    intLp1 = intLp1 + 1
                Else
                    intPos = mclsOpal.CIntDef(pLine.Strings(0))
                    Call zsubErrorRaise(E_SFResult.esr_FileIllegal, _
                                        "File Illegal.", _
                                        "File Illegal.", _
                                        "LoadFromFile", _
                                        intPos)
                    GoTo ExitFunc
                End If
            Else
                If Left(strLine, 1) <> "[" Then
                    Call pDlist.Add(pFile.Strings(intLp1))
                    intLp1 = intLp1 + 1
                Else
                    Exit Do
                End If
            End If
        Loop
        Call pDlist.Delete(0)
        Call pDlist.SetTrim(True)
    
        ' Dlist数確認
        If pDlist.Count < 1 Then
            pLine.CommaText = pFile.Strings(intLp1)
            intPos = mclsOpal.CIntDef(pLine.Strings(0))
            Call zsubErrorRaise(E_SFResult.esr_DListPart, _
                                "Dynamic list define error.", _
                                "Dynamic list define error.", _
                                "LoadFromFile", _
                                intPos)
            GoTo ExitFunc
        End If
    End If


    ' Structureｾｸｼｮﾝ抽出(Structureｾｸｼｮﾝが無い場合は検査しない)
    If 0 < pStruct.Count Then
        Call pStruct.Clear
        Do While intLp1 < pFile.Count
            pLine.CommaText = pFile.Strings(intLp1)
            strLine = pLine.Strings(1)
            If pStruct.Count = 0 Then
                If UCase(strLine) = "[" & MDEF_STR_STRUCTURE & "]" Then
                    Call pStruct.Add(pFile.Strings(intLp1))
                    intLp1 = intLp1 + 1
                Else
                    intPos = mclsOpal.CIntDef(pLine.Strings(0))
                    Call zsubErrorRaise(E_SFResult.esr_FileIllegal, _
                                        "File Illegal.", _
                                        "File Illegal.", _
                                        "LoadFromFile", _
                                        intPos)
                    GoTo ExitFunc
                End If
            Else
                If Left(strLine, 1) <> "[" Then
                    Call pStruct.Add(pFile.Strings(intLp1))
                    intLp1 = intLp1 + 1
                Else
                    ' 未知のｾｸｼｮﾝ？
                    intPos = mclsOpal.CIntDef(pLine.Strings(0))
                    Call zsubErrorRaise(E_SFResult.esr_Syntax, _
                                        "File syntax error.", _
                                        "File syntax error.", _
                                        "LoadFromFile", _
                                        intPos)
                    GoTo ExitFunc
                End If
            End If
        Loop
        Call pStruct.Delete(0)
        Call pStruct.SetTrim(True)  ' 行中の空白も除去
        Call pStruct.SetUCase
    
        ' Structure数確認
        If pStruct.Count < 1 Then
            pLine.CommaText = pFile.Strings(intLp1)
            intPos = mclsOpal.CIntDef(pLine.Strings(0))
            Call zsubErrorRaise(E_SFResult.esr_StructPart, _
                                "Struncture define error.", _
                                "Struncture define error.", _
                                "LoadFromFile", _
                                intPos)
            GoTo ExitFunc
        End If
    End If



    ' 定義検証
    
    
    ' Description 1行目
    pLine.CommaText = pDesc.Strings(0)
    If pLine.Count <> 2 Then
        ' 定義要素が不正
        intPos = mclsOpal.CIntDef(pLine.Strings(0))
        Call zsubErrorRaise(E_SFResult.esr_Syntax, _
                            "Description section error.", _
                            "Description section error.", _
                            "LoadFromFile", _
                            intPos)
        GoTo ExitFunc
    End If
    Call pLine.SetTrim
    
    If Len(pLine.Strings(1)) < 1 Then
        ' 定義名の長さ不正
        intPos = mclsOpal.CIntDef(pLine.Strings(0))
        Call zsubErrorRaise(E_SFResult.esr_Syntax, _
                            "Description section error.", _
                            "Description section error.", _
                            "LoadFromFile", _
                            intPos)
        GoTo ExitFunc
    End If
    
    strLine = UCase(pLine.Strings(1))
    If 0 < mclsOpal.ExistControlCode(strLine) Then
        ' 不正な名前(制御ｺｰﾄﾞ混在)
        intPos = mclsOpal.CIntDef(pLine.Strings(0))
        Call zsubErrorRaise(E_SFResult.esr_NameIllegal, _
                            "Define name error.", _
                            "Define name error.", _
                            "LoadFromFile", _
                            intPos)
        GoTo ExitFunc
    End If
    If 0 < mclsOpal.ExistJapanCode(strLine) Then
        ' 不正な名前(日本語ｺｰﾄﾞ混在)
        intPos = mclsOpal.CIntDef(pLine.Strings(0))
        Call zsubErrorRaise(E_SFResult.esr_NameIllegal, _
                            "Define name error.", _
                            "Define name error.", _
                            "LoadFromFile", _
                            intPos)
        GoTo ExitFunc
    End If
    For intLp1 = 1 To Len(strLine)
        strWork1 = Mid(strLine, intLp1, 1)
        If InStr(1, " !%&-=\|{};+:*,./?^#$'()[]<>@~""", strWork1) <> 0 Then
            ' 不正な名前(禁止文字)
            intPos = mclsOpal.CIntDef(pLine.Strings(0))
            Call zsubErrorRaise(E_SFResult.esr_NameIllegal, _
                                "Define name error.", _
                                "Define name error.", _
                                "LoadFromFile", _
                                intPos)
            GoTo ExitFunc
        End If
    Next intLp1
    FmstrDefineName = strLine
    
    ' Description 2行目
    pLine.CommaText = pDesc.Strings(1)
    If pLine.Count < 3 Then
        ' 定義要素が足りない
        intPos = mclsOpal.CIntDef(pLine.Strings(0))
        Call zsubErrorRaise(E_SFResult.esr_Syntax, _
                            "Define parameter error.", _
                            "Define parameter error.", _
                            "LoadFromFile", _
                            intPos)
        GoTo ExitFunc
    End If
    Call pLine.SetTrim
    Call pLine.SetUCase
    
    FmclsHead.BitDir = False
    If pLine.Strings(1) <> "H" And pLine.Strings(1) <> "E" Then
        ' ﾒｯｾｰｼﾞ方向の誤り
        intPos = mclsOpal.CIntDef(pLine.Strings(0))
        Call zsubErrorRaise(E_SFResult.esr_Syntax, _
                            "Message direction error.", _
                            "Message direction error.", _
                            "LoadFromFile", _
                            intPos)
        GoTo ExitFunc
    Else
        If Not FmblnMedia Then
            FmclsHead.BitDir = (pLine.Strings(1) = "E")
        End If
    End If
    
    strLine = pLine.Strings(2)
    If Not (strLine Like "S*F*") Then
        ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ表現の誤り
        intPos = mclsOpal.CIntDef(pLine.Strings(0))
        Call zsubErrorRaise(E_SFResult.esr_SFNumIllegal, _
                            "Stream function number error.", _
                            "Stream function number error.", _
                            "LoadFromFile", _
                            intPos)
        GoTo ExitFunc
    End If
    
    strWork1 = Left(strLine, (InStr(1, strLine, "F") - 1))
    strWork2 = Mid(strLine, InStr(1, strLine, "F"))
    FmclsHead.StreamNum = mclsOpal.CIntDef(Mid(strWork1, 2), -1)
    FmclsHead.FunctionNum = mclsOpal.CIntDef(Mid(strWork2, 2), -1)
    If FmclsHead.StreamNum < 0 Or FmclsHead.FunctionNum < 0 Then
        ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ表現の誤り
        intPos = mclsOpal.CIntDef(pLine.Strings(0))
        Call zsubErrorRaise(E_SFResult.esr_SFNumIllegal, _
                            "Stream function number error.", _
                            "Stream function number error.", _
                            "LoadFromFile", _
                            intPos)
        GoTo ExitFunc
    End If
            
    FmclsHead.BitWait = False
    If 3 < pLine.Count Then
        If pLine.Strings(3) <> "W" Then
            ' ﾘﾌﾟﾗｲ指定の誤り
            intPos = mclsOpal.CIntDef(pLine.Strings(0))
            Call zsubErrorRaise(E_SFResult.esr_Syntax, _
                                "Reply flag error.", _
                                "Reply flag error.", _
                                "LoadFromFile", _
                                intPos)
            GoTo ExitFunc
        End If
        FmclsHead.BitWait = (pLine.Strings(3) = "W")
    End If
    
    If 4 < pLine.Count Then
        ' 未知の定義要素
        intPos = mclsOpal.CIntDef(pLine.Strings(0))
        Call zsubErrorRaise(E_SFResult.esr_Syntax, _
                            "Define parameter error.", _
                            "Define parameter error.", _
                            "LoadFromFile", _
                            intPos)
        GoTo ExitFunc
    End If
    
    
    
    ' Item定義検証
    intLp1 = 0
    Do While intLp1 < pITEM.Count
        pLine.CommaText = pITEM.Strings(intLp1)
        
        If pLine.Count <> 3 And pLine.Count <> 4 Then
            ' 定義要素のﾌｨｰﾙﾄﾞ数不正
            intPos = mclsOpal.CIntDef(pLine.Strings(0))
            Call zsubErrorRaise(E_SFResult.esr_ItemPart, _
                                "Item define parameter error.", _
                                "Item define parameter error.", _
                                "LoadFromFile", _
                                intPos)
            GoTo ExitFunc
        End If
        
        intPos = InStr(1, pLine.Strings(2), ".", vbTextCompare)
        If intPos = 0 Then
            strWork1 = pLine.Strings(2)
            strWork2 = ""
        Else
            strWork1 = Left(pLine.Strings(2), (intPos - 1))
            strWork2 = Mid(pLine.Strings(2), (intPos + 1))
        End If
        
        Call Err.Clear
        On Error Resume Next
        If pLine.Count = 3 Then
            blnFlag = False
            If strWork2 <> "" Then
                Call FmclsItem.AllocateDefine(pLine.Strings(1), _
                                              FmclsItem.ModeFromStr(strWork1), _
                                              , _
                                              mclsOpal.CIntDef(strWork2, -1))
            Else
                Call FmclsItem.AllocateDefine(pLine.Strings(1), _
                                              FmclsItem.ModeFromStr(strWork1))
            End If
        Else
            If pLine.Strings(3) <> MDEF_STR_PREFIX_DARAY Then
                blnFlag = False
                lngCount = mclsOpal.CLngDef(pLine.Strings(3), -1)
            Else
                blnFlag = True
                lngCount = 1
            End If
            
            If strWork2 <> "" Then
                Call FmclsItem.AllocateDefine(pLine.Strings(1), _
                                              FmclsItem.ModeFromStr(strWork1), _
                                              lngCount, _
                                              mclsOpal.CIntDef(strWork2, -1))
            Else
                Call FmclsItem.AllocateDefine(pLine.Strings(1), _
                                              FmclsItem.ModeFromStr(strWork1), _
                                              lngCount)
            End If
        End If
        lngErr = Err.Number
        On Error GoTo 0
        
        If lngErr <> 0 Then
            ' 定義要素の構文不正
            intPos = mclsOpal.CIntDef(pLine.Strings(0))
            Call zsubErrorRaise(FmclsItem.ErrNum, _
                                FmclsItem.ErrMsg, _
                                FmclsItem.ErrMsg, _
                                "LoadFromFile", _
                                intPos)
            GoTo ExitFunc
        End If
        
        FmclsItem.UnitByName(pLine.Strings(1)).DynamicMode = blnFlag
        
        intLp1 = intLp1 + 1
    Loop
    
    
    
    ' Variable定義検証
    intLp1 = 0
    Do While intLp1 < pVar.Count
    
        strLine = pVar.Strings(intLp1)
        pLine.CommaText = strLine
        
        If pLine.Count <> 4 Then
            ' 定義要素のﾌｨｰﾙﾄﾞ数不正
            intPos = mclsOpal.CIntDef(pLine.Strings(0))
            Call zsubErrorRaise(E_SFResult.esr_VarPart, _
                                "Variable define parameter error.", _
                                "Variable define parameter error.", _
                                "LoadFromFile", _
                                intPos)
            GoTo ExitFunc
        End If
        
        Call Err.Clear
        On Error Resume Next
        Call FmclsVar.AllocateDefine(pLine.Strings(1), _
                                      FmclsVar.ModeFromStr(pLine.Strings(2)))
        lngErr = Err.Number
        On Error GoTo 0
        
        If lngErr <> 0 Then
            ' 定義要素の構文不正
            intPos = mclsOpal.CIntDef(pLine.Strings(0))
            Call zsubErrorRaise(FmclsVar.ErrNum, _
                                FmclsVar.ErrMsg, _
                                FmclsVar.ErrMsg, _
                                "LoadFromFile", _
                                intPos)
            GoTo ExitFunc
        End If
        
        ' 文字形式の場合、括り文字を考慮してﾌｨｰﾙﾄﾞ分解
        
        If FmclsVar.ModeFromStr(pLine.Strings(2)) = E_VarMode.evm_String Then
            If zfunIsTieString(strLine, MDEF_STR_DELIMITER1) Then
                Call pLine.SetFieldText(strLine, CInt(Asc(MDEF_STR_DELIMITER1)))
                
            ElseIf zfunIsTieString(strLine, MDEF_STR_DELIMITER2) Then
                Call pLine.SetFieldText(strLine, CInt(Asc(MDEF_STR_DELIMITER2)))
                
            Else
                intPos = mclsOpal.CIntDef(pLine.Strings(0))
                Call zsubErrorRaise(E_SFResult.esr_VarPart, _
                                    "Variable define parameter error.", _
                                    "Variable define parameter error.", _
                                    "LoadFromFile", _
                                    intPos)
                GoTo ExitFunc
            End If
            Call pLine.SetTrim
            If Not pLine.SetTieChar(3, 0) Then
                intPos = mclsOpal.CIntDef(pLine.Strings(0))
                Call zsubErrorRaise(E_SFResult.esr_VarPart, _
                                    "Variable define parameter error.", _
                                    "Variable define parameter error.", _
                                    "LoadFromFile", _
                                    intPos)
                GoTo ExitFunc
            End If
        Else
            Call pLine.SetTrim
        End If
        
        ' 最終的に判明したﾌｨｰﾙﾄﾞ絶対数をﾁｪｯｸ
        If pLine.Count <> 4 Then
            ' 定義要素のﾌｨｰﾙﾄﾞ数不正
            intPos = mclsOpal.CIntDef(pLine.Strings(0))
            Call zsubErrorRaise(E_SFResult.esr_VarPart, _
                                "Variable define parameter error.", _
                                "Variable define parameter error.", _
                                "LoadFromFile", _
                                intPos)
            GoTo ExitFunc
        End If
        
        Select Case FmclsVar.ModeFromStr(pLine.Strings(2))
            
            Case E_VarMode.evm_Long
                Call Err.Clear
                On Error Resume Next
                lngVal = CLng(zfunEvaluateExp(pLine.Strings(3)))
                lngErr = Err.Number
                On Error GoTo 0
                If lngErr <> 0 Then
                    intPos = mclsOpal.CIntDef(pLine.Strings(0))
                    Call zsubErrorRaise(E_SFResult.esr_VarPart, _
                                        "Variable default value error.", _
                                        "Variable default value error.", _
                                        "LoadFromFile", _
                                        intPos)
                    GoTo ExitFunc
                End If
                
                Call Err.Clear
                On Error Resume Next
                FmclsVar.UnitByName(pLine.Strings(1)).Value = lngVal
                lngErr = Err.Number
                On Error GoTo 0
                If lngErr <> 0 Then
                    intPos = mclsOpal.CIntDef(pLine.Strings(0))
                    Call zsubErrorRaise(FmclsVar.ErrNum, _
                                        FmclsVar.ErrMsg, _
                                        FmclsVar.ErrMsg, _
                                        "LoadFromFile", _
                                        intPos)
                    GoTo ExitFunc
                End If
                
            Case E_VarMode.evm_Float
                Call Err.Clear
                On Error Resume Next
                dblVal = CDbl(zfunEvaluateExp(pLine.Strings(3)))
                lngErr = Err.Number
                On Error GoTo 0
                If lngErr <> 0 Then
                    intPos = mclsOpal.CIntDef(pLine.Strings(0))
                    Call zsubErrorRaise(E_SFResult.esr_VarPart, _
                                        "Variable default value error.", _
                                        "Variable default value error.", _
                                        "LoadFromFile", _
                                        intPos)
                    GoTo ExitFunc
                End If
                
                Call Err.Clear
                On Error Resume Next
                FmclsVar.UnitByName(pLine.Strings(1)).Value = dblVal
                lngErr = Err.Number
                On Error GoTo 0
                If lngErr <> 0 Then
                    intPos = mclsOpal.CIntDef(pLine.Strings(0))
                    Call zsubErrorRaise(FmclsVar.ErrNum, _
                                        FmclsVar.ErrMsg, _
                                        FmclsVar.ErrMsg, _
                                        "LoadFromFile", _
                                        intPos)
                    GoTo ExitFunc
                End If
                
            Case E_VarMode.evm_String
                Call Err.Clear
                On Error Resume Next
                FmclsVar.UnitByName(pLine.Strings(1)).Value = pLine.Strings(3)
                lngErr = Err.Number
                On Error GoTo 0
                If lngErr <> 0 Then
                    intPos = mclsOpal.CIntDef(pLine.Strings(0))
                    Call zsubErrorRaise(FmclsVar.ErrNum, _
                                        FmclsVar.ErrMsg, _
                                        FmclsVar.ErrMsg, _
                                        "LoadFromFile", _
                                        intPos)
                    GoTo ExitFunc
                End If
                
            Case Else
                ' 定義要素の構文不正
                intPos = mclsOpal.CIntDef(pLine.Strings(0))
                Call zsubErrorRaise(E_SFResult.esr_VarPart, _
                                    "Variable define parameter error.", _
                                    "Variable define parameter error.", _
                                    "LoadFromFile", _
                                    intPos)
                GoTo ExitFunc
        
        End Select
        
        intLp1 = intLp1 + 1
    Loop
    
    
    
    ' DynamicList検証
    intLp1 = 0
    Do While intLp1 < pDlist.Count
    
        strLine = pDlist.Strings(intLp1)
        pLine.CommaText = strLine
        
        If pLine.Count <> 3 Then
            ' 定義要素のﾌｨｰﾙﾄﾞ数不正
            intPos = mclsOpal.CIntDef(pLine.Strings(0))
            Call zsubErrorRaise(E_SFResult.esr_DListPart, _
                                "Dynamic list define parameter error.", _
                                "Dynamic list define parameter error.", _
                                "LoadFromFile", _
                                intPos)
            GoTo ExitFunc
        End If
        
        Call Err.Clear
        On Error Resume Next
        Call FmclsDList.Append(pLine.Strings(1))
        lngErr = Err.Number
        On Error GoTo 0
        
        If lngErr <> 0 Then
            ' 定義要素の構文不正
            intPos = mclsOpal.CIntDef(pLine.Strings(0))
            Call zsubErrorRaise(FmclsDList.ErrNum, _
                                FmclsDList.ErrMsg, _
                                FmclsDList.ErrMsg, _
                                "LoadFromFile", _
                                intPos)
            GoTo ExitFunc
        End If
        intLp1 = intLp1 + 1
    Loop
    
    
    
    Call FmclsStruct.Clear

    #If (DEBUGSW <> 0) Then
        Call mclsRefCheck.Clear
    #End If

    ' Structure定義検証
    If 0 < pStruct.Count Then
        
        ' ｽﾄﾗｸﾁｬ評価
        Call Err.Clear
        On Error Resume Next
        intList = zfunStructureEvaluate(pStruct)
        lngErr = Err.Number
        On Error GoTo 0
        
        If lngErr <> 0 Then
            Call zsubErrorRaise(FmlngErrNum, _
                                FmstrErrMsg, _
                                FmstrErrMsg, _
                                "LoadFromFile", _
                                FmintErrLine)
            GoTo ExitFunc
        End If
        
        If intList <> 0 Then
            pLine.CommaText = pStruct.Strings(0)
            intPos = mclsOpal.CIntDef(pLine.Strings(0))
            Call zsubErrorRaise(E_SFResult.esr_StructPart, _
                                "Structure evaluate error.", _
                                "Structure evaluate error.", _
                                "LoadFromFile", _
                                intPos)
            GoTo ExitFunc
        End If
        
        Call FmclsStruct.CopyFrom(pStruct)
        
    Else
        Call FmclsStructDisp.Clear
    End If
    
        
    ' ここまでｴﾗｰ無ければ完了
    FmenmStatus = E_SFStatus.est_Ready
    mblnDefined = True
    blnRet = True
    
    
ExitFunc:
    LoadFromFile = blnRet
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunStructureEvaluate
' 機  能：ｽﾄﾗｸﾁｬ構造の評価
' 引  数：StringListClass : 評価対象ｽﾄﾗｸﾁｬ(行番号付きである事)
' 戻り値：Integer : 評価結果 0:正常  n:不正
' 備  考：①.評価対象のｽﾄﾗｸﾁｬには空白行を与えてはならない。
'         ②.評価対象のｽﾄﾗｸﾁｬからは全てのｺﾒﾝﾄを除去しておく事。
'         ③.配列数や変数とList数の矛盾評価は評価を実施する時点の動的ﾃﾞｰﾀ値に従う。
'         ④.評価は繰り返し実施可能である。
'            すなわち、配列数や変数とList数に矛盾が無いか変数設定後に評価する目的に使用可能である。
' ---------------------------------------------------------------------------
Private Function zfunStructureEvaluate(ByRef pSrcList As StringListClass) As Integer

    Dim vntAns      As Variant
    Dim intRet      As Integer
    Dim intLp       As Integer
    Dim intNest     As Integer
    Dim intFp       As Integer
    Dim intTp       As Integer
    Dim intLCount   As Integer
    Dim intLNum     As Integer
    Dim strLine     As String
    Dim lngErr      As Long
    Dim pLine       As New StringListClass
    Dim pSubList    As New StringListClass
    
    
    ' 評価ﾓｰﾄﾞを無指定参照ﾓｰﾄﾞへ
    Call zsubEvaluateModeSet(False)
        
    ' 最上位層の構造解析
    intRet = -1
    intNest = 0
    intFp = -1
    intTp = -1
    intLp = 0
    Do While intLp < pSrcList.Count
        
        pLine.CommaText = pSrcList.Strings(intLp)
        strLine = pLine.Strings(pLine.Count - 1)
        
        If Left(strLine, 1) = "L" And Right(strLine, 1) = "{" Then
            intNest = intNest + 1
            If MDEF_NUM_NESTLEVELMAX < intNest Then
                ' List構造の構成ｴﾗｰ ('L.xxx{'が深すぎる)
                intLNum = mclsOpal.CIntDef(pLine.Strings(0))
                Call zsubErrorRaise(E_SFResult.esr_NestLevelOver, _
                                    "List nesting level over", _
                                    "List nesting level over", _
                                    "zfunStructureEvaluate", _
                                    intLNum)
                GoTo ExitFunc
            End If
            If intFp = -1 Then
                intFp = intLp
            End If
            If FmclsNestLevel.Count < intNest Then
                Call mclsNestCount.Add(0)
                Call FmclsNestLevel.Add(0)
            End If
        
        ElseIf strLine = "}" Then
            intNest = intNest - 1
            If intNest < 0 Then
                ' List構造の構成ｴﾗｰ ('}'が多い)
                intLNum = mclsOpal.CIntDef(pLine.Strings(0))
                Call zsubErrorRaise(E_SFResult.esr_NestIllegal, _
                                    "List structure without '}'", _
                                    "List structure without '}'", _
                                    "zfunStructureEvaluate", _
                                    intLNum)
                GoTo ExitFunc
            End If
            intTp = intLp
            
        End If
        
        intLp = intLp + 1
    Loop
    
    
    ' ﾈｽﾃｨﾝｸﾞ構造の妥当性判定
    If intNest <> 0 Then
        ' List構造の構成ｴﾗｰ ('L.xxx{'と'}'が対になってない)
        pLine.CommaText = pSrcList.Strings(pSrcList.Count - 1)
        intLNum = mclsOpal.CIntDef(pLine.Strings(0))
        Call zsubErrorRaise(E_SFResult.esr_NestIllegal, _
                            "List structure is not correct.", _
                            "List structure is not correct.", _
                            "zfunStructureEvaluate", _
                            intLNum)
        GoTo ExitFunc
    End If
    
    
    ' 最上位層がListか単純ｱｲﾃﾑか判定
    ' 　・ｽﾄﾗｸﾁｬにListが含まれる場合、先頭から最終に至るまで全て何らかのListに包まれている。
    '   ・Listが含まれない場合、単純な１個のｱｲﾃﾑ 又はﾍｯﾀﾞ-しか許されない。
    '   上記を判定（'intFp<>-1'の場合、intFpはListの先頭行のｲﾝﾃﾞｯｸｽを示す)
    If intFp <> -1 Then
    
        ' Listの場合
        
        intRet = (intFp + 1)
        
        If intTp <= intFp Then
            ' List構造の構成ｴﾗｰ ('L.xxx{'より'}'が前方？)
            pLine.CommaText = pSrcList.Strings(intFp)
            intLNum = mclsOpal.CIntDef(pLine.Strings(0))
            Call zsubErrorRaise(E_SFResult.esr_NestIllegal, _
                                "List structure is not correct.", _
                                "List structure is not correct.", _
                                "zfunStructureEvaluate", _
                                intLNum)
            GoTo ExitFunc
        End If
        
        ' List内部解析用に複製
        intLp = intFp
        Do While intLp <= intTp
            Call pSubList.Add(pSrcList.Strings(intLp))
            intLp = intLp + 1
        Loop
        
        ' ﾈｽﾄﾚﾍﾞﾙを開始位置へ
        mlngNestStep = 1
        
        ' 先頭行 ('L.xxxx{')を判定
        pLine.CommaText = pSubList.Strings(0)
        strLine = Mid(pLine.Strings(1), 3, (Len(pLine.Strings(1)) - 3))
        
        intLCount = mclsOpal.CIntDef(strLine, -1)   ' 'L.nn{' という場合のnn評価
        If intLCount < 0 Then
            Call Err.Clear
            On Error Resume Next
            If Not (strLine Like MDEF_STR_PREFIX_DLIST) Then
                intLCount = zfunEvaluateVar(strLine)        ' 'L.変数{' という場合の変数評価
            Else
                intLCount = zfunEvaluateDList(strLine)      ' 'L.%動的ﾘｽﾄ%{' という場合の値を評価
            End If
            lngErr = Err.Number
            On Error GoTo 0
            If lngErr <> 0 Then
                ' 'L.nn{' でも 'L.変数{' でもない
                intLNum = mclsOpal.CIntDef(pLine.Strings(0))
                Call zsubErrorRaise(FmlngErrNum, _
                                    FmstrErrMsg, _
                                    FmstrErrMsg, _
                                    FmstrErrProc, _
                                    intLNum)
                GoTo ExitFunc
            End If
        End If
        
        FmclsNestLevel.Numeric(mlngNestStep - 1) = intLCount
    
        #If (DEBUGSW <> 0) Then
            Call mclsRefCheck.Add(pLine.Strings(0) & " " & String(((mlngNestStep - 1) * 4), " ") & "L." & Trim(CStr(intLCount)))
        #End If
    
        Call pSubList.Delete(0)
        Call pSubList.Delete((pSubList.Count - 1))
        
        ' 'L.xxx{ ～ }'を評価
        '  → List構文の内側をEvaluateListへ渡して判定  (EvaluateList内でListを検出すると更にその内側を次のEvaluateListへ渡す)
        Call Err.Clear
        On Error Resume Next
        intLp = zfunEvaluateList(pSubList)
        lngErr = Err.Number
        On Error GoTo 0
        If lngErr <> 0 Then
            Call zsubErrorRaise(FmlngErrNum, _
                                FmstrErrMsg, _
                                FmstrErrMsg, _
                                FmstrErrProc, _
                                FmintErrLine)
            GoTo ExitFunc
        End If
        
        #If (DEBUGSW <> 0) Then
            Call mclsRefCheck.Add("")
        #End If
        
        mlngNestStep = 0
        
    Else
    
        ' 単純ｱｲﾃﾑの場合
        
        mlngNestStep = 0
        
        intRet = pSrcList.Count
        
        If 1 < pSrcList.Count Then
            ' 最上位層の単純ｱｲﾃﾑ数が1個より多い (ｽﾄﾗｸﾁｬにListが全く無い場合、許されるのは1個のｱｲﾃﾑのみである)
            pLine.CommaText = pSrcList.Strings(pSrcList.Count - 1)
            intLNum = mclsOpal.CIntDef(pLine.Strings(0))
            Call zsubErrorRaise(E_SFResult.esr_StructPart, _
                                "Structure error", _
                                "Structure error", _
                                "zfunStructureEvaluate", _
                                intLNum)
            GoTo ExitFunc
        End If
        
        pLine.CommaText = pSrcList.Strings(0)
        strLine = pLine.Strings(pLine.Count - 1)
    
        If strLine = "NO" Then
            ' ﾍｯﾀﾞｰｵﾝﾘｰはOK
            #If (DEBUGSW <> 0) Then
                Call mclsRefCheck.Add(pSrcList.Strings(0))
            #End If

        ElseIf strLine = "H" Then
            ' ﾍｯﾀﾞｰｵﾝﾘｰはOK
            #If (DEBUGSW <> 0) Then
                Call mclsRefCheck.Add(pSrcList.Strings(0))
            #End If

        ElseIf (strLine Like "<*>") Then
            Call Err.Clear
            On Error Resume Next
            vntAns = zfunEvaluateItem(Mid(strLine, 2, (Len(strLine) - 2)))   ' '<Item[xx]>'のうちの'Item[nn]'部分の評価
            lngErr = Err.Number
            On Error GoTo 0
            If lngErr <> 0 Then
                ' 評価できないｱｲﾃﾑ (未定義、配列範囲外、ｼﾝﾀｯｸｽ表現不正など)
                intLNum = mclsOpal.CIntDef(pLine.Strings(0))
                Call zsubErrorRaise(FmlngErrNum, _
                                    FmstrErrMsg, _
                                    FmstrErrMsg, _
                                    FmstrErrProc, _
                                    intLNum)
                GoTo ExitFunc
            End If
            
            #If (DEBUGSW <> 0) Then
                mclsRefCheck.Strings(mclsRefCheck.Count - 1) = pLine.Strings(0) & " " & String((mlngNestStep * 4), " ") & mclsRefCheck.Strings(mclsRefCheck.Count - 1)
            #End If
            
        Else
            ' ﾍｯﾀﾞｰｵﾝﾘｰでもｱｲﾃﾑでもない規格外の表現
            intLNum = mclsOpal.CIntDef(pLine.Strings(0))
            Call zsubErrorRaise(E_SFResult.esr_StructPart, _
                                "Structure error", _
                                "Structure error", _
                                "zfunStructureEvaluate", _
                                intLNum)
            GoTo ExitFunc
        End If
    End If
        
    intRet = 0
    
ExitFunc:
    zfunStructureEvaluate = intRet
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunStructureSubstitute
' 機  能：ｽﾄﾗｸﾁｬ構造に従ったｱｲﾃﾑ値のｾｯﾄ
' 引  数：Long : ｾｯﾄ対象ﾒｯｾｰｼﾞﾊﾝﾄﾞﾙ
' 戻り値：Long : 結果 0:正常  n:不正
' ---------------------------------------------------------------------------
Private Function zfunStructureSubstitute(lngMhndl As Long) As Long

    Dim lngRet      As Long
    Dim lngErr      As Long
    Dim lngLp       As Long
    Dim lngVar      As Long
    Dim lngAns      As Long
    Dim lngItemNo   As Long
    Dim lngArrayNo  As Long
    Dim dblVar      As Double
    Dim strVar      As String
    Dim strLine     As String
    Dim vntVar      As Variant
    Dim pVar        As ItemUnit
    Dim pLine       As New StringListClass
    
    
    Call Err.Clear
    On Error Resume Next

    lngRet = -1
    
    lngItemNo = 0
    lngLp = 0
    Do While lngLp < mclsItemOrderList.Count
    
        Call Err.Clear
        
        strLine = mclsItemOrderList.Strings(lngLp)
        pLine.CommaText = strLine
        
        If pLine.Strings(0) = "L" Then
        
            ' Lの場合、DF定義により予め適切にｾｯﾄされている為、何もｾｯﾄしなくて良い
            
            
        ElseIf pLine.Strings(0) = "S" Then
        
            ' 文字系ｱｲﾃﾑの場合、
            strLine = pLine.Strings(1) & pLine.Strings(2)
            vntVar = zfunEvaluateItem(strLine)
            lngErr = Err.Number
            If lngErr <> 0 Then
                GoTo ExitFunc
            End If
            
            If Not IsEmpty(vntVar) Then
                strVar = CStr(vntVar)
                lngErr = Err.Number
                If lngErr <> 0 Then
                    GoTo ExitFunc
                End If
                
                lngAns = HmiSetMessageItemString(lngMhndl, lngItemNo, strVar)
                If lngAns <> DEF_HMI_RESULT_SUCCESS Then
                    GoTo ExitFunc
                End If
            Else
                ' 長さ0のｱｲﾃﾑ相当
            End If
            
            
        ElseIf pLine.Strings(0) = "V" Then
            If pLine.Strings(1) = "N" Then
            
                ' 数値系ｱｲﾃﾑ単純値の場合
                strLine = pLine.Strings(2) & pLine.Strings(3)
                vntVar = zfunEvaluateItem(strLine)
                lngErr = Err.Number
                If lngErr <> 0 Then
                    GoTo ExitFunc
                End If
            
                If Not IsEmpty(vntVar) Then
                    lngVar = CLng(vntVar)
                    lngErr = Err.Number
                    If lngErr <> 0 Then
                        GoTo ExitFunc
                    End If
                    
                    lngAns = HmiSetMessageItemValue(lngMhndl, lngItemNo, 0, lngVar, 0)
                    If lngAns <> DEF_HMI_RESULT_SUCCESS Then
                        GoTo ExitFunc
                    End If
                Else
                    ' 長さ0のｱｲﾃﾑ相当
                End If
            
                
            ElseIf pLine.Strings(1) = "A" Then
            
                ' 数値系ｱｲﾃﾑ配列値の場合
                strLine = pLine.Strings(2)
                Set pVar = FmclsItem.UnitByName(strLine)
                lngErr = Err.Number
                If lngErr <> 0 Then
                    GoTo ExitFunc
                End If
                If (pVar Is Nothing) Then
                    GoTo ExitFunc
                End If

                If Not pVar.LengthZero Then
                    lngArrayNo = 0
                    Do While lngArrayNo < pVar.Count
                        lngVar = pVar.Value(lngArrayNo)
                        lngErr = Err.Number
                        If lngErr <> 0 Then
                            GoTo ExitFunc
                        End If

                        lngAns = HmiSetMessageItemValue(lngMhndl, lngItemNo, lngArrayNo, lngVar, 0)
                        If lngAns <> DEF_HMI_RESULT_SUCCESS Then
                            GoTo ExitFunc
                        End If

                        lngArrayNo = lngArrayNo + 1
                    Loop
                Else
                    ' 長さ0のｱｲﾃﾑ相当
                End If

                Set pVar = Nothing
                
            Else
                GoTo ExitFunc
            End If
            
            
        ElseIf pLine.Strings(0) = "F" Then
            If pLine.Strings(1) = "N" Then
        
                ' 浮動小数点系ｱｲﾃﾑ単純値の場合
                strLine = pLine.Strings(2) & pLine.Strings(3)
                vntVar = zfunEvaluateItem(strLine)
                lngErr = Err.Number
                If lngErr <> 0 Then
                    GoTo ExitFunc
                End If
                
                If Not IsEmpty(vntVar) Then
                    dblVar = CDbl(vntVar)
                    lngErr = Err.Number
                    If lngErr <> 0 Then
                        GoTo ExitFunc
                    End If
                    
                    lngAns = HmiSetMessageItemFloat4(lngMhndl, lngItemNo, 0, dblVar)
                    If lngAns <> DEF_HMI_RESULT_SUCCESS Then
                        GoTo ExitFunc
                    End If
                Else
                    ' 長さ0のｱｲﾃﾑ相当
                End If
            
                
            ElseIf pLine.Strings(1) = "A" Then
            
                ' 浮動小数点系ｱｲﾃﾑ配列値の場合
                strLine = pLine.Strings(2)
                Set pVar = FmclsItem.UnitByName(strLine)
                lngErr = Err.Number
                If lngErr <> 0 Then
                    GoTo ExitFunc
                End If
                If (pVar Is Nothing) Then
                    GoTo ExitFunc
                End If

                If Not pVar.LengthZero Then
                    lngArrayNo = 0
                    Do While lngArrayNo < pVar.Count
                        dblVar = pVar.Value(lngArrayNo)
                        lngErr = Err.Number
                        If lngErr <> 0 Then
                            GoTo ExitFunc
                        End If

                        lngAns = HmiSetMessageItemFloat4(lngMhndl, lngItemNo, lngArrayNo, dblVar)
                        If lngAns <> DEF_HMI_RESULT_SUCCESS Then
                            GoTo ExitFunc
                        End If

                        lngArrayNo = lngArrayNo + 1
                    Loop
                Else
                    ' 長さ0のｱｲﾃﾑ相当
                End If

                Set pVar = Nothing
                
            Else
                GoTo ExitFunc
            End If
            
        
        Else
            GoTo ExitFunc
        End If
    
        lngItemNo = lngItemNo + 1
        lngLp = lngLp + 1
    Loop
    
    lngRet = 0


ExitFunc:
    On Error GoTo 0
    Set pVar = Nothing
    zfunStructureSubstitute = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecBuild
' 機  能：送信ﾒｯｾｰｼﾞを構築する
' 引  数：Long : ｵﾌﾟｼｮﾅﾙ 代替受け取りﾊﾝﾄﾞﾙ
' 戻り値：Long : 結果  0:正常  n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecBuild(Optional ByRef lngMHandle As Long = -1) As Long

    Dim lngLp       As Long
    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim lngErr      As Long
    Dim lngWorkMsg  As Long
    Dim blnAns      As Boolean
    Dim intLp       As Integer
    Dim intFp       As Integer
    Dim intTp       As Integer
    Dim intNest     As Integer
    Dim intLCount   As Integer
    Dim strLine     As String
    Dim strWorkDF   As String
    Dim pLine       As New StringListClass
    Dim pSubList    As New StringListClass
    
    
    lngRet = -1
    
    If Not mblnDefined Then
        ' 未定義
        lngRet = 1
        GoTo ExitFunc
    End If
    
    ' ｱｲﾃﾑ順序ﾘｽﾄとDF文字の破壊
    mstrDfString = ""
    Call mclsItemOrderList.Clear
    
    ' 評価ﾓｰﾄﾞを指定参照ﾓｰﾄﾞへ
    Call zsubEvaluateModeSet(True)
    
    #If (DEBUGSW <> 0) Then
        Call mclsRefCheck.Clear
    #End If
    
    lngWorkMsg = 0
    intNest = 0
    intFp = -1
    intTp = -1
    intLp = 0
    Do While intLp < FmclsStruct.Count
        
        pLine.CommaText = FmclsStruct.Strings(intLp)
        strLine = pLine.Strings(pLine.Count - 1)
        
        If Left(strLine, 1) = "L" And Right(strLine, 1) = "{" Then
            intNest = intNest + 1
            If intFp = -1 Then
                intFp = intLp
            End If
        
        ElseIf strLine = "}" Then
            intNest = intNest - 1
            If intNest < 0 Then
                ' ﾈｽﾃｨﾝｸﾞ構造不正
                lngRet = 11
                GoTo ExitFunc
            End If
            intTp = intLp
            
        End If
        
        intLp = intLp + 1
    Loop
    
    
    If intFp <> -1 Then
    
        ' Listの場合
        
        ' List内部解析用に複製
        intLp = intFp
        Do While intLp <= intTp
            Call pSubList.Add(FmclsStruct.Strings(intLp))
            intLp = intLp + 1
        Loop
        
        mlngNestStep = 1
        
        ' 先頭行 ('L.xxxx{')を判定
        pLine.CommaText = pSubList.Strings(0)
        strLine = Mid(pLine.Strings(1), 3, (Len(pLine.Strings(1)) - 3))
        
        intLCount = mclsOpal.CIntDef(strLine, -1)   ' 'L.nn{' という場合のnn評価
        If intLCount < 0 Then
            Call Err.Clear
            On Error Resume Next
            If Not (strLine Like MDEF_STR_PREFIX_DLIST) Then
                intLCount = zfunEvaluateVar(strLine)    ' 'L.変数{' という場合の変数評価
            Else
                intLCount = zfunEvaluateDList(strLine)  ' 'L.%ﾀﾞｲﾅﾐｯｸ変数%{' という場合の変数評価
            End If
            lngErr = Err.Number
            On Error GoTo 0
            If lngErr <> 0 Then
                ' ﾘｽﾄ数解釈不可
                lngRet = 12
                GoTo ExitFunc
            End If
        End If
        
        FmclsNestLevel.Numeric(mlngNestStep - 1) = intLCount
        
        Call pSubList.Delete(0)
        Call pSubList.Delete((pSubList.Count - 1))
        
        mstrDfString = mstrDfString & "L" & Trim(CStr(intLCount)) & ","
        
        strWorkDF = "L," & Trim(CStr(intLCount))
        
        Call mclsItemOrderList.Add(strWorkDF)
        
        If 0 < intLCount Then
            ' 'L.xxx{ ～ }'を評価
            '  → List構文の内側をzfunListOrderBuildへ渡して判定  (zfunListOrderBuild内でListを検出すると更にその内側を次のzfunListOrderBuildへ渡す)
            Call Err.Clear
            On Error Resume Next
            intLp = zfunListOrderBuild(pSubList)
            lngErr = Err.Number
            On Error GoTo 0
            If lngErr <> 0 Or intLp <> intLCount Then
                ' ﾘｽﾄ構造不正
                lngRet = 13
                GoTo ExitFunc
            End If
        Else
            ' 実際に受けたﾘｽﾄがL0の場合で、なおかつ定義ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝのL構造が変数指定の場合、
            ' 可変かつ実物がL0なのでﾌｫｰﾏｯﾄ構造ﾘｽﾄもそれに合わせてL0化する為、Clearﾒｿｯﾄﾞで消しておく
            Call pSubList.Clear
        End If
    Else
    
        ' 単純ｱｲﾃﾑの場合
        
        pLine.CommaText = FmclsStruct.Strings(0)
        strLine = pLine.Strings(pLine.Count - 1)
    
        If strLine = "NO" Or strLine = "H" Then
            ' ﾍｯﾀﾞｰｵﾝﾘｰは即OK
        
        Else
            If Not (strLine Like "<*>") Then
                ' ｱｲﾃﾑ表記不正
                lngRet = 14
                GoTo ExitFunc
            End If
            
            Call Err.Clear
            On Error Resume Next
            blnAns = zfunItemOrderBuild(Mid(strLine, 2, (Len(strLine) - 2)))      ' '<Item[xx]>'のうちの'Item[nn]'部分の評価
            lngErr = Err.Number
            On Error GoTo 0
            If lngErr <> 0 Or (Not blnAns) Then
                ' ｱｲﾃﾑ解釈不可
                lngRet = 15
                GoTo ExitFunc
            End If
        End If
        
    End If
    
    
    ' DF文字列の調整
    If Right(mstrDfString, 1) = "," Then
        mstrDfString = Left(mstrDfString, (Len(mstrDfString) - 1))
    End If
    
    
    ' DF定義して仮ﾊﾝﾄﾞﾙを取得
    lngAns = HmiCreateMessageByDF(mstrDfString, lngWorkMsg)
    If lngAns <> DEF_HMI_RESULT_SUCCESS Then
        ' DF文字列ﾋﾞﾙﾄﾞ不可
        lngRet = 21
        GoTo ExitFunc
    End If
    
    ' ﾒｯｾｰｼﾞﾊﾞｯﾌｧを初期化
    lngAns = HmiClearMessage(lngWorkMsg)
    If lngAns <> DEF_HMI_RESULT_SUCCESS Then
        ' ﾊﾞｯﾌｧ初期化失敗
        lngRet = 21
        GoTo ExitFunc
    End If
    
    ' ﾊﾝﾄﾞﾙ決定
    If lngMHandle < 0 Then
        FmlngMsgHandle = lngWorkMsg
    End If
    
    ' ﾍｯﾀﾞｰ登録
    lngAns = FmclsHead.HmiPut(lngWorkMsg)
    If lngAns <> 0 Then
        ' ﾍｯﾀﾞｰ設定不可
        lngAns = HmiDeleteMessage(lngWorkMsg)
        If DEF_HMI_RESULT_SUCCESS Then
            ' 仮ﾊﾝﾄﾞﾙの削除に失敗(他に特別処理が必要ならここに書く)
        End If
        If lngMHandle < 0 Then
            FmlngMsgHandle = 0
        End If
        lngRet = 22
        GoTo ExitFunc
    End If
    
    
    ' ｱｲﾃﾑｾｯﾄ
    lngAns = zfunStructureSubstitute(lngWorkMsg)
    If lngAns <> 0 Then
        ' ｱｲﾃﾑ設定不可
        lngAns = HmiDeleteMessage(lngWorkMsg)
        If DEF_HMI_RESULT_SUCCESS Then
            ' 仮ﾊﾝﾄﾞﾙの削除に失敗(他に特別処理が必要ならここに書く)
        End If
        If lngMHandle < 0 Then
            FmlngMsgHandle = 0
        End If
        lngRet = 23
        GoTo ExitFunc
    End If
    
    If 0 <= lngMHandle Then
        lngMHandle = lngWorkMsg
    End If
    
    lngRet = 0
    
    
ExitFunc:
    ExecBuild = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecAnalyze
' 機  能：受信ﾒｯｾｰｼﾞを分解する
' 引  数：Long : ﾒｯｾｰｼﾞﾋﾞﾙﾀﾞDLLのﾒｯｾｰｼﾞﾊﾝﾄﾞﾙ
' 戻り値：Long : 結果  0:正常  n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecAnalyze(ByVal lngMhndl As Long) As Long

    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim lngErr      As Long
    Dim lngItemType As Long
    Dim lngItemVL   As Long
    Dim lngItemVH   As Long
    Dim blnAns      As Boolean
    Dim intNest     As Integer
    Dim intFp       As Integer
    Dim intTp       As Integer
    Dim intLp       As Integer
    Dim intLCount   As Integer
    Dim strLine     As String
    Dim enmItemType As EN_HMI_SEMIITEM_TYPE
    Dim pLine       As New StringListClass
    Dim pSubList    As New StringListClass
    Dim pHead       As New StreamFunctionHead


    lngRet = -1
    
    If Not mblnDefined Then
        ' 未定義状態
        lngRet = 1
        GoTo ExitFunc
    End If
    
    If lngMhndl = 0 Then
        ' ﾒｯｾｰｼﾞ取得不可能なﾊﾝﾄﾞﾙ
        lngRet = -2
        GoTo ExitFunc
    End If
    
    If FmblnMedia Then
        Call pHead.SetHsmsMode
    Else
        Call pHead.SetSecsMode
    End If
    
    ' ﾒｯｾｰｼﾞﾍｯﾀﾞ取得
    lngAns = pHead.HmiGet(lngMhndl)
    If lngAns <> 0 Then
        ' 取得不可
        lngRet = -2
        GoTo ExitFunc
    End If
    
    ' ｽﾄﾘｰﾑ判定
    If FmclsHead.StreamNum <> pHead.StreamNum Then
        lngRet = -3  ' ｽﾄﾘｰﾑ不一致(S9F3の疑い)
        GoTo ExitFunc
    End If

    ' ﾌｧﾝｸｼｮﾝ判定
    If FmclsHead.FunctionNum <> pHead.FunctionNum Then
        lngRet = -4  ' ﾌｧﾝｸｼｮﾝ不一致(S9F5の疑い)
        GoTo ExitFunc
    End If

    ' 受け入れの為に各ﾃﾞｰﾀを初期化
    Call Me.Clear
    
    ' ﾍｯﾀﾞｰ情報を受け取り
    Call FmclsHead.Copy(pHead)
    
    ' ﾒｯｾｰｼﾞﾊﾝﾄﾞﾙを受け取り
    FmlngMsgHandle = lngMhndl
    
    ' 評価ﾓｰﾄﾞを指定参照ﾓｰﾄﾞへ
    Call zsubEvaluateModeSet(True)
    
    
    ' 構造解析
    mlngItemCount = 0
    mlngItemPosSrc = 0
    intNest = 0
    intFp = -1
    intTp = -1
    intLp = 0
    Do While intLp < FmclsStruct.Count

        pLine.CommaText = FmclsStruct.Strings(intLp)
        strLine = pLine.Strings(pLine.Count - 1)

        If Left(strLine, 1) = "L" And Right(strLine, 1) = "{" Then
            intNest = intNest + 1
            If intFp = -1 Then
                intFp = intLp
            End If

        ElseIf strLine = "}" Then
            intNest = intNest - 1
            If intNest < 0 Then
                ' ﾈｽﾃｨﾝｸﾞ構造不正
                lngRet = 11
                GoTo ExitFunc
            End If
            intTp = intLp

        End If

        intLp = intLp + 1
    Loop


    ' ｱｲﾃﾑ数を取得
    lngAns = HmiGetMessageItemCount(lngMhndl, mlngItemCount)
    If lngAns <> DEF_HMI_RESULT_SUCCESS Then
        ' ｱｲﾃﾑ数取得ｴﾗｰ
        lngRet = 12
        GoTo ExitFunc
    End If


    If intFp <> -1 Then

        If mlngItemCount < 1 Then
            ' ﾌｫｰﾏｯﾄｴﾗｰ (SF不一致もしくはS9F7の疑い)
            lngRet = 13
            GoTo ExitFunc
        End If

        ' ｱｲﾃﾑﾀｲﾌﾟ取得
        lngAns = HmiGetMessageItemType(lngMhndl, mlngItemPosSrc, lngItemType)
        If lngAns <> DEF_HMI_RESULT_SUCCESS Then
            ' ｱｲﾃﾑﾀｲﾌﾟ取得ｴﾗｰ (S9F7の疑い)
            lngRet = 14
            GoTo ExitFunc
        End If

        ' ｱｲﾃﾑﾀｲﾌﾟ変換
        enmItemType = pfunCnvHsmsItemCodeToType(lngItemType)
        If enmItemType = EN_HMI_SEMIITEM_TYPE.eHmi_Item_Void Then
            ' 不明なｱｲﾃﾑ (S9F7の疑い)
            lngRet = 15
            GoTo ExitFunc
        End If

        ' List確認
        If enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_List Then
            ' ﾌｫｰﾏｯﾄｴﾗｰ (SF不一致もしくはS9F7の疑い)
            lngRet = 16
            GoTo ExitFunc
        End If

        ' ﾘｽﾄ数取得
        lngAns = HmiGetMessageItemArrayCount(lngMhndl, mlngItemPosSrc, lngItemVL)
        If lngAns <> DEF_HMI_RESULT_SUCCESS Then
            ' ﾘｽﾄ数取得ｴﾗｰ (S9F7の疑い)
            lngRet = 17
            GoTo ExitFunc
        End If

        ' List内部解析用に複製
        intLp = intFp
        Do While intLp <= intTp
            Call pSubList.Add(FmclsStruct.Strings(intLp))
            intLp = intLp + 1
        Loop

        mlngNestStep = 1
        
        ' 先頭行 ('L.xxxx{')を判定
        pLine.CommaText = pSubList.Strings(0)
        strLine = Mid(pLine.Strings(1), 3, (Len(pLine.Strings(1)) - 3))

        intLCount = mclsOpal.CIntDef(strLine, -1)           ' 'L.nn{' という場合のnn評価
        If intLCount < 0 Then
            Call Err.Clear
            On Error Resume Next
            If Not (strLine Like MDEF_STR_PREFIX_DLIST) Then
                blnAns = zfunSubstituteVar(strLine, lngItemVL)      ' 'L.変数{' という場合の変数値を設定
            Else
                blnAns = zfunSubstituteDList(strLine, lngItemVL)    ' 'L.%ﾀﾞｲﾅﾐｯｸ変数%{' という場合の変数値を設定
            End If
            lngErr = Err.Number
            On Error GoTo 0
            If lngErr <> 0 Or (Not blnAns) Then
                ' ﾌｫｰﾏｯﾄｴﾗｰ (SF不一致もしくはS9F7の疑い)
                lngRet = 18
                GoTo ExitFunc
            End If
            intLCount = lngItemVL   ' 受信ﾃﾞｰﾀに可変長のﾘｽﾄ数を習う
        Else
            If intLCount <> lngItemVL Then
                ' ﾌｫｰﾏｯﾄｴﾗｰ (SF不一致もしくはS9F7の疑い)
                lngRet = 19
                GoTo ExitFunc
            End If
        End If

        FmclsNestLevel.Numeric(mlngNestStep - 1) = intLCount

        Call pSubList.Delete(0)
        Call pSubList.Delete((pSubList.Count - 1))

        mlngItemPosSrc = mlngItemPosSrc + 1

        If 0 < intLCount Then
            ' 'L.xxx{ ～ }'を分解
            '  → List構文の内側をzfunSubstituteListへ渡して判定  (zfunSubstituteList内でListを検出すると更にその内側を次のzfunSubstituteListへ渡す)
            Call Err.Clear
            On Error Resume Next
            intLp = zfunSubstituteList(lngMhndl, pSubList)
            lngErr = Err.Number
            On Error GoTo 0
            If lngErr <> 0 Or intLp <> intLCount Then
                ' ﾌｫｰﾏｯﾄｴﾗｰ (SF不一致もしくはS9F7の疑い)
                lngRet = 20
                GoTo ExitFunc
            End If
        Else
            ' 実際に受けたﾘｽﾄがL0の場合で、なおかつ定義ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝのL構造が変数指定の場合、
            ' 可変かつ実物がL0なのでﾌｫｰﾏｯﾄ構造ﾘｽﾄもそれに合わせてL0化する為、Clearﾒｿｯﾄﾞで消しておく
            Call pSubList.Clear
        End If
    Else

        ' 単純ｱｲﾃﾑの場合

        pLine.CommaText = FmclsStruct.Strings(0)
        strLine = pLine.Strings(pLine.Count - 1)

        If strLine = "NO" Or strLine = "H" Then
            If 0 < mlngItemCount Then
                ' ﾌｫｰﾏｯﾄｴﾗｰ (SF不一致もしくはS9F7の疑い)
                lngRet = 21
                GoTo ExitFunc
            Else
                ' ﾍｯﾀﾞｰｵﾝﾘｰはOK
                lngRet = 0
            End If
            GoTo ExitFunc
        
        Else
            If Not (strLine Like "<*>") Then
                ' ﾌｫｰﾏｯﾄｴﾗｰ (S9F7の疑い)
                lngRet = 22
                GoTo ExitFunc
            End If

            Call Err.Clear
            On Error Resume Next
            blnAns = zfunSubstituteItem(lngMhndl, Mid(strLine, 2, (Len(strLine) - 2)))     ' '<Item[xx]>'のうちの'Item[nn]'部分の評価
            lngErr = Err.Number
            On Error GoTo 0
            If lngErr <> 0 Or (Not blnAns) Then
                ' ﾌｫｰﾏｯﾄｴﾗｰ (SF不一致もしくはS9F7の疑い)
                lngRet = 23
                GoTo ExitFunc
            End If
        End If
        
    End If

    lngRet = 0

ExitFunc:
    ExecAnalyze = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Release
' 機  能：ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾃﾞｰﾀを開放する
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Release()

    mlngNestStep = 0
    mlngItemCount = 0
    mlngItemPosSrc = 0
    mstrDfString = ""
    
    Call mclsItemOrderList.Clear
    Call mclsNestCount.Clear

    Call FmclsItem.ReleaseByIndex(-1)
    Call FmclsVar.ReleaseByIndex(-1)
    Call FmclsDList.ReleaseByIndex(-1)
    Call FmclsStruct.Clear
    Call FmclsStructDisp.Clear
    Call FmclsNestLevel.Clear
    Call FmclsHead.Clear
    Call FmclsMsgText.Clear

    FmenmStatus = E_SFStatus.est_Void
    FmstrDefineName = ""
    FmblnMedia = False
    FmlngMsgHandle = 0
    FmlngLMode = 1     ''' FmlngLMode = 0         '''  ''' martin 20170531 system set to english
    FmlngErrNum = 0
    FmintErrLine = 0
    FmstrErrMsg = ""
    FmstrErrProc = ""

    mblnDefined = False
    
    #If (DEBUGSW <> 0) Then
        Call mclsRefCheck.Clear
    #End If
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ReplyTimer
' 出   力：ﾘﾌﾟﾗｲ監視ﾀｲﾏｰ
' ===========================================================================
Public Property Get ReplyTimer() As TimeScaleClass

    Set ReplyTimer = FmclsT3Timer
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Status
' 出   力：ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝの状態
' ===========================================================================
Public Property Get Status() As E_SFStatus

    Status = FmenmStatus
    
End Property

' ---------------------------------------------------------------------------
' 関数名：zsubEvaluateModeSet
' 機  能：評価ﾓｰﾄﾞを設定する
' 引  数：Boolean : ﾓｰﾄﾞ False:評価ﾓｰﾄﾞ True:参照ﾓｰﾄﾞ
' ---------------------------------------------------------------------------
Private Sub zsubEvaluateModeSet(ByVal blnMode As Boolean)

    ' ﾓｰﾄﾞ記憶
    mblnEvaluateMode = blnMode
    
    ' 参照回数管理を初期化
    Call mclsListOrderCount.ReleaseByIndex(-1)
    
    ' 参照増分回数を初期化
    Call mclsIncNumList.Clear
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubErrorRaise
' 機  能：ｴﾗｰ内部発報処理
' 引  数：Long    : ｴﾗｰ番号
'         String  : ｴﾗｰﾒｯｾｰｼﾞ和文
'         String  : ｴﾗｰﾒｯｾｰｼﾞ英文
'         String  : ｴﾗｰ機能名
' ---------------------------------------------------------------------------
Private Sub zsubErrorRaise(ByVal lngErr As Long, _
                           ByVal strErrJ As String, _
                           ByVal strErrE As String, _
                           ByVal strFunc As String, _
                           Optional ByVal intLine As Integer = 0)

    FmlngErrNum = lngErr
    If FmlngLMode = 0 Then
        FmstrErrMsg = Trim(strErrJ)
    Else
        FmstrErrMsg = Trim(strErrE)
    End If
    FmstrErrProc = FmstrDefineName & "." & Trim(strFunc)
    FmintErrLine = intLine
    
    Call Err.Raise(FmlngErrNum, FmstrErrProc, FmstrErrMsg)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Clear
' 機  能：ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾃﾞｰﾀを初期化する
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Clear()

    Dim lngLp   As Long
    
    
    mlngNestStep = 0
    mlngItemCount = 0
    mlngItemPosSrc = 0
    mstrDfString = ""
    
    Call zsubEvaluateModeSet(False)
    Call mclsItemOrderList.Clear
    Call mclsNestCount.Clear

    Call FmclsItem.Clear
    Call FmclsVar.Clear
    Call FmclsDList.Clear
    Call FmclsMsgText.Clear
    
    lngLp = 0
    Do While (lngLp < FmclsNestLevel.Count)
        FmclsNestLevel.Numeric(lngLp) = 0
        Call mclsNestCount.Add(0)
        lngLp = lngLp + 1
    Loop

    If mblnDefined Then
        FmenmStatus = E_SFStatus.est_Ready
    Else
        FmenmStatus = E_SFStatus.est_Void
    End If
    
    FmlngMsgHandle = 0
    FmlngErrNum = 0
    FmintErrLine = 0
    FmstrErrMsg = ""
    FmstrErrProc = ""
    
    #If (DEBUGSW <> 0) Then
        Call mclsRefCheck.Clear
    #End If
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Name
' 出   力：定義名
' ===========================================================================
Public Property Get Name() As String

    Name = FmstrDefineName

End Property

' ---------------------------------------------------------------------------
' 関数名：zfunListOrderBuild
' 機  能：ﾘｽﾄ構造の評価
' 引  数：StringListClass : 構造文字ﾘｽﾄ(行番号付き)
' 戻り値：Integer : 実際のﾘｽﾄ項目数
' 備　考：本評価では、List構造の'L.xxx{'～'}'の範囲を評価して内側の項目数を返す
'         すなわち、
'           L.2 {           ← この行から この行までの内側の項目数(この例では2)を返す
'             1.<ItemA>                  |
'             2.<ItemB>                  |
'           }               ←-----------+
'
'         また、以下のような可変構造の場合
'           L.VarName {     ← この行から この行までの内側の項目数を変数VarNameの値を基準に計数する
'             *.<Item[n]>                |
'           }               ←-----------+
' ---------------------------------------------------------------------------
Private Function zfunListOrderBuild(pSrcList As StringListClass) As Integer

    Dim lngErr      As Long
    Dim intRet      As Integer
    Dim intLp       As Integer
    Dim intCt       As Integer
    Dim intNest     As Integer
    Dim intFp       As Integer
    Dim intTp       As Integer
    Dim intLCount   As Integer
    Dim strLine     As String
    Dim strWorkDF   As String
    Dim blnAstrsk   As Boolean
    Dim blnAns      As Boolean
    Dim blnLVFlag   As Boolean
    Dim pLine       As New StringListClass
    Dim pSubList    As New StringListClass
    
    
    intRet = -1
    
    If pSrcList.Count < 1 Then
        ' L.0 { ～ }
        Call mclsItemOrderList.Add("L,0")
        intRet = 0
        GoTo ExitFunc
    End If
    
    ' List構造の内側を判定
    mclsNestCount.Numeric(mlngNestStep - 1) = 1
    blnAstrsk = False
    intNest = 0
    intFp = -1
    intTp = -1
    intLp = 0
    Do While intLp < pSrcList.Count
        
        intRet = (intLp + 1)
        
        ' 評価対象行を取り出して評価
        pLine.CommaText = pSrcList.Strings(intLp)
        strLine = pLine.Strings((pLine.Count - 1))
        
        If Left(strLine, 1) = "L" And Right(strLine, 1) = "{" Then
            intNest = intNest + 1
            If intFp = -1 Then
                intFp = intLp
            End If
        
        ElseIf strLine = "}" Then
            intNest = intNest - 1
            If intNest < 0 Then
                intRet = -1
                GoTo ExitFunc
            End If
            intTp = intLp
        End If
        
        
        ' 'L.xxx{～}'ﾈｽﾃｨﾝｸﾞ外にあるときの判定
        If intNest = 0 Then
        
            If intFp <> -1 Then
            
                If intTp <= intFp Then
                    ' List構造の構成ｴﾗｰ ('L.xxx{'より'}'が前方？)
                    intRet = -1
                    GoTo ExitFunc
                End If
                
                ' 項目番号の判定  ( 'x,L.nnn{'の'x'部を判定 )
                pLine.CommaText = pSrcList.Strings(intFp)
                strLine = pLine.Strings(1)
                If strLine <> "*" Then
                    ' '*'以外の場合、項目ｶｳﾝﾄと当該番号が一致しているか判定
                    If mclsOpal.CIntDef(strLine) <> mclsNestCount.Numeric(mlngNestStep - 1) Then
                        ' List構造の構成ｴﾗｰ
                        intRet = -1
                        GoTo ExitFunc
                    End If
                Else
                    blnAstrsk = True
                End If
                    
                ' List内部解析用に複製
                Call pSubList.Clear
                intCt = intFp
                Do While intCt <= intTp
                    Call pSubList.Add(pSrcList.Strings(intCt))
                    intCt = intCt + 1
                Loop
                
                ' 再帰的Listﾚﾍﾞﾙの判定  (最初にｽﾄﾗｸﾁｬ調査した際の最大ﾈｽﾃｨﾝｸﾞﾚﾍﾞﾙ以下か判定)
                If mlngNestStep < FmclsNestLevel.Count Then
                    mlngNestStep = mlngNestStep + 1
                
                    ' 先頭行 ('L.xxxx{')を判定
                    pLine.CommaText = pSubList.Strings(0)
                    strLine = Mid(pLine.Strings(2), 3, (Len(pLine.Strings(2)) - 3))
                    
                    intLCount = mclsOpal.CIntDef(strLine, -1)   ' 'L.nn{' という場合のnn評価
                    If intLCount < 0 Then
                        Call Err.Clear
                        On Error Resume Next
                        If Not (strLine Like MDEF_STR_PREFIX_DLIST) Then
                            intLCount = zfunEvaluateVar(strLine)    ' 'L.変数{' という場合の変数評価
                        Else
                            intLCount = zfunEvaluateDList(strLine)  ' 'L.%ﾀﾞｲﾅﾐｯｸﾘｽﾄ%{'  という場合の変数評価
                        End If
                        lngErr = Err.Number
                        On Error GoTo 0
                        If lngErr <> 0 Then
                            ' 'L.nn{' でも 'L.変数{' でもない
                            intRet = -1
                            GoTo ExitFunc
                        End If
                    End If
                
                    FmclsNestLevel.Numeric(mlngNestStep - 1) = intLCount
                
                    Call pSubList.Delete(0)
                    Call pSubList.Delete((pSubList.Count - 1))
                
                    mstrDfString = mstrDfString & "L" & Trim(CStr(intLCount)) & ","
                    
                    strWorkDF = "L," & Trim(CStr(intLCount))
                    
                    Call mclsItemOrderList.Add(strWorkDF)
                                    
                    If 0 < intLCount Then
                        ' 'L.xxx{ ～ }'を評価
                        '  → List構文の内側をzfunListOrderBuildへ渡して判定  (zfunListOrderBuild内でListを検出すると更にその内側を次のzfunListOrderBuildへ渡す)
                        Call Err.Clear
                        On Error Resume Next
                        intCt = zfunListOrderBuild(pSubList)
                        lngErr = Err.Number
                        On Error GoTo 0
                        If lngErr <> 0 Or intCt <> intLCount Then
                            intRet = -1
                            GoTo ExitFunc
                        End If
                    Else
                        ' 実際に受けたﾘｽﾄがL0の場合で、なおかつ定義ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝのL構造が変数指定の場合、
                        ' 可変かつ実物がL0なのでﾌｫｰﾏｯﾄ構造ﾘｽﾄもそれに合わせてL0化する為、Clearﾒｿｯﾄﾞで消しておく
                        Call pSubList.Clear
                    End If
                    
                    mlngNestStep = mlngNestStep - 1
                    
                Else
                    ' List構造の構成ｴﾗｰ  (最初にｽﾄﾗｸﾁｬ調査した際の最大ﾈｽﾃｨﾝｸﾞﾚﾍﾞﾙを超えている)
                    ' → 動的にｽﾄﾗｸﾁｬﾃﾞｰﾀを操作しない限り、この結果にはならない
                    intRet = -1
                    GoTo ExitFunc
                End If
            
                ' 'x,L.xxx{ ～ }'の'x'が'*'以外の場合
                If Not blnAstrsk Then
                    intFp = -1          ' 繰り返す必要無いのでList範囲の記憶を消す
                    intTp = -1
                End If
            
            Else
            
                ' 項目番号の判定  ( 'x,<Item>'の'x'部を判定 )
                pLine.CommaText = pSrcList.Strings(intLp)
                strLine = pLine.Strings(1)
                If strLine <> "*" Then
                    ' '*'以外の場合、項目ｶｳﾝﾄと当該番号が一致しているか判定
                    If mclsOpal.CIntDef(strLine) <> mclsNestCount.Numeric(mlngNestStep - 1) Then
                        ' List構造の構成ｴﾗｰ
                        intRet = -1
                        GoTo ExitFunc
                    End If
                Else
                    blnAstrsk = True
                End If
                    
                strLine = pLine.Strings(pLine.Count - 1)
            
                If Not (strLine Like "<*>") Then
                    intRet = -1
                    GoTo ExitFunc
                End If
                
                Call Err.Clear
                On Error Resume Next
                blnAns = zfunItemOrderBuild(Mid(strLine, 2, (Len(strLine) - 2)))   ' '<Item[xx]>'のうちの'Item[nn]'部分の評価
                lngErr = Err.Number
                On Error GoTo 0
                If lngErr <> 0 Or (Not blnAns) Then
                    ' 評価できないｱｲﾃﾑ (未定義、配列範囲外、ｼﾝﾀｯｸｽ表現不正など)
                    intRet = -1
                    GoTo ExitFunc
                End If
                
            End If
        
            ' 項目数未満ならば項目ｶｳﾝﾄを加算して次の行を評価する
            If mclsNestCount.Numeric(mlngNestStep - 1) < FmclsNestLevel.Numeric(mlngNestStep - 1) Then
                mclsNestCount.Numeric(mlngNestStep - 1) = mclsNestCount.Numeric(mlngNestStep - 1) + 1
            Else
                Exit Do     ' 項目数に達したという事は、今ﾚﾍﾞﾙのﾈｽﾃｨﾝｸﾞは展開終了とする
            End If
            
        End If
        
        
        ' 1ﾚﾍﾞﾙ全体の評価後の判定
        
        ' 'x,項目'の'x'が'*'以外の場合
        If Not blnAstrsk Then
            intLp = intLp + 1       ' 次評価対象を次の行へ
        Else
            ' '*'記憶を消し、繰り返す為に繰返範囲記憶の先頭行をintLpへｾｯﾄして次評価対象を繰返範囲の先頭行へ
            blnAstrsk = False
            If intFp <> -1 Then
                intLp = intFp
                intFp = -1
                intTp = -1
            End If
        End If
    Loop
    
    ' 評価範囲内の全ての展開が終了した時点で、評価対称位置が最終行に達したか判定
    If (intLp + 1) <> pSrcList.Count Then
        If (intLp + 1) < pSrcList.Count Then
            intRet = (pSrcList.Count - 1)
        Else
            intRet = (intLp + 1)
        End If
        GoTo ExitFunc
    End If
    
    intRet = mclsNestCount.Numeric(mlngNestStep - 1)
    
ExitFunc:
    zfunListOrderBuild = intRet
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunConvertMsgText
' 機  能：ﾒｯｾｰｼﾞﾃﾞｰﾀをﾃｷｽﾄへ変換する
' 引  数：StringListClass : ﾃｷｽﾄ格納ﾘｽﾄ
' 戻り値：Long : 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunConvertMsgText(ByRef pList As StringListClass) As Long

    Const mdef_LineLen  As Long = 1024
    
    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim intNG   As Integer
    Dim strLine As String
    Dim strMsg  As String
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    
    ' 事前確認
    If FmlngMsgHandle = 0 Then
        ' 有効な状態のﾒｯｾｰｼﾞではない
        lngRet = -2
        GoTo ExitFunc
    End If
    
    If (pList Is Nothing) Then
        ' 無効ﾘｽﾄｸﾗｽ
        lngRet = -3
        GoTo ExitFunc
    End If
    Call pList.Clear
    
    ' ﾍｯﾀﾞﾓｰﾄﾞ反映
    If FmblnMedia Then
        ' HSMS
        lngAns = HmiStructSetParam(DEF_HMI_PARAM_MSG_MODE, "0")
    Else
        ' SECS
        lngAns = HmiStructSetParam(DEF_HMI_PARAM_MSG_MODE, "1")
    End If
    If lngAns <> DEF_HMI_RESULT_SUCCESS Then
        ' HmiStructSetParam関数ｴﾗｰ
        lngRet = -4
        GoTo ExitFunc
    End If
    
    ' 一発変換
    lngAns = HmiStructTextMake(FmlngMsgHandle)
    If lngAns <> DEF_HMI_RESULT_SUCCESS Then
        ' HmiStructTextMake関数ｴﾗｰ
        lngRet = -5
        GoTo ExitFunc
    End If
    
    ' 順次取り出し
    intNG = 0
    strLine = Space(mdef_LineLen)
    Do
        lngAns = HmiStructTextReadLine(FmlngMsgHandle, strLine, mdef_LineLen)
        If lngAns <> DEF_HMI_RESULT_SUCCESS Then
            ' HmiStructTextReadLine関数ｴﾗｰ
            lngRet = -6
            GoTo ExitFunc
        End If
        
        ' 行継続判定
        If 0 < InStr(1, strLine, Chr(0), vbTextCompare) Then
            strMsg = Left(strLine, InStr(1, strLine, Chr(0), vbTextCompare) - 1)
        Else
            strMsg = strLine
        End If
        If strMsg = "" Then
            Exit Do ' 最終行検出
        Else
            Call pList.Add(strMsg)
        End If
        
        If &H7FFF <= intNG Then
            ' HmiStructTextReadLine例外(終端位置検出失敗)
            lngRet = -7
            GoTo ExitFunc
        End If
        
        intNG = intNG + 1
    Loop
        
    ' ﾍｯﾀﾞ変換
    strLine = zfunCnvTextLogHead(pList.Strings(0))
    pList.Strings(0) = strLine
    
    lngRet = 0
    
    
ExitFunc:
    On Error GoTo 0
    zfunConvertMsgText = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunItemOrderBuild
' 機  能：ｱｲﾃﾑ代入式の評価
' 引  数：String : ｱｲﾃﾑ参照式
' 戻り値：Boolean : 結果
' ---------------------------------------------------------------------------
Private Function zfunItemOrderBuild(strItem As String) As Boolean

    Dim blnRet      As Boolean
    Dim lngErr      As Long
    Dim lngAns      As Long
    Dim lngIndex    As Long
    Dim intLp       As Integer
    Dim intFp       As Integer
    Dim intTp       As Integer
    Dim intNest     As Integer
    Dim strName     As String
    Dim strWork     As String
    Dim strSub      As String
    Dim strCh       As String
    Dim strDF       As String
    Dim pITEM       As ItemUnit
    Dim enmItemMode As E_ItemMode
    
    
    blnRet = False
    
    strWork = Trim(Replace(strItem, " ", "", , , vbTextCompare))
    strSub = ""
    
    intFp = 0
    intTp = 0
    intNest = 0
    intLp = 1
    
    Do While intLp <= Len(strWork)
    
        strCh = Mid(strWork, intLp, 1)
        
        If strCh = "[" Then
            intNest = intNest + 1
            If intFp = 0 Then
                intFp = intLp
            End If
                
        ElseIf strCh = "]" Then
            intNest = intNest - 1
            intTp = intLp
            If intNest < 0 Then
                GoTo ExitFunc   ' []の数が合わない
            End If
        End If
        
        intLp = intLp + 1
    Loop
    
    If intNest <> 0 Then
        GoTo ExitFunc   ' []の数が合わない
    End If
        
    If intFp <> 0 Then
        ' 配列
        If (intTp - 1) <= intFp Then
            GoTo ExitFunc   ' []の関係が合わない
        End If
        
        strName = Left(strWork, (intFp - 1))
        strSub = Mid(strWork, (intFp + 1), ((intTp - intFp) - 1))
        
        ' 配列式を評価
        lngErr = 0
        Call Err.Clear
        On Error Resume Next
        lngIndex = CLng(zfunEvaluateExp(strSub))
        lngErr = Err.Number
        On Error GoTo 0
        If lngErr <> 0 Then
            GoTo ExitFunc
        End If
    Else
        strName = strWork
        lngIndex = 0
    End If
    
        
    ' ｱｲﾃﾑﾀｲﾌﾟ参照
    lngErr = 0
    Call Err.Clear
    On Error Resume Next
    Set pITEM = FmclsItem.UnitByName(strName)
    lngErr = Err.Number
    On Error GoTo 0
    If lngErr <> 0 Then
        GoTo ExitFunc   ' ｱｲﾃﾑ参照不可
    End If
    If (pITEM Is Nothing) Then
        GoTo ExitFunc   ' ｱｲﾃﾑ参照不可
    End If
        
    enmItemMode = pITEM.ItemMode
    
    strDF = FmclsItem.ModeToStr(enmItemMode)
    
    If pITEM.IsString Then
       
        ' 文字型の場合
        If Not pITEM.LengthZero Then
            mstrDfString = mstrDfString & strDF & "." & Trim(CStr(pITEM.length)) & ","
        Else
            mstrDfString = mstrDfString & strDF & ".0,"
        End If
        
        strName = "S," & pITEM.Name & ",[" & Trim(CStr(lngIndex)) & "]"
        Call mclsItemOrderList.Add(strName)
        
    Else
    
        ' 数値型(Floatも含む)の場合
        
        If intFp <> 0 Then
            ' 配列の一部表現
            
            If IsEmpty(pITEM.Value(lngIndex)) Then
                mstrDfString = mstrDfString & strDF & ".0,"
            Else
                If Not pITEM.LengthZero Then
                    mstrDfString = mstrDfString & strDF & ".1,"
                Else
                    mstrDfString = mstrDfString & strDF & ".0,"
                End If
            End If
            
            strName = "N," & pITEM.Name & ",[" & Trim(CStr(lngIndex)) & "]"
        Else
            ' 配列全指定(或いは配列でないｱｲﾃﾑ)
            
            If Not pITEM.LengthZero Then
                If 1 < pITEM.Count Then
                    ' 配列ｱｲﾃﾑ
                    mstrDfString = mstrDfString & strDF & "." & Trim(CStr(pITEM.Count)) & ","
                    strName = "A," & pITEM.Name
                Else
                    ' 単純ｱｲﾃﾑ
                    mstrDfString = mstrDfString & strDF & ".1,"
                    strName = "N," & pITEM.Name & ",[" & Trim(CStr(lngIndex)) & "]"
                End If
            Else
                mstrDfString = mstrDfString & strDF & ".0,"
                strName = "N," & pITEM.Name & ",[0]"
            End If
        End If
            
        If pITEM.IsFloat Then
            strName = "F," & strName
        Else
            strName = "V," & strName
        End If
        
        Call mclsItemOrderList.Add(strName)
        
    End If
    
    blnRet = True
    
ExitFunc:
    Set pITEM = Nothing
    zfunItemOrderBuild = blnRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：NameSF
' 引   数：数字部分の桁数ｵﾌﾟｼｮﾝ
' 出   力：ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝの呼び名("SxxFxx"形式)
' ===========================================================================
Public Property Get NameSF(Optional ByVal intSDegit As Integer = 2, Optional ByVal intFDegit As Integer = 2) As String

    Dim strSNum As String
    Dim strFNum As String
    
    
    strSNum = String(intSDegit, "0")
    strFNum = String(intFDegit, "0")
    
    NameSF = "S" & Format(FmclsHead.StreamNum, strSNum) & _
             "F" & Format(FmclsHead.FunctionNum, strFNum)

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ListStruct
' 出   力：内部ｽﾄﾗｸﾁｬﾘｽﾄｸﾗｽへの参照
' ===========================================================================
Public Property Get ListStruct() As StringListClass

    Set ListStruct = FmclsStruct
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ListDisp
' 出   力：表示用ｽﾄﾗｸﾁｬﾘｽﾄｸﾗｽへの参照
' ===========================================================================
Public Property Get ListDisp() As StringListClass

    Set ListDisp = FmclsStructDisp
    
End Property

' ---------------------------------------------------------------------------
' 関数名：zfunEvaluateVar
' 機  能：変数参照式の評価
' 引  数：String : 変数参照式
' 戻り値：Variant : 変数値
' ---------------------------------------------------------------------------
Private Function zfunEvaluateVar(strVar As String) As Variant

    Dim vntRet      As Variant
    Dim lngErr      As Long
    Dim strWork     As String
    
    
    strWork = Trim(Replace(strVar, " ", "", , , vbTextCompare))
    
    If 0 < InStr(1, strWork, "[") Or 0 < InStr(1, strWork, "]") Then
        ' '[' または ']' あり(ｽﾄﾗｸﾁｬﾘｽﾄ内の変数表記に配列指定は矛盾している)
        Call zsubErrorRaise(E_SFResult.esr_VarPart, _
                            "Array is included in the variable.", _
                            "Array is included in the variable.", _
                            "zfunEvaluateVar")
        Exit Function
    End If
    
    ' 変数評価
    lngErr = 0
    Call Err.Clear
    On Error Resume Next
    vntRet = FmclsVar.UnitByName(strWork).Value
    lngErr = Err.Number
    On Error GoTo 0
    If lngErr <> 0 Then
        Call zsubErrorRaise(FmclsVar.ErrNum, _
                            FmclsVar.ErrMsg, _
                            FmclsVar.ErrMsg, _
                            "zfunEvaluateVar")
        Exit Function
    End If
    
    zfunEvaluateVar = vntRet
    
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunSubstituteDList
' 機  能：動的ﾘｽﾄ代入式の実施
' 引  数：String : 動的ﾘｽﾄ参照式
'         Long   : 代入値
' 戻り値：Boolean : 結果
' ---------------------------------------------------------------------------
Private Function zfunSubstituteDList(ByVal strDList As String, ByVal lngValue As Long) As Boolean

    Dim blnRet      As Boolean
    Dim lngAns      As Long
    Dim lngSrc      As Long
    Dim lngErr      As Long
    Dim strWork     As String


    blnRet = False

    If Not mblnEvaluateMode Then
        ' 評価ﾓｰﾄﾞではできない(使用方法の誤り)
        GoTo ExitFunc
    End If
    
    strWork = Trim(Replace(strDList, " ", "", , , vbTextCompare))
    strWork = Replace(strWork, Left(MDEF_STR_PREFIX_DLIST, 1), "", , , vbTextCompare)
    strWork = Replace(strWork, Right(MDEF_STR_PREFIX_DLIST, 2), "", , , vbTextCompare)

    If 0 < InStr(1, strWork, "[") Or 0 < InStr(1, strWork, "]") Then
        ' '[' または ']' あり(ｽﾄﾗｸﾁｬﾘｽﾄ内の動的ﾘｽﾄ表記に配列指定は矛盾している)
        GoTo ExitFunc
    End If

    ' 動的ﾘｽﾄ変数の存在有無を判定
    Call Err.Clear
    On Error Resume Next
    lngAns = FmclsDList.ListStep(strWork)
    lngErr = Err.Number
    On Error GoTo 0
    If lngErr <> 0 Then
        ' ない(もしくは破壊されている)
        GoTo ExitFunc
    End If
    lngSrc = lngAns

    ' 参照回数管理へ加算
    Call Err.Clear
    On Error Resume Next
    Call mclsListOrderCount.Append(strWork)
    lngErr = Err.Number
    On Error GoTo 0
    If lngErr <> 0 Then
        ' 失敗
        GoTo ExitFunc
    End If

    ' 参照回数を判定
    Call Err.Clear
    On Error Resume Next
    lngAns = mclsListOrderCount.ListStep(strWork)
    lngErr = Err.Number
    On Error GoTo 0
    If lngErr <> 0 Then
        ' 失敗
        GoTo ExitFunc
    End If

    ' 参照回数の動的追加
    If lngSrc < lngAns Then
        Call Err.Clear
        On Error Resume Next
        FmclsDList.ListStep(strWork) = lngAns
        lngErr = Err.Number
        On Error GoTo 0
        If lngErr <> 0 Then
            ' 失敗
            GoTo ExitFunc
        End If
    End If

    ' 実際のﾘｽﾄ数へ代入
    Call Err.Clear
    On Error Resume Next
    FmclsDList.ListVal(strWork, (lngAns - 1)) = lngValue
    lngErr = Err.Number
    On Error GoTo 0
    If lngErr <> 0 Then
        ' 失敗
        GoTo ExitFunc
    End If

    blnRet = True

ExitFunc:
    zfunSubstituteDList = blnRet
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunSubstituteItem
' 機  能：ｱｲﾃﾑ代入式の評価
' 引  数：Long   : ﾒｯｾｰｼﾞﾋﾞﾙﾀﾞDLLのﾒｯｾｰｼﾞﾊﾝﾄﾞﾙ
'         String : ｱｲﾃﾑ参照式
' 戻り値：Boolean : 結果
' ---------------------------------------------------------------------------
Private Function zfunSubstituteItem(ByVal lngMhndl As Long, ByVal strItem As String) As Boolean

    Dim blnRet      As Boolean
    Dim lngErr      As Long
    Dim lngVal      As Long
    Dim lngAns      As Long
    Dim lngPos      As Long
    Dim lngLp       As Long
    Dim lngItemType As Long
    Dim lngItemSize As Long
    Dim lngItemVL   As Long
    Dim lngItemVH   As Long
    Dim dblValue    As Double
    Dim intLp       As Integer
    Dim intFp       As Integer
    Dim intTp       As Integer
    Dim intNest     As Integer
    Dim strWork     As String
    Dim strCh       As String
    Dim strName     As String
    Dim strSub      As String
    Dim strItemVal  As String
    Dim pUnit       As ItemUnit
    Dim enmItemType As EN_HMI_SEMIITEM_TYPE
    Dim enmVarMode  As E_ItemMode


    blnRet = False

    If Not mblnEvaluateMode Then
        ' 評価ﾓｰﾄﾞではできない(使用方法の誤り)
        GoTo ExitFunc
    End If
    
    strWork = Trim(Replace(strItem, " ", "", , , vbTextCompare))
    strSub = ""

    intFp = 0
    intTp = 0
    intNest = 0
    intLp = 1
    Do While intLp <= Len(strWork)

        strCh = Mid(strWork, intLp, 1)

        If strCh = "[" Then
            intNest = intNest + 1
            If intFp = 0 Then
                intFp = intLp
            End If

        ElseIf strCh = "]" Then
            intNest = intNest - 1
            intTp = intLp
            If intNest < 0 Then
                GoTo ExitFunc   ' []の数が合わない
            End If
        End If

        intLp = intLp + 1
    Loop

    If intNest <> 0 Then
        GoTo ExitFunc   ' []の数が合わない
    End If

    If intFp <> 0 Then
        ' 配列
        If (intTp - 1) <= intFp Then
            GoTo ExitFunc   ' []の関係が合わない
        End If

        strName = Left(strWork, (intFp - 1))
        strSub = Mid(strWork, (intFp + 1), ((intTp - intFp) - 1))

        ' 配列式を評価
        lngErr = 0
        Call Err.Clear
        On Error Resume Next
        lngVal = CLng(zfunEvaluateExp(strSub))
        lngErr = Err.Number
        On Error GoTo 0
        If lngErr <> 0 Then
            GoTo ExitFunc
        End If
    Else
        strName = strWork
        lngVal = 0
    End If

    ' ｱｲﾃﾑ存在参照
    lngErr = 0
    Call Err.Clear
    On Error Resume Next
    Set pUnit = FmclsItem.UnitByName(strName)
    lngErr = Err.Number
    On Error GoTo 0
    If lngErr <> 0 Then
        GoTo ExitFunc   ' ｱｲﾃﾑ参照不可
    End If
    If (pUnit Is Nothing) Then
        GoTo ExitFunc   ' ｱｲﾃﾑ参照不可
    End If
    
    ' ｱｲﾃﾑﾀｲﾌﾟ取得
    lngAns = HmiGetMessageItemType(lngMhndl, mlngItemPosSrc, lngItemType)
    If lngAns <> DEF_HMI_RESULT_SUCCESS Then
        GoTo ExitFunc   ' ｱｲﾃﾑ数取得ｴﾗｰ
    End If

    ' ｱｲﾃﾑﾀｲﾌﾟ変換
    enmItemType = pfunCnvHsmsItemCodeToType(lngItemType)
    If enmItemType = EN_HMI_SEMIITEM_TYPE.eHmi_Item_Void Then
        GoTo ExitFunc   ' 不明なｱｲﾃﾑ
    End If
    
    enmVarMode = pUnit.ItemMode
    If (enmVarMode = E_ItemMode.eim_F10_Binary And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_Binary) Or _
       (enmVarMode = E_ItemMode.eim_F11_Bool And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_Bool) Or _
       (enmVarMode = E_ItemMode.eim_F20_Ascii And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_Ascii) Or _
       (enmVarMode = E_ItemMode.eim_F21_Jis And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_Jis) Or _
       (enmVarMode = E_ItemMode.eim_F22_Char And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_Char) Or _
       (enmVarMode = E_ItemMode.eim_F30_SInt8 And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_SInt8) Or _
       (enmVarMode = E_ItemMode.eim_F31_SInt1 And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_SInt1) Or _
       (enmVarMode = E_ItemMode.eim_F32_SInt2 And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_SInt2) Or _
       (enmVarMode = E_ItemMode.eim_F34_SInt4 And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_SInt4) Or _
       (enmVarMode = E_ItemMode.eim_F44_Float4 And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_Float4) Or _
       (enmVarMode = E_ItemMode.eim_F40_Float8 And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_Float8) Or _
       (enmVarMode = E_ItemMode.eim_F50_USInt8 And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_USInt8) Or _
       (enmVarMode = E_ItemMode.eim_F51_USInt1 And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_USInt1) Or _
       (enmVarMode = E_ItemMode.eim_F52_USInt2 And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_USInt2) Or _
       (enmVarMode = E_ItemMode.eim_F54_USInt4 And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_USInt4) Then
        GoTo ExitFunc   ' ﾌｫｰﾏｯﾄｴﾗｰ
    End If

    ' ﾘｽﾄ型の場合
    If enmItemType = EN_HMI_SEMIITEM_TYPE.eHmi_Item_List Then
        GoTo ExitFunc   ' ﾘｽﾄ型がここに来てはならない
        ' 注釈:自身のｽﾄﾗｸﾁｬはｱｲﾃﾑを指しているのに受信したﾃﾞｰﾀがﾘｽﾄを表している場合に該当(すなわちS9F7扱いである)
    End If

    
    ' ｱｲﾃﾑｻｲｽﾞ取得
    lngAns = HmiGetMessageItemArrayCount(lngMhndl, mlngItemPosSrc, lngItemSize)
    If lngAns <> DEF_HMI_RESULT_SUCCESS Then
        GoTo ExitFunc   ' ｱｲﾃﾑ長取得ｴﾗｰ
    End If

    If 0 < lngItemSize Then
        ' ｻｲｽﾞが1以上の通常ｱｲﾃﾑ
        pUnit.LengthZero = False
        
        ' ｱｲﾃﾑﾀｲﾌﾟ別の処理
        If enmItemType = EN_HMI_SEMIITEM_TYPE.eHmi_Item_Ascii Or _
           enmItemType = EN_HMI_SEMIITEM_TYPE.eHmi_Item_Char Or _
           enmItemType = EN_HMI_SEMIITEM_TYPE.eHmi_Item_Jis Then
    
            ' 文字型の場合
    
            ' ｱｲﾃﾑ長判定
            ' fix_op 文字長さの不一致判定の条件を変えるにはここを改造
            '        (現状は、受信したﾃﾞｰﾀがｱｲﾃﾑに収まりきらない場合のみNGとしている)
            If pUnit.length < lngItemSize Then      'If pUnit.length <> lngItemSize Then
                GoTo ExitFunc   ' ﾌｫｰﾏｯﾄ不一致
            End If

            ' ｱｲﾃﾑﾃﾞｰﾀ取得
            strItemVal = Space(lngItemSize)
            lngAns = HmiGetMessageItemString(lngMhndl, mlngItemPosSrc, strItemVal, lngItemSize)
            If lngAns <> DEF_HMI_RESULT_SUCCESS Then
                GoTo ExitFunc   ' ｱｲﾃﾑﾃﾞｰﾀ取得ｴﾗｰ
            End If

            lngPos = InStr(1, strItemVal, Chr(0), vbTextCompare)
            If 0 < lngPos Then
                strItemVal = Left(strItemVal, lngPos - 1)
            End If

            ' ｱｲﾃﾑﾃﾞｰﾀ格納
            Call Err.Clear
            On Error Resume Next
            If pUnit.DynamicMode Then
                ' 可変長ﾓｰﾄﾞの場合
                If pUnit.Count <= lngVal Then
                    Call pUnit.Resize(lngVal + 1)
                End If
            End If
            pUnit.Value(lngVal) = strItemVal
            lngErr = Err.Number
            On Error GoTo 0
            If lngErr <> 0 Then
                GoTo ExitFunc   ' 代入ｴﾗｰ(配列範囲外など)
            End If
        Else

            ' 数値型(Floatも含む)の場合
    
            enmVarMode = pUnit.ItemMode
            If (enmVarMode = E_ItemMode.eim_F10_Binary And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_Binary) Or _
               (enmVarMode = E_ItemMode.eim_F11_Bool And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_Bool) Or _
               (enmVarMode = E_ItemMode.eim_F30_SInt8 And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_SInt8) Or _
               (enmVarMode = E_ItemMode.eim_F31_SInt1 And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_SInt1) Or _
               (enmVarMode = E_ItemMode.eim_F32_SInt2 And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_SInt2) Or _
               (enmVarMode = E_ItemMode.eim_F34_SInt4 And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_SInt4) Or _
               (enmVarMode = E_ItemMode.eim_F44_Float4 And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_Float4) Or _
               (enmVarMode = E_ItemMode.eim_F40_Float8 And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_Float8) Or _
               (enmVarMode = E_ItemMode.eim_F50_USInt8 And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_USInt8) Or _
               (enmVarMode = E_ItemMode.eim_F51_USInt1 And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_USInt1) Or _
               (enmVarMode = E_ItemMode.eim_F52_USInt2 And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_USInt2) Or _
               (enmVarMode = E_ItemMode.eim_F54_USInt4 And enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_USInt4) Then
                GoTo ExitFunc   ' ﾌｫｰﾏｯﾄｴﾗｰ
            End If
    
            ' ｱｲﾃﾑ配列数取得
            lngAns = HmiGetMessageItemArrayCount(lngMhndl, mlngItemPosSrc, lngItemSize)
            If lngAns <> DEF_HMI_RESULT_SUCCESS Then
                GoTo ExitFunc   ' ｱｲﾃﾑ配列数取得ｴﾗｰ
            End If
    
            ' ﾌﾞﾛｯｸ扱いのﾁｪｯｸ
            '  「10(F10.1)」と「F10.10」の違いとｽﾄﾗｸﾁｬ表記上の「<BIN[n]>」と「<BIN>」の違いを照合する
            '   →「10(F10.1)」は BINの1が10個だが、「F10.10」はBINの10が1個である
            '   →「<BIN[n]>」は BINの配列の1個だが、「<BIN>」は配列全体を意味する
            If 1 < lngItemSize Then
                If intFp <> 0 Then
                    GoTo ExitFunc   ' ﾌﾞﾛｯｸ型ｱｲﾃﾑを配列の一部で受けようとしている
                End If
                If Not pUnit.DynamicMode Then
                    ' 固定長の場合
                    If pUnit.Count < lngItemSize Then
                        GoTo ExitFunc   ' 配列のｻｲｽﾞよりﾌﾞﾛｯｸ型ｱｲﾃﾑのｻｲｽﾞが大きい(収まらない)
                    End If
                End If
            End If
    
            Call Err.Clear
            On Error Resume Next
            lngLp = 0
            Do While lngLp < lngItemSize
            
                If pUnit.DynamicMode Then
                    ' 可変長ﾓｰﾄﾞの場合
                    If pUnit.Count <= (lngVal + lngLp) Then
                        Call pUnit.Resize(lngVal + lngLp + 1)
                    End If
                End If
            
                If enmItemType = EN_HMI_SEMIITEM_TYPE.eHmi_Item_Float4 Then
                    lngAns = HmiGetMessageItemFloat4(lngMhndl, mlngItemPosSrc, lngLp, dblValue)
                    If lngAns <> DEF_HMI_RESULT_SUCCESS Then
                        GoTo ExitFunc   ' ｱｲﾃﾑﾃﾞｰﾀ取得ｴﾗｰ
                    End If
                    pUnit.Value(lngVal + lngLp) = dblValue
                    
                ElseIf enmItemType = EN_HMI_SEMIITEM_TYPE.eHmi_Item_Float8 Then
                    lngAns = HmiGetMessageItemFloat8(lngMhndl, mlngItemPosSrc, lngLp, dblValue)
                    If lngAns <> DEF_HMI_RESULT_SUCCESS Then
                        GoTo ExitFunc   ' ｱｲﾃﾑﾃﾞｰﾀ取得ｴﾗｰ
                    End If
                    pUnit.Value(lngVal + lngLp) = dblValue
                
                Else
                    lngAns = HmiGetMessageItemValue(lngMhndl, mlngItemPosSrc, lngLp, lngItemVL, lngItemVH)
                    If lngAns <> DEF_HMI_RESULT_SUCCESS Then
                        GoTo ExitFunc   ' ｱｲﾃﾑﾃﾞｰﾀ取得ｴﾗｰ
                    End If
                    pUnit.Value(lngVal + lngLp) = lngItemVL
                End If
                
                lngErr = Err.Number
                If lngErr <> 0 Then
                    Exit Do
                End If
                lngLp = lngLp + 1
            Loop
            On Error GoTo 0
            If lngErr <> 0 Then
                GoTo ExitFunc   ' ﾌｫｰﾏｯﾄｴﾗｰ
            End If
        End If
    Else
        ' 長さが0の特殊ｱｲﾃﾑ
        If pUnit.Count <= 1 Then
            pUnit.LengthZero = True
        End If
        If pUnit.DynamicMode Then
            ' 可変長ﾓｰﾄﾞの場合
            If pUnit.Count <= lngVal Then
                Call pUnit.Resize(lngVal + 1)
            End If
        End If
        pUnit.Value(lngVal) = Empty
    End If
    
    blnRet = True

ExitFunc:
    Set pUnit = Nothing
    zfunSubstituteItem = blnRet
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunSubstituteList
' 機  能：受信ﾃﾞｰﾀのﾘｽﾄ構造分解
' 引  数：StringListClass : 構造文字ﾘｽﾄ(行番号付き)
' 戻り値：Integer : 実際のﾘｽﾄ項目数
' 備　考：List構造の'L.xxx{'～'}'の範囲を評価して内側の項目数に合わせてｱｲﾃﾑ分配を行い、ﾘｽﾄ数を返す
'         すなわち、
'           L.2 {           ← この行から この行までの内側の項目数(この例では2)を返す
'             1.<ItemA>                  |
'             2.<ItemB>                  |
'           }               ←-----------+
'
'         また、以下のような可変構造の場合
'           L.VarName {     ← この行から この行までの内側の項目数を変数VarNameの値を基準に計数する
'             *.<Item[n]>                |
'           }               ←-----------+
' ---------------------------------------------------------------------------
Private Function zfunSubstituteList(ByVal lngMhndl As Long, ByRef pSrcList As StringListClass) As Integer

    Dim lngErr      As Long
    Dim lngAns      As Long
    Dim lngItemType As Long
    Dim lngItemVL   As Long
    Dim lngItemVH   As Long
    Dim intRet      As Integer
    Dim intLp       As Integer
    Dim intCt       As Integer
    Dim intNest     As Integer
    Dim intFp       As Integer
    Dim intTp       As Integer
    Dim intLCount   As Integer
    Dim blnAstrsk   As Boolean
    Dim blnAns      As Boolean
    Dim strLine     As String
    Dim enmItemType As EN_HMI_SEMIITEM_TYPE
    Dim pLine       As New StringListClass
    Dim pSubList    As New StringListClass


    intRet = -1

    If Not mblnEvaluateMode Then
        ' 評価ﾓｰﾄﾞではできない(使用方法の誤り)
        GoTo ExitFunc
    End If
    
    If pSrcList.Count < 1 Then
        ' L.0 { ～ }
        intRet = 0
        GoTo ExitFunc
    End If


    ' List構造の内側を判定
    mclsNestCount.Numeric(mlngNestStep - 1) = 1
    blnAstrsk = False
    intNest = 0
    intFp = -1
    intTp = -1
    intLp = 0
    Do While intLp < pSrcList.Count

        intRet = (intLp - 1)
        
        ' 評価対象行を取り出して評価
        pLine.CommaText = pSrcList.Strings(intLp)
        strLine = pLine.Strings((pLine.Count - 1))

        If Left(strLine, 1) = "L" And Right(strLine, 1) = "{" Then
            intNest = intNest + 1
            If intFp = -1 Then
                intFp = intLp
            End If

        ElseIf strLine = "}" Then
            intNest = intNest - 1
            intTp = intLp
        End If


        ' 'L.xxx{～}'ﾈｽﾃｨﾝｸﾞ外にあるときの判定
        If intNest = 0 Then
            If intFp <> -1 Then

                ' 項目番号の判定  ( 'x,L.nnn{'の'x'部を判定 )
                pLine.CommaText = pSrcList.Strings(intFp)
                strLine = pLine.Strings(1)
                If strLine <> "*" Then
                    ' '*'以外の場合、項目ｶｳﾝﾄと当該番号が一致しているか判定
                    If mclsOpal.CIntDef(strLine) <> mclsNestCount.Numeric(mlngNestStep - 1) Then
                        intRet = -2
                        GoTo ExitFunc   ' List構造の構成ｴﾗｰ
                    End If
                Else
                    blnAstrsk = True
                End If

                ' 残りｱｲﾃﾑ数をﾁｪｯｸ
                If mlngItemCount <= mlngItemPosSrc Then
                    intRet = -3
                    GoTo ExitFunc   ' ﾌｫｰﾏｯﾄｴﾗｰ
                End If

                ' ｱｲﾃﾑﾀｲﾌﾟ取得
                lngAns = HmiGetMessageItemType(lngMhndl, mlngItemPosSrc, lngItemType)
                If lngAns <> DEF_HMI_RESULT_SUCCESS Then
                    intRet = -4
                    GoTo ExitFunc   ' ｱｲﾃﾑ数取得ｴﾗｰ
                End If

                ' ｱｲﾃﾑﾀｲﾌﾟ変換
                enmItemType = pfunCnvHsmsItemCodeToType(lngItemType)
                If enmItemType = EN_HMI_SEMIITEM_TYPE.eHmi_Item_Void Then
                    intRet = -5
                    GoTo ExitFunc   ' 不明なｱｲﾃﾑ
                End If

                ' List確認
                If enmItemType <> EN_HMI_SEMIITEM_TYPE.eHmi_Item_List Then
                    intRet = -6
                    GoTo ExitFunc   ' ﾌｫｰﾏｯﾄ不一致
                End If

                ' ﾘｽﾄ数取得
                lngAns = HmiGetMessageItemArrayCount(lngMhndl, mlngItemPosSrc, lngItemVL)
                If lngAns <> DEF_HMI_RESULT_SUCCESS Then
                    intRet = -7
                    GoTo ExitFunc   ' ﾘｽﾄ数取得ｴﾗｰ
                End If

                ' List内部解析用に複製
                Call pSubList.Clear
                intCt = intFp
                Do While intCt <= intTp
                    Call pSubList.Add(pSrcList.Strings(intCt))
                    intCt = intCt + 1
                Loop

                ' 再帰的Listﾚﾍﾞﾙの判定  (最初にｽﾄﾗｸﾁｬ調査した際の最大ﾈｽﾃｨﾝｸﾞﾚﾍﾞﾙ以下か判定)
                If mlngNestStep < FmclsNestLevel.Count Then
                    mlngNestStep = mlngNestStep + 1
                
                    ' 先頭行 ('x,L.xxxx{')を判定
                    pLine.CommaText = pSubList.Strings(0)
                    strLine = Mid(pLine.Strings(2), 3, (Len(pLine.Strings(2)) - 3))

                    intLCount = mclsOpal.CIntDef(strLine, -1)       ' 'L.nn{' という場合のnn評価
                    If intLCount < 0 Then
                        Call Err.Clear
                        On Error Resume Next
                        If Not (strLine Like MDEF_STR_PREFIX_DLIST) Then
                            blnAns = zfunSubstituteVar(strLine, lngItemVL)      ' 'L.変数{' という場合の変数値を設定
                        Else
                            blnAns = zfunSubstituteDList(strLine, lngItemVL)    ' 'L.%ﾀﾞｲﾅﾐｯｸ変数%{' という場合の変数値を設定
                        End If
                        lngErr = Err.Number
                        On Error GoTo 0
                        If lngErr <> 0 Or (Not blnAns) Then
                            intRet = -8
                            GoTo ExitFunc   ' 'L.nn{' でも 'L.変数{' でもない
                        End If
                        intLCount = lngItemVL   ' 受信ﾃﾞｰﾀに可変長のﾘｽﾄ数を習う
                    Else
                        If intLCount <> lngItemVL Then
                            intRet = -9
                            GoTo ExitFunc   ' ﾌｫｰﾏｯﾄ不一致
                        End If
                    End If

                    FmclsNestLevel.Numeric(mlngNestStep - 1) = intLCount

                    Call pSubList.Delete(0)
                    Call pSubList.Delete((pSubList.Count - 1))

                    mlngItemPosSrc = mlngItemPosSrc + 1

                    If 0 < intLCount Then
                        ' 'x,L.xxx{ ～ }'を評価
                        '  → List構文の内側をzfunSubstituteListへ渡して判定  (zfunSubstituteList内でListを検出すると更にその内側を次のzfunSubstituteListへ渡す)
                        Call Err.Clear
                        On Error Resume Next
                        intCt = zfunSubstituteList(lngMhndl, pSubList)
                        lngErr = Err.Number
                        On Error GoTo 0
                        If lngErr <> 0 Or intCt <> intLCount Then
                            intRet = -10
                            GoTo ExitFunc   ' ﾌｫｰﾏｯﾄｴﾗｰ
                        End If
                    Else
                        ' 実際に受けたﾘｽﾄがL0の場合で、なおかつ定義ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝのL構造が変数指定の場合、
                        ' 可変かつ実物がL0なのでﾌｫｰﾏｯﾄ構造ﾘｽﾄもそれに合わせてL0化する為、Clearﾒｿｯﾄﾞで消しておく
                        Call pSubList.Clear
                    End If

                    mlngNestStep = mlngNestStep - 1
                Else
                    intRet = -11
                    GoTo ExitFunc   ' List構造の構成ｴﾗｰ  (最初にｽﾄﾗｸﾁｬ調査した際の最大ﾈｽﾃｨﾝｸﾞﾚﾍﾞﾙを超えている)
                                    ' → 動的にｽﾄﾗｸﾁｬﾃﾞｰﾀを操作しない限り、この結果にはならない
                End If

                ' 'x,L.xxx{ ～ }'の'x'が'*'以外の場合
                If Not blnAstrsk Then
                    intFp = -1          ' 繰り返す必要無いのでList範囲の記憶を消す
                    intTp = -1
                End If

            Else

                ' 項目番号の判定  ( 'x,<Item>'の'x'部を判定 )
                pLine.CommaText = pSrcList.Strings(intLp)
                strLine = pLine.Strings(1)
                If strLine <> "*" Then
                    ' '*'以外の場合、項目ｶｳﾝﾄと当該番号が一致しているか判定
                    If mclsOpal.CIntDef(strLine) <> mclsNestCount.Numeric(mlngNestStep - 1) Then
                        intRet = -12
                        GoTo ExitFunc   ' List構造の構成ｴﾗｰ
                    End If
                Else
                    blnAstrsk = True
                End If

                strLine = pLine.Strings(2)

                If Not (strLine Like "<*>") Then
                    intRet = -13
                    GoTo ExitFunc   ' ﾌｫｰﾏｯﾄｴﾗｰ
                End If

                Call Err.Clear
                On Error Resume Next
                blnAns = zfunSubstituteItem(lngMhndl, Mid(strLine, 2, (Len(strLine) - 2)))    ' '<Item[xx]>'のうちの'Item[nn]'部分の評価
                lngErr = Err.Number
                On Error GoTo 0
                If lngErr <> 0 Or (Not blnAns) Then
                    intRet = -14
                    GoTo ExitFunc   ' ﾌｫｰﾏｯﾄｴﾗｰ
                End If

                mlngItemPosSrc = mlngItemPosSrc + 1

            End If

            ' 項目数未満ならば項目ｶｳﾝﾄを加算して次の行を評価する
            If mclsNestCount.Numeric(mlngNestStep - 1) < FmclsNestLevel.Numeric(mlngNestStep - 1) Then
                mclsNestCount.Numeric(mlngNestStep - 1) = mclsNestCount.Numeric(mlngNestStep - 1) + 1
            Else
                Exit Do     ' 項目数に達したという事は、今ﾚﾍﾞﾙのﾈｽﾃｨﾝｸﾞは展開終了とする
            End If
        End If


        ' 1ﾚﾍﾞﾙ全体の評価後の判定

        ' 'x,項目'の'x'が'*'以外の場合
        If Not blnAstrsk Then
            intLp = intLp + 1       ' 次評価対象を次の行へ
        Else
            ' '*'記憶を消し、繰り返す為に繰返範囲記憶の先頭行をintLpへｾｯﾄして次評価対象を繰返範囲の先頭行へ
            blnAstrsk = False
            If intFp <> -1 Then
                intLp = intFp
                intFp = -1
                intTp = -1
            End If
        End If
    Loop

    ' 評価範囲内の全ての展開が終了した時点で、評価対称位置が最終行に達したか判定
    If (intLp + 1) <> pSrcList.Count Then
        intRet = -15
        GoTo ExitFunc   ' ﾌｫｰﾏｯﾄｴﾗｰ
    End If

    intRet = mclsNestCount.Numeric(mlngNestStep - 1)

ExitFunc:
    zfunSubstituteList = intRet
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunSubstituteVar
' 機  能：変数代入式の実施
' 引  数：String : 変数参照式
'         Long   : 代入値
' 戻り値：Boolean : 結果
' ---------------------------------------------------------------------------
Private Function zfunSubstituteVar(ByVal strVar As String, ByVal lngVar As Long) As Boolean

    Dim blnRet      As Boolean
    Dim lngErr      As Long
    Dim strWork     As String


    blnRet = False

    If Not mblnEvaluateMode Then
        ' 評価ﾓｰﾄﾞではできない(使用方法の誤り)
        GoTo ExitFunc
    End If
    
    strWork = Trim(Replace(strVar, " ", "", , , vbTextCompare))

    If 0 < InStr(1, strWork, "[") Or 0 < InStr(1, strWork, "]") Then
        ' '[' または ']' あり(ｽﾄﾗｸﾁｬﾘｽﾄ内の変数表記に配列指定は矛盾している)
        GoTo ExitFunc
    End If
    
    ' 変数代入実施
    lngErr = 0
    Call Err.Clear
    On Error Resume Next
    FmclsVar.UnitByName(strWork).Value = lngVar
    lngErr = Err.Number
    On Error GoTo 0
    If lngErr <> 0 Then
        GoTo ExitFunc
    End If

    blnRet = True

ExitFunc:
    zfunSubstituteVar = blnRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ListVar
' 出   力：変数ﾌｫﾙﾀﾞｸﾗｽへの参照
' ===========================================================================
Public Property Get ListVar() As VariableFolder

    Set ListVar = FmclsVar
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    Call Me.Release
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ﾃﾞｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    Call Me.Release
    
End Sub


