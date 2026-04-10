Attribute VB_Name = "SysParaFileControl"
'============================================================================
'
'       ウェハー剥離装置
'
'           [ SysParaFileControl ]
'
'           シスパラファイル操作モジュール
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2010/03/23 By H.Tokieda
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

'============================================================================
'   定数宣言
'============================================================================
Private Const FRM_AREAMAX           As Integer = 16         ' シスパラファイルの数
Private Const FRM_TEXTLINEMAX       As Integer = 105        ' テキストファイル最大行数

Private Const DEF_SYSPARA_TEXTLEN   As Integer = 40         ' シスパラ名称テキスト長

Private Const FRM_AREAMIN           As Integer = 1          ' ｼｽﾊﾟﾗﾌｧｲﾙの基底番号
Private Const FRM_TEXTLINEMIN       As Integer = 1          ' ﾃｷｽﾄﾌｧｲﾙの基底番号

Public Const DEFP_SYSPARA_MIN       As Integer = 1          ' シスパラ登録基底値
Public Const DEFP_SYSPARA_MAX       As Integer = 1          ' シスパラ登録数

Private Enum E_SysParaListText      ' ｼｽﾊﾟﾗﾃｷｽﾄﾌｧｲﾙ値 eNum
    erl_intFileNo = 0           ' ファイル番号
    erl_strAreaType             ' エリア種別
    erl_strFileName             ' ファイル名
    erl_EndPoint                ' 最終番号
End Enum

Public Enum e_SysParaLimitType  ' ﾚｼﾋﾟ制限値eNum
    elt_SysParaArea = 0         ' ｴﾘｱﾘﾐｯﾄ
    elt_SysParaTextLine         ' ﾃｷｽﾄﾘﾐｯﾄ
    elt_SysParaListTextEnumEnd  ' E_RcpListText.erl_EndPoint
End Enum

Private Enum E_SysParaTextCol   ' ｼｽﾊﾟﾗﾃｷｽﾄｱｲﾃﾑ値 eNum
    etc_strDeviceNo = 0         ' A:ﾃﾞﾊﾞｲｽ No
    etc_strAt                   ' B:使用/未使用     :@でTEXT表示無し
    etc_strFuncName             ' C:ｸﾞﾙｰﾌﾟ TEXT     :半角15文字以内
    etc_strOthrName             ' D:名称 TEXT       :半角20文字以
    etc_strUnit                 ' E:単位            :半角15文字以内
    etc_intEdit                 ' F:SET 値編集属性  :O=変更可 1=変更不可
    etc_intShow                 ' G:表示属性        :0=常時表示 1=PASS WORD入力で表示
    etc_lngMin                  ' H:MINIMUM 値      :設定値まで有効 。符号付き (BCD)
    etc_lngMax                  ' I:MAXIMUM 値      :設定値まで有効 。符号付き (BCD)
    etc_intDigit                ' J:小数点以下桁数  :小数点以下の桁数 (0=0000 1=000.0 2=00.00 3=0.000 4=00.0000)
    etc_intLAddr                ' K:No              :DM格納 場所 下位ワード
    etc_intUAddr                ' L:Word数          :DM格納 ワード数
    etc_EndPoint                ' 最終番号
End Enum

Public m_typSysParaListIndex     As RecipeListIndexType
Public m_typSysParaListText()    As RecipeListTextType
Public g_typSysParaData()        As RecipeDataType

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncGetSysParaTextFileData
' 機  能：INIﾌｧｲﾙからテキストデータを読み込む
' 引  数：無し
' 戻り値：Integer : 正常時:0, ｴﾗｰ時:n
' status：ｼｽﾊﾟﾗ対応
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncGetSysParaTextFileData() As Integer

    Dim intLp1          As Integer
    Dim intRet          As Integer
    Dim intAns          As Integer
    Dim intResult       As Integer
    Dim intMax          As Integer
    Dim intCount        As Integer
    Dim intErr1         As Integer
    Dim intErr2         As Integer
    Dim intErr3         As Integer
    Dim intErr4         As Integer
    Dim intTextNo       As Integer
    Dim intLineCount    As Integer
    Dim intTextCount    As Integer
    Dim intUseCount     As Integer
    Dim lngCount        As Long
    Dim intTextLen      As Integer
    Dim strWork         As String
    Dim strMes          As String
    Dim strTextFile     As String
    Dim strSection      As String
    Dim strEntry        As String
    Dim typText         As RecipeListTextType
    Dim strLog          As String
    Dim strContent      As String
    Dim strPrevContent  As String
    Dim intRcpType      As Integer              ' ﾚｼﾋﾟ種別番号(ｼｽﾊﾟﾗはﾚｼﾋﾟ種別毎に保持)
    Dim intRcpTypeNum   As Integer              ' ﾚｼﾋﾟ種別数(ｼｽﾊﾟﾗはﾚｼﾋﾟ種別毎に保持)
    Dim blnAns          As Boolean
    Dim lngPos          As Long
    Dim lngMax          As Long
    Dim lngLp           As Long
    Dim intFileNum      As Integer
    Dim pOpal           As New OpalClass
    Dim pList           As New StringListClass
    Dim pFile           As New StringListClass
    Dim pLine           As New StringListClass
    '
    strLog$ = "fncGetSysParaTextFileData"
    '
    Call Err.Clear
    On Error GoTo ErrExit
    
    intRet% = -1

    ' *** 変数初期化処理
    intMax% = g_typSystemParam.typEq.intEqCount%
    intCount% = 0
    Erase m_typSysParaListText()
    ReDim m_typSysParaListText(FRM_AREAMIN% To FRM_AREAMAX%, FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%)
    ' g_typSysParaData
    intRcpTypeNum% = g_typSystemParam.typRecipe.intRecipeTypeCount%
    Erase g_typSysParaData
    ReDim g_typSysParaData(DEFP_SYSPARA_MIN% To DEFP_SYSPARA_MAX% * intRcpTypeNum%)
    Erase m_typSysParaListIndex.strTypeName$
    ReDim m_typSysParaListIndex.strTypeName$(1 To intRcpTypeNum%)
    '
    Erase m_typSysParaListIndex.intItemTotal%
    ReDim m_typSysParaListIndex.intItemTotal%(1 To intRcpTypeNum%)
    Erase m_typSysParaListIndex.intItemValid%
    ReDim m_typSysParaListIndex.intItemValid%(1 To intRcpTypeNum%)
    
    ' Text Inifile名 取得
    strTextFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST1_DIR$ & SYS_TEXT_INI$

    ' 配列準備(最大数で一括準備)
    ReDim m_typSysParaListIndex.intFileNo%(FRM_AREAMIN% To FRM_AREAMAX%)
    ReDim m_typSysParaListIndex.intTypeNo%(FRM_AREAMIN% To FRM_AREAMAX%)
    ReDim m_typSysParaListIndex.strFileNames$(FRM_AREAMIN% To FRM_AREAMAX%)
    '
    ' MonitorText.ini ﾌｧｲﾙ内の[SYSPARALIST]ｱｲﾃﾑ取得
    For intLp1% = FRM_AREAMIN% To FRM_AREAMAX%
        strSection$ = "[SYSPARALIST]"
        strEntry$ = "TEXT" & Format$(intLp1% - 1, "00")
        strWork$ = Trim$(GetIniFileEntry$(strTextFile$, strSection$, strEntry$))
        
        ' 読込ﾃﾞｰﾀをﾘｽﾄに取り込み
        Call pLine.Clear
        pLine.CommaText$ = strWork$
        Call pLine.SetTrim
        
        ' 読込ﾃﾞｰﾀ数の確認
        If pLine.Count& = E_SysParaListText.erl_EndPoint& Then
            ' 読み込み値のｾｯﾄ
            intFileNum% = pOpal.CIntDef(pLine.Strings$(E_SysParaListText.erl_intFileNo&), 0)
            If intFileNum% = 1 And (pLine.Strings$(E_SysParaListText.erl_strFileName&) <> "") Then
                intCount% = intCount% + 1
                ' m_typSysParaListIndex構造体にﾃﾞｰﾀをｾｯﾄ
                m_typSysParaListIndex.intFileNo%(intCount%) = intFileNum%
                m_typSysParaListIndex.strFileNames$(intCount%) = pLine.Strings$(E_SysParaListText.erl_strFileName&)
            End If
        Else
            Exit For
        End If
    Next intLp1%
    '
    ' 配列数修正(有効ﾚｼﾋﾟ数分に修正)
    m_typSysParaListIndex.intFileMaxCount% = intCount%
    ReDim Preserve m_typSysParaListIndex.intFileNo%(FRM_AREAMIN% To intCount%)
    ReDim Preserve m_typSysParaListIndex.intTypeNo%(FRM_AREAMIN% To intCount%)
    ReDim Preserve m_typSysParaListIndex.strFileNames$(FRM_AREAMIN% To intCount%)
        
    ' MonitorText.ini ﾌｧｲﾙ内の[SYSPARALIST]で取得したﾌｧｲﾙ内容のｼｽﾊﾟﾗｱｲﾃﾑ取得
    intTextLen% = 0
    lngCount& = 0&
    For intLp1% = 1 To intCount%
        intTextNo% = intLp1%
        intLineCount% = 0
        intTextCount% = 0
        intUseCount% = 0

        ' Text読込
        Call pFile.Clear
        strTextFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ _
            & SYS_SYSPAR_TEXT_DIR$ & m_typSysParaListIndex.strFileNames$(intLp1%)
        blnAns = pFile.LoadFromFile(strTextFile$)
        If Not blnAns Then
            ' ﾚｼﾋﾟ読込失敗
            intErr1% = -1
            GoTo L_fncGetSysParaTextFileData_Exit
        End If
        lngMax& = pFile.Count&
        
        ' ｱｲﾃﾑ行の取得
        lngLp& = 0
        Do While lngLp& < lngMax&
            pLine.Clear
            strWork$ = pFile.Strings$(lngLp&)
            lngPos& = InStr(strWork$, ";")
            If 0 < lngPos& Then
                ' ｺﾒﾝﾄ除去
                strWork$ = Trim(Left$(strWork$, lngPos& - 1))
            End If
            If strWork$ <> "" Then
                ' 有効ﾃﾞｰﾀ有り
                pLine.CommaText$ = strWork$
                If pLine.Count& <> E_SysParaTextCol.etc_EndPoint Then
                    ' csv項目数異常
                    intErr2% = -1
                    Exit Do
                End If
                
                Call pLine.SetTrim
                lngCount& = lngCount& + 1           ' 全ｱｲﾃﾑｶｳﾝﾄ
                intTextCount% = intTextCount% + 1   ' ﾚｼﾋﾟ毎ｱｲﾃﾑ位置番号(ﾌｧｲﾙ毎にｸﾘｱ)
                ' テキストファイル最大行数Check
                If FRM_TEXTLINEMAX% < intTextCount% Then
                    intErr4% = -1
                    Exit Do
                End If
                GoSub LTextDataSet
                
                strWork$ = typText.strOtherTextE$
                strWork$ = strConv(strWork$, vbFromUnicode)
                If LenB(strWork$) > DEF_SYSPARA_TEXTLEN% Then
                    intTextLen% = -100                                  ' 2byte文字Check error
                    Exit Do
                End If

                If (intErr2% < 0) Or (Err.Number <> 0&) Then
                    intErr3% = -1
                    Exit Do
                End If
            End If
            ' 次行へ
            lngLp& = lngLp& + 1
        Loop

        ' テキストファイル変換エラー判定
        If (intErr1% < 0) Or (intErr2% < 0) Or (intErr3% < 0) _
        Or (Err.Number <> 0&) Or (intTextLen% <> 0) Then

            ' エラー発生ヵ所記憶
            strWork$ _
                = m_typSysParaListIndex.strFileNames$(intTextNo%) _
                & " Line : " & Format$(intLineCount%) _
                & " TextE : " & typText.strOtherTextE$

            If intTextLen% <> 0 Then
                intRet% = 2

                If intNowBilingalFlag% = 0 Then
                    strMes$ = "Alarm text contents error. " & strWork$
                Else
                    strMes$ = "テキスト異常 " & strWork$
                End If
                GoSub L_Err
            End If

            If (intErr1% < 0) Or (Err.Number <> 0&) Then
                If intNowBilingalFlag% = 0 Then
                    strMes$ = "Alarm text file read error. " & strWork$
                Else
                    strMes$ = "テキストファイル読込エラー " & strWork$
                End If
                GoSub L_Err
            End If

            If (intErr2% < 0) Or (intErr3% < 0) Then
                If intNowBilingalFlag = 0 Then
                    strMes$ = "Alarm text data convert error. " & strWork$
                Else
                    strMes$ = "テキストデータ変換エラー " & strWork$
                End If
                GoSub L_Err
            End If

            intRet% = 2
            GoTo L_fncGetSysParaTextFileData_Exit
        End If

        If intErr4% < 0 Then
            ' 数が多すぎる
            intRet% = 5
        End If
        
        ' ﾌｧｲﾙ毎の全ｱｲﾃﾑ数を保存
        intRcpType% = m_typSysParaListIndex.intFileNo%(intLp1%)
        m_typSysParaListIndex.intItemTotal%(intRcpType%) = m_typSysParaListIndex.intItemTotal%(intRcpType%) + intTextCount%
        m_typSysParaListIndex.intItemValid%(intRcpType%) = m_typSysParaListIndex.intItemValid%(intRcpType%) + intUseCount%
        
    Next intLp1%
    '
    If pList.Count < 1 Then
        ' ﾌｧｲﾙの種別が0だった(無効なﾌｧｲﾙとみなす)
        intRet% = 6
    Else
        ' ｺﾝﾎﾞ用ﾌｨﾙﾀﾃﾞｰﾀの並べ替え
        pList.SortEx
        '
        ReDim m_typSysParaListIndex.strAreaType(FRM_AREAMIN% To pList.Count)
        ReDim m_typSysParaListIndex.intTypeNo(FRM_AREAMIN% To pList.Count)
        intCount = 0
        Do While intCount < pList.Count
            pLine.CommaText = pList.Strings(intCount)
            If pLine.Count = 2 Then
                ' ｺﾝﾎﾞ用Content名の保存
                m_typSysParaListIndex.strAreaType$(intCount + FRM_AREAMIN%) = Trim(pLine.Strings(0))
                '
                ' Content保存ファイル位置(順序)の保存(ｶﾚﾝﾄﾌﾟﾛｼｰｼﾞｬ内で作成した値なので,直接数値とみなす)
                m_typSysParaListIndex.intTypeNo%(intCount + FRM_AREAMIN%) = pOpal.CIntDef("0" & Trim(pLine.Strings(1)))
            End If
            intCount = intCount + 1
        Loop
    End If
    
    intRet% = 0

L_fncGetSysParaTextFileData_Exit:
    
    On Error GoTo 0
    If intRet% <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & intRet% & "]", True)
    End If
    fncGetSysParaTextFileData = intRet%

Exit Function

LTextDataSet:

    ' テキスト項目設定
                                                                                ' FileNo.
    typText.strFileNo$ = Format$(m_typSysParaListIndex.intFileNo%(intTextNo%), "00")
                                                                                ' ファイル名
    typText.strFileName$ = LengthLeft$(m_typSysParaListIndex.strFileNames$(intTextNo%) & Space$(26), 26)
    
    typText.strNo$ = LengthLeft$(pLine.Strings$(E_SysParaTextCol.etc_strDeviceNo), 4)                            ' A
    typText.strAt$ = LengthLeft$(pLine.Strings$(E_SysParaTextCol.etc_strAt), 1)                                  ' B
    If typText.strAt$ <> "@" Then
        intUseCount% = intUseCount% + 1
    End If
    typText.strNameTextE$ = LengthLeft$(pLine.Strings$(E_SysParaTextCol.etc_strFuncName), 15)                    ' C (ｺﾝﾎﾞ用)
    typText.strNameTextJ$ = LengthLeft$(pLine.Strings$(E_SysParaTextCol.etc_strFuncName), 15)                    ' C
    typText.strOtherTextE$ = LengthLeft$(pLine.Strings$(E_SysParaTextCol.etc_strOthrName), DEF_SYSPARA_TEXTLEN%)  ' D
    typText.strOtherTextJ$ = LengthLeft$(pLine.Strings$(E_SysParaTextCol.etc_strOthrName), DEF_SYSPARA_TEXTLEN%)  ' D
    typText.strUnit$ = LengthLeft$(pLine.Strings$(E_SysParaTextCol.etc_strUnit), 15)                             ' E
    typText.intEdit% = pOpal.CIntDef%(pLine.Strings$(E_SysParaTextCol.etc_intEdit))                              ' F
    typText.intShow% = pOpal.CIntDef%(pLine.Strings$(E_SysParaTextCol.etc_intShow))                              ' G
    typText.lngMin& = pOpal.CLngDef&(pLine.Strings$(E_SysParaTextCol.etc_lngMin))                                ' H
    typText.lngMax& = pOpal.CLngDef&(pLine.Strings$(E_SysParaTextCol.etc_lngMax))                                ' I
    typText.intDigit% = pOpal.CIntDef%(pLine.Strings$(E_SysParaTextCol.etc_intDigit))                            ' J
    typText.intSetLAddr% = pOpal.CIntDef%(pLine.Strings$(E_SysParaTextCol.etc_intLAddr))                         ' K
    typText.intSetUAddr% = pOpal.CIntDef%(pLine.Strings$(E_SysParaTextCol.etc_intUAddr))                         ' L
    
    With typText
        .strRange = fncCreateRangeData(.lngMin, .lngMax, pLine.Strings$(E_SysParaTextCol.etc_intDigit), .strUnit)
    End With

    typText.lngItemNo& = lngCount&
    
    ' ｺﾝﾎﾞﾎﾞｯｸｽ用Content名の収集
    If strPrevContent$ <> typText.strNameTextE Then
        ' 前回ﾃﾞｰﾀと違う
        strContent$ = typText.strNameTextE$
        If strContent$ <> "" Then
            ' 空白以外
            intAns% = pList.SearchStrings(strContent$ & "," & intLp1%)
            If intAns% < 0 Then
                ' 未登録の名前を発見した
                Call pList.Add(strContent$ & "," & intLp1%)
            End If
        End If
        ' ｺﾝﾎﾞﾎﾞｯｸｽ用Content名の保存
        strPrevContent$ = typText.strNameTextE
    End If

    ' Textの設定
    If m_typSysParaListIndex.intFileNo%(intTextNo%) > 0 Then
        m_typSysParaListText(intTextNo%, intTextCount%) = typText
    End If
    
Return

L_Err:

    If intNowBilingalFlag% = 0 Then
        intResult% = MsgBox(strMes$, vbOKOnly, "SYSTEM INIT ERROR MESSAGE")
    Else
        intResult% = MsgBox(strMes$, vbOKOnly, "システム初期化異常 メッセージ")
    End If
Return

ErrExit:
    ' ｴﾗｰﾛｸﾞ保存
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo L_fncGetSysParaTextFileData_Exit
End Function
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' 関数名：fncCreateRangeData
' 機  能：レンジデータ文字列の生成
' 引  数：Long  　: 範囲最小値
' 　  　：Long　  : 範囲最大値
' 　  　：String  : 小数点
' 　  　：String  : 単位名称
' 戻り値：String  : レンジデータ文字列
' status：ｼｽﾊﾟﾗ対応
' ---------------------------------------------------------------------------
Private Function fncCreateRangeData(ByVal lngMin As Long, _
                                    ByVal lngMax As Long, _
                                    ByVal strDigit As String, _
                                    ByVal strUnit As String) As String

    Dim strMin      As String
    Dim strMax      As String
    Dim strRet      As String
    Dim sngMin      As Single
    Dim sngMax      As Single
    Dim intDigit    As Integer
    
    strRet$ = ""
    
    If strDigit$ <> "n" And strDigit$ <> "N" Then
        intDigit% = CInt(strDigit$)
        
        If intDigit% <> 0 Then
            sngMin! = CSng(lngMin / 10 ^ intDigit%)
            sngMax! = CSng(lngMax / 10 ^ intDigit%)
            strMin$ = CStr(Format$(sngMin, "0." & String(intDigit%, "0")))
            strMax$ = CStr(Format$(sngMax, "0." & String(intDigit%, "0")))
        Else
            strMin$ = CStr(lngMin)
            strMax$ = CStr(lngMax)
        End If
        
        strRet$ = strMin$ & " - " & strMax$ & Space(1) & Trim(strUnit$)
    
    Else
        strRet$ = Trim$(strUnit$)
    End If
    
    fncCreateRangeData$ = strRet$
        
End Function
'----------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SysParaDataInit
' 機  能：シスパラデータ初期化(構造体値を小数点を考慮したデータで初期化する)
' 引  数：RecipeDataType : 初期化対象ﾃﾞｰﾀ
' status：ｼｽﾊﾟﾗ対応
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SysParaDataInit(ByRef typSysParaData As RecipeDataType)

    Dim intDigit            As Integer
    Dim intWordNum          As Integer
    Dim lngValue            As Long
    Dim strValue            As String               ' 表示値ワーク
    Dim intMax              As Integer
    Dim intSpItemLp         As Integer
    Dim intSpFileLp         As Integer
    Dim strLog              As String
    '
    strLog$ = "SysParaDataInit"
    
    On Error Resume Next

    ' 初期Data作成
    typSysParaData.strRecipeID$ = ""
    
    ReDim typSysParaData.strRecipeData$(FRM_AREAMIN% To FRM_AREAMAX%, FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%)
    intMax% = m_typSysParaListIndex.intFileMaxCount%
    For intSpFileLp% = 1 To intMax%
        For intSpItemLp% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
            If m_typSysParaListText(intSpFileLp%, intSpItemLp%).strNo$ = "" Then
                ' 以降ﾃﾞｰﾀ無し
                Exit For
            End If
            intDigit% = m_typSysParaListText(intSpFileLp%, intSpItemLp%).intDigit%                         ' 小数点以下
            intWordNum% = m_typSysParaListText(intSpFileLp%, intSpItemLp%).intSetUAddr%                    ' Word数
            If (intWordNum% = 1) Or (intWordNum% = 2) Then
                lngValue& = 0
                If intDigit% = 0 Then
                    strValue$ = CStr(lngValue&)
                Else
                    strValue$ = Trim$(CStr(lngValue& \ (10 ^ intDigit%))) & "." _
                        & Right$(String$(intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ intDigit%))), intDigit%)
                End If
            Else
                strValue$ = ""
            End If
            typSysParaData.strRecipeData$(intSpFileLp%, intSpItemLp%) = strValue$
        Next intSpItemLp%
    Next intSpFileLp%
    typSysParaData.strRecipeEntDate$ = ""
    
End Sub
'----------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SysParaDataAllFileRead
' 機  能：レシピデータ読込(ALL)
' 引  数：無し
' status：ｼｽﾊﾟﾗ対応
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SysParaDataAllFileRead()

    Dim intIp2              As Integer
    Dim pData               As RecipeDataType
    Dim typSysParaData      As RecipeDataType
    Dim typSysParaDataW     As RecipeDataType
    Dim strFileName         As String
    Dim strValue            As String               ' 表示値ワーク
    Dim lngSPMax            As Long
    Dim lngSPLp             As Long
    Dim lngSPCount          As Long
    Dim blnAns              As Boolean
    Dim strLog              As String
    Dim strLogDesc          As String
    Dim pFile               As New StringListClass
    Dim pLine               As New StringListClass

    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "SysParaDataAllFileRead"

    ' レシピデータ初期化
    Call SysParaDataInit(typSysParaDataW)
    
    ' ｼｽﾊﾟﾗﾌｧｲﾙ数,ｼｽﾊﾟﾗｱｲﾃﾑ最大数の取得
    lngSPMax& = fncGetMaxSysParaCount&
    lngSPCount& = SysParaLimitGet(True, e_SysParaLimitType.elt_SysParaTextLine)
    
    ' 全ｼｽﾊﾟﾗﾌｧｲﾙ分(2)
    For lngSPLp& = DEFP_SYSPARA_MIN% To lngSPMax&
        ' 変数初期化
        typSysParaData = typSysParaDataW
        pData = typSysParaDataW
        strFileName$ = SYS_SYSTEMPARAMETER_DIR & "SystemParameter" & Format$(lngSPLp&, "000") & ".Dat"
        '
        If Len(Trim$(Dir$(strFileName$, 0))) > 0 Then
            Call pFile.Clear
            ' シスパラファイル一括読込
            blnAns = pFile.LoadFromFile(strFileName$)
            If blnAns Then
                ' Data読込
                Call pFile.SetTrim
                intIp2% = 0
                Do While intIp2% < pFile.Count&
                    strValue$ = pFile.Strings(intIp2%)
                    If intIp2% = 0 Then                     ' 1行目
                        ' SysParaID読込
                        typSysParaData.strRecipeID$ = strValue$
                    ElseIf intIp2% = pFile.Count& - 1 Then  ' 最終行
                        ' 最終更新日読込
                        typSysParaData.strRecipeEntDate$ = strValue$
                    Else                                    ' その他の行
                        ' CSV行読込
                        Call pLine.Clear
                        pLine.CommaText = strValue$
                    End If
                    ' CSV行の分割
                    If 0 < intIp2% And intIp2% <= lngSPCount& Then
                        ' SysParaData読込
                        blnAns = SPSetValueList(intIp2%, pLine, typSysParaData)
                        If Not blnAns Then
                            ' 値ｾｯﾄ失敗
                            Call zsubLog(strLog$, "SetValueList: SysPara No:[" & lngSPLp& & "], FilePos:[" & intIp2% & "]", True)
                        End If
                    End If
                    intIp2% = intIp2% + 1
                Loop
            Else
                ' ﾌｧｲﾙ読込失敗
                Call zsubLog(strLog$, "pFile.LoadFromFile: FileName:[" & strFileName$ & "]", True)
            End If
        End If
        g_typSysParaData(lngSPLp&) = typSysParaData
    Next lngSPLp&
    
ExitSub:
    If Err.Number& <> 0 Then
        Call zsubLog(strLog$, strLogDesc$, True)
    End If
    On Error GoTo 0
Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitSub
End Sub
'----------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SPSetValueList
' 機  能：pListで指定されたﾘｽﾄをpData.strRecipeData(intFileNum)以下に配置する
' 引  数：Integer         : 配列保存位置
' 　  　：StringListClass : ｱｲﾃﾑﾘｽﾄ
' 　  　：RecipeDataType  : ｼｽﾃﾑﾊﾟﾗﾒｰﾀ構造体
' status：ｼｽﾊﾟﾗ対応
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SPSetValueList(ByVal intFileNum As Integer, _
                               ByRef pList As StringListClass, _
                               ByRef pData As RecipeDataType) As Boolean

    Dim blnRet              As Boolean
    Dim intMax              As Integer
    Dim intLp               As Integer
    Dim intDigit            As Integer
    Dim intWordNum          As Integer
    Dim intPeriodLoc        As Integer              ' 小数点設定場所記憶用
    Dim lngValue            As Long
    Dim strValue            As String               ' 表示値ワーク
    Dim strLog              As String
    Dim pOpal               As New OpalClass

    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "SPSetValueList"
    blnRet = False
    
    intMax% = FRM_TEXTLINEMAX%
    If pOpal.CIntDef(pList.Count&) < intMax% Then
        intMax% = pOpal.CIntDef(pList.Count&)
    End If
    
    ' ﾘｽﾄﾃﾞｰﾀを対象構造体へｾｯﾄする
    For intLp% = FRM_TEXTLINEMIN% To intMax%
        strValue$ = pList.Strings$(intLp% - 1)
        intDigit% = m_typSysParaListText(intFileNum%, intLp%).intDigit%          ' 小数点以下
        intWordNum% = m_typSysParaListText(intFileNum%, intLp%).intSetUAddr%     ' Word数
        If (intWordNum% = 1) Or (intWordNum% = 2) Then
            intPeriodLoc% = InStr(strValue$, ".")                           ' 小数点位置取得
            If intPeriodLoc% <> 0 Then
                ' 小数点を外す
                strValue$ = Left$(strValue$, intPeriodLoc% - 1) & Mid$(strValue$, intPeriodLoc% + 1)
            End If
            If DegitCheck2(strValue$) Then
                ' 数値チェック
                lngValue& = pOpal.CLngDef&(strValue$)
                If intDigit% = 0 Then
                    ' 小数点なし(そのまま)
                    strValue$ = CStr(lngValue&)
                Else
                    ' 小数点あり(再セット)
                    If lngValue& >= 0 Then
                        strValue$ = Trim$(CStr(lngValue& \ (10 ^ intDigit%))) & "." & Right$(String$(intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ intDigit%))), intDigit%)
                    Else
                        lngValue& = Abs(lngValue&)
                        strValue$ = "-" & Trim$(CStr(lngValue& \ (10 ^ intDigit%))) & "." & Right$(String$(intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ intDigit%))), intDigit%)
                    End If
                End If
            Else
                ' 文字列ﾃﾞｰﾀ
                strValue$ = CStr(strValue$)
            End If
        Else
            ' 4ﾜｰﾄﾞﾃﾞｰﾀ
            strValue$ = Trim$(strValue$)
            If Len(strValue$) > (intWordNum% * 4) Then
                strValue$ = Left$(strValue$, intWordNum% * 4)
            End If
        End If
        
        pData.strRecipeData$(intFileNum%, intLp%) = strValue$
    Next intLp%
    
    ' 全て完了した
    blnRet = True

ExitFunc:
    SPSetValueList = blnRet
    On Error GoTo 0
Exit Function

ErrExit:
    ' ｴﾗｰ発生
    Err.Clear
    blnRet = False
GoTo ExitFunc
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncGetMaxSysParaCount
' 機  能：シスパラの最大値の取得
' 引  数：無し
' 戻り値：Long : ｼｽﾊﾟﾗ最大値
' status：ｼｽﾊﾟﾗ対応
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncGetMaxSysParaCount() As Long
    
    Dim lngRet As Long
    
    lngRet& = DEFP_SYSPARA_MAX% * g_typSystemParam.typRecipe.intRecipeTypeCount%
    If lngRet& < 1 Then
        lngRet& = DEFP_SYSPARA_MAX%
    End If
    fncGetMaxSysParaCount& = lngRet&

End Function

Public Sub SysParaDataFileWrite(ByVal intRecipeNo As Integer, _
                       Optional ByVal strFileName As String = "", _
                       Optional ByVal blnEndDate As Boolean = True)
    
    Dim intIp1              As Integer
    Dim intIp2              As Integer
    Dim intIp3              As Integer
    Dim typSysParaData      As RecipeDataType
    Dim strTemp             As String
    Dim strLog              As String
    Dim lngMax              As Long
    Dim blnAns              As Boolean
    Dim pLine               As New StringListClass
    Dim pFile               As New StringListClass
    '
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "SysParaDataFileWrite"
    lngMax& = fncGetMaxSysParaCount&
    
    If (intRecipeNo% < 1) Or (lngMax& < intRecipeNo%) Then
        ' ｲﾝﾃﾞｯｸｽ範囲外
        Exit Sub
    End If

    intIp1% = intRecipeNo%
        typSysParaData = g_typSysParaData(intIp1%)
        
        pFile.Clear
        
        ' テキストファイル名取得
        If strFileName = "" Then
            strFileName$ = SYS_SYSTEMPARAMETER_DIR & "SystemParameter" & Format$(intIp1%, "000") & ".Dat"
        End If
        Call pFile.Add(typSysParaData.strRecipeID$) ' RecipeIDを保存
        
        ' SysParaData保存
        For intIp2% = 1 To m_typSysParaListIndex.intFileMaxCount%
            Call pLine.Clear ' 行データ初期化
            For intIp3% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
                strTemp$ = typSysParaData.strRecipeData$(intIp2%, intIp3%)
                If strTemp$ = "" Then
                    Exit For
                Else
                    Call pLine.Add(strTemp$)
                End If
            Next intIp3%
            Call pFile.Add(pLine.CommaText) ' RecipeDataを保存
        Next intIp2%

        ' 最終更新日保存
        If blnEndDate Then
            typSysParaData.strRecipeEntDate$ = Format(Now(), "yyyymmddhhnnss")
        End If
        strTemp$ = typSysParaData.strRecipeEntDate$
        
        Call pFile.Add(strTemp$) ' 更新日を保存
        blnAns = pFile.SaveToFile(strFileName$)  ' 一括書き込み
        If Not blnAns Then
            ' ﾌｧｲﾙ書き込み失敗
            Call zsubLog(strLog$, "pFile.SaveToFile: FileName:[" & strFileName$ & "]", True)
        End If

        Call SysParaDataAllFileRead
        Call frmSystemParamater.SysparaDateRefresh
        
ExitSub:
    On Error GoTo 0
Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitSub
End Sub
'----------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetSysParaData
' 機  能：PLCエリアにシスパラデータセット
' 引  数：Long : 送信ｼｽﾊﾟﾗ種別番号
' status：ｼｽﾊﾟﾗ対応
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetSysParaData(ByVal lngSpNum As Long)

    Dim intIp2              As Integer
    Dim intIp3              As Integer
    Dim lngAddr             As Long
    Dim intPeriodLoc        As Integer              ' 小数点設定場所記憶用
    Dim lngValue            As Long
    Dim strValue            As String               ' 表示値ワーク
    Dim strLog              As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "SetSysParaData"
    
    ' ｼｽﾊﾟﾗ番号が無効な場合は何もしない
    If lngSpNum& < 1 Or g_typSystemParam.typRecipe.intRecipeTypeCount% < lngSpNum& Then
        Call zsubLog(strLog$, "Out of range SysPara data. Num: " & lngSpNum&)
        GoTo ExitSub
    End If
    
    For intIp2% = 1 To m_typSysParaListIndex.intFileMaxCount%
        For intIp3% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
            If m_typSysParaListText(intIp2%, intIp3%).strNo$ = "" Then
                Exit For
            End If
            With m_typSysParaListText(intIp2%, intIp3%)
            
                lngAddr& = .intSetLAddr%
                lngAddr& = lngAddr& And &HFFFF
                
                If lngSpNum& <> 0 Then
                     strValue$ = g_typSysParaData(lngSpNum&).strRecipeData$(intIp2%, intIp3%)
                Else
                     strValue$ = ""
                End If
                
                ' 書込データセット
                Select Case .intSetUAddr%
                    Case 1
                        ' 1ﾜｰﾄﾞ書込み
                        intPeriodLoc% = InStr(strValue$, ".")   ' 小数点位置取得
                        If intPeriodLoc% <> 0 Then
                            strValue$ = Left$(strValue$, intPeriodLoc% - 1) & Mid$(strValue$, intPeriodLoc% + 1)
                        End If
                        lngValue& = CLng(strValue$)
                        Call MonitorSystem.subSetMelsecData_Word(lngAddr&, lngValue&)
                    Case 2
                        ' 2ﾜｰﾄﾞ書込み
                        intPeriodLoc% = InStr(strValue$, ".")   ' 小数点位置取得
                        If intPeriodLoc% <> 0 Then
                            strValue$ = Left$(strValue$, intPeriodLoc% - 1) & Mid$(strValue$, intPeriodLoc% + 1)
                        End If
                        lngValue& = CLng(strValue$)
                        Call MonitorSystem.subSetMelsecData_DWord(lngAddr&, lngValue&)
                    Case Else
                        Call MonitorSystem.subSetMelsecData_Str(lngAddr&, .intSetUAddr%, strValue$)
                End Select
            End With
        Next intIp3%
    Next intIp2%

ExitSub:
    On Error GoTo 0
    Exit Sub
Exit Sub
ErrExit:
    If Err.Number <> 0 Then
        Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    End If
GoTo ExitSub
End Sub
'--------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SysParaLimitGet
' 機  能：FRM_AREAMIN,FRM_AREAMAX値を外部へ提供する
' 引  数：Boolean : ﾘﾐｯﾄﾌﾗｸﾞ最大値ﾌﾗｸﾞ
' 戻り値：Integer : ﾘﾐｯﾄﾌﾗｸﾞ True時:最大値, False時:最小値
' status：ｼｽﾊﾟﾗ対応
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SysParaLimitGet(ByVal blnMax As Boolean, _
                                ByVal enmLimitType As e_SysParaLimitType) As Integer
    
    Dim intRet As Integer
    
    intRet% = -1
    If blnMax Then
        If enmLimitType = e_SysParaLimitType.elt_SysParaArea Then
            intRet% = FRM_AREAMAX%
        ElseIf enmLimitType = e_SysParaLimitType.elt_SysParaTextLine Then
            intRet% = FRM_TEXTLINEMAX%
        ElseIf enmLimitType = e_SysParaLimitType.elt_SysParaListTextEnumEnd Then
            intRet% = CInt(E_SysParaListText.erl_EndPoint)
        End If
    Else
        If enmLimitType = e_SysParaLimitType.elt_SysParaArea Then
            intRet% = FRM_AREAMIN%
        ElseIf enmLimitType = e_SysParaLimitType.elt_SysParaTextLine Then
            intRet% = FRM_TEXTLINEMIN%
        ElseIf enmLimitType = e_SysParaLimitType.elt_SysParaListTextEnumEnd Then
            intRet% = 1 ' とりあえず
        End If
    End If
    
    SysParaLimitGet% = intRet%

End Function

' ---------------------------------------------------------------------------
' 関数名：fncSysParaDataCheck
' 機  能：シスパラデータチェック
' 引  数：無し
' 戻り値：Boolean : 成功時:True, 失敗時:False
' status：ｼｽﾊﾟﾗ対応
' ---------------------------------------------------------------------------
Public Function fncSysParaDataCheck(ByVal m_lngCurRcpType As Long, _
                                    ByRef pData As RecipeDataType, _
                                    ByRef pErr As RecipeErrInfo) As Boolean

    Dim intCount            As Integer
    Dim strInputData        As String   ' 入力データ一時記憶
    Dim strDigit            As String   ' 小数点以下一時記憶(Str)
    Dim strHex              As String   ' HEXモード一時記憶(Str)
    Dim intWordNum          As Integer  ' Word数一時記憶(Integer)
    Dim strMin              As String   ' MIN値一時記憶(Str)
    Dim strMax              As String   ' MAX値一時記憶(Str)
    Dim strMessage          As String
    Dim blnRet              As Boolean
    Dim intItemLp           As Integer  ' ｱｲﾃﾑ項目ﾙｰﾌﾟｶｳﾝﾀ
    Dim intMasterLp         As Integer  ' ﾚｼﾋﾟ種別ｲﾝﾃﾞｯｸｽﾙｰﾌﾟｶｳﾝﾀ
    Dim intMin              As Integer
    Dim intMax              As Integer
    Dim lngSpType           As Long
    Dim strLog              As String
    Dim strLogDesc          As String
    '
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "fncSysParaDataCheck"
    lngSpType& = m_lngCurRcpType
    blnRet = False

    intMin% = SysParaLimitGet(False, e_SysParaLimitType.elt_SysParaTextLine)
    intMax% = SysParaLimitGet(True, e_SysParaLimitType.elt_SysParaTextLine)
    '
    For intMasterLp% = 1 To m_typSysParaListIndex.intFileMaxCount%
        intCount% = 0
        For intItemLp% = intMin% To intMax%
            If m_typSysParaListText(intMasterLp%, intItemLp%).strNo$ = "" Then
                ' 以下ﾃﾞｰﾀ無し
                Exit For
            End If
            '
            ' "@"行もカウントする
            intCount% = intCount% + 1
            '
            If m_typSysParaListText(intMasterLp%, intItemLp%).strAt$ <> "@" Then
                ' ﾃﾞｰﾀ(pData)には,ﾛｰｶﾙ用ｲﾝﾃﾞｯｸｽ(intDataPos%)を使用
                strInputData$ = pData.strRecipeData$(intMasterLp%, intItemLp%)
                '
                ' ﾏｽﾀ(m_typSysParaListText)には,ｸﾞﾛｰﾊﾞﾙ用ｲﾝﾃﾞｯｸｽ(intMasterLp%)を使用
                With m_typSysParaListText(intMasterLp%, intItemLp%)
                    strDigit$ = CStr(.intDigit%)                                ' 小数点以下
                    strHex$ = "0"                                               ' BCD/HEX
                    strMin$ = CStr(.lngMin&)                                    ' MIN値
                    strMax$ = CStr(.lngMax&)                                    ' MAX値
                    intWordNum% = .intSetUAddr%                                 ' Word数
                End With
                
                ' 入力データチェック(ﾚｼﾋﾟと同じ書式の為,ﾚｼﾋﾟ版を直接使用する)
                strInputData$ = fncCheckInputRcpData$(strInputData$, strDigit$, strHex$, intWordNum%, strMin$, strMax$, 7)
                ' 入力データ判定
                If strInputData$ = String$(7, "-") Then
                    If intNowBilingalFlag% = 0 Then
                        With m_typSysParaListText(intMasterLp%, intItemLp%)
                            strMessage$ = "The error in the range (" & Trim$(.strOtherTextJ$) & "=" & pData.strRecipeData$(intMasterLp%, intItemLp%) & ": " & strMin$ & "-" & strMax$ & ")"
                        End With
                    Else
                        With m_typSysParaListText(intMasterLp%, intItemLp%)
                            strMessage$ = "範囲外エラー (" & Trim$(.strOtherTextJ$) & "=" & pData.strRecipeData$(intMasterLp%, intItemLp%) & ": " & strMin$ & "-" & strMax$ & ")"
                        End With
                    End If
                    With pErr
                        .intTopIndex% = intMasterLp% - 1
                        .lngErrRowPos& = intCount%
                        .strErrMessage$ = strMessage$
                    End With
                    strLogDesc$ = strMessage$
                    GoTo ExitFunc
                End If
            End If
        Next intItemLp%
    Next intMasterLp%
    
    blnRet = True
    '
ExitFunc:
    If Not blnRet Then
        Call zsubLog(strLog$, strLogDesc$)
    End If
    On Error GoTo 0
    fncSysParaDataCheck = blnRet
Exit Function
ErrExit:
    blnRet = False
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
End Function
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' 関数名：SysParaDataSaveFunction
' 機  能：シスパラデータ書込
' 引  数：Long : ﾚｼﾋﾟID
' 　  　：Long : ﾚｼﾋﾟﾃﾞｰﾀ構造体
' 戻り値：正常時:0, ｴﾗｰ時:n
' status：ｼｽﾊﾟﾗ対応
' ---------------------------------------------------------------------------
Public Function SysParaDataSaveFunction(ByVal lngRcpNum As Long, _
                                        ByRef pData As RecipeDataType, _
                               Optional ByVal blnOpLog As Boolean = True) As Long

    Dim lngRet      As Long
    Dim strRecipeNo As String
    Dim lngMax      As Long
    Dim strLog      As String
    Dim intAns      As Integer
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    strLog$ = "SysParaDataSaveFunction"
    lngRet& = -1
    
    ' ﾚｼﾋﾟID範囲ﾁｪｯｸ
    lngMax& = fncGetMaxSysParaCount&
    If lngRcpNum& < 1 Or lngMax& < lngRcpNum& Then
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    ' ﾃﾞｰﾀ保存
    g_typSysParaData(lngRcpNum&) = pData
    
    ' ﾌｧｲﾙ保存
    Call SysParaDataFileWrite(lngRcpNum&, , blnOpLog)
    
    ' ｵﾍﾟﾛｸﾞ保存
    strRecipeNo$ = Right$(String$(3, "0") & CStr(lngRcpNum&), 3)
    
    If blnOpLog Then
        intAns% = fncWriteOpLog("System Parameter Edit Save", _
                                "システムパラメータ値の編集", _
                                "Edit System Parameter No/recipe ID: " & strRecipeNo$ & "/" & pData.strRecipeID$, _
                                "編集レシピ番号/レシピID: " & strRecipeNo$ & "/" & pData.strRecipeID$, _
                                "0", GetCurrentLoginUserName$, intNowBilingalFlag%)
    End If
                          
    lngRet& = 0

ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], RcpNo:[" & lngRcpNum& & "]", True)
    End If
    On Error GoTo 0
    SysParaDataSaveFunction& = lngRet&
End Function


' ---------------------------------------------------------------------------
' 関数名：zsubErrLog
' 機  能：ﾓｼﾞｭｰﾙ専用ｴﾗｰﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
' status：ｼｽﾊﾟﾗ対応
' ---------------------------------------------------------------------------
Private Sub zsubErrLog(ByVal strModName As String, _
                       ByVal lngErrNum As Long, _
                       ByVal strErrSrc As String, _
                       ByVal strErrDesc As String)

    Dim strLog  As String
    
    If strModName$ = "" Then Exit Sub          ' 対象ﾃﾞｰﾀ無し
    
    If intNowBilingalFlag% = 0 Then
        strLog$ = strModName$ & "Error Occured"
    Else
        strLog$ = strModName$ & "処理異常"
    End If
    
     Call GS_LogError("SysParaFileControl." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLog
' 機  能：ﾓｼﾞｭｰﾙ専用ﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：String  : ﾛｸﾞ文字列(詳細)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
' status：ｼｽﾊﾟﾗ対応
' ---------------------------------------------------------------------------
Private Sub zsubLog(ByVal strModName As String, _
           Optional ByVal strDesc As String = "", _
           Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' 対象ﾃﾞｰﾀ無し
    
    If blnErr Then
        If intNowBilingalFlag% = 0 Then
            strFail$ = ": ProcessFail "
        Else
            strFail$ = ": 処理失敗 "
        End If
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    Call GS_LogEvt("SysParaFileControl." & strLog$, blnErr)
    
End Sub




