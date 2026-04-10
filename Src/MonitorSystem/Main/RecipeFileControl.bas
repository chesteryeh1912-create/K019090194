Attribute VB_Name = "RecipeFileControl"
'============================================================================
'
'       ウェハー剥離装置
'
'           [ RecipeFileControl ]
'
'           レシピリストファイル操作モジュール
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'                           Rev 01          2009/02/10 By H.Tokieda 複数ﾚｼﾋﾟ対応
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
Private Const FRM_AREAMAX% = 16                             ' レシピファイルの数
Private Const FRM_TEXTLINEMAX% = 100                        ' テキストファイル最大行数

Private Const DEF_RECIPE_TEXTLEN    As Integer = 40         ' レシピ名称テキスト長
Private Const DEF_ITEM              As Integer = 12         ' List Item Count(項目数/行)

Private Const FRM_AREAMIN           As Integer = 1          ' ﾚｼﾋﾟﾌｧｲﾙの基底番号
Private Const FRM_TEXTLINEMIN       As Integer = 1          ' ﾃｷｽﾄﾌｧｲﾙの基底番号

Public Const DEFP_RECIPE_MIN        As Integer = 1          ' レシピ登録基底値

Public Const DEFP_PRODUCT_MIN       As Integer = 1          ' 品名登録基底値

Public Const DEFP_RECIPE_MAX        As Integer = 100        ' レシピ登録数
Public Const DEFP_PRODUCT_MAX       As Integer = 100        ' 品名登録数

Private Enum E_RcpListText      ' ﾚｼﾋﾟﾃｷｽﾄﾌｧｲﾙ値 eNum
    erl_intFileNo = 0           ' ファイル番号
    erl_intTypeNo               ' レシピ種別番号
    erl_strTypeName             ' レシピ種別名
    erl_strAreaType             ' エリア種別
    erl_strFileName             ' ファイル名
    erl_EndPoint                ' 最終番号
End Enum

Public Enum e_RcpLimitType      ' ﾚｼﾋﾟ制限値eNum
    elt_RcpArea = 0             ' ｴﾘｱﾘﾐｯﾄ
    elt_RcpTextLine             ' ﾃｷｽﾄﾘﾐｯﾄ
    elt_RcpListTextEnumEnd      ' E_RcpListText.erl_EndPoint
End Enum

Private Enum E_RcpTextCol       ' ﾚｼﾋﾟﾃｷｽﾄｱｲﾃﾑ値 eNum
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

' テキストファイルIndex構造定義
Public Type RecipeListIndexType
    intFileMaxCount             As Integer
    intTypeNo()                 As Integer          ' 複数種レシピ対応用種別番号
    strTypeName()               As String           ' 複数種レシピ対応用種別名
    intFileNo()                 As Integer
    strAreaType()               As String
    strFileNames()              As String
    intItemTotal()              As Integer          ' 全ｱｲﾃﾑ数  (@項目含む)
    intItemValid()              As Integer          ' 有効ｱｲﾃﾑ数(@項目含まない)
End Type

' テキストファイル構造定義
Public Type RecipeListTextType
    strFileNo                   As String           ' テキストをシリーズに格納する為ファイル番号を記憶
    strAreaType                 As String           ' グループ
    strFileName                 As String           ' ファイル名
    strNo                       As String           ' A
    strAt                       As String           ' B
    strNameTextE                As String           ' C
    strNameTextJ                As String           ' C
    strOtherTextE               As String           ' D
    strOtherTextJ               As String           ' D
    strUnit                     As String           ' E
    intEdit                     As Integer          ' F
    intShow                     As Integer          ' G
    lngMin                      As Long             ' H
    lngMax                      As Long             ' I
    intDigit                    As Integer          ' J
    intSetLAddr                 As Integer          ' K
    intSetUAddr                 As Integer          ' L
    lngItemNo                   As Long             ' Item No
    strRange            As String                   ' Range表示用
End Type

Public Type RecipeDataType
    strRecipeID                 As String
    strRecipeData()             As String
    strRecipeEntDate            As String
    intTotalItem                As Integer          ' 全ｱｲﾃﾑ数  (@項目含む)
    intValidItem                As Integer          ' 有効ｱｲﾃﾑ数(@項目含まない)
End Type

Public Type RecipeErrInfo
    intTopIndex                 As Integer          ' ｴﾗｰ種別(RecipeTopｲﾝﾃﾞｯｸｽ番号)
    lngErrRowPos                As Long             ' ｴﾗｰ行位置
    strErrMessage               As String           ' ｴﾗｰ内容
End Type

Public m_typRecipeListIndex     As RecipeListIndexType
Public m_typRecipeListText()    As RecipeListTextType
Public g_typRecipeData()        As RecipeDataType
Public g_typRecipeGraph         As RecipeDataType
Public g_intWaferSize           As Integer

'----------------------------------------------------------------------------

' 数値変換
Private Function CIntChk( _
    ByVal strData As String, Optional ByVal intDefault As Integer = 0) As Integer

    Dim intRet  As Integer
    Dim strWork As String

    intRet% = intDefault%

    strWork$ = Trim$(strData$)
    If DegitCheck%(strWork$) = 1 Then

        intRet% = CInt(strWork$)
    End If

    CIntChk% = intRet%

End Function
'----------------------------------------------------------------------------

' 数値変換
Private Function CLngChk( _
    ByVal strData As String, Optional ByVal lngDefault As Long = 0&) As Long

    Dim lngRet  As Long
    Dim strWork As String

    lngRet& = lngDefault&

    strWork$ = Trim$(strData$)
    If DegitCheck%(strWork$) = 1 Then

        lngRet& = CLng(strWork$)
    End If

    CLngChk& = lngRet&

End Function
'----------------------------------------------------------------------------

' 数値変換(マイナス対応版)
Private Function CLngChk2( _
    ByVal strData As String, Optional ByVal lngDefault As Long = 0&) As Long

    Dim lngRet  As Long
    Dim strWork As String

    lngRet& = lngDefault&

    strWork$ = Trim$(strData$)
    If DegitCheck2%(strWork$) = 1 Then

        lngRet& = CLng(strWork$)
    End If

    CLngChk2& = lngRet&

End Function
'----------------------------------------------------------------------------

' 数値変換(Hex ⇒ Long)
Private Function HexLong_Chk( _
    ByVal strData As String, Optional ByVal lngDefault As Long = 0&) As Long

    Dim lngRet  As Long
    Dim strWork As String

    lngRet& = lngDefault&

    strWork$ = Trim$(strData$)
    If HexCheck%(strWork$) = 1 Then

        lngRet& = CLng("&h" & strWork$)
    End If

    HexLong_Chk& = lngRet&

End Function
'----------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncGetRecipeTextFileData
' 機  能：INIﾌｧｲﾙからテキストデータを読み込む
' 引  数：無し
' 戻り値：Integer : 正常時:0, ｴﾗｰ時:n
' status：複数ﾚｼﾋﾟ(6inch,8inch)対応修正
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncGetRecipeTextFileData() As Integer

    Dim intLp1          As Integer
    Dim intRet          As Integer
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
    Dim intRcpType      As Integer
    Dim intRcpTypeNum   As Integer
    Dim intTextLen      As Integer
    Dim intFileNum      As Integer
    Dim lngCount        As Long
    Dim lngPos          As Long
    Dim lngMax          As Long
    Dim lngLp           As Long
    Dim strWork         As String
    Dim strMes          As String
    Dim strTextFile     As String
    Dim strSection      As String
    Dim strEntry        As String
    Dim strLog          As String
    Dim blnAns          As Boolean
    Dim typText         As RecipeListTextType
    Dim pOpal           As New OpalClass
    Dim pFile           As New StringListClass
    Dim pLine           As New StringListClass
    '
    strLog$ = "fncGetRecipeTextFileData"
    '
    Call Err.Clear
    On Error GoTo ErrExit

    ' *** 変数初期化処理
    intMax% = g_typSystemParam.typEq.intEqCount%
    Erase m_typRecipeListText()
    ReDim m_typRecipeListText(FRM_AREAMIN% To FRM_AREAMAX%, FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%)
    intRcpTypeNum% = g_typSystemParam.typRecipe.intRecipeTypeCount%
    Erase g_typRecipeData
    ReDim g_typRecipeData(DEFP_RECIPE_MIN% To DEFP_RECIPE_MAX% * intRcpTypeNum%)
    Erase m_typRecipeListIndex.strTypeName$
    ReDim m_typRecipeListIndex.strTypeName$(1 To intRcpTypeNum%)
    '
    Erase m_typRecipeListIndex.intItemTotal%
    ReDim m_typRecipeListIndex.intItemTotal%(1 To intRcpTypeNum%)
    Erase m_typRecipeListIndex.intItemValid%
    ReDim m_typRecipeListIndex.intItemValid%(1 To intRcpTypeNum%)
    
    ' Text Inifile名 取得
    strTextFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST1_DIR$ & SYS_TEXT_INI$

    ' 配列準備(最大数で一括準備)
    ReDim m_typRecipeListIndex.intFileNo%(FRM_AREAMIN% To FRM_AREAMAX%)
    ReDim m_typRecipeListIndex.intTypeNo%(FRM_AREAMIN% To FRM_AREAMAX%)
    ReDim m_typRecipeListIndex.strAreaType$(FRM_AREAMIN% To FRM_AREAMAX%)
    ReDim m_typRecipeListIndex.strFileNames$(FRM_AREAMIN% To FRM_AREAMAX%)
    '
    For intLp1% = FRM_AREAMIN% To FRM_AREAMAX%
        strSection$ = "[RECIPELIST]"
        strEntry$ = "TEXT" & Format$(intLp1% - 1, "00")
        strWork$ = Trim$(GetIniFileEntry$(strTextFile$, strSection$, strEntry$))
        
        ' 読込ﾃﾞｰﾀをﾘｽﾄに取り込み
        Call pLine.Clear
        pLine.CommaText$ = strWork$
        Call pLine.SetTrim
        
        ' 読込ﾃﾞｰﾀ数の確認
        If pLine.Count& = E_RcpListText.erl_EndPoint& Then
            ' 読み込み値のｾｯﾄ
            intFileNum% = pOpal.CIntDef(pLine.Strings$(E_RcpListText.erl_intFileNo&), 0)
            intRcpType% = pOpal.CIntDef(pLine.Strings$(E_RcpListText.erl_intTypeNo&), 0)
            If (intFileNum% = 1 And 0 < intRcpType% And intRcpType <= intRcpTypeNum%) And (pLine.Strings$(E_RcpListText.erl_strFileName&) <> "") Then
                intCount% = intCount% + 1
                ' m_typRecipeListIndex構造体にﾃﾞｰﾀをｾｯﾄ
                m_typRecipeListIndex.intFileNo%(intCount%) = intFileNum%
                m_typRecipeListIndex.intTypeNo%(intCount%) = intRcpType%
                If m_typRecipeListIndex.strTypeName$(intRcpType%) = "" Then
                    ' ﾚｼﾋﾟ種別名は初回のみｾｯﾄ
                    m_typRecipeListIndex.strTypeName$(intRcpType%) = pLine.Strings$(E_RcpListText.erl_strTypeName&)
                End If
                m_typRecipeListIndex.strAreaType$(intCount%) = pLine.Strings$(E_RcpListText.erl_strAreaType&)
                m_typRecipeListIndex.strFileNames$(intCount%) = pLine.Strings$(E_RcpListText.erl_strFileName&)
            End If
        Else
            Exit For
        End If
    Next intLp1%
    '
    ' 配列数修正(有効ﾚｼﾋﾟ数分に修正)
    m_typRecipeListIndex.intFileMaxCount% = intCount%
    ReDim Preserve m_typRecipeListIndex.intFileNo%(FRM_AREAMIN% To intCount%)
    ReDim Preserve m_typRecipeListIndex.intTypeNo%(FRM_AREAMIN% To intCount%)
    ReDim Preserve m_typRecipeListIndex.strAreaType$(FRM_AREAMIN% To intCount%)
    ReDim Preserve m_typRecipeListIndex.strFileNames$(FRM_AREAMIN% To intCount%)
    
    intRet% = 0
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
            & SYS_REC_TEXT_DIR$ & m_typRecipeListIndex.strFileNames$(intLp1%)
        blnAns = pFile.LoadFromFile(strTextFile$)
        If Not blnAns Then
            ' ﾚｼﾋﾟ読込失敗
            intErr1% = -1
            GoTo L_fncGetRecipeTextFileData_Exit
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
                strWork$ = Left$(strWork$, lngPos& - 1)
            End If
            If Trim(strWork$) <> "" Then
                ' 有効ﾃﾞｰﾀ有り
                pLine.CommaText$ = strWork$
                If pLine.Count& <> E_RcpTextCol.etc_EndPoint Then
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
                strWork$ = StrConv(strWork$, vbFromUnicode)
                If LenB(strWork$) > DEF_RECIPE_TEXTLEN% Then
                    intTextLen% = -100                                  ' 2byte文字Check error
                    Exit Do
                End If

                If (intErr2% < 0) Or (Err.Number <> 0&) Then
                    intErr3% = -1
                    Exit Do
                End If
            End If
            lngLp& = lngLp& + 1
        Loop

        ' テキストファイル変換エラー判定
        If (intErr1% < 0) Or (intErr2% < 0) Or (intErr3% < 0) _
        Or (Err.Number <> 0&) Or (intTextLen% <> 0) Then

            ' エラー発生ヵ所記憶
            strWork$ _
                = m_typRecipeListIndex.strFileNames$(intTextNo%) _
                & " Line : " & Format$(intLineCount%) _
                & " TextE : " & typText.strOtherTextE$

            If intTextLen% <> 0 Then
                intRet% = 2

                    strMes$ = "Alarm text contents error. " & strWork$
                GoSub L_Err
            End If

            If (intErr1% < 0) Or (Err.Number <> 0&) Then
                    strMes$ = "Alarm text file read error. " & strWork$
                GoSub L_Err
            End If

            If (intErr2% < 0) Or (intErr3% < 0) Then

                strMes$ = "Alarm text data convert error. " & strWork$

                GoSub L_Err
            End If

            intRet% = 2
            GoTo L_fncGetRecipeTextFileData_Exit
        End If

        If intErr4% < 0 Then
            ' 数が多すぎる
            intRet% = 5
        End If
        
        ' ﾌｧｲﾙ毎の全ｱｲﾃﾑ数を保存
        intRcpType% = m_typRecipeListIndex.intTypeNo%(intLp1%)
        m_typRecipeListIndex.intItemTotal%(intRcpType%) = m_typRecipeListIndex.intItemTotal%(intRcpType%) + intTextCount%
        m_typRecipeListIndex.intItemValid%(intRcpType%) = m_typRecipeListIndex.intItemValid%(intRcpType%) + intUseCount%
        
    Next intLp1%

L_fncGetRecipeTextFileData_Exit:
    
    On Error GoTo 0
    If intRet% <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & intRet% & "]", True)
    End If
    fncGetRecipeTextFileData = intRet%

Exit Function

LTextDataSet:

    ' テキスト項目設定
                                                                                ' FileNo.
    typText.strFileNo$ = Format$(m_typRecipeListIndex.intFileNo%(intTextNo%), "00")
                                                                                ' グループ
    typText.strAreaType$ = LengthLeft$(m_typRecipeListIndex.strAreaType$(intTextNo%) & Space$(15), 15)
                                                                                ' ファイル名
    typText.strFileName$ = LengthLeft$(m_typRecipeListIndex.strFileNames$(intTextNo%) & Space$(26), 26)
    
    typText.strNo$ = LengthLeft$(pLine.Strings$(E_RcpTextCol.etc_strDeviceNo), 4)                            ' A
    typText.strAt$ = LengthLeft$(pLine.Strings$(E_RcpTextCol.etc_strAt), 1)                                  ' B
    If typText.strAt$ <> "@" Then
        intUseCount% = intUseCount% + 1
    End If
    typText.strNameTextE$ = LengthLeft$(pLine.Strings$(E_RcpTextCol.etc_strFuncName), 15)                    ' C
    typText.strNameTextJ$ = LengthLeft$(pLine.Strings$(E_RcpTextCol.etc_strFuncName), 15)                    ' C
    typText.strOtherTextE$ = LengthLeft$(pLine.Strings$(E_RcpTextCol.etc_strOthrName), DEF_RECIPE_TEXTLEN%)  ' D
    typText.strOtherTextJ$ = LengthLeft$(pLine.Strings$(E_RcpTextCol.etc_strOthrName), DEF_RECIPE_TEXTLEN%)  ' D
    typText.strUnit$ = LengthLeft$(pLine.Strings$(E_RcpTextCol.etc_strUnit), 15)                             ' E
    typText.intEdit% = pOpal.CIntDef%(pLine.Strings$(E_RcpTextCol.etc_intEdit))                               ' F
    typText.intShow% = pOpal.CIntDef%(pLine.Strings$(E_RcpTextCol.etc_intShow))                               ' G
    typText.lngMin& = pOpal.CLngDef&(pLine.Strings$(E_RcpTextCol.etc_lngMin))                                 ' H
    typText.lngMax& = pOpal.CLngDef&(pLine.Strings$(E_RcpTextCol.etc_lngMax))                                 ' I
    typText.intDigit% = pOpal.CIntDef%(pLine.Strings$(E_RcpTextCol.etc_intDigit))                             ' J
    typText.intSetLAddr% = pOpal.CIntDef%(pLine.Strings$(E_RcpTextCol.etc_intLAddr))                          ' K
    typText.intSetUAddr% = pOpal.CIntDef%(pLine.Strings$(E_RcpTextCol.etc_intUAddr))                          ' L
    
    With typText
    .strRange = fncCreateRangeData(.lngMin, .lngMax, pLine.Strings$(E_RcpTextCol.etc_intDigit), .strUnit)
    End With

    typText.lngItemNo& = lngCount&

    ' Textの設定
    If m_typRecipeListIndex.intFileNo%(intTextNo%) > 0 Then
        m_typRecipeListText(intTextNo%, intTextCount%) = typText
    End If
Return

L_Err:

        intResult% = MsgBox(strMes$, vbOKOnly, "SYSTEM INIT ERROR MESSAGE")
Return

ErrExit:
    ' ｴﾗｰﾛｸﾞ保存
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo L_fncGetRecipeTextFileData_Exit
End Function
'----------------------------------------------------------------------------

' RangeData作成関数
Private Function fncCreateRangeData(ByVal lngMin As Long, ByVal lngMax As Long, _
                                    ByVal strDigit As String, ByVal strUnit As String) As String

    Dim strMin      As String
    Dim strMax      As String
    Dim strRet      As String
    Dim sngMin      As Single
    Dim sngMax      As Single
    Dim intDigit    As Integer
    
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
' 関数名：RecipeDataInit
' 機  能：レシピデータ初期化
' 引  数：RecipeDataType : 初期化対象ﾃﾞｰﾀ
' status：ﾁｪｯｸ済
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub RecipeDataInit(ByRef typRecipeData As RecipeDataType)

    Dim intDigit            As Integer
    Dim intWordNum          As Integer
    Dim lngValue            As Long
    Dim strValue            As String               ' 表示値ワーク
    Dim intMax              As Integer
    Dim intRcpItemLp        As Integer
    Dim intRcpFileLp        As Integer
    Dim strLog              As String

    strLog$ = "RecipeDataInit"
    
    On Error Resume Next

    ' 初期Data作成
    typRecipeData.strRecipeID$ = ""
    
    ReDim typRecipeData.strRecipeData$(FRM_AREAMIN% To FRM_AREAMAX%, FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%)
    intMax% = m_typRecipeListIndex.intFileMaxCount%
    For intRcpFileLp% = 1 To intMax%
        For intRcpItemLp% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
            If m_typRecipeListText(intRcpFileLp%, intRcpItemLp%).strNo$ = "" Then
                ' 以降ﾃﾞｰﾀ無し
                Exit For
            End If
            intDigit% = m_typRecipeListText(intRcpFileLp%, intRcpItemLp%).intDigit%                         ' 小数点以下
            intWordNum% = m_typRecipeListText(intRcpFileLp%, intRcpItemLp%).intSetUAddr%                    ' Word数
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
            typRecipeData.strRecipeData$(intRcpFileLp%, intRcpItemLp%) = strValue$
        Next intRcpItemLp%
    Next intRcpFileLp%
    typRecipeData.strRecipeEntDate$ = ""
    
End Sub
'----------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RecipeDataAllFileRead
' 機  能：レシピデータ読込(ALL)
' 引  数：無し
' status：複数ﾚｼﾋﾟ(6inch,8inch)対応修正
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub RecipeDataAllFileRead()

    Dim intIp2              As Integer
    Dim pData               As RecipeDataType
    Dim typRecipeData       As RecipeDataType
    Dim typRecipeDataW      As RecipeDataType
    Dim strFileName         As String
    Dim strValue            As String               ' 表示値ワーク
    Dim lngRcpMax           As Long
    Dim lngRcpLp            As Long
    Dim lngRcpCount         As Long
    Dim lngTypeNum          As Long
    Dim lngPrvType          As Long
    Dim intDiff             As Integer
    Dim blnAns              As Boolean
    Dim lngAns              As Long
    Dim strLog              As String
    Dim strLogDesc          As String
    Dim pFile               As New StringListClass
    Dim pLine               As New StringListClass

    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "RecipeDataAllFileRead"

    ' レシピデータ初期化
    Call RecipeDataInit(typRecipeDataW)

    lngRcpMax& = fncGetMaxRecipeCount&
    For lngRcpLp& = DEFP_RECIPE_MIN% To lngRcpMax&
        ' 変数初期化
        typRecipeData = typRecipeDataW
        pData = typRecipeDataW
        strFileName$ = SYS_RECIPE_DIR & "Recipe" & Format$(lngRcpLp&, "000") & ".Dat"
        '
        If Len(Trim$(Dir$(strFileName$, 0))) > 0 Then
            Call pFile.Clear
            ' レシピファイル一括読込
            blnAns = pFile.LoadFromFile(strFileName$)
            If blnAns Then
                ' レシピ種別番号の取得
                lngAns& = RecipeTypeGetByRcpNum&(lngRcpLp&, lngTypeNum&)
                If lngAns& <> 0 Then
                    strLogDesc$ = "RecipeTypeGetByRcpNum: Lp:[" & lngRcpLp& & "], Ans:[" & lngAns& & "]"
                    GoTo ExitSub
                End If
                
                ' ﾚｼﾋﾟ種別番号が前回と違う場合,一致するﾚｼﾋﾟ数をｶｳﾝﾄ
                If lngTypeNum& <> lngPrvType& Then
                    intDiff = -1
                    lngRcpCount& = 0
                    For intIp2% = 1 To m_typRecipeListIndex.intFileMaxCount%
                        If m_typRecipeListIndex.intTypeNo%(intIp2%) = lngTypeNum& Then
                            lngRcpCount& = lngRcpCount& + 1
                            If intDiff% < 0 Then
                                ' 差分値を保存
                                intDiff% = intIp2% - 1
                            End If
                        End If
                    Next intIp2%
                    ' ﾚｼﾋﾟﾀｲﾌﾟ番号を保存
                    lngPrvType& = lngTypeNum&
                End If
                
                ' Data読込
                Call pFile.SetTrim
                intIp2% = 0
                Do While intIp2% < pFile.Count&
                    strValue$ = pFile.Strings(intIp2%)
                    If intIp2% = 0 Then                      ' 1行目
                        ' RecipeID読込
                        typRecipeData.strRecipeID$ = strValue$
                    ElseIf intIp2% = pFile.Count& - 1 Then    ' 最終行
                        ' 最終更新日読込
                        typRecipeData.strRecipeEntDate$ = strValue$
                    Else                                    ' その他の行
                        ' CSV行読込
                        Call pLine.Clear
                        pLine.CommaText = strValue$
                    End If
                    ' CSV行の分割
                    If 0 < intIp2% And intIp2% <= lngRcpCount& Then
                        ' RecipeData読込
                        blnAns = SetValueList(lngTypeNum&, intIp2%, pLine, typRecipeData, False, False)
                        If Not blnAns Then
                            ' 値ｾｯﾄ失敗
                            Call zsubLog(strLog$, "SetValueList: RcpNo:[" & lngRcpLp& & "], FilePos:[" & intIp2% & "]", True)
                        End If
                    End If
                    intIp2% = intIp2% + 1
                Loop
            Else
                ' ﾌｧｲﾙ読込失敗
                Call zsubLog(strLog$, "pFile.LoadFromFile: FileName:[" & strFileName$ & "]", True)
            End If
        End If
        g_typRecipeData(lngRcpLp&) = typRecipeData
    Next lngRcpLp&
    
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

Public Function SetValueList(ByVal intRcpType As Integer, _
                             ByVal intFileNum As Integer, _
                             ByRef pList As StringListClass, _
                             ByRef pData As RecipeDataType, _
                    Optional ByVal blnRangeCheck As Boolean = False, _
                    Optional ByVal blnExceptAt As Boolean = False) As Boolean

    Dim blnRet              As Boolean
    Dim intMax              As Integer
    Dim intLp               As Integer
    Dim intPos              As Integer
    Dim intCounter          As Integer
    Dim intDigit            As Integer
    Dim intWordNum          As Integer
    Dim intPeriodLoc        As Integer              ' 小数点設定場所記憶用
    Dim lngValue            As Long
    Dim strValue            As String               ' 表示値ワーク
    Dim strLog              As String
    Dim pOpal               As New OpalClass

    Call Err.Clear
    
    strLog$ = "SetValueList"
    blnRet = False
    
    ' ﾚｼﾋﾟ種別番号にﾏｯﾁしたﾌｧｲﾙ番号を取得する
    intCounter% = 0
    For intLp% = 1 To m_typRecipeListIndex.intFileMaxCount%
        If m_typRecipeListIndex.intTypeNo%(intLp%) = intRcpType Then
            intPos = intCounter% + intFileNum
            Exit For
        Else
            intCounter% = intCounter% + 1
        End If
    Next intLp%

    ' ﾘｽﾄﾃﾞｰﾀを対象構造体へｾｯﾄする
    intMax% = pOpal.CIntDef(pList.Count&)
    For intLp% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
        strValue$ = ""
        If intMax% < intLp% Then
            ' pList.Count& の範囲外
            blnRet = True   ' 完了
            Exit For
        Else
            ' pList.Count& の範囲内
            strValue$ = pList.Strings$(intLp% - 1)
            intDigit% = m_typRecipeListText(intPos%, intLp%).intDigit%          ' 小数点以下
            intWordNum% = m_typRecipeListText(intPos%, intLp%).intSetUAddr%     ' Word数
            If (intWordNum% = 1) Or (intWordNum% = 2) Then
                intPeriodLoc% = InStr(strValue$, ".")                           ' 小数点位置取得
                If intPeriodLoc% <> 0 Then
                    ' 小数点を外す
                    strValue$ = Left$(strValue$, intPeriodLoc% - 1) & Mid$(strValue$, intPeriodLoc% + 1)
                End If
                If DegitCheck2(strValue$) Then
                    ' 数値チェック
                    lngValue& = pOpal.CLngDef(strValue$)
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
                strValue$ = Trim$(strValue$)
                If Len(strValue$) > (intWordNum% * 4) Then
                    strValue$ = Left$(strValue$, intWordNum% * 4)
                End If
            End If
        End If
        pData.strRecipeData$(intFileNum%, intLp%) = strValue$
        If intLp% = FRM_TEXTLINEMAX% Then
            blnRet = True
        End If
    Next intLp%

    SetValueList = blnRet

End Function



Public Function fncGetMaxRecipeCount() As Long
    Dim lngRet As Long
    lngRet& = DEFP_RECIPE_MAX% * g_typSystemParam.typRecipe.intRecipeTypeCount%
    If lngRet& < 1 Then
        lngRet& = DEFP_RECIPE_MAX%
    End If
    fncGetMaxRecipeCount& = lngRet&
End Function

' ---------------------------------------------------------------------------
' 関数名：fncGetRcpIdList
' 機  能：指定されたﾓｰﾄﾞのﾚｼﾋﾟﾘｽﾄを作成する
' 引  数：Integer         : ｳｪﾊﾓｰﾄﾞ番号
' 　  　：StringListClass : ﾚｼﾋﾟIDﾘｽﾄ
' 戻り値：Long            : 結果 , 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Public Function fncGetRcpIdList(ByVal intMode As Integer, _
                                ByRef pList As StringListClass) As Long
    
    Dim lngRet      As Long
    Dim lngLp       As Long
    Dim lngMax      As Long
    Dim lngType     As Long
    Dim strRcpID    As String
    Dim strLog      As String
    Dim pLine       As New StringListClass
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "fncGetRcpIdList"
    lngRet& = -1
    
    If pList Is Nothing Then
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    If intMode% < 1 Then
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    lngMax& = RecipeFileControl.fncGetMaxRecipeCount&
    Call pList.Clear
    Do Until lngMax& < lngLp&
        Call RecipeFileControl.RecipeTypeGetByRcpNum&(lngLp&, lngType&)
        If lngType& = intMode% Then
            ' ﾓｰﾄﾞが一致した
            strRcpID$ = g_typRecipeData(lngLp&).strRecipeID$
            If Trim$(strRcpID$) <> "" Then
                ' ﾚｼﾋﾟIDがあり未使用ﾚｼﾋﾟではない
                Call pLine.Clear
                Call pLine.Add&(CStr(lngLp&))   ' RecipeNum
                Call pLine.Add&(strRcpID$)
                Call pLine.Add&(g_typRecipeData(lngLp&).strRecipeEntDate$)
                Call pList.Add&(pLine.CommaText$)
            End If
        End If
        lngLp& = lngLp& + 1
    Loop
    
    lngRet& = 0
    
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], Mode:[" & intMode% & "], Lp:[" & lngLp& & "]", True)
    End If
    On Error GoTo 0
    fncGetRcpIdList& = lngRet&
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function


Public Sub RecipeDataFileWrite(ByVal intRecipeNo As Integer, _
                               ByVal intTypeNo As Integer, _
                      Optional ByVal strFileName As String = "", _
                      Optional ByVal blnEndDate As Boolean = True, _
                      Optional ByVal blnDataID As Boolean = True)
    
    Dim intIp1              As Integer
    Dim intIp2              As Integer
    Dim intIp3              As Integer
    Dim intDiff             As Integer
    Dim lngMax              As Long
    Dim lngAns              As Long
    Dim blnFileExists       As Boolean
    Dim blnAns              As Boolean
    Dim strVid              As String
    Dim strTemp             As String
    Dim strLog              As String
    Dim typRecipeData       As RecipeDataType
    Dim pOpal               As New OpalClass
    Dim pList               As New StringListClass
    Dim pLine               As New StringListClass
    Dim pFile               As New StringListClass
    '
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "RecipeDataFileWrite"
    lngMax& = fncGetMaxRecipeCount&
    
    If (intRecipeNo% < 1) Or (lngMax& < intRecipeNo%) Then
        ' ｲﾝﾃﾞｯｸｽ範囲外
        Exit Sub
    End If

    intIp1% = intRecipeNo%
        typRecipeData = g_typRecipeData(intIp1%)
        
        pFile.Clear
        
        ' テキストファイル名取得
        If strFileName = "" Then
            strFileName$ = SYS_RECIPE_DIR & "Recipe" & Format$(intIp1%, "000") & ".Dat"
        End If
        Call pFile.Add(typRecipeData.strRecipeID$) ' RecipeIDを保存
        
        intDiff% = 0
        
        ' RecipeData保存
        For intIp2% = 1 To m_typRecipeListIndex.intFileMaxCount%
            If m_typRecipeListIndex.intTypeNo%(intIp2%) = intTypeNo% Then
                ' 対象ﾃﾞｰﾀ (ﾚｼﾋﾟ種別番号が一致)
                If intDiff% = 0 And intRecipeNo% > DEFP_RECIPE_MAX% Then
                    intDiff% = intIp2% - 1
                End If
                Call pLine.Clear
                For intIp3% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
                    strTemp$ = typRecipeData.strRecipeData$(intIp2% - intDiff%, intIp3%)
                    If strTemp$ = "" Then
                        Exit For
                    Else
                        Call pLine.Add(strTemp$)
                    End If
                Next intIp3%
                Call pFile.Add(pLine.CommaText) ' RecipeDataを保存
            End If
        Next intIp2%

        ' 最終更新日保存
        If blnEndDate Then
            typRecipeData.strRecipeEntDate$ = Format(Now(), "yyyymmddhhnnss")
        End If
        strTemp$ = typRecipeData.strRecipeEntDate$
        
        Call pFile.Add(strTemp$) ' 更新日を保存
        blnFileExists = pOpal.ExistFile(strFileName$)
        blnAns = pFile.SaveToFile(strFileName$)  ' 一括書き込み
        If Not blnAns Then
            ' ﾌｧｲﾙ書き込み失敗
            Call zsubLog(strLog$, "pFile.SaveToFile: FileName:[" & strFileName$ & "]", True)
        
        Else
            If IsHostSupport() Then

                If blnFileExists Then
                    ' 既存編集
                    Call g_clsEventCtrl.HostEvent_RecipeEdit(typRecipeData.strRecipeID$)
                Else
                    ' 新規作成
                    Call g_clsEventCtrl.HostEvent_RecipeCreate(typRecipeData.strRecipeID$)
                End If
                
            End If
        End If

        ' ﾚｼﾋﾟﾃﾞｰﾀ更新のため追加
        Call RecipeDataAllFileRead
        Call frmRecipeEdit.RecipeDataRefresh
        
ExitSub:
    On Error GoTo 0
Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitSub
End Sub
'----------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RecipeDataFileDelete
' 機  能：レシピデータ削除
' 引  数：Integer : ﾚｼﾋﾟ番号
' status：ﾚｼﾋﾟ最大数修正対応
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub RecipeDataFileDelete(ByVal intRecipeNo As Integer)

    Dim typRecipeData       As RecipeDataType
    Dim strFileName         As String
    Dim lngMax              As Long
    Dim strLog              As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "RecipeDataFileDelete"
    lngMax& = fncGetMaxRecipeCount&
    '
    If (intRecipeNo% < 1) Or (lngMax& < intRecipeNo%) Then
        ' ｲﾝﾃﾞｯｸｽ範囲外
        Call zsubLog(strLog$, "RcpNum:[" & intRecipeNo% & "]", True)
        Exit Sub
    End If

    ' レシピデータ初期化
    Call RecipeDataInit(typRecipeData)
    
    strFileName$ = SYS_RECIPE_DIR & "Recipe" & Format$(intRecipeNo%, "000") & ".Dat"
    If Len(Trim$(Dir$(strFileName$, 0))) > 0 Then
        Kill strFileName$
    End If
    
    If IsHostSupport() Then
        ' レシピ削除報告
        Call g_clsEventCtrl.HostEvent_RecipeDelete(g_typRecipeData(intRecipeNo).strRecipeID$)
    End If
    
    g_typRecipeData(intRecipeNo%) = typRecipeData

    Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
End Sub
'----------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetRecipeData
' 機  能：PLCエリアにレシピデータセット
' 引  数：Boolean : ﾘﾐｯﾄﾌﾗｸﾞ最大値ﾌﾗｸﾞ
' status：ﾚｼﾋﾟ最大数修正対応
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetRecipeData(ByVal lngRcpNum As Long, ByVal intPortNo As Integer)

    Dim intIp2              As Integer
    Dim intIp3              As Integer
    Dim lngAddr             As Long
    Dim intPeriodLoc        As Integer              ' 小数点設定場所記憶用
    Dim lngValue            As Long
    Dim strValue            As String               ' 表示値ワーク
    
    Dim lngTypeNum          As Long
    Dim lngAns              As Long
    Dim intDataPos          As Integer
    Dim intDiff             As Integer
    Dim strLog              As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "SetRecipeData"
    
    ' ﾚｼﾋﾟ番号が無効な場合は何もしない
    If lngRcpNum& < 1 Then Exit Sub
    '
    lngAns& = RecipeTypeGetByRcpNum&(lngRcpNum&, lngTypeNum&)
    If lngAns& <> 0 Then
        Call zsubLog(strLog$, "RecipeTypeGetByRcpNum: Ans:[" & lngAns& & "], RcpNum:[" & lngRcpNum& & "]", True)
    End If

    For intIp2% = 1 To m_typRecipeListIndex.intFileMaxCount%
        If lngTypeNum& = m_typRecipeListIndex.intTypeNo%(intIp2%) Then
            ' 対象ﾃﾞｰﾀ (ﾀｲﾌﾟ番号が一致)
            If intDiff% = 0 And lngRcpNum& > DEFP_RECIPE_MAX% Then
                ' 初回のみｾｯﾄ
                intDiff% = intIp2% - 1
            End If
            intDataPos% = intIp2% - intDiff%
            If intDataPos% < 1 Or FRM_TEXTLINEMAX% < intDataPos% Then
                ' ﾚｼﾋﾟの種別番号がﾚﾝｼﾞ外
                Call zsubLog(strLog$, "Index number out of range:Ip2[" & intIp2% & "], DataPos:[" & intDataPos% & "]", True)
                Exit Sub
            End If
            
            
            
            '''' send d4000-4249
            '
            For intIp3% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
                If m_typRecipeListText(intIp2%, intIp3%).strNo$ = "" Then
                    Exit For
                End If
                With m_typRecipeListText(intIp2%, intIp3%)
                    If intPortNo% = 1 Then
                        ' Port1
                        lngAddr& = .intSetLAddr%
                        lngAddr& = lngAddr& And &HFFFF
                    Else
                        ' Port2
                        lngAddr& = .intSetLAddr%
                        lngAddr& = lngAddr& And &HFFFF
                    End If
                   If lngRcpNum& <> 0 Then
                        strValue$ = g_typRecipeData(lngRcpNum&).strRecipeData$(intDataPos%, intIp3%)
                   Else
                        strValue$ = ""
                   End If
                    ' 書込データセット
                    Select Case .intSetUAddr%
                    Case 1
                        ' 1ﾜｰﾄﾞ書込み
                        intPeriodLoc% = InStr(strValue$, ".")                           ' 小数点位置取得
                        If intPeriodLoc% <> 0 Then
                            strValue$ = Left$(strValue$, intPeriodLoc% - 1) & Mid$(strValue$, intPeriodLoc% + 1)
                        End If
                        lngValue& = CLng(strValue$)
                        Call subSetMelsecData_Word(lngAddr&, lngValue&)
                    Case 2
                        ' 2ﾜｰﾄﾞ書込み
                        intPeriodLoc% = InStr(strValue$, ".")                           ' 小数点位置取得
                        If intPeriodLoc% <> 0 Then
                            strValue$ = Left$(strValue$, intPeriodLoc% - 1) & Mid$(strValue$, intPeriodLoc% + 1)
                        End If
                        lngValue& = CLng(strValue$)
                        Call subSetMelsecData_DWord(lngAddr&, lngValue&)
                    Case Else
                    
                    
                    If lngAddr& >= 4209 And lngAddr& <= 4212 Then
'                        Call subSetMelsecData_Str_16(lngAddr&, .intSetUAddr%, strValue$)
                        Call subSetMelsecData_Str(lngAddr&, .intSetUAddr%, strValue$) ' 20230103 allen add
                    Else
                        Call subSetMelsecData_Str(lngAddr&, .intSetUAddr%, strValue$)
                        End If
                        
                    End Select
                    'steven [test]
                    If lngAddr = 4024 Then
                        frmMonitorMain.lblMonitor(2).Caption = "Finsh pos= " & lngValue
                    End If
                    'steven [test]
                End With
            Next intIp3%
        End If
    Next intIp2%
        
    On Error GoTo 0
    Exit Sub
ErrExit:
    If Err.Number <> 0 Then
        Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    End If
End Sub
'----------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RecipeLimitGet
' 機  能：FRM_AREAMIN%,FRM_AREAMAX%値を外部へ提供する
' 引  数：Boolean : ﾘﾐｯﾄﾌﾗｸﾞ最大値ﾌﾗｸﾞ
' 戻り値：Integer : ﾘﾐｯﾄﾌﾗｸﾞ True時:最大値, False時:最小値
' status：新規作成
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RecipeLimitGet(ByVal blnMax As Boolean, _
                         ByVal enmLimitType As e_RcpLimitType) As Integer
    Dim intRet As Integer
    intRet% = -1
    If blnMax Then
        If enmLimitType = e_RcpLimitType.elt_RcpArea Then
            intRet% = FRM_AREAMAX%
        ElseIf enmLimitType = e_RcpLimitType.elt_RcpTextLine Then
            intRet% = FRM_TEXTLINEMAX%
        ElseIf enmLimitType = e_RcpLimitType.elt_RcpListTextEnumEnd Then
            intRet% = CInt(E_RcpListText.erl_EndPoint)
        End If
    Else
        If enmLimitType = e_RcpLimitType.elt_RcpArea Then
            intRet% = FRM_AREAMIN%
        ElseIf enmLimitType = e_RcpLimitType.elt_RcpTextLine Then
            intRet% = FRM_TEXTLINEMIN%
        ElseIf enmLimitType = e_RcpLimitType.elt_RcpListTextEnumEnd Then
            intRet% = 1 ' とりあえず
        End If
    End If
    RecipeLimitGet% = intRet%
End Function

' ---------------------------------------------------------------------------
' 関数名：fncSaveCheckPpid
' 機  能：セーブチェック処理
' 引  数：String  : ﾁｪｯｸ対象ﾚｼﾋﾟID
' 　  　：Long　  : ﾚｼﾋﾟ番号(ﾁｪｯｸ除外番号)
' 　  　：String  : ｴﾗｰﾒｯｾｰｼﾞ
' 戻り値：Boolean : 成功時:True, 失敗時:False
' ---------------------------------------------------------------------------
Public Function fncSaveCheckPpid(ByVal strRcpID As String, _
                                 ByRef pErrInfo As RecipeErrInfo, _
                                 Optional ByVal lngRcpNum As Long = 0) As Boolean
    
    Dim blnRet          As Boolean
    Dim lngRcpLp        As Long     ' ﾚｼﾋﾟ番?用ﾙｰﾌﾟｶｳﾝﾀ
    Dim lngRcpMax       As Long     ' ﾚｼﾋﾟ番?最大値
    Dim strLog          As String
    Dim strLogDesc      As String
    '
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "fncSaveCheckPpid"
    lngRcpMax& = fncGetMaxRecipeCount&
    blnRet = False

    '
    If Trim$(strRcpID$) = "" Then

        ' RecipeID無し
            pErrInfo.strErrMessage$ = "Recipe ID isn't typed."

        strLogDesc$ = pErrInfo.strErrMessage$
        GoTo ExitFunc
    End If

    '
    For lngRcpLp& = 1 To lngRcpMax&

        If lngRcpNum& <> lngRcpLp& Then ' 自身の番?以外と比較する
            If UCase(Trim$(g_typRecipeData(lngRcpLp&).strRecipeID$)) = UCase(Trim$(strRcpID$)) Then
                ' RecipeID重複
                pErrInfo.strErrMessage$ = "The recipeID overlaps."
                pErrInfo.lngErrRowPos& = lngRcpLp&
                strLogDesc$ = pErrInfo.strErrMessage$
                GoTo ExitFunc
            End If
        End If

    Next lngRcpLp&

    blnRet = True
    
ExitFunc:

    If Not blnRet Then
        Call zsubLog(strLog$, strLogDesc$, True)
    End If

    On Error GoTo 0
    fncSaveCheckPpid = blnRet
    Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
End Function

'-----------------------------------------------------------------------
'
' ---------------------------------------------------------------------------
' 関数名：fncRecipeDataCheck
' 機  能：レシピデータチェック
' 引  数：無し
' 戻り値：Boolean : 成功時:True, 失敗時:False
' ---------------------------------------------------------------------------
Public Function fncRecipeDataCheck(ByVal m_lngCurRcpType As Long, _
                                   ByRef pData As RecipeDataType, _
                                   ByRef pErr As RecipeErrInfo, _
                                   Optional ByVal intValueLen As Integer = 0) As Boolean

    Dim intCount            As Integer
    Dim strInputData        As String   ' 入力データ一?記憶
    Dim strDigit            As String   ' 小?点以下一?記憶(Str)
    Dim strHex              As String   ' HEX?ード一?記憶(Str)
    Dim intWordNum          As Integer  ' Word?一?記憶(Integer)
    Dim strMin              As String   ' MIN値一?記憶(Str)
    Dim strMax              As String   ' MAX値一?記憶(Str)
    Dim strMessage          As String
    Dim blnRet              As Boolean
    Dim intItemLp           As Integer  ' ｱｲﾃﾑ?目ﾙｰﾌﾟｶｳﾝﾀ
    Dim intMasterLp         As Integer  ' ﾚｼﾋﾟ種別ｲﾝﾃﾞｯｸｽﾙｰﾌﾟｶｳﾝ?
    Dim intDataPos          As Integer  ' ﾚｼﾋﾟ種別ｲﾝﾃﾞｯｸ?ｨﾛｰｶ???p
    Dim intMin              As Integer
    Dim intMax              As Integer
    Dim lngAns              As Long
    Dim lngRcpType          As Long
    Dim strLog              As String
    Dim strLogDesc          As String
    Dim strFormat           As String
    Dim dblMin              As Double
    Dim dblMax              As Double
    
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "fncRecipeDataCheck"
    lngRcpType& = m_lngCurRcpType
    blnRet = False

    intMin% = RecipeFileControl.RecipeLimitGet(False, e_RcpLimitType.elt_RcpTextLine)
    intMax% = RecipeFileControl.RecipeLimitGet(True, e_RcpLimitType.elt_RcpTextLine)

    '
    For intMasterLp% = 1 To m_typRecipeListIndex.intFileMaxCount%
        intCount% = 0

        ' ﾚｼﾋﾟﾀｲﾌﾟ番?の一致するﾃﾞｰﾀが対象
        If lngRcpType& = m_typRecipeListIndex.intTypeNo%(intMasterLp%) Then

            For intItemLp% = intMin% To intMax%

                If m_typRecipeListText(intMasterLp%, intItemLp%).strNo$ = "" Then
                    ' 以下ﾃﾞｰﾀ無し
                    Exit For
                End If

                If m_typRecipeListText(intMasterLp%, intItemLp%).strAt$ <> "@" Then
                    intCount% = intCount% + 1
                    ' ｸﾞﾛｰﾊﾞ?????�ｲﾝﾃﾞｯｸｽをﾛｰｶﾙ用に変換
                    lngAns& = RecipeTopIdGetByRcpType&(intMasterLp%, intDataPos%)

                    If lngAns& <> 0 Then
                        strLogDesc$ = "RecipeTopIdGetByRcpType: Ans:[" & lngAns& & "]"
                        GoTo ExitFunc
                    End If

                    ' ﾃﾞｰﾀ(pData)には,ﾛｰｶﾙ用ｲﾝﾃﾞｯｸ?intDataPos%)を使用
                    strInputData$ = pData.strRecipeData$(intDataPos%, intItemLp%)

                    '
                    ' ﾏｽ?m_typRecipeListText)には,ｸﾞﾛｰﾊﾞ?pｲﾝﾃﾞｯｸ?intMasterLp%)を使用
                    With m_typRecipeListText(intMasterLp%, intItemLp%)
                        strDigit$ = CStr(.intDigit%)                                ' 小?点以下
                        strHex$ = "0"                                               ' BCD/HEX
                        ' Rep. 2015/10/06 by Y.Tanabe ***>
                        strMin$ = CStr(.lngMin&)                                    ' MIN値
                        strMax$ = CStr(.lngMax&)                                    ' MAX値
                        '                    If .intDigit% > 0 Then
                        '                        strFormat$ = "0." & String(.intDigit%, "0")
                        '                        dblMin = CDbl(.lngMin&) / 10 ^ (.intDigit%)
                        '                        dblMax = CDbl(.lngMax&) / 10 ^ (.intDigit%)
                        '                        strMin$ = Format(dblMin, strFormat$)      ' MIN値
                        '                        strMax$ = Format(dblMax, strFormat$)      ' MAX値
                        '                    Else
                        '                        strMin$ = CStr(.lngMin&)                                ' MIN値
                        '                        strMax$ = CStr(.lngMax&)                                ' MAX値
                        '                    End If
                        ' <***
                        intWordNum% = .intSetUAddr%                                 ' Word?
                    End With
                
                    ' 入力データチェック
'                    strInputData$ = fncCheckInputRcpData$(strInputData$, strDigit$, strHex$, intWordNum%, strMin$, strMax$, 7) 'billy 0215 marked

                    ' 入力データ判定
                    If strInputData$ = String$(7, "-") Then

                        With m_typRecipeListText(intMasterLp%, intItemLp%)
                            ' Rep. 2015/10/06 by Y.Tanabe **>
                            'strMessage$ = "The error in the range(" & Trim$(.strOtherTextJ$) & "=" & pData.strRecipeData$(intDataPos%, intItemLp%) & ": " & strMin$ & "-" & strMax$ & ")"
                            strMessage$ = "The error in the range" & vbCrLf & "(" & Trim$(.strOtherTextJ$) & "=" & pData.strRecipeData$(intDataPos%, intItemLp%) & ": " & strMin$ & "-" & strMax$ & ")"
                            ' <***
                        End With

                        With pErr
                            .intTopIndex% = intDataPos% - 1
                            .lngErrRowPos& = intCount%
                            .strErrMessage$ = strMessage$
                        End With

                        strLogDesc$ = strMessage$
                        GoTo ExitFunc
                    End If

                Else
                    ' Del. 2015/10/08 by Y.Tanabe ***>
                    '' "@"行もカウ?トする
                    'intCount% = intCount% + 1
                    ' <***
                End If

            Next intItemLp%

        End If

    Next intMasterLp%
    
    blnRet = True
    '
ExitFunc:

    If Not blnRet Then
        Call zsubLog(strLog$, strLogDesc$)
    End If

    On Error GoTo 0
    fncRecipeDataCheck = blnRet
    Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
End Function
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' 関数名：fncCheckInputRcpData
' 機  能：セルに入力された値が正しいか判定
' 引  数：String  : 入力値
' 　  　：String  : 桁数
' 　  　：String  : Hex値
' 　  　：Integer : ﾜｰﾄﾞ数
' 　  　：String  : 最小値
' 　  　：String  : 最大値
' 戻り値：String  : 正常時:入力された文字列(HEX入力時、小文字'abcdef'は大文字'ABCDEF"に変換)
' 　　　：        : 異常時:"----"
' status：ﾁｪｯｸ済
' ---------------------------------------------------------------------------
Public Function fncCheckInputRcpData( _
    strInputData As String, _
    strDigit As String, _
    strHex As String, _
    intWordNum As Integer, _
    Optional ByVal strMin As String = "", _
    Optional ByVal strMax As String = "", _
    Optional ByVal intValueLen As Integer = 1) As String
    '
    ' 定数宣言
    Const CHECK_STR10 As String = "0123456789."
    Const CHECK_STR16 As String = "0123456789ABCDEFabcdef"
    '
    Call Err.Clear
    On Error GoTo Err:
    '
    ' 変数宣言
    Dim lngStat             As Long
    Dim strRet              As String
    Dim intCounter          As Integer
    Dim intAscii            As Integer
    Dim intDigit            As Integer
    Dim intHex              As Integer
    Dim lngInteger          As Long
    Dim curDecimal          As Currency
    Dim curCheckNo          As Currency
    Dim curMax              As Currency
    Dim curMin              As Currency
    Dim strCheckStr         As String
    Dim strInteger          As String
    Dim strDecimal          As String
    Dim blnMi               As Boolean
    '
    lngStat& = -1                                       ' 初期値
    
    Dim tmp1 As Double
    Dim tmp2 As Double
    tmp1 = Val(strMax)
    
    If (intWordNum% = 1) Or (intWordNum% = 2) Then
        ' 入力文字チェック(数値)
        ' 小数点以下桁数取得
        intDigit% = CInt("0" & Trim$(strDigit$))
        '
        ' 小数点以下設定が4桁以上の場合は小数点以下0に補正
        If 4 < intDigit% Then
            intDigit% = 0
        End If
        '
        ' BCD/HEX設定取得
        intHex% = CInt("0" & Trim$(strHex$))
        '
        If intDigit% <> 0 And intHex% = 1 Then
            lngStat& = -2                               ' 小数点以下設定あり/HEX表示エラー
            GoTo ExitFunc
        End If
        '
        If intDigit% = 0 And Len(Trim$(strInputData$)) > (intValueLen% - 1) Then
            lngStat& = -3                               ' 小数点以下設定なし/入力桁数４桁以上エラー
            GoTo ExitFunc
        End If
        '
        ' HEX判定
        If intHex% <> 0 Then
            strInputData$ = Right$(String$(intValueLen% - 1, "0") & strInputData$, intValueLen%)
        End If
        '
        ' 入力文字チェック
        For intCounter% = 1 To Len(strInputData$)
            '
            strCheckStr$ = Mid$(strInputData$, intCounter%, 1)
            '
            ' BCD/16判定
            If intHex% = 0 Then
                '
                ' BCD
                If InStr(CHECK_STR10, strCheckStr$) = 0 Then
                    If (intCounter% = 1) And (strCheckStr$ = "-") Then
                        If Len(strInputData$) = 1 Then
                            lngStat& = -4               ' 入力文字エラー
                            GoTo ExitFunc
                        End If
                    Else
                        '
                        lngStat& = -5                   ' 入力文字エラー
                        GoTo ExitFunc
                        '
                    End If
                End If
                '
            Else
                ' 16
                If InStr(CHECK_STR16, strCheckStr$) = 0 Then
                    '
                    lngStat& = -6                       ' 入力文字エラー
                    GoTo ExitFunc
                    '
                End If
                '
            End If
            '
            ' 小文字判定
            intAscii% = Asc(strCheckStr$)
            If intAscii% >= 97 And intAscii% <= 102 Then
                ' 小文字→大文字変換
                intAscii% = intAscii% - 32
                strCheckStr$ = Chr$(intAscii%)
                '
            End If
            '
            strRet$ = strRet$ & strCheckStr$
            '
        Next intCounter%
        
        '
        ' 小数点判定
        If intDigit% <> 0 Then
            '
            curCheckNo@ = CCur(strRet$)                 ' 数値化
            '
            blnMi = False
            If 0 > curCheckNo@ Then
                curCheckNo@ = curCheckNo@ * -1
                blnMi = True
            End If
            lngInteger& = Fix(curCheckNo@)              ' 整数部抽出
            curDecimal@ = curCheckNo@ - lngInteger&     ' 小数部抽出
            '
            ' 整数部有効/無効判定
            If lngInteger& = 0 Then
                strInteger$ = "0"                       ' 整数部設定(無効)
            Else
                strInteger$ = Trim$(CStr(lngInteger&))  ' 整数部設定(有効)
            End If
            '
            strDecimal$ = Trim$(Mid$(CStr(curDecimal@), 3)) ' 小数部設定
            '
            ' 小数部桁数判定
            If Len(strDecimal$) > intDigit% Then
                lngStat& = -7                           ' 小数部桁オーバーフロー
                GoTo ExitFunc
            Else
                ' 整数部桁判定
'                '-----------billy 0215 marked----------------------
'                If Len(strInteger$) > intValueLen% - intDigit% - 1 Then
'                    lngStat& = -8                       ' 整数部桁オーバーフロー
'                    GoTo ExitFunc
'                End If
'                '-----------billy 0215 marked----------------------
                '
                ' 小数部'0'フィル
                strDecimal$ = Left$(strDecimal$ & String$(intDigit%, "0"), intDigit%)                '
            End If
            '
            
            strRet$ = strInteger$ & "." & strDecimal$   ' 設定値設定
            
            If blnMi Then
                strRet$ = "-" & strRet$
            End If
            '
        Else
            '
            ' 整数項目に小数が入力されている場合の判定
            If InStr(strRet$, ".") <> 0 Then
                '
                lngStat& = -9                           ' 小数部桁数エラー
                GoTo ExitFunc
                '
            End If
            ' HEX判定
            If intHex% <> 0 Then
                lngInteger& = CLng("&H0" & strRet$)     ' 変換出来なければError
            Else
                lngInteger& = CLng(strRet$)             ' 変換出来なければError
                strRet$ = Trim$(CStr(strRet$))          ' 整数部設定
            End If
            '
        End If
        '
        ' Max/Min判定
        If (strMin$ <> "") Or (strMax$ <> "") Then
            curCheckNo@ = CCur(strRet$)                 ' 数値化
            curMin@ = CCur(strMin$)                     ' 数値化
            curMin@ = curMin@ / (10& ^ intDigit%)
            curMax@ = CCur(strMax$)                     ' 数値化
            curMax@ = curMax@ / (10& ^ intDigit%)
            '-----------------billy 0215----------------------
'            If (curMin@ <= Val(strInputData)) And (Val(strInputData) <= curMax@) Then
'                If Len(strOrginal) = Len(strInputData) Then
'                    strRet$ = strInputData
'                    boolOK = True
'                Else
'                    If InStr(1, strInputData, ".") > 0 Then
'                        Dim tmp11() As String
'                        Dim tmp12() As String
'
'                        tmp11 = Split(strInputData, ".")
'                        If Val(tmp11(0)) < curMax@ Then
'                            If InStr(1, strOrginal, ".") > 0 Then
'                                tmp12 = Split(strOrginal, ".")
'
'                                If Len(tmp12(1)) <> Len(tmp11(1)) Then
'                                    strRet$ = strOrginal
'                                    boolOK = False
'                                Else
'                                    strRet$ = strInputData
'                                    boolOK = True
'                                End If
'                            Else
'
'                            End If
''                            strRet$ = strInputData
''                            boolOK = True
'                        Else
'                            strRet$ = strOrginal
'                            boolOK = False
'                        End If
'                    Else
'                        If Val(strInputData) <= curMax@ Then
'                            If InStr(1, strOrginal, ".") > 0 Then
'                                strRet$ = strOrginal
'                                boolOK = False
'                            Else
'                                strRet$ = strInputData
'                                boolOK = True
'                            End If
'
'                        Else
'                            strRet$ = strOrginal
'                            boolOK = False
'                        End If
'
'                    End If
'
'                End If
'            'original code
            If (curMin@ <= curCheckNo@) And (curCheckNo@ <= curMax@) Then
            '---------------------billy 0215----------------------
            Else
                lngStat& = -10                          ' Max/Minエラー
                GoTo ExitFunc
            End If
        End If
    Else
        ' 入力文字チェック(文字)
        If Len(strInputData$) > (intWordNum% * 4) Then
            lngStat& = -11                              ' エラー
            GoTo ExitFunc
        End If
        If (InStr(1, strInputData$, "?") <> 0) Or (InStr(1, strInputData$, "*") <> 0) Then
            lngStat& = -12                              ' エラー
            GoTo ExitFunc
        End If
        
        strRet$ = strInputData$

    End If
    '
    lngStat& = 0                                        ' 正常完了
    '
ExitFunc:
    If lngStat& <> 0 Then
        ' Error LOG
        Call zsubLog("fncCheckInputRcpData", "Status:[" & lngStat& & "]", True)
        strRet$ = String$(intValueLen%, "-")
    End If
    On Error GoTo 0
    fncCheckInputRcpData$ = strRet$
Exit Function
    '
Err:
    Call zsubErrLog("fncCheckInputRcpData", Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' 関数名：RecipeDataSaveFunction
' 機  能：レシピデータ書込
' 引  数：Long : ﾚｼﾋﾟID
' 　  　：Long : ﾚｼﾋﾟﾃﾞｰﾀ構造体
' 戻り値：正常時:0, ｴﾗｰ時:n
' status：新規作成
' ---------------------------------------------------------------------------
Public Function RecipeDataSaveFunction(ByVal lngRcpNum As Long, _
                                       ByRef pData As RecipeDataType, _
                              Optional ByVal blnOpLog As Boolean = True) As Long

    Dim lngRet      As Long
    Dim lngRcpType  As Long
    Dim strRecipeID As String
    Dim strRecipeNo As String
    Dim lngMax      As Long
    Dim lngAns      As Long
    Dim strLog      As String
    Dim intAns      As Integer
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    strLog$ = "RecipeDataSaveFunction"
    lngRet& = -1
    
    ' ﾚｼﾋﾟID範囲ﾁｪｯｸ
    lngMax& = fncGetMaxRecipeCount&
    If lngRcpNum& < 1 Or lngMax& < lngRcpNum& Then
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    ' ﾃﾞｰﾀ保存
    g_typRecipeData(lngRcpNum&) = pData
    lngAns& = RecipeTypeGetByRcpNum(lngRcpNum&, lngRcpType&)
    If lngAns& <> 0 Then
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    ' ﾌｧｲﾙ保存
    Call RecipeDataFileWrite(lngRcpNum&, lngRcpType&, , , blnOpLog)
    
    ' ｵﾍﾟﾛｸﾞ保存
    strRecipeNo$ = Right$(String$(3, "0") & CStr(lngRcpNum&), 3)
    
    If blnOpLog Then
        intAns% = fncWriteOpLog("Recipe Save", _
                              "Recipe Save", _
                              "Edit recipe No/recipe ID: " & strRecipeNo$ & "/" & strRecipeID$, _
                              "Edit recipe No/recipe ID: " & strRecipeNo$ & "/" & strRecipeID$, _
                              "0", GetCurrentLoginUserName$, intNowBilingalFlag%)



    End If
                          
    lngRet& = 0

ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], RcpNo:[" & lngRcpNum& & "]", True)
    End If
    On Error GoTo 0
    RecipeDataSaveFunction& = lngRet&
End Function

' ---------------------------------------------------------------------------
' 関数名：RecipeTopIdGetByRcpType
' 機  能：cmbRecipeTopのｲﾝﾃﾞｯｸｽをﾚｼﾋﾟ種別用の配列番号に変換する
' 引  数：Long : ﾚｼﾋﾟの種別番号
' 　  　：Long : ﾚｼﾋﾟ構造体の配列番号
' 戻り値：正常時:0, ｴﾗｰ時:n
' status：新規作成
' ---------------------------------------------------------------------------
Public Function RecipeTopIdGetByRcpType(ByVal lngRcpTypeIndex As Long, _
                                        ByRef intRcpTopIndex As Integer) As Long

    Dim lngRet  As Long
    Dim lngMax  As Long
    Dim lngLp1  As Long
    Dim intPos  As Integer
    Dim intType As Integer
    Dim intVal  As Integer
    Dim strLog  As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    lngRet& = -1
    strLog$ = "RecipeTopIdGetByRcpType"
    intRcpTopIndex% = 0
    
    If intRcpTopIndex < 0 Then
        '
        GoTo ExitFunc
    End If
    
    lngMax& = m_typRecipeListIndex.intFileMaxCount%
    For lngLp1& = 1 To lngMax&
        intVal% = m_typRecipeListIndex.intTypeNo%(lngLp1&)
        If intType% = intVal% Then
            ' ﾚｼﾋﾟﾀｲﾌﾟ番号が同じならｶｳﾝﾄｱｯﾌﾟ
            intPos% = intPos% + 1
        Else
            ' ﾚｼﾋﾟﾀｲﾌﾟ番号が異なったらﾘｾｯﾄ
            intPos% = 1
            intType% = intVal%
        End If
        '
        If lngLp1& = lngRcpTypeIndex& Then
            ' 引数の番号と一致すれば終了
            intRcpTopIndex% = intPos%
            Exit For
        End If
    Next lngLp1&
    
    If 0 < intRcpTopIndex% Then
        ' 基底は1なので,0以下はｴﾗｰ
        lngRet& = 0
    End If
    
ExitFunc:
    On Error GoTo 0
    RecipeTopIdGetByRcpType& = lngRet&
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RecipeTypeGetByRcpNum
' 機  能：ﾚｼﾋﾟ番号を元にﾚｼﾋﾟ種別番号を取得する
' 引  数：Long : ﾚｼﾋﾟ番号
' 　  　：Long : ﾚｼﾋﾟ種別番号
' 戻り値：正常時:0, ｴﾗｰ時:n
' status：新規作成
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RecipeTypeGetByRcpNum(ByVal lngRcpNum As Long, _
                                      ByRef lngTypeNum As Long) As Long
    
    Dim lngRet  As Long
    Dim lngAns  As Long
    
    lngRet& = -1
    
    If 0 < lngRcpNum& Then
        lngAns& = lngRcpNum& \ (DEFP_RECIPE_MAX%)
        If lngAns& * DEFP_RECIPE_MAX% <> lngRcpNum& Then
            ' キリ番(DEFP_RECIPE_MAX*n)の時は何もしない
            lngAns& = lngAns& + 1
        End If
        lngTypeNum& = lngAns&
    End If
    
    lngRet& = 0
    
    RecipeTypeGetByRcpNum& = lngRet&
    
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
    
        strLog$ = strModName$ & "Error Occured"
    
     Call GS_LogError("RecipeFileControl." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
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
    
    Call GS_LogEvt("RecipeFileControl." & strLog$, blnErr)
    
End Sub

