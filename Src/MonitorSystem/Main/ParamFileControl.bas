Attribute VB_Name = "ParamFileControl"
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

Public Const DEFP_PARAM_MAX         As Integer = 100        ' パラメータ登録数
Public Const FRM_AREAMAX% = 16                             ' EQファイルの数
Public Const FRM_TEXTLINEMAX% = 100                        ' テキストファイル最大行数
'
Public Const FRM_AREAMIN           As Integer = 1          ' ﾚｼﾋﾟﾌｧｲﾙの基底番号
Public Const FRM_TEXTLINEMIN       As Integer = 1          ' ﾃｷｽﾄﾌｧｲﾙの基底番号

' Timer
' テキストファイルIndex構造定義
Public Type TimerIndexType
    intFileMaxCount     As Integer
    intFileNo()         As Integer
    strAreaType()       As String
    strFileNames()      As String
End Type
' テキストファイル構造定義
Public Type TimerTextType
    strFileNo           As String                           ' テキストをシリーズに格納する為ファイル番号を記憶
    strAreaType         As String                           ' グループ
    strFileName         As String                           ' ファイル名
    strNo               As String                           ' A
    strAt               As String                           ' B
    strOtherTextE       As String                           ' C
    strOtherTextJ       As String                           ' C
    strUnit             As String                           ' D
    intEdit             As Integer                          ' E
    intShow             As Integer                          ' F
    lngMin              As Long                             ' G
    lngMax              As Long                             ' H
    intDigit            As Integer                          ' I
    intSetLAddr         As Integer                          ' J
    lngItemNo           As Long                             ' Item No
    strRange            As String                           ' Range表示用
End Type
' Timer

' Mode
Private Const DEF_EQPARA_TEXTLEN    As Integer = 50         ' 装置パラメータテキスト長
Private Const DEF_TEACHING_TEXTLEN  As Integer = 50         ' ティーチングパラメータテキスト長
Private Const DEF_TIMER_TEXTLEN     As Integer = 40         ' タイマーパラメータテキスト長
Private Const DEF_EQPARA_ITEM       As Integer = 12         ' List Item Count(項目数/行)
Private Const DEF_TIMER_ITEM        As Integer = 10         ' List Item Count(項目数/行)
Private Const DEF_TEACHING_ITEM     As Integer = 13         ' List Item Count(項目数/行)

' テキストファイルIndex構造定義
Public Type ParameterIndexType
    intFileMaxCount     As Integer
    intFileNo()         As Integer
    strAreaType()       As String
    strFileNames()      As String
End Type

' テキストファイル構造定義
Public Type ParameterTextType
    strFileNo           As String                           ' テキストをシリーズに格納する為ファイル番号を記憶
    strAreaType         As String                           ' グループ
    strFileName         As String                           ' ファイル名
    strNo               As String                           ' A
    strAt               As String                           ' B
    strNameTextE        As String                           ' C
    strNameTextJ        As String                           ' C
    strOtherTextE       As String                           ' D
    strOtherTextJ       As String                           ' D
    strUnit             As String                           ' E
    intEdit             As Integer                          ' F
    intShow             As Integer                          ' G
    lngMin              As Long                             ' H
    lngMax              As Long                             ' I
    intDigit            As Integer                          ' J
    intSetLAddr         As Integer                          ' K
    intSetUAddr         As Integer                          ' L
    lngItemNo           As Long                             ' Item No
    strRange            As String                           ' Range表示用
End Type
' Mode

' Teaching
' テキストファイルIndex構造定義
Public Type TeachingIndexType
    intFileMaxCount     As Integer
    intFileNo()         As Integer
    strAreaType()       As String
    strFileNames()      As String
End Type

' テキストファイル構造定義
Public Type TeachingTextType
    strFileNo           As String                           ' テキストをシリーズに格納する為ファイル番号を記憶
    strAreaType         As String                           ' グループ
    strFileName         As String                           ' ファイル名
    strNo               As String                           ' A
    strAt               As String                           ' B
    strNameTextE        As String                           ' C
    strNameTextJ        As String                           ' C
    strFunctionTextE    As String                           ' D
    strFunctionTextJ    As String                           ' D
    strOtherTextE       As String                           ' E
    strOtherTextJ       As String                           ' E
    strUnit             As String                           ' F
    intEdit             As Integer                          ' G
    intShow             As Integer                          ' H
    lngMin              As Long                             ' I
    lngMax              As Long                             ' J
    intDigit            As Integer                          ' K
    intSetLAddr         As Integer                          ' L
    intSetUAddr         As Integer                          ' M
    lngItemNo           As Long                             ' Item No
    strRange            As String                           ' Range表示用
End Type
' Teaching

' テキストファイルIndex構造定義
Public Type ParamListIndexType
    intFileMaxCount     As Integer
    typTeachingIndex    As TeachingIndexType
    typParameterIndex   As ParameterIndexType
    typTimerIndex       As TimerIndexType
End Type

Public Type ParamListTextType
    strParamID                          As String
    typTeachingText()                   As TeachingTextType
    typTimerText()                      As TimerTextType
    typParameterText()                  As ParameterTextType
End Type

Public Type ParamDataType
    strParamID                  As String   ' パラメータ名
    strModeData()               As String
    strTeachingData()           As String
    strTimerData()              As String
    strParamEntDate             As String   ' 更新日
    intModeFrag                 As Integer  ' 6",8" Wafer Mode
End Type

Public Const DEFP_PARAMETER_MAX As Long = 100
Public g_typParamListIndex      As ParamListIndexType
Public g_typParamListText       As ParamListTextType
Public g_typParamData()         As ParamDataType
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
' INIﾌｧｲﾙからテキストデータを読み込む
Public Function fncGetEQParaTextFileData() As Integer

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
    Dim intTextLen      As Integer
    Dim lngCount        As Long
    Dim strWork         As String
    Dim strMes          As String
    Dim strLineText     As String
    Dim strTextFile     As String
    Dim strSection      As String
    Dim strEntry        As String
    Dim strConvData(1 To DEF_EQPARA_ITEM%) As String
    Dim strWorks()      As String
    Dim typFile         As T_TextFileAccessType
    Dim typText         As ParameterTextType

    Err.Clear: On Error Resume Next

    ' *** 変??期化??
    intMax% = g_typSystemParam.typEq.intEqCount%
    
    Erase g_typParamListText.typParameterText()
    ReDim g_typParamListText.typParameterText(1 To FRM_AREAMAX%, 1 To FRM_TEXTLINEMAX%)

    ' Text Inifile名 取得
    strTextFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST1_DIR$ & SYS_TEXT_INI$

    intCount% = 0

    For intLp1% = 1 To FRM_AREAMAX%
        strSection$ = "[EQPARAMETER]"
        strEntry$ = "TEXT" & Format$(intLp1% - 1, "00")
        strWork$ = Trim$(GetIniFileEntry$(strTextFile$, strSection$, strEntry$))

        Call ConvertCSVtoIndex(strWork$, strWorks$())

        If UBound(strWorks$()) = 3 Then

            strWorks$(1) = Trim$(strWorks$(1))
            strWorks$(2) = Trim$(strWorks$(2))
            strWorks$(3) = Trim$(strWorks$(3))

            If (DegitCheck%(strWorks$(1)) = 1) And (Len(strWorks$(3)) > 0) Then

                intCount% = intCount% + 1
                ReDim Preserve g_typParamListIndex.typParameterIndex.intFileNo(1 To intCount%) As Integer
                ReDim Preserve g_typParamListIndex.typParameterIndex.strAreaType(1 To intCount%) As String
                ReDim Preserve g_typParamListIndex.typParameterIndex.strFileNames(1 To intCount%) As String

                g_typParamListIndex.typParameterIndex.intFileMaxCount = intCount%
                g_typParamListIndex.typParameterIndex.intFileNo%(intCount%) = CInt(strWorks$(1))
                g_typParamListIndex.typParameterIndex.strAreaType$(intCount%) = Trim$(strWorks$(2))
                g_typParamListIndex.typParameterIndex.strFileNames$(intCount%) = Trim$(strWorks$(3))

            End If

        Else
            Exit For
        End If

    Next intLp1%

    intRet% = 0
    intTextLen% = 0
    lngCount& = 0&

    For intLp1% = 1 To intCount%
        intTextNo% = intLp1%
        intLineCount% = 0
        intTextCount% = 0

        ' Text読?
        typFile.FileName$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_PAR_TEXT_DIR$ & g_typParamListIndex.typParameterIndex.strFileNames$(intLp1%)
        typFile.FileMode% = C_TXREAD%
        intErr1% = TextFileOpen%(typFile)

        Do

            If EOF(typFile.FileNum%) Or (intErr1% < 0) Then Exit Do

            intLineCount% = intLineCount% + 1                           ' 行Counter加算
            Line Input #typFile.FileNum%, strLineText$                  ' 1行読み?む
            intErr2% = TextDataConvert%(strLineText$, strConvData$())   ' 1行を?目単位に分?する

            If intErr2% = 0 Then
                lngCount& = lngCount& + 1
                intTextCount% = intTextCount% + 1

                ' テキストファイ?最大行?Check
                If FRM_TEXTLINEMAX% < intTextCount% Then
                    intErr4% = -1
                    Exit Do
                End If

                GoSub LTextDataSet

                strWork$ = typText.strOtherTextE$
                strWork$ = StrConv(strWork$, vbFromUnicode)

                If LenB(strWork$) > DEF_EQPARA_TEXTLEN% Then
                    intTextLen% = -100                                  ' 2byte文?Check error
                    Exit Do
                End If

                If (intErr2% < 0) Or (Err.Number <> 0&) Then
                    intErr3% = -1
                    Exit Do
                End If
            End If

        Loop

        ' テキストファイ?変換エ?ー判定
        If (intErr1% < 0) Or (intErr2% < 0) Or (intErr3% < 0) Or (Err.Number <> 0&) Or (intTextLen% <> 0) Then

            ' エ?ー発生??記憶
            strWork$ = g_typParamListIndex.typParameterIndex.strFileNames$(intTextNo%) & " Line : " & Format$(intLineCount%) & " TextE : " & typText.strOtherTextE$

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
            GoTo L_fncGetEQParaTextFileData_Exit
        End If

        If intErr4% < 0 Then
            ' ?が多すぎる
            intRet% = 5
        End If

    Next intLp1%

L_fncGetEQParaTextFileData_Exit:

    fncGetEQParaTextFileData = intRet%

    Exit Function

LTextDataSet:

    ' テキスト?目設定
    ' FileNo.
    typText.strFileNo$ = Format$(g_typParamListIndex.typParameterIndex.intFileNo%(intTextNo%), "00")
    ' グ?ープ
    typText.strAreaType$ = LengthLeft$(g_typParamListIndex.typParameterIndex.strAreaType$(intTextNo%) & Space$(20), 20)
    ' ファイ?名
    typText.strFileName$ = LengthLeft$(g_typParamListIndex.typParameterIndex.strFileNames$(intTextNo%) & Space$(26), 26)

    typText.strNo = LengthLeft$(strConvData$(1), 4)                             ' A
    typText.strAt = LengthLeft$(strConvData$(2), 1)                             ' B
    typText.strNameTextE = LengthLeft$(strConvData$(3), 20)                     ' C
    typText.strNameTextJ = LengthLeft$(strConvData$(3), 20)                     ' C
    typText.strOtherTextE = LengthLeft$(strConvData$(4), DEF_EQPARA_TEXTLEN%)   ' D
    typText.strOtherTextJ = LengthLeft$(strConvData$(4), DEF_EQPARA_TEXTLEN%)   ' D
    typText.strUnit = LengthLeft$(strConvData$(5), 15)                          ' E
    typText.intEdit = CIntChk(strConvData$(6))                                  ' F
    typText.intShow = CIntChk(strConvData$(7))                                  ' G
    typText.lngMin = CLngChk2(strConvData$(8))                                  ' H
    typText.lngMax = CLngChk2(strConvData$(9))                                  ' I
    typText.intDigit = CIntChk(strConvData$(10))                                ' J
    typText.intSetLAddr = CIntChk(strConvData$(11))                             ' K
    typText.intSetUAddr = CIntChk(strConvData$(12))                             ' L

    With typText
        .strRange = fncCreateRangeData(.lngMin, .lngMax, strConvData$(10), .strUnit)
    End With

    typText.lngItemNo& = lngCount&

    ' Textの設定
    If g_typParamListIndex.typParameterIndex.intFileNo%(intTextNo%) > 0 Then
        g_typParamListText.typParameterText(intTextNo%, intTextCount%) = typText
    End If

    Return

L_Err:

    intResult% = MsgBox(strMes$, vbOKOnly, "SYSTEM INIT ERROR MESSAGE")
    Return

End Function
'----------------------------------------------------------------------------

' INIﾌｧｲﾙからテキストデータを読み込む
Public Function fncGetTeachingTextFileData() As Integer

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
    Dim intTextLen      As Integer
    Dim lngCount        As Long
    Dim strWork         As String
    Dim strMes          As String
    Dim strLineText     As String
    Dim strTextFile     As String
    Dim strSection      As String
    Dim strEntry        As String
    Dim strConvData(1 To DEF_TEACHING_ITEM%) As String
    Dim strWorks()      As String
    Dim typFile         As T_TextFileAccessType
    Dim typText         As TeachingTextType

    Err.Clear: On Error Resume Next

    ' *** 変??期化??
    intMax% = g_typSystemParam.typEq.intEqCount%
    
    Erase g_typParamListText.typTeachingText()
    ReDim g_typParamListText.typTeachingText(1 To FRM_AREAMAX%, 1 To FRM_TEXTLINEMAX%)

    ' Text Inifile名 取得
    strTextFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST1_DIR$ & SYS_TEXT_INI$

    intCount% = 0

    For intLp1% = 1 To FRM_AREAMAX%
        strSection$ = "[TEACHINGPARA]"
        strEntry$ = "TEXT" & Format$(intLp1% - 1, "00")
        strWork$ = Trim$(GetIniFileEntry$(strTextFile$, strSection$, strEntry$))

        Call ConvertCSVtoIndex(strWork$, strWorks$())

        If UBound(strWorks$()) = 3 Then

            strWorks$(1) = Trim$(strWorks$(1))
            strWorks$(2) = Trim$(strWorks$(2))
            strWorks$(3) = Trim$(strWorks$(3))

            If (DegitCheck%(strWorks$(1)) = 1) And (Len(strWorks$(3)) > 0) Then

                intCount% = intCount% + 1
                ReDim Preserve g_typParamListIndex.typTeachingIndex.intFileNo(1 To intCount%) As Integer
                ReDim Preserve g_typParamListIndex.typTeachingIndex.strAreaType(1 To intCount%) As String
                ReDim Preserve g_typParamListIndex.typTeachingIndex.strFileNames(1 To intCount%) As String

                g_typParamListIndex.typTeachingIndex.intFileMaxCount = intCount%
                g_typParamListIndex.typTeachingIndex.intFileNo%(intCount%) = CInt(strWorks$(1))
                g_typParamListIndex.typTeachingIndex.strAreaType$(intCount%) = Trim$(strWorks$(2))
                g_typParamListIndex.typTeachingIndex.strFileNames$(intCount%) = Trim$(strWorks$(3))
            End If

        Else
            Exit For
        End If

    Next intLp1%

    intRet% = 0
    intTextLen% = 0
    lngCount& = 0&

    For intLp1% = 1 To intCount%
        intTextNo% = intLp1%
        intLineCount% = 0
        intTextCount% = 0

        ' Text読?
        typFile.FileName$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_TEA_TEXT_DIR$ & g_typParamListIndex.typTeachingIndex.strFileNames$(intLp1%)
        typFile.FileMode% = C_TXREAD%
        intErr1% = TextFileOpen%(typFile)

        Do

            If EOF(typFile.FileNum%) Or (intErr1% < 0) Then Exit Do

            intLineCount% = intLineCount% + 1                           ' 行Counter加算
            Line Input #typFile.FileNum%, strLineText$                  ' 1行読み?む
            intErr2% = TextDataConvert%(strLineText$, strConvData$())   ' 1行を?目単位に分?する

            If intErr2% = 0 Then

                lngCount& = lngCount& + 1
                intTextCount% = intTextCount% + 1

                ' テキストファイ?最大行?Check
                If FRM_TEXTLINEMAX% < intTextCount% Then
                    intErr4% = -1
                    Exit Do
                End If

                GoSub LTextDataSet

                strWork$ = typText.strOtherTextE$
                strWork$ = StrConv(strWork$, vbFromUnicode)

                If LenB(strWork$) > DEF_TEACHING_TEXTLEN% Then
                    intTextLen% = -100                                  ' 2byte文?Check error
                    Exit Do
                End If

                If (intErr2% < 0) Or (Err.Number <> 0&) Then
                    intErr3% = -1
                    Exit Do
                End If
            End If

        Loop

        ' テキストファイ?変換エ?ー判定
        If (intErr1% < 0) Or (intErr2% < 0) Or (intErr3% < 0) Or (Err.Number <> 0&) Or (intTextLen% <> 0) Then

            ' エ?ー発生??記憶
            strWork$ = g_typParamListIndex.typTeachingIndex.strFileNames$(intTextNo%) & " Line : " & Format$(intLineCount%) & " TextE : " & typText.strOtherTextE$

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
            GoTo L_fncGetTeachingTextFileData_Exit
        End If

        If intErr4% < 0 Then
            ' ?が多すぎる
            intRet% = 5
        End If

    Next intLp1%

L_fncGetTeachingTextFileData_Exit:

    fncGetTeachingTextFileData = intRet%

    Exit Function

LTextDataSet:

    ' テキスト?目設定
    ' FileNo.
    typText.strFileNo$ = Format$(g_typParamListIndex.typTeachingIndex.intFileNo%(intTextNo%), "00")
    ' グ?ープ
    typText.strAreaType$ = LengthLeft$(g_typParamListIndex.typTeachingIndex.strAreaType$(intTextNo%) & Space$(20), 20)
    ' ファイ?名
    typText.strFileName$ = LengthLeft$(g_typParamListIndex.typTeachingIndex.strFileNames$(intTextNo%) & Space$(26), 26)

    typText.strNo = LengthLeft$(strConvData$(1), 4)                             ' A
    typText.strAt = LengthLeft$(strConvData$(2), 1)                             ' B
    typText.strNameTextE = LengthLeft$(strConvData$(3), 20)                     ' C
    typText.strNameTextJ = LengthLeft$(strConvData$(3), 20)                     ' C
    typText.strFunctionTextE = LengthLeft$(strConvData$(4), 20)                 ' D
    typText.strFunctionTextJ = LengthLeft$(strConvData$(4), 20)                 ' D
    typText.strOtherTextE = LengthLeft$(strConvData$(5), DEF_TEACHING_TEXTLEN%) ' E
    typText.strOtherTextJ = LengthLeft$(strConvData$(5), DEF_TEACHING_TEXTLEN%) ' E
    typText.strUnit = LengthLeft$(strConvData$(6), 16)                          ' F
    typText.intEdit = CIntChk(strConvData$(7))                                  ' G
    typText.intShow = CIntChk(strConvData$(8))                                  ' H
    typText.lngMin = CLngChk2(strConvData$(9))                                  ' I
    typText.lngMax = CLngChk2(strConvData$(10))                                 ' J
    typText.intDigit = CIntChk(strConvData$(11))                                ' K
    typText.intSetLAddr = CIntChk(strConvData$(12))                             ' L
    typText.intSetUAddr = CIntChk(strConvData$(13))                             ' M

    With typText
        .strRange = fncCreateRangeData(.lngMin, .lngMax, strConvData$(11), .strUnit)
    End With
    
    typText.lngItemNo& = lngCount&

    ' Textの設定
    If g_typParamListIndex.typTeachingIndex.intFileNo%(intTextNo%) > 0 Then
        g_typParamListText.typTeachingText(intTextNo%, intTextCount%) = typText
    End If

    Return

L_Err:

    intResult% = MsgBox(strMes$, vbOKOnly, "SYSTEM INIT ERROR MESSAGE")
    Return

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

' INIﾌｧｲﾙからテキストデータを読み込む
Public Function fncGetTimerTextFileData() As Integer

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
    Dim intTextLen      As Integer
    Dim lngCount        As Long
    Dim strWork         As String
    Dim strMes          As String
    Dim strLineText     As String
    Dim strTextFile     As String
    Dim strSection      As String
    Dim strEntry        As String
    Dim strConvData(1 To DEF_TIMER_ITEM%) _
                        As String
    Dim strWorks()      As String
    Dim typFile         As T_TextFileAccessType
    Dim typText         As TimerTextType

    Err.Clear: On Error Resume Next

    ' *** 変数初期化処理
    intMax% = g_typSystemParam.typEq.intEqCount%
    
    Erase g_typParamListText.typTimerText()
    ReDim g_typParamListText.typTimerText(1 To FRM_AREAMAX%, 1 To FRM_TEXTLINEMAX%)

    ' Text Inifile名 取得
    strTextFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST1_DIR$ & SYS_TEXT_INI$

    intCount% = 0
    For intLp1% = 1 To FRM_AREAMAX%
        strSection$ = "[TIMERPARA]"
        strEntry$ = "TEXT" & Format$(intLp1% - 1, "00")
        strWork$ = Trim$(GetIniFileEntry$(strTextFile$, strSection$, strEntry$))

        Call ConvertCSVtoIndex(strWork$, strWorks$())

        If UBound(strWorks$()) = 3 Then

            strWorks$(1) = Trim$(strWorks$(1))
            strWorks$(2) = Trim$(strWorks$(2))
            strWorks$(3) = Trim$(strWorks$(3))
            If (DegitCheck%(strWorks$(1)) = 1) And (Len(strWorks$(3)) > 0) Then

                intCount% = intCount% + 1
                ReDim Preserve g_typParamListIndex.typTimerIndex.intFileNo(1 To intCount%) As Integer
                ReDim Preserve g_typParamListIndex.typTimerIndex.strAreaType(1 To intCount%) As String
                ReDim Preserve g_typParamListIndex.typTimerIndex.strFileNames(1 To intCount%) As String

                g_typParamListIndex.typTimerIndex.intFileMaxCount = intCount%
                g_typParamListIndex.typTimerIndex.intFileNo%(intCount%) = CInt(strWorks$(1))
                g_typParamListIndex.typTimerIndex.strAreaType$(intCount%) = Trim$(strWorks$(2))
                g_typParamListIndex.typTimerIndex.strFileNames$(intCount%) = Trim$(strWorks$(3))
            End If
        Else
            Exit For
        End If
    Next intLp1%

    intRet% = 0
    intTextLen% = 0
    lngCount& = 0&
    For intLp1% = 1 To intCount%
        intTextNo% = intLp1%
        intLineCount% = 0
        intTextCount% = 0

        ' Text読込
        typFile.FileName$ _
            = SYS_MAIN_DIR$ & SYS_SUB_DIR$ _
            & SYS_TIM_TEXT_DIR$ & g_typParamListIndex.typTimerIndex.strFileNames$(intLp1%)
        typFile.FileMode% = C_TXREAD%
        intErr1% = TextFileOpen%(typFile)

        Do
            If EOF(typFile.FileNum%) Or (intErr1% < 0) Then Exit Do

            intLineCount% = intLineCount% + 1                           ' 行Counter加算
            Line Input #typFile.FileNum%, strLineText$                  ' 1行読み込む
            intErr2% = TextDataConvert%(strLineText$, strConvData$())   ' 1行を項目単位に分割する
            If intErr2% = 0 Then

                lngCount& = lngCount& + 1
                intTextCount% = intTextCount% + 1
                ' テキストファイル最大行数Check
                If FRM_TEXTLINEMAX% < intTextCount% Then
                    intErr4% = -1
                    Exit Do
                End If

                GoSub LTextDataSet

                strWork$ = typText.strOtherTextE$
                strWork$ = StrConv(strWork$, vbFromUnicode)
                If LenB(strWork$) > DEF_TIMER_TEXTLEN% Then
                    intTextLen% = -100                                  ' 2byte文字Check error
                    Exit Do
                End If

                If (intErr2% < 0) Or (Err.Number <> 0&) Then
                    intErr3% = -1
                    Exit Do
                End If
            End If
        Loop

        ' テキストファイル変換エラー判定
        If (intErr1% < 0) Or (intErr2% < 0) Or (intErr3% < 0) _
        Or (Err.Number <> 0&) Or (intTextLen% <> 0) Then

            ' エラー発生ヵ所記憶
            strWork$ _
                = g_typParamListIndex.typTimerIndex.strFileNames$(intTextNo%) _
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
            GoTo L_fncGetTimerTextFileData_Exit
        End If

        If intErr4% < 0 Then
            ' 数が多すぎる
            intRet% = 5
        End If
    Next intLp1%

L_fncGetTimerTextFileData_Exit:

    fncGetTimerTextFileData = intRet%

Exit Function

LTextDataSet:

    ' テキスト項目設定
                                                                                ' FileNo.
    typText.strFileNo$ = Format$(g_typParamListIndex.typTimerIndex.intFileNo%(intTextNo%), "00")
                                                                                ' グループ
    typText.strAreaType$ = LengthLeft$(g_typParamListIndex.typTimerIndex.strAreaType$(intTextNo%) & Space$(20), 20)
                                                                                ' ファイル名
    typText.strFileName$ = LengthLeft$(g_typParamListIndex.typTimerIndex.strFileNames$(intTextNo%) & Space$(26), 26)

    typText.strNo = LengthLeft$(strConvData$(1), 4)                             ' A
    typText.strAt = LengthLeft$(strConvData$(2), 1)                             ' B
    typText.strOtherTextE = LengthLeft$(strConvData$(3), DEF_TIMER_TEXTLEN%)    ' C
    typText.strOtherTextJ = LengthLeft$(strConvData$(3), DEF_TIMER_TEXTLEN%)    ' C
    typText.strUnit = LengthLeft$(strConvData$(4), 15)                          ' D
    typText.intEdit = CIntChk(strConvData$(5))                                  ' E
    typText.intShow = CIntChk(strConvData$(6))                                  ' F
    typText.lngMin = CLngChk2(strConvData$(7))                                  ' G
    typText.lngMax = CLngChk2(strConvData$(8))                                  ' H
    typText.intDigit = CIntChk(strConvData$(9))                                 ' I
    typText.intSetLAddr = CIntChk(strConvData$(10))                             ' J
    With typText
        .strRange = fncCreateRangeData(.lngMin, .lngMax, strConvData$(9), .strUnit)
    End With


    typText.lngItemNo& = lngCount&

    ' Textの設定
    If g_typParamListIndex.typTimerIndex.intFileNo%(intTextNo%) > 0 Then
        g_typParamListText.typTimerText(intTextNo%, intTextCount%) = typText
    End If
Return

L_Err:

        intResult% = MsgBox(strMes$, vbOKOnly, "SYSTEM INIT ERROR MESSAGE")
Return

End Function
'----------------------------------------------------------------------------



' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ParamDataAllFileRead
' 機  能：パラメータデータ読込(ALL)
' 引  数：無し
' status：複数ﾚｼﾋﾟ(6inch,8inch)対応修正
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ParamDataAllFileRead()

    Dim intIp2              As Integer
    Dim intIp3              As Integer
    Dim intFreeFile         As Integer              ' ファイル番号格納用
    Dim intDigit            As Integer
    Dim intWordNum          As Integer
    Dim intPeriodLoc        As Integer              ' 小数点設定場所記憶用
    Dim lngValue            As Long
    Dim lngParamMax         As Long
    Dim lngParamLp          As Long
    Dim strFileName         As String
    Dim strTemp             As String
    Dim strValue            As String               ' 表示値ワーク
    Dim strWriteData()      As String               ' 書込Data記憶用
    Dim strLog              As String
    Dim strLogDesc          As String
    Dim typParamData        As ParamDataType
    Dim typParamDataW       As ParamDataType
    Dim pFile               As New StringListClass
    Dim pLine               As New StringListClass
    Dim pOpal               As New OpalClass

    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "ParamDataAllFileRead"

    lngParamMax& = DEFP_PARAMETER_MAX&

    Erase g_typParamData
    ReDim g_typParamData(1 To lngParamMax&) As ParamDataType

    ' パラメータ初期化
    Call ParamDataInit(typParamDataW)
    For lngParamLp& = FRM_AREAMIN To lngParamMax&
        ' 変数初期化
        typParamData = typParamDataW
        strFileName$ = SYS_PARAMETER_DIR$ & "Parameter" & Format$(lngParamLp&, "000") & ".Dat"
        If Len(Trim$(Dir$(strFileName$, 0))) > 0 Then
            Call pFile.Clear
            intFreeFile% = FreeFile()
            Open strFileName$ For Input As #intFreeFile
            ' 品種読込
            If EOF(intFreeFile%) <> True Then
                Line Input #intFreeFile, strTemp$
                typParamData.intModeFrag% = CInt(strTemp$)
            End If
            
            ' ParameterID読込
            If EOF(intFreeFile%) <> True Then
                Line Input #intFreeFile, strTemp$
                typParamData.strParamID$ = strTemp$
            End If
            
            ' Data読込
            For intIp2% = 1 To g_typParamListIndex.typTeachingIndex.intFileMaxCount%
                If EOF(intFreeFile%) <> True Then
                    Line Input #intFreeFile, strTemp$
                    strWriteData$ = Split(strTemp$, ",")
                    For intIp3% = LBound(g_typParamListText.typTeachingText, 2) To UBound(g_typParamListText.typTeachingText, 2)
                        If g_typParamListText.typTeachingText(intIp2%, intIp3%).strNo$ = "" Then
                            Exit For
                        End If
                        If (UBound(strWriteData$) + 1) < intIp3% Then
                            strValue$ = ""
                        Else
                            strValue$ = Trim$(strWriteData$(intIp3% - 1))
                        End If
                        intDigit% = g_typParamListText.typTeachingText(intIp2%, intIp3%).intDigit%             ' 小数点以下
                        intWordNum% = g_typParamListText.typTeachingText(intIp2%, intIp3%).intSetUAddr%        ' Word数
                        If (intWordNum% = 1) Or (intWordNum% = 2) Then
                            intPeriodLoc% = InStr(strValue$, ".")                               ' 小数点位置取得
                            If intPeriodLoc% <> 0 Then
                                strValue$ = Left$(strValue$, intPeriodLoc% - 1) & Mid$(strValue$, intPeriodLoc% + 1)
                            End If
                            If strValue$ = "" Then
                                strValue$ = "0"
                            End If
                            lngValue& = CLng(strValue$)
                            If intDigit% = 0 Then
                                strValue$ = CStr(lngValue&)
                            Else
                                strValue$ = Trim$(CStr(lngValue& \ (10 ^ intDigit%))) & "." _
                                    & Right$(String$(intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ intDigit%))), intDigit%)
                            End If
                        Else
                            strValue$ = Trim$(strValue$)
                            If Len(strValue$) > (intWordNum% * 4) Then
                                strValue$ = Left$(strValue$, intWordNum% * 4)
                            End If
                        End If
                        typParamData.strTeachingData$(intIp2%, intIp3%) = strValue$
                    Next intIp3%
                End If
            Next intIp2%
            ' Data読込
            For intIp2% = 1 To g_typParamListIndex.typParameterIndex.intFileMaxCount%
                If EOF(intFreeFile%) <> True Then
                    Line Input #intFreeFile, strTemp$
                    strWriteData$ = Split(strTemp$, ",")
                    For intIp3% = LBound(g_typParamListText.typParameterText, 2) To UBound(g_typParamListText.typParameterText, 2)
                        If g_typParamListText.typParameterText(intIp2%, intIp3%).strNo$ = "" Then
                            Exit For
                        End If
                        If (UBound(strWriteData$) + 1) < intIp3% Then
                            strValue$ = ""
                        Else
                            strValue$ = Trim$(strWriteData$(intIp3% - 1))
                        End If
                        intDigit% = g_typParamListText.typParameterText(intIp2%, intIp3%).intDigit%             ' 小数点以下
                        intWordNum% = g_typParamListText.typParameterText(intIp2%, intIp3%).intSetUAddr%        ' Word数
                        If (intWordNum% = 1) Or (intWordNum% = 2) Then
                            intPeriodLoc% = InStr(strValue$, ".")                               ' 小数点位置取得
                            If intPeriodLoc% <> 0 Then
                                strValue$ = Left$(strValue$, intPeriodLoc% - 1) & Mid$(strValue$, intPeriodLoc% + 1)
                            End If
                            If strValue$ = "" Then
                                strValue$ = "0"
                            End If
                            lngValue& = CLng(strValue$)
                            If intDigit% = 0 Then
                                strValue$ = CStr(lngValue&)
                            Else
                                strValue$ = Trim$(CStr(lngValue& \ (10 ^ intDigit%))) & "." _
                                    & Right$(String$(intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ intDigit%))), intDigit%)
                            End If
                        Else
                            strValue$ = Trim$(strValue$)
                            If Len(strValue$) > (intWordNum% * 4) Then
                                strValue$ = Left$(strValue$, intWordNum% * 4)
                            End If
                        End If
                        typParamData.strModeData$(intIp2%, intIp3%) = strValue$
                    Next intIp3%
                End If
            Next intIp2%
            ' Data読込
            For intIp2% = 1 To g_typParamListIndex.typTimerIndex.intFileMaxCount%
                If EOF(intFreeFile%) <> True Then
                    Line Input #intFreeFile, strTemp$
                    strWriteData$ = Split(strTemp$, ",")
                    For intIp3% = LBound(g_typParamListText.typTimerText, 2) To UBound(g_typParamListText.typTimerText, 2)
                        If g_typParamListText.typTimerText(intIp2%, intIp3%).strNo$ = "" Then
                            Exit For
                        End If
                        If (UBound(strWriteData$) + 1) < intIp3% Then
                            strValue$ = ""
                        Else
                            strValue$ = Trim$(strWriteData$(intIp3% - 1))
                        End If
                        intDigit% = g_typParamListText.typTimerText(intIp2%, intIp3%).intDigit%             ' 小数点以下
                        intWordNum% = g_typParamListText.typTimerText(intIp2%, intIp3%).intSetLAddr%        ' Word数
                            
                        intPeriodLoc% = InStr(strValue$, ".")                               ' 小数点位置取得
                        If intPeriodLoc% <> 0 Then
                            strValue$ = Left$(strValue$, intPeriodLoc% - 1) & Mid$(strValue$, intPeriodLoc% + 1)
                        End If
                        If strValue$ = "" Then
                            strValue$ = "0"
                        End If
                        lngValue& = CLng(strValue$)
                        If intDigit% = 0 Then
                            strValue$ = CStr(lngValue&)
                        Else
                            strValue$ = Trim$(CStr(lngValue& \ (10 ^ intDigit%))) & "." _
                                & Right$(String$(intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ intDigit%))), intDigit%)
                        End If
                        
                        typParamData.strTimerData$(intIp2%, intIp3%) = strValue$
                    Next intIp3%
                End If
            Next intIp2%
            ' 最終更新日読込
            If EOF(intFreeFile%) <> True Then
                Line Input #intFreeFile, strTemp$
                typParamData.strParamEntDate$ = strTemp$
            End If
            Close #intFreeFile
        End If
        g_typParamData(lngParamLp&) = typParamData
    Next lngParamLp&
    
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


' パラメータデータ初期化
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ParamDataInit
' 機  能：パラメータデータ初期化
' 引  数：ParamDataType : 初期化対象ﾃﾞｰﾀ
' status：ﾁｪｯｸ済
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ParamDataInit(ByRef typParamData As ParamDataType)

    Dim intDigit            As Integer
    Dim intWordNum          As Integer
    Dim intMax              As Integer
    Dim intParamItemLp      As Integer
    Dim intParamFileLp      As Integer
    Dim lngValue            As Long
    Dim strValue            As String               ' 表示値ワーク
    Dim strLog              As String
    Dim pOpal               As New OpalClass
    '
    strLog$ = "ParamDataInit"
    
    On Error Resume Next

    ' 初期Data作成
    typParamData.strParamID$ = ""
    
    ReDim typParamData.strModeData$(1 To FRM_AREAMAX%, 1 To FRM_TEXTLINEMAX%)
    ReDim typParamData.strTeachingData$(1 To FRM_AREAMAX%, 1 To FRM_TEXTLINEMAX%)
    ReDim typParamData.strTimerData$(1 To FRM_AREAMAX%, 1 To FRM_TEXTLINEMAX%)
    '
    intMax% = g_typParamListIndex.typParameterIndex.intFileMaxCount%
    For intParamFileLp% = 1 To intMax%
        For intParamItemLp% = 1 To FRM_TEXTLINEMAX%
            If g_typParamListText.typParameterText(intParamFileLp%, intParamItemLp%).strNo$ = "" Then
                ' 以降ﾃﾞｰﾀ無し
                Exit For
            End If
            intWordNum% = 0
            intDigit% = g_typParamListText.typParameterText(intParamFileLp%, intParamItemLp%).intDigit%                         ' 小数点以下
            ' Rep. 2015/10/09 by Y.Tanabe **>
            'intWordNum% = g_typParamListText.typParameterText(intParamFileLp%, intParamItemLp%).intSetUAddr% - g_typParamListText.typParameterText(intParamFileLp%, intParamItemLp%).intSetLAddr% + 1                     ' Word数
            intWordNum% = g_typParamListText.typParameterText(intParamFileLp%, intParamItemLp%).intSetUAddr%    ' Word数
            ' <***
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
            typParamData.strModeData$(intParamFileLp%, intParamItemLp%) = strValue$
        Next intParamItemLp%
    Next intParamFileLp%
    '
    intMax% = g_typParamListIndex.typTeachingIndex.intFileMaxCount%
    For intParamFileLp% = 1 To intMax%
        For intParamItemLp% = 1 To FRM_TEXTLINEMAX%
            If g_typParamListText.typTeachingText(intParamFileLp%, intParamItemLp%).strNo$ = "" Then
                ' 以降ﾃﾞｰﾀ無し
                Exit For
            End If
            intWordNum% = 0
            intDigit% = g_typParamListText.typTeachingText(intParamFileLp%, intParamItemLp%).intDigit%                         ' 小数点以下
            intWordNum% = g_typParamListText.typTeachingText(intParamFileLp%, intParamItemLp%).intSetUAddr% - g_typParamListText.typTeachingText(intParamFileLp%, intParamItemLp%).intSetLAddr% + 1                 ' Word数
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
            typParamData.strTeachingData$(intParamFileLp%, intParamItemLp%) = strValue$
        Next intParamItemLp%
    Next intParamFileLp%
    '
    intMax% = g_typParamListIndex.typTimerIndex.intFileMaxCount%
    For intParamFileLp% = 1 To intMax%
        For intParamItemLp% = 1 To FRM_TEXTLINEMAX%
            If g_typParamListText.typTimerText(intParamFileLp%, intParamItemLp%).strNo$ = "" Then
                ' 以降ﾃﾞｰﾀ無し
                Exit For
            End If
            intDigit% = g_typParamListText.typTimerText(intParamFileLp%, intParamItemLp%).intDigit%                         ' 小数点以下
            lngValue& = 0
            If intDigit% = 0 Then
                strValue$ = CStr(lngValue&)
            Else
                strValue$ = Trim$(CStr(lngValue& \ (10 ^ intDigit%))) & "." _
                    & Right$(String$(intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ intDigit%))), intDigit%)
            End If
            typParamData.strTimerData$(intParamFileLp%, intParamItemLp%) = strValue$
        Next intParamItemLp%
    Next intParamFileLp%
    '
    typParamData.strParamEntDate$ = ""
    
End Sub
'----------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetParameterData
' 機  能：PLCエリアにパラメータデータセット
' 引  数：Boolean : ﾘﾐｯﾄﾌﾗｸﾞ最大値ﾌﾗｸﾞ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetParameterData(ByVal lngParamNum As Long)
    
    Dim lngAddr             As Long
    Dim lngValue            As Long
    Dim lngPrevValue        As Long
    Dim lngAns              As Long
    Dim intIp1              As Integer
    Dim intIp2              As Integer
    Dim intPeriodLoc        As Integer              ' 小数点設定場所記憶用
    Dim intMax              As Integer
    Dim intWaferMode        As Integer              ' ｳｪﾊﾓｰﾄﾞ番号
    Dim strLog              As String
    Dim strValue            As String               ' 表示値ワーク
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "SetParameterData"
    intMax% = DEFP_PARAM_MAX
    '
    If (lngParamNum& < 1) Or (intMax% < lngParamNum&) Then
        ' ｲﾝﾃﾞｯｸｽ範囲外
        Exit Sub
    End If
    '
    ' ティーチングData Send
    For intIp1% = 1 To g_typParamListIndex.typTeachingIndex.intFileMaxCount%
        For intIp2% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
            ' 書込データ作成
            ' 書込アドレスセット
            lngAddr& = g_typParamListText.typTeachingText(intIp1%, intIp2%).intSetLAddr%
            ' 書込データセット
            strValue$ = g_typParamData(lngParamNum&).strTeachingData(intIp1%, intIp2%)
            If Trim$(strValue$) = "" Then
                Exit For
            End If
            intPeriodLoc% = InStr(strValue$, ".")                           ' 小数点位置取得
            If intPeriodLoc% <> 0 Then
                strValue$ = Left$(strValue$, intPeriodLoc% - 1) & Mid$(strValue$, intPeriodLoc% + 1)
            End If
            If Trim$(g_typParamListText.typTeachingText(intIp1%, intIp2%).strAt$) = "" Then                 ''''parameter send address  d2200
                lngValue& = CLng(strValue$)
                lngPrevValue& = fncGetMelsecData_DWord(lngAddr&)             ''''parameter send teaching address  d2200 cnt=600
                Call subSetMelsecData_DWord(lngAddr&, lngValue&)
            End If
            
        Next intIp2%
    Next intIp1%
    '
    ' パラメータData Send
    For intIp1% = 1 To g_typParamListIndex.typParameterIndex.intFileMaxCount%
        For intIp2% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
            ' 書込データ作成
            ' 書込アドレスセット
            lngAddr& = g_typParamListText.typParameterText(intIp1%, intIp2%).intSetLAddr%
            ' 書込データセット
            strValue$ = g_typParamData(lngParamNum&).strModeData(intIp1%, intIp2%)
            If Trim$(strValue$) = "" Then
                Exit For
            End If
            intPeriodLoc% = InStr(strValue$, ".")                           ' 小数点位置取得
            If intPeriodLoc% <> 0 Then
                strValue$ = Left$(strValue$, intPeriodLoc% - 1) & Mid$(strValue$, intPeriodLoc% + 1)
            End If
            If Trim$(g_typParamListText.typParameterText(intIp1%, intIp2%).strAt$) = "" Then
                lngValue& = CLng(strValue$)
'rep. 2013/11/16 K.Okutani 書込みﾜｰﾄﾞ数判定追加 --->
'                lngPrevValue& = fncGetMelsecData_DWord(lngAddr&)
'                Call subSetMelsecData_DWord(lngAddr&, lngValue&)
                If g_typParamListText.typParameterText(intIp1%, intIp2%).intSetUAddr = 2 Then
                    Call subSetMelsecData_DWord(lngAddr&, lngValue&)
                Else
                'ﾀﾞﾌﾞﾙの指定以外、ｼﾝｸﾞﾙﾜｰﾄﾞで書き込む
                    Call subSetMelsecData_Word(lngAddr&, lngValue&)    ''''parameter send teaching address  d1350  1364
                End If
'<--- rep. 2013/11/16 K.Okutani 書込みﾜｰﾄﾞ数判定追加
            End If
        Next intIp2%
    Next intIp1%
    '
    ' タイマーData Send
    For intIp1% = 1 To g_typParamListIndex.typTimerIndex.intFileMaxCount%
        For intIp2% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
            ' 書込データ作成
            ' 書込アドレスセット
            lngAddr& = g_typParamListText.typTimerText(intIp1%, intIp2%).intSetLAddr%
            ' 書込データセット
            strValue$ = g_typParamData(lngParamNum&).strTimerData(intIp1%, intIp2%)
            If Trim$(strValue$) = "" Then
                Exit For
            End If
            intPeriodLoc% = InStr(strValue$, ".")                           ' 小数点位置取得
            If intPeriodLoc% <> 0 Then
                strValue$ = Left$(strValue$, intPeriodLoc% - 1) & Mid$(strValue$, intPeriodLoc% + 1)
            End If
            If Trim$(g_typParamListText.typTimerText(intIp1%, intIp2%).strAt$) = "" Then
                lngValue& = CLng(strValue$)
'rep. 2013/11/16 K.Okutani 書込みﾜｰﾄﾞ数修正 --->
'                lngPrevValue& = fncGetMelsecData_DWord(lngAddr&)
'                Call subSetMelsecData_DWord(lngAddr&, lngValue&)
                lngPrevValue& = fncGetMelsecData_Word(lngAddr&)             ''''  d1400
                Call subSetMelsecData_Word(lngAddr&, lngValue&)
'<--- rep. 2013/11/16 K.Okutani 書込みﾜｰﾄﾞ数修正
            End If
        Next intIp2%
    Next intIp1%
    '
    ' パラメータID 書き込み
    Call fncSetParameterID(CInt(lngParamNum))
    g_intParamNo% = CInt(lngParamNum)
    lngAns& = fncUpdateWaferParam
    If lngAns& <> 0 Then
        Call zsubLog("SetParameterData", "fncUpdateWaferParam,Ans:[" & lngAns& & "]", True)
    End If
    
    intWaferMode% = g_typParamData(lngParamNum&).intModeFrag%   ' 0 の可能性有り(0 or 1 or 2)
    If intWaferMode% <> 1 Then
        ' MonitorMainModule.subDrawEQState 内の処理に準じる
        intWaferMode% = 2                                       ' 1 以外は 2 とみなす
        If g_typSystemParam.typRecipe.intRecipeTypeCount% < intWaferMode% Then
            intWaferMode% = 1                                   ' 2 をｾｯﾄして範囲外になる場合(単一ﾓｰﾄﾞ時)
        End If
    End If
    If g_intWaferMode% <> intWaferMode% Then                    ' ｳｪﾊﾓｰﾄﾞの変更を検出
        ' ｼｽﾊﾟﾗのﾓｰﾄﾞﾃﾞｰﾀを更新(PLC送信)する
        Call SysParaFileControl.SetSysParaData(intWaferMode%)   ' 必ず 1 or 2 をｾｯﾄする
        g_typWriteReq.intSetSysParaReq% = 1
        ' ｳｪﾊﾓｰﾄﾞ ｼｽﾊﾟﾗ更新ﾛｸﾞ
        Call zsubLog(strLog$, " SysParaFileControl.SetSysParaData [SysPara data send to PLC.] ModeNum: " & intWaferMode%)
    End If
    
    If g_typSystemParam.typFunction.intSecsSuport% <> 0 Or _
       g_typSystemParam.typFunction.intHsmsSuport% <> 0 Then
        Call g_clsEcidFolder.ReadAll
    End If
    
    On Error GoTo 0
    Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
End Sub
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' 関数名：fncParameterDataCheck
' 機  能：パラメータデータチェック
' 引  数：無し
' 戻り値：Boolean : 成功時:True, 失敗時:False
' ---------------------------------------------------------------------------
Public Function fncParameterDataCheck(ByVal intTypeIndex As Integer, _
                                      ByRef pData As ParamDataType, _
                                      ByVal intParamNum As Integer, _
                                      ByVal intFileNum As Integer, _
                                      ByRef pErrInfo As RecipeErrInfo, _
                                      Optional ByVal intValLen As Integer = 7) As Boolean

    Dim intCount            As Integer
    Dim strInputData        As String           ' 入力データ一?記憶
    Dim strDigit            As String           ' 小?点以下一?記憶(Str)
    Dim strHex              As String           ' HEX?ード一?記憶(Str)
    Dim intWordNum          As Integer          ' Word?一?記憶(Integer)
    Dim strMin              As String           ' MIN値一?記憶(Str)
    Dim strMax              As String           ' MAX値一?記憶(Str)
    Dim strMessage          As String
    Dim blnRet          As Boolean
    Dim intItemLp       As Integer              ' ｱｲﾃﾑ?目ﾙｰﾌﾟｶｳﾝﾀ
    Dim intMasterLp     As Integer              ' ﾚｼﾋﾟ種別ｲﾝﾃﾞｯｸｽﾙｰﾌﾟｶｳﾝ?
    Dim intDataPos      As Integer              ' ﾚｼﾋﾟ種別ｲﾝﾃﾞｯｸ?ｨﾛｰｶ???p
    Dim intMin          As Integer
    Dim intMax          As Integer
    Dim lngAns          As Long
    Dim lngParamNum     As Long
    Dim strLog          As String
    Dim strLogDesc      As String
    Dim strParamNo      As String
    '
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "fncParameterDataCheck"
    blnRet = False
    '
    intMin% = 1
    intMax% = FRM_TEXTLINEMAX%
    '
    '    strParamNo$ = Right$(String$(3, "0") & CStr(gridParamOffLine(0).Row&), 3)
    strParamNo$ = Right$(String$(3, "0") & CStr(intParamNum%), 3)
    lngParamNum& = CLng(strParamNo$)

    '
    If intTypeIndex% = 0 Then

        For intMasterLp% = 1 To g_typParamListIndex.typTeachingIndex.intFileMaxCount%
            For intItemLp% = intMin% To intMax%

                If g_typParamListText.typTeachingText(intMasterLp%, intItemLp%).strNo$ = "" Then
                    ' 以下ﾃﾞｰﾀ無し
                    Exit For
                End If

                If g_typParamListText.typTeachingText(intMasterLp%, intItemLp%).strAt$ <> "@" Then
                    intCount% = intCount% + 1
                    ' ﾃﾞｰﾀ(g_typParamData)には,ﾛｰｶﾙ用ｲﾝﾃﾞｯｸ?intDataPos%)を使用
                    strInputData$ = pData.strTeachingData(intMasterLp%, intItemLp%)

                    ' ﾏｽ?g_typParamListText)には,ｸﾞﾛｰﾊﾞ?pｲﾝﾃﾞｯｸ?intMasterLp%)を使用
                    With g_typParamListText.typTeachingText(intMasterLp%, intItemLp%)
                        strDigit$ = CStr(.intDigit%)                                ' 小?点以下
                        strHex$ = "0"                                               ' BCD/HEX
                        strMin$ = CStr(.lngMin&)                                    ' MIN値
                        strMax$ = CStr(.lngMax&)                                    ' MAX値
                        intWordNum% = .intSetUAddr%                                 ' Word?
                    End With

                    ' 入力データチェック
                    strInputData$ = fncCheckInputParamData$(strInputData$, strDigit$, strHex$, strMin$, strMax$, intValLen%) 'billy 0215 marked

                    ' 入力データ判定
                    If strInputData$ = String$(intValLen%, "-") Then

                        With g_typParamListText.typTeachingText(intMasterLp%, intItemLp%)
                            ' Rep. 2015/10/08 by Y.Tanabe ***>
                            'strMessage$ = "The error in the range(" & Trim$(.strNameTextJ) & Trim$(.strOtherTextJ$) & "=" & pData.strTeachingData(intMasterLp%, intItemLp%) & ": " & strMin$ & "-" & strMax$ & ")"
                            strMessage$ = "The error in the range" & vbCrLf & "(" & Trim$(.strNameTextJ) & Trim$(.strOtherTextJ$) & "=" & pData.strTeachingData(intMasterLp%, intItemLp%) & ": " & strMin$ & "-" & strMax$ & ")"
                            ' <***
                        End With

                        If intMasterLp% <= intFileNum% Then
                            pErrInfo.intTopIndex% = intMasterLp%
                        End If

                        pErrInfo.lngErrRowPos = intCount%
                        pErrInfo.strErrMessage$ = strMessage
                        strLogDesc$ = strMessage$
                        GoTo ExitFunc
                    End If
                End If

            Next intItemLp%
        Next intMasterLp%
        
    ElseIf intTypeIndex% = 1 Then

        For intMasterLp% = 1 To g_typParamListIndex.typParameterIndex.intFileMaxCount%
            For intItemLp% = intMin% To intMax%

                If g_typParamListText.typParameterText(intMasterLp%, intItemLp%).strNo$ = "" Then
                    ' 以下ﾃﾞｰﾀ無し
                    Exit For
                End If

                If g_typParamListText.typParameterText(intMasterLp%, intItemLp%).strAt$ <> "@" Then
                    intCount% = intCount% + 1
                    ' ﾃﾞｰﾀ(g_typParamData)には,ﾛｰｶﾙ用ｲﾝﾃﾞｯｸ?intDataPos%)を使用
                    strInputData$ = pData.strModeData(intMasterLp%, intItemLp%)

                    ' ﾏｽ?g_typParamListText)には,ｸﾞﾛｰﾊﾞ?pｲﾝﾃﾞｯｸ?intMasterLp%)を使用
                    With g_typParamListText.typParameterText(intMasterLp%, intItemLp%)
                        strDigit$ = CStr(.intDigit%)                                ' 小?点以下
                        strHex$ = "0"                                               ' BCD/HEX
                        strMin$ = CStr(.lngMin&)                                    ' MIN値
                        strMax$ = CStr(.lngMax&)                                    ' MAX値
                        intWordNum% = .intSetUAddr%                                 ' Word?
                    End With

                    ' 入力データチェック
                    strInputData$ = fncCheckInputParamData$(strInputData$, strDigit$, strHex$, strMin$, strMax$, intValLen%) 'billy 0215 marked

                    ' 入力データ判定
                    If strInputData$ = String$(intValLen%, "-") Then

                        With g_typParamListText.typParameterText(intMasterLp%, intItemLp%)
                            ' Rep. 2015/10/08 by Y.Tanabe ***>
                            'strMessage$ = "The error in the range(" & Trim$(.strOtherTextJ$) & "=" & pData.strModeData$(intMasterLp%, intItemLp%) & ": " & strMin$ & "-" & strMax$ & ")"
                            strMessage$ = "The error in the range" & vbCrLf & "(" & Trim$(.strOtherTextJ$) & "=" & pData.strModeData$(intMasterLp%, intItemLp%) & ": " & strMin$ & "-" & strMax$ & ")"
                            ' <***
                        End With

                        If intMasterLp% <= intFileNum% Then
                            pErrInfo.intTopIndex% = intMasterLp%
                        End If

                        pErrInfo.lngErrRowPos = intCount%
                        pErrInfo.strErrMessage$ = strMessage
                        strLogDesc$ = strMessage$
                        GoTo ExitFunc
                    End If
                End If

            Next intItemLp%
        Next intMasterLp%
    
    ElseIf intTypeIndex% = 2 Then

        For intMasterLp% = 1 To g_typParamListIndex.typTimerIndex.intFileMaxCount%
            For intItemLp% = intMin% To intMax%

                If g_typParamListText.typTimerText(intMasterLp%, intItemLp%).strNo$ = "" Then
                    ' 以下ﾃﾞｰﾀ無し
                    Exit For
                End If

                If g_typParamListText.typTimerText(intMasterLp%, intItemLp%).strAt$ <> "@" Then
                    intCount% = intCount% + 1
                    ' ﾃﾞｰﾀ(g_typParamData)には,ﾛｰｶﾙ用ｲﾝﾃﾞｯｸ?intDataPos%)を使用
                    strInputData$ = pData.strTimerData(intMasterLp%, intItemLp%)

                    ' ﾏｽ?g_typParamListText)には,ｸﾞﾛｰﾊﾞ?pｲﾝﾃﾞｯｸ?intMasterLp%)を使用
                    With g_typParamListText.typTimerText(intMasterLp%, intItemLp%)
                        strDigit$ = CStr(.intDigit%)                                ' 小?点以下
                        strHex$ = "0"                                               ' BCD/HEX
                        strMin$ = CStr(.lngMin&)                                    ' MIN値
                        strMax$ = CStr(.lngMax&)                                    ' MAX値
                        intWordNum% = .intSetLAddr%                                 ' Word?
                    End With

                    ' 入力データチェック
                    strInputData$ = fncCheckInputParamData$(strInputData$, strDigit$, strHex$, strMin$, strMax$, intValLen%) 'billy 0215 marked

                    ' 入力データ判定
                    If strInputData$ = String$(intValLen%, "-") Then

                        With g_typParamListText.typTimerText(intMasterLp%, intItemLp%)
                            ' REp. 2015/10/08 by Y.Tanabe ***>
                            'strMessage$ = "The error in the range(" & Trim$(.strOtherTextJ$) & "=" & pData.strTimerData(intMasterLp%, intItemLp%) & ": " & strMin$ & "-" & strMax$ & ")"
                            strMessage$ = "The error in the range" & vbCrLf & "(" & Trim$(.strOtherTextJ$) & "=" & pData.strTimerData(intMasterLp%, intItemLp%) & ": " & strMin$ & "-" & strMax$ & ")"
                            ' <***
                        End With

                        If intMasterLp% <= intFileNum% Then
                            pErrInfo.intTopIndex% = intMasterLp%
                        End If

                        pErrInfo.lngErrRowPos = intCount%
                        pErrInfo.strErrMessage$ = strMessage
                        strLogDesc$ = strMessage$
                        GoTo ExitFunc
                    End If
                End If

            Next intItemLp%
        Next intMasterLp%

    End If

    '
    blnRet = True
    '
ExitFunc:

    If Not blnRet Then
        Call zsubLog(strLog$, strLogDesc$, True)
    End If

    On Error GoTo 0
    fncParameterDataCheck = blnRet
    Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
End Function
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' 関数名：fncCheckInputParamData
' 機  能：セルに入力された値が正しいか判定
' 引  数：String  : 入力値
' 　  　：String  : 桁数
' 　  　：String  : Hex値
' 　  　：Integer : ﾜｰﾄﾞ数
' 　  　：String  : 最小値
' 　  　：String  : 最大値
' 戻り値：String  : 正常時:入力された文字列(HEX入力時、小文字'abcdef'は大文字'ABCDEF"に変換)
' 　　　：        : 異常時:"----"
' ---------------------------------------------------------------------------
Public Function fncCheckInputParamData( _
    strInputData As String, _
    strDigit As String, _
    strHex As String, _
    Optional ByVal strMin As String = "", _
    Optional ByVal strMax As String = "", _
    Optional ByVal intValLen As Integer = 7) As String
    '
    ' 定数宣言
    Const CHECK_STR10 = "0123456789."
    Const CHECK_STR16 = "0123456789ABCDEFabcdef"
    '
    On Error GoTo Err:
    '
    ' 変数宣言
    Dim ERROR_STRINGS       As String
    Dim intCounter          As Integer
    Dim intAscii            As Integer
    Dim intDigit            As Integer
    Dim intHex              As Integer
    Dim intPeriodLoc        As Integer
    Dim lngInteger          As Long
    Dim curDecimal          As Currency
    Dim curCheckNo          As Currency
    Dim curMax              As Currency
    Dim curMin              As Currency
    Dim strCheckStr         As String
    Dim strInteger          As String
    Dim strDecimal          As String
    Dim strRet              As String
    Dim blnMi               As Boolean
    '
    ERROR_STRINGS$ = String$(intValLen%, "-")
    ' 小数点以下桁数取得
    intDigit% = CInt("0" & Trim$(strDigit$))
    '
    ' 小数点以下設定が4桁以上の場合は小数点以下0に補正
    If intDigit% > 4 Then
        intDigit% = 0
    End If
    '
    ' BCD/HEX設定取得
    intHex% = CInt("0" & Trim$(strHex$))
    '
    If intDigit% <> 0 And intHex% = 1 Then
        strRet$ = ERROR_STRINGS$                    ' 小数点以下設定あり/HEX表示エラー
        GoTo ExitFunc
    End If
    '
    If intDigit% = 0 And Len(Trim$(strInputData$)) > (intValLen% - 1) Then
        strRet$ = ERROR_STRINGS$                    ' 小数点以下設定なし/入力桁数４桁以上エラー
        GoTo ExitFunc
    End If
    '
    ' HEX判定
    If intHex% <> 0 Then
        strInputData$ = Right$(String$(intValLen% - 1, "0") & strInputData$, intValLen%)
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
                        strRet$ = ERROR_STRINGS     ' 入力文字エラー
                        GoTo ExitFunc
                    End If
                Else
                    strRet$ = ERROR_STRINGS         ' 入力文字エラー
                    GoTo ExitFunc
                End If
            End If
            '
        Else
            ' 16
            If InStr(CHECK_STR16, strCheckStr$) = 0 Then
                strRet$ = ERROR_STRINGS             ' 入力文字エラー
                GoTo ExitFunc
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
        End If
        '
        strRet$ = strRet$ & strCheckStr$
        '
    Next intCounter%
    '
    ' 小数点判定
    If intDigit% <> 0 Then
        '
        ' Ins. 2015/10/08 by Y.Tanabe ***>
        If strRet$ = "" Then
            strRet$ = ERROR_STRINGS     ' 入力文字エラー
            GoTo ExitFunc
        End If
        ' <***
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
            strRet$ = ERROR_STRINGS                 ' 小数部桁オーバーフロー
            GoTo ExitFunc
        Else
            ' 整数部桁判定
'            '-----------billy 0215 marked----------------------
'            If Len(strInteger$) > intValLen% - intDigit% - 1 Then
'                strRet$ = ERROR_STRINGS             ' 整数部桁オーバーフロー
'                GoTo ExitFunc
'            End If
'            '-----------billy 0215 marked----------------------
            '
            ' 小数部'0'フィル
            strDecimal$ = Left$(strDecimal$ & String$(intDigit%, "0"), intDigit%)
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
            strRet$ = ERROR_STRINGS                 ' 小数部桁数エラー
            GoTo ExitFunc
        End If
        ' HEX判定
        If intHex% <> 0 Then
            lngInteger& = CLng("&H0" & strRet$)     ' 変換出来なければError
        Else
            lngInteger& = CLng(strRet$)             ' 変換出来なければError
            strRet$ = Trim$(CStr(lngInteger&))      ' 整数部設定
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
'        '-----------------billy 0215----------------------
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
        
        'original Code
        If (curMin@ <= curCheckNo@) And (curCheckNo@ <= curMax@) Then
        '-----------------billy 0215----------------------
        Else
            strRet$ = ERROR_STRINGS                 ' Max/Minエラー
            GoTo ExitFunc
        End If
    End If
    '
ExitFunc:
    fncCheckInputParamData$ = strRet$
    Exit Function
    '
Err:
    fncCheckInputParamData$ = ERROR_STRINGS
    Resume ErrExit
    '
ErrExit:
    Exit Function
    '
End Function
' ------------------------------------------------------------------------

' Rep. 2015/10/08 by Y.Tanabe ***>
'Public Sub ParameterDataFileWrite(ByVal intParameterNo As Integer, _
'                               ByVal intTypeNo As Integer, _
'                      Optional ByVal strFilename As String = "", _
'                      Optional ByVal blnEndDate As Boolean = True)
Public Sub ParameterDataFileWrite(ByVal intParameterNo As Integer, _
                      Optional ByVal strFileName As String = "", _
                      Optional ByVal blnEndDate As Boolean = True)
' <***
    
    Dim blnAns              As Boolean
    Dim intIp2              As Integer
    Dim intIp3              As Integer
    Dim intMax              As Integer
    Dim intParamNo          As Integer
    Dim intDiff             As Integer
    Dim strTemp             As String
    Dim strLog              As String
    Dim typParameterData    As ParamDataType
    Dim pOpal               As New OpalClass
    Dim pLine               As New StringListClass
    Dim pFile               As New StringListClass
    '
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "ParameterDataFileWrite"
    intMax% = DEFP_PARAM_MAX
    
    If (intParameterNo% < 1) Or (intMax% < intParameterNo%) Then
        ' ｲﾝﾃﾞｯｸｽ範囲外
        Exit Sub
    End If

    intParamNo% = intParameterNo%
    typParameterData = g_typParamData(intParamNo%)
        
    pFile.Clear
    
    ' テキストファイル名取得
    If strFileName = "" Then
        strFileName$ = SYS_PARAMETER_DIR & "Parameter" & Format$(intParamNo%, "000") & ".Dat"
    End If
    Call pFile.Add(Trim$(Str$(typParameterData.intModeFrag))) ' を保存
    Call pFile.Add(typParameterData.strParamID) ' ParameterIDを保存
    
    intDiff% = -1
    ' ティーチングData保存
    For intIp2% = 1 To g_typParamListIndex.typTeachingIndex.intFileMaxCount%
        ' 対象ﾃﾞｰﾀ (ﾚｼﾋﾟ種別番号が一致)
        If intDiff% < 0 Then
            intDiff% = intIp2% - 1
        End If
        Call pLine.Clear
        For intIp3% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
            strTemp$ = typParameterData.strTeachingData(intIp2% - intDiff%, intIp3%)
            If strTemp$ = "" Then
                Exit For
            Else
                Call pLine.Add(strTemp$)
            End If
        Next intIp3%
        Call pFile.Add(pLine.CommaText) ' ティーチングData保存
    Next intIp2%
    '
    ' パラメータData保存
    For intIp2% = 1 To g_typParamListIndex.typParameterIndex.intFileMaxCount%
        ' 対象ﾃﾞｰﾀ (ﾚｼﾋﾟ種別番号が一致)
        If intDiff% < 0 Then
            intDiff% = intIp2% - 1
        End If
        Call pLine.Clear
        For intIp3% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
            strTemp$ = typParameterData.strModeData(intIp2% - intDiff%, intIp3%)
            If strTemp$ = "" Then
                Exit For
            Else
                Call pLine.Add(strTemp$)
            End If
        Next intIp3%
        Call pFile.Add(pLine.CommaText) ' パラメータData保存
    Next intIp2%
    '
    ' タイムData保存
    For intIp2% = 1 To g_typParamListIndex.typTimerIndex.intFileMaxCount%
        ' 対象ﾃﾞｰﾀ (ﾚｼﾋﾟ種別番号が一致)
        If intDiff% < 0 Then
            intDiff% = intIp2% - 1
        End If
        Call pLine.Clear
        For intIp3% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
            strTemp$ = typParameterData.strTimerData(intIp2% - intDiff%, intIp3%)
            If strTemp$ = "" Then
                Exit For
            Else
                Call pLine.Add(strTemp$)
            End If
        Next intIp3%
        Call pFile.Add(pLine.CommaText) ' タイムData保存
    Next intIp2%
    '
    ' 最終更新日保存
    If blnEndDate Then
        typParameterData.strParamEntDate$ = Format(Now(), "yyyymmddhhnnss")
    End If
    strTemp$ = typParameterData.strParamEntDate$
    
    Call pFile.Add(strTemp$) ' 更新日を保存
    blnAns = pFile.SaveToFile(strFileName$)  ' 一括書き込み
    If Not blnAns Then
        ' ﾌｧｲﾙ書き込み失敗
        Call zsubLog(strLog$, "pFile.SaveToFile: FileName:[" & strFileName$ & "]", True)
    End If
        
    Call ParamDataAllFileRead
    Call frmParamEdit.ParameterDataRefresh

ExitSub:
    On Error GoTo 0
Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitSub
End Sub
' ---------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' 関数名：subParamSendFunction
' 機  能：送信処理
' 引  数：無し
' ---------------------------------------------------------------------------
Public Sub subParamSendFunction(ByVal lngParamNum As Long, _
                                ByRef pErrInfo As RecipeErrInfo, _
                                Optional ByVal blnOpLog As Boolean = True)
    
    Dim intRet          As Integer
    Dim intLp           As Integer
    Dim intMax          As Integer
    Dim lngRowPos       As Long
    Dim strLog          As String
    Dim strParamNo      As String
    Dim strMessage      As String
    Dim strCaption      As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "subParamSendFunction"

    ' データ?き?み?可取得
    If (g_blnDataLink = False) Or (fncGetDataEntOK() = False) Or Not ((g_typWriteReq.intSetParameterReq% = 0) Or (g_typWriteReq.intSetParameterReq% = 9999)) Then
        
        strMessage$ = "It isn't possible to write at present."

        pErrInfo.strErrMessage$ = strMessage$
        Exit Sub
    End If
    
    If Trim$(g_typParamData(lngParamNum&).strParamID$) = "" Then
        strMessage$ = "A ParameterID isn't set."
        pErrInfo.strErrMessage$ = strMessage$
        Exit Sub
    End If
    
    intMax% = g_typSystemParam.typWaferMax.intPortCount%

    '    For intLp% = 1 To intMax%
    For intLp% = 1 To (intMax% - 2) ' 20231214 allen modify

        If fncGetProStart(intLp%) = True Then
            strMessage$ = "Under processing, it isn't possible to transmit."

            pErrInfo.strErrMessage$ = strMessage$
            Exit Sub
        End If

    Next intLp%
    
    strParamNo$ = Right$(String$(3, "0") & CStr(lngParamNum&), 3)
    
    ' PLCエ?アにパ??ータデータセット
    Call SetParameterData(lngParamNum&)                 '''' send parameter to plc
    
    If blnOpLog Then
        
        strCaption$ = "Data Send Complete"

        strMessage$ = "Parameter data No." & strParamNo$ & " have been sent to PLC"
        
        Call frmMsgBox.ShowMessageBox(strCaption$, strMessage$, 10000)
        intRet% = fncWriteOpLog("Parameter Send", "Parameter Send", "Parameter data send to PLC.(" & g_typParamData(lngParamNum&).strParamID$ & ")", "Parameter data send to PLC.(" & g_typParamData(lngParamNum&).strParamID$ & ")", "0", GetCurrentLoginUserName$, intNowBilingalFlag%)

    End If

    g_typWriteReq.intSetTeachingReq% = 1
    g_typWriteReq.intSetParameterReq% = 1
    g_typWriteReq.intSetParaTimerReq% = 1
    
    On Error GoTo 0
    Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
End Sub
'-----------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ParameterDataFileDelete
' 機  能：パラメータデータ削除
' 引  数：Integer : ﾚｼﾋﾟ番号
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ParameterDataFileDelete(ByVal intParameterNo As Integer)

    Dim lngMax              As Integer
    Dim strLog              As String
    Dim strFileName         As String
    Dim typParamData        As ParamDataType
    
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "ParameterDataFileDelete"
    lngMax% = DEFP_PARAM_MAX%
    '
    If (intParameterNo% < 1) Or (lngMax% < intParameterNo%) Then
        ' ｲﾝﾃﾞｯｸｽ範囲外
        Call zsubLog(strLog$, "ParaNum:[" & intParameterNo% & "]", True)
        Exit Sub
    End If

    ' パラメータ初期化
    Call ParamDataInit(typParamData)
    
    strFileName$ = SYS_PARAMETER_DIR & "Parameter" & Format$(intParameterNo%, "000") & ".Dat"
    If Len(Trim$(Dir$(strFileName$, 0))) > 0 Then
        Kill strFileName$
    End If
    g_typParamData(intParameterNo%) = typParamData

    Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
End Sub
'----------------------------------------------------------------------------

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
    
     Call GS_LogError("ParamFileControl." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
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
    
    Call GS_LogEvt("ParamFileControl." & strLog$, blnErr)
    
End Sub



