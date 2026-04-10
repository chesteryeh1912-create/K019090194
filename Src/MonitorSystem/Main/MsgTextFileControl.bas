Attribute VB_Name = "MsgTextFileControl"
'============================================================================
'
'       ウェハー剥離装置
'
'           [ MsgTextFileControl ]
'
'           メッセージテキストファイル操作モジュール
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit

'============================================================================
'   定数宣言
'============================================================================
Private Const FRM_AREAMAX% = 16                             ' EQファイルの数
Private Const FRM_TEXTLINEMAX% = 100                        ' テキストファイル最大行数

Private Const DEF_MSG_TEXTLEN       As Integer = 200        ' メッセージテキスト長
Private Const DEF_ITEM              As Integer = 2          ' List Item Count(項目数/行)

' テキストファイルIndex構造定義
Public Type MsgTextIndexType
    intFileMaxCount     As Integer
    intFileNo()         As Integer
    intAddress()        As Integer
    strFileNames()      As String
End Type

' テキストファイル構造定義
Public Type MsgTextType
    strFileNo           As String                           ' テキストをシリーズに格納する為ファイル番号を記憶
    intAddress          As Integer                          ' アドレス
    strFilename         As String                           ' ファイル名
    intTextNo           As Integer                          ' A
    strText             As String                           ' B
    lngItemNo           As Long                             ' Item No
End Type

Public m_typMsgTextIndex       As MsgTextIndexType
Public m_typMsgText()          As MsgTextType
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
Public Function fncGetMsgTextFileData() As Integer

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
    Dim lngCount        As Long
    Dim intTextLen      As Integer
    Dim strWork         As String
    Dim strMes          As String
    Dim strLineText     As String
    Dim strTextFile     As String
    Dim strSection      As String
    Dim strEntry        As String
    Dim typFile         As T_TextFileAccessType
    Dim typText         As MsgTextType
    Dim strConvData(1 To DEF_ITEM%) As String
    Dim strWorks()      As String

    Err.Clear: On Error Resume Next

    ' *** 変??期化??
    intMax% = g_typSystemParam.typEq.intEqCount%
    Erase m_typMsgText()
    ReDim m_typMsgText(1 To FRM_AREAMAX%, 1 To FRM_TEXTLINEMAX%)

    ' Text Inifile名 取得
    strTextFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST1_DIR$ & SYS_TEXT_INI$

    intCount% = 0

    For intLp1% = 1 To FRM_AREAMAX%
        strSection$ = "[MSG_TEXT]"
        strEntry$ = "TEXT" & Format$(intLp1% - 1, "00")
        strWork$ = Trim$(GetIniFileEntry$(strTextFile$, strSection$, strEntry$))

        Call ConvertCSVtoIndex(strWork$, strWorks$())

        If UBound(strWorks$()) = 3 Then

            strWorks$(1) = Trim$(strWorks$(1))
            strWorks$(2) = Trim$(strWorks$(2))
            strWorks$(3) = Trim$(strWorks$(3))

            If (DegitCheck%(strWorks$(1)) = 1) And (Len(strWorks$(3)) > 0) Then

                intCount% = intCount% + 1
                ReDim Preserve m_typMsgTextIndex.intFileNo(1 To intCount%) As Integer
                ReDim Preserve m_typMsgTextIndex.intAddress(1 To intCount%) As Integer
                ReDim Preserve m_typMsgTextIndex.strFileNames(1 To intCount%) As String

                m_typMsgTextIndex.intFileMaxCount = intCount%
                m_typMsgTextIndex.intFileNo%(intCount%) = CInt(strWorks$(1))
                m_typMsgTextIndex.intAddress%(intCount%) = CInt(strWorks$(2))
                m_typMsgTextIndex.strFileNames$(intCount%) = Trim$(strWorks$(3))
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
        typFile.FileName$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_MSG_TEXT_DIR$ & m_typMsgTextIndex.strFileNames$(intLp1%)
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

                strWork$ = typText.strText$
                strWork$ = StrConv(strWork$, vbFromUnicode)

                If LenB(strWork$) > DEF_MSG_TEXTLEN% Then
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
            strWork$ = m_typMsgTextIndex.strFileNames$(intTextNo%) & " Line : " & Format$(intLineCount%) & " Text : " & typText.strText$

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
            GoTo L_fncGetMsgTextFileData_Exit
        End If

        If intErr4% < 0 Then
            ' ?が多すぎる
            intRet% = 5
        End If

    Next intLp1%

L_fncGetMsgTextFileData_Exit:

    fncGetMsgTextFileData = intRet%

    Exit Function

LTextDataSet:

    ' テキスト?目設定
    ' FileNo.
    typText.strFileNo$ = Format$(m_typMsgTextIndex.intFileNo%(intTextNo%), "00")
    ' アド?ス
    typText.intAddress% = m_typMsgTextIndex.intAddress%(intTextNo%)
    ' ファイ?名
    typText.strFilename$ = LengthLeft$(m_typMsgTextIndex.strFileNames$(intTextNo%) & Space$(26), 26)

    typText.intTextNo = CIntChk(strConvData$(1))                                ' A
    typText.strText$ = LengthLeft$(strConvData$(2), DEF_MSG_TEXTLEN%)           ' B

    typText.lngItemNo& = lngCount&

    ' Textの設定
    If m_typMsgTextIndex.intFileNo%(intTextNo%) > 0 Then
        m_typMsgText(intTextNo%, intTextCount%) = typText
    End If

    Return

L_Err:

    intResult% = MsgBox(strMes$, vbOKOnly, "SYSTEM INIT ERROR MESSAGE")
    Return

End Function
'----------------------------------------------------------------------------

