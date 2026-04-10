Attribute VB_Name = "AlarmFileControl"
'============================================================================
'
'       ウェハー剥離装置
'
'           [ AlarmFileControl ]
'
'           アラームテキストファイル操作モジュール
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
Public Const DEF_ALARM_TEXTLEN      As Integer = 50         ' アラームテキスト長
Public Const DEF_HELP_TEXTLEN       As Integer = 70         ' アラームヘルプテキスト長

Private Const MDEF_ALARM_TEXT_RANDOMFILE_MODE As Boolean = True ' True  : Binary FileMode(Monitor互換)
                                                            ' False : On Memory Use
Private Const MDEF_ALARM_RECORD_MAX As Long = &H1FFFF       ' Alarm Record上限

Private Const MDEF_RECODELENGTH     As Integer = 256        ' 1レコードのレコード長

' ファイルカウント定義
Private Const MDEF_ALARMITEM        As Integer = 17         ' Alarm List Item Count(項目数/行)
' ヘルプファイルカウント定義
Private Const MDEF_ALARMHELPITEM    As Integer = 6          ' Alarm Help List Item Count(項目数/行)

Private m_strAlarmFileName          As String

' アラームテキストファイル構造定義
Public Type AlarmListFileType
    EqNo                As Integer          '
    FileName            As String           ' Alarm File Name
    AlarmNo             As String           ' Alarm Number              A
    AlarmTextE          As String           ' Alarm Text(English)       B
    AlarmTextJ          As String           ' Alarm Text(Japanese)      B
    WindowDisplay       As Integer          ' Window Display ON/OFF     C
    AlarmHistory        As Integer          ' Alarm History ON/OFF      D
    DisplayColor        As Integer          ' Text Display Color        E
    SECSCode            As Integer          ' SECS Code                 F
    ErrorCode           As Integer          ' Data Error Code           G
    AlarmAttribute      As Integer          ' Alarm Attribute ON/OFF    H
    BZOnOff             As Integer          ' Buzzer On/Off             I
    CStopOnOff          As Integer          ' Carrier Stop On/Off       J
    BathInpStop         As Integer          ' Bath Input Stop           K
    LoaderStop          As Integer          ' Loader Stop               L
    UnitNo              As Integer          ' Unit No.                  M
    Retry               As Integer          ' リトライ                  N
    Continue            As Integer          ' 続行                      O
    Force               As Integer          ' 強制続行                  P
    Stop                As Integer          ' ストップ                  Q
    lngAlmID            As Long             ' Alarm Id Long値          (A)
    ItemNo              As Long             ' Alarm Item No
End Type

' アラームヘルプテキストファイル構造定義
Public Type AlarmHelpListFileType
    EqNo                As Integer          '
    FileName            As String           ' Alarm File Name
    AlarmNo             As String           ' Alarm Number              A
    AlarmText           As String           ' Alarm Text                B
    HelpText            As String           ' Alarm Text                C,D
    lngAlmID            As Long             ' Alarm Id Long値          (A)
    ItemNo              As Long             ' Alarm Item No
End Type

Public Type EqAlarmTextType
    lngEqAlmCount           As Long
    typAlmList()            As AlarmListFileType
End Type

Public Type EqAlarmHelpTextType
    lngEqAlmHelpCount       As Long
    typAlmHelpList()        As AlarmHelpListFileType
End Type

Public m_typEqAlarmText()  As EqAlarmTextType
Public g_typEqAlarmHelpText()  As EqAlarmHelpTextType
'----------------------------------------------------------------------------

' 数値変換
Private Function CIntChk(ByVal strData As String, Optional ByVal intDefault As Integer = 0) As Integer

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
Private Function CLngChk(ByVal strData As String, Optional ByVal lngDefault As Long = 0&) As Long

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

' 数値変換(Hex ⇒ Long)
Private Function HexLong_Chk(ByVal strData As String, Optional ByVal lngDefault As Long = 0&) As Long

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

' 装置毎のアラームテキスト件数を返す
'   戻り値 : アラームテキスト件数
Public Property Get GetAlarmTextCount(ByVal intEqNo As Integer) As Long

    Dim lngRet  As Long

    lngRet& = m_typEqAlarmText(intEqNo%).lngEqAlmCount&

    GetAlarmTextCount& = lngRet&

End Property
'----------------------------------------------------------------------------

' Alarm LIST Dataを取込
Public Function fncCreateAlarmTempFile() As Integer

    Dim intLp1                                  As Integer
    Dim intRet                                  As Integer
    Dim intResult                               As Integer
    Dim intMax                                  As Integer
    Dim intCount                                As Integer
    Dim intErr1                                 As Integer
    Dim intErr2                                 As Integer
    Dim intErr3                                 As Integer
    Dim intErr4                                 As Integer
    Dim intTextNo                               As Integer
    Dim intFreeFile                             As Integer
    Dim intLineCount                            As Integer
    Dim intAlmTextLen                           As Integer
    Dim intFileNo()                             As Integer
    Dim lngAlmCount                             As Long
    Dim lngCount                                As Long
    Dim strWork                                 As String
    Dim strMes                                  As String
    Dim strLineText                             As String
    Dim strTextFile                             As String
    Dim strSection                              As String
    Dim strEntry                                As String
    Dim strConvData(1 To MDEF_ALARMITEM%)       As String
    Dim strConvHelp(1 To MDEF_ALARMHELPITEM%)   As String
    Dim strWorks()                              As String
    Dim strFileNames()                          As String
    Dim typFile                                 As T_TextFileAccessType
    Dim typAlm                                  As AlarmListFileType
    Dim typAlmH                                 As AlarmHelpListFileType

    Err.Clear: On Error Resume Next

    ' *** 変数初期化処理
    intRet% = 0
    intCount% = 0
    lngAlmCount& = 0&
    intLineCount% = 0
    intAlmTextLen% = 0
    ' Rep. 2015/10/05 by Y.Tanabe ***>
    'intMax% = g_typSystemParam.typEq.intEqCount%
    intMax% = SYS_EQ_ALARM_FILE_MAX%
    ' <***
    
    Erase m_typEqAlarmText()
    ReDim m_typEqAlarmText(1 To intMax%) As EqAlarmTextType
    Erase g_typEqAlarmHelpText()
    ReDim g_typEqAlarmHelpText(1 To intMax%) As EqAlarmHelpTextType

    ' Text Inifile名 取得
    strTextFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST1_DIR$ & SYS_TEXT_INI$

    If MDEF_ALARM_TEXT_RANDOMFILE_MODE Then
        ' Binary File Access有

        strSection$ = "[LIST_FILE]"
        strEntry$ = "AlarmListName"
        strWork$ = Trim$(GetIniFileEntry$(strTextFile$, strSection$, strEntry$))

        If Len(strWork$) <= 0 Then
            ' Alarm File名無
            GoTo L_fncCreateAlarmTempFile_Exit
        End If

        m_strAlarmFileName$ _
            = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST2_DIR$ & strWork$
    End If

    intLp1% = 0
    Do

        strSection$ = "[ALARMLIST]"
        strEntry$ = "TEXT" & Format$(intLp1%, "00")
        strWork$ = Trim$(GetIniFileEntry$(strTextFile$, strSection$, strEntry$))

        Call ConvertCSVtoIndex(strWork$, strWorks$())

        If UBound(strWorks$()) = 2 Then

            strWorks$(1) = Trim$(strWorks$(1))
            strWorks$(2) = Trim$(strWorks$(2))
            If (DegitCheck%(strWorks$(1)) = 1) And (Len(strWorks$(2)) > 0) Then

                intCount% = intCount% + 1
                ReDim Preserve intFileNo(1 To intCount%) As Integer
                ReDim Preserve strFileNames(1 To intCount%) As String

                intFileNo%(intCount%) = CInt(strWorks$(1))
                strFileNames$(intCount%) = Trim$(strWorks$(2))
            End If
        Else
            Exit Do
        End If
        intLp1% = intLp1% + 1
    Loop

    For intLp1% = 1 To intCount%

        intTextNo% = intLp1%

        ' Alarm Text読込
        typFile.FileName$ _
            = SYS_MAIN_DIR$ & SYS_SUB_DIR$ _
            & SYS_ALM_TEXT_DIR$ & strFileNames$(intLp1%)
        typFile.FileMode% = C_TXREAD%
        intErr1% = TextFileOpen%(typFile)

        If MDEF_ALARM_TEXT_RANDOMFILE_MODE Then

            intFreeFile% = FreeFile
            Open m_strAlarmFileName$ For Random Access Write As #intFreeFile% Len = MDEF_RECODELENGTH%
        End If

        Do
            If EOF(typFile.FileNum%) Or (intErr1% < 0) Then Exit Do

            intLineCount% = intLineCount% + 1                           ' 行Counter加算
            Line Input #typFile.FileNum%, strLineText$                  ' 1行読み込む
            intErr2% = TextDataConvert%(strLineText$, strConvData$())   ' 1行を項目単位に分割する
            If intErr2% = 0 Then

                GoSub LAlarmDataSet

                strWork$ = typAlm.AlarmTextE$
                strWork$ = StrConv(strWork$, vbFromUnicode)
                If LenB(strWork$) > DEF_ALARM_TEXTLEN% Then
                    intAlmTextLen% = -100                               ' 2byte文字Check error
                    Exit Do
                End If

                lngAlmCount& = lngAlmCount& + 1&
                If MDEF_ALARM_RECORD_MAX& <= lngAlmCount& Then
                    ' Alarm数が多すぎる。
                    intErr4% = -1
                    Exit Do
                End If

                If MDEF_ALARM_TEXT_RANDOMFILE_MODE Then
                    Put #intFreeFile%, lngAlmCount&, typAlm             ' Random File書込
                End If

                If (intErr2% < 0) Or (Err.Number <> 0&) Then
                    intErr3% = -1
                    Exit Do
                End If
            End If
        Loop

        If MDEF_ALARM_TEXT_RANDOMFILE_MODE Then
            intErr2% = TextFileClose%(typFile)
            Close #intFreeFile%
        End If

        ' テキストファイル変換エラー判定
        If (intErr1% < 0) Or (intErr2% < 0) Or (intErr3% < 0) _
        Or (Err.Number <> 0&) Or (intAlmTextLen% <> 0) Then

            ' エラー発生ヵ所記憶
            strWork$ _
                = strFileNames$(intTextNo%) _
                & " Line : " & Format$(intLineCount%) _
                & " TextE : " & typAlm.AlarmTextE$

            If intAlmTextLen% <> 0 Then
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
            GoTo L_fncCreateAlarmTempFile_Exit
        End If

        If intErr4% < 0 Then
            ' アラーム数が多すぎる
            intRet% = 5
        End If

        intLineCount% = 0
    Next intLp1%

    ' アラームヘルプファイルの読み込み
    Erase strWorks$
    Erase intFileNo%
    Erase strFileNames$
    
    intCount% = 0
    intLineCount% = 0
    lngCount& = 0
    lngAlmCount& = 0
    intLp1% = 0
    Do

        strSection$ = "[ALARMHELP]"
        strEntry$ = "TEXT" & Format$(intLp1%, "00")
        strWork$ = Trim$(GetIniFileEntry$(strTextFile$, strSection$, strEntry$))

        Call ConvertCSVtoIndex(strWork$, strWorks$())

        If UBound(strWorks$()) = 2 Then

            strWorks$(1) = Trim$(strWorks$(1))
            strWorks$(2) = Trim$(strWorks$(2))
            If (DegitCheck%(strWorks$(1)) = 1) And (Len(strWorks$(2)) > 0) Then

                intCount% = intCount% + 1
                ReDim Preserve intFileNo(1 To intCount%) As Integer
                ReDim Preserve strFileNames(1 To intCount%) As String

                intFileNo%(intCount%) = CInt(strWorks$(1))
                strFileNames$(intCount%) = Trim$(strWorks$(2))
            End If
        Else
            Exit Do
        End If
        intLp1% = intLp1% + 1
    Loop

    For intLp1% = 1 To intCount%

        intTextNo% = intLp1%

        ' Alarm Help Text読込
        typFile.FileName$ _
            = SYS_MAIN_DIR$ & SYS_SUB_DIR$ _
            & SYS_ALM_TEXT_DIR$ & strFileNames$(intLp1%)
        typFile.FileMode% = C_TXREAD%
        intErr1% = TextFileOpen%(typFile)

        Do
            If EOF(typFile.FileNum%) Or (intErr1% < 0) Then Exit Do

            intLineCount% = intLineCount% + 1                           ' 行Counter加算
            Line Input #typFile.FileNum%, strLineText$                  ' 1行読み込む
            intErr2% = TextDataConvert%(strLineText$, strConvHelp$())   ' 1行を項目単位に分割する
            If intErr2% = 0 Then

                GoSub LAlarmHelpDataSet

                lngAlmCount& = lngAlmCount& + 1&
                If MDEF_ALARM_RECORD_MAX& <= lngAlmCount& Then
                    ' Alarm数が多すぎる。
                    intErr4% = -1
                    Exit Do
                End If

                If (Err.Number <> 0&) Then
                    intErr3% = -1
                    Exit Do
                End If
            End If
        Loop

        ' テキストファイル変換エラー判定
        If (intErr1% < 0) Or (intErr2% < 0) Or (intErr3% < 0) _
        Or (Err.Number <> 0&) Then

            ' エラー発生ヵ所記憶
            strWork$ _
                = strFileNames$(intTextNo%) _
                & " Line : " & Format$(intLineCount%) _
                & " Text : " & typAlmH.AlarmText$

            If (intErr1% < 0) Or (Err.Number <> 0&) Then
                    strMes$ = "Alarm help text file read error. " & strWork$

                GoSub L_Err
            End If

            If (intErr2% < 0) Or (intErr3% < 0) Then

                strMes$ = "Alarm help text data convert error. " & strWork$

                GoSub L_Err
            End If

            intRet% = 2
            GoTo L_fncCreateAlarmTempFile_Exit
        End If

        If intErr4% < 0 Then
            ' アラーム数が多すぎる
            intRet% = 5
        End If

        intLineCount% = 0
    Next intLp1%

L_fncCreateAlarmTempFile_Exit:

    Erase strWorks$
    Erase intFileNo%
    Erase strFileNames$
    
    fncCreateAlarmTempFile = intRet%

Exit Function

LAlarmDataSet:

    ' アラームテキスト設定
    typAlm.EqNo% = intFileNo%(intTextNo%)                                       ' EQ No.
    typAlm.FileName$ = LengthLeft$(strFileNames$(intTextNo%) & Space$(26), 26)  ' アラームファイル名

    typAlm.AlarmNo$ = LengthLeft$(strConvData$(1), 6)                           ' Alarm ID
    typAlm.AlarmTextE$ = LengthLeft$(strConvData$(2), DEF_ALARM_TEXTLEN%)       ' アラームテキスト(English)
    typAlm.AlarmTextJ$ = LengthLeft$(strConvData$(2), DEF_ALARM_TEXTLEN%)       ' アラームテキスト(Japanese)
    typAlm.WindowDisplay% = CIntChk(strConvData$(3))                            ' 画面表示有無
    typAlm.AlarmHistory% = CIntChk(strConvData$(4))                             ' ログ記録有無
    typAlm.DisplayColor% = CIntChk(strConvData$(5))                             ' 表示色
    typAlm.SECSCode% = CIntChk(strConvData$(6))                                 ' Host報告有無
    typAlm.ErrorCode% = CIntChk(strConvData$(7))                                ' エラーコード
    typAlm.AlarmAttribute% = CIntChk(strConvData$(8))                           ' 属性
    typAlm.BZOnOff = CIntChk(strConvData$(9))                                   ' Buzzer On/Off
    typAlm.CStopOnOff = CIntChk(strConvData$(10))                               ' Carrier stop on/off
    typAlm.BathInpStop = CIntChk(strConvData$(11))                              ' Bath input stop
    typAlm.LoaderStop = CIntChk(strConvData$(12))                               ' Loader stop
    typAlm.UnitNo% = CIntChk(strConvData$(13))                                  ' 装置番号
    typAlm.Retry = CIntChk(strConvData$(14))                                    ' リトライ
    typAlm.Continue = CIntChk(strConvData$(15))                                 ' 続行
    typAlm.Force = CIntChk(strConvData$(16))                                    ' 強制続行
    typAlm.Stop = CIntChk(strConvData$(17))                                     ' ストップ
    typAlm.lngAlmID& = CLngChk&(typAlm.AlarmNo$)                                ' Alarm ID(Long値)

    ' 検索用AlarmCodeの設定
    If typAlm.EqNo% > 0 Then

        lngCount& = m_typEqAlarmText(typAlm.EqNo%).lngEqAlmCount& + 1&
        m_typEqAlarmText(typAlm.EqNo%).lngEqAlmCount& = lngCount&
        typAlm.ItemNo& = lngCount&

        ReDim Preserve m_typEqAlarmText(typAlm.EqNo%).typAlmList(1& To lngCount&) As AlarmListFileType
        m_typEqAlarmText(typAlm.EqNo%).typAlmList(lngCount&) = typAlm

    End If
Return

LAlarmHelpDataSet:

    ' アラームテキスト設定
    typAlmH.EqNo% = intFileNo%(intTextNo%)                                       ' EQ No.
    typAlmH.FileName$ = LengthLeft$(strFileNames$(intTextNo%) & Space$(26), 26)  ' アラームファイル名

    typAlmH.AlarmNo$ = LengthLeft$(strConvHelp$(1), 6)                           ' Alarm ID
    typAlmH.AlarmText$ = LengthLeft$(strConvHelp$(2), DEF_HELP_TEXTLEN%)         ' アラームテキスト
    typAlmH.HelpText$ = LengthLeft$(strConvHelp$(3), DEF_HELP_TEXTLEN%) _
    & vbCrLf & LengthLeft$(strConvHelp$(4), DEF_HELP_TEXTLEN%) _
    & vbCrLf & LengthLeft$(strConvHelp$(5), DEF_HELP_TEXTLEN%)                    ' ヘルプテキスト
    typAlmH.lngAlmID& = CLngChk&(typAlmH.AlarmNo$)                               ' Alarm ID(Long値)

    ' 検索用AlarmCodeの設定
    If typAlmH.EqNo% > 0 Then

        lngCount& = g_typEqAlarmHelpText(typAlmH.EqNo%).lngEqAlmHelpCount& + 1&
        g_typEqAlarmHelpText(typAlmH.EqNo%).lngEqAlmHelpCount& = lngCount&
        typAlmH.ItemNo& = lngCount&

        ReDim Preserve g_typEqAlarmHelpText(typAlmH.EqNo%).typAlmHelpList(1& To lngCount&) As AlarmHelpListFileType
        g_typEqAlarmHelpText(typAlmH.EqNo%).typAlmHelpList(lngCount&) = typAlmH

    End If
    
Return

L_Err:

        intResult% = MsgBox(strMes$, vbOKOnly, "SYSTEM INIT ERROR MESSAGE")

Return

End Function
'----------------------------------------------------------------------------

' アラームレコード番号からアラームIDを検索する
Public Function GetAlarmIdfromAlarmNo( _
    ByVal intEqNo As Integer, ByVal lngAlmRecNo As Long, _
    Optional ByRef intUnitNo As Integer = 0) As Long

    Dim lngRet      As Long
    Dim lngId       As Long
    Dim lngRecord   As Long

    lngRet& = 0&
    intUnitNo% = 0

    lngRecord& = lngAlmRecNo&
    If 0& < lngAlmRecNo& Then

        lngRet& = m_typEqAlarmText(intEqNo%).typAlmList(lngRecord&).lngAlmID&
        intUnitNo% = m_typEqAlarmText(intEqNo%).typAlmList(lngRecord&).UnitNo%
    End If

    GetAlarmIdfromAlarmNo& = lngRet&

End Function
'----------------------------------------------------------------------------

' アラームIDからアラームレコード番号を検索する
Public Function GetAlarmRecNofromAlarmId( _
    ByVal intEqNo As Integer, ByVal lngAlmID As Long, _
    Optional ByRef intUnitNo As Integer = 0) As Long

    Dim lngRet      As Long
    Dim lngLp1      As Long

    lngRet& = 0&
    intUnitNo% = 0

    If lngAlmID& > 0& Then

        For lngLp1& = 1 To m_typEqAlarmText(intEqNo%).lngEqAlmCount&
            If lngAlmID& = m_typEqAlarmText(intEqNo%).typAlmList(lngLp1&).lngAlmID& Then
                lngRet& = lngLp1&
                Exit For
            End If
        Next lngLp1&
    End If

    GetAlarmRecNofromAlarmId& = lngRet&

End Function
'----------------------------------------------------------------------------

' アラームレコード番号からアラームデータを渡す
Public Function GetAlarmDatafromAlarmNo( _
    ByVal intEqNo As Integer, ByVal lngAlmRecNo As Long, _
    ByRef typAlarmData As AlarmListFileType) As Long

    Dim lngRet          As Long
    Dim lngRecord       As Long

    Call Err.Clear
    On Error GoTo ExitFunc ' lngAlmRecNo がﾚﾝｼﾞ外の時は0を返させる

    lngRet& = 0&

    lngRecord& = lngAlmRecNo&
    If 0& < lngAlmRecNo& Then
        typAlarmData = m_typEqAlarmText(intEqNo%).typAlmList(lngRecord&)
        lngRet& = 1&
    End If

ExitFunc:
    On Error GoTo 0
    GetAlarmDatafromAlarmNo& = lngRet&

End Function
'----------------------------------------------------------------------------

' Rep. 2015/11/25 by Y.Tanabe ***>
' アラームIDからアラームデータを渡す
Public Function GetAlarmData(ByVal lngALID As Long, _
                             ByRef typAlarmData As AlarmListFileType) As Long

    Dim lngRet          As Long
    Dim lngRecord       As Long
    Dim Lp1             As Long
    Dim Lp2             As Long
    Dim lngCount        As Long

    Call Err.Clear
    On Error GoTo ExitFunc ' lngAlmRecNo がﾚﾝｼﾞ外の時は0を返させる
    
    lngRet& = 0&

    For Lp1& = 1 To SYS_EQ_ALARM_FILE_MAX%
        lngCount& = m_typEqAlarmText(Lp1&).lngEqAlmCount
        For Lp2& = 1 To lngCount&
            If lngALID& = m_typEqAlarmText(Lp1&).typAlmList(Lp2&).lngAlmID Then
                typAlarmData = m_typEqAlarmText(Lp1&).typAlmList(Lp2&)
                lngRet& = 1&
            End If
        Next Lp2&
    Next Lp1&
    
ExitFunc:
    On Error GoTo 0
    GetAlarmData& = lngRet&

End Function
'----------------------------------------------------------------------------
' <***

' Rep. 2016/01/08 by Y.Tanabe ===>
'' アラームIDからヘルプテキストを渡す
'Public Function GetAlarmHelpTextfromAlarmID( _
'    ByVal intEqNo As Integer, ByVal strAlmID As String, _
'    ByRef strHelp_E As String, ByRef strHelp_J As String) As Long
'
'    Dim lngRet          As Long
'    Dim lngLp1          As Long
'
'    lngRet& = 0&
'
'    With g_typEqAlarmHelpText(intEqNo%)
'        For lngLp1& = 1 To .lngEqAlmHelpCount&
'            With .typAlmHelpList(lngLp1&)
'                If strAlmID$ = .AlarmNo$ Then
'                    strHelp_E$ = .HelpText$
'                    strHelp_J$ = .HelpText$
'                    lngRet& = lngLp1&
'                    Exit For
'                End If
'            End With
'        Next lngLp1&
'    End With
'
'    GetAlarmHelpTextfromAlarmID = lngRet&
'
'End Function
''----------------------------------------------------------------------------
' アラームIDからヘルプテキストを渡す
Public Function GetAlarmHelpTextfromAlarmID(ByVal lngALID As Long, _
                                            ByRef strHelp_E As String, _
                                            ByRef strHelp_J As String) As Long

    Dim lngRet          As Long
    Dim Lp1             As Long
    Dim Lp2             As Long
    Dim lngCount        As Long

    lngRet& = 0&

    For Lp1& = 1 To SYS_EQ_ALARM_FILE_MAX%
        With g_typEqAlarmHelpText(Lp1&)
        
            lngCount& = m_typEqAlarmText(Lp1&).lngEqAlmCount
            For Lp2& = 1 To lngCount&
                With .typAlmHelpList(Lp2&)
                    If lngALID = .lngAlmID& Then
                        strHelp_E$ = .HelpText$
                        strHelp_J$ = .HelpText$
                        lngRet& = Lp2&
                        Exit For
                    End If
                End With
            Next Lp2&
        End With
    Next Lp1&
    
    GetAlarmHelpTextfromAlarmID = lngRet&

End Function
'----------------------------------------------------------------------------
' <===

' アラーム情報取得 (intRecNumber = アラームのレコード番号)
Public Function fncGetAlarmList(ByVal lngRecNumber As Long, ByRef AlarmFile As AlarmListFileType) As Boolean

    ' 変数宣言
    Dim intFileNumber   As Integer
    Dim intMax          As Integer
    Dim typAlarmFile    As AlarmListFileType

    ' エラートラップ
    Err.Clear: On Error GoTo Err

    ' レコード番号判定
    ' Rep. 2015/11/20 by Y.Tanabe ***>
    'intMax% = g_typSystemParam.typEq.intEqCount%
    intMax% = SYS_EQ_ALARM_FILE_MAX%
    ' <***
    If (lngRecNumber& < 1&) Or (lngRecNumber& > GetAlarmTextCount&(intMax%)) Then
        fncGetAlarmList = False
        Exit Function
    End If
    ' アラームランダムファイル読込
    intFileNumber% = FreeFile%
    Open m_strAlarmFileName$ For Random Access Read As #intFileNumber Len = MDEF_RECODELENGTH%
        Get #intFileNumber, lngRecNumber&, typAlarmFile
    Close #intFileNumber
    AlarmFile = typAlarmFile
    fncGetAlarmList = True
    Exit Function
Err:
    fncGetAlarmList = False
    Resume ErrExit
ErrExit:
    Exit Function
End Function
