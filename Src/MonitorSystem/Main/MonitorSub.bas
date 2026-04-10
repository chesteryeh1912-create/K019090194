Attribute VB_Name = "MonitorSubModule"
'============================================================================
'
'       ウェハー剥離装置
'
'           [ MonitorSub ]
'
'           サブ プログラム
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit

' オペレーションキー動作判定
Public Sub OperationKeyPanelService( _
    ByVal KeyCode As Integer, ByVal Shift As Integer)

    Dim intRet      As Integer
    Dim intOnOff    As Integer

End Sub

Public Sub subTextDatabaseInitialize(ByVal strPath As String)

    Dim intResult   As Integer
    Dim intLp       As Integer
    Dim strDirName  As Integer
    Dim lngResult   As Long

    lngResult& = InitializeDBLibrary&(strPath$)

    ' Lot
    intResult% = ptyLotLimit()
    Call subInitLotLog(intResult%)

    ' Alarm
    intResult% = ptyAlarmLimit()
    Call subInitAlarmLog(intResult%)

    ' Operation
    intResult% = ptyOpLimit()
    Call subInitOpLog(intResult%)

    ' Pro
    intResult% = ptyProLimit()
    Call subInitProLog(intResult%)

End Sub

Public Sub subTextDatabaseTerm()

    ' Lot
    Call subTerminateLotLog

    ' Alarm
    Call subTerminateAlarmLog

    ' Operation
    Call subTerminateOpLog

    ' Pro
    Call subTerminateProLog

End Sub

' 指定フォルダをコピーする
Public Sub subLogFolderCopy(ByVal strPathA As String, ByVal strPathB As String)

    Dim blnRet  As Boolean
    Dim Folder  As Object

    On Error GoTo LErr
    blnRet = False

    Set Folder = CreateObject("Scripting.FileSystemObject")

    If Right$(strPathA$, 1) = "\" Then
        strPathA$ = Left$(strPathA$, Len(strPathA$) - 1)
    End If
    If Right$(strPathB$, 1) = "\" Then
        strPathB$ = Left$(strPathB$, Len(strPathB$) - 1)
    End If

    Folder.CopyFolder strPathA$, strPathB$, True

LErr_End:
    Set Folder = Nothing
    Exit Sub

LErr:
    Call subLocalLogPrintAlwaysER("MonitorSubModule subLogFolderCopy ERR NO = " & CStr(Err.Number) & " " & Err.Description, True)
    Resume LErr_End
End Sub

' キャラクタHEXをASCII文字列に変換する
Public Function fncHextoAscii(strHex As String) As String

    Dim intWordCount    As Integer
    Dim intLp           As Integer
    Dim strWork         As String

    strWork$ = ""

    If HexCheck(strHex$) = 1 Then
        ' Hex表記データのみ
        If (Len(strHex$) Mod 4) = 0 Then
            ' データの過不足なし
            intWordCount% = Len(strHex$) / 4
            strWork$ = ""
            For intLp% = 1 To intWordCount% * 2
                strWork$ = strWork$ & Chr("&h" & Mid$(strHex$, (intLp% - 1) * 2 + 1, 2))
            Next intLp%
        End If

    fncHextoAscii$ = strWork$

    End If

End Function

' BCDをASCII文字列に変換する
Public Function fncBCDtoAscii(lngData As Long) As String

    Dim intWordCount    As Integer
    Dim intLp           As Integer
    Dim strWork         As String

    strWork$ = ""

    For intLp% = 1 To 4
        strWork$ = Chr$((LBitShiftRight(lngData, 4 * (intLp% - 1)) And &HF&) + &H30) & strWork$
    Next intLp%

    fncBCDtoAscii = strWork$

End Function

' バイナリ(Hex)をASCII文字列に変換する
Public Function fncBintoAscii(lngData As Long) As String

    Dim intWordCount    As Integer
    Dim intLp           As Integer
    Dim strWork         As String
    Dim lngWork         As Long

    strWork$ = ""
    lngWork& = lngData&

    For intLp% = 1 To 4
        strWork$ = Chr$((lngWork& Mod 10) + &H30) & strWork$
        lngWork& = lngWork& \ 10
    Next intLp%

    fncBintoAscii = strWork$

End Function

' キャラクタの値をフォーマットにあわせる
Public Function fncConvFormat(strChar As String, strFormat As String) As String

    Dim intFmtLen   As Integer
    Dim intLp       As Integer
    Dim intPos      As Integer
    Dim strWork     As String

    fncConvFormat$ = ""
    strWork$ = ""
    intPos% = Len(strChar$)
    intFmtLen% = Len(strFormat$)

    If intFmtLen% <> 0 Then
        If Left$(strFormat$, 1) = "*" Then
            strWork$ = Left$(strChar$ & Space$(intFmtLen%), intFmtLen%)
        Else
            For intLp% = intFmtLen% To 1 Step -1
                Select Case Mid$(strFormat$, intLp%, 1)
                Case "#"
                    If 0 < intPos% Then
                        strWork$ = Mid$(strChar$, intPos%, 1) & strWork$
                        intPos% = intPos% - 1
                    Else
                        strWork$ = " " & strWork$
                    End If
                Case "."
                    strWork$ = "." & strWork$
                Case "_"
                    strWork$ = " " & strWork$
                End Select
            Next intLp%
        End If
    End If

    fncConvFormat$ = strWork$

End Function

' tabをスペースに変換する
Public Function fncTabtoSpace(strBuff As String) As String

    Dim intLp           As Integer
    Dim strWork         As String
    Dim strChar         As String

    On Error Resume Next

    strWork$ = ""

    For intLp% = 1 To Len(strBuff$)
        strChar$ = Mid$(strBuff$, intLp%, 1)
        If strChar$ = vbTab Then
            strChar$ = " "
        End If
        strWork$ = strWork$ & strChar$
    Next intLp%

    fncTabtoSpace$ = strWork$

End Function

Public Function fncGetMelsecPortMax() As Integer

    Dim intRet      As Integer
    Dim strIniFile  As String
    Dim strRet      As String

    strIniFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST1_DIR$ & SYS_PLCSETTING_INI$
    strRet$ = vbGetIniString("MELSEC_SETTING", "MelsecPortMax", "0", strIniFile$, ";")

    If DegitCheck(strRet$) = 1 Then
        intRet% = CInt(strRet$)
    Else
        intRet% = 0
    End If

    fncGetMelsecPortMax% = intRet%

End Function
'----------------------------------------------------------------------------

' 起動後のPLC信号の初期化
Public Sub subInitPLC_Signal()

    ' 現状処理は特に無し

End Sub
