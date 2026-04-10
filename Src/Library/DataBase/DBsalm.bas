Attribute VB_Name = "DbsalmModule"
'============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'       ウェハー剥離装置
'
'           [ Alarm History Data Base Module ]
'
'           アラーム履歴データベースの操作を行う関数群（Text版）
'----------------------------------------------------------------------------
'
'                           First-Revision  ????/??/??
'                                  Code-By  H.Tozawa
'
'============================================================================
Option Explicit

' ==================================================================
'   定数宣言
' ==================================================================
Private Const MDEF_OP_DEF_LOG_DATE_MAX  As Integer = 30


' ==================================================================
'   構造体宣言
' ==================================================================
Private Type DataBaseTimeType
    StartDt             As String                   ' 開始日付
    StartTm             As String                   ' 開始時間
    EndDt               As String                   ' 終了日付
    EndTm               As String                   ' 終了時間
End Type

Public Type DbAlarmBodyType
    EqName              As String                   ' 装置名
    AlmNum              As Long                     ' ｱﾗｰﾑ番号
    AlmColor            As Integer                  ' ｱﾗｰﾑ表示色
    AlmAddr             As String                   ' ｱﾗｰﾑｱﾄﾞﾚｽ
    AlmText             As String                   ' ｱﾗｰﾑﾃｷｽﾄ
    AlmAccount          As String                   ' ｱｸｾｽﾚﾍﾞﾙ
    AlmTime             As DataBaseTimeType         ' 開始/終了 日付時刻
End Type

' ==================================================================
'   変数宣言
' ==================================================================
Private m_clsAlarmLog                   As TextLogClass     ' TextLogClass
' ------------------------------------------------------------------

' Alarm Log Classの初期化
Public Sub subInitAlarmLog( _
    Optional ByVal intLimit As Integer = MDEF_OP_DEF_LOG_DATE_MAX%)

    Dim strLogFolder    As String

    Err.Clear: On Error Resume Next

    Set m_clsAlarmLog = Nothing
    Set m_clsAlarmLog = New TextLogClass

    strLogFolder$ _
        = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_DATABASE_DIR$ & SYS_ALARM_LOG_DIR$

    If Len(Trim$(Dir$(strLogFolder$, vbDirectory))) <= 0 Then

        MkDir strLogFolder$
    End If

    Call m_clsAlarmLog.subInitLogSetting(strLogFolder$, intLimit%)

End Sub
' ------------------------------------------------------------------

Public Sub subDeleteAlarmLog()

    Call m_clsAlarmLog.subDeleteLog

End Sub
' ------------------------------------------------------------------

Public Sub subTerminateAlarmLog()

    Set m_clsAlarmLog = Nothing

End Sub
' ------------------------------------------------------------------

' ==================================================================
'
'                  A L A R M  L O G
'
'                               2005/02/25  Code by Hideharu Tozawa
' ==================================================================
' 操作書込処理
Public Function fncSaveTheAlarmHistory( _
    ByVal intJorE_Flag As Integer, _
    ByRef AlmData As DbAlarmBodyType) As Integer
    Dim blnRet          As Boolean
    Dim intRet          As Integer
    Dim intTime         As Integer
    Dim intDataBase     As Integer
    Dim strSetStart     As String
    Dim strSetEnd       As String
    Dim strStartDate    As String
    Dim strStartTime    As String
    Dim strEndDate      As String
    Dim strEndTime      As String
    Dim strMes          As String
    Dim strCaption      As String
    Dim strMessage      As String

    intRet% = 0

    ' Error Message表示時間設定
    intTime% = 3000

    strStartDate$ = Left$(Trim$(AlmData.AlmTime.StartDt$) & Space$(8), 8)
    strStartTime$ = Left$(Trim$(AlmData.AlmTime.StartTm$) & Space$(6), 6)
    strEndDate$ = Left$(Trim$(AlmData.AlmTime.EndDt$) & Space$(8), 8)
    strEndTime$ = Left$(Trim$(AlmData.AlmTime.EndTm$) & Space$(6), 6)
'20220214 allen modify 20230322 replace "_" to ""
    strSetStart$ _
        = Left$(strStartDate$, 4) & "/" & Mid$(strStartDate$, 5, 2) & "/" _
        & Mid$(strStartDate$, 7, 2) & " " _
        & Left$(strStartTime$, 2) & ":" & Mid$(strStartTime$, 3, 2) & ":" _
        & Mid$(strStartTime$, 5, 2)
    strSetEnd$ _
        = Left$(strEndDate$, 4) & "/" & Mid$(strEndDate$, 5, 2) & "/" _
        & Mid$(strEndDate$, 7, 2) & " " _
        & Left$(strEndTime$, 2) & ":" & Mid$(strEndTime$, 3, 2) & ":" _
        & Mid$(strEndTime$, 5, 2)
    
    strMes$ = Left$(AlmData.EqName$ & Space$(12), 12) & "," _
        & strSetStart$ & " - " & strSetEnd$ & "," _
        & AlmData.AlmText$ & "," _
        & Format(AlmData.AlmNum&, "000000") & "," _
        & Left$(AlmData.AlmAccount$ & Space(16), 16) & "," _
        & Format$(AlmData.AlmColor%)
'    strSetStart$ _
'        = Left$(strStartDate$, 4) & "-" & Mid$(strStartDate$, 5, 2) & "-" _
'        & Mid$(strStartDate$, 7, 2) & "_" _
'        & Left$(strStartTime$, 2) & ":" & Mid$(strStartTime$, 3, 2) & ":" _
'        & Mid$(strStartTime$, 5, 2)
'    strSetEnd$ _
'        = Left$(strEndDate$, 4) & "-" & Mid$(strEndDate$, 5, 2) & "-" _
'        & Mid$(strEndDate$, 7, 2) & "_" _
'        & Left$(strEndTime$, 2) & ":" & Mid$(strEndTime$, 3, 2) & ":" _
'        & Mid$(strEndTime$, 5, 2)
'
'    strMes$ = Left$(AlmData.EqName$ & Space$(12), 12) & "," _
'        & strSetStart$ & " - " & strSetEnd$ & "," _
'        & AlmData.AlmText$ & "," _
'        & Format(AlmData.AlmNum&, "000000") & "," _
'        & Left$(AlmData.AlmAccount$ & Space(16), 16) & "," _
'        & Format$(AlmData.AlmColor%)
    ' ログ書込
    blnRet = m_clsAlarmLog.fncWriteLog(strMes$)

    ' エラー判定
    If (Not blnRet) Then

        strCaption$ = "History write error."
        strMessage$ = "Alarm history database write error."

            
            
        Call frmMsgBox.ShowMessageBox(strCaption$, strMessage$, intTime%)
    
        intRet% = 1
    End If

    fncSaveTheAlarmHistory = intRet%

End Function
' ------------------------------------------------------------------
