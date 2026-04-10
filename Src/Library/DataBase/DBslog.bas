Attribute VB_Name = "DbslogModule"
'============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'       ウェハー剥離装置
'
'           [ Operation Log Data Base Module ]
'
'           オペレーションログデータベースの操作を行う関数群（Text版）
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
'   変数宣言
' ==================================================================
Private m_clsOpLog                  As TextLogClass     ' TextLogClass
' ------------------------------------------------------------------

' Host Log Classの初期化
Public Sub subInitOpLog( _
    Optional ByVal intLimit As Integer = MDEF_OP_DEF_LOG_DATE_MAX%)

    Dim strLogFolder    As String

    Err.Clear: On Error Resume Next

    Set m_clsOpLog = Nothing
    Set m_clsOpLog = New TextLogClass

    strLogFolder$ _
        = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_DATABASE_DIR$ & SYS_OPERATION_LOG_DIR$

    If Len(Trim$(Dir$(strLogFolder$, vbDirectory))) <= 0 Then

        MkDir strLogFolder$
    End If

    Call m_clsOpLog.subInitLogSetting(strLogFolder$, intLimit%)

End Sub
' ------------------------------------------------------------------

Public Sub subDeleteOpLog()

    Call m_clsOpLog.subDeleteLog

End Sub
' ------------------------------------------------------------------

Public Sub subTerminateOpLog()

    Set m_clsOpLog = Nothing

End Sub
' ------------------------------------------------------------------

' ==================================================================
'
'                  O P E R A T I O N  L O G
'
'                               2005/02/25  Code by Hideharu Tozawa
' ==================================================================
' 操作書込処理
' strType : オペレーションログ検索識別子
'     "0" : モニターオペレーション
'     "1" : 装置パネルオペレーション
'     "A" : Parameter Utilityオペレーション
'     "B" : Recipe Utilityオペレーション
Public Function fncWriteOpLog( _
    ByVal strFunction As String, ByVal strDummy As String, _
    ByVal strOperation_E As String, ByVal strOperation_J As String, _
    ByVal strType As String, ByVal strCurrentAccount As String, _
    ByVal intJorE_Flag As Integer) As Integer

    Dim blnRet              As Boolean
    Dim intTime             As Integer
    Dim strMes              As String
    Dim strCaption          As String
    Dim strMessage          As String
        
    ' Error Message表示時間設定
    intTime% = 3000

    strFunction$ = UCase(strFunction$)
    
    strMes$ _
        = LengthLeft$(strCurrentAccount$, 16) & "," _
        & LengthLeft$(strFunction$, 32) & "," _
        & LengthLeft$(strOperation_J$, 48) & "," _
        & LengthLeft$(strOperation_E$, 48) & "," _
        & strType$

    strMes$ = Format$(Now, "yyyy/mm/dd hh:nn:ss :") & strMes$

    ' ログ書込
    ' Host Messageの保存
    blnRet = m_clsOpLog.fncWriteLog(strMes$)

    ' エラー判定
    If (Not blnRet) Then

        strCaption = "Log File Write error."
        strMessage = "Operation log file write error."

        Call frmMsgBox.ShowMessageBox(strCaption$, strMessage$, intTime%)
    End If

End Function
' ------------------------------------------------------------------
