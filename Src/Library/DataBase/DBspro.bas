Attribute VB_Name = "DbsproModule"
'============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'       ウェハー剥離装置
'
'           [ Process data history Code Module ]
'
'           プロセスデータ(トラッキング)履歴記録(コードモジュール)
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
Private Const MDEF_PRO_DEF_LOG_DATE_MAX  As Integer = 30

' ==================================================================
'   変数宣言
' ==================================================================
Private m_clsProLog                 As TextLogClass     ' TextLogClass
' ------------------------------------------------------------------

' Host Log Classの初期化
Public Sub subInitProLog( _
    Optional ByVal intLimit As Integer = MDEF_PRO_DEF_LOG_DATE_MAX%)

    Dim strLogFolder    As String

    Err.Clear: On Error Resume Next

    Set m_clsProLog = Nothing
    Set m_clsProLog = New TextLogClass

    strLogFolder$ _
        = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_DATABASE_DIR$ & SYS_PRO_LOG_DIR$

    If Len(Trim$(Dir$(strLogFolder$, vbDirectory))) <= 0 Then

        MkDir strLogFolder$
    End If

    Call m_clsProLog.subInitLogSetting(strLogFolder$, intLimit%)

End Sub
' ------------------------------------------------------------------

Public Sub subDeleteProLog()

    Call m_clsProLog.subDeleteLog

End Sub
' ------------------------------------------------------------------

Public Sub subTerminateProLog()

    Set m_clsProLog = Nothing

End Sub
' ------------------------------------------------------------------

' プロセスデータ記録
Public Function fncWriteProLog(ByRef typProData As ProcessDataType, ByVal intJorE_Flag As Integer) As Integer

    Dim strTitle            As String
    Dim intResult           As Integer
    Dim strMsg              As String
    Dim blnRet              As Boolean
    Dim intRet              As Integer
    Dim intTime             As Integer
    Dim strCaption          As String
    Dim strMessage          As String
    Dim strTimework         As String

    On Error Resume Next

    ' Error Message表示時間設定
    intTime% = 3000

    intResult% = 0

    ' 記録判定(DB使用有無)
    If g_typSystemParam.typFunction.intDBSuport% = 0 Then
        Exit Function
    End If

        ' プロセスデータをセットする
        strMsg$ = ""

        With typProData
            ' 日付
            If Len(.strDate$) = 14 Then
                strTimework$ = .strDate$
                strTimework$ = Left$(strTimework$, 4) & "/" & Mid$(strTimework$, 5, 2) & "/" _
                                & Mid$(strTimework$, 7, 2) & " " & Mid$(strTimework$, 9, 2) & ":" _
                                & Mid$(strTimework$, 11, 2) & ":" & Mid$(strTimework$, 13, 2)
                strMsg$ = strTimework$ & " :"
            ElseIf Len(.strDate$) = 19 Then
                strMsg$ = .strDate$ & " :"
            Else
                strMsg$ = "    /  /  _  :  :  " & " :"
            End If

            ' ステーション名称
            strMsg$ = strMsg$ & .strStationName$ & ","

            ' Wafer ID
            strMsg$ = strMsg$ & .strWaferID$ & ","

            ' Qr Code
            strMsg$ = strMsg$ & .strQRCode$ & ","
            
            ' 状態
            strMsg$ = strMsg$ & .strStatus$ & ","

            ' Cassette No.
            strMsg$ = strMsg$ & Format$(.intCasNo%, "0") & ","

            ' Slot
            strMsg$ = strMsg$ & Format$(.intSlot%, "00") & ","

            ' Lot
            strMsg$ = strMsg$ & .strLot$ & ","

            ' Num
            strMsg$ = strMsg$ & .strNum$ & ","

            ' Recipe ID
            strMsg$ = strMsg$ & .strRecipeID$ & ","

            ' Login User
            strMsg$ = strMsg$ & .strLoginUser$

        End With

        ' ログ書込
        ' Host Messageの保存
        blnRet = m_clsProLog.fncWriteLog(strMsg$)

        ' エラー判定
        If (Not blnRet) Then

            strCaption = "Log File Write error."
            strMessage = "Process log file write error."

            Call frmMsgBox.ShowMessageBox(strCaption$, strMessage$, intTime%)
        End If

        fncWriteProLog% = intResult%
End Function
' ------------------------------------------------------------------
