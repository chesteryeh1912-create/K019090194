Attribute VB_Name = "SysMain"
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'       SysMain         SysMain.bas
'
'           SysMain Module
'
' =============================================================================
Option Explicit
' =============================================================================
'   構造体宣言
' =============================================================================
'<--- ins. 2018/10/23 J.Hsieh --->
Public g_strSoftRevDate             As String

Public Type SystemSettingType
    blnEnglishFlag          As Integer  ' 0: English 1: Japanese
    blnMaxWindow            As Boolean  ' Window maximize when open the window at first time
    strLogPath              As String   ' Log Path
End Type

Public Type LotHistorySettingType
    intLogItemCount         As Integer  ' Lot History 検索Item数
    intLogItemLen()         As Integer  ' Lot History 検索Item 文字数
    strLogItemCode()        As String   ' Lot History 検索Item Code
    strLogItemTtl()         As String   ' Lot History 検索Item Title
    blnLogItemSearch()      As Boolean  ' Lot History 検索の有無
    intLogLimit             As Integer  ' Log保存期限(day)
    lngDispMax              As Long     ' 表示最大件数
End Type

Public Type HostLogSettingType
    intHsmsSuport           As Integer
    intSecsSuport           As Integer
    intHostPortCount        As Integer  ' Host Log Port Count
    intLogLimit             As Integer  ' Log保存期限(day)
End Type

Public Type AlarmHistorySettingType
    intLogLimit             As Integer  ' Log保存期限(day)
    lngDispMax              As Long     ' 表示最大件数
End Type

Public Type OperationLogSettingType
    intLogLimit             As Integer  ' Log保存期限(day)
    lngDispMax              As Long     ' 表示最大件数
End Type

Public Type ProHistorySettingType
    intLogLimit             As Integer  ' Log保存期限(day)
    lngDispMax              As Long     ' 表示最大件数
End Type

'add. 2013/12/06 K.Kimura OHTログ追加 --->
Public Type OHTLogSettingType
    intLogLimit             As Integer  ' Log保存期限(day)
    lngDispMax              As Long     ' 表示最大件数
    intOHTSuport            As Integer
End Type
'<--- add. 2013/12/06 K.Kimura OHTログ追加

Public Type UnitNameSettingType
    intUnitCount            As Integer  ' Unit数
    strUnitName()           As String   ' UnitName
End Type

Public Type DBUtilityType
    typSystemParam          As SystemSettingType
    typLotHistoryParam      As LotHistorySettingType
    typHostLogParam         As HostLogSettingType
    typAlarmHistorySetting  As AlarmHistorySettingType
    typOperationLogSetting  As OperationLogSettingType
    typProHistoryParam      As ProHistorySettingType
'add. 2013/12/06 K.Kimura OHTログ追加 --->
    typOHTLogParam          As OHTLogSettingType
'<--- add. 2013/12/06 K.Kimura OHTログ追加
    typUnitNameParam        As UnitNameSettingType
End Type
' =============================================================================
'   定数宣言
' =============================================================================
Public Const DEF_LINE_TOPBOTTOM             As Integer = 2      ' 上段表示の項目及びボトムのスクロールバー
Private Const MAX_INTERNAL_COMMAND_LENGTH = 5                   ' 内部コマンド長
Private Const MDEF_DEFAULT_LOG_LIMIT        As Integer = 30     ' LOGの保存期間(day)
Private Const MDEF_DEFAULT_DISP_MAX         As Long = 32000     ' 表示最大件数

' 共通Form Size
Public Const DEF_FORMSIZE_WIDTH             As Integer = 14955
Public Const DEF_FORMSIZE_HEIGHT            As Integer = 9360

' =============================================================================
'   変数宣言
' =============================================================================
Public intConfigError               As Integer              ' 1=コンフィギュレーション未設定
Public intDBUseBit                  As Integer              ' Bit0=LotHistory   ,Bit1=AlarmHistory   ,Bit2=OperationLog
'
Private strH_SendTo                 As String               ' コマンド送信元記憶(応答データ送信先を保存)
Private strH_TID                    As String               ' トランザクションID
Private intH_ProcessType            As Integer              ' ヘッダー処理区分
Private intH_TransferMode           As Integer              ' ヘッダー転送モード
Private intH_TransferType           As Integer              ' ヘッダー転送タイプ
Private intH_LanguageMode           As Integer              ' ヘッダー言語モード
Private lngWaitTimer                As Long                 ' 受信タイムアウト判定用
Public intFormReadyFlag(10)         As Integer              ' フォーム初期化完了フラグ
Public g_typDBUtility               As DBUtilityType        ' TxtDBUtility設定
'------------------------------------------------------------------------------

' DBUtility起動
Public Sub Main()
    Dim intResult       As Integer
    Dim strFile1        As String
    Dim strFile2        As String
    Dim strMsg          As String
'<--- ins. 2018/10/23 J.Hsieh --->
    Dim strExePath  As String
    
    ' 重複起動防止
    If App.PrevInstance Then
        End
    End If
    
'<--- ins. 2018/10/23 J.Hsieh Subprogram execution date information --->
    strExePath = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_EXE_DIR$ & SYS_EXE_SUBPROGRAM_NAME & ".exe"     ' App.EXEName = Get the file name
    g_strSoftRevDate = Format(FileDateTime(strExePath), "yymmdd")                       ' FiledateTime = Date the file was last modified, ex:2018/6/19
    
    ' 画面情報を保存する
    Call ScreenTypeInit

    ' ツールバーデータ初期化
    Call subSetBmpPath(SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_BMP_DIR$)
    Call InitToolBarData
    
    frmDBUtility.Show
    
Exit Sub

' 初期化エラー終了
LInit_Err:
    intResult% = MsgBox(strMsg$, vbOKOnly, "SYSTEM INIT ERROR MESSAGE")
End Sub
'------------------------------------------------------------------------------

' ﾂｰﾙﾋﾝﾄ表示
' 戻り値:True ﾂｰﾙﾍﾙﾌﾟ表示 False 非表示
Public Function fncShowHelp(ByRef strHelpMes As String, ByVal ctlShowControl As Control, ByVal ctlPanel As Control, ByVal ctlFontSizePic As Control) As Boolean
    ' 変数宣言
    Dim intFontWidth    As Integer
    Dim intFontHeight   As Integer
    '
    ' 表示ﾒｯｾｰｼﾞ判定
    If strHelpMes$ = vbNullString$ Then
        '
        ' 表示していない
        ctlPanel.Visible = False
        fncShowHelp = False
        Exit Function
        '
    End If
    '
    intFontWidth = ctlFontSizePic.TextWidth("#")         ' ﾌｫﾝﾄ幅取得
    intFontHeight = ctlFontSizePic.TextHeight("#")       ' ﾌｫﾝﾄ高さ取得
    '
    ' ﾂｰﾙﾋﾝﾄ設定
    ctlPanel.Left = ctlShowControl.Left
    ctlPanel.Top = ctlShowControl.Top + ctlShowControl.Height + intFontHeight \ 2
    ctlPanel.Height = intFontHeight + intFontHeight \ 2
    ctlPanel.Width = intFontWidth * Len(strHelpMes)
    ctlPanel.BackColor = &HC0FFFF
    ctlPanel.Outline = True
    ctlPanel.Caption = strHelpMes
    ctlPanel.Visible = True
    '
    ' 表示完了
    fncShowHelp = True
    '
End Function
'------------------------------------------------------------------------------

' ﾀｲﾄﾙ設定処理
Public Function fncGetTitleName(ByVal intTitleType As Integer) As String
    '
    ' English

    ' English
    Select Case intTitleType%
    Case 0
        fncGetTitleName$ = "Lot history"
    Case 1
        fncGetTitleName$ = "Alarm history"
    Case 2
        fncGetTitleName$ = "Operation log"
    Case 3
        fncGetTitleName$ = "HSMS log"
    End Select
    '
End Function
'------------------------------------------------------------------------------

' ﾒｯｾｰｼﾞ表示処理
Public Function fncMessageWindow(ByVal intMessageNo As Integer, ByRef strCaption As String, ByRef strMes1 As String, ByRef strMes2 As String, ByRef strMes3 As String) As Integer
    ' 変数宣言
    Dim intRet          As Integer
    Dim frm1Button      As Form
    Dim frm2Button      As Form
    '
    ' 変数初期化
    intRet% = 0
    '
    ' ﾒｯｾｰｼﾞｺｰﾄﾞ判定
    Select Case intMessageNo%
    ' --- ﾌｧｲﾙ/印刷処理ﾒｯｾｰｼﾞ
    Case 3
        ' ﾌｧｲﾙｺﾋﾟｰ正常終了
        Set frm1Button = New frm1Button
        
        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Error", "RED", "File copy unsuccessful.", "RED", "", "RED")

    Case 4
        ' ﾌｧｲﾙｺﾋﾟｰ正常終了
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "", "BLACK", "File copy complete.", "BLACK", "", "BLACK")

    Case 5
        ' ﾌｧｲﾙ名未入力ｴﾗｰ
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "", "BLACK", "Please input file name.", "RED", "", "BLACK")

    Case 6
        ' ﾌｧｲﾙ無しｴﾗｰ
        Set frm2Button = New frm2Button

        ' English
        intRet = frm2Button.fncShowMessage(strCaption, "OK", "CANCEL", "Error", "RED", "File not found.", "BLACK", "", "BLACK")

    Case 7
        ' ﾌｧｲﾙ存在確認
        Set frm2Button = New frm2Button

        ' English
        intRet = frm2Button.fncShowMessage(strCaption, "OK", "CANCEL", "Warning.", "RED", "File already exist.", "BLACK", "Overwrite ? ", "BLACK")

    Case 8
        ' ﾌｧｲﾙ書き込み正常終了
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "", "BLACK", "File output complete.", "BLACK", "", "BLACK")

    Case 9
        ' ﾃﾞｨｽｸ容量不足ｴﾗｰ
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Error", "RED", "Disk capacity not enough.", "RED", "", "BLACK")

    Case 10
        ' ﾌｧｲﾙ書き込み処理ｷｬﾝｾﾙ
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Warning!", "RED", "File output canceled.", "RED", "", "BLACK")

    Case 11
        ' ﾌｧｲﾙ書き込みｴﾗｰ
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Error", "RED", "File output not complete.", "RED", "", "BLACK")

    Case 12
        ' 印刷処理ｷｬﾝｾﾙ
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Attention!", "RED", "Print out not complete.", "RED", "", "BLACK")

    Case 13
        ' 印刷ｴﾗｰ
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Error", "RED", "Print out error.", "RED", "", "BLACK")

    Case 14
        ' 印刷中止確認
        Set frm2Button = New frm2Button

        ' English
        intRet = frm2Button.fncShowMessage(strCaption, "OK", "CANCEL", "Attention!", "RED", "Output cancel ?", "BLACK", "", "BLACK")

        '
    ' ﾌｧｲﾙ書込みの際，ﾃﾞﾌｫﾙﾄﾌｧｲﾙを選択した場合のｴﾗｰ表示
    Case 15
        'ｴﾗｰﾒｯｾｰｼﾞの表示
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, _
            "OK", "Error", "RED", "Can't output to Default Files.", "RED", "", "BLACK")

    ' --- ﾃﾞｰﾀﾍﾞｰｽﾒｯｾｰｼﾞ
    Case 20
        ' ﾃﾞｰﾀﾍﾞｰｽ作成完了
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "", "BLACK", "Database create successful.", "BLACK", "", "BLACK")

    Case 21
        ' ﾃﾞｰﾀﾍﾞｰｽ作成失敗
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Error", "RED", "Database create unsuccessful.", "RED", strMes3, "RED")

    Case 22
        ' 該当ﾃﾞｰﾀ無し
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "", "BLACK", "No Data", "RED", "", "BLACK")

    Case 25
        ' WorkSpace取得失敗
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Error", "RED", "Can't get workspace.", "RED", "", "RED")

    Case 26
        ' Databaseｵｰﾌﾟﾝ失敗
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Error", "RED", "Can't open database.", "RED", "", "RED")

    Case 27
        ' ﾚｺｰﾄﾞｾｯﾄ取得失敗
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Error", "RED", "Can't get recordset.", "RED", "Check database file please.", "RED")

    Case 28
        ' ﾃﾞｰﾀﾍﾞｰｽ修復実行確認
        Set frm2Button = New frm2Button

        ' English
        intRet = frm2Button.fncShowMessage(strCaption, "OK", "CANCEL", "Attention!", "BLACK", strMes1 & " Repair?", "BLACK", "", "BLACK")

    Case 29
        ' ﾃﾞｰﾀﾍﾞｰｽ修復失敗
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Error", "RED", "Database rapair error.", "RED", "", "RED")

    Case 30
        ' ﾃﾞｰﾀﾍﾞｰｽ最適化実行確認
        Set frm2Button = New frm2Button

        ' English
        intRet = frm2Button.fncShowMessage(strCaption, "OK", "CANCEL", "Attention!", "BLACK", strMes1 & " archive?", "BLACK", "", "BLACK")

    Case 31
        ' ﾃﾞｰﾀﾍﾞｰｽ最適化失敗
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Error", "RED", "Database archive error.", "RED", "", "RED")

    Case 32
        ' ﾃﾞｰﾀﾍﾞｰｽ処理完了
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "", "BLACK", "Completed.", "BLACK", "", "BLACK")

    Case 33
        ' ﾃﾞｰﾀﾍﾞｰｽなし
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Error", "RED", "Monitor database not found.", "RED", "", "RED")

    Case 34
        ' ﾃﾞｰﾀﾍﾞｰｽﾚｺｰﾄﾞ削除実行確認
        Set frm2Button = New frm2Button

        ' English
        intRet = frm2Button.fncShowMessage(strCaption, "OK", "CANCEL", "Attention!", "BLACK", "Delete database record", "BLACK", "over the limit count ?", "BLACK")

    Case 35
        ' ﾃﾞｰﾀﾍﾞｰｽﾚｺｰﾄﾞ削除失敗
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Error", "RED", "Database record delete unsuccessful.", "RED", "", "RED")

    Case 36
        ' ﾃﾞｰﾀﾍﾞｰｽﾚｺｰﾄﾞ削除件数未満
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Attention!", "BLACK", "Record count not over MAX count.", "RED", "", "RED")

    Case 37
        ' ﾃﾞｰﾀﾍﾞｰｽﾚｺｰﾄﾞ件数'0'
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Error!", "RED", "No records.", "RED", "", "RED")

    Case 38
        ' ﾃﾞｰﾀﾍﾞｰｽﾚｺｰﾄﾞ削除完了
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "", "BLACK", "Database record delete successful.", "BLACK", "", "BLACK")

    Case 39
        ' データベースインポート完了
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "", "BLACK", "Database import successful.", "BLACK", "", "BLACK")

    Case 40
        ' データベース作成失敗
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Error", "RED", "Database import unsuccessful.", "RED", strMes3, "RED")

    ' --- ﾃﾞｰﾀﾍﾞｰｽ参照ｴﾗｰﾒｯｾｰｼﾞ
    Case 101
        ' LotHistory参照失敗
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Error", "RED", "Can't open database.", "RED", "Check database file please.", "RED")


    Case 102
        ' ﾃﾝﾎﾟﾗﾘﾌｧｲﾙ作成失敗
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Error", "RED", "Can't open temporary file.", "RED", "", "RED")

    ' --- 初期化ｴﾗｰﾒｯｾｰｼﾞ
    Case 201
        ' BathName取得失敗(EqName.INI)
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Error", "RED", "Can't open BathName initialize file.", "RED", "", "RED")

    Case 202
        ' ﾛｯﾄｲﾒｰｼﾞ取得失敗(Lotimg.INI)
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Error", "RED", "Can't open Lotimage file.", "RED", "", "RED")

    ' --- 設定書き込みﾒｯｾｰｼﾞ
    Case 301
        ' ｺﾝﾌｨｷﾞｭﾚｰｼｮﾝ書き込み実行確認
        Set frm2Button = New frm2Button

        ' English
        intRet = frm2Button.fncShowMessage(strCaption, "OK", "CANCEL", "Attention!", "BLACK", "Write configuration settings?", "BLACK", "", "BLACK")

    Case 302
        ' ｺﾝﾌｨｷﾞｭﾚｰｼｮﾝ書き込み失敗
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Error", "RED", "Configuration write unsuccessful.", "RED", "", "RED")

    Case 303
        ' ｺﾝﾌｨｷﾞｭﾚｰｼｮﾝ書き込み成功
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "", "BLACK", "Configuration write successful.", "BLACK", "", "BLACK")

    Case 304
        ' ｺﾝﾌｨｷﾞｭﾚｰｼｮﾝ消去確認
        Set frm2Button = New frm2Button

        ' English
        intRet = frm2Button.fncShowMessage(strCaption, "OK", "CANCEL", "Attention!", "BLACK", "Clear configuration settings?", "BLACK", "", "BLACK")

    Case 305
        ' ｺﾝﾌｨｷﾞｭﾚｰｼｮﾝ消去完了
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "", "BLACK", "Configuration clear completed.", "BLACK", "Restart this utility please.", "BLACK")

        '
    ' --- ｳｨﾝﾄﾞｳ操作ｴﾗｰﾒｯｾｰｼﾞ
    Case 501
        ' 終了不可(ｱｸﾃｨﾌﾞｳｨﾝﾄﾞｳ有り)
        Set frm1Button = New frm1Button

        ' English
        Call frm1Button.subShowMessage(strCaption, "OK", "Error", "RED", "Can't terminate this utility.", "RED", "Close the all window(s) please.", "RED")

       
        Case 601
        ' File Output

        ' English
        Call frmMessage.subShowMessage(strCaption, "", "", "BLACK", "Now Writing.", "BLACK", "Wait a minute.", "BLACK")

    Case 602
       ' File Import

        ' English
        Call frmMessage.subShowMessage(strCaption, "", "", "BLACK", "Now Reading.", "BLACK", "Prease wait few minutes.", "BLACK")

    Case 603
        ' Delete DATA

        ' English
        Call frmMessage.subShowMessage(strCaption, "", "", "BLACK", "Now Delete some Datas.", "BLACK", "Prease wait few minutes.", "BLACK")

    End Select
    '
    ' 戻り値設定
    fncMessageWindow = intRet
    '
End Function
'------------------------------------------------------------------------------

' TxtDBUtility設定読み込み
Public Function InitializeTxtDBUtility( _
    ByVal strIniPath As String) As Long

    Dim intLp1  As Integer
    Dim strWk   As String
    Dim strWork As String
    '
    On Error GoTo Err_Rtn
    '
    With g_typDBUtility
        ' 表示言語
        strWk$ _
            = Trim$(vbGetIniString$( _
            "SYSTEM", "Language", "0", strIniPath$, ";"))
        .typSystemParam.blnEnglishFlag% = 1
        If DegitCheck%(strWk$) = 1 Then
            If CInt(strWk$) = 0 Then
                .typSystemParam.blnEnglishFlag% = 0
            End If
        End If
        
        ' Window maximize when open the window at first time
        strWk$ _
            = Trim$(vbGetIniString$( _
            "SYSTEM", "MaxWindow", "0", strIniPath$, ";"))
        .typSystemParam.blnMaxWindow = False
        If DegitCheck%(strWk$) = 1 Then
            If CInt(strWk$) = 1 Then
                .typSystemParam.blnMaxWindow = True
            End If
        End If
        
        ' Log格納ディレクトリ
        strWk$ _
            = Trim$(vbGetIniString$( _
            "SYSTEM", "LogPath", "0", strIniPath$, ";"))
        .typSystemParam.strLogPath$ = strWk$
        
        ' Log保存期限(day)
        ' LotHistory
        strWk$ _
            = Trim$(vbGetIniString$( _
            "LotHistory", "LogLimit", MDEF_DEFAULT_LOG_LIMIT%, strIniPath$, ";"))
        If DegitCheck%(strWk$) = 1 Then
            .typLotHistoryParam.intLogLimit% = CInt(strWk$)
            If .typLotHistoryParam.intLogLimit% <= 0 Then
                .typLotHistoryParam.intLogLimit% = MDEF_DEFAULT_LOG_LIMIT%
            End If
        Else
            .typLotHistoryParam.intLogLimit% = MDEF_DEFAULT_LOG_LIMIT%
        End If
        strWk$ _
            = Trim$(vbGetIniString$( _
            "LotHistory", "DispMax", MDEF_DEFAULT_DISP_MAX&, strIniPath$, ";"))
        If DegitCheck%(strWk$) = 1 Then
            .typLotHistoryParam.lngDispMax& = CLng(strWk$)
            If .typLotHistoryParam.lngDispMax& <= 0 Then
                .typLotHistoryParam.lngDispMax& = MDEF_DEFAULT_DISP_MAX&
            End If
        Else
            .typLotHistoryParam.lngDispMax& = MDEF_DEFAULT_DISP_MAX&
        End If
        
        ' AlarmHistory
        strWk$ _
            = Trim$(vbGetIniString$( _
            "AlarmHistory", "LogLimit", MDEF_DEFAULT_LOG_LIMIT%, strIniPath$, ";"))
        If DegitCheck%(strWk$) = 1 Then
            .typAlarmHistorySetting.intLogLimit% = CInt(strWk$)
            If .typAlarmHistorySetting.intLogLimit% <= 0 Then
                .typAlarmHistorySetting.intLogLimit% = MDEF_DEFAULT_LOG_LIMIT%
            End If
        Else
            .typAlarmHistorySetting.intLogLimit% = MDEF_DEFAULT_LOG_LIMIT%
        End If
        strWk$ _
            = Trim$(vbGetIniString$( _
            "AlarmHistory", "DispMax", MDEF_DEFAULT_DISP_MAX&, strIniPath$, ";"))
        If DegitCheck%(strWk$) = 1 Then
            .typAlarmHistorySetting.lngDispMax& = CLng(strWk$)
            If .typAlarmHistorySetting.lngDispMax& <= 0 Then
                .typAlarmHistorySetting.lngDispMax& = MDEF_DEFAULT_DISP_MAX&
            End If
        Else
            .typAlarmHistorySetting.lngDispMax& = MDEF_DEFAULT_DISP_MAX&
        End If
        
        ' OperationLog
        strWk$ _
            = Trim$(vbGetIniString$( _
            "OperationLog", "LogLimit", MDEF_DEFAULT_LOG_LIMIT%, strIniPath$, ";"))
        If DegitCheck%(strWk$) = 1 Then
            .typOperationLogSetting.intLogLimit% = CInt(strWk$)
            If .typOperationLogSetting.intLogLimit% <= 0 Then
                .typOperationLogSetting.intLogLimit% = MDEF_DEFAULT_LOG_LIMIT%
            End If
        Else
            .typOperationLogSetting.intLogLimit% = MDEF_DEFAULT_LOG_LIMIT%
        End If
        strWk$ _
            = Trim$(vbGetIniString$( _
            "OperationLog", "DispMax", MDEF_DEFAULT_DISP_MAX&, strIniPath$, ";"))
        If DegitCheck%(strWk$) = 1 Then
            .typOperationLogSetting.lngDispMax& = CLng(strWk$)
            If .typOperationLogSetting.lngDispMax& <= 0 Then
                .typOperationLogSetting.lngDispMax& = MDEF_DEFAULT_DISP_MAX&
            End If
        Else
            .typOperationLogSetting.lngDispMax& = MDEF_DEFAULT_DISP_MAX&
        End If
        
        ' ProHistory
        strWk$ _
            = Trim$(vbGetIniString$( _
            "ProHistory", "LogLimit", MDEF_DEFAULT_LOG_LIMIT%, strIniPath$, ";"))
        If DegitCheck%(strWk$) = 1 Then
            .typProHistoryParam.intLogLimit% = CInt(strWk$)
            If .typProHistoryParam.intLogLimit% <= 0 Then
                .typProHistoryParam.intLogLimit% = MDEF_DEFAULT_LOG_LIMIT%
            End If
        Else
            .typProHistoryParam.intLogLimit% = MDEF_DEFAULT_LOG_LIMIT%
        End If
        strWk$ _
            = Trim$(vbGetIniString$( _
            "ProHistory", "DispMax", MDEF_DEFAULT_DISP_MAX&, strIniPath$, ";"))
        If DegitCheck%(strWk$) = 1 Then
            .typProHistoryParam.lngDispMax& = CLng(strWk$)
            If .typProHistoryParam.lngDispMax& <= 0 Then
                .typProHistoryParam.lngDispMax& = MDEF_DEFAULT_DISP_MAX&
            End If
        Else
            .typProHistoryParam.lngDispMax& = MDEF_DEFAULT_DISP_MAX&
        End If
        
'add. 2013/12/06 K.Kimura OHTログ追加 --->
        ' OHT Log
        strWk$ _
            = Trim$(vbGetIniString$( _
            "OHTLog", "LogLimit", MDEF_DEFAULT_LOG_LIMIT%, strIniPath$, ";"))
        If DegitCheck%(strWk$) = 1 Then
            .typOHTLogParam.intLogLimit% = CInt(strWk$)
            If .typOHTLogParam.intLogLimit% <= 0 Then
                .typOHTLogParam.intLogLimit% = MDEF_DEFAULT_LOG_LIMIT%
            End If
        Else
            .typOHTLogParam.intLogLimit% = MDEF_DEFAULT_LOG_LIMIT%
        End If
        strWk$ _
            = Trim$(vbGetIniString$( _
            "OHTLog", "DispMax", MDEF_DEFAULT_DISP_MAX&, strIniPath$, ";"))
        If DegitCheck%(strWk$) = 1 Then
            .typOHTLogParam.lngDispMax& = CLng(strWk$)
            If .typOHTLogParam.lngDispMax& <= 0 Then
                .typOHTLogParam.lngDispMax& = MDEF_DEFAULT_DISP_MAX&
            End If
        Else
            .typOHTLogParam.lngDispMax& = MDEF_DEFAULT_DISP_MAX&
        End If
        strWk$ _
            = Trim$(vbGetIniString$( _
            "OHTLog", "OHTSuport", "0", strIniPath$, ";"))
        If DegitCheck%(strWk$) = 1 Then
            .typOHTLogParam.intOHTSuport% = CInt(strWk$)
        Else
            .typOHTLogParam.intOHTSuport% = 0
        End If
'<--- add. 2013/12/06 K.Kimura OHTログ追加

        ' HostLog
        strWk$ _
            = Trim$(vbGetIniString$( _
            "HostLog", "LogLimit", MDEF_DEFAULT_LOG_LIMIT%, strIniPath$, ";"))
        If DegitCheck%(strWk$) = 1 Then
            .typHostLogParam.intLogLimit% = CInt(strWk$)
            If .typHostLogParam.intLogLimit% <= 0 Then
                .typHostLogParam.intLogLimit% = MDEF_DEFAULT_LOG_LIMIT%
            End If
        Else
            .typHostLogParam.intLogLimit% = MDEF_DEFAULT_LOG_LIMIT%
        End If
        
        ' Lot History Item数
        With .typLotHistoryParam
            strWk$ _
                = Trim$(vbGetIniString$( _
                "LotHistory", "LogItemCount", "0", strIniPath$, ";"))
            If DegitCheck%(strWk$) = 1 Then
                .intLogItemCount% = CInt(strWk$)
            Else
                .intLogItemCount% = 0
            End If
            '
            ReDim .intLogItemLen(0 To .intLogItemCount%) As Integer
            ReDim .strLogItemCode(0 To .intLogItemCount%) As String
            ReDim .strLogItemTtl(0 To .intLogItemCount%) As String
            ReDim .blnLogItemSearch(0 To .intLogItemCount%) As Boolean
            
            If .intLogItemCount% <> 0 Then
                For intLp1% = 1 To .intLogItemCount%
            
                    strWork$ = "LogItemLen_" & Format$(intLp1%, "00")
                    strWk$ _
                        = Trim$(vbGetIniString$( _
                        "LotHistory", strWork$, "0", strIniPath$, ";"))
                    If DegitCheck%(strWk$) = 1 Then
                        .intLogItemLen%(intLp1%) = CInt(strWk$)
                    Else
                        .intLogItemLen%(intLp1%) = 0
                    End If
            
                    strWork$ = "LogItemCode_" & Format$(intLp1%, "00")
                    strWk$ _
                        = Trim$(vbGetIniString$( _
                        "LotHistory", strWork$, "0", strIniPath$, ";"))
                    .strLogItemCode(intLp1%) = Trim$(strWk$)
            
                    strWork$ = "LogItemTtl_" & Format$(intLp1%, "00")
                    strWk$ _
                        = Trim$(vbGetIniString$( _
                        "LotHistory", strWork$, "0", strIniPath$, ";"))
                    .strLogItemTtl$(intLp1%) = Trim$(strWk$)
                    
                    strWork$ = "LogItemSearch_" & Format$(intLp1%, "00")
                    strWk$ _
                        = Trim$(vbGetIniString$( _
                        "LotHistory", strWork$, "0", strIniPath$, ";"))
                    .blnLogItemSearch(intLp1%) = False
                    If DegitCheck%(strWk$) = 1 Then
                        If CInt(strWk$) = 1 Then
                            .blnLogItemSearch(intLp1%) = True
                        End If
                    End If
                Next intLp1%
            End If
        End With
        
        ' Unit数
        With .typUnitNameParam
            strWk$ _
                = Trim$(vbGetIniString$( _
                "UnitName", "UnitCount", "0", strIniPath$, ";"))
            If DegitCheck%(strWk$) = 1 Then
                .intUnitCount% = CInt(strWk$)
            Else
                .intUnitCount% = 0
            End If
            ReDim .strUnitName(0 To .intUnitCount%)
            If .intUnitCount% <> 0 Then
                For intLp1% = 1 To .intUnitCount%
            
                    strWork$ = "UnitName_" & Format$(intLp1%, "00")
                    strWk$ _
                        = Trim$(vbGetIniString$( _
                        "UnitName", strWork$, "", strIniPath$, ";"))
                    .strUnitName$(intLp1%) = Trim$(strWk$)
                Next intLp1%
            End If
        End With
        
        ' Host Port Count
        strWk$ _
            = Trim$(vbGetIniString$( _
            "HostLog", "HostPortCount", "0", strIniPath$, ";"))
        If DegitCheck%(strWk$) = 1 Then
            If CInt(strWk$) <= 2 Then
                .typHostLogParam.intHostPortCount% = CInt(strWk$)
            Else
                .typHostLogParam.intHostPortCount% = 2
            End If
        Else
            .typHostLogParam.intHostPortCount% = 0
        End If
        
        strWk$ _
            = Trim$(vbGetIniString$( _
            "HostLog", "HsmsSuport", "0", strIniPath$, ";"))
        If DegitCheck%(strWk$) = 1 Then
            .typHostLogParam.intHsmsSuport% = CInt(strWk$)
        Else
            .typHostLogParam.intHsmsSuport% = 0
        End If
        
        strWk$ _
            = Trim$(vbGetIniString$( _
            "HostLog", "SecsSuport", "0", strIniPath$, ";"))
        If DegitCheck%(strWk$) = 1 Then
            .typHostLogParam.intSecsSuport% = CInt(strWk$)
        Else
            .typHostLogParam.intSecsSuport% = 0
        End If
    
    End With

    InitializeTxtDBUtility& = 0&

Err_Rtn:

    InitializeTxtDBUtility& = Err.Number

End Function
'------------------------------------------------------------------------------

' Error Log Text File Out関数
Public Sub subErrorLogOut(ByVal P_lngErrorNo As Long, _
                          ByVal P_strMessage As String)
    Dim intFreeFile     As Integer
    Dim strDir          As String
    Dim strDate         As String
    Dim strLogMes       As String
    '
    On Error GoTo subErrorLogOut_Err
    '
    strDir$ = g_typDBUtility.typSystemParam.strLogPath$ & SYS_DATABASE_LOG$
    strDate$ = Format$(Now, "dd")
    strLogMes$ = P_strMessage & " [ErrorCode=" & CStr(P_lngErrorNo&) & "]"
    '
    intFreeFile% = FreeFile
    Open (strDir$ & strDate$ & ".txt") For Append As #intFreeFile%
    '
    Print #intFreeFile%, strLogMes$
    '
subErrorLogOut_Err2:
    '
    Close #intFreeFile%
    '
Exit Sub
'
subErrorLogOut_Err:
    '
    On Error Resume Next
    Resume subErrorLogOut_Err2
    '
End Sub
'------------------------------------------------------------------------------
