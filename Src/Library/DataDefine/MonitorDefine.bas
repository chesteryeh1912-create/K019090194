Attribute VB_Name = "MonitorDefineModule"
'============================================================================
'
'       ウェハー剥離装置
'
'           [ MonitorDefine ]
'
'           固定値の宣言
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit

' フラグ
Public Const SYS_DEBUG_FLAG             As Boolean = False                          ' True : デバックモード
Public Const DEF_SIG_MSG_DEBUG          As Boolean = False                          ' True : シグナルメッセージデバッグモード
Public Const DEF_HSMS_LOG_STOP_FLAG     As Boolean = False                          ' True : HSMSログを停止する

' タッチパネル対応フラグ
Public Const SYS_TOUCH_PANEL_ENABLED    As Boolean = True                           ' Trueの時タッチパネル対応

' フォルダーの定義
Public Const SYS_MAIN_DIR               As String = "D:\Scientech\"                    ' 始まり
Public Const SYS_SUB_DIR                As String = "K019090194\"                            '"K018040217\"                    ' 装置又はＪＯＢ名' allen new 20191111

Public Const SYS_DATABASE_DIR           As String = "DATA\"                         ' Data-Base
Public Const SYS_ERROR_DIR              As String = "ERRORLOG\"                     ' 通信エラーログ
'
Public Const SYS_INI_DIR                As String = "INIFILE\"                      ' 設定ファイル

Public Const SYS_LINECTRLINI_DIR        As String = "MonitorSystem\"                ' MonitorSystemの設定ファイル

Public Const SYS_LIST1_DIR              As String = SYS_INI_DIR$ & SYS_LINECTRLINI_DIR$ & "LIST1\"      ' モニタ設定ファイル
Public Const SYS_LIST2_DIR              As String = SYS_INI_DIR$ & SYS_LINECTRLINI_DIR$ & "LIST2\"      ' モジュールが生成するパラメータ
Public Const SYS_LIST3_DIR              As String = SYS_INI_DIR$ & SYS_LINECTRLINI_DIR$ & "LIST3\"      ' HOST関係の設定ファイルの親フォルダ

Public Const SYS_LIST3_DIR_SUB_SEMI     As String = "SEMI\"                         ' HOST関係のID定義ファイル
Public Const SYS_LIST3_DIR_SUB_SFD      As String = "SFD\"                          ' HOST関係のS/F定義ファイル
Public Const SYS_LIST3_DIR_SUB_SEQ      As String = "SEQ\"                          ' HOST関係のシーケンス定義ファイル
Public Const SYS_OTHER_DIR              As String = SYS_INI_DIR$ & "OTHERINI\"      ' HOST関係の設定ファイル
Public Const SYS_DBUTILITYINI_DIR       As String = SYS_INI_DIR$ & "TxtDBUtility\"  ' TxtDBUtilityの設定ファイル
Public Const SYS_RECIPE_DIR             As String = SYS_MAIN_DIR & SYS_SUB_DIR$ & SYS_DATABASE_DIR$ & "Recipe\"  ' レシピディレクトリ
Public Const SYS_PARAMETER_DIR          As String = SYS_MAIN_DIR & SYS_SUB_DIR$ & SYS_DATABASE_DIR$ & "Parameter\"  ' パラメータディレクトリ
Public Const SYS_SYSTEMPARAMETER_DIR    As String = SYS_MAIN_DIR & SYS_SUB_DIR$ & SYS_DATABASE_DIR$ & "SystemParameter\"  ' システムパラメータディレクトリ
' Ins. 2015/11/05 by Y.Tanabe ***>
Public Const SYS_IOSSREAD_DIR           As String = SYS_MAIN_DIR & SYS_SUB_DIR$ & SYS_DATABASE_DIR$ & "IOSSReader\"  ' IOSSディレクトリ
' <***
Public Const SYS_LOG_DIR                As String = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & "Logs\"  ' ログディレクトリ
Public Const SYS_LINECTRLLOG_DIR        As String = "MonitorSystem\"                ' MonitorSystemのログディレクトリ
Public Const SYS_DBUTILITYILOG_DIR      As String = "TxtDBUtility\"                 ' TxtDBUtilityのログディレクトリ
Public Const SYS_HOST_LOG2_DIR          As String = "HostLogs\"                     ' Hostログディレクトリ

Public Const SYS_BMP_DIR                As String = "Bmp\"                          ' Bit Map file.

Public Const SYS_TEXT_DIR               As String = "TEXT\"                         ' テキストファイル
Public Const SYS_ALM_TEXT_DIR           As String = SYS_TEXT_DIR$ & "Alarm\"        ' アラームリスト
Public Const SYS_PAR_TEXT_DIR           As String = SYS_TEXT_DIR$ & "Parameter\"    ' 装置パラメータリスト
Public Const SYS_SYSPAR_TEXT_DIR        As String = SYS_TEXT_DIR$ & "SystemParameter\"    ' 装置パラメータリスト
Public Const SYS_TIM_TEXT_DIR           As String = SYS_TEXT_DIR$ & "Timer\"        ' タイマーパラメータリスト
Public Const SYS_TEA_TEXT_DIR           As String = SYS_TEXT_DIR$ & "Teaching\"     ' ティーチングパラメータリスト
Public Const SYS_REC_TEXT_DIR           As String = SYS_TEXT_DIR$ & "Recipe\"       ' レシピリスト
Public Const SYS_MSG_TEXT_DIR           As String = SYS_TEXT_DIR$ & "Msg\"          ' メッセージ表示リスト

Public Const SYS_EXE_DIR                As String = "EXE\"                          ' 実行ファイル
Public Const SYS_FNT_DIR                As String = "FONT\"                         ' フォント格納場所
Public Const SYS_ICN_DIR                As String = "ICO\"                          ' アイコン格納場所
Public Const SYS_TMP_DIR                As String = "TEMP\"                         ' 一時ファイル格納場所

' その他作業用フォルダ
Public Const SYS_PARAM_DIR              As String = "Parameter\"                    ' パラメータユーティリティ作業用フォルダ
Public Const SYS_MDB_DATABASE_DIR       As String = "DATA-BASE\"                    ' MDBデータベース格納場所

Public Const SYS_LOT_LOG_DIR            As String = SYS_MDB_DATABASE_DIR$ & "LOT\"          ' LotHistory格納場所
Public Const SYS_ALARM_LOG_DIR          As String = SYS_MDB_DATABASE_DIR$ & "ALARM\"        ' AlarmHistory格納場所
Public Const SYS_OPERATION_LOG_DIR      As String = SYS_MDB_DATABASE_DIR$ & "OPERATION\"    ' Operation Log格納場所
Public Const SYS_PRO_LOG_DIR            As String = SYS_MDB_DATABASE_DIR$ & "PROCESS\"      ' ProHistory格納場所
Public Const SYS_OHT_LOG_DIR            As String = SYS_MDB_DATABASE_DIR$ & "OHT\"          ' OHT Log格納場所

' INI ファイルの名称
Public Const SYS_SYSTEM_INI             As String = "MONITORSYSTEM.INI"             ' システムパラメータ定義
Public Const SYS_TEXT_INI               As String = "MONITORTEXT.INI"               ' テキスト定義

Public Const SYS_DBUTILITYINI           As String = "DBUtility.Ini"

Public Const SYS_PLCSETTING_INI         As String = "MelsecEthernet.ini"

' 外部モジュールの名称
Public Const SYS_DBUTILITY_NAME         As String = "TxtDBUtility.exe"          ' Data-Base Utility
' Ins. 2015/10/01 by Y.Tanabe ***>
Public Const SYS_IOSSREAD_NAME          As String = "IOSSRead.exe"              ' IOSS Reader
Public Const SYS_MONITORTOIOSS          As String = "MonitorToIOSS.dat"         ' Monitor System → IOSS
Public Const SYS_IOSSTOMONITOR          As String = "IOSSToMonitor.dat"         ' IOSS → Monitor System
' <***

' 処理ステップログ
Public Const SYS_EQSTEPLOG_ENABLE       As Boolean = True                           ' ログ履歴の有無
Public Const SYS_EQSTEPLOGHISCOUNT      As Integer = 19                             ' ログ履歴数
Public Const SYS_EQSTEPLOGRECORD        As Integer = 10000                          ' ログレコード数
Public Const SYS_EQSTEPLOGDIR           As String = "STEP-LOG\"                     ' ロータリーログのパス
Public Const SYS_EQSTEPLOGFILENAME      As String = "EQSTEPLOG.LOG"                 ' ロータリーログのファイル名
Public Const SYS_EQSTEPLOGNUM           As Integer = 1                              ' ログ履歴のスレッド番号
Public Const SYS_EQSTEPLOGTITLE         As String = "Monitor Log."                  ' ログ履歴のタイトル

' 処理ログ情報定義
Public Const SYS_EQTARGET_LOG_ENABLE    As Boolean = True                           ' ログ履歴の有無
Public Const SYS_EQTARGET_LOGHISCOUNT   As Integer = 19                             ' ログ履歴数
Public Const SYS_EQTARGET_LOGRECORD     As Integer = 10000                          ' ログレコード数
'----------------------------------------------------------------------------

' 処理On Error用
Public Const SYS_EQONERRLOG_ENABLE       As Boolean = True                           ' ログ履歴の有無
Public Const SYS_EQONERRLOGHISCOUNT      As Integer = 19                             ' ログ履歴数
Public Const SYS_EQONERRLOGRECORD        As Integer = 10000                          ' ログレコード数
Public Const SYS_EQONERRLOGDIR           As String = "SysLog\"                       ' On Errorログのパス
Public Const SYS_EQONERRLOGFILENAME      As String = "EQONERRLOG.LOG"                ' On Errorログのファイル名
Public Const SYS_EQONERRLOGNUM           As Integer = 2                              ' ログ履歴のスレッド番号
Public Const SYS_EQONERRLOGTITLE         As String = "On Error Log."                 ' ログ履歴のタイトル
Public Const SYS_EQEVENTLOGMAXUSE        As Integer = 1                              ' Eventログの最大容量(GB)
Public Const SYS_EQEVENTLOGMAXDAYS       As Integer = 30                             ' Eventログの最大保存日数(日)
Public Const SYS_EQEVENTLOGDIR           As String = "EventLog\"                     ' Eventログのパス
Public Const SYS_EQEVENTLOGFILENAME      As String = "EventLog.log"                  ' Eventログのファイル名
Public Const SYS_EQEVENTLOGTITLE         As String = "Event Log."                    ' ログ履歴のタイトル

Public Const SYS_MAINMENU_HEIGHT        As Long = 990        ' メインメニューの高さ
Public Const SYS_MAINMENU_HEIGHT_PIXCEL As Long = 66         ' メインメニューの高さ
'----------------------------------------------------------------------------

