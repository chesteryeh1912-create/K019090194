Attribute VB_Name = "SYSHEAD"
'
' Text Database Difinition Module
Option Explicit
'
Public Const SYS_TOUCH_PANEL_ENABLED    As Boolean = True                                   ' Trueの時タッチパネル対応
'
Public Const SYS_MAIN_DIR               As String = "D:\Scientech\"                            ' 始まり
Public Const SYS_SUB_DIR                As String = "K019090194\"
'
Public Const SYS_INI_DIR                As String = "INIFILE\"                              ' 設定ファイル
Public Const SYS_DBUTILITYINI_DIR       As String = SYS_INI_DIR$ & "TxtDBUtility\"          ' TxtDBUtilityの設定ファイル
Public Const SYS_DATABASE_DIR           As String = "DATA\"                                 ' Data-Base
Public Const SYS_MDB_DATABASE_DIR       As String = "DATA-BASE\"                            ' MDBデータベース格納場所
Public Const SYS_BMP_DIR                As String = "Bmp\"                          ' Bit Map file.
'
Public Const SYS_DBUTILITYINI           As String = "DBUtility.Ini"
'
' ｼｽﾃﾑ設定項目に関する定義
Public Const SYS_DIALOGDRV              As String = "D:"                                    ' FileDialog default drive when not setting.
Public Const SYS_DIALOGDIR              As String = "D:\"                                   ' FileDialog default directory when not setting.
Public Const SYS_ICONDIR                As String = "\ICO\"                                 ' ICON File folder
Public Const SYS_ICON_FILENAME          As String = "DBUTILITY.ICO"                         ' ICON File name
Public Const SYS_DATABASE_LOG           As String = "DBUtility-"
'
Public Const SYS_LOT_LOG_DIR            As String = SYS_MDB_DATABASE_DIR$ & "LOT\"          ' LotHistory格納場所
Public Const SYS_ALARM_LOG_DIR          As String = SYS_MDB_DATABASE_DIR$ & "ALARM\"        ' AlarmHistory格納場所
Public Const SYS_OPERATION_LOG_DIR      As String = SYS_MDB_DATABASE_DIR$ & "OPERATION\"    ' Operation Log格納場所
Public Const SYS_PRO_LOG_DIR            As String = SYS_MDB_DATABASE_DIR$ & "PROCESS\"      ' ProHistory格納場所
Public Const SYS_HOST_LOG_DIR           As String = SYS_MDB_DATABASE_DIR$ & "HOST\"         ' Host Log格納場所
'add. 2013/12/06 K.Kimura OHTログ追加 --->
Public Const SYS_OHT_LOG_DIR            As String = SYS_MDB_DATABASE_DIR$ & "OHT\"         ' Host Log格納場所
'<--- add. 2013/12/06 K.Kimura OHTログ追加
Public Const SYS_HOST_LOG_SUB_DIR       As String = "PORT"                                  ' OHT Log格納場所

'<--- ins. 2018/10/23 J.Hsieh Subprogram execution date information --->
Public Const SYS_EXE_DIR                As String = "EXE\"                                  ' Executable file
Public Const SYS_EXE_SUBPROGRAM_NAME    As String = "TxtDBUtility"                          ' SUBPROGRAM_NAME

'
' ﾌｧｲﾙ拡張子に関する定義
Public Const SYS_CSVENG$ = "CSV file (*.csv)"
Public Const SYS_CSVJPN$ = "CSVﾌｧｲﾙ (*.csv)"
Public Const SYS_TXTENG$ = "Text file (*.txt)"
Public Const SYS_TXTJPN$ = "ﾃｷｽﾄﾌｧｲﾙ (*.txt)"
Public Const SYS_MDBENG$ = "database file (*.mdb)"
Public Const SYS_MDBJPN$ = "ﾃﾞｰﾀﾍﾞｰｽﾌｧｲﾙ (*.mdb)"
'
' Lot History Databaseに関する定義
Public Const SYS_LOTIMGDEFFIELD$ = "LINE_NO INTEGER, LOTIMAGE NVARCHAR (255)"       ' Lot Image Define fields
Public Const SYS_LOTIMGPRIMARY$ = "LINE_NO"                                         ' Lot Image primary key
Public Const SYS_LOTIMGFIELD$ = "LINE_NO, LOTIMAGE"                                 ' Lot Image fields
Public Const SYS_LOTIMGTEMP$ = "~Lotimg.ini"                                        ' Lot Image temporary file name
Public Const SYS_LOTBATHDEFFIELD$ = "BATH_NO INTEGER, BATH_NAME5 NVARCHAR (5), BATH_NAME8 NVARCHAR (8), BATH_NAME16 NVARCHAR (16)"
Public Const SYS_LOTBATHPRIMARY$ = "BATH_NO"                                        ' Lot Bath name primary key
Public Const SYS_LOTBATHFIELD$ = "BATH_NO, BATH_NAME5, BATH_NAME8, BATH_NAME16"
'
Public Const SYS_MAINMENU_HEIGHT        As Long = 990                               ' メインメニューの高さ
Public Const SYS_MAINMENU_HEIGHT_PIXCEL As Long = 66                                ' メインメニューの高さ
'
Public Type SecsLogType
    LogTime         As Date
    StreemCode      As Integer
    FunctionCode    As Integer
    SRDir           As Integer
    BlockNumber     As Integer
    ErrorCode       As Integer
    DataComplate    As Boolean
    MessageLength   As Integer
    Message(256 - 1)  As Byte
End Type

' DBファイル名に関する定義
Public Const SYS_LOTHISTORY = "LotHistory"
Public Const SYS_ALARMHISTORY = "AlarmHistory"
Public Const SYS_OPERATIONLOG = "OperationLog"
Public Const SYS_HOSTLOG = "SecsLog"

'Configure
Public SYS_DB_MAXRECORD         As String               'Maximum record count in use
Public SYS_DB_TIMEOUT           As Long                 'Maximum time for time out
Public SYS_DB_EQUIPMENT         As String               'Equipment name

Public intFormResizeFlag        As Integer              ' Form ReSize Flag
