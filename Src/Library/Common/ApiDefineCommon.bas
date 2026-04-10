Attribute VB_Name = "ApiDefineCommonModule"
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           ApiDefineCommonModule    ApiDefineCommon.bas
'
'           標準関数Module
'
'
'                               First Revision  Hideharu Tozawa  1999/09/18
'                               14th  Revision  Hideharu Tozawa  2002/07/06
'
' =============================================================================
Option Explicit
'
' ----- Const -----
#Const VISUAL_BASIC_VERSION = 6                 ' VB Version 情報

' ///// FinsGateway /////
' ===== Finsgateway Version =====
Public Const FGW_CURRENT_MAJOR_VERSION As Byte = 1
Public Const FGW_CURRENT_MINOR_VERSION As Byte = 0
' ===== Finsgateway Length =====
' RS-232C
' Public Const FINS_RECVMAX_LENGTH& = 1115&     ' Ssi受信バッファ最大数
' CLK
Public Const FINS_RECVMAX_LENGTH& = 1998&       ' Sfi受信バッファ最大数
' ///// FileCommonModule /////
Public Const DEF_PATH_MAX = 260
' ///// SystemCommonModule /////
Public Const ANYSIZE_ARRAY = 1
Public Const SC_CLOSE = &HF060
'
Public Const SE_PRIVILEGE_ENABLED_BY_DEFAULT = &H1
Public Const SE_PRIVILEGE_ENABLED = &H2
Public Const SE_PRIVILEGE_USED_FOR_ACCESS = &H80000000
'
Public Const SHFMT_OPT_QUICK = 0                ' クイックフォーマット
Public Const SHFMT_OPT_FULL = 1                 ' 通常フォーマット
Public Const SHFMT_OPT_SYSONLY = 2              ' 起動専用フォーマット
'
Public Const DRIVE_NODETERMINE_DRIVETYPE = 0    ' 判断不能
Public Const DRIVE_NOEXIST_ROOTDIRECTORY = 1    ' ルートディレクトリなし
Public Const DRIVE_REMOVABLE = 2                ' ディスク脱着可能
Public Const DRIVE_FIXED = 3                    ' ディスク脱着不能
Public Const DRIVE_REMOTE = 4                   ' リモート
Public Const DRIVE_CDROM = 5                    ' CD-ROM
Public Const DRIVE_RAMDISK = 6                  ' RAMDISK
Public Const DRIVE_UNKNOWN = 0                  ' ドライブの種類が判別できない
Public Const DRIVE_NO_ROOT_DIR = 1              ' 指定のルートディレクトリが存在しない
Public Const ERROR_NOT_READY = 21&              ' 装着されていません。
Public Const ERROR_GEN_FAILURE = 31&            ' フォーマットされていません。
'
Public Const SHFMT_ERROR = -1                   ' エラーが発生しました
Public Const SHFMT_CANCEL = -2                  ' キャンセルされた
Public Const SHFMT_NOFORMAT = -3                ' フォーマット不可
'
Public Const DEF_PCNAME_MAX = 15
Public Const DEF_USRENAME_MAX = 128
Public Const DEF_NAMEBUFF_MAX = DEF_PCNAME_MAX + 1
'
Public Const MF_BYCOMMAND = &H0
Public Const MF_BYPOSITION = &H400
Public Const MF_HILITE = &H80
Public Const MF_UNHILITE = &H0
Public Const MF_ENABLED = &H0&      ' 有効化
Public Const MF_GRAYED = &H1&       ' 無効化
Public Const MF_DISABLED = &H2&     ' 半無効化(見かけ上有効)
'
Public Const FILE_NOTIFY_CHANGE_FILE_NAME = &H1&
Public Const FILE_NOTIFY_CHANGE_DIR_NAME = &H2&
Public Const FILE_NOTIFY_CHANGE_ATTRIBUTES = &H4&
Public Const FILE_NOTIFY_CHANGE_SIZE = &H8&
Public Const FILE_NOTIFY_CHANGE_LAST_WRITE = &H10&
Public Const FILE_NOTIFY_CHANGE_SECURITY = &H100&
'
Public Const EWX_LOGOFF = 0                 ' ﾛｸﾞｵﾌする
Public Const EWX_SHUTDOWN = 1               ' ｼｬｯﾄﾀﾞｳﾝ
Public Const EWX_REBOOT = 2                 ' ｼｬｯﾄﾀﾞｳﾝした後にPCを再起動する
Public Const EWX_FORCE = 4                  ' 応答のないﾌﾟﾛｾｽを強制終了
Public Const EWX_POWEROFF = 8               ' ｼｬｯﾄﾀﾞｳﾝして電源を切断する
'OSVERSIONINFO構造体の dwPlatformIdの戻り値
Public Const VER_PLATFORM_WIN32s = 0        ' Win32s
Public Const VER_PLATFORM_WIN32_WINDOWS = 1 ' Windows 95/98(?)
Public Const VER_PLATFORM_WIN32_NT = 2      ' Windows NT
'
Public Const STANDARD_RIGHTS_REQUIRED = &HF0000
Public Const STANDARD_RIGHTS_ALL = &H1F0000
'
Public Const TOKEN_ASSIGN_PRIMARY = &H1
Public Const TOKEN_DUPLICATE = &H2
Public Const TOKEN_IMPERSONATE = &H4
Public Const TOKEN_QUERY = &H8
Public Const TOKEN_QUERY_SOURCE = &H10
Public Const TOKEN_ADJUST_PRIVILEGES = &H20
Public Const TOKEN_ADJUST_GROUPS = &H40
Public Const TOKEN_ADJUST_DEFAULT = &H80
Public Const TOKEN_ADJUST_SESSIONID = &H100
Public Const TOKEN_ALL_ACCESS = STANDARD_RIGHTS_REQUIRED Or TOKEN_ASSIGN_PRIMARY _
        Or TOKEN_DUPLICATE Or TOKEN_IMPERSONATE Or TOKEN_QUERY _
        Or TOKEN_QUERY_SOURCE Or TOKEN_ADJUST_PRIVILEGES Or TOKEN_ADJUST_GROUPS _
        Or TOKEN_ADJUST_SESSIONID Or TOKEN_ADJUST_DEFAULT
Public Const SE_CREATE_TOKEN_NAME = "SeCreateTokenPrivilege"
Public Const SE_ASSIGNPRIMARYTOKEN_NAME = "SeAssignPrimaryTokenPrivilege"
Public Const SE_LOCK_MEMORY_NAME = "SeLockMemoryPrivilege"
Public Const SE_INCREASE_QUOTA_NAME = "SeIncreaseQuotaPrivilege"
Public Const SE_UNSOLICITED_INPUT_NAME = "SeUnsolicitedInputPrivilege"
Public Const SE_MACHINE_ACCOUNT_NAME = "SeMachineAccountPrivilege"
Public Const SE_TCB_NAME = "SeTcbPrivilege"
Public Const SE_SECURITY_NAME = "SeSecurityPrivilege"
Public Const SE_TAKE_OWNERSHIP_NAME = "SeTakeOwnershipPrivilege"
Public Const SE_LOAD_DRIVER_NAME = "SeLoadDriverPrivilege"
Public Const SE_SYSTEM_PROFILE_NAME = "SeSystemProfilePrivilege"
Public Const SE_SYSTEMTIME_NAME = "SeSystemtimePrivilege"
Public Const SE_PROF_SINGLE_PROCESS_NAME = "SeProfileSingleProcessPrivilege"
Public Const SE_INC_BASE_PRIORITY_NAME = "SeIncreaseBasePriorityPrivilege"
Public Const SE_CREATE_PAGEFILE_NAME = "SeCreatePagefilePrivilege"
Public Const SE_CREATE_PERMANENT_NAME = "SeCreatePermanentPrivilege"
Public Const SE_BACKUP_NAME = "SeBackupPrivilege"
Public Const SE_RESTORE_NAME = "SeRestorePrivilege"
Public Const SE_SHUTDOWN_NAME = "SeShutdownPrivilege"
Public Const SE_DEBUG_NAME = "SeDebugPrivilege"
Public Const SE_AUDIT_NAME = "SeAuditPrivilege"
Public Const SE_SYSTEM_ENVIRONMENT_NAME = "SeSystemEnvironmentPrivilege"
Public Const SE_CHANGE_NOTIFY_NAME = "SeChangeNotifyPrivilege"
Public Const SE_REMOTE_SHUTDOWN_NAME = "SeRemoteShutdownPrivilege"
'
Public Const SPI_GETBEEP = 1
Public Const SPI_SETBEEP = 2
Public Const SPI_GETMOUSE = 3
Public Const SPI_SETMOUSE = 4
Public Const SPI_GETBORDER = 5
Public Const SPI_SETBORDER = 6
Public Const SPI_GETKEYBOARDSPEED = 10
Public Const SPI_SETKEYBOARDSPEED = 11
Public Const SPI_LANGDRIVER = 12
Public Const SPI_ICONHORIZONTALSPACING = 13
Public Const SPI_GETSCREENSAVETIMEOUT = 14
Public Const SPI_SETSCREENSAVETIMEOUT = 15
Public Const SPI_GETSCREENSAVEACTIVE = 16
Public Const SPI_SETSCREENSAVEACTIVE = 17
Public Const SPI_GETGRIDGRANULARITY = 18
Public Const SPI_SETGRIDGRANULARITY = 19
Public Const SPI_SETDESKWALLPAPER = 20
Public Const SPI_SETDESKPATTERN = 21
Public Const SPI_GETKEYBOARDDELAY = 22
Public Const SPI_SETKEYBOARDDELAY = 23
Public Const SPI_ICONVERTICALSPACING = 24
Public Const SPI_GETICONTITLEWRAP = 25
Public Const SPI_SETICONTITLEWRAP = 26
Public Const SPI_GETMENUDROPALIGNMENT = 27
Public Const SPI_SETMENUDROPALIGNMENT = 28
Public Const SPI_SETDOUBLECLKWIDTH = 29
Public Const SPI_SETDOUBLECLKHEIGHT = 30
Public Const SPI_GETICONTITLELOGFONT = 31
Public Const SPI_SETDOUBLECLICKTIME = 32
Public Const SPI_SETMOUSEBUTTONSWAP = 33
Public Const SPI_SETICONTITLELOGFONT = 34
Public Const SPI_GETFASTTASKSWITCH = 35
Public Const SPI_SETFASTTASKSWITCH = 36
Public Const SPI_SETDRAGFULLWINDOWS = 37    ' Windows 95 Only
Public Const SPI_GETDRAGFULLWINDOWS = 38    ' Windows 95 Only
Public Const SPI_GETNONCLIENTMETRICS = 41   ' Windows 95 Only
Public Const SPI_SETNONCLIENTMETRICS = 42   ' Windows 95 Only
Public Const SPI_GETMINIMIZEDMETRICS = 43   ' Windows 95 Only
Public Const SPI_SETMINIMIZEDMETRICS = 44   ' Windows 95 Only
Public Const SPI_GETICONMETRICS = 45        ' Windows 95 Only
Public Const SPI_SETICONMETRICS = 46        ' Windows 95 Only
Public Const SPI_SETWORKAREA = 47           ' Windows 95 Only
Public Const SPI_GETWORKAREA = 48           ' Windows 95 Only
Public Const SPI_SETPENWINDOWS = 49         ' Windows 95 Only
Public Const SPI_GETHIGHCONTRAST = 66       ' Windows 95 Only
Public Const SPI_SETHIGHCONTRAST = 67       ' Windows 95 Only
Public Const SPI_GETKEYBOARDPREF = 68       ' Windows 95 Only
Public Const SPI_SETKEYBOARDPREF = 69       ' Windows 95 Only
Public Const SPI_GETSCREENREADER = 70       ' Windows 95 Only
Public Const SPI_SETSCREENREADER = 71       ' Windows 95 Only
Public Const SPI_GETANIMATION = 72          ' Windows 95 Only
Public Const SPI_SETANIMATION = 73          ' Windows 95 Only
Public Const SPI_GETFONTSMOOTHING = 74      ' Windows 95 Only
Public Const SPI_SETFONTSMOOTHING = 75      ' Windows 95 Only
Public Const SPI_SETDRAGWIDTH = 76          ' Windows 95 Only
Public Const SPI_SETDRAGHEIGHT = 77         ' Windows 95 Only
Public Const SPI_SETHANDHELD = 78           ' Windows 95 Only
Public Const SPI_GETLOWPOWERTIMEOUT = 79    ' Windows 95 Only
Public Const SPI_GETPOWEROFFTIMEOUT = 80    ' Windows 95 Only
Public Const SPI_SETLOWPOWERTIMEOUT = 81    ' Windows 95 Only
Public Const SPI_SETPOWEROFFTIMEOUT = 82    ' Windows 95 Only
Public Const SPI_GETLOWPOWERACTIVE = 83     ' Windows 95 Only
Public Const SPI_GETPOWEROFFACTIVE = 84     ' Windows 95 Only
Public Const SPI_SETLOWPOWERACTIVE = 85     ' Windows 95 Only
Public Const SPI_SETPOWEROFFACTIVE = 86     ' Windows 95 Only
Public Const SPI_SETCURSORS = 87            ' Windows 95 Only
Public Const SPI_SETICONS = 88              ' Windows 95 Only
Public Const SPI_GETDEFAULTINPUTLANG = 89   ' Windows 95 Only
Public Const SPI_SETDEFAULTINPUTLANG = 90   ' Windows 95 Only
Public Const SPI_SETLANGTOGGLE = 91         ' Windows 95 Only
Public Const SPI_GETWINDOWSEXTENSION = 92   ' Windows 95 Only
Public Const SPI_SETMOUSETRAILS = 93        ' Windows 95 Only
Public Const SPI_GETMOUSETRAILS = 94        ' Windows 95 Only
Public Const SPI_SCREENSAVERRUNNING = 97    ' Windows 95 Only
Public Const SPI_GETFILTERKEYS = 50
Public Const SPI_SETFILTERKEYS = 51
Public Const SPI_GETTOGGLEKEYS = 52
Public Const SPI_SETTOGGLEKEYS = 53
Public Const SPI_GETMOUSEKEYS = 54
Public Const SPI_SETMOUSEKEYS = 55
Public Const SPI_GETSHOWSOUNDS = 56
Public Const SPI_SETSHOWSOUNDS = 57
Public Const SPI_GETSTICKYKEYS = 58
Public Const SPI_SETSTICKYKEYS = 59
Public Const SPI_GETACCESSTIMEOUT = 60
Public Const SPI_SETACCESSTIMEOUT = 61
Public Const SPI_GETSERIALKEYS = 62         ' Windows 95 Only
Public Const SPI_SETSERIALKEYS = 63         ' Windows 95 Only
Public Const SPI_GETSOUNDSENTRY = 64
Public Const SPI_SETSOUNDSENTRY = 65
Public Const SPIF_UPDATEINIFILE = &H1
Public Const SPIF_SENDWININICHANGE = &H2
'
Public Const SEM_FAILCRITICALERRORS = &H1&
Public Const SEM_NOGPFAULTERRORBOX = &H2&
Public Const SEM_NOOPENFILEERRORBOX = &H8000&
'
Public Const OUT_OF_MEMORY_OR_RESOURCES = 0
Public Const ERROR_FILE_NOT_FOUND = 2&
Public Const ERROR_PATH_NOT_FOUND = 3&
Public Const ERROR_BAD_FORMAT = 11&
Public Const NO_ASSOCIATION = 31&
'
Public Const SHARD_PIDL = &H1&
Public Const SHARD_PATH = &H2&
'
Public Const CSIDL_DESKTOP = &H0
Public Const CSIDL_PROGRAMS = &H2
Public Const CSIDL_CONTROLS = &H3
Public Const CSIDL_PRINTERS = &H4
Public Const CSIDL_PERSONAL = &H5
Public Const CSIDL_FAVORITES = &H6
Public Const CSIDL_STARTUP = &H7
Public Const CSIDL_RECENT = &H8
Public Const CSIDL_SENDTO = &H9
Public Const CSIDL_BITBUCKET = &HA
Public Const CSIDL_STARTMENU = &HB
Public Const CSIDL_DESKTOPDIRECTORY = &H10
Public Const CSIDL_DRIVES = &H11
Public Const CSIDL_NETWORK = &H12
Public Const CSIDL_NETHOOD = &H13
Public Const CSIDL_FONTS = &H14
Public Const CSIDL_TEMPLATES = &H15
'
Public Const KBT_IBM_PCAT_101 = 0           ' 101ｷｰﾎﾞｰﾄﾞ
Public Const KBT_IBM_PCAT_AX = 1            ' AXｷｰﾎﾞｰﾄﾞ
Public Const KBT_IBM_PCAT_106 = 2           ' 106ｷｰﾎﾞｰﾄﾞ
Public Const KBT_IBM_PCAT_5576_23 = 3       ' IBM-5576 002/003ｷｰﾎﾞｰﾄﾞ
Public Const KBT_IBM_PCAT_5576_1 = 4        ' IBM-5576 001ｷｰﾎﾞｰﾄﾞ
Public Const KBT_PC9800_PUB = &HD01         ' PC-9800ｼﾘｰｽﾞ一般のｷｰﾎﾞｰﾄﾞ
Public Const KBT_PC9801VXUXXLXL2 = &HD02    ' PC-9801 VX/UX、PC-98XL/XL2用ｷｰﾎﾞｰﾄﾞ(ﾉｰﾏﾙ)
Public Const KBT_PC98XLXL2_HIGH = &HD03     ' PC-98XL/XL2用ｷｰﾎﾞｰﾄﾞ(ﾊｲﾚｿﾞﾘｭｰｼｮﾝﾓｰﾄﾞ)
Public Const KBT_PC9800_LAPTOP = &HD04      ' PC-9800ｼﾘｰｽﾞﾗｯﾌﾟﾄｯﾌﾟ用ｷｰﾎﾞｰﾄﾞ
'
Public Const VK_NUMLOCK = &H90              ' NumLock
Public Const VK_CAPITAL = &H14              ' CapsLock

'GetSystemMetricsで使用
Public Const SM_CMETRICS = 44
Public Const SM_CMOUSEBUTTONS = 43
Public Const SM_CXBORDER = 5
Public Const SM_CXCURSOR = 13
Public Const SM_CXDLGFRAME = 7
Public Const SM_CXDOUBLECLK = 36
Public Const SM_CXFIXEDFRAME = SM_CXDLGFRAME
Public Const SM_CXFRAME = 32
Public Const SM_CXFULLSCREEN = 16
Public Const SM_CXHSCROLL = 21
Public Const SM_CXHTHUMB = 10
Public Const SM_CXICON = 11
Public Const SM_CXICONSPACING = 38
Public Const SM_CXMIN = 28
Public Const SM_CXMINTRACK = 34
Public Const SM_CXSCREEN = 0
Public Const SM_CXSIZE = 30
Public Const SM_CXSIZEFRAME = SM_CXFRAME
Public Const SM_CXVSCROLL = 2
Public Const SM_CYBORDER = 6
Public Const SM_CYCAPTION = 4
Public Const SM_CYCURSOR = 14
Public Const SM_CYDLGFRAME = 8
Public Const SM_CYDOUBLECLK = 37
Public Const SM_CYFIXEDFRAME = SM_CYDLGFRAME
Public Const SM_CYFRAME = 33
Public Const SM_CYFULLSCREEN = 17
Public Const SM_CYHSCROLL = 3
Public Const SM_CYICON = 12
Public Const SM_CYICONSPACING = 39
Public Const SM_CYKANJIWINDOW = 18
Public Const SM_CYMENU = 15
Public Const SM_CYMIN = 29
Public Const SM_CYMINTRACK = 35
Public Const SM_CYSCREEN = 1
Public Const SM_CYSIZE = 31
Public Const SM_CYSIZEFRAME = SM_CYFRAME
Public Const SM_CYVSCROLL = 20
Public Const SM_CYVTHUMB = 9
Public Const SM_DBCSENABLED = 42
Public Const SM_DEBUG = 22
Public Const SM_MENUDROPALIGNMENT = 40
Public Const SM_MOUSEPRESENT = 19
Public Const SM_PENWINDOWS = 41
Public Const SM_RESERVED1 = 24
Public Const SM_RESERVED2 = 25
Public Const SM_RESERVED3 = 26
Public Const SM_RESERVED4 = 27
Public Const SM_SWAPBUTTON = 23

'DrawEdgeで使用
Public Const BDR_RAISEDINNER = &H4
Public Const BDR_SUNKENINNER = &H8
Public Const BDR_RAISEDOUTER = &H1
Public Const BDR_SUNKENOUTER = &H2
Public Const EDGE_BUMP = (BDR_RAISEDOUTER Or BDR_SUNKENINNER)
Public Const EDGE_ETCHED = (BDR_SUNKENOUTER Or BDR_RAISEDINNER)
Public Const EDGE_RAISED = (BDR_RAISEDOUTER Or BDR_RAISEDINNER)
Public Const EDGE_SUNKEN = (BDR_SUNKENOUTER Or BDR_SUNKENINNER)

Public Const BF_LEFT = &H1
Public Const BF_TOP = &H2
Public Const BF_RIGHT = &H4
Public Const BF_BOTTOM = &H8
Public Const BF_BOTTOMLEFT = (BF_BOTTOM Or BF_LEFT)
Public Const BF_BOTTOMRIGHT = (BF_BOTTOM Or BF_RIGHT)
Public Const BF_TOPLEFT = (BF_TOP Or BF_LEFT)
Public Const BF_TOPRIGHT = (BF_TOP Or BF_RIGHT)
Public Const BF_RECT = (BF_LEFT Or BF_TOP Or BF_RIGHT Or BF_BOTTOM)
Public Const BF_ADJUST = &H2000
Public Const BF_DIAGONAL = &H10
Public Const BF_DIAGONAL_ENDBOTTOMLEFT = (BF_DIAGONAL Or BF_BOTTOM Or BF_LEFT)
Public Const BF_DIAGONAL_ENDBOTTOMRIGHT = (BF_DIAGONAL Or BF_BOTTOM Or BF_RIGHT)
Public Const BF_DIAGONAL_ENDTOPLEFT = (BF_DIAGONAL Or BF_TOP Or BF_LEFT)
Public Const BF_DIAGONAL_ENDTOPRIGHT = (BF_DIAGONAL Or BF_TOP Or BF_RIGHT)
Public Const BF_FLAT = &H4000
Public Const BF_MIDDLE = &H800
Public Const BF_MONO = &H8000
Public Const BF_SOFT = &H1000

Public Const LB_SETTABSTOPS = &H192

' ///// WindowCommonModule /////
Public Const DEFAULT_TEXT_EDIT = "Notepad.exe"
'
Public Const GW_HWNDFIRST = 0
Public Const GW_HWNDLAST = 1
Public Const GW_HWNDNEXT = 2
Public Const GW_HWNDPREV = 3
Public Const GW_CHILD = 5
Public Const GW_MAX = 5
Public Const GW_OWNER = 4

Public Const GWL_WNDPROC = -4
Public Const WM_WINDOWPOSCHANGING = &H46
'
Public Const GWL_STYLE = (-16)
Public Const GWL_EXSTYLE = (-20)
'
Public Const WS_SYSMENU = &H80000
Public Const WS_MINIMIZE = &H20000000
Public Const WS_MAXIMIZE = &H1000000
'
Public Const SW_SHOW = 5
Public Const SW_HIDE = 0
Public Const SW_MAXIMIZE = 3
Public Const SW_MINIMIZE = 6
Public Const SW_RESTORE = 9
Public Const SW_SHOWMAXIMIZED = 3
Public Const SW_SHOWMINIMIZED = 2
Public Const SW_SHOWMINNOACTIVE = 7
Public Const SW_SHOWNORMAL = 1
Public Const SW_SHOWDEFAULT = 10
Public Const SW_SHOWNA = 8
Public Const SW_SHOWNOACTIVATE = 4
Public Const WM_CLOSE = &H10
Public Const WM_QUIT = &H12
Public Const WM_NCLBUTTONDOWN = &HA1
Public Const HTCAPTION = 2
Public Const CB_SHOWDROPDOWN = &H14F
' テキストボックス（リッチテキストボックス）スクロール関連
Public Const EM_GETFIRSTVISIBLELINE = &HCE  ' 先頭行位置取得
Public Const EM_GETLINECOUNT = &HBA         ' 行数取得
Public Const EM_LINESCROLL = &HB6           ' テキストボックススクロール
' テキストボックス（リッチテキストボックス）スクロール関連
Public Const WM_VSCROLL     As Long = &H115 ' 縦ｽｸﾛｰﾙﾒｯｾｰｼﾞ
Public Const SB_LINEUP      As Long = &H0   ' 一行上へ
Public Const SB_LINEDOWN    As Long = &H1   ' 一行下へ
Public Const SB_TOP         As Long = &H6   ' 先頭行へ
Public Const SB_BOTTOM      As Long = &H7   ' 末尾行へ

Public Const HWND_TOPMOST& = -1
Public Const HWND_NOTOPMOST& = -2
Public Const HWND_BOTTOM& = 1
Public Const SWP_SHOWWINDOW& = &H40
Public Const SWP_NOSIZE& = &H1
Public Const SWP_NOACTIVATE& = &H10
Public Const HWND_TOP& = 0                  ' ｳｨﾝﾄﾞｳをZｵｰﾀﾞｰのﾄｯﾌﾟに置く
'
Public Const SE_ERR_ACCESSDENIED = 5&       ' Windows 95 Only
Public Const SE_ERR_ASSOCINCOMPLETE = 27&
Public Const SE_ERR_DDEBUSY = 30&
Public Const SE_ERR_DDEFAIL = 29&
Public Const SE_ERR_DDETIMEOUT = 28&
Public Const SE_ERR_DLLNOTFOUND = 32&       ' Windows 95 Only
Public Const SE_ERR_FNF = 2&
Public Const SE_ERR_NOASSOC = 31&
Public Const SE_ERR_OOM = 8&                ' Windows 95 only
Public Const SE_ERR_PNF = 3&
Public Const SE_ERR_SHARE = 26&
'
Public Const STATUS_ABANDONED_WAIT_0 = &H80&
Public Const STATUS_WAIT_0 = &H0&
Public Const STATUS_TIMEOUT = &H102&
Public Const WAIT_ABANDONED = ((STATUS_ABANDONED_WAIT_0) + 0)
Public Const WAIT_FAILED = &HFFFFFFFF
Public Const WAIT_OBJECT_0 = ((STATUS_WAIT_0) + 0)
Public Const WAIT_TIMEOUT = STATUS_TIMEOUT

' ///// NetworkCommonModule /////
Public Const RESOURCETYPE_DISK = &H1                    ' ディスク
Public Const RESOURCETYPE_PRINT = &H2                   ' プリンタ
Public Const ERROR_EXTENDED_ERROR = 1208&               ' ネットワークエラー
Public Const ERROR_INVALID_PASSWORD = 86&               ' パスワードが無効
Public Const ERROR_NO_NETWORK = 1222&                   ' ネットワークが存在しない
Public Const ERROR_NOT_ENOUGH_MEMORY = 8                ' メモリ不足
Public Const ERROR_ACCESS_DENIED = 5&                   ' アクセスが拒否
Public Const ERROR_ALREADY_ASSIGNED = 85&               ' 既に割りついている
Public Const ERROR_BAD_DEV_TYPE = 66&                   ' タイプが不正
Public Const ERROR_BAD_DEVICE = 1200&                   ' デバイスが不正
Public Const ERROR_BAD_NET_NAME = 67&                   ' ネットワークパスが存在しない
Public Const ERROR_BAD_PROFILE = 1206&                  ' プロファイルが不正
Public Const ERROR_CANNOT_OPEN_PROFILE = 1205&          ' プロファイルがオープンできない
Public Const ERROR_DEVICE_ALREADY_REMEMBERED = 1202&    ' 既に割りついている
Public Const ERROR_NO_NET_OR_BAD_PATH = 1203&           ' ネットワークパス不正
Public Const CANCEL_ERROR = 1223                        ' キャンセルエラー
Public Const CONNECT_UPDATE_PROFILE = &H1               ' 次回ログオン時に再接続
Public Const SHGFI_DISPLAYNAME = &H200                  ' ディスプレイ名が有効
Public Const MAX_PATH = 260
Public Const MAX_PATH_PLUS1 = MAX_PATH + 1
'
' ----- Enum -----
' ///// TimerCommonModule /////
' ===== GetSpanTime の引数 =====
Public Enum eSpanParam
    SpanTimeStart = 0   ' 計測開始
    SpanTimeGet         ' 経過時間の取得
End Enum
' ===== GetMinToHouMin =====
Public Enum eMinToHouMinParam
    cnvMinToHH = 0  ' 時間
    cnvMinToHHMM    ' 時間：分
End Enum
' ///// StringCommonModule /////
' ===== CheckKeyBuff / CheckKeyCode関数の引数 =====
Public Enum eCheckKeyParam
    CheckKeyDEC = 1     ' 0 ～ 9  １０進数対応
    CheckKeyHEX         ' 0 ～ F  １６進数対応 (a ～ f は A ～ F に変換する)
    CheckKeyOther       ' 機能ｷｬﾗｸﾀ 以外
    CheckKeyALL         ' 全部
End Enum
' ///// PLCCommonModule /////
Public Enum eRelayFlag
    pRelayOf&   ' 信号 Off
    pRelayDw&   ' 信号 New Off
    pRelayUp&   ' 信号 New On
    pRelayOn&   ' 信号 On
End Enum
' ///// SystemCommonModule /////
Public Enum DiskFormatOptionCode
    DRIVEFORMATQUICK = SHFMT_OPT_QUICK      ' ｸｲｯｸﾌｫｰﾏｯﾄ
    DRIVEFORMATFULL = SHFMT_OPT_FULL        ' 完全ﾌｫｰﾏｯﾄ
    DRIVEFORMATSYSONLY = SHFMT_OPT_SYSONLY  ' ｼｽﾃﾑ転送
End Enum
Public Enum eSysLibDrvType
    NODETERMINE_DRIVETYPE = 0   ' 判断不能
    NOEXIST_ROOTDIRECTORY = 1   ' ルートディレクトリなし
    Removable = 2               ' ディスク脱着可能
    Fixed = 3                   ' ディスク脱着不能
    Remote = 4                  ' リモート
    CDRom = 5                   ' CD-ROM
    RamDisk = 6                 ' RAMDISK
    NOT_READY = 21&             ' 装着されていません。
    NOT_FORMAT = 31&            ' フォーマットされていません。
    ERR_GETDRV = -1&            ' 取得不能
End Enum
Public Enum eDiskFormatResultCode
    DRIVEFORMAT = 1                     ' ﾄﾞﾗｲﾌﾞﾌｫｰﾏｯﾄ
    DRIVEFORMATERROR = SHFMT_ERROR      ' ﾌｫｰﾏｯﾄｴﾗｰ
    DRIVEFORMATCANCEL = SHFMT_CANCEL    ' ｷｬﾝｾﾙ
    DRIVEFORMATNONE = SHFMT_NOFORMAT    ' ﾌｫｰﾏｯﾄ不可（書込み禁止など？）
End Enum
' ///// WindowCommonModule /////
Public Enum eAppCtrl
    AppCtrlNormalActive = 0 ' ノーマル表示にてアプリケーションをアクティブにします
    AppCtrlMaxActive        ' 最大化表示にてアプリケーションをアクティブにします
    AppCtrlIconic           ' アプリケーションウインドウをアイコン化します
    AppCtrlNoTopMost        ' アプリケーションのＺオーダーを最下位にします
    AppCtrlShow             ' アプリケーションウインドウをＳＨＯＷします
    AppCtrlHide             ' アプリケーションウインドウを非表示にします
    AppCtrlEnd              ' アプリケーションウインドウを終了します
End Enum
' ///// NetworkCommonModule /////
Public Enum DiskNetConnectResultCode
    DRIVENETSUCCESS = 0
    DRIVENETEXTENDED = ERROR_EXTENDED_ERROR
    DRIVENETINVALIDEDPASSWORD = ERROR_INVALID_PASSWORD
    DRIVENETNONETWORK = ERROR_NO_NETWORK
    DRIVENETNOTENOUGHMEMORY = ERROR_NOT_ENOUGH_MEMORY
    DRIVENETACCESSDENIED = ERROR_ACCESS_DENIED
    DRIVENETALREADYASSIGNED = ERROR_ALREADY_ASSIGNED
    DRIVENETBADDEVTYPE = ERROR_BAD_DEV_TYPE
    DRIVENETBADDEVICE = ERROR_BAD_DEVICE
    DRIVENETBADNETNAME = ERROR_BAD_NET_NAME
    DRIVENETBADPROFILE = ERROR_BAD_PROFILE
    DRIVENETCONNOTOPENPROFILE = ERROR_CANNOT_OPEN_PROFILE
    DRIVENETDEVICEALREADYREMEMBERD = ERROR_DEVICE_ALREADY_REMEMBERED
    DRIVENETNONETORBADPATH = ERROR_NO_NET_OR_BAD_PATH
End Enum
Public Enum eDiskNetConnectOptionCode
    DRIVENETPROFILEUPDATE = CONNECT_UPDATE_PROFILE  ' 接続を復元
    DRIVENETPROFILENONE = 0                         ' 復元しない
End Enum
Public Enum DiskConnectResultCode
    DRIVECONNECT = 1                                        ' コネクト完了
    DRIVECONNECTCANCEL = CANCEL_ERROR                       ' エラー
    DRIVECONNECTINVALIDPASSWORD = ERROR_INVALID_PASSWORD    ' ﾊﾟｽﾜｰﾄﾞｴﾗｰ
    DRIVECONNECTEXTENDED = ERROR_EXTENDED_ERROR             ' その他のｴﾗｰ
    DRIVECONNECTNONETWORK = ERROR_NO_NETWORK                ' ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞｴﾗｰ
    DRIVECONNECTNOTENOUGHMEMORY = ERROR_NOT_ENOUGH_MEMORY   ' ﾒﾓﾘ異常
End Enum
Public Enum DiskDisConnectResultCode
    DRIVEDISCONNECT = 1
    DRIVEDISCONNECTCANCEL = CANCEL_ERROR
    DRIVEDISCONNECTEXTENDED = ERROR_EXTENDED_ERROR
    DRIVEDISCONNECTNONETWORK = ERROR_NO_NETWORK
    DRIVEDISCONNECTNOTENOUGHMEMORY = ERROR_NOT_ENOUGH_MEMORY
End Enum
Public Enum DiskConnectTypeCode
    DRIVECONNECTDISK = RESOURCETYPE_DISK
    DRIVECONNECTPRINT = RESOURCETYPE_PRINT
End Enum
'
' ----- Type -----
' ///// Common /////
' ===== Communication Port Parameter =====
Public Type COMMPORTPARA
    PortName    As String * 4   ' COM1,COM2 などの決められた文字を代入
    Baudrate    As Integer      ' 4800､9600 などの決められた値を代入
    DataBits    As Integer      ' 7:7ﾋﾞｯﾄ  8:8ﾋﾞｯﾄ  の 値を代入
    ParityBits  As Integer      ' 0:なし  1:奇数  2:偶数  の 値を代入
    StopBits    As Integer      ' 0:1ﾋﾞｯﾄ  1:1.5ﾋﾞｯﾄ  2:2ﾋﾞｯﾄ  の 値を代入
    XONpar      As Integer      ' XON 制御が必要な場合、そのｷｬﾗｸﾀｺｰﾄﾞを代入
    XOFFpar     As Integer      ' XOFF 制御が必要な場合、そのｷｬﾗｸﾀｺｰﾄﾞを代入
    XonXoffType As Integer      ' 1:送信時のXON/XOFF有効  2:受信時のXON/XOFF有効  3:送受信とも有効
End Type
' ===== Communication Port Data Control Block Parameter =====
Public Type DCB
    Id As String * 1            ' ﾃﾞﾊﾞｲｽの識別ＩＤ
    Baudrate    As Integer      ' ﾎﾞｰﾚｰﾄ値
    ByteSize    As String * 1   ' ﾃﾞｰﾀﾋﾞｯﾄｻｲｽﾞ
    Parity      As String * 1   ' ﾊﾟﾘﾃｨﾀｲﾌﾟ
    StopBits    As String * 1   ' ｽﾄｯﾌﾟﾋﾞｯﾄｻｲｽﾞ
    RlsTimeout  As Integer      ' RSDｾｯﾄ監視ﾀｲﾏｰ値
    CtsTimeout  As Integer      ' CTSｾｯﾄ監視ﾀｲﾏｰ値
    DsrTimeout  As Integer      ' DSRｾｯﾄ監視ﾀｲﾏｰ値
    Bits1       As String * 1   ' ﾋﾞｯﾄﾊﾟﾗﾒｰﾀ集合体１
    Bits2       As String * 1   ' ﾋﾞｯﾄﾊﾟﾗﾒｰﾀ集合体２
    XonChar     As String * 1   ' XON 制御ｷｬﾗｸﾀｺｰﾄﾞ
    XoffChar    As String * 1   ' XOFF 制御ｷｬﾗｸﾀｺｰﾄﾞ
    XonLim      As Integer      ' 送信時の XON ｽﾚｯｼｮﾙﾄﾞ（？）
    XoffLim     As Integer      ' 送信時の XOFF ｽﾚｯｼｮﾙﾄﾞ（？）
    PeChar      As String * 1   ' ﾊﾟﾘﾃｨｰｴﾗｰ時 置き換えｷｬﾗｸﾀ
    EofChar     As String * 1   ' 終端文字
    EvtChar     As String * 1   ' ｲﾍﾞﾝﾄ文字
    TxDelay     As Integer      ' ｷｬﾗｸﾀ間の遅延時間
End Type
' ===== Status Struct =====
Public Type COMSTAT
    Status      As String * 1
    cbInQue     As Integer
    cbOutQue    As Integer
End Type
' ===== API GetCursorPos 関数 POINT構造体 =====
Public Type POINTAPI
    X As Long
    Y As Long
End Type

' ===== API CallWindowLockProc 関数 WINDOWSPOS構造体 =====
Public Type WINDOWPOS
        hWnd As Long
        hWndInsertAfter As Long
        X As Long
        Y As Long
        cx As Long
        cy As Long
        Flags As Long
End Type

' ///// FinsGateway /////
' ===== 中継ネットワーク，ノード情報 =====
Private Type RELAY_T
    byRelayNet As Byte
    byRelayNode As Byte
End Type
'===== ゲートウェイ機能に必要な情報 ＋
' FINS以外のプロトコルをハンドリングするために必要な情報 =====
#If VISUAL_BASIC_VERSION = 5 Then

Private Type GWPCI_T
    uProperty As Long       ' プロパティ（メッセージの属性）
    usProtoType As Integer  ' プロトコルタイプ（FINS/EVENT/IOCTL）
    byLocalDU As Byte       ' ローカルな送信先ユニット
    byLocalSU As Byte       ' ローカルな送信元ユニット
    relay As RELAY_T        ' 中継ネットワーク情報
End Type

#Else

Private Type GWPCI_T
    uProperty_H As Integer  ' プロパティ（メッセージの属性）
    uProperty_L As Integer  ' プロパティ（メッセージの属性）
    usProtoType As Integer  ' プロトコルタイプ（FINS/EVENT/IOCTL）
    byLocalDU As Byte       ' ローカルな送信先ユニット
    byLocalSU As Byte       ' ローカルな送信元ユニット
    relay As RELAY_T        ' 中継ネットワーク情報
End Type

#End If

' ===== FINSヘッダ =====
Private Type FINSPCI_T
    ICF As Byte
    RSV As Byte
    GCT As Byte
    DNA As Byte
    DA1 As Byte
    DA2 As Byte
    SNA As Byte
    SA1 As Byte
    SA2 As Byte
    SID As Byte
End Type
' ===== FinsGatewayヘッダ =====
Public Type LPFINSHEAD
    gwPci As GWPCI_T        ' ゲートウェイに必要な情報
    finsPci As FINSPCI_T    ' FINSのヘッダ
End Type
' ===== FINSメッセージフォーマット(MRC以下) =====
Public Type LPVOID
    MRC As Byte
    src As Byte
    Text(1 To FINS_RECVMAX_LENGTH&) As Byte
End Type
' ===== FINSトランスポートアドレス =====
Public Type LPFINSADDR
    byNetAddr As Byte
    byNodeAddr As Byte
    byUnitAddr As Byte
End Type
' ///// TimerCommonModule /////
' ===== Interval Timer User Type =====
Public Type IntervalTimerType
    IntTimerFlag    As Integer      ' 1: 使用中
    IntTimerMax     As Integer      ' Time-Max (1/10 Sec)
    IntTimerUp      As Integer      ' 1: Timer Up
    IntTimerNow     As Integer      ' 現在時間
    IntTimerValue   As Long         ' 開始時間
End Type
' ///// CommunicationCommonModule /////
' ===== 通信データ構造体 =====
Public Type CommHistoryType
    nDrawReq            As Integer  ' 変化あり表示要求
    nPushCount          As Integer  ' 書き込みカウンター
    nColor(1 To 50)     As Long     ' 表示色
    lpMessage(1 To 50)  As String   ' 通信メッセージ
End Type
' ///// FileCommonModule /////
' ===== ファイル時間を定義する構造体 =====
Public Type FILETIME
    dwLowDateTime  As Long
    dwHighDateTime As Long
End Type
' ===== 検索されたファイルを定義する構造体 =====
#If VISUAL_BASIC_VERSION = 5 Then

Public Type WIN32_FIND_DATA
    dwFileAttributes        As Long
    ftCreationTime          As FILETIME
    ftLastAccessTime        As FILETIME
    ftLastWriteTime         As FILETIME
    nFileSizeHigh           As Long
    nFileSizeLow            As Long
    dwReserved0             As Long
    dwReserved1             As Long
    cFileName(DEF_PATH_MAX - 1) As Byte
    cAlternateFileName(13)  As Byte
End Type

#Else

Public Type WIN32_FIND_DATA
    dwFileAttributes        As Long
    ftCreationTime          As FILETIME
    ftLastAccessTime        As FILETIME
    ftLastWriteTime         As FILETIME
    nFileSizeHigh           As Long
    nFileSizeLow            As Long
    dwReserved0             As Long
    dwReserved1             As Long
    cFileName(DEF_PATH_MAX - 1) As Byte
    cAlternateFileName(13)  As Byte
    intDummy                As Integer
End Type

#End If

' ///// SystemCommonModule /////
Public Type OSVERSIONINFO
    dwOSVersionInfoSize As Long         ' 構造体のｻｲｽﾞ
    dwMajorVersion      As Long         ' ﾒｼﾞｬｰﾊﾞｰｼﾞｮﾝ
    dwMinorVersion      As Long         ' ﾏｲﾅｰﾊﾞｰｼﾞｮﾝ
    dwBuildNumber       As Long         ' ﾋﾞﾙﾄﾞﾅﾝﾊﾞｰ
    dwPlatformId        As Long         ' ﾌﾟﾗｯﾄﾎｰﾑOS
    szCSDVersion        As String * 128 ' Maintenance string for PSS usage
End Type
Public Type LUID
    LowPart     As Long     ' 上位ﾜｰﾄﾞ
    HighPart    As Long     ' 下位ﾜｰﾄﾞ
End Type
Public Type LUID_AND_ATTRIBUTES
    pLuid       As LUID
    Attributes  As Long
End Type
Public Type TOKEN_PRIVILEGES
    PrivilegeCount              As Long
    Privileges(ANYSIZE_ARRAY)   As LUID_AND_ATTRIBUTES
End Type
' ///// WindowCommonModule /////
Public Type RECT
    Left    As Long     ' 左端
    Top     As Long     ' 上
    Right   As Long     ' 右
    Bottom  As Long     ' 下
End Type
Public Type WINDOWPLACEMENT
        length As Long
        Flags As Long
        ShowCmd As Long
        ptMinPosition As POINTAPI
        ptMaxPosition As POINTAPI
        rcNormalPosition As RECT
End Type

' ///// NetworkCommonModule /////
Public Type NETRESOURCE     ' NETRESOURCE構造体
    dwScope As Long         ' スコープ
    dwType As Long          ' リソースタイプ
    dwDisplayType As Long   ' リソース表示タイプ
    dwUsage As Long         ' リソース使用方法
    lpLocalName As String   ' ローカル名
    lpRemoteName As String  ' リモート名
    lpComment As String     ' コメント
    lpProvider As String    ' プロバイダー名
End Type
'
' ///// Common /////
'''
''''=============================================================================================================================================
''''   Bit Operation Function
''''=============================================================================================================================================
'''Public Declare Function BitGet Lib "SefaProj.Dll" (ByVal Code As Integer, ByVal Flags As Integer) As Integer
'''Public Declare Function BitOn Lib "SefaProj.Dll" (ByVal Code As Integer, ByVal Flags As Integer) As Integer
'''Public Declare Function BitOff Lib "SefaProj.Dll" (ByVal Code As Integer, ByVal Flags As Integer) As Integer
'''Public Declare Function BitShiftLeft Lib "SefaProj.Dll" (ByVal Code As Integer, ByVal Flags As Integer) As Integer
'''Public Declare Function BitShiftright Lib "SefaProj.Dll" (ByVal Code As Integer, ByVal Flags As Integer) As Integer
'''Public Declare Function LBitGet Lib "SefaProj.Dll" (ByVal Code As Long, ByVal Flags As Integer) As Integer
'''Public Declare Function LBitOn Lib "SefaProj.Dll" (ByVal Code As Long, ByVal Flags As Integer) As Long
'''Public Declare Function LBitOff Lib "SefaProj.Dll" (ByVal Code As Long, ByVal Flags As Integer) As Long
'''Public Declare Function LBitShiftLeft Lib "SefaProj.Dll" (ByVal Code As Long, ByVal Flags As Integer) As Long
'''Public Declare Function LBitShiftRight Lib "SefaProj.Dll" (ByVal Code As Long, ByVal Flags As Integer) As Long
''''=============================================================================================================================================
''''   Communication Function
''''=============================================================================================================================================
'''Public Declare Function ComOpen Lib "SefaProj.Dll" (CommPara As COMMPORTPARA) As Long
'''Public Declare Function ComClose Lib "SefaProj.Dll" (ByVal fp As Long) As Integer
'''Public Declare Function ComLoc Lib "SefaProj.Dll" (ByVal fp As Long) As Integer
'''Public Declare Function ComRead Lib "SefaProj.Dll" (ByVal fp As Long, ByRef lpString As Byte) As Integer
'''Public Declare Function ComReceive Lib "SefaProj.Dll" (ByVal fp As Long, ByRef lpString As Byte) As Integer
'''Public Declare Function ComReadBin Lib "SefaProj.Dll" (ByVal fp As Long, ByRef nLen As Long, ByRef lpString As Byte) As Integer
'''Public Declare Function ComWrite Lib "SefaProj.Dll" (ByVal fp As Long, ByRef lpString As Byte) As Integer
'''Public Declare Function ComWriteShort Lib "SefaProj.Dll" (ByVal fp As Long, ByRef lpString As String) As Integer
'''Public Declare Function ComWriteBin Lib "SefaProj.Dll" (ByVal fp As Long, ByVal nLen As Long, ByRef lpString As Byte) As Integer
'''Public Declare Function GetComRecvLen Lib "SefaProj.Dll" () As Integer
'''Public Declare Sub SetComSendLen Lib "SefaProj.Dll" (ByVal nLength As Integer)
'''Public Declare Sub ComBufferReset Lib "SefaProj.Dll" (ByVal fp As Long)
''''=============================================================================================================================================




'=============================================================================================================================================
'   Bit Operation Function
'=============================================================================================================================================
Public Declare Function BitGet Lib "007.Dll" (ByVal Code As Integer, ByVal Flags As Integer) As Integer
Public Declare Function BitOn Lib "007.Dll" (ByVal Code As Integer, ByVal Flags As Integer) As Integer
Public Declare Function BitOff Lib "007.Dll" (ByVal Code As Integer, ByVal Flags As Integer) As Integer
Public Declare Function BitShiftLeft Lib "007.Dll" (ByVal Code As Integer, ByVal Flags As Integer) As Integer
Public Declare Function BitShiftright Lib "007.Dll" (ByVal Code As Integer, ByVal Flags As Integer) As Integer
Public Declare Function LBitGet Lib "007.Dll" (ByVal Code As Long, ByVal Flags As Integer) As Integer
Public Declare Function LBitOn Lib "007.Dll" (ByVal Code As Long, ByVal Flags As Integer) As Long
Public Declare Function LBitOff Lib "007.Dll" (ByVal Code As Long, ByVal Flags As Integer) As Long
Public Declare Function LBitShiftLeft Lib "007.Dll" (ByVal Code As Long, ByVal Flags As Integer) As Long
Public Declare Function LBitShiftRight Lib "007.Dll" (ByVal Code As Long, ByVal Flags As Integer) As Long
'=============================================================================================================================================
'   Communication Function
'=============================================================================================================================================
Public Declare Function ComOpen Lib "007.Dll" (CommPara As COMMPORTPARA) As Long
Public Declare Function ComClose Lib "007.Dll" (ByVal fp As Long) As Integer
Public Declare Function ComLoc Lib "007.Dll" (ByVal fp As Long) As Integer
Public Declare Function ComRead Lib "007.Dll" (ByVal fp As Long, ByRef lpString As Byte) As Integer
Public Declare Function ComReceive Lib "007.Dll" (ByVal fp As Long, ByRef lpString As Byte) As Integer
Public Declare Function ComReadBin Lib "007.Dll" (ByVal fp As Long, ByRef nLen As Long, ByRef lpString As Byte) As Integer
Public Declare Function ComWrite Lib "007.Dll" (ByVal fp As Long, ByRef lpString As Byte) As Integer
Public Declare Function ComWriteShort Lib "007.Dll" (ByVal fp As Long, ByRef lpString As String) As Integer
Public Declare Function ComWriteBin Lib "007.Dll" (ByVal fp As Long, ByVal nLen As Long, ByRef lpString As Byte) As Integer
Public Declare Function GetComRecvLen Lib "007.Dll" () As Integer
Public Declare Sub SetComSendLen Lib "007.Dll" (ByVal nLength As Integer)
Public Declare Sub ComBufferReset Lib "007.Dll" (ByVal fp As Long)
'=============================================================================================================================================







'=============================================================================================================================================
'   Windows API Function
'=============================================================================================================================================
Public Declare Function BitBlt Lib "GDI32" (ByVal hDC As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal dwRop As Long) As Long
Public Declare Function StretchBlt Lib "GDI32" (ByVal hDestDC As Long, ByVal nDestLeft As Long, ByVal nDestTop As Long, ByVal nDestWidth As Long, ByVal nDestHeight As Long, ByVal hSrcDC As Long, ByVal nSrcLeft As Long, ByVal nSrcTop As Long, ByVal nSrcWidth As Long, ByVal nSrcHeight As Long, ByVal dwRop As Long) As Long
Public Declare Function SetStretchBltMode Lib "gdi32.dll" (ByVal hDC As Long, ByVal iStertchMode As Long) As Long
Public Declare Function GetForegroundWindow Lib "user32" () As Long
Public Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
'カーソル位置の設定
Public Declare Function SetCursorPos Lib "user32" (ByVal X As Integer, ByVal Y As Integer) As Long
Public Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Public Declare Function GetActiveWindow Lib "user32" () As Long
Public Declare Function GetWindowDC Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function ReleaseDC Lib "user32" (ByVal hWnd As Long, ByVal hDC As Long) As Long
Public Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
' マウスキャプチャを持つウィンドウを識別するハンドルを取得する
Public Declare Function GetCapture Lib "user32" () As Long
' 指定したウィンドウにマウスキャプチャを設定します。
Public Declare Function SetCapture Lib "user32" (ByVal hWnd As Long) As Long
' マウスキャプチャを解除する
Public Declare Function ReleaseCapture Lib "user32" () As Long
' Windowsメッセージ処理フロシージャの呼び出し(WindowLock用)
Public Declare Function CallWindowLockProc Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, lParam As WINDOWPOS) As Long
' Windows内部設定の設定
Public Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
' Windows内部設定の設定
Public Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
' Windows座標からクライアント座標へ変換します。
Public Declare Function ScreenToClient Lib "user32" (ByVal hWnd As Long, lpPoint As POINTAPI) As Long
Public Declare Function ClientToScreen Lib "user32" (ByVal hWnd As Long, lpPoint As POINTAPI) As Long
'=============================================================================================================================================
'   Etc API Function
'=============================================================================================================================================
Public Declare Function RegOpenKeyEx Lib "ADVAPI32" Alias "RegOpenKeyExA" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, ByRef phkResult As Long) As Long
Public Declare Function RegQueryValueEx Lib "ADVAPI32" Alias "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, ByRef lpType As Long, ByVal lpData As String, ByRef lpcbData As Long) As Long
Public Declare Function RegCloseKey Lib "ADVAPI32" (ByVal hKey As Long) As Long
Public Declare Function RegDeleteKey Lib "advapi32.dll" Alias "RegDeleteKeyA" (ByVal hKey As Long, ByVal lpSubKey As String) As Long
Public Declare Function RegEnumKeyEx Lib "advapi32.dll" Alias "RegEnumKeyExA" (ByVal hKey As Long, ByVal dwIndex As Long, ByVal lpName As String, lpcbName As Long, ByVal lpReserved As Long, ByVal lpClass As String, lpcbClass As Long, lpftLastWriteTime As FILETIME) As Long
Public Declare Function RegEnumValue Lib "advapi32.dll" Alias "RegEnumValueA" (ByVal hKey As Long, ByVal dwIndex As Long, ByVal lpValueName As String, lpcbValueName As Long, ByVal lpReserved As Long, lpType As Long, lpData As Byte, lpcbData As Long) As Long

' ///// ApiDioModule /////
Public Declare Function LpByte Lib "VBAdd32.dll" (param As Byte) As Long
Public Declare Function LpWord Lib "VBAdd32.dll" (param As Integer) As Long
Public Declare Function LpDWord Lib "VBAdd32.dll" (param As Long) As Long
Public Declare Function LpStr Lib "VBAdd32.dll" (ByVal param As String) As Long

' ///// TimerCommonModule /////
Public Declare Function GetTickCount Lib "kernel32" () As Long
' ///// FinsGateway /////
' ===== エラーの詳細を知る時に必要となる。 =====
Public Declare Function GetLastError Lib "Kernel32.dll" () As Long
' ===== FinsGateway基本機能のプロトタイプ宣言 =====
Public Declare Function Fins_requestVersion Lib "FinsGW32" (ByVal Major As Byte, ByVal Minor As Byte) As Boolean
Public Declare Function Fins_new Lib "FinsGW32.dll" (ByVal byUnitAddr As Byte, ByVal lpszUnitName As String) As Long
Public Declare Function Fins_newReservedUnit Lib "FinsGW32.dll" (ByVal lpszUnitName As String) As Long
Public Declare Function Fins_delete Lib "FinsGW32.dll" (ByVal hNet As Long) As Long
Public Declare Function Fins_sendData Lib "FinsGW32.dll" (ByVal hNet As Long, ByRef lpHead As LPFINSHEAD, ByRef lpMessage As LPVOID, ByVal dwSize As Long) As Long
Public Declare Function Fins_receiveData Lib "FinsGW32.dll" (ByVal hNet As Long, ByRef lpHead As LPFINSHEAD, ByRef lpMessage As LPVOID, ByVal dwSize As Long, ByVal dwTimelimit As Long) As Long
Public Declare Function FinsHead_compose Lib "FinsGW32.dll" (ByRef lpHead As LPFINSHEAD, ByVal icfBits As Byte, ByRef lpAddr As LPFINSADDR, ByVal nSid As Long) As Long
Public Declare Function FinsHead_composeResponse Lib "FinsGW32.dll" (ByRef lpHeadR As LPFINSHEAD, ByRef lpHeadC As LPFINSHEAD) As Long
Public Declare Function Fins_getMessageSize Lib "FinsGW32.dll" (ByVal hNet As Long) As Long
Public Declare Function Fins_getLastErrorMessage Lib "FinsGW32.dll" (ByVal dwCode As Long, ByRef lpszErrorMessage As String, ByVal dwCode As Long) As Boolean
' ///// FileCommonModule /////
Public Declare Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
Public Declare Function WritePrivateProfileString Lib "kernel32" Alias "WritePrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpString As Any, ByVal lpFileName As String) As Long
' ===== ファイルを検索する関数の宣言 =====
Public Declare Function SearchPath Lib "kernel32" Alias "SearchPathA" (ByVal lpPath As String, ByVal lpFileName As String, ByVal lpExtension As String, ByVal nBufferLength As Long, ByVal lpBuffer As String, lpFilePart As Long) As Long
' ===== ファイルのフルパス名とファイル名を取得する関数の宣言 =====
Public Declare Function GetFullPathName Lib "kernel32" Alias "GetFullPathNameA" (ByVal lpFileName As String, ByVal nBufferLength As Long, ByVal lpBuffer As String, lpFilePart As Long) As Long
' ===== ファイル名と一致するファイルを検索する関数の宣言 =====
Public Declare Function FindFirstFile Lib "kernel32" Alias "FindFirstFileA" (ByVal lpFileName As String, lpFindFileData As WIN32_FIND_DATA) As Long
' ===== FindFirstFile関数呼び出しから継続してファイルを検索する関数の宣言 =====
Public Declare Function FindNextFile Lib "kernel32" Alias "FindNextFileA" (ByVal hFindFile As Long, lpFindFileData As WIN32_FIND_DATA) As Long
' ===== 検索ハンドルをクローズする関数の宣言 =====
Public Declare Function FindClose Lib "kernel32" (ByVal hFindFile As Long) As Long
Public Declare Function GetPrivateProfileSection Lib "kernel32" Alias "GetPrivateProfileSectionA" (ByVal lpAppName As String, ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
' ///// SystemCommonModule /////
' ===== フォーマットダイアログを表示するAPI関数 =====
Public Declare Function SHFormatDrive Lib "SHELL32" (ByVal hWnd As Long, ByVal Drive As Long, ByVal fmtID As Long, ByVal opt As Long) As Long
' ===== 現在利用可能なディスクドライブを表すビットマスクを取得する関数の宣言 =====
Public Declare Function GetLogicalDrives Lib "kernel32" () As Long
' ===== ディスクに関する情報を取得する関数の宣言 =====
Public Declare Function GetDiskFreeSpace Lib "kernel32" Alias "GetDiskFreeSpaceA" (ByVal lpRootPathName As String, lpSectorsPerCluster As Long, lpBytesPerSector As Long, lpNumberOfFreeClusters As Long, lpTtoalNumberOfClusters As Long) As Long
' ===== 有効なドライブを指定する文字列を取得する関数の宣言 =====
Public Declare Function GetLogicalDriveStrings Lib "kernel32" Alias "GetLogicalDriveStringsA" (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long
' ===== ディスクドライブの種類を取得する関数の宣言 =====
Public Declare Function GetDriveType Lib "kernel32" Alias "GetDriveTypeA" (ByVal lpRootPathName As String) As Long
' ===== ファイルまたはディレクトリの属性を取得する関数の宣言 =====
Public Declare Function GetFileAttributes Lib "kernel32" Alias "GetFileAttributesA" (ByVal lpFileName As String) As Long
' ===== システムワイドパラメータを問い合わせ、設定する関数の宣言 =====
Public Declare Function SystemParametersInfo Lib "user32" Alias "SystemParametersInfoA" (ByVal uiAction As Long, ByVal uiParam As Long, pvParam As Any, ByVal fWinIni As Long) As Long
' ===== Windowsディレクトリのパス名を取得する関数の宣言 =====
Public Declare Function GetSystemDirectory Lib "kernel32" Alias "GetSystemDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long
' ===== Windowsディレクトリのパス名を取得する関数の宣言 =====
Public Declare Function GetWindowsDirectory Lib "kernel32" Alias "GetWindowsDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long
' ===== Windows作業ディレクトリのパス名を取得する関数の宣言 =====
Public Declare Function GetTempPath Lib "kernel32" Alias "GetTempPathA" (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long
' ===== ユーザー名を取得する関数の宣言 =====
Public Declare Function GetUserName Lib "advapi32.dll" Alias "GetUserNameA" (ByVal lpBuffer As String, nSize As Long) As Long
' ===== コンピューター名を設定する関数の宣言 =====
Public Declare Function SetComputerName Lib "kernel32" Alias "SetComputerNameA" (ByVal lpComputerName As String) As Long
' ===== コンピューター名を取得する関数の宣言 =====
Public Declare Function GetComputerName Lib "kernel32" Alias "GetComputerNameA" (ByVal lpBuffer As String, nSize As Long) As Long
' ===== ﾒﾆｭｰのﾊﾝﾄﾞﾙを取得するAPI =====
Public Declare Function GetSystemMenu Lib "user32" (ByVal hWnd As Long, ByVal bRevert As Long) As Long
' ===== ﾒﾆｭｰのﾗﾍﾞﾙを取得するAPI =====
Public Declare Function GetMenuString Lib "user32" Alias "GetMenuStringA" (ByVal hMenu As Long, ByVal wIDItem As Long, ByVal lpString As String, ByVal nMaxCount As Long, ByVal wFlag As Long) As Long
' ===== ﾒﾆｭｰを変更するAPI =====
Public Declare Function ModifyMenu Lib "user32" Alias "ModifyMenuA" (ByVal hMenu As Long, ByVal nPosition As Long, ByVal wFlags As Long, ByVal wIDNewItem As Long, ByVal lpString As String) As Long
' ===== ﾒﾆｭｰを描画するAPI =====
Public Declare Function SetErrorMode Lib "kernel32" (ByVal uMode As Long) As Long
Public Declare Function DrawMenuBar Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function ExitWindowsEx Lib "user32" (ByVal uFlags As Long, ByVal dwReserved As Long) As Long
Public Declare Function GetVersionEx Lib "kernel32" Alias "GetVersionExA" (lpVersionInformation As OSVERSIONINFO) As Long
Public Declare Function GetCurrentProcess Lib "kernel32" () As Long
Public Declare Function OpenProcessToken Lib "advapi32.dll" (ByVal ProcessHandle As Long, ByVal DesiredAccess As Long, TokenHandle As Long) As Long
Public Declare Function LookupPrivilegeValue Lib "advapi32.dll" Alias "LookupPrivilegeValueA" (ByVal lpSystemName As Long, ByVal lpName As String, lpLuid As LUID) As Long
Public Declare Function AdjustTokenPrivileges Lib "advapi32.dll" (ByVal TokenHandle As Long, ByVal DisableAllPrivileges As Long, NewState As TOKEN_PRIVILEGES, ByVal BufferLength As Long, ByVal PreviousState As Long, ByVal ReturnLength As Long) As Long
' ===== 変更通知ハンドルを作成してディレクトリを監視する関数の宣言 =====
Public Declare Function FindFirstChangeNotification Lib "kernel32" Alias "FindFirstChangeNotificationA" (ByVal lpPathName As String, ByVal bWatchSubtree As Long, ByVal dwNotifyFilter As Long) As Long
' ===== ディレクトリ通知ハンドルの変更の監視を中止する関数の宣言 =====
Public Declare Function FindCloseChangeNotification Lib "kernel32" (ByVal hChangeHandle As Long) As Long
' ===== ｳｲﾝﾄﾞｳの矩形を取得 =====
Public Declare Function GetWindowRect Lib "user32" (ByVal hWnd As Long, lpRect As RECT) As Long
' ===== オブジェクトがシグナル状態になった時、またはタイムアウト時間が経過した時に制御を戻す関数の宣言 =====
Public Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long
' ===== 次のﾌｧｲﾙ変更通知を要求する関数の宣言 =====
Public Declare Function FindNextChangeNotification Lib "kernel32" (ByVal hChangeHandle As Long) As Long
' ===== ファイル名に関連付けられている実行可能ファイルの名前とハンドルを取得する関数の宣言 =====
Public Declare Function FindExecutable Lib "shell32.dll" Alias "FindExecutableA" (ByVal lpFile As String, ByVal lpDirectory As String, ByVal lpResult As String) As Long
' ===== 関連付けられている実行可能ファイルによりファイルをオープンまたは印刷する関数の宣言 =====
Public Declare Function ShellExecute Lib "SHELL32" Alias "ShellExecuteA" (ByVal hWnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long
' ===== シェルの最近使ったファイルのリストにファイル名を追加する関数の宣言 =====
Public Declare Sub SHAddToRecentDocs Lib "SHELL32" (ByVal uFlags As Long, pv As Any)
' ===== 特殊フォルダの位置を取得する関数の宣言 =====
Public Declare Function SHGetSpecialFolderLocation Lib "SHELL32" (ByVal hWndOwner As Long, ByVal nFolder As Long, ppidl As Long) As Long
' ===== 項目識別子リストをファイルシステムパスに変換する関数の宣言 =====
Public Declare Function SHGetPathFromIDList Lib "SHELL32" Alias "SHGetPathFromIDListA" (ByVal pidl As Long, ByVal pszPath As String) As Long
' ===== モジュールの実行ファイルのフルパスを取得するAPI =====
Public Declare Function GetModuleFileName Lib "kernel32" Alias "GetModuleFileNameA" (ByVal hModule As Long, ByVal lpFileName As String, ByVal nSize As Long) As Long
' ===== ｷｰﾎﾞｰﾄﾞﾀｲﾌﾟを判別するAPI =====
Public Declare Function GetKeyboardType Lib "user32" (ByVal nTypeFlag As Long) As Long
' ===== ｷｰﾏｯﾌﾟを取得するためのAPI =====
Public Declare Function GetKeyboardState Lib "user32" (pbKeyState As Byte) As Long
' ===== ｷｰﾏｯﾌﾟを設定するためのAPI =====
Public Declare Function SetKeyboardState Lib "user32" (lppbKeyState As Byte) As Long
'===== ｷｰCodeを入力するためのAPI =====
Public Declare Sub keybd_event Lib "user32" (ByVal bVk As Byte, ByVal bScan As Byte, ByVal dwFlags As Long, ByVal dwExtraInfo As Long)
'===== System Colorに対応するRGB値を取得するためのAPI =====
Public Declare Function GetSysColor Lib "user32" (ByVal nIndex As Long) As Long
'===== 3Dオブジェクトを構成する境界線の描画を行うAPI =====
Public Declare Function DrawEdge Lib "user32" (ByVal hDC As Long, qrc As RECT, ByVal edge As Long, ByVal grfFlags As Long) As Long
'===== システムパラメータの取得を行うAPI =====
Public Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Public Declare Function MapVirtualKey& Lib "user32" Alias "MapVirtualKeyA" (ByVal wCode As Long, ByVal wMapType As Long)

' ///// WindowCommonModule /////
Public Declare Function SetWindowPos Lib "user32" (ByVal hWnd As Long, ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Public Declare Function IsIconic Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function IsZoomed Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Long) As Long
Public Declare Function PostMessage Lib "user32" Alias "PostMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Public Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As Long, ByRef lpdwProcessId As Long) As Long
Public Declare Function GetWindow Lib "user32" (ByVal hWnd As Long, ByVal wCmd As Long) As Long
Public Declare Function GetDesktopWindow Lib "user32" () As Long
Public Declare Function ShowWindow Lib "user32" (ByVal hWnd As Long, ByVal nCmdShow As Long) As Long
Public Declare Function GetWindowText Lib "user32" Alias "GetWindowTextA" (ByVal hWnd As Long, ByVal lpString As String, ByVal cch As Long) As Long
Public Declare Function FlashWindow Lib "user32" (ByVal hWnd As Long, ByVal bInvert As Long) As Long
' ===== ウィンドウの表示状態を 判定する関数の宣言 =====
Public Declare Function GetWindowPlacement Lib "user32" (ByVal hWnd As Long, lpwndpl As WINDOWPLACEMENT) As Long
' --- Ins. 2006-07-07 K.Nishino ---
' ===== ウィンドウの表示状態を 設定する関数の宣言 =====
Public Declare Function SetWindowPlacement Lib "user32" (ByVal hWnd As Long, lpwndpl As WINDOWPLACEMENT) As Long
' ---
' ===== ウィンドウへの入力が可能かどうかを判断する関数の宣言 =====
Public Declare Function IsWindowEnabled Lib "user32" (ByVal hWnd As Long) As Long
' ===== ウィンドウへの入力可能不能を設定する関数の宣言 =====
Public Declare Function EnableWindow Lib "user32" (ByVal hWnd As Long, ByVal fEnable As Long) As Long
' ===== クラス名とウィンドウ名が指定された文字列と一致するウィンドウのハンドルを取得する関数の宣言 =====
Public Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
' ===== ウィンドウのクラス名を取得する関数の宣言 =====
Public Declare Function GetClassName Lib "user32" Alias "GetClassNameA" (ByVal hWnd As Long, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
' ===== 指定されたウィンドウを生成したスレッドをフォアグラウンドにする
Public Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As Long) As Long
' 一時的にWINDOWを手前に表示させる
Public Declare Function BringWindowToTop Lib "user32" (ByVal hWnd As Long) As Long

' ===== Menu =====
Public Declare Function GetMenu Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function HiliteMenuItem Lib "user32" (ByVal hWnd As Long, ByVal hMenu As Long, ByVal wIDHiliteItem As Long, ByVal wHilite As Long) As Long
Public Declare Function GetSubMenu Lib "user32" (ByVal hMenu As Long, ByVal nPos As Long) As Long
Public Declare Function SetMenuDefaultItem Lib "user32" (ByVal hMenu As Long, ByVal uItem As Long, ByVal fByPos As Long) As Long
' ///// NetworkCommonModule /////
' ===== ネットワークドライブの接続ダイアログを表示するAPI関数 =====
Public Declare Function WNetConnectionDialog Lib "mpr.dll" (ByVal hWnd As Long, ByVal dwType As Long) As Long
' ===== ネットワークドライブの切断ダイアログを表示するAPI関数 =====
Public Declare Function WNetDisconnectDialog Lib "mpr.dll" (ByVal hWnd As Long, ByVal dwType As Long) As Long
' ===== ネットワークドライブを接続するAPI関数 =====
Public Declare Function WNetAddConnection2 Lib "mpr.dll" Alias "WNetAddConnection2A" (lpNetResource As NETRESOURCE, ByVal lpPassword As String, ByVal lpUserName As String, ByVal dwFlags As Long) As Long
' ===== ネットワークドライブを切断するAPI関数 =====
Public Declare Function WNetCancelConnection2 Lib "mpr.dll" Alias "WNetCancelConnection2A" (ByVal lpName As String, ByVal dwFlags As Long, ByVal fForce As Long) As Long

Public Declare Function FileTimeToLocalFileTime Lib "kernel32" _
                                (lpFileTime As Currency, _
                                 lpLocalFileTime As Currency) As Long

Public Const conDayZeroBios        As Double = 109205#
Public Const conMillisecondPerDay  As Double = 10000000# * 60# * 60# * 24# / 10000#
Declare Function SetParent Lib "user32" (ByVal hWndChild As Long, ByVal hWndNewParent As Long) As Long
Declare Function GetParent Lib "user32" (ByVal hWnd As Long) As Long

Declare Function GetClientRect Lib "user32.dll" (ByVal hWnd As Long, rRect As RECT) As Long
                      
Public Const WM_WINDOWPOSCHANGED As Long = &H47
Public Const WS_EX_TOOLWINDOW = &H80
Public Const WS_CAPTION = &HC00000

Public Type AppBarData_Type
    lngcbSize As Long
    lnghWnd As Long
    lnguCallbackMessage As Long
    lnguEdge As Long
    rect_Area As RECT
    onglParam As Long
End Type

Public Declare Function SHAppBarMessage Lib "shell32.dll" _
   (ByVal dwMessage As Long, pData As AppBarData_Type) As Long

Public Const ABM_NEW = &H0
Public Const ABM_REMOVE = &H1
Public Const ABM_QUERYPOS = &H2
Public Const ABM_SETPOS = &H3
Public Const ABM_ACTIVATE = &H6

Declare Function Polygon Lib "GDI32" ( _
    ByVal hDC As Long, _
    ByRef Points() As POINTAPI, _
    ByVal PointNum As Long) As Long

Declare Function GetExitCodeProcess Lib "kernel32" ( _
    ByVal hProcess As Long, lpExitCode As Long) As Long

' コンボボックス表示行数変更用
Public Const SWP_NOMOVE = &H2
Public Const CB_GETITEMHEIGHT = &H154

Public Type WSADATA
    wVersion        As Integer
    wHighVersion    As Integer
    szDescription   As String * 257
    szSystemStatus  As String * 129
    iMaxSockets     As Integer
    iMaxUdpDg       As Integer
    lpVendorInfo    As Long
End Type

Public Type hostent
    h_name      As Long
    h_aliases   As Long
    h_addrtype  As Integer
    h_length    As Integer
    h_addr_list As Long
End Type

Public Declare Sub vbMemMove1 Lib "kernel32" Alias "RtlMoveMemory" (dst As Any, ByVal src As Long, ByVal num As Long)
Public Declare Sub vbMemMove2 Lib "kernel32" Alias "RtlMoveMemory" (dst As Long, ByVal src As Long, ByVal num As Long)

Public Declare Function gethostname Lib "wsock32.dll" (ByVal Name As String, ByVal namelen As Long) As Long
Public Declare Function gethostbyname Lib "wsock32.dll" (ByVal Name As String) As Long
Public Declare Function WSAStartup Lib "wsock32.dll" (ByVal wVersionRequested As Integer, lpWSAData As Any) As Long
Public Declare Function WSACleanup Lib "wsock32.dll" () As Long
Public Declare Function WSAGetLastError Lib "wsock32.dll" () As Integer

Public Type SYSTEMTIME
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type

Public Declare Sub GetLocalTime Lib "kernel32" (lpSystemTime As SYSTEMTIME)

Public Type TIME_ZONE_INFORMATION
    Bias                    As Long
    StandardName(1 To 63)   As Byte
    StandardDate            As SYSTEMTIME
    StandardBias            As Long
    DaylightName(1 To 63)   As Byte
    DaylightDate            As SYSTEMTIME
    DaylightBias            As Long
End Type

' ===== タイムゾーン情報を取得するAPI =====
Public Declare Function API_GetTimeZoneInformation Lib "kernel32" Alias "GetTimeZoneInformation" (lpTimeZoneInformation As TIME_ZONE_INFORMATION) As Long
' ===== タイムゾーン情報を設定するAPI =====
Public Declare Function API_SetTimeZoneInformation Lib "kernel32" Alias "SetTimeZoneInformation" (lpTimeZoneInformation As TIME_ZONE_INFORMATION) As Long
