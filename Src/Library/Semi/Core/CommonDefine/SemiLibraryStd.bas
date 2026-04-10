Attribute VB_Name = "modSemiLibraryStd"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：SEMIﾗｲﾌﾞﾗﾘ標準定義ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：SemiLibraryStd.bas
' ﾌｧｲﾙの説明：SEMIﾗｲﾌﾞﾗﾘﾓｼﾞｭｰﾙ群で使用する標準定義を実施する
'
'                       FirstRev.   2009/02/02 By T.Tometsuka. 設計
'                       Rev 00      2009/02/25 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/02/26 By T.TOmetsuka. HSMS設定ｴﾝﾄﾘに起動時と切断時の挙動設定追加
'                       Rev 02      2009/03/11 By T.Tometsuka. 設定ﾃﾞｰﾀの内部記憶機能を追加
'                       Rev 03      2009/03/23 By T.Tometsuka. 設定ﾃﾞｰﾀの構成を変更
'                       Rev 04      2009/03/30 By T.Tometsuka. 設定ﾃﾞｰﾀの構成を追加
'
' ===========================================================================
'
' +--------------------------------------------------------------------+
' |                                                                    |
' | このソフトウェアの著作権は、セファテクノロジー株式会社にあります。 |
' | セファテクノロジー株式会社の書面による許諾を受けることなく、       |
' | 複写・転載・転用すること、複製する事、及び配布する事は禁止します。 |
' | このソフトウェアに搭載された機能・情報の使用による第三者の         |
' | 特許権・実用新案権・意匠権・著作権の侵害について、                 |
' | 弊社はその責任を負いません。                                       |
' | このソフトウェアに搭載された機能・内容は、特に理由を定める事や 、  |
' | 予告する事なく将来変更する場合があります。                         |
' |                                                                    |
' +--------------------------------------------------------------------+
'
Option Explicit


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  ｼｽﾃﾑ共通定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Const DEF_SEMILIB_ERRCODE_BASE       As Long = 1000                  ' ｴﾗｰｺｰﾄﾞのﾍﾞｰｽ
Public Const DEF_SEMILIB_SFD_FILEEXT        As String = ".sfd"              ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ定義ﾌｧｲﾙの拡張子
Public Const DEF_SEMILIB_SEQ_FILEEXT        As String = ".seq"              ' ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ定義ﾌｧｲﾙの拡張子
Public Const DEF_SEMILIB_TDF_FILEEXT        As String = ".tdf"              ' ｾｯｼｮﾝ定義ﾌｧｲﾙの拡張子
Public Const DEF_SEMILIB_HIST_FILE_PREFIX   As String = "LOG_*.dat"         ' 会話ﾛｸﾞﾌｧｲﾙ名のﾌﾟﾘﾌｨｯｸｽ
Public Const DEF_SEMILIB_HIST_FILE_DELIMIT  As String = "|"                 ' 会話ﾛｸﾞﾚｺｰﾄﾞのﾃﾞﾘﾐﾀ記号

Public Const DEF_SEMILIB_DISPATCH_S09F01    As String = "Seq_DispatchS9F1"  ' S9F1 送出ｼｰｹﾝｽの固定名
Public Const DEF_SEMILIB_DISPATCH_S09F03    As String = "Seq_DispatchS9F3"  ' S9F3 送出ｼｰｹﾝｽの固定名
Public Const DEF_SEMILIB_DISPATCH_S09F05    As String = "Seq_DispatchS9F5"  ' S9F5 送出ｼｰｹﾝｽの固定名
Public Const DEF_SEMILIB_DISPATCH_S09F07    As String = "Seq_DispatchS9F7"  ' S9F7 送出ｼｰｹﾝｽの固定名
Public Const DEF_SEMILIB_DISPATCH_S09F09    As String = "Seq_DispatchS9F9"  ' S9F9 送出ｼｰｹﾝｽの固定名
Public Const DEF_SEMILIB_DISPATCH_S09F11    As String = "Seq_DispatchS9F11" ' S9F11 送出ｼｰｹﾝｽの固定名
Public Const DEF_SEMILIB_DISPATCH_S09F13    As String = "Seq_DispatchS9F13" ' S9F13 送出ｼｰｹﾝｽの固定名
Public Const DEF_SEMILIB_ITEM_MHEAD         As String = "MHEAD"             ' S9ｼﾘｰｽﾞ(F9除く)のMHEADｱｲﾃﾑの規定名
Public Const DEF_SEMILIB_ITEM_SHEAD         As String = "SHEAD"             ' S9F9のSHEADｱｲﾃﾑの規定名


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ｼｽﾃﾑ共通構造体宣言
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

Public Type T_SEMI_LogConfig                ' ﾛｸﾞ設定構造体(ﾃﾞﾊﾞｯｸﾞ用途)
    blnSw           As Boolean              '  記録ON/OFF  False:OFF True:ON
    strRoot         As String               '  履歴ﾙｰﾄ
    intSize         As Integer              '  許容ｻｲｽﾞGB  0～1024  0:無制限(空き容量制限に依存)
    intHis          As Integer              '  履歴日数  0～365  0:無制限(空き容量制限に依存)
End Type
    
Public Type T_SEMI_SecsConfig               ' SECS型 設定構造体
    intComPort      As Integer              '  ﾎﾟｰﾄ番号 1～25
    intBps          As Integer              '  ﾎﾞｰﾚｰﾄ値（SECS-I規格 300,1200,2400,4800,9600,19200、但し19200はｵﾌﾟｼｮﾝである)
    intCBit         As Integer              '  ｷｬﾗｸﾀﾋﾞｯﾄ長（SECS-I規格では既定で8）7/8
    intSBit         As Integer              '  ｽﾄｯﾌﾟﾋﾞｯﾄ長（SECS-I規格では既定で1）1/2
    intPBit         As Integer              '  ﾊﾟﾘﾃｨﾀｲﾌﾟ（SECS-I規格では既定でﾊﾟﾘﾃｨ無）0:無 1:奇 2:偶
    blnSlave        As Boolean              '  Master/Slave  False:Master True:Slave
    blnHost         As Boolean              '  Eq/Host  False:Eq True:Host
    lngTimerT1      As Long                 '  T1値  100～10000ms (一般的には500ms)
    lngTimerT2      As Long                 '  T2値  200～25000ms (一般的には10000ms)
    lngTimerT4      As Long                 '  T4値  1000～120000ms (一般的には45000ms)
    intRetryCount   As Integer              '  再試行回数 0～31 (一般的には3)
End Type

Public Type T_SEMI_HsmsConfig               ' HSMS型 設定構造体
    blnPassiveMode  As Boolean              '  Active/Passive  False:Active端末 True:Passive端末
    strLocalIp      As String               '  ﾛｰｶﾙIPｱﾄﾞﾚｽ設定  127.0.0.1等 (Passive時は必ず指定、Active時は無指定で自動解決)
    lngLocalPort    As Long                 '  ﾛｰｶﾙIPﾎﾟｰﾄ設定 0～65535 (Passive時は必ず指定、Active時は無指定で自動解決)
    strRemoteIP     As String               '  ﾘﾓｰﾄIPｱﾄﾞﾚｽ設定 (Active時は必ず設定、Passive時は無指定で自動解決)
    lngRemotePort   As Long                 '  ﾘﾓｰﾄIPﾎﾟｰﾄ設定 (Active時は必ず設定、Passive時は無指定で自動解決)
    intInitType     As Integer              '  起動時挙動設定  0:待機 1:接続まで 2:ｾﾚｸﾄまで (SEMI定義なし、1と2は完了するまで繰り返し自動実施)
    intBreakeType   As Integer              '  切断時挙動設定  0:待機 1:接続まで 2:ｾﾚｸﾄまで (SEMI定義なし、1と2は回復完了するまで繰り返し自動実施)
    lngTimerTcp     As Long                 '  TCP接続待ちﾀｲﾏｰ 0～240000ms (SEMI規格にないもの、0:無限待ち)
    lngTimerT5      As Long                 '  T5値  1000～240000ms (一般的には10000ms)
    lngTimerT6      As Long                 '  T6値  1000～240000ms (一般的には5000ms)
    lngTimerT7      As Long                 '  T7値  1000～240000ms (一般的には10000ms)
    lngTimerT8      As Long                 '  T8値  1000～120000ms (一般的には5000ms)
    lngTimerLink    As Long                 '  ﾘﾝｸ値 0～86400000ms (SEMI規格に定義なし、0:自発的にﾘﾝｸ確認はしない)
End Type

Public Type T_SEMI_SessionConfigType        ' ｾｯｼｮﾝ設定構造体
    blnType         As Boolean              '  ﾒﾃﾞｨｱﾀｲﾌﾟ False:SECS True:HSMS
    lngCycle        As Long                 '  処理ｸﾛｯｸ 1～1000ms (50ms程度が適当)
    strName         As String               '  端末名称
    strMDLN         As String               '  端末ﾓﾃﾞﾙ名
    strSOFTREV      As String               '  端末ｿﾌﾄﾚﾋﾞｼﾞｮﾝ
    intSessionID    As Integer              '  ﾃﾞﾊﾞｲｽID/ｾｯｼｮﾝID  0x0000～0x7FFF
    lngTimerT3      As Long                 '  T3値  1000～120000ms (一般的には45000ms)
    lngTimerSeq     As Long                 '  会話間ﾀｲﾏｰ 0:OFF ～ 86400000ms (T9と呼ばれるSEMI規格にないもの)
    intOpenTr       As Integer              '  同時送信ｵｰﾌﾟﾝ可能なﾄﾗﾝｻﾞｸｼｮﾝ数制限 0～32767  0:無制限 (受信は標準で制限を設けてない)
    blnSdInterLv    As Boolean              '  送信ｲﾝﾀｰﾘｰﾌﾞ使用許可  False:許可 True:禁止 (受信は標準で対応している)
    
    blnHistorySw    As Boolean              '  履歴ON/OFF
    strHistoryRoot  As String               '  履歴記録ﾙｰﾄ
    intHistoryDay   As Integer              '  履歴記憶日数
    
    typSecsSet      As T_SEMI_SecsConfig    '  SECS型 設定
    typHsmsSet      As T_SEMI_HsmsConfig    '  HSMS型 設定
    typDllLog       As T_SEMI_LogConfig     '  DLLﾛｸﾞ設定 (ﾃﾞﾊﾞｯｸﾞ用途、設定画面による変更不要)
    typBinLog       As T_SEMI_LogConfig     '  ﾊﾞｲﾅﾘﾛｸﾞ設定 (ﾃﾞﾊﾞｯｸﾞ用途、設定画面による変更不要)
    typTxtLog       As T_SEMI_LogConfig     '  ﾃｷｽﾄﾛｸﾞ設定 (ﾃﾞﾊﾞｯｸﾞ用途、設定画面による変更不要)
End Type

Public Type T_SEMI_StateControlSetType      ' 接続制御設定構造体
    lngBootOnLine       As Long             '  起動時接続 0:Equipment Off-Line 1:Attempt On-Line 2:Host Off-Line 3: On-Line
    lngTimeFormat       As Long             ' Time Format
    blnBootModeRemote   As Boolean          '  起動時接続の場合の制御ﾓｰﾄﾞ True:ﾘﾓｰﾄ False:ﾛｰｶﾙ
    lngEstablishWdt     As Long             '  s1f13/14 試行間隔 (ﾐﾘ秒 0:試行なし n:試行間隔)
    lngEstablishCount   As Long             '  s1f13/14 試行回数 (0:制限なし n:試行上限)
    lngErrOperate       As Long              '  Err後の挙動 0:Equipment Off-Line 1:Host Off-Line
End Type


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ｼｽﾃﾑ共通列挙体宣言
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

Public Enum E_SEMI_SessionConfigError   ' ｾｯｼｮﾝｺﾝﾌｨｷﾞｭﾚｰｼｮﾝｴﾗｰ理由列挙体
' (1以上の値はVBの物理ｴﾗｰ検出に使用する為、設定禁止)

    ' 共通系
    escs_bSuccess = 0                   '  良好
    escs_bCycle = -11                   '  処理ｸﾛｯｸ
    escs_bName = -12                    '  端末名称
    escs_bSessionID = -13               '  ﾃﾞﾊﾞｲｽID/ｾｯｼｮﾝID
    escs_bTimerT3 = -14                 '  T3値
    escs_bTimerSeq = -15                '  会話間ﾀｲﾏｰ
    escs_bOpenTransaction = -16         '  同時ｵｰﾌﾟﾝ可能なﾄﾗﾝｻﾞｸｼｮﾝ数制限
    escs_bHisRoot = -17                 '  履歴ﾙｰﾄ設定
    escs_bHisLimit = -18                '  履歴日数
    
    ' SECS系
    escs_sComPort = -21                 '  ﾎﾟｰﾄ番号
    escs_sBps = -22                     '  ﾎﾞｰﾚｰﾄ値
    escs_sCBit = -23                    '  ｷｬﾗｸﾀﾋﾞｯﾄ長
    escs_sSBit = -24                    '  ｽﾄｯﾌﾟﾋﾞｯﾄ長
    escs_sPBit = -25                    '  ﾊﾟﾘﾃｨﾀｲﾌﾟ
    escs_sTimerT1 = -26                 '  T1値
    escs_sTimerT2 = -27                 '  T2値
    escs_sTimerT4 = -28                 '  T4値
    escs_sRetryCount = -29              '  再試行回数
    
    ' HSMS系
    escs_hLocalIP = -41                 '  ﾛｰｶﾙIPｱﾄﾞﾚｽ設定
    escs_hLocalPort = -42               '  ﾛｰｶﾙIPﾎﾟｰﾄ設定
    escs_hRemoteIP = -43                '  ﾘﾓｰﾄIPｱﾄﾞﾚｽ設定
    escs_hRemotePort = -44              '  ﾘﾓｰﾄIPﾎﾟｰﾄ設定
    escs_hTimerTcp = -45                '  TCP接続待ちﾀｲﾏｰ
    escs_hTimerT5 = -46                 '  T5値
    escs_hTimerT6 = -47                 '  T6値
    escs_hTimerT7 = -48                 '  T7値
    escs_hTimerT8 = -49                 '  T8値
    escs_hTimerLink = -50               '  ﾘﾝｸ値
    escs_hInitType = -51                '  起動時挙動設定
    escs_hBrakeType = -52               '  切断時挙動設定
    escs_hItemInsufficient = -53        '  Active/Passiveで必須項目が不足
    
    ' その他系
    escs_oOther = -61                   '  その他の判定
    escs_oArgErr = -62                  '  引数指定
    escs_oItemInsufficient = -62        '  必須項目不足
    escs_oItemInternal = -63            '  項目設定の内部ｴﾗｰ (Const記述ﾐｽ以外では通常起こらない)
    escs_oFileRead = -64                '  ﾌｧｲﾙ読み取りｴﾗｰ
    escs_oFileStruct = -65              '  ﾌｧｲﾙ構造ｴﾗｰ
    escs_oFileWrite = -66               '  ﾌｧｲﾙ書き込みｴﾗｰ
    
    ' DLLﾛｸﾞ系
    escs_dlRoot = -71                   '  履歴ﾙｰﾄ
    escs_dlSize = -72                   '  許容ｻｲｽﾞGB
    escs_dlHis = -73                    '  履歴日数
    
    ' Binﾛｸﾞ系
    escs_blRoot = -81                   '  履歴ﾙｰﾄ
    escs_blSize = -82                   '  許容ｻｲｽﾞGB
    escs_blHis = -83                    '  履歴日数
    
    ' ﾃｷｽﾄﾛｸﾞ系
    escs_tlRoot = -91                   '  履歴ﾙｰﾄ
    escs_tlSize = -92                   '  許容ｻｲｽﾞGB
    escs_tlHis = -93                    '  履歴日数
    
End Enum


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 設定ﾌｧｲﾙ抽出ｴﾝﾄﾘ定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' 共通定義系 (ｱﾙﾌｧﾍﾞｯﾄは全て大文字で記述する事)
Private Const MDEF_STR_REMARK       As String = ";"                 ' ｺﾒﾝﾄ記号
Private Const MDEF_STR_DELIMITER1   As String = """"                ' 括り記号1
Private Const MDEF_STR_DELIMITER2   As String = "'"                 ' 括り記号1
Private Const MDEF_STR_SEC_SESSION  As String = "SESSION"           ' ｾｯｼｮﾝﾀｲﾌﾟ定義ｾｸｼｮﾝ
Private Const MDEF_STR_ENT_TYPE     As String = "TYPE"              ' ｾｯｼｮﾝ定義ﾀｲﾌﾟｴﾝﾄﾘ
Private Const MDEF_STR_ENT_CYCLE    As String = "CYCLE"             ' ｸﾛｯｸ設定値
Private Const MDEF_STR_ENT_NAME     As String = "NAME"              ' ｾｯｼｮﾝ定義名ｴﾝﾄﾘ

Private Const MDEF_STR_ENT_MDLN     As String = "EqMDLN"              ' MDLN定義名ｴﾝﾄﾘ   ''''Private Const MDEF_STR_ENT_MDLN     As String = "MDLN"              ' MDLN定義名ｴﾝﾄﾘ

Private Const MDEF_STR_ENT_SOFTREV  As String = "EqSOFTREV"           ' SOFTREV定義名ｴﾝﾄﾘ

Private Const MDEF_STR_ENT_DEVID    As String = "SESSIONID"         ' Session/Device ID値
Private Const MDEF_STR_ENT_T3       As String = "T3"                ' T3値
Private Const MDEF_STR_ENT_T9       As String = "T9"                ' 会話間ﾀｲﾏｰ値
Private Const MDEF_STR_ENT_OPENTR   As String = "OPENTRANSACTION"   ' 同時ｵｰﾌﾟﾝ可能なﾄﾗﾝｻﾞｸｼｮﾝ数
Private Const MDEF_STR_ENT_SINTERLV As String = "SDINTERLEAVE"      ' 送信ｲﾝﾀｰﾘｰﾌﾞ許可
Private Const MDEF_STR_ENT_HISSW    As String = "HISTORYSW"         ' 履歴SW
Private Const MDEF_STR_ENT_HISROOT  As String = "HISTORYPATH"       ' 履歴ﾙｰﾄ
Private Const MDEF_STR_ENT_HISLIMIT As String = "HISTORYDAY"        ' 履歴日数
Private Const MDEF_STR_ENT_DLOGSW   As String = "DLOGENABLE"        ' DLLﾛｸﾞ記録ON/OFF  (ﾃﾞﾊﾞｯｸﾞ用途の記録設定)
Private Const MDEF_STR_ENT_DLOGPATH As String = "DLOGPATH"          ' DLLﾛｸﾞ記録ﾙｰﾄﾊﾟｽ  (          〃         )
Private Const MDEF_STR_ENT_DLOGSIZE As String = "DLOGSIZE"          ' DLLﾛｸﾞ許容ｻｲｽﾞGB  (          〃         )
Private Const MDEF_STR_ENT_DLOGHIS  As String = "DLOGHIS"           ' DLLﾛｸﾞ履歴日数    (          〃         )
Private Const MDEF_STR_ENT_BLOGSW   As String = "BLOGENABLE"        ' Binﾛｸﾞ記録ON/OFF  (          〃         )
Private Const MDEF_STR_ENT_BLOGPATH As String = "BLOGPATH"          ' Binﾛｸﾞ記録ﾙｰﾄﾊﾟｽ  (          〃         )
Private Const MDEF_STR_ENT_BLOGSIZE As String = "BLOGSIZE"          ' Binﾛｸﾞ許容ｻｲｽﾞGB  (          〃         )
Private Const MDEF_STR_ENT_BLOGHIS  As String = "BLOGHIS"           ' Binﾛｸﾞ履歴日数    (          〃         )
Private Const MDEF_STR_ENT_TLOGSW   As String = "TLOGENABLE"        ' Textﾛｸﾞ記録ON/OFF (          〃         )
Private Const MDEF_STR_ENT_TLOGPATH As String = "TLOGPATH"          ' Textﾛｸﾞ記録ﾙｰﾄﾊﾟｽ (          〃         )
Private Const MDEF_STR_ENT_TLOGSIZE As String = "TLOGSIZE"          ' Textﾛｸﾞ許容ｻｲｽﾞGB (          〃         )
Private Const MDEF_STR_ENT_TLOGHIS  As String = "TLOGHIS"           ' Textﾛｸﾞ履歴日数   (          〃         )

' SECSﾀｲﾌﾟ属性定義系 (ｱﾙﾌｧﾍﾞｯﾄは全て大文字で記述する事)
Private Const MDEF_STR_ENT_COMPORT  As String = "SERIALPORT"        ' ﾎﾟｰﾄ番号
Private Const MDEF_STR_ENT_BPS      As String = "BPS"               ' ﾎﾞｰﾚｰﾄ値（SECS-I規格に定義なし）
Private Const MDEF_STR_ENT_CBIT     As String = "CHARBIT"           ' ｷｬﾗｸﾀﾋﾞｯﾄ長（SECS-I規格では8）
Private Const MDEF_STR_ENT_SBIT     As String = "STOPBIT"           ' ｽﾄｯﾌﾟﾋﾞｯﾄ長（SECS-I規格では1）
Private Const MDEF_STR_ENT_PBIT     As String = "PARITYBIT"         ' ﾊﾟﾘﾃｨﾀｲﾌﾟ（SECS-I規格ではﾊﾟﾘﾃｨ無）
Private Const MDEF_STR_ENT_MODE     As String = "MODE"              ' Master/Slave
Private Const MDEF_STR_ENT_TERM     As String = "DIRECTION"         ' Eq/Host
Private Const MDEF_STR_ENT_T1       As String = "T1"                ' T1値
Private Const MDEF_STR_ENT_T2       As String = "T2"                ' T2値
Private Const MDEF_STR_ENT_T4       As String = "T4"                ' T4値
Private Const MDEF_STR_ENT_RTY      As String = "RTY"               ' 再試行回数

' HSMSﾀｲﾌﾟ属性定義系 (ｱﾙﾌｧﾍﾞｯﾄは全て大文字で記述する事)
Private Const MDEF_STR_ENT_CMODE    As String = "CONNECT"           ' Active/Passive
Private Const MDEF_STR_ENT_LIP      As String = "LOCALIP"           ' ﾛｰｶﾙIP設定
Private Const MDEF_STR_ENT_RIP      As String = "REMOTEIP"          ' ﾘﾓｰﾄIP設定
Private Const MDEF_STR_ENT_ITYPE    As String = "INIT"              ' 起動時挙動設定
Private Const MDEF_STR_ENT_BTYPE    As String = "BRAKE"             ' 切断時挙動設定
Private Const MDEF_STR_ENT_TCP      As String = "TCP"               ' TCP接続待ちﾀｲﾏｰ
Private Const MDEF_STR_ENT_T5       As String = "T5"                ' T5値
Private Const MDEF_STR_ENT_T6       As String = "T6"                ' T6値
Private Const MDEF_STR_ENT_T7       As String = "T7"                ' T7値
Private Const MDEF_STR_ENT_T8       As String = "T8"                ' T8値
Private Const MDEF_STR_ENT_TLK      As String = "TLK"               ' ﾘﾝｸ値


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mlngHmiOperate              As Long                         ' ﾒｯｾｰｼﾞDLL管理変数
Private mtypConfig                  As T_SEMI_SessionConfigType     ' ｺﾝﾌｨｷﾞｭﾚｰｼｮﾝ内部記憶 (複回線の場合、本数分だけ用意しても良い)
Private mtypState                   As T_SEMI_StateControlSetType   ' 状態制御設定
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SEMILIB_ConfigMemGet
' 機  能：設定構造体ﾃﾞｰﾀを記憶ﾒﾓﾘから読み込む
' 引  数：T_SEMI_SessionConfigType : 設定ﾃﾞｰﾀ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SEMILIB_ConfigMemGet(ByRef typSet As T_SEMI_SessionConfigType)
    typSet = mtypConfig
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SEMILIB_ConfigMemPut
' 機  能：設定構造体ﾃﾞｰﾀを記憶ﾒﾓﾘに書き込む
' 引  数：T_SEMI_SessionConfigType : 設定ﾃﾞｰﾀ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SEMILIB_ConfigMemPut(ByRef typSet As T_SEMI_SessionConfigType)
    mtypConfig = typSet
End Sub


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SEMILIB_DllSystemStart
' 機  能：ﾒｯｾｰｼﾞDLLの起動
' 戻り値：Long : 実行結果 0:正常 n:ｴﾗｰ
' 備  考：何度呼び出してもOK
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SEMILIB_DllSystemStart() As Long

    Dim lngAns  As Long
    Dim lngRet  As Long
    Dim lngErr  As Long
    
    
    If mlngHmiOperate = 0 Then
    
        ' ﾒｯｾｰｼﾞDLLを起動します。
        Call Err.Clear
        On Error Resume Next
        lngAns = HmiMessageLibraryStart
        lngErr = Err.Number
        On Error GoTo 0

        If lngErr <> 0 Then
            'Call zsubLog("Message DLL startup error: " & Error(lngErr), True)
            lngRet = lngErr
            GoTo ExitFunc
        End If
        
        If lngAns <> DEF_HMI_RESULT_SUCCESS Then
            'Call zsubLog("Message DLL can not be started: " & pfunCnvHsmsMessageResult(lngAns), True)
            lngRet = lngAns
            GoTo ExitFunc
        End If
        
    Else
        If mlngHmiOperate < &H7FFFFFFF Then
            mlngHmiOperate = mlngHmiOperate + 1
        Else
            'Call zsubLog("Message DLL activation count too high: ", True)
            lngRet = -1
        End If
    End If
    
    lngRet = 0
    
ExitFunc:
    SEMILIB_DllSystemStart = lngRet
End Function
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SEMILIB_DllSystemStop
' 機  能：ﾒｯｾｰｼﾞDLLの停止
' 引  数：Boolean : 強制停止ｵﾌﾟｼｮﾝ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SEMILIB_DllSystemStop(Optional ByVal blnForceStop As Boolean = False)

    Dim lngAns  As Long
    
    
    If 0 < mlngHmiOperate Then
        mlngHmiOperate = mlngHmiOperate - 1
    End If
    
    If blnForceStop Or mlngHmiOperate = 0 Then
        lngAns = HmiMessageLibraryEnd
        If lngAns <> 0 Then
            'Call zsubLog("Message DLL stop error: " & Trim(CStr(lngAns)), True)
        End If
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SEMILIB_SessionConfigSave
' 機  能：ｾｯｼｮﾝ定義ﾌｧｲﾙの書込み
' 引  数：String                   : 定義ﾌｧｲﾙへのﾌﾙﾊﾟｽ
'         T_SEMI_SessionConfigType : 設定ﾃﾞｰﾀ構造体 (必ず初期化します)
' 戻り値：Long : 実行結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SEMILIB_SessionConfigSave(ByVal strFileName As String, ByRef typConfig As T_SEMI_SessionConfigType) As Long

    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim lngLp       As Long
    Dim lngLine     As Long
    Dim lngLen      As Long
    Dim strName     As String
    Dim strValue    As String
    Dim strRem      As String
    Dim strEnt      As String
    Dim strData     As String
    Dim pOpal       As New OpalClass
    Dim pSCOM       As New ScomClass
    Dim pLine       As New StringListClass
    Dim pFile       As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    
    ' 設定値のﾁｪｯｸ
    lngAns = SEMILIB_SessionConfigCheck(typConfig)
    If lngAns <> 0 Then
        lngRet = lngAns ' 設定値 不正
        GoTo ExitFunc
    End If
    
    
    ' ﾌｧｲﾙの存在ﾁｪｯｸ
    If Not pOpal.ExistFile(strFileName) Then
        ' ﾌｧｲﾙ生成
        lngAns = zfunCreateConfigFile(strFileName, typConfig)
        If lngAns <> 0 Then
            lngRet = CLng(E_SEMI_SessionConfigError.escs_oFileWrite)    ' 物理的書込みｴﾗｰ
            GoTo ExitFunc
        End If
        
        ' ﾌｧｲﾙが無の状態での保存処理は設定値で新規作成できた時点で完了
        lngRet = 0
        GoTo ExitFunc
    End If
    
        
    ' 既存のﾌｧｲﾙをﾛｰﾄﾞ
    If Not pFile.LoadFromFile(strFileName) Then
        lngRet = CLng(E_SEMI_SessionConfigError.escs_oFileWrite)    ' 物理的書込みｴﾗｰ
        GoTo ExitFunc
    End If
    
    
    ' 以下、ﾃﾞｰﾀ更新
    
    ' ｾｯｼｮﾝ定義ﾀｲﾌﾟｴﾝﾄﾘ
    strName = MDEF_STR_ENT_TYPE
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.blnType)) & "  ", lngLen, True, False)
    Else
        strValue = Trim(CStr(typConfig.blnType))
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2
    
    ' ｸﾛｯｸ設定値
    strName = MDEF_STR_ENT_CYCLE
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.lngCycle)) & " ", lngLen, True, False)
    Else
        strValue = Trim(CStr(typConfig.lngCycle))
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2

    ' ｾｯｼｮﾝ定義名ｴﾝﾄﾘ
    strName = MDEF_STR_ENT_NAME
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(typConfig.strName & " ", lngLen, True, False)
    Else
        strValue = typConfig.strName
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2
    
    ' MDLN定義ｴﾝﾄﾘ
    strName = MDEF_STR_ENT_MDLN
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(typConfig.strMDLN & " ", lngLen, True, False)
    Else
        strValue = typConfig.strMDLN
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2
    
    ' SOFTREV定義ｴﾝﾄﾘ
    strName = MDEF_STR_ENT_SOFTREV
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(typConfig.strSOFTREV & " ", lngLen, True, False)
    Else
        strValue = typConfig.strSOFTREV
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2
    
    ' Session/Device ID値
    strName = MDEF_STR_ENT_DEVID
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.intSessionID)) & " ", lngLen, True, False)
    Else
        strValue = Trim(CStr(typConfig.intSessionID))
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2

    ' T3値
    strName = MDEF_STR_ENT_T3
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.lngTimerT3)) & " ", lngLen, True, False)
    Else
        strValue = Trim(CStr(typConfig.lngTimerT3))
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2

    ' 会話間ﾀｲﾏｰ値
    strName = MDEF_STR_ENT_T9
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.lngTimerSeq)) & " ", lngLen, True, False)
    Else
        strValue = Trim(CStr(typConfig.lngTimerSeq))
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2

    ' 同時ｵｰﾌﾟﾝ可能なﾄﾗﾝｻﾞｸｼｮﾝ数
    strName = MDEF_STR_ENT_OPENTR
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.intOpenTr)) & " ", lngLen, True, False)
    Else
        strValue = Trim(CStr(typConfig.intOpenTr))
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2

    ' 送信ｲﾝﾀｰﾘｰﾌﾞ許可
    strName = MDEF_STR_ENT_SINTERLV
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.blnSdInterLv)) & " ", lngLen, True, False)
    Else
        strValue = Trim(CStr(typConfig.blnSdInterLv))
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2

    ' 履歴記録SW
    strName = MDEF_STR_ENT_HISSW
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.blnHistorySw)) & "  ", lngLen, True, False)
    Else
        strValue = Trim(CStr(typConfig.blnHistorySw))
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2
    
    ' 履歴記録ﾙｰﾄﾊﾟｽ
    strName = MDEF_STR_ENT_HISROOT
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(typConfig.strHistoryRoot) & " ", lngLen, True, False)
    Else
        strValue = Trim(typConfig.strHistoryRoot)
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2
    
    ' DLLﾛｸﾞ履歴日数
    strName = MDEF_STR_ENT_HISLIMIT
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.intHistoryDay)) & " ", lngLen, True, False)
    Else
        strValue = Trim(CStr(typConfig.intHistoryDay))
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2
    
    
    ' DLLﾛｸﾞ設定
    
    ' DLLﾛｸﾞ記録ON/OFF
    strName = MDEF_STR_ENT_DLOGSW
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typDllLog.blnSw)) & " ", lngLen, True, False)
    Else
        strValue = Trim(CStr(typConfig.typDllLog.blnSw))
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2
    
    ' DLLﾛｸﾞ記録ﾙｰﾄﾊﾟｽ
    strName = MDEF_STR_ENT_DLOGPATH
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(typConfig.typDllLog.strRoot) & " ", lngLen, True, False)
    Else
        strValue = Trim(typConfig.typDllLog.strRoot)
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2
    
    ' DLLﾛｸﾞ許容ｻｲｽﾞGB
    strName = MDEF_STR_ENT_DLOGSIZE
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typDllLog.intSize)) & " ", lngLen, True, False)
    Else
        strValue = Trim(CStr(typConfig.typDllLog.intSize))
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2
    
    ' DLLﾛｸﾞ履歴日数
    strName = MDEF_STR_ENT_DLOGHIS
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typDllLog.intHis)) & " ", lngLen, True, False)
    Else
        strValue = Trim(CStr(typConfig.typDllLog.intHis))
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2
    
    ' Binﾛｸﾞ設定
    
    ' Binﾛｸﾞ記録ON/OFF
    strName = MDEF_STR_ENT_BLOGSW
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typBinLog.blnSw)) & " ", lngLen, True, False)
    Else
        strValue = Trim(CStr(typConfig.typBinLog.blnSw))
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2
    
    ' Binﾛｸﾞ記録ﾙｰﾄﾊﾟｽ
    strName = MDEF_STR_ENT_BLOGPATH
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(typConfig.typBinLog.strRoot) & " ", lngLen, True, False)
    Else
        strValue = Trim(typConfig.typBinLog.strRoot)
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2
    
    ' Binﾛｸﾞ許容ｻｲｽﾞGB
    strName = MDEF_STR_ENT_BLOGSIZE
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typBinLog.intSize)) & " ", lngLen, True, False)
    Else
        strValue = Trim(CStr(typConfig.typBinLog.intSize))
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2
    
    ' Binﾛｸﾞ履歴日数
    strName = MDEF_STR_ENT_BLOGHIS
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typBinLog.intHis)) & " ", lngLen, True, False)
    Else
        strValue = Trim(CStr(typConfig.typBinLog.intHis))
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2
    
    
    ' Textﾛｸﾞ設定
    
    ' Textﾛｸﾞ記録ON/OFF
    strName = MDEF_STR_ENT_TLOGSW
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typTxtLog.blnSw)) & " ", lngLen, True, False)
    Else
        strValue = Trim(CStr(typConfig.typTxtLog.blnSw))
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2
    
    ' Textﾛｸﾞ記録ﾙｰﾄﾊﾟｽ
    strName = MDEF_STR_ENT_TLOGPATH
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(typConfig.typTxtLog.strRoot) & " ", lngLen, True, False)
    Else
        strValue = Trim(typConfig.typTxtLog.strRoot)
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2
    
    ' Textﾛｸﾞ許容ｻｲｽﾞGB
    strName = MDEF_STR_ENT_TLOGSIZE
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typTxtLog.intSize)) & " ", lngLen, True, False)
    Else
        strValue = Trim(CStr(typConfig.typTxtLog.intSize))
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2
    
    ' Textﾛｸﾞ履歴日数
    strName = MDEF_STR_ENT_TLOGHIS
    GoSub SEMILIB_SessionConfigSave_S1
    If 0 <= lngLine Then
        lngLen = Len(strValue)
        strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typTxtLog.intHis)) & " ", lngLen, True, False)
    Else
        strValue = Trim(CStr(typConfig.typTxtLog.intHis))
        strRem = ""
    End If
    GoSub SEMILIB_SessionConfigSave_S2
    
    
    ' ﾀｲﾌﾟ別設定
    If Not typConfig.blnType Then
        ' SECS系
        
        ' ﾎﾟｰﾄ番号
        strName = MDEF_STR_ENT_COMPORT
        GoSub SEMILIB_SessionConfigSave_S1
        If 0 <= lngLine Then
            lngLen = Len(strValue)
            strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typSecsSet.intComPort)) & " ", lngLen, True, False)
        Else
            strValue = Trim(CStr(typConfig.typSecsSet.intComPort))
            strRem = ""
        End If
        GoSub SEMILIB_SessionConfigSave_S2

        ' ﾎﾞｰﾚｰﾄ値（SECS-I規格に定義なし）
        strName = MDEF_STR_ENT_BPS
        GoSub SEMILIB_SessionConfigSave_S1
        If 0 <= lngLine Then
            lngLen = Len(strValue)
            strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typSecsSet.intBps)) & " ", lngLen, True, False)
        Else
            strValue = Trim(CStr(typConfig.typSecsSet.intBps))
            strRem = ""
        End If
        GoSub SEMILIB_SessionConfigSave_S2

        ' ｷｬﾗｸﾀﾋﾞｯﾄ長（SECS-I規格では8）
        strName = MDEF_STR_ENT_CBIT
        GoSub SEMILIB_SessionConfigSave_S1
        If 0 <= lngLine Then
            lngLen = Len(strValue)
            strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typSecsSet.intCBit)) & " ", lngLen, True, False)
        Else
            strValue = Trim(CStr(typConfig.typSecsSet.intCBit))
            strRem = ""
        End If
        GoSub SEMILIB_SessionConfigSave_S2

        ' ｽﾄｯﾌﾟﾋﾞｯﾄ長（SECS-I規格では1）
        strName = MDEF_STR_ENT_SBIT
        GoSub SEMILIB_SessionConfigSave_S1
        If 0 <= lngLine Then
            lngLen = Len(strValue)
            strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typSecsSet.intSBit)) & " ", lngLen, True, False)
        Else
            strValue = Trim(CStr(typConfig.typSecsSet.intSBit))
            strRem = ""
        End If
        GoSub SEMILIB_SessionConfigSave_S2

        ' ﾊﾟﾘﾃｨﾀｲﾌﾟ（SECS-I規格ではﾊﾟﾘﾃｨ無）
        strName = MDEF_STR_ENT_PBIT
        GoSub SEMILIB_SessionConfigSave_S1
        If 0 <= lngLine Then
            lngLen = Len(strValue)
            strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typSecsSet.intPBit)) & " ", lngLen, True, False)
        Else
            strValue = Trim(CStr(typConfig.typSecsSet.intPBit))
            strRem = ""
        End If
        GoSub SEMILIB_SessionConfigSave_S2

        ' Master/Slave
        strName = MDEF_STR_ENT_MODE
        GoSub SEMILIB_SessionConfigSave_S1
        If 0 <= lngLine Then
            lngLen = Len(strValue)
            strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typSecsSet.blnSlave)) & " ", lngLen, True, False)
        Else
            strValue = Trim(CStr(typConfig.typSecsSet.blnSlave))
            strRem = ""
        End If
        GoSub SEMILIB_SessionConfigSave_S2

        ' Eq/Host
        strName = MDEF_STR_ENT_TERM
        GoSub SEMILIB_SessionConfigSave_S1
        If 0 <= lngLine Then
            lngLen = Len(strValue)
            strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typSecsSet.blnHost)) & " ", lngLen, True, False)
        Else
            strValue = Trim(CStr(typConfig.typSecsSet.blnHost))
            strRem = ""
        End If
        GoSub SEMILIB_SessionConfigSave_S2

        ' T1値
        strName = MDEF_STR_ENT_T1
        GoSub SEMILIB_SessionConfigSave_S1
        If 0 <= lngLine Then
            lngLen = Len(strValue)
            strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typSecsSet.lngTimerT1)) & " ", lngLen, True, False)
        Else
            strValue = Trim(CStr(typConfig.typSecsSet.lngTimerT1))
            strRem = ""
        End If
        GoSub SEMILIB_SessionConfigSave_S2

        ' T2値
        strName = MDEF_STR_ENT_T2
        GoSub SEMILIB_SessionConfigSave_S1
        If 0 <= lngLine Then
            lngLen = Len(strValue)
            strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typSecsSet.lngTimerT2)) & " ", lngLen, True, False)
        Else
            strValue = Trim(CStr(typConfig.typSecsSet.lngTimerT2))
            strRem = ""
        End If
        GoSub SEMILIB_SessionConfigSave_S2

        ' T4値
        strName = MDEF_STR_ENT_T4
        GoSub SEMILIB_SessionConfigSave_S1
        If 0 <= lngLine Then
            lngLen = Len(strValue)
            strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typSecsSet.lngTimerT4)) & " ", lngLen, True, False)
        Else
            strValue = Trim(CStr(typConfig.typSecsSet.lngTimerT4))
            strRem = ""
        End If
        GoSub SEMILIB_SessionConfigSave_S2

        ' 再試行回数
        strName = MDEF_STR_ENT_RTY
        GoSub SEMILIB_SessionConfigSave_S1
        If 0 <= lngLine Then
            lngLen = Len(strValue)
            strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typSecsSet.intRetryCount)) & " ", lngLen, True, False)
        Else
            strValue = Trim(CStr(typConfig.typSecsSet.intRetryCount))
            strRem = ""
        End If
        GoSub SEMILIB_SessionConfigSave_S2

        
    Else
        ' HSMS系
        
        ' Active/Passive
        strName = MDEF_STR_ENT_CMODE
        GoSub SEMILIB_SessionConfigSave_S1
        If 0 <= lngLine Then
            lngLen = Len(strValue)
            strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typHsmsSet.blnPassiveMode)) & " ", lngLen, True, False)
        Else
            strValue = Trim(CStr(typConfig.typHsmsSet.blnPassiveMode))
            strRem = ""
        End If
        GoSub SEMILIB_SessionConfigSave_S2
        
        If Not typConfig.typHsmsSet.blnPassiveMode Then
            ' Activeﾓｰﾄﾞ
            
            ' ﾛｰｶﾙIP設定
            strName = MDEF_STR_ENT_LIP
            GoSub SEMILIB_SessionConfigSave_S1
            lngLen = Len(strValue)
            If typConfig.typHsmsSet.strLocalIp = "" Then
                ' ﾛｰｶﾙIP固定なし(普通、こちら)
                strName = "; " & MDEF_STR_ENT_LIP
                strValue = Space(lngLen)
            Else
                ' ﾛｰｶﾙIP固定あり(複数のLANﾎﾟｰﾄを持つ場合に直指定する時など)
                If 0 <= lngLine Then
                    strValue = pSCOM.SuperLeft(Trim(typConfig.typHsmsSet.strLocalIp) & ":" & Trim(CStr(typConfig.typHsmsSet.lngLocalPort)) & " ", lngLen, True, False)
                Else
                    strValue = Trim(typConfig.typHsmsSet.strLocalIp) & ":" & Trim(CStr(typConfig.typHsmsSet.lngLocalPort))
                    strRem = ""
                End If
                GoSub SEMILIB_SessionConfigSave_S2
            End If
            
            ' ﾘﾓｰﾄIP設定
            strName = MDEF_STR_ENT_RIP
            GoSub SEMILIB_SessionConfigSave_S1
            If 0 <= lngLine Then
                lngLen = Len(strValue)
                strValue = pSCOM.SuperLeft(Trim(typConfig.typHsmsSet.strRemoteIP) & ":" & Trim(CStr(typConfig.typHsmsSet.lngRemotePort)) & " ", lngLen, True, False)
            Else
                strValue = Trim(typConfig.typHsmsSet.strRemoteIP) & ":" & Trim(CStr(typConfig.typHsmsSet.lngRemotePort))
                strRem = ""
            End If
            GoSub SEMILIB_SessionConfigSave_S2
            
        Else
            ' Passiveﾓｰﾄﾞ
        
            ' ﾛｰｶﾙIP設定
            strName = MDEF_STR_ENT_LIP
            GoSub SEMILIB_SessionConfigSave_S1
            lngLen = Len(strValue)
            If typConfig.typHsmsSet.strLocalIp = "" Then
                ' ﾛｰｶﾙIP指定なし(あまり例は無いが、WinsockではIP自動解決扱いとして許容される)
                strName = "; " & MDEF_STR_ENT_LIP
                strValue = Space(lngLen)
            Else
                ' ﾛｰｶﾙIP指定あり(普通、こちら)
                If 0 <= lngLine Then
                    strValue = pSCOM.SuperLeft(Trim(typConfig.typHsmsSet.strLocalIp) & ":" & Trim(CStr(typConfig.typHsmsSet.lngLocalPort)) & " ", lngLen, True, False)
                Else
                    strValue = Trim(typConfig.typHsmsSet.strLocalIp) & ":" & Trim(CStr(typConfig.typHsmsSet.lngLocalPort))
                    strRem = ""
                End If
            End If
            GoSub SEMILIB_SessionConfigSave_S2
        
            ' ﾘﾓｰﾄIP設定
            strName = MDEF_STR_ENT_RIP
            GoSub SEMILIB_SessionConfigSave_S1
            lngLen = Len(strValue)
            If typConfig.typHsmsSet.strRemoteIP = "" Then
                ' ﾘﾓｰﾄIP指定なし(普通、こちら)
                strName = "; " & MDEF_STR_ENT_RIP
                strValue = Space(lngLen)
            Else
                ' ﾘﾓｰﾄIP指定(接続相手を限定する場合)
                If 0 <= lngLine Then
                    strValue = pSCOM.SuperLeft(Trim(typConfig.typHsmsSet.strRemoteIP) & ":" & Trim(CStr(typConfig.typHsmsSet.lngRemotePort)) & " ", lngLen, True, False)
                Else
                    strValue = Trim(typConfig.typHsmsSet.strRemoteIP) & ":" & Trim(CStr(typConfig.typHsmsSet.lngRemotePort))
                    strRem = ""
                End If
            End If
            GoSub SEMILIB_SessionConfigSave_S2
        End If
        
        '  起動時挙動設定
        strName = MDEF_STR_ENT_ITYPE
        GoSub SEMILIB_SessionConfigSave_S1
        If 0 <= lngLine Then
            lngLen = Len(strValue)
            strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typHsmsSet.intInitType)) & " ", lngLen, True, False)
        Else
            strValue = Trim(CStr(typConfig.typHsmsSet.intInitType))
            strRem = ""
        End If
        GoSub SEMILIB_SessionConfigSave_S2
        
        '  切断時挙動設定
        strName = MDEF_STR_ENT_BTYPE
        GoSub SEMILIB_SessionConfigSave_S1
        If 0 <= lngLine Then
            lngLen = Len(strValue)
            strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typHsmsSet.intBreakeType)) & " ", lngLen, True, False)
        Else
            strValue = Trim(CStr(typConfig.typHsmsSet.intBreakeType))
            strRem = ""
        End If
        GoSub SEMILIB_SessionConfigSave_S2
        
        ' TCP接続待ちﾀｲﾏｰ
        strName = MDEF_STR_ENT_TCP
        GoSub SEMILIB_SessionConfigSave_S1
        If 0 <= lngLine Then
            lngLen = Len(strValue)
            strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typHsmsSet.lngTimerTcp)) & " ", lngLen, True, False)
        Else
            strValue = Trim(CStr(typConfig.typHsmsSet.lngTimerTcp))
            strRem = ""
        End If
        GoSub SEMILIB_SessionConfigSave_S2
        
        ' T5値
        strName = MDEF_STR_ENT_T5
        GoSub SEMILIB_SessionConfigSave_S1
        If 0 <= lngLine Then
            lngLen = Len(strValue)
            strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typHsmsSet.lngTimerT5)) & " ", lngLen, True, False)
        Else
            strValue = Trim(CStr(typConfig.typHsmsSet.lngTimerT5))
            strRem = ""
        End If
        GoSub SEMILIB_SessionConfigSave_S2
        
        ' T6値
        strName = MDEF_STR_ENT_T6
        GoSub SEMILIB_SessionConfigSave_S1
        If 0 <= lngLine Then
            lngLen = Len(strValue)
            strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typHsmsSet.lngTimerT6)) & " ", lngLen, True, False)
        Else
            strValue = Trim(CStr(typConfig.typHsmsSet.lngTimerT6))
            strRem = ""
        End If
        GoSub SEMILIB_SessionConfigSave_S2
        
        ' T7値
        strName = MDEF_STR_ENT_T7
        GoSub SEMILIB_SessionConfigSave_S1
        If 0 <= lngLine Then
            lngLen = Len(strValue)
            strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typHsmsSet.lngTimerT7)) & " ", lngLen, True, False)
        Else
            strValue = Trim(CStr(typConfig.typHsmsSet.lngTimerT7))
            strRem = ""
        End If
        GoSub SEMILIB_SessionConfigSave_S2
        
        ' T8値
        strName = MDEF_STR_ENT_T8
        GoSub SEMILIB_SessionConfigSave_S1
        If 0 <= lngLine Then
            lngLen = Len(strValue)
            strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typHsmsSet.lngTimerT8)) & " ", lngLen, True, False)
        Else
            strValue = Trim(CStr(typConfig.typHsmsSet.lngTimerT8))
            strRem = ""
        End If
        GoSub SEMILIB_SessionConfigSave_S2
        
        ' ﾘﾝｸ値
        strName = MDEF_STR_ENT_TLK
        GoSub SEMILIB_SessionConfigSave_S1
        If 0 <= lngLine Then
            lngLen = Len(strValue)
            strValue = pSCOM.SuperLeft(Trim(CStr(typConfig.typHsmsSet.lngTimerLink)) & " ", lngLen, True, False)
        Else
            strValue = Trim(CStr(typConfig.typHsmsSet.lngTimerLink))
            strRem = ""
        End If
        GoSub SEMILIB_SessionConfigSave_S2
        
    End If
    
    ' 書き込み
    If Not pFile.SaveToFile(strFileName) Then
        lngRet = CLng(E_SEMI_SessionConfigError.escs_oFileWrite)    ' 物理的書込みｴﾗｰ
        GoTo ExitFunc
    End If
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    SEMILIB_SessionConfigSave = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
    Call GS_LogError("SEMILIB_SessionConfigSave: exception occurred", Err.Number, Err.Source, Err.Description)
GoTo ExitFunc

SEMILIB_SessionConfigSave_S1:
    lngLine = -1
    lngLp = 0
    Do While (lngLp < pFile.Count)
        If pSCOM.KeyInStr(1, Trim(pFile.Strings(lngLp)), MDEF_STR_REMARK, MDEF_STR_DELIMITER1, MDEF_STR_DELIMITER2) = 1 Then
            ' この行はｺﾒﾝﾄ
        Else
            Call pSCOM.KeySplit(pFile.Strings(lngLp), ",", strEnt, strData, MDEF_STR_DELIMITER1, MDEF_STR_DELIMITER2)
            If UCase(Trim(strEnt)) = strName Then
                lngLine = lngLp
                Call pSCOM.KeySplit(strData, MDEF_STR_REMARK, strValue, strRem, MDEF_STR_DELIMITER1, MDEF_STR_DELIMITER2)
                Exit Do
            End If
        End If
        lngLp = lngLp + 1
    Loop
Return

SEMILIB_SessionConfigSave_S2:
    Call pLine.Clear
    Call pLine.Add(strName)
    If strRem = "" Then
        Call pLine.Add(strValue)
    Else
        Call pLine.Add(strValue & MDEF_STR_REMARK & strRem)
    End If
    If lngLine < 0 Then
        Call pFile.Add(pLine.CommaText)
    Else
        pFile.Strings(lngLine) = pLine.CommaText
    End If
Return

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SEMILIB_SessionConfigCheck
' 機  能：ｾｯｼｮﾝ設定を検証する
' 引  数：T_SEMI_SessionConfigType : 検証対象の設定構造体
' 戻　値：Long : 検証成否 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SEMILIB_SessionConfigCheck(ByRef typConfig As T_SEMI_SessionConfigType) As Long

    Dim lngRet  As Long
    Dim pOpal   As New OpalClass
    Dim pSCOM   As New ScomClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = CLng(E_SEMI_SessionConfigError.escs_oOther)
    
    With typConfig

        '  ﾒﾃﾞｨｱﾀｲﾌﾟ False:SECS True:HSMS
        ' .blnType = false  ' 検証不要
        
        '  処理ｸﾛｯｸ 1～1000ms
        If .lngCycle < 1 Or 1000 < .lngCycle Then
            lngRet = CLng(E_SEMI_SessionConfigError.escs_bCycle)
            GoTo ExitFunc
        End If
        
        '  端末名称
        If .strName = "" Then
            lngRet = CLng(E_SEMI_SessionConfigError.escs_bName)
            GoTo ExitFunc
        Else
            If pSCOM.ExistCCode(.strName) <> 0 Then
                ' 制御文字混在
                lngRet = CLng(E_SEMI_SessionConfigError.escs_bName)
                GoTo ExitFunc
            End If
            If pSCOM.ExistJCode(.strName) <> 0 Then
                ' 全角文字混在
                lngRet = CLng(E_SEMI_SessionConfigError.escs_bName)
                GoTo ExitFunc
            End If
            If pSCOM.InStrCross(.strName, " !%&=\|{};+:*,./?^#$'()[]<>@~""") <> 0 Then
                ' 一般禁止文字混在
                lngRet = CLng(E_SEMI_SessionConfigError.escs_bName)
                GoTo ExitFunc
            End If
        End If
            
        ' MDLN
        ' fix_op 空白を禁止するなら以下を有効に
        If False Then
            If .strMDLN = "" Then
                lngRet = CLng(E_SEMI_SessionConfigError.escs_bName)
                GoTo ExitFunc
            End If
        End If
        
        ' SOFTREV
        ' fix_op 空白を禁止するなら以下を有効に
        If False Then
            If .strSOFTREV = "" Then
                lngRet = CLng(E_SEMI_SessionConfigError.escs_bName)
                GoTo ExitFunc
            End If
        End If
        
        '  ﾃﾞﾊﾞｲｽID/ｾｯｼｮﾝID  0x0000～0x7FFF
        If .intSessionID < 0 Or &H7FFF < .intSessionID Then
            lngRet = CLng(E_SEMI_SessionConfigError.escs_bSessionID)
            GoTo ExitFunc
        End If
        
        '  T3値  1000～120000ms (一般的には45000ms)
        If .lngTimerT3 < 1000& Or 120000 < .lngTimerT3 Then
            lngRet = CLng(E_SEMI_SessionConfigError.escs_bTimerT3)
            GoTo ExitFunc
        End If
        
        '  会話間ﾀｲﾏｰ 0:OFF ～ 86400000ms (T9と呼ばれるSEMI規格にないもの)
        If .lngTimerSeq < 0 Or 86400000 < .lngTimerSeq Then
            lngRet = CLng(E_SEMI_SessionConfigError.escs_bTimerSeq)
            GoTo ExitFunc
        End If
        
        '  同時ｵｰﾌﾟﾝ可能なﾄﾗﾝｻﾞｸｼｮﾝ数制限 0～32767  0:無制限
        If .intOpenTr < 0 Or 32767 < .intOpenTr Then
            lngRet = CLng(E_SEMI_SessionConfigError.escs_bOpenTransaction)
            GoTo ExitFunc
        End If
        
        '  送信ｲﾝﾀｰﾘｰﾌﾞ許可  False:許可 True:禁止(ﾘﾌﾟﾗｲが必要な場合はﾘﾌﾟﾗｲを送信完了してからしかﾌﾟﾗｲﾏﾘを送信しない)
        '.blnSdInterLv = False  ' 検証不要
        
        ' 履歴SW
        '.blnHistorySw = False  ' 検証不要
        
        If .blnHistorySw Then
            
            '  履歴ﾙｰﾄ
            If .strHistoryRoot = "" Then
                lngRet = CLng(E_SEMI_SessionConfigError.escs_bHisRoot)
                GoTo ExitFunc
            End If
            
            '  履歴日数  0～MaxInt  0:無制限(空き容量制限に依存)
            If .intHistoryDay < 0 Then
                lngRet = CLng(E_SEMI_SessionConfigError.escs_bHisLimit)
                GoTo ExitFunc
            End If
        End If
            
        
        If Not .blnType Then
        
            ' SECS型 設定
            With .typSecsSet
            
                '  ﾎﾟｰﾄ番号 1～25 (WindowsAPIの制限範囲)
                If .intComPort < 1 Or 25 < .intComPort Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_sComPort)
                    GoTo ExitFunc
                End If
                
                '  ﾎﾞｰﾚｰﾄ値（SECS-I規格 300,1200,2400,4800,9600,19200、但し19200はｵﾌﾟｼｮﾝである)
                If .intBps <> 300 And .intBps <> 1200 And .intBps <> 2400 And _
                   .intBps <> 4800 And .intBps <> 9600 And .intBps <> 19200 Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_sBps)
                    GoTo ExitFunc
                End If
                
                '  ｷｬﾗｸﾀﾋﾞｯﾄ長（SECS-I規格では既定で8）7/8
                If .intCBit <> 7 And .intCBit <> 8 Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_sCBit)
                    GoTo ExitFunc
                End If
                
                '  ｽﾄｯﾌﾟﾋﾞｯﾄ長（SECS-I規格では既定で1）1/2
                If .intSBit <> 1 And .intSBit <> 2 Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_sSBit)
                    GoTo ExitFunc
                End If
                
                '  ﾊﾟﾘﾃｨﾀｲﾌﾟ（SECS-I規格では既定でﾊﾟﾘﾃｨ無）0:無 1:奇 2:偶
                If .intPBit <> 0 And .intPBit <> 1 And .intPBit <> 2 Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_sPBit)
                    GoTo ExitFunc
                End If
                
                '  Master/Slave  False:Master True:Slave
                '.blnSlave = False  ' 検証不要
                
                '  Eq/Host  False:Eq True:Host
                '.blnHost = False   ' 検証不要
                
                '  T1値  100～10000ms (一般的には500ms)
                If .lngTimerT1 < 100& Or 1000& < .lngTimerT1 Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_sTimerT1)
                    GoTo ExitFunc
                End If
                
                '  T2値  200～25000ms (一般的には10000ms)
                If .lngTimerT2 < 200& Or 25000& < .lngTimerT2 Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_sTimerT2)
                    GoTo ExitFunc
                End If
                
                '  T4値  1000～120000ms (一般的には45000ms)
                If .lngTimerT4 < 1000& Or 120000 < .lngTimerT4 Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_sTimerT4)
                    GoTo ExitFunc
                End If
                
                '  再試行回数 0～31 (一般的には3)
                If .intRetryCount < 0 Or 31 < .intRetryCount Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_sRetryCount)
                    GoTo ExitFunc
                End If
            End With
        Else
        
            ' HSMS型 設定
            With .typHsmsSet
            
                '  Active/Passive  False:Active端末 True:Passive端末
                '.blnPassiveMode = False    '検証不要
                
                If .blnPassiveMode Then
                
                    ' fix_op Passiveﾓｰﾄﾞ時のﾛｰｶﾙIPｱﾄﾞﾚｽ/ﾎﾟｰﾄ指定を必須にするには以下を有効にする。
                    ' (Winsockの仕様では必須ではない)
                    ''  ﾛｰｶﾙIPｱﾄﾞﾚｽ設定 有無 (Passive時は必ず指定)
                    'If .strLocalIP = "" Then
                    '    lngRet = CLng(E_SEMI_SessionConfigError.escs_hLocalIP)
                    '    GoTo ExitFunc
                    'End If
                    '
                    ''  ﾛｰｶﾙIPﾎﾟｰﾄ設定 0～65535
                    'If .lngLocalPort < 0 Or 65535 < .lngLocalPort Then
                    '    lngRet = CLng(E_SEMI_SessionConfigError.escs_hLocalPort)
                    '    GoTo ExitFunc
                    'End If
                    
                Else
                
                    '  ﾘﾓｰﾄIPｱﾄﾞﾚｽ設定 有無 (Active時は必ず設定)
                    If .strRemoteIP = "" Then
                        lngRet = CLng(E_SEMI_SessionConfigError.escs_hRemoteIP)
                        GoTo ExitFunc
                    End If
                    
                    '  ﾘﾓｰﾄIPﾎﾟｰﾄ設定 0～65535
                    If .lngRemotePort < 0 Or 65535 < .lngRemotePort Then
                        lngRet = CLng(E_SEMI_SessionConfigError.escs_hRemotePort)
                        GoTo ExitFunc
                    End If
                
                End If
                
                '  ﾛｰｶﾙIPｱﾄﾞﾚｽの設定がある場合、記述の検証実施
                If .strLocalIp <> "" Then
                    If pOpal.CheckInetAddrStr(.strLocalIp) <> 0 Then
                        lngRet = CLng(E_SEMI_SessionConfigError.escs_hLocalIP)
                        GoTo ExitFunc
                    End If
                
                    ' fix_op ﾛｰｶﾙﾎﾟｰﾄをAny無効にするには以下を有効にする。
                    ' (Winsockの仕様ではAnyでも問題なし)
                    'If .lngLocalPort = 0 Then
                    '    lngRet = CLng(E_SEMI_SessionConfigError.escs_hLocalPort)
                    '    GoTo ExitFunc
                    'End If
                End If

                ' ﾘﾓｰﾄIPｱﾄﾞﾚｽの設定がある場合、記述の検証実施
                If .strRemoteIP <> "" Then
                    If pOpal.CheckInetAddrStr(.strRemoteIP) <> 0 Then
                        lngRet = CLng(E_SEMI_SessionConfigError.escs_hRemoteIP)
                        GoTo ExitFunc
                    End If
                
                    ' fix_op ﾘﾓｰﾄﾎﾟｰﾄをAny無効にするには以下を有効にする。
                    ' (Winsockの仕様ではAnyでも問題なし)
                    'If .lngRemotePort = 0 Then
                    '    lngRet = CLng(E_SEMI_SessionConfigError.escs_hRemotePort)
                    '    GoTo ExitFunc
                    'End If
                End If
                
                '  TCP接続待ちﾀｲﾏｰ 0～240000ms (SEMI規格にないもの、0:無限待ち)
                If .lngTimerTcp < 0 Or 240000 < .lngTimerTcp Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_hTimerTcp)
                    GoTo ExitFunc
                End If
                
                '  T5値  1000～240000ms (一般的には10000ms)
                If .lngTimerT5 < 1000 Or 240000 < .lngTimerT5 Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_hTimerT5)
                    GoTo ExitFunc
                End If
                
                '  T6値  1000～240000ms (一般的には5000ms)
                If .lngTimerT6 < 1000 Or 240000 < .lngTimerT6 Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_hTimerT6)
                    GoTo ExitFunc
                End If
                    
                '  T7値  1000～240000ms (一般的には10000ms)
                If .lngTimerT7 < 1000 Or 240000 < .lngTimerT7 Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_hTimerT7)
                    GoTo ExitFunc
                End If
                
                '  T8値  1000～120000ms (一般的には5000ms)
                If .lngTimerT8 < 1000 Or 120000 < .lngTimerT8 Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_hTimerT8)
                    GoTo ExitFunc
                End If
                
                '  ﾘﾝｸ値 0～86400000ms (SEMI規格に定義なし、0:自発的にﾘﾝｸ確認はしない)
                If .lngTimerLink < 0 Or 86400000 < .lngTimerLink Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_hTimerLink)
                    GoTo ExitFunc
                End If
                
                '  起動時挙動設定  0:待機 1:接続まで 2:ｾﾚｸﾄまで (SEMI定義なし、1と2は完了するまで繰り返し自動実施)
                If .intInitType < 0 Or 2 < .intInitType Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_hInitType)
                    GoTo ExitFunc
                End If
                
                '  切断時挙動設定  0:待機 1:接続まで 2:ｾﾚｸﾄまで (SEMI定義なし、1と2は回復完了するまで繰り返し自動実施)
                If .intBreakeType < 0 Or 2 < .intBreakeType Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_hBrakeType)
                    GoTo ExitFunc
                End If
                
            End With
        End If
        
        ' DLLﾛｸﾞ設定
        With .typDllLog
        
            '  記録ON/OFF  0:OFF 1:ON
            '.blnSw = False ' 検証不要
            
            If .blnSw Then
                
                '  履歴ﾙｰﾄ
                If .strRoot = "" Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_dlRoot)
                    GoTo ExitFunc
                End If
                
                '  許容ｻｲｽﾞGB  0～1024  0:無制限(空き容量制限に依存)
                If .intSize < 0 Or 1024 < .intSize Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_dlSize)
                    GoTo ExitFunc
                End If
                
                '  履歴日数  0～365  0:無制限(空き容量制限に依存)
                If .intHis < 0 Or 365 < .intHis Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_dlHis)
                    GoTo ExitFunc
                End If
            End If
            
        End With

        ' ﾊﾞｲﾅﾘﾛｸﾞ設定
        With .typBinLog
        
            '  記録ON/OFF  0:OFF 1:ON
            '.blnSw = False ' 検証不要
            
            If .blnSw Then
                
                '  履歴ﾙｰﾄ
                If .strRoot = "" Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_blRoot)
                    GoTo ExitFunc
                End If
                
                '  許容ｻｲｽﾞGB  0～1024  0:無制限(空き容量制限に依存)
                If .intSize < 0 Or 1024 < .intSize Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_blSize)
                    GoTo ExitFunc
                End If
                
                '  履歴日数  0～365  0:無制限(空き容量制限に依存)
                If .intHis < 0 Or 365 < .intHis Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_blHis)
                    GoTo ExitFunc
                End If
            End If
            
        End With

        ' ﾃｷｽﾄﾛｸﾞ設定
        With .typTxtLog
        
            '  記録ON/OFF  0:OFF 1:ON
            '.blnSw = False ' 検証不要
            
            If .blnSw Then
                
                '  履歴ﾙｰﾄ
                If .strRoot = "" Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_tlRoot)
                    GoTo ExitFunc
                End If
                
                '  許容ｻｲｽﾞGB  0～1024  0:無制限(空き容量制限に依存)
                If .intSize < 0 Or 1024 < .intSize Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_tlSize)
                    GoTo ExitFunc
                End If
                
                '  履歴日数  0～365  0:無制限(空き容量制限に依存)
                If .intHis < 0 Or 365 < .intHis Then
                    lngRet = CLng(E_SEMI_SessionConfigError.escs_tlHis)
                    GoTo ExitFunc
                End If
            End If
            
        End With

    End With

    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    SEMILIB_SessionConfigCheck = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
    Call GS_LogError("SEMILIB_SessionConfigCheck: exception occurred", Err.Number, Err.Source, Err.Description)
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunCreateConfigFile
' 機  能：ｾｯｼｮﾝ設定ﾌｧｲﾙを新規に作成して設定情報を書き込む
' 引  数：String                   : 設定ﾌｧｲﾙの名前
'         T_SEMI_SessionConfigType : 設定構造体
' 戻　値：Long : 実行成否 0:正常 1以上:物理ｴﾗｰ  -1以下:判定ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunCreateConfigFile(ByVal strFileName As String, ByRef typConfig As T_SEMI_SessionConfigType) As Long

    Dim lngRet  As Long
    Dim strLine As String
    Dim pFile   As New StringListClass
    Dim pOpal   As New OpalClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = CLng(E_SEMI_SessionConfigError.escs_oOther)
    
    ' ﾌｧｲﾙ名の妥当性判定
    If pOpal.CheckFileNameString(strFileName, True) <> 0 Then
        lngRet = CLng(E_SEMI_SessionConfigError.escs_oFileWrite)
        GoTo ExitFunc
    End If
    
    
    ' 以下、ﾌｧｲﾙの構築
    
    Call pFile.Clear
    
    ' ﾍｯﾀﾞｰ
    Call pFile.Add("; " & String(80, "-"))
    Call pFile.Add(";")
    Call pFile.Add("; SEMI Session Configuration file.")
    Call pFile.Add(";")
    Call pFile.Add("; Create: " & Format(Now(), "YYYY/MM/DD") & " By SEMILIB.")
    Call pFile.Add(";  Moify: ----/--/--")
    Call pFile.Add(";")
    Call pFile.Add("; " & String(80, "-"))
    Call pFile.Add("")
    
    ' ｾｸｼｮﾝ
    Call pFile.Add("[" & MDEF_STR_SEC_SESSION & "]")
    
    ' 共通部
    Call pFile.Add("")
    Call pFile.Add("; Common Setting.")
    Call pFile.Add(MDEF_STR_ENT_NAME & "," & typConfig.strName)                         '  端末名称
    Call pFile.Add(MDEF_STR_ENT_MDLN & "," & typConfig.strMDLN)                         '  MDLN
    Call pFile.Add(MDEF_STR_ENT_SOFTREV & "," & typConfig.strSOFTREV)                   '  SOFTREV
    Call pFile.Add(MDEF_STR_ENT_TYPE & "," & Trim(CStr(typConfig.blnType)))             '  ﾒﾃﾞｨｱﾀｲﾌﾟ False:SECS True:HSMS
    Call pFile.Add(MDEF_STR_ENT_CYCLE & "," & Trim(CStr(typConfig.lngCycle)))           '  処理ｸﾛｯｸ 1～1000ms (50ms程度が適当)
    Call pFile.Add(MDEF_STR_ENT_DEVID & "," & Trim(CStr(typConfig.intSessionID)))       '  ﾃﾞﾊﾞｲｽID/ｾｯｼｮﾝID  0x0000～0x7FFF
    Call pFile.Add(MDEF_STR_ENT_T3 & "," & Trim(CStr(typConfig.lngTimerT3)))            '  T3値  1000～120000ms (一般的には45000ms)
    Call pFile.Add(MDEF_STR_ENT_T9 & "," & Trim(CStr(typConfig.lngTimerSeq)))           '  会話間ﾀｲﾏｰ 0:OFF ～ 86400000ms (T9と呼ばれるSEMI規格にないもの)
    Call pFile.Add(MDEF_STR_ENT_OPENTR & "," & Trim(CStr(typConfig.intOpenTr)))         '  同時ｵｰﾌﾟﾝ可能なﾄﾗﾝｻﾞｸｼｮﾝ数制限 0～32767  0:無制限
    Call pFile.Add(MDEF_STR_ENT_SINTERLV & "," & Trim(CStr(typConfig.blnSdInterLv)))    '  送信ｲﾝﾀｰﾘｰﾌﾞ許可  False:許可 True:禁止(ﾘﾌﾟﾗｲが必要な場合はﾘﾌﾟﾗｲを送信完了してからしかﾌﾟﾗｲﾏﾘを送信しない)
    Call pFile.Add(MDEF_STR_ENT_HISSW & "," & Trim(CStr(typConfig.blnHistorySw)))       '  履歴記録ON/OFF  False:OFF True:ON
    Call pFile.Add(MDEF_STR_ENT_HISROOT & "," & typConfig.strHistoryRoot)               '  履歴ﾙｰﾄ
    Call pFile.Add(MDEF_STR_ENT_HISLIMIT & "," & Trim(CStr(typConfig.intHistoryDay)))   '  履歴日数  0:無制限～MaxInt
    
    ' DLLﾛｸﾞ部
    Call pFile.Add("")
    Call pFile.Add("; DLL Debug Log Setting.")
    Call pFile.Add(MDEF_STR_ENT_DLOGSW & "," & Trim(CStr(typConfig.typDllLog.blnSw)))       '  記録ON/OFF  False:OFF True:ON
    Call pFile.Add(MDEF_STR_ENT_DLOGPATH & "," & typConfig.typDllLog.strRoot)               '  履歴ﾙｰﾄ
    Call pFile.Add(MDEF_STR_ENT_DLOGSIZE & "," & Trim(CStr(typConfig.typDllLog.intSize)))   '  許容ｻｲｽﾞGB  0～1024  0:無制限(空き容量制限に依存)
    Call pFile.Add(MDEF_STR_ENT_DLOGHIS & "," & Trim(CStr(typConfig.typDllLog.intHis)))     '  履歴日数  0～365  0:無制限(空き容量制限に依存)

    ' Binﾛｸﾞ部
    Call pFile.Add("")
    Call pFile.Add("; BIN Debug Log Setting.")
    Call pFile.Add(MDEF_STR_ENT_BLOGSW & "," & Trim(CStr(typConfig.typBinLog.blnSw)))       '  記録ON/OFF  False:OFF True:ON
    Call pFile.Add(MDEF_STR_ENT_BLOGPATH & "," & typConfig.typBinLog.strRoot)               '  履歴ﾙｰﾄ
    Call pFile.Add(MDEF_STR_ENT_BLOGSIZE & "," & Trim(CStr(typConfig.typBinLog.intSize)))   '  許容ｻｲｽﾞGB  0～1024  0:無制限(空き容量制限に依存)
    Call pFile.Add(MDEF_STR_ENT_BLOGHIS & "," & Trim(CStr(typConfig.typBinLog.intHis)))     '  履歴日数  0～365  0:無制限(空き容量制限に依存)

    ' Textﾛｸﾞ部
    Call pFile.Add("")
    Call pFile.Add("; TEXT Debug Log Setting.")
    Call pFile.Add(MDEF_STR_ENT_TLOGSW & "," & Trim(CStr(typConfig.typTxtLog.blnSw)))       '  記録ON/OFF  False:OFF True:ON
    Call pFile.Add(MDEF_STR_ENT_TLOGPATH & "," & typConfig.typTxtLog.strRoot)               '  履歴ﾙｰﾄ
    Call pFile.Add(MDEF_STR_ENT_TLOGSIZE & "," & Trim(CStr(typConfig.typTxtLog.intSize)))   '  許容ｻｲｽﾞGB  0～1024  0:無制限(空き容量制限に依存)
    Call pFile.Add(MDEF_STR_ENT_TLOGHIS & "," & Trim(CStr(typConfig.typTxtLog.intHis)))     '  履歴日数  0～365  0:無制限(空き容量制限に依存)

    
    If Not typConfig.blnType Then
    
        ' SECS部
        Call pFile.Add("")
        Call pFile.Add("; SECS Setting.")
        Call pFile.Add(MDEF_STR_ENT_COMPORT & "," & Trim(CStr(typConfig.typSecsSet.intComPort)))    '  ﾎﾟｰﾄ番号 1～25
        Call pFile.Add(MDEF_STR_ENT_BPS & "," & Trim(CStr(typConfig.typSecsSet.intBps)))            '  ﾎﾞｰﾚｰﾄ値（SECS-I規格 300,1200,2400,4800,9600,19200、但し19200はｵﾌﾟｼｮﾝである)
        Call pFile.Add(MDEF_STR_ENT_CBIT & "," & Trim(CStr(typConfig.typSecsSet.intCBit)))          '  ｷｬﾗｸﾀﾋﾞｯﾄ長（SECS-I規格では既定で8）7/8
        Call pFile.Add(MDEF_STR_ENT_SBIT & "," & Trim(CStr(typConfig.typSecsSet.intSBit)))          '  ｽﾄｯﾌﾟﾋﾞｯﾄ長（SECS-I規格では既定で1）1/2
        Call pFile.Add(MDEF_STR_ENT_PBIT & "," & Trim(CStr(typConfig.typSecsSet.intPBit)))          '  ﾊﾟﾘﾃｨﾀｲﾌﾟ（SECS-I規格では既定でﾊﾟﾘﾃｨ無）0:無 1:奇 2:偶
        Call pFile.Add(MDEF_STR_ENT_MODE & "," & Trim(CStr(typConfig.typSecsSet.blnSlave)))         '  Master/Slave  False:Master True:Slave
        Call pFile.Add(MDEF_STR_ENT_TERM & "," & Trim(CStr(typConfig.typSecsSet.blnHost)))          '  Eq/Host  False:Eq True:Host
        Call pFile.Add(MDEF_STR_ENT_T1 & "," & Trim(CStr(typConfig.typSecsSet.lngTimerT1)))         '  T1値  100～10000ms (一般的には500ms)
        Call pFile.Add(MDEF_STR_ENT_T2 & "," & Trim(CStr(typConfig.typSecsSet.lngTimerT2)))         '  T2値  200～25000ms (一般的には10000ms)
        Call pFile.Add(MDEF_STR_ENT_T4 & "," & Trim(CStr(typConfig.typSecsSet.lngTimerT4)))         '  T4値  1000～120000ms (一般的には45000ms)
        Call pFile.Add(MDEF_STR_ENT_RTY & "," & Trim(CStr(typConfig.typSecsSet.intRetryCount)))     '  再試行回数 0～31 (一般的には3)

    Else
        ' HSMS部
        Call pFile.Add("")
        Call pFile.Add("; HSMS Setting.")
        Call pFile.Add(MDEF_STR_ENT_CMODE & "," & Trim(CStr(typConfig.typHsmsSet.blnPassiveMode))) '  Active/Passive  False:Active端末 True:Passive端末

        If Not typConfig.typHsmsSet.blnPassiveMode Then
            ' Activeﾓｰﾄﾞ
            If typConfig.typHsmsSet.strLocalIp = "" Then
                ' 自身のIPは指定せず自動解決
                Call pFile.Add(MDEF_STR_ENT_LIP & ",")
            Else
                ' 自身のIPは固定
                Call pFile.Add(MDEF_STR_ENT_LIP & "," & typConfig.typHsmsSet.strLocalIp & ":" & Trim(CStr(typConfig.typHsmsSet.lngLocalPort)))    ' ﾘｽﾅｰ待機IP設定 例 '127.0.0.1:5000'
            End If
            Call pFile.Add(MDEF_STR_ENT_RIP & "," & typConfig.typHsmsSet.strRemoteIP & ":" & Trim(CStr(typConfig.typHsmsSet.lngRemotePort)))  ' 接続先IP設定 例 '127.0.0.1:5000'
        Else
            ' Passiveﾓｰﾄﾞ
            If typConfig.typHsmsSet.strLocalIp = "" Then
                ' ﾘｽﾅｰｱﾄﾞﾚｽ/ﾎﾟｰﾄはAny
                Call pFile.Add(MDEF_STR_ENT_LIP & ",")
            Else
                ' ﾘｽﾅｰｱﾄﾞﾚｽ/ﾎﾟｰﾄは固定
                Call pFile.Add(MDEF_STR_ENT_LIP & "," & typConfig.typHsmsSet.strLocalIp & ":" & Trim(CStr(typConfig.typHsmsSet.lngLocalPort)))    ' ﾘｽﾅｰ待機IP設定 例 '127.0.0.1:5000'
            End If
            If typConfig.typHsmsSet.strRemoteIP = "" Then
                ' Active側の端末指定なし
                Call pFile.Add(MDEF_STR_ENT_RIP & ",")
            Else
                ' Active側の端末指定あり
                Call pFile.Add(MDEF_STR_ENT_RIP & "," & typConfig.typHsmsSet.strRemoteIP & ":" & Trim(CStr(typConfig.typHsmsSet.lngRemotePort)))  ' 接続許可IP設定 例 '127.0.0.1:5000'
            End If
        End If

        Call pFile.Add(MDEF_STR_ENT_ITYPE & "," & Trim(CStr(typConfig.typHsmsSet.intInitType)))     '  起動時挙動設定  0:待機 1:接続まで 2:ｾﾚｸﾄまで (SEMI定義なし、1と2は完了するまで繰り返し自動実施)
        Call pFile.Add(MDEF_STR_ENT_BTYPE & "," & Trim(CStr(typConfig.typHsmsSet.intBreakeType)))   '  切断時挙動設定  0:待機 1:接続まで 2:ｾﾚｸﾄまで (SEMI定義なし、1と2は回復完了するまで繰り返し自動実施)
        Call pFile.Add(MDEF_STR_ENT_TCP & "," & Trim(CStr(typConfig.typHsmsSet.lngTimerTcp)))       '  TCP接続待ちﾀｲﾏｰ 0～240000ms (SEMI規格にないもの、0:無限待ち)
        Call pFile.Add(MDEF_STR_ENT_T5 & "," & Trim(CStr(typConfig.typHsmsSet.lngTimerT5)))         '  T5値  1000～240000ms (一般的には10000ms)
        Call pFile.Add(MDEF_STR_ENT_T6 & "," & Trim(CStr(typConfig.typHsmsSet.lngTimerT6)))         '  T6値  1000～240000ms (一般的には5000ms)
        Call pFile.Add(MDEF_STR_ENT_T7 & "," & Trim(CStr(typConfig.typHsmsSet.lngTimerT7)))         '  T7値  1000～240000ms (一般的には10000ms)
        Call pFile.Add(MDEF_STR_ENT_T8 & "," & Trim(CStr(typConfig.typHsmsSet.lngTimerT8)))         '  T8値  1000～120000ms (一般的には5000ms)
        Call pFile.Add(MDEF_STR_ENT_TLK & "," & Trim(CStr(typConfig.typHsmsSet.lngTimerLink)))      '  ﾘﾝｸ値 0～86400000ms
    End If
    
    Call pFile.Add("")
    Call pFile.Add("; End of configuration file.")
    
    ' 書き込み
    If Not pFile.SaveToFile(strFileName) Then
        lngRet = CLng(E_SEMI_SessionConfigError.escs_oFileWrite)
        GoTo ExitFunc
    End If
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    zfunCreateConfigFile = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunGetConfigCom
' 機  能：ｾｯｼｮﾝ共通設定をﾘｽﾄから設定構造体へｾｯﾄする
' 引  数：StringListClass          : 設定ﾌｧｲﾙの記述ﾘｽﾄ
'         T_SEMI_SessionConfigType : 設定構造体
' 戻　値：Long : 実行成否 0:正常 1以上:物理ｴﾗｰ  -1以下:判定ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunGetConfigCom(ByRef pList As StringListClass, ByRef typConfig As T_SEMI_SessionConfigType) As Long

    Dim lngRet  As Long
    Dim lngLp   As Long
    Dim lngPos  As Long
    Dim lngVal  As Long
    Dim blnVal  As Boolean
    Dim intVal  As Integer
    Dim strVal  As String
    Dim pOpal   As New OpalClass
    Dim pToken  As New StringListClass
    Dim pLine   As New StringListClass
    Dim pField  As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = CLng(E_SEMI_SessionConfigError.escs_oOther)
    
    If (pList Is Nothing) Then
        ' 参照ｴﾗｰ
        lngRet = CLng(E_SEMI_SessionConfigError.escs_oArgErr)
        GoTo ExitFunc
    End If
        
    ' 項目を列挙
    ' 先頭ﾊﾟﾗﾒｰﾀが1の項目は必須
    ' 0の項目は省略されてもｴﾗｰとしない項目(その場合、既定値扱いとなる)
    Call pToken.Clear
    Call pToken.Add("1," & MDEF_STR_ENT_TYPE)       ' ｾｯｼｮﾝ定義ﾀｲﾌﾟｴﾝﾄﾘ
    Call pToken.Add("1," & MDEF_STR_ENT_CYCLE)      ' ｸﾛｯｸ設定値
    Call pToken.Add("1," & MDEF_STR_ENT_NAME)       ' ｾｯｼｮﾝ定義名ｴﾝﾄﾘ
    Call pToken.Add("1," & MDEF_STR_ENT_DEVID)      ' Session/Device ID値
    Call pToken.Add("0," & MDEF_STR_ENT_MDLN)       ' MDLNｴﾝﾄﾘ
    Call pToken.Add("0," & MDEF_STR_ENT_SOFTREV)    ' SOFTREVｴﾝﾄﾘ
    Call pToken.Add("0," & MDEF_STR_ENT_T3)         ' T3値
    Call pToken.Add("0," & MDEF_STR_ENT_T9)         ' 会話間ﾀｲﾏｰ値
    Call pToken.Add("0," & MDEF_STR_ENT_OPENTR)     ' 同時ｵｰﾌﾟﾝ可能なﾄﾗﾝｻﾞｸｼｮﾝ数
    Call pToken.Add("0," & MDEF_STR_ENT_SINTERLV)   ' 送信ｲﾝﾀｰﾘｰﾌﾞ許可
    Call pToken.Add("0," & MDEF_STR_ENT_DLOGPATH)   ' DLLﾛｸﾞ記録ﾙｰﾄﾊﾟｽ
    Call pToken.Add("0," & MDEF_STR_ENT_DLOGSW)     ' DLLﾛｸﾞ記録ON/OFF
    Call pToken.Add("0," & MDEF_STR_ENT_DLOGSIZE)   ' DLLﾛｸﾞ許容ｻｲｽﾞGB
    Call pToken.Add("0," & MDEF_STR_ENT_DLOGHIS)    ' DLLﾛｸﾞ履歴日数
    Call pToken.Add("0," & MDEF_STR_ENT_BLOGPATH)   ' Binﾛｸﾞ記録ﾙｰﾄﾊﾟｽ
    Call pToken.Add("0," & MDEF_STR_ENT_BLOGSW)     ' Binﾛｸﾞ記録ON/OFF
    Call pToken.Add("0," & MDEF_STR_ENT_BLOGSIZE)   ' Binﾛｸﾞ許容ｻｲｽﾞGB
    Call pToken.Add("0," & MDEF_STR_ENT_BLOGHIS)    ' Binﾛｸﾞ履歴日数
    Call pToken.Add("0," & MDEF_STR_ENT_TLOGPATH)   ' Textﾛｸﾞ記録ﾙｰﾄﾊﾟｽ
    Call pToken.Add("0," & MDEF_STR_ENT_TLOGSW)     ' Textﾛｸﾞ記録ON/OFF
    Call pToken.Add("0," & MDEF_STR_ENT_TLOGSIZE)   ' Textﾛｸﾞ許容ｻｲｽﾞGB
    Call pToken.Add("0," & MDEF_STR_ENT_TLOGHIS)    ' Textﾛｸﾞ履歴日数
    Call pToken.Add("0," & MDEF_STR_ENT_HISSW)      ' 履歴SW
    Call pToken.Add("0," & MDEF_STR_ENT_HISROOT)    ' 履歴ﾙｰﾄ
    Call pToken.Add("0," & MDEF_STR_ENT_HISLIMIT)   ' 履歴日数
    
    
    lngLp = 0
    Do While (lngLp < pList.Count)
        pLine.CommaText = pList.Strings(lngLp)
        
        If pToken.Count < 1 Then
            Exit Do
        End If
        
        lngPos = 0
        Do While (lngPos < pToken.Count)
            pField.CommaText = pToken.Strings(lngPos)
            
            If pField.Strings(1) = UCase(Trim(pLine.Strings(0))) Then
                
                Select Case UCase(Trim(pLine.Strings(0)))
                
                    Case MDEF_STR_ENT_TYPE      ' ｾｯｼｮﾝ定義ﾀｲﾌﾟｴﾝﾄﾘ
                        blnVal = pOpal.CBoolDef(pLine.Strings(1))
                        typConfig.blnType = blnVal
                        
                    Case MDEF_STR_ENT_CYCLE     ' ｸﾛｯｸ設定値
                        lngVal = pOpal.CLngDef(pLine.Strings(1))
                        If lngVal < 1 Or 1000 < lngVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_bCycle)    ' ｸﾛｯｸ値 範囲外
                            GoTo ExitFunc
                        End If
                        typConfig.lngCycle = lngVal
                        
                    Case MDEF_STR_ENT_NAME      ' ｾｯｼｮﾝ定義名ｴﾝﾄﾘ
                        strVal = pLine.Strings(1)
                        If Len(strVal) < 1 Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_bName)    ' 名前不正
                            GoTo ExitFunc
                        End If
                        typConfig.strName = strVal
                        
                    Case MDEF_STR_ENT_MDLN      ' MDLN
                        strVal = pLine.Strings(1)
                        ' fix_op 空白を禁止するには以下を有効に
                        If False Then
                            If Len(strVal) < 1 Then
                                lngRet = CLng(E_SEMI_SessionConfigError.escs_bName)    ' 名前不正(MDLNも同じ)
                                GoTo ExitFunc
                            End If
                        End If
                        typConfig.strMDLN = strVal
                        
                    Case MDEF_STR_ENT_SOFTREV   ' SOFTREV
                        strVal = pLine.Strings(1)
                        ' fix_op 空白を禁止するには以下を有効に
                        If False Then
                            If Len(strVal) < 1 Then
                                lngRet = CLng(E_SEMI_SessionConfigError.escs_bName)    ' 名前不正(SOFTREVも同じ)
                                GoTo ExitFunc
                            End If
                        End If
                        typConfig.strSOFTREV = strVal
                        
                    Case MDEF_STR_ENT_DEVID     ' Session/Device ID値
                        intVal = pOpal.CIntDef("&H" & pLine.Strings(1), -1)
                        If intVal < 0 Or &H7FFF < intVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_bSessionID)    ' ｾｯｼｮﾝID不正
                            GoTo ExitFunc
                        End If
                        typConfig.intSessionID = intVal
                        
                    Case MDEF_STR_ENT_T3        ' T3値
                        lngVal = pOpal.CLngDef(pLine.Strings(1))
                        If lngVal < 1000& Or 120000 < lngVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_bTimerT3)    ' T3値不正
                            GoTo ExitFunc
                        End If
                        typConfig.lngTimerT3 = lngVal
                    
                    Case MDEF_STR_ENT_T9        ' 会話間ﾀｲﾏｰ値
                        lngVal = pOpal.CLngDef(pLine.Strings(1), -1)
                        If lngVal < 0 Or 86400000 < lngVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_bTimerSeq)    ' T9値不正(但し、SEMI規格に無いため 判定は本ｼｽﾃﾑの自己理由からです)
                            GoTo ExitFunc
                        End If
                        typConfig.lngTimerSeq = lngVal
                    
                    Case MDEF_STR_ENT_OPENTR    ' 同時ｵｰﾌﾟﾝ可能なﾄﾗﾝｻﾞｸｼｮﾝ数
                        intVal = pOpal.CIntDef(pLine.Strings(1), -1)
                        If intVal < 0 Or 32767 < intVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_bOpenTransaction)    ' ｵｰﾌﾟﾝﾄﾗﾝｻﾞｸｼｮﾝ許可数不正
                            GoTo ExitFunc
                        End If
                        typConfig.intOpenTr = intVal
                        
                    Case MDEF_STR_ENT_HISSW     ' 履歴SW
                        blnVal = pOpal.CBoolDef(pLine.Strings(1))
                        typConfig.blnHistorySw = blnVal
                        
                    Case MDEF_STR_ENT_HISROOT   ' 履歴ﾙｰﾄ
                        strVal = pLine.Strings(1)
                        If pOpal.CheckFileNameString(strVal, True) <> 0 Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_bHisRoot)      ' 履歴記録ﾙｰﾄﾊﾟｽ不正
                            GoTo ExitFunc
                        End If
                        typConfig.strHistoryRoot = strVal
                        
                    Case MDEF_STR_ENT_HISLIMIT  ' 履歴日数
                        intVal = pOpal.CIntDef(pLine.Strings(1), -1)
                        If intVal < 0 Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_bHisLimit)     ' 履歴記録日数不正
                            GoTo ExitFunc
                        End If
                        typConfig.intHistoryDay = intVal
                        
                    Case MDEF_STR_ENT_SINTERLV  ' 送信ｲﾝﾀｰﾘｰﾌﾞ許可
                        blnVal = pOpal.CBoolDef(pLine.Strings(1))
                        typConfig.blnSdInterLv = blnVal
                    
                    Case MDEF_STR_ENT_DLOGPATH  ' DLLﾛｸﾞ記録ﾙｰﾄﾊﾟｽ
                        strVal = pLine.Strings(1)
                        If pOpal.CheckFileNameString(strVal, True) <> 0 Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_dlRoot)    ' DLLﾛｸﾞ記録ﾙｰﾄﾊﾟｽ不正
                            GoTo ExitFunc
                        End If
                        typConfig.typDllLog.strRoot = strVal
                        
                    Case MDEF_STR_ENT_DLOGSW    ' DLLﾛｸﾞ記録ON/OFF
                        blnVal = pOpal.CBoolDef(pLine.Strings(1))
                        typConfig.typDllLog.blnSw = blnVal
                    
                    Case MDEF_STR_ENT_DLOGSIZE  ' DLLﾛｸﾞ許容ｻｲｽﾞGB
                        intVal = pOpal.CIntDef(pLine.Strings(1), -1)
                        If intVal < 0 Or 1024 < intVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_dlSize)    ' DLLﾛｸﾞ許容ｻｲｽﾞ不正
                            GoTo ExitFunc
                        End If
                        typConfig.typDllLog.intSize = intVal
                        
                    Case MDEF_STR_ENT_DLOGHIS   ' DLLﾛｸﾞ履歴日数
                        intVal = pOpal.CIntDef(pLine.Strings(1), -1)
                        If intVal < 0 Or 365 < intVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_dlHis)    ' DLLﾛｸﾞ履歴日数不正
                            GoTo ExitFunc
                        End If
                        typConfig.typDllLog.intHis = intVal
                        
                    Case MDEF_STR_ENT_BLOGPATH  ' Binﾛｸﾞ記録ﾙｰﾄﾊﾟｽ
                        strVal = pLine.Strings(1)
                        If pOpal.CheckFileNameString(strVal, True) <> 0 Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_blRoot)    ' Binﾛｸﾞ記録ﾙｰﾄﾊﾟｽ不正
                            GoTo ExitFunc
                        End If
                        typConfig.typBinLog.strRoot = strVal
                        
                    Case MDEF_STR_ENT_BLOGSW    ' Binﾛｸﾞ記録ON/OFF
                        blnVal = pOpal.CBoolDef(pLine.Strings(1))
                        typConfig.typBinLog.blnSw = blnVal
                    
                    Case MDEF_STR_ENT_BLOGSIZE  ' Binﾛｸﾞ許容ｻｲｽﾞGB
                        intVal = pOpal.CIntDef(pLine.Strings(1), -1)
                        If intVal < 0 Or 1024 < intVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_blSize)    ' Binﾛｸﾞ許容ｻｲｽﾞ不正
                            GoTo ExitFunc
                        End If
                        typConfig.typBinLog.intSize = intVal
                        
                    Case MDEF_STR_ENT_BLOGHIS   ' Binﾛｸﾞ履歴日数
                        intVal = pOpal.CIntDef(pLine.Strings(1), -1)
                        If intVal < 0 Or 365 < intVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_blHis)    ' Binﾛｸﾞ履歴日数不正
                            GoTo ExitFunc
                        End If
                        typConfig.typBinLog.intHis = intVal
                        
                    Case MDEF_STR_ENT_TLOGPATH  ' Textﾛｸﾞ記録ﾙｰﾄﾊﾟｽ
                        strVal = pLine.Strings(1)
                        If pOpal.CheckFileNameString(strVal, True) <> 0 Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_tlRoot)    ' Textﾛｸﾞ記録ﾙｰﾄﾊﾟｽ不正
                            GoTo ExitFunc
                        End If
                        typConfig.typTxtLog.strRoot = strVal
                        
                    Case MDEF_STR_ENT_TLOGSW    ' Textﾛｸﾞ記録ON/OFF
                        blnVal = pOpal.CBoolDef(pLine.Strings(1))
                        typConfig.typTxtLog.blnSw = blnVal
                    
                    Case MDEF_STR_ENT_TLOGSIZE  ' Textﾛｸﾞ許容ｻｲｽﾞGB
                        intVal = pOpal.CIntDef(pLine.Strings(1), -1)
                        If intVal < 0 Or 1024 < intVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_tlSize)    ' Textﾛｸﾞ許容ｻｲｽﾞ不正
                            GoTo ExitFunc
                        End If
                        typConfig.typTxtLog.intSize = intVal
                        
                    Case MDEF_STR_ENT_TLOGHIS   ' Textﾛｸﾞ履歴日数
                        intVal = pOpal.CIntDef(pLine.Strings(1), -1)
                        If intVal < 0 Or 365 < intVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_tlHis)    ' Textﾛｸﾞ履歴日数不正
                            GoTo ExitFunc
                        End If
                        typConfig.typTxtLog.intHis = intVal
                    
                    Case Else
                        ' 矛盾したｴﾗｰ(上記TokenのAddをﾐｽ記述しない限り起きない)
                        lngRet = CLng(E_SEMI_SessionConfigError.escs_oItemInternal)
                        GoTo ExitFunc
                End Select
                
                Call pToken.Delete(lngPos)
                Exit Do
            Else
                lngPos = lngPos + 1
            End If
        Loop
        
        lngLp = lngLp + 1
    Loop
    
    
    lngPos = 0
    Do While (lngPos < pToken.Count)
        pField.CommaText = pToken.Strings(lngPos)
        If pOpal.CIntDef(pField.Strings(0), 1) <> 0 Then
            ' 必須項目が省略されている
            lngRet = CLng(E_SEMI_SessionConfigError.escs_oItemInsufficient)
            GoTo ExitFunc
        End If
        lngPos = lngPos + 1
    Loop
    
    lngRet = 0
                    
ExitFunc:
    On Error GoTo 0
    zfunGetConfigCom = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunGetConfigHsms
' 機  能：HSMS型設定をﾘｽﾄから設定構造体へｾｯﾄする
' 引  数：StringListClass   : 設定ﾌｧｲﾙの記述ﾘｽﾄ
'         T_SEMI_HsmsConfig : 設定構造体
' 戻　値：Long : 実行成否 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunGetConfigHsms(ByRef pList As StringListClass, ByRef typHsms As T_SEMI_HsmsConfig) As Long

    Dim lngRet  As Long
    Dim lngLp   As Long
    Dim lngPos  As Long
    Dim lngVal  As Long
    Dim strVal  As String
    Dim blnVal  As Boolean
    Dim intVal  As Integer
    Dim pOpal   As New OpalClass
    Dim pToken  As New StringListClass
    Dim pLine   As New StringListClass
    Dim pField  As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = CLng(E_SEMI_SessionConfigError.escs_oOther)
    
    If (pList Is Nothing) Then
        ' 参照ｴﾗｰ
        lngRet = CLng(E_SEMI_SessionConfigError.escs_oArgErr)
        GoTo ExitFunc
    End If
        
    ' 項目を列挙
    ' 先頭ﾊﾟﾗﾒｰﾀが1の項目は必須、2と3は条件により必須
    ' 0の項目は省略されてもｴﾗｰとしない項目(その場合、既定値扱いとなる)
    Call pToken.Clear
    Call pToken.Add("1," & MDEF_STR_ENT_CMODE)  ' Active/Passive
    Call pToken.Add("3," & MDEF_STR_ENT_LIP)    ' ﾛｰｶﾙIP設定
    Call pToken.Add("2," & MDEF_STR_ENT_RIP)    ' ﾘﾓｰﾄIP設定
    Call pToken.Add("0," & MDEF_STR_ENT_TCP)    ' TCP接続待ちﾀｲﾏｰ
    Call pToken.Add("0," & MDEF_STR_ENT_ITYPE)  ' 起動時挙動設定
    Call pToken.Add("0," & MDEF_STR_ENT_BTYPE)  ' 切断時挙動設定
    Call pToken.Add("0," & MDEF_STR_ENT_T5)     ' T5値
    Call pToken.Add("0," & MDEF_STR_ENT_T6)     ' T6値
    Call pToken.Add("0," & MDEF_STR_ENT_T7)     ' T7値
    Call pToken.Add("0," & MDEF_STR_ENT_T8)     ' T8値
    Call pToken.Add("0," & MDEF_STR_ENT_TLK)    ' ﾘﾝｸ値


    lngLp = 0
    Do While (lngLp < pList.Count)
        pLine.CommaText = pList.Strings(lngLp)
        
        If pToken.Count < 1 Then
            Exit Do
        End If
        
        lngPos = 0
        Do While (lngPos < pToken.Count)
            pField.CommaText = pToken.Strings(lngPos)
            
            If pField.Strings(1) = UCase(Trim(pLine.Strings(0))) Then
                
                Select Case UCase(Trim(pLine.Strings(0)))
                
                    Case MDEF_STR_ENT_CMODE     ' Active/Passive
                        blnVal = pOpal.CBoolDef(pLine.Strings(1))
                        typHsms.blnPassiveMode = blnVal
                        
                    Case MDEF_STR_ENT_LIP       ' ﾛｰｶﾙIP設定
                        intVal = InStr(1, pLine.Strings(1), ":", vbTextCompare)
                        If intVal = 0 Then
                            strVal = Trim(pLine.Strings(1))
                            lngVal = 0
                        Else
                            strVal = Trim(Left(pLine.Strings(1), (intVal - 1)))
                            lngVal = pOpal.CLngDef(Mid(pLine.Strings(1), (intVal + 1)), -1)
                        End If
                        If strVal <> "" Then
                            If pOpal.CheckInetAddrStr(strVal) <> 0 Or lngVal < 0 Then
                                lngRet = CLng(E_SEMI_SessionConfigError.escs_hLocalIP)    ' ﾛｰｶﾙIPｱﾄﾞﾚｽ不正
                                GoTo ExitFunc
                            End If
                            typHsms.strLocalIp = strVal
                            typHsms.lngLocalPort = lngVal
                        Else
                            typHsms.strLocalIp = ""
                            typHsms.lngLocalPort = 0
                        End If
                        
                    Case MDEF_STR_ENT_RIP       ' ﾘﾓｰﾄIP設定
                        intVal = InStr(1, pLine.Strings(1), ":", vbTextCompare)
                        If intVal = 0 Then
                            strVal = Trim(pLine.Strings(1))
                            lngVal = 0
                        Else
                            strVal = Trim(Left(pLine.Strings(1), (intVal - 1)))
                            lngVal = pOpal.CLngDef(Mid(pLine.Strings(1), (intVal + 1)), -1)
                        End If
                        If strVal <> "" Then
                            If pOpal.CheckInetAddrStr(strVal) <> 0 Or lngVal < 0 Then
                                lngRet = CLng(E_SEMI_SessionConfigError.escs_hRemoteIP)    ' ﾘﾓｰﾄIPｱﾄﾞﾚｽ不正
                                GoTo ExitFunc
                            End If
                            typHsms.strRemoteIP = strVal
                            typHsms.lngRemotePort = lngVal
                        Else
                            typHsms.strRemoteIP = ""
                            typHsms.lngRemotePort = 0
                        End If
                    
                    Case MDEF_STR_ENT_ITYPE     ' 起動時挙動設定
                        intVal = pOpal.CIntDef(pLine.Strings(1), -1)
                        If intVal < 0 Or 2 < intVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_hInitType)     ' 起動時挙動設定 範囲外
                            GoTo ExitFunc
                        End If
                        typHsms.intInitType = intVal
                        
                    Case MDEF_STR_ENT_BTYPE     ' 切断時挙動設定
                        intVal = pOpal.CIntDef(pLine.Strings(1), -1)
                        If intVal < 0 Or 2 < intVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_hBrakeType)    ' 切断時挙動設定 範囲外
                            GoTo ExitFunc
                        End If
                        typHsms.intBreakeType = intVal
                        
                    Case MDEF_STR_ENT_TCP       ' TCP接続待ちﾀｲﾏｰ
                        lngVal = pOpal.CLngDef(pLine.Strings(1), -1)
                        If lngVal < 0& Or 240000 < lngVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_hTimerTcp)    ' TCP接続待ちﾀｲﾏｰ 範囲外
                            GoTo ExitFunc
                        End If
                        typHsms.lngTimerTcp = lngVal
                    
                    Case MDEF_STR_ENT_T5        ' T5値
                        lngVal = pOpal.CLngDef(pLine.Strings(1))
                        If lngVal < 1000& Or 240000 < lngVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_hTimerT5)    ' T5ﾀｲﾏｰ 範囲外
                            GoTo ExitFunc
                        End If
                        typHsms.lngTimerT5 = lngVal
                    
                    Case MDEF_STR_ENT_T6        ' T6値
                        lngVal = pOpal.CLngDef(pLine.Strings(1))
                        If lngVal < 1000& Or 240000 < lngVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_hTimerT6)    ' T6ﾀｲﾏｰ 範囲外
                            GoTo ExitFunc
                        End If
                        typHsms.lngTimerT6 = lngVal
                    
                    Case MDEF_STR_ENT_T7        ' T7値
                        lngVal = pOpal.CLngDef(pLine.Strings(1))
                        If lngVal < 1000& Or 240000 < lngVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_hTimerT7)    ' T7ﾀｲﾏｰ 範囲外
                            GoTo ExitFunc
                        End If
                        typHsms.lngTimerT7 = lngVal
                    
                    Case MDEF_STR_ENT_T8        ' T8値
                        lngVal = pOpal.CLngDef(pLine.Strings(1))
                        If lngVal < 1000& Or 240000 < lngVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_hTimerT8)    ' T8ﾀｲﾏｰ 範囲外
                            GoTo ExitFunc
                        End If
                        typHsms.lngTimerT8 = lngVal
                    
                    Case MDEF_STR_ENT_TLK       ' ﾘﾝｸ値
                        lngVal = pOpal.CLngDef(pLine.Strings(1))
                        If lngVal < 0 Or 86400000 < lngVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_hTimerLink)    ' ﾘﾝｸﾀｲﾏｰ 範囲外
                            GoTo ExitFunc
                        End If
                        typHsms.lngTimerLink = lngVal
                        
                    Case Else
                        ' 矛盾したｴﾗｰ(上記TokenのAddをﾐｽ記述しない限り起きない)
                        lngRet = CLng(E_SEMI_SessionConfigError.escs_oItemInternal)
                        GoTo ExitFunc
                        
                End Select
                
                Call pToken.Delete(lngPos)
                Exit Do
            Else
                lngPos = lngPos + 1
            End If
        Loop
        
        lngLp = lngLp + 1
    Loop
    
    
    lngPos = 0
    Do While (lngPos < pToken.Count)
        pField.CommaText = pToken.Strings(lngPos)
        If pOpal.CIntDef(pField.Strings(0), 1) = 1 Then
            ' 必須項目が省略されている
            lngRet = CLng(E_SEMI_SessionConfigError.escs_oItemInsufficient)
            GoTo ExitFunc
        End If
        
        If pOpal.CIntDef(pField.Strings(0), 2) = 2 Then
            If Not typHsms.blnPassiveMode Then
                ' ActiveかつﾘﾓｰﾄIP設定なし
                lngRet = CLng(E_SEMI_SessionConfigError.escs_hItemInsufficient)
                GoTo ExitFunc
            End If
        End If
        
        If pOpal.CIntDef(pField.Strings(0), 3) = 3 Then
            If typHsms.blnPassiveMode Then
                ' fix_op Passiveﾓｰﾄﾞ時のﾛｰｶﾙIPｱﾄﾞﾚｽ/ﾎﾟｰﾄ指定を必須にするには以下を有効にする。
                ' (Winsockの仕様では必須ではない)
                ' PassiveかつﾛｰｶﾙIP設定なし
                'lngRet = CLng(E_SEMI_SessionConfigError.escs_hItemInsufficient)
                'GoTo ExitFunc
            End If
        End If
        
        lngPos = lngPos + 1
    Loop
    
    lngRet = 0
                    
ExitFunc:
    On Error GoTo 0
    zfunGetConfigHsms = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunGetConfigSecs
' 機  能：SECS型設定をﾘｽﾄから設定構造体へｾｯﾄする
' 引  数：StringListClass   : 設定ﾌｧｲﾙの記述ﾘｽﾄ
'         T_SEMI_SecsConfig : 設定構造体
' 戻　値：Long : 実行成否 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunGetConfigSecs(ByRef pList As StringListClass, ByRef typSecs As T_SEMI_SecsConfig) As Long

    Dim lngRet  As Long
    Dim lngLp   As Long
    Dim lngPos  As Long
    Dim lngVal  As Long
    Dim blnVal  As Boolean
    Dim intVal  As Integer
    Dim pOpal   As New OpalClass
    Dim pToken  As New StringListClass
    Dim pLine   As New StringListClass
    Dim pField  As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = CLng(E_SEMI_SessionConfigError.escs_oOther)
    
    If (pList Is Nothing) Then
        ' 参照ｴﾗｰ
        lngRet = CLng(E_SEMI_SessionConfigError.escs_oArgErr)
        GoTo ExitFunc
    End If
        
    ' 項目を列挙
    ' 先頭ﾊﾟﾗﾒｰﾀが1の項目は必須
    ' 0の項目は省略されてもｴﾗｰとしない項目(その場合、既定値扱いとなる)
    Call pToken.Clear
    Call pToken.Add("1," & MDEF_STR_ENT_COMPORT)    ' ﾎﾟｰﾄ番号
    Call pToken.Add("0," & MDEF_STR_ENT_BPS)        ' ﾎﾞｰﾚｰﾄ値（SECS-I規格に定義なし）
    Call pToken.Add("0," & MDEF_STR_ENT_CBIT)       ' ｷｬﾗｸﾀﾋﾞｯﾄ長（SECS-I規格では8）
    Call pToken.Add("0," & MDEF_STR_ENT_SBIT)       ' ｽﾄｯﾌﾟﾋﾞｯﾄ長（SECS-I規格では1）
    Call pToken.Add("0," & MDEF_STR_ENT_PBIT)       ' ﾊﾟﾘﾃｨﾀｲﾌﾟ（SECS-I規格ではﾊﾟﾘﾃｨ無）
    Call pToken.Add("0," & MDEF_STR_ENT_MODE)       ' Master/Slave
    Call pToken.Add("0," & MDEF_STR_ENT_TERM)       ' Eq/Host
    Call pToken.Add("0," & MDEF_STR_ENT_T1)         ' T1値
    Call pToken.Add("0," & MDEF_STR_ENT_T2)         ' T2値
    Call pToken.Add("0," & MDEF_STR_ENT_T4)         ' T4値
    Call pToken.Add("0," & MDEF_STR_ENT_RTY)        ' 再試行回数


    lngLp = 0
    Do While (lngLp < pList.Count)
        pLine.CommaText = pList.Strings(lngLp)
        
        If pToken.Count < 1 Then
            Exit Do
        End If
        
        lngPos = 0
        Do While (lngPos < pToken.Count)
            pField.CommaText = pToken.Strings(lngPos)
            
            If pField.Strings(1) = UCase(Trim(pLine.Strings(0))) Then
                
                Select Case UCase(Trim(pLine.Strings(0)))
                
                    Case MDEF_STR_ENT_COMPORT    ' ﾎﾟｰﾄ番号
                        intVal = pOpal.CIntDef(pLine.Strings(1))
                        If intVal < 1 Or 25 < intVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_sComPort)    ' ﾎﾟｰﾄ番号範囲外
                            GoTo ExitFunc
                        End If
                        typSecs.intComPort = intVal
                        
                    Case MDEF_STR_ENT_BPS        ' ﾎﾞｰﾚｰﾄ値（SECS-I規格に定義なし）
                        intVal = pOpal.CIntDef(pLine.Strings(1))
                        If intVal <> 300 And _
                           intVal <> 1200 And _
                           intVal <> 2400 And _
                           intVal <> 4800 And _
                           intVal <> 9600 And _
                           intVal <> 19200 Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_sBps)    ' Bps SEMI規格範囲外  (SEMI E4-0699 3.3 参照、19200はｵﾌﾟｼｮﾝである)
                            GoTo ExitFunc
                        End If
                        typSecs.intBps = intVal
                        
                    Case MDEF_STR_ENT_CBIT       ' ｷｬﾗｸﾀﾋﾞｯﾄ長（SECS-I規格では8）
                        intVal = pOpal.CIntDef(pLine.Strings(1))
                        If intVal <> 7 And intVal <> 8 Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_sCBit)    ' ｷｬﾗｸﾀﾋﾞｯﾄ範囲外
                            GoTo ExitFunc
                        End If
                        typSecs.intCBit = intVal
                        
                    Case MDEF_STR_ENT_SBIT       ' ｽﾄｯﾌﾟﾋﾞｯﾄ長（SECS-I規格では1）
                        intVal = pOpal.CIntDef(pLine.Strings(1))
                        If intVal <> 1 And intVal <> 2 Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_sSBit)    ' ｽﾄｯﾌﾟﾋﾞｯﾄ範囲外
                            GoTo ExitFunc
                        End If
                        typSecs.intSBit = intVal
                        
                    Case MDEF_STR_ENT_PBIT       ' ﾊﾟﾘﾃｨﾀｲﾌﾟ（SECS-I規格ではﾊﾟﾘﾃｨ無）
                        intVal = pOpal.CIntDef(pLine.Strings(1), -1)
                        If intVal <> 0 And intVal <> 1 And intVal <> 2 Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_sPBit)    ' ﾊﾟﾘﾃｨﾀｲﾌﾟ範囲外
                            GoTo ExitFunc
                        End If
                        typSecs.intPBit = intVal
                        
                    Case MDEF_STR_ENT_MODE        ' Master/Slave
                        blnVal = pOpal.CBoolDef(pLine.Strings(1))
                        typSecs.blnSlave = blnVal
                        
                    Case MDEF_STR_ENT_TERM       ' Eq/Host
                        blnVal = pOpal.CBoolDef(pLine.Strings(1))
                        typSecs.blnHost = blnVal
                        
                    Case MDEF_STR_ENT_T1          ' T1値
                        lngVal = pOpal.CLngDef(pLine.Strings(1))
                        If lngVal < 100& Or 10000& < lngVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_sTimerT1)    ' T1 範囲外
                            GoTo ExitFunc
                        End If
                        typSecs.lngTimerT1 = lngVal
                        
                    Case MDEF_STR_ENT_T2          ' T2値
                        lngVal = pOpal.CLngDef(pLine.Strings(1))
                        If lngVal < 200& Or 25000& < lngVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_sTimerT2)    ' T2 範囲外
                            GoTo ExitFunc
                        End If
                        typSecs.lngTimerT2 = lngVal
                        
                    Case MDEF_STR_ENT_T4          ' T4値
                        lngVal = pOpal.CLngDef(pLine.Strings(1))
                        If lngVal < 1000& Or 120000 < lngVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_sTimerT4)    ' T4 範囲外
                            GoTo ExitFunc
                        End If
                        typSecs.lngTimerT4 = lngVal
                        
                    Case MDEF_STR_ENT_RTY         ' 再試行回数
                        intVal = pOpal.CIntDef(pLine.Strings(1), -1)
                        If intVal < 0 Or 31 < intVal Then
                            lngRet = CLng(E_SEMI_SessionConfigError.escs_sRetryCount)    ' 再試行回数範囲外
                            GoTo ExitFunc
                        End If
                        typSecs.intRetryCount = intVal
                        
                    Case Else
                        ' 矛盾したｴﾗｰ(上記TokenのAddをﾐｽ記述しない限り起きない)
                        lngRet = CLng(E_SEMI_SessionConfigError.escs_oItemInternal)
                        GoTo ExitFunc
                        
                End Select
                
                Call pToken.Delete(lngPos)
                Exit Do
            Else
                lngPos = lngPos + 1
            End If
        Loop
        
        lngLp = lngLp + 1
    Loop
    
    
    lngPos = 0
    Do While (lngPos < pToken.Count)
        pField.CommaText = pToken.Strings(lngPos)
        If pOpal.CIntDef(pField.Strings(0), 1) <> 0 Then
            ' 必須項目が省略されている
            lngRet = CLng(E_SEMI_SessionConfigError.escs_oItemInsufficient)
            GoTo ExitFunc
        End If
        lngPos = lngPos + 1
    Loop
    
    lngRet = 0
                    
ExitFunc:
    On Error GoTo 0
    zfunGetConfigSecs = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SEMILIB_SessionConfigClear
' 機  能：ｾｯｼｮﾝ設定構造体の値を初期化する
' 引  数：T_SEMI_SessionConfigType : 構造体ﾃﾞｰﾀ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SEMILIB_SessionConfigClear(ByRef typConfig As T_SEMI_SessionConfigType)

    With typConfig

        ' 共通設定
        .blnType = False                '  ﾒﾃﾞｨｱﾀｲﾌﾟ False:SECS True:HSMS
        .lngCycle = 50                  '  処理ｸﾛｯｸ 1～1000ms
        .strName = "Default"            '  端末名称
        .strMDLN = "12001D"     ''"SCT."     ''' "SEFA."              '  <MDLN>             ''' martin 20170618
'        .strSOFTREV = "REV3.3"
        .strSOFTREV = App.Major & "." & App.Minor & "." & "230109" '"230322" 'zzz g_strSoftRevDate          ''' [softrev] ' 20230307 allen fix
'        .strSOFTREV = App.Major & "." & App.Minor & "." & g_strSoftRevDate          ''' [softrev] ' 20230307 allen fix
        .intSessionID = 0               '  ﾃﾞﾊﾞｲｽID/ｾｯｼｮﾝID  0x0000～0x7FFF
        .lngTimerT3 = 45000             '  T3値  1000～120000ms (一般的には45000ms)
        .lngTimerSeq = 0                '  会話間ﾀｲﾏｰ 0:OFF ～ 86400000ms (T9と呼ばれるSEMI規格にないもの)
        .intOpenTr = 0                  '  同時ｵｰﾌﾟﾝ可能なﾄﾗﾝｻﾞｸｼｮﾝ数制限 0～32767  0:無制限
        .blnSdInterLv = False           '  送信ｲﾝﾀｰﾘｰﾌﾞ許可  False:許可 True:禁止(ﾘﾌﾟﾗｲが必要な場合はﾘﾌﾟﾗｲを送信完了してからしかﾌﾟﾗｲﾏﾘを送信しない)
        .blnHistorySw = False           '  履歴SW False:OFF True:ON
        .strHistoryRoot = ""            '  履歴記録ﾙｰﾄ
        .intHistoryDay = 0              '  履歴記録日数 0:無制限～MaxInt

        ' SECS型 設定
        With .typSecsSet
            .intComPort = 1             '  ﾎﾟｰﾄ番号 1～25
            .intBps = 9600              '  ﾎﾞｰﾚｰﾄ値（SECS-I規格 300,1200,2400,4800,9600,19200、但し19200はｵﾌﾟｼｮﾝである)
            .intCBit = 8                '  ｷｬﾗｸﾀﾋﾞｯﾄ長（SECS-I規格では既定で8）7/8
            .intSBit = 1                '  ｽﾄｯﾌﾟﾋﾞｯﾄ長（SECS-I規格では既定で1）1/2
            .intPBit = 0                '  ﾊﾟﾘﾃｨﾀｲﾌﾟ（SECS-I規格では既定でﾊﾟﾘﾃｨ無）0:無 1:奇 2:偶
            .blnSlave = False           '  Master/Slave  False:Master True:Slave
            .blnHost = False            '  Eq/Host  False:Eq True:Host
            .lngTimerT1 = 500&          '  T1値  100～10000ms (一般的には500ms)
            .lngTimerT2 = 10000&        '  T2値  200～25000ms (一般的には10000ms)
            .lngTimerT4 = 45000         '  T4値  1000～120000ms (一般的には45000ms)
            .intRetryCount = 3          '  再試行回数 0～31 (一般的には3)
        End With

        ' HSMS型 設定
        With .typHsmsSet
            .blnPassiveMode = False     '  Active/Passive  False:Active端末 True:Passive端末
            .strLocalIp = ""            '  ﾛｰｶﾙIPｱﾄﾞﾚｽ設定  127.0.0.1等 (Passive時は必ず指定、Active時は無指定で自動解決)
            .lngLocalPort = 0           '  ﾛｰｶﾙIPﾎﾟｰﾄ設定 0～65535 (Passive時は必ず指定、Active時は無指定で自動解決)
            .strRemoteIP = "127.0.0.1"  '  ﾘﾓｰﾄIPｱﾄﾞﾚｽ設定 (Active時は必ず設定、Passive時は無指定で自動解決)
            .lngRemotePort = 5000&      '  ﾘﾓｰﾄIPﾎﾟｰﾄ設定 (Active時は必ず設定、Passive時は無指定で自動解決)
            .intInitType = 0            '  起動時挙動設定  0:待機 1:接続まで 2:ｾﾚｸﾄまで (SEMI定義なし、1と2は完了するまで繰り返し自動実施)
            .intBreakeType = 2          '  切断時挙動設定  0:待機 1:接続まで 2:ｾﾚｸﾄまで (SEMI定義なし、1と2は回復完了するまで繰り返し自動実施)
            .lngTimerTcp = 10000&       '  TCP接続待ちﾀｲﾏｰ 0～240000ms (SEMI規格にないもの、0:無限待ち)
            .lngTimerT5 = 10000&        '  T5値  1000～240000ms (一般的には10000ms)
            .lngTimerT6 = 5000&         '  T6値  1000～240000ms (一般的には5000ms)
            .lngTimerT7 = 10000&        '  T7値  1000～240000ms (一般的には10000ms)
            .lngTimerT8 = 5000&         '  T8値  1000～120000ms (一般的には5000ms)
            .lngTimerLink = 0&          '  ﾘﾝｸ値 0～86400000ms (SEMI規格に定義なし、0:自発的にﾘﾝｸ確認はしない)
        End With

        ' DLLﾛｸﾞ設定
        With .typDllLog
            .strRoot = ""               '  履歴ﾙｰﾄ
            .blnSw = False              '  記録ON/OFF  0:OFF 1:ON
            .intSize = 0                '  許容ｻｲｽﾞGB  0～1024  0:無制限(空き容量制限に依存)
            .intHis = 0                 '  履歴日数  0～365  0:無制限(空き容量制限に依存)
        End With

        ' ﾊﾞｲﾅﾘﾛｸﾞ設定
        With .typBinLog
            .strRoot = ""               '  履歴ﾙｰﾄ
            .blnSw = False              '  記録ON/OFF  0:OFF 1:ON
            .intSize = 0                '  許容ｻｲｽﾞGB  0～1024  0:無制限(空き容量制限に依存)
            .intHis = 0                 '  履歴日数  0～365  0:無制限(空き容量制限に依存)
        End With

        ' ﾃｷｽﾄﾛｸﾞ設定
        With .typTxtLog
            .strRoot = ""               '  履歴ﾙｰﾄ
            .blnSw = False              '  記録ON/OFF  0:OFF 1:ON
            .intSize = 0                '  許容ｻｲｽﾞGB  0～1024  0:無制限(空き容量制限に依存)
            .intHis = 0                 '  履歴日数  0～365  0:無制限(空き容量制限に依存)
        End With

    End With

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SEMILIB_SessionConfigLoad
' 機  能：ｾｯｼｮﾝ定義ﾌｧｲﾙの読み込み
' 引  数：String                   : 定義ﾌｧｲﾙへのﾌﾙﾊﾟｽ
'         T_SEMI_SessionConfigType : 設定ﾃﾞｰﾀ構造体 (必ず初期化します)
' 戻り値：Long : 実行結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SEMILIB_SessionConfigLoad(ByVal strFileName As String, ByRef typConfig As T_SEMI_SessionConfigType) As Long

    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim intLp       As Integer
    Dim intPos      As Integer
    Dim intTop      As Integer
    Dim strLine     As String
    Dim pOpal       As New OpalClass
    Dim pSCOM       As New ScomClass
    Dim pFile       As New StringListClass
    Dim pSSDef      As New StringListClass
    


    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = CLng(E_SEMI_SessionConfigError.escs_oOther)
    
    
    ' 引数ﾃﾞｰﾀ初期化
    Call SEMILIB_SessionConfigClear(typConfig)
    
    
    ' ﾌｧｲﾙの存在確認
    If Not pOpal.ExistFile(strFileName) Then
        ' ﾌｧｲﾙ指定の誤り
        lngRet = CLng(E_SEMI_SessionConfigError.escs_oFileRead)
        GoTo ExitFunc
    End If


    ' 読み込み判定
    If Not pFile.LoadFromFile(strFileName, True) Then
        ' ﾛｰﾄﾞ時の物理的ｴﾗｰ
        lngRet = CLng(E_SEMI_SessionConfigError.escs_oFileRead)
        GoTo ExitFunc
    End If
    
    
    ' ﾌﾙﾄﾘﾑ
    Call pFile.SetTrim
    
    
    ' 無効行の排除とｺﾒﾝﾄ以右の除去
    intTop = -1
    intLp = 0
    Do While intLp < pFile.Count
    
        strLine = pFile.Strings(intLp)
        If strLine = "" Or Left(strLine, 1) = MDEF_STR_REMARK Then
            ' ｺﾒﾝﾄ行
            Call pFile.Delete(intLp)
        Else
            intPos = InStr(1, strLine, MDEF_STR_REMARK, vbTextCompare)
            If 0 < intPos Then
                lngAns = pSCOM.KeyInStr(1, strLine, MDEF_STR_REMARK, MDEF_STR_DELIMITER1, MDEF_STR_DELIMITER2)
                If 0 < lngAns Then
                    ' 行の中程以降からのｺﾒﾝﾄ除去
                    strLine = Trim(Left(strLine, (lngAns - 1)))
                End If
            End If
        
            ' 設定の有効行として採用
            pFile.Strings(intLp) = Trim(strLine)
            
            If intTop < 0 Then
                strLine = UCase(Trim(strLine))
                If (strLine Like "[[]*[]]") Then
                    strLine = Mid(strLine, 2, Len(strLine) - 2)
                    If UCase(strLine) = MDEF_STR_SEC_SESSION Then
                        ' ｾｸｼｮﾝ記述行を記憶
                        intTop = intLp
                    End If
                End If
            End If
            intLp = intLp + 1
        End If
    Loop
    
    
    ' ｾｸｼｮﾝ有無判定
    If intTop < 0 Then
        ' ｾｸｼｮﾝなし
        lngRet = CLng(E_SEMI_SessionConfigError.escs_oFileStruct)
        GoTo ExitFunc
    End If

    
    ' ｾｸｼｮﾝ内容抽出
    intLp = 0
    Call pSSDef.Clear
    Do While intLp < pFile.Count
        strLine = pFile.Strings(intLp)
        If pSSDef.Count = 0 Then
            If UCase(strLine) = "[" & MDEF_STR_SEC_SESSION & "]" Then
                Call pSSDef.Add(strLine)
                intLp = intLp + 1
            Else
                ' Sessionｾｸｼｮﾝ以外のｾｸｼｮﾝで始まっている
                lngRet = CLng(E_SEMI_SessionConfigError.escs_oFileStruct)
                GoTo ExitFunc
            End If
        Else
            If Left(strLine, 1) <> "[" Then
                Call pSSDef.Add(strLine)
                intLp = intLp + 1
            Else
                Exit Do
            End If
        End If
    Loop
    Call pSSDef.Delete(0)
    Call pSSDef.SetTrim(True)    ' 行中の空白も除去


    ' Session記述確認
    If pSSDef.Count < 1 Then
        ' 足りない
        lngRet = CLng(E_SEMI_SessionConfigError.escs_oFileStruct)
        GoTo ExitFunc
    End If
    
    
    ' Session定義検証(例外や設定不正の場合、ｴﾗｰを発する)
    lngAns = zfunGetConfigCom(pSSDef, typConfig)
    If lngAns <> 0 Then
        ' 共通設定部のｴﾗｰ
        lngRet = lngAns
        GoTo ExitFunc
    End If
    
    If Not typConfig.blnType Then
        ' SECS型の定義検証
        lngAns = zfunGetConfigSecs(pSSDef, typConfig.typSecsSet)
        If lngAns <> 0 Then
            ' SECS型の設定ｴﾗｰ
            lngRet = lngAns
            GoTo ExitFunc
        End If
    Else
        ' HSMS型の定義検証
        lngAns = zfunGetConfigHsms(pSSDef, typConfig.typHsmsSet)
        If lngAns <> 0 Then
            ' HSMS型の設定ｴﾗｰ
            lngRet = lngAns
            GoTo ExitFunc
        End If
    End If
        
    ' 総合判定
    lngAns = SEMILIB_SessionConfigCheck(typConfig)
    If lngAns <> 0 Then
        ' 何らかのｴﾗｰあり
        lngRet = lngAns
        GoTo ExitFunc
    End If
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    SEMILIB_SessionConfigLoad = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
    Call GS_LogError("SEMILIB_SessionConfigLoad: exception occurred", Err.Number, Err.Source, Err.Description)
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SEMILIB_GetSerialID
' 機  能：呼び出し毎に任意の長整数を返す
' 戻り値：Long : ｼﾘｱﾙ値
' 備  考：取得した値は配列やﾏﾙﾁｲﾝｽﾀﾝｽのﾃﾞｰﾀを特定する為のｷｰとして利用する。
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SEMILIB_GetSerialID() As Long

    Static lngSerial    As Long
    
    
    If lngSerial < &HFFFFFFFF Then
        lngSerial = 1                   ' 負の値処理用(1へ矯正)
    
    ElseIf lngSerial = &HFFFFFFFF Then
        lngSerial = 1                   ' 負の値処理用(1へ矯正)
    
    ElseIf lngSerial < &H7FFFFFFF Then
        lngSerial = lngSerial + 1&      ' 正の値処理用(inc)
    
    ElseIf lngSerial = &H7FFFFFFF Then
        lngSerial = 1                   ' 正の値処理用(正→正ﾘｾｯﾄ)
    End If
    
    SEMILIB_GetSerialID = lngSerial

End Function

