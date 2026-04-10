VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "EventsLogClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ﾃｷｽﾄｲﾍﾞﾝﾄﾛｸﾞ機能提供ｸﾗｽﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：EventsLogClass.cls
' ﾌｧｲﾙの説明：動作ｲﾍﾞﾝﾄのﾛｷﾞﾝｸﾞを行うためのものである。
'
'                       FirstRev.   2007/12/01 設計
'                       Rev 00      2007/12/12 ﾘﾘｰｽ
'                       Rev 01      2009/01/05 ﾐﾘ秒ﾓｰﾄﾞ追加
'                       Rev 02      2009/01/21 ﾊﾞｰｼﾞｮﾝ整合
'                       Rev 03      2009/02/09 By T.Tometsuka. 標準ｸﾗｽ化
'                       Rev 04      2009/04/06 By T.Tometsuka. ｴﾗｰ対策強化
'                       Rev 05      2009/04/13 By H.Tokieda.   ｴﾗｰﾌﾟﾛﾊﾟﾃｨを追加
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


' 本ｸﾗｽでは、以下の様式にてﾃｷｽﾄﾀｲﾌﾟのﾛｸﾞ記録機能を提供します。
'
' 【使い方】
'    ｻﾝﾌﾟﾙｺｰﾄﾞを開発者に要求してください。
'
' ↓生成されるﾛｸﾞﾌｧｲﾙのﾌｫｰﾏｯﾄです。

'+-----------------------------------------------------------------------------+
'| ■[ｱﾌﾟﾘｹｰｼｮﾝ名] Text Logging -Ver.[ｱﾌﾟﾘｹｰｼｮﾝのﾊﾞｰｼﾞｮﾝ]-                     |
'|   + App Name     = [TitleTextﾌﾟﾛﾊﾟﾃｨ値]                                     |
'|   + Start  Time  = yy/mm/dd hh:nn:ss                                        |
'|   + Latest Time  = yy/mm/dd hh:nn:ss                                        |
'|   + Latest Index = 12345/67890                                              |
'+-----+-----------------+-+---------------------------------------------------+
'|Index|   Date / Time   |F| [LabelTextﾌﾟﾛﾊﾟﾃｨ値]                              |
'+-----+-----------------+-+---------------------------------------------------+
'|00001|yy/mm/dd hh:nn:ss|*|1行のみの場合の記録(ﾏｰｸ付き)
'|00002|yy/mm/dd hh:nn:ss|*|ﾘｽﾄ構造を持つ場合の記録1行目
'|     |                 | |  ﾘｽﾄ構造を持つ場合の記録2行目(ｲﾝﾃﾞﾝﾄは文字に含んでおく事)
'|     |                 | |    ﾘｽﾄ構造を持つ場合の記録3行目(ｲﾝﾃﾞﾝﾄは文字に含んでおく事)
'|     |                 | |    *** ...
'|     |                 | |  *** ...
'|     |                 | |  *** ...
'|     |                 | |  *** ...
'|     |                 | |  ﾘｽﾄ構造を持つ場合の記録最終行(ｲﾝﾃﾞﾝﾄは文字に含んでおく事)
'|00003|yy/mm/dd hh:nn:ss| |1行のみの場合の記録(ﾏｰｸなし)
'+-----+-----------------+-+


' ---------------------------------------------------------------------------
' 内部用 宣言領域
' ---------------------------------------------------------------------------

' 定数定義
Private Const MDEF_FILE_ERR_RETRY   As Long = 10            ' ｴﾗｰ時のﾘｶﾊﾞﾘ再試行上限
Private Const MDEF_LOG_VERSION      As String = "0.00"      ' ﾛｸﾞﾓｼﾞｭｰﾙのﾊﾞｰｼﾞｮﾝ
Private Const MDEF_RECORD_INDEX     As Long = 5             ' ｲﾝﾃﾞｯｸｽ格納ﾚｺｰﾄﾞ番号
Private Const MDEF_OFFSET_INDEX     As Long = 9             ' ｵﾌｾｯﾄﾚｺｰﾄﾞ番号
Private Const MDEF_HISTORY_MIN      As Long = 1             ' 履歴ﾌｧｲﾙ最小数
Private Const MDEF_RECORD_MIN       As Long = 1             ' 最小ﾚｺｰﾄﾞ番号
Private Const MDEF_RECORD_DEFAULT   As Long = 1000          ' ﾃﾞﾌｫﾙﾄ最大ﾚｺｰﾄﾞ番号
Private Const MDEF_ERROR_FILE_NO    As Long = -1            ' ｴﾗｰﾌｧｲﾙ番号
Private Const MDEF_DEFAULT_FILE     As String = "TEXTLOG"   ' 初期化時のﾃﾞﾌｫﾙﾄﾌｧｲﾙ名
Private Const MDEF_MARK_CHARACTOR   As String = "*"         ' ﾏｰｸﾚｺｰﾄﾞのｷｬﾗｸﾀ



'0         1         2         3         4         5         6         7         8
'012345678901234567890123456789012345678901234567890123456789012345678901234567890
'+-----------------------------------------------------------------------------+CRLF
'| ■Application name Event Logging -Ver.01.00-                                |
'|   + App Name     = This line is Application name comments                   |
'|   + Start  Time  = yy/mm/dd hh:nn:ss                                        |
'|   + Latest Time  = yy/mm/dd hh:nn:ss                                        |
'|   + Latest Index = 12345/67890                                              |
'+-----+-----------------+-+---------------------------------------------------+
'|Index|   Date / Time   |F| Event Message                                     |
'+-----+-----------------+-+---------------------------------------------------+
'|nnnnn|yy/mm/dd hh:nn:ss| |先頭
'|     |                 | |中間
'|     |                 | |最終
'+-----+-----------------+-+
Private Type TTxLogLidx1
    Msg         As String * 77
    CRLF        As String * 3
End Type

Private Type TTxLogLidx2
    Msg1        As String * 6   ' "|   + "
    Item        As String * 13  ' "App Name     "
    Msg2        As String * 2   ' "= "
    Value       As String * 56  ' "This line is Application name comments                  "
    CRLF        As String * 3   ' "|"
End Type

Private Type TTxLogLidx3
    Msg1        As String * 1   ' "|"
    Idx         As String * 5   ' "Index"
    Msg2        As String * 1   ' "|"
    Date        As String * 17  ' "yy/mm/dd hh:nn:ss"
    Msg3        As String * 1   ' "|"
    Err         As String * 1   ' ﾏｰｸ
    Msg4        As String * 1   ' "|"
End Type


Private FmstrLoggingPathName        As String               ' ﾌｫﾙﾀﾞ名
Private FmstrLoggingFileName        As String               ' ﾌｧｲﾙ名
Private FmstrTitleText              As String               ' ﾛｸﾞﾀｲﾄﾙ名
Private FmstrLabelText              As String               ' ﾗﾍﾞﾙｺﾒﾝﾄ
Private FmlngRecordMax              As Long                 ' 最大ﾚｺｰﾄﾞ番号(Max:99999)
Private FmlngRecordNow              As Long                 ' 最新ﾚｺｰﾄﾞ番号
Private FmlngHistoryMax             As Long                 ' 履歴ﾌｧｲﾙ最大数
Private FmlngHistoryNow             As Long                 ' 履歴ﾌｧｲﾙ番号
Private FmblnMsecMode               As Boolean              ' ﾐﾘ秒記録ﾓｰﾄﾞ
Private FmblnFileErrRetry           As Boolean              ' ﾌｧｲﾙｼｽﾃﾑ異常かつ再試行10回失敗後、最初から再試行するかどうかのﾌﾗｸﾞ
'       ↑既定値では(従来互換とする為)再試行させます。

Private mtypLoggingIndex            As TTxLogLidx2          ' ｲﾝﾃﾞｯｸｽ
Private mstrHistoryFileName         As String               ' 履歴ﾌｧｲﾙ名
Private mblnEnabled                 As Boolean              ' ﾛｸﾞ動作中ﾌﾗｸﾞ
Private mlngFileNumber              As Long                 ' ﾌｧｲﾙ番号
Private mlngHistoryRefreshCount     As Long                 ' 履歴ﾌｧｲﾙ更新処理回数
Private mdtmLogStart                As Date                 ' ﾛｸﾞ開始時間
Private mclsOpal                    As New OpalClass        ' 最適化ｸﾗｽ

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：EventLogPut
' 機　能：ﾛｸﾞ書き込み
' 引　数：String :ﾛｸﾞ文字列
'         Boolean:ｴﾗｰﾌﾗｸﾞ
' 戻り値：Boolean:実行成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function EventLogPut(ByVal strLogMsg As String, ByVal blnError As Boolean) As Boolean
        
        
    Call Err.Clear
    On Error GoTo ErrFunc
    
    EventLogPut = False
    
    ' ロギング中？
    If Not mblnEnabled Then
        GoTo ExitFunc
    End If
    
    If mlngHistoryRefreshCount > 0 Then
    
        mlngHistoryRefreshCount = mlngHistoryRefreshCount - 1   ' ログ履歴ファイル更新処理回数(10回)
        
        ' ログ履歴ファイル処理を実施
        If mfunLogFileRenew() Then
        
            ' １レコード目から保存する
            FmlngRecordNow = FmlngRecordMax
            
            ' 初期化が正常のときは復旧したことをロギング
            If Not mfunSetLogSingle("History recovery. (" & Format$(mlngHistoryRefreshCount, "0") & ")", False) Then
                GoTo ExitFunc
            End If
            
            mlngHistoryRefreshCount = 0
            
        ElseIf mlngHistoryRefreshCount = 0 Then
        
            ' ログ履歴処理が失敗した時は、エラーをロギング
            If Not mfunSetLogSingle("History recovery fail.", True) Then
                GoTo ExitFunc
            End If
        End If
    End If
    
    ' エラー発生中？
    If mlngFileNumber = MDEF_ERROR_FILE_NO Then
        If FmblnFileErrRetry Then
            ' 最度、初期化実施
            If Not mfunInitLogFile() Then
                GoTo ExitFunc
            End If
            
            ' 初期化が正常のときは復旧したことをロギング
            If Not mfunSetLogSingle("Error recovery.", False) Then
                GoTo ExitFunc
            End If
        Else
            GoTo ErrFunc
        End If
    End If
    
    'ログ保存
    If Not mfunSetLogSingle(strLogMsg, blnError) Then
        GoTo ExitFunc
    End If
    
    'ログ保存正常終了
    EventLogPut = True

ExitFunc:
    On Error GoTo 0
Exit Function

ErrFunc:
    Call zsubCloseFile
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：EventLogPutEx
' 機　能：ﾛｸﾞ書き込みﾘｽﾄ対応版
' 引　数：StringListClass:ﾛｸﾞﾘｽﾄ
'         Boolean        :ｴﾗｰﾌﾗｸﾞ
' 戻り値：Boolean:実行成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function EventLogPutEx(lstLog As StringListClass, ByVal blnError As Boolean) As Boolean
        
        
    Call Err.Clear
    On Error GoTo ErrFunc
    
    EventLogPutEx = False
    
    If (lstLog Is Nothing) Then
        GoTo ExitFunc
    Else
        If lstLog.Count < 1 Then
            GoTo ExitFunc
        End If
    End If
    
    ' ロギング中？
    If Not mblnEnabled Then
        GoTo ExitFunc
    End If
    
    If mlngHistoryRefreshCount > 0 Then
    
        mlngHistoryRefreshCount = mlngHistoryRefreshCount - 1   ' ログ履歴ファイル更新処理回数(10回)
        
        ' ログ履歴ファイル処理を実施
        If mfunLogFileRenew() Then
        
            ' １レコード目から保存する
            FmlngRecordNow = FmlngRecordMax
            
            ' 初期化が正常のときは復旧したことをロギング
            If Not mfunSetLogSingle("History recovery. (" & Format$(mlngHistoryRefreshCount, "0") & ")", False) Then
                GoTo ExitFunc
            End If
            
            mlngHistoryRefreshCount = 0
            
        ElseIf mlngHistoryRefreshCount = 0 Then
        
            ' ログ履歴処理が失敗した時は、エラーをロギング
            If Not mfunSetLogSingle("History recovery fail.", True) Then
                GoTo ExitFunc
            End If
        End If
    End If
    
    ' エラー発生中？
    If mlngFileNumber = MDEF_ERROR_FILE_NO Then
        If FmblnFileErrRetry Then
            ' 最度、初期化実施
            If Not mfunInitLogFile() Then
                GoTo ExitFunc
            End If
            
            ' 初期化が正常のときは復旧したことをロギング
            If Not mfunSetLogSingle("Error recovery.", False) Then
                GoTo ExitFunc
            End If
        Else
            GoTo ErrFunc
        End If
    End If
    
    'ログ保存
    If Not mfunSetLogList(lstLog, blnError) Then
        GoTo ExitFunc
    End If
    
    'ログ保存正常終了
    EventLogPutEx = True
    
ExitFunc:
    On Error GoTo 0
Exit Function

ErrFunc:
    Call zsubCloseFile
GoTo ExitFunc

End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：FileErrRetry
' 出   力：ﾌｧｲﾙ操作ｴﾗｰからの復帰10回繰り返し再試行を許可するかどうか
' ===========================================================================
Public Property Get FileErrRetry() As Boolean
    
    FileErrRetry = FmblnFileErrRetry
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：FileErrRetry
' 入   力：ﾌｧｲﾙ操作ｴﾗｰからの復帰10回繰り返し再試行を許可するかどうか
' ===========================================================================
Public Property Let FileErrRetry(ByVal blnMode As Boolean)
    
    If FmblnFileErrRetry <> blnMode Then
        If mblnEnabled Then
            Call mfunSetLogSingle("FileErrRetry mode change. [" & Trim(CStr(blnMode)) & "]", False)
        End If
    
        FmblnFileErrRetry = blnMode
    End If
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：HistoryMax
' 引   数：なし
' 入   力：なし
' 出   力：Long:最大履歴番号
' ===========================================================================
Public Property Get HistoryMax() As Long

    HistoryMax = FmlngHistoryMax

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：HistoryMax
' 引   数：なし
' 入   力：Long:最大履歴番号
' 出   力：なし
' ===========================================================================
Public Property Let HistoryMax(ByVal lngMaxHistory As Long)

    'イベントログ中は変更不可
    If mblnEnabled Then
        Exit Property
    End If
    
    '最小値より小さくなる事は禁止
    If lngMaxHistory <= MDEF_HISTORY_MIN Then
        Exit Property
    End If
    
    '最大ログ履歴ファイル数格納
    FmlngHistoryMax = lngMaxHistory

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LogFileName
' 引   数：なし
' 入   力：なし
' 出   力：String:ﾛｸﾞﾌｧｲﾙ名
' ===========================================================================
Public Property Get LogFileName() As String

    LogFileName = FmstrLoggingFileName

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LogFileName
' 引   数：なし
' 入   力：String:ﾛｸﾞﾌｧｲﾙ名
' 出   力：なし
' ===========================================================================
Public Property Let LogFileName(ByVal strFilename As String)
    
    Dim lngPoint    As Long
    
    ' イベントログ中は変更不可
    If mblnEnabled Then
        Exit Property
    End If
    
    ' ファイル名なしは禁止
    If Trim$(strFilename) = vbNullString Then
        Exit Property
    End If
    
    ' 拡張子がついているかを判断
    lngPoint = InStr(strFilename, ".")
    
    ' 拡張子のみは禁止
    If lngPoint = 1 Then
        Exit Property
    End If
    
    If lngPoint > 0 Then
        'ファイル名格納
        FmstrLoggingFileName = strFilename
        mstrHistoryFileName = Left$(strFilename, lngPoint - 1)
    Else
        FmstrLoggingFileName = strFilename & ".LOG"
        mstrHistoryFileName = strFilename
    End If

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LogLabel
' 引   数：なし
' 入   力：なし
' 出   力：String:ﾛｸﾞのﾗﾍﾞﾙ文字列
' ===========================================================================
Public Property Get LogLabel() As String

    LogLabel = FmstrLabelText

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LogLabel
' 引   数：なし
' 入   力：String:ﾛｸﾞのﾗﾍﾞﾙ文字列
' 出   力：なし
' ===========================================================================
Public Property Let LogLabel(ByVal strText As String)

    'イベントログ中は変更不可
    If mblnEnabled Then
        Exit Property
    End If
    
    'ラベル名称
    FmstrLabelText = strText
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LogMSec
' 引   数：なし
' 入   力：なし
' 出   力：ﾐﾘ秒記録ﾓｰﾄﾞ設定値
' ===========================================================================
Public Property Let LogMSec(ByVal blnMode As Boolean)

    FmblnMsecMode = blnMode
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LogMSec
' 引   数：なし
' 入   力：なし
' 出   力：ﾐﾘ秒記録ﾓｰﾄﾞ設定値
' ===========================================================================
Public Property Get LogMSec() As Boolean

    LogMSec = FmblnMsecMode
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LogPathName
' 引   数：なし
' 入   力：なし
' 出   力：String:ﾛｸﾞﾊﾟｽ名
' ===========================================================================
Public Property Get LogPathName() As String

    LogPathName = FmstrLoggingPathName

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LogPathName
' 引   数：なし
' 入   力：String:ﾛｸﾞﾊﾟｽ名
' 出   力：なし
' ===========================================================================
Public Property Let LogPathName(ByVal strFolderName As String)

    ' イベントログ中は変更不可
    If mblnEnabled Then
        Exit Property
    End If
    
    ' フォルダー名なしは禁止
    If Trim(strFolderName) = vbNullString Then
        Exit Property
    End If
    
    'フォルダー名格納
    FmstrLoggingPathName = Trim(strFolderName)
    
    ' \がついているかを判断
    If Right(FmstrLoggingPathName, 1) <> "\" Then
        FmstrLoggingPathName = FmstrLoggingPathName & "\"
    End If
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LogStart
' 機　能：ﾛｸﾞ機能を開始する
' 引　数：なし
' 戻り値：Boolean:実行成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LogStart(Optional blnMark As Boolean = False) As Boolean

    Call Err.Clear
    On Error GoTo ErrFunc
    
    LogStart = False
    
    'イベントログ開始中？
    If mblnEnabled Then
        GoTo ExitFunc
    End If
    
    'イベントログ開始フラグ
    mblnEnabled = True
    
    ' ロギング開始時間
    mdtmLogStart = Now
    
    ' イベントログファイル初期化処理
    If Not mfunInitLogFile() Then
        GoTo ExitFunc
    End If
    
    'イベントログ起動ロギング
    Call EventLogPut("Event log start by Func:LogStart.", blnMark)
        
    LogStart = True

ExitFunc:
    On Error GoTo 0
Exit Function

ErrFunc:
    Call zsubCloseFile
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LogStop
' 機　能：ﾛｸﾞ機能を停止する
' 引　数：なし
' 戻り値：Boolean:実行成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LogStop() As Boolean

    On Error Resume Next

    'イベントログ開始中？
    If Not mblnEnabled Then
        GoTo ExitFunc
    End If

    LogStop = False
    
    'イベントログ停止ロギング
    Call EventLogPut("Event log stop by Func:LogStop.", False)
    
    'イベントログ停止
    mblnEnabled = False
    
    LogStop = True
    
ExitFunc:
    Call zsubCloseFile
    On Error GoTo 0
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：TitleText
' 引   数：なし
' 入   力：なし
' 出   力：String:ﾀｲﾄﾙ文字列
' ===========================================================================
Public Property Get TitleText() As String

    TitleText = FmstrTitleText
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：TitleText
' 引   数：なし
' 入   力：String:ﾀｲﾄﾙ文字列
' 出   力：なし
' ===========================================================================
Public Property Let TitleText(ByVal strText As String)

    If mblnEnabled Then
        Exit Property
    End If

    FmstrTitleText = strText
    
End Property

' ---------------------------------------------------------------------------
' 関数名：mfunInitLogFile
' 機　能：ﾛｷﾞﾝｸﾞ初期化
' 引　数：なし
' 戻り値：Boolean:実行成否
' ---------------------------------------------------------------------------
Private Function mfunInitLogFile() As Boolean

    Dim lngFileNo       As Long


    On Error GoTo mfunInitLogFile_Err

    mfunInitLogFile = False

    If Trim(FmstrLoggingFileName) = vbNullString Then
        GoTo ExitFunc
    End If

    If mlngFileNumber <> MDEF_ERROR_FILE_NO Then
        GoTo ExitFunc
    End If

    lngFileNo = FreeFile

    Open FmstrLoggingPathName & FmstrLoggingFileName For Binary Access Read Write As #lngFileNo

    mlngFileNumber = lngFileNo

    If Not mfunGetFileIndex(FmlngHistoryNow, FmlngRecordNow) Then
        GoTo ExitFunc
    End If

    If Not mfunSetFileIndex() Then
        GoTo ExitFunc
    End If

    mfunInitLogFile = True

ExitFunc:
    On Error GoTo 0
Exit Function


mfunInitLogFile_Err:
    Call zsubCloseFile
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：mfunLogFileRenew
' 機　能：履歴ﾌｧｲﾙ更新処理
' 引　数：なし
' 戻り値：Boolean:実行成否
' ---------------------------------------------------------------------------
Private Function mfunLogFileRenew() As Boolean
    
    Dim strFilename     As String
    Dim lngFileNo       As Long
    
    
    On Error GoTo mfunLogFileRenew_Err
    
    mfunLogFileRenew = False

    ' ログファイルを一旦クローズする
    If mlngFileNumber <> MDEF_ERROR_FILE_NO Then
        Close #mlngFileNumber
    End If
    
    ' ファイル番号クリア
    mlngFileNumber = MDEF_ERROR_FILE_NO
    
    ' 履歴ファイル名を取得する（サイクリックファイル）
    strFilename = mstrHistoryFileName & "_" & Format$(FmlngHistoryNow, "00") & ".LOG"
    
    ' 履歴ファイル移動処理
    If Not mfunFileRename(FmstrLoggingPathName, FmstrLoggingFileName, strFilename) Then
        GoTo ExitFunc
    End If
    
    'ファイル番号取得
    lngFileNo = FreeFile
    
    'ログファイルＯＰＥＮ
    Open FmstrLoggingPathName & FmstrLoggingFileName For Binary Access Read Write As #lngFileNo
    
    ' ファイルオープンできればファイル番号決定
    mlngFileNumber = lngFileNo
    
    ' ファイルヘッダー部作成
    If Not mfunSetFileIndex() Then
        GoTo ExitFunc
    End If
        
    ' 処理正常終了
    mfunLogFileRenew = True

ExitFunc:
    On Error GoTo 0
Exit Function
    
    
mfunLogFileRenew_Err:
    Call zsubCloseFile
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：mfunGetFileIndex
' 機　能：ｲﾝﾃﾞｯｸｽﾚｺｰﾄﾞ取得
' 引　数：Long:履歴番号
'         Long:ｲﾝﾃﾞｯｸｽ番号
' 戻り値：Boolean:実行成否
' ---------------------------------------------------------------------------
Private Function mfunGetFileIndex(ByRef lngHistoryNo As Long, ByRef lngIndexNo As Long) As Boolean

    Dim typLIdx     As TTxLogLidx2
    Dim strIdx      As String
    Dim strIdx1     As String
    
    
    On Error GoTo mfunGetFileIndex_Err
    
    mfunGetFileIndex = False
    lngIndexNo = 0
    
    ' アクセス可能？
    If mlngFileNumber = MDEF_ERROR_FILE_NO Then
        GoTo ExitFunc
    End If
    
    ' ｲﾝﾃﾞｯｸｽﾚｺｰﾄﾞの取り出し
    Get #mlngFileNumber, (MDEF_RECORD_INDEX * Len(typLIdx)) + 1&, typLIdx
    strIdx = Trim(typLIdx.Value) & Space$(11)
    
    ' ログ履歴ファイル番号取得
    strIdx1 = Mid(strIdx, 1, 5)
    If IsNumeric(strIdx1) Then
        lngHistoryNo = CLng(strIdx1)
    Else
        lngHistoryNo = FmlngHistoryMax
    End If
    
    ' インデックス番号取得
    strIdx1 = Mid(strIdx, 7, 5)
    If IsNumeric(strIdx1) Then
        lngIndexNo = CLng(strIdx1)
    Else
        lngIndexNo = FmlngRecordMax
    End If
    
    mfunGetFileIndex = True
    
ExitFunc:
    On Error GoTo 0
Exit Function
    
    
mfunGetFileIndex_Err:
    Call zsubCloseFile
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：mfunFileRename
' 機　能：ﾌｧｲﾙ名の置換処理
' 引　数：String:ﾊﾟｽ
'         String:元ﾌｧｲﾙ名
'         String:変更後ﾌｧｲﾙ名
' 戻り値：Boolean:実行成否
' ---------------------------------------------------------------------------
Private Function mfunFileRename(ByVal strFolderName As String, _
                                ByVal strSrcFileName As String, _
                                ByVal strDesFileName As String) As Boolean
    Dim strSrcPath As String
    Dim strDesPath As String
    
    
    On Error GoTo mfunFileRename_Err

    mfunFileRename = False
    
    ' パス取得
    strSrcPath = strFolderName & strSrcFileName
    strDesPath = strFolderName & strDesFileName
    
    ' 変更元ファイルの存在を確認
    If Dir$(strSrcPath, vbNormal) = vbNullString Then
        GoTo ExitFunc
    End If
    
    ' 変更先ファイルの存在を確認
    If Dir$(strDesPath, vbNormal) <> vbNullString Then
        ' 変更先ファイルを削除
        Call Kill(strDesPath)
        ' 変更先ファイルの存在がまだあれば失敗
        If Dir$(strDesPath, vbNormal) <> vbNullString Then
            GoTo ExitFunc
        End If
    End If
                                 
    ' 変更元ファイルを変更先ファイルへリネーム
    Name strSrcPath As strDesPath
    
    ' 変更先ファイルの存在を確認(正常にリネームされているか)
    If Dir$(strDesPath, vbNormal) = vbNullString Then
        GoTo ExitFunc
    End If
        
    ' 変更元ファイルの存在がまだあれば失敗
    If Dir$(strSrcPath, vbNormal) <> vbNullString Then
        GoTo ExitFunc
    End If
    
    ' ファイル名変更処理成功
    mfunFileRename = True

ExitFunc:
    On Error GoTo 0
Exit Function

mfunFileRename_Err:
    Call zsubCloseFile
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：mfunIndexInc
' 機　能：ｲﾝﾃﾞｯｸｽ番号の歩進処理
' 引　数：Long:ｲﾝﾃﾞｯｸｽ値
'         Long:最小値
'         Long:最大値
'         Long:歩進ｽﾃｯﾌﾟ
' 戻り値：Long:結果値
' ---------------------------------------------------------------------------
Private Function mfunIndexInc(ByVal lngIndex As Long, ByVal lngMin As Long, ByVal lngMax As Long, ByVal lngStep As Long) As Long
    
    ' 最大値最小値に制限する
    Select Case lngIndex
        Case Is > lngMax
            lngIndex = lngMax
        Case Is < lngMin
            lngIndex = lngMin
    End Select
    
    ' インクリメントする
    mfunIndexInc = lngIndex + lngStep
    
    ' サイクリック処理
    Select Case mfunIndexInc
        Case Is > lngMax
            mfunIndexInc = mfunIndexInc - lngMax + lngMin - 1
        Case Is < lngMin
            mfunIndexInc = mfunIndexInc + lngMax - lngMin + 1
    End Select
    
End Function

' ---------------------------------------------------------------------------
' 関数名：mfunSetFileIndex
' 機　能：ｲﾝﾃﾞｯｸｽﾚｺｰﾄﾞ書き込み
' 引　数：なし
' 戻り値：Boolean:実行成否
' ---------------------------------------------------------------------------
Private Function mfunSetFileIndex() As Boolean

    Dim typLIdx     As TTxLogLidx1
    Dim strTitle    As String
    
    
    On Error GoTo mfunSetFileIndex_Err
    
    mfunSetFileIndex = False

    If mlngFileNumber = MDEF_ERROR_FILE_NO Then
        GoTo ExitFunc
    End If
    
    With App
        strTitle = .Title & " Version " & .Major & "." & .Minor & "." & .Revision
    End With
    
    typLIdx.CRLF = "+" & vbCrLf
    typLIdx.Msg = "+" & String(76, "-")
    Put #mlngFileNumber, 1, typLIdx
    
    typLIdx.CRLF = "|" & vbCrLf
    typLIdx.Msg = "| ■ " & FmstrTitleText & " -Ver." & MDEF_LOG_VERSION & "-"
    Put #mlngFileNumber, , typLIdx
    
    mtypLoggingIndex.Item = "App Name"
    mtypLoggingIndex.Value = strTitle
    Put #mlngFileNumber, , mtypLoggingIndex
    
    mtypLoggingIndex.Item = "Start  Time"
    mtypLoggingIndex.Value = Format(mdtmLogStart, "yy/mm/dd hh:nn:ss")
    Put #mlngFileNumber, , mtypLoggingIndex
    
    mtypLoggingIndex.Item = "Latest Time"
    mtypLoggingIndex.Value = Format(Now, "yy/mm/dd hh:nn:ss")
    Put #mlngFileNumber, , mtypLoggingIndex
    
    mtypLoggingIndex.Item = "Latest Index"
    mtypLoggingIndex.Value = vbNullString
    Put #mlngFileNumber, , mtypLoggingIndex
                    
    typLIdx.CRLF = "+" & vbCrLf
    typLIdx.Msg = "+-----+-----------------+-+" & String(50, "-")
    Put #mlngFileNumber, , typLIdx
    
    typLIdx.CRLF = "|" & vbCrLf
    typLIdx.Msg = "|Index|   Date / Time   |F| " & FmstrLabelText & Space(50)
    Put #mlngFileNumber, , typLIdx

    typLIdx.CRLF = "+" & vbCrLf
    typLIdx.Msg = "+-----+-----------------+-+" & String(50, "-")
    Put #mlngFileNumber, , typLIdx
    
    mfunSetFileIndex = True
    
ExitFunc:
    On Error GoTo 0
Exit Function
    
    
mfunSetFileIndex_Err:
    Call zsubCloseFile
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：mfunSetLogList
' 機　能：ﾛｸﾞ保存実行
' 引　数：String :ﾛｸﾞ文字列
'         Boolean:ｴﾗｰﾌﾗｸﾞ
' 戻り値：Boolean:実行成否
' ---------------------------------------------------------------------------
Private Function mfunSetLogList(pList As StringListClass, ByVal blnError As Boolean) As Boolean

    Dim lngNextIndex        As Long             ' ログの書き込み位置
    Dim lngEol_Index        As Long             ' EndOfLogの書き込み位置
    Dim lngLp               As Long
    Dim lngPos              As Long
    Dim typEventLog         As TTxLogLidx3
    Dim strIdx              As String
    Dim strDat              As String
    Dim strErr              As String
    
    
    On Error GoTo mfunSetLogEvent_Err
    
    mfunSetLogList = False
    
    If (pList Is Nothing) Then
        GoTo ExitFunc
    Else
        If pList.Count < 1 Then
            GoTo ExitFunc
        End If
    End If
    
    ' 最新レコード番号
    lngNextIndex = mfunIndexInc(FmlngRecordNow, MDEF_RECORD_MIN, FmlngRecordMax, 1)
    lngEol_Index = mfunIndexInc(lngNextIndex, MDEF_RECORD_MIN, FmlngRecordMax, 1)
    
    ' 保存ロギングデータ作成
    
    strIdx = Format(lngNextIndex, "00000")          ' インデックス番号
    strDat = mclsOpal.GetSystemTime(Now, FmblnMsecMode) ' ログ日時
    
    If FmblnMsecMode Then
        strDat$ = GetNowLocalTime()
        If Len(strDat$) = 23 Then
            '正常
            strDat$ = Mid(strDat, 6, 2) & Mid(strDat, 9, 2) & " " & Mid(strDat, 12)
        Else
            ' 再度時刻を取得する
            strDat = mclsOpal.GetSystemTime(Now, False) & ".000"
            strDat = Mid(strDat, 6, 2) & Mid(strDat, 9, 2) & " " & Mid(strDat, 12)
        End If
    Else
        strDat = mclsOpal.GetSystemTime(Now, False)
        strDat = Mid(strDat, 3)
    End If
    
    If blnError Then                                ' エラーフラグ
        strErr = MDEF_MARK_CHARACTOR
    Else
        strErr = " "
    End If
      
    lngPos = LOF(mlngFileNumber)
    If lngNextIndex <> 1 Then
        lngPos = lngPos - (Len(typEventLog) + 1)
    Else
        lngPos = lngPos + 1
    End If
   
    With typEventLog
        .Msg1 = "|"
        .Msg2 = "|"
        .Msg3 = "|"
        .Msg4 = "|"
        .Idx = strIdx
        .Date = strDat
        .Err = strErr
    End With
    Put #mlngFileNumber, lngPos, typEventLog
    Put #mlngFileNumber, , (pList.Strings(0) & vbCrLf)
    
    lngLp = 1
    Do While lngLp < pList.Count
        With typEventLog
            .Err = ""
            .Idx = ""
            .Date = ""
        End With
        Put #mlngFileNumber, , typEventLog
        Put #mlngFileNumber, , (pList.Strings(lngLp) & vbCrLf)
        lngLp = lngLp + 1
    Loop
            
    ' 最終ライン
    With typEventLog
        .Msg1 = "+"
        .Msg2 = "+"
        .Msg3 = "+"
        .Msg4 = "+"
        .Err = "-"
        .Idx = "-----"
        .Date = "-----------------"
    End With
    Put #mlngFileNumber, , typEventLog
    Put #mlngFileNumber, , vbCrLf

    '最新更新時間保存
    mtypLoggingIndex.Item = "Latest Time"
    mtypLoggingIndex.Value = Format(Now, "yy/mm/dd hh:nn:ss")
    Put #mlngFileNumber, ((MDEF_RECORD_INDEX - 1) * Len(mtypLoggingIndex)) + 1, mtypLoggingIndex
    
    '最新インデックス保存
    If Not mfunSetLogIndex(FmlngHistoryNow, lngNextIndex) Then
        GoTo ExitFunc
    End If
    
    ' 最新レコード番号更新
    FmlngRecordNow = lngNextIndex
    
    If lngNextIndex = FmlngRecordMax Then
        FmlngHistoryNow = mfunIndexInc(FmlngHistoryNow, MDEF_HISTORY_MIN, FmlngHistoryMax, 1)
        If mfunLogFileRenew() Then
            mlngHistoryRefreshCount = 0
        Else
            If FmblnFileErrRetry Then
                mlngHistoryRefreshCount = MDEF_FILE_ERR_RETRY   ' ログ履歴ファイル更新処理回数
                GoTo ExitFunc
            Else
                GoTo mfunSetLogEvent_Err
            End If
        End If
    End If
    
    'ログ保存正常終了
    mfunSetLogList = True

ExitFunc:
    On Error GoTo 0
Exit Function
    
    
mfunSetLogEvent_Err:
    Call zsubCloseFile
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：mfunSetLogSingle
' 機　能：ﾛｸﾞ保存実行
' 引　数：String :ﾛｸﾞ文字列
'         Boolean:ｴﾗｰﾌﾗｸﾞ
' 戻り値：Boolean:実行成否
' ---------------------------------------------------------------------------
Private Function mfunSetLogSingle(strLog As String, ByVal blnError As Boolean) As Boolean

    Dim lngNextIndex        As Long             ' ログの書き込み位置
    Dim lngEol_Index        As Long             ' EndOfLogの書き込み位置
    Dim lngLp               As Long
    Dim lngPos              As Long
    Dim typEventLog         As TTxLogLidx3
    Dim strIdx              As String
    Dim strDat              As String
    Dim strErr              As String
    
    
    On Error GoTo mfunSetLogEvent_Err
    
    mfunSetLogSingle = False
    
    If mlngFileNumber = MDEF_ERROR_FILE_NO Then
        GoTo ExitFunc
    End If
    
    ' 最新レコード番号
    lngNextIndex = mfunIndexInc(FmlngRecordNow, MDEF_RECORD_MIN, FmlngRecordMax, 1)
    lngEol_Index = mfunIndexInc(lngNextIndex, MDEF_RECORD_MIN, FmlngRecordMax, 1)
    
    ' 保存ロギングデータ作成
    
    strIdx = Format(lngNextIndex, "00000")              ' インデックス番号
    strDat = mclsOpal.GetSystemTime(Now, FmblnMsecMode) ' ログ日時
    
    If FmblnMsecMode Then
        strDat$ = GetNowLocalTime()
        If Len(strDat$) = 23 Then
            '正常
            strDat$ = Mid(strDat, 6, 2) & Mid(strDat, 9, 2) & " " & Mid(strDat, 12)
        Else
            ' 再度時刻を取得する
            strDat = mclsOpal.GetSystemTime(Now, False) & ".000"
            strDat = Mid(strDat, 6, 2) & Mid(strDat, 9, 2) & " " & Mid(strDat, 12)
        End If
    Else
        strDat = mclsOpal.GetSystemTime(Now, False)
        strDat = Mid(strDat, 3)
    End If
    
    If blnError Then                                ' エラーフラグ
        strErr = MDEF_MARK_CHARACTOR
    Else
        strErr = " "
    End If
      
    lngPos = LOF(mlngFileNumber)
    If lngNextIndex <> 1 Then
        lngPos = lngPos - (Len(typEventLog) + 1)
    Else
        lngPos = lngPos + 1
    End If
   
    With typEventLog
        .Msg1 = "|"
        .Msg2 = "|"
        .Msg3 = "|"
        .Msg4 = "|"
        .Idx = strIdx
        .Date = strDat
        .Err = strErr
    End With
    Put #mlngFileNumber, lngPos, typEventLog
    Put #mlngFileNumber, , (strLog & vbCrLf)
    
    ' 最終ライン
    With typEventLog
        .Msg1 = "+"
        .Msg2 = "+"
        .Msg3 = "+"
        .Msg4 = "+"
        .Err = "-"
        .Idx = "-----"
        .Date = "-----------------"
    End With
    Put #mlngFileNumber, , typEventLog
    Put #mlngFileNumber, , vbCrLf

    '最新更新時間保存
    mtypLoggingIndex.Item = "Latest Time"
    mtypLoggingIndex.Value = Format(Now, "yy/mm/dd hh:nn:ss")
    Put #mlngFileNumber, ((MDEF_RECORD_INDEX - 1) * Len(mtypLoggingIndex)) + 1, mtypLoggingIndex
    
    '最新インデックス保存
    If Not mfunSetLogIndex(FmlngHistoryNow, lngNextIndex) Then
        GoTo ExitFunc
    End If
    
    ' 最新レコード番号更新
    FmlngRecordNow = lngNextIndex
    
    If lngNextIndex = FmlngRecordMax Then
        FmlngHistoryNow = mfunIndexInc(FmlngHistoryNow, MDEF_HISTORY_MIN, FmlngHistoryMax, 1)
        If mfunLogFileRenew() Then
            mlngHistoryRefreshCount = 0
        Else
            If FmblnFileErrRetry Then
                mlngHistoryRefreshCount = MDEF_FILE_ERR_RETRY   ' ログ履歴ファイル更新処理回数
                GoTo ExitFunc
            Else
                GoTo mfunSetLogEvent_Err
            End If
        End If
    End If
    
    'ログ保存正常終了
    mfunSetLogSingle = True
    
ExitFunc:
    On Error GoTo 0
Exit Function
    
    
mfunSetLogEvent_Err:
    Call zsubCloseFile
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：mfunSetLogIndex
' 機　能：ｲﾝﾃﾞｯｸｽﾚｺｰﾄﾞ設定
' 引　数：Long:履歴番号
'         Long:ｲﾝﾃﾞｯｸｽ番号
' 戻り値：Boolean:実行成否
' ---------------------------------------------------------------------------
Private Function mfunSetLogIndex(ByVal lngHistoryNo As Long, ByVal lngIndexNo As Long) As Boolean
    
    On Error GoTo mfunSetLogIndex_Err
    
    mfunSetLogIndex = False
    
    ' アクセス可能？
    If mlngFileNumber = MDEF_ERROR_FILE_NO Then
        GoTo ExitFunc
    End If
    
    mtypLoggingIndex.Item = "Latest Index"
    mtypLoggingIndex.Value = Format(lngHistoryNo, "00000") & "/" & Format$(lngIndexNo, "00000") & Space(50)
    Put #mlngFileNumber, (MDEF_RECORD_INDEX * Len(mtypLoggingIndex)) + 1, mtypLoggingIndex

    mfunSetLogIndex = True
    
ExitFunc:
    On Error GoTo 0
Exit Function
    

mfunSetLogIndex_Err:
    Call zsubCloseFile
GoTo ExitFunc

End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：RecordMax
' 引   数：なし
' 入   力：なし
' 出   力：Long:最大ﾚｺｰﾄﾞ値
' ===========================================================================
Public Property Get RecordMax() As Long

    RecordMax = FmlngRecordMax

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：RecordMax
' 引   数：なし
' 入   力：Long:最大ﾚｺｰﾄﾞ値
' 出   力：なし
' ===========================================================================
Public Property Let RecordMax(ByVal lngMaxRecord As Long)

    'イベントログ中は変更不可
    If mblnEnabled Then
        Exit Property
    End If
    
    '最小値より小さくなる事は禁止
    If lngMaxRecord <= MDEF_RECORD_MIN Then
        Exit Property
    End If
    
    '最大レコード数格納
    FmlngRecordMax = lngMaxRecord

End Property

' ---------------------------------------------------------------------------
' 関数名：zsubCloseFile
' 機  能：ﾌｧｲﾙｸﾛｰｽﾞ一括処理
' 引  数：なし
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubCloseFile()

    Call Err.Clear
    On Error Resume Next
    
    
    If mlngFileNumber <> MDEF_ERROR_FILE_NO Then
        
        Close #mlngFileNumber

    End If
    
    mlngFileNumber = MDEF_ERROR_FILE_NO

    On Error GoTo 0

End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LogError
' 出   力：ﾛｸﾞﾌｧｲﾙのｴﾗｰﾌﾟﾛﾊﾟﾃｨを返す
' ===========================================================================
Public Property Get LogError() As Boolean
    
    Dim blnRet      As Boolean
    
    blnRet = False
    
    If mblnEnabled Then
        If mlngFileNumber < 0 Then
            blnRet = True
        End If
    End If
    
    LogError = blnRet
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    FmlngRecordMax = MDEF_RECORD_DEFAULT
    FmlngHistoryMax = MDEF_HISTORY_MIN
    FmstrLoggingFileName = MDEF_DEFAULT_FILE & ".LOG"
    FmstrLoggingPathName = App.Path & "\"
    FmstrTitleText = "Text Log."
    FmstrLabelText = "Text Log Data"
    FmblnFileErrRetry = True
    
    mstrHistoryFileName = MDEF_DEFAULT_FILE
    mlngFileNumber = MDEF_ERROR_FILE_NO
    mblnEnabled = False
    mlngHistoryRefreshCount = 0

    With mtypLoggingIndex
        .Msg1 = "|   + "
        .Item = Space(13)
        .Msg2 = "= "
        .Value = Space(56)
        .CRLF = "|" & vbCrLf
    End With


End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ﾃﾞｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()
    
    On Error Resume Next

    If mlngFileNumber <> MDEF_ERROR_FILE_NO Then

        Call EventLogPut("Text log class terminate.", False)

        mblnEnabled = False

        Call zsubCloseFile
        
    End If

End Sub

