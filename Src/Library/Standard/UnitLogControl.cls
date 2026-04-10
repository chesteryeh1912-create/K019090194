VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "UnitLogControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ﾕﾆｯﾄ型ﾛｸﾞ管理ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：UnitLogControl.cls
' ﾌｧｲﾙの説明：ｲﾍﾞﾝﾄﾛｸﾞ管理機能を使って容量制限を自動化する機能を提供するｸﾗｽ
'
'                       FirstRev.   2007/12/01 By T.Tometsuka. 設計
'                       Rev 00      2008/01/02 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2008/03/12 By T.Tometsuka. 履歴ﾌｫﾙﾀﾞ削除時のｽﾀｯｸ不足修正
'                       Rev 02      2009/02/09 By T.Tometsuka. 標準ｸﾗｽ化
'                       Rev 03      2009/02/19 By T.Tometsuka. 再開時のﾊﾞｸﾞ修正
'                       Rev 04      2009/03/27 By T.Tometsuka. 24時間以上の間隔を空けた記録の継続処理修正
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


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ﾌﾟﾛﾊﾟﾃｨ変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private FmintCapacityLimit  As Integer                  ' ﾛｸﾞ全体に効くHDD残り容量ﾘﾐｯﾄGB
Private FmblnEnable         As Boolean                  ' ﾛｸﾞの有効無効ﾌﾗｸﾞ


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Const MDEF_LIMIT_LOG_HISMAX     As Integer = 365            ' 履歴日数設定の限界値 (これが設定ではない、これは設定値に対するﾘﾐｯﾄ)
Private Const MDEF_LIMIT_LOG_GBMAX      As Integer = 1024           ' 記録ｻｲｽﾞ設定の限界値 (これが設定ではない、これは設定値に対するﾘﾐｯﾄ)
Private Const MDEF_LIMIT_LOG_RECORD     As Long = 30000             ' 1ﾌｧｲﾙあたりのﾚｺｰﾄﾞ数 制限値 (推奨 10000～99999)
Private Const MDEF_LIMIT_LOG_HIS        As Long = 9                 ' ｻｲｸﾘｯｸ履歴ﾌｧｲﾙ数 制限値 (推奨 1～99)
                                                                    ' (上記 2つの設定は1日あたりの物理制限として働くが、実際は他の制限が先に効く)


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 構造体
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Type T_GlobalLogDefine          ' ﾛｸﾞ毎の設定内容
    strCurDrive         As String       '  ﾛｸﾞ対象ﾄﾞﾗｲﾌﾞ
    strRootPath         As String       '  ﾙｰﾄﾌｫﾙﾀﾞ
    strFilename         As String       '  ﾌｧｲﾙ名
    strTitle            As String       '  ﾛｸﾞﾀｲﾄﾙ (ﾊﾞｲﾅﾘﾛｸﾞ以外で有効)
    lngRecordMax        As Long         '  ﾚｺｰﾄﾞ数ﾘﾐｯﾄ (ﾊﾞｲﾅﾘﾛｸﾞ以外で有効)
    lngHistoryMax       As Long         '  日毎履歴数ﾘﾐｯﾄ (ﾊﾞｲﾅﾘﾛｸﾞ以外で有効)
    intDayMax           As Integer      '  履歴日数ﾘﾐｯﾄ
    intSizeLimit        As Integer      '  使用容量制限値GB
End Type
    
    
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mdtmLogLastPut                  As Date                     ' ﾛｸﾞの最終書込み日時
Private mtypLogDef                      As T_GlobalLogDefine        ' ﾛｸﾞのｶﾚﾝﾄ設定
Private mclsOpal                        As New OpalClass            ' 最適化ｸﾗｽ
Private mclsLogUnit                     As New EventsLogClass       ' ﾛｸﾞの実処理ﾕﾆｯﾄ
' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：CapacityGB
' 出   力：HDD必要空き容量値をGB単位で出力する
' ===========================================================================
Public Property Get CapacityGB() As Integer

    CapacityGB = FmintCapacityLimit
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：CapacityGB
' 入   力：HDD必要空き容量値をGB単位で設定する
' ===========================================================================
Public Property Let CapacityGB(ByVal intVal As Integer)

    If 0 <= intVal And intVal <= 1024 Then
        FmintCapacityLimit = intVal
    End If
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Enabled
' 出   力：ﾛｸﾞの動作状態を出力
' ===========================================================================
Public Property Get Enabled() As Boolean

    Enabled = FmblnEnable
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Initialize
' 機  能：ﾛｸﾞ機能の初期化処理を実施
' 引  数：String  : ﾊﾟｽ
'         String  : ﾌｧｲﾙ
'         String  : ﾀｲﾄﾙ
' 戻り値：Long : 実行結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function Initialize(strPath As String, strFile As String, strTitle As String) As Long

    Dim lngRet      As Long
    Dim strAns      As String
    Dim pFcom       As New FcomClass
    
    
    If pFcom.ExtractDrive(strPath, strAns) <> 0 Then
        ' ﾛｸﾞ記録対象ﾄﾞﾗｲﾌﾞが取得できない場合、空き容量制限のﾁｪｯｸ対象は不明扱いとする
        strAns = ""
    End If
    
    With mtypLogDef
        .strCurDrive = strAns
        .strRootPath = strPath
        .strFilename = strFile
        .strTitle = strTitle
        .lngRecordMax = MDEF_LIMIT_LOG_RECORD
        .lngHistoryMax = MDEF_LIMIT_LOG_HIS
        .intDayMax = 0
        .intSizeLimit = 0
    End With
        
    FmblnEnable = True
    lngRet = mfunLogInit
    FmblnEnable = (lngRet = 0)
    
ExitFunc:
    Initialize = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CheckLimit
' 機  能：ﾛｸﾞのﾘﾐｯﾄ処理を行う
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub CheckLimit()

    ' 使用容量制限の実施
    Call msubSizeLimit
    
    ' HDD残り容量制限の実施
    Call msubFreeLimit
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LogPut
' 機  能：ﾛｸﾞの書込みを行う
' 引  数：String  : ﾛｸﾞﾃｷｽﾄ
'         Boolean : ﾏｰｸﾌﾗｸﾞ
' 戻り値：Boolean : 処理結果  0:正常  n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LogPut(strLog As String, Optional blnFlag As Boolean = False) As Boolean

    Dim blnRet      As Boolean
    Dim dtmVal      As Date
    Dim lngAns      As Long


    blnRet = False
    If Not FmblnEnable Then
        blnRet = True
        GoTo ExitFunc
    End If
    
    dtmVal = Now()
    
    If 0 < DateDiff("d", mdtmLogLastPut, dtmVal) Then
        Call mclsLogUnit.EventLogPut("Realize the history of the log", False)
        lngAns = mfunRenewLogFolder
        If lngAns <> 0 Then
            GoTo ExitFunc   ' 履歴化処理ｴﾗｰ
        End If
    End If
    
    mdtmLogLastPut = dtmVal
    
    If Not mclsLogUnit.EventLogPut(strLog, blnFlag) Then
        GoTo ExitFunc   ' 書込み失敗
    End If
    
    blnRet = True
    
ExitFunc:
    LogPut = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LogPutEx
' 機  能：ﾛｸﾞのﾘｽﾄ書込みを行う
' 引  数：StringListClass : ﾛｸﾞﾃｷｽﾄ
'         Boolean         : ﾏｰｸﾌﾗｸﾞ
' 戻り値：Boolean : 処理結果  0:正常  n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LogPutEx(pLog As StringListClass, Optional blnFlag As Boolean = False) As Boolean

    Dim blnRet      As Boolean
    Dim dtmVal      As Date
    Dim lngAns      As Long


    blnRet = False
    If Not FmblnEnable Then
        blnRet = True
        GoTo ExitFunc
    End If
    
    dtmVal = Now()
    
    If 0 < DateDiff("d", mdtmLogLastPut, dtmVal) Then
        Call mclsLogUnit.EventLogPut("This log implements the history of daily folders", False)
        lngAns = mfunRenewLogFolder
        If lngAns <> 0 Then
            GoTo ExitFunc   ' 履歴化処理ｴﾗｰ
        End If
    End If
    
    mdtmLogLastPut = dtmVal
    
    If Not mclsLogUnit.EventLogPutEx(pLog, blnFlag) Then
        GoTo ExitFunc   ' 書込み失敗
    End If
    
    blnRet = True
    
ExitFunc:
    LogPutEx = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LogSetConfig
' 機  能：ﾛｸﾞ機能のﾘﾐｯﾄ設定を実施
' 引  数：Boolean : 動作指定
'         Integer : 日数制限値
'         Integer : GBｻｲｽﾞ制限値
' 戻り値：Long : 実行結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LogSetConfig(ByVal blnSw As Boolean, ByVal intDay As Integer, ByVal intSize As Integer) As Long

    Dim lngRet  As Long
    
    
    If Not FmblnEnable Then
        lngRet = -7     ' 開始してない
        GoTo ExitFunc
    End If
    
    If Not blnSw Then
        ' ﾛｸﾞ停止
        Call LogPut("Implementation stops at LogSetConfig settings")        ''' ("LogSetConfigにて停止設定を実施")
        Call mclsLogUnit.LogStop
        FmblnEnable = False
        lngRet = 0
        GoTo ExitFunc
    End If
    
    
    If intDay < 0 Or MDEF_LIMIT_LOG_HISMAX < intDay Then
        Call LogPut("The history of the specified number of days exceeds the LogSetConfig [range" & Trim(CStr(intDay)) & "]", True)
        lngRet = -1     ' 履歴日数が範囲外
        GoTo ExitFunc
    End If
    
    If intSize < 0 Or MDEF_LIMIT_LOG_GBMAX < intSize Then
        Call LogPut("Specify the usage limit of LogSetConfig to be out of range [" & Trim(CStr(intSize)) & "]", True)
        lngRet = -2     ' 使用容量制限値が範囲外
        GoTo ExitFunc
    End If
    
    With mtypLogDef
        .intDayMax = intDay
        .intSizeLimit = intSize
    End With
        

    Call LogPut("Setting by LogSetConfig[limited history date" & Trim(CStr(intDay)) & "]")
    Call LogPut("Setting by LogSetConfig [Limited Capacity" & Trim(CStr(intSize)) & "]")
    
    mdtmLogLastPut = CDate(0)
    Call msubDayLimit
    Call Me.CheckLimit
    Call LogPut("LogSetConfig completes processing according to the set limits")        ''''  ("LogSetConfig設定に従ったリミット処理を完了")
    
    lngRet = 0
    
ExitFunc:
    LogSetConfig = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LogTerminate
' 機  能：ﾛｸﾞの停止
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub LogTerminate()

    Call msubLogTerm
    
    FmblnEnable = False
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：mfunLogInit
' 機  能：ﾛｸﾞ機能の初期化と起動を行う
' 引  数：なし
' 戻り値：Long : 実行結果  0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function mfunLogInit() As Long

    Dim lngRet      As Long
    

    With mclsLogUnit
        .LogFileName = mtypLogDef.strFilename
        .RecordMax = mtypLogDef.lngRecordMax
        .HistoryMax = mtypLogDef.lngHistoryMax
        .TitleText = mtypLogDef.strTitle
    End With

    mdtmLogLastPut = CDate(0)
    

    If Not LogPut("Initialization by the implementation of the LogControl module", False) Then
    
        lngRet = -4
        GoTo ExitFunc
    End If
        
    lngRet = 0
    
ExitFunc:
    mfunLogInit = lngRet
End Function

' ---------------------------------------------------------------------------
' 関数名：mfunRenewLogFolder
' 機  能：ﾛｸﾞ書込みﾌｫﾙﾀﾞの更新を行う
' 引  数：なし
' 戻り値：Long : 実行結果  0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function mfunRenewLogFolder() As Long

    Dim lngRet      As Long
    Dim strTarget   As String
    
    
    strTarget = mtypLogDef.strRootPath & "\" & Format(Now(), "YYYYMMDD")
    If Not mclsOpal.ForceDirectories(strTarget) Then
        Call mclsLogUnit.EventLogPut("The process in the mfunRenewLogFolder log[" & strTarget & "] failed to generate in new folder", True)
        lngRet = -5     ' 新規ﾌｫﾙﾀﾞ作成失敗
        GoTo ExitFunc
    End If
    Call mclsLogUnit.EventLogPut("The process in the mfunRenewLogFolder log[" & strTarget & "] failed to generate in new folder", False)
    
    Call mclsLogUnit.LogStop
    
    mclsLogUnit.LogPathName = strTarget
    
    If Not mclsLogUnit.LogStart() Then
        lngRet = -6     ' 新規ﾌｫﾙﾀﾞでの開始失敗
        GoTo ExitFunc
    End If
    
    Call msubDayLimit
    
    lngRet = 0
    
ExitFunc:
    mfunRenewLogFolder = lngRet
End Function

' ---------------------------------------------------------------------------
' 関数名：msubSizeLimit
' 機  能：ﾛｸﾞ書込みﾌｫﾙﾀﾞの使用容量制限処理を実施
' ---------------------------------------------------------------------------
Private Sub msubSizeLimit()

    Dim dblAns      As Double
    Dim dblMax      As Double
    Dim strPath     As String
    Dim pList       As New StringListClass
    
    
    If Not FmblnEnable Then
        Exit Sub    ' 非稼動
    End If
    
    If mtypLogDef.intSizeLimit = 0 Then
        Exit Sub    ' 無制限
    End If
    
    dblMax = (CDbl(mtypLogDef.intSizeLimit) * 1024# * 1024# * 1024#)

    strPath = mtypLogDef.strRootPath
    dblAns = mclsOpal.GetTreeUseByte(strPath)
    If dblAns < 0 Then
        ' ｶﾚﾝﾄ記録ﾌｫﾙﾀﾞの使用容量取得失敗 (この事実をﾛｸﾞに出力するのは危険なので何もしない)
        Exit Sub
    End If
    
    If dblAns < dblMax Then
        Exit Sub    ' 使用ｻｲｽﾞは制限内である(制限処理完了、呼び出し元へ戻る)
    End If
    
    
    ' 最も古い物から 1ﾌｫﾙﾀﾞ分 削除して再帰的にﾁｪｯｸさせる
    Call mclsOpal.DirectoryListUp(strPath, pList)
    Call pList.Sort
    
    ' 使用量ﾘﾐｯﾄによるﾌｫﾙﾀﾞ削除処理の実施
    strPath = mtypLogDef.strRootPath & "\" & pList.Strings(0)
    If Not mclsOpal.DeleteTreeEx(strPath) Then
        ' 使用量ﾘﾐｯﾄによるﾌｫﾙﾀﾞ削除処理失敗 (この事実をﾛｸﾞに出力するのは危険なので何もしない)
        Exit Sub
    End If
    
    ' 再帰呼出(ﾘﾐｯﾄ以下なら戻ってくるが、ﾘﾐｯﾄを超えていると更に再帰的に次を呼び出す)
    ' 次のCall文の中にｽﾃｯﾌﾟで入ると頭が痛くなります。
    Call msubSizeLimit
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：msubDayLimit
' 機  能：ﾛｸﾞ書込みﾌｫﾙﾀﾞの履歴日数制限処理を実施
' ---------------------------------------------------------------------------
Private Sub msubDayLimit()

    Dim dtmRef  As Date
    Dim lngVal1 As Long
    Dim lngVal2 As Long
    Dim strDate As String
    Dim strPath As String
    Dim pList   As New StringListClass
    
    
    If Not FmblnEnable Then
        Exit Sub    ' 非稼動
    End If
    
    If mtypLogDef.intDayMax = 0 Then
        Exit Sub    ' 無制限
    End If
    
    dtmRef = DateAdd("d", ((mtypLogDef.intDayMax + 1) * -1), Now())
    strDate = Format(dtmRef, "YYYYMMDD")
    lngVal1 = mclsOpal.CLngDef(strDate, -1)
    If lngVal1 < 0 Then
        Exit Sub    ' 制限値が無効
    End If
    
    strPath = mtypLogDef.strRootPath
    Call mclsOpal.DirectoryListUp(strPath, pList)
    
    Do While 0 < pList.Count
        lngVal2 = mclsOpal.CLngDef(pList.Strings(0), -1)
        If 0 <= lngVal2 And lngVal2 <= lngVal1 Then
            strPath = mtypLogDef.strRootPath & "\" & pList.Strings(0)
            If Not mclsOpal.DeleteTreeEx(strPath) Then
                ' ﾌｫﾙﾀﾞ削除不可 (この事実をﾛｸﾞに記録するのは危険な為、なにもしない)
            End If
        End If
        Call pList.Delete(0)
    Loop
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：msubFreeLimit
' 機  能：ﾛｸﾞ書込みﾄﾞﾗｲﾌﾞの残り容量制限処理を実施
' ---------------------------------------------------------------------------
Private Sub msubFreeLimit()

    Dim dblAns      As Double
    Dim dblMax      As Double
    Dim strPath     As String
    Dim pList       As New StringListClass
    
    
    If Not FmblnEnable Then
        Exit Sub    ' 非稼動
    End If
    
    If FmintCapacityLimit = 0 Then
        Exit Sub    ' 無制限
    End If
    
    If mtypLogDef.strCurDrive = "" Then
        Exit Sub    ' 制限対象ﾄﾞﾗｲﾌﾞ不明
    End If
    
    dblMax = (CDbl(FmintCapacityLimit) * 1024# * 1024# * 1024#)
    
    dblAns = mclsOpal.GetDriveFreeByte(mtypLogDef.strCurDrive)
    If dblAns = 0 Then
        ' このﾛｸﾞの記録ﾄﾞﾗｲﾌﾞの残り容量取得失敗  (この事実をﾛｸﾞに出力するのは危険なので何もしない)
        Exit Sub
    End If
    
    If dblMax < dblAns Then
        Exit Sub    ' 残り容量が勝っている
    End If
    
    
    ' 最も古い物から 1ﾌｫﾙﾀﾞ分 削除して再帰的にﾁｪｯｸさせる
    strPath = mtypLogDef.strRootPath
    Call mclsOpal.DirectoryListUp(strPath, pList)
    Call pList.Sort     ' ← ﾃﾞｨﾚｸﾄﾘ名ﾘｽﾄをｿｰﾄする事で最も古いﾃﾞｨﾚｸﾄﾘ名が先頭に来ます
    
    ' このﾛｸﾞの記録ﾄﾞﾗｲﾌﾞの残り容量ﾘﾐｯﾄによるﾌｫﾙﾀﾞ削除実施
    strPath = mtypLogDef.strRootPath & "\" & pList.Strings(0)
    If Not mclsOpal.DeleteTreeEx(strPath) Then
        ' ﾌｫﾙﾀﾞ削除失敗 (この事実をﾛｸﾞに出力するのは危険なので何もしない)
        Exit Sub
    End If
    
    ' 再帰呼出(ﾘﾐｯﾄ以下なら戻ってくるが、ﾘﾐｯﾄを超えていると更に再帰的に次を呼び出す)
    ' 次のCall文の中にｽﾃｯﾌﾟで入ると頭が痛くなります。
    Call msubFreeLimit
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LogError
' 出   力：ﾛｸﾞﾌｧｲﾙのｴﾗｰﾌﾟﾛﾊﾟﾃｨを返す
' ===========================================================================
Public Property Get LogError() As Boolean
    
    Dim blnRet      As Boolean
    
    blnRet = False
    
    blnRet = mclsLogUnit.LogError
    
    LogError = blnRet
    
End Property

' ---------------------------------------------------------------------------
' 関数名：msubLogTerm
' 機  能：ﾛｸﾞ機能の停止
' ---------------------------------------------------------------------------
Private Sub msubLogTerm()

    Call LogPut("The stopped LogControl log is performed by the module.")       '''' ("LogControlﾓｼﾞｭｰﾙによるﾛｸﾞの停止実施")
    
    Call mclsLogUnit.LogStop
    
    mdtmLogLastPut = CDate(0)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    FmblnEnable = False
    
    FmintCapacityLimit = 0
    
    mdtmLogLastPut = CDate(0)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ﾃﾞｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    Call msubLogTerm
    
End Sub

