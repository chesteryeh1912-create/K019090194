VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "UnitHisControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ﾕﾆｯﾄ型履歴管理ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：UnitHisControl.cls
' ﾌｧｲﾙの説明：容量制限を自動化する機能を持った履歴処理を行うｸﾗｽ
'
'                       FirstRev.   2007/12/05 By T.Tometsuka. 設計
'                       Rev 00      2008/01/05 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/02/19 By T.Tometsuka. 標準ｸﾗｽ化
'                       Rev 02      2009/02/27 By T.Tometsuka. HisPut機能調整
'                       Rev 03      2009/03/27 By T.Tometsuka. 24時間以上の間隔を空けた記録の継続処理修正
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
Private FmintCapacityLimit  As Integer                  ' 全体に効くHDD残り容量ﾘﾐｯﾄGB
Private FmblnEnable         As Boolean                  ' 有効無効ﾌﾗｸﾞ


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Const MDEF_LIMIT_GBMAX      As Integer = 1024   ' 記録ｻｲｽﾞ設定の限界値 (これが設定ではない、これは設定値に対するﾘﾐｯﾄ)


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 構造体
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Type tHisDefine                 ' 設定内容
    strCurDrive         As String       '  対象ﾄﾞﾗｲﾌﾞ
    strRootPath         As String       '  ﾙｰﾄﾌｫﾙﾀﾞ
    strFileName         As String       '  ﾌｧｲﾙ名
    intDayMax           As Integer      '  履歴日数ﾘﾐｯﾄ
    intSizeLimit        As Integer      '  使用容量制限値GB
End Type
    
    
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mdtmLastPut                     As Date                 ' 最終書込み日時
Private mstrCurPath                     As String               ' 現在の有効な書き込みﾊﾟｽ
Private mtypCurDef                      As tHisDefine           ' ｶﾚﾝﾄ設定
Private mclsOpal                        As New OpalClass        ' 最適化ｸﾗｽ
Private mclsHis                         As New StringListClass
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
' 出   力：動作状態を出力
' ===========================================================================
Public Property Get Enabled() As Boolean

    Enabled = FmblnEnable
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Initialize
' 機  能：初期化処理を実施
' 引  数：String  : ﾊﾟｽ
'         String  : ﾌｧｲﾙのﾌﾟﾘﾌｨｯｸｽ
' 戻り値：Long : 実行結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function Initialize(ByVal strPath As String, ByVal strFile As String) As Long

    Dim lngRet      As Long
    Dim strAns      As String
    Dim pFcom       As New FcomClass
    
    
    If pFcom.ExtractDrive(strPath, strAns) <> 0 Then
        ' 記録対象ﾄﾞﾗｲﾌﾞが取得できない場合、空き容量制限のﾁｪｯｸ対象は不明扱いとする
        strAns = ""
    End If
    
    With mtypCurDef
        .strCurDrive = strAns
        .strRootPath = strPath
        .strFileName = strFile
        .intDayMax = 0
        .intSizeLimit = 0
    End With
        
    FmblnEnable = True
    
    mstrCurPath = ""
    
    Call mclsHis.Clear
    
    lngRet = zfunInit
    
    FmblnEnable = (lngRet = 0)
    
ExitFunc:
    Initialize = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CheckLimit
' 機  能：ﾘﾐｯﾄ処理を行う
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub CheckLimit()

    ' 使用容量制限の実施
    Call zsubLimitSize
    
    ' HDD残り容量制限の実施
    Call zsubLimitFree
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：HisPut
' 機  能：履歴の書込みを行う
' 引  数：String  : ﾃｷｽﾄ
' 戻り値：Boolean : 処理結果  0:正常  n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function HisPut(ByVal strHis As String) As Boolean

    Dim blnRet      As Boolean
    Dim lngAns      As Long
    Dim dtmValue    As Date
    Dim strFileName As String


    blnRet = False
    If Not FmblnEnable Then
        blnRet = True
        GoTo ExitFunc
    End If
    
    dtmValue = Now()
    If 0 < DateDiff("d", mdtmLastPut, dtmValue) Then
        lngAns = zfunRenewFolder
        If lngAns <> 0 Then
            GoTo ExitFunc   ' 履歴化処理ｴﾗｰ
        End If
    End If
    mdtmLastPut = dtmValue
    
    If mstrCurPath = "" Then
        ' 保存先未確定
        GoTo ExitFunc
    End If
        
    Call mclsHis.Add(strHis)
    
    strFileName = mstrCurPath & "\" & Replace(mtypCurDef.strFileName, "*", Format(mdtmLastPut, "HH") & "0000", , , vbTextCompare)
    If Not mclsHis.SaveToFile(strFileName, 1) Then
        GoTo ExitFunc   ' 書込み失敗
    End If
    
    blnRet = True
    
ExitFunc:
    Call mclsHis.Clear
    HisPut = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetConfig
' 機  能：ﾘﾐｯﾄ設定を実施
' 引  数：Boolean : 動作指定
'         Integer : 日数制限値
'         Integer : GBｻｲｽﾞ制限値
' 戻り値：Long : 実行結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SetConfig(ByVal blnSw As Boolean, ByVal intDay As Integer, ByVal intSize As Integer) As Long

    Dim lngRet  As Long
    
    
    If Not FmblnEnable Then
        lngRet = -7     ' 開始してない
        GoTo ExitFunc
    End If
    
    If Not blnSw Then
        ' 停止
        FmblnEnable = False
        lngRet = 0
        GoTo ExitFunc
    End If
    
    
    If intDay < 0 Then
        lngRet = -1     ' 履歴日数が範囲外
        GoTo ExitFunc
    End If
    
    If intSize < 0 Or MDEF_LIMIT_GBMAX < intSize Then
        lngRet = -2     ' 使用容量制限値が範囲外
        GoTo ExitFunc
    End If
    
    With mtypCurDef
        .intDayMax = intDay
        .intSizeLimit = intSize
    End With
    
    mdtmLastPut = CDate(0)
    Call zsubLimitDay
    Call Me.CheckLimit
    
    lngRet = 0
    
ExitFunc:
    SetConfig = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Terminate
' 機  能：終了
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Terminate()

    FmblnEnable = False
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubFolderEnum
' 機  能：記録ﾙｰﾄ配下の規定ﾌｫｰﾏｯﾄのﾌｫﾙﾀﾞを列挙する
' 引  数：StringList : ﾌｫﾙﾀﾞの結果ﾘｽﾄ格納用変数
' ---------------------------------------------------------------------------
Private Sub zsubFolderEnum(ByRef plist As StringListClass)

    Dim lngLp   As Long
    Dim strPath As String
    Dim strLine As String
    
    
    ' 参照不可
    If (plist Is Nothing) Then
        Exit Sub
    End If
    
    ' 記録ﾙｰﾄﾌｫﾙﾀﾞ以下の全ﾌｫﾙﾀﾞの列挙
    strPath = mtypCurDef.strRootPath
    Call mclsOpal.GetTreeFolderList(strPath, plist)
    
    ' 記録ﾌｫﾙﾀﾞのみを抽出
    lngLp = 0
    Do While lngLp < plist.Count
        strLine = plist.Strings(lngLp)
        If (strLine Like (strPath & "\####\##\##")) Then
            lngLp = lngLp + 1
        Else
            Call plist.Delete(lngLp)
        End If
    Loop
    
    ' 古い物が先頭となるようｿｰﾄ (ﾃﾞｨﾚｸﾄﾘ名ﾘｽﾄをｿｰﾄする事で最も古いﾃﾞｨﾚｸﾄﾘ名が先頭に来ます)
    Call plist.Sort
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zfunInit
' 機  能：機能の初期化と起動を行う
' 引  数：なし
' 戻り値：Long : 実行結果  0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunInit() As Long

    Dim blnAns  As Boolean
    Dim lngRet  As Long
    

    lngRet = -1
    
    blnAns = mclsOpal.ForceDirectories(mtypCurDef.strRootPath)
    If Not blnAns Then
        lngRet = -2
        GoTo ExitFunc
    End If
    
    mdtmLastPut = CDate(0)
        
    lngRet = 0
    
ExitFunc:
    zfunInit = lngRet
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunRenewFolder
' 機  能：書込みﾌｫﾙﾀﾞの更新を行う
' 引  数：なし
' 戻り値：Long : 実行結果  0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunRenewFolder() As Long

    Dim lngRet      As Long
    Dim strTarget   As String
    
    
    strTarget = mtypCurDef.strRootPath & "\" & Format(Now(), "yyyy\\mm\\dd")
    If Not mclsOpal.ForceDirectories(strTarget) Then
        lngRet = -5     ' 新規ﾌｫﾙﾀﾞ作成失敗
        GoTo ExitFunc
    End If
    
    mstrCurPath = strTarget
    
    Call zsubLimitDay
    
    lngRet = 0
    
ExitFunc:
    zfunRenewFolder = lngRet
End Function

' ---------------------------------------------------------------------------
' 関数名：zsubLimitSize
' 機  能：書込みﾌｫﾙﾀﾞの使用容量制限処理を実施
' ---------------------------------------------------------------------------
Private Sub zsubLimitSize()

    Dim dblAns      As Double
    Dim dblMax      As Double
    Dim strPath     As String
    Dim plist       As New StringListClass
    
    
    If Not FmblnEnable Then
        Exit Sub    ' 非稼動
    End If
    
    If mtypCurDef.intSizeLimit = 0 Then
        Exit Sub    ' 無制限
    End If
    
    dblMax = (CDbl(mtypCurDef.intSizeLimit) * 1024# * 1024# * 1024#)

    strPath = mtypCurDef.strRootPath
    dblAns = mclsOpal.GetTreeUseByte(strPath)
    If dblAns < 0 Then
        ' ｶﾚﾝﾄ記録ﾌｫﾙﾀﾞの使用容量取得失敗
        Exit Sub
    End If
    
    If dblAns < dblMax Then
        Exit Sub    ' 使用ｻｲｽﾞは制限内である (制限処理完了、呼び出し元へ戻る)
    End If
    
    ' 記録ﾌｫﾙﾀﾞの列挙
    Call zsubFolderEnum(plist)
    
    ' 最も先頭(古い)の1ﾌｫﾙﾀﾞ分を削除
    If Not mclsOpal.DeleteTreeEx(plist.Strings(0)) Then
        ' 削除失敗
        Exit Sub
    End If
    
    ' 再帰呼出(ﾘﾐｯﾄ以下なら戻ってくるが、ﾘﾐｯﾄを超えていると更に再帰的に次を呼び出す)
    ' 次のCall文の中にｽﾃｯﾌﾟで入ると頭が痛くなります。
    Call zsubLimitSize
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLimitDay
' 機  能：書込みﾌｫﾙﾀﾞの履歴日数制限処理を実施
' ---------------------------------------------------------------------------
Private Sub zsubLimitDay()

    Dim dtmRef  As Date
    Dim lngLp   As Long
    Dim lngVal1 As Long
    Dim lngVal2 As Long
    Dim strLine As String
    Dim strDate As String
    Dim plist   As New StringListClass
    
    
    If Not FmblnEnable Then
        Exit Sub    ' 非稼動
    End If
    
    If mtypCurDef.intDayMax = 0 Then
        Exit Sub    ' 無制限
    End If
    
    ' 記録ﾌｫﾙﾀﾞの列挙
    Call zsubFolderEnum(plist)
    
    dtmRef = DateAdd("d", ((mtypCurDef.intDayMax + 1) * -1), Now())
    lngVal1 = mclsOpal.CLngDef(Format(dtmRef, "YYYYMMDD"))
    
    ' 履歴日数より以前の物を抽出して削除
    lngLp = 0
    Do While lngLp < plist.Count
        strLine = plist.Strings(lngLp)
        strDate = Mid(strLine, (Len(mtypCurDef.strRootPath) + 2), 10)
        strDate = Replace(strDate, "\", "", , , vbTextCompare)
        lngVal2 = mclsOpal.CLngDef(strDate)
        If 0 <= lngVal2 And lngVal2 <= lngVal1 Then
            If Not mclsOpal.DeleteTreeEx(strLine) Then
                ' ﾌｫﾙﾀﾞ削除不可
            End If
        End If
        lngLp = lngLp + 1
    Loop
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLimitFree
' 機  能：書込みﾄﾞﾗｲﾌﾞの残り容量制限処理を実施
' ---------------------------------------------------------------------------
Private Sub zsubLimitFree()

    Dim dblAns      As Double
    Dim dblMax      As Double
    Dim strPath     As String
    Dim plist       As New StringListClass
    
    
    If Not FmblnEnable Then
        Exit Sub    ' 非稼動
    End If
    
    If FmintCapacityLimit = 0 Then
        Exit Sub    ' 無制限
    End If
    
    If mtypCurDef.strCurDrive = "" Then
        Exit Sub    ' 制限対象ﾄﾞﾗｲﾌﾞ不明
    End If
    
    dblMax = (CDbl(FmintCapacityLimit) * 1024# * 1024# * 1024#)
    
    dblAns = mclsOpal.GetDriveFreeByte(mtypCurDef.strCurDrive)
    If dblAns = 0 Then
        ' 記録ﾄﾞﾗｲﾌﾞの残り容量取得失敗
        Exit Sub
    End If
    
    If dblMax < dblAns Then
        Exit Sub    ' 残り容量が勝っている
    End If
    
    ' 記録ﾌｫﾙﾀﾞの列挙
    Call zsubFolderEnum(plist)
    
    ' 最も先頭(古い)の1ﾌｫﾙﾀﾞ分を削除
    If Not mclsOpal.DeleteTreeEx(plist.Strings(0)) Then
        ' 削除失敗
        Exit Sub
    End If
    
    ' 再帰呼出(ﾘﾐｯﾄ以下なら戻ってくるが、ﾘﾐｯﾄを超えていると更に再帰的に次を呼び出す)
    ' 次のCall文の中にｽﾃｯﾌﾟで入ると頭が痛くなります。
    Call zsubLimitFree
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    FmblnEnable = False
    
    FmintCapacityLimit = 0
    
    mstrCurPath = ""
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ﾃﾞｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    Call Me.Terminate
    
End Sub

