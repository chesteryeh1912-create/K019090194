VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "MessageSequenceUnit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ﾒｯｾｰｼﾞｼｰｹﾝｽ単体ｸﾗｽ
' ﾌｧｲﾙ正式名：MessageSequenceUnit.cls
' ﾌｧｲﾙの説明：ﾒｯｾｰｼﾞｼｰｹﾝｽのﾘｽﾄ単位の機能を提供するｸﾗｽ
'
'                       FirstRev.   2009/02/16 By T.Tometsuka. 設計
'                       Rev 00      2009/02/26 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/03/23 By T.Tometsuka. 汎用ﾌﾗｸﾞ追加、ｽﾃｯﾌﾟｻｰﾁの改良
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
' 外部提供列挙値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Enum E_SequenceResult                        ' ﾒｯｾｰｼﾞｼｰｹﾝｽ結果列挙体
    emsr_Other = (DEF_SEMILIB_ERRCODE_BASE + 600)   '  その他
    emsr_NameIllegal                                '  名前の不正
    emsr_FileIllegal                                '  ﾌｧｲﾙ不正
    emsr_Index                                      '  ｽﾃｯﾌﾟ数が範囲外
End Enum


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ﾌﾟﾛﾊﾟﾃｨ変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public prStep           As Long                 ' ｽﾃｯﾌﾟ番号 (直接ｱｸｾｽ型)
Public prHandle         As Long                 ' ｼｰｹﾝｽﾊﾝﾄﾞﾙ
Public prReserve        As Long                 ' 予約ﾃﾞｰﾀ
Private FmstrName       As String               ' ｼｰｹﾝｽ名
Private FmlngErrNum     As Long                 ' ｴﾗｰ番号
Private FmstrErrMsg     As String               ' ｴﾗｰﾒｯｾｰｼﾞ記憶
Private FmstrErrProc    As String               ' ｴﾗｰ機能記憶
Private FmlngLMode      As Long                 ' 言語ﾓｰﾄﾞ 0:日本語
Private FmclsTimerSeq   As New TimeScaleClass   ' 会話間ﾀｲﾏｰ
Private FmobjList       As New Collection       ' ｽﾃｯﾌﾟﾘｽﾄ本体


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部宣言
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' 定数
Private Const MDEF_STR_REMARK       As String = ";"             ' ｺﾒﾝﾄ記号
Private Const MDEF_STR_DELIMITER1   As String = """"            ' 括り記号1
Private Const MDEF_STR_DELIMITER2   As String = "'"             ' 括り記号1

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Copy
' 機  能：ｺﾋﾟｰを受ける
' 引  数：MessageSequenceUnit : ｺﾋﾟｰ元
'         String              : ｵﾌﾟｼｮﾝ、強制名
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Copy(ByRef pSrc As MessageSequenceUnit, Optional ByVal strName As String = "")

    Dim lngLp   As Long
    Dim lngErr  As Long
    Dim strErm  As String
    Dim strErf  As String
    Dim strWork As String
    Dim pWork   As MessageSequenceStep
    Dim pSCOM   As New ScomClass
    
    
    If FmstrName <> "" Then
        ' 重複定義
        Call zsubErrorRaise(E_SequenceResult.emsr_NameIllegal, _
                            "Duplicate define.", _
                            "Duplicate define.", _
                            "Copy")
        Exit Sub
    End If
    
    If (pSrc Is Nothing) Then
        ' ｺﾋﾟｰ元 参照不可
        Call zsubErrorRaise(E_SequenceResult.emsr_Other, _
                            "Copy source reference error.", _
                            "Copy source reference error.", _
                            "Copy")
        Exit Sub
    End If
    
    If (pSrc Is Me) Then
        ' ｺﾋﾟｰ元は自身
        Call zsubErrorRaise(E_SequenceResult.emsr_Other, _
                            "Copy source illegal.", _
                            "Copy source illegal.", _
                            "Copy")
        Exit Sub
    End If
    
    Call Me.Release
    
    Me.LanguageMode = pSrc.LanguageMode
    
    ' 基本属性ｺﾋﾟｰ
    If strName = "" Then
        FmstrName = pSrc.Name
    Else
        strWork = UCase(Trim(strName))
        
        If Trim(strWork) = "" Then
            ' 不正な名前の定義ｴﾗｰ (短い)
            Call zsubErrorRaise(E_SequenceResult.emsr_NameIllegal, _
                                "Illegal Name", _
                                "Illegal Name", _
                                "Copy")
            Exit Sub
        End If
        
        If 32767 < Len(Trim(strWork)) Then
            ' 不正な名前の定義ｴﾗｰ (長い)
            Call zsubErrorRaise(E_SequenceResult.emsr_NameIllegal, _
                                "Illegal Name", _
                                "Illegal Name", _
                                "Copy")
            Exit Sub
        End If
        
        ' 制御文字・全角文字・一般禁止文字の判定
        If pSCOM.ExistCCode(strWork) <> 0 _
           Or pSCOM.ExistJCode(strWork) <> 0 _
           Or pSCOM.InStrCross(strWork, " !%&-=\|{};+:*,./?^#$'()[]<>@~""") <> 0 Then
            Call zsubErrorRaise(E_SequenceResult.emsr_NameIllegal, _
                                "Illegal Name", _
                                "Illegal Name", _
                                "Copy")
            Exit Sub
        End If
        
        FmstrName = strWork
    End If
    
    Me.prHandle = pSrc.prHandle
    Me.prStep = pSrc.prStep
    Me.prReserve = pSrc.prReserve
    
    FmclsTimerSeq.Limit = pSrc.TimerSeq.Limit
    
    lngLp = 0
    Do While (lngLp < pSrc.Count)
    
        Set pWork = New MessageSequenceStep
        
        pWork.prMbcID = pSrc.StepByIndex(lngLp).prMbcID
        pWork.prParam = pSrc.StepByIndex(lngLp).prParam
        
        Call Err.Clear
        On Error Resume Next
        Call pWork.prSFUnit.Copy(pSrc.StepByIndex(lngLp).prSFUnit)
        lngErr = Err.Number
        On Error GoTo 0
        If lngErr <> 0 Then
            strErm = pWork.prSFUnit.ErrMsg
            strErf = pWork.prSFUnit.ErrProc
            Set pWork = Nothing
            Call zsubErrorRaise(lngErr, strErm, strErm, strErf)
            Exit Sub
        End If
        
        Call FmobjList.Add(pWork)
        
        Set pWork = Nothing
        
        lngLp = lngLp + 1
    Loop
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Count
' 出   力：ｽﾃｯﾌﾟのﾘｽﾄ数
' ===========================================================================
Public Property Get Count() As Long

    Count = FmobjList.Count
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LoadFromFile
' 機  能：ﾌｧｲﾙから1ｼｰｹﾝｽを読み込む
' 引  数：String               : ﾌﾙﾊﾟｽ形式のﾌｧｲﾙ名
'         StreamFunctionFolder : ｼｰｹﾝｽで参照しているｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝのﾏｽﾀｰﾘｽﾄ
' 戻り値：Long : 0:正常 n:ｴﾗｰ
' 備  考：本関数を使うには予めｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝのﾏｽﾀｰﾘｽﾄを完成しておく必要がある
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LoadFromFile(ByVal strFilename As String, ByRef pSFList As StreamFunctionFolder) As Long

    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim lngLp       As Long
    Dim lngErr      As Long
    Dim intPos      As Integer
    Dim blnDir      As Boolean
    Dim strName     As String
    Dim strParam    As String
    Dim strLine     As String
    Dim strErm      As String
    Dim strErf      As String
    Dim pWork       As StreamFunctionUnit
    Dim pStep       As MessageSequenceStep
    Dim pOpal       As New OpalClass
    Dim pSCOM       As New ScomClass
    Dim pFile       As New StringListClass
    Dim pLine       As New StringListClass
    
    
    lngRet = -1
    
    If FmstrName <> "" Then
        ' 重複定義
        Call zsubErrorRaise(E_SequenceResult.emsr_NameIllegal, _
                            "Duplicate define.", _
                            "Duplicate define.", _
                            "LoadFromFile")
        GoTo ExitFunc
    End If
    
    If (pSFList Is Nothing) Then
        ' ﾏｽﾀｰﾘｽﾄ 参照不可
        Call zsubErrorRaise(E_SequenceResult.emsr_Other, _
                            "Master list reference error.", _
                            "Master list reference error.", _
                            "LoadFromFile")
        GoTo ExitFunc
    End If
    
    ' ﾌｧｲﾙの存在確認
    If Not pOpal.ExistFile(strFilename) Then
        Call zsubErrorRaise(E_SequenceResult.emsr_FileIllegal, _
                            "File Illegal.", _
                            "File Illegal.", _
                            "LoadFromFile")
        GoTo ExitFunc
    End If

    ' ﾜｰｸ領域に読み込み
    If Not pFile.LoadFromFile(strFilename, True) Then
        Call zsubErrorRaise(E_SequenceResult.emsr_FileIllegal, _
                            "File Illegal.", _
                            "File Illegal.", _
                            "LoadFromFile")
        GoTo ExitFunc
    End If
    
    ' 物理的に大きすぎるﾌｧｲﾙ
    If &H7FFF& < pFile.Count Then
        Call zsubErrorRaise(E_SequenceResult.emsr_FileIllegal, _
                            "File Illegal.", _
                            "File Illegal.", _
                            "LoadFromFile")
        GoTo ExitFunc
    End If
    
    ' ｺﾒﾝﾄ除去
    lngLp = 0
    Do While lngLp < pFile.Count
        strLine = pFile.Strings(lngLp)
        If strLine = "" Or Left(strLine, 1) = MDEF_STR_REMARK Then
            Call pFile.Delete(lngLp)
        Else
            intPos = InStr(1, strLine, MDEF_STR_REMARK, vbTextCompare)
            If 0 < intPos Then
                lngAns = pSCOM.KeyInStr(1, strLine, MDEF_STR_REMARK, MDEF_STR_DELIMITER1, MDEF_STR_DELIMITER2)
                If 0 < lngAns Then
                    ' 行の中程以降からのｺﾒﾝﾄ除去
                    strLine = Trim(Left(strLine, (lngAns - 1)))
                End If
            End If
            pFile.Strings(lngLp) = strLine
            lngLp = lngLp + 1
        End If
    Loop
    
    ' 実ﾌｧｲﾙのﾚｺｰﾄﾞ数が無い
    If pFile.Count < 1 Then
        Call zsubErrorRaise(E_SequenceResult.emsr_FileIllegal, _
                            "File Illegal.", _
                            "File Illegal.", _
                            "LoadFromFile")
        GoTo ExitFunc
    End If
    
    ' 自身を一旦全消去
    Call Me.Release
    
    ' 分解＆登録
    lngLp = 0
    Do While (lngLp < pFile.Count)
    
        If lngLp = 0 Then
            ' 名前
            
            strName = Trim(pFile.Strings(lngLp))
            
            ' 制御文字・全角文字・一般禁止文字の判定
            If pSCOM.ExistCCode(strName) <> 0 _
               Or pSCOM.ExistJCode(strName) <> 0 _
               Or pSCOM.InStrCross(strName, " !%&-=\|{};+:*,./?^#$'()[]<>@~""") <> 0 Then
                Call zsubErrorRaise(E_SequenceResult.emsr_FileIllegal, _
                                    "ファイルロードエラー", _
                                    "File Illegal.", _
                                    "LoadFromFile")
                GoTo ExitFunc
            End If
            
            FmstrName = strName
            
        Else
            ' ｽﾃｯﾌﾟｼｰｹﾝｽ
            pLine.CommaText = pFile.Strings(lngLp)
            
            ' 要素不足
            If pLine.Count < 3 Then
                Call zsubErrorRaise(E_SequenceResult.emsr_FileIllegal, _
                                    "File Illegal.", _
                                    "File Illegal.", _
                                    "LoadFromFile")
                GoTo ExitFunc
            End If
                
            blnDir = pOpal.CBoolDef(pLine.Strings(0))
            strName = Trim(pLine.Strings(1))
            strParam = Trim(pLine.Strings(2))
            
            Set pWork = pSFList.UnitByName(strName)
            
            ' SFﾕﾆｯﾄ不在
            If (pWork Is Nothing) Then
                Call zsubErrorRaise(E_SequenceResult.emsr_FileIllegal, _
                                    "File Illegal.", _
                                    "File Illegal.", _
                                    "LoadFromFile")
                GoTo ExitFunc
            End If
            
            ' SF方向不一致
            If blnDir <> pWork.Head.BitDir Then
                Call zsubErrorRaise(E_SequenceResult.emsr_FileIllegal, _
                                    "File Illegal.", _
                                    "File Illegal.", _
                                    "LoadFromFile")
                GoTo ExitFunc
            End If
                
            Set pStep = New MessageSequenceStep
            
            pStep.prMbcID = ""
            pStep.prParam = strParam
            
            Call Err.Clear
            On Error Resume Next
            Call pStep.prSFUnit.Copy(pWork)
            lngErr = Err.Number
            On Error GoTo 0
            If lngErr <> 0 Then
                strErm = pStep.prSFUnit.ErrMsg
                strErf = pStep.prSFUnit.ErrProc
                Set pStep = Nothing
                Set pWork = Nothing
                Call zsubErrorRaise(lngErr, strErm, strErm, strErf)
                GoTo ExitFunc
            End If
            
            Call FmobjList.Add(pStep)
            
            Set pStep = Nothing
            Set pWork = Nothing
            
        End If
        
        lngLp = lngLp + 1
    Loop
    
    lngRet = 0
    
ExitFunc:
    Set pStep = Nothing
    Set pWork = Nothing
    LoadFromFile = lngRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：StepByIndex
' 出   力：ｽﾃｯﾌﾟ本体へのｲﾝﾃﾞｯｸｽ参照
' ===========================================================================
Public Property Get StepByIndex(ByVal lngIndex As Long) As MessageSequenceStep

    Call Err.Clear
    On Error Resume Next
    
    Set StepByIndex = FmobjList.Item((lngIndex + 1))
    
    If Err.Number <> 0 Then
        Set StepByIndex = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：StepBySF
' 出   力：ｽﾃｯﾌﾟ本体へのSF名参照
' ===========================================================================
Public Property Get StepBySF(ByVal strName As String) As MessageSequenceStep

    Dim pWork   As MessageSequenceStep
    
    
    Call Err.Clear
    On Error Resume Next
    
    For Each pWork In FmobjList
        If UCase(Trim(pWork.prSFUnit.Name)) = UCase(Trim(strName)) Then
            Set StepBySF = pWork
            Exit For
        End If
    Next pWork
    Set pWork = Nothing
    
    If Err.Number <> 0 Then
        Set StepBySF = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：StepBySFNum
' 機  能：SF番号にてｽﾃｯﾌﾟ本体を探す
' 引  数：Integer : ｽﾄﾘｰﾑ番号
'         Integer : ﾌｧﾝｸｼｮﾝ番号
'         Long    : ｵﾌﾟｼｮﾝ ｽﾃｯﾌﾟ番号格納変数
' 戻り値：MessageSequenceStep : ｽﾃｯﾌﾟ本体
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function StepBySFNum(ByVal intStrm As Integer, ByVal intFunc As Integer, Optional ByRef lngStep As Long) As MessageSequenceStep

    Dim pWork   As MessageSequenceStep
    
    
    Call Err.Clear
    On Error Resume Next
    
    lngStep = 0
    
    For Each pWork In FmobjList
        If pWork.prSFUnit.Head.StreamNum = intStrm And _
           pWork.prSFUnit.Head.FunctionNum = intFunc Then
            Set StepBySFNum = pWork
            Exit For
        End If
        lngStep = lngStep + 1
    Next pWork
    Set pWork = Nothing
    
    If Err.Number <> 0 Then
        Set StepBySFNum = Nothing
    End If
    
    On Error GoTo 0
    
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：StepBySysByte
' 出   力：ｽﾃｯﾌﾟ本体へのｼｽﾃﾑﾊﾞｲﾄ参照
' ===========================================================================
Public Property Get StepBySysByte(ByVal lngSysByte As Long) As MessageSequenceStep

    Dim pWork   As MessageSequenceStep
    
    
    Call Err.Clear
    On Error Resume Next
    
    For Each pWork In FmobjList
        If pWork.prSFUnit.Head.SystemByte = lngSysByte Then
            Set StepBySysByte = pWork
            Exit For
        End If
    Next pWork
    Set pWork = Nothing
    
    If Err.Number <> 0 Then
        Set StepBySysByte = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：StepByMbc
' 出   力：ｽﾃｯﾌﾟ本体へのMBCID参照
' ===========================================================================
Public Property Get StepByMbc(ByVal strMbcId As String) As MessageSequenceStep

    Dim pWork   As MessageSequenceStep
    
    
    Call Err.Clear
    On Error Resume Next
    
    For Each pWork In FmobjList
        If pWork.prMbcID = strMbcId Then
            Set StepByMbc = pWork
            Exit For
        End If
    Next pWork
    Set pWork = Nothing
    
    If Err.Number <> 0 Then
        Set StepByMbc = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Clear
' 機  能：ﾃﾞｰﾀを初期化する
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Clear()

    Dim lngVal  As Long
    Dim pWork   As MessageSequenceStep
    
    
    Call Err.Clear
    On Error Resume Next
    
    prStep = -1
    prReserve = 0
    FmlngErrNum = 0
    FmstrErrMsg = ""
    FmstrErrProc = ""
    
    For Each pWork In FmobjList
        With pWork
            lngVal = .prSFUnit.MsgHandle
            If lngVal <> 0 Then
                ' 何かの不具合で残存しているﾊﾝﾄﾞﾙがあれば消す的な動作の為、ここでは戻り値の確認不要
                Call HmiDeleteMessage(lngVal)
            End If
            Call .prSFUnit.Clear
            .prMbcID = ""
            .prParam = ""
        End With
    Next pWork
    
    Set pWork = Nothing
        
    On Error GoTo 0
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Name
' 出   力：名前
' ===========================================================================
Public Property Get Name() As String

    Name = FmstrName
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ErrMsg
' 出   力：最新ｴﾗｰﾒｯｾｰｼﾞの記憶文字列
' ===========================================================================
Public Property Get ErrMsg() As String

    ErrMsg = FmstrErrMsg
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ErrNum
' 出   力：最新ｴﾗｰ番号の記憶値
' ===========================================================================
Public Property Get ErrNum() As Long

    ErrNum = FmlngErrNum
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ErrProc
' 出   力：最新ｴﾗｰ発生ﾌﾟﾛｼｰｼﾞｬ名の記憶文字列
' ===========================================================================
Public Property Get ErrProc() As String

    ErrProc = FmstrErrProc
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LanguageMode
' 出   力：言語ﾓｰﾄﾞ値
' ===========================================================================
Public Property Get LanguageMode() As Long

    LanguageMode = FmlngLMode
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LanguageMode
' 入   力：言語ﾓｰﾄﾞ値
' ===========================================================================
Public Property Let LanguageMode(ByVal lngMode As Long)

    FmlngLMode = lngMode
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Release
' 機  能：ｼｰｹﾝｽﾃﾞｰﾀを開放する
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Release()

    
    Call Err.Clear
    On Error Resume Next
    
    Call Me.Clear
    
    prStep = -1
    prHandle = 0
    prReserve = 0
    FmlngErrNum = 0
    FmstrErrMsg = ""
    FmstrErrProc = ""
    FmstrName = ""
    
    Do While 0 < FmobjList.Count
        Call FmobjList.Remove(1)
    Loop
    
    On Error GoTo 0

End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：TimerSeq
' 出   力：会話間ﾀｲﾏｰへの参照
' ===========================================================================
Public Property Get TimerSeq() As TimeScaleClass

    Set TimerSeq = FmclsTimerSeq
    
End Property

' ---------------------------------------------------------------------------
' 関数名：zsubErrorRaise
' 機  能：ｴﾗｰ内部発報処理
' 引  数：Long    : ｴﾗｰ番号
'         String  : ｴﾗｰﾒｯｾｰｼﾞ和文
'         String  : ｴﾗｰﾒｯｾｰｼﾞ英文
'         String  : ｴﾗｰ機能名
' ---------------------------------------------------------------------------
Private Sub zsubErrorRaise(ByVal lngErr As Long, _
                           ByVal strErrJ As String, _
                           ByVal strErrE As String, _
                           ByVal strFunc As String)

    FmlngErrNum = lngErr
    If FmlngLMode = 0 Then
        FmstrErrMsg = Trim(strErrJ)
    Else
        FmstrErrMsg = Trim(strErrE)
    End If
    FmstrErrProc = FmstrName & "." & Trim(strFunc)
    
    Call Err.Raise(FmlngErrNum, FmstrErrProc, FmstrErrMsg)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    FmlngLMode = 1     ''' FmlngLMode = 0         '''  ''' martin 20170531 system set to english
    
    Call Me.Release
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ﾃﾞｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    Call Me.Release
    
End Sub

