VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "MessageSequenceFolder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：MessageSequenceFolder
' ﾌｧｲﾙ正式名：MessageSequenceFolder.cls
' ﾌｧｲﾙの説明：ﾒｯｾｰｼﾞｼｰｹﾝｽのﾕﾆｯﾄを管理する機能を提供する
'
'                       FirstRev.   2009/02/17 By T.Tometsuka. 設計
'                       Rev 00      2009/02/26 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/02/27 By T.Tometsuka. AllocateCopy関数修正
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
Private FmlngLMode              As Long             ' 言語ﾓｰﾄﾞ
Private FmlngErrNum             As Long             ' 最新ｴﾗｰ番号
Private FmstrErrMsg             As String           ' 最新ｴﾗｰﾒｯｾｰｼﾞ
Private FmstrErrFunc            As String           ' 最新ｴﾗｰ機能名
Private FmobjList               As New Collection   ' ｱｲﾃﾑﾘｽﾄ本体

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：AllocateCopy
' 機  能：ｺﾋﾟｰ確保処理
' 引  数：MessageSequenceUnit : ｺﾋﾟｰ元
'         Boolean             : 先頭挿入ﾌﾗｸﾞｵﾌﾟｼｮﾝ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub AllocateCopy(ByRef pSrc As MessageSequenceUnit, Optional ByVal blnTop As Boolean = False)

    Dim lngErr      As Long
    Dim strWork     As String
    Dim pUnit       As MessageSequenceUnit
    
    
    If (pSrc Is Nothing) Then
        ' ｺﾋﾟｰ元 参照不可
        Call zsubErrorRaise(E_SequenceResult.emsr_Other, _
                            "Copy source reference error.", _
                            "Copy source reference error.", _
                            "AllocateCopy")
    End If
    
    Set pUnit = Me.UnitByName(pSrc.Name)
    
    If Not (pUnit Is Nothing) Then
        Set pUnit = Nothing
        Call zsubErrorRaise(E_SequenceResult.emsr_NameIllegal, _
                            "Duplicate define.", _
                            "Duplicate define.", _
                            "AllocateCopy")
        Exit Sub
    End If
    
    Set pUnit = New MessageSequenceUnit
    
    Call Err.Clear
    On Error Resume Next
    Call pUnit.Copy(pSrc)
    lngErr = Err.Number
    On Error GoTo 0
    If lngErr <> 0 Then
        strWork = pUnit.ErrMsg
        Set pUnit = Nothing
        Call zsubErrorRaise(lngErr, _
                            strWork, _
                            strWork, _
                            "AllocateCopy")
        Exit Sub
    End If
    
    If Not blnTop Or FmobjList.Count < 1 Then
        Call FmobjList.Add(pUnit, pSrc.Name)
    Else
        Call FmobjList.Add(pUnit, pSrc.Name, 1)
    End If
    
    Set pUnit = Nothing
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：AllocateLoad
' 機  能：ﾌｧｲﾙﾛｰﾄﾞ確保処理
' 引  数：String               : ﾌｧｲﾙ名
'         StreamFunctionFolder : ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝのﾏｽﾀｰﾘｽﾄ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub AllocateLoad(ByVal strFilename As String, ByRef pSFList As StreamFunctionFolder)

    Dim lngAns  As Long
    Dim lngErr  As Long
    Dim pUnit   As New MessageSequenceUnit
    
    
    Call Err.Clear
    On Error Resume Next
    pUnit.LanguageMode = FmlngLMode
    lngAns = pUnit.LoadFromFile(strFilename, pSFList)
    lngErr = Err.Number
    On Error GoTo 0
    
    If lngErr <> 0 Then
        Call zsubErrorRaise(pUnit.ErrNum, _
                            pUnit.ErrMsg, _
                            pUnit.ErrMsg, _
                            pUnit.ErrProc)
        Exit Sub
    End If
    
    If lngAns <> 0 Then
        Call zsubErrorRaise(E_SequenceResult.emsr_Other, _
                            "File load error", _
                            "File load error", _
                            "AllocateLoad")
        Exit Sub
    End If
    
    
    If Not (Me.UnitByName(pUnit.Name) Is Nothing) Then
        Call zsubErrorRaise(E_SequenceResult.emsr_NameIllegal, _
                            "Duplicate define.", _
                            "Duplicate define.", _
                            "AllocateLoad")
        Exit Sub
    End If
    
    Call FmobjList.Add(pUnit, pUnit.Name)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Clear
' 機  能：全ﾕﾆｯﾄ内容初期化
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Clear()

    Dim pWork   As MessageSequenceUnit
    
    
    For Each pWork In FmobjList
        Call pWork.Clear
    Next pWork
    
    Set pWork = Nothing
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Copy
' 機  能：ｺﾋﾟｰを受ける
' 引  数：MessageSequenceFolder : ｺﾋﾟｰ元
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Copy(ByRef pSrc As MessageSequenceFolder)

    Dim lngLp   As Long
    
    
    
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
    
    Call Me.ReleaseByIndex(-1)
    
    lngLp = 0
    Do While (lngLp < pSrc.Count)
        Call Me.AllocateCopy(pSrc.UnitByIndex(lngLp))
        lngLp = lngLp + 1
    Loop
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Count
' 出   力：変数のﾘｽﾄ数
' ===========================================================================
Public Property Get Count() As Long

    Count = FmobjList.Count
    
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

    ErrProc = FmstrErrFunc
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：HandleToIndex
' 機  能：ｼｰｹﾝｽﾊﾝﾄﾞﾙ指定でｲﾝﾃﾞｯｸｽを探す
' 引  数：Long : ｼｰｹﾝｽﾊﾝﾄﾞﾙ値
' 戻り値：Long : ｲﾝﾃﾞｯｸｽ -1:不明 0～:当該ｲﾝﾃﾞｯｸｽ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function HandleToIndex(ByVal lngHandle As Long) As Long

    Dim lngRet  As Long
    Dim lngNum  As Long
    Dim pWork   As MessageSequenceUnit
    
    
    Call Err.Clear
    On Error Resume Next
    
    lngRet = -1
    
    lngNum = 0
    For Each pWork In FmobjList
        If pWork.prHandle = lngHandle Then
            lngRet = lngNum
            Exit For
        End If
        lngNum = lngNum + 1
    Next pWork
    Set pWork = Nothing
    
    If Err.Number <> 0 Then
        lngRet = -1
    End If
    
    On Error GoTo 0
    
    HandleToIndex = lngRet
    
End Function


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

    Dim lngLp   As Long
    
    
    FmlngLMode = lngMode
    
    lngLp = 0
    Do While (lngLp < Me.Count)
        Me.UnitByIndex(lngLp).LanguageMode = FmlngLMode
        lngLp = lngLp + 1
    Loop
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ReleaseByIndex
' 機  能：ﾕﾆｯﾄ開放処理
' 引  数：Long : ｲﾝﾃﾞｯｸｽ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ReleaseByIndex(ByVal lngIndex As Long)

    Dim strWork As String
    Dim pUnit   As MessageSequenceUnit
    
    
    If lngIndex < 0 Then
        ' 全消去
        Do While 0 < FmobjList.Count
            Call FmobjList.Remove(1)
        Loop
        Exit Sub
    End If
    
    Set pUnit = Me.UnitByIndex(lngIndex)
    
    If (pUnit Is Nothing) Then
        ' 指定名のﾕﾆｯﾄなし
        Call zsubErrorRaise(E_SequenceResult.emsr_Other, _
                            "Undefinded sequence unit.", _
                            "Undefinded sequence unit.", _
                            "ReleaseByIndex")
        Exit Sub
    End If
    
    strWork = pUnit.Name
    
    Call FmobjList.Remove(strWork)
    
    Set pUnit = Nothing
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ReleaseByHandle
' 機  能：ﾕﾆｯﾄ開放処理
' 引  数：Long : ﾊﾝﾄﾞﾙ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ReleaseByHandle(ByVal lngHandle As Long)

    Dim strWork As String
    Dim pUnit   As MessageSequenceUnit
    
    
    If lngHandle = 0 Then
        ' ﾊﾝﾄﾞﾙ値が無効の場合、何もしない
        Exit Sub
    End If
    
    Set pUnit = Me.UnitByHandle(lngHandle)
    
    If (pUnit Is Nothing) Then
        ' 指定名のﾕﾆｯﾄなし
        Call zsubErrorRaise(E_SequenceResult.emsr_Other, _
                            "Undefinded sequence unit.義", _
                            "Undefinded sequence unit.", _
                            "ReleaseByHandle")
        Exit Sub
    End If
    
    strWork = pUnit.Name
    
    Call FmobjList.Remove(strWork)
    
    Set pUnit = Nothing
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ReleaseByName
' 機  能：ﾕﾆｯﾄ開放処理
' 引  数：String : 定義名
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ReleaseByName(ByVal strName As String)

    Dim strWork As String
    Dim pUnit   As MessageSequenceUnit
    
    
    strWork = UCase(Trim(strName))
    
    If strWork = "" Then
        ' 全消去
        Do While 0 < FmobjList.Count
            Call FmobjList.Remove(1)
        Loop
        Exit Sub
    End If
    
    Set pUnit = Me.UnitByName(strWork)
    
    If (pUnit Is Nothing) Then
        ' 指定名のﾕﾆｯﾄなし
        Call zsubErrorRaise(E_SequenceResult.emsr_NameIllegal, _
                            "Undefinded sequence unit.", _
                            "Undefinded sequence unit.", _
                            "ReleaseByName")
        Exit Sub
    End If
    
    Call FmobjList.Remove(strWork)
    
    Set pUnit = Nothing
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitByIndex
' 引   数：ﾕﾆｯﾄｲﾝﾃﾞｯｸｽ
' 出   力：ﾕﾆｯﾄの参照
' ===========================================================================
Public Property Get UnitByIndex(ByVal lngIndex As Long) As MessageSequenceUnit

    Dim pWork   As MessageSequenceUnit
    Dim lngNum  As Long
    Dim strName As String
    
    
    Call Err.Clear
    On Error Resume Next
    
    Set UnitByIndex = Nothing

    lngNum = 0
    strName = ""
    If lngIndex < Me.Count Then
        For Each pWork In FmobjList
            If lngNum = lngIndex Then
                strName = pWork.Name
                Exit For
            End If
            lngNum = lngNum + 1
        Next pWork
        Set pWork = Nothing
    End If
    
    If strName <> "" Then
        Set UnitByIndex = FmobjList.Item(strName)
    End If
    
    If Err.Number <> 0 Then
        Set UnitByIndex = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitByHandle
' 引   数：ﾕﾆｯﾄﾊﾝﾄﾞﾙ
' 出   力：ﾕﾆｯﾄの参照
' ===========================================================================
Public Property Get UnitByHandle(ByVal lngHandle As Long) As MessageSequenceUnit

    Dim pWork   As MessageSequenceUnit
    Dim strName As String
    
    
    Call Err.Clear
    On Error Resume Next
    
    Set UnitByHandle = Nothing

    strName = ""
    For Each pWork In FmobjList
        If pWork.prHandle = lngHandle Then
            strName = pWork.Name
            Exit For
        End If
    Next pWork
    Set pWork = Nothing
    
    If strName <> "" Then
        Set UnitByHandle = FmobjList.Item(strName)
    End If
    
    If Err.Number <> 0 Then
        Set UnitByHandle = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitByMbcId
' 引   数：MBC識別ID
' 出   力：MBC識別IDと一致するｽﾃｯﾌﾟを含むﾕﾆｯﾄの参照
' ===========================================================================
Public Property Get UnitByMbcId(ByVal strMbcId As String) As MessageSequenceUnit

    Dim pWork   As MessageSequenceUnit
    Dim pStep   As MessageSequenceStep
    Dim strName As String
    
    
    Call Err.Clear
    On Error Resume Next
    
    Set UnitByMbcId = Nothing

    strName = ""
    For Each pWork In FmobjList
        Set pStep = pWork.StepByMbc(strMbcId)
        If Not (pStep Is Nothing) Then
            Set UnitByMbcId = pWork
            Exit For
        End If
        Set pStep = Nothing
    Next pWork
    
    Set pStep = Nothing
    Set pWork = Nothing
    
    If Err.Number <> 0 Then
        Set UnitByMbcId = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitByName
' 引   数：ﾕﾆｯﾄ名
' 出   力：ﾕﾆｯﾄの参照
' ===========================================================================
Public Property Get UnitByName(strName As String) As MessageSequenceUnit

    Dim strWork As String
    
    Call Err.Clear
    On Error Resume Next
    
    strWork = UCase(Trim(strName))
    
    Set UnitByName = FmobjList.Item(strWork)
    
    If Err.Number <> 0 Then
        Set UnitByName = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitBySysByte
' 引   数：ｼｽﾃﾑﾊﾞｲﾄ値
' 出   力：ｼｽﾃﾑﾊﾞｲﾄ値と一致するｽﾃｯﾌﾟを含むﾕﾆｯﾄの参照
' ===========================================================================
Public Property Get UnitBySysByte(ByVal lngSysByte As Long) As MessageSequenceUnit

    Dim pWork   As MessageSequenceUnit
    Dim pStep   As MessageSequenceStep
    Dim strName As String
    
    
    Call Err.Clear
    On Error Resume Next
    
    Set UnitBySysByte = Nothing

    strName = ""
    For Each pWork In FmobjList
        Set pStep = pWork.StepBySysByte(lngSysByte)
        If Not (pStep Is Nothing) Then
            Set UnitBySysByte = pWork
            Exit For
        End If
        Set pStep = Nothing
    Next pWork
    
    Set pStep = Nothing
    Set pWork = Nothing
    
    If Err.Number <> 0 Then
        Set UnitBySysByte = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitBySFNum
' 引   数：ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ番号
' 出   力：ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ番号と一致するｽﾃｯﾌﾟを含むﾕﾆｯﾄの参照
' ===========================================================================
Public Property Get UnitBySFNum(ByVal intStrm As Integer, ByVal intFunc As Integer) As MessageSequenceUnit

    Dim pWork   As MessageSequenceUnit
    Dim pStep   As MessageSequenceStep
    
    
    Call Err.Clear
    On Error Resume Next
    
    Set UnitBySFNum = Nothing

    For Each pWork In FmobjList
        Set pStep = pWork.StepBySFNum(intStrm, intFunc)
        If Not (pStep Is Nothing) Then
            Set UnitBySFNum = pWork
            Exit For
        End If
        Set pStep = Nothing
    Next pWork
    
    Set pStep = Nothing
    Set pWork = Nothing
    
    If Err.Number <> 0 Then
        Set UnitBySFNum = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitByTopSF
' 引   数：ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ番号
' 出   力：先頭ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ番号と一致するｽﾃｯﾌﾟを含むﾕﾆｯﾄの参照
' ===========================================================================
Public Property Get UnitByTopSF(ByVal intStrm As Integer, ByVal intFunc As Integer) As MessageSequenceUnit

    Dim lngLp   As Long
    Dim pWork   As MessageSequenceUnit
    Dim pStep   As MessageSequenceStep
    
    
    Call Err.Clear
    On Error Resume Next
    
    Set UnitByTopSF = Nothing

    For Each pWork In FmobjList
        Set pStep = pWork.StepByIndex(0)
        If pStep.prSFUnit.Head.StreamNum = intStrm And pStep.prSFUnit.Head.FunctionNum = intFunc Then
            Set UnitByTopSF = pWork
            Exit For
        End If
        Set pStep = Nothing
    Next pWork
    
    Set pStep = Nothing
    Set pWork = Nothing
    
    If Err.Number <> 0 Then
        Set UnitByTopSF = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitList
' 出   力：配下のﾕﾆｯﾄの名前ﾘｽﾄを返す
' ===========================================================================
Public Property Get UnitList() As StringListClass

    Dim pWork   As MessageSequenceUnit
    Dim pRet    As New StringListClass
    
    
    For Each pWork In FmobjList
        Call pRet.Add(pWork.Name)
    Next pWork
        
    Set pWork = Nothing
    
    Set UnitList = pRet
    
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
    FmstrErrFunc = Trim(strFunc)
    
    Call Err.Raise(FmlngErrNum, FmstrErrFunc, FmstrErrMsg)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    FmlngLMode = 1     ''' FmlngLMode = 0         '''  ''' martin 20170531 system set to english
    FmlngErrNum = 0
    FmstrErrMsg = ""
    FmstrErrFunc = ""
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ﾃﾞｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    Call Me.ReleaseByIndex(-1)
    
End Sub

