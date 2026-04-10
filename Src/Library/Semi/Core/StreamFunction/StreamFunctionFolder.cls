VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "StreamFunctionFolder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：StreamFunctionFolder
' ﾌｧｲﾙ正式名：StreamFunctionFolder.cls
' ﾌｧｲﾙの説明：ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾕﾆｯﾄを管理する機能を提供する
'
'                       FirstRev.   2007/10/30 By T.Tometsuka. 設計
'                       Rev 00      2007/11/09 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2007/11/20 By T.Tometsuka. ｴﾗｰ処理統合化
'                       Rev 02      2009/02/03 By T.Tometsuka. SEMIｼﾘｰｽﾞとして標準ｸﾗｽ化
'                       Rev 03      2009/02/07 By T.Tometsuka. ｴﾗｰ検出強化
'                       Rev 04      2009/02/27 By T.Tometsuka. S/F検索関数追加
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
Private FmintErrLine            As Integer          ' 最新ｴﾗｰ発生行番号
Private FmlngErrNum             As Long             ' 最新ｴﾗｰ番号
Private FmstrErrMsg             As String           ' 最新ｴﾗｰﾒｯｾｰｼﾞ
Private FmstrErrFunc            As String           ' 最新ｴﾗｰ機能名
Private FmobjList               As New Collection   ' ｱｲﾃﾑﾘｽﾄ本体
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：AllocateLoad
' 機  能：ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝのﾌｧｲﾙﾛｰﾄﾞ確保処理
' 引  数：String : ﾌｧｲﾙ名
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub AllocateLoad(ByVal strFilename As String)

    Dim blnAns  As Boolean
    Dim lngErr  As Long
    Dim pUnit   As New StreamFunctionUnit
    
    
    Call Err.Clear
    On Error Resume Next
    pUnit.LanguageMode = FmlngLMode
    blnAns = pUnit.LoadFromFile(strFilename)
    lngErr = Err.Number
    On Error GoTo 0
    
    If lngErr <> 0 Then
        Call zsubErrorRaise(pUnit.ErrNum, _
                            pUnit.ErrMsg, _
                            pUnit.ErrMsg, _
                            pUnit.ErrProc, _
                            pUnit.ErrLine)
        Exit Sub
    End If
    
    If Not blnAns Then
        Call zsubErrorRaise(E_SFResult.esr_Other, _
                            "File load error", _
                            "File load error", _
                            "AllocateLoad")
        Exit Sub
    End If
    
    
    If Not (Me.UnitByName(pUnit.Name) Is Nothing) Then
        Call zsubErrorRaise(E_SFResult.esr_NameIllegal, _
                            "Duplicate define.", _
                            "Duplicate define.", _
                            "AllocateLoad")
        Exit Sub
    End If
    
    Call FmobjList.Add(pUnit, pUnit.Name)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：AllocateCopy
' 機  能：ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝｺﾋﾟｰ確保処理
' 引  数：StreamFunctionUnit : ｺﾋﾟｰ元
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub AllocateCopy(ByRef pSrc As StreamFunctionUnit)

    Dim lngErr      As Long
    Dim strWork     As String
    Dim pUnit       As StreamFunctionUnit
    
    
    If (pSrc Is Nothing) Then
        ' ｺﾋﾟｰ元 参照不可
        Call zsubErrorRaise(E_SFResult.esr_Other, _
                            "Copy source reference error.", _
                            "Copy source reference error.", _
                            "AllocateCopy")
    End If
    
    Set pUnit = Me.UnitByName(pSrc.Name)
    
    If Not (pUnit Is Nothing) Then
        Set pUnit = Nothing
        Call zsubErrorRaise(E_SFResult.esr_NameIllegal, _
                            "Duplicate define.", _
                            "Duplicate define.", _
                            "AllocateCopy")
        Exit Sub
    End If
    
    Set pUnit = New StreamFunctionUnit
    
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
    
    Call FmobjList.Add(pUnit, pSrc.Name)
    
    Set pUnit = Nothing
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Clear
' 機  能：全ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ内容初期化
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Clear()

    Dim pWork   As StreamFunctionUnit
    
    
    For Each pWork In FmobjList
        Call pWork.Clear
    Next pWork
    
    Set pWork = Nothing
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ErrMsg
' 出   力：最新ｴﾗｰﾒｯｾｰｼﾞの記憶文字列
' ===========================================================================
Public Property Get ErrMsg() As String

    ErrMsg = FmstrErrMsg
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ErrLine
' 出   力：最新ｴﾗｰ行番号
' ===========================================================================
Public Property Get ErrLine() As Integer

    ErrLine = FmintErrLine
    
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
' 関数名：ExistSFN
' 機  能：ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝの存在有無を調査 (USN/UFN 検出用)
' 引  数：Integer : ｽﾄﾘｰﾑ番号
'         Integer : ﾌｧﾝｸｼｮﾝ番号ｵﾌﾟｼｮﾝ (UFN検出時は指定が必要)
' 戻り値：Boolean : あれば True
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExistSFN(ByVal intSNum As Integer, Optional ByVal intFNum As Integer = -1) As Boolean

    Dim pWork   As StreamFunctionUnit
    Dim blnRet  As Boolean
    
    
    Call Err.Clear
    On Error Resume Next
    
    blnRet = False
    For Each pWork In FmobjList
        If pWork.Head.StreamNum = intSNum Then
            If pWork.Head.FunctionNum = intFNum Or intFNum < 0 Then
                blnRet = True
                Exit For
            End If
        End If
    Next pWork
    Set pWork = Nothing
    
    If Err.Number <> 0 Then
        blnRet = False
    End If
    
    On Error GoTo 0
    
    ExistSFN = blnRet
    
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

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitBySFN
' 出   力：SFﾕﾆｯﾄの参照
' ===========================================================================
Public Property Get UnitBySFN(ByVal intSNum As Integer, ByVal intFNum As Integer) As StreamFunctionUnit

    Dim pWork   As StreamFunctionUnit
    Dim strName As String
    
    
    Call Err.Clear
    On Error Resume Next
    
    Set UnitBySFN = Nothing

    strName = ""
    For Each pWork In FmobjList
        If pWork.Head.StreamNum = intSNum And pWork.Head.FunctionNum = intFNum Then
            strName = pWork.Name
            Exit For
        End If
    Next pWork
    Set pWork = Nothing
    
    If strName <> "" Then
        Set UnitBySFN = FmobjList.Item(strName)
    End If
    
    If Err.Number <> 0 Then
        Set UnitBySFN = Nothing
    End If
    
    On Error GoTo 0
    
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
                           ByVal strFunc As String, _
                           Optional ByVal intLine As Integer = 0)

    FmlngErrNum = lngErr
    If FmlngLMode = 0 Then
        FmstrErrMsg = Trim(strErrJ)
    Else
        FmstrErrMsg = Trim(strErrE)
    End If
    FmstrErrFunc = Trim(strFunc)
    FmintErrLine = intLine
    
    Call Err.Raise(FmlngErrNum, FmstrErrFunc, FmstrErrMsg)
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitList
' 出   力：配下のｱｲﾃﾑﾕﾆｯﾄの名前ﾘｽﾄを返す
' ===========================================================================
Public Property Get UnitList() As StringListClass

    Dim pWork   As StreamFunctionUnit
    Dim pRet    As New StringListClass
    
    
    For Each pWork In FmobjList
        Call pRet.Add(pWork.Name)
    Next pWork
        
    Set pWork = Nothing
    
    Set UnitList = pRet
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Copy
' 機  能：ｺﾋﾟｰを受ける
' 引  数：StreamFunctionFolder : ｺﾋﾟｰ元
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Copy(ByRef pSrc As StreamFunctionFolder)

    Dim lngLp   As Long
    
    
    
    If (pSrc Is Nothing) Then
        ' ｺﾋﾟｰ元 参照不可
        Call zsubErrorRaise(E_SFResult.esr_Other, _
                            "Copy source reference error.", _
                            "Copy source reference error.", _
                            "Copy")
        Exit Sub
    End If
    
    If (pSrc Is Me) Then
        ' ｺﾋﾟｰ元は自身
        Call zsubErrorRaise(E_SFResult.esr_Other, _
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

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ReleaseByIndex
' 機  能：ﾕﾆｯﾄ開放処理
' 引  数：Long : ｲﾝﾃﾞｯｸｽ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ReleaseByIndex(ByVal lngIndex As Long)

    Dim strWork As String
    Dim pUnit   As StreamFunctionUnit
    
    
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
        Call zsubErrorRaise(E_SFResult.esr_Other, _
                            "Undefinded stream function.", _
                            "Undefinded stream function.", _
                            "ReleaseByIndex")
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
    Dim pUnit   As StreamFunctionUnit
    
    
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
        Call zsubErrorRaise(E_SFResult.esr_NameIllegal, _
                            "Undefinded stream function.", _
                            "Undefinded stream function.", _
                            "ReleaseByName")
        Exit Sub
    End If
    
    Call FmobjList.Remove(strWork)
    
    Set pUnit = Nothing
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Count
' 出   力：変数のﾘｽﾄ数
' ===========================================================================
Public Property Get Count() As Long

    Count = FmobjList.Count
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitByIndex
' 出   力：SFﾕﾆｯﾄの参照
' ===========================================================================
Public Property Get UnitByIndex(ByVal lngIndex As Long) As StreamFunctionUnit

    Dim pWork   As StreamFunctionUnit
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
' ﾌﾟﾛﾊﾟﾃｨ：UnitByName
' 出   力：SFﾕﾆｯﾄの参照
' ===========================================================================
Public Property Get UnitByName(strName As String) As StreamFunctionUnit

    Dim strWork     As String
    Dim strItemName As String
    Dim Lp1         As Long
    Dim lngCount    As Long
    
    Call Err.Clear
    On Error Resume Next
    
    strWork = UCase(Trim(strName))
    
    ' Rep. 2014/10/01 by Y.Tanabe ***>「エラー発生時に中断」に設定すると、停止するので少し変更する
    'Set UnitByName = FmobjList.Item(strWork)
    Set UnitByName = Nothing
    lngCount& = FmobjList.Count
    If lngCount& > 0 Then
        For Lp1& = 1 To lngCount&
            strItemName$ = UCase(FmobjList.Item(Lp1&).Name$)
            If strItemName$ = strWork$ Then
                Set UnitByName = FmobjList.Item(strWork)
                Exit For
            End If
        Next Lp1&
    End If
    ' <***
    
    If Err.Number <> 0 Then
        Set UnitByName = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    FmlngLMode = 1     ''' FmlngLMode = 0         '''  ''' martin 20170531 system set to english
    FmintErrLine = 0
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

