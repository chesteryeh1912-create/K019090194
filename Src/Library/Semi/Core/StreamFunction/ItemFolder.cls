VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ItemFolder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ｱｲﾃﾑﾌｫﾙﾀﾞｸﾗｽ
' ﾌｧｲﾙ正式名：ItemFolder.cls
' ﾌｧｲﾙの説明：ｱｲﾃﾑﾕﾆｯﾄを群管理する機能を提供するｸﾗｽ
'
'                       FirstRev.   2007/10/16 By T.Tometsuka. 設計
'                       Rev 00      2007/11/01 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2007/11/20 By T.Tometsuka. ｴﾗｰ処理統合化
'                       Rev 02      2008/11/26 By T.Tometsuka. SHEmulator 特化版
'                       Rev 03      2009/02/06 By T.Tometsuka. SEMIｼﾘｰｽﾞとして標準ｸﾗｽ化
'                       Rev 04      2009/04/01 By T.Tometsuka. ｴﾗｰ検出強化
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
Private FmlngLMode      As Long             ' 言語ﾓｰﾄﾞ
Private FmlngErrNum     As Long             ' ｴﾗｰ番号記憶
Private FmstrErrMsg     As String           ' ｴﾗｰﾒｯｾｰｼﾞ記憶
Private FmstrErrProc    As String           ' ｴﾗｰ機能記憶
Private FmobjList       As New Collection   ' ｱｲﾃﾑﾘｽﾄ本体
' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ErrNum
' 出   力：最新ｴﾗｰ番号の記憶値
' ===========================================================================
Public Property Get ErrNum() As Long

    ErrNum = FmlngErrNum
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ErrMsg
' 出   力：最新ｴﾗｰﾒｯｾｰｼﾞの記憶文字列
' ===========================================================================
Public Property Get ErrMsg() As String

    ErrMsg = FmstrErrMsg
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ErrProc
' 出   力：最新ｴﾗｰ発生ﾌﾟﾛｼｰｼﾞｬ名の記憶文字列
' ===========================================================================
Public Property Get ErrProc() As String

    ErrProc = FmstrErrProc
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Clear
' 機  能：全ｱｲﾃﾑ内容初期化
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Clear()

    Dim pWork   As ItemUnit
    
    
    For Each pWork In FmobjList
        Call pWork.Clear
    Next pWork
    
    Set pWork = Nothing
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitList
' 出   力：配下のｱｲﾃﾑﾕﾆｯﾄの名前ﾘｽﾄを返す
' ===========================================================================
Public Property Get UnitList() As StringListClass

    Dim pWork   As ItemUnit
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
    FmstrErrProc = Trim(strFunc)
    
    Call Err.Raise(FmlngErrNum, FmstrErrProc, FmstrErrMsg)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：AllocateCopy
' 機  能：ｱｲﾃﾑｺﾋﾟｰ確保処理
' 引  数：ItemUnit : ｺﾋﾟｰ元
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub AllocateCopy(ByRef pSrc As ItemUnit)

    Dim lngErr      As Long
    Dim strWork     As String
    Dim pUnit       As ItemUnit
    
    
    If (pSrc Is Nothing) Then
        ' ｺﾋﾟｰ元 参照不可
        Call zsubErrorRaise(E_ItemResult.eir_Other, _
                            "Copy source reference error.", _
                            "Copy source reference error.", _
                            "AllocateCopy")
    End If
    
    Set pUnit = Me.UnitByName(pSrc.Name)
    
    If Not (pUnit Is Nothing) Then
        Set pUnit = Nothing
        Call zsubErrorRaise(E_ItemResult.eir_NameIllegal, _
                            "Duplicate define.", _
                            "Duplicate define.", _
                            "AllocateCopy")
        Exit Sub
    End If
    
    Set pUnit = New ItemUnit
    
    Call Err.Clear
    On Error Resume Next
    Call pUnit.Copy(pSrc)
    lngErr = Err.Number
    On Error GoTo 0
    If lngErr <> 0 Then
        strWork = pUnit.ErrMsg
        Call zsubErrorRaise(lngErr, strWork, strWork, "AllocateCopy")
        Exit Sub
    End If
    
    Call FmobjList.Add(pUnit, pSrc.Name)
    
    Set pUnit = Nothing
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：AllocateDefine
' 機  能：ｱｲﾃﾑ確保処理
' 引  数：String     : 変数名
'         E_ItemMode : 変数ﾓｰﾄﾞ
'         Long       : 配列数(ｵﾌﾟｼｮﾝ指定)
'         Integer    : 長さ(ｵﾌﾟｼｮﾝ指定)
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub AllocateDefine(ByVal strName As String, ByVal enmMode As E_ItemMode, Optional ByVal lngCount As Long = 1, Optional ByVal intLength As Integer = 0)

    Dim strWork     As String
    Dim pUnit       As ItemUnit
    
    
    strWork = Trim(strName)
    
    Set pUnit = Me.UnitByName(UCase(strWork))
    
    If Not (pUnit Is Nothing) Then
        Set pUnit = Nothing
        Call zsubErrorRaise(E_ItemResult.eir_NameIllegal, _
                            "Duplicate define.", _
                            "Duplicate define.", _
                            "AllocateDefine")
        Exit Sub
    End If
    
    Set pUnit = New ItemUnit
        
    Call pUnit.Define(strWork, enmMode, lngCount, intLength)
    
    Call FmobjList.Add(pUnit, strWork)
    
    Set pUnit = Nothing
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Copy
' 機  能：ｺﾋﾟｰを受ける
' 引  数：ItemFolder : ｺﾋﾟｰ元
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Copy(ByRef pSrc As ItemFolder)

    Dim lngLp   As Long
    
    
    If (pSrc Is Nothing) Then
        ' ｺﾋﾟｰ元 参照不可
        Call zsubErrorRaise(E_ItemResult.eir_Other, _
                            "Copy source reference error.", _
                            "Copy source reference error.", _
                            "Copy")
        Exit Sub
    End If
    
    If (pSrc Is Me) Then
        ' ｺﾋﾟｰ元は自身
        Call zsubErrorRaise(E_ItemResult.eir_Other, _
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
' ﾌﾟﾛﾊﾟﾃｨ：UnitByName
' 出   力：ｱｲﾃﾑ本体への参照
' ===========================================================================
Public Property Get UnitByName(strName As String) As ItemUnit

    Dim strWork     As String
    Dim strItemName As String
    Dim Lp1         As Long
    Dim lngCount    As Long
    
    Call Err.Clear
    On Error Resume Next
    
    strWork = UCase(Trim(strName))
    
    ' Rep. 2014/10/01 by Y.Tanabe ***>「エラー発生時に中断」に設定すると、停止するので少し変更する
    'Set UnitByName = FmobjList.Item(strWork)
    lngCount& = FmobjList.Count
    Set UnitByName = Nothing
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

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitByIndex
' 出   力：ｱｲﾃﾑ本体へのｲﾝﾃﾞｯｸｽ参照
' ===========================================================================
Public Property Get UnitByIndex(ByVal lngIndex As Long) As ItemUnit

    Dim pWork   As ItemUnit
    Dim lngNum  As Long
    Dim strName As String
    
    
    Call Err.Clear
    On Error Resume Next
    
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
' ﾌﾟﾛﾊﾟﾃｨ：Count
' 出   力：変数のﾘｽﾄ数
' ===========================================================================
Public Property Get Count() As Long

    Count = FmobjList.Count
    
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

    Dim lngLp   As Long
    
    
    FmlngLMode = lngMode
    
    lngLp = 0
    Do While (lngLp < Me.Count)
        Me.UnitByIndex(lngLp).LanguageMode = FmlngLMode
        lngLp = lngLp + 1
    Loop
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ModeToStrF
' 機  能：ｱｲﾃﾑﾀｲﾌﾟ指定で文字名称を得る
' 引  数：E_ItemMode : ｱｲﾃﾑﾀｲﾌﾟ列挙値
' 戻り値：String : ｱｲﾃﾑﾀｲﾌﾟ名
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ModeToStr(enmMode As E_ItemMode) As String

    Dim strWork As String
    
    Select Case enmMode
        Case E_ItemMode.eim_F10_Binary: strWork = "F10"     '  2進
        Case E_ItemMode.eim_F11_Bool:   strWork = "F11"     '  真理値
        Case E_ItemMode.eim_F20_Ascii:  strWork = "F20"     '  ｱｽｷｰ
        'Case E_ItemMode.eim_F21_Jis:    strWork = "F21"     '  JIS-8
        'Case E_ItemMode.eim_F22_Char:   strWork = "F22"     '  2ﾊﾞｲﾄｷｬﾗ
        'Case E_ItemMode.eim_F30_SInt8:  strWork = "F30"     '  8ﾊﾞｲﾄ整数(符号付き)
        Case E_ItemMode.eim_F31_SInt1:  strWork = "F31"     '  1ﾊﾞｲﾄ整数(符号付き)
        Case E_ItemMode.eim_F32_SInt2:  strWork = "F32"     '  2ﾊﾞｲﾄ整数(符号付き)
        Case E_ItemMode.eim_F34_SInt4:  strWork = "F34"     '  4ﾊﾞｲﾄ整数(符号付き)
        Case E_ItemMode.eim_F40_Float8: strWork = "F40"     '  8ﾊﾞｲﾄ浮動小数点
        Case E_ItemMode.eim_F44_Float4: strWork = "F44"     '  4ﾊﾞｲﾄ浮動小数点
        'Case E_ItemMode.eim_F50_USInt8: strWork = "F50"     '  8ﾊﾞｲﾄ整数(符号無し)
        Case E_ItemMode.eim_F51_USInt1: strWork = "F51"     '  1ﾊﾞｲﾄ整数(符号無し)
        Case E_ItemMode.eim_F52_USInt2: strWork = "F52"     '  2ﾊﾞｲﾄ整数(符号無し)
        Case E_ItemMode.eim_F54_USInt4: strWork = "F54"     '  4ﾊﾞｲﾄ整数(符号無し)
        Case E_ItemMode.eim_Void:       strWork = "VOID"
        Case E_ItemMode.eim_F99_Variant: strWork = "F99"    '  値
        Case Else:                      strWork = ""
    End Select
    
    ModeToStr = strWork
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ReleaseByName
' 機  能：ｱｲﾃﾑ開放処理
' 引  数：String : 変数名
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ReleaseByName(ByVal strName As String)

    Dim strWork As String
    Dim pUnit   As ItemUnit
    
    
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
        Call zsubErrorRaise(E_ItemResult.eir_NameIllegal, _
                            "Undefinded item.", _
                            "Undefinded item.", _
                            "ReleaseByName")
        Exit Sub
    End If
    
    Call FmobjList.Remove(strWork)
    
    Set pUnit = Nothing
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ReleaseByIndex
' 機  能：ｱｲﾃﾑ開放処理
' 引  数：Long : ｲﾝﾃﾞｯｸｽ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ReleaseByIndex(ByVal lngIndex As Long)

    Dim strWork As String
    Dim pUnit   As ItemUnit
    
    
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
        Call zsubErrorRaise(E_ItemResult.eir_Index, _
                            "Undefinded item.", _
                            "Undefinded item.", _
                            "ReleaseByIndex")
        Exit Sub
    End If
    
    strWork = pUnit.Name
    
    Call FmobjList.Remove(strWork)
    
    Set pUnit = Nothing
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ModeFromStr
' 機  能：文字指定でｱｲﾃﾑﾀｲﾌﾟを得る
' 引  数：String : ｱｲﾃﾑﾀｲﾌﾟ名
' 戻り値：E_ItemMode : ｱｲﾃﾑﾀｲﾌﾟ列挙値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ModeFromStr(strMode As String) As E_ItemMode

    Dim strWork As String
    Dim enmRet  As E_ItemMode
    
    
    enmRet = E_ItemMode.eim_Void
    
    strWork = UCase(Trim(strMode))
    Select Case strWork
        Case "F10":     enmRet = E_ItemMode.eim_F10_Binary  '  2進
        Case "F11":     enmRet = E_ItemMode.eim_F11_Bool    '  真理値
        Case "F20":     enmRet = E_ItemMode.eim_F20_Ascii   '  ｱｽｷｰ
        'Case "F21":     enmRet = E_ItemMode.eim_F21_Jis     '  JIS-8
        'Case "F22":     enmRet = E_ItemMode.eim_F22_Char    '  2ﾊﾞｲﾄｷｬﾗ
        'Case "F30":     enmRet = E_ItemMode.eim_F30_SInt8   '  8ﾊﾞｲﾄ整数(符号付き)
        Case "F31":     enmRet = E_ItemMode.eim_F31_SInt1   '  1ﾊﾞｲﾄ整数(符号付き)
        Case "F32":     enmRet = E_ItemMode.eim_F32_SInt2   '  2ﾊﾞｲﾄ整数(符号付き)
        Case "F34":     enmRet = E_ItemMode.eim_F34_SInt4   '  4ﾊﾞｲﾄ整数(符号付き)
        Case "F40":     enmRet = E_ItemMode.eim_F40_Float8  '  8ﾊﾞｲﾄ浮動小数点
        Case "F44":     enmRet = E_ItemMode.eim_F44_Float4  '  4ﾊﾞｲﾄ浮動小数点
        'Case "F50":     enmRet = E_ItemMode.eim_F50_USInt8  '  8ﾊﾞｲﾄ整数(符号無し)
        Case "F51":     enmRet = E_ItemMode.eim_F51_USInt1  '  1ﾊﾞｲﾄ整数(符号無し)
        Case "F52":     enmRet = E_ItemMode.eim_F52_USInt2  '  2ﾊﾞｲﾄ整数(符号無し)
        Case "F54":     enmRet = E_ItemMode.eim_F54_USInt4  '  4ﾊﾞｲﾄ整数(符号無し)
        Case "F99":     enmRet = E_ItemMode.eim_F99_Variant  '  値
    End Select
    
    ModeFromStr = enmRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    FmlngLMode = 1     ''' FmlngLMode = 0         '''  ''' martin 20170531 system set to english
    FmlngErrNum = 0
    FmstrErrMsg = ""
    FmstrErrProc = ""
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ﾃﾞｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    Call Me.ReleaseByIndex(-1)
    
End Sub

