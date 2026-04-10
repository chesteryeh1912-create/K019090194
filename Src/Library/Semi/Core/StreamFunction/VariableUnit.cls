VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VariableUnit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：変数ﾕﾆｯﾄｸﾗｽ
' ﾌｧｲﾙ正式名：VariableUnit.cls
' ﾌｧｲﾙの説明：ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝの変数ﾕﾆｯﾄの最小単位の機能を提供するｸﾗｽ
'
'                       FirstRev.   2005/12/15 By T.Tometsuka. 設計
'                       Rev 00      2006/02/01 By T.Tometsuka. 1次ﾘﾘｰｽ(YEWMACｴﾐｭﾚｰﾀ設計の基礎技術としての試用ﾘﾘｰｽ)
'                       Rev 01      2007/10/15 By T.Tometsuka. 2次ﾘﾘｰｽ(ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝのｱｲﾃﾑ定義処理対応を狙った試用ﾘﾘｰｽ)
'                       Rev 03      2007/11/01 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 04      2007/11/20 By T.Tometsuka. ｴﾗｰ処理統合化
'                       Rev 05      2009/02/03 By T.Tometsuka. SEMIｼﾘｰｽﾞとして標準ｸﾗｽ化
'                       Rev 06      2009/02/05 By T.Tometsuka. Valueﾌﾟﾛﾊﾟﾃｨの配列範囲外ﾁｪｯｸ修正
'                       Rev 07      2009/02/07 By T.Tometsuka. ｴﾗｰ検出強化
'                       Rev 08      2009/02/09 By T.Tometsuka. Copyﾒｿｯﾄﾞのｴﾗｰ検出ﾊﾞｸﾞ修正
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
' 外部提供用 列挙定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Enum E_VarMode                       ' 変数型列挙体
    evm_Void = 0                            '  無効な型
    evm_Long                                '  整数型
    evm_String                              '  文字型
    evm_Float                               '  浮動小数点型
End Enum

Public Enum E_VarResult                             ' 変数操作結果列挙体
    evr_Other = (DEF_SEMILIB_ERRCODE_BASE + 100)    '  その他
    evr_NameIllegal                                 '  名前の不正
    evr_TypeIllegal                                 '  型の不正
    evr_Index                                       '  配列の不正
    evr_ReadOnly                                    '  読取属性ﾓｰﾄﾞ違反
End Enum


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ﾌﾟﾛﾊﾟﾃｨ変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private FmenmType       As E_VarMode        ' 型情報
Private FmblnReadOnly   As Boolean          ' 読み取り専用属性
Private FmstrName       As String           ' 名前
Private FmlngCount      As Long             ' 配列数(最低1個は存在する)
Private FmlngErrNum     As Long             ' ｴﾗｰ番号
Private FmstrErrMsg     As String           ' ｴﾗｰﾒｯｾｰｼﾞ記憶
Private FmstrErrProc    As String           ' ｴﾗｰ機能記憶
Private FmlngLMode      As Long             ' 言語ﾓｰﾄﾞ 0:日本語
Private FmvntValue()    As Variant          ' 値

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Copy
' 機  能：ｺﾋﾟｰを受ける
' 引  数：VariableUnit : ｺﾋﾟｰ元
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Copy(ByRef pSrc As VariableUnit)

    Dim lngLp   As Long
    Dim lngErr  As Long
    Dim strErr  As String
    Dim vntVar  As Variant
    
    
    If FmstrName <> "" Then
        ' 重複定義ｴﾗｰ
        Call zsubErrorRaise(E_VarResult.evr_NameIllegal, _
                            "重複定義", _
                            "Duplicate define.", _
                            "Copy")
        Exit Sub
    End If
    
    If (pSrc Is Nothing) Then
        ' ｺﾋﾟｰ元 参照不可
        Call zsubErrorRaise(E_VarResult.evr_Other, _
                            "コピー元参照不可", _
                            "Copy source reference error.", _
                            "Copy")
        Exit Sub
    End If
    
    If (pSrc Is Me) Then
        ' ｺﾋﾟｰ元は自身
        Call zsubErrorRaise(E_VarResult.evr_Other, _
                            "コピー元不正", _
                            "Copy source illegal.", _
                            "Copy")
        Exit Sub
    End If
    
    Me.LanguageMode = pSrc.LanguageMode
    
    Call Me.Define(pSrc.Name, pSrc.VarMode, pSrc.Count)
    
    Call Err.Clear
    On Error Resume Next
    
    lngLp = 0
    Do While (lngLp < pSrc.Count)
        If pSrc.IsString Then
            vntVar = CStr(pSrc.Value(lngLp))
        ElseIf pSrc.IsNumeric Then
            vntVar = CLng(pSrc.Value(lngLp))
        Else
            vntVar = CDbl(pSrc.Value(lngLp))
        End If
        lngErr = Err.Number
        If lngErr <> 0 Then
            strErr = pSrc.ErrMsg
            GoTo ErrSub
        End If
        
        If Me.IsString Then
            Me.Value(lngLp) = CStr(vntVar)
        ElseIf pSrc.IsNumeric Then
            Me.Value(lngLp) = CLng(vntVar)
        Else
            Me.Value(lngLp) = CDbl(vntVar)
        End If
        lngErr = Err.Number
        If lngErr <> 0 Then
            strErr = Me.ErrMsg
            GoTo ErrSub
        End If
        
        lngLp = lngLp + 1
    Loop
    
    Me.ReadOnly = pSrc.ReadOnly
    
    On Error GoTo 0
    
    Exit Sub

ErrSub:
    On Error GoTo 0
    Call zsubErrorRaise(lngErr, strErr, strErr, "Copy")
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Define
' 機  能：宣言
' 引  数：String    : 名前
'         E_VarMode : 型
'         Long      : 配列数
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Define(ByVal strName As String, ByVal enmMode As E_VarMode, Optional ByVal lngCount As Long = 1)

    Dim intLp   As Integer
    Dim strChr  As String


    If FmstrName <> "" Then
        ' 名前の重複定義ｴﾗｰ
        Call zsubErrorRaise(E_VarResult.evr_NameIllegal, _
                            "重複定義", _
                            "Duplicate define.", _
                            "Define")
        Exit Sub
    End If
    
    If Trim(strName) = "" Then
        ' 不正な名前の定義ｴﾗｰ (短い)
        Call zsubErrorRaise(E_VarResult.evr_NameIllegal, _
                            "不正な変数名", _
                            "Illegal Name", _
                            "Define")
        Exit Sub
    End If
    
    If 32767 < Len(Trim(strName)) Then
        ' 不正な名前の定義ｴﾗｰ (長い)
        Call zsubErrorRaise(E_VarResult.evr_NameIllegal, _
                            "不正な変数名", _
                            "Illegal Name", _
                            "Define")
        Exit Sub
    End If
    
    intLp = 1
    Do While (intLp <= Len(strName))
    
        strChr = Mid(strName, intLp, 1)
        
        If InStr(1, " !%&-=\|{};+:*,./?^#$'()[]<>@~""", strChr) <> 0 Then
            ' 不正な名前の定義ｴﾗｰ(禁止文字)
            Call zsubErrorRaise(E_VarResult.evr_NameIllegal, _
                                "不正な変数名", _
                                "Illegal Name", _
                                "Name")
            Exit Sub
        End If
        
        If Asc(strChr) < &H20 And &H7E < Asc(strChr) Then
            ' 不正な名前の定義ｴﾗｰ(英数字以外)
            Call zsubErrorRaise(E_VarResult.evr_NameIllegal, _
                                "不正な変数名", _
                                "Illegal Name", _
                                "Name")
            Exit Sub
        End If
        
        If intLp = 1 Then
            If &H30 <= Asc(strChr) And Asc(strChr) <= &H39 Then
                ' 不正な名前の定義ｴﾗｰ(先頭が数字)
                Call zsubErrorRaise(E_VarResult.evr_NameIllegal, _
                                    "不正な変数名", _
                                    "Illegal Name", _
                                    "Name")
                Exit Sub
            End If
        End If
        
        intLp = intLp + 1
    Loop
    
    
    If lngCount < 1 Then
        ' 配列数が少なすぎるｴﾗｰ
        Call zsubErrorRaise(E_VarResult.evr_Index, _
                            "配列数が少なすぎる", _
                            "The number of arrays is little.", _
                            "Define")
        Exit Sub
    End If
    
    ReDim Preserve FmvntValue(0 To (lngCount - 1))
    
    FmlngCount = lngCount
    FmenmType = enmMode
    FmstrName = Trim(strName)
    
    Call Me.Clear
    
End Sub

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
' ﾌﾟﾛﾊﾟﾃｨ：IsString
' 出   力：文字型かどうかを返す
' ===========================================================================
Public Property Get IsFloat() As Boolean

    IsFloat = (FmenmType = E_VarMode.evm_Float)
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：IsNumeric
' 出   力：整数型かどうかを返す
' ===========================================================================
Public Property Get IsNumeric() As Boolean

    IsNumeric = (FmenmType = E_VarMode.evm_Long)
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LanguageMode
' 入   力：言語ﾓｰﾄﾞ値
' ===========================================================================
Public Property Let LanguageMode(ByVal lngMode As Long)

    FmlngLMode = lngMode
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LanguageMode
' 出   力：言語ﾓｰﾄﾞ値
' ===========================================================================
Public Property Get LanguageMode() As Long

    LanguageMode = FmlngLMode
    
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

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：IsString
' 出   力：文字型かどうかを返す
' ===========================================================================
Public Property Get IsString() As Boolean

    IsString = (FmenmType = E_VarMode.evm_String)
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Clear
' 機  能：変数(配列の場合、全要素)の値を初期化する
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Clear()

    Dim lngLp   As Long
    
    
    If FmblnReadOnly Then
        Call zsubErrorRaise(E_VarResult.evr_ReadOnly, _
                            "読取属性変数の初期化しようとした", _
                            "Because the variable is an attribute only for reading, the operation cannot be done.", _
                            "Clear")
        Exit Sub
    End If
    
    lngLp = 0
    Do While (lngLp < FmlngCount)
        Select Case FmenmType
            Case E_VarMode.evm_Long:        FmvntValue(lngLp) = CLng(0)
            Case E_VarMode.evm_String:      FmvntValue(lngLp) = CStr("")
            Case E_VarMode.evm_Float:       FmvntValue(lngLp) = CDbl(0)
            Case Else:                      FmvntValue(lngLp) = CVar(vbEmpty)
        End Select
        lngLp = lngLp + 1
    Loop
    
    FmlngErrNum = 0
    FmstrErrMsg = ""
    FmstrErrProc = ""
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Count
' 出   力：配列数
' ===========================================================================
Public Property Get Count() As Long

    Count = FmlngCount
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Elase
' 機  能：変数・配列を初期化する(配列も消えます)
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Elase()

    If FmblnReadOnly Then
        Call zsubErrorRaise(E_VarResult.evr_ReadOnly, _
                            "読取属性変数の初期化しようとした", _
                            "Because the variable is an attribute only for reading, the operation cannot be done.", _
                            "Elase")
        Exit Sub
    End If
    
    Call Me.Resize(1)
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Name
' 出   力：名前
' ===========================================================================
Public Property Get Name() As String

    Name = FmstrName
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ReadOnly
' 入   力：読取属性
' ===========================================================================
Public Property Let ReadOnly(ByVal blnMode As Boolean)

    FmblnReadOnly = blnMode
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ReadOnly
' 出   力：読取属性
' ===========================================================================
Public Property Get ReadOnly() As Boolean

    ReadOnly = FmblnReadOnly
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Release
' 機  能：変数ﾃﾞｰﾀを開放する
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Release()

    FmenmType = E_VarMode.evm_Void      ' 型情報
    FmblnReadOnly = False               ' 読み取り専用属性
    FmstrName = ""                      ' 名前
    FmlngCount = 0                      ' 配列数(最低1個は存在する)
    
    FmlngErrNum = 0                     ' ｴﾗｰ番号
    FmstrErrMsg = ""                    ' ｴﾗｰﾒｯｾｰｼﾞ記憶
    FmstrErrProc = ""                   ' ｴﾗｰ機能記憶
    
    Erase FmvntValue()                  ' 値

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Resize
' 機  能：確保操作
' 引  数：Long : 確保数(最低1個から)
' 戻り値：なし
' 備  考：配列の場合でもそうでない場合でも適切な数で呼び出す
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Resize(ByVal lngSize As Integer)

    Dim lngErr      As Long
    
    
    If FmblnReadOnly Then
        Call zsubErrorRaise(E_VarResult.evr_ReadOnly, _
                            "読取属性変数の配列数を変更しようとした", _
                            "Because the variable is an attribute only for reading, the operation cannot be done.", _
                            "Resize")
        Exit Sub
    End If
    
    If FmenmType = E_VarMode.evm_Void Then
        ' 型の未定義ｴﾗｰ
        Call zsubErrorRaise(E_VarResult.evr_TypeIllegal, _
                            "変数型が未定義", _
                            "Undefinded variable.", _
                            "Resize")
        Exit Sub
    End If
    
    If lngSize < 1 Then
        ' 配列数が少なすぎるｴﾗｰ
        Call zsubErrorRaise(E_VarResult.evr_Index, _
                            "配列数が少なすぎる", _
                            "The number of arrays is little.", _
                            "ArrayMax")
        Exit Sub
    End If
    
    ReDim Preserve FmvntValue(0 To (lngSize - 1))
    
    FmlngCount = lngSize
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Value
' 出   力：配列番号(省略可)
' ===========================================================================
Public Property Get Value(Optional ByVal lngIndex As Long = 0) As Variant

    Dim vntRet  As Variant
    
    
    If FmenmType = E_VarMode.evm_Void Then
        ' 型の未定義ｴﾗｰ
        Call zsubErrorRaise(E_VarResult.evr_TypeIllegal, _
                            "変数型が未定義", _
                            "Undefinded variable.", _
                            "Value")
        Exit Property
    End If
    
    If lngIndex < 0 Or FmlngCount <= lngIndex Then
        ' 配列範囲外
        Call zsubErrorRaise(E_VarResult.evr_Index, _
                            "配列範囲外", _
                            "Out of array index.", _
                            "Value")
        Exit Property
    End If
    
    Select Case FmenmType
        Case E_VarMode.evm_Long:    vntRet = CLng(FmvntValue(lngIndex))
        Case E_VarMode.evm_String:  vntRet = CStr(FmvntValue(lngIndex))
        Case E_VarMode.evm_Float:   vntRet = CDbl(FmvntValue(lngIndex))
    End Select
    
    Value = vntRet
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Value
' 入   力：配列番号(省略可)と値
' ===========================================================================
Public Property Let Value(Optional ByVal lngIndex As Long = 0, ByVal vntData As Variant)


    If FmblnReadOnly Then
        Call zsubErrorRaise(E_VarResult.evr_ReadOnly, _
                            "読取属性変数に代入しようとした", _
                            "Because the variable is an attribute only for reading, the operation cannot be done.", _
                            "Value")
        Exit Property
    End If
    
    If FmenmType = E_VarMode.evm_Void Then
        ' 型の未定義ｴﾗｰ
        Call zsubErrorRaise(E_VarResult.evr_TypeIllegal, _
                            "変数型が未定義", _
                            "Undefinded variable.", _
                            "Value")
        Exit Property
    End If
    
    If lngIndex < 0 Or FmlngCount <= lngIndex Then
        ' 配列範囲外
        Call zsubErrorRaise(E_VarResult.evr_Index, _
                            "配列範囲外", _
                            "Out of array index.", _
                            "Value")
        Exit Property
    End If
    
    If VarType(vntData) = vbString Then
        If Not Me.IsString Then
            ' 型の不一致
            Call zsubErrorRaise(E_VarResult.evr_TypeIllegal, _
                                "変数型が不一致", _
                                "Variable type disagreement.", _
                                "Value")
            Exit Property
        End If
    End If
    
    Select Case FmenmType
        Case E_VarMode.evm_Long:        FmvntValue(lngIndex) = CLng(vntData)
        Case E_VarMode.evm_String:      FmvntValue(lngIndex) = CStr(vntData)
        Case E_VarMode.evm_Float:       FmvntValue(lngIndex) = CDbl(vntData)
    End Select
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：VarMode
' 出   力：型ﾀｲﾌﾟ
' ===========================================================================
Public Property Get VarMode() As E_VarMode

    VarMode = FmenmType
    
End Property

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

