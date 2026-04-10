VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ItemUnit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ｱｲﾃﾑﾕﾆｯﾄｸﾗｽ
' ﾌｧｲﾙ正式名：ItemUnit.cls
' ﾌｧｲﾙの説明：ｱｲﾃﾑﾕﾆｯﾄの最小単位の機能を提供するｸﾗｽ
'
'                       FirstRev.   2007/10/15 By T.Tometsuka. 設計
'                       Rev 00      2007/11/01 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2007/11/20 By T.Tometsuka. ｴﾗｰ処理統合化
'                       Rev 02      2009/02/03 By T.Tometsuka. SEMIｼﾘｰｽﾞとして標準ｸﾗｽ化
'                       Rev 03      2009/02/06 By T.Tometsuka. Valueﾌﾟﾛﾊﾟﾃｨの配列範囲外ﾁｪｯｸ修正
'                       Rev 04      2009/02/25 By T.Tometsuka. ｴﾗｰ検出強化
'                       Rev 05      2009/03/10 By T.Tometsuka. 名前規則の回避ｵﾌﾟｼｮﾝ追加
'                       Rev 06      2009/03/11 By T.Tometsuka. SizeByte、Lengthﾌﾟﾛﾊﾟﾃｨ追加
'
' ===========================================================================
Option Explicit



' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ﾌﾟﾛﾊﾟﾃｨ変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private FmenmType           As E_ItemMode   ' ｱｲﾃﾑﾀｲﾌﾟ情報
Private FmstrName           As String       ' 名前
Private FmintSize           As Integer      ' ｻｲｽﾞ
Private FmlngCount          As Long         ' 配列数(最低1個は存在する)
Private FmblnEmpty          As Boolean      ' ｾﾞﾛ長ｱｲﾃﾑﾌﾗｸﾞ(ﾌﾗｸﾞのみで値の入出力にｲﾝﾀｰﾛｯｸは無い)
Private FmblnDynamic        As Boolean      ' 自動可変長ﾓｰﾄﾞﾌﾗｸﾞ
Private FmlngErrNum         As Long         ' ｴﾗｰ番号
Private FmstrErrMsg         As String       ' ｴﾗｰﾒｯｾｰｼﾞ記憶
Private FmstrErrProc        As String       ' ｴﾗｰ機能記憶
Private FmlngLMode          As Long         ' 言語ﾓｰﾄﾞ 0:日本語
Private FmvntValue()        As Variant      ' 値

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 外部提供用 列挙定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

Public Enum E_ItemMode      ' ｱｲﾃﾑ属性を示す列挙型
    eim_Void = 0            '  型定義されていないｱｲﾃﾑ
    eim_F10_Binary          '  2進
    eim_F11_Bool            '  真理値
    eim_F20_Ascii           '  ｱｽｷｰ
    eim_F21_Jis             '  JIS-8
    eim_F22_Char            '  2ﾊﾞｲﾄｷｬﾗ
    eim_F30_SInt8           '  8ﾊﾞｲﾄ整数(符号付き)
    eim_F31_SInt1           '  1ﾊﾞｲﾄ整数(符号付き)
    eim_F32_SInt2           '  2ﾊﾞｲﾄ整数(符号付き)
    eim_F34_SInt4           '  4ﾊﾞｲﾄ整数(符号付き)
    eim_F40_Float8          '  8ﾊﾞｲﾄ浮動小数点
    eim_F44_Float4          '  4ﾊﾞｲﾄ浮動小数点
    eim_F50_USInt8          '  8ﾊﾞｲﾄ整数(符号無し)
    eim_F51_USInt1          '  1ﾊﾞｲﾄ整数(符号無し)
    eim_F52_USInt2          '  2ﾊﾞｲﾄ整数(符号無し)
    eim_F54_USInt4          '  4ﾊﾞｲﾄ整数(符号無し)
    eim_F99_Variant         '  値
End Enum

Public Enum E_ItemResult                            ' ｱｲﾃﾑ操作結果列挙体
    eir_Other = (DEF_SEMILIB_ERRCODE_BASE + 200)    '  その他
    eir_NameIllegal                                 '  名前の不正
    eir_TypeIllegal                                 '  型の不正
    eir_Index                                       '  ｱｲﾃﾑの数が制限範囲外
    eir_Length                                      '  ｱｲﾃﾑ長の不正
End Enum

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Length
' 出   力：ｱｲﾃﾑｻｲｽﾞ (文字型以外は受け付けない)
' ===========================================================================
Public Property Let length(ByVal intLen As Integer)

    Dim lngLp   As Long
    
    
    If Me.IsString Then
        If 0 < intLen Then
            FmintSize = intLen
            lngLp = 0
            Do While (lngLp < FmlngCount)
                FmvntValue(lngLp) = Left(FmvntValue(lngLp) & Space(FmintSize), FmintSize)
                lngLp = lngLp + 1
            Loop
        End If
    End If
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SizeByte
' 引   数：Boolean : ｼﾝｸﾞﾙｱｲﾃﾑﾌﾗｸﾞ (Falseの場合、配列ｱｲﾃﾑの全体を合算する)
' 出   力：ｱｲﾃﾑのｻｲｽﾞ (負の値は失敗を意味する)
' ===========================================================================
Public Property Get SizeByte(Optional ByVal blnSingle As Boolean = True) As Long

    Dim lngRet  As Long
    Dim lngSize As Long
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet = -1
    
    If FmenmType = E_ItemMode.eim_Void Then
        ' 型の未定義ｴﾗｰ
        Call zsubErrorRaise(E_ItemResult.eir_TypeIllegal, _
                            "Undefinded item type.", _
                            "Undefinded item type.", _
                            "SizeByte")
        Exit Property
    End If
    
    ' まず単体のｻｲｽﾞを型ごとに算出
    Select Case FmenmType
        Case E_ItemMode.eim_F10_Binary: lngSize = 1         '  2進
        Case E_ItemMode.eim_F11_Bool:   lngSize = 1         '  真理値
        Case E_ItemMode.eim_F20_Ascii:  lngSize = FmintSize '  ｱｽｷｰ
        Case E_ItemMode.eim_F21_Jis:    lngSize = FmintSize '  JIS-8
        Case E_ItemMode.eim_F22_Char:   lngSize = FmintSize '  2ﾊﾞｲﾄｷｬﾗ
        Case E_ItemMode.eim_F30_SInt8:  lngSize = 8         '  8ﾊﾞｲﾄ整数(符号付き)
        Case E_ItemMode.eim_F31_SInt1:  lngSize = 1         '  1ﾊﾞｲﾄ整数(符号付き)
        Case E_ItemMode.eim_F32_SInt2:  lngSize = 2         '  2ﾊﾞｲﾄ整数(符号付き)
        Case E_ItemMode.eim_F34_SInt4:  lngSize = 4         '  4ﾊﾞｲﾄ整数(符号付き)
        Case E_ItemMode.eim_F40_Float8: lngSize = 8         '  8ﾊﾞｲﾄ浮動小数点
        Case E_ItemMode.eim_F44_Float4: lngSize = 4         '  4ﾊﾞｲﾄ浮動小数点
        Case E_ItemMode.eim_F50_USInt8: lngSize = 8         '  8ﾊﾞｲﾄ整数(符号無し)
        Case E_ItemMode.eim_F51_USInt1: lngSize = 1         '  1ﾊﾞｲﾄ整数(符号無し)
        Case E_ItemMode.eim_F52_USInt2: lngSize = 2         '  2ﾊﾞｲﾄ整数(符号無し)
        Case E_ItemMode.eim_F54_USInt4: lngSize = 4         '  4ﾊﾞｲﾄ整数(符号無し)
    End Select
    
    If blnSingle Then
        lngRet = lngSize
    Else
        lngRet = (lngSize * FmlngCount)
    End If
    
ExitFunc:
    On Error GoTo 0
    SizeByte = lngRet
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：DynamicMode
' 入   力：可変長ﾓｰﾄﾞﾌﾗｸﾞ
' ===========================================================================
Public Property Let DynamicMode(ByVal blnMode As Boolean)

    FmblnDynamic = blnMode
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：DynamicMode
' 出   力：可変長ﾓｰﾄﾞﾌﾗｸﾞ
' ===========================================================================
Public Property Get DynamicMode() As Boolean

    DynamicMode = FmblnDynamic
    
End Property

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
' 関数名：Copy
' 機  能：ｺﾋﾟｰを受ける
' 引  数：ItemUnit : ｺﾋﾟｰ元への参照
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Copy(ByRef pSrc As ItemUnit)

    Dim lngLp   As Long
    Dim vntVal  As Variant
    Dim lngErr  As Long
    Dim strErr  As String
    
    
    If FmstrName <> "" Then
        ' 重複定義ｴﾗｰ
        Call zsubErrorRaise(E_ItemResult.eir_NameIllegal, _
                            "Duplicate define.", _
                            "Duplicate define.", _
                            "Copy")
        Exit Sub
    End If
    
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
    
    Me.LanguageMode = pSrc.LanguageMode
    
    If pSrc.IsString Then
        Call Me.Define(pSrc.Name, pSrc.ItemMode, pSrc.Count, pSrc.length, True)
        
    ElseIf pSrc.ItemMode = eim_F99_Variant Then
        Call Me.Define(pSrc.Name, pSrc.ItemMode, pSrc.Count, pSrc.length, True)
    Else
        Call Me.Define(pSrc.Name, pSrc.ItemMode, pSrc.Count, , True)
    End If
        
    FmblnEmpty = pSrc.LengthZero
    FmblnDynamic = pSrc.DynamicMode
    
    Call Err.Clear
    On Error Resume Next
    
    lngLp = 0
    Do While (lngLp < pSrc.Count)
        If pSrc.IsString Then
            vntVal = CStr(pSrc.Value(lngLp))
        ElseIf pSrc.IsNumeric Then
            If IsEmpty(pSrc.Value(lngLp)) Then
                vntVal = Empty
            Else
                vntVal = CLng(pSrc.Value(lngLp))
            End If
        Else
            vntVal = CDbl(pSrc.Value(lngLp))
        End If
        lngErr = Err.Number
        If lngErr <> 0 Then
            strErr = pSrc.ErrMsg
            GoTo ErrSub
        End If
        
        If Me.IsString Then
            Me.Value(lngLp) = CStr(vntVal)
        ElseIf Me.IsNumeric Then
            If IsEmpty(vntVal) Then
                Me.Value(lngLp) = Empty
            Else
                Me.Value(lngLp) = CLng(vntVal)
            End If
        Else
            Me.Value(lngLp) = CDbl(vntVal)
        End If
        lngErr = Err.Number
        If lngErr <> 0 Then
            strErr = Me.ErrMsg
            GoTo ErrSub
        End If
        
        lngLp = lngLp + 1
    Loop
    
    On Error GoTo 0
    
Exit Sub

ErrSub:
    On Error GoTo 0
    Call zsubErrorRaise(lngErr, strErr, strErr, "Copy")
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：IsFloat
' 出   力：浮動小数点型かどうかを返す
' ===========================================================================
Public Property Get IsFloat() As Boolean

    Dim blnRet  As Boolean
    
    
    blnRet = False
    
    If FmenmType = E_ItemMode.eim_F44_Float4 Or _
       FmenmType = E_ItemMode.eim_F40_Float8 Then
        blnRet = True
    End If
    
    IsFloat = blnRet
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：IsNumeric
' 出   力：整数型かどうかを返す
' ===========================================================================
Public Property Get IsNumeric() As Boolean

    Dim blnRet  As Boolean
    

    If FmenmType <> E_ItemMode.eim_Void Then
        blnRet = ((Not Me.IsString) And (Not Me.IsFloat))
    Else
        blnRet = False
    End If
    
    IsNumeric = blnRet
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：IsString
' 出   力：文字型かどうかを返す
' ===========================================================================
Public Property Get IsString() As Boolean

    Dim blnRet  As Boolean
    
    
    blnRet = False
    
    If FmenmType = E_ItemMode.eim_F20_Ascii Or _
       FmenmType = E_ItemMode.eim_F21_Jis Or _
       FmenmType = E_ItemMode.eim_F22_Char Then
        blnRet = True
    End If
    
    IsString = blnRet
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LengthZero
' 入   力：長さが0の特殊ｱｲﾃﾑを示すﾌﾗｸﾞ
' ===========================================================================
Public Property Let LengthZero(ByVal blnFlag As Boolean)

    FmblnEmpty = blnFlag
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：LengthZero
' 出   力：長さが0の特殊ｱｲﾃﾑを示すﾌﾗｸﾞ
' ===========================================================================
Public Property Get LengthZero() As Boolean

    LengthZero = FmblnEmpty
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Release
' 機  能：変数ﾃﾞｰﾀを開放する
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Release()

    FmenmType = E_ItemMode.eim_Void     ' 型情報
    FmstrName = ""                      ' 名前
    FmlngCount = 0                      ' 配列数(最低1個は存在する)
    FmintSize = 0                       ' 長さ
    FmblnDynamic = False                ' 可変長ﾌﾗｸﾞ
    
    FmlngErrNum = 0                     ' ｴﾗｰ番号
    FmstrErrMsg = ""                    ' ｴﾗｰﾒｯｾｰｼﾞ記憶
    FmstrErrProc = ""                   ' ｴﾗｰ機能記憶
    
    Erase FmvntValue()                  ' 値

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Clear
' 機  能：ｱｲﾃﾑ(配列でも)の値を初期化する
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Clear()

    Dim lngLp   As Long
        
    lngLp = 0
    Do While (lngLp < FmlngCount)
        FmvntValue(lngLp) = Empty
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
' 関数名：Define
' 機  能：宣言
' 引  数：String     : 名前
'         E_ItemMode : 型
'         Long       : 配列数
'         Boolean    : 内部生成ﾓｰﾄﾞﾌﾗｸﾞｵﾌﾟｼｮﾝ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Define(ByVal strName As String, _
                  ByVal enmMode As E_ItemMode, _
                  Optional ByVal lngCount As Long = 1, _
                  Optional ByVal intLength As Integer = 0, _
                  Optional ByVal blnPrvDef As Boolean = False)

    Dim intLp   As Integer
    Dim strChr  As String


    If FmstrName <> "" Then
        ' 名前の重複定義ｴﾗｰ
        Call zsubErrorRaise(E_ItemResult.eir_NameIllegal, _
                            "Duplicate define.", _
                            "Duplicate define.", _
                            "Define")
        Exit Sub
    End If
    
    If Trim(strName) = "" Then
        ' 不正な名前の定義ｴﾗｰ (短い)
        Call zsubErrorRaise(E_ItemResult.eir_NameIllegal, _
                            "Illegal Name", _
                            "Illegal Name", _
                            "Define")
        Exit Sub
    End If
    
    If 32767 < Len(Trim(strName)) Then
        ' 不正な名前の定義ｴﾗｰ (長い)
        Call zsubErrorRaise(E_ItemResult.eir_NameIllegal, _
                            "Illegal Name", _
                            "Illegal Name", _
                            "Define")
        Exit Sub
    End If
    
    If Not blnPrvDef Then
        intLp = 1
        Do While (intLp <= Len(strName))
        
            strChr = Mid(strName, intLp, 1)
            
            If InStr(1, " !%&-=\|{};+:*,./?^#$'()[]<>@~""", strChr) <> 0 Then
                ' 不正な名前の定義ｴﾗｰ(禁止文字)
                Call zsubErrorRaise(E_ItemResult.eir_NameIllegal, _
                                    "Illegal Name", _
                                    "Illegal Name", _
                                    "Name")
                Exit Sub
            End If
            
            If Asc(strChr) < &H20 And &H7E < Asc(strChr) Then
                ' 不正な名前の定義ｴﾗｰ(英数字以外)
                Call zsubErrorRaise(E_ItemResult.eir_NameIllegal, _
                                    "Illegal Name", _
                                    "Illegal Name", _
                                    "Name")
                Exit Sub
            End If
            
            If intLp = 1 Then
                If &H30 <= Asc(strChr) And Asc(strChr) <= &H39 Then
                    ' 不正な名前の定義ｴﾗｰ(先頭が数字)
                    Call zsubErrorRaise(E_ItemResult.eir_NameIllegal, _
                                        "Illegal Name", _
                                        "Illegal Name", _
                                        "Name")
                    Exit Sub
                End If
            End If
            
            intLp = intLp + 1
        Loop
    End If
    
    If lngCount < 1 Then
        ' 配列数が少なすぎるｴﾗｰ
        Call zsubErrorRaise(E_ItemResult.eir_Index, _
                            "The number of arrays is little.", _
                            "The number of arrays is little.", _
                            "Define")
        Exit Sub
    End If
    
    If enmMode = E_ItemMode.eim_F20_Ascii Or _
       enmMode = E_ItemMode.eim_F21_Jis Or _
       enmMode = E_ItemMode.eim_F22_Char Then
        If intLength < 1 Then
            ' 長さが少なすぎるｴﾗｰ
            Call zsubErrorRaise(E_ItemResult.eir_Length, _
                                "The number of item length is little.", _
                                "The number of item length is little.", _
                                "Define")
            Exit Sub
        End If
    End If
    
    ReDim Preserve FmvntValue(0 To (lngCount - 1))
    
    FmlngCount = lngCount
    FmintSize = intLength
    FmenmType = enmMode
    FmstrName = Trim(strName)
    
    Call Me.Clear
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Elase
' 機  能：ｱｲﾃﾑ・配列を初期化する(配列も消えます)
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Elase()

    Call Me.Resize(1)

End Sub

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

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Name
' 引   数：名前
' ===========================================================================
Public Property Get Name() As String

    Name = FmstrName
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Resize
' 機  能：確保操作
' 引  数：Long : 確保数(最低1個から)
' 戻り値：なし
' 備  考：配列の場合でもそうでない場合でも適切な数で呼び出す
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Resize(ByVal lngSize As Long)

    Dim lngErr      As Long
    
    
    If FmenmType = E_ItemMode.eim_Void Then
        ' 型の未定義ｴﾗｰ
        Call zsubErrorRaise(E_ItemResult.eir_TypeIllegal, _
                            "Undefinded item type.", _
                            "Undefinded item type.", _
                            "Resize")
        Exit Sub
    End If
    
    If lngSize < 1 Then
        ' 配列数が少なすぎるｴﾗｰ
        Call zsubErrorRaise(E_ItemResult.eir_Index, _
                            "The number of arrays is little.", _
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

    Dim strValue    As String
    Dim vntRet      As Variant
    
    
    If FmenmType = E_ItemMode.eim_Void Then
        ' 型の未定義ｴﾗｰ
        Call zsubErrorRaise(E_ItemResult.eir_TypeIllegal, _
                            "Undefinded item type.", _
                            "Undefinded item type.", _
                            "Value")
        Exit Property
    End If
    
    If lngIndex < 0 Or FmlngCount <= lngIndex Then
        ' 配列範囲外
        Call zsubErrorRaise(E_ItemResult.eir_Index, _
                            "Out of array index.", _
                            "Out of array index.", _
                            "Value")
        Exit Property
    End If
    
    If Me.IsString Then
        strValue = Trim(CStr(FmvntValue(lngIndex)))
    End If
    
    Select Case FmenmType
        Case E_ItemMode.eim_F10_Binary: vntRet = CLng(FmvntValue(lngIndex))     '  2進
        Case E_ItemMode.eim_F11_Bool:   vntRet = CBool(FmvntValue(lngIndex))    '  真理値
        Case E_ItemMode.eim_F20_Ascii:  vntRet = strValue                       '  ｱｽｷｰ
        Case E_ItemMode.eim_F21_Jis:    vntRet = strValue                       '  JIS-8
        Case E_ItemMode.eim_F22_Char:   vntRet = strValue                       '  2ﾊﾞｲﾄｷｬﾗ
        Case E_ItemMode.eim_F30_SInt8:  vntRet = CLng(FmvntValue(lngIndex))     '  8ﾊﾞｲﾄ整数(符号付き)
        Case E_ItemMode.eim_F31_SInt1:  vntRet = CLng(FmvntValue(lngIndex))     '  1ﾊﾞｲﾄ整数(符号付き)
        Case E_ItemMode.eim_F32_SInt2:  vntRet = CLng(FmvntValue(lngIndex))     '  2ﾊﾞｲﾄ整数(符号付き)
        Case E_ItemMode.eim_F34_SInt4:  vntRet = CLng(FmvntValue(lngIndex))     '  4ﾊﾞｲﾄ整数(符号付き)
        Case E_ItemMode.eim_F40_Float8: vntRet = CDbl(FmvntValue(lngIndex))     '  8ﾊﾞｲﾄ浮動小数点
        Case E_ItemMode.eim_F44_Float4: vntRet = CDbl(FmvntValue(lngIndex))     '  4ﾊﾞｲﾄ浮動小数点
        Case E_ItemMode.eim_F51_USInt1, E_ItemMode.eim_F52_USInt2
            If IsEmpty(FmvntValue(lngIndex)) Then
                vntRet = Empty
            ElseIf FmvntValue(lngIndex) < 0 Then
                vntRet = Empty
            Else
                vntRet = CLng(FmvntValue(lngIndex))
            End If
        Case E_ItemMode.eim_F50_USInt8, E_ItemMode.eim_F54_USInt4
            If IsEmpty(FmvntValue(lngIndex)) Then
                vntRet = Empty
            ElseIf FmvntValue(lngIndex) < 0 Then
                vntRet = Empty
            Else
                vntRet = CCur(FmvntValue(lngIndex))
            End If
        Case E_ItemMode.eim_F99_Variant: vntRet = FmvntValue(lngIndex)          '  値
    End Select
            
    Value = vntRet
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Value
' 引   数：配列番号(省略可)と値
' ===========================================================================
Public Property Let Value(Optional ByVal lngIndex As Long = 0, ByVal vntData As Variant)

    Dim intRet      As Integer
    Dim strValue    As String
    Dim vntValue    As Variant
        
    If FmenmType = E_ItemMode.eim_Void Then
        ' 型の未定義ｴﾗｰ
        Call zsubErrorRaise(E_ItemResult.eir_TypeIllegal, _
                            "Undefinded item type.", _
                            "Undefinded item type.", _
                            "Value")
        Exit Property
    End If
    
    If lngIndex < 0 Or FmlngCount <= lngIndex Then
        ' 配列範囲外
        Call zsubErrorRaise(E_ItemResult.eir_Index, _
                            "Out of array index.", _
                            "Out of array index.", _
                            "Value")
        Exit Property
    End If
    
    If VarType(vntData) = vbString Then
        If Not Me.IsString Then
            If FmenmType = E_ItemMode.eim_F30_SInt8 Or FmenmType = E_ItemMode.eim_F31_SInt1 Or _
                FmenmType = E_ItemMode.eim_F32_SInt2 Or FmenmType = E_ItemMode.eim_F34_SInt4 Then
                ' 整数(符号付き)
        
            ElseIf FmenmType = E_ItemMode.eim_F40_Float8 Or FmenmType = E_ItemMode.eim_F44_Float4 Then
                ' 浮動小数点
        
            ElseIf FmenmType = E_ItemMode.eim_F50_USInt8 Or FmenmType = E_ItemMode.eim_F51_USInt1 Or _
                FmenmType = E_ItemMode.eim_F52_USInt2 Or FmenmType = E_ItemMode.eim_F54_USInt4 Then
                ' 整数(符号無し)
                intRet% = DegitCheckTimCom(vntData)
                If intRet% = 0 Then
                    ' 型の不一致
                    Call zsubErrorRaise(E_ItemResult.eir_TypeIllegal, _
                                        "Item type disagreement.", _
                                        "Item type disagreement.", _
                                        "Value")
                    Exit Property
                End If
            End If
        
        Else
            If FmenmType = E_ItemMode.eim_F20_Ascii Or _
               FmenmType = E_ItemMode.eim_F21_Jis Then
                strValue = Trim$(CStr(vntData))
            Else
                strValue = Left(CStr(vntData) & String(FmintSize, "　"), FmintSize)
            End If
        End If
    
    Else
        If FmenmType = eim_F51_USInt1 Or _
           FmenmType = eim_F52_USInt2 Or _
           FmenmType = eim_F54_USInt4 Then
            If CCur(vntData) < 0 Then
                vntData = Empty
            End If
        End If
    End If
            
    FmvntValue(lngIndex) = vntData
    
End Property
' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ItemMode
' 出   力：ｱｲﾃﾑﾀｲﾌﾟ
' ===========================================================================
Public Property Get ItemMode() As E_ItemMode

    ItemMode = FmenmType
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Length
' 出   力：ｱｲﾃﾑｻｲｽﾞ
' ===========================================================================
Public Property Get length() As Integer

    length = FmintSize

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

