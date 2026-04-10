VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "DynamicList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ﾀﾞｲﾅﾐｯｸﾘｽﾄ変数ｸﾗｽ
' ﾌｧｲﾙ正式名：SemiDynamicList.cls
' ﾌｧｲﾙの説明：動的可変ﾘｽﾄの機能を提供するｸﾗｽ
'
'                       FirstRev.   2008/12/11 By T.Tometsuka. 設計
'                       Rev 00      2008/12/15 By T.Tometsuka. ﾘﾘ-ｽ
'                       Rev 01      2009/02/05 By T.Tometsuka. SEMIｼﾘｰｽﾞとして標準ｸﾗｽ化
'                       Rev 02      2009/02/07 By T.Tometsuka. ｴﾗｰ検出強化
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

Public Enum E_DynamicListResult                     ' 変数操作結果列挙体
    edr_Other = (DEF_SEMILIB_ERRCODE_BASE + 300)    '  その他のｴﾗｰ
    edr_NameIllegal                                 '  名前不正
    edr_Index                                       '  配列指定の不正
End Enum


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ﾌﾟﾛﾊﾟﾃｨ変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private FmlngLMode          As Long                 ' 言語ﾓｰﾄﾞ 0:日本語
Private FmlngErrNum         As Long                 ' ｴﾗｰ番号
Private FmstrErrMsg         As String               ' ｴﾗｰﾒｯｾｰｼﾞ記憶
Private FmstrErrProc        As String               ' ｴﾗｰ機能記憶
Private FmclsList           As New StringListClass  ' ﾘｽﾄﾃﾞｰﾀ本体


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mclsOpal            As New OpalClass        ' 最適化ｸﾗｽ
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
' 関数名：Append
' 機  能：登録ﾘｽﾄの追加(又は新規)
' 引  数：String : 登録名
'         Long   : 設定値
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Append(ByVal strName As String, Optional ByVal lngValue As Long = 0)

    Dim lngAns  As Long
    Dim strWork As String
    Dim strVal  As String
    Dim strChr  As String
    Dim intLp   As Integer
    Dim pLine   As New StringListClass
    
    
    strWork = UCase(Trim(strName))
    strVal = Trim(CStr(lngValue))
    
    lngAns = zfunListIndex(strWork)
    If 0 <= lngAns Then
        pLine.CommaText = FmclsList.Strings(lngAns)
        Call pLine.Add(strVal)
        FmclsList.Strings(lngAns) = pLine.CommaText
    Else
        If strWork = "" Then
            ' 名前不正(ﾇﾙ)
            Call zsubErrorRaise(E_DynamicListResult.edr_NameIllegal, _
                                "List name illegal.", _
                                "List name illegal.", _
                                "Append")
            Exit Sub
        End If
        
        If 0 < mclsOpal.ExistControlCode(strWork) Then
            ' 名前不正(制御ｺｰﾄﾞ混在)
            Call zsubErrorRaise(E_DynamicListResult.edr_NameIllegal, _
                                "List name illegal.", _
                                "List name illegal.", _
                                "Append")
            Exit Sub
        End If
        
        If 0 < mclsOpal.ExistJapanCode(strWork) Then
            ' 名前不正(日本語混在)
            Call zsubErrorRaise(E_DynamicListResult.edr_NameIllegal, _
                                "List name illegal.", _
                                "List name illegal.", _
                                "Append")
            Exit Sub
        End If
        
        If InStr(1, "0123456789", Left(strWork, 1), vbTextCompare) <> 0 Then
            ' 名前不正(先頭が数字)
            Call zsubErrorRaise(E_DynamicListResult.edr_NameIllegal, _
                                "List name illegal.", _
                                "List name illegal.", _
                                "Append")
            Exit Sub
        End If
        
        For intLp = 1 To Len(strWork)
            strChr = Mid(strWork, intLp, 1)
            If InStr(1, " !%&-=\|{};+:*,./?^#$'()[]<>@~""", strChr, vbTextCompare) <> 0 Then
                ' 名前不正(望ましくない文字混在)
                Call zsubErrorRaise(E_DynamicListResult.edr_NameIllegal, _
                                    "List name illegal.", _
                                    "List name illegal.", _
                                    "Append")
                Exit Sub
            End If
        Next intLp
            
        Call pLine.Add(strName)
        Call pLine.Add(strVal)
        Call FmclsList.Add(pLine.CommaText)
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Clear
' 機  能：値を初期化する
' 引  数：Boolean : ｽﾃｯﾌﾟを消去しないｵﾌﾟｼｮﾝ
' 戻り値：なし
' 備　考：登録ﾘｽﾄそのものの増減は発生しない (各ﾘｽﾄが保有する値は0になる)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Clear(Optional ByVal blnNoStepClear As Boolean = True)

    Dim lngLp   As Long
    Dim pLine   As New StringListClass
    
    
    lngLp = 0
    Do While (lngLp < FmclsList.Count)
        pLine.CommaText = FmclsList.Strings(lngLp)
        FmclsList.Strings(lngLp) = pLine.Strings(0) & ",0"
        lngLp = lngLp + 1
    Loop
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ListName
' 引   数：ｲﾝﾃﾞｯｸｽ番号
' 出   力：登録名
' ===========================================================================
Public Property Get ListName(ByVal lngIndex As Long) As String

    Dim pLine   As New StringListClass
    
    
    If lngIndex < 0 Or FmclsList.Count <= lngIndex Then
        ' 指定範囲ｴﾗｰ
        Call zsubErrorRaise(E_DynamicListResult.edr_Index, _
                            "Undefinded List.", _
                            "Undefinded List.", _
                            "ListName")
        Exit Property
    End If
    
    pLine.CommaText = FmclsList.Strings(lngIndex)
    ListName = pLine.Strings(0)

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ListStep
' 引   数：登録名
' 出   力：当該ﾘｽﾄのｽﾃｯﾌﾟ深さ
' ===========================================================================
Public Property Get ListStep(ByVal strName As String) As Long

    Dim lngAns  As Long
    Dim pLine   As New StringListClass
    
    
    lngAns = zfunListIndex(strName)
    If lngAns < 0 Then
        ' 指定ｴﾗｰ
        Call zsubErrorRaise(E_DynamicListResult.edr_NameIllegal, _
                            "Undefinded List.", _
                            "Undefinded List.", _
                            "ListStep")
        Exit Property
    End If
    
    pLine.CommaText = FmclsList.Strings(lngAns)
    If pLine.Count < 2 Then
        ' 内部ｴﾗｰ(通常起こりません)
        Call zsubErrorRaise(E_DynamicListResult.edr_Other, _
                            "List process internal error.", _
                            "List process internal error.", _
                            "ListStep")
        Exit Property
    End If
    
    ListStep = (pLine.Count - 1)
    
End Property

' ---------------------------------------------------------------------------
' 関数名：zfunListIndex
' 機  能：登録名からｲﾝﾃﾞｯｸｽを取得
' 引  数：String : 登録名
' 戻り値：Long : ｲﾝﾃﾞｯｸｽ
' ---------------------------------------------------------------------------
Private Function zfunListIndex(ByVal strName As String) As Long

    Dim lngRet  As Long
    Dim lngLp   As Long
    Dim strVal  As String
    Dim pLine   As New StringListClass
    
    
    lngRet = -1
    
    strVal = UCase(Trim(strName))
    lngLp = 0
    Do While (lngLp < FmclsList.Count)
        pLine.CommaText = FmclsList.Strings(lngLp)
        If UCase(Trim(pLine.Strings(0))) = strVal Then
            lngRet = lngLp
            GoTo ExitFunc
        End If
        lngLp = lngLp + 1
    Loop
    
ExitFunc:
    zfunListIndex = lngRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ListVal
' 引   数：登録名
'          ｽﾃｯﾌﾟ位置
' 出   力：値
' ===========================================================================
Public Property Get ListVal(ByVal strName As String, ByVal lngStep As Long) As Long

    Dim lngAns      As Long
    Dim lngRet      As Long
    Dim lngIndex    As Long
    
    
    lngIndex = zfunListIndex(strName)
    If lngIndex < 0 Then
        ' 指定ｴﾗｰ
        Call zsubErrorRaise(E_DynamicListResult.edr_NameIllegal, _
                            "Undefinded List.", _
                            "Undefinded List.", _
                            "ListVal")
        Exit Property
    End If
    
    lngAns = zfunListValueGet(lngIndex, lngStep, lngRet)
    If lngAns < 0 Then
        ' 取得ｴﾗｰ
        Call zsubErrorRaise(E_DynamicListResult.edr_Index, _
                            "Index over range.", _
                            "Index over range.", _
                            "ListVal")
        Exit Property
    End If
    
    ListVal = lngRet
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ListVal
' 引   数：登録名
'          ｽﾃｯﾌﾟ位置
' 入   力：値
' ===========================================================================
Public Property Let ListVal(ByVal strName As String, ByVal lngStep As Long, ByVal lngVal As Long)

    Dim lngAns      As Long
    Dim lngIndex    As Long
    
    
    lngIndex = zfunListIndex(strName)
    If lngIndex < 0 Then
        ' 指定ｴﾗｰ
        Call zsubErrorRaise(E_DynamicListResult.edr_NameIllegal, _
                            "Undefinded List.", _
                            "Undefinded List.", _
                            "ListVal")
        Exit Property
    End If
    
    lngAns = zfunListValueSet(lngIndex, lngStep, lngVal)
    If lngAns < 0 Then
        ' 設定ｴﾗｰ
        Call zsubErrorRaise(E_DynamicListResult.edr_Index, _
                            "Index over range.", _
                            "Index over range.", _
                            "ListVal")
        Exit Property
    End If
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ListStep
' 引   数：登録名
' 入   力：当該ﾘｽﾄのｽﾃｯﾌﾟ深さ
' ===========================================================================
Public Property Let ListStep(ByVal strName As String, ByVal lngStep As Long)

    Dim lngAns  As Long
    Dim lngLp   As Long
    Dim pLine   As New StringListClass
    
    
    lngAns = zfunListIndex(strName)
    If lngAns < 0 Then
        ' 指定ｴﾗｰ
        Call zsubErrorRaise(E_DynamicListResult.edr_NameIllegal, _
                            "Undefinded List.", _
                            "Undefinded List.", _
                            "ListStep")
        Exit Property
    End If
    
    If lngStep < 1 Or &HFFFFFF < lngStep Then
        ' 範囲ｴﾗｰ
        Call zsubErrorRaise(E_DynamicListResult.edr_Index, _
                            "Index over range.", _
                            "Index over range.", _
                            "ListStep")
        Exit Property
    End If
    
    pLine.CommaText = FmclsList.Strings(lngAns)
    lngLp = (pLine.Count - 1)
    
    If lngLp = lngStep Then
        ' そのままで良し
        
    ElseIf lngLp < lngStep Then
        ' 増やす(後方へ)
        Do While (lngLp < lngStep)
            Call pLine.Add("0")
            lngLp = lngLp + 1
        Loop
    Else
        ' 減らす(最後尾から)
        Do While (lngStep < lngLp)
            Call pLine.Delete(lngLp)
            lngLp = lngLp - 1
        Loop
    End If
    
    FmclsList.Strings(lngAns) = pLine.CommaText
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ReleaseByName
' 機  能：初期化する(指定した登録ﾘｽﾄを消す)
' 引  数：String : 登録ﾘｽﾄ名 (ﾇﾙ指定時は全指定とみなす)
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ReleaseByName(ByVal strName As String)
    
    Dim lngAns  As Long
    
    
    If strName = "" Then
        ' 指定無しの場合
        lngAns = -1
    Else
        ' 指定ありの場合、探す
        lngAns = zfunListIndex(strName)
        If lngAns < 0 Then
            ' 一致したものが無い場合、指定したﾘｽﾄが無かったという事でｴﾗｰ
            Call zsubErrorRaise(E_DynamicListResult.edr_NameIllegal, _
                                "Undefinded List.", _
                                "Undefinded List.", _
                                "ReleaseByName")
            Exit Sub
        End If
    End If
    
    If 0 <= lngAns Then
        ' 指定と一致したものを消す
        Call FmclsList.Delete(lngAns)
    Else
        ' 全部消す
        Call FmclsList.Clear
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ReleaseByIndex
' 機  能：初期化する(指定した登録ﾘｽﾄを消す)
' 引  数：Long : 登録ﾘｽﾄｲﾝﾃﾞｯｸｽ (0未満の場合は全指定とみなす)
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ReleaseByIndex(ByVal lngIndex As Long)
    
    Dim lngAns  As Long
    
    
    If lngIndex < 0 Then
        ' 指定無しの場合
        lngAns = -1
    Else
        ' 指定ありの場合
        If lngIndex < FmclsList.Count Then
            lngAns = lngIndex
        Else
            ' 指定範囲ｴﾗｰ
            Call zsubErrorRaise(E_DynamicListResult.edr_Index, _
                                "Undefinded List.", _
                                "Undefinded List.", _
                                "ReleaseByIndex")
            Exit Sub
        End If
    End If
    
    If 0 <= lngAns Then
        ' 指定と一致したものを消す
        Call FmclsList.Delete(lngAns)
    Else
        ' 全部消す
        Call FmclsList.Clear
    End If
    
End Sub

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

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Count
' 出   力：登録ﾘｽﾄ数
' ===========================================================================
Public Property Get Count() As Long

    Count = FmclsList.Count
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Copy
' 機  能：ｺﾋﾟｰを受ける
' 引  数：DynamicList : ｺﾋﾟｰ元への参照
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Copy(pSrc As DynamicList)

    Dim lngErr  As Long
    Dim strErr  As String
    Dim lngLp1  As Long
    Dim lngLp2  As Long
    Dim lngStep As Long
    Dim lngVal  As Long
    Dim strName As String
    
    
    If (pSrc Is Nothing) Then
        ' ｺﾋﾟｰ元 参照不可
        Call zsubErrorRaise(E_DynamicListResult.edr_Other, _
                            "Copy source reference error.", _
                            "Copy source reference error.", _
                            "Copy")
        Exit Sub
    End If
    
    If (pSrc Is Me) Then
        ' ｺﾋﾟｰ元は自身
        Call zsubErrorRaise(E_DynamicListResult.edr_Other, _
                            "コピー元不正", _
                            "Copy source illegal.", _
                            "Copy")
        Exit Sub
    End If
    
    Call Me.ReleaseByIndex(-1)
    
    Me.LanguageMode = pSrc.LanguageMode
    
    Call Err.Clear
    On Error Resume Next
    
    lngLp1 = 0
    Do While (lngLp1 < pSrc.Count)
        
        strName = pSrc.ListName(lngLp1)
        lngErr = Err.Number
        If lngErr <> 0 Then
            strErr = pSrc.ErrMsg
            GoTo ErrSub
        End If
        
        Call Me.Append(strName)
        lngErr = Err.Number
        If lngErr <> 0 Then
            strErr = Me.ErrMsg
            GoTo ErrSub
        End If
            
        lngStep = pSrc.ListStep(strName)
        lngErr = Err.Number
        If lngErr <> 0 Then
            strErr = pSrc.ErrMsg
            GoTo ErrSub
        End If
        
        lngLp2 = 0
        Do While (lngLp2 < lngStep)
                
            lngVal = pSrc.ListVal(strName, lngLp2)
            lngErr = Err.Number
            If lngErr <> 0 Then
                strErr = pSrc.ErrMsg
                GoTo ErrSub
            End If
            
            Me.ListVal(strName, lngLp2) = lngVal
            lngErr = Err.Number
            If lngErr <> 0 Then
                strErr = Me.ErrMsg
                GoTo ErrSub
            End If
            
            lngLp2 = lngLp2 + 1
        Loop
            
        lngLp1 = lngLp1 + 1
    Loop
    
    On Error GoTo 0
    
    Exit Sub
    
ErrSub:
    On Error GoTo 0
    Call zsubErrorRaise(lngErr, strErr, strErr, "Copy")
End Sub

' ---------------------------------------------------------------------------
' 関数名：zfunListValueGet
' 機  能：登録ﾘｽﾄの指定ｲﾝﾃﾞｯｸｽの指定ｽﾃｯﾌﾟの値を返す
' 引  数：Long : ｲﾝﾃﾞｯｸｽ
'         Long : ｽﾃｯﾌﾟ 0～
'         Long : 結果値格納変数
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunListValueGet(ByVal lngIndex As Long, ByVal lngStep As Long, ByRef lngVal As Long) As Long

    Dim lngRet  As Long
    Dim pLine   As New StringListClass
    
    
    lngRet = -1
    
    If lngIndex < 0 Or FmclsList.Count <= lngIndex Then
        ' ｲﾝﾃﾞｯｸｽｴﾗｰ
        lngRet = -2
        GoTo ExitFunc
    End If
    
    pLine.CommaText = FmclsList.Strings(lngIndex)
    If lngStep < 0 Or (pLine.Count - 1) <= lngStep Then
        ' ｽﾃｯﾌﾟｴﾗｰ
        lngRet = -3
        GoTo ExitFunc
    End If
    
    lngVal = mclsOpal.CLngDef(pLine.Strings(lngStep + 1))
    
    lngRet = 0
    
ExitFunc:
    zfunListValueGet = lngRet
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunListValueSet
' 機  能：登録ﾘｽﾄの指定ｲﾝﾃﾞｯｸｽの指定ｽﾃｯﾌﾟの値を設定する
' 引  数：Long : ｲﾝﾃﾞｯｸｽ
'         Long : ｽﾃｯﾌﾟ 0～
'         Long : 値
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunListValueSet(ByVal lngIndex As Long, ByVal lngStep As Long, ByVal lngVal As Long) As Long

    Dim lngRet  As Long
    Dim pLine   As New StringListClass
    
    
    lngRet = -1
    
    If lngIndex < 0 Or FmclsList.Count <= lngIndex Then
        ' ｲﾝﾃﾞｯｸｽｴﾗｰ
        lngRet = -2
        GoTo ExitFunc
    End If
    
    pLine.CommaText = FmclsList.Strings(lngIndex)
    If lngStep < 0 Or (pLine.Count - 1) <= lngStep Then
        ' ｽﾃｯﾌﾟｴﾗｰ
        lngRet = -3
        GoTo ExitFunc
    End If
    
    If lngVal < 0 Or &HFFFFFF < lngVal Then
        ' 値ｴﾗｰ(負のﾘｽﾄ数や3ﾊﾞｲﾄを超える値はSEMI規格で扱えない)
        lngRet = -4
        GoTo ExitFunc
    End If
    
    pLine.Strings(lngStep + 1) = Trim(CStr(lngVal))
    
    FmclsList.Strings(lngIndex) = pLine.CommaText
    
    lngRet = 0
    
ExitFunc:
    zfunListValueSet = lngRet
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

