VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "NumericListClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：NumericListClass
' ﾌｧｲﾙ正式名：NumericList.cls
' ﾌｧｲﾙの説明：StringListｸﾗｽの数値版である
'
'                       FirstRev.   2008/04/08 By T.Tometsuka. 設計
'                       Rev 00      2008/12/08 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2008/12/29 By T.Tometsuka. CommaTextH ﾌﾟﾛﾊﾟﾃｨ追加
'                       Rev 02      2009/02/06 By T.Tometsuka. ﾊﾞｰｼﾞｮﾝ整合
'                       Rev 03      2009/03/25 By T.Tometsuka. CountMatch追加 (原案 H.Tokieda)
'                       Rev 04      2009/04/02 By H.Tokieda.   CountMatchの全不一致の場合の挙動修正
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

Option Base 0


' ---------------------------------------------------------------------------
' 外部提供
' ---------------------------------------------------------------------------
Public Enum E_NumericCompareType        ' CountMatch機能用の比較ﾊﾟﾀｰﾝ値
    enct_Equal                          '  比較値と一致する値の個数を計数
    enct_Small                          '  比較値(を含まず)より小さい値の個数を計数
    enct_Large                          '  比較値(を含まず)より大きい値の個数を計数
    enct_NotEqual                       '  比較値と一致しない値の個数を計数
End Enum


' ---------------------------------------------------------------------------
' ﾌﾟﾛﾊﾟﾃｨ変数
' ---------------------------------------------------------------------------
Private FmintErrMode        As Integer      ' 配列外ｴﾗｰｴﾐｭﾚｰﾄﾓｰﾄﾞ -1:ｴﾗｰ  0:0値を返す  1:任意の固定値を返す
Private FmlngErrNum         As Long         ' 配列外ｴﾗｰｴﾐｭﾚｰﾄ時の任意の固定値
Private FmstrDelimiter      As String       ' 区切り記号ﾌﾟﾛﾊﾟﾃｨ
Private FmlngCount          As Long         ' 配列数
Private P_FmlngNumeric()    As Long         ' 数値列実体ﾌﾟﾛﾊﾟﾃｨ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CountMatch
' 機  能：自身のﾘｽﾄから引数の比較値と比較ﾊﾟﾀｰﾝを考慮した比較を行い一致数を返す
' 引  数：Long                 : 比較対象値
'         E_NumericCompareType : 比較ﾊﾟﾀｰﾝ
' 戻り値：Long : 結果 0以上:一致数 0未満:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CountMatch(ByVal lngMatchNum As Long, ByVal enmCompare As E_NumericCompareType) As Long

    Dim lngRet  As Long
    Dim lngCt   As Long
    Dim lngLp   As Long
    Dim lngVal  As Long
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet = -1
    lngCt = 0
    lngLp = 0
    Do While (lngLp < Me.Count)
        
        ' 対象値を得る
        lngVal = Me.Numeric(lngLp)
        
        Select Case enmCompare
        
            ' 対象値＜比較値？
            Case E_NumericCompareType.enct_Small
                If lngVal < lngMatchNum Then
                    lngCt = lngCt + 1
                End If
            
            ' 対象値＞比較値？
            Case E_NumericCompareType.enct_Large
                If lngVal > lngMatchNum Then
                    lngCt = lngCt + 1
                End If
            
            ' 対象値≠比較値？
            Case E_NumericCompareType.enct_NotEqual
                If lngVal <> lngMatchNum Then
                    lngCt = lngCt + 1
                End If
            
            ' その他（対象値＝比較値？）
            Case Else
                If lngVal = lngMatchNum Then
                    lngCt = lngCt + 1
                End If
                
        End Select
        
        lngLp = lngLp + 1
    
        lngRet = lngCt
    Loop
    
ExitFunc:
    On Error GoTo 0
    CountMatch = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：Sort
'  機　能：自身のﾘｽﾄの値を一括してｿｰﾄ処理する
'  引　数：Boolean : 逆転ﾌﾗｸﾞ (ｵﾌﾟｼｮﾝ)
'  備　考：本ﾒｿｯﾄﾞは総当たり方法なので大量の処理には不向きである
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Sort(Optional blnReverse As Boolean = False)

    Dim lngLp       As Long
    Dim lngCount    As Long
    Dim lngValue    As Long
    
    
    lngLp = 0
    lngCount = Me.Count
    
    ' ※ ｿｰﾄのｱﾙｺﾞﾘｽﾞﾑは同じで比較方法が昇順か降順か異なるだけだが、
    '    ｿｰﾄ方向の判定を毎回では無く、最初に1度だけにする為 同じような構文を2通り書いた
    
    If Not blnReverse Then
        Do While lngLp < (lngCount - 1)
            If P_FmlngNumeric(lngLp + 1) < P_FmlngNumeric(lngLp) Then
                lngValue = P_FmlngNumeric(lngLp)
                P_FmlngNumeric(lngLp) = P_FmlngNumeric(lngLp + 1)
                P_FmlngNumeric(lngLp + 1) = lngValue
                lngLp = 0
            Else
                lngLp = lngLp + 1
            End If
        Loop
    Else
        Do While lngLp < (lngCount - 1)
            If P_FmlngNumeric(lngLp) < P_FmlngNumeric(lngLp + 1) Then
                lngValue = P_FmlngNumeric(lngLp)
                P_FmlngNumeric(lngLp) = P_FmlngNumeric(lngLp + 1)
                P_FmlngNumeric(lngLp + 1) = lngValue
                lngLp = 0
            Else
                lngLp = lngLp + 1
            End If
        Loop
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：Clear
'  機　能：初期化ﾒｿｯﾄﾞ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Clear()

    ' 要素の初期化
    Erase P_FmlngNumeric()

    FmlngCount = 0
    
End Sub

' ---------------------------------------------------------------------------
'  関数名：CommaText
'  機　能：全要素を区切り文字で区切られた形式の文字列で返す
'  引　数：なし
'  戻り値：String : 文字列
' ---------------------------------------------------------------------------
Public Property Get CommaText() As String
    
    Dim lngLp       As Long
    Dim strRet      As String
    
    
    Call Err.Clear
    On Error Resume Next
    
    strRet = ""
    lngLp = 0
    
    If lngLp < Me.Count Then
        Do
            strRet = strRet & Trim(CStr(P_FmlngNumeric(lngLp)))
            lngLp = lngLp + 1
            If lngLp < Me.Count Then
                strRet = strRet & FmstrDelimiter
            Else
                Exit Do
            End If
        Loop
    End If
    
    On Error GoTo 0
    
    CommaText = strRet
    
End Property

' ---------------------------------------------------------------------------
'  関数名：CommaTextH
'  機　能：全要素を区切り文字で区切られた形式のHex文字列で返す
'  引　数：Integer : ﾌｨｰﾙﾄﾞ毎の桁数指定
'  戻り値：String : 文字列
' ---------------------------------------------------------------------------
Public Property Get CommaTextH(ByVal intLen As Integer) As String
    
    Dim lngLp       As Long
    Dim strRet      As String
    
    
    Call Err.Clear
    On Error Resume Next
    
    strRet = ""
    lngLp = 0
    
    If intLen < 1 Then intLen = 1
    
    If lngLp < Me.Count Then
        Do
            strRet = strRet & Right(String(intLen, "0") & Trim(Hex(P_FmlngNumeric(lngLp))), intLen)
            lngLp = lngLp + 1
            If lngLp < Me.Count Then
                strRet = strRet & FmstrDelimiter
            Else
                Exit Do
            End If
        Loop
    End If
    
    On Error GoTo 0
    
    CommaTextH = strRet
    
End Property

' ---------------------------------------------------------------------------
'  関数名：CommaText
'  機　能：区切り文字で区切られた形式の文字列を分解して全要素に積む
'  引　数：String : 区切り文字列(ﾀﾞﾌﾞﾙｸｫｰﾄで括られた文字列の混在不可)
'  戻り値：なし
' ---------------------------------------------------------------------------
Public Property Let CommaText(strText As String)
    
    Dim lngLp       As Long
    Dim lngErr      As Long
    Dim strVal()    As String
    
    
    Call Err.Clear
    On Error Resume Next
    
    Call Me.Clear
    
    strVal = Split(strText, FmstrDelimiter)
    
    lngLp = 0
    Do While (lngLp <= UBound(strVal))
    
        ReDim Preserve P_FmlngNumeric(0 To lngLp)
        lngErr = Err.Number
        If lngErr <> 0 Then
            Exit Do
        End If
        
        P_FmlngNumeric(lngLp) = CLng(strVal(lngLp))
        lngErr = Err.Number
        If lngErr <> 0 Then
            P_FmlngNumeric(lngLp) = FmlngErrNum
        End If
        
        Call Err.Clear
        
        lngLp = lngLp + 1
        
        FmlngCount = lngLp

    Loop
    
    Erase strVal

    On Error GoTo 0
    
End Property

' ---------------------------------------------------------------------------
'  関数名：CommaTextH
'  機　能：区切り文字で区切られたHex形式の文字列を分解して全要素に積む
'  引　数：Integer : この値は捨てられる(Readﾌﾟﾛﾊﾟﾃｨとの互換性のためだけに存在している)
'          String : 区切り文字列(ﾀﾞﾌﾞﾙｸｫｰﾄで括られた文字列の混在不可)
'  戻り値：なし
' ---------------------------------------------------------------------------
Public Property Let CommaTextH(ByVal intLen As Integer, ByVal strText As String)
    
    Dim lngLp       As Long
    Dim lngErr      As Long
    Dim strVal()    As String
    
    
    Call Err.Clear
    On Error Resume Next
    
    Call Me.Clear
    
    strVal = Split(strText, FmstrDelimiter)
    
    lngLp = 0
    Do While (lngLp <= UBound(strVal))
    
        ReDim Preserve P_FmlngNumeric(0 To lngLp)
        lngErr = Err.Number
        If lngErr <> 0 Then
            Exit Do
        End If
        
        P_FmlngNumeric(lngLp) = CLng("&H" & strVal(lngLp))
        lngErr = Err.Number
        If lngErr <> 0 Then
            P_FmlngNumeric(lngLp) = FmlngErrNum
        End If
        
        Call Err.Clear
        
        lngLp = lngLp + 1
        
        FmlngCount = lngLp

    Loop
    
    Erase strVal

    On Error GoTo 0
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：CopyFrom
'  引　数：NumericListClass : ｺﾋﾟｰ元
'  機　能：ｺﾋﾟｰ元から自身のﾘｽﾄへ値を一括してCopy処理する
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub CopyFrom(clsSrc As NumericListClass)

    Dim lngLp   As Long
    Dim lngCnt  As Long
    

    Call Err.Clear
    On Error Resume Next
    
    If (clsSrc Is Nothing) Then
        Exit Sub
    End If
    
    Call Me.Clear
    
    lngCnt = (clsSrc.Count - 1)
    
    If lngCnt < 0 Then
        Exit Sub
    End If
    
    ReDim P_FmlngNumeric(0 To lngCnt)
    
    lngLp = 0
    Do While lngLp <= lngCnt
        P_FmlngNumeric(lngLp) = clsSrc.Numeric(lngLp)
        lngLp = lngLp + 1
        FmlngCount = lngLp
    Loop
    
    On Error GoTo 0
    
End Sub

' ---------------------------------------------------------------------------
'  関数名：Count
'  機　能：要素数ﾌﾟﾛﾊﾟﾃｨ提供
'  引　数：なし
'  戻り値：現在の要素数
' ---------------------------------------------------------------------------
Public Property Get Count() As Long

    ' ﾌﾟﾛﾊﾟﾃｨ変数の値を返す
    Count = FmlngCount
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：Delete
'  機　能：要素の削除
'  引　数：Long : 要素の番号
'  戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Delete(ByVal Index As Long)
    
    Dim lngLp       As Long
    Dim lngCount    As Long
    Dim nlBefore    As New NumericListClass
    Dim nlAfter     As New NumericListClass
    
    
    Call Err.Clear
    On Error Resume Next
    
    If 0 <= Index And Index < Me.Count Then
    
        lngCount = (Me.Count - 1)
        For lngLp = 0 To lngCount
            If lngLp < Index Then Call nlBefore.Add(P_FmlngNumeric(lngLp))
            If Index < lngLp Then Call nlAfter.Add(P_FmlngNumeric(lngLp))
        Next lngLp
    
        Call Me.Clear
        
        If 0 < nlBefore.Count Then
            lngCount = (nlBefore.Count - 1)
            For lngLp = 0 To lngCount
                Call Me.Add(nlBefore.Numeric(lngLp))
            Next lngLp
        End If
        
        If 0 < nlAfter.Count Then
            lngCount = (nlAfter.Count - 1)
            For lngLp = 0 To lngCount
                Call Me.Add(nlAfter.Numeric(lngLp))
            Next lngLp
        End If
        
    End If

    On Error GoTo 0
    
End Sub

' ---------------------------------------------------------------------------
'  関数名：Delimiter
'  機　能：区切り文字ﾌﾟﾛﾊﾟﾃｨｰ提供
'  引　数：なし
'  戻り値：String：区切り文字
' ---------------------------------------------------------------------------
Public Property Get Delimiter() As String

    Delimiter = FmstrDelimiter
    
End Property

' ---------------------------------------------------------------------------
'  関数名：Delimiter
'  機　能：区切り文字ﾌﾟﾛﾊﾟﾃｨｰ提供
'  引　数：String：区切り文字
'  戻り値：なし
' ---------------------------------------------------------------------------
Public Property Let Delimiter(strText As String)
    
    If 0 < Len(Trim(strText)) Then
        FmstrDelimiter = strText
    End If
    
End Property

' ---------------------------------------------------------------------------
'  関数名：EmptyValue
'  機　能：ｴﾗｰｴﾐｭﾚｰﾄ時の戻値
'  戻り値：Long
' ---------------------------------------------------------------------------
Public Property Let EmptyValue(lngValue As Long)

    FmlngErrNum = lngValue
    
End Property

' ---------------------------------------------------------------------------
'  関数名：EmptyValue
'  機　能：ｴﾗｰｴﾐｭﾚｰﾄ時の戻値
'  戻り値：Long
' ---------------------------------------------------------------------------
Public Property Get EmptyValue() As Long

    EmptyValue = FmlngErrNum
    
End Property

' ---------------------------------------------------------------------------
'  関数名：ErrorProc
'  機　能：ｴﾗｰ判定機能設定ﾌﾟﾛﾊﾟﾃｨｰ値
'  戻り値：Integer：判定ﾓｰﾄﾞ
' ---------------------------------------------------------------------------
Public Property Get ErrorProc() As Integer

    ErrorProc = FmintErrMode

End Property

' ---------------------------------------------------------------------------
'  関数名：ErrorProc
'  機　能：ｴﾗｰ判定機能設定ﾌﾟﾛﾊﾟﾃｨｰ値
'  引　数：Integer：判定ﾓｰﾄﾞ
' ---------------------------------------------------------------------------
Public Property Let ErrorProc(ByVal intMode As Integer)

    If -1 <= intMode And intMode <= 1 Then
        FmintErrMode = intMode
    End If

End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：Insert
'  機　能：要素の挿入
'  引　数：Long : 要素の番号
'          Long : 挿入する値
'  戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Insert(ByVal Index As Long, lngValue As Long)
    
    Dim lngLp       As Long
    Dim lngCount    As Long
    Dim nlBefore    As New NumericListClass
    Dim nlAfter     As New NumericListClass
    
    
    Call Err.Clear
    On Error Resume Next
    
    If Index = 0 Or (0 < Index And Index < Me.Count) Then
    
        lngCount = (Me.Count - 1)
        For lngLp = 0 To lngCount
            If lngLp < Index Then Call nlBefore.Add(P_FmlngNumeric(lngLp))
            If Index <= lngLp Then Call nlAfter.Add(P_FmlngNumeric(lngLp))
        Next lngLp
    
        Call Me.Clear
        
        If 0 < nlBefore.Count Then
            lngCount = (nlBefore.Count - 1)
            For lngLp = 0 To lngCount
                Call Me.Add(nlBefore.Numeric(lngLp))
            Next lngLp
        End If
        
        Call Me.Add(lngValue)
        
        If 0 < nlAfter.Count Then
            lngCount = (nlAfter.Count - 1)
            For lngLp = 0 To lngCount
                Call Me.Add(nlAfter.Numeric(lngLp))
            Next lngLp
        End If
        
    End If
    
    On Error GoTo 0
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：LoadFromFile
'  機　能：ﾌｧｲﾙから読み込む
'  引　数：String  : 対象ﾌｧｲﾙ
'          Boolean : ｵﾌﾟｼｮﾝ、制御ｺｰﾄﾞ除去ｵﾌﾟｼｮﾝ
'  戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LoadFromFile(strFileName As String, Optional ByVal blnCtrRemove As Boolean = False) As Boolean

    Dim blnRet      As Boolean
    Dim intNum      As Integer
    Dim str1        As String
    Dim lngValue    As Long
    Dim pOpal       As New OpalClass
    

    Call Err.Clear
    On Error GoTo ExitFunc
    
    blnRet = False
    If Not pOpal.ExistFile(strFileName) Then
        GoTo ExitFunc
    End If
    
    Call Me.Clear
    
    intNum = FreeFile
    Open strFileName For Input As #intNum
    
    Do
        If EOF(intNum) = True Then
            Exit Do
        End If
        
        Line Input #intNum, str1          ' １行読込み
        
        If blnCtrRemove Then
            str1 = pOpal.RemoveControlCodeString(str1)
        End If
        lngValue = pOpal.CLngDef(str1)
        
        Call Me.Add(lngValue)
    Loop
    
    Close #intNum
    intNum = 0
    
    blnRet = True
    
ExitFunc:
    On Error GoTo 0
    If intNum <> 0 Then
        Close intNum
    End If
    LoadFromFile = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：Reserve
'  機　能：要素数の予約
'  引　数：Long : 予約する要素の数
'  戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Reserve(ByVal lngSize As Long)

    Dim lngLp   As Long
    
    
    Call Err.Clear
    On Error Resume Next
    
    If lngSize < 0 Then
        Exit Sub
    End If
    
    If lngSize = 0 Then
        Call Me.Clear
    Else
        ReDim Preserve P_FmlngNumeric(0 To (lngSize - 1))
        lngLp = 0
        Do While (lngLp < lngSize)
            P_FmlngNumeric(lngLp) = 0
            lngLp = lngLp + 1
            FmlngCount = lngLp
        Loop
    End If
    
    On Error GoTo 0
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：SaveToFile
'  機　能：ﾌｧｲﾙへ書き込む
'  引　数：String  : 対象ﾌｧｲﾙ
'  戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SaveToFile(strFileName As String) As Boolean

    Dim blnRet      As Boolean
    Dim intNum      As Integer
    Dim lngLp       As Long
    Dim lngCount    As Long
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    blnRet = False
    
    intNum = FreeFile
    Open strFileName For Output As #intNum

    lngCount = Me.Count
    
    lngLp = 0
    Do While lngLp < lngCount
        Print #intNum, Trim(CStr(P_FmlngNumeric(lngLp)))
        lngLp = lngLp + 1
    Loop

    Close #intNum
    intNum = 0
    
    blnRet = True
    
ExitFunc:
    On Error GoTo 0
    If intNum <> 0 Then
        Close intNum
    End If
    SaveToFile = blnRet
End Function

' ---------------------------------------------------------------------------
'  関数名：Numeric
'  機　能：配列実体ﾌﾟﾛﾊﾟﾃｨ提供
'  引　数：Long : 要素の番号
'  戻り値：Long : 要素の実体
' ---------------------------------------------------------------------------
Public Property Get Numeric(ByVal Index As Long) As Long
    
    If Index < 0 Or Me.Count <= Index Then
        If FmintErrMode < 0 Then
            Call Err.Raise(9, (App.ProductName & ".NumericListClass"))
        ElseIf FmintErrMode = 0 Then
            Numeric = 0
        Else
            Numeric = FmlngErrNum
        End If
    Else
        Numeric = P_FmlngNumeric(Index)
    End If

End Property

' ---------------------------------------------------------------------------
'  関数名：Numeric
'  機　能：配列実体ﾌﾟﾛﾊﾟﾃｨ提供
'  引　数：Long : 要素の番号
'          Long : 要素の実体
'  戻り値：なし
' ---------------------------------------------------------------------------
Public Property Let Numeric(ByVal Index As Long, lngValue As Long)

    If 0 <= Index And Index < Me.Count Then
        P_FmlngNumeric(Index) = lngValue
    End If
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：Add
'  機　能：要素の追加
'  引　数：Long : 値
'  戻り値：Long : 追加された要素のｲﾝﾃﾞｯｸｽ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function Add(lngValue As Long) As Long

    Dim lngCount    As Long
    
    
    Call Err.Clear
    On Error Resume Next
    
    lngCount = Me.Count
    
    ReDim Preserve P_FmlngNumeric(0 To lngCount) As Long
    
    P_FmlngNumeric(lngCount) = lngValue
    
    FmlngCount = (lngCount + 1)
    
    On Error GoTo 0
    
    Add = lngCount
    
End Function

' ---------------------------------------------------------------------------
'  関数名：Class_Initialize
'  機　能：ｺﾝｽﾄﾗｸﾀ
' ---------------------------------------------------------------------------
Private Sub Class_Initialize()
    
    ' ｴﾗｰ判定機能(初期値は0固定値応答ﾓｰﾄﾞ)
    FmintErrMode = 0
    FmlngErrNum = 0

    ' ﾃﾞﾌｫﾙﾄの区切り文字
    FmstrDelimiter = ","
    
    ' 実体を初期化
    Call Me.Clear
    
End Sub

' ---------------------------------------------------------------------------
'  関数名：Class_Terminate
'  機　能：ﾃﾞｽﾄﾗｸﾀ
' ---------------------------------------------------------------------------
Private Sub Class_Terminate()

    ' 破棄
    Call Me.Clear
    
End Sub

