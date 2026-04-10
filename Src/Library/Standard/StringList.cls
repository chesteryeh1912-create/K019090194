VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "StringListClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
'  ﾓｼﾞｭｰﾙ名称：StringListClass
'  ﾌｧｲﾙ正式名：StringList.cls
'  ﾌｧｲﾙの説明：MFC,VCLで一般的に使われるTStringListｸﾗｽの実装をVBで実現する
'
'                       FirstRev.   2003/01/20 By T.Tometsuka. 設計
'                       Rev 00      2003/01/31 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2003/11/21 By T.Tometsuka. VBの空の配列が扱えない仕様に対応
'                       Rev 02      2004/05/07 By T.Tometsuka. ﾌｧｲﾙ入出力を実装
'                       Rev 03      2004/05/13 By T.Tometsuka. ｴﾗｰ処理ﾓｰﾄﾞ搭載
'                       Rev 04      2006/11/15 By T.Tometsuka. 配列を予約するReserveﾒｿｯﾄﾞ追加
'                       Rev 05      2006/11/17 By T.Tometsuka. 空の配列数のみを数えるﾌﾟﾛﾊﾟﾃｨ追加
'                       Rev 06      2007/01/31 By T.Tometsuka. ｴﾚﾒﾝﾄ検索機能を追加
'                       Rev 07      2007/04/19 By T.Tometsuka. CommaTextExでﾀﾞﾌﾞﾙｸｫｰﾃｰｼｮﾝで括られたﾌｨｰﾙﾄﾞの分解・構築に対応
'                       Rev 08      2007/11/08 By T.Tometsuka. 全ｱｲﾃﾑの一括Copy、UCase、LCase、Trim機能を追加
'                       Rev 09      2007/11/16 By T.Tometsuka. SetFieldTextﾒｿｯﾄﾞ追加
'                       Rev 10      2007/11/21 By T.Tometsuka. 最大ｻｲｽﾞの見直しとｴﾗｰ検出強化 及び SetLineNoText関数追加
'                       Rev 11      2007/12/13 By T.Tometsuka. Insertﾒｿｯﾄﾞの0行目挿入不具合修正
'                       Rev 12      2007/12/14 By T.Tometsuka. Sortﾒｿｯﾄﾞ追加
'                       Rev 13      2008/09/26 By T.Tometsuka. 循環参照ｺﾋﾟｰ防止の修正
'                       Rev 14      2009/01/05 By T.Tometsuka. 追記保存機能の追加
'                       Rev 15      2009/01/29 By T.Tometsuka. ﾊﾞｰｼﾞｮﾝ整合
'                       Rev 16      2009/03/06 By T.Tometsuka. SearchStringEx追加
'                       Rev 17      2009/04/14 By T.Tometsuka. CountByte追加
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

Private mblnErrFunc         As Boolean
Private mblnExist           As Boolean      ' 要素の絶対的ありなし
Private FmstrDelimiter      As String       ' 区切り記号ﾌﾟﾛﾊﾟﾃｨ
Private P_FmstrStrings()    As String       ' 文字列実体ﾌﾟﾛﾊﾟﾃｨ
' ===========================================================================
'
' 【説明】
'
'   このｸﾗｽは、VCLやMFCなど一般のC++処理系で多用されるTStringListｸﾗｽの実装を
'   VBにて行うものである。
'   使い方を理解できる方は以下の【機能】【使い方】を読む必要はありません。
'
'   特徴は、文字配列の添字数のﾁｪｯｸや途中挿入・削除といった操作を単純なｲﾝﾀｰﾌｪｲｽで
'   行える点にあります。
'   また、C++版のTStringListと同様に CommaText$ﾌﾟﾛﾊﾟﾃｨを備えています。
'   このﾌﾟﾛﾊﾟﾃｨにｶﾝﾏ区切りﾃｷｽﾄを代入すると配列の自動伸縮を行い要素の分配を行います。
'
'
'
' 【機能】
'
'   ・ﾒｿｯﾄﾞ
'
'       Add             ：要素の末尾へ文字配列の追加（要素数の上限は32767個またはﾒﾓﾘｰ限界の早く訪れる方です。）
'
'       Clear           ：要素の初期化
'
'       Delete          ：指定した要素の削除
'
'       Insert          ：指定した要素の直前に要素を挿入
'
'       Reserve         ：予め指定した数の配列を予約(全て空白で埋められる)
'
'       LoadFromFile    ：ﾌｧｲﾙから読み込む
'
'       SaveToFile      ：ﾌｧｲﾙへ書き出す
'
'       SearchStrings   ：全ｱｲﾃﾑの中から指定語句と一致(=)するｱｲﾃﾑを探す
'
'       SetUCase        ：全ｱｲﾃﾑを一括してUCase処理する
'
'       SetLCase        ：全ｱｲﾃﾑを一括してLCase処理する
'
'       SetTrim         ：全ｱｲﾃﾑを一括してTrim処理する
'
'       CopyFrom        ：全ｱｲﾃﾑを一括してCopy処理する(ﾎﾟｲﾝﾀのｺﾋﾟｰではなく、値のｺﾋﾟｰである)
'
'       SetFieldText    ：CommaTextﾌﾟﾛﾊﾟﾃｨへの代入と同様の処理を行うが、指定文字で括られた語句をﾌｨｰﾙﾄﾞとして認識する（括り有無の混在も可能）
'                         例:["]指定で「123,456,"12,34", ･･･」の場合、"123" と "456" と "12,34" の３つのﾌｨｰﾙﾄﾞと見なす
'                            但し、SetFieldTextにより分解代入されたﾌｨｰﾙﾄﾞは復元できない
'                            （CommaTextを参照しても上記例の場合、"123,456,12,34," という文字列が返される。すなわち、分解ｵﾝﾘｰであるという事）
'
'       SetLineNoText   ：例えば "nnnn,aaaaaa,bbbbb,ccc" などの文字列を "nnnn" と "aaaaaa,bbbbb,ccc" の２つに分解する
'
'
'   ・ﾌﾟﾛﾊﾟﾃｨ
'
'       CommaText   ：文字配列全要素を[Delimiterﾌﾟﾛﾊﾟﾃｨ]が示す文字で区切られた文字列として扱う
'                   　（双方向ﾌﾟﾛﾊﾟﾃｨ）
'
'       CommaTextEx ：文字配列全要素を["]文字で区切られた文字列として扱う
'                   　（双方向ﾌﾟﾛﾊﾟﾃｨ）
'
'       Count       ：文字配列の要素数を示す
'                   　（読み出しのみのﾌﾟﾛﾊﾟﾃｨ）
'
'       EmptyCount  ：空の配列の数を示す
'                   　（読み出しのみのﾌﾟﾛﾊﾟﾃｨ）
'
'       Delimiter   ：区切り文字
'                   　（双方向ﾌﾟﾛﾊﾟﾃｨ）
'
'       Strings(n)  ：文字配列の各要素（n:ｲﾝﾃﾞｯｸｽ）
'                   　（双方向ﾌﾟﾛﾊﾟﾃｨ）
'
'
'
' 【使い方】
'
'   宣言
'   Dim slList  As TStringList
'
'   ｲﾝｽﾀﾝｽの初期化
'   Set slList = New TStringList
'
'   配列を追加していく
'   For intLp% = 1 To 10
'       slList.Add Str$(intLp%)
'   Next intLp%
'
'   全要素を区切り文字列で表示（csvの１行のようなもの）
'   Print slList.CommaText$
'
'   全要素を区切り文字で一括生成
'   slList.CommaText$ = "0,1,2,3,4,5,6,7,8,9,A,B,C,D,E,F,TEST"
'
'   要素の数を表示
'   Print slList.Count%
'
'   さらに最後尾に要素を１個追加
'   slList.Add "Dummy"
'
'   先頭の要素を削除
'   slList.Delete 0     ' ここで "1,2,3,4,5,6,7,8,9,A,B,C,D,E,F,TEST,Dummy" となる
'
'   先頭に要素を挿入
'   slList.Insert 0, "TOP"  ' ここで "TOP,1,2,3,4,5,6,7,8,9,A,B,C,D,E,F,TEST,Dummy" となる
'
'   全要素から"5"という文字列を検索し、該当する要素を"GO"に書き換える
'   For intLp% = 0 To (slList.Count% - 1)
'       If slList.Strings(intLp%) = "5" Then
'           slList.Strings(intLp%) = "GO"
'           Exit For
'       End If
'   Next intLp%
'
'   全要素の抹消
'   slList.Clear
'
'   要素数の表示（ここでは抹消されているので０となる）
'   Print slList.Count%
'
'   ｲﾝｽﾀﾝｽの破棄
'   Set slList = Nothing
'

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：Add
'  機　能：要素の追加
'  引　数：String  : 文字列
'  戻り値：Long : 追加された要素のｲﾝﾃﾞｯｸｽ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function Add(Text As String) As Long
    Dim lngCount    As Long
    
    lngCount& = Me.Count
    
    ReDim Preserve P_FmstrStrings(0& To lngCount&) As String
    
    P_FmstrStrings(lngCount&) = Text$
    
    Add& = lngCount&
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：Clear
'  機　能：文字列の初期化ﾒｿｯﾄﾞ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Clear()

    ' 要素の初期化
    Erase P_FmstrStrings()

    P_FmstrStrings$ = Split("", FmstrDelimiter$)
    
End Sub

' ---------------------------------------------------------------------------
'  関数名：CommaText
'  機　能：全要素を区切り文字で区切られた形式の文字列で返す
'  引　数：なし
'  戻り値：String : 文字列
' ---------------------------------------------------------------------------
Public Property Get CommaText() As String
    Dim strRet      As String
    
    strRet$ = Join(P_FmstrStrings$, FmstrDelimiter$)
    
    CommaText$ = strRet$
    
End Property

' ---------------------------------------------------------------------------
'  関数名：CommaText
'  機　能：区切り文字で区切られた形式の文字列を分解して全要素に積む
'  引　数：String : 区切り文字列(ﾀﾞﾌﾞﾙｸｫｰﾄで括られた文字列の混在不可)
'  戻り値：なし
' ---------------------------------------------------------------------------
Public Property Let CommaText(strText As String)
    
    Call Me.Clear
    
    P_FmstrStrings$ = Split(strText$, FmstrDelimiter$)

End Property

' ---------------------------------------------------------------------------
'  関数名：CommaTextEx
'  機　能：全要素をﾀﾞﾌﾞﾙｸｫｰﾄで括り区切り文字で区切られた形式の文字列で返す
'  引　数：なし
'  戻り値：String : 文字列
' ---------------------------------------------------------------------------
Public Property Get CommaTextEx() As String
    Dim strRet  As String
    
    strRet$ = mfunJoinEx(P_FmstrStrings$, FmstrDelimiter$)
    
    CommaTextEx$ = strRet$
    
End Property

' ---------------------------------------------------------------------------
'  関数名：CommaText
'  機　能：区切り文字で区切られた形式の文字列を分解して全要素に積む
'  引　数：String : 区切り文字列(ﾀﾞﾌﾞﾙｸｫｰﾄで括られた文字列の混在可能)
'  戻り値：なし
' ---------------------------------------------------------------------------
Public Property Let CommaTextEx(strText As String)

    Call Me.Clear
    
    Call mfunSplitEx(strText$, P_FmstrStrings$, FmstrDelimiter$)

End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：CopyFrom
'  引　数：StringListClass : ｺﾋﾟｰ元
'  機　能：ｺﾋﾟｰ元から自身のﾘｽﾄへ値を一括してCopy処理する
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub CopyFrom(clsSrc As StringListClass)
    Dim lngLp   As Long
    Dim lngCnt  As Long

    If (clsSrc Is Nothing) Then
        Exit Sub
    End If
    
    If (clsSrc Is Me) Then
        ' 循環参照している
        Exit Sub
    End If
    
    Call Me.Clear
    
    lngCnt& = (clsSrc.Count& - 1&)
    
    If lngCnt& < 0& Then
        Exit Sub
    End If
    
    ReDim P_FmstrStrings(0& To lngCnt&)
    
    lngLp& = 0&
    Do While lngLp& <= lngCnt&
        P_FmstrStrings(lngLp&) = clsSrc.Strings(lngLp&)
        lngLp& = lngLp& + 1&
    Loop
    
End Sub

' ---------------------------------------------------------------------------
'  関数名：Count
'  機　能：要素数ﾌﾟﾛﾊﾟﾃｨ提供
'  引　数：なし
'  戻り値：現在の要素数
' ---------------------------------------------------------------------------
Public Property Get Count() As Long
    Dim lngRet As Long
    
    If 0 <= UBound(P_FmstrStrings$) Then
        lngRet& = ((UBound(P_FmstrStrings$) - LBound(P_FmstrStrings$)) + 1)
    Else
        lngRet& = 0&
    End If
    
    Count& = lngRet&
    
End Property

' ---------------------------------------------------------------------------
'  関数名：CountByte
'  機　能：要素全体の所要ﾊﾞｲﾄ数を提供
'  引　数：Boolean : ﾃﾞﾘﾐﾀ文字を含めるｵﾌﾟｼｮﾝﾌﾗｸﾞ (既定値は「含めない(False)」)
'  戻り値：現在の要素全体のﾊﾞｲﾄ数
' ---------------------------------------------------------------------------
Public Property Get CountByte(Optional ByVal blnIncludeDelimiter As Boolean = False) As Long
    Dim lngRet  As Long
    Dim lngDel  As Long
    Dim pOpal   As New OpalClass
    
    If 0 <= UBound(P_FmstrStrings$) Then
        lngRet& = pOpal.ByteLen(Me.CommaText)
        If Not blnIncludeDelimiter Then
            lngDel& = pOpal.ByteLen(FmstrDelimiter$)
            lngRet& = lngRet& - ((lngDel& * Me.Count&) - lngDel&)
        End If
    Else
        lngRet& = 0&
    End If
    
    CountByte& = lngRet&
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：DelEmptyLine
'  機　能：空の行を削除
'  引　数：Long : ｵﾌﾟｼｮﾝ、範囲の開始行(0～、省略時は0)
'          Long : ｵﾌﾟｼｮﾝ、範囲の終了行(～Long最大値、省略時は最大値)
'  戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub DelEmptyLine(Optional ByVal lngFrom As Long = 0, Optional ByVal lngTo As Long = 2147483647)
    Dim lngLp   As Long
    Dim lngPos  As Long
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    If 0& <= lngFrom& And lngFrom& <= lngTo& Then
        lngLp& = lngFrom&
        lngPos& = lngLp&
        Do While ((lngLp& <= lngTo&) And (lngPos& < Me.Count&))
            If Me.Strings(lngPos&) = vbNullString$ Then
                Call Me.Delete(lngPos&)
            Else
                lngPos& = lngPos& + 1&
            End If
            lngLp& = lngLp& + 1&
        Loop
    Else
        ' 範囲指定の誤り
    End If
    
ExitFunc:
    On Error GoTo 0
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：Delete
'  機　能：要素の削除
'  引　数：Long : 要素の番号
'  戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Delete(ByVal Index As Long)
    Dim lngLp       As Long
    Dim lngCount    As Long
    Dim slBefore    As New StringListClass
    Dim slAfter     As New StringListClass
    
    If 0& <= Index& And Index& < Me.Count& Then
    
        lngCount& = (Me.Count& - 1&)
        For lngLp& = 0& To lngCount&
            If lngLp& < Index& Then Call slBefore.Add(P_FmstrStrings(lngLp&))
            If Index& < lngLp& Then Call slAfter.Add(P_FmstrStrings(lngLp&))
        Next lngLp&
    
        Call Me.Clear
        
        If 0& < slBefore.Count& Then
            lngCount& = (slBefore.Count& - 1&)
            For lngLp& = 0& To lngCount&
                Call Me.Add(slBefore.Strings(lngLp&))
            Next lngLp&
        End If
        
        If 0& < slAfter.Count& Then
            lngCount& = (slAfter.Count& - 1&)
            For lngLp& = 0& To lngCount&
                Call Me.Add(slAfter.Strings(lngLp&))
            Next lngLp&
        End If
        
    End If

End Sub

' ---------------------------------------------------------------------------
'  関数名：Delimiter
'  機　能：区切り文字ﾌﾟﾛﾊﾟﾃｨｰ提供
'  引　数：String：区切り文字
'  戻り値：なし
' ---------------------------------------------------------------------------
Public Property Let Delimiter(strText As String)
    
    If 0 < Len(Trim(strText$)) Then
        FmstrDelimiter$ = strText$
    End If
    
End Property

' ---------------------------------------------------------------------------
'  関数名：Delimiter
'  機　能：区切り文字ﾌﾟﾛﾊﾟﾃｨｰ提供
'  引　数：なし
'  戻り値：String：区切り文字
' ---------------------------------------------------------------------------
Public Property Get Delimiter() As String

    Delimiter$ = FmstrDelimiter$
    
End Property

' ---------------------------------------------------------------------------
'  関数名：EmptyCount
'  機　能：空の要素数ﾌﾟﾛﾊﾟﾃｨ提供
'  引　数：なし
'  戻り値：現在の空の要素数
' ---------------------------------------------------------------------------
Public Property Get EmptyCount(Optional ByVal blnTrim As Boolean = False) As Long
    Dim lngLp   As Long
    Dim lngRet  As Long
    
    lngRet& = 0&
    If 0& < Me.Count& Then
        lngLp& = 0&
        Do While (lngLp& < Me.Count&)
            If Not blnTrim Then
                If P_FmstrStrings(lngLp&) = vbNullString$ Then
                    lngRet& = lngRet& + 1&
                End If
            Else
                If Trim(P_FmstrStrings(lngLp&)) = vbNullString$ Then
                    lngRet& = lngRet& + 1&
                End If
            End If
            lngLp& = lngLp& + 1&
        Loop
    End If

    EmptyCount& = lngRet&

End Property

' ---------------------------------------------------------------------------
'  関数名：ErrorProc
'  機　能：ｴﾗｰ判定機能設定ﾌﾟﾛﾊﾟﾃｨｰ値
'  引　数：Boolean：判定ありなし
' ---------------------------------------------------------------------------
Public Property Let ErrorProc(ByVal blnMode As Boolean)

    mblnErrFunc = ErrorProc

End Property

' ---------------------------------------------------------------------------
'  関数名：ErrorProc
'  機　能：ｴﾗｰ判定機能設定ﾌﾟﾛﾊﾟﾃｨｰ値
'  戻り値：Boolean：判定ありなし
' ---------------------------------------------------------------------------
Public Property Get ErrorProc() As Boolean

    ErrorProc = mblnErrFunc

End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：Insert
'  機　能：要素の挿入
'  引　数：Long   : 要素の番号
'          String : 挿入する文字列
'  戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Insert(ByVal Index As Long, strText As String)
    Dim lngLp       As Long
    Dim lngCount    As Long
    Dim slBefore    As New StringListClass
    Dim slAfter     As New StringListClass
    
    If Index& = 0& Or (0& < Index& And Index& < Me.Count&) Then
    
        lngCount& = (Me.Count& - 1&)
        For lngLp& = 0& To lngCount&
            If lngLp& < Index& Then Call slBefore.Add(P_FmstrStrings(lngLp&))
            If Index& <= lngLp& Then Call slAfter.Add(P_FmstrStrings(lngLp&))
        Next lngLp&
    
        Call Me.Clear
        
        If 0& < slBefore.Count& Then
            lngCount& = (slBefore.Count& - 1&)
            For lngLp& = 0& To lngCount&
                Call Me.Add(slBefore.Strings(lngLp&))
            Next lngLp&
        End If
        
        Call Me.Add(strText$)
        
        If 0& < slAfter.Count& Then
            lngCount& = (slAfter.Count& - 1&)
            For lngLp& = 0& To lngCount&
                Call Me.Add(slAfter.Strings(lngLp&))
            Next lngLp&
        End If
        
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：LoadFromFile
'  機　能：ﾌｧｲﾙから読み込む
'  引　数：String  : 対象ﾌｧｲﾙ
'          Boolean : ｵﾌﾟｼｮﾝ、制御ｺｰﾄﾞ除去ｵﾌﾟｼｮﾝ
'          Integer : ｵﾌﾟｼｮﾝ、読込ﾓｰﾄﾞ  0:新規 1:追加
'  戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LoadFromFile(strFilename As String, Optional ByVal blnCtrRemove As Boolean = False, Optional ByVal intMode As Integer) As Boolean
    Dim blnRet      As Boolean
    Dim intNum      As Integer
    Dim str1        As String
    Dim pOpal       As New OpalClass
    
    If mblnErrFunc Then
        Call Err.Clear
        On Error GoTo ExitFunc
    End If

    blnRet = False
    If Not pOpal.ExistFile(strFilename$) Then
        GoTo ExitFunc
    End If
    
    Select Case intMode%
        Case 1:     ' 追加時は特に処理無し
        Case Else:  Call Me.Clear
    End Select
    
    intNum% = FreeFile
    Open strFilename$ For Input As #intNum%
    
    Do
        If EOF(intNum%) = True Then
            Exit Do
        End If
        
        Line Input #intNum%, str1$          ' １行読込み
        
        If blnCtrRemove Then
            str1$ = pOpal.RemoveControlCodeString(str1$)
        End If
        
        Call Me.Add(str1$)
    Loop
    
    Close #intNum%
    intNum% = 0
    
    blnRet = True
    
ExitFunc:
    On Error GoTo 0
    If intNum% <> 0 Then
        Close intNum%
    End If
    LoadFromFile = blnRet
End Function

' ---------------------------------------------------------------------------
'  関数名：mfunJoinEx
'  機　能：Splitの高機能版
'  引　数：String : 構築前の格納配列
'  戻り値：String : ｶﾝﾏ文字列(必ず各ﾌｨｰﾙﾄﾞはﾀﾞﾌﾞﾙｸｫｰﾄで括られる)
' ---------------------------------------------------------------------------
Private Function mfunJoinEx(strList() As String, Optional strDelimiter As String = ",") As String
    Dim lngLp   As Long
    Dim lngMax  As Long
    Dim strRet  As String
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    strRet$ = vbNullString$
    lngLp& = 0&
    lngMax& = UBound(strList$) + 1
    
    Do While lngLp& < lngMax&
        strRet$ = strRet$ & Chr(&H22) & strList(lngLp&) & Chr(&H22)
        lngLp& = lngLp& + 1&
        If lngLp& < lngMax& Then
            strRet$ = strRet$ & strDelimiter$
        End If
    Loop
    
ExitFunc:
    On Error GoTo 0
    mfunJoinEx$ = strRet$
End Function

' ---------------------------------------------------------------------------
'  関数名：mfunSearchComma
'  機　能：引き渡された文字列から括られていないｺﾝﾏを探して位置を返す
'  引　数：String : 文字列
'          String : 括り文字列
'  戻り値：Long : ｶﾝﾏ文字の位置
' ---------------------------------------------------------------------------
Private Function mfunSearchComma(strText As String, strTieChar As String) As Long
    Dim RMode   As Integer
    Dim lngRet  As Long
    Dim lngPos  As Long
    Dim lngLen  As Long
    Dim lngIn   As Long
    Dim strChr  As String
    
    RMode% = 0
    lngIn& = 0&
    lngPos& = 1&
    lngLen& = Len(strText$)
    
    If strTieChar$ <> vbNullString$ Then
        Do While lngPos& <= lngLen&
        
            strChr$ = Mid(strText$, lngPos&, 1)
            
            If RMode% = 0 Then
                If strChr$ = strTieChar$ Then     ' 括り 開始
                    RMode% = 1
                ElseIf strChr$ = "," Then        ' ｶﾝﾏ 発見
                    lngIn& = lngPos&
                    Exit Do
                End If
                
            ElseIf RMode% = 1 Then
                If strChr$ = strTieChar$ Then     ' 括り 終了
                    RMode% = 0
                End If
            End If
            
            lngPos& = lngPos& + 1&
        Loop
    End If
    
    mfunSearchComma& = lngIn&

End Function

' ---------------------------------------------------------------------------
'  関数名：mfunSplitEx
'  機　能：Splitの高機能版
'  引　数：String  : ｶﾝﾏ文字列
'          String  : 分解後の格納配列
'  戻り値：long : 終了ｺｰﾄﾞ (0未満ｴﾗｰｺｰﾄﾞ  n:0～配列数)
' ---------------------------------------------------------------------------
Private Function mfunSplitEx(strSource As String, ByRef strList() As String, Optional strDelimiter As String = ",") As Long
    Dim lngRet          As Long
    Dim lngLp           As Long
    Dim lngCount        As Long
    Dim lngQC           As Long
    Dim lngArrayCount   As Long
    Dim strArray()      As String
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    Erase strList
    ReDim strList(0)
    
    ' 文字換算
    lngCount& = Len(strSource$)
    If lngCount& < 1& Then
        ReDim strList(0)
        lngRet& = -3&         ' 空白を食わされた
        GoTo ExitFunc
    End If
    
    ' １文字単位に分解
    ReDim strArray(0 To (lngCount& - 1&))
    lngLp& = 0&
    Do While lngLp& < lngCount&
        strArray(lngLp&) = Left(strSource$, 1)
        strSource$ = Mid(strSource$, 2)
        lngLp& = lngLp& + 1&
    Loop
        
    ' ｶﾝﾏとﾀﾞﾌﾞﾙｸｫｰﾄの並び検査
    lngLp& = 0&
    lngQC& = 0&
    Do While lngLp& < lngCount&
        If Asc(strArray(lngLp&)) = &H22 Then
            lngQC& = lngQC& + 1&
            If (lngQC& Mod 2) = 0 Then
                If lngLp& < (lngCount& - 1&) Then
                    If strArray(lngLp& + 1&) <> strDelimiter$ Then
                        lngRet& = -2&     ' ｢",｣という具合になってない
                        GoTo ExitFunc
                    End If
                End If
            End If
        End If
        lngLp& = lngLp& + 1&
    Loop
    
    ' ﾀﾞﾌﾞﾙｸｫｰﾄのﾍﾟｱ検査
    If (lngQC& Mod 2) <> 0 Then
        lngRet& = -1&     ' ﾀﾞﾌﾞﾙｸｫｰﾃｰｼｮﾝの数が奇数
        GoTo ExitFunc
    End If
    
    ' 分解
    lngLp& = 0&
    lngArrayCount& = 0&
    
    Do While lngLp& <= lngCount&
        If lngLp& < lngCount& Then
            If Asc(strArray(lngLp&)) <> &H22 Then
                lngArrayCount& = lngArrayCount& + 1&
                ReDim Preserve strList(0 To (lngArrayCount& - 1&))
                Do While lngLp& < lngCount&
                    If strArray(lngLp&) <> strDelimiter$ Then
                        strList(lngArrayCount& - 1&) = strList(lngArrayCount& - 1&) & strArray(lngLp&)
                    Else
                        Exit Do
                    End If
                    lngLp& = lngLp& + 1&
                Loop
                lngLp& = lngLp& + 1&
            Else
                lngLp& = lngLp& + 1&
                lngArrayCount& = lngArrayCount& + 1&
                ReDim Preserve strList(0 To (lngArrayCount& - 1&))
                Do While lngLp& < lngCount&
                    If Asc(strArray(lngLp&)) <> &H22 Then
                        strList(lngArrayCount& - 1&) = strList(lngArrayCount& - 1&) & strArray(lngLp&)
                    Else
                        Exit Do
                    End If
                    lngLp& = lngLp& + 1&
                Loop
                lngLp& = lngLp& + 2&
            End If
        Else
            lngLp& = lngLp& + 1&
            lngArrayCount& = lngArrayCount& + 1&
            ReDim Preserve strList(0 To (lngArrayCount& - 1&))
        End If
    Loop
    
    Erase strArray
    
    lngRet& = lngArrayCount&

ExitFunc:
    If Err.Number <> 0 Then
        lngRet& = (Err.Number * -1)
    End If
    On Error GoTo 0
    mfunSplitEx& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：Reserve
'  機　能：要素数の予約
'  引　数：Long : 予約する要素の数
'  戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Reserve(ByVal lngSize As Long)
    Dim lngLp   As Long
    
    If lngSize& < 0& Then
        Exit Sub
    End If
    
    If lngSize& = 0& Then
        Call Me.Clear
    Else
        ReDim Preserve P_FmstrStrings(0 To (lngSize& - 1&)) As String
        lngLp& = 0&
        Do While (lngLp& < lngSize&)
            P_FmstrStrings(lngLp&) = vbNullString$
            lngLp& = lngLp& + 1&
        Loop
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：SaveToFile
'  機　能：ﾌｧｲﾙへ書き込む
'  引　数：String  : 対象ﾌｧｲﾙ
'          Integer : ｵﾌﾟｼｮﾅﾙ 書込ﾓｰﾄﾞ指定  0:通常  1:追記
'  戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SaveToFile(strFilename As String, Optional ByVal intMode As Integer = 0) As Boolean
    Dim blnRet      As Boolean
    Dim intNum      As Integer
    Dim lngLp       As Long
    Dim lngCount    As Long

    If mblnErrFunc Then
        Call Err.Clear
        On Error GoTo ExitFunc
    End If

    blnRet = False
    
    intNum% = FreeFile
    Select Case intMode%
        Case 1:     Open strFilename$ For Append As #intNum%
        Case Else:  Open strFilename$ For Output As #intNum%
    End Select

    lngCount& = Me.Count&
    
    lngLp& = 0&
    Do While lngLp& < lngCount&
        Print #intNum%, P_FmstrStrings(lngLp&)
        lngLp& = lngLp& + 1&
    Loop

    Close #intNum%
    intNum% = 0
    
    blnRet = True
    
ExitFunc:
    On Error GoTo 0
    If intNum% <> 0 Then
        Close intNum%
    End If
    SaveToFile = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：SearchStrings
'  機　能：自身のﾘｽﾄから一致するｲﾝﾃﾞｯｸｽを検索する
'  引　数：String  : 対象文字
'          Boolean : ﾄﾘﾑｵﾌﾟｼｮﾝ
'          Boolean : Caseｵﾌﾟｼｮﾝ 0:なし 1:UCASE 2:LCASE
'  戻り値：Long : ｲﾝﾃﾞｯｸｽ (0未満は見つからなかった意味)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SearchStrings(strStrings As String, Optional ByVal blnTrimFlag As Boolean = False, Optional ByVal intCaseFlag As Integer = 0) As Long
    Dim lngRet  As Long
    Dim lngLp   As Long
    Dim lngCnt  As Long
    Dim strVal  As String
    Dim strCase As String
    
    lngRet& = -1&
    
    strVal$ = strStrings$
    If blnTrimFlag Then
        strVal$ = Trim(strVal$)
    End If
    If 0 < intCaseFlag% Then
        If intCaseFlag% = 1 Then strVal$ = UCase(strVal$)
        If intCaseFlag% = 2 Then strVal$ = LCase(strVal$)
    End If
    
    lngLp& = 0&
    lngCnt& = Me.Count&
    Do While lngLp& < lngCnt&
        If 0 < intCaseFlag% Then
            If intCaseFlag% = 1 Then strCase$ = UCase(P_FmstrStrings(lngLp&))
            If intCaseFlag% = 2 Then strCase$ = LCase(P_FmstrStrings(lngLp&))
            
            If blnTrimFlag Then
                If strVal$ = Trim(strCase$) Then
                    lngRet& = lngLp&
                    Exit Do
                End If
            Else
                If strVal$ = strCase$ Then
                    lngRet& = lngLp&
                    Exit Do
                End If
            End If
        Else
            If blnTrimFlag Then
                If strVal$ = Trim(P_FmstrStrings(lngLp&)) Then
                    lngRet& = lngLp&
                    Exit Do
                End If
            Else
                If strVal$ = P_FmstrStrings(lngLp&) Then
                    lngRet& = lngLp&
                    Exit Do
                End If
            End If
        End If
        lngLp& = lngLp& + 1&
    Loop
    
    SearchStrings& = lngRet&
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：SearchStringsEx
'  機　能：自身のﾘｽﾄから一致するｲﾝﾃﾞｯｸｽを縦横検索する
'  引　数：String  : 対象文字
'          Long    : 検索開始行ｵﾌﾟｼｮﾝ 省略時は先頭
'          Long    : 検索終了行ｵﾌﾟｼｮﾝ 省略時は最後尾
'          Long    : 検索開始桁ｵﾌﾟｼｮﾝ 省略時は最左列
'          Long    : 検索終了桁ｵﾌﾟｼｮﾝ 省略時は最右列
'          Boolean : ﾄﾘﾑｵﾌﾟｼｮﾝ 省略時はﾄﾘﾑしない
'          Boolean : Caseｵﾌﾟｼｮﾝ 0:なし 1:UCASE 2:LCASE  省略時はCaseなし
'  戻り値：Long : ｲﾝﾃﾞｯｸｽ (0未満は見つからなかった意味)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SearchStringsEx(ByVal strStrings As String, _
                                Optional ByVal lngSRow As Long = -1, _
                                Optional ByVal lngERow As Long = -1, _
                                Optional ByVal lngSCol As Long = -1, _
                                Optional ByVal lngECol As Long = -1, _
                                Optional ByVal blnTrimFlag As Boolean = False, _
                                Optional ByVal intCaseFlag As Integer = 0) As Long
    Dim lngRet  As Long
    Dim lngRow  As Long
    Dim lngRows As Long
    Dim lngCol  As Long
    Dim lngCols As Long
    Dim strVal  As String
    Dim strLine As String
    Dim strCell As String
    Dim pLine   As New StringListClass
    
    lngRet& = -1&
    
    strVal$ = strStrings$
    If intCaseFlag% = 1 Then strVal$ = UCase(strVal$)
    If intCaseFlag% = 2 Then strVal$ = LCase(strVal$)
    
    If blnTrimFlag Then
        strVal$ = Trim(strVal$)
    End If
    
    lngRow& = lngSRow&
    If lngRow& < 0& Then
        lngRow& = 0&
    End If
    
    lngRows& = lngERow&
    If lngRows& < 0& Then
        lngRows& = Me.Count&
    End If
    
    Do While lngRow& < lngRows&
        
        strLine$ = P_FmstrStrings(lngRow&)
        If intCaseFlag% = 1 Then strLine$ = UCase(strLine$)
        If intCaseFlag% = 2 Then strLine$ = LCase(strLine$)
        
        pLine.CommaText$ = strLine$
        
        lngCol& = lngSCol&
        If lngCol& < 0& Then
            lngCol& = 0&
        End If
        
        lngCols& = lngECol&
        If lngCols& < 0& Then
            lngCols& = pLine.Count&
        End If
        
        Do While (lngCol& < lngCols&)
            
            strCell$ = pLine.Strings(lngCol&)
            If blnTrimFlag Then
                strCell$ = Trim(strCell$)
            End If
            
            If strCell$ = strVal$ Then
                lngRet& = lngRow&
                GoTo ExitFunc
            End If
            
            lngCol& = lngCol& + 1&
        Loop
            
        lngRow& = lngRow& + 1&
    Loop
    
ExitFunc:
    SearchStringsEx& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：SetFieldText
'  機　能：括り文字を含むｶﾝﾏ区切りの文字列をﾌｨｰﾙﾄﾞ分解する
'  引　数：String  : 対象文字
'          Integer : ｵﾌﾟｼｮﾝ（括り文字ｺｰﾄﾞ)
'  戻り値：Long : 分解結果のCount値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SetFieldText(strStrings As String, Optional ByVal intTieCode As Integer = &H22) As Long
    Dim strWork     As String
    Dim strToken    As String
    Dim lngPos      As Long
    
    Call Me.Clear
    
    strWork$ = strStrings$
    Do While 0 < Len(strWork$)
        lngPos& = mfunSearchComma(strWork$, Chr(intTieCode%))
        If 0 < lngPos Then
            strToken$ = Mid(strWork$, 1, (lngPos& - 1))
            Call Me.Add(strToken$)
            strWork$ = Right(strWork$, (Len(strWork$) - lngPos&))
        Else
            Call Me.Add(strWork$)
            Exit Do
        End If
    Loop
    
    SetFieldText& = Me.Count&
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：SetLCase
'  機　能：自身のﾘｽﾄの値を一括してLCase処理する
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetLCase()
    Dim lngLp   As Long
    Dim lngCnt  As Long
    
    lngLp& = 0&
    lngCnt& = Me.Count&
    
    Do While lngLp& < lngCnt&
        P_FmstrStrings(lngLp&) = LCase(P_FmstrStrings(lngLp&))
        lngLp& = lngLp& + 1&
    Loop
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：SetLineNoText
'  機　能：ｶﾝﾏ区切りの文字列を先頭ﾌｨｰﾙﾄﾞと残りの部分に二分割する
'  引　数：String  : 対象文字
'  戻り値：Long : 分解結果のCount値(通常2になる)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SetLineNoText(strStrings As String) As Long
    Dim strWork     As String
    Dim strToken    As String
    Dim lngPos      As Long
    
    Call Me.Clear
    
    strWork$ = strStrings$
    
    lngPos& = InStr(1, strWork$, FmstrDelimiter$, vbTextCompare)
    
    If 0& < lngPos& Then
    
        strToken$ = Left(strWork$, (lngPos& - 1&))
        Call Me.Add(strToken$)
    
        strWork$ = Mid(strWork$, (lngPos& + Len(FmstrDelimiter$)))
    End If
        
    Call Me.Add(strWork$)
        
    SetLineNoText& = Me.Count&
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetTieChar
' 機  能：指定したﾌｨｰﾙﾄﾞの括り文字の設定･解除を行う
' 引  数：Long    : ﾌｨｰﾙﾄﾞｲﾝﾃﾞｯｸｽ 0～
'         Integer : 括り文字ｺｰﾄﾞ 0:解除 n:ｱｽｷｰｺｰﾄﾞ (制御文字とか避けて)
' 戻り値：Boolean : 実行成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SetTieChar(ByVal Index As Long, ByVal TieChar As Integer) As Boolean
    Dim blnRet  As Boolean
    Dim strWork As String
    Dim strCh   As String
    Dim lngLen  As Long
    
    blnRet = False
    
    If Index& < 0& Or Me.Count& <= Index& Then
        GoTo ExitFunc
    End If
    
    If TieChar% <> 0 Then
        If TieChar% < &H20 Or &H7E < TieChar% Then
            GoTo ExitFunc
        End If
    End If
    
    strWork$ = Me.Strings(Index&)
    
    lngLen& = Len(strWork$)
    
    If TieChar% <> 0 Then
        If lngLen& < &H7FFFFFFD Then
            Me.Strings(Index&) = Chr(TieChar%) & strWork$ & Chr(TieChar%)
            blnRet = True
        End If
    Else
        If lngLen& < 2& Then
            GoTo ExitFunc
        Else
            strCh$ = Left(strWork$, 1)
            If strCh$ <> Right(strWork$, 1) Then
                GoTo ExitFunc
            Else
                Me.Strings(Index&) = Mid(strWork$, 2, (lngLen& - 2))
                blnRet = True
            End If
        End If
    End If
    
ExitFunc:
    SetTieChar = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：SetTrim
'  機　能：自身のﾘｽﾄの値を一括してTrim処理する
'  引　数：Boolean : ｵﾌﾟｼｮﾝ、True:内包された空白も除去  False:両端のみ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetTrim(Optional ByVal blnInner As Boolean = False)
    Dim lngLp   As Long
    Dim lngCnt  As Long
    
    lngLp& = 0&
    lngCnt& = Me.Count&
    
    Do While lngLp& < lngCnt&
        If Not blnInner Then
            P_FmstrStrings(lngLp&) = Trim(P_FmstrStrings(lngLp&))
        Else
            P_FmstrStrings(lngLp&) = Replace(P_FmstrStrings(lngLp&), " ", "", , , vbTextCompare)
        End If
        lngLp& = lngLp& + 1&
    Loop

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：SetUCase
'  機　能：自身のﾘｽﾄの値を一括してUCase処理する
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetUCase()
    Dim lngLp   As Long
    Dim lngCnt  As Long
    
    lngLp& = 0&
    lngCnt& = Me.Count&
    
    Do While lngLp& < lngCnt&
        P_FmstrStrings(lngLp&) = UCase(P_FmstrStrings(lngLp&))
        lngLp& = lngLp& + 1&
    Loop
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：Sort
'  機　能：自身のﾘｽﾄの値を一括してｿｰﾄ処理する
'  引　数：Boolean : 逆転ﾌﾗｸﾞ (ｵﾌﾟｼｮﾝ)
'  備　考：本ﾒｿｯﾄﾞは総当たり方法なので大量の処理には不向きである
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Sort(Optional blnReverse As Boolean = False)
    Dim lngLp       As Long
    Dim lngCount    As Long
    Dim strValue    As String
    
    lngLp& = 0&
    lngCount& = Me.Count&
    
    ' ※ ｿｰﾄのｱﾙｺﾞﾘｽﾞﾑは同じで比較方法が昇順か降順か異なるだけだが、
    '    ｿｰﾄ方向の判定を毎回では無く、最初に1度だけにする為 同じような構文を2通り書いた
    
    If Not blnReverse Then
        Do While lngLp& < (lngCount& - 1&)
            If P_FmstrStrings(lngLp& + 1&) < P_FmstrStrings(lngLp&) Then
                strValue$ = P_FmstrStrings(lngLp&)
                P_FmstrStrings(lngLp&) = P_FmstrStrings(lngLp& + 1&)
                P_FmstrStrings(lngLp& + 1&) = strValue$
                lngLp& = 0&
            Else
                lngLp& = lngLp& + 1&
            End If
        Loop
    Else
        Do While lngLp& < (lngCount& - 1&)
            If P_FmstrStrings(lngLp&) < P_FmstrStrings(lngLp& + 1&) Then
                strValue$ = P_FmstrStrings(lngLp&)
                P_FmstrStrings(lngLp&) = P_FmstrStrings(lngLp& + 1&)
                P_FmstrStrings(lngLp& + 1&) = strValue$
                lngLp& = 0&
            Else
                lngLp& = lngLp& + 1&
            End If
        Loop
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  関数名：SortEx
'  機　能：自身のﾘｽﾄの値を一括してｿｰﾄ処理する
'  引　数：Boolean : 逆転ﾌﾗｸﾞ (ｵﾌﾟｼｮﾝ)
'  備　考：本ﾒｿｯﾄﾞは総当たり方法なので大量の処理には不向きである
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SortEx(Optional blnReverse As Boolean = False)
    Dim lngLp       As Long
    Dim lngCount    As Long
    Dim strValue    As String
    
    lngLp& = 0&
    lngCount& = Me.Count&
    
    ' ※ ｿｰﾄのｱﾙｺﾞﾘｽﾞﾑは同じで比較方法が昇順か降順か異なるだけだが、
    '    ｿｰﾄ方向の判定を毎回では無く、最初に1度だけにする為 同じような構文を2通り書いた
    If Not blnReverse Then
        Do While lngLp& < (lngCount& - 1&)
            If Not zfunCheckStringOrder(P_FmstrStrings(lngLp&), P_FmstrStrings(lngLp& + 1&)) Then
                strValue$ = P_FmstrStrings(lngLp&)
                P_FmstrStrings(lngLp&) = P_FmstrStrings(lngLp& + 1&)
                P_FmstrStrings(lngLp& + 1&) = strValue$
                lngLp& = 0&
            Else
                lngLp& = lngLp& + 1&
            End If
        Loop
    Else
        Do While lngLp& < (lngCount& - 1&)
            If Not zfunCheckStringOrder(P_FmstrStrings(lngLp& + 1&), P_FmstrStrings(lngLp&)) Then
                strValue$ = P_FmstrStrings(lngLp&)
                P_FmstrStrings(lngLp&) = P_FmstrStrings(lngLp& + 1&)
                P_FmstrStrings(lngLp& + 1&) = strValue$
                lngLp& = 0&
            Else
                lngLp& = lngLp& + 1&
            End If
        Loop
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CheckStringOrder
' 機  能：引数の文字列を比較して1st、2ndの順になっているか検証する
' 引  数：String : 1st文字列
'         String : 2nd文字列
' 戻り値：Boolean : True:1st - 2ndの順  False:逆順
' 備  考：長さが異なる文字列の場合、短い方を基準に比較する。
'         "ABC" と "ABCD" では "ABC" が 1st、"ABD" と "ABCD" では "ABCD" が 1stとなる。
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Function zfunCheckStringOrder(ByVal strFirst As String, _
                                      ByVal strSecond As String) As Boolean
    Dim blnRet  As Boolean
    Dim lngLp   As Long
    Dim lngCt   As Long
    
    lngCt& = Len(strFirst$)
    If Len(strSecond$) < lngCt& Then
        lngCt& = Len(strSecond$)
    End If
    
    blnRet = False
    
    lngLp& = 1&
    Do While (lngLp& <= lngCt&)
        If CLng("&H" & Hex(Asc(Mid(strSecond$, lngLp&, 1)))) < CLng("&H" & Hex(Asc(Mid(strFirst$, lngLp&, 1)))) Then
            ' 逆順検知
            GoTo ExitFunc
        ElseIf lngLp& = 1& Then
            blnRet = True
            GoTo ExitFunc
        End If
        lngLp& = lngLp& + 1&
    Loop
    
    If Len(strFirst$) <= Len(strSecond$) Then
        blnRet = True
    End If
    
ExitFunc:
    zfunCheckStringOrder = blnRet
End Function

' ---------------------------------------------------------------------------
'  関数名：Strings
'  機　能：配列実体ﾌﾟﾛﾊﾟﾃｨ提供
'  引　数：Long   : 要素の番号
'          String : 要素の実体
'  戻り値：なし
' ---------------------------------------------------------------------------
Public Property Let Strings(ByVal Index As Long, Text As String)

    If 0& <= Index& And Index& < Me.Count& Then
        P_FmstrStrings(Index&) = Text$
    End If
    
End Property




''''  >> martin 20170613
Public Property Get RecipeName() As String
    Dim strRet  As String
    
    strRet$ = P_FmstrStrings$(1)
    
    RecipeName$ = strRet$
    
End Property

''''  << martin 20170613



' ---------------------------------------------------------------------------
'  関数名：Strings
'  機　能：配列実体ﾌﾟﾛﾊﾟﾃｨ提供
'  引　数：Long   : 要素の番号
'  戻り値：String : 要素の実体
' ---------------------------------------------------------------------------
Public Property Get Strings(ByVal Index As Long) As String
    
    If Index& < 0& Or Me.Count& <= Index& Then
        Strings$ = vbNullString$
    Else
        Strings$ = P_FmstrStrings(Index&)
    End If

End Property

' ---------------------------------------------------------------------------
'  関数名：Class_Initialize
'  機　能：ｺﾝｽﾄﾗｸﾀ
' ---------------------------------------------------------------------------
Private Sub Class_Initialize()
    
    ' ｴﾗｰ判定機能 有効
    mblnErrFunc = True

    ' ﾃﾞﾌｫﾙﾄの区切り文字
    FmstrDelimiter$ = ","
    
    ' 文字列実体を初期化
    Call Me.Clear
    
End Sub

' ---------------------------------------------------------------------------
'  関数名：Class_Terminate
'  機　能：ﾃﾞｽﾄﾗｸﾀ
' ---------------------------------------------------------------------------
Private Sub Class_Terminate()

    ' 配列の破棄
    Call Me.Clear
    
End Sub

