VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ScomClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：String Control Optimize Module (文字列制御最適化ﾓｼﾞｭｰﾙ)
' ﾌｧｲﾙ正式名：StringControlModule.cls
' ﾌｧｲﾙの説明：文字列処理機能の集合ｸﾗｽ
'
'                       FirstRev.   2007/02/12 By T.Tometsuka. 設計
'                       Rev 00      2007/02/24 By T.Tometsuka. ｸﾗｽ化
'                       Rev 01      2009/02/12 By T.Tometsuka. ﾊﾞｰｼﾞｮﾝ整合
'                       Rev 02      2009/02/14 By T.Tometsuka. InStrCross 追加
'                       Rev 03      2009/02/24 By T.Tometsuka. StoW、WtoS 追加
'                       Rev 04      2009/03/06 By T.Tometsuka. DIEFormlize、DIEAnalyze追加
'                       Rev 05      2009/03/25 By T.Tometsuka. DIEAnalyze修正
'                       Rev 06      2009/04/03 By T.Tometsuka. TokenLeft追加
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
' 関数名：DIEAnalyze (Decimal of the Integer Expression Analyze.)
' 機  能：小数値を含む値を指定ﾌｫｰﾏｯﾄで解釈して整数表現された値へ返す
' 引  数：String  : 小数値を含む値の文字列 ( '1.2345' や '1.00' などの値を表す文字、小数部は含まなくても可能)
'         String  : ﾌｫｰﾏｯﾄ文字列 ( '##.####" などの文字、指定しない場合は単純なCLng(n)扱いで小数部は四捨五入される)
'         Long    : 整数表現された結果値
' 戻り値：Boolean : 結果
' 備  考：入力値が小数を含む場合、小数部の解釈はﾌｫｰﾏｯﾄ文字のﾋﾟﾘｵﾄﾞの位置に依存する為、注意する事
'         例えば、入力値が '123.45' の場合でもﾌｫｰﾏｯﾄによっては以下のように結果が異なる
'         ・'###.##' の場合、'123.45' を解釈して 12345 を返す
'         ・'##.###' の場合は入力値と合致しない為、戻り値をFalseで返す
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DIEAnalyze(ByVal strValue As String, ByVal strFormat As String, ByRef lngRet As Long) As Boolean
    Dim lngWork As Long
    Dim strWork As String
    Dim blnRet  As Boolean
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    blnRet = False
    
    If Trim(strFormat$) = vbNullString$ Then
        strWork$ = Trim(strValue$)
    Else
        If Not (strValue$ Like strFormat$) Then
            ' ﾌｫｰﾏｯﾄ不一致
            GoTo ExitFunc
        End If
        strWork$ = Replace(strValue$, ".", "", , , vbTextCompare)
    End If
    
    ' ｴﾗｰ誘発による変換可否の検出も目的に含めている
    lngWork& = CLng(strWork$)
    
    lngRet& = lngWork&
    blnRet = True
    
ExitFunc:
    On Error GoTo 0
    DIEAnalyze = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：DIEAnalyze2 (Decimal of the Integer Expression Analyze.)
' 機  能：小数値を含む値を指定ﾌｫｰﾏｯﾄで解釈して整数表現された値へ返す
' 引  数：String  : 小数値を含む値の文字列 ( '1.2345' や '1.00' などの値を表す文字、小数部は含まなくても可能)
'         String  : ﾌｫｰﾏｯﾄ文字列 ( '##.####" などの文字、指定しない場合は単純なCLng(n)扱いで小数部は四捨五入される)
'         Long    : 整数表現された結果値
' 戻り値：Boolean : 結果
' 備  考：入力値が小数を含む場合、小数部の解釈はﾌｫｰﾏｯﾄ文字のﾋﾟﾘｵﾄﾞの位置に依存する為、注意する事
'         例えば、入力値が '123.45' の場合でもﾌｫｰﾏｯﾄによっては以下のように結果が異なる
'         ・'###.##' の場合、'123.45' を解釈して 12345 を返す
'         ・'##.###' の場合は入力値と合致しない為、戻り値をFalseで返す
'         ・ '##.##' の場合、Trueを返す
'         ・  '#.##' の場合、Trueを返す
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DIEAnalyze2(ByVal strValue As String, ByVal strFormat As String, ByRef lngRet As Long) As Boolean

    Dim lngWork     As Long
    Dim Lp1         As Long
    Dim lngPoint    As Long
    Dim lngLen      As Long
    Dim strPattern  As String
    Dim strWork     As String
    Dim blnRet      As Boolean
    Dim blnErr      As Boolean
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    blnRet = False
    
    If Trim(strFormat) = "" Then
        strWork = Trim(strValue)
    Else
        strPattern$ = Trim$(strFormat)
        lngPoint = InStr(1, strPattern, ".")
        lngLen = Len(strPattern$)
        blnErr = True
        ' 小数点あり
        If lngPoint > 0 Then
        
            If lngPoint = 1 Then
                blnErr = True   ' エラー
            
            Else
                For Lp1 = 1 To lngPoint - 1
                    If (strValue Like strPattern$) Then
                        blnErr = False
                        Exit For
                    End If
                    strPattern$ = Mid$(strPattern, 2)
                Next Lp1
            End If

        ' 小数点なし
        Else
            For Lp1 = 1 To lngLen
                If (strValue Like strPattern$) Then
                    blnErr = False
                    Exit For
                End If
                strPattern$ = Mid$(strPattern, 2)
            Next Lp1
        End If
        
        If blnErr Then
            ' ﾌｫｰﾏｯﾄ不一致
            GoTo ExitFunc
        End If
            
        strWork = Replace(strValue, ".", "", , , vbTextCompare)
    End If
    
    ' ｴﾗｰ誘発による変換可否の検出も目的に含めている
    lngWork = CLng(strWork)
    
    lngRet = lngWork
    blnRet = True
    
ExitFunc:
    On Error GoTo 0
    DIEAnalyze2 = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：DIEFormlize (Decimal of the Integer Expression is Formalized.)
' 機  能：整数表現された小数値を指定ﾌｫｰﾏｯﾄで文字列化する
' 引  数：Long    : 整数表現された小数値 (1.2345 を 12345 という値にしたもの)
'         String  : ﾌｫｰﾏｯﾄ文字列 ( '##.####" などの文字、指定しない場合は単純なTrim(CStr(n))扱い)
'         Boolean : ｾﾞﾛｻﾌﾟﾚｽﾌﾗｸﾞ (既定値はOFF)
' 戻り値：String : 結果文字列
' 備  考：入力値の小数部の桁数はﾌｫｰﾏｯﾄ文字のﾋﾟﾘｵﾄﾞの位置に依存する為、注意する事
'         例えば、入力値が 12345 の場合でもﾌｫｰﾏｯﾄによっては以下のように異なる結果を返す
'         ・'#.####" の場合、'1.2345' だが '##.###' の場合、'12.345' となる
'         ・また、'##.####' の場合は '01.2345' となるが、ﾌﾗｸﾞ指定により '1.2345' を返す事も可能
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DIEFormlize(ByVal lngDecimal As Long, ByVal strFormat As String, Optional ByVal blnZeroSupp As Boolean = False) As String
    Dim intPos      As Integer
    Dim intFPoint   As Integer
    Dim intLength   As Integer
    Dim strRet      As String
    Dim strFmt      As String
    Dim strBody     As String
    
    strFmt$ = Trim(strFormat$)
    If strFmt$ = vbNullString$ Then
        strRet$ = Trim(CStr(lngDecimal&))
        GoTo ExitFunc
    End If
    
    intFPoint% = InStr(1, strFmt$, ".", vbTextCompare)
    If 0 < intFPoint% Then
        intFPoint% = (Len(strFmt$) - intFPoint%)
        intLength% = 1
    End If
    
    strFmt$ = Replace(strFmt$, ".", "", , , vbTextCompare)
    intLength% = intLength% + Len(strFmt$)
    
    strBody$ = String(intLength%, "0") & Trim(CStr(lngDecimal&))
    
    If 0 < intFPoint% Then
        strRet$ = vbNullString$
        For intPos% = 1 To intFPoint%
            strRet$ = Right(strBody$, 1) & strRet$
            strBody$ = Left(strBody$, Len(strBody$) - 1)
        Next intPos%
        strRet$ = strBody$ & "." & strRet$
    Else
        strRet$ = strBody$
    End If
    strRet$ = Right(strRet$, intLength%)
    
    If blnZeroSupp Then
        Do While (1 < Len(strRet$))
            If Mid(strRet$, 1, 1) = "0" Then
                If Mid(strRet$, 2, 1) = "." Then
                    Exit Do
                End If
                strRet$ = Mid(strRet$, 2)
            Else
                Exit Do
            End If
        Loop
    End If
        
ExitFunc:
    DIEFormlize$ = strRet$
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RemoveCCode
' 機  能：文字列中の制御ｺｰﾄﾞを除去
' 引  数：String : 除去対象
' 戻り値：String : 除去結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RemoveCCode(ByVal strText As String) As String
    Dim lngLp   As Long
    Dim lngChr  As Long
    Dim strRet  As String
    Dim strChr  As String
    
    strRet$ = vbNullString$
    For lngLp& = 1& To Len(strText$)
    
        strChr$ = Mid(strText$, lngLp&, 1)
        lngChr& = CLng(Asc(strChr$))
        
        If (&H0 <= lngChr& And lngChr& <= &H1F) Or _
           (&H7F <= lngChr& And lngChr& <= &HA0) Or _
           (&HE0 <= lngChr& And lngChr& <= &HFF) Then
            strChr$ = vbNullString$     ' 制御ｺｰﾄﾞは消す
        End If
        
        strRet$ = strRet$ & strChr$
        
    Next lngLp&
    
    RemoveCCode$ = strRet$
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RemoveJCode
' 機  能：文字列中の全角ｺｰﾄﾞを除去
' 引  数：String : 除去対象
' 戻り値：String : 除去結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RemoveJCode(ByVal strText As String) As String
    Dim lngLp   As Long
    Dim lngChr  As Long
    Dim strRet  As String
    Dim strChr  As String
    
    strRet$ = vbNullString$
    For lngLp& = 1& To Len(strText$)
    
        strChr$ = Mid(strText$, lngLp&, 1)
        lngChr& = CLng(Asc(strChr$))
        
        If (&H0 <= lngChr& And lngChr& <= &H7F) Then
            ' 制御ｺｰﾄﾞ・半角英数字記号など(半角ｶﾅは含まれない)
        Else
            strChr$ = vbNullString$     ' 制御ｺｰﾄﾞは消す
        End If
        
        strRet$ = strRet$ & strChr$
        
    Next lngLp&
    
    RemoveJCode$ = strRet$
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：InStrCross
' 機  能：ｸﾛｽ比較型Instr
' 引  数：String  : 比較対象文字1
'         String  : 比較対象文字2
' 戻り値：Long : 0:一致無し  0以外:比較対象文字1と2の各桁で互いのどこかに同じ文字がある
' 備  考：検索は常に vbTextCompareﾓｰﾄﾞで行われる
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function InStrCross(ByVal strArg1 As String, ByVal strArg2 As String) As Long
    Dim lngRet  As Long
    Dim lngPos1 As Long
    Dim lngPos2 As Long
    Dim strCh   As String
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet& = -1&
    lngPos1& = 0&
    
    Do While (lngPos1& < Len(strArg1$))
        strCh$ = Mid(strArg1$, (lngPos1& + 1), 1)
        lngPos2& = InStr(1, strArg2$, strCh$, vbTextCompare)
        If 0& < lngPos2& Then
            lngRet& = lngPos2&
            GoTo ExitFunc
        End If
        lngPos1& = lngPos1& + 1&
    Loop
    
    lngRet& = 0&

ExitFunc:
    On Error GoTo 0
    InStrCross& = lngRet&
Exit Function

ErrFunc:
    lngRet& = Err.Number
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LenHalf
' 機  能：引数にて譲渡された文字列の表示上の桁数を返す
' 引  数：String  : 文字列
' 戻り値：Long : 半角桁数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LenHalf(ByVal strValue As String) As Long
    Dim lngCount    As Long
    Dim lngLw       As Long
    Dim lngHi       As Long
    Dim bytArray()  As Byte
    
    Err.Clear
    On Error GoTo ErrExit
    
    Call Me.StoB(strValue$, bytArray)
    
    lngLw& = LBound(bytArray)
    lngHi& = UBound(bytArray)
    lngCount& = 0&
    
    Do Until (lngHi& < lngLw&)
    
        Select Case bytArray(lngLw&)
        
            Case &H0 To &H1F
                    ' 1ﾊﾞｲﾄ目が制御ｺｰﾄﾞの場合、加算しない
                
            Case &H20 To &H7E
                ' 通常のAsciiｺｰﾄﾞ範囲
                lngCount& = lngCount& + 1&
                
            Case &H7F
                ' DELｺｰﾄﾞは加算しない
                
            Case &H80 To &H9F
                ' 2ﾊﾞｲﾄｺｰﾄﾞは2つ加算(ﾊﾞｲﾄ位置も加算)
                lngCount& = lngCount& + 2&
                lngLw& = lngLw& + 1&
                
            Case &HA0
                ' 保留ｺｰﾄﾞは加算しない
                
            Case &HA1 To &HDF
                ' 半角ｶﾀｶﾅｺｰﾄﾞは1加算する
                lngCount& = lngCount& + 1&
                
            Case &HE0 To &HFE
                ' 使われていないｺｰﾄﾞは加算しない
            
            Case &HFF
                ' 保留ｺｰﾄﾞは加算しない
            
        End Select
        
        lngLw& = lngLw& + 1&
    Loop
    
ErrExit:
    On Error GoTo 0
    Erase bytArray
    LenHalf& = lngCount&
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：StoB
' 機　能：文字列をﾊﾞｲﾄ配列化
' 引　数：String  : 文字列
'         Byte    : ﾊﾞｲﾄ配列(関数側でRedimします)
'         Long    : ｵﾌﾟｼｮﾝの文字数制限、省略時は入力文字の長さに自動対応
'         Boolean : ｵﾌﾟｼｮﾝの変換ﾓｰﾄﾞ、省略時はFalse(制御ｺｰﾄﾞを除去)
' 戻り値：Long : 0ﾍﾞｰｽの添字数
' 備　考："A" = 1、"Ａ" = 2、"ｱ" = 1、"ア" = 2 のｻｲｽﾞで配列化される
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function StoB(ByVal strData As String, ByRef bytArray() As Byte, Optional ByVal lngLenLimit As Long = 0, Optional ByVal blnCtrlExist As Boolean = False) As Long
    Dim lngRet      As Long
    Dim lngLen      As Long
    Dim lngPos      As Long
    Dim lngByte     As Long
    Dim lngChr      As Long
    Dim strChr      As String
    Dim strWork     As String

    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet& = 0&
    
    If blnCtrlExist Then
        strWork$ = strData$
    Else
        strWork$ = Me.RemoveCCode(strData$)
    End If

    lngLen& = Me.LenByte(strData$)
    If 0& < lngLenLimit& Then
        If lngLenLimit& < lngLen& Then
            lngLen& = lngLenLimit&
        End If
    End If
    
    If 0& < lngLen& Then
    
        Erase bytArray
        
        ReDim bytArray(0 To (lngLen& - 1))
        
        lngPos& = 0&
        lngByte& = 0&
        
        Do Until Len(strData$) <= lngPos& Or lngLen& <= lngByte&
        
            lngPos& = lngPos& + 1&
            strChr$ = Mid(strData$, lngPos&, 1)
            lngChr& = CLng(Asc(strChr$))
            
            Select Case lngChr&
                Case 0 To &HFF
                    bytArray(lngByte&) = CByte(lngChr&)
                    lngByte& = lngByte& + 1&
                    
                Case Else
                    bytArray(lngByte&) = CByte("&H" & Mid(Right("0000" & Trim(Hex(lngChr&)), 4), 1, 2))
                    lngByte& = lngByte& + 1&
                    If lngByte& < lngLen& Then
                        bytArray(lngByte&) = CByte("&H" & Mid(Right("0000" & Trim(Hex(lngChr&)), 4), 3, 2))
                        lngByte& = lngByte& + 1&
                    End If
                    
            End Select
        
        Loop
        
    End If
    
    lngRet& = lngLen&

ExitFunc:
    On Error GoTo 0
    StoB& = lngRet&
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：BtoS
' 機　能：JISﾊﾞｲﾄ配列による文字列の生成
' 引　数：Byte    : ﾊﾞｲﾄ配列
'         Long    : ｵﾌﾟｼｮﾝの添字数、省略時は自動
'         Boolean : ｵﾌﾟｼｮﾝの変換ﾓｰﾄﾞ、省略時はFalse(制御ｺｰﾄﾞを除去)
' 戻り値：String : 生成文字列
' 備　考：0x41 = "A"、0x82+0xA0 = "あ" など配列を連続した文字列と見なす
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function BtoS(ByRef bytArray() As Byte, Optional ByVal lngLenLimit As Long = 0, Optional ByVal blnCtrlExist As Boolean = False) As String
    Dim lngLw   As Long
    Dim lngHi   As Long
    Dim lngCode As Long
    Dim strRet  As String
    
    Err.Clear
    On Error GoTo ExitFunc
    
    strRet$ = vbNullString$
    
    lngLw& = LBound(bytArray)
    If lngLenLimit& = 0& Then
        lngHi& = UBound(bytArray)
    Else
        lngHi& = (lngLw& + lngLenLimit&) - 1&
    End If
    
    Do Until (lngHi& < lngLw&)
    
        Select Case bytArray(lngLw&)
        
            Case &H0 To &H1F
                If Not blnCtrlExist Then
                    ' 1ﾊﾞｲﾄ目が制御ｺｰﾄﾞの場合、なにもしない
                    lngCode& = 0&
                Else
                    lngCode& = bytArray(lngLw&)
                End If
                
            Case &H20 To &H7E
                ' 通常のAsciiｺｰﾄﾞ範囲
                lngCode& = bytArray(lngLw&)
                
            Case &H7F
                ' DELｺｰﾄﾞ
                If Not blnCtrlExist Then
                    lngCode& = 0&
                Else
                    lngCode& = bytArray(lngLw&)
                End If
                
            Case &H80 To &H9F
                ' 2ﾊﾞｲﾄｺｰﾄﾞの先頭ﾊﾞｲﾄ
                If (lngLw& + 1&) <= lngHi& Then
                    lngCode& = CLng("&H" & Right("00" & Trim(Hex(bytArray(lngLw&))), 2) & _
                                          Right("00" & Trim(Hex(bytArray(lngLw& + 1&))), 2))
                    lngLw& = lngLw& + 1&
                Else
                    ' 2ﾊﾞｲﾄｺｰﾄﾞの先頭ﾊﾞｲﾄと同じ値が最後に出現
                    If Not blnCtrlExist Then
                        lngCode& = 0&
                    Else
                        lngCode& = bytArray(lngLw&)
                    End If
                End If
                
            Case &HA0
                ' 保留ｺｰﾄﾞ
                If Not blnCtrlExist Then
                    lngCode& = 0&
                Else
                    lngCode& = bytArray(lngLw&)
                End If
                
            Case &HA1 To &HDF
                ' 半角ｶﾀｶﾅｺｰﾄﾞ
                If Not blnCtrlExist Then
                    lngCode& = bytArray(lngLw&)
                Else
                    lngCode& = bytArray(lngLw&)
                End If
                
            Case &HE0 To &HFE
                ' 使われていない
                If Not blnCtrlExist Then
                    lngCode& = 0&
                Else
                    lngCode& = bytArray(lngLw&)
                End If
                
            Case &HFF
                ' 保留ｺｰﾄﾞ
                If Not blnCtrlExist Then
                    lngCode& = 0&
                Else
                    lngCode& = bytArray(lngLw&)
                End If
                
        End Select
        
        If Not blnCtrlExist Then
            If lngCode& <> 0& Then
                strRet$ = strRet$ & Chr(lngCode&)
            End If
        Else
            strRet$ = strRet$ & Chr(lngCode&)
        End If
        
        lngLw& = lngLw& + 1&
    Loop
    
ExitFunc:
    On Error GoTo 0
    BtoS$ = strRet$
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LenByte
' 機　能：文字列の正規ﾊﾞｲﾄ数を取得
' 引　数：String : 文字列
' 戻り値：Long : ﾊﾞｲﾄ数
' 備　考："A" = 1、"Ａ" = 2、"ｱ" = 1、"ア" = 2
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LenByte(ByVal strData As String) As Long
    Dim lngRet      As Long
    Dim lngPos      As Long
    Dim lngChr      As Long
    Dim strChr      As String

    lngRet& = 0&
    lngPos& = 0&
    
    Do Until (Len(strData$) <= lngPos&)
    
        lngPos& = lngPos& + 1&
        strChr$ = Mid(strData$, lngPos&, 1)
        lngChr& = CLng(Asc(strChr$))
        
        Select Case lngChr&
            Case 0 To &HFF:     lngRet& = lngRet& + 1&
            Case Else:          lngRet& = lngRet& + 2&
        End Select
    
    Loop
    
    LenByte& = lngRet&
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CompCount
' 機　能：ある文字列の中に、別のある文字列と同一の文字列部分がいくつあるか検出
' 引　数：String : 検索される文字列
'         String : 検索する文字列
' 戻り値：Long : 一致数
'
' 例：CompCount("123abc234bcd","12") = 1
'     CompCount("123abc234bcd","23") = 2
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CompCount(ByVal strTarget As String, ByVal strToken As String) As Long
    Dim lngRet  As Long
    Dim lngLen  As Long
    Dim lngPos  As Long
    
    lngRet& = 0&
    lngLen& = Len(strToken$)
    If lngLen& < 1& Then
        GoTo ExitFunc
    End If
    
    lngPos& = 1&
    
    Do Until Len(strTarget$) < lngPos&
        If Mid(strTarget$, lngPos&, lngLen&) = strToken$ Then
            lngRet& = lngRet& + 1&
            lngPos& = lngPos& + lngLen&
        Else
            lngPos& = lngPos& + 1&
        End If
    Loop

ExitFunc:
    CompCount& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：StringCrypt
' 機  能：文字列の暗号化/復号化を行う
' 引  数：Boolean: 暗号化ﾌﾗｸﾞ (True:暗号化 False:復号化)
'         String : 入力文字
'         String : 出力文字格納変数
'         Byte   : 鍵値(ｵﾌﾟｼｮﾝ、0～10の範囲で指定、復号化する時は暗号化した時と同じ鍵値が必要)
' 戻り値：Long : 結果  0:成功 n:ｴﾗｰ
' 備  考：結果が成功でも正しく暗号復号の処理ができたという事ではない。
'         この成功は「処理に例外が無かった」事を示すだけである。
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function Crypting(ByVal blnCrypt As Boolean, ByVal strIn As String, ByRef strOut As String, Optional ByVal bytKey As Byte = 1) As Long
    Dim lngRet      As Long
    Dim lngLen      As Long
    Dim lngPos      As Long
    Dim intCompCode As Integer
    Dim intShift    As Integer
    Dim intNewChar  As Integer
    Dim intCharCode As Integer
    Dim strChar     As String
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet& = -1&
    
    If blnCrypt Then
        If 0 < Me.ExistJCode(strIn$) Or 0 < Me.ExistCCode(strIn$) Then
            ' 日本語 or 制御文字 不可
            GoTo ExitFunc
        End If
    End If
    
    If bytKey < 0 Or 10 < bytKey Then
        ' 鍵 範囲不正
        GoTo ExitFunc
    End If
    
    strOut$ = vbNullString$
    
    lngPos& = 1&
    lngLen& = Len(strIn$)
    Do While (lngPos& <= lngLen&)
    
        strChar$ = Mid(strIn$, lngPos&, 1)
        intCharCode% = Asc(strChar$)
        
        If (blnCrypt And ((lngPos& Mod 2) = 0)) Or (Not blnCrypt And ((lngPos& Mod 2) <> 0)) Then
            intShift% = (bytKey * -1)
        Else
            intShift% = bytKey
        End If
    
        If blnCrypt Then
            intNewChar% = (intCharCode% + intShift%)
            intCompCode% = (intNewChar% Xor (10 - bytKey))
        Else
            intNewChar% = (intCharCode% Xor (10 - bytKey))
            intCompCode% = (intNewChar% + intShift%)
        End If
        strOut$ = strOut$ & Chr$(intCompCode%)
        
        lngPos& = lngPos& + 1&
    Loop
    
    lngRet& = 0&
    
ExitFunc:
    On Error GoTo 0
    Crypting& = lngRet&
Exit Function

ErrFunc:
    lngRet& = Err.Number
GoTo ExitFunc
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExistJCode
' 機  能：文字列中の日本語ｺｰﾄﾞの有無を取得
' 引  数：String : 検査対象
' 戻り値：Long : 結果 0:なし n:その位置が最も先頭の制御ｺｰﾄﾞ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExistJCode(ByVal strText As String) As Long
    Dim lngRet  As Long
    Dim lngLp   As Long
    Dim lngChr  As Long
    Dim strChr  As String
    
    lngRet& = 0&
    lngLp& = 1&
    
    Do While lngLp& <= Len(strText$)
    
        strChr$ = Mid(strText$, lngLp&, 1)
        lngChr& = CLng(Asc(strChr$))
        
        If (&H0 <= lngChr& And lngChr& <= &H7F) Then
            ' 制御ｺｰﾄﾞ・半角英数字記号など(半角ｶﾅは含まれない)
        Else
            lngRet& = lngLp&  ' 日本語ｺｰﾄﾞ(半角含む)の位置記憶
            Exit Do
        End If
        
        lngLp& = lngLp& + 1&
    Loop
    
    ExistJCode& = lngRet&
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExistCCode
' 機  能：文字列中の制御ｺｰﾄﾞの有無を取得
' 引  数：String  : 検査対象
' 戻り値：Long : 結果 0:なし n:その位置が最も先頭の制御ｺｰﾄﾞ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExistCCode(ByVal strText As String) As Long
    Dim lngRet  As Long
    Dim lngLp   As Long
    Dim lngChr  As Long
    Dim strChr  As String
    
    lngRet& = 0&
    lngLp& = 1&
    
    Do While lngLp& <= Len(strText$)
    
        strChr$ = Mid(strText$, lngLp&, 1)
        lngChr& = CLng(Asc(strChr$))
        
        If (&H0& <= lngChr& And lngChr& <= &H1F&) Or _
           (&H7F& <= lngChr& And lngChr& <= &HA0&) Or _
           (&HE0& <= lngChr& And lngChr& <= &HFF&) Then
            lngRet& = lngLp&  ' 制御ｺｰﾄﾞの位置記憶
            Exit Do
        End If
        
        lngLp& = lngLp& + 1&
    Loop
    
    ExistCCode& = lngRet&
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：NarrowCase
' 機  能：混在文字列の指定ｺｰﾄﾞ範囲の全角文字を半角文字へ変換する
' 引  数：String : 入力文字
'         Long   : 範囲ｺｰﾄﾞ下限値(正の整数)
'         Long   : 範囲ｺｰﾄﾞ上限値(正の整数)
' 戻り値：String : 変換結果
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function NarrowCase(ByVal TextValue As String, ByVal RangeLo As Long, ByVal RangeHi As Long) As String
    Dim strRet  As String
    Dim lngCode As Long
    Dim lngPos  As Long
    Dim strPos1 As String
    Dim strPos2 As String
    
    strRet$ = vbNullString$
    If RangeLo& < 0& Or RangeHi& < 0& Or RangeHi& < RangeLo& Then
        GoTo FuncExit
    End If
    
    lngPos& = 1&
    Do While (lngPos& <= Len(TextValue$))
        strPos1$ = Mid(TextValue$, lngPos&, 1)
        lngCode& = CLng("&H" & Hex(Asc(strPos1$)))
        If RangeLo& <= lngCode& And lngCode& <= RangeHi& Then
            strPos2$ = StrConv(strPos1$, vbNarrow)
        Else
            strPos2$ = strPos1$
        End If
        strRet$ = strRet$ & strPos2$
        lngPos& = lngPos& + 1&
    Loop
        
FuncExit:
    NarrowCase$ = strRet$
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：StoW
' 機　能：文字列をﾜｰﾄﾞ配列化
' 引　数：String  : 文字列
'         String  : ｱﾗｲﾒﾝﾄﾊﾟﾀｰﾝ文字 '01' '10' '12' '21'
'         Integer : ﾜｰﾄﾞ配列(関数側でRedimします)
'         Long    : ｵﾌﾟｼｮﾝの文字数制限、省略時は入力文字の長さに自動対応
'         Boolean : ｵﾌﾟｼｮﾝの変換ﾓｰﾄﾞ、省略時はFalse(制御ｺｰﾄﾞを除去)
' 戻り値：Long : 0ﾍﾞｰｽの添字数
' 備　考："A" = 1、"Ａ" = 2、"ｱ" = 1、"ア" = 2 の桁数で計数される
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function StoW(ByVal strText As String, ByVal strAlign As String, ByRef intArray() As Integer, Optional ByVal lngLenLimit As Long = 0, Optional ByVal blnCtrlExist As Boolean = False) As Long
    Dim lngRet      As Long
    Dim lngCnt      As Long
    Dim lngLen      As Long
    Dim lngAns      As Long
    Dim lngCPos     As Long
    Dim lngAPos     As Long
    Dim blnDigit    As Boolean
    Dim strWork     As String
    Dim strWord     As String
    Dim bytArray()  As Byte
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet& = 0&
    
    If strAlign$ = "01" Or strAlign$ = "10" Then
        blnDigit = False
    ElseIf strAlign$ = "12" Or strAlign$ = "21" Then
        blnDigit = True
    Else
        lngRet& = 0&
        GoTo ExitFunc
    End If
    
    If blnCtrlExist Then
        strWork$ = strText$
    Else
        strWork$ = Me.RemoveCCode(strText$)
    End If

    lngLen& = Me.LenByte(strText$)
    If 0& < lngLenLimit& Then
        If lngLenLimit& < lngLen& Then
            lngLen& = lngLenLimit&
        End If
    End If
    
    If Not blnDigit Then
        lngCnt& = lngLen&
    Else
        lngCnt& = (lngLen& \ 2) + (lngLen& Mod 2)
    End If
    
    If 0& < lngCnt& Then
    
        Erase intArray
        
        ReDim intArray(0 To (lngCnt& - 1&))
        
        lngAns& = Me.StoB(strText$, bytArray, , blnCtrlExist)
        
        lngCPos& = 0&
        lngAPos& = 0&
        Do While (lngCPos& < lngAns& And lngAPos& < lngCnt&)
            
            If Not blnDigit Then
                If strAlign$ = "01" Then
                    strWord$ = "00" & Right("00" & Trim(Hex(bytArray(lngCPos&))), 2)
                Else
                    strWord$ = Right("00" & Trim(Hex(bytArray(lngCPos&))), 2) & "00"
                End If
                lngCPos& = lngCPos& + 1&
            Else
                If strAlign$ = "12" Then
                    strWord$ = Right("00" & Trim(Hex(bytArray(lngCPos&))), 2)
                    lngCPos& = lngCPos& + 1&
                    If lngCPos& < lngAns& Then
                        strWord$ = strWord$ & Right("00" & Trim(Hex(bytArray(lngCPos&))), 2)
                        lngCPos& = lngCPos& + 1&
                    Else
                        strWord$ = strWord$ & "00"
                    End If
                Else
                    strWord$ = Right("00" & Trim(Hex(bytArray(lngCPos&))), 2)
                    lngCPos& = lngCPos& + 1&
                    If lngCPos& < lngAns& Then
                        strWord$ = Right("00" & Trim(Hex(bytArray(lngCPos&))), 2) & strWord$
                        lngCPos& = lngCPos& + 1&
                    Else
                        strWord$ = "00" & strWord$
                    End If
                End If
            End If
            
            intArray(lngAPos&) = CInt("&H" & strWord$)
            lngAPos& = lngAPos& + 1&
        Loop
    
    End If
    
    lngRet& = lngCnt&
    
ExitFunc:
    On Error GoTo 0
    Erase bytArray
    StoW& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：TokenLeft
' 機  能：高機能型Left
' 引  数：String  : 入力文字
'         String  : 区切り文字 (1文字に限らずｷｰﾜｰﾄﾞでも可)
'         Integer : Caseｵﾌﾟｼｮﾝ 0:なし 1:UCASE 2:LCASE  省略時はCaseなし
' 戻り値：String : 結果文字列
' 備  考：本関数はLeft関数の桁位置指定を区切り文字で可能とした関数である
'         例 : A = TokenLeft("123-456-7890","-") の場合、Aには"123"が代入される
'              B = TokenLeft("123-456-7890","45") の場合、Bには"123-"が代入される
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function TokenLeft(ByVal strSrc As String, _
                          ByVal strDelimiter As String, _
                          Optional ByVal intCase As Integer = 0) As String
    Dim lngPos  As Long
    Dim strRet  As String
    Dim strWork As String
    Dim strKey  As String
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    strRet$ = vbNullString$
    
    If strSrc$ = "" Or strDelimiter$ = vbNullString$ Then
        strRet$ = strSrc$
        GoTo ExitFunc
    End If
    
    Select Case intCase%
        Case 1
            strWork$ = UCase(strSrc$)
            strKey$ = UCase(strDelimiter$)
            
        Case 2
            strWork$ = LCase(strSrc$)
            strKey$ = LCase(strDelimiter$)
        
        Case Else
            strWork$ = strSrc$
            strKey$ = strDelimiter$
    End Select
    
    lngPos& = InStr(1, strWork$, strKey$, vbTextCompare)
    If 0 < lngPos Then
        strRet$ = Left(strSrc$, (lngPos& - 1))
    End If
    
ExitFunc:
    On Error GoTo 0
    TokenLeft$ = strRet$
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：WtoS
' 機　能：ﾜｰﾄﾞ配列による文字列の生成
' 引　数：Integer : ﾜｰﾄﾞ配列
'         String  : ｱﾗｲﾒﾝﾄﾊﾟﾀｰﾝ文字 '01' '10' '12' '21'
'         Long    : ｵﾌﾟｼｮﾝの添字数、省略時は自動
'         Boolean : ｵﾌﾟｼｮﾝの変換ﾓｰﾄﾞ、省略時はFalse(制御ｺｰﾄﾞを除去)
' 戻り値：String : 生成文字列
' 備　考：0x41 = "A"、0x82+0xA0 = "あ" など配列を連続した文字列と見なす
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function WtoS(ByRef intArray() As Integer, ByVal strAlign As String, Optional ByVal lngLenLimit As Long = 0, Optional ByVal blnCtrlExist As Boolean = False) As String
    Dim lngLw       As Long
    Dim lngHi       As Long
    Dim lngBPos     As Long
    Dim lngBLen     As Long
    Dim strWord     As String
    Dim strAns      As String
    Dim strRet      As String
    Dim bytArray()  As Byte
        
    Err.Clear
    On Error GoTo ExitFunc
    
    strRet$ = vbNullString$
    
    If strAlign$ = "01" Or strAlign$ = "10" Or _
       strAlign$ = "12" Or strAlign$ = "21" Then
        ' ﾊﾟﾀｰﾝOK
    Else
        ' ﾊﾟﾀｰﾝNG
        GoTo ExitFunc
    End If
    
    lngLw& = LBound(intArray%)
    If lngLenLimit& = 0& Then
        lngHi& = UBound(intArray%)
    Else
        lngHi& = (lngLw& + lngLenLimit&) - 1&
    End If
    
    lngBLen& = ((lngHi& - lngLw&) + 1&)
    If strAlign$ = "12" Or strAlign$ = "21" Then
        If &H3FFFFFFF < lngBLen& Then
            ' ｵｰﾊﾞｰｻｲｽﾞ(理論値超え)
            GoTo ExitFunc
        End If
        lngBLen& = lngBLen& * 2&
    End If
    
    ReDim bytArray(0 To (lngBLen& - 1&))
    
    lngBPos& = 0&
    Do While (lngLw& <= lngHi& And lngBPos& < lngBLen&)
    
        strWord$ = Right("0000" & Trim(Hex(intArray(lngLw&))), 4)
        Do While (strWord$ <> vbNullString$)
            If strAlign$ = "01" Then
                bytArray(lngBPos&) = CByte("&H" & Mid(strWord$, 3, 2))
                strWord$ = vbNullString$
                
            ElseIf strAlign$ = "10" Then
                bytArray(lngBPos&) = CByte("&H" & Mid(strWord$, 1, 2))
                strWord$ = vbNullString$
        
            ElseIf strAlign$ = "12" Then
                bytArray(lngBPos&) = CByte("&H" & Mid(strWord$, 1, 2))
                strWord$ = Mid(strWord$, 3)
                
            Else
                If 2 < Len(strWord$) Then
                    bytArray(lngBPos&) = CByte("&H" & Mid(strWord$, 3, 2))
                    strWord$ = Mid(strWord$, 1, 2)
                Else
                    bytArray(lngBPos&) = CByte("&H" & Mid(strWord$, 1, 2))
                    strWord$ = vbNullString$
                End If
            End If
            
            lngBPos& = lngBPos& + 1&
        Loop
                
        lngLw& = lngLw& + 1&
    Loop
    
    strAns$ = Me.BtoS(bytArray, , blnCtrlExist)
    If strAns$ = vbNullString$ Then
        GoTo ExitFunc
    End If
    
    strRet$ = strAns$
    
ExitFunc:
    On Error GoTo 0
    Erase bytArray
    WtoS$ = strRet$
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：WideCase
' 機  能：混在文字列の指定ｺｰﾄﾞ範囲の半角文字を全角文字へ変換する
' 引  数：String : 入力文字
'         Long   : 範囲ｺｰﾄﾞ下限値(正の整数)
'         Long   : 範囲ｺｰﾄﾞ上限値(正の整数)
' 戻り値：String : 変換結果
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function WideCase(ByVal TextValue As String, ByVal RangeLo As Long, ByVal RangeHi As Long) As String
    Dim strRet  As String
    Dim lngCode As Long
    Dim lngPos  As Long
    Dim strPos1 As String
    Dim strPos2 As String
    
    strRet$ = vbNullString$
    If RangeLo& < 0 Or RangeHi& < 0 Or RangeHi& < RangeLo& Then
        GoTo FuncExit
    End If
    
    lngPos& = 1&
    Do While (lngPos& <= Len(TextValue$))
        strPos1$ = Mid(TextValue$, lngPos&, 1)
        lngCode& = CLng("&H" & Hex(Asc(strPos1$)))
        If RangeLo& <= lngCode& And lngCode& <= RangeHi& Then
            strPos2$ = StrConv(strPos1$, vbWide)
        Else
            strPos2$ = strPos1$
        End If
        strRet$ = strRet$ & strPos2$
        lngPos& = lngPos& + 1&
    Loop
        
FuncExit:
    WideCase$ = strRet$
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：KeyInStr
' 機  能：譲渡された文字列を括り文字を考慮して指定ｷｰの位置を探す
' 引  数：Long   : 開始位置
'         String : 対象文字列
'         String : ｷｰ文字
'         String : 左辺格納変数
'         String : 右辺格納変数
'         String : 括り文字その１ ｵﾌﾟｼｮﾝ
'         String : 括り文字その２ ｵﾌﾟｼｮﾝ
' 戻り値：なし
' 備  考：括り文字で囲まれた範囲内のｷｰ文字はｷｰとして扱わない
'         本関数はStringListを使うまでもなく、単純な分解を必要とする場合に使う
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function KeyInStr(ByVal lngPos As Long, ByVal strSrc As String, ByVal strKey As String, _
                         Optional ByVal strDC1 As String = """", _
                         Optional ByVal strDC2 As String = "'") As Long
    Dim RMode   As Integer
    Dim lngRet  As Long
    Dim lngLen  As Long
    Dim strChr  As String
    
    RMode% = 0
    lngRet& = 0&
    lngLen& = Len(strSrc$)
    
    Do While lngPos& <= lngLen&
    
        strChr$ = Mid(strSrc$, lngPos&, 1)
        
        If RMode% = 0 Then
            If strDC1$ <> vbNullString$ And strChr$ = strDC1$ Then
                RMode% = 1
            ElseIf strDC2$ <> vbNullString$ And strChr$ = strDC2$ Then
                RMode% = 2
            ElseIf strChr$ = strKey$ Then
                lngRet& = lngPos&
                Exit Do
            End If
            
        ElseIf RMode% = 1 And strChr$ = strDC1$ Then
            RMode = 0
        
        ElseIf RMode% = 2 And strChr$ = strDC2$ Then
            RMode% = 0
        
        End If
        
        lngPos& = lngPos& + 1&
    Loop
    
    KeyInStr& = lngRet&
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：KeySplit
' 機  能：譲渡された文字列を括り文字を考慮して指定ｷｰ文字で左辺と右辺に分離
' 引  数：String : 対象文字列
'         String : ｷｰ文字
'         String : 左辺格納変数
'         String : 右辺格納変数
'         String : 括り文字その１ ｵﾌﾟｼｮﾝ
'         String : 括り文字その２ ｵﾌﾟｼｮﾝ
' 戻り値：なし
' 備  考：括り文字で囲まれた範囲内のｷｰ文字はｷｰとして扱わない
'         本関数はStringListを使うまでもなく、単純な分解を必要とする場合に使う
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub KeySplit(ByVal strSrc As String, ByVal strKey As String, ByRef strLStr As String, ByRef strRStr As String, _
                    Optional ByVal strDC1 As String = """", _
                    Optional ByVal strDC2 As String = "'")
    Dim lngIn   As Long
    
    lngIn& = KeyInStr(1, strSrc$, strKey$, strDC1$, strDC2$)
    
    If lngIn& = 0& Then
        ' 指定ｷｰは見つからない
        strLStr$ = strSrc$
        strRStr$ = vbNullString$
    Else
        strLStr$ = Left(strSrc$, (lngIn& - 1&))
        strRStr$ = Mid(strSrc$, (lngIn& + 1&))
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SuperLeft
' 機  能：高機能型Left
' 引  数：String  : 入力文字
'         Long    : 文字数
'         Boolean : 入力文字が文字数より短い場合に空白を追加するｵﾌﾟｼｮﾝﾌﾗｸﾞ(既定はOFF)
'         Boolean : 入力文字が文字数より長い場合に右方を削除するｵﾌﾟｼｮﾝﾌﾗｸﾞ(既定はON)
' 戻り値：String : 結果文字列
' 備  考：本関数はLeft関数と上位互換の高機能版である
'         既定の引数ではLeft関数と同じ結果となる(但し負の長さを指定してもｴﾗｰ扱いにしない)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SuperLeft(ByVal strSrc As String, ByVal lngLen As Long, _
                          Optional ByVal blnShortAdd As Boolean = False, _
                          Optional ByVal blnLongCut As Boolean = True) As String
    Dim strRet  As String
    Dim lngVal  As Long
    
    If lngLen& < 0& Then
        strRet$ = vbNullString$
        GoTo ExitFunc
    End If
    
    lngVal& = Len(strSrc$)
    
    If lngVal& < lngLen& And blnShortAdd Then
        strRet$ = Left(strSrc$ & Space(lngLen&), lngLen&)
    
    ElseIf lngLen& < lngVal& And blnLongCut Then
        strRet$ = Left(strSrc$, lngLen&)
    
    Else
        strRet$ = strSrc$
    End If
    
ExitFunc:
    SuperLeft$ = strRet$
End Function
