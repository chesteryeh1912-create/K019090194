Attribute VB_Name = "StringCommonModule"
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           StringCommonModule    StringCommon.bas
'
'           文字列操作に関する標準関数Module
'
'
'                               First Revision  Hideharu Tozawa  1999/09/18
'                               13th  Revision  Hideharu Tozawa  2002/08/19
'
' =============================================================================
Option Explicit

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 機能              ：実数文字列表現か否かチェック
' 譲渡パラメータ    ：[I] Keyascii as integer ｱｽｷｰｺｰﾄﾞ
'                     [I] CheckText as String 現在ﾃｷｽﾄｺﾝﾄﾛｰﾙに入力されている文字
' 戻り値 ： True    小数点文字列正常
'           False
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function FloatCheck(P_KeyAscii As Integer, P_CheckText As String) As Boolean
    '
    FloatCheck = True
    '
    ' 押されたｷｰが0ｷｰから9ｷｰまたはﾋﾟﾘｵﾄﾞかﾊﾞｯｸｽﾍﾟｰｽ以外の時
    If P_KeyAscii% < vbKey0 Or P_KeyAscii% > vbKey9 Then
        If P_KeyAscii% <> Asc(".") And P_KeyAscii% <> vbKeyBack Then
            FloatCheck = False
        End If
    End If
    '
    If P_KeyAscii% = AscB(".") Then             ' 押されたｷｰがﾋﾟﾘｵﾄﾞの時
        If InStr(1, P_CheckText$, ".") > 0 Then ' すでに入力されている文字にﾋﾟﾘｵﾄﾞがないかﾁｪｯｸ
            FloatCheck = False
        End If
    End If
    '
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'
'       手続      : ConvertDelimit
'
'       機能      : 指定のデリミタ記号で 区切られた 文字列を 配列に入れ直す。
'
'       引数      : strCSV      変換する文字列
'                   lngDel      デリミタ記号のキャラクタコード
'                   strIndex    配列
'
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ConvertDelimit(ByVal strCSV As String, ByVal lngDel As Long, _
    ByRef strIndex() As String)
    '
    Dim intL1       As Integer
    Dim intCount    As Integer
    Dim intLength   As Integer
    Dim strS1       As String
    Dim strS2       As String
    Dim strS3       As String
    ReDim strIndex(1 To 1) As String
    '
    intCount% = 0
    intLength% = Len(strCSV$)
    strIndex$(1) = vbNullString$
    strS1$ = Chr$(lngDel&)
    strS3$ = vbNullString$
    ' 分解
    For intL1% = 1 To intLength%
        strS2$ = Mid$(strCSV$, intL1%, 1)
        If strS2$ = strS1$ Then
            intCount% = intCount% + 1
            ReDim Preserve strIndex(1 To intCount%) As String
            strIndex$(intCount%) = strS3$
            strS3$ = vbNullString$
        Else
            strS3$ = strS3$ & strS2$
        End If
    Next intL1%
    ' デリミタの後の最終データ付加
    If Len(strS3$) > 0 Or Right$(strCSV$, 1) = strS1$ Then
        intCount% = intCount% + 1
        ReDim Preserve strIndex(1 To intCount%) As String
        strIndex$(intCount%) = strS3$
    End If
    '
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'
'       手続      : ConvertCSVtoIndex
'
'       機能      : CSV形式を,配列に変換する。
'
'       引数      : strCSV      変換するCSV文字列
'                   strIndex    変換された配列
'
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ConvertCSVtoIndex(ByVal strCSV As String, ByRef strIndex() As String)
    '
    Dim lngL1       As Long
    Dim lngCount    As Long
    Dim lngLength   As Long
    Dim strS2       As String
    Dim strS3       As String
    ReDim strIndex(1 To 1) As String
    '
    lngCount& = 0&
    lngLength& = Len(strCSV$)
    strIndex$(1) = vbNullString$
    strS3$ = vbNullString$
    
    ' 必要の無い文字を省きながら分解
    For lngL1& = 1 To lngLength&
        strS2$ = Mid$(strCSV$, lngL1&, 1)
        If strS2$ = "," Then
            lngCount& = lngCount& + 1&
            ReDim Preserve strIndex(1 To lngCount&) As String
            strIndex$(lngCount&) = strS3$
            strS3$ = ""
        Else
            If strS2$ <> """" _
            And strS2$ <> Chr$(&HD) _
            And strS2$ <> Chr$(&HA) Then
                ' " もしくは CR LF 以外
                strS3$ = strS3$ & strS2$
            End If
        End If
    Next lngL1&
    ' ","の後の最終データ付加
    If Len(strS3$) > 0 Or strS2$ = "," Then
        lngCount& = lngCount& + 1
        ReDim Preserve strIndex(1 To lngCount&) As String
        strIndex$(lngCount&) = strS3$
    End If
    '
End Sub

'文字列を指定された文字列で切り分け、配列に格納します。
'※内部で、vbGetTokenを呼び出しています。
Public Function vbSepString(ByVal strSrc As String, ByVal strSep As String, strRetAry() As String) As Integer
    Dim intCount    As Integer
    Dim strRet      As String

    intCount% = 0
    strRet$ = vbGetToken(strSrc$, strSep$)
    If Len(strRet$) > 0 Then ReDim strRetAry(1 To 1) As String

    While (Len(strRet$) > 0)
        intCount% = intCount% + 1
        ReDim Preserve strRetAry(1 To intCount%)
        strRetAry$(intCount%) = strRet$
        strRet$ = vbGetToken("", strSep$)
    Wend

    vbSepString = intCount%

End Function

'=======================================================================
'汎用：トークン（特定の区切りで区切られた文字列の一部)の切り出し
'機能：
'   strSrcで指定された文字列から最初にstrSepCharで示される文字列までを
'   切り出した文字列（トークン）を返します。
'   strSrcが""以外の時、トークンを切り出す対象の文字列を指定します。
'   strSrcが""の時、前回トークンを切り出した続きから切り出します。
'   strSepCharが""の時、ソース文字列を最後まで出力します。
'   全て出力するとその後は""を返します
'
'例：
'   strSrc = "a,b,c,d:e,f:g"
'   strRet = vbGetToken(strSrc,",")     'strRetは"a"を返します
'   strRet = vbGetToken("",",")         'strRetは"b"を返します
'   strRet = vbGetToken("", ":")        'strRetは"c,d"を返します
'   strRet = vbGetToken("", "")         'strRetは"e,f:g"を返します
'引数：
'   strSrc      ソース文字列
'   strSepChar  区切り文字列
'戻り値：
'   トークン
'=======================================================================
Public Function vbGetToken(ByVal strSrc As String, Optional ByVal strSepChar As String = "") As String

    On Error GoTo Err_vbGetToken

    Dim intFoundPos     As Integer
    Static strBuf       As String
    Dim strRet          As String

    If Len(strSrc$) > 0 Then
        strBuf$ = strSrc$
    End If

    If Len(strSepChar$) = 0 Then
        strRet$ = strBuf$
        strBuf$ = ""
    Else
        intFoundPos% = InStr(1, strBuf$, strSepChar$)
        If intFoundPos% = 0 Then
            strRet$ = strBuf$
            strBuf$ = ""
        Else
            strRet$ = Left$(strBuf$, intFoundPos% - 1)
            strBuf$ = Mid$(strBuf$, intFoundPos% + Len(strSepChar))
        End If
    End If

Err_Ret:
    vbGetToken = strRet$
    Exit Function

Err_vbGetToken:
    strRet$ = vbNullString$
    Resume Err_Ret

End Function

'パスワードを符号化します。
'符号化の規則
'Step1  乱数により、基数Qを求めます。
'Step2  パスワード文字列をバイト単位で扱えるようにする。byteSrc(0...)
'Step3  byteTemp(0) = byteSrc(0) xor Q
'       Q = byteSrc(0)
'       Step3をすべてのバイトに対して処理します。
'Step4  表示可能文字列への符号化
'       =       ->      $-
'       >       ->      $>
'       <       ->      $<
'       #       ->      $%
'       ,       ->      $.
'       ' '     ->      $@
'       $       ->      $$
'       "       ->      $'
'       n<32    ->      < + (n+32) 再帰処理をします。
'       n>126   ->      > + (n-94) 再帰処理をします。
'       n=any   ->      そのまま
Public Function vbEncodePassword(ByVal strSrc As String) As String
    Dim intLb       As Integer
    Dim intUb       As Integer
    Dim intLp       As Integer
    Dim byteW       As Byte
    Dim byteQ       As Byte
    Dim strTemp     As String
    Dim byteStr()   As Byte

    Randomize Timer

    '空っぽでは処理できない
    If strSrc$ = vbNullString$ Then Exit Function

    byteStr() = StrConv(strSrc$, vbFromUnicode)
    intLb% = LBound(byteStr)
    intUb% = UBound(byteStr)

    'ベース値を求める
    byteQ = (Rnd() * 96) + &H20
    strTemp$ = MaskChar(byteQ)
    For intLp% = intLb% To intUb%
        byteW = byteStr(intLp%) Xor byteQ
        strTemp$ = strTemp$ & MaskChar(byteW)
        byteQ = byteW
    Next intLp%
    vbEncodePassword = strTemp$

End Function

'符号化の規則
'Step1  乱数により、基数Qを求めます。
'Step2  パスワード文字列をバイト単位で扱えるようにする。byteSrc(0...)
'Step3  byteTemp(0) = byteSrc(0) xor Q
'       Q = byteSrc(0)
'       Step3をすべてのバイトに対して処理します。
'Step4  表示可能文字列への符号化
'       =       ->      $-
'       >       ->      $>
'       <       ->      $<
'       #       ->      $%
'       ,       ->      $.
'       ' '     ->      $@
'       $       ->      $$
'       "       ->      $'
'       n<32    ->      < + (n+32) 再帰処理をします。
'       n>126   ->      > + (n-94) 再帰処理をします。
'       n=any   ->      そのまま
Private Function MaskChar(ByVal byteSrc As Byte) As String
    Dim strTemp     As String

    Select Case byteSrc
        Case Is < &H20      ' =< &h20を < +&h20して処理
            strTemp$ = strTemp$ & Chr$(60) & MaskChar(byteSrc + &H20)
        Case 32     ' ' 'を $@に
            strTemp$ = strTemp$ & Chr$(36) & Chr$(64)
        Case 34     ' '"'を $'に
            strTemp$ = strTemp$ & Chr$(36) & Chr$(39)
        Case 35    '  # を  $%に
            strTemp$ = strTemp$ & Chr$(36) & Chr$(37)
        Case 36    '  $ を  $$に
            strTemp$ = strTemp$ & Chr$(36) & Chr$(36)
        Case 44    '  , を  $.に
            strTemp$ = strTemp$ & Chr$(36) & Chr$(46)
        Case 60     ' < を  $<に
            strTemp$ = strTemp$ & Chr$(36) & Chr$(60)
        Case 61     ' = を  $-に
            strTemp$ = strTemp$ & Chr$(36) & Chr$(45)
        Case 62     ' > を  $>に
            strTemp$ = strTemp$ & Chr$(36) & Chr$(62)
        Case Is > 126
            strTemp$ = strTemp$ & Chr$(62) & MaskChar(byteSrc - 94)
        Case Else
            strTemp$ = strTemp$ & Chr$(byteSrc)
    End Select

    MaskChar = strTemp$

End Function

'符号化パスワードをもとに戻します。
'符号化の規則
'Step1  乱数により、基数Qを求めます。
'Step2  パスワード文字列をバイト単位で扱えるようにする。byteSrc(0...)
'Step3  byteTemp(0) = byteSrc(0) xor Q
'       Q = byteSrc(0)
'       Step3をすべてのバイトに対して処理します。
'Step4  表示可能文字列への符号化
'       =       ->      $-
'       >       ->      $>
'       <       ->      $<
'       #       ->      $%
'       ,       ->      $.
'       "       ->      $'
'       $       ->      $$
'       n<32    ->      < + (n+32) 再帰処理をします。
'       n>126   ->      > + (n-94) 再帰処理をします。
'       n=any   ->      そのまま
Public Function vbDecodePassword(ByVal strSrc As String) As String
    Dim bytePrevChar    As Integer
    Dim intLb           As Integer
    Dim intUb           As Integer
    Dim intLp           As Integer
    Dim intPos          As Integer
    Dim byteW           As Byte
    Dim byteQ           As Byte
    Dim byteStr()       As Byte
    Dim byteTemp()      As Byte
    Dim strTemp         As String

    Randomize Timer

    '空っぽでは処理できない
    If strSrc$ = vbNullString$ Then Exit Function

    byteStr() = StrConv(strSrc$, vbFromUnicode)
    intLb% = LBound(byteStr)
    intUb% = UBound(byteStr)

    ReDim byteTemp(intLb% To intUb%)

    'とりあえず元に戻す。

    intPos% = intLb%
    intLp% = intLb%

    bytePrevChar = -1

    Do
        byteTemp(intPos%) = UnMaskChar(bytePrevChar, intLp%, byteStr())
        bytePrevChar = -1
        intPos% = intPos% + 1
    Loop Until intLp% > intUb%


    intUb% = intPos% - 1

    'ベース値を求める
    byteQ = byteTemp(intLb%)
    For intLp% = intLb% + 1 To intUb%
        byteW = byteTemp(intLp%) Xor byteQ
        strTemp$ = strTemp$ & ChrB$(byteW)
        byteQ = byteTemp(intLp%)
    Next intLp%

    vbDecodePassword = StrConv(strTemp$, vbUnicode)

End Function

'符号化の規則
'Step1  乱数により、基数Qを求めます。
'Step2  パスワード文字列をバイト単位で扱えるようにする。byteSrc(0...)
'Step3  byteTemp(0) = byteSrc(0) xor Q
'       Q = byteSrc(0)
'       Step3をすべてのバイトに対して処理します。
'Step4  表示可能文字列への符号化
'       =       ->      $-
'       >       ->      $>
'       <       ->      $<
'       #       ->      $%
'       ,       ->      $.
'       "       ->      $'
'       $       ->      $$
'       n<32    ->      < + (n+32) 再帰処理をします。
'       n>126   ->      > + (n-94) 再帰処理をします。
'       n=any   ->      そのまま
Private Function UnMaskChar(ByVal bytePrevChar As Integer, intNow As Integer, byteSrc() As Byte) As Byte
    Dim byteRet     As Integer
    Dim intTemp     As Integer

    Select Case bytePrevChar
        Case -1
            intTemp = intNow
            intNow = intNow + 1
            byteRet = UnMaskChar(byteSrc(intTemp), intNow, byteSrc())
        Case 36     '$'
            Select Case byteSrc(intNow%)
                Case 64     '@'
                    byteRet = 32      ' '
                Case 39     '''
                    byteRet = 34      '"'
                Case 37     '%'
                    byteRet = 35      '#'
                Case 36     '$'
                    byteRet = 36      '$'
                Case 46     '.'
                    byteRet = 44      ','
                Case 60     '<'
                    byteRet = 60      '<'
                Case 45     '-'
                    byteRet = 61      '='
                Case 62     '>'
                    byteRet = 62      '>'
                Case Else
                    'データ異常
            End Select
            intNow% = intNow% + 1
        Case 60     '<'
            If intNow% <= UBound(byteSrc) Then
                intTemp% = intNow%
                intNow% = intNow% + 1
                byteRet = UnMaskChar(byteSrc(intTemp%), intNow%, byteSrc()) - &H20
            Else
                byteRet = UnMaskChar(-1, intNow%, byteSrc()) - &H20
                'データ異常
            End If
        Case 62     '>'
            If intNow% <= UBound(byteSrc) Then
                intTemp% = intNow%
                intNow% = intNow% + 1
                byteRet = UnMaskChar(byteSrc(intTemp%), intNow%, byteSrc()) + 94
            Else
                'データ異常
            End If
        Case Else
            byteRet = bytePrevChar
    End Select

    UnMaskChar = byteRet

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： NullConvert
' 機能：   NULL文字をスペースに変換する関数
'
' 説明：   文字列に含まれる NULL文字をスペースに変換する
'          また、Lengthで指定した長さに文字列も丸め込む。
'          引数で渡した文字列より Lengthの値が多い時、
'          ｽﾍﾟｰｽで埋められる。( 左詰めで処理 ）
'   [引数]
'       strString : 変換する文字列
'       intLength : 変換する文字列の長さ
'   [戻り値]
'       変換後文字列
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function NullConvert(strString As String, intLength As Integer) As String
    '
    ' Null(&H00) ==> Space$(&H20) に変換する
    Dim intCol          As Integer
    Dim strBuff         As String
    Dim strConvBuff     As String
    '
    strBuff$ = Left$(strString$ & Space$(intLength%), intLength%)
    strConvBuff$ = vbNullString$
    For intCol% = 1 To intLength%
        If Mid$(strBuff$, intCol%, 1) = Chr$(&H0) Then
            strConvBuff$ = strConvBuff$ & Chr$(&H20)
        Else
            strConvBuff$ = strConvBuff$ & Mid$(strBuff$, intCol%, 1)
        End If
    Next intCol%
    '
    NullConvert$ = strConvBuff$
    '
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： NullClear
' 機能：   NULL文字を除去する関数
'
' 説明：   文字列に含まれる NULL文字を除去する
'
'   [引数]
'       strString : 除去する文字列
'
'   [戻り値]
'       除去後文字列
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function NullClear(ByVal strString As String) As String
    '
    ' Null(&H00) ==> Nothing
    Dim lngCol      As Long
    Dim lngLen      As Long
    Dim strConvBuff As String
    Dim strWork     As String
    '
    strConvBuff$ = vbNullString$
    lngLen& = Len(strString$)
    For lngCol& = 1 To lngLen&
        strWork$ = Mid$(strString, lngCol&, 1)
        If strWork$ <> Chr$(&H0) Then
            strConvBuff$ = strConvBuff$ & strWork$
        End If
    Next lngCol&
    '
    NullClear$ = strConvBuff$
    '
End Function

'=======================================================================
'汎用：strInがNullの時strDefaultで置き換える。その他はそのまま出力
'引数：
'   strIn      ソース文字列
'   strDefault Nullの時に置き換える文字列
'戻り値：
'   strIn = Null        strDefault
'   strIn <> Null       strIn
'=======================================================================
Public Function NullPatchString(ByVal strIn As Variant, Optional ByVal strDefault As String = "") As String
    Dim strRet      As String

    If IsNull(strIn) Then
        strRet$ = strDefault$
    Else
        strRet$ = strIn
    End If

    NullPatchString = strRet$

End Function

'=======================================================================
'汎用：intInがNullの時intDefaultで置き換える。その他はそのまま出力
'引数：
'   intIn      ソース整数
'   intDefault Nullの時に置き換える整数
'戻り値：
'   intIn = Null        intDefault
'   intIn <> Null       intIn
'=======================================================================
Public Function NullPatchInteger(ByVal intIn As Variant, Optional ByVal intDefault As Integer = 0) As Integer
    Dim intRet      As Integer

    If IsNull(intIn) Then
        intRet% = intDefault%
    Else
        intRet% = intIn
    End If
    NullPatchInteger = intRet%

End Function

'=======================================================================
'汎用：lngInがNullの時lngDefaultで置き換える。その他はそのまま出力
'引数：
'   lngIn      ソース長整数
'   lngDefault Nullの時に置き換える長整数
'戻り値：
'   lngIn = Null        lngDefault
'   lngIn <> Null       lngIn
'=======================================================================
Public Function NullPatchLong(ByVal lngIn As Variant, Optional ByVal lngDefault As Long = 0) As Long
    Dim lngRet     As Long

    If IsNull(lngIn) Then
        lngRet& = lngDefault&
    Else
        lngRet& = lngIn
    End If
    NullPatchLong& = lngRet&

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： ConvertKeyBuff
' 機能：   ﾊﾞｯﾌｧｰ内文字列をﾊﾟﾗﾒｰﾀに基き変換する
' 説明：
'   [引数]
'       strKeyBuff : 変換する文字列
'       eFlag = CheckKeyDEC    : 0 ～ 9
'             = CheckKeyHEX    : 0 ～ F  (a ～ f は A ～ F に変換する)
'             = CheckKeyOther  : 機能ｷｬﾗｸﾀ 以外
'             = CheckKeyALL    : 全部
'   [戻り値]
'       変換後文字列
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ConvertKeyBuff(ByVal strKeyBuff As String, eFlag As eCheckKeyParam) As String
    Dim intCount    As Integer
    Dim intResult   As Integer
    Dim intLength   As Integer
    Dim strBuff     As String
    '
    strBuff$ = vbNullString$
    intLength% = Len(strKeyBuff$)
    For intCount% = 1 To intLength%
        intResult% = Asc(Mid$(strKeyBuff$, intCount%, 1))
        intResult% = CheckKeyCode%(intResult%, eFlag)
        If intResult% <> 0 Then
            strBuff$ = strBuff$ & Chr$(intResult%)
        End If
    Next intCount%

    ConvertKeyBuff$ = strBuff$

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： CheckKeyCode
' 機能：   ｷｰｺｰﾄﾞ（ｷｬﾗｸﾀ）をﾊﾟﾗﾒｰﾀに基き変換する
' 説明：
'   [引数]
'       intKeyCode : 変換する文字
'       eFlag = CheckKeyDEC    : 0 ～ 9
'             = CheckKeyHEX    : 0 ～ F  (a ～ f は A ～ F に変換する)
'             = CheckKeyOther  : 機能ｷｬﾗｸﾀ 以外
'             = CheckKeyALL    : 全部
'   [戻り値]
'       変換後キーｺｰﾄﾞ（ｷｬﾗｸﾀｺｰﾄﾞ）
'       0 の場合 異常
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CheckKeyCode(ByVal intKeyCode As Integer, eFlag As eCheckKeyParam) As Integer
    Dim intResult As Integer
    '
    intResult% = 0
    Select Case eFlag
        Case CheckKeyDEC    ' 0 ～ 9
            If intKeyCode% >= &H30 And intKeyCode% <= &H39 Then
                intResult% = intKeyCode%
            End If
        Case CheckKeyHEX    ' 0 ～ F  (a ～ f は A ～ F に変換する)
            If (intKeyCode% >= &H30 And intKeyCode% <= &H39) _
                Or (intKeyCode% >= &H41 And intKeyCode% <= &H46) Then
                ' 0 ～ F までのｷｬﾗｸﾀ
                intResult% = intKeyCode%
            ElseIf intKeyCode% >= &H61 And intKeyCode% <= &H66 Then
                ' a ～ f までのｷｬﾗｸﾀ を A ～ F へ変換
                intResult% = intKeyCode% - &H20
            End If
        Case CheckKeyOther  ' 機能ｷｬﾗｸﾀ 以外
            If intKeyCode% = vbKeyBack Or (intKeyCode% >= &H20 And intKeyCode% <= &H7E) Then
                intResult% = intKeyCode%
            End If
        Case CheckKeyALL    ' 全部
            intResult% = intKeyCode%
    End Select
    '
    CheckKeyCode% = intResult%
    '
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： ChrLageChange
' 機能： この関数は、引き渡された文字列を大文字に変換する
' 説明：
'   [引数]
'       strString : 変換する文字
'   [戻り値]
'       大文字に変換された文字列
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ChrLageChange(ByVal strString As String) As String
    ' なぜか？ 理由は知らないが、
    ' 昔の仕様で関数が用意されていたので対応した。
    ChrLageChange$ = StrConv(strString$, vbUpperCase)
    '
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： ChrSmallChange
' 機能： この関数は、引き渡された文字列を小文字に変換する
' 説明：
'   [引数]
'       strString : 変換する文字
'   [戻り値]
'       小文字に変換された文字列
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ChrSmallChange(strString As String) As String
    ' なぜか？ 理由は知らないが、
    ' 昔の仕様で関数が用意されていたので対応した。
    ChrSmallChange$ = StrConv(strString$, vbLowerCase)
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： LengthLen
' 機能：   全角半角混じった文字列を、半角文字1byte,全角文字2byteとして
'          byte数を取得する。
' 説明：
'   [引数]
'       strData   : Length byteを取得する文字列
'   [戻り値]
'       指定された文字のbyte数
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LengthLen(strData As String) As Long
    Dim lngCount    As Long
    Dim lngLen      As Long
    Dim lngLenByte  As Long
    Dim lngLenChar  As Long
    Dim strBuff     As String
    Dim bytChar()   As Byte

    lngLenByte& = 0&
    lngLen& = Len(strData$)
    For lngCount& = 1& To lngLen&
        strBuff$ = Mid$(strData$, lngCount&, 1)         ' 一文字取出す
        bytChar = StrConv(strBuff$, vbFromUnicode)      ' ﾊﾞｲﾄ型に変換
        ' 配列数を見る 添字が０からなので＋１する
        lngLenChar& = UBound(bytChar) + 1&
        lngLenByte& = lngLenByte& + lngLenChar&
    Next lngCount&

    LengthLen& = lngLenByte&

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： LengthLeft
' 機能：   全角半角混じった文字列で正常に、LeftB$する
' 説明：   (指定文字数不足分はSpaceを足す。)
'   [引数]
'       strData   : LeftB＄する文字列
'       intLength : 桁数
'   [戻り値]
'       指定された文字数
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LengthLeft(strData As String, intLength As Integer) As String
    Dim intCount    As Integer
    Dim intLen      As Integer
    Dim intLenByte  As Integer
    Dim intLenChar  As Integer
    Dim strResult   As String
    Dim strBuff     As String
    Dim bytChar()   As Byte
    '
    intLenByte% = 0
    strResult$ = vbNullString$
    intLen% = Len(strData$)
    For intCount% = 1 To intLen%
        strBuff$ = Mid$(strData$, intCount%, 1)         ' 一文字取出す
        bytChar = StrConv(strBuff$, vbFromUnicode)      ' ﾊﾞｲﾄ型に変換

        ' 配列数を見る 添字が０からなので＋１する
        intLenChar = UBound(bytChar) + 1
        If intLenByte% + intLenChar% <= intLength% Then ' ﾊﾞｲﾄ数分ﾁｪｯｸする
            intLenByte% = intLenByte% + intLenChar%
            strResult$ = strResult$ & strBuff$
        Else
            Exit For
        End If
    Next intCount%

    ' 不足分をｽﾍﾟｰｽで埋める。
    strResult$ = strResult$ & Space$(intLength% - intLenByte%)
    LengthLeft$ = strResult$
    '
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： LengthRight
' 機能：   全角半角混じった文字列で正常に、RightB$する
' 説明：   (指定文字数不足分はSpaceを足す。)
'   [引数]
'       strData   : RightB$する文字列
'       intLength : 桁数
'   [戻り値]
'       指定された文字数
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LengthRight(strData As String, intLength As Integer) As String
    Dim intCount    As Integer
    Dim intLen      As Integer
    Dim intLenByte  As Integer
    Dim intLenChar  As Integer
    Dim strResult   As String
    Dim strBuff     As String
    Dim bytChar()   As Byte
    '
    intLenByte% = 0
    strResult$ = vbNullString$
    intLen% = Len(strData$)
    For intCount% = intLen% To 1 Step -1
        strBuff$ = Mid$(strData$, intCount%, 1)         ' 一文字取出す
        bytChar = StrConv(strBuff$, vbFromUnicode)      ' ﾊﾞｲﾄ型に変換

        ' 配列数を見る 添字が０からなので＋１する
        intLenChar% = UBound(bytChar) + 1
        If intLenByte% + intLenChar% <= intLength% Then
            intLenByte% = intLenByte% + intLenChar%
            strResult$ = strBuff$ & strResult$
        Else
            Exit For
        End If
    Next intCount%

    ' 不足分をｽﾍﾟｰｽで埋める。
    strResult$ = Space$(intLength% - intLenByte%) & strResult$
    LengthRight$ = strResult$
    '
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： CheckKeyBuff
' 機能：   ﾊﾞｯﾌｧｰ内文字列をﾊﾟﾗﾒｰﾀに基きﾁｪｯｸする
' 説明：
'   [引数]
'       strKeyBuff : ﾁｪｯｸする文字列
'       eFlag = CheckKeyDEC    : 0 ～ 9
'             = CheckKeyHEX    : 0 ～ F  又は a ～ f
'             = CheckKeyOther  : 機能ｷｬﾗｸﾀ 以外
'             = CheckKeyALL    : 全部
'   [戻り値]
'       0 : 正常
'       1 : 異常
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CheckKeyBuff(ByVal strKeyBuff As String, eFlag As eCheckKeyParam) As Integer
    Dim intCount    As Integer
    Dim intResult   As Integer
    Dim intLength   As Integer
    '
    intLength% = Len(strKeyBuff$)
    For intCount% = 1 To intLength%
        intResult% = Asc(Mid$(strKeyBuff$, intCount%, 1))
        intResult% = CheckKeyCode%(intResult%, eFlag)
        If intResult% = 0 Then
            CheckKeyBuff = 1
            Exit Function
        End If
    Next intCount%

    CheckKeyBuff = 0

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： DegitCheck
' 機能：   引き渡された文字列が数字（１０進）かどうかを調べる
' 説明：
'   [引数]
'       strString : ﾁｪｯｸする文字列
'   [戻り値]
'       1 : 数字の場合
'       0 : 数字以外の文字がある場合
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DegitCheck(ByVal strString As String) As Integer
    Dim intCol      As Integer
    Dim intLength   As Integer
    Dim intResult   As Integer
    Dim strBuff     As String
    '
    intResult% = 1
    intCol% = 1
    strBuff$ = Trim$(strString$)
    intLength% = Len(strBuff$)
    If intLength% Then
        Do
            If InStr(1, "0123456789", Mid$(strBuff$, intCol%, 1)) = 0 Then
                intResult% = 0
                Exit Do
            End If
            intCol% = intCol% + 1
        Loop Until intCol% > intLength%
    Else
        intResult% = 0
    End If

    DegitCheck% = intResult%
    '
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： DegitCheck2
' 機能：   引き渡された文字列が数字（１０進）かどうかを調べる("-"もOK)
' 説明：
'   [引数]
'       strString : ﾁｪｯｸする文字列
'   [戻り値]
'       1 : 数字の場合
'       0 : 数字以外の文字がある場合
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DegitCheck2(ByVal strString As String) As Integer
    Dim intCol      As Integer
    Dim intLength   As Integer
    Dim intResult   As Integer
    Dim strBuff     As String
    '
    intResult% = 1
    intCol% = 1
    strBuff$ = Trim$(strString$)
    intLength% = Len(strBuff$)
    If Left$(strBuff$, 1) = "-" Then
        intCol% = intCol% + 1
    End If
    If intLength% Then
        Do
            If InStr(1, "0123456789", Mid$(strBuff$, intCol%, 1)) = 0 Then
                intResult% = 0
                Exit Do
            End If
            intCol% = intCol% + 1
        Loop Until intCol% > intLength%
    Else
        intResult% = 0
    End If

    DegitCheck2% = intResult%
    '
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： AnaologCheck
' 機能：   引き渡された文字列が数字（１０進(小数点込み)）かどうかを調べる
' 説明：
'   [引数]
'       strString : ﾁｪｯｸする文字列
'   [戻り値]
'       1 : 数字の場合
'       0 : 数字以外の文字がある場合
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function AnalogCheck( _
    ByVal strString As String, _
    Optional ByVal blnFrontCheck As Boolean = True) As Integer

    Dim blnFroat    As Boolean
    Dim intCol      As Integer
    Dim intLength   As Integer
    Dim intResult   As Integer
    Dim strChar     As String
    Dim strBuff     As String

    intResult% = 1
    intCol% = 1
    blnFroat = False
    strBuff$ = Trim$(strString$)
    intLength% = Len(strBuff$)
    If intLength% Then
        Do
            strChar$ = Mid$(strBuff$, intCol%, 1)
            If InStr(1, "0123456789", strChar$) = 0 Then
                If (strChar$ <> ".") _
                Or ((intCol% = 1) And blnFrontCheck) _
                Or blnFroat Then
                    intResult% = 0
                    Exit Do
                Else
                   blnFroat = True
                End If
            End If
            intCol% = intCol% + 1
        Loop Until intCol% > intLength%
    Else
        intResult% = 0
    End If

    AnalogCheck% = intResult%

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： HexCheck
' 機能：   引き渡された文字列が数字（１６進）かどうかを調べる
' 説明：
'   [引数]
'       strString : ﾁｪｯｸする文字列
'   [戻り値]
'       1 : 数字の場合
'       0 : 数字以外の文字がある場合
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function HexCheck(strString As String) As Integer
    Dim intResult   As Integer
    Dim lngCol      As Long
    Dim lngLength   As Long
    Dim strBuff     As String
    '
    intResult% = 1
    lngCol& = 1&
    strBuff$ = Trim$(strString$)
    lngLength& = Len(strBuff$)
    If lngLength& Then
        Do
            If InStr(1, "0123456789ABCDEFabcdef", Mid$(strBuff$, lngCol&, 1)) = 0 Then
                intResult% = 0
                Exit Do
            End If
            lngCol& = lngCol& + 1&
        Loop Until lngCol& > lngLength&
    Else
        intResult% = 0
    End If
    '
    HexCheck% = intResult%

End Function

'vbTrim
'Space/Tab/CR/LFを文字列の両端から取り除きます。
Public Function vbTrim(ByVal strSrc As String) As String
    Dim strWk       As String

    strWk$ = vbLTrim$(strSrc$)
    strWk$ = vbRTrim$(strWk$)

    vbTrim$ = strWk$

End Function

'vbTrim
'Space/Tab/CR/LFを文字列の左端から取り除きます。
Public Function vbLTrim(ByVal strSrc As String) As String
    Dim lngLp       As Long
    Dim lngSrcLen   As Long
    Dim strWk       As String
    Dim strChar     As String

    lngSrcLen& = Len(strSrc$)

    '左側処理
    strWk$ = strSrc$
    For lngLp& = 1& To lngSrcLen&
        strChar$ = Mid$(strSrc$, lngLp&, 1&)
        Select Case strChar$
        Case " ", vbTab, vbCr, vbLf
            If Len(strWk$) > 0 Then
                strWk$ = Mid$(strSrc$, lngLp& + 1&)
            Else
                Exit For
            End If
        Case Else
            Exit For
        End Select
    Next lngLp&

    vbLTrim$ = strWk$

End Function

'vbTrim
'Space/Tab/CR/LFを文字列の右端から取り除きます。
Public Function vbRTrim(ByVal strSrc As String) As String
    Dim lngLp       As Long
    Dim lngSrcLen   As Long
    Dim strWk       As String

    lngSrcLen& = Len(strSrc$)

    '右側処理
    strWk$ = strSrc$
    For lngLp& = lngSrcLen& To 1& Step -1&
        Select Case Mid$(strSrc$, lngLp&, 1&)
        Case " ", vbTab, vbCr, vbLf
            If Len(strWk$) > 0 Then
                strWk$ = Left$(strSrc$, (lngLp& - 1&))
            Else
                Exit For
            End If
        Case Else
            Exit For
        End Select
    Next lngLp&

    vbRTrim$ = strWk$

End Function

' 文字列が時間かを判定する
Public Function vbIsTime( _
    ByVal strTime As String, _
    Optional ByVal strStop As String = ":") As Boolean

    Dim blnResult   As Boolean
    Dim intWork     As Integer
    Dim strWork     As String

    blnResult _
        = (strTime$ Like ("##" & strStop$ & "##" & strStop$ & "##")) _
        And (Len(strStop$) = 1&)

    If blnResult Then
        ' 時間のチェック

        strWork$ = Trim$(Mid$(strTime$, 1, 2))
        If DegitCheck%(strWork$) = 1 Then
            intWork% = CInt("0" & strWork$)
            If intWork% < 0 Or intWork% > 23 Then
                blnResult = False
            End If
        Else
            blnResult = False
        End If
    End If

    If blnResult Then
        ' 分のチェック

        strWork$ = Trim$(Mid$(strTime$, 4, 2))
        If DegitCheck%(strWork$) = 1 Then
            intWork% = CInt("0" & strWork$)
            If intWork% < 0 Or intWork% > 59 Then
                blnResult = False
            End If
        Else
            blnResult = False
        End If
    End If

    If blnResult Then
        ' 秒のチェック

        strWork$ = Trim$(Mid$(strTime$, 7, 2))
        If DegitCheck%(strWork$) = 1 Then
            intWork% = CInt("0" & strWork$)
            If intWork% < 0 Or intWork% > 59 Then
                blnResult = False
            End If
        Else
            blnResult = False
        End If
    End If

    vbIsTime = blnResult

End Function

' 指定された日付から、指定日前の文字列を、生成する。
Public Function getBeforeDate( _
    ByVal strDate As String, _
    ByVal intBefore As Integer, _
    ByRef strBeforeDate As String, _
    Optional ByVal strStop As String = "-") As Boolean

    Dim blnResult           As Boolean
    Dim intYear             As Integer
    Dim intMonth            As Integer
    Dim intDate             As Integer
    Dim strFormat           As String
    Dim intMDate(1 To 12)   As Integer

    ' 西向く士
    intMDate%(1) = 31   '
    intMDate%(2) = 28   ' *
    intMDate%(3) = 31   '
    intMDate%(4) = 30   ' *
    intMDate%(5) = 31   '
    intMDate%(6) = 30   ' *
    intMDate%(7) = 31   '
    intMDate%(8) = 31   '
    intMDate%(9) = 30   ' *
    intMDate%(10) = 31  '
    intMDate%(11) = 30  ' *
    intMDate%(12) = 31  '

    strBeforeDate$ = strDate$
    strFormat$ = "####" & strStop$ & "##" & strStop$ & "##"

    ' ベースフォーマット チェック
    blnResult = (strDate$ Like strFormat$)

    If blnResult Then
        intYear% = CInt(Format$(strDate$, "yyyy"))
        intMonth% = CInt(Format$(strDate$, "mm"))
        intDate% = CInt(Format$(strDate$, "dd"))
        If CheckLeapYear(intYear%) Then
            ' 閏年

            intMDate%(2) = 29
        End If

        Do
            If intDate% > intBefore% Then
                ' 年/月/日の繰り下がりなし

                intDate% = intDate% - intBefore%
                Exit Do
            Else
                ' 繰り下がり

                intBefore% = intBefore% - intDate%
                If intMonth% = 1 Then
                    intMonth% = 12
                    intYear% = intYear% - 1
                    If CheckLeapYear(intYear%) Then
                        ' 閏年

                        intMDate%(2) = 29
                    Else
                        intMDate%(2) = 28
                    End If
                Else
                    intMonth% = intMonth% - 1
                End If
                intDate% = intMDate%(intMonth%)
            End If
        Loop
        strBeforeDate$ _
            = Format$(intYear%, "00") & strStop$ _
            & Format$(intMonth%, "00") & strStop$ _
            & Format$(intDate%, "00")
    End If

    getBeforeDate = blnResult

End Function

' 指定された日付から、指定日後の文字列を、生成する。
Public Function getAfterDate( _
    ByVal strDate As String, _
    ByVal intAfter As Integer, _
    ByRef strAfterDate As String, _
    Optional ByVal strStop As String = "-") As Boolean

    Dim blnResult           As Boolean
    Dim intYear             As Integer
    Dim intMonth            As Integer
    Dim intDate             As Integer
    Dim strFormat           As String
    Dim intMDate(1 To 12)   As Integer

    ' 西向く士
    intMDate%(1) = 31   '
    intMDate%(2) = 28   ' *
    intMDate%(3) = 31   '
    intMDate%(4) = 30   ' *
    intMDate%(5) = 31   '
    intMDate%(6) = 30   ' *
    intMDate%(7) = 31   '
    intMDate%(8) = 31   '
    intMDate%(9) = 30   ' *
    intMDate%(10) = 31  '
    intMDate%(11) = 30  ' *
    intMDate%(12) = 31  '

    strAfterDate$ = strDate$
    strFormat$ = "####" & strStop$ & "##" & strStop$ & "##"

    ' ベースフォーマット チェック
    blnResult = (strDate$ Like strFormat$)

    If blnResult Then
        intYear% = CInt(Format$(strDate$, "yyyy"))
        intMonth% = CInt(Format$(strDate$, "mm"))
        intDate% = CInt(Format$(strDate$, "dd"))
        If CheckLeapYear(intYear%) Then
            ' 閏年

            intMDate%(2) = 29
        End If

        Do
            If (intDate% + intAfter%) <= intMDate%(intMonth%) Then
                ' 年/月/日の繰り上がりなし

                intDate% = intDate% + intAfter%
                Exit Do
            Else
                ' 繰り上がり

                intAfter% = (intAfter% + intDate%) - intMDate%(intMonth%) - 1
                If intMonth% = 12 Then
                    intMonth% = 1
                    intYear% = intYear% + 1
                    If CheckLeapYear(intYear%) Then
                        ' 閏年

                        intMDate%(2) = 29
                    Else
                        intMDate%(2) = 28
                    End If
                Else
                    intMonth% = intMonth% + 1
                End If
                intDate% = 1
            End If
        Loop
        strAfterDate$ _
            = Format$(intYear%, "00") & strStop$ _
            & Format$(intMonth%, "00") & strStop$ _
            & Format$(intDate%, "00")
    End If

    getAfterDate = blnResult

End Function

' 西暦から、うるう年かどうか判定する。
Public Function CheckLeapYear(ByVal intAD As Integer) As Boolean
    Dim blnLeap As Boolean

    blnLeap = False
    ' (1) 4で割り切れる年はうるう年
    ' (2) ただし100で割り切れる年は平年
    ' (3) ただし400で割り切れる年に限りうるう年
    If (intAD% Mod 400) = 0 Then
        ' (3)の条件に当てはまる

        blnLeap = True
    Else
        If (intAD% Mod 100) <> 0 Then
            ' (2)の条件に当てはまらない

            If (intAD% Mod 4) = 0 Then
                ' (1)の条件に当てはまる

                blnLeap = True
            End If
        End If
    End If

    CheckLeapYear = blnLeap

End Function
