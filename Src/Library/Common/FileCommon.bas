Attribute VB_Name = "FileCommonModule"
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           FileCommonModule    FileCommon.bas
'
'           ファイル操作に関する標準関数Module
'
'
'                               First Revision  Hideharu Tozawa  1999/09/18
'                               6th   Revision  Hideharu Tozawa  2002/04/30
'
' =============================================================================
Option Explicit

'=======================================================================
'汎用：.Ini形式のファイルより文字列を取得します。
'機能：

'引数：
'   strSectionName  セクション名称を指定します。      '[xxx]のところを指定します。
'   strKeyName      キー名称を指定します。    'xxx=yyy の xxxを指定します。
'   strDefault      データが無かった時のリターン値
'   strFileName     入力ファイルへのフルパス
'   strCommentChar  コメント文字の指定(Default:#)
'戻り値：
'
'=======================================================================
Public Function vbGetIniString(ByVal strKeyName As String, ByVal strDataName As String, Optional ByVal strDefault As String = "", Optional ByVal strFilename As String = "", Optional ByVal strCommentChar As String = "#") As String

    On Error GoTo Err_vbGetIniString

    Dim lngResult   As Long
    Dim strData     As String
    Dim strRet      As String
    Dim strTemp     As String

    strData$ = Space$(1024)

    lngResult& = GetPrivateProfileString(strKeyName$, strDataName$, strDefault$, strData$, 1024&, strFilename$)
    If lngResult& > 0& Then
        strTemp$ = vbGetTokenFileCom$(strData$, Chr$(&H0))
        strRet$ = Trim$(vbGetTokenFileCom$(strTemp$, strCommentChar$))
    Else
        strRet$ = vbNullString$
    End If

Err_Ret:
    vbGetIniString$ = strRet$
    Exit Function

Err_vbGetIniString:
    strRet$ = vbNullString$
    Resume Err_Ret

End Function

'=======================================================================
'汎用：.Ini形式のファイルより指定したセクションのすべての文字列を取得します。
'機能：

'引数：
'   strSectionName  セクション名称を指定します。      '[xxx]のところを指定します。
'   strKeyList()    キーリストが返る２次元配列。1次元目(1:キー名,2:データ)    'xxx=yyy の xxxを指定します。
'   strFileName     入力ファイルへのフルパス
'   strCommentChar  コメント文字の指定(Default:#)
'戻り値：
'
'=======================================================================
Public Function vbGetIniSection(ByVal strSectionName As String, strKeyList() As String, Optional ByVal strFilename As String = "", Optional ByVal strCommentChar As String = "#") As Integer
    Dim intCount        As Integer
    Dim lngResult       As Long
    Dim lngPos          As Long
    Dim strSecBuf       As String
    Dim strWk           As String

    intCount% = 0
    strSecBuf$ = Space$(20 * 1024)            '一応20Kバイトのバッファ確保
    lngResult& = GetPrivateProfileSection(strSectionName$, strSecBuf$, Len(strSecBuf$), strFilename$)
    If lngResult& > 0& Then
        strWk$ = vbGetTokenFileCom(strSecBuf$, Chr$(&H0))
        Do
            lngPos& = InStr(strWk$, "=")
            If lngPos& > 0& Then
                intCount% = intCount% + 1
                ReDim Preserve strKeyList(1 To 2, 1 To intCount%)
                strKeyList(1, intCount%) = Left$(strWk$, lngPos& - 1&)
                strKeyList(2, intCount%) = Mid$(strWk$, lngPos& + 1&)
                lngPos& = InStr(strKeyList(2, intCount%), strCommentChar$)
                If lngPos& > 0& Then
                    strKeyList(2, intCount%) = Left$(strKeyList(2, intCount%), lngPos& - 1&)
                End If
            Else
                Exit Do
            End If
            strWk$ = vbGetTokenFileCom(vbNullString$, Chr$(&H0))
        Loop Until strWk$ = vbNullString$
    End If
    vbGetIniSection% = intCount%

End Function

'=======================================================================
'汎用：.Ini形式でファイルに文字列を出力します。
'機能：

'引数：
'   strSectionName  セクション名称を指定します。      '[xxx]のところを指定します。
'   strKeyName      キー名称を指定します。    'xxx=yyy の xxxを指定します。
'   strValue        出力データ
'   strFileName     入力ファイルへのフルパス
'戻り値：
'
'=======================================================================
Public Function vbPutIniString(ByVal strKeyName As String, ByVal strDataName As String, ByVal strValue As String, Optional ByVal strFilename As String = "") As Integer
    Dim lngResult       As Long

    lngResult& = WritePrivateProfileString(strKeyName$, strDataName$, strValue$, strFilename$)

    vbPutIniString% = 0

End Function

'==================================================================
' .INI File より "SECTION" と "ENTRY" が示す 値を読み込む
'==================================================================
Public Function GetIniFileEntry(sFile As String, sSection As String, sEntry As String) As String
    Dim nFileNum        As Integer
    Dim nFlag           As Integer
    Dim I1              As Integer
    Dim I2              As Integer
    Dim SData           As String
    Dim sRet            As String
    Dim S1              As String
    Dim S2              As String
    '
    Err.Clear: On Error Resume Next
    '
    sRet$ = vbNullString$: nFlag% = 0
    '
    If Len(Dir$(sFile$, 0)) > 0 Then
        nFileNum% = FreeFile
        Open sFile$ For Input Lock Read As #nFileNum%
        '
        Do
            SData$ = vbNullString$
            Line Input #nFileNum%, SData$           ' 1 Line 読み込み
            If Err <> 0 Then Exit Do
            '
            SData$ = Trim$(SData$)                  ' Delete Space
            I1% = InStr(SData$, ";")
            If I1% = 1 Then
                SData$ = ""
            ElseIf I1% > 1 Then
                SData$ = Trim$(Mid$(SData$, 1, I1% - 1))
            End If
            If Len(SData$) > 0 Then
                If Mid$(SData$, 1, 1) = "[" Then
                    ' SECTION
                    If SData$ = sSection$ Then
                        nFlag% = 1
                    Else
                        nFlag% = 0
                    End If
                ElseIf nFlag% = 1 Then
                    ' ENTRY
                    I2% = InStr(SData$, "=")
                    If I2% > 0 Then
                        S1$ = Trim$(Mid$(SData$, 1, (I2% - 1)))
                        S2$ = Trim$(Mid$(SData$, I2% + 1, Len(SData$)))
                        If S1$ = sEntry$ Then
                            sRet$ = S2$: Exit Do
                        End If
                    End If
                End If
            End If
        Loop Until EOF(nFileNum%) = -1
        '
        ' File Close
        Close #nFileNum%
    End If
    '
    GetIniFileEntry$ = sRet$
    '
End Function

'   この関数は、引き渡された文字列がファイル名として有効かどうかを
'   調べる
'
'   呼出し：調べる文字列
'
'   戻り値：0 または 1
'
'   呼出例：I% = FileNameCheck("README.DOC")  この時、I% は 1 である。
'
Public Function FileNameCheck(CheckString As String) As Integer
    Dim I1 As Integer
    Dim I2 As Integer
    Dim S1 As String
    '
    I1% = 1
    I2% = 0
    S1$ = Trim$(CheckString$)
    Do
        If InStr(".", Mid$(S1$, I1%, 1)) Then
            I2% = 1
        End If
        I1% = I1% + 1
    Loop Until I2% Or I1% > Len(S1$)
    If I2% Then
        If I1% <= Len(S1$) Then
            Do
                If InStr(".", Mid$(S1$, I1%, 1)) Then
                    FileNameCheck = 0
                    Exit Function
                End If
                I1% = I1% + 1
            Loop Until I1% > Len(S1$)
        Else
            FileNameCheck% = 0
            Exit Function
        End If
        If Len(Left$(S1$, InStr(S1$, ".") - 1)) <= 0 Then
            FileNameCheck% = 0
            Exit Function
        ElseIf Len(Left$(S1$, InStr(S1$, ".") - 1)) >= 9 Then
            FileNameCheck% = 0
            Exit Function
        ElseIf Len(Mid$(S1$, InStr(S1$, ".") + 1)) <= 0 Then
            FileNameCheck% = 0
            Exit Function
        ElseIf Len(Mid$(S1$, InStr(S1$, ".") + 1)) >= 4 Then
            FileNameCheck% = 0
            Exit Function
        End If
    Else
        If Len(S1$) <= 0 Then
            FileNameCheck% = 0
            Exit Function
        ElseIf Len(S1$) >= 9 Then
            FileNameCheck% = 0
            Exit Function
        End If
    End If
    If InStr(S1$, " ") Then
        FileNameCheck% = 0
        Exit Function
    End If

    FileNameCheck% = 1

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： FoundFilePath
' 機能：   ﾌｧｲﾙｻｰﾁ
' 説明：
'  [引数]
'       strSearchPath : ｻｰﾁ開始ﾊﾟｽ
'       strFileName : ﾌｧｲﾙ名
'       strExtention : 拡張子
'  [戻り値]
'        見つかった、ﾌｧｲﾙ名（ﾌﾙﾊﾟｽ）
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function FoundFilePath(ByVal strSearchPath As String, ByVal strFilename As String, ByVal strExtention As String) As String
    Dim lngFileNamePart     As Long
    Dim lngResult           As Long
    Dim strFoundPath        As String * 516

    ' ファイルを検索するパスを指定
    If Len(strSearchPath$) = 0 Then strSearchPath$ = vbNullString
    ' ファイル名を指定
    If Len(strFilename$) = 0 Then strFilename$ = vbNullString
    ' 拡張子を指定
    If Len(strExtention$) = 0 Then strExtention$ = vbNullString
    ' ファイルを検索
    lngResult& = SearchPath(strSearchPath$, strFilename$, strExtention$, Len(strFoundPath$), strFoundPath$, lngFileNamePart&)
    '
    FoundFilePath$ = Left$(strFoundPath$, InStr(strFoundPath$, vbNullChar) - 1)

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetFullPath
' 機能：   ﾌｧｲﾙのﾊﾟｽをｻｰﾁ
' 説明：
'  [引数]
'       strFileName : ﾌｧｲﾙ名
'  [戻り値]
'        見つかった、ﾌｧｲﾙ名（ﾌﾙﾊﾟｽ）
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetFullPath(ByVal strFilename As String) As String
    Dim lngFileNamePart As Long
    Dim lngResult       As Long
    Dim strFullPath     As String * 516

    ' フルパス名とファイル名を取得
    lngResult& = GetFullPathName(strFilename$, Len(strFullPath$), strFullPath$, lngFileNamePart&)
    '
    GetFullPath$ = Left$(strFullPath$, InStr(strFullPath$, vbNullChar) - 1)

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： FindFastSearch
' 機能：   FindFastを使用してﾌｧｲﾙ検索
' 説明：
'  [引数]
'       strSearchName : 検索ﾊﾟﾗﾒｰﾀ 例："C:\Windows\Help\*.hlp"
'  [戻り値]
'       strFileName() : 見つけたﾌｧｲﾙ名を列挙する
'       lngResult       : 見つけたﾌｧｲﾙの件数
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function FindFastSearch(ByVal strSearchName As String, strFilename() As String) As Long
    Dim lngFindFileHandle   As Long
    Dim lngResult           As Long
    Dim lngCount            As Long
    Dim strFindFileName     As String
    Dim udtWin32FindData    As WIN32_FIND_DATA

    Const INVALID_HANDLE_VALUE = (-1)

    ' ファイル名が一致するファイルを検索
    lngFindFileHandle& = FindFirstFile(strSearchName$, udtWin32FindData)
    ' 検索ハンドルが取得できた場合は
    lngCount& = 0&
    If lngFindFileHandle& <> INVALID_HANDLE_VALUE Then
        ' ファイル名が一致するファイルを検索できる間は
        Do
            lngCount& = lngCount& + 1&
            ' 検索したファイル名を列挙
            strFindFileName$ = StrConv(udtWin32FindData.cFileName(), vbUnicode)

            ReDim Preserve strFilename(1& To lngCount&) As String
            strFilename$(lngCount&) = Left$(strFindFileName$, InStr(strFindFileName$, vbNullChar) - 1)
        Loop While FindNextFile(lngFindFileHandle, udtWin32FindData)

    Else
        'ファイルが見つかりません。
    End If
    ' 検索ハンドルをクローズ
    lngResult& = FindClose(lngFindFileHandle&)

    FindFastSearch& = lngCount&

End Function

' テキストファイルをString Bufferに読込む
Public Function ReadTextToString(strFile As String, strBuff() As String) As Integer
    Dim intNum      As Integer
    Dim intCount    As Integer
    Dim str1        As String

    Err.Clear: On Local Error GoTo LErr

    ' ファイルが無ければ即エラー

    If Len(Dir$(strFile$, vbHidden)) = 0 Then _
        GoTo LErr

    intCount% = 0

    intNum% = FreeFile
    Open strFile$ For Input Lock Read As #intNum%
    Do
        If EOF(intNum%) Then _
            Exit Do

        Line Input #intNum%, str1$          ' １行読込み

        intCount% = intCount% + 1
        ReDim Preserve strBuff$(1 To intCount%)
        strBuff$(intCount%) = str1$
    Loop
    Close #intNum%

    ReadTextToString% = intCount%

    Exit Function

LErr:
    If intNum% <> 0 Then Close intNum%

    ReadTextToString% = 0

End Function

' String-Bufferから "SECTION" と "ENTRY"が示すパラメータの
' 値を検索して返す。
Public Function GetIniFileString(strSection As String, _
                                    strEntry As String, _
                                    strBuff() As String) As String
    Dim intFlag         As Integer
    Dim I1              As Integer
    Dim I2              As Integer
    Dim intLp1          As Integer
    Dim intLpMax        As Integer
    Dim strResult       As String
    Dim str1            As String
    Dim str2            As String
    Dim str3            As String

    strResult$ = vbNullString$: intFlag% = 0

    intLpMax% = UBound(strBuff$)
    For intLp1% = 1 To intLpMax%

        str1$ = Trim$(strBuff$(intLp1%))

        I1% = InStr(str1$, ";")
        If I1% = 1 Then
            str1$ = ""
        ElseIf I1% > 1 Then
            str1$ = Trim$(Mid$(str1$, 1, I1% - 1))
        End If
        If Len(str1$) > 0 Then
            If Mid$(str1$, 1, 1) = "[" Then
                ' SECTION
                If str1$ = strSection$ Then
                    intFlag% = 1
                Else
                    intFlag% = 0
                End If
            ElseIf intFlag% = 1 Then
                ' ENTRY
                I2% = InStr(str1$, "=")
                If I2% > 0 Then
                    str2$ = Trim$(Mid$(str1$, 1, (I2% - 1)))
                    str3$ = Trim$(Mid$(str1$, I2% + 1, Len(str1$)))
                    If Trim(str2$) = Trim(strEntry$) Then
                        strResult$ = str3$: Exit For
                    End If
                End If
            End If
        End If
    Next intLp1%

    GetIniFileString$ = strResult$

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
' 注, StringCommonModuleのvbGetTokenと同一処理の関数です。
'=======================================================================
Private Function vbGetTokenFileCom(ByVal strSrc As String, Optional ByVal strSepChar As String = "") As String

    On Error GoTo Err_vbGetToken

    Dim intFoundPos     As Integer
    Dim strRet          As String
    Static strBuf       As String

    If Len(strSrc$) > 0 Then
        strBuf$ = strSrc$
    End If

    If Len(strSepChar$) = 0 Then
        strRet$ = strBuf$
        strBuf$ = vbNullString$
    Else
        intFoundPos% = InStr(1, strBuf$, strSepChar$)
        If intFoundPos% = 0 Then
            strRet$ = strBuf$
            strBuf$ = vbNullString$
        Else
            strRet$ = Left$(strBuf$, intFoundPos% - 1)
            strBuf$ = Mid$(strBuf$, intFoundPos% + Len(strSepChar))
        End If
    End If

Err_Ret:
    vbGetTokenFileCom$ = strRet$
    Exit Function

Err_vbGetToken:
    strRet$ = vbNullString$
    Resume Err_Ret

End Function

'==============================================================================
'関数名：FileNameCheck_Win
'
' 機能 ：引き渡された文字列がWindowsのファイル名として有効かどうかを調べる.
'
'
' 説明 ：
'   [ 引数 ]
'       strCheckString$  調べる文字列
'          intBilingal%  返すstrErrMsg1,strErrMsg2の言語設定(0:英語, 1:日本語)
'           strErrMsg1$  ファイル名にエラーがあった場合に返す、エラーメッセージ
'           strErrMsg2$  ファイル名にエラーがあった場合に返す、エラータイトル
'
'
'   [ 戻り値 ]  引き渡された文字列がWindowsのファイル名として
'                  True  : 有効
'                  False : 無効
'
'呼出例：blnRet = FileNameCheck_Win("README_WIN.DOC")  この時、blnRet は True である。
'
'==============================================================================
Public Function FileNameCheck_Win( _
                                    ByVal strCheckString As String, _
                                    Optional ByVal intBilingal As Integer = 0, _
                                    Optional ByRef strErrMsg1 As String = "", _
                                    Optional ByRef strErrMsg2 As String = "") As Boolean
    Dim blnRet  As Boolean
    Dim intLp1  As Integer
    Dim intI1   As Integer
    Dim intLen  As Integer
    Dim strWork As String

    blnRet = True
    intLen% = Len(strCheckString$)

    If intLen% <= 0 Then

            strErrMsg1$ = "File name unsetting."
            strErrMsg2$ = "Error"

        blnRet = False
    End If

    If blnRet Then
        If Left$(strCheckString$, 1) = Chr$(46) Then    ' Chr$(46) = "." (ピリオド)
            ' ファイル名の先頭にピリオド


                strErrMsg1$ = "Can't set """ & Chr$(46) & """ as first charactor."
                strErrMsg2$ = "Error"


            blnRet = False
        End If
    End If

    If blnRet Then
        For intLp1% = 1 To intLen%

            strWork$ = Mid$(strCheckString$, intLp1%, 1)
            intI1% = Asc(strWork$)

            Select Case intI1%
            Case 34, 42, 44, 47, 58, 59, 60, 62, 63, 92, 124


                    strErrMsg1$ _
                        = "Can't use these charactors." _
                        & " " & Chr$(92) & " " & Chr$(47) & " " & Chr$(58) _
                        & " " & Chr$(44) & " " & Chr$(59) & " " & Chr$(42) _
                        & " " & Chr$(63) & " " & Chr$(34) & " " & Chr$(60) _
                        & " " & Chr$(62) & " " & Chr$(124)
                    strErrMsg2$ = "Error"


                blnRet = False
                Exit For
            End Select

        Next intLp1%
    End If

    FileNameCheck_Win = blnRet

End Function

' テキストファイルに書込む
Public Function WriteTextFile(ByVal strFilename As String, ByRef strBuff() As String, Optional ByVal strWriteMode As String = "Append") As Integer
    Dim intFree As Integer
    Dim intLp   As Integer

    Err.Clear: On Local Error GoTo LErr

    ' ファイルが無ければ追記モードをセット
    If Len(Dir$(strFilename$, vbHidden)) = 0 Then _
        strWriteMode$ = "Output"

    intFree% = FreeFile

    '書き込みモード選択
    If UCase(strWriteMode$) = "OUTPUT" Then
        Open strFilename$ For Output As #intFree%
    Else
        Open strFilename$ For Append As #intFree%
    End If

    'データ書き込み
    For intLp% = LBound(strBuff$) To UBound(strBuff$)
        Print #intFree%, strBuff$(intLp%)
    Next intLp%

    '終了処理
    Close #intFree%

LErr:
    If intFree% <> 0 Then Close intFree%
    WriteTextFile% = Err.Number
End Function

'引数 strArray()
'   ソート対象となる文字列型(String)配列を指定します。
'引数 lngStart
'   ソートを開始する配列の要素番号を指定します。
'引数 lngEnd
'   ソートを終了する配列の要素番号を指定します。
'引数 lngCompare
'   省略可能です。文字列比較のモードを指定する番号を設定します。
'   vbBinaryCompare(Default) - バイナリ モードの比較を行います。
'   vbTextCompare            - テキスト モードの比較を行います。
Public Sub subStrSort(ByRef strArray() As String, _
                      ByVal lngStart As Long, ByVal lngEnd As Long, _
                      Optional ByVal lngCompare As Long)
    Dim i               As Long                                           'ループカウンタ
    Dim lngBaseNumber   As Long                                           '中央の要素番号を格納する変数
    Dim lngCounter      As Long                                           '格納位置カウンタ
    Dim strBaseValue    As String                                         '基準値を格納する変数
    Dim strBuffer       As String                                         '値をスワップするための作業域

    If (lngStart& >= lngEnd&) Then
        Exit Sub                                                          '終了番号が開始番号以下の場合、プロシージャを抜ける
    End If
    lngBaseNumber& = (lngStart& + lngEnd&) \ 2&                           '中央の要素番号を求める
    strBaseValue$ = strArray(lngBaseNumber&)                              '中央の値を基準値とする
    strArray(lngBaseNumber&) = strArray(lngStart&)                        '中央の要素に開始番号の値を格納
    lngCounter& = lngStart&                                               '格納位置カウンタを開始番号と同じにする
    For i& = (lngStart& + 1&) To lngEnd&                                  '開始番号の次の要素から終了番号までループ
        If (StrComp(strArray(i&), strBaseValue$, lngCompare&) = -1) Then  '値が基準値より小さい場合
            lngCounter& = lngCounter& + 1&                                '格納位置カウンタをインクリメント
            strBuffer$ = strArray(lngCounter&)                            'strArray(i) と strArray(lngCounter) の値をスワップ
            strArray(lngCounter&) = strArray(i&)
            strArray(i&) = strBuffer$
        End If
    Next i
    strArray(lngStart&) = strArray(lngCounter&)                           'strArray(lngCounter) を開始番号の値にする
    strArray(lngCounter&) = strBaseValue$                                 '基準値を strArray(lngCounter) に格納
    Call subStrSort(strArray(), lngStart&, lngCounter& - 1&)              '分割された配列をクイックソート(再帰)
    Call subStrSort(strArray(), lngCounter& + 1&, lngEnd&)                '分割された配列をクイックソート(再帰)

End Sub

' 指定したDirectoryが存在するかを調べる
Public Function fncCheckIsDirectory( _
                                    ByVal strDir As String) As Boolean
    Dim blnResult   As Boolean

    Err.Clear: On Error GoTo LErr

    blnResult = False

    If strDir$ <> vbNullString$ Then

        If (GetAttr(strDir$) And vbDirectory) = vbDirectory Then
            blnResult = True
        End If

    End If

LErr:
    'エラーになったということはディレクトリが存在しない
    fncCheckIsDirectory = blnResult

End Function
'----------------------------------------------------------------------------

' Directory存在Check。なかったら作成する。
Public Function fncCheckMakeDirectory( _
                                        ByVal strDir As String) As Boolean
    Dim blnFind     As Boolean
    Dim blnNetpc    As Boolean
    Dim intRetNo    As Integer
    Dim intStNo     As Integer
    Dim strChk      As String

    Err.Clear: On Error GoTo LErr

    strChk$ = vbNullString$
    intStNo% = 0
    blnFind = False
    blnNetpc = False
    Do
        intRetNo% = InStr(intStNo% + 1, strDir$, "\")
        If intRetNo% = 0 Then
            If blnFind Then
                fncCheckMakeDirectory = True
            Else
                fncCheckMakeDirectory = False
            End If
            Exit Function
        End If
        strChk$ = Left$(strDir$, intRetNo%)

        If strChk$ = "\\" Then
            blnNetpc = True
        Else
            If blnNetpc = False Then
                ' ディレクトリが存在しない
                If fncCheckIsDirectory(strChk$) = False Then
                    MkDir strChk$
                    If fncCheckIsDirectory(strChk$) = False Then
                        fncCheckMakeDirectory = False
                        Exit Function
                    Else
                        blnFind = True
                    End If
                Else
                    blnFind = True
                End If
            Else
                blnNetpc = False
            End If
        End If
        intStNo% = intRetNo%
    Loop

    fncCheckMakeDirectory = True
    Exit Function

LErr:
    fncCheckMakeDirectory = False

End Function
'----------------------------------------------------------------------------
