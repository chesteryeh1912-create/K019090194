Attribute VB_Name = "TimeZoneModule"
Option Explicit

Private m_intTimePattern    As Integer

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： SetTimeFormatPattern
' 機能：   タイムパターンの設定を行う
' 説明：
'   [引数]
'      Integer : 時刻タイプ (0:YYMMDDhhmmss, 1:YYYMMDDhhmmsscc, 2:拡張フォーマット)
'      Integer : 拡張フォーマットタイプ(1～10)
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetTimeFormatPattern(ByVal intTimeFormatType As Integer, ByVal intExType As Integer)

    Select Case intTimeFormatType
    Case 0, 1
        m_intTimePattern% = intTimeFormatType%
        
    Case 2
        If intExType% < 1 Or intExType > 10 Then
            intExType% = 8
        End If
        m_intTimePattern% = 200 + intExType%
    
    Case Else
        m_intTimePattern% = 0
    End Select
    
End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： fncGetNowTime_byTimeFormat
' 機能：   タイムパターンの設定による時刻文字列を取得する
' 説明：
'   [引数]
'      Integer : タイムフォーマット
'   [戻り値]
'      String : 時刻 例 YYYY-MM-DDThh:mm:ss.ccc+09:00
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncGetNowTime_byTimeFormat() As String

    fncGetNowTime_byTimeFormat = fncGetTime(m_intTimePattern%)

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： fncGetTime
' 機能：   時刻の取得
' 説明：
'   [引数]
'      Integer : タイムフォーマット
'   [戻り値]
'      String : 時刻 例 YYYY-MM-DDThh:mm:ss.ccc+09:00
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncGetTime(intTimePattern As Integer) As String
    
    Dim strYear         As String
    Dim strMonth        As String
    Dim strDay          As String
    Dim strHour         As String
    Dim strMinute       As String
    Dim strSecond       As String
    Dim strMilliseconds As String
    Dim strDateTime     As String
    Dim strTimeZone     As String
    Dim t               As SYSTEMTIME
    
    ' 日時の取得
    Call GetLocalTime(t)
    
    strYear$ = Format$(t.wYear, "0000")
    strMonth$ = Format$(t.wMonth, "00")
    strDay$ = Format$(t.wDay, "00")
    strHour$ = Format$(t.wHour, "00")
    strMinute$ = Format$(t.wMinute, "00")
    strSecond$ = Format$(t.wSecond, "00")
    strMilliseconds$ = Format$(t.wMilliseconds, "000")
    
    ' タイムゾーンの取得
    strTimeZone$ = fncGetTimeZone$
    
    Select Case intTimePattern
        Case 0
            ' YYMMDDhhmmss
            strDateTime$ = Right$(strYear$, 2) & strMonth$ & strDay$ & _
                           strHour$ & strMinute$ & strSecond$
        Case 1
            ' YYYYMMDDhhmmsscc
            strDateTime$ = strYear$ & strMonth$ & strDay$ & _
                           strHour$ & strMinute$ & strSecond$ & Left$(strMilliseconds$, 2)
        Case 201
            ' YYYY-MM-DDThh:mm:ssZ
            strDateTime$ = strYear$ & "-" & strMonth$ & "-" & strDay$ & "T" & _
                           strHour$ & ":" & strMinute$ & ":" & strSecond$ & "Z"
        Case 202
            ' YYYY-MM-DDThh:mm:ss.cZ
            strDateTime$ = strYear$ & "-" & strMonth$ & "-" & strDay$ & "T" & _
                           strHour$ & ":" & strMinute$ & ":" & strSecond$ & "." & Left$(strMilliseconds$, 1) & "Z"
        Case 203
            ' YYYY-MM-DDThh:mm:ss.ccZ
            strDateTime$ = strYear$ & "-" & strMonth$ & "-" & strDay$ & "T" & _
                           strHour$ & ":" & strMinute$ & ":" & strSecond$ & "." & Left$(strMilliseconds$, 2) & "Z"
        Case 204
            ' YYYY-MM-DDThh:mm:ss.cccZ
            strDateTime$ = strYear$ & "-" & strMonth$ & "-" & strDay$ & "T" & _
                           strHour$ & ":" & strMinute$ & ":" & strSecond$ & "." & strMilliseconds$ & "Z"
        Case 205
            ' YYYY-MM-DDThh:mm:ss+00:00
            strDateTime$ = strYear$ & "-" & strMonth$ & "-" & strDay$ & "T" & _
                           strHour$ & ":" & strMinute$ & ":" & strSecond$ & strTimeZone$
        Case 206
            ' YYYY-MM-DDThh:mm:ss.c+00:00
            strDateTime$ = strYear$ & "-" & strMonth$ & "-" & strDay$ & "T" & _
                           strHour$ & ":" & strMinute$ & ":" & strSecond$ & "." & Left$(strMilliseconds$, 1) & strTimeZone$
        Case 207
            ' YYYY-MM-DDThh:mm:ss.cc+00:00
            strDateTime$ = strYear$ & "-" & strMonth$ & "-" & strDay$ & "T" & _
                           strHour$ & ":" & strMinute$ & ":" & strSecond$ & "." & Left$(strMilliseconds$, 2) & strTimeZone$
        Case 208
            ' YYYY-MM-DDThh:mm:ss.ccc+00:00
            strDateTime$ = strYear$ & "-" & strMonth$ & "-" & strDay$ & "T" & _
                           strHour$ & ":" & strMinute$ & ":" & strSecond$ & "." & strMilliseconds$ & strTimeZone$
        Case 209
            ' YYYYMMDDThhmmssZ
            strDateTime$ = strYear$ & strMonth$ & strDay$ & "T" & _
                           strHour$ & strMinute$ & strSecond$ & "Z"
        Case 210
            ' YYYYMMDDThhmmss+00:00
            strDateTime$ = strYear$ & strMonth$ & strDay$ & "T" & _
                           strHour$ & strMinute$ & strSecond$ & strTimeZone$
                           
        Case 501
            ' YYYYMMDDhhmmssccc
            strDateTime$ = strYear$ & strMonth$ & strDay$ & strHour$ & strMinute$ & strSecond$ & strMilliseconds$
            
    End Select
    
    fncGetTime$ = strDateTime$
    
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： fncSetTime
' 機能：   時刻の設定
' 説明：
'   [引数]
'      String : 時刻
'   [戻り値]
'      String : 時刻 例 YYYY-MM-DDThh:mm:ss.ccc+09:00
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncSetTime(strSetTime As String) As Long

    Dim intRet1         As Integer
    Dim intRet2         As Integer
    Dim lngAns          As Long
    Dim lngRet          As Long
    Dim strYear         As String
    Dim strMonth        As String
    Dim strDay          As String
    Dim strHour         As String
    Dim strMinute       As String
    Dim strSecond       As String
    Dim strMilliseconds As String
    Dim strTimeZone     As String

    ' データー分解
    If (strSetTime$ Like "############") Then
        ' パターン"0"  YYMMDDhhmmss
        strYear$ = "20" & Mid$(strSetTime$, 1, 2)
        strMonth$ = Mid$(strSetTime$, 3, 2)
        strDay$ = Mid$(strSetTime$, 5, 2)
        strHour$ = Mid$(strSetTime$, 7, 2)
        strMinute$ = Mid$(strSetTime$, 9, 2)
        strSecond$ = Mid$(strSetTime$, 11, 2)
        strTimeZone$ = vbNullString$
        
    ElseIf (strSetTime$ Like "################") Then
        ' パターン"1"  YYYYMMDDhhmmsscc
        strYear$ = Mid$(strSetTime$, 1, 4)
        strMonth$ = Mid$(strSetTime$, 5, 2)
        strDay$ = Mid$(strSetTime$, 7, 2)
        strHour$ = Mid$(strSetTime$, 9, 2)
        strMinute$ = Mid$(strSetTime$, 11, 2)
        strSecond$ = Mid$(strSetTime$, 13, 2)
        strMilliseconds$ = Mid$(strSetTime$, 15, 2)
        strTimeZone$ = vbNullString$
    
    ElseIf (strSetTime$ Like "####-##-##T##:##:##Z") Then
        ' パターン"201"  YYYY-MM-DDThh:mm:ssZ
        strYear$ = Mid$(strSetTime$, 1, 4)
        strMonth$ = Mid$(strSetTime$, 6, 2)
        strDay$ = Mid$(strSetTime$, 9, 2)
        strHour$ = Mid$(strSetTime$, 12, 2)
        strMinute$ = Mid$(strSetTime$, 15, 2)
        strSecond$ = Mid$(strSetTime$, 18, 2)
        strTimeZone$ = "+00:00"

    ElseIf (strSetTime$ Like "####-##-##T##:##:##.#Z") Then
        ' パターン"202"  YYYY-MM-DDThh:mm:ss.cZ
        strYear$ = Mid$(strSetTime$, 1, 4)
        strMonth$ = Mid$(strSetTime$, 6, 2)
        strDay$ = Mid$(strSetTime$, 9, 2)
        strHour$ = Mid$(strSetTime$, 12, 2)
        strMinute$ = Mid$(strSetTime$, 15, 2)
        strSecond$ = Mid$(strSetTime$, 18, 2)
        strMilliseconds$ = Mid$(strSetTime$, 21, 1)
        strTimeZone$ = "+00:00"

    ElseIf (strSetTime$ Like "####-##-##T##:##:##.##Z") Then
        ' パターン"203"  YYYY-MM-DDThh:mm:ss.ccZ
        strYear$ = Mid$(strSetTime$, 1, 4)
        strMonth$ = Mid$(strSetTime$, 6, 2)
        strDay$ = Mid$(strSetTime$, 9, 2)
        strHour$ = Mid$(strSetTime$, 12, 2)
        strMinute$ = Mid$(strSetTime$, 15, 2)
        strSecond$ = Mid$(strSetTime$, 18, 2)
        strMilliseconds$ = Mid$(strSetTime$, 21, 2)
        strTimeZone$ = "+00:00"

    ElseIf (strSetTime$ Like "####-##-##T##:##:##.###Z") Then
        ' パターン"204"  YYYY-MM-DDThh:mm:ss.cccZ
        strYear$ = Mid$(strSetTime$, 1, 4)
        strMonth$ = Mid$(strSetTime$, 6, 2)
        strDay$ = Mid$(strSetTime$, 9, 2)
        strHour$ = Mid$(strSetTime$, 12, 2)
        strMinute$ = Mid$(strSetTime$, 15, 2)
        strSecond$ = Mid$(strSetTime$, 18, 2)
        strMilliseconds$ = Mid$(strSetTime$, 21, 3)
        strTimeZone$ = "+00:00"

    ElseIf (strSetTime$ Like "####-##-##T##:##:##[+,-]##:##") Then
        ' パターン"205"  YYYY-MM-DDThh:mm:ss+00:00
        strYear$ = Mid$(strSetTime$, 1, 4)
        strMonth$ = Mid$(strSetTime$, 6, 2)
        strDay$ = Mid$(strSetTime$, 9, 2)
        strHour$ = Mid$(strSetTime$, 12, 2)
        strMinute$ = Mid$(strSetTime$, 15, 2)
        strSecond$ = Mid$(strSetTime$, 18, 2)
        strTimeZone$ = Mid$(strSetTime$, 20, 6)

    ElseIf (strSetTime$ Like "####-##-##T##:##:##.#[+,-]##:##") Then
        ' パターン"206"  YYYY-MM-DDThh:mm:ss.c+00:00
        strYear$ = Mid$(strSetTime$, 1, 4)
        strMonth$ = Mid$(strSetTime$, 6, 2)
        strDay$ = Mid$(strSetTime$, 9, 2)
        strHour$ = Mid$(strSetTime$, 12, 2)
        strMinute$ = Mid$(strSetTime$, 15, 2)
        strSecond$ = Mid$(strSetTime$, 18, 2)
        strMilliseconds$ = Mid$(strSetTime$, 21, 1)
        strTimeZone$ = Mid$(strSetTime$, 22, 6)

    ElseIf (strSetTime$ Like "####-##-##T##:##:##.##[+,-]##:##") Then
        ' パターン"207"  YYYY-MM-DDThh:mm:ss.cc+00:00
        strYear$ = Mid$(strSetTime$, 1, 4)
        strMonth$ = Mid$(strSetTime$, 6, 2)
        strDay$ = Mid$(strSetTime$, 9, 2)
        strHour$ = Mid$(strSetTime$, 12, 2)
        strMinute$ = Mid$(strSetTime$, 15, 2)
        strSecond$ = Mid$(strSetTime$, 18, 2)
        strMilliseconds$ = Mid$(strSetTime$, 21, 2)
        strTimeZone$ = Mid$(strSetTime$, 23, 6)

    ElseIf (strSetTime$ Like "####-##-##T##:##:##.###[+,-]##:##") Then
        ' パターン"208"  YYYY-MM-DDThh:mm:ss.ccc+00:00
        strYear$ = Mid$(strSetTime$, 1, 4)
        strMonth$ = Mid$(strSetTime$, 6, 2)
        strDay$ = Mid$(strSetTime$, 9, 2)
        strHour$ = Mid$(strSetTime$, 12, 2)
        strMinute$ = Mid$(strSetTime$, 15, 2)
        strSecond$ = Mid$(strSetTime$, 18, 2)
        strMilliseconds$ = Mid$(strSetTime$, 21, 3)
        strTimeZone$ = Mid$(strSetTime$, 24, 6)

    ElseIf (strSetTime$ Like "########T######Z") Then
        ' パターン"209"  YYYYMMDDThhmmssZ
        strYear$ = Mid$(strSetTime$, 1, 4)
        strMonth$ = Mid$(strSetTime$, 5, 2)
        strDay$ = Mid$(strSetTime$, 7, 2)
        strHour$ = Mid$(strSetTime$, 10, 2)
        strMinute$ = Mid$(strSetTime$, 12, 2)
        strSecond$ = Mid$(strSetTime$, 14, 2)
        strTimeZone$ = "+00:00"

    ElseIf (strSetTime$ Like "########T######[+,-]####") Then
        ' パターン"210"  YYYYMMDDThhmmss+0000
        strYear$ = Mid$(strSetTime$, 1, 4)
        strMonth$ = Mid$(strSetTime$, 5, 2)
        strDay$ = Mid$(strSetTime$, 7, 2)
        strHour$ = Mid$(strSetTime$, 10, 2)
        strMinute$ = Mid$(strSetTime$, 12, 2)
        strSecond$ = Mid$(strSetTime$, 14, 2)
        strTimeZone$ = Mid$(strSetTime$, 16, 5)
    
    Else
        ' Format Error
        lngRet& = -1&
        GoTo ExitFunc
    End If
    
    ' 日付・時刻の有効チェック
    intRet1% = DateCheck%(strYear$, strMonth$, strDay$)
    intRet2% = TimeCheck%(strHour$, strMinute$, strSecond$)
    
    If intRet1% = 1 And intRet2% = 1 Then
        ' タイムゾーンを変更
        If strTimeZone$ <> vbNullString$ Then
            
            lngAns& = fncSetTimeZone&(strTimeZone$)
            
            If lngAns& = 0& Then
                ' タイムゾーンを変更失敗
                lngRet& = -2&
                GoTo ExitFunc
            End If
            
        End If
        
        ' 日時変更
        Date = strYear$ & "/" & strMonth$ & "/" & strDay$
        Time = strHour$ & ":" & strMinute$ & ":" & strSecond$
                
        lngRet& = 0&
    Else
        ' 日付時刻データ不正
        lngRet& = -3&
    End If
    
ExitFunc:
    fncSetTime& = lngRet&
    
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetTimeZone
' 機能：   タイムゾーンを取得
' 説明：
'   [引数]
'      なし
'   [戻り値]
'      String : タイムゾーン 例 +09:00
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncGetTimeZone() As String

    Dim lngRet      As Long
    Dim lngTimeZone As Long
    Dim strTimeZone As String
    Dim oldTZ       As TIME_ZONE_INFORMATION
    
    lngTimeZone& = 0&
    strTimeZone$ = vbNullString$
    
    lngRet& = API_GetTimeZoneInformation&(oldTZ)
    
    lngTimeZone& = oldTZ.Bias&
    
    If lngTimeZone& > 0& Then
        ' 標準より西側
        lngTimeZone& = Abs(lngTimeZone&)
        strTimeZone$ = GetMinToHouMin(lngTimeZone&, cnvMinToHHMM)
        strTimeZone$ = "-" & Format$(strTimeZone$, "hh:mm")

    Else
        ' 標準より東側
        lngTimeZone& = Abs(lngTimeZone&)
        strTimeZone$ = GetMinToHouMin(lngTimeZone&, cnvMinToHHMM)
        strTimeZone$ = "+" & Format$(strTimeZone$, "hh:mm")
    End If

    fncGetTimeZone$ = strTimeZone$
    
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： SetTimeZone
' 機能：   タイムゾーンを変更
' 説明：
'   [引数]
'      strSetTimeZone : 変更するタイムゾーン 例 +09:00 or +0900
'   [戻り値]
'      Long : 結果 0:正常 n:ｴﾗｰ
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncSetTimeZone(strSetTimeZone As String) As Long

    Dim lngRet      As Long
    Dim lngHour     As Long
    Dim lngMin      As Long
    Dim lngSetTime  As Long
    Dim lngMark     As Long
    Dim strSign     As String
    Dim strTimeZone As String
    Dim TZ          As TIME_ZONE_INFORMATION
    
    strTimeZone$ = Replace(strSetTimeZone, ":", "")
    strSign$ = Left$(strTimeZone$, 1)
    
    lngHour& = CLng(Mid$(strTimeZone$, 2, 2))
    lngMin& = CLng(Right$(strTimeZone$, 2))
    
    If strSign$ = "-" Then
        lngMark = 1
    ElseIf strSign$ = "+" Then
        lngMark = -1
    End If
        
    lngSetTime& = lngMark * ((lngHour& * 60&) + lngMin&)
    
    TZ.Bias = lngSetTime&
    
    lngRet& = API_SetTimeZoneInformation&(TZ)

    fncSetTimeZone& = lngRet&
    
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： DateCheck
' 機能：   引き渡された文字列群が日付として有効かどうかを調べる
' 説明：
'   [引数]
'       Yer,Mon,DY : チェックする日付
'   [戻り値]
'       1 : OK
'       0 : NG
'   呼出例：I% = DateCheck("1992","2","29")  この時、I% は 1 である。
'           また DateCheck("92","2","29") も 1 となる。
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DateCheck(ByRef Yea As String, ByRef Mon As String, _
        ByRef DY As String) As Integer
    
    Dim I1          As Integer
    Dim I2          As Integer
    Dim intLen      As Integer
    Dim intYear     As Integer
    Dim intMonth    As Integer
    Dim intDay      As Integer
    Dim S1          As String
    '
    I2% = 1
    I1% = 1
    S1$ = Trim$(Yea$)
    intLen% = CInt(Len(S1$))
    If intLen% = 3 Or intLen% > 4 Then
        DateCheck% = 0
        Exit Function
    End If
    If S1$ Like String$(intLen%, "#") Then
        intYear% = CInt(S1$)
    Else
        DateCheck% = 0
        Exit Function
    End If
    
    S1$ = Trim$(Mon$)
    intLen% = CInt(Len(S1$))
    If S1$ Like String$(intLen%, "#") Then
        intMonth% = CInt(S1$)
    Else
        DateCheck% = 0
        Exit Function
    End If
    
    S1$ = Trim$(DY$)
    intLen% = CInt(Len(S1$))
    If S1$ Like String$(intLen%, "#") Then
        intDay% = CInt(S1$)
    Else
        DateCheck% = 0
        Exit Function
    End If
    
    If (intYear% >= 0 And intYear% <= 99) Or intYear% >= 1994 Then
        If intMonth% >= 0 And intMonth% <= 12 Then
            If intDay% >= 0 And intDay% <= 31 Then
                If (intYear% Mod 4) = 0 Then
                    If intMonth% = 2 And intDay% >= 30 Then
                        DateCheck% = 0
                        Exit Function
                    End If
                Else
                    If intMonth% = 2 And intDay% >= 29 Then
                        DateCheck% = 0
                        Exit Function
                    End If
                End If
                DateCheck% = I2%
                Exit Function
            End If
        End If
    End If
    
    DateCheck% = 0
    
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： DateCheck
' 機能：   引き渡された文字列群が時刻として有効かどうかを調べる
' 説明：
'   [引数]
'       Hou,Min,Sec : チェックする時刻
'   [戻り値]
'       1 : OK
'       0 : NG
'   呼出例：I% = TimeCheck("23","59","0")  この時、I% は 1 である。
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function TimeCheck(ByRef Hou As String, ByRef Min As String, _
        ByRef Sec As String) As Integer
    
    Dim I1      As Integer
    Dim I2      As Integer
    Dim intLen  As Integer
    Dim intHou  As Integer
    Dim intMin  As Integer
    Dim intSec  As Integer
    Dim S1      As String
    '
    I2% = 1
    I1% = 1
    S1$ = Trim$(Hou$)
    intLen% = CInt(Len(S1$))
    If S1$ Like String$(intLen%, "#") Then
        intHou% = CInt(S1$)
    Else
        TimeCheck% = 0
        Exit Function
    End If
    
    S1$ = Trim$(Min$)
    intLen% = CInt(Len(S1$))
    If S1$ Like String$(intLen%, "#") Then
        intMin% = CInt(S1$)
    Else
        TimeCheck% = 0
        Exit Function
    End If
    
    S1$ = Trim$(Sec$)
    intLen% = CInt(Len(S1$))
    If S1$ Like String$(intLen%, "#") Then
        intSec% = CInt(S1$)
    Else
        TimeCheck% = 0
        Exit Function
    End If
    If intHou% >= 0 And intHou% <= 23 Then
        If intMin% >= 0 And intMin% <= 59 Then
            If intSec% >= 0 And intSec% <= 59 Then
                TimeCheck% = I2%
                Exit Function
            End If
        End If
    End If
    
    TimeCheck% = 0
    
End Function





