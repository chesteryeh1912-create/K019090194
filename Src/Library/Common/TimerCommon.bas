Attribute VB_Name = "TimerCommonModule"
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           TimerCommonModule    TimerCommon.bas
'
'           タイマー操作に関する標準関数Module
'
'
'                               First Revision  Hideharu Tozawa  1999/09/18
'                               5th   Revision  Hideharu Tozawa  2002/08/02
'
' =============================================================================
Option Explicit

'==================================================================
' 指定 Timer-Area を Close する
'==================================================================
Public Sub IntTimerClose(uTimer As IntervalTimerType)
    
    uTimer.IntTimerFlag% = 0
    
End Sub

'==================================================================
' 空き Timer-Area を 収得する
'==================================================================
Public Function IntTimerFreeGet(uTimer() As IntervalTimerType) As Integer
    '
    Dim Ip1     As Integer
    Dim I1      As Integer
    '
    I1% = 0
    For Ip1% = 1 To UBound(uTimer)
        If uTimer(Ip1%).IntTimerFlag% = 0 Then
            I1% = Ip1%: Exit For
        End If
    Next Ip1%
    '
    IntTimerFreeGet% = I1%
    '
End Function

'==================================================================
' 指定 Timer-Area を Open する. Time-Up 値を設定する.
'==================================================================
Public Sub IntTimerOpen(uTimer As IntervalTimerType, nMaxTime As Integer)
    '
    Dim wI          As Long
    Dim Lnowval     As Long
    '
    wI& = GetTickCount&()
    Lnowval& = CLng((wI& And &H7FFFFFFF) \ 100&)
    '
    ' Timer 初期化
    uTimer.IntTimerFlag% = 1            ' Timer On
    uTimer.IntTimerMax% = nMaxTime%     ' Timer Limit Set
    uTimer.IntTimerUp% = 0              ' 1: Time-Up
    uTimer.IntTimerNow% = 0             ' Now Count
    uTimer.IntTimerValue& = Lnowval&    ' Now Timer Value
    
End Sub

'==================================================================
' Open された Area の Time-Up を 監視する
'       この関数は，0.1Sec 以下の周期で Call して下さい.
'==================================================================
Public Sub IntTimerControl(uTimer() As IntervalTimerType)
    '
    Dim Ip1         As Integer
    Dim wI          As Long
    Dim Lnowval     As Long
    Dim Lval        As Long
    '
    ' 現在のTimer値の収得
    wI& = GetTickCount&()
    Lnowval& = CLng((wI& And &H7FFFFFFF) \ 100&)
    '
    For Ip1% = 1 To UBound(uTimer)
        If uTimer(Ip1%).IntTimerFlag% = 1 Then
            ' Count値を設定する
            If Lnowval& >= uTimer(Ip1%).IntTimerValue& Then
                Lval& = Lnowval& - uTimer(Ip1%).IntTimerValue&
            Else
                Lval& = ((&H7FFFFFFF \ 100&) - uTimer(Ip1%).IntTimerValue&) + Lnowval&
            End If
            ' 16Bitで Over-Flow しないようにする
            If Lval& > &H7FFF Then Lval& = &H7FFF
            '
            ' 最大値を Over したら Up ﾌﾗｸﾞをｾｯﾄする.
            uTimer(Ip1%).IntTimerNow% = CInt(Lval&)
            If uTimer(Ip1%).IntTimerNow% >= uTimer(Ip1%).IntTimerMax% Then
                uTimer(Ip1%).IntTimerUp% = 1
            End If
        End If
    Next Ip1%

End Sub

'==================================================================
' 全Timer-Area を Close する
'==================================================================
Public Sub IntTimerReset(uTimer() As IntervalTimerType)
    
    Dim Ip1     As Integer
    '
    For Ip1% = 1 To UBound(uTimer)
        uTimer(Ip1%).IntTimerFlag% = 0
    Next Ip1%
End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： CheckWaitTimer
' 機能：   ﾘﾐｯﾄﾁｪｯｸを行う関数
' 説明：
'  [引数]
'        lngSetTime : 基準値（GetNowTimerで取得した値）
'        intLimit   : ﾘﾐｯﾄ値 (単位 *.*秒）
'  [戻り値]
'        1 = ﾘﾐｯﾄｵｰﾊﾞｰ
'        0 = まだ
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CheckWaitTimer(ByVal lngSetTime As Long, ByVal intLimit As Integer) As Integer
    '
    Dim lngNowTime  As Long
    Dim lngTime     As Long
    '
    CheckWaitTimer = 0
    '
    lngNowTime& = (GetTickCount&() And &H7FFFFFFF) \ 100&
    If lngNowTime& >= lngSetTime& Then
        lngTime& = lngNowTime& - lngSetTime&
    Else
        lngTime& = ((&H7FFFFFFF \ 100&) - lngSetTime&) + lngNowTime&
    End If
    If lngTime& > CLng(intLimit%) Then _
        CheckWaitTimer = 1
    '
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： CheckWaitTimerLong
' 機能：   ﾘﾐｯﾄﾁｪｯｸを行う関数
' 説明：
'  [引数]
'        lngSetTime : 基準値（GetNowTimerで取得した値）
'        lngLimit   : ﾘﾐｯﾄ値 (単位 *.*秒）
'  [戻り値]
'        1 = ﾘﾐｯﾄｵｰﾊﾞｰ
'        0 = まだ
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CheckWaitTimerLong(ByVal lngSetTime As Long, ByVal lngLimit As Long) As Integer
    '
    Dim lngNowTime  As Long
    Dim lngTime     As Long
    '
    CheckWaitTimerLong = 0
    '
    lngNowTime& = (GetTickCount&() And &H7FFFFFFF) \ 100&
    If lngNowTime& >= lngSetTime& Then
        lngTime& = lngNowTime& - lngSetTime&
    Else
        lngTime& = ((&H7FFFFFFF \ 100&) - lngSetTime&) + lngNowTime&
    End If
    If lngTime& > lngLimit& Then CheckWaitTimerLong = 1
    '
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： CheckWaitCount
' 機能：   ﾘﾐｯﾄ回数判定を行う関数
' 説明：
'  [引数]
'        lngSetTime : 基準値（GetNowTimerで取得した値）
'        intLimit   : ﾘﾐｯﾄ値 (単位 *.*秒）
'  [戻り値]
'        ﾘﾐｯﾄｵｰﾊﾞｰ回数
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CheckWaitCount(ByVal lngSetTime As Long, ByVal intLimit As Integer) As Long
    '
    Dim lngNowTime  As Long
    Dim lngTime     As Long
    '
    CheckWaitCount = 0
    '
    lngNowTime& = (GetTickCount&() And &H7FFFFFFF) \ 100&
    If lngNowTime& >= lngSetTime& Then
        lngTime& = lngNowTime& - lngSetTime&
    Else
        lngTime& = ((&H7FFFFFFF \ 100&) - lngSetTime&) + lngNowTime&
    End If
    If lngTime& > CLng(intLimit%) Then
        CheckWaitCount& = (lngTime& \ CLng(intLimit%))
    Else
        CheckWaitCount& = 0&
    End If
    '
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： CheckWaitCountLong
' 機能：   ﾘﾐｯﾄ回数判定を行う関数
' 説明：
'  [引数]
'        lngSetTime : 基準値（GetNowTimerで取得した値）
'        lngLimit   : ﾘﾐｯﾄ値 (単位 *.*秒）
'  [戻り値]
'        ﾘﾐｯﾄｵｰﾊﾞｰ回数
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CheckWaitCountLong(ByVal lngSetTime As Long, ByVal lngLimit As Long) As Long
    '
    Dim lngNowTime  As Long
    Dim lngTime     As Long
    '
    CheckWaitCountLong& = 0&
    '
    lngNowTime& = (GetTickCount&() And &H7FFFFFFF) \ 100&
    If lngNowTime& >= lngSetTime& Then
        lngTime& = lngNowTime& - lngSetTime&
    Else
        lngTime& = ((&H7FFFFFFF \ 100&) - lngSetTime&) + lngNowTime&
    End If
    If lngTime& > lngLimit& Then
        CheckWaitCountLong& = (lngTime& \ lngLimit&)
    Else
        CheckWaitCountLong& = 0&
    End If
    '
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： getNextTimer
' 機能：   目的の時間からInterval時間経過した時間を算出する
' 説明：
'  [引数]
'        lngSetTime     : 基準Point値（GetNowTimerで取得した値）
'        lngInterval    : 次回Point値 (単位 *.*秒）
'  [戻り値]
'        ﾘﾐｯﾄｵｰﾊﾞｰ回数
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function getNextTimer( _
    ByVal lngSetTime As Long, ByVal lngInterval As Long) As Long

    Dim lngNextTime As Long

    lngNextTime& = lngSetTime& + lngInterval&
    If lngNextTime& > (&H7FFFFFFF \ 100&) Then
        lngNextTime& = lngNextTime& - (&H7FFFFFFF \ 100&)
    End If

    getNextTimer& = lngNextTime&

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： getNextTimer
' 機能：   目的の時間からInterval時間がTimeupしたかどうか
' 説明：
'  [引数]
'        lngSetTime     : 基準Point値（GetNowTimerで取得した値）
'        lngInterval    : 次回Point値 (単位 *.*秒）
'  [戻り値]
'        ﾘﾐｯﾄｵｰﾊﾞｰ回数
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function getWaitTimerLong( _
    ByVal lngSetTime As Long, ByVal lngPassedTime As Long, _
    ByVal lngInterval As Long) As Integer

    Dim lngTime As Long

    getWaitTimerLong% = 0

    If lngPassedTime& >= lngSetTime& Then
        lngTime& = lngPassedTime& - lngSetTime&
    Else
        lngTime& = ((&H7FFFFFFF \ 100&) - lngSetTime&) + lngPassedTime&
    End If
    If lngTime& > lngInterval& Then getWaitTimerLong% = 1

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetNowTimer
' 機能：   ｼｽﾃﾑ起動後の現在の経過時間を返す（単位 *.*秒）
' 説明：
'  [戻り値]
'        秒
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetNowTimer() As Long
     GetNowTimer& = (GetTickCount() And &H7FFFFFFF) \ 100&
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetTimeSpan
' 機能：   ｽﾀｰﾄ 指定呼び出し後の経過時間を取得
' 説明：
'   [引数]
'       SpanTimeStart : 計測開始
'       SpanTimeGet   : 経過時間の取得
'   [戻り値]
'       秒
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetTimeSpan(Optional eMode As eSpanParam = SpanTimeGet) As Long
    
    Static slngOldTime  As Long
    Static slngNewTime  As Long
    Dim lngADSTIme      As Long
    '
    If eMode = SpanTimeGet Then            ' ｽﾊﾟﾝ要求か？
        slngNewTime& = GetTickCount()       ' 今回の時間を生成
        If (-100& <= slngNewTime& And slngNewTime& <= 100&) Then
            slngNewTime& = 0&
        End If
        slngNewTime& = (slngNewTime& \ 100&)
        If slngNewTime& < 0& Then
            slngNewTime& = slngNewTime& + CLng(42949672)
        End If
        If slngNewTime& <> slngOldTime& Then
            If slngNewTime& > slngOldTime& Then
                lngADSTIme& = slngNewTime& - slngOldTime&
            Else
                lngADSTIme& = slngOldTime& - slngNewTime&
            End If
        Else
            lngADSTIme& = 0&
        End If
    Else ' 初回 (START)
        slngOldTime& = GetTickCount()       ' 次回の為の記憶を生成
        If (-100& <= slngNewTime& And slngNewTime& <= 100&) Then
            slngNewTime& = 0&
        End If
        slngOldTime& = (slngOldTime& \ 100&)
        If slngOldTime& < 0& Then
            slngOldTime& = slngOldTime& + 42949672
        End If
        lngADSTIme& = 0&                    ' 初回は 0 を返す。
    End If
    If lngADSTIme& > 1200& Then _
        lngADSTIme& = 1200&
        
    GetTimeSpan = lngADSTIme&

End Function

Public Function GetSecToHouMin(LSec As Long, IDir As Integer) As String
    '
    Dim Lx1     As Long
    Dim LHou    As Long
    Dim LMin    As Long
    Dim S1      As String
    '
    Lx1& = LSec&                    ' Work Copy
    LHou& = (Lx1& \ 3600&)       ' 時間の計算
    LMin& = Lx1& Mod 3600&          ' 秒  の計算
    S1$ = Trim$(Str$(LHou&))        ' 時間を文字列に変換
    If IDir% = 0 Then
        ' 時:分 表示
        S1$ = S1$ & ":" & Right$("00" & Trim$(Str$(LMin&)), 2)
    End If
    '
    GetSecToHouMin$ = S1$
    '
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetlngSecfromHouMinSec
' 機能：   時分を秒に変換
' 説明：
'   [引数]
'       lngHouMinSec : hhmmss
'
'   [戻り値]
'       秒(Lng値)
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetlngSecfromHouMinSec( _
    ByVal strHouMinSec As String) As Long

    Dim lngHh           As Long
    Dim lngMm           As Long
    Dim lngSs           As Long
    Dim lngRetSec       As Long
    Dim strHh           As String
    Dim strMM           As String
    Dim strSs           As String

    lngRetSec& = 0&

    If DegitCheckTimCom%(strHouMinSec$) = 1 And Len(strHouMinSec$) <= 6 Then

        strHouMinSec$ = Right$(String$(6, "0") & Trim$(strHouMinSec$), 6)

        strHh$ = Left$(strHouMinSec$, 2)
        strMM$ = Mid$(strHouMinSec$, 3, 2)
        strSs$ = Right$(strHouMinSec$, 2)
        lngHh& = CLng(strHh$)
        lngMm& = CLng(strMM$)
        lngSs& = CLng(strSs$)

        lngRetSec& = (lngHh& * 3600&) + (lngMm& * 60&) + lngSs&

    End If

    GetlngSecfromHouMinSec& = lngRetSec&

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetstrHouMinSecfromSec
' 機能：   秒を時分秒に変換
' 説明：
'   [引数]
'       lngHouMinSec : 0 ～ 359999
'
'   [戻り値]
'       秒(Lng値)
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetstrHouMinSecfromSec( _
    ByVal lngHouMinSec As Long) As String

    Dim lngSecond       As Long
    Dim lngHh           As Long
    Dim lngMm           As Long
    Dim lngSs           As Long
    Dim strHhMmSs       As String

    lngSecond& = lngHouMinSec&

    If lngHouMinSec& < 359999 Then
        lngHh& = (lngSecond& \ 3600&)               ' 時の計算
        lngSecond& = lngSecond& - (lngHh& * 3600&)  '
        lngMm& = (lngSecond& \ 60&)                 ' 分の計算
        lngSecond& = lngSecond& - (lngMm& * 60&)    '
        lngSs& = lngSecond&                         ' 秒の計算
    Else
        lngHh& = 99&                                ' 時の計算
        lngMm& = 59&                                ' 分の計算
        lngSs& = 59&                                ' 秒の計算
    End If

    strHhMmSs$ _
        = Format$(lngHh&, "00") & ":" _
        & Format$(lngMm&, "00") & ":" _
        & Format$(lngSs&, "00")

    GetstrHouMinSecfromSec$ = strHhMmSs$

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetMinToHouMin
' 機能：   分を時分の文字列に変換
' 説明：
'   [引数]
'      lngMin : 分
'      eflg   : cnvMinToHH    分を時間に変換
'             : cnvMinToHHMM  分を時分に変換
'   [戻り値]
'      cnvMinToHHの場合   : 時（分は切り捨て） 例 "11" 11時
'      cnvMinToHHMMの場合 : 時分  例 "11:20" 11時20分
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetMinToHouMin(ByVal lngMin As Long, ByVal eflg As eMinToHouMinParam) As String
    '
    Dim lngH        As Long
    Dim lngM        As Long
    Dim strString   As String
    '
    lngH& = (lngMin& \ 60)              ' 時間の計算
    strString$ = Trim$(Str$(lngH&))     ' 時間を文字列に変換
    If eflg = cnvMinToHHMM Then
        ' 時:分 に変換
        lngM& = lngMin& Mod 60&            ' 秒  の計算
        strString$ = strString$ & ":" & Right$("00" & Trim$(Str$(lngM&)), 2)
    End If
    
    GetMinToHouMin$ = strString$

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetPassageTime
' 機能：   引数間の時間差を求める（最大 ２４時間まで）
' 説明：
'   [引数]
'      strStartTime : 基準となる時刻         （例： "102002" 10時20分02秒）
'      strNowTime   : 現在又は、経過後の時刻 （例： "134502" 13時45分02秒）
'   [戻値]
'      例： strStartTime = "102002" 10時20分02秒
'           strNowTime   = "134502" 13時45分02秒
'      答え：
'           Result = (String) "032500" 3時間25分00秒 と返す
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetPassageTime(ByVal strStartTime As String, ByVal strNowTime As String) As String
    
    Dim lngHour         As Long
    Dim lngMin          As Long
    Dim lngSec          As Long
    Dim lngTotalTime    As Long
    Dim lngStartTime    As Long
    Dim lngNowTime      As Long
    Dim strResult       As String
    '
    ' 引数チェック
    If Len(strNowTime) <> 6 Or Len(strStartTime) <> 6 Then
        GetPassageTime$ = "000000"
        Exit Function
    End If
    ' ｽﾀｰﾄ時刻（基準時間）を秒単位に直す
    lngHour = CLng("0" & Mid$(strStartTime, 1, 2))
    lngMin = CLng("0" & Mid$(strStartTime, 3, 2))
    lngSec = CLng("0" & Mid$(strStartTime, 5, 2))
    lngStartTime& = (lngHour * 3600&) + (lngMin * 60&) + lngSec
    '
    ' 現在または、経過時刻を秒単位に直す
    lngHour = CLng("0" & Mid$(strNowTime, 1, 2))
    lngMin = CLng("0" & Mid$(strNowTime, 3, 2))
    lngSec = CLng("0" & Mid$(strNowTime, 5, 2))
    lngNowTime& = (lngHour * 3600&) + (lngMin * 60&) + lngSec
    '
    lngHour = 0&: lngMin = 0&: lngSec = 0&
    If lngStartTime& = lngNowTime& Then
        ' 時間が同じなら 1日経過した
        lngTotalTime& = 86400               ' 24 時間
    ElseIf lngNowTime& > lngStartTime& Then
        ' 現在（経過時刻）が大きければ
        ' 経過時刻－ｽﾀｰﾄ時刻
        lngTotalTime& = lngNowTime& - lngStartTime&
    Else
        ' 基準時間が大きければ
        ' 経過時刻 ＋ （２４時間 － 基準時刻）
        lngTotalTime& = lngNowTime& + (86400 - lngStartTime&)
    End If
    '
    If lngTotalTime& >= 3600& Then       ' 1時間より大きければ
        lngHour& = lngTotalTime& \ 3600
        lngTotalTime& = lngTotalTime& - (lngHour& * 3600&)
    End If
    '
    If lngTotalTime& >= 60& Then         ' １分より大きければ
        lngMin& = lngTotalTime& \ 60&
        lngTotalTime& = lngTotalTime& - (lngMin& * 60&)
    End If
    '
    lngSec& = lngTotalTime&
    ' 文字列に変換
    strResult$ = Right$("00" & Trim$(Str$(lngHour&)), 2) & _
                    Right$("00" & Trim$(Str$(lngMin&)), 2) & _
                        Right$("00" & Trim$(Str$(lngSec&)), 2)
    '
    GetPassageTime$ = strResult$

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetTimeFuture
' 機能：   基準時刻から指定された時刻分を加算し、時刻を求める
' 説明：
'  [引数]
'         strFuture    : "HH:MM:SS"   時間（99:99:99まで）加算時刻
'         strStartDate : "YYYY/MM/DD" 日付                基準日付
'         strStartTime : "HH:MM:SS"   時間                基準時刻
'  [戻値]
'         strFutureDate: "YYYY/MM/DD" 日付                加算後の日付
'         strFutureTime: "HH:MM:SS"   時間                加算後の時刻
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub GetTimeFuture(ByVal strFuture As String, _
                         ByVal strStartDate As String, ByVal strStartTime As String, _
                         ByRef strFutureDate As String, ByRef strFutureTime As String)
    '
    Dim intHalfHour As Integer
    Dim intModTime  As Integer
    Dim strDateTime As String
    Dim strModTime  As String
    Dim vntStart    As Variant
    Dim vntDate     As Variant
    Dim vntTime     As Variant
    '
    ' 開始時間をﾊﾞﾘｱﾝﾄ型（Date型）で取得
    vntStart = DateValue(strStartDate$) + TimeValue(strStartTime$)      ' 開始 日付.時刻
    
    ' TimeValue関数が １２時間仕様の為
    ' １２時間で演算する
    intHalfHour% = CInt("0" & Trim$(Mid$(strFuture$, 1, 2))) \ 12      ' 時間を抽出
    intModTime% = CInt("0" & Trim$(Mid$(strFuture$, 1, 2))) Mod 12    ' 余りを抽出
    strModTime$ = Right$("00" & Trim$(Str$(intModTime%)), 2) & Mid$(strFuture$, 3, 6)
    
    ' 得た時間・分・秒をﾊﾞﾘｱﾝﾄ型（Date型）に変換
    vntDate = TimeValue("12:00:00") * intHalfHour%
    vntDate = vntDate + TimeValue(strModTime$)
    
    ' ｽﾀｰﾄ時間に加算し日付と時間を取出す
    vntTime = vntStart + vntDate
    strDateTime$ = Format$(vntTime, "yyyy/mm/dd hh:mm:ss")
    strFutureDate$ = Left$(strDateTime$, 10)    ' 日付
    strFutureTime$ = Right$(strDateTime$, 8)    ' 時間

End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： DegitCheckTimCom
' 機能：   引き渡された文字列が数字（１０進）かどうかを調べる
' 説明：
'   [引数]
'       strString : ﾁｪｯｸする文字列
'   [戻り値]
'       1 : 数字の場合
'       0 : 数字以外の文字がある場合
' 注, StringCommonModuleのDegitCheckと同一処理の関数です。
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DegitCheckTimCom(ByVal strString As String) As Integer
    '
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
    
    DegitCheckTimCom% = intResult%
    '
End Function
