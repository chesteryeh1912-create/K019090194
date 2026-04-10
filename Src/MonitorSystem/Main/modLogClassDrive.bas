Attribute VB_Name = "modLogClassDrive"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：旧ﾛｸﾞ互換機能提供ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：modLogClassDrive.bas
' ﾌｧｲﾙの説明：旧仕様のﾛｸﾞﾓｼﾞｭｰﾙの利用関数群をまとめたものである
'
'                       FirstRev.   2009/04/02 By T.Tometsuka. 設計
'                       Rev 00      2009/04/02 By T.TOmetsuka. ﾘﾘｰｽ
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
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mclsLog1        As EventsLogClass       ' ﾛｸﾞﾕﾆｯﾄ その1
Private mclsLog2        As EventsLogClass       ' ﾛｸﾞﾕﾆｯﾄ その2
' fix_op ↓以降、増やしたければ同じ考え方でどうぞ。
'
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：subInitEventLog
' 機  能：ﾛｸﾞﾕﾆｯﾄを初期化する
' 引  数：Integer : ﾕﾆｯﾄ番号
'         String  : ﾀｲﾄﾙ文字
'         String  : ﾛｸﾞﾌｧｲﾙへのﾌﾙﾊﾟｽ
'         Integer : 履歴ﾌｧｲﾙ数 (1～99)
'         Long    : 1ﾌｧｲﾙのﾚｺｰﾄﾞ数 (1000～99999)
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub subInitEventLog(ByVal intLogNum As Integer, _
                           ByVal strTitle As String, _
                           ByVal strLogFileName As String, _
                           ByVal intHistoryMax As Integer, _
                           ByVal lngRecordMax As Long)

    Dim pOpal       As New OpalClass
    Dim strPath     As String
    Dim strFile     As String

    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    If Not pOpal.ExtractFilePath(strLogFileName, strPath, strFile) Then
        ' ﾌｫﾙﾀﾞ名とﾌｧｲﾙ名に分離できないﾌｧｲﾙ名
        Exit Sub
    End If
    
    If strPath = "" Or strFile = "" Then
        ' 不正なﾌｫﾙﾀﾞかﾌｧｲﾙ
        Exit Sub
    End If

    If Not pOpal.DirectoryExists(strPath) Then
        ' 指定ﾌｫﾙﾀﾞなし
        Exit Sub
    End If
    
    If intHistoryMax < 1 Then
        ' 履歴数過少
        Exit Sub
    End If
    
    If lngRecordMax < 1000& Or 99999 < lngRecordMax Then
        ' ﾚｺｰﾄﾞ数範囲外
        Exit Sub
    End If
    
    Select Case intLogNum
        
        Case 1
            Set mclsLog1 = New EventsLogClass
            With mclsLog1
                .LogPathName = strPath & "\"
                .LogFileName = strFile
                .HistoryMax = intHistoryMax
                .LogLabel = "Log List."
                .RecordMax = lngRecordMax
                .TitleText = strTitle
                .LogMSec = True
                Call .LogStart
                Call .EventLogPut("LogStart By modLogClassDrive.subInitEventLog.", False)
            End With

        Case 2
            Set mclsLog2 = New EventsLogClass
            With mclsLog2
                .LogPathName = strPath & "\"
                .LogFileName = strFile
                .HistoryMax = intHistoryMax
                .LogLabel = "Log List."
                .RecordMax = lngRecordMax
                .TitleText = strTitle
                Call .LogStart
                Call .EventLogPut("LogStart By modLogClassDrive.subInitEventLog.", False)
            End With

        ' fix_op ↓以降、増やしたければ同じ考え方でどうぞ。
        'Case n
        
    End Select
    
ExitFunc:
    On Error GoTo 0
Exit Sub

ErrFunc:
    If pOpal.CheckIdeMode Then
        ' ﾛｸﾞ初期化時にｴﾗｰ出てますよ？
        Stop
    End If
GoTo ExitFunc

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：subLocalLogPrint
' 機  能：ﾛｸﾞを書き込む
' 引  数：String  : ﾛｸﾞ文字
'         Boolean : ｵﾌﾟｼｮﾝ、ﾏｰｸﾌﾗｸﾞ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub subLocalLogPrint(strLog As String, Optional blnFlag As Boolean = False)

    ' ログ有無判定
    If Not SYS_EQSTEPLOG_ENABLE Then Exit Sub

    Call zsubLogPrint(SYS_EQSTEPLOGNUM, strLog, blnFlag)

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：subLocalLogPrintER
' 機  能：ﾛｸﾞを書き込む
' 引  数：String  : ﾛｸﾞ文字
'         Boolean : ｵﾌﾟｼｮﾝ、ﾏｰｸﾌﾗｸﾞ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub subLocalLogPrintER(strLog As String, Optional blnFlag As Boolean = False)

    ' ログ有無判定
    If Not SYS_EQONERRLOG_ENABLE Then Exit Sub

    Call zsubLogPrint(SYS_EQONERRLOGNUM, strLog, blnFlag)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：subLocalLogPrintAlways
' 機  能：無条件にﾛｸﾞを書き込む
' 引  数：String  : ﾛｸﾞ文字
'         Boolean : ｵﾌﾟｼｮﾝ、ﾏｰｸﾌﾗｸﾞ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub subLocalLogPrintAlways(strLog As String, Optional blnFlag As Boolean = False)

    ' 無条件書込みログ
    Call zsubLogPrint(SYS_EQSTEPLOGNUM, strLog, blnFlag)

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：subLocalLogPrintAlwaysER
' 機  能：無条件にﾛｸﾞを書き込む
' 引  数：String  : ﾛｸﾞ文字
'         Boolean : ｵﾌﾟｼｮﾝ、ﾏｰｸﾌﾗｸﾞ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub subLocalLogPrintAlwaysER(strLog As String, Optional blnFlag As Boolean = False)

    ' 無条件書込みログ
    Call zsubLogPrint(SYS_EQONERRLOGNUM, strLog, blnFlag)

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：subTermEventLog
' 機  能：ﾛｸﾞを停止する
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub subTermEventLog()

    Call zsubLogTerminate(SYS_EQSTEPLOGNUM)

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：subTermEventLogER
' 機  能：ﾛｸﾞを停止する
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub subTermEventLogER()

    Call zsubLogTerminate(SYS_EQONERRLOGNUM)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLogPrint
' 機  能：ﾛｸﾞを書き込む
' 引  数：Integer : ﾕﾆｯﾄ番号
'         String  : ﾛｸﾞ文字
'         Boolean : ｵﾌﾟｼｮﾝ、ﾏｰｸﾌﾗｸﾞ
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubLogPrint(ByVal intLogNum As Integer, ByVal strLog As String, Optional blnFlag As Boolean = False)


    Select Case intLogNum
    
        Case 1
            Call mclsLog1.EventLogPut(strLog, blnFlag)
        
        Case 2
            Call mclsLog2.EventLogPut(strLog, blnFlag)
        
        ' fix_op ↓以降、増やしたければ同じ考え方でどうぞ。
        'Case n
        
    End Select
                
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLogTerminate
' 機  能：ﾛｸﾞを停止する
' 引  数：Integer : ﾕﾆｯﾄ番号
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubLogTerminate(ByVal intLogNum As Integer)
    
    Select Case intLogNum
    
        Case 1
            Call mclsLog1.LogStop
            
        Case 2
            Call mclsLog2.LogStop
        
        ' fix_op ↓以降、増やしたければ同じ考え方でどうぞ。
        'Case n
        
    End Select
    
End Sub
