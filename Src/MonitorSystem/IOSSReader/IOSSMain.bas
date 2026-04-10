Attribute VB_Name = "IOSSMain"
Option Explicit

Private Const DEF_MAIN_DIR          As String = "D:\Scientech\"
Private Const DEF_SUB_DIR           As String = "Regist300\"    ' allen new 20191111         '   "K018040217\"
' Ins. 2015/10/01 by Y.Tanabe ***>
Private Const SYS_DATABASE_DIR      As String = "DATA\IOSSReader\"
' <***
Private Const DEF_LOG_DIR           As String = DEF_MAIN_DIR & DEF_SUB_DIR & "Logs\"
Private Const DEF_LINECTRLLOG_DIR   As String = DEF_LOG_DIR & "MonitorSystem\"
Private Const DEF_READERLOG_DIR     As String = DEF_LINECTRLLOG_DIR & "ReaderHisLog\"
Private Const DEF_INFILE            As String = "MonitorToIOSS.dat" ' MonitorSystem → IOSSRead
Private Const DEF_OUTFILE           As String = "IOSSToMonitor.dat" ' IOSSRead → MonitorSystem
Private Const DEF_LOGFILE           As String = "ReaderLog.dat"
Private Const DEF_WID110            As String = "WID110"
Private Const DEF_DMG100            As String = "DMG100"

Public Sub Main()

    Dim intFreeFile     As Integer  ' ファイル番号格納用
    Dim lngAns          As Long
    Dim strReaderType   As String
    Dim strIpAddress    As String
    Dim strRWFile       As String
    Dim strImageFile    As String
    Dim strResult       As String
    Dim strCode         As String
    Dim strErr          As String
    Dim strTemp         As String

    ' 受け渡しファイル(MonitorSystem → IOSSRead)をリード
    strRWFile = DEF_MAIN_DIR & DEF_SUB_DIR & SYS_DATABASE_DIR & DEF_INFILE
    intFreeFile = FreeFile
    Open strRWFile For Input As #intFreeFile
    Line Input #intFreeFile, strTemp
    strReaderType = strTemp             ' タイプ
    Line Input #intFreeFile, strTemp
    strIpAddress = strTemp              ' IPアドレス
    Line Input #intFreeFile, strTemp
    strImageFile = strTemp              ' 画像ファイル名
    Close #intFreeFile
    ' ファイルは便宜上削除しない
'    Call Kill(strRWFile)
    ' リーダー判別
    If strReaderType = DEF_WID110 Then
        lngAns = fncWID110(strCode, strIpAddress, strImageFile)
    ElseIf strReaderType = DEF_DMG100 Then
        lngAns = fncDMG100(strCode, strIpAddress, strImageFile)
    End If

    ' 受け渡しファイル(IOSSRead → MonitorSystem)を作成
    strRWFile = DEF_MAIN_DIR & DEF_SUB_DIR & SYS_DATABASE_DIR & DEF_OUTFILE
    intFreeFile = FreeFile
    Open strRWFile For Output As #intFreeFile
    If lngAns = 0 Then
        strResult = "OK"
    Else
        strResult = "NG"
    End If

    Print #intFreeFile, strResult   ' 結果
    Print #intFreeFile, strCode     ' QRコード
    Close #intFreeFile

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncWID110
' 機  能：WID110よりQRコードを取得する(IOSSタイプ)
' 引  数：strCode      : QRコード(ByRef)
'         strImageFile : イメージファイル名_
' 戻り値：Long 　      : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Function fncWID110(ByRef strCode As String, _
                           ByVal strIpAddress As String, _
                           ByVal strImageFile As String) As Long

    Dim lngRet  As Long
    Dim strConf As String
    Dim clsWID  As WID110
    
    Call fncLog("IOSSMain.Start")

    Call Err.Clear
    On Error GoTo ExitFunc

    lngRet = -1
    ' オブジェクト作成
    Set clsWID = New WID110
    With clsWID
        Call fncLog("IOSSMain.CreateDll")
        If .CreateDll = True Then
            ' オブジェクト作成失敗
            GoTo ExitFunc
        End If
        Call fncLog("IOSSMain.Init")
        If .Init(strIpAddress) = True Then
            ' 通信失敗
            GoTo ExitFunc
        End If
        Call fncLog("IOSSMain.ProcessRead")
        If .ProcessRead = True Then
            ' 撮像失敗
            GoTo ExitFunc
        End If
        Call fncLog("IOSSMain.GetImage")
        If .ProcessGetImage(strImageFile) = True Then
            ' 画像取得失敗
            GoTo ExitFunc
        End If
        Call fncLog("IOSSMain.GetWaferCode")
        If .GetWaferCode = True Then
            ' コード取得失敗
            GoTo ExitFunc
        End If
        strCode = .OCRcode  ' OCRコード
    End With
    lngRet = 0

ExitFunc:
    If lngRet <> 0 Then
        Call fncLog("IOSSMain.fncWID110-NG : " & clsWID.Func & " " & Trim(CStr(clsWID.ErrNo)) & ":" & clsWID.ErrStr)
    Else
        Call fncLog("IOSSMain.fncWID110-OK : " & strCode)
    End If
    fncWID110 = lngRet
    clsWID.DestroyDll
    Set clsWID = Nothing
    Call fncLog("IOSSMain.End")
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncDMG100
' 機  能：DMG100よりQRコードを取得する(IOSSタイプ)
' 引  数：strCode      : QRコード(ByRef)
'         strImageFile : イメージファイル名_
' 戻り値：Long 　      : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Function fncDMG100(ByRef strCode As String, _
                           ByVal strIpAddress As String, _
                           ByVal strImageFile As String) As Long

    Dim lngRet  As Long
    Dim strConf As String
    Dim clsDMG  As DMG100

    Call Err.Clear
    On Error GoTo ExitFunc

    lngRet = -1
    ' オブジェクト作成
    Set clsDMG = New DMG100
    With clsDMG
        If .CreateDll = True Then
            ' オブジェクト作成失敗
            GoTo ExitFunc
        End If
        If .Init(strIpAddress) = True Then
            ' 通信失敗
            GoTo ExitFunc
        End If
        If .SwitchOverlay(0) = True Then
            ' ｵｰﾊﾞｰﾚｲOFF失敗
            GoTo ExitFunc
        End If
        If .ProcessRead = True Then
            ' 撮像失敗
            GoTo ExitFunc
        End If
        If .ProcessGetImage(strImageFile) = True Then
            ' 画像取得失敗
            GoTo ExitFunc
        End If
        If .GetQRCode = True Then
            ' コード取得失敗
            GoTo ExitFunc
        End If
        strCode = .QRcode   ' QRコード
    End With
    lngRet = 0

ExitFunc:
    If lngRet <> 0 Then
        Call fncLog("IOSSMain.fncDMG100-NG : " & clsDMG.Func & " " & Trim(CStr(clsDMG.ErrNo)) & ":" & clsDMG.ErrStr)
    Else
        Call fncLog("IOSSMain.fncDMG100-OK : " & strCode)
    End If
    fncDMG100 = lngRet
    clsDMG.DestroyDll
    Set clsDMG = Nothing

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncLog
' 機  能：ログを出力する
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub fncLog(ByVal strLog As String)

    Dim intFreeFile As Integer  ' ファイル番号格納用
    Dim strDate     As String
    Dim strTime     As String
    Dim strMkFolder As String
    Dim strRWFile   As String
    Dim strWrite    As String

    strDate = Format(Now(), "yyyymmdd")
    strTime = Format(Now(), "hh:nn:ss")
    ' フォルダは1階層ずつ作成
    strMkFolder = Left(DEF_READERLOG_DIR, Len(DEF_READERLOG_DIR) - 1)
    If Dir(strMkFolder, vbDirectory) = "" Then
        ' フォルダ作成
         Call MkDir(strMkFolder)
    End If
    strMkFolder = strMkFolder & "\" & strDate
    If Dir(strMkFolder, vbDirectory) = "" Then
        ' フォルダ作成
         Call MkDir(strMkFolder)
    End If
    strWrite = Replace(strLog, Chr$(10) & Chr$(0), "")
    ' ログファイルを作成
    strRWFile = strMkFolder & "\" & DEF_LOGFILE
    intFreeFile = FreeFile
    Open strRWFile For Append As #intFreeFile
    Print #intFreeFile, strTime & " " & strWrite
    Close #intFreeFile

End Sub
