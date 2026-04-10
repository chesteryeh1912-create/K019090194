Attribute VB_Name = "IOSSControl"

' ===========================================================================
' ﾓｼﾞｭｰﾙ名称：IOSSControl
' ﾌｧｲﾙ正式名：IOSSControl.bas
' ﾌｧｲﾙの説明：ｳｪﾊｺｰﾄﾞの管理機能を提供するｸﾗｽ
' ===========================================================================
'
Option Explicit

Private Type SubFolderType
    strSubFolder    As String
    datDate         As Date
End Type

' ---------------------------------------------------------------------------
'  定数
' ---------------------------------------------------------------------------
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 外部提供用 列挙定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Enum E_IOSSReadType
    iossQRCode = 1
    iossWaferID
    iossFrameID
End Enum
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部宣言
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Const MDEF_INTERFACE_TIMEOUT    As Long = 5000  ' msec 読み込み要求OFF待ち時間
' Rep. 2015/12/03 by Y.Tanabe ***>
'Private Const MDEF_INTERFACE_TIMEOUT2   As Long = 15000 ' msec リード処理待ち時間
Private Const MDEF_INTERFACE_TIMEOUT2   As Long = 60000 ' msec リード処理待ち時間
' <***
Private Const START_INTERVAL            As Integer = 10 ' ファイルチェック間隔初期値　Ins. 2017/04/28 by Y.Tomita

Private m_intNo         As Integer
Private m_strImageFile  As String
Private m_iInterval     As Integer  ' ファイルチェック間隔 Ins. 2017/04/28 by Y.Tomita

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncIOSSRead
' 機  能：IOSS(WID110,DMG100)の読取動作を制御する
' 引  数：intLine : リーダー種類(ByVal)
'                   1=QR, 2=OCR(Wafar ID), 3=OCR(FrameID)
'         intStep : 処理ステップ(ByRef)
'         intTest : TEST画面からのリード(ByRef)
'                   1=QR, 2=OCR(Wafar ID)
' 戻り値：Long 　 : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncIOSSRead(ByVal intNo As Integer, _
                            ByRef intStep As Integer, _
                            ByRef intTest As Integer) As Long

    Dim blnRet          As Boolean
    Dim intReq          As Integer
    Dim intReqOld       As Integer
    Dim intSize         As Integer
    Dim intBatchNum     As Integer
    Dim intSlotNum      As Integer
    Dim intPortNum      As Integer
    Dim lngRet          As Long
    Dim lngAns          As Long
    Dim lngRes          As Long
    Dim lngValue1       As Long
    Dim lngValue2       As Long
    Dim strResult       As String
    Dim strReadData     As String
    Dim strPath         As String
    Dim strFile         As String
    Dim strTemp         As String
    Dim strLog          As String
    Dim strIpAddress    As String
    Dim strIOSSType     As String
    Dim strFrameID      As String
    Dim intMesNo        As Integer  ' Test画面用
    Dim intFreeFile     As Integer  ' ファイ?番?格納用
    Static lngTime      As Long     ' タイ?アウト用

    Dim strTempMess1    As String
    Dim strTempMess2    As String

    strLog = "fncIOSSRead"
    lngRet = 0

    Select Case intStep

        Case 0  ' 要?チェック
            intReq = fncGetOCRReadReq(intNo)
            intReqOld = fncGetOCRReadReq(intNo, True)

            ' QR/OCR の?ード要?は、同?に受け付けない
            ' PLCからの要??は、入力のON
            ' Test画面からの要??は、ボタ??下
            If (intReq <> 0 And intReqOld = 0) Or (intTest <> 0) Then

                ' Ins. 2015/11/05 by Y.Tanabe ***>
                If Dir(SYS_IOSSREAD_DIR$, vbDirectory) = "" Then
                    Call MkDir(SYS_IOSSREAD_DIR$)
                End If

                '----------タイ?アップlog出力(ここから)----------
                strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

                If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                    Call ServiceTimeUpWrite("File Kill Start", strTempMess1$ & " - " & strTempMess2$)
                End If

                strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"
                '----------タイ?アップlog出力log出力(ここまで)----------
                ' <***
                ' 受け渡しファイ?(IOSSRead → MonitorSystem)が?るときは削?する
                strFile = SYS_IOSSREAD_DIR$ & SYS_IOSSTOMONITOR

                If Dir(strFile) <> "" Then
                    Call Kill(strFile)
                End If

                '----------タイ?アップlog出力(ここから)----------
                strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

                If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                    Call ServiceTimeUpWrite("File Kill End", strTempMess1$ & " - " & strTempMess2$)
                End If

                strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

                '----------タイ?アップlog出力log出力(ここまで)----------
                If intTest <> 0 Then
                    m_intNo = intTest
                Else
                    m_intNo = intNo
                    ' Ins. 2015/11/12 by Y.Tanabe ***>
                    Call subClearReaderResult(intNo%)
                    ' <***
                End If
            
                intStep = intStep + 1
            End If
        
        Case 1  ' ?ード??

            If intNo <> m_intNo Then
                GoTo ExitFunc
            End If

            m_strImageFile = ""
            ' 画?ファイ?名作成
            Call subMakeImageFilename(m_strImageFile, intNo, intTest)
        
            Select Case intNo%

                Case E_IOSSReadType.iossQRCode, E_IOSSReadType.iossWaferID
                    strIOSSType$ = g_typSystemParam.typIOSS.strIOSSType(intNo%)     ' ?ーダータイプ
                    strIpAddress$ = g_typSystemParam.typIOSS.strIpAddress(intNo%)   ' IPアド?ス
                        
                Case E_IOSSReadType.iossFrameID
                    strIOSSType$ = g_typSystemParam.typIOSS.strIOSSType(intNo% - 1)   ' ?ーダータイプ
                    strIpAddress$ = g_typSystemParam.typIOSS.strIpAddress(intNo% - 1) ' IPアド?ス
            End Select
        
            '----------タイ?アップlog出力(ここから)----------
            strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

            If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                Call ServiceTimeUpWrite("File Make Start", strTempMess1$ & " - " & strTempMess2$)
            End If

            strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"
            '----------タイ?アップlog出力log出力(ここまで)----------
       
            ' 受け渡しファイ?(MonitorSystem → IOSSRead)を作成
            strFile = SYS_IOSSREAD_DIR$ & SYS_MONITORTOIOSS
            intFreeFile = FreeFile
            Open strFile For Output As #intFreeFile
            Print #intFreeFile, strIOSSType$        ' ?ーダータイプ
            Print #intFreeFile, strIpAddress$       ' IPアド?ス
            Print #intFreeFile, m_strImageFile      ' 画?ファイ?名
            Close #intFreeFile
            '----------タイ?アップlog出力(ここから)----------
            strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

            If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                Call ServiceTimeUpWrite("File Make End", strTempMess1$ & " - " & strTempMess2$)
            End If

            strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"
            '----------タイ?アップlog出力log出力(ここまで)----------
            lngTime = GetTickCount&() And &H7FFFFFFF
            ' 別プ?セス名(IOSSRead.exe)
            strPath = SYS_MAIN_DIR & SYS_SUB_DIR & SYS_EXE_DIR & SYS_IOSSREAD_NAME
            ' 別プ?セス起動！！
            '----------タイ?アップlog出力(ここから)----------
            strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

            If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                Call ServiceTimeUpWrite("Shell Start", strTempMess1$ & " - " & strTempMess2$)
            End If

            strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"
            '----------タイ?アップlog出力log出力(ここまで)----------
            Call Shell(strPath, vbHide)
            '----------タイ?アップlog出力(ここから)----------
            strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

            If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                Call ServiceTimeUpWrite("Shell END", strTempMess1$ & " - " & strTempMess2$)
            End If

            strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"
            '----------タイ?アップlog出力log出力(ここまで)----------
            intStep = intStep + 1
            m_iInterval = START_INTERVAL  'Ins. 2017/04/28 by Y.Tomita ***>
    
        Case 2  ' 画?ファイ?チェック
            '----------タイ?アップlog出力(ここから)----------
            strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

            If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                Call ServiceTimeUpWrite("FrameID Image Check Start", strTempMess1$ & " - " & strTempMess2$)
            End If

            strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

            '----------タイ?アップlog出力log出力(ここまで)----------
            If m_iInterval <= 0 Then   'Ins. 2017/04/28 by Y.Tomita
                If Dir(m_strImageFile) <> "" Then
                    lngTime = GetTickCount&() And &H7FFFFFFF
                    intStep = intStep + 1
                Else

                    If (((GetTickCount() And &H7FFFFFFF) - lngTime) And &H7FFFFFFF) >= MDEF_INTERFACE_TIMEOUT2 Then
                        ' Timeup
                        ' 画?ファイ?が無くても?ステップへ
                        lngTime = GetTickCount&() And &H7FFFFFFF
                        intStep = intStep + 1
                    Else
                        ' 待ち
                        m_iInterval = START_INTERVAL  'Ins. 2017/04/28 by Y.Tomita ***>
                        GoTo ExitFunc
                    End If
                End If

                'Ins. 2017/04/28 by Y.Tomita ***>
            Else
                m_iInterval = m_iInterval - 1
                GoTo ExitFunc
            End If

            '<***
            '----------タイ?アップlog出力(ここから)----------
            strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

            If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                Call ServiceTimeUpWrite("FrameID Image Check End", strTempMess1$ & " - " & strTempMess2$)
            End If

            strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"
            '----------タイ?アップlog出力log出力(ここまで)----------
    
        Case 3  ' ?ードチェック(画?ファイ?が?るなら 受け渡しファイ?(IOSSRead → MonitorSystem)も?るはず
            '----------タイ?アップlog出力(ここから)----------
            strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

            If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                Call ServiceTimeUpWrite("FrameID Image Processing Start", strTempMess1$ & " - " & strTempMess2$)
            End If

            strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

            '----------タイ?アップlog出力log出力(ここまで)----------
            If intNo <> m_intNo Then
                GoTo ExitFunc
            End If

            strFile = SYS_IOSSREAD_DIR$ & SYS_IOSSTOMONITOR
            '----------タイ?アップlog出力(ここから)----------
            strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

            If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                Call ServiceTimeUpWrite("FrameID Image Processing Start", strTempMess1$ & " - " & strTempMess2$)
            End If

            strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

            '----------タイ?アップlog出力log出力(ここまで)----------
            If Dir(strFile) <> "" Then
                ' 受け渡しファイ?が?るとき
                ' 受け渡しファイ?(IOSSRead → MonitorSystem)を?ード
                intFreeFile = FreeFile
                Open strFile For Input As #intFreeFile
                Line Input #intFreeFile, strTemp
                strResult = strTemp                         ' ?果
                Line Input #intFreeFile, strTemp
                strReadData$ = strTemp                      ' コード
            
                ' 読み出しデータの切り出し
                Select Case intNo%

                    Case E_IOSSReadType.iossQRCode
                        intSize% = g_typSystemParam.typIOSS.intQRLength%

                    Case E_IOSSReadType.iossWaferID
                        intSize% = g_typSystemParam.typIOSS.intWaferIDLength%

                    Case E_IOSSReadType.iossFrameID
                        intSize% = g_typSystemParam.typIOSS.intFrameIDLength%
                End Select
            
                ' 切り出し文??が指定されている場?のみ切り出す
                If 0 < intSize% And intSize% < Len(strTemp) Then
                    strReadData$ = Left(strTemp, CLng(intSize%))
                End If
            
                Close #intFreeFile
                '----------タイ?アップlog出力(ここから)----------
                strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

                If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                    Call ServiceTimeUpWrite("FrameID Image Data Faile Read End", strTempMess1$ & " - " & strTempMess2$)
                End If

                strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"
                '----------タイ?アップlog出力log出力(ここまで)----------
                ' ファイ?を削?
                Call Kill(strFile)

                If intTest = 0 Then

                    ' PLC からの要??
                    If strResult = "OK" Then
                        lngRes = 0
                        Call subSetBatIOSSReadData(intNo, strReadData$)
                    Else
                        
                        '-------------------billy 1215----------------------
                        ' intNo = 1 = QR code
                        If fncGetMelsecData_Word(1360&) = 2 And intNo = 1 Then
                            lngRes = 0
                            Call subSetBatIOSSReadData(intNo, "")
                            
                        Else
                            lngRes = -1
                            Call subSetBatIOSSReadingNG(intNo%)
                        End If
'                        Call WriteTxt2("If fncGetMelsecData_Word(1360&) = 2 Then  " & strReadData$)
                        
'                        'original code
'                        lngRes = -1
'                        Call subSetBatIOSSReadingNG(intNo%)
                        '-------------------billy 1215----------------------
                    End If
                
                    If IsOnlineRemoteState Then
                        If intNo% = E_IOSSReadType.iossFrameID Then
                            lngValue1& = g_clsEcidFolder.UnitByName(CStr(E_EcidList.EnableSubstReadingSM)).lngValue
                            lngValue2& = g_clsEcidFolder.UnitByName(CStr(E_EcidList.EnableFrameIDVerification)).lngValue

                            If lngValue1& = 1& Then

                                ' HOST照??り
                                If lngValue2& = 1 Then
                                                
                                    ' ?置側でFrameID照?を行い、一致の場?は、そのままOKとする。
                                    ' 不一致の場?は、HOSTからProceedWithSubstrateとCancelSubstrate指示待ちとする
                                    intBatchNum% = GetStageBatchNumber(E_StageKind.Alignment)
                                    intSlotNum% = GetStageLDSlotNumber(E_StageKind.Alignment)

                                    If 1 <= intBatchNum% And intBatchNum% <= MDEF_BAT_MAX Then
                                        If 0 < intSlotNum% And intSlotNum% <= 25 Then
                                            strFrameID$ = Trim$(g_typBatData(intBatchNum%).typWafer(intSlotNum%).strFrameID$)

                                            If strResult = "OK" And Trim$(strReadData$) = strFrameID$ Then
                                                Call Set_SubstReadingState_Wafer(E_SubstIDStatus.Confirmed, intBatchNum%, intSlotNum%)
                                                Call g_clsDlg(E_RecoveryProcType.erpt_FrameID).Reset(True)
                                            
                                                ' ID OK
                                                g_typWriteReq.blnFrameIDOK = True
                                                g_typWriteReq.blnFrameIDNG = False
                                                g_typWriteReq.blnFrameIDMatchNG = False
                                                g_typWriteReq.blnFrameIDHostCheck = False
                                            Else
                                                Call Set_SubstReadingState_Wafer(E_SubstIDStatus.WaitingForHost, intBatchNum%, intSlotNum%)
                                                Call g_clsDlg(E_RecoveryProcType.erpt_FrameID).Reset(True)
                                            
                                                ' HOST照?待ち
                                                g_typWriteReq.blnFrameIDOK = False
                                                g_typWriteReq.blnFrameIDNG = False
                                                g_typWriteReq.blnFrameIDMatchNG = False
                                                g_typWriteReq.blnFrameIDHostCheck = True
                                            End If
                                        End If
                                    End If
                                
                                    ' HOST照?なし
                                Else
                                    Call Set_SubstReadingState_Wafer(E_SubstIDStatus.Confirmed, intBatchNum%, intSlotNum%)
                                    Call g_clsDlg(E_RecoveryProcType.erpt_FrameID).Reset(True)
                                
                                    ' ID OK
                                    g_typWriteReq.blnFrameIDOK = True
                                    g_typWriteReq.blnFrameIDNG = False
                                    g_typWriteReq.blnFrameIDMatchNG = False
                                    g_typWriteReq.blnFrameIDHostCheck = False
                                End If
                            End If
                        End If
                    End If
                
                    ' 画?表示
                    '----------タイ?アップlog出力(ここから)----------
                    strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

                    If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                        Call ServiceTimeUpWrite("FrameID Image Display Start", strTempMess1$ & " - " & strTempMess2$)
                    End If

                    strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

                    '----------タイ?アップlog出力log出力(ここまで)----------
                    ' Ins. 2017/04/21 by Y.Tomita ***>
'                    If g_clsSemiControl.Status_HostCtrl <> E_HostControlStatus.ehcs_ModeRemote Or strResult = "NG" Then
                        Call subReaderResult(intNo, lngRes, strReadData$, m_strImageFile)
'                    End If

                    '<***
                    '----------タイ?アップlog出力(ここから)----------
                    strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

                    If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                        Call ServiceTimeUpWrite("FrameID Image Display End", strTempMess1$ & " - " & strTempMess2$)
                    End If

                    strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

                    '----------タイ?アップlog出力log出力(ここまで)----------
                    If g_typSystemParam.typIOSS.intSaveSupport <> 0 Then

                        ' ファイ?を保存するときは OK/NG を前に付ける
                        If Dir(m_strImageFile) <> "" Then
                            '----------タイ?アップlog出力(ここから)----------
                            strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

                            If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                                Call ServiceTimeUpWrite("FrameID File Rename Start", strTempMess1$ & " - " & strTempMess2$)
                            End If

                            strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"
                            '----------タイ?アップlog出力log出力(ここまで)----------
                            Call subFileRename(m_strImageFile, strResult)
                            '----------タイ?アップlog出力(ここから)----------
                            strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

                            If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                                Call ServiceTimeUpWrite("FrameID File Rename End", strTempMess1$ & " - " & strTempMess2$)
                            End If

                            strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"
                            '----------タイ?アップlog出力log出力(ここまで)----------
                        End If

                    Else

                        ' ファイ?を保存しないときはファイ?を削?
                        If Dir(m_strImageFile) <> "" Then
                            If Dir(m_strImageFile) = "OK" Then  'Ins. 2017/05/13 by Y.Tomita
                                Call Kill(m_strImageFile)
                            End If                              'Ins. 2017/05/13 by Y.Tomita
                        End If
                    End If

                Else
                    ' Test画面からの要??
                    frmTest.lblCode(intNo - 1).Caption = strReadData$

                    If Dir(m_strImageFile) <> "" Then

                        With frmTest.picReader(intNo - 1)
                            .Picture = LoadPicture(m_strImageFile)
                            'コピー先     コピー元
                            .PaintPicture .Picture, 0, 0, .ScaleWidth, .ScaleHeight
                        End With

                    End If

                    If strResult = "OK" Then
                        intMesNo = 1
                    Else
                        intMesNo = 2
                    End If

                    Call frmTest.subMessage(intMesNo, "")
                    Call frmTest.EnableButton
                End If

            Else

                ' 受け渡しファイ?が無いとき
                If (((GetTickCount() And &H7FFFFFFF) - lngTime) And &H7FFFFFFF) >= MDEF_INTERFACE_TIMEOUT2 Then
                    ' TimeOut
                
                    If intTest <> 0 Then
                        Call frmTest.subMessage(2, "")
                        Call frmTest.EnableButton
                    Else
                        Call subSetBatIOSSReadingNG(intNo%)
                    End If

                Else
                    GoTo ExitFunc
                End If
            End If

            intTest = 0
            intStep = intStep + 1
            '----------タイ?アップlog出力(ここから)----------
            strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

            If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                Call ServiceTimeUpWrite("FrameID Image Processing End", strTempMess1$ & " - " & strTempMess2$)
            End If

            strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"
            '----------タイ?アップlog出力log出力(ここまで)----------
    
        Case 4  ' 容量チェックと削?

            If intNo <> m_intNo Then
                GoTo ExitFunc
            End If

            'Call subFolderDelete
            lngTime = GetTickCount&() And &H7FFFFFFF
            intStep = intStep + 1
    
        Case 5  ' 要?OFFチェック

            If intNo <> m_intNo Then
                GoTo ExitFunc
            End If

            intStep = 0
    End Select
    
ExitFunc:
    fncIOSSRead = lngRet

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：subMakeImageFilename
' 機  能：画像ファイル名を作る
' 引  数：strImageFile : 画像ファイル名(ByRef)
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub subMakeImageFilename(ByRef strImageFile As String, _
                                 ByVal intNo As Integer, _
                                 ByVal intOption As Integer)

    Dim intBatNo    As Integer
    Dim intCasNo    As Integer
    Dim intSltNo    As Integer
    Dim intPortMax  As Integer
    Dim intSlotMax  As Integer
    Dim strDt       As String
    Dim strMkFolder As String
    Dim strPath     As String
    Dim strLog      As String
    Dim strResult   As String
    Dim eStageKind  As E_StageKind

    Call Err.Clear
    On Error GoTo ErrSub

    strLog = "subMakeImageFilename"
    If intOption = 0 Then
        ' PLC からの要求時
        Select Case intNo%
        Case E_IOSSReadType.iossQRCode
            ' 搬送ロボット
            eStageKind = E_StageKind.TransferRobot
        Case E_IOSSReadType.iossWaferID, E_IOSSReadType.iossFrameID
            ' ｱﾗｲﾒﾝﾄ
            eStageKind = E_StageKind.Alignment
        End Select
        
        intBatNo% = GetStageBatchNumber(eStageKind)
        intCasNo% = GetStageLDCarrierNumber(eStageKind)
        intSltNo% = GetStageLDSlotNumber(eStageKind)
        
        intPortMax = g_typSystemParam.typWaferMax.intPortCount
        Select Case intCasNo
        Case 1, 2
            intSlotMax = g_typSystemParam.typWaferMax.intMaxWafer(intCasNo - 1)
        Case Else
            intSlotMax = 25
        End Select
        
        If 0 < intBatNo And intBatNo <= MDEF_BAT_MAX And _
           0 < intCasNo And intCasNo <= intPortMax And _
           0 < intSltNo And intSltNo <= intSlotMax Then
            ' ビットマップファイル名(QR/WF_バッチ_カセット_スロット_スタート年月日時分秒)
            Select Case intNo%
            Case E_IOSSReadType.iossQRCode:     strDt = "QR_"
            Case E_IOSSReadType.iossWaferID:    strDt = "WF_"
            Case E_IOSSReadType.iossFrameID:    strDt = "FR_"
            End Select
            
            strDt = strDt & Format(CStr(intBatNo), "00") & "_" & CStr(intCasNo) & "_" & Format(CStr(intSltNo), "00") _
                    & "_" & g_typBatData(intBatNo).typWafer(intSltNo).strStartDate
            strMkFolder = Left(g_typBatData(intBatNo).typWafer(intSltNo).strStartDate, 8)
            strPath = g_typSystemParam.typLOG.strReaderBmpLogDir$ & strMkFolder
            If Dir(strPath, vbDirectory) = "" Then
                Call MkDir(strPath)
            End If
            strDt = strMkFolder & "\" & strDt
        Else
            
            Select Case intNo%
            Case E_IOSSReadType.iossQRCode:     strDt = "QR_Unknow"
            Case E_IOSSReadType.iossWaferID:    strDt = "WF_Unknow"
            Case E_IOSSReadType.iossFrameID:    strDt = "FR_Unknow"
            End Select
            
        End If
        strImageFile = g_typSystemParam.typLOG.strReaderBmpLogDir$ & strDt & ".BMP"
    Else
        ' ユーティリティからの要求時
        strImageFile$ = g_typSystemParam.typLOG.strReaderBmpLogDir$
        Select Case intNo%
        Case E_IOSSReadType.iossQRCode:     strImageFile$ = strImageFile$ & "QR_TEST.BMP"
        Case E_IOSSReadType.iossWaferID:    strImageFile$ = strImageFile$ & "WF_TEST.BMP"
        Case E_IOSSReadType.iossFrameID:    strImageFile$ = strImageFile$ & "FR_TEST.BMP"
        End Select
    End If

ExitSub:
    On Error GoTo 0
    Exit Sub

ErrSub:
    Call GS_LogEvt("IOSSControl." & strLog & " " & Err.Number & " " & Err.Source & " " & Err.Description, True)
    GoTo ExitSub

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：subSetBatQRCode
' 機  能：バッチデータにQRコードまたはIDをセットする
' 引  数：strReadData : 読み取りデータ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub subSetBatIOSSReadData(ByVal intNo As Integer, ByVal strReadData As String)

    Dim intBatNo    As Integer
    Dim intCasNo    As Integer
    Dim intSltNo    As Integer
    Dim intPortMax  As Integer
    Dim intSlotMax  As Integer
    Dim lngAns      As Long
    Dim strLog      As String
    Dim eStageKind  As E_StageKind

    Call Err.Clear
    On Error GoTo ErrSub

    strLog = "subSetBatIOSSReadData"
    Select Case intNo%
    Case E_IOSSReadType.iossQRCode
        ' 搬送ロボット
        eStageKind = E_StageKind.TransferRobot
        
    Case E_IOSSReadType.iossWaferID, E_IOSSReadType.iossFrameID
        ' ｱﾗｲﾒﾝﾄ位置
        eStageKind = E_StageKind.Alignment
    End Select
    
    intBatNo% = GetStageBatchNumber(eStageKind)
    intCasNo% = GetStageLDCarrierNumber(eStageKind)
    intSltNo% = GetStageLDSlotNumber(eStageKind)
    
    intPortMax = g_typSystemParam.typWaferMax.intPortCount
    Select Case intCasNo
    Case 1, 2
        intSlotMax = g_typSystemParam.typWaferMax.intMaxWafer(intCasNo - 1)
    Case Else
        intSlotMax = 25
    End Select
    
'S 2015.12.15 T.HYODO メンテナンスモード時はポジションデータを使用しない
    If fncGetEqMode = 2 Or fncGetEqMode% = 0 Then
        Select Case intNo%
        Case E_IOSSReadType.iossQRCode
            g_typWriteReq.blnQRCodeOK = True
        Case E_IOSSReadType.iossWaferID
            g_typWriteReq.blnWaferIDOK = True
        Case E_IOSSReadType.iossFrameID
            g_typWriteReq.blnFrameIDOK = True
        End Select
    Else
'E 2015.12.15 T.HYODO メンテナンスモード時はポジションデータを使用しない
    
        If 0 < intBatNo And intBatNo <= MDEF_BAT_MAX And _
           0 < intCasNo And intCasNo <= intPortMax And _
           0 < intSltNo And intSltNo <= intSlotMax Then
            
            ' バッチデータにセット
            Select Case intNo%
            Case E_IOSSReadType.iossQRCode
                g_typBatData(intBatNo).typWafer(intSltNo).strQRCode_OCR$ = strReadData$
                g_typBatData(intBatNo).typWafer(intSltNo).strQRCode$ = strReadData$
                g_typBatData(intBatNo).typWafer(intSltNo).strGlassID$ = strReadData$
                g_typBatData(intBatNo).typWafer(intSltNo).typSubstGlass.strSubstID$ = strReadData$
                g_typBatData(intBatNo).typWafer(intSltNo).typSubstGlass.strSubstLocSubstID$ = strReadData$
                ' Ins. 2015/12/04 by Y.Tanabe ***>
                g_typWriteReq.blnQRCodeOK = True
                ' <***
            
                lngAns = fncSetLotStartStatus(intCasNo, E_LotSequenceAxn.elsa_ReadCompQrCode, 1)
                If lngAns <> 0 Then
                    Call GS_LogEvt("IOSSControl." & strLog & " fncSetLotStartStatusNG(ReadCompQrCode):Ans:[" & lngAns & "]", True)
                End If
            
            Case E_IOSSReadType.iossWaferID
                g_typBatData(intBatNo).typWafer(intSltNo).strWaferID_OCR$ = strReadData$
                ' Ins. 2015/12/04 by Y.Tanabe ***>
                g_typWriteReq.blnWaferIDOK = True
                ' <***
            
            Case E_IOSSReadType.iossFrameID
                g_typBatData(intBatNo).typWafer(intSltNo).strFrameID_OCR$ = strReadData$
                ' Ins. 2015/12/04 by Y.Tanabe ***>
                g_typWriteReq.blnFrameIDOK = True
                ' <***
            End Select
            
        End If
    
'S 2015.12.15 T.HYODO メンテナンスモード時はポジションデータを使用しない
    End If
'E 2015.12.15 T.HYODO メンテナンスモード時はポジションデータを使用しない
    
ExitSub:
    On Error GoTo 0
    Exit Sub

ErrSub:
    Call GS_LogEvt("IOSSControl." & strLog & " " & Err.Number & " " & Err.Source & " " & Err.Description, True)
    GoTo ExitSub

End Sub

' Ins. 2015/10/26 by Y.Tanabe ***>
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：subSetBatQRCode
' 機  能：バッチデータにQRコードまたはIDをセットする
' 引  数：strReadData : 読み取りデータ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub subSetBatIOSSReadingNG(ByVal intNo As Integer)

    Dim eStageKind  As E_StageKind
    Dim intBatNo    As Integer
    Dim intCasNo    As Integer
    Dim intSltNo    As Integer
    Dim strSubstID  As String
    
    Select Case intNo%
    Case E_IOSSReadType.iossQRCode
        ' 搬送ロボット
        eStageKind = E_StageKind.TransferRobot
        
    Case E_IOSSReadType.iossWaferID, E_IOSSReadType.iossFrameID
        ' ｱﾗｲﾒﾝﾄ位置
        eStageKind = E_StageKind.Alignment
    End Select
    
    intBatNo% = GetStageBatchNumber(eStageKind)
    intCasNo% = GetStageLDCarrierNumber(eStageKind)
    intSltNo% = GetStageLDSlotNumber(eStageKind)
    
 'S 2015.12.15 T.HYODO メンテナンスモード時はポジションデータを使用しない
    If fncGetEqMode = 2 Or fncGetEqMode% = 0 Then
        Select Case intNo%
        Case E_IOSSReadType.iossQRCode
        ' QRリカバリー設定
            g_clsDlg(E_RecoveryProcType.erpt_QrCode).NgFlag = True
            g_typWriteReq.blnQRCodeNG = True
        Case E_IOSSReadType.iossWaferID
        ' WaferID読取リカバリー設定
            g_clsDlg(E_RecoveryProcType.erpt_WaferID).NgFlag = True
            g_typWriteReq.blnWaferIDNG = True
        Case E_IOSSReadType.iossFrameID
        ' FrameID読取リカバリー設定
            g_clsDlg(E_RecoveryProcType.erpt_FrameID).NgFlag = True
            g_typWriteReq.blnFrameIDNG = True
        End Select
    Else
'E 2015.12.15 T.HYODO メンテナンスモード時はポジションデータを使用しない
    
   
        If intBatNo% < 1 Or MDEF_BAT_MAX < intBatNo% Then
            Exit Sub
        End If
        
        If intCasNo% < 1 Or 2 < intCasNo% Then
            Exit Sub
        End If
        
        If intSltNo% < 1 Or 25 < intSltNo% Then
            Exit Sub
        End If
        
         
        Select Case intNo%
        Case E_IOSSReadType.iossQRCode
            strSubstID$ = Get_PortCarrierID(intCasNo%) & "." & Format$(intSltNo%, "00")
            g_typBatData(intBatNo).typWafer(intSltNo).strQRCode$ = strSubstID$
            g_typBatData(intBatNo).typWafer(intSltNo).strGlassID$ = strSubstID$
            g_typBatData(intBatNo).typWafer(intSltNo).strQRCode_OCR$ = ""
            Call g_clsEventCtrl.HostEvent_QRReadError(intCasNo%, intBatNo%, intSltNo%)
            
            ' QRリカバリー設定
            g_clsDlg(E_RecoveryProcType.erpt_QrCode).NgFlag = True
            ' Ins. 2015/12/04 by Y.Tanabe ***>
            g_typWriteReq.blnQRCodeNG = True
            ' <***
            
        Case E_IOSSReadType.iossWaferID
            Call g_clsEventCtrl.HostEvent_WaferIDError(intCasNo%, intBatNo%, intSltNo%)
            
            ' WaferID読取リカバリー設定
            g_clsDlg(E_RecoveryProcType.erpt_WaferID).NgFlag = True
            ' Ins. 2015/12/04 by Y.Tanabe ***>
            g_typWriteReq.blnWaferIDNG = True
            ' <***
            
        Case E_IOSSReadType.iossFrameID
            Call g_clsEventCtrl.HostEvent_FrameIDError(intCasNo%, intBatNo%, intSltNo%)
            
            ' FrameID読取リカバリー設定
            g_clsDlg(E_RecoveryProcType.erpt_FrameID).NgFlag = True
            ' Ins. 2015/12/04 by Y.Tanabe ***>
            g_typWriteReq.blnFrameIDNG = True
            ' <***
        End Select
        
'S 2015.12.15 T.HYODO メンテナンスモード時はポジションデータを使用しない
    End If
'E 2015.12.15 T.HYODO メンテナンスモード時はポジションデータを使用しない

End Sub

Public Function IsUnmatch(ByVal intNo As Integer) As Boolean
    
    Dim blnRet              As Boolean
    Dim eStageKind          As E_StageKind
    Dim intBatNo            As Integer
    Dim intSltNo            As Integer
    Dim strSubstID          As String
    Dim strAcquiredID       As String

    blnRet = False
    
    Select Case intNo%
    Case E_IOSSReadType.iossQRCode
        ' 搬送ロボット
        eStageKind = E_StageKind.TransferRobot
        
    Case E_IOSSReadType.iossWaferID, E_IOSSReadType.iossFrameID
        ' ｱﾗｲﾒﾝﾄ位置
        eStageKind = E_StageKind.Alignment
    End Select
    
    intBatNo% = GetStageBatchNumber(eStageKind)
    intSltNo% = GetStageLDSlotNumber(eStageKind)
    
    If intBatNo% < 1 Or MDEF_BAT_MAX% < intBatNo% Then
        IsUnmatch = True
        Exit Function
    End If
            
    If intSltNo% < 1 Or 25 < intSltNo% Then
        IsUnmatch = True
        Exit Function
    End If
            
    Select Case intNo%
    Case E_IOSSReadType.iossQRCode
        strSubstID$ = Trim$(g_typBatData(intBatNo).typWafer(intSltNo).strQRCode$)
        strAcquiredID$ = Trim$(g_typBatData(intBatNo).typWafer(intSltNo).strQRCode_OCR$)
        
    Case E_IOSSReadType.iossWaferID
        strSubstID$ = Trim$(g_typBatData(intBatNo).typWafer(intSltNo).strWaferID$)
        strAcquiredID$ = Trim$(g_typBatData(intBatNo).typWafer(intSltNo).strWaferID_OCR$)
    
    Case E_IOSSReadType.iossFrameID
        strSubstID$ = Trim$(g_typBatData(intBatNo).typWafer(intSltNo).strFrameID$)
        strAcquiredID$ = Trim$(g_typBatData(intBatNo).typWafer(intSltNo).strFrameID_OCR$)
    
    End Select
    
    If strSubstID$ <> strSubstID$ Then
        blnRet = True
    End If
    
    IsUnmatch = blnRet
    
End Function
' <***

' ---------------------------------------------------------------------------
' 関数名：subFolderDelete
' 機  能：容量チェックと削除
'         (容量を超えたら古いQR画像保存フォルダを消す)
' 引  数：なし
' ---------------------------------------------------------------------------
Private Sub subFolderDelete()

    Dim intLp           As Integer
    Dim curTargetSize   As Currency
    Dim curLimitSize    As Currency
    Dim strLog          As String
    Dim strDelPath      As String
    Dim datDate         As Date
    Dim typSubFolder()  As SubFolderType
    Dim cFolder         As Folder
    Dim cSubFolder      As Folder
    Dim cFso            As FileSystemObject

    Dim strTempMess1    As String
    Dim strTempMess2    As String

    Call Err.Clear
    On Error GoTo ErrSub

    strLog = "subFolderDelete"
    curTargetSize = 0
    Set cFso = New FileSystemObject
    Set cFolder = cFso.GetFolder(g_typSystemParam.typLOG.strReaderBmpLogDir$)
     '----------タイムアップlog出力(ここから)----------
      strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"
      If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
      Call ServiceTimeUpWrite("FolderCheck START", strTempMess1$ & " - " & strTempMess2$)
      End If
      strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"
     '----------タイムアップlog出力log出力(ここまで)----------
    If cFolder.SubFolders.Count > 0 Then
        ReDim typSubFolder(cFolder.SubFolders.Count - 1)
        For Each cSubFolder In cFolder.SubFolders
            ' サブフォルダ名
            typSubFolder(intLp).strSubFolder = cSubFolder.Path
            ' サブフォルダ作成日
            typSubFolder(intLp).datDate = cSubFolder.DateCreated
            ' サブフォルダの合計サイズ
            'curTargetSize = curTargetSize + CCur(cSubFolder.Size)  'Del. 2017/04/28 by Y.Tomita
            intLp = intLp + 1
        Next cSubFolder
        ' サブフォルダの合計サイズ
        curTargetSize = CCur(cFolder.Size)  'Ins. 2017/05/13 by Y.Tomita
       Call GS_LogEvt("IOSSControl." & strLog & " Size:[" & curTargetSize & "]", False)
    End If
    
     '----------タイムアップlog出力(ここから)----------
      strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"
      If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
      Call ServiceTimeUpWrite("FolderCheck end", strTempMess1$ & " - " & strTempMess2$)
      End If
      strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"
     '----------タイムアップlog出力log出力(ここまで)----------
    
    Set cSubFolder = Nothing
    Set cFolder = Nothing
    'Set cFso = Nothing                 'Ins. 2017/05/14 by Y.Tomita

    ' 削除対象となる容量(GB単位)
    curLimitSize = CCur(g_typSystemParam.typLOG.lngReaderPicCapacity) * CCur(1024) * CCur(1024) * CCur(1024)
    If curTargetSize > curLimitSize Then
        strDelPath = typSubFolder(0).strSubFolder
        datDate = typSubFolder(0).datDate
        For intLp = 1 To UBound(typSubFolder)
            ' サブフォルダ作成日の比較
            If datDate > typSubFolder(intLp).datDate Then
                ' 古いフォルダ
                strDelPath = typSubFolder(intLp).strSubFolder
                datDate = typSubFolder(intLp).datDate
            End If
        Next intLp
        '----------タイムアップlog出力(ここから)----------
        strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"
        If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
        Call ServiceTimeUpWrite("FolderDelete START", strTempMess1$ & " - " & strTempMess2$)
        End If
        strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"
        '----------タイムアップlog出力log出力(ここまで)----------

        'Ins. 2017/05/14 by Y.Tomita
        ' フォルダがあるということはファイルがあるということだが、一応チェック
        ' (ファイルが無い状態で Kill を使うと例外となる)
        'If Dir(strDelPath & "\*") <> "" Then
            ' ファイル削除
        '    Call Kill(strDelPath & "\*")
            ' おまじない(これをやらないと直後のフォルダ削除で例外となる)
        '    Call Dir(strDelPath)
        'End If
        ' フォルダ削除
        'Call RmDir(strDelPath)
        ' <***
        cFso.DeleteFolder (strDelPath)
        '----------タイムアップlog出力(ここから)----------
        strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"
        If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
        Call ServiceTimeUpWrite("FolderDelete End", strTempMess1$ & " - " & strTempMess2$)
        End If
        strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"
        '----------タイムアップlog出力log出力(ここまで)----------
    End If

    Set cFso = Nothing   'Ins. 2017/05/14 by Y.Tomita

ExitSub:
    On Error GoTo 0
    Exit Sub

ErrSub:
    Call GS_LogEvt("IOSSControl." & strLog & " " & Err.Number & " " & Err.Source & " " & Err.Description, True)
    GoTo ExitSub

End Sub

' ---------------------------------------------------------------------------
' 関数名：subFileRename
' 機  能：ファイル名を変更する
'         (OK/NG を前に付ける)
' 引  数：String  : 変更するファイル(ByVal)
'       ：String  : リード結果(ByVal)
' ---------------------------------------------------------------------------
Private Sub subFileRename(ByVal strImageFile As String, ByVal strResult As String)

    Dim strFolderName   As String
    Dim strFilename     As String
    Dim strChangeName   As String
    Dim cFso            As FileSystemObject

    Set cFso = New FileSystemObject
    ' 親フォルダとファイル名に分ける
    strFolderName = cFso.GetParentFolderName(strImageFile)
    strFilename = cFso.GetFileName(strImageFile)
    ' OK/NG を前に付ける
    If strResult = "OK" Then
        strFilename = "OK_" & strFilename
    Else
        strFilename = "NG_" & strFilename
    End If
    strChangeName = strFolderName & "\" & strFilename
    If Dir(strChangeName) <> "" Then
        ' 同じファイルがあるときは、一旦削除する
        Call Kill(strChangeName)
    End If
    ' ファイル名を変更する
    Call cFso.MoveFile(strImageFile, strChangeName)
    Set cFso = Nothing

End Sub

' ---------------------------------------------------------------------------
' 関数名：subReaderResult
' 機  能：メイン画面に画像を表示する
' 引  数：Integer : No.(ByVal)
'       ：Long    : リード結果(ByVal)
'       ：String  : コード(ByVal)
'       ：String  : ファイル名
' ---------------------------------------------------------------------------
Private Sub subReaderResult(ByVal intLineNum As Integer, ByVal lngRes As Long, ByVal strCode As String, ByVal strFilename As String)

    Dim lngColr     As Long

    frmMonitorMain.lblReader(intLineNum - 1).Caption = strCode
    If Dir(strFilename) <> "" Then
        With frmMonitorMain.picReader(intLineNum - 1)
            .Picture = LoadPicture(strFilename)
            'コピー先     コピー元  コピー先                         コピー元
    '        .PaintPicture .Picture, 0, 0, .ScaleWidth, .ScaleHeight, 150, 30, 550, 180
            .PaintPicture .Picture, 0, 0, .ScaleWidth, .ScaleHeight
        End With
    Else
        With frmMonitorMain.picReader(intLineNum - 1)
            .Picture = LoadPicture("")
        End With
    End If
    If lngRes <> 0 Then
        ' NG
        lngColr = vbRed
    Else
        ' OK
        lngColr = vbCyan
    End If
    frmMonitorMain.lblReaderResult(intLineNum - 1).BackColor = lngColr
    frmMonitorMain.lblReaderResult(intLineNum - 1).Visible = True

End Sub

' Ins. 2015/11/12 by Y.Tanabe ***>
' ---------------------------------------------------------------------------
' 関数名：subClearReaderResult
' 機  能：メイン画面に画像を表示する
' 引  数：Integer : No.(ByVal)
' ---------------------------------------------------------------------------
Public Sub subClearReaderResult(ByVal intLineNum As Integer)

    frmMonitorMain.lblReader(intLineNum - 1).Caption = ""
    frmMonitorMain.picReader(intLineNum - 1).Picture = LoadPicture("")
    frmMonitorMain.lblReaderResult(intLineNum - 1).BackColor = &H8000000F
    frmMonitorMain.lblReaderResult(intLineNum - 1).Visible = True
End Sub
' <***
