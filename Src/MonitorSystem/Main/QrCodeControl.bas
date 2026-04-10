Attribute VB_Name = "QrCodeControl"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：QrCodeControl
' ﾌｧｲﾙ正式名：QrCodeControl.mod
' ﾌｧｲﾙの説明：QRｺｰﾄﾞの管理機能を提供するｸﾗｽ
'                       FirstRev.   2009/02/21 By H.Tokieda.   設計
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

' ---------------------------------------------------------------------------
'  定数
' ---------------------------------------------------------------------------
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 外部提供用 列挙定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部宣言
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' 定数
Private Const MDEF_QRCODE_ADR   As Long = 1730& ' 先頭ｱﾄﾞﾚｽ
Private Const MDEF_QRCODE_CNT   As Long = 20&   ' ｱﾄﾞﾚｽ数
Private Const MDEF_QRRETRY_CNT  As Integer = 3  ' debug

' 列挙型定数

' 変数
Private mintRetryCount  As Integer              ' ﾘﾄﾗｲｶｳﾝﾀ
Private mintRetryMax    As Integer              ' ﾘﾄﾗｲ最大
Private mclsWdt         As TimeScaleClass       ' ﾀｲﾏ

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ResetQrRetry
' 機  能：現在のﾘﾄﾗｲｶｳﾝﾄをｾｯﾄする
' 引  数：Integer : ｾｯﾄ回数(指定なしでﾘｾｯﾄ)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ResetQrRetry(Optional ByVal intCount As Integer = 0)
    mintRetryCount% = intCount%
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetQrRetryMax
' 機  能：ﾘﾄﾗｲ回数をｾｯﾄする
' 引  数：Integer : ﾘﾄﾗｲ最大回数
' 戻り値：Long 　 : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetQrRetryMax(ByVal intMax As Integer)
    mintRetryCount% = intMax%
End Sub

' ---------------------------------------------------------------------------
' 関数名：zfunSetQrDataWord
' 機  能：zfunSetQrData用ﾗｯﾊﾟｰ関数
' 引  数：Integer : ﾊﾞｯﾁ番号
' 　  　：Integer : ｶｾｯﾄｽﾛｯﾄ
' 　  　：String  : 読み取りﾃﾞｰﾀ
' 戻り値：Long 　 : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunSetQrDataWord(ByVal intBatNo As Integer, _
                                   ByVal intCasNum As Integer, _
                                   ByVal intSlotNum As Integer, _
                                   ByRef strQrData As String) As Long
    
    zfunSetQrDataWord& = zfunSetQrData&(intBatNo%, intCasNum%, intSlotNum%, strQrData$)
    
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunSetQrData
' 機  能：QRｺｰﾄﾞﾃﾞｰﾀをﾊﾞｯﾁﾃﾞｰﾀにｾｯﾄする
' 引  数：Integer : ﾊﾞｯﾁ番号
' 　  　：Integer : ｶｾｯﾄ番号
' 　  　：Integer : ｽﾛｯﾄ番号
' 　  　：String  : 読み取りﾃﾞｰﾀ
' 戻り値：Long 　 : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunSetQrData(ByVal intBatNo As Integer, _
                               ByVal intCasNo As Integer, _
                               ByVal intSlotNo As Integer, _
                               ByRef strQrData As String) As Long

    Dim lngRet          As Long
    Dim intMax          As Integer
    Dim strDat          As String
    
    Call Err.Clear
    On Error GoTo ExitFunc

    lngRet& = -1
    
    If 0 < intBatNo% And intBatNo% <= MDEF_BAT_MAX Then
        ' QRｺｰﾄﾞを指定のﾊﾞｯﾁﾃﾞｰﾀにｾｯﾄする(ﾊﾞｯﾁ番号として有効範囲内だった)
        intMax% = g_typSystemParam.typWaferMax.intPortCount%
        If 0 < intCasNo% And intCasNo% <= intMax% Then
            ' ｶｾｯﾄ番号も有効範囲内だった
            intMax% = g_typSystemParam.typWaferMax.intMaxWafer(intCasNo% - 1)
            If 0 < intSlotNo% And intSlotNo% <= intMax% Then
                ' ｽﾛｯﾄ番号も有効範囲内だった
                strDat$ = g_typBatData(intBatNo%).typWafer(intSlotNo%).strQRCode$
                If strDat$ <> "" Then
                    ' 二重書き？ (ｴﾗｰではないのでﾛｸﾞのみ)
                    Call zsubLog("zfunSetQrData", "QrDataHasOverWritten:PrevData:[" & _
                         strDat$ & "], BatNo:[" & intBatNo% & "], SlotNo:[" & intSlotNo% & "]")
                End If
                g_typBatData(intBatNo%).typWafer(intSlotNo%).strQRCode$ = strQrData$
                
                ' QRｺｰﾄﾞの読取ﾃﾞｰﾀをGlassIDとする
                g_typBatData(intBatNo%).typWafer(intSlotNo%).strGlassID$ = strQrData$
                lngRet& = 0
            End If
        End If
    End If
    
ExitFunc:
    On Error GoTo 0
    zfunSetQrData& = lngRet&
End Function

' ---------------------------------------------------------------------------
' 関数名：QrReadCheck
' 機  能：ﾓｼﾞｭｰﾙ専用ｴﾗｰﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String : 読み取りﾃﾞｰﾀ
' 戻り値：Long 　: 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunGetQrData(ByRef strQrData As String) As Long

    Dim lngPlcAddr      As Long
    Dim lngReadCount    As Long
    Dim lngLp           As Long
    Dim lngRet          As Long
    Dim intVal()        As Integer
    Dim strVal          As String
    Dim strData         As String
    Dim pSCOM           As New ScomClass
    Dim pLog            As New StringListClass
    
    Call Err.Clear
    On Error GoTo ExitFunc

    lngRet& = -1
    strQrData$ = ""
    
    lngPlcAddr& = MDEF_QRCODE_ADR&
    lngReadCount& = MDEF_QRCODE_CNT&
    ReDim intVal%(lngReadCount& - 1)
    strVal$ = ""
    '
    lngLp = 0
    Do While lngLp& < lngReadCount&
        intVal%(lngLp&) = fncGetMelsecData_Word%(lngLp& + lngPlcAddr&)
        lngLp& = lngLp& + 1
    Loop
    
    strQrData$ = pSCOM.WtoS$(intVal%(), "21") ' 下位ﾜｰﾄﾞが1文字目、上位ﾜｰﾄﾞが2文字目
    
    If pSCOM.LenByte&(strQrData$) <> MDEF_QRCODE_CNT& * 2 Then
        ' 文字数ｴﾗｰ?
        pLog.Clear
        Call pLog.Add&("QrCodeControl.zfunSetQrData : QR Read Data")
        lngLp = 0
        Do While lngLp& < lngReadCount&
            Call pLog.Add&("Word-" & Format(lngLp&, "00") & "[" & CStr(intVal%(lngLp&)) & "]")
            lngLp& = lngLp& + 1
        Loop
        Call GS_LogEvtEx(pLog, True)
    End If
    
    lngRet& = 0
ExitFunc:
    On Error GoTo 0
    zfunGetQrData& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：QrReadCheck
' 機  能：Qrﾃﾞｰﾀの読取動作を制御する
' 引  数：Integer : ｽﾃｰﾀｽ値
' 戻り値：Long 　 : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function QrReadCheck(ByVal intStatus As Integer) As Long
    
    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim intMax      As Integer
    Dim intCas      As Integer
    Dim intSlot     As Integer
    Dim intWord     As Integer
    Dim intBatNo    As Integer
    Dim intAns      As Integer
    Dim strData     As String
    Dim strDesc     As String
    Dim strLog      As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "QrReadCheck"
    lngRet& = -1
    
    If intStatus% = 1 Then     ' 正常完了した
        ' ﾃﾞｰﾀ読取
        lngAns& = zfunGetQrData&(strData$)
        If lngAns& <> 0 Then
            ' 取得失敗？
            strDesc$ = "zfunGetQrData - Ans:[" & lngAns& & "], Data:[" & strData$ & "]"
        End If
        Call zsubLog(strLog, "GetQRData:[" & strData & "]")
        
        ' QRｺｰﾄﾞは搬送ﾛﾎﾞｯﾄ上で読み取る
        intCas% = GetStageLDCarrierNumber(E_StageKind.TransferRobot)
        intSlot% = GetStageLDCarrierNumber(E_StageKind.TransferRobot)
        intBatNo% = GetStageBatchNumber(E_StageKind.TransferRobot)
        
        ' ﾃﾞｰﾀｾｯﾄ
        lngAns& = zfunSetQrDataWord&(intBatNo%, intCas%, intSlot%, strData$)
        If lngAns& <> 0 Then
            ' ｾｯﾄ失敗？
            strDesc$ = "zfunSetQrData - Ans:[" & lngAns& & "], Data:[" & strData$ & "]"
        End If
        
        ' QR読取異常の解除 (QR読取の正常完了による解除)
        g_clsDlg(E_RecoveryProcType.erpt_QrCode).Release = True
        intMax% = g_typSystemParam.typWaferMax.intPortCount%
        If 0 < intCas% And intCas% <= intMax% Then
            ' LotStartData:elsa_ReadCompQrCode
            lngAns& = fncSetLotStartStatus(intCas%, E_LotSequenceAxn.elsa_ReadCompQrCode, 1)
            If lngAns& <> 0 Then
                Call zsubLog(strLog$, "fncSetLotStartStatusNG(ReadCompQrCode):Ans:[" & lngAns& & "]", True)
            End If
        End If
        
        ' リトライリセット
        Call ResetQrRetry%
    End If
    
    lngRet& = 0
    
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, strDesc$, True)
    End If
    On Error GoTo 0
    QrReadCheck& = lngRet&
Exit Function
ErrExit:
GoTo ExitFunc
End Function

' ---------------------------------------------------------------------------
' 関数名：zsubErrLog
' 機  能：ﾓｼﾞｭｰﾙ専用ｴﾗｰﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
' ---------------------------------------------------------------------------
Private Sub zsubErrLog(ByVal strModName As String, _
                       ByVal lngErrNum As Long, _
                       ByVal strErrSrc As String, _
                       ByVal strErrDesc As String)

    Dim strLog  As String
    
    If strModName$ = "" Then Exit Sub          ' 対象ﾃﾞｰﾀ無し
    
    strLog$ = strModName$ & ": Error Occured "
    
    Call GS_LogError("QrCodeControl." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLog
' 機  能：ﾓｼﾞｭｰﾙ専用ﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：String  : ﾛｸﾞ文字列(詳細)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
' ---------------------------------------------------------------------------
Private Sub zsubLog(ByVal strModName As String, _
           Optional ByVal strDesc As String = "", _
           Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' 対象ﾃﾞｰﾀ無し
    
    If blnErr Then
            strFail$ = ": ProcessFail "
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    Call GS_LogEvt("QrCodeControl." & strLog$, blnErr)
    
End Sub

