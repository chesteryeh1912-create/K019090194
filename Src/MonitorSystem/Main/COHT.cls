VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "COHT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'============================================================================
'
' OHTクラス
' ･OHT_IFLOG.INI のリード
' ･ログの初期化
' ･ログの保存
'
' MonitorMain.bas で、本クラスを構築/消滅している
' PLC信号の現在値と前回値を保持する(信号の変化を検出したときは、ログに保存する)
' OHTモニタ画面(frmOHT)は、本クラスの変数をモニタしている
'
'============================================================================
Option Explicit
'============================================================================
' 定数
'============================================================================
Private Const MDEF_PRO_DEF_LOG_DATE_MAX  As Integer = 30

Private Const DEFP_OHTIF_FILE   As String = "OHT_IFLOG.INI"

Private Const DEFP_SECTION_1    As String = "LP_COUNT"
Private Const DEFP_SECTION_2    As String = "DATA"
Private Const DEFP_ENTRY_1      As String = "DATA_MAX"
Private Const DEFP_ENTRY_2      As String = "Address"
Private Const DEFP_ENTRY_3      As String = "ResetAddr"
Private Const DEFP_ENTRY_4      As String = "ResetBit"
Private Const DEFP_ENTRY_5      As String = "ValidBit"
Private Const DEFP_ENTRY_6      As String = "PortNo"
Private Const DEFP_ENTRY_7      As String = "PortName"
Private Const DEFP_ENTRY_8      As String = "TEXT"
' Ins. 2015/11/05 by Y.Tanabe ***>
Private Const DEFP_ENTRY_9      As String = "ViolationBit"
Private Const DEFP_ENTRY_10     As String = "Address2"
Private Const DEFP_ENTRY_11     As String = "ContinueBit"
' <***

Private Const DEEP_MASK_BIT15   As Integer = &H8000
Private Const DEFP_DiR_OUT      As String = "->OHT"
Private Const DEFP_DiR_IN       As String = "OHT->"

'============================================================================
' 構造体
'============================================================================
Private Type OHTMonTextType
    lngAddr                 As Long             ' アドレス
    lngRstAddr              As Long             ' リセットアドレス
    intRstBit               As Integer          ' リセットビット
    intVldBit               As Integer          ' リセット有効ビット
    ' Ins. 2015/11/05 by Y.Tanabe ***>
    intVioBit               As Integer          ' 異常ビット
    lngAddr2                As Long             ' アドレス２
    intContBit              As Integer          ' 継続ビット
    ' <***
    intPortNo               As Integer          ' ポート番号
    strPortName             As String           ' コンボの名称
    strBitName(0 To 15)     As String           ' Bit名称
    strDirection(0 To 15)   As String           ' 方向
End Type

'============================================================================
' 変数
'============================================================================
Private m_typOHTMonTextType()   As OHTMonTextType
Private m_clsLog                As TextLogClass     ' TextLogClass
Private m_intData()             As Integer  ' 現在値
Private m_blnResetReq()         As Boolean  ' リセット要求
Private m_blnResetReqClr()      As Boolean  ' リセット要求クリア
' Ins. 2015/11/05 by Y.Tanabe ***>
Private m_intData2()            As Integer  ' 現在値2
Private m_blnContinueReq()      As Boolean  ' 継続要求
Private m_blnContinueReqClear() As Boolean  ' 継続要求クリア
' <***
Private m_lngMax                As Long
Private m_n As Boolean

' Maxプロパティ
Public Property Get Max() As Long

    Max = m_lngMax

End Property

Public Property Let Max(ByVal lngMax As Long)

    m_lngMax = lngMax

End Property

' Dataプロパティ
Public Property Get Data(ByVal intNo As Integer) As Integer

    Data = m_intData(intNo)

End Property

Public Property Let Data(ByVal intNo As Integer, ByVal intData As Integer)

    m_intData(intNo) = intData

End Property

' TextAddrプロパティ
Public Property Get TextAddr(ByVal intNo As Integer) As Long

    TextAddr = m_typOHTMonTextType(intNo).lngAddr

End Property

Public Property Let TextAddr(ByVal intNo As Integer, ByVal lngAddr As Long)

    m_typOHTMonTextType(intNo).lngAddr = lngAddr

End Property

' TextResetAddrプロパティ
Public Property Get TextResetAddr(ByVal intNo As Integer) As Long

    TextResetAddr = m_typOHTMonTextType(intNo).lngRstAddr

End Property

Public Property Let TextResetAddr(ByVal intNo As Integer, ByVal lngRstAddr As Long)

    m_typOHTMonTextType(intNo).lngRstAddr = lngRstAddr

End Property

' TextResetBitプロパティ
Public Property Get TextResetBit(ByVal intNo As Integer) As Integer

    TextResetBit = m_typOHTMonTextType(intNo).intRstBit

End Property

Public Property Let TextResetBit(ByVal intNo As Integer, ByVal intRstNo As Integer)

    m_typOHTMonTextType(intNo).intRstBit = intRstNo

End Property

' TextValidBitプロパティ
Public Property Get TextValidBit(ByVal intNo As Integer) As Integer

    TextValidBit = m_typOHTMonTextType(intNo).intVldBit

End Property

Public Property Let TextValidBit(ByVal intNo As Integer, intVldBit As Integer)

    m_typOHTMonTextType(intNo).intVldBit = intVldBit

End Property

' Ins. 2015/11/05 by Y.Tanabe ***>
' Data2プロパティ
Public Property Get Data2(ByVal intNo As Integer) As Integer

    Data2 = m_intData2(intNo)

End Property

Public Property Let Data2(ByVal intNo As Integer, ByVal intData As Integer)

    m_intData2(intNo) = intData

End Property

' ViolationBitプロパティ
Public Property Get ViolationBit(ByVal intNo As Integer) As Integer

    ViolationBit = m_typOHTMonTextType(intNo).intVioBit

End Property

Public Property Let ViolationBit(ByVal intNo As Integer, intVioBit As Integer)

    m_typOHTMonTextType(intNo).intVioBit = intVioBit

End Property

Public Property Get TextContinueAddr(ByVal intNo As Integer) As Long

    TextContinueAddr = m_typOHTMonTextType(intNo).lngAddr2

End Property

Public Property Let TextContinueAddr(ByVal intNo As Integer, lngAddr As Long)

    m_typOHTMonTextType(intNo).lngAddr2 = lngAddr

End Property

Public Property Get ContinueBit(ByVal intNo As Integer) As Integer

    ContinueBit = m_typOHTMonTextType(intNo).intContBit

End Property

Public Property Let ContinueBit(ByVal intNo As Integer, intBit As Integer)

    m_typOHTMonTextType(intNo).intContBit = intBit

End Property
' <***

' TextPortNoプロパティ
Public Property Get TextPortNo(ByVal intNo As Integer) As Integer

    TextPortNo = m_typOHTMonTextType(intNo).intPortNo

End Property

Public Property Let TextPortNo(ByVal intNo As Integer, ByVal intPortNo As Integer)

    m_typOHTMonTextType(intNo).intPortNo = intPortNo

End Property

' TextPortNameプロパティ
Public Property Get TextPortName(ByVal intNo As Integer) As String

    TextPortName = m_typOHTMonTextType(intNo).strPortName

End Property

Public Property Let TextPortName(ByVal intNo As Integer, ByVal strPortName As String)

    m_typOHTMonTextType(intNo).strPortName = strPortName

End Property

' TextBitNameプロパティ
Public Property Get TextBitName(ByVal intNo As Integer, ByVal intBit As Integer) As String

    TextBitName = m_typOHTMonTextType(intNo).strBitName(intBit)

End Property

Public Property Let TextBitName(ByVal intNo As Integer, ByVal intBit As Integer, ByVal strBitName As String)

    m_typOHTMonTextType(intNo).strBitName(intBit) = strBitName

End Property

' TextDirectionプロパティ
Public Property Get TextDirection(ByVal intNo As Integer, ByVal intBit As Integer) As String

    TextDirection = m_typOHTMonTextType(intNo).strDirection(intBit)

End Property

Public Property Let TextDirection(ByVal intNo As Integer, ByVal intBit As Integer, ByVal strDirection As String)

    m_typOHTMonTextType(intNo).strDirection(intBit) = strDirection

End Property

' ResetReqプロパティ
Public Property Get ResetReq(ByVal intNo As Integer) As Boolean

    ResetReq = m_blnResetReq(intNo)

End Property

Public Property Let ResetReq(ByVal intNo As Integer, ByVal blnResetReq As Boolean)

    m_blnResetReq(intNo) = blnResetReq

End Property

' ResetReqClrプロパティ
Public Property Get ResetReqClr(ByVal intNo As Integer) As Boolean

    ResetReqClr = m_blnResetReqClr(intNo)

End Property

Public Property Let ResetReqClr(ByVal intNo As Integer, blnResetReqClr As Boolean)

    m_blnResetReqClr(intNo) = blnResetReqClr

End Property

' Ins. 2015/11/05 by Y.Tanabe ***>
Public Property Get ContinueReq(ByVal intNo As Integer) As Boolean

    ContinueReq = m_blnContinueReq(intNo)

End Property

Public Property Let ContinueReq(ByVal intNo As Integer, ByVal blnReq As Boolean)

    m_blnContinueReq(intNo) = blnReq

End Property

Public Property Get ContinueReqClear(ByVal intNo As Integer) As Boolean

    ContinueReqClear = m_blnContinueReqClear(intNo)

End Property

Public Property Let ContinueReqClear(ByVal intNo As Integer, blnReq As Boolean)

    m_blnContinueReqClear(intNo) = blnReq

End Property
' <***

Private Sub Class_Initialize()

    Dim intLp   As Integer
    Dim intMask As Integer

    Max = 0

    ' コンストラクタでログ初期化とファイルリードをやってしまう･･････(ま、ええか)
    Call subInitLog
    Call fncGetOHTMonTextFileData
    ReDim m_intData(Max - 1) As Integer
    ReDim m_blnResetReq(Max - 1) As Boolean
    ReDim m_blnResetReqClr(Max - 1) As Boolean
    ' Ins. 2015/11/05 by Y.Tanabe ***>
    ReDim m_intData2(Max - 1) As Integer
    ReDim m_blnContinueReq(Max - 1) As Boolean
    ReDim m_blnContinueReqClear(Max - 1) As Boolean
    ' <***

End Sub

Private Sub Class_Terminate()

    ' 特に必要無いが･･････
    Erase m_typOHTMonTextType()
    Erase m_intData()
    Erase m_blnResetReq()
    Erase m_blnResetReqClr()
    ' Ins. 2015/11/05 by Y.Tanabe ***>
    Erase m_intData2()
    Erase m_blnContinueReq()
    Erase m_blnContinueReqClear()
    ' <***

End Sub

' INIﾌｧｲﾙからテキストデータを読み込む
Private Sub fncGetOHTMonTextFileData()

    Dim intLp1          As Integer
    Dim intLp2          As Integer
    Dim strWork         As String
    Dim strTextFile     As String
    Dim strSection      As String
    Dim strEntry        As String
    Dim pLine           As New StringListClass

    Err.Clear: On Error Resume Next

    ' Text Inifile名 取得
    strTextFile = SYS_MAIN_DIR & SYS_SUB_DIR & SYS_LIST1_DIR & DEFP_OHTIF_FILE
    strWork = Trim(GetIniFileEntry(strTextFile, "[" & DEFP_SECTION_1 & "]", DEFP_ENTRY_1))
    If (DegitCheck(strWork) = 1) Then
        Max = CInt(strWork)
    End If
    If Max > 0 Then
        ReDim m_typOHTMonTextType(Max - 1) As OHTMonTextType
        For intLp1 = 0 To Max - 1
            strSection = "[" & DEFP_SECTION_2 & Format(intLp1, "00") & "]"
            ' Address
            strWork = Trim(GetIniFileEntry(strTextFile, strSection, DEFP_ENTRY_2))
            TextAddr(intLp1) = CLng(strWork)
            ' ResetAddr
            strWork = Trim(GetIniFileEntry(strTextFile, strSection, DEFP_ENTRY_3))
            TextResetAddr(intLp1) = CLng(strWork)
            ' ResetBit
            strWork = Trim(GetIniFileEntry(strTextFile, strSection, DEFP_ENTRY_4))
            TextResetBit(intLp1) = CInt(strWork)
            ' ValidBit
            strWork = Trim(GetIniFileEntry(strTextFile, strSection, DEFP_ENTRY_5))
            TextValidBit(intLp1) = CInt(strWork)
            ' PortNo
            strWork = Trim(GetIniFileEntry(strTextFile, strSection, DEFP_ENTRY_6))
            TextPortNo(intLp1) = CInt(strWork)
            ' PortName
            strWork = Trim(GetIniFileEntry(strTextFile, strSection, DEFP_ENTRY_7))
            TextPortName(intLp1) = strWork
            ' Ins. 2015/11/05 by Y.Tanabe ***>
            ' ViolationBit
            strWork = Trim(GetIniFileEntry(strTextFile, strSection, DEFP_ENTRY_9))
            ViolationBit(intLp1) = strWork
            ' Address2
            strWork = Trim(GetIniFileEntry(strTextFile, strSection, DEFP_ENTRY_10))
            TextContinueAddr(intLp1) = strWork
            ' ContinueBit
            strWork = Trim(GetIniFileEntry(strTextFile, strSection, DEFP_ENTRY_11))
            ContinueBit(intLp1) = strWork
            ' <***
            For intLp2 = 0 To 15
                strEntry = DEFP_ENTRY_8 & Format(intLp2, "00")
                pLine.CommaText = Trim(GetIniFileEntry(strTextFile, strSection, strEntry))
                TextBitName(intLp1, intLp2) = pLine.Strings(0)
                TextDirection(intLp1, intLp2) = pLine.Strings(1)
            Next intLp2
        Next intLp1
    Else
        ' エラー(OHT_IFLOG.INI の設定異常)
        ReDim m_typOHTMonTextType(0) As OHTMonTextType
        TextAddr(0) = 0
        TextResetAddr(0) = 0
        TextResetBit(0) = 0
        TextValidBit(0) = 0
        ' Ins. 2015/11/05 by Y.Tanabe ***>
        ViolationBit(0) = 0
        TextContinueAddr(0) = 0
        ContinueBit(0) = 0
        ' <***
        TextPortNo(0) = 0
        TextPortName(0) = ""
        For intLp2 = 0 To 15
            TextBitName(0, intLp2) = ""
            TextDirection(0, intLp2) = ""
        Next intLp2
    End If

End Sub

Public Function fncProcess() As Integer

    Dim blnLog      As Boolean
    Dim intLp1      As Integer
    Dim intLp2      As Integer
    Dim intRet      As Integer
    Dim intOld      As Integer
    Dim intBit      As Integer
    Dim intWord     As Integer
    Dim lngAddr     As Long
    Dim lngOnOff    As Long
    Dim lngRstAddr  As Long
    Dim intRstBit   As Integer
    Dim lngContAddr As Long
    Dim intContBit  As Integer

    For intLp1 = 0 To Max - 1
        lngAddr = TextAddr(intLp1)
        Data(intLp1) = fncGetMelsecData_Word(lngAddr)
        intOld = fncGetMelsecData_Word(lngAddr, True)
        ' 現在値と前回値をビット単位で比較
        For intLp2 = 0 To 15
            If intLp2 = 15 Then
                intBit = DEEP_MASK_BIT15
            Else
                intBit = 2 ^ intLp2
            End If
            If (Data(intLp1) And intBit) <> (intOld And intBit) Then
                ' 現在値と前回値が違うときはログに残す
                lngOnOff = Data(intLp1) And intBit
                blnLog = fncWriteLog(intLp1, intLp2, lngOnOff, intNowBilingalFlag)
            End If
        Next intLp2

        lngRstAddr = TextResetAddr(intLp1)
        intRstBit = TextResetBit(intLp1)
        intWord = fncGetMelsecData_Word(lngRstAddr)
        If ResetReq(intLp1) Then
            ' リセット要求があったときはログに残す
            blnLog = fncWriteLog(intLp1, intLp2, lngOnOff, intNowBilingalFlag, 1)

            Call fncWriteOpLog%("OHT", "", "OHT I/F E84 : Reset Button Click", "OHT I/F E84 : Reset Button Click", _
                                "0", _
                                GetCurrentLoginUserName$, intNowBilingalFlag%)
                                
            ' <***
            ' リセット要求 OFF
            ResetReq(intLp1) = False
            ' リセットクリア要求 ON
            ResetReqClr(intLp1) = True
            ' リセット出力 ON
            Call subSetMelsecData_Word(lngRstAddr, intWord Or intRstBit)
            intRet = fncPLC_DynamicWrite("", lngRstAddr, 1)
            If intRet <> 0 Then
                fncProcess = -1
                Exit Function
            End If
        ElseIf ResetReqClr(intLp1) Then
            ' リセットクリア要求 OFF
            ResetReqClr(intLp1) = False
            ' リセット出力 OFF
            Call subSetMelsecData_Word(lngRstAddr, intWord And (Not (intRstBit)))
            intRet = fncPLC_DynamicWrite("", lngRstAddr, 1)
            If intRet <> 0 Then
                fncProcess = -1
                Exit Function
            End If
        End If
        
        ' Ins. 2015/11/05 by Y.Tanabe ***>
        lngContAddr& = TextContinueAddr(intLp1)
        Data2(intLp1) = fncGetMelsecData_Word(lngContAddr&)
        intContBit% = ContinueBit(intLp1)
        intWord = fncGetMelsecData_Word(lngContAddr&)
        If ContinueReq(intLp1) Then
            ' 継続要求があったときはログに残す
            blnLog = fncWriteLog(intLp1, intLp2, lngOnOff, intNowBilingalFlag, 2)

            Call fncWriteOpLog%("OHT", "", "Access Mode Violation : Continue Button Click", "Access Mode Violation : Continue Button Click", _
                                "0", _
                                GetCurrentLoginUserName$, intNowBilingalFlag%)
                                
                                
                                
            ' <***
            ' 継続要求 OFF
            ContinueReq(intLp1) = False
            ' 継続要求クリア ON
            ContinueReqClear(intLp1) = True
            ' 継続要求出力 ON
            Call subSetMelsecData_Word(lngRstAddr, intWord Or intContBit%)
            intRet = fncPLC_DynamicWrite("", lngRstAddr, 1)
            If intRet <> 0 Then
                fncProcess = -1
                Exit Function
            End If
        ElseIf ContinueReqClear(intLp1) Then
            ' 継続クリア要求 OFF
            ContinueReqClear(intLp1) = False
            ' 継続要求クリア出力 OFF
            Call subSetMelsecData_Word(lngRstAddr, intWord And (Not (intContBit%)))
            intRet = fncPLC_DynamicWrite("", lngRstAddr, 1)
            If intRet <> 0 Then
                fncProcess = -1
                Exit Function
            End If
        End If
        ' <***
    Next intLp1
    fncProcess = 0

End Function

' OHT Log の初期化
Private Sub subInitLog( _
    Optional ByVal intLimit As Integer = MDEF_PRO_DEF_LOG_DATE_MAX%)

    Dim strLogFolder    As String

    Err.Clear: On Error Resume Next

    Set m_clsLog = Nothing
    Set m_clsLog = New TextLogClass

    strLogFolder$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_DATABASE_DIR$ & SYS_OHT_LOG_DIR$

    If Len(Trim$(Dir$(strLogFolder$, vbDirectory))) <= 0 Then
        MkDir strLogFolder$
    End If

    Call m_clsLog.subInitLogSetting(strLogFolder$, intLimit%)

End Sub

Private Function fncWriteLog(ByVal intNo As Long, ByVal intBit As Integer, ByVal lngOnOff As Long, ByVal intJorE_Flag As Integer, _
                             Optional ByVal intMode As Integer = 0) As Boolean

    Dim blnRet              As Boolean
    Dim intTime             As Integer
    Dim strMes              As String
    Dim strCaption          As String
    Dim strMessage          As String

    ' Error Message表示時間設定
    intTime = 3000
    strMes = CStr(TextPortNo(intNo)) & "," _
             & TextPortName(intNo) & ","
    If intMode = 0 Then
        strMes = strMes & TextBitName(intNo, intBit) & ","
        If TextDirection(intNo, intBit) = DEFP_DiR_OUT Then
            strMes = strMes & "OUT"
        ElseIf TextDirection(intNo, intBit) = DEFP_DiR_IN Then
            strMes = strMes & "IN"
        Else
            strMes = strMes & "---"
        End If
        strMes = strMes & ","
        If lngOnOff <> 0 Then
            strMes = strMes & "ON"
        Else
            strMes = strMes & "OFF"
        End If
    ' Rep. 2015/11/05 by Y.Tanabe ***>
    'Else
    '    strMes = strMes & "Reset,,"
    ElseIf intMode = 1 Then
        strMes = strMes & "Reset,,"
        
    ElseIf intMode = 2 Then
        strMes = strMes & "Accss Mode Violation Continue,,"
    ' <***
    End If
    strMes = Format(Now, "yyyy/mm/dd hh:nn:ss,") & strMes

    ' ログ書込
    blnRet = m_clsLog.fncWriteLog(strMes)

    ' エラー判定
    If (Not blnRet) Then
        ' 書込失敗
        strCaption = "Log File Write error."
        strMessage = "OHT log file write error."

        Call frmMsgBox.ShowMessageBox(strCaption, strMessage, intTime)
    End If
    fncWriteLog = blnRet

End Function
