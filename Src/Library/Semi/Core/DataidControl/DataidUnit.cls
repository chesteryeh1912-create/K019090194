VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "DataidUnit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：DATAID単体ｸﾗｽ
' ﾌｧｲﾙ正式名：DataidUnit.cls
' ﾌｧｲﾙの説明：DATAIDのﾃﾞｰﾀを単体で持つｸﾗｽ
'
'                       FirstRev.   2009/03/09 By T.Tometsuka. 設計
'                       Rev 00      2009/03/10 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/04/01 By T.Tometsuka. 抹消時の処理追加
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
' 外部提供 列挙定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Enum E_EventCtrlDATAID
    eecd_void = 0                           ' 無効値(既定DATAID以外のﾕｰｻﾞｰ定義の場合あり)
    EquipmentOffLine = 1            ' 1:Equipment Off-Line
    ControlStateLocal               ' 2:Local
    ControlStateRemote              ' 3:Remote
    '
    AlarmDetected = 21              ' 21:Alarm set
    AlarmCleared                    ' 22:Alarm clear
    OperatorEqConstantChg           ' 23:Equipment constant change
    MessageRecognition              ' 24:Message check
    OperatorCommandIssued           ' 25:Operation Command
    '
    EqStatusManual = 51             ' 51:Equipment status change to Manual
    EqStatusAuto                    ' 52:Equipment status change to Auto
    ProcessProgramChange            ' 53:Process program change report
    SignalLightChg                  ' 54:Signal light status change
    RFIDUnuse                       ' 55:RFID status change to Unuse
    RFIDUse                         ' 56:RFID status change to Use
    '
    AMSM01 = 61                     ' 61:Access Mode 状態遷移01 No State -> Manual
    AMSM01_2                        ' 62:Access Mode 状態遷移01 No State -> Auto
    AMSM02                          ' 63:Access Mode 状態遷移02 Manual -> Auo
    AMSM03                          ' 64:Access Mode 状態遷移03 Auto -> Manual
    '
    PSM01 = 71                      ' 71:Processing 状態遷移01 Init -> Idle
    PSM02                           ' 72:Processing 状態遷移02 Idle -> Setup
    PSM03                           ' 73:Processing 状態遷移03 Setup -> Ready
    PSM04                           ' 74:Processing 状態遷移04 Ready -> Executing
    PSM05                           ' 75:Processing 状態遷移05 Executing -> Idle
    PSM06                           ' 76:Processing 状態遷移06 Processing Active -> Idle
    PSM07                           ' 77:Processing 状態遷移07 Processing Active -> Idle
    PSM08                           ' 78:Processing 状態遷移08 Executing -> Pause
    PSM09                           ' 79:Processing 状態遷移09 Executing -> Pause
    PSM10                           ' 80:Processing 状態遷移10 Pause -> Executing
    '
    MaterialReceived = 91           ' 91:Material Arrive
    MaterialRemoved                 ' 92:Material Remove
    '
    LPTSM01 = 101                   ' 101:Load Port Transfer 状態遷移01 No State -> Out Of Service
    LPTSM01_2                       ' 102:Load Port Transfer 状態遷移01 No State -> In Service
    LPTSM02                         ' 103:Load Port Transfer 状態遷移02 Out Of Service -> In Service
    LPTSM03                         ' 104:Load Port Transfer 状態遷移03 In Service -> Out Of Service
    LPTSM04                         ' 105:Load Port Transfer 状態遷移04 In Service -> Transfer Ready
    LPTSM04_2                       ' 106:Load Port Transfer 状態遷移04 In Service -> Transfer Blocked
    LPTSM05                         ' 107:Load Port Transfer 状態遷移05 Transfer Ready -> Ready To Load
    LPTSM05_2                       ' 108:Load Port Transfer 状態遷移05 Transfer Ready -> Ready To Unload
    LPTSM06                         ' 109:Load Port Transfer 状態遷移06 Ready To Load -> Transfer Blocked
    LPTSM07                         ' 110:Load Port Transfer 状態遷移07 Ready To Unload -> Transfer Blocked
    LPTSM08                         ' 111:Load Port Transfer 状態遷移08 Transfer Blocked -> Ready To Load
    LPTSM09                         ' 112:Load Port Transfer 状態遷移09 Transfer Blocked -> Ready To Unload
    LPTSM10                         ' 113:Load Port Transfer 状態遷移10 Transfer Blocked -> Transfer Ready
    '
    LPCASM01 = 121                  ' 121:Load Port Carrier Association 状態遷移01 No State -> Not Associated
    LPCASM02                        ' 122:Load Port Carrier Association 状態遷移02 No Associated -> Associated
    LPCASM03                        ' 123:Load Port Carrier Association 状態遷移03 Associated -> Not Associated
    LPCASM04                        ' 124:Load Port Carrier Association 状態遷移04 Associated -> Associated
    '
    LPRSM01 = 131                   ' 131:Load Port Reservation 状態遷移01 No State -> Not Reserved
    LPRSM02                         ' 132:Load Port Reservation 状態遷移02 Not Reserved -> Reserved
    LPRSM03                         ' 133:Load Port Reservation 状態遷移03 Reserved -> Not Reserved
    '
    CarrierClamped = 141            ' 141:Carrier Clamp
    CarrierUnclamped                ' 142:Carrier Unclamp
    '
    CarrierOpened = 151             ' 151:Carrier Opened
    CarrierClosed                   ' 152:Carrier Closed
    '
    CarrierUndocked = 161           ' 161:Carrier Undock
    CarrierDocked                   ' 162:Carrier Dock
    '
    COSM01 = 201                    ' 201:Carrier Object 状態遷移01 No State -> Carrier
    COSM02                          ' 202:Carrier Object 状態遷移02 No State -> ID Not Read
    COSM03                          ' 203:Carrier Object 状態遷移03 No State -> Waiting For Host
    COSM04                          ' 204:Carrier Object 状態遷移04 No State -> ID Verification OK
    COSM05                          ' 205:Carrier Object 状態遷移05 No State -> ID Verification Fail
    COSM06                          ' 206:Carrier Object 状態遷移06 ID Not Read -> ID Verification OK
    COSM07                          ' 207:Carrier Object 状態遷移07 ID Not Read -> Waiting For Host
    COSM08                          ' 208:Carrier Object 状態遷移08 Waiting For Host -> ID Verification OK
    COSM09                          ' 209:Carrier Object 状態遷移09 Waiting For Host -> ID Verification Fail
    COSM10                          ' 210:Carrier Object 状態遷移10 ID Not Read -> Waiting For Host
    COSM11                          ' 211:Carrier Object 状態遷移11 ID Not Read -> ID Ferification OK
    COSM12                          ' 212:Carrier Object 状態遷移12 No State -> SlotMap Not Read
    COSM13                          ' 213:Carrier Object 状態遷移13 SlotMap Not Read -> SlotMap Verification OK
    COSM14                          ' 214:Carrier Object 状態遷移14 SlotMap Not Read -> Waiting For Host
    COSM15                          ' 215:Carrier Object 状態遷移15 Waiting For Host -> SlotMap Verification OK
    COSM16                          ' 216:Carrier Object 状態遷移16 Waiting For Host -> SlotMap Verification Fail
    COSM17                          ' 217:Carrier Object 状態遷移17 No State -> Not Accessed
    COSM18                          ' 218:Carrier Object 状態遷移18 Not Accessed -> In Access
    COSM19                          ' 219:Carrier Object 状態遷移19 In Access -> Carrier Complete
    COSM20                          ' 220:Carrier Object 状態遷移20 In Access -> Carrier Stopped
    COSM21                          ' 221:Carrier Object 状態遷移21 Carrier -> No State
    '
    CarrierIDReadFail = 241         ' 241:CarrierID Read Fail Report
    ' Ins. 2015/10/09 by Y.Tanabe ***>
    IDReaderAvailable               ' 242:ｷｬﾘｱID読取可能
    IDRaaderUnavailable             ' 243:ｷｬﾘｱID読取不可
    ' <***
    '
    CarrierLocationChanged = 251    ' 251:Carrier Location Change
    '
    SLSM01 = 261                    ' 261:Substrate Location 状態遷移01 Unoccupied -> Occupied
    SLSM02                          ' 262:Substrate Location 状態遷移02 Occupied -> Unoccupied
    '
    SOSM01 = 271                    ' 271:Substrate Object 状態遷移01 No State -> At Source
    SOSM02                          ' 272:Substrate Object 状態遷移02 Source -> At Work
    SOSM03                          ' 273:Substrate Object 状態遷移03 At Work -> At Source
    SOSM04                          ' 274:Substrate Object 状態遷移04 At Work -> At Work
    SOSM05                          ' 275:Substrate Object 状態遷移05 At Work -> At Destination
    SOSM06                          ' 276:Substrate Object 状態遷移06 At Destination -> At Work
    SOSM07                          ' 277:Substrate Object 状態遷移07 At Destination -> Extinction
    SOSM08                          ' 278:Substrate Object 状態遷移08 At Destination -> At Source
    SOSM09                          ' 279:Substrate Object 状態遷移09 Any Substrate Substate -> Extinction
    SOSM10                          ' 280:Substrate Object 状態遷移10 No State -> Needs Processing
    SOSM11                          ' 281:Substrate Object 状態遷移11 Needs Processing -> In Process
    SOSM12                          ' 282:Substrate Object 状態遷移12 In Process -> Process Complete
    SOSM13                          ' 283:Substrate Object 状態遷移13 In Process Needs Processing
    SOSM14                          ' 284:Substrate Object 状態遷移14 Needs Processing -> Process Complete
    ' Ins. 2015/11/26 by Y.Tanabe ***>
    SOSM16                          ' 286:Substrate Object 状態遷移16 NoState -> NotConfirmed
    SOSM17                          ' 287:Substrate Object 状態遷移17 NotConfirmed -> Confirmed
    SOSM18                          ' 288:Substrate Object 状態遷移18 NotConfirmed -> Waiting For Host(ID読取異常)
    SOSM19                          ' 289:Substrate Object 状態遷移19 NotConfirmed -> Waiting For Host(ID不一致)
    SOSM20                          ' 290:Substrate Object 状態遷移20 Waiting For Host -> Confirmed
    SOSM21                          ' 291:Substrate Object 状態遷移21 Waiting For Host -> Confirmation Failed
    ' <***
    '
    CarrierCancel = 301             ' 301:Cancel report
    LotProcessStart                 ' 302:Lot process start
    LotProcessCompleteData          ' 303:Lot process complete data
    LotProcessComplete              ' 304:Lot process complete
    WaferProStart                   ' 305:Wafer process start
    WaferProCompleteData            ' 306:Wafer process complete data
    WaferProComplete                ' 307:Wafer process complete
    GlassProCompleteData            ' 308:Glass process complete data
    GlassProComplete                ' 309:Glass process complete
    WaferUnsettled = 331            ' 331:When it is returned to carrier without wafer process
    QRReadErr = 341                 ' 341:QR code read error
    NotchDetectErr = 343            ' 343:Notch detection error
    ' Ins. 2015/11/04 by Y.Tanabe ***>
    WaferAignmentErr                ' 344:ウエハｱﾗｲﾒﾝﾄ異常
    PeelStartPosDetectErr           ' 345:ピール開始位置検知異常
'akliu20240822 insert
    PeelCCDResult                   ' 346: peeling CCD image result
    WaferIDReadErr = 351            ' 351:WaferID read error
    FrameIDReadErr                  ' 352:FrameID read error
    ' <***
    '
    CJSM01 = 401                    ' 401:Control Job 状態遷移01 No State -> Queued
    CJSM02                          ' 402:Control Job 状態遷移02 Queued -> No State
    CJSM03                          ' 403:Control Job 状態遷移03 Queued -> Selected
    CJSM04                          ' 404:Control Job 状態遷移04 Selected -> Queued
    CJSM05                          ' 405:Control Job 状態遷移05 Selected -> Executing
    CJSM06                          ' 406:Control Job 状態遷移06 Selected -> WaitingForStart
    CJSM07                          ' 407:Control Job 状態遷移07 WaitingForStart -> Executing
    CJSM08                          ' 408:Control Job 状態遷移08 Executing -> Paused
    CJSM09                          ' 409:Control Job 状態遷移09 Paused -> Executing
    CJSM10                          ' 410:Control Job 状態遷移10 Executing -> Completed
    CJSM11                          ' 411:Control Job 状態遷移11 Active -> Completed (Stopped)
    CJSM12                          ' 412:Control Job 状態遷移12 Active -> Completed (Aborted)
    CJSM13                          ' 413:Control Job 状態遷移13 Completed -> No State
    '
    PJSM01 = 451                    ' 451:Process Job 状態遷移01 No State -> Queued/Pooled
    PJSM02                          ' 452:Process Job 状態遷移02 Queued/Pooled -> Setting Up
    PJSM03                          ' 453:Process Job 状態遷移03 Setting Up -> Waiting For Start
    PJSM04                          ' 454:Process Job 状態遷移04 Setting Up -> Processing
    PJSM05                          ' 455:Process Job 状態遷移05 Waiting For Start -> Processing
    PJSM06                          ' 456:Process Job 状態遷移06 Processing -> Process Complete
    PJSM07                          ' 457:Process Job 状態遷移07 Post Active -> No State
    PJSM08                          ' 458:Process Job 状態遷移08 Executing -> Pausing
    PJSM09                          ' 459:Process Job 状態遷移09 Pausing -> Paused
    PJSM10                          ' 460:Process Job 状態遷移10 Pause -> Executing
    PJSM11                          ' 461:Process Job 状態遷移11 Executing -> Stopping
    PJSM12                          ' 462:Process Job 状態遷移12 Pause -> Stopping
    PJSM13                          ' 463:Process Job 状態遷移13 Executing -> Aborting
    PJSM14                          ' 464:Process Job 状態遷移14 Stopping -> Aborting
    PJSM15                          ' 465:Process Job 状態遷移15 Pause -> Aborting
    PJSM16                          ' 466:Process Job 状態遷移16 Aborting -> Aborted
    PJSM17                          ' 467:Process Job 状態遷移17 Stopping -> Stopped
    PJSM18                          ' 468:Process Job 状態遷移18 Queued/Pooled -> No State
    '
    LP1_TP1_AlarmCleared = 601      ' 601:LP1 TP1タイムアウト解除
    LP1_TP1_AlarmSet = 611          ' 611:LP1 TP1タイムアウト発生
    LP1_TP2_AlarmCleared = 621      ' 621:LP1 TP2タイムアウト解除
    LP1_TP2_AlarmSet = 631          ' 631:LP1 TP2タイムアウト発生
    LP1_TP3_AlarmCleared = 641      ' 641:LP1 TP3タイムアウト解除
    LP1_TP3_AlarmSet = 651          ' 651:LP1 TP3タイムアウト発生
    LP1_TP4_AlarmCleared = 661      ' 661:LP1 TP4タイムアウト解除
    LP1_TP4_AlarmSet = 671          ' 671:LP1 TP4タイムアウト発生
    LP1_TP5_AlarmCleared = 681      ' 681:LP1 TP5タイムアウト解除
    LP1_TP5_AlarmSet = 691          ' 891:LP1 TP5タイムアウト発生
    LP1_AVLD_AlarmCleared = 701     ' 701:LP1 アクセスモード違反(搬入時) OFF
    LP1_AVLD_AlarmSet = 711         ' 711:LP1 アクセスモード違反(搬入時) ON
    LP1_AVUL_AlarmCleared = 721     ' 721:LP1 アクセスモード違反(搬出時) OFF
    LP1_AVUL_AlarmSet = 731         ' 731:LP1 アクセスモード違反(搬出時) ON
    '
    SubstrateIDReaderAvailable1 = 901   ' 901:FrameID利用可能
    SubstrateIDReaderAvailable2         ' 902:WaferID利用可能
    SubstrateIDReaderAvailable3         ' 903:QRCode利用可能
    SubstrateIDReaderUnavailable1 = 911 ' 911:FrameID利用不可
    SubstrateIDReaderUnavailable2       ' 912:WaferID利用不可
    SubstrateIDReaderUnavailable3       ' 913:QRCode利用不可
End Enum

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ﾌﾟﾛﾊﾟﾃｨ変数 (実情はPublic宣言)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public enmDataid        As E_EventCtrlDATAID


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Const MDEF_CEID_UNIT_MAX        As Long = 1     ' DATAID毎のCEID許容ﾘﾝｸ数(仕様に合わせて変更する事)


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private m_strTitle      As String   ' DataID 表示名称
'Ins.2015/10/14 Y.Tanabe ***> ' 20210514 allen add
Private m_strCeidTitle  As String   ' CeidName Host送信用
'<***
Private mclsCeidList    As New StringListClass

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Copy
' 機  能：自身へのｺﾋﾟｰを受ける
' 引  数：CeidUnit : ｺﾋﾟｰ元
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function Copy(ByRef pSrc As DataidUnit) As Boolean

    Dim blnRet  As Boolean
    Dim lngLp   As Long
    Dim lngAns  As Long
    Dim strAns  As String
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    blnRet = False
    
    If (pSrc Is Nothing) Then
        GoTo ExitFunc
    End If
    
    If (pSrc Is Me) Then
        GoTo ExitFunc
    End If
    
    Call Me.CeidDel
    
    Me.enmDataid = pSrc.enmDataid
    
    lngLp = 0
    Do While (lngLp < pSrc.CeidCount)
    
        With pSrc
        
            strAns = .CeidName(lngLp)
            If strAns = "" Then
                GoTo ExitFunc
            End If
            
            lngAns = Me.CeidAdd(strAns)
            If lngAns < 0 Then
                GoTo ExitFunc
            End If
        
            lngAns = Me.CeidIndex(strAns)
            If lngAns < 0 Then
                GoTo ExitFunc
            End If
            
        End With
        
        lngLp = lngLp + 1
    Loop

    blnRet = True
    
ExitFunc:
    On Error GoTo 0
    Copy = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CeidAdd
' 機  能：自身のﾘｽﾄにCEIDを追加する
' 引  数：String : CEID
' 戻り値：Long : 追加されたｲﾝﾃﾞｯｸｽ (0～)  0未満はNG
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CeidAdd(ByVal strCEID As String) As Long

    Dim lngRet  As Long
    Dim strWork As String
    
    
    lngRet = -1
    
    If MDEF_CEID_UNIT_MAX <= Me.CeidCount Then
        lngRet = -2     ' これ以上のCEIDﾘﾝｸ追加はできない
        GoTo ExitFunc
    End If
        
    If 0 <= Me.CeidIndex(strCEID) Then
        lngRet = -3     ' 重複したﾘﾝｸ
        GoTo ExitFunc
    End If
    
    strWork = Trim(strCEID)
    lngRet = mclsCeidList.Add(strWork)
    
ExitFunc:
    CeidAdd = lngRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：CeidCount
' 出   力：自身にﾘﾝｸしているCEIDﾘｽﾄの数
' ===========================================================================
Public Property Get CeidCount() As Long

    CeidCount = mclsCeidList.Count
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CeidDel
' 機  能：自身のﾘｽﾄからCEIDを削除する
' 引  数：String : CEID、省略した場合は全て削除する
' 戻り値：Long : 結果 0:成功 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CeidDel(Optional ByVal strCEID As String = "") As Long

    Dim lngRet  As Long
    Dim lngIdx  As Long
    Dim lngAns  As Long
    
    
    lngRet = -1
    
    If strCEID = "" Then
        Call mclsCeidList.Clear
        lngRet = 0
        GoTo ExitFunc
    End If
    
    lngIdx = Me.CeidIndex(strCEID)
    If lngIdx < 0 Then
        lngRet = -2
        GoTo ExitFunc
    End If
    
    lngAns = Me.CeidDelIndex(lngIdx)
    If lngAns <> 0 Then
        lngRet = -3
        GoTo ExitFunc
    End If
    
    lngRet = 0
    
ExitFunc:
    CeidDel = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CeidDelIndex
' 機  能：自身のﾘｽﾄからCEIDをｲﾝﾃﾞｯｸｽ指定で削除する
' 引  数：Long : CEID
' 戻り値：Long : 結果 0:成功 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CeidDelIndex(ByVal lngIndex As Long) As Long

    Dim lngRet  As Long
    
    
    lngRet = -1
    If lngIndex < 0 Or Me.CeidCount <= lngIndex Then
        lngRet = -2
        GoTo ExitFunc
    End If
    
    Call mclsCeidList.Delete(lngIndex)
    
    lngRet = 0
    
ExitFunc:
    CeidDelIndex = lngRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：CeidIndex
' 出   力：名前指定によるCEIDﾘｽﾄのｲﾝﾃﾞｯｸｽ
' ===========================================================================
Public Property Get CeidIndex(ByVal Ceid As String) As Long

    Dim lngRet  As Long
    Dim lngLp   As Long
    Dim strWork As String
    
    
    lngRet = -1
    strWork = UCase(Trim(Ceid))
    
    lngLp = 0
    Do While (lngLp < Me.CeidCount)
        If UCase(Trim(Me.CeidName(lngLp))) = strWork Then
            lngRet = lngLp
            Exit Do
        End If
        lngLp = lngLp + 1
    Loop
    
    CeidIndex = lngRet
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CeidList
' 機  能：自身のCEIDﾘｽﾄを返す
' 引  数：StringList : ﾘｽﾄ格納用
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CEIDList(ByRef pList As StringListClass) As Boolean

    Dim blnRet  As Boolean
    Dim lngLp   As Long
    
    
    blnRet = False
    
    If (pList Is Nothing) Then
        blnRet = False
        GoTo ExitFunc
    End If
    
    Call pList.Clear
    
    lngLp = 0
    Do While (lngLp < Me.CeidCount)
        Call pList.Add(Me.CeidName(lngLp))
        lngLp = lngLp + 1
    Loop
    
    blnRet = True
    
ExitFunc:
    CEIDList = blnRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：CeidName
' 出   力：ｲﾝﾃﾞｯｸｽ指定によるCEIDﾘｽﾄの名前
' ===========================================================================
Public Property Get CeidName(ByVal Index As Long) As String

    Dim pLine   As New StringListClass
    
    
    If Index < 0 Or Me.CeidCount <= Index Then
        Exit Property
    End If
    
    pLine.CommaText = mclsCeidList.Strings(Index)
    
    CeidName = pLine.Strings(0)
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    Me.enmDataid = E_EventCtrlDATAID.eecd_void
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：TitleName
' 入   力：データIDの表示名称
' ===========================================================================
Public Property Let TitleName(ByVal strName As String)

    m_strTitle$ = strName$
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：TitleName
' 出   力：データIDの表示名称
' ===========================================================================
Public Property Get TitleName() As String

    TitleName = m_strTitle$
    
End Property
'Ins.2015/10/14 Y.Tanabe ***> ' 20210514 allen add
' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：TitleName
' 入   力：データIDの表示名称
' ===========================================================================
Public Property Let CeidTitleName(ByVal strName As String)

    m_strCeidTitle$ = strName$
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：TitleName
' 出   力：データIDの表示名称
' ===========================================================================
Public Property Get CeidTitleName() As String

    CeidTitleName = m_strCeidTitle$
    
End Property
'<-----' 20210514 allen add

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：IDString
' 出   力：データID番号を文字列に変換する
' ===========================================================================
Public Property Get IDString() As String

    IDString = Right$(Space(3) & CStr(Me.enmDataid), 3)

End Property

