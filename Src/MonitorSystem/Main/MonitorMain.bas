Attribute VB_Name = "MonitorMainModule"



'============================================================================
'
'       Line Control Monitor
'
'           [ MonitorMain ]
'
'           Monitoring main program
'
'
'                           First-Revision  2000/05/03
'                                  Code-By  K.Hirose
'                             2nd-Revision  2000/10/16
'                                  Code-By  H.Tozawa
'                             3rd-Revision  2007/02/13
'                                  Code-By  T.Moriyama
'
'============================================================================
'
Option Explicit
Public GlassBat As Integer ' allen 20201016 fix last carrierSlot
Public g_AlignOffsetX               As Double
Public g_AlignOffsetY               As Double
Public g_LaserOffset                As Double
Public g_LaserOffset2               As Double
Public g_lblPres1_min               As Double
Public g_lblPres1_max               As Double
Public g_lblPres2_min               As Double
Public g_lblPres2_max               As Double
Public g_lblPres3_min               As Double
Public g_lblPres3_max               As Double
Public g_lblPres4_min               As Double
Public g_lblPres4_max               As Double
Public g_lblPres5_min               As Double
Public g_lblPres5_max               As Double
Public g_lblPres6_min               As Double
Public g_lblPres6_max               As Double
' allen 20181206
Public LaserFramMin As Double
Public LaserFramMax As Double
Public PeelFramMin As Double
Public PeelFramMax As Double
' allen 20181206
Public bCancelJob As Boolean
Public intCancelJob As Integer
'Public PJClearUse As Boolean ' allen 20210803
Public Const DEF_SERVICEWATCH       As Long = 3
Public Const DEF_SERVICEWATCH2      As Long = 1
Public m_lngServiceWatch(1 To 5)    As Long
Public g_lngChkAscModeOK(1 To 4)    As Long      ' 0: NoState,     1: WaitChangeOK,    2: ChangeOK'steven 20170810
Public g_blnChangeMode(1 To 4)      As Boolean   'steven 20170810
Public g_blnSetAscMode(1 To 4)      As Boolean   'steven 20170816
Public g_strSoftRevDate             As String    'steven 20170818
' 20200210 NPort RFID
Public NPort_RFID(1 To 2)             As String ' 20230309 allen fix
Public TPJ_PPID(1 To 75) As TPJType ' allen 20210811
'Public RFID_Step6(1 To 4) As Boolean ' allen 20210825 20230320 allen mark
Private Const MDEF_MEI_NETWORK_NO_DEF _
                                As Long = &H0&              ' Default network no
Private Const MDEF_MEI_PC_NO_DEF _
                                As Long = &HFF&             ' Default PC no
'
Private Const MDEF_MEI_REQUNIT_IO_NO _
                                As Long = &H3FF&            ' Unit I/O
Private Const MDEF_MEI_REQUNIT_KYOKU_NO _
                                As Long = &H0&              ' Unit station name

Private Const MDEF_PLC_READ_TIMEOUT As Long = 10000         ' msec
Private Const MDEF_PLC_READ_TIMEOUT2 As Long = 1000         ' msec
Private Const MDEF_INTERFACE_TIMEOUT As Long = 500000       ' msec
Private Const MDEF_INTERFACE_TIMEOUT2 As Long = 300000      ' msec(Mapping use)

Public Const MDEF_BAT_MAX       As Integer = 99             ' Bat no max
Private Const MDEF_ALARM_ADD    As Long = 30000&            ' R30000 alarm bit area start address
Public ContinueRun(0 To 1) As Boolean ' 20210325 allen add
'============================================================================
Private m_lngLoopTime(1 To 2)       As Long
'============================================================================
Public Const MDEF_TEACHING_ADR      As Long = 2200&         ' D2200
Public Const MDEF_TEACHING_CNT      As Long = 1500&

'<--- del. 2018/12/13 J.Hsieh --->
'Public Const MDEF_PARAMETER_ADR     As Long = 1350&         ' D1350
'Public Const MDEF_PARAMETER_CNT     As Long = 50&
'<--- ins. 2018/12/13 J.Hsieh --->
Public Const MDEF_PARAMETER_ADR     As Long = 1320&         ' D1320
'<--- del. 2018/12/24 J.Hsieh --->
'Public Const MDEF_PARAMETER_CNT     As Long = 50&
'<--- ins. 2018/12/24 J.Hsieh --->
Public Const MDEF_PARAMETER_CNT     As Long = 80&

Public Const MDEF_PARATIMER_ADR     As Long = 1400&         ' D1400
Public Const MDEF_PARATIMER_CNT     As Long = 54&

Public Const MDEF_SYSPARAMETER_ADR  As Long = 13000&        ' D13000
Public Const MDEF_SYSPARAMETER_CNT  As Long = 250&

Public Const MDEF_GULD_PARAM_ADR     As Long = 22850&
Public Const MDEF_GULD_PARAM_CNT     As Long = 100&

'Public Const MDEF_GULD_TIMER_ADR     As Long = 22950&    '''martin 20170627
'Public Const MDEF_GULD_TIMER_CNT     As Long = 20&   '''martin 20170627

Public Const MDEF_GULD_SYSPARA_ADR     As Long = 22950&      ' 22970&                '''martin 20170615
Public Const MDEF_GULD_SYSPARA_CNT     As Long = 50&         ' 30&                  '''martin 20170615

Public Const DEFP_TEACHING_DATA$ = "Teaching.DAT"
Public Const DEFP_PARAMETER_DATA$ = "Parameter.DAT"
Public Const DEFP_PARATIMER_DATA$ = "ParaTimer.DAT"
Public Const DEFP_BAT_DATA$ = "BatData.DAT"
Public Const DEFP_GULD_DATA$ = "GULD_Param.DAT"

Public Const MDEF_STR_REV_DATE = "170818"    'steven [important yymmdd] [key]
Private lngTimeRelese As Long ' 20230320
'Private fg As Boolean         ''''   martin 20170624
' 20230320 allen add
Private Declare Function SetProcessWorkingSetSize _
                Lib "kernel32" (ByVal hProcess As Long, _
                                ByVal dwMinimumWorkingSetSize As Long, _
                                ByVal dwMaximumWorkingSetSize As Long) As Boolean

Private Declare Function GetCurrentProcess _
                Lib "kernel32" () As Long
                '***>
'============================================================================
' Object
'============================================================================
'
Public Type SubstrateType
    strSubstID              As String            ' Substrate ID or read board ID received from HOST
    ' Del. 2015/12/10 by Y.Tanabe ===>
    'strAcquiredID           As String           ' FrameID
    '' Ins. 2015/11/27 by Y.Tanabe ***>
    'strAcquiredID2          As String           ' WaferID
    'strAcquiredID3          As String           ' QR code
    '' <***
    ' <===
    strSubstSource          As String           ' Carrier ID + slot ex:ABCXYZ 01
    strSubstDestination     As String           '=CarrierID + ? ex:ABCDEF 01
    strSubstHistory         As String           ' LocationID1|TimeIn1|Timeout1,LocationID2|TimeIn2|Timeout2
    strSubstSubstLocID      As String
    strSubstLotID           As String
    lngSubstMtrlStatus      As Long
    lngSubstState           As Long             ' Substrate transfer status
    lngSubstProcState       As Long             ' Substrate process states
    lngSubstReadingState    As Long             ' Substrate reading states
    lngSubstType            As Long
    
    strSubstLocID           As String
    lngSubstLocState        As Long
    strSubstLocSubstID      As String
    '
    ' Del. 2015/12/10 by Y.Tanabe ***>
    'strSubstIDList          As String           ' Comma separated string
    'strSubstSourceList      As String           ' Comma separated string
    'strSubstDestiList       As String           ' Comma separated string
    'strSubstLocIDList       As String           ' Comma separated string
    'strSubstMtrlStatusList  As String           ' Comma separated string
    ' <***
End Type

' Wafer Data
Public Type WaferDataType                       ' Object that saves wafer processing data message
    strWaferID              As String           ' Wafer ID
    strFrameID              As String           ' FrameID
    strQRCode               As String           ' QR code reading data
    strWaferID_OCR          As String           ' OCR reading wafer ID
    strFrameID_OCR          As String           ' OCR reading frameID
    strQRCode_OCR           As String           ' OCR reading QR code
    strStartDate            As String           ' Start time of wafer processing
    strEndDate              As String           ' End time of wafer processing
    strTableID              As String           ' Table ID

    strLaserCurrent         As String           ' Laser current
    strLaserFilename        As String           ' Laser file name
    strLaserSpeed           As String           ' Laser speed
    strLaserTime            As String           ' Laser use time
    strLaserFrequency       As String           ' Laser frequency
    strLaserInitialPower    As String            ' Laser initial output value
    ' Del. 2015/11/19 by Y.Tanabe ***>
    'intIRLampWaferMidTemp   As Integer          ' Wafer intermediate infrared temperature
    'intIRLampInitialTemp    As Integer          ' Wafer initial infrared temperature
    'intPressureMin          As Integer          ' Peeling process wafer adsorption pressure minimum value
    'intPressureMax          As Integer          ' Peeling process wafer adsorption pressure maximum value
    'strPeelGapSize          As String           ' Peel start position gap size
    ' <***
    ' Ins. 2015/11/19 by Y.Tanabe ***>
    strAlingHistory(1 To 10) As String          ' Alignment stage history (1 to 10)
    strLaserHistory(1 To 10) As String          ' Laser stage history (1 to 10)
    strPeelHistory(1 To 10) As String           ' Peel stage history (1 to 10)
    ' <***
    ' Del. 2015/11/19 by Y.Tanabe ***>
    'strThickness(24)        As String          ' Thickness measurement value
    ' <***
    strWaferEndData         As String           ' Wafer end data
    lngStatusCode           As Long             ' Wafer processing status (bit field)
                                                ' 00.Reserved 0
                                                ' 01.Reserved 1
                                                ' 02.Waiting to start
                                                ' 03.Waiting for wafer transport
                                                ' 04.Prepare for Wafer alignment
                                                ' 05.Skip alignment
                                                ' 06.Unsuccessful of alignment
                                                ' 07.Alignment completed
                                                ' 08.Prepare to read QR code
                                                ' 09.Skip reading QR code
                                                ' 10.Unsuccessful of read QR code
                                                ' 11.Read QR code completed
                                                ' 12.Prepare to use laser
                                                ' 13.Skip using laser
                                                ' 14.Unsuccessful of use laser
                                                ' 15.Useing laser completed
                                                ' 16.Prepare to peel glass
                                                ' 17.Skip peeling glass
                                                ' 18.Unsuccessful of peel glass
                                                ' 19.Peel glass completed
                                                ' 20.Prepare to peel
                                                ' 21.Skip peeling
                                                ' 22.Unsuccessful of peel
                                                ' 23.Peel completed
                                                ' 24.Prepare to out alignment
                                                ' 25.Skip out peeling
                                                ' 26.Unsuccessful of out peel
                                                ' 27.Oue peel completed
                                                ' 28.Processed
    intRecipeNo             As Integer          ' Recipe number
    strRecipeID             As String           ' Recipe ID
    strRecipeEntDate        As String           ' Recipe last update date(yyyymmddhhmmss)
    strGlassID              As String           ' Glass ID
    intLoadPortID           As Integer          ' Load port ID
    intUnloadPortID         As Integer          ' Unload port ID
    intGlassULDPortID       As Integer          ' Glass unload port ID
    intLoadSlotNum          As Integer          ' Load slot number
    intUnloadSlotNum        As Integer          ' Unload slot unmber
    intGlassULDSlotNum      As Integer          ' Glass unload slot number
    strGlassEndDate         As String           ' Glass save time
    typSubstWafer           As SubstrateType
    typSubstGlass           As SubstrateType
    strPRJobID              As String
    SetTPJ_USE_Laser_Current As Boolean ' allen 20210811 laser data set #2
    SetTPJ_UES_Laser_Current_Value As String
    strGlassUnloadCarrierID As String ' 20230309 allen add
    ' 20210811
'TPJ_PPID As String
'TPJ_Use As String
'TPJ_Item As String
'TPJ_Value As String
End Type

' Bat Data
Public Type BatDataType                         ' Object that saves wafer batch processing data message
    strStartDate            As String           ' Start time of batch data (yyyymmddhhmmss)
    strEndDate              As String           ' End time of batch data(yyyymmddhhmmss)
    intCasNo                As Integer          ' Cassette number (Do not distinguish 1 or 2)
    strLot                  As String           ' Spreading lot (input)
    strNum                  As String           ' Quantity (input)
    intProNum               As Integer          ' Number of processed sheets (input)
    intProNum2              As Integer          ' Number of processed sheets (actual)
    intProGlassNum          As Integer          ' Glass save number
    typWafer(1 To 50)       As WaferDataType    ' Wafer status
    lngCasStatus            As Long             ' Cassette status (eNum)
    intRecipeTypeNo         As Integer          ' Recipe type(6" or 8")
    strWaferSize            As String           ' Wafer size(6" or 8")
    intRecipeNo             As Integer          ' Recipe number
    strRecipeID             As String           ' Recipe ID
    strRecipeEntDate        As String           ' End data of recipe (yyyymmddhhmmss)
    strLaserCurrent         As String           ' Laser current
    strLaserSpeed           As String           ' Laser speed
    strLaserFrequency       As String           ' Laser frequency
    strLaserFilename        As String           ' Laser file name
    strCassetteID           As String           ' Cassette ID
    strParamID              As String           ' Parameter ID
    intPeelEdgeFlag         As Integer          ' Peeling edge detection flag
    strLoginUser            As String           ' Login user
    intLPNum                As Integer          ' Loadport number (1 or 2)
    intUPNum                As Integer          ' Unloadport number (1 or 2)
    intGUPNum               As Integer          ' Glass unload port number (1 or 2)
    strLoadingCarrierID     As String           ' Loading  Carrier ID
    strUnloadingCarrierID   As String           ' Unlading Carrier ID
    strGlassULDCarrierID    As String           ' Glass Unload Carrier ID
    strConrolJobID          As String           ' Control Job ID
    lngCJState              As Long             ' CJ State
    dblAlignerXOffset       As Double
    dblAlignerYOffset       As Double
    strHOSTLotID        As String           ' allen 20190730 Save Log LotID modify
    strGlassUnloadCarrierID As String  ' allen 20201016 fix last carrierSlot

End Type

' allen 20210811
'Public TPJDataType
'TPJ_PPID(1 To 25) As TPJType
'End Type
'
Public Type TPJType
TP_PPRJID As String
TPJ_Use As String
TPJ_Item As String
TPJ_Value As String
End Type
'***>
' Process Data
Public Type ProcessDataType
    strDate                 As String           ' Date (yyyymmddhhmmss)
    strStationName          As String           ' Station name
    strWaferID              As String           ' WaferID
    strQRCode               As String           ' QR code reading data
    strStatus               As String           ' Status
    intCasNo                As Integer          ' Cassette
    intSlot                 As Integer          ' Slot message
    strLot                  As String           ' Spreading lot (input)
    strNum                  As String           ' Quantity (input)
    strRecipeID             As String           ' Recipe ID
    strLoginUser            As String           ' Login user
    intLoadPortID           As Integer          ' Load port ID
    strLoadSlot             As String           ' Load slot
    strParameterID          As String           ' Parameter ID
    intUnloadPortID         As Integer          ' Unload port ID
    strUnloadSlot           As String           ' Unload slot
    strTableID              As String           ' Table ID
    strLaserCurrent         As String           ' Laser current
    strLaserTime            As String           ' Laser time
    strLaserFile            As String           ' Laser file name
    intIRLampWaferMidTemp   As Integer          ' Wafer intermediate infrared temperature
    intIRLampInitialTemp    As Integer          ' Wafer initial infrared temperature
    intPressureMin          As Integer          ' The minimum pressure of processing wafer
    intPressureMax          As Integer          ' The maximum pressure of processing wafer
    lngWaterStatusCode      As Long             ' Wafer status code
End Type

Private Type MelsecStatusType
    intPortNo               As Integer
    lngSockerNo             As Long
    lngCount                As Long
    lngCommand              As Long
    lngDevice               As Long
    strAddress              As String
End Type

Public Enum E_LotSequenceAxn
    elsa_MoveInComp = 0 ' 1: Move in comp open, 0: Move in comp close
    elsa_ReadCompQrCode ' 1: Read completed, -1: Unsuccessful reading, 0: Unprocessed
    elsa_InputLotInfo   ' 1: Confirm button, -1: Cancel button ,0: Exit button
    elsa_WaitPPSelect   ' 1: Wait PP Select, 0: Not waiting
    elsa_RecvPPSelect   ' 1: Received PP Start, 0: Not received
    elsa_RecvPPStart    ' 1: Received PP Select, 0: Not received
    elsa_WaitPPStart    ' 1: Wait PP Start, 0: Not waiting
    elsa_RecvPPCancel   ' 1: Received PP Cancel, 0: Not received
    elsa_WaitRecovQr    ' 1: PP Start, 0: Not waiting
    ' Ins. 2015/11/02 by Y.Tanabe ***>
    elsa_WaitRecovWID   ' 1: PP Start, 0: Not waiting
    elsa_WaitRecovFID   ' 1: PP Start, 0: Not waiting
    ' <***
    elsa_WaitRecovPl    ' 1: PP Start, 0: Not waiting
    elsa_WaitRecovWf    ' 1: PP Start, 0: Not waiting
    elsa_WaitRecovNotch ' 1: PP Start, 0: Not waiting
    elsa_EqManual       '
    elsa_ReqPPSelected  ' 1: PP Selected of transfer request, 0: Clear request or not request
    elsa_ReqMIRSend     ' 1: MTLHARV of transfer request, 0: Clear request or not request
    elsa_ReqEqStatSend  ' 1: MTLHARV of transfer request, 0: Clear request or not request
    elsa_SendExecuting  '
    elsa_MappingOk      '
    elsa_EndPos         ' (Counter)
End Enum

Private Type CasSeqStatusType
    intStartStepNum         As Integer
    intEndStepNum           As Integer
    intSelectStep(E_LotSequenceAxn.elsa_EndPos - 1) _
                            As Integer
    strWaferID(1 To 25)     As String   ' WafewrID
    strGlassID(1 To 25)     As String   ' GlassID
    ' Read flag
    blnMIC                  As Boolean  ' True:On, False:Off  00
    blnRcpWriteComp         As Boolean  ' True:On, False:Off  11
    blnRcpWrite1CasComp     As Boolean  ' True:On, False:Off  11
    blnRcpWrite2CasComp     As Boolean  ' True:On, False:Off  11
    blnRcpMatchNG           As Boolean  ' True:On, False:Off  11
    blnMapping1CasComp      As Boolean  ' True:On, False:Off  11
    blnMapping2CasComp      As Boolean  ' True:On, False:Off  11
    blnMapping3CasComp      As Boolean  ' True:On, False:Off  11
    blnMapping4CasComp      As Boolean  ' True:On, False:Off  11
    blnMapping1CasNG        As Boolean  ' True:On, False:Off  11
    blnMapping2CasNG        As Boolean  ' True:On, False:Off  11
    blnMapping3CasNG        As Boolean  ' True:On, False:Off  11
    blnMapping4CasNG        As Boolean  ' True:On, False:Off  11
    int1CasType             As Integer  ' 1: 6"-13 slot, 2: 6"-25 slot, 4: 8"-13slot, 8: 8"-25slot
    int2CasType             As Integer  ' 1: 6"-13 slot, 2: 6"-25 slot, 4: 8"-13slot, 8: 8"-25slot
    int3CasType             As Integer  ' 1: 6"-13 slot, 2: 6"-25 slot, 4: 8"-13slot, 8: 8"-25slot
    int4CasType             As Integer  ' 1: 6"-13 slot, 2: 6"-25 slot, 4: 8"-13slot, 8: 8"-25slot
    blnProcessing           As Boolean  ' True:On, False:Off  11
    blnProcessEnd           As Boolean  ' True:On, False:Off  22
    blnMOR                  As Boolean  ' True:On, False:Off  11
    blnMOC                  As Boolean  ' True:On, False:Off  11
    ' Write flag
    intRcpWriteCompReq      As Integer  ' 1002 :0800 Status       0:Wait,1:OK,Complete
    intRcpWrite1CasCompReq  As Integer  ' 1002 :0800 Status       0:Wait,1:OK,Complete
    intRcpWrite2CasCompReq  As Integer  ' 1002 :0800 Status       0:Wait,1:OK,Complete
    intRcpWriteDataReq      As Integer  ' 1001 :0010 Status -1:NG,0:Wait
    intLoadinMode           As Integer  ' 0:Off-Line or On-Line Local, 1:On-Line Remote
End Type

Private m_typStartDat(1 To 6) As CasSeqStatusType

Public Type SysMelsecResponseDataType
    RelayData()             As Integer
End Type

Public Type AlarmStatusType
    blnChange               As Boolean          ' Change Flag
    intAlramID              As Integer          ' Alram ID
    strOccurDate            As String           ' Occur Date
End Type

' 厚み測定データ定義
' D1950 to D1999
Public Enum eThickness
    eInner1 = 0     ' Inner circumference 1
    eInner2         ' Inner circumference 2
    eInner3         ' Inner circumference 3
    eInner4         ' Inner circumference 4
    eInner5         ' Inner circumference 5
    eInner6         ' Inner circumference 6
    eInner7         ' Inner circumference 7
    eInner8         ' Inner circumference 8
    eDummy1         ' Reserved 1
    eDummy2         ' Reserved 2
    eOuter1         ' Outer circumference 1
    eOuter2         ' Outer circumference 2
    eOuter3         ' Outer circumference 3
    eOuter4         ' Outer circumference 4
    eOuter5         ' Outer circumference 5
    eOuter6         ' Outer circumference 6
    eOuter7         ' Outer circumference 7
    eOuter8         ' Outer circumference 8
    eDummy3         ' Reserved 3
    eDummy4         ' Reserved 4
    eDummy5         ' Reserved 5
    eDummy6         ' Reserved 6
    eInnerAve       ' Inner circumference average
    eOuterAve       ' Outer circumference average
    eCorrection     ' Correction value
    eThicknessEnd
End Enum

'============================================================================
' timer
'============================================================================
'
Private mlngScanTimerStack(1 To 6)  As Long
Private mintHarfSecTimer            As Integer      ' Timer flag (0.5 Sec)
Private mintFirstSecTimer           As Integer      ' Timer flag (1 Sec)
Private mintFifthSecTimer           As Integer      ' Timer flag (5 sec)
Private mintTenthSecTimer           As Integer      ' Timer flag (10 sec)
Private mintMinuteTimer             As Integer      ' Timer flag (1 min)
Private mint10MinuteTimer           As Integer      ' Timer flag (10 min)

Private m_strLogDeleteDate          As String       ' Log delete date
Private m_CurrentLoginUserNo        As Integer      ' Login user write to PLC



'============================================================================
' Implementation object
'============================================================================
'
Private m_typMelsecStatus()                     As MelsecStatusType
Private m_clsMelsecEthernet()                   As MelsecEthernetClass
Private m_clsMelsecWrite()                      As MelsecEthernetClass
Private m_clsOpal                               As New OpalClass
Private m_clsLaserEthernet                      As LaserEthernetClass
Public g_AlarmStatus                            As AlarmStatusType
Public g_clsOHT                                 As COHT

Public g_intBatNo                               As Integer
Public g_lastBatNum1                          As Integer                 ' 20190826 allen add for glass data lose
Public g_lastBatNum2                          As Integer                 ' 20190826 allen add for glass data lose
Public g_typBatData(1 To MDEF_BAT_MAX%)         As BatDataType
Public TPJPPID(1 To 25) As TPJType
' Ins. 2015/10/06 by Y.Tanabe ***>
Public g_intTestIOSSReadReq(1 To 3)             As Integer      ' Read request from "Utility"
Private m_intIossReadStep(1 To 3)               As Integer
' <***


'Get it on I / F取得
Public g_intIRLampWaferMidTemp                  As Integer      ' Wafer intermediate infrared temperature
Public g_intIRLampInitialTemp                   As Integer      ' Wafer initial infrared temperature
Public g_intIRLampTemp                          As Integer      ' Wafer now infrared temperature
Public g_intPressureMin                         As Integer      ' The minimum pressure of processing wafer
Public g_intPressureMax                         As Integer      ' The maximum pressure of processing wafer
Public g_strLaserInitialPower                   As String       ' Laser initial output value

'============================================================================
'=Declare contact data
'============================================================================
'=Contact data接点データ
Private SysMelsecResponseData(emdDeviceMin& To emdDeviceMax&)   As SysMelsecResponseDataType
Private SysMelsecResponseData_Old(emdDeviceMin& To emdDeviceMax&)   As SysMelsecResponseDataType


'============================================================================
' Declare Flag data
'============================================================================
' Event flag
Private mintScanCount               As Integer
' Redraw flag
Private m_RedrawRequest             As Boolean
' Form execute flag
Private mlngFormExecuteFlag         As Long
                                    ' Bit00 : TCP/IP Communication form
                                    ' Bit01 : Parameter Utility
                                    ' Bit02 : Recipe Utility
                                    ' Bit10 : LotReserve, maintenance
' Exit
Public gblnNowExit                  As Boolean

' Ins. 2015/10/01 by Y.Tanabe ***>
Private mblnLaserWarningFlag        As Boolean      ' True: Warning ON
' <***

'---Generated during scan---

'Event relation係
Private m_typMonitorScanEvent       As SysMonitorScanEventType
Private m_typSystemEvent            As SysMonitorSystemEventType
' 20200218 allen for alarm extend
' Rep. 2015/10/05 by Y.Tanabe ***>
'Private m_typAlarm                  As AlarmRelayDataType
Private m_typAlarm(1 To SYS_EQ_ALARM_FILE_MAX%)          As AlarmRelayDataType
' <***
'---Scan Previous Data---
Private m_typAlarmStatus            As SysAlarmEventType
' ---------------------------------------------------------

'---Scan Previous Data---

'Event relation
Public g_typMonitorScanEvent        As SysMonitorScanEventType
Public g_typSystemEvent             As SysMonitorSystemEventType
' 20200218 allen for alarm extend
' Rep. 2015/10/05 by Y.Tanabe ***>
'Public g_typAlarm                   As AlarmRelayDataType
Public g_typAlarm(1 To SYS_EQ_ALARM_FILE_MAX)           As AlarmRelayDataType
' <***
' 自己生成Data
Public g_typAlarmStatus             As SysAlarmEventType
' ---------------------------------------------------------

Public g_typReadReq                 As LinkRelayReadType
Public g_typWriteReq                As LinkRelayWriteType

' Device mode                                       ' 1:Maintenance mode, 2:Manual mode, 3:Automatic mode
Public g_intEQMode                  As Integer
Public g_intWaferMode               As Integer      ' 1:6 inch mode, 2:8 inch mode
Public g_intParamNo                 As Integer      ' Parameter ID
Public g_intOldLineMode             As Integer      ' 0:Off-Line, 1:Local, 2:Remote

' PLC initialization connection flag
Private m_blnDataInit               As Boolean
Private m_blnDataInit_Old           As Boolean
Public g_blnDataLink                As Boolean
Private m_blnPLCInitRW              As Boolean
Private m_blnIsPLCReadCheckOn()     As Boolean

Public g_clsDlg()                   As RecoveryManage    ' Recovery Dialog
Private m_clsAlarmList              As New NumericListClass
Private mfrmHostMonitor             As New frmHostMonitor

'=================================='==========================================
' Position data
'============================================================================
'
Public g_blnPosDataFlag             As Boolean       ' Position data flag

'============================================================================
' Online data
'============================================================================
'
Public g_clsSemiControl             As New SemiControl
Public g_frmHostMonitor             As New frmHostMonitor
Public g_clsEventCtrl               As EventControl
Public g_clsEcidFolder              As EcidFolder
Public g_clsStatusCtrl              As StatusControl
Public g_clsEcidCtrl                As EcidControl
Public g_clsRemoteCtrl              As RemoteControl
Public g_clsTerminalCtrl            As TerminalControl
Public g_clsAlarmCtrl               As AlarmControl
Public g_clsRecipeCtrl              As RecipeControl
Public g_clsTraceCtrl               As TraceControl
Public g_clsCarrierActionCtrl       As CarrierActionControl
Public g_clsChangeAccessCtrl        As ChangeAccessControl
Public g_clsProcessManageCtrl       As ProcessManagementControl
Public g_clsObjectServiceCtrl       As ObjectServiceControl
' Ins. 2015/12/01 by Y.Tanabe ***>
Public g_clsSubstrateTrackingCtrl   As SubstrateControl
' <***
Private m_intIDReadSeqStep(1 To 6)  As Integer
Private m_intMappingSeqStep(1 To 6) As Integer
Private m_intNSeqStep(1 To 2)       As Integer
Private m_blnReMappngReq(1 To 2)    As Boolean
Private m_lngTime(1 To 2)           As Long
Private m_RFIDStack(1 To 6)         As Integer
Private m_intCarrBatchNum(1 To 6)   As Integer
Private m_lngEstablishStatus        As Long
'Ins. 2016/02/10 Y.Tanabe ***>
Public g_blnLotStartProcess(1 To 2) As Boolean 'LotStart
'<***
'----------------------------------------------------------------------------


'akliu20240823 insert for keep peeling image detected data, extra data information without in the batch data
Public Type typCVX
    Peel3330PA  As String           ' 3330: Pos Adj with Pattern Match Match % = 0.000
    Peel3331PD  As String           ' 3331: Profile Defect defect count = 0~120
    Peel3332IV  As String           ' 3332: Judged with Shading Intensity Average = 0~255 format 0.000
    Peel3333DF  As String           ' 3333: Detect Flaw with Contrast with Background labels >=0
End Type

Public g_typCVX As typCVX

'Public g_OKno As Integer                ''' martin 20170703

'---Main---
Public Sub Main()
    Dim bResult     As Boolean
    Dim bAns1       As Boolean
    Dim bAns2       As Boolean
    Dim intIp1      As Integer
    Dim intLp1      As Integer
    Dim intResult   As Integer
    Dim lngResult   As Long
    Dim lngAns      As Long
    Dim strFile     As String
    Dim strFile1    As String
    Dim strFile2    As String
    Dim strMessEng  As String
    Dim strMessJpn  As String
    Dim strMsg      As String
    Dim strTitle    As String
    Dim strIP       As String
    Dim strLocalIp  As String
    Dim strRemoteIP As String
    Dim strExePath  As String   'steven 20170818
    
    mintScanCount% = 0              ' Main-Loop Counter ?期化
    mlngFormExecuteFlag& = 0&       ' 子フォー?起動?フ?グ?期化
    gblnNowExit = False             ' 終了?

    m_lngServiceWatch&(1) = 0
    m_lngServiceWatch&(2) = 0
    m_lngServiceWatch&(3) = 0
    m_lngServiceWatch&(4) = 0
    m_lngServiceWatch&(5) = 0
    
    'Steven 20170814 top
    g_lngChkAscModeOK(1) = 0
    g_lngChkAscModeOK(2) = 0
    g_lngChkAscModeOK(3) = 0
    g_lngChkAscModeOK(4) = 0
    'steven 20170814 down
    
    'steven 20170818 SoftRev_Date [key]
    strExePath = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_EXE_DIR$ & App.EXEName & ".exe"
    g_strSoftRevDate = Format(FileDateTime(strExePath), "yymmdd")
    'steven 20170818 SoftRev_Date
    
    intMyTaskID = DEF_MONITOR_TASKID

    ' システ?パ??ータ?期化??
    strFile1$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST1_DIR$
    strFile2$ = SYS_SYSTEM_INI$

    If Not InitSystemInformation(strFile1$, strFile2$) Then
        strMsg$ = "System Parameter Init. Error!!"
        GoSub LInit_Err
    End If

    intNowBilingalFlag% = g_typSystemParam.typOther.intBilingal%
    intNowBilingalFlag% = 0  ''' martin 20170531 system set to english

    ' 重複起動の禁止確認
    If App.PrevInstance Then

        strMsg$ = "Monitor System Already run on this PC."
        GoSub LInit_Err
    End If

    ' デバッグ?ッセージ
    If DEF_SIG_MSG_DEBUG Then
        If vbCancel = MsgBox("Signal Message Test Mode", vbOKCancel) Then
            End
        End If
    End If

    ' 画面情報は?期化?に保存する
    Call ScreenTypeInit

    ' オープニ?グ画面表示
    Load frmStartUp
    frmStartUp.Show

    ' オープニ?グ画面終了待ち
    Do

        If frmStartUp.StartUpComplete() Then
            Exit Do
        Else

            DoEvents
        End If

    Loop

    ' STEP?グ?ジ?ー??期化
    strFile$ = g_typSystemParam.typLOG.strStepLogDir$ & SYS_EQSTEPLOGFILENAME$
    Call modLogClassDrive.subInitEventLog(SYS_EQSTEPLOGNUM, SYS_EQSTEPLOGTITLE, strFile, SYS_EQSTEPLOGHISCOUNT, SYS_EQSTEPLOGRECORD)

    ' On Error用?グ?ジ?ー??期化
    strFile$ = g_typSystemParam.typLOG.strOnErrLogDir$ & SYS_EQONERRLOGFILENAME$
    Call modLogClassDrive.subInitEventLog(SYS_EQONERRLOGNUM, SYS_EQONERRLOGTITLE, strFile, SYS_EQONERRLOGHISCOUNT, SYS_EQONERRLOGRECORD)
    
    ' EventLogﾓｼﾞｭｰﾙの?期化
    strFile$ = g_typSystemParam.typLOG.strEvtLogDir$ ' ?期化方法が異なる為,ﾊﾟ????
    Call GF_LogEvtInit(strFile$, SYS_EQEVENTLOGFILENAME$, SYS_EQEVENTLOGTITLE$, SYS_EQEVENTLOGMAXDAYS%, SYS_EQEVENTLOGMAXUSE%)

    ' Melsec Ethernet Communicatoin Initialize
    Call MelsecEthernetInitialize

    ' Laser Ethernet Communicatoin Open
    Call fncLaserEthernetOpen

    ' RFID Communicatoin Initialize
    Call RFIDEthernetInitialize

    ' Del. 2015/12/08 by Y.Tanabe ***> 使用していないので削?する
    '' RAS?期化??
    'Call fncRasInit
    ' <***


    ' 変?エ?ア?期化
    Call m_SysInitBufferSize

    ' アカウ?ト情報の?期化
    DoEvents
    intResult = InitializeAccountLogin(SYS_DEBUG_FLAG)

    If intResult <> 0 Then
        strMsg$ = "Account Information Init. Error!!"
        GoSub LInit_Err
    End If

    ' 機能?ベ?情報の?期化
    DoEvents
    strFile1$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST1_DIR$
    strFile2$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST2_DIR$
    intResult = FuncLevelInfoInitialize(strFile1$, strFile2$)

    If intResult <> 0 Then
        strMsg$ = "Function Level Information File [" & strFile2$ & "] Init. Error!!"
        GoSub LInit_Err
    End If

    ' ア?ー?テキストファイ??期化
    DoEvents

    Select Case fncCreateAlarmTempFile()

        Case 0

            ' Sucess
        Case 1
            strMsg$ = "There is no alarm random file name.!!"
            GoSub LInit_Err

        Case 2
            strMsg$ = "Alarm text conversion went wrong.!!"
            GoSub LInit_Err

        Case 3
            strMsg$ = "Alarm Enable Flag writing went wrong.!!"
            GoSub LInit_Err

        Case 4
            strMsg$ = "Alarm text existence flag writing went wrong.!!"
            GoSub LInit_Err

        Case 5
            strMsg$ = "There are too many alarms.!!"
            GoSub LInit_Err
    End Select

    ' ティーチ?グテキストデータを読み?む
    DoEvents

    Select Case fncGetTeachingTextFileData()

        Case 0

            ' Sucess
        Case 2
            strMsg$ = "Teaching text conversion went wrong.!!"
            GoSub LInit_Err

        Case 5
            strMsg$ = "There are too many teaching.!!"
            GoSub LInit_Err
    End Select

    ' タイマーテキストデータを読み?む
    DoEvents

    Select Case fncGetTimerTextFileData()

        Case 0

            ' Sucess
        Case 2
            strMsg$ = "Timer text conversion went wrong.!!"
            GoSub LInit_Err

        Case 5
            strMsg$ = "There are too many timer.!!"
            GoSub LInit_Err
    End Select

    ' パ??ータテキストデータを読み?む
    DoEvents

    Select Case fncGetEQParaTextFileData()

        Case 0

            ' Sucess
        Case 2
            strMsg$ = "Parameter text conversion went wrong.!!"
            GoSub LInit_Err

        Case 5
            strMsg$ = "There are too many parameter.!!"
            GoSub LInit_Err
    End Select
    
    ' システ?パ??ータテキストデータを読み?む
    DoEvents

    Select Case SysParaFileControl.fncGetSysParaTextFileData%()

        Case 0

            ' Sucess
        Case 2
            strMsg$ = "System parameter text conversion went wrong.!!"
            GoSub LInit_Err

        Case 5
            strMsg$ = "There are too many system parameter.!!"
            GoSub LInit_Err

        Case Else
            strMsg$ = "system parameter text file load error.!!"
            GoSub LInit_Err
    End Select

    ' ?シピテキストデータを読み?む
    DoEvents

    Select Case fncGetRecipeTextFileData()

        Case 0

            ' Sucess
        Case 2
            strMsg$ = "Recipe text conversion went wrong.!!"
            GoSub LInit_Err

        Case 5
            strMsg$ = "There are too many recipe.!!"
            GoSub LInit_Err
    End Select

    ' ?ッセージテキスト表示データを読み?む
    DoEvents

    Select Case fncGetMsgTextFileData()

        Case 0

            ' Sucess
        Case 2
            strMsg$ = "Message text conversion went wrong.!!"
            GoSub LInit_Err

        Case 5
            strMsg$ = "There are too many message.!!"
            GoSub LInit_Err
    End Select
    
    ' ｼｸﾞﾅﾙﾀﾜｰﾃﾞｰﾀを読み?む(ｴﾗ???I了させない)
    Call SgnlTowerFileControl.InitSgnlTowerMap(True)
    Call zfunInitRecoveryDlg(True)

    If g_typSystemParam.typFunction.intOHTSupport <> 0 Then
        Set g_clsOHT = New COHT
    End If

    If g_typSystemParam.typFunction.intHsmsSuport% <> 0 Or g_typSystemParam.typFunction.intSecsSuport% <> 0 Then
       
        lngResult& = zfunInitHost&

        If lngResult& <> 0 Then
            strMsg$ = "Host function initialize error.(1)"
            GoSub LInit_Err
        End If

        '
        Call ChDir(App.Path$)
        
        ' 自パソコ?のIP アド?スを取得し、変?に格納する
        If g_typSystemParam.typFunction.intHsmsSuport% <> 0 Then
            If g_typSystemParam.typeHostIp.blnGetAutoIpAddress Then
            
                ' Host名が設定されているかチェックする
                If g_typSystemParam.typeHostIp.strHostPCName$ = "" Then
                        strMsg$ = "Remote PC name setting is abnormal."

                    GoSub LInit_Err
                End If
                
                bAns1 = GetLocalIpAddress(strLocalIp$)
                bAns2 = GetRemoteIPAddress(strRemoteIP)
            End If
        End If
        
        lngResult& = g_clsSemiControl.ExecInitialize&

        If lngResult& <> 0 Then
            strMsg$ = "Host function initialize error.(2)"
            GoSub LInit_Err
        End If
                         
        ' エ?ジニアコー??期化
        Call subInitializeEngCall
        
        ' Host Object Data?期化
        lngResult& = InitCtrlJobData()

        If lngResult& <> 0 Then
            strMsg$ = "Host object data file load fail."
            GoSub LInit_Err
        End If
        
        ' Host Process Job Data?期化
        lngResult& = InitPRJobData()

        If lngResult& <> 0 Then
            strMsg$ = "Host Process Job data file load fail."
            GoSub LInit_Err
        End If
    End If
    
    bResult = EquipmentAllStatusControl.InitStatusData()

    If Not bResult Then
        strMsg$ = "Status Data Init Error!!"
        GoSub LInit_Err
    End If
    
    ' DataBase Text化関連設定読み?み
    DoEvents
    strFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_DBUTILITYINI_DIR$ & SYS_DBUTILITYINI$
    Call subTextDatabaseInitialize(strFile$)
    
    Call fncInitHostParameter

    '*******************************************
    ' オブジェクト生成
    '*******************************************

    ' ホスト?ッセージファイ?読?み
    DoEvents
    Call fncReadHostMessage
    
    ' 起動前の?グ状態を保存する
    strFile1$ = g_typSystemParam.typLOG.strStepLogDir$
    strFile2$ = g_typSystemParam.typLOG.strLogFolderCopyDir$
    Call subLogFolderCopy(strFile1$, strFile2$)

    ' ツー?バーデータの?期化を行う
    Call subSetBmpPath(SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_BMP_DIR$)
    Call InitToolBarData
    
    Unload frmStartUp

    Load frmSystemMenu
    frmSystemMenu.Show

    ' ?イ?フォー?起動
    Load frmMonitorMain

    ' ?イ??ニ?ー設定
    frmMonitorMain.MenuSetting() = intNowBilingalFlag%

    frmMonitorMain.Show

    'Window Position Lock
    Call SetSystemWindowLockType(1)     ' 0:Normal 1:New Type(Message Hook)

    If DebugCheck() Then
        ' VB動作?はﾛｯ????B
        Call frmMonitorMain.mnuDebug_Click(2)
    Else
        '?ック開始
        Call frmMonitorMain.mnuDebug_Click(1)
    End If

    ' 立上げ完了を?歴に保存
    strMessEng$ = "Monitor System Startup Complete"
    strMessJpn$ = "Monitor System Startup Complete"       '''  "?ニタシステ? 起動?? 終了"
    
    intResult% = fncWriteOpLog("MONITOR START", "MONITOR START", strMessEng$, strMessJpn$, "0", GetCurrentLoginUserName$, intNowBilingalFlag%)


                
                
                
    Exit Sub

    ' ?期化エ?ー終了
LInit_Err:
    intResult% = MsgBox(strMsg$, vbOKOnly, "SYSTEM INIT ERROR MESSAGE")
    
    Call zsubLog("Main", strMsg$, True)

    '
    If g_typSystemParam.typFunction.intHsmsSuport% <> 0 Or g_typSystemParam.typFunction.intSecsSuport% <> 0 Then
        Call g_clsSemiControl.ExecTerminate
    End If
    
    End

End Sub
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' 関数名：zfunInitRecoveryDlg
' 機  能：ﾀﾞｲｱﾛｸﾞ管理ｸﾗｽ初期化関数
' 引  数：Boolean : 初期化,開放ﾌﾗｸﾞ
' 戻り値：Long    : 結果 : 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Private Function zfunInitRecoveryDlg(ByVal blnSet As Boolean) As Long
    
    Dim lngRet  As Long
    Dim intLp   As Integer
    Dim strPath As String
    Dim pFile   As New StringListClass
    Dim pLine   As New StringListClass
    
    Call Err.Clear
    On Error GoTo ExitFunc

    lngRet = -1
    
    If blnSet Then
        ' 初期化
        ReDim g_clsDlg(E_RecoveryProcType.erpt_EndPos - 1)
        '
        intLp% = 0
        Do While intLp% < E_RecoveryProcType.erpt_EndPos
            ' 初期化処理
            Set g_clsDlg(intLp%) = New RecoveryManage
            Call g_clsDlg(intLp%).Reset(False)          ' 初期化
            g_clsDlg(intLp%).ProcType = intLp%          ' 動作型
            intLp% = intLp% + 1
        Loop
    Else
        ' 開放
        intLp% = 0
        Do While intLp% < E_RecoveryProcType.erpt_EndPos
            ' 初期化処理
            If Not g_clsDlg(intLp%) Is Nothing Then
                Call g_clsDlg(intLp%).ExecRelease
                Set g_clsDlg(intLp%) = Nothing
            End If
            intLp% = intLp% + 1
        Loop
        '
        Erase g_clsDlg
    End If
    
    lngRet& = 0

ExitFunc:
    On Error GoTo 0
    zfunInitRecoveryDlg& = lngRet&
End Function


' メニューステータスフラグ設定
Public Sub SetFormExecuteFlag(ByVal intBit As Integer, ByVal bFlag As Boolean)

    If Not bFlag Then
        mlngFormExecuteFlag& = BitOff%(mlngFormExecuteFlag&, intBit%)
    Else
        mlngFormExecuteFlag& = BitOn%(mlngFormExecuteFlag&, intBit%)
    End If

End Sub
'----------------------------------------------------------------------------

' メニューステータスフラグ読み出し
Public Sub GetFormExecuteFlag(ByVal intBit As Integer, ByRef bFlag As Boolean)

    If BitGet%(mlngFormExecuteFlag&, intBit%) = 0 Then
        bFlag = False
    Else
        bFlag = True
    End If

End Sub
'----------------------------------------------------------------------------

' メニューステータス更新
Private Sub subCheckMenuEnableStatus()

    Dim lngPlcAddr          As Long
    Dim intWord             As Integer

    If (g_AlarmStatus.blnChange = True) Or (m_typAlarmStatus.intOnCount% <> g_typAlarmStatus.intOnCount%) Then
        ' アラーム発生時にボタンの表示を変える
        Call frmSystemMenu.AlarmListButtonDisp(g_AlarmStatus.intAlramID%, m_typAlarmStatus.intOnCount%)
    End If

    ' Tape On/Off表示
    lngPlcAddr& = 1500&
    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    If (intWord% And &H800) <> 0 Then
        frmMonitorMain.cmdTapeOnOff.BackColor = vbYellow
    Else
        frmMonitorMain.cmdTapeOnOff.BackColor = vbButtonFace
    End If
End Sub
'----------------------------------------------------------------------------

' 装置モード取得
Public Sub subGetEqMode()
    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim intSetVal           As Integer
    Dim intReportVal        As Integer
    
    ' Mode
    lngPlcAddr& = 1500&
    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    
'    intWord% = 8    '''' for test run
'   intWord% = 4    '''' for test                '' manual
'   intWord% = 2    '''' for test
    
    If (intWord% And &H2) <> 0 Then
        ' ﾒﾝﾃﾅﾝｽﾓｰﾄﾞ中
        intSetVal% = 1
    ElseIf (intWord% And &H4) <> 0 Then
        ' 手動ﾓｰﾄﾞ中
        intSetVal% = 2
    ElseIf (intWord% And &H8) <> 0 Then
        ' 自動ﾓｰﾄﾞ中
        intSetVal% = 3
    Else
        intSetVal% = 0
    End If

    If g_intEQMode% <> intSetVal% Then
        g_intEQMode% = intSetVal%
    End If
    
End Sub
'----------------------------------------------------------------------------

' 自動起動中取得
Public Function fncGetAutoStartup() As Boolean

    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim intBit              As Integer

    ' 自動起動中
    lngPlcAddr& = 1500&
    intBit% = &H10
    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    If (intWord% And intBit%) <> 0 Then
        fncGetAutoStartup = True
    Else
        fncGetAutoStartup = False
    End If
End Function
'----------------------------------------------------------------------------

' 自動起動可取得
Public Function fncGetAutoOK() As Boolean

    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim intBit              As Integer

    ' 自動起動可
    lngPlcAddr& = 1500&
    intBit% = &H40
    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    If (intWord% And intBit%) <> 0 Then
        fncGetAutoOK = True
    Else
        fncGetAutoOK = False
    End If
End Function
'----------------------------------------------------------------------------

' Ins. 2015/11/13 by Y.Tanabe ***>
' 装置一時停止状態取得
Public Function fncGetEqPaused() As Boolean

    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim intBit              As Integer

    lngPlcAddr& = 1500&
    intBit% = &H8000
    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    If (intWord% And intBit%) <> 0 Then
        fncGetEqPaused = True
    Else
        fncGetEqPaused = False
    End If
End Function
'----------------------------------------------------------------------------
' <***

' Ins. 2015/12/01 by Y.Tanabe ***>
' 装置一時停止可能
Public Function fncEnableEqPause() As Boolean

    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim intBit              As Integer

    lngPlcAddr& = 1500&
    intBit% = &H1000
    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    If (intWord% And intBit%) <> 0 Then
        fncEnableEqPause = True
    Else
        fncEnableEqPause = False
    End If
End Function
'----------------------------------------------------------------------------
' <***

' Ins. 2015/12/02 by Y.Tanabe ***>
' ManualOperation画面のボタン操作可能
Public Function fncEnableManualOperation() As Boolean

    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim intBit              As Integer

    lngPlcAddr& = 1500&
    intBit% = &H20
    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    If (intWord% And intBit%) <> 0 Then
        fncEnableManualOperation = True
    Else
        fncEnableManualOperation = False
    End If
End Function
'----------------------------------------------------------------------------
' <***

' Ins. 2015/11/19 by Y.Tanabe ***>
Public Function fncGetOldProcesssStatus() As Integer

    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    
    lngPlcAddr& = 1536&
    intWord% = fncGetMelsecData_WordBCD(lngPlcAddr&)
    fncGetOldProcesssStatus = intWord%

End Function

Public Function fncGetNewProcesssStatus() As Integer

    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    
    lngPlcAddr& = 1537&
    intWord% = fncGetMelsecData_WordBCD(lngPlcAddr&)
    fncGetNewProcesssStatus = intWord%

End Function

Public Function fncGetIdleStatus() As Integer

    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    
    lngPlcAddr& = 1538&
    intWord% = fncGetMelsecData_WordBCD(lngPlcAddr&)
    fncGetIdleStatus = intWord%

End Function

Public Function fncGetPauseStatus() As Integer

    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    
    lngPlcAddr& = 1539&
    intWord% = fncGetMelsecData_WordBCD(lngPlcAddr&)
    fncGetPauseStatus = intWord%

End Function
' <***

' データ書き込み許可取得
Public Function fncGetDataEntOK() As Boolean

    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim intBit              As Integer

    ' ﾃﾞｰﾀ書込許可
    lngPlcAddr& = 1500&
    intBit% = &H80
    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    If (intWord% And intBit%) <> 0 Then
        fncGetDataEntOK = True
    Else
        fncGetDataEntOK = False
    End If
    
End Function
'----------------------------------------------------------------------------

' 装置モード(ウェハモード)取得
Public Sub subGetWaferMode()

    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim intBit              As Integer

    ' ウェハモード
    lngPlcAddr& = 1500&
    intBit% = &H2000
    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    If (intWord% And intBit%) <> 0 Then
        ' Rep. 2015/10/10 by Y.Tanabe ***>
        'g_intWaferMode% = 2     ' 8ｲﾝﾁﾓｰﾄﾞ(200mm標準)/12ｲﾝﾁﾓｰﾄﾞ(300mm標準)
        If g_typSystemParam.typRecipe.intRecipeTypeCount = 1 Then
            g_intWaferMode% = 1     ' 12ｲﾝﾁﾓｰﾄﾞ(300mm標準)
        Else
            g_intWaferMode% = 2     ' 8ｲﾝﾁﾓｰﾄﾞ(200mm標準)/12ｲﾝﾁﾓｰﾄﾞ(300mm標準)
        End If
        ' <***
    Else
        g_intWaferMode% = 1     ' 6ｲﾝﾁﾓｰﾄﾞ(200mm標準)/8ｲﾝﾁﾓｰﾄﾞ(300mm標準)
    End If
    
End Sub
'----------------------------------------------------------------------------

' パラメータID取得
Public Sub subGetParamID()

    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim Iret                As Integer
    Dim intAns              As Integer
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim lngAns              As Long
    Dim strComMsg           As String

    ' パラメータID
    lngPC_Addr& = 1033&
    lngReadCount& = 1
    strComMsg$ = "ParamIDRead"
    Iret% = fncPLC_DynamicRead(strComMsg$, lngPC_Addr&, lngReadCount&)
    If Iret% <> 0 Then
        g_intParamNo% = 0
        Exit Sub
    End If
    
    intAns% = fncGetMelsecData_WordBCD(lngPC_Addr&)
    If intAns% <> g_intParamNo% Then
        ' パラメータID更新,ECID更新
        g_intParamNo% = intAns%
        lngAns& = fncUpdateWaferParam
        If lngAns& <> 0 Then
            Call zsubLog("subGetParamID", "fncUpdateWaferParam,Ans:[" & lngAns& & "]", True)
        End If
        '
        If g_typSystemParam.typFunction.intSecsSuport% <> 0 Or _
           g_typSystemParam.typFunction.intHsmsSuport% <> 0 Then
            Call g_clsEcidFolder.ReadAll
        End If
    End If
    '
End Sub
'----------------------------------------------------------------------------

' 手動レシピID取得
Public Function fncGetManuRcpNo() As Integer

    Dim lngPC_Addr      As Long
    Dim lngReadCount    As Long
    Dim lngAns          As Long
    Dim intWord         As Integer
    Dim intBit          As Integer
    Dim Iret            As Integer
    Dim intAns          As Integer

    ' 手動レシピID
    lngPC_Addr& = 1034&
    lngReadCount& = 1
    Iret% = fncPLC_DynamicRead("", lngPC_Addr&, lngReadCount&)
    If Iret% <> 0 Then
        Exit Function
    End If
    intAns% = fncGetMelsecData_Word(lngPC_Addr&)
    fncGetManuRcpNo = intAns%
    
End Function

' 着工中取得
Public Function fncGetProStart(ByVal intCasNum As Integer, _
                      Optional ByVal blnOldValue As Boolean = False) As Boolean

    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim intPortPosKind      As Integer
    Dim intPortNum          As Integer
    Dim intPortMax          As Integer
    Dim Lp1                 As Integer
    Dim intBit              As Integer

    ' ｶｾｯﾄ1着工中/ｶｾｯﾄ2着工中(ON待ち)
    lngPlcAddr& = 1501&
    intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
    For Lp1% = 1 To intPortMax%
        intPortNum% = g_typSystemParam.typLoadPort(Lp1%).intPortNum%
        If intCasNum% = intPortNum% Then
            intPortPosKind% = g_typSystemParam.typLoadPort(Lp1%).intPosKind%
            Exit For
        End If
    Next Lp1%
        
    If intPortPosKind% = CInt(E_LoadPortPosKind.LoadPort1) Then
        intBit% = &H1
    ElseIf intPortPosKind% = CInt(E_LoadPortPosKind.LoadPort2) Then
        intBit% = &H2
    ElseIf intPortPosKind% = CInt(E_LoadPortPosKind.UnloadPort1) Then
        intBit% = &H4
    ElseIf intPortPosKind% = CInt(E_LoadPortPosKind.UnloadPort2) Then
        intBit% = &H8
    ElseIf intPortPosKind% = CInt(E_LoadPortPosKind.GlassUnloadPort1) Then
        intBit% = &H40
    ElseIf intPortPosKind% = CInt(E_LoadPortPosKind.GlassUnloadPort2) Then
        intBit% = &H80
    End If
    
    If blnOldValue Then
        intWord% = SysMelsecResponseData_Old(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    Else
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    End If
    If (intWord% And intBit%) <> 0 Then
        fncGetProStart = True
    Else
        fncGetProStart = False
    End If
    
End Function
'----------------------------------------------------------------------------

' 着工完了取得
Public Function fncGetProEnd(ByVal intCasNum As Integer, _
                    Optional ByVal blnOldValue As Boolean = False) As Boolean

    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim intBit              As Integer

    ' ｶｾｯﾄ1着工完了/ｶｾｯﾄ2着工完了(ON待ち)
    lngPlcAddr& = 1501&
    If intCasNum% = 2 Then
        intBit% = &H20
    Else
        intBit% = &H10
    End If
    
    If blnOldValue Then
        intWord% = SysMelsecResponseData_Old(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    Else
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    End If
    If (intWord% And intBit%) <> 0 Then
        fncGetProEnd = True
    Else
        fncGetProEnd = False
    End If

End Function
'----------------------------------------------------------------------------

' ｵﾝﾗｲﾝ状態取得
Public Function fncGetOnLineStat(Optional ByVal blnRemote As Boolean = True) As Boolean

    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim intBit              As Integer
    
    Dim blnRet              As Boolean
    Dim enmState            As E_HostControlStatus
    
    Call Err.Clear
    On Error GoTo ExitFunc

    blnRet = False
    
    If g_typSystemParam.typFunction.intSecsSuport% = 0 And _
       g_typSystemParam.typFunction.intHsmsSuport% = 0 Then
       ' ｵﾝﾗｲﾝ未使用(ﾁｪｯｸ不要)
       GoTo ExitFunc
    End If
    
    If g_clsSemiControl.SessionCtrl Is Nothing Then
       ' ｵﾝﾗｲﾝ未初期化(異常ｱﾘ?)
       GoTo ExitFunc
    End If
        
    If g_clsSemiControl.SessionCtrl.Status_Operate <> E_SessionOperateStatus.esm_Start Then
       ' ｵﾝﾗｲﾝ未初期化(未ｽﾀｰﾄ?)
       GoTo ExitFunc
    End If
    
    If g_clsSemiControl.Status_HostLine <> E_HostLineStatus.ehls_OnLine Then
       ' ｵﾝﾗｲﾝ未初期化(ｵﾌﾗｲﾝ等?)
       GoTo ExitFunc
    End If
    
    ' ｵﾝﾗｲﾝ状態取得
    enmState = g_clsSemiControl.Status_HostCtrl
    If blnRemote Then
        If enmState = E_HostControlStatus.ehcs_ModeRemote Then
            ' ｵﾝﾗｲﾝﾘﾓｰﾄ状態
            blnRet = True
        End If
    Else
        If enmState = E_HostControlStatus.ehcs_ModeLocal Then
            ' ｵﾝﾗｲﾝﾛｰｶﾙ状態
            blnRet = True
        End If
    End If
    
ExitFunc:
    On Error GoTo 0
    fncGetOnLineStat = blnRet
End Function
'----------------------------------------------------------------------------

' 再起動可取得
Public Function fncGetRestartOK(Optional ByVal blnOldValue As Boolean = False) As Boolean

    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim intBit              As Integer

    ' 再起動可
    lngPlcAddr& = 1503&
    intBit% = &H2
    If blnOldValue Then
        intWord% = SysMelsecResponseData_Old(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    Else
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    End If
    If (intWord% And intBit%) <> 0 Then
        fncGetRestartOK = True
    Else
        fncGetRestartOK = False
    End If
    
End Function
'----------------------------------------------------------------------------

Public Function fncGetMaxWafer(ByVal intPortNum As Integer, _
                      Optional ByVal blnOldValue As Boolean = False) As Integer

    Dim intRet              As Integer
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim lngPlcAddr          As Long
    Dim lngDWord            As Long

    intWord% = -1

    If 1 <= intPortNum% And intPortNum% <= 4 Then
        ' 無条件で25枚
        intWord% = 25
    End If
    
    fncGetMaxWafer% = m_clsOpal.CIntDef%(Str$(intWord%))

End Function

Public Function fncGetLaserStat(Optional ByVal blnOldValue As Boolean = False) As Integer

    Dim lngPlcAddr          As Long
    Dim intRet              As Integer
    Dim intWord             As Integer
    Dim intBit              As Integer
    
    intWord% = -1
    
    ' ﾚｰｻﾞｰ処理ｽﾃｰﾀｽ情報
    lngPlcAddr& = 1531&
    If blnOldValue Then
        intWord% = SysMelsecResponseData_Old(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    Else
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    End If
    
    fncGetLaserStat% = intWord%

End Function

' QRコード読取結果取得
Public Function fncGetQrResult(Optional ByVal blnOldValue As Boolean = False) As Integer

    Dim lngPlcAddr          As Long
    Dim intRet              As Integer
    Dim intWord             As Integer
    Dim intBit              As Integer

    ' QR読取完了
    lngPlcAddr& = 1503&
    If blnOldValue Then
        intWord% = SysMelsecResponseData_Old(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    Else
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    End If
    If (intWord% And &H4&) <> 0 Then
        ' 読取正常完了
        intRet% = 1
    ElseIf (intWord% And &H8&) <> 0 Then
        ' 読取異常完了
        intRet% = 2
    Else
        intRet% = 0
    End If
    
    fncGetQrResult% = intRet%
    
End Function

' Ins. GEM300対応 ===> QRリーダー:IOSS社製
' QR読取要求
Public Function fncGetQRReadReq(Optional ByVal blnOldValue As Boolean = False) As Integer

    Dim lngPlcAddr      As Long
    Dim intRet          As Integer
    Dim intValue        As Integer

    intRet = 0
    lngPlcAddr& = 1510&
    If blnOldValue Then
        intValue = SysMelsecResponseData_Old(enumMelsecDevice.emdDeviceD).RelayData(lngPlcAddr)
    Else
        intValue = SysMelsecResponseData(enumMelsecDevice.emdDeviceD).RelayData(lngPlcAddr)
    End If
    If (intValue And &H80) <> 0 Then
        intRet = 1
    End If
    fncGetQRReadReq = intRet

End Function
' <===

' ﾌﾞｻﾞｰｺﾝﾄﾛｰﾙ信号ｾｯﾄ
Public Function fncSetBuzzerCtrl(ByVal intSetFlag As Integer) As Boolean
    
    Dim blnRet              As Boolean
    Dim strLog              As String
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    strLog$ = "fncSetBuzzerCtrl"
    blnRet = False
    
    ' ﾌﾞｻﾞｰｺﾝﾄﾛｰﾙ
    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
        If intSetFlag% = 0 Then
            ' 解除
            g_typWriteReq.blnBuzzerStopReq = True
        
        ElseIf intSetFlag% = 1 Then
            ' 設定
            g_typWriteReq.blnSgnlBuzOnReq = True
        Else
            ' 設定ｴﾗｰ
            GoTo ExitFunc
        End If
    End With
        
    ' 完了
    blnRet = True

ExitFunc:
    If Not blnRet Then
        Call zsubLog(strLog$, "Flag:[" & intSetFlag% & "]", True)
    End If
    On Error GoTo 0
    fncSetBuzzerCtrl = blnRet
End Function

' ｼｸﾞﾅﾙﾗｲﾄｺﾝﾄﾛｰﾙ信号ｾｯﾄ
Public Function fncSetSgnlLightCtrl(ByVal intState As Integer, ByVal blnSetOn As Boolean) As Boolean

    Dim blnRet              As Boolean
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim intBit              As Integer
    Dim intAns              As Integer
    Dim strLog              As String
        
    Call Err.Clear
    On Error GoTo ExitFunc
    
    strLog$ = "fncSetBuzzerCtrl"
    blnRet = False
    
    ' ｼｸﾞﾅﾙﾗｲﾄｺﾝﾄﾛｰﾙ
    lngPC_Addr& = 1005&
    If intState% = 1000 Then
        ' ﾘﾘｰｽｾｯﾄ
        g_typWriteReq.blnHostSgnlResetReq = True
        frmMonitorMain.cmdSgnlRelease.BackColor = vbButtonFace
    
    ElseIf intState% = 0 Then
        ' ﾚｯﾄﾞ
        If blnSetOn Then
            g_typWriteReq.blnSgnlRedOnReq = True
        Else
            g_typWriteReq.blnSgnlRedOffReq = True
        End If
    
    ElseIf intState% = 1 Then
        ' ｲｴﾛｰ
        If blnSetOn Then
            g_typWriteReq.blnSgnlYelOnReq = True
        Else
            g_typWriteReq.blnSgnlYelOffReq = True
        End If
    
    ElseIf intState% = 2 Then
        ' ｸﾞﾘｰﾝ
        If blnSetOn Then
            g_typWriteReq.blnSgnlGrnOnReq = True
        Else
            g_typWriteReq.blnSgnlGrnOffReq = True
        End If
        
    ElseIf intState% = 3 Then
        ' ﾌﾞﾙｰ
        If blnSetOn Then
            g_typWriteReq.blnSgnlBluOnReq = True
        Else
            g_typWriteReq.blnSgnlBluOffReq = True
        End If
    
    Else
        ' 無効な範囲
        GoTo ExitFunc
    End If
    
    If intState% <> 1000 Then
        frmMonitorMain.cmdSgnlRelease.BackColor = &HFFFF80
    End If
    
    ' 完了
    blnRet = True

ExitFunc:
    If Not blnRet Then
        Call zsubLog(strLog$, "Type:[" & intState% & "], Flag:[" & blnSetOn & "]", True)
    End If
    On Error GoTo 0
    fncSetSgnlLightCtrl = blnRet
End Function

Public Function fncGetPlErrorRecovery() As Boolean

    Dim lngPlcAddr          As Long
    Dim intRet              As Integer
    Dim intWord             As Integer
    Dim intBit              As Integer

    ' ﾋﾟｰﾙ開始位置異常
    lngPlcAddr& = 1503&
    intBit% = &H10
    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    If (intWord% And intBit%) <> 0 Then
        fncGetPlErrorRecovery = True
    Else
        fncGetPlErrorRecovery = False
    End If
    
End Function

Public Function fncGetNotchErrorRecovery() As Boolean

    Dim lngPlcAddr          As Long
    Dim intRet              As Integer
    Dim intWord             As Integer
    Dim intBit              As Integer

    ' ﾉｯﾁ検出異常
    lngPlcAddr& = 1503&
    intBit% = &H20
    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    If (intWord% And intBit%) <> 0 Then
        fncGetNotchErrorRecovery = True
    Else
        fncGetNotchErrorRecovery = False
    End If
    
End Function

' Ins. 2015/11/04 by Y.Tanabe ***>
Public Function fncGetWaferAlignmentErrorRecovery() As Boolean

    Dim lngPlcAddr          As Long
    Dim intRet              As Integer
    Dim intWord             As Integer
    Dim intBit              As Integer

    ' ｳｪﾊｱﾗｲﾒﾝﾄ異常
    lngPlcAddr& = 1503&
    intBit% = &H40
    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    If (intWord% And intBit%) <> 0 Then
        fncGetWaferAlignmentErrorRecovery = True
    Else
        fncGetWaferAlignmentErrorRecovery = False
    End If
    
End Function
' <***


' EqMode取得
Public Function fncGetEqMode(Optional ByVal blnOldValue As Boolean = False) As Integer

    Dim lngPlcAddr          As Long
    Dim intRet              As Integer
    Dim intWord             As Integer
    Dim intBit              As Integer
    
    intRet% = -1
    
    ' EqMode
    lngPlcAddr& = 1500&
    If blnOldValue Then
        intWord% = SysMelsecResponseData_Old(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    Else
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    End If
    If (intWord% And &H4) <> 0 Then
        ' Manual
        intRet% = 0
    ElseIf (intWord% And &H8) <> 0 Then
        ' Auto
        intRet% = 1
    
    ElseIf (intWord% And &H2) <> 0 Then
        ' Maintenance
        intRet% = 2
    End If
    
    fncGetEqMode% = intRet%
End Function
'----------------------------------------------------------------------------

' ｶｾｯﾄﾓｰﾄﾞ取得
Public Function fncGetCasMode(Optional ByVal blnOldValue As Boolean = False) As Integer

    Dim blnRet              As Boolean
    Dim intWord             As Integer
    Dim lngPlcAddr          As Long

    blnRet = False
    intWord% = 0

    lngPlcAddr& = 1358&

    If blnOldValue Then
        intWord% = SysMelsecResponseData_Old(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    Else
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    End If

    fncGetCasMode% = intWord% + 1
    
End Function
'----------------------------------------------------------------------------

' ﾋﾟｰﾙｷﾞｬｯﾌﾟﾓｰﾄﾞ取得
Public Function fncGetPeelGapMode(Optional ByVal blnOldValue As Boolean = False) As Integer
    Dim blnRet              As Boolean
    Dim intWord             As Integer
    Dim lngPlcAddr          As Long
    Dim lngDWord            As Long

    blnRet = False
    intWord% = 0
    lngPlcAddr& = 1394&
    lngDWord& = fncGetMelsecData_DWord&(lngPlcAddr&, blnOldValue)
    intWord% = m_clsOpal.CIntDef%(lngDWord&)
    If intWord% < 0 Or 2 < intWord% Then
        ' 範囲外は全て0に読み替える
        intWord% = 0
    End If
    fncGetPeelGapMode% = intWord%
End Function

' PC Bit Data初期化
Public Function fncInitPC_BitData() As Boolean

    Dim Iret                As Integer
    Dim lngLp1              As Long
    Dim strComMsg           As String
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim intPosKind          As Integer
    Dim intValue            As Integer
    Dim typHSMSSystemParam  As HSMSSystemParamType
    
    Call GetHostSystemDataType(typHSMSSystemParam)

    ' PC Bit Data
    lngPC_Addr& = 1000&
    lngReadCount& = 30
    strComMsg$ = "InitPCBitWrite"
    For lngLp1& = 1 To lngReadCount&
        SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPC_Addr& + lngLp1& - 1) = 0
        SysMelsecResponseData_Old(enumMelsecDevice.emdDeviceD&).RelayData%(lngPC_Addr& + lngLp1& - 1) = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPC_Addr& + lngLp1& - 1)
    Next lngLp1&
    
    ' OHT使用/RFID使用のビットはクリアしないようにする。
    With g_typSystemParam.typFunction
        If .intOHTSupport% <> 0 Then
            ' Access Mode Change
            lngPC_Addr& = 1012&
            For lngLp1& = 1 To g_typSystemParam.typWaferMax.intPortCount%
                intPosKind% = g_typSystemParam.typLoadPort(lngLp1&).intPosKind%
                intValue% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPC_Addr& + intPosKind%)
                If typHSMSSystemParam.intInitPortMode(lngLp1&) = CInt(E_AccessModeState.AccessModeAuto) Then
                    intValue% = intValue% Or &H2
                    SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPC_Addr& + intPosKind%) = intValue%
                    SysMelsecResponseData_Old(enumMelsecDevice.emdDeviceD&).RelayData%(lngPC_Addr& + intPosKind%) = intValue%
                End If
            Next lngLp1&
        End If

        If .intRFIDSupport% <> 0 Then
            ' RFID Mode Change
            lngPC_Addr& = 1012&
            For lngLp1& = 1 To g_typSystemParam.typWaferMax.intPortCount%
                intPosKind% = g_typSystemParam.typLoadPort(lngLp1&).intPosKind%
                intValue% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPC_Addr& + intPosKind%)
                If typHSMSSystemParam.intInitRFIDMode(lngLp1&) = CInt(E_RFIDState.Use) Then
                    intValue% = intValue% Or &H1
                    SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPC_Addr& + intPosKind%) = intValue%
                    SysMelsecResponseData_Old(enumMelsecDevice.emdDeviceD&).RelayData%(lngPC_Addr& + intPosKind%) = intValue%
                End If
            Next lngLp1&
        End If
    End With

    lngPC_Addr& = 1000&
    lngReadCount& = 30
    
    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
    If Iret% <> 0 Then
        fncInitPC_BitData = False
        Exit Function
    End If
    fncInitPC_BitData = True
End Function
'----------------------------------------------------------------------------

' ﾕｰｻﾞﾚﾍﾞﾙ設定
Public Function fncSetUserLevel(ByVal intUserLevel As Integer) As Boolean

    Dim Iret                As Integer
    Dim strComMsg           As String
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long

    ' ﾕｰｻﾞﾚﾍﾞﾙ
    lngPC_Addr& = 1030&
    lngReadCount& = 1
    strComMsg$ = "UserLevelWrite"
    Call subSetMelsecData_WordBCD(lngPC_Addr&, intUserLevel%)
    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
    If Iret% <> 0 Then
        fncSetUserLevel = False
        Exit Function
    End If
    m_CurrentLoginUserNo% = intUserLevel%
    fncSetUserLevel = True
End Function
'----------------------------------------------------------------------------

' BatNo取得
Public Function fncGetBatNo(ByRef intBatNo As Integer) As Boolean

    Dim Iret                As Integer
    Dim strComMsg           As String
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long

    ' ｶｾｯﾄ連番
    lngPC_Addr& = 1031&
    lngReadCount& = 1
    strComMsg$ = "BatNoRead"
    Iret% = fncPLC_DynamicRead(strComMsg$, lngPC_Addr&, lngReadCount&)
    If Iret% <> 0 Then
        fncGetBatNo = False
        Exit Function
    End If
    intBatNo% = fncGetMelsecData_WordBCD(lngPC_Addr&)
    fncGetBatNo = True
End Function
'----------------------------------------------------------------------------

' BatNo設定
Public Function fncSetBatNo(ByVal intBatNo As Integer) As Boolean

    Dim Iret                As Integer
    Dim strComMsg           As String
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long

    ' ｶｾｯﾄ連番
    lngPC_Addr& = 1031&
    lngReadCount& = 1
    strComMsg$ = "BatNoWrite"
    Call subSetMelsecData_WordBCD(lngPC_Addr&, intBatNo%)
    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
    If Iret% <> 0 Then
        fncSetBatNo = False
        Exit Function
    End If
    fncSetBatNo = True
End Function
'----------------------------------------------------------------------------

' Start BatNo設定
Public Function fncSetStartBatNo(ByVal intBatNo As Integer, ByVal intCasNum As Integer) As Boolean

    Dim Iret                As Integer
    Dim intPortMax          As Integer
'    Dim intPosKind          As Integer
    Dim intPortNum          As Integer
    Dim strComMsg           As String
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim blnRet              As Boolean
    
    Call Err.Clear
    On Error GoTo ExitFunc

    intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
    If 1 <= intCasNum% And intCasNum% <= intPortMax% Then
        ' Rep. 2015/11/11 by Y.Tanabe ***>
        'intPosKind% = g_typSystemParam.typLoadPort(intCasNum%).intPosKind%
        'lngPC_Addr& = 1040& + intPosKind%
        
        
        intPortNum% = g_typSystemParam.typLoadPort(intCasNum%).intPortNum%
        lngPC_Addr& = 1040& + CLng(intPortNum% - 1)
        
        ' <***
        lngReadCount& = 1
        strComMsg$ = "StartBatNoWrite : CasNum=" & CStr(intCasNum%) & ", BatchNum=" & CStr(intBatNo)
        
        
'        frmMonitorMain.lblStr.Caption = strComMsg$               '''' martin 20170623
'        frmMonitorMain.lblNo.Caption = intBatNo%                '''' martin 20170623
        
        
        
        Call subSetMelsecData_WordBCD(lngPC_Addr&, intBatNo%)
        
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            GoTo ExitFunc
        End If
        blnRet = True
    End If
    
ExitFunc:
    On Error GoTo 0
    fncSetStartBatNo = blnRet
End Function
'----------------------------------------------------------------------------

' 今回使用可能なバッチ番号を取得する
Private Function fncGetStartCarrierBatchNo(ByVal intPortNum As Integer, ByRef blnNewBatch As Boolean) As Integer

    Dim Lp1                     As Integer
    Dim intPortMax              As Integer
    Dim intStageMax             As Integer
    Dim intBatchNum             As Integer
    Dim intMoveInPortGrp        As Integer
    Dim intMoveInPortKind       As Integer
    Dim intGroup                As Integer
    Dim intCarrStatus           As Integer
    Dim intStageStatus          As Integer
    Dim intStageCarrNum         As Integer
    Dim intStageProBatchNum     As Integer
    Dim intStageWaferBatchNum   As Integer
    Dim intStageGlassBatchNum   As Integer
    Dim intWaferGlass           As Integer
    Dim intPortKind             As Integer
    Dim intPort                 As Integer
    Dim intLPNum                As Integer
    Dim intUPNum                As Integer
    Dim intGUPNum               As Integer
    Dim intLPWorkCount          As Integer
    Dim intUPWorkCount          As Integer
    Dim intGUPWorkCount         As Integer
    Dim intLPBatchNum           As Integer
    Dim intUPBatchNum           As Integer
    Dim intGUPBatchNum          As Integer
    Dim intLPStatus             As Integer
    Dim intUPStatus             As Integer
    Dim intGUPStatus            As Integer
    Dim intSetBatchNum          As Integer
    Dim intStatus               As Integer
    Dim intMoveInLPNum          As Integer
    Dim intMoveInLPBatchNum     As Integer
    Dim intMoveInLPStatus       As Integer
    Dim intMoveInUPNum          As Integer
    Dim intMoveInUPBatchNum     As Integer
    Dim intMoveInUPStatus       As Integer
    Dim intMoveInGUPNum         As Integer
    Dim intMoveInGUPBatchNum    As Integer
    Dim intMoveInGUPStatus      As Integer
    Dim Lp2                     As Long
    Dim lngPortKind             As Long
    Dim lngStageMax             As Long
    Dim blnSetNewBatch          As Boolean
    
    blnSetNewBatch = False
    intBatchNum% = 0
    intStageProBatchNum% = 0
    intStageWaferBatchNum% = 0
    intStageGlassBatchNum% = 0
    intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
    
    ' ポート番号が正しいか判定する
    If Not IsExists_PortNum(CLng(intPortNum%)) Then
        Exit Function
    End If
    
    ' 現在搬入されたキャリアのグループ番号とポート種別を取得する
    intMoveInPortGrp% = g_typSystemParam.typLoadPort(intPortNum%).intPortGroup%
    intMoveInPortKind% = g_typSystemParam.typLoadPort(intPortNum%).intPortKind%
    
    ' ステージで処理中のバッチ番号を取得する
    lngStageMax& = CLng(g_typSystemParam.typWaferMax.intStageMax% - 1)
    For Lp2& = lngStageMax& To 0& Step -1
        ' ステージのステータス取得する
        intStageStatus% = GetStageProcStatus(Lp2&)
        ' Stage 基板有無判定
        If intStageStatus% > 0 Then
            intStageCarrNum% = GetStageLDCarrierNumber(Lp2&)
            
            ' ポート番号と同じグループ番号があった
            If intStageCarrNum% = intMoveInPortGrp% Then
                intStageProBatchNum% = GetStageBatchNumber(Lp2&)
                intWaferGlass% = GetStageExistStatus(Lp2&)
                ' ウェハ&ガラス
                If intWaferGlass% = E_SlotExistStatus.WaferGlassIn Then
                    intStageWaferBatchNum% = intStageProBatchNum%
                    intStageGlassBatchNum% = intStageProBatchNum%
                
                ' ウェハのみ
                ElseIf intWaferGlass% = E_SlotExistStatus.WaferIn Then
                    intStageWaferBatchNum% = intStageProBatchNum%
                
                ' ガラスのみ
                ElseIf intWaferGlass% = E_SlotExistStatus.GlassIn Then
                    intStageGlassBatchNum% = intStageProBatchNum%
                End If
                
                If intStageWaferBatchNum% > 0 And intStageGlassBatchNum% > 0 Then
                    Exit For
                End If
            End If
        End If
        
    Next Lp2&

    intLPNum% = 0
    intUPNum% = 0
    intGUPNum% = 0
    intLPWorkCount% = 0
    intUPWorkCount% = 0
    intGUPWorkCount% = 0
    intLPBatchNum% = 0
    intUPBatchNum% = 0
    intGUPBatchNum% = 0
    
    For Lp1% = 1 To intPortMax%
        intPort% = g_typSystemParam.typLoadPort(Lp1%).intPortNum%
        
        ' 搬入したポート以外にキャリアがある場合は、ポート番号を取得する
        If intPortNum% <> intPort% Then
            intGroup% = g_typSystemParam.typLoadPort(intPort%).intPortGroup%
            ' 同じグループ番号かどうか判定する
            If intMoveInPortGrp% = intGroup Then
                ' キャリアのステータス取得
                intStatus% = GetCarrierProcStatus(intPort%)
                intBatchNum% = GetCarrierBatchNumber(intPort%)
                
                ' キャリア在荷あり
                If intStatus% > CInt(E_LoadPortStatus.NoCarrier) Then
                    ' 既に搬入済みのｷｬﾘｱ
                    If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX Then
                
                        lngPortKind& = CLng(g_typSystemParam.typLoadPort(intPort%).intPortKind%)
                        Select Case lngPortKind&
                        ' LP
                        Case E_PortKind.LoadPort
                            intLPNum% = g_typSystemParam.typLoadPort(intPort%).intPortNum%
                            intLPWorkCount% = GetCarrierWorkProcWaitCount(intPort%) ' 未処理の基板枚数
                            intLPBatchNum% = intBatchNum%
                            intLPStatus% = intStatus%
                        ' UP
                        Case E_PortKind.UnloadPort
                            intUPNum% = g_typSystemParam.typLoadPort(intPort%).intPortNum%
                            intUPWorkCount% = GetCarrierWorkCount(intPort%)
                            intUPBatchNum% = intBatchNum%
                            intUPStatus% = intStatus%
                        ' GUP
                        Case E_PortKind.GlassUnloadPort
                            intGUPNum% = g_typSystemParam.typLoadPort(intPort%).intPortNum%
                            intGUPWorkCount% = GetCarrierWorkCount(intPort%)
                            intGUPBatchNum% = intBatchNum%
                            intGUPStatus% = intStatus%
                        End Select
                        
                    ' 今、搬入中のｷｬﾘｱ
                    ElseIf intBatchNum% = 0 Then
                    
                        lngPortKind& = CLng(g_typSystemParam.typLoadPort(intPort%).intPortKind%)
                        Select Case lngPortKind&
                        ' LP
                        Case E_PortKind.LoadPort
                            intMoveInLPNum% = g_typSystemParam.typLoadPort(intPort%).intPortNum%
                            intMoveInLPBatchNum% = intBatchNum%
                            intMoveInLPStatus% = intStatus%
                        ' UP
                        Case E_PortKind.UnloadPort
                            intMoveInUPNum% = g_typSystemParam.typLoadPort(intPort%).intPortNum%
                            intMoveInUPBatchNum% = intBatchNum%
                            intMoveInUPStatus% = intStatus%
                        ' GUP
                        Case E_PortKind.GlassUnloadPort
                            intMoveInGUPNum% = g_typSystemParam.typLoadPort(intPort%).intPortNum%
                            intMoveInGUPBatchNum% = intBatchNum%
                            intMoveInGUPStatus% = intStatus%
                        End Select
                        
                    End If
                End If
            End If
        End If
        
    Next Lp1%
    
    intBatchNum% = 0
    ' ①ﾊﾞｯﾁ番号が割り当てられたｷｬﾘｱがない場合(またはLP,UP,GUP全てｷｬﾘｱなし）
    If intLPNum% = 0 And intUPNum% = 0 And intGUPNum% = 0 Then
        ' 今、搬入したｷｬﾘｱがLPの場合
        If intMoveInPortKind% = CInt(E_PortKind.LoadPort) Then
            ' ｽﾃｰｼﾞで処理中のウェハがある場合
            If intStageWaferBatchNum% > 0 Then
                ' ﾊﾞｯﾁ番号を生成する
                blnSetNewBatch = True
            
            ' ｽﾃｰｼﾞで処理中のウェハがない場合
            Else
                ' UPも搬入中でﾊﾞｯﾁ番号が割り当て済み場合
                If intMoveInUPNum% > 0 Then
                    If m_intCarrBatchNum(intMoveInUPNum%) > 0 Then
                        intBatchNum% = m_intCarrBatchNum(intMoveInUPNum%)
                    End If
                End If
                
                If intBatchNum% = 0 Then
                    ' GUPも搬入中でﾊﾞｯﾁ番号が割り当て済み場合
                    If intMoveInGUPNum% > 0 Then
                        If m_intCarrBatchNum(intMoveInGUPNum%) > 0 Then
                            intBatchNum% = m_intCarrBatchNum(intMoveInGUPNum%)
                        End If
                    End If
                End If
                
                If intBatchNum% = 0 Then
                    ' ﾊﾞｯﾁ番号を生成する
                    blnSetNewBatch = True
                End If
            End If

        ' 今、搬入したｷｬﾘｱがUPの場合
        ElseIf intMoveInPortKind% = CInt(E_PortKind.UnloadPort) Then
            ' ｽﾃｰｼﾞで処理中のウェハがある場合
            If intStageWaferBatchNum% > 0 Then
                ' 処理中のウェハと同じﾊﾞｯﾁ番号を割り当てる
                intBatchNum% = intStageWaferBatchNum%
            
            ' ｽﾃｰｼﾞで処理中のウェハがない場合
            Else
                ' LPも搬入中でﾊﾞｯﾁ番号が割り当て済み場合
                If intMoveInLPNum% > 0 Then
                    If m_intCarrBatchNum(intMoveInLPNum%) > 0 Then
                        intBatchNum% = m_intCarrBatchNum(intMoveInLPNum%)
                    End If
                End If

                If intBatchNum% = 0 Then
                    ' GUPも搬入中でﾊﾞｯﾁ番号が割り当て済み場合
                    If intMoveInGUPNum% > 0 Then
                        If m_intCarrBatchNum(intMoveInGUPNum%) > 0 Then
                            intBatchNum% = m_intCarrBatchNum(intMoveInGUPNum%)
                        End If
                    End If
                End If
                
                If intBatchNum% = 0 Then
                    ' ﾊﾞｯﾁ番号を生成する
                    blnSetNewBatch = True
                End If
            End If

        ' 今、搬入したｷｬﾘｱがGUPの場合
        ElseIf intMoveInPortKind% = CInt(E_PortKind.GlassUnloadPort) Then
            ' ｽﾃｰｼﾞで処理中のガラスがある場合
            If intStageGlassBatchNum > 0 Then
                ' 処理中のガラスと同じﾊﾞｯﾁ番号を割り当てる
                intBatchNum% = intStageGlassBatchNum
            
            ' ｽﾃｰｼﾞで処理中のガラスがない場合
            Else
                ' LPも搬入中でﾊﾞｯﾁ番号が割り当て済み場合
                If intMoveInLPNum% > 0 Then
                    If m_intCarrBatchNum(intMoveInLPNum%) > 0 Then
                        intBatchNum% = m_intCarrBatchNum(intMoveInLPNum%)
                    End If
                End If
    
                If intBatchNum% = 0 Then
                    ' UPも搬入中でﾊﾞｯﾁ番号が割り当て済み場合
                    If intMoveInUPNum% > 0 Then
                        If m_intCarrBatchNum(intMoveInUPNum%) > 0 Then
                            intBatchNum% = m_intCarrBatchNum(intMoveInUPNum%)
                        End If
                    End If
                End If
                
                If intBatchNum% = 0 Then
                    ' ﾊﾞｯﾁ番号を生成する
                    blnSetNewBatch = True
                End If
            End If
        End If
        
    ' ②ｷｬﾘｱがLPのみ搬入済みの場合
    ElseIf intLPNum% > 0 And intUPNum% = 0 And intGUPNum% = 0 Then
        ' 今、搬入したｷｬﾘｱがUPの場合
        If intMoveInPortKind% = CInt(E_PortKind.UnloadPort) Then
            ' ｽﾃｰｼﾞで処理中のウェハがある場合
            If intStageWaferBatchNum% > 0 Then
                ' 処理中のウェハと同じﾊﾞｯﾁ番号を割り当てる
                intBatchNum% = intStageWaferBatchNum%
            
            ' ｽﾃｰｼﾞで処理中のウェハがない場合
            Else
                If intLPBatchNum% > 0 Then
                    If intLPStatus% = CInt(E_LoadPortStatus.MappingOK) Or _
                       intLPStatus% = CInt(E_LoadPortStatus.MapWaiting) Or _
                       intLPStatus% = CInt(E_LoadPortStatus.Existing) Or _
                       intLPStatus% = CInt(E_LoadPortStatus.Processing) Then
                        ' LPと同じﾊﾞｯﾁ番号を割り当てる
                        intBatchNum% = intLPBatchNum%
                    End If
                End If
                
                If intBatchNum% = 0 Then
                    ' GUPも搬入中でﾊﾞｯﾁ番号が割り当て済み場合
                    If intMoveInGUPNum% > 0 Then
                        If m_intCarrBatchNum(intMoveInGUPNum%) > 0 Then
                            intBatchNum% = m_intCarrBatchNum(intMoveInGUPNum%)
                        End If
                    End If
                End If
                
                If intBatchNum% = 0 Then
                    ' ﾊﾞｯﾁ番号を生成する
                    blnSetNewBatch = True
                End If
            End If
                
        ' 今、搬入したｷｬﾘｱがGUPの場合
        ElseIf intMoveInPortKind% = CInt(E_PortKind.GlassUnloadPort) Then
            ' ｽﾃｰｼﾞで処理中のガラスがある場合
            If intStageGlassBatchNum% > 0 Then
                ' 処理中のウェハと同じﾊﾞｯﾁ番号を割り当てる
                intBatchNum% = intStageGlassBatchNum%
            
            ' ｽﾃｰｼﾞで処理中のガラスがない場合
            Else
                If intLPBatchNum% > 0 Then
                    If intLPStatus% = CInt(E_LoadPortStatus.MappingOK) Or _
                       intLPStatus% = CInt(E_LoadPortStatus.MapWaiting) Or _
                       intLPStatus% = CInt(E_LoadPortStatus.Existing) Or _
                       intLPStatus% = CInt(E_LoadPortStatus.Processing) Then
                        ' LPと同じﾊﾞｯﾁ番号を割り当てる
                        intBatchNum% = intLPBatchNum%
                    End If
                End If
                
                If intBatchNum% = 0 Then
                    ' UPも搬入中でﾊﾞｯﾁ番号が割り当て済み場合
                    If intMoveInUPNum% > 0 Then
                        If m_intCarrBatchNum(intMoveInUPNum%) > 0 Then
                            intBatchNum% = m_intCarrBatchNum(intMoveInUPNum%)
                        End If
                    End If
                End If
                
                If intBatchNum% = 0 Then
                    ' ﾊﾞｯﾁ番号を生成する
                    blnSetNewBatch = True
                End If
            End If
            
        End If

    ' ③ｷｬﾘｱがUPのみ搬入済みの場合
    ElseIf intLPNum% = 0 And intUPNum% > 0 And intGUPNum% = 0 Then
    
        ' 今、搬入したｷｬﾘｱがLPの場合
        If intMoveInPortKind% = CInt(E_PortKind.LoadPort) Then
            ' ｽﾃｰｼﾞで処理中のウェハがある場合
            If intStageWaferBatchNum% > 0 Then
                ' 次の処理用のｷｬﾘｱなので、新しくﾊﾞｯﾁ番号を生成する
                blnSetNewBatch = True
            
            ' ｽﾃｰｼﾞで処理中のウェハがない場合
            Else
                If intUPBatchNum% > 0 Then
                    If intUPStatus% = CInt(E_LoadPortStatus.MappingOK) Or _
                       intUPStatus% = CInt(E_LoadPortStatus.MapWaiting) Or _
                       intUPStatus% = CInt(E_LoadPortStatus.Existing) Then
                        ' UPは収納待ちｷｬﾘｱなので、同じﾊﾞｯﾁ番号を割り当てる
                        intBatchNum% = intUPBatchNum%
                    End If
                End If
                
                If intBatchNum% = 0 Then
                    ' GUPも搬入中でﾊﾞｯﾁ番号が割り当て済み場合
                    If intMoveInGUPNum% > 0 Then
                        If m_intCarrBatchNum(intMoveInGUPNum%) > 0 Then
                            intBatchNum% = m_intCarrBatchNum(intMoveInGUPNum%)
                        End If
                    End If
                End If
                
                If intBatchNum% = 0 Then
                    ' ﾊﾞｯﾁ番号を生成する
                    blnSetNewBatch = True
                End If
            End If
                
        ' 今、搬入したｷｬﾘｱがGUPの場合
        ElseIf intMoveInPortKind% = CInt(E_PortKind.GlassUnloadPort) Then
            ' ｽﾃｰｼﾞで処理中のガラスがある場合
            If intStageGlassBatchNum% > 0 Then
                ' ｽﾃｰｼﾞで処理中のガラスを収納するので、同じﾊﾞｯﾁ番号を割り当てる
                intBatchNum% = intStageGlassBatchNum%
            
            ' ｽﾃｰｼﾞで処理中の基板がない場合
            Else
                If intUPBatchNum% > 0 Then
                    If intUPStatus% = CInt(E_LoadPortStatus.MappingOK) Or _
                       intUPStatus% = CInt(E_LoadPortStatus.MapWaiting) Or _
                       intUPStatus% = CInt(E_LoadPortStatus.Existing) Then
                        ' UPは収納待ちｷｬﾘｱなので、同じﾊﾞｯﾁ番号を割り当てる
                        intBatchNum% = intUPBatchNum%
                    End If
                End If
                
                If intBatchNum% = 0 Then
                    ' LPも搬入中でﾊﾞｯﾁ番号が割り当て済み場合
                    If intMoveInLPNum% > 0 Then
                        If m_intCarrBatchNum(intMoveInLPNum%) > 0 Then
                            intBatchNum% = m_intCarrBatchNum(intMoveInLPNum%)
                        End If
                    End If
                End If
                
                If intBatchNum% = 0 Then
                    ' ﾊﾞｯﾁ番号を生成する
                    blnSetNewBatch = True
                End If
            End If
        End If
            
    ' ④ｷｬﾘｱがGUPのみ搬入済みの場合
    ElseIf intLPNum% = 0 And intUPNum% = 0 And intGUPNum% > 0 Then
        
        ' 今、搬入したｷｬﾘｱがLPの場合
        If intMoveInPortKind% = CInt(E_PortKind.LoadPort) Then
            ' ｽﾃｰｼﾞで処理中の基板がある場合
            If intStageWaferBatchNum% > 0 Then
                ' 次の処理用のｷｬﾘｱなので、新しくﾊﾞｯﾁ番号を生成する
                blnSetNewBatch = True
            
            ' ｽﾃｰｼﾞで処理中の基板がない場合
            Else
                ' 既に搬入済みのｷｬﾘｱ(GUP)がある場合
                If intGUPNum% > 0 Then
                    If intGUPStatus% = CInt(E_LoadPortStatus.processEnd) Then
                        ' 処理なし
                    Else
                        If intGUPWorkCount% = 0 Then
                            ' GUPは収納待ちｷｬﾘｱなので、同じﾊﾞｯﾁ番号を割り当てる
                            intBatchNum% = intGUPBatchNum%
                        End If
                    End If
                End If
                
                If intBatchNum% = 0 Then
                    ' UPも搬入中でﾊﾞｯﾁ番号が割り当て済み場合
                    If intMoveInUPNum% > 0 Then
                        If m_intCarrBatchNum(intMoveInUPNum%) > 0 Then
                            intBatchNum% = m_intCarrBatchNum(intMoveInUPNum%)
                        End If
                    End If
                End If
                
                If intBatchNum% = 0 Then
                    ' ﾊﾞｯﾁ番号を生成する
                    blnSetNewBatch = True
                End If
            End If
        
        
        ' 今、搬入したｷｬﾘｱがUPの場合
        ElseIf intMoveInPortKind% = CInt(E_PortKind.UnloadPort) Then
            ' ｽﾃｰｼﾞで処理中の基板がある場合
            If intStageWaferBatchNum% > 0 Then
                ' ｽﾃｰｼﾞで処理中の基板を収納するので、同じﾊﾞｯﾁ番号を割り当てる
                intBatchNum% = intStageWaferBatchNum%
            ' ｽﾃｰｼﾞで処理中の基板がない場合
            Else
                ' 既に搬入済みのｷｬﾘｱ(GUP)がある場合
                If intGUPBatchNum% > 0 Then
                    If intGUPStatus% = CInt(E_LoadPortStatus.processEnd) Then
                        ' 処理なし
                    ElseIf intGUPStatus% = CInt(E_LoadPortStatus.MappingOK) Or _
                           intGUPStatus% = CInt(E_LoadPortStatus.MapWaiting) Or _
                           intGUPStatus% = CInt(E_LoadPortStatus.Existing) Then
                        ' GUPは収納待ちｷｬﾘｱなので、同じﾊﾞｯﾁ番号を割り当てる
                        intBatchNum% = intGUPBatchNum%
                    End If
                End If
                
                If intBatchNum% = 0 Then
                    ' LPも搬入中でﾊﾞｯﾁ番号が割り当て済み場合
                    If intMoveInLPNum% > 0 Then
                        If m_intCarrBatchNum(intMoveInLPNum%) > 0 Then
                            intBatchNum% = m_intCarrBatchNum(intMoveInLPNum%)
                        End If
                    End If
                End If

                If intBatchNum% = 0 Then
                    ' ﾊﾞｯﾁ番号を生成する
                    blnSetNewBatch = True
                End If
            End If
        End If
        
        
    ' ⑤ｷｬﾘｱがUPとGUPに搬入済みの場合
    ElseIf intLPNum% = 0 And intUPNum% > 0 And intGUPNum% > 0 Then
        
        ' 今、搬入したｷｬﾘｱがLPの場合
        If intMoveInPortKind% = CInt(E_PortKind.LoadPort) Then
        
            ' ｽﾃｰｼﾞで処理中の基板がある場合
            If intStageWaferBatchNum% > 0 Then
                ' 新しいﾊﾞｯﾁ番号を生成する
                blnSetNewBatch = True
            
            ' ｽﾃｰｼﾞで処理中の基板がない場合
            Else
                If intUPBatchNum% > 0 Then
                    ' 収納予定のｷｬﾘｱの場合
                    If intUPStatus% = CInt(E_LoadPortStatus.Existing) Or _
                       intUPStatus% = CInt(E_LoadPortStatus.MapWaiting) Or _
                       intUPStatus% = CInt(E_LoadPortStatus.MappingOK) Then
                        ' 基板が収納されていないｷｬﾘｱ(UP)と同じﾊﾞｯﾁ番号を割り当てる
                        intBatchNum% = intUPBatchNum%
                    End If
                End If
                
                If intBatchNum% = 0 Then
                    If intGUPBatchNum% > 0 Then
                        ' 収納予定のｷｬﾘｱの場合
                        If intGUPStatus% = CInt(E_LoadPortStatus.Existing) Or _
                           intGUPStatus% = CInt(E_LoadPortStatus.MapWaiting) Or _
                           intGUPStatus% = CInt(E_LoadPortStatus.MappingOK) Then
                            ' 基板が収納されていないｷｬﾘｱ(GUP)と同じﾊﾞｯﾁ番号を割り当てる
                            intBatchNum% = intGUPBatchNum%
                        End If
                    End If
                End If
                
                If intBatchNum% = 0 Then
                    ' 次の処理用のｷｬﾘｱなので、新しくﾊﾞｯﾁ番号を生成する
                    blnSetNewBatch = True
                End If
            End If
        End If
        
            
    ' ⑥ｷｬﾘｱがLPとGUPに搬入済みの場合
    ElseIf intLPNum% > 0 And intUPNum% = 0 And intGUPNum% > 0 Then
        ' 今、搬入したｷｬﾘｱがUPの場合
        If intMoveInPortKind% = CInt(E_PortKind.UnloadPort) Then
            ' ｽﾃｰｼﾞで処理中のｳｪﾊｰがある場合
            If intStageWaferBatchNum% > 0 Then
                ' ｽﾃｰｼﾞで処理中のｳｪﾊｰと同じﾊﾞｯﾁ番号を割り当てる
                intBatchNum% = intStageWaferBatchNum%
            
            ' ｽﾃｰｼﾞで処理中のｳｪﾊｰがない場合
            Else
                If intLPBatchNum% > 0 Then
                    If intLPStatus% = CInt(E_LoadPortStatus.MappingOK) Or _
                       intLPStatus% = CInt(E_LoadPortStatus.MapWaiting) Or _
                       intLPStatus% = CInt(E_LoadPortStatus.Existing) Or _
                       intLPStatus% = CInt(E_LoadPortStatus.Processing) Then
                        ' LPと同じﾊﾞｯﾁ番号を割り当てる
                        intBatchNum% = intLPBatchNum%
                    End If
                End If
                
                If intBatchNum% = 0 Then
                    If intGUPBatchNum% > 0 Then
                        If intGUPStatus% = CInt(E_LoadPortStatus.MappingOK) Or _
                           intGUPStatus% = CInt(E_LoadPortStatus.MapWaiting) Or _
                           intGUPStatus% = CInt(E_LoadPortStatus.Existing) Then
                            ' GUPと同じﾊﾞｯﾁ番号を割り当てる
                            intBatchNum% = intGUPBatchNum%
                        End If
                    End If
                End If
                
                If intBatchNum% = 0 Then
                    ' 次の処理用のｷｬﾘｱなので、新しくﾊﾞｯﾁ番号を生成する
                    blnSetNewBatch = True
                End If
                
            End If
        End If
        
        
    ' ⑦LPとUPに搬入済みの場合
    ElseIf intLPNum% > 0 And intUPNum% > 0 And intGUPNum% = 0 Then
    
        ' 今、搬入したｷｬﾘｱがGUPの場合
        If intMoveInPortKind% = CInt(E_PortKind.GlassUnloadPort) Then
        
            ' ｽﾃｰｼﾞで処理中のｶﾞﾗｽがある場合
            If intStageGlassBatchNum% > 0 Then
                ' ｽﾃｰｼﾞで処理中のｶﾞﾗｽと同じﾊﾞｯﾁ番号を割り当てる
                intBatchNum% = intStageGlassBatchNum%
            
            ' ｽﾃｰｼﾞで処理中のｶﾞﾗｽがない場合
            Else
            
                If intLPBatchNum% > 0 Then
                    If intLPStatus% = CInt(E_LoadPortStatus.MappingOK) Or _
                       intLPStatus% = CInt(E_LoadPortStatus.MapWaiting) Or _
                       intLPStatus% = CInt(E_LoadPortStatus.Existing) Or _
                       intLPStatus% = CInt(E_LoadPortStatus.Processing) Then
                        ' LPと同じﾊﾞｯﾁ番号を割り当てる
                        intBatchNum% = intLPBatchNum%
                    End If
                End If
                
                If intBatchNum% = 0 Then
                    If intUPBatchNum% > 0 Then
                        If intUPStatus% = CInt(E_LoadPortStatus.MappingOK) Or _
                           intUPStatus% = CInt(E_LoadPortStatus.MapWaiting) Or _
                           intUPStatus% = CInt(E_LoadPortStatus.Existing) Then
                            ' UPと同じﾊﾞｯﾁ番号を割り当てる
                            intBatchNum% = intUPBatchNum%
                        End If
                    End If
                End If
                
                If intBatchNum% = 0 Then
                    ' 次の処理用のｷｬﾘｱなので、新しくﾊﾞｯﾁ番号を生成する
                    blnSetNewBatch = True
                End If
                        
            End If
        End If
    End If
    
    ' 新しいﾊﾞｯﾁ番号を割り当てる必要あり
    If blnSetNewBatch Then
        ' ﾊﾞｯﾁ番号を生成する
        intBatchNum% = g_intBatNo% + 1
        If intBatchNum% > MDEF_BAT_MAX% Then
            intBatchNum% = 1
        End If
        If fncSetBatNo(intBatchNum%) Then
            
            ' 次回使用するﾊﾞｯﾁ番号を割り当てる
            g_intBatNo% = intBatchNum%
        End If
        
    End If
    
    ' Ins. 2015/03/13 by Y.Tanabe ***>
    blnNewBatch = blnSetNewBatch
    ' <***
    
    fncGetStartCarrierBatchNo% = intBatchNum%
    
End Function

' エラーリカバリ表示要求取得
Public Function fncGetGlassRemove() As Boolean

    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim intBit              As Integer

    ' ﾘｶﾊﾞﾘｰ表示要求
    lngPlcAddr& = 1503&
    intBit% = &H80
    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    If (intWord% And intBit%) <> 0 Then
        fncGetGlassRemove = True
    Else
        fncGetGlassRemove = False
    End If
End Function
'----------------------------------------------------------------------------

' エラーリカバリ表示要求取得
Public Function fncGetErrorRecovery() As Boolean

    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim intBit              As Integer

    ' ﾘｶﾊﾞﾘｰ表示要求
    lngPlcAddr& = 1503&
    intBit% = &H100
    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    If (intWord% And intBit%) <> 0 Then
        fncGetErrorRecovery = True
    Else
        fncGetErrorRecovery = False
    End If
End Function
'----------------------------------------------------------------------------

' エラーリカバリ表示応答設定
Public Function fncSetErrorRecovery(ByVal intYesNo As Integer) As Boolean

    Dim Iret                As Integer
    Dim strComMsg           As String
    Dim lngPC_Addr          As Long
    Dim intBit              As Integer
    Dim intBitOff           As Integer
    Dim lngReadCount        As Long
    
    ' ﾘｶﾊﾞﾘｰ表示（Yes/No)応答
    lngPC_Addr& = 1003&
    lngReadCount& = 1
    If intYesNo% = 0 Then
        ' Clear
        intBit% = 0
    ElseIf intYesNo% = 1 Then
        ' Yes
        intBit% = &H100
    Else
        ' No
        intBit% = &H200
    End If
    intBitOff% = &H100 Or &H200
    strComMsg$ = "ErrorRecoveryWrite"
    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
        ' Bit OFF
        .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBitOff%))
        ' Bit ON
        .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
    End With
    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
    If Iret% <> 0 Then
        fncSetErrorRecovery = False
        Exit Function
    End If
    fncSetErrorRecovery = True
End Function
'----------------------------------------------------------------------------

' ステータス書き込み(メンテナンス機能)
Public Function fncSetStageStatusDat(ByRef intSNo As Integer, ByVal intStage As Integer, ByVal intStatus As Integer) As Boolean

    Dim Iret                As Integer
    Dim strComMsg           As String
    Dim lngPlcAddr          As Long
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim blnError            As Boolean
    Static lngTime          As Long

    blnError = False
    strComMsg$ = "StageStatusWrite"
    Select Case intSNo%
    Case 0
        ' 待ち
    Case 1
        ' ﾒﾝﾃﾅﾝｽﾎﾟｼﾞｼｮﾝNo.
        lngPC_Addr& = 1050&
        lngReadCount& = 2&
        Call subSetMelsecData_WordBCD(lngPC_Addr& + 0, intStage%)
        Call subSetMelsecData_WordBCD(lngPC_Addr& + 1, intStatus%)
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetStageStatusDat = False
            Exit Function
        End If

        ' ﾃﾞｰﾀﾒﾝﾃﾅﾝｽ要求(ON)
        lngPC_Addr& = 1002&
        lngReadCount& = 1
        intBit% = &H4000
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetStageStatusDat = False
            Exit Function
        End If
        lngTime& = GetTickCount&() And &H7FFFFFFF
        intSNo% = intSNo% + 1
    Case 2
        ' ﾃﾞｰﾀﾒﾝﾃﾅﾝｽ完了(ON待ち)
        lngPlcAddr& = 1502&
        intBit% = &H4000
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        If (intWord% And intBit%) = 0 Then
            If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= MDEF_INTERFACE_TIMEOUT& Then
                ' TimeOut
                blnError = True
            Else
                fncSetStageStatusDat = True
                Exit Function
            End If
        End If
        ' ﾃﾞｰﾀﾒﾝﾃﾅﾝｽ要求(OFF)
        lngPC_Addr& = 1002&
        lngReadCount& = 1
        intBit% = &H4000
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetStageStatusDat = False
            Exit Function
        End If
        If blnError = True Then
            intSNo% = 9999
            fncSetStageStatusDat = True
            Exit Function
        End If
        intSNo% = intSNo% + 1
    Case 9999
        ' 異常終了
    Case Else
        intSNo% = 0
    End Select
    fncSetStageStatusDat = True
End Function
'----------------------------------------------------------------------------

' Ins. 2015/12/09 by Y.Tanabe ***>
Public Function fncSetDataMoveDat(ByRef intSNo As Integer, ByVal intSource As Integer, ByVal intDestination As Integer) As Boolean

    Dim Iret                As Integer
    Dim strComMsg           As String
    Dim lngPlcAddr          As Long
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim blnError            As Boolean
    Static lngTime          As Long

    blnError = False
    strComMsg$ = "StageStatusWrite"
    Select Case intSNo%
    Case 0
        ' 待ち
    Case 1
        ' ﾒﾝﾃﾅﾝｽﾎﾟｼﾞｼｮﾝNo.
        lngPC_Addr& = 1052&
        lngReadCount& = 2&
        Call subSetMelsecData_WordBCD(lngPC_Addr& + 0, intSource%)
        Call subSetMelsecData_WordBCD(lngPC_Addr& + 1, intDestination%)
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetDataMoveDat = False
            Exit Function
        End If

        ' ﾃﾞｰﾀﾒﾝﾃﾅﾝｽ要求(ON)
        lngPC_Addr& = 1002&
        lngReadCount& = 1
        intBit% = &H8000
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetDataMoveDat = False
            Exit Function
        End If
        lngTime& = GetTickCount&() And &H7FFFFFFF
        intSNo% = intSNo% + 1
    Case 2
        ' ﾃﾞｰﾀﾒﾝﾃﾅﾝｽ完了(ON待ち)
        lngPlcAddr& = 1502&
        intBit% = &H8000
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        If (intWord% And intBit%) = 0 Then
            If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= MDEF_INTERFACE_TIMEOUT& Then
                ' TimeOut
                blnError = True
            Else
                fncSetDataMoveDat = True
                Exit Function
            End If
        End If
        ' ﾃﾞｰﾀﾒﾝﾃﾅﾝｽ要求(OFF)
        lngPC_Addr& = 1002&
        lngReadCount& = 1
        intBit% = &H8000
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetDataMoveDat = False
            Exit Function
        End If
        If blnError = True Then
            intSNo% = 9999
            fncSetDataMoveDat = True
            Exit Function
        End If
        intSNo% = intSNo% + 1
    Case 9999
        ' 異常終了
    Case Else
        intSNo% = 0
    End Select
    fncSetDataMoveDat = True
End Function
'----------------------------------------------------------------------------
' <***

' ﾃｨｰﾁﾝｸﾞﾃﾞｰﾀ書込
Public Function fncSetTeachingDat(ByRef intSNo As Integer) As Boolean

    Dim Iret                As Integer
    Dim strComMsg           As String
    Dim lngPlcAddr          As Long
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim blnError            As Boolean
    Static lngTime          As Long

    blnError = False
    strComMsg$ = "TeachingDataWrite"
    Select Case intSNo%
    Case 0
        ' 待ち
    Case 1
        ' ﾃｨｰﾁﾝｸﾞﾃﾞｰﾀ
        lngPC_Addr& = MDEF_TEACHING_ADR&
        lngReadCount& = MDEF_TEACHING_CNT&
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetTeachingDat = False
            Exit Function
        End If

        ' ﾃｨｰﾁﾝｸﾞﾃﾞｰﾀ書込完了(ON)
        lngPC_Addr& = 1002&
        lngReadCount& = 1
        intBit% = &H1000
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetTeachingDat = False
            Exit Function
        End If
        lngTime& = GetTickCount&() And &H7FFFFFFF
        intSNo% = intSNo% + 1
    Case 2
        ' ﾃｨｰﾁﾝｸﾞﾃﾞｰﾀ書込完了確認(ON待ち)
        lngPlcAddr& = 1502&
        intBit% = &H1000
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        If (intWord% And intBit%) = 0 Then
            If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= MDEF_INTERFACE_TIMEOUT& Then
                ' TimeOut
                blnError = True
            Else
                fncSetTeachingDat = True
                Exit Function
            End If
        End If
        ' ﾃｨｰﾁﾝｸﾞﾃﾞｰﾀ書込完了(OFF)
        lngPC_Addr& = 1002&
        lngReadCount& = 1
        intBit% = &H1000
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetTeachingDat = False
            Exit Function
        End If
        If blnError = True Then
            intSNo% = 9999
            fncSetTeachingDat = True
            Exit Function
        End If
        intSNo% = intSNo% + 1
    Case 9999
        ' 異常終了
    Case Else
        intSNo% = 0
    End Select
    fncSetTeachingDat = True
End Function
'----------------------------------------------------------------------------

' ﾊﾟﾗﾒｰﾀ書込
Public Function fncSetParameterDat(ByRef intSNo As Integer) As Boolean

    Dim Iret                As Integer
    Dim strComMsg           As String
    Dim lngPlcAddr          As Long
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim blnError            As Boolean
    Static lngTime          As Long

    blnError = False
    strComMsg$ = "ParameterDataWrite"
    Select Case intSNo%
    Case 0
        ' 待ち
    Case 1
        ' ﾊﾟﾗﾒｰﾀ(ﾋﾟｰﾙ部装置定数/装置定数/その他)ﾃﾞｰﾀ
        lngPC_Addr& = MDEF_PARAMETER_ADR&
        lngReadCount& = MDEF_PARAMETER_CNT&
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetParameterDat = False
            Exit Function
        End If
        
        ' ｶﾞﾗｽｱﾝﾛｰﾀﾞ用ﾊﾟﾗﾒｰﾀﾃﾞｰﾀ
        lngPC_Addr& = MDEF_GULD_PARAM_ADR&
        lngReadCount& = MDEF_GULD_PARAM_CNT&
         Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetParameterDat = False
            Exit Function
        End If

        ' ﾊﾟﾗﾒｰﾀ書込完了(ON)
        lngPC_Addr& = 1002&
        lngReadCount& = 1
        intBit% = &H400
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetParameterDat = False
            Exit Function
        End If
        lngTime& = GetTickCount&() And &H7FFFFFFF
        intSNo% = intSNo% + 1
    Case 2
        ' ﾊﾟﾗﾒｰﾀ書込完了確認(ON待ち)
        lngPlcAddr& = 1502&
        intBit% = &H400
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        If (intWord% And intBit%) = 0 Then
            If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= MDEF_INTERFACE_TIMEOUT& Then
                ' TimeOut
                blnError = True
            Else
                fncSetParameterDat = True
                Exit Function
            End If
        End If
        ' ﾊﾟﾗﾒｰﾀ書込完了(OFF)
        lngPC_Addr& = 1002&
        lngReadCount& = 1
        intBit% = &H400
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetParameterDat = False
            Exit Function
        End If
        If blnError = True Then
            intSNo% = 9999
            fncSetParameterDat = True
            Exit Function
        End If
        intSNo% = intSNo% + 1
    Case 9999
        ' 異常終了
    Case Else
        intSNo% = 0
    End Select
    fncSetParameterDat = True
End Function
'----------------------------------------------------------------------------

' ﾊﾟﾗﾒｰﾀ(ﾀｲﾏ)書込
Public Function fncSetParaTimerDat(ByRef intSNo As Integer) As Boolean

    Dim Iret                As Integer
    Dim strComMsg           As String
    Dim lngPlcAddr          As Long
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim blnError            As Boolean
    Static lngTime          As Long

    blnError = False
    strComMsg$ = "TimerDataWrite"
    Select Case intSNo%
    Case 0
        ' 待ち
    Case 1
        ' ﾊﾟﾗﾒｰﾀ(ﾀｲﾏ)ﾃﾞｰﾀ
        lngPC_Addr& = MDEF_PARATIMER_ADR&
        lngReadCount& = MDEF_PARATIMER_CNT&
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetParaTimerDat = False
            Exit Function
        End If
        
''''' >> martin 20170627
'''''
'''''        lngPC_Addr& = MDEF_GULD_TIMER_ADR&
'''''        lngReadCount& = MDEF_GULD_TIMER_CNT&
'''''        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
'''''        If Iret% <> 0 Then
'''''            fncSetParaTimerDat = False
'''''            Exit Function
'''''        End If
'''''
'''''  << martin 20170627

        ' ﾊﾟﾗﾒｰﾀ書込完了(ON)
        lngPC_Addr& = 1002&
        lngReadCount& = 1
        intBit% = &H400
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetParaTimerDat = False
            Exit Function
        End If
        lngTime& = GetTickCount&() And &H7FFFFFFF
        '
        ' ﾃﾞｰﾀｾｯﾄ完了(ON)
        lngPlcAddr& = 1502&
        intBit% = &H1
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        If (intWord% And intBit%) <> 0 Then
            ' ﾊﾟﾗﾒｰﾀ書込完了(ON)
            lngPC_Addr& = 1002&
            lngReadCount& = 1
            intBit% = &H1
            With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                ' Bit ON
                .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
            End With
            Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
            If Iret% <> 0 Then
                fncSetParaTimerDat = False
                Exit Function
            End If
        End If
        '
        intSNo% = intSNo% + 1
    Case 2
        ' ﾊﾟﾗﾒｰﾀ書込完了確認(ON待ち)
        lngPlcAddr& = 1502&
        intBit% = &H400
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        If (intWord% And intBit%) = 0 Then
            If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= MDEF_INTERFACE_TIMEOUT& Then
                ' TimeOut
                blnError = True
            Else
                fncSetParaTimerDat = True
                Exit Function
            End If
        End If
        ' ﾊﾟﾗﾒｰﾀ書込完了(OFF)
        lngPC_Addr& = 1002&
        lngReadCount& = 1
        intBit% = &H400
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetParaTimerDat = False
            Exit Function
        End If
        '
        lngPlcAddr& = 1502&
        intBit% = &H1
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        If (intWord% And intBit%) = 0 Then
            lngPC_Addr& = 1002&
            lngReadCount& = 1
            ' ﾃﾞｰﾀｾｯﾄ完了/ﾃﾞｰﾀｾｯﾄ異常完了(OFF)
            intBit% = &H1
            With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                ' Bit OFF
                .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
            End With
            Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
            If Iret% <> 0 Then
                fncSetParaTimerDat = False
                Exit Function
            End If
        End If
        '
        If blnError = True Then
            intSNo% = 9999
            fncSetParaTimerDat = True
            Exit Function
        End If
        intSNo% = intSNo% + 1
    Case 9999
        ' 異常終了
    Case Else
        intSNo% = 0
    End Select
    fncSetParaTimerDat = True
End Function
'----------------------------------------------------------------------------

' ﾚｼﾋﾟﾃﾞｰﾀ書込
Public Function fncSetRecipeDat(ByRef intSNo As Integer) As Boolean

    Dim Iret                As Integer
    Dim strComMsg           As String
    Dim lngPlcAddr          As Long
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim blnError            As Boolean
    Static lngTime          As Long

    blnError = False
    strComMsg$ = "RecipeDataWrite"
    Select Case intSNo%
    Case 0
        ' 待ち
    Case 1
        ' ﾚｼﾋﾟﾃﾞｰﾀ
        lngPC_Addr& = 4000&
        lngReadCount& = 250&
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetRecipeDat = False
            Exit Function
        End If

        ' ﾚｼﾋﾟﾃﾞｰﾀ書込完了(ON)
        lngPC_Addr& = 1002&
        lngReadCount& = 1
        intBit% = &H800
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetRecipeDat = False
            Exit Function
        End If
        lngTime& = GetTickCount&() And &H7FFFFFFF
        intSNo% = intSNo% + 1
        
    Case 2
        ' ﾚｼﾋﾟ書込完了確認(ON待ち)
        lngPlcAddr& = 1502&
        intBit% = &H800
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
'        If (intWord% And intBit%) = 0 Then 'billy 1215
'            If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= MDEF_INTERFACE_TIMEOUT& Then
'                ' TimeOut
'                blnError = True
'            Else
'                fncSetRecipeDat = True
'                Exit Function
'            End If
'        End If
        ' ﾚｼﾋﾟﾃﾞｰﾀ書込完了(OFF)
        lngPC_Addr& = 1002&
        lngReadCount& = 1
        intBit% = &H800
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetRecipeDat = False
            Exit Function
        End If
        If blnError = True Then
            intSNo% = 9999
            fncSetRecipeDat = True
            Exit Function
        End If
        intSNo% = intSNo% + 1
    Case 9999
        ' 異常終了
    Case Else
        intSNo% = 0
    End Select
    fncSetRecipeDat = True
End Function
'----------------------------------------------------------------------------

' ｼｽﾊﾟﾗﾃﾞｰﾀ書込
Public Function fncSetSysParaDat(ByRef intSNo As Integer) As Boolean

    Dim Iret                As Integer
    Dim strComMsg           As String
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim blnError            As Boolean

    blnError = False
    strComMsg$ = "SysParaDataWrite"
    Select Case intSNo%
    Case 0
        ' 待ち
    Case 1
        ' ｼｽﾊﾟﾗﾃﾞｰﾀ
        lngPC_Addr& = MDEF_SYSPARAMETER_ADR&
        lngReadCount& = MDEF_SYSPARAMETER_CNT&
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetSysParaDat = False
            Exit Function
        End If
        
        lngPC_Addr& = MDEF_GULD_SYSPARA_ADR&
        lngReadCount& = MDEF_GULD_SYSPARA_CNT&
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetSysParaDat = False
            Exit Function
        End If
        
        intSNo% = intSNo% + 1
    
    Case Else
        intSNo% = 0
    End Select
    fncSetSysParaDat = True
End Function
'----------------------------------------------------------------------------

' PCｱﾗｰﾑﾘｾｯﾄ要求処理
Public Function fncPCAlarmClear(ByRef intSNo As Integer) As Boolean

    Dim Iret                As Integer
    Dim lngLp1              As Long
    Dim strComMsg           As String
    Dim lngPlcAddr          As Long
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim intWord             As Integer
    Dim intBit              As Integer
    Static intWord_Old      As Integer

    strComMsg$ = "PCAlarmClearReq"
    Select Case intSNo%
    Case 0
        ' ｱﾗｰﾑﾘｾｯﾄ(ON)
        lngPlcAddr& = 1500&
        intBit% = &H100
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&) And intBit%
        If intWord_Old% <> intWord% Then
            ' 変化有り
            intWord_Old% = intWord%
            If intWord% <> 0 Then
                ' PC検出異常(PLCﾘｾｯﾄｱﾗｰﾑ)
                lngPC_Addr& = 1007&
                lngReadCount& = 2&
                For lngLp1& = 1 To lngReadCount&
                    SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPC_Addr& + lngLp1& - 1) = 0
                Next lngLp1&
                Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
                If Iret% <> 0 Then
                    fncPCAlarmClear = False
                    Exit Function
                End If
                intSNo% = intSNo% + 1
            End If
        End If
    Case Else
        intSNo% = 0
    End Select
    fncPCAlarmClear = True
End Function
'----------------------------------------------------------------------------

' ﾃﾞｰﾀｾｯﾄ要求処理
Public Function fncSetPLCDataSetDat(ByRef intSNo As Integer) As Boolean

    Dim Iret                As Integer
    Dim lngLp1              As Long
    Dim strComMsg           As String
    Dim lngPlcAddr          As Long
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim intWord             As Integer
    Dim intBit              As Integer
    Static lngTime          As Long

    strComMsg$ = "DataSetWriteReq"
    Select Case intSNo%
    Case 0
        ' データ書き込み許可取得
        If fncGetDataEntOK() = False Then
            fncSetPLCDataSetDat = True
            Exit Function
        End If

        ' ﾃﾞｰﾀｾｯﾄ要求(ON)
        lngPlcAddr& = 1502&
        intBit% = &H1
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        If (intWord% And intBit%) <> 0 Then
            
            ' ﾃｨｰﾁﾝｸﾞﾃﾞｰﾀ
            lngPC_Addr& = MDEF_TEACHING_ADR&
            lngReadCount& = MDEF_TEACHING_CNT&
            Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
            If Iret% <> 0 Then
                fncSetPLCDataSetDat = True
                Exit Function
            End If
            ' ﾊﾟﾗﾒｰﾀ(ﾋﾟｰﾙ部装置定数/装置定数/その他/ﾀｲﾏ)ﾃﾞｰﾀ
            lngPC_Addr& = MDEF_PARAMETER_ADR&
            lngReadCount& = MDEF_PARAMETER_CNT& + MDEF_PARATIMER_CNT&
            Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
            If Iret% <> 0 Then
                fncSetPLCDataSetDat = True
                Exit Function
            End If

            ' ﾃﾞｰﾀｾｯﾄ完了(ON)
            lngPC_Addr& = 1002&
            lngReadCount& = 1
            intBit% = &H1
            With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                ' Bit ON
                .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
            End With
            Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
            If Iret% <> 0 Then
                fncSetPLCDataSetDat = False
                Exit Function
            End If
            lngTime& = GetTickCount&() And &H7FFFFFFF
            intSNo% = intSNo% + 1
        End If
    Case 1
        ' ﾃﾞｰﾀｾｯﾄ要求(OFF待ち)
        lngPlcAddr& = 1502&
        intBit% = &H1
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        If (intWord% And intBit%) <> 0 Then
            If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= MDEF_INTERFACE_TIMEOUT& Then
                ' TimeOut
            Else
                fncSetPLCDataSetDat = True
                Exit Function
            End If
        End If
        lngPC_Addr& = 1002&
        lngReadCount& = 1
        ' ﾃﾞｰﾀｾｯﾄ完了/ﾃﾞｰﾀｾｯﾄ異常完了(OFF)
        intBit% = &H1 Or &H2
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetPLCDataSetDat = False
            Exit Function
        End If
        intSNo% = intSNo% + 1
    Case Else
        intSNo% = 0
    End Select
    fncSetPLCDataSetDat = True
End Function
'----------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncSetPLCLaserFeedback
' 機  能：ﾚｰｻﾞｰﾃﾞｰﾀのﾌｨｰﾄﾞﾊﾞｯｸ処理を行う
' 引  数：Integer : ﾚｰｻﾞｰﾃﾞｰﾀﾌｨｰﾄﾞﾊﾞｯｸ処理ｽﾃｯﾌﾟ記憶値を格納する変数
' 戻り値：Boolean : 非ｸﾘﾃｨｶﾙ状態 True:非ｸﾘﾃｨｶﾙ(他処理続行可) False:ｸﾘﾃｨｶﾙ(他処理続行禁止)
' 備  考：処理の基本的な考え方は以下に示すように「fncSetPLCLeazerFileDat」関数と同じである
'          Step 0:PLCからの「ﾚｰｻﾞﾌｧｲﾙ読込要求 D01509.00」ONを待機して要求あればﾚｰｻﾞｰPCからﾃﾞｰﾀ取得し、
'                 取得結果に従い、PLCへのACK/NAKを用意して書込構造体へｾｯﾄ(ここでは書き込まない)
'               1:ｽﾃｯﾌﾟ0で用意した書込構造体をPLCへ書き込む事によりACK/NAKをONする
'               2:PLCからの「ﾚｰｻﾞﾌｧｲﾙ読込要求 D01509.00」OFFを待機
'               3:PLCへ書き込んだACK/NAKをOFFする
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncSetPLCLaserFeedback(ByRef intStepNo As Integer) As Boolean

    Dim blnRet          As Boolean              ' この関数の戻り値
    Dim blnAns          As Boolean              ' 受け値
    Dim lngPcAddr       As Long                 ' PCﾃﾞｰﾀ書き込みｱﾄﾞﾚｽ
    Dim lngPlcAddr      As Long                 ' PLCﾃﾞｰﾀ読み出しｱﾄﾞﾚｽ
    Dim lngDataCount    As Long                 ' ﾃﾞﾊﾞｲｽ数
    Dim lngAns          As Long                 ' 汎用戻り値
    Dim intAns          As Integer              ' 汎用戻り値
    Dim intWord         As Integer              ' PLC読み出しﾜｰﾄﾞﾃﾞｰﾀ
    Dim intBit          As Integer              ' PLCﾜｰﾄﾞﾃﾞｰﾀ比較ﾋﾞｯﾄ
    Dim intBatch        As Integer              ' ﾊﾞｯﾁ番号
    Dim intCas          As Integer              ' ｶｾｯﾄ番号
    Dim intSlot         As Integer              ' ｽﾛｯﾄ番号
    Dim intSlotMax      As Integer              ' 最大ｽﾛｯﾄ番号
    Dim Lp1             As Integer
    Dim intPortMax      As Integer
    Dim intGroupNum     As Integer
    Dim intKindNum      As Integer
    Dim strDummy        As String               ' 捨て文字列
    Dim strFileName     As String               ' ﾌｧｲﾙ名
    Dim pList           As New StringListClass  ' ﾚｰｻﾞｰﾃﾞｰﾀ受け取り用
    Static pWdt         As New TimeScaleClass   ' ｳｫｯﾁﾄﾞｯｸﾞﾀｲﾏｰ


    Call Err.Clear
    On Error GoTo ErrFunc
    
    blnRet = False
    
    Select Case intStepNo
    
        ' PLCからﾚｰｻﾞｰﾌｨｰﾄﾞﾊﾞｯｸ要求検出
        Case 0
            lngPlcAddr = 1510&
            intBit = 0
            intWord = SysMelsecResponseData(enumMelsecDevice.emdDeviceD).RelayData(lngPlcAddr)
            If Not m_clsOpal.BitGet(intWord, intBit) Then
                ' 要求なし
                intStepNo = 0   ' このｽﾃｯﾌﾟから他へ遷移しない
                blnRet = True
            Else
                ' 要求あり(ﾌｨｰﾄﾞﾊﾞｯｸ処理開始)
                
                ' debug_op ﾌｨｰﾄﾞﾊﾞｯｸ対象となるﾊﾞｯﾁに関する各種情報の取得がこれで正しいか要確認
                intCas% = GetStageLDCarrierNumber(E_StageKind.TurnTableLaser)
                intSlot% = GetStageLDSlotNumber(E_StageKind.TurnTableLaser)
                intBatch% = GetStageBatchNumber(E_StageKind.TurnTableLaser)
                
                intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
                For Lp1% = 1 To intPortMax%
                    intKindNum% = g_typSystemParam.typLoadPort(Lp1%).intPortKind%
                    intGroupNum% = g_typSystemParam.typLoadPort(Lp1%).intPortGroup
                    
                    If intKindNum% = CInt(E_PortKind.LoadPort) Then
                        If intGroupNum% = intCas% Then
                            intSlotMax% = g_typSystemParam.typWaferMax.intMaxWafer(Lp1% - 1)
                            Exit For
                        End If
                    End If
                Next Lp1%

                If intBatch < 1 Or MDEF_BAT_MAX < intBatch Or _
                   intSlot < 1 Or intSlotMax < intSlot Then
                    ' 不正なﾊﾞｯﾁ、ｶｾｯﾄ、ｽﾛｯﾄ
                    Call GS_LogEvt("MonitorMainModule.fncSetPLCLaserFeedback:feedback request detection, non-standard batch - cartridge - slot number [" & Trim(CStr(intBatch)) & "-" & Trim(CStr(intCas)) & "-" & Trim(CStr(intSlot)) & "]", True)
                    intBit = 1  ' NAK
                
                Else
                    ' 適正
                    Call GS_LogEvt("MonitorMainModule.fncSetPLCLaserFeedback:feedback request detection, natch - cartridge - slot number [" & Trim(CStr(intBatch)) & "-" & Trim(CStr(intCas)) & "-" & Trim(CStr(intSlot)) & "]")
                    
                    blnAns = fncLaserEthernetDataRead(pList)
                    If blnAns Then
                        ' ﾊﾞｯﾁﾃﾞｰﾀに保存する
                        lngAns& = zfunSetLaserData&(intBatch%, intSlot%, pList)
                        If lngAns& <> 0 Then
                            Call zsubLog("fncSetPLCLaserFeedback", "zfunSetLaserData-NG, Ans:[" & lngAns& & "], BatchNo:[" & intBatch% & "], SlotNo:[" & intSlot% & "]", True)
                        End If
                        
                        blnAns = fncLaserEthernetFileNameRead(strFileName$)
                        If Not blnAns Then
                            ' ﾚｰｻﾞﾌｨｰﾄﾞﾊﾞｯｸ失敗
                            Call GS_LogEvt("MonitorMainModule.fncSetPLCLaserFeedback:LaserFileNameRecieveError", True)
                        End If
                        
                        ' ﾊﾞｯﾁﾃﾞｰﾀに保存する
                        lngAns& = zfunSetLaserName&(intBatch%, intSlot%, strFileName$)
                        If lngAns& <> 0 Then
                            Call zsubLog("fncSetPLCLaserFeedback", "zfunSetLaserName-NG, Ans:[" & lngAns& & "], BatchNo:[" & intBatch% & "], SlotNo:[" & intSlot% & "]", True)
                        End If
                        Call pList.Add&(strFileName$)
                    End If
                    
                    If Not blnAns Then
                        ' ﾚｰｻﾞﾌｨｰﾄﾞﾊﾞｯｸ失敗
                        Call GS_LogEvt("MonitorMainModule.fncSetPLCLaserFeedback: no feedback", True)
                        intBit = 1  ' NAK
                    
                    Else
                        ' ﾚｰｻﾞﾌｨｰﾄﾞﾊﾞｯｸ成功
                        Call GS_LogEvt("MonitorMainModule.fncSetPLCLaserFeedback: feedback complete")
                        ' ﾓﾆﾀ画面にﾚｰｻﾞｰ情報を反映する
                        Call zsubDispLaserInfo(pList)
                        
                        ' debug_op 格納先がこれで正しいか要確認
                        With g_typBatData(intBatch).typWafer(intSlot)
                            .strLaserCurrent = pList.Strings(0)
                            .strLaserSpeed = pList.Strings(1)
                            .strLaserTime = pList.Strings(2)
                            .strLaserFrequency = pList.Strings(3)
                            .strLaserFilename = pList.Strings(4)
                            
                        End With
                        
                        ' ﾚｰｻﾞｰ初期出力値を取得する
                        g_typBatData(intBatch).typWafer(intSlot).strLaserInitialPower$ = g_strLaserInitialPower$
                        
                        intBit = 0  ' ACK
                    End If
                End If
            
                lngPcAddr = 1009&
                With SysMelsecResponseData(enumMelsecDevice.emdDeviceD)
                
                    ' RESET
                    .RelayData(lngPcAddr) = m_clsOpal.BitOff(.RelayData(lngPcAddr), 0)
                    .RelayData(lngPcAddr) = m_clsOpal.BitOff(.RelayData(lngPcAddr), 1)
                    
                    ' Bit ON (ACK/NAK)
                    .RelayData(lngPcAddr) = m_clsOpal.BitOn(.RelayData(lngPcAddr), intBit)
                End With
                
                ' 次はPLC通知ｽﾃｯﾌﾟへ
                intStepNo = 1
                blnRet = True
            End If
            
        ' PLCへ結果を通知
        Case 1
        
            lngPcAddr = 1009&
            lngDataCount = 1&
            strDummy = ""   ' (↓fncPLC_DynamicWriteの第一引数は使われていない)
            intAns = fncPLC_DynamicWrite(strDummy, lngPcAddr, lngDataCount)
            If intAns <> 0 Then
                ' 書き込み不可
                Call GS_LogEvt("MonitorMainModule.fncSetPLCLaserFeedback: feedback results PLC disabled writing reasons:" & Trim(CStr(intAns)), True)
                intStepNo = 11  ' 回復待ち1へ
                blnRet = False
            Else
                Call GS_LogEvt("MonitorMainModule.fncSetPLCLaserFeedback: feedback result PLC writing completed")
                pWdt.Limit = MDEF_INTERFACE_TIMEOUT
                Call pWdt.Reset
                intStepNo = 2   ' 要求OFF待ちへ
                blnRet = True
            End If
                    
        ' ﾚｰｻﾞｰﾌｨｰﾄﾞﾊﾞｯｸ要求OFF待ち
        Case 2
            lngPlcAddr = 1510&
            intBit = 0
            intWord = SysMelsecResponseData(enumMelsecDevice.emdDeviceD).RelayData(lngPlcAddr)
            If m_clsOpal.BitGet(intWord, intBit) Then
                ' ON継続
                If Not pWdt.Status Then
                    ' 時間内
                    intStepNo = 2   ' このｽﾃｯﾌﾟから他へ遷移せず待つ
                    blnRet = True
                Else
                    ' 時間切れ
                    Call GS_LogEvt("MonitorMainModule.fncSetPLCLaserFeedback:feedback request OFF standby WDT exceeded", True)
                    intStepNo = 3   ' ACK/NAK OFF処理へ
                    blnRet = True
                End If
            Else
                ' OFF
                Call GS_LogEvt("MonitorMainModule.fncSetPLCLaserFeedback:feedback request OFF detection")
                intStepNo = 3   ' ACK/NAK OFF処理へ
                blnRet = True
            End If
        
        ' ACK/NAK OFF
        Case 3
            
            lngPcAddr = 1009&
            With SysMelsecResponseData(enumMelsecDevice.emdDeviceD)
                .RelayData(lngPcAddr) = m_clsOpal.BitOff(.RelayData(lngPcAddr), 0)
                .RelayData(lngPcAddr) = m_clsOpal.BitOff(.RelayData(lngPcAddr), 1)
            End With
                
            lngDataCount = 1&
            strDummy = ""   ' (↓fncPLC_DynamicWriteの第一引数は使われていない)
            intAns = fncPLC_DynamicWrite(strDummy, lngPcAddr, lngDataCount)
            If intAns <> 0 Then
                ' 書き込み不可
                Call GS_LogEvt("MonitorMainModule.fncSetPLCLaserFeedback: feedback result OFF The reason why the PLC prohibits writing::" & Trim(CStr(intAns)), True)
                intStepNo = 12  ' 回復待ち2へ
                blnRet = False
            Else
                Call GS_LogEvt("MonitorMainModule.fncSetPLCLaserFeedback: feedback result OFF PLC write completion ")
                intStepNo = 0   ' 待機へ
                blnRet = True
            End If
                
        ' ACK/NAK 書き込み不可 回復待ち (ﾊﾟﾀｰﾝ 1)
        Case 11
        
            lngPcAddr = 1009&
            lngDataCount = 1&
            strDummy = ""   ' (↓fncPLC_DynamicWriteの第一引数は使われていない)
            intAns = fncPLC_DynamicWrite(strDummy, lngPcAddr, lngDataCount)
            If intAns <> 0 Then
                ' 書き込み不可継続中
                intStepNo = 11  ' このまま回復待ち1へ
                blnRet = False
            Else
                Call GS_LogEvt("MonitorMainModule.fncSetPLCLaserFeedback:feedback result PLC write completion (recovery)")
                pWdt.Limit = MDEF_INTERFACE_TIMEOUT
                Call pWdt.Reset
                intStepNo = 2   ' 要求OFF待ちへ
                blnRet = True
            End If
                
        ' ACK/NAK OFF 書き込み不可 回復待ち (ﾊﾟﾀｰﾝ 2)
        Case 12
        
            lngPcAddr = 1009&
            lngDataCount = 1&
            strDummy = ""   ' (↓fncPLC_DynamicWriteの第一引数は使われていない)
            intAns = fncPLC_DynamicWrite(strDummy, lngPcAddr, lngDataCount)
            If intAns <> 0 Then
                ' 書き込み不可継続中
                intStepNo = 12  ' このまま回復待ち2へ
                blnRet = False
            Else
                Call GS_LogEvt("MonitorMainModule.fncSetPLCLaserFeedback: feedback result OFF PLC write completion (recovery)")
                intStepNo = 0   ' 待機へ
                blnRet = True
            End If
                
        ' 例外回復処理
        Case 99
        
            lngPcAddr = 1009&
            With SysMelsecResponseData(enumMelsecDevice.emdDeviceD)
                .RelayData(lngPcAddr) = m_clsOpal.BitOff(.RelayData(lngPcAddr), 0)
                .RelayData(lngPcAddr) = m_clsOpal.BitOff(.RelayData(lngPcAddr), 1)
            End With
            
            lngDataCount = 1&
            strDummy = ""   ' (↓fncPLC_DynamicWriteの第一引数は使われていない)
            intAns = fncPLC_DynamicWrite(strDummy, lngPcAddr, lngDataCount)
            If intAns <> 0 Then
                ' 書き込み不可継続中
                intStepNo = 99  ' このまま例外回復へ
                blnRet = False
            Else
                Call GS_LogEvt("MonitorMainModule.fncSetPLCLaserFeedback: feedback result exception recovery")
                intStepNo = 0   ' 待機へ
                blnRet = True
            End If
        
        ' 未知のｽﾃｯﾌﾟ
        Case Else
                
            Call GS_LogEvt("MonitorMainModule.fncSetPLCLaserFeedback: detect unknown processing step (to wait state)", True)
            intStepNo = 0   ' 待機へ
            blnRet = True
        
        
    End Select

ExitFunc:
    On Error GoTo 0
    fncSetPLCLaserFeedback = blnRet
Exit Function

ErrFunc:
    intStepNo = 99  ' 例外回復をｾｯﾄ
    blnRet = False
    Call GS_LogError("MonitorMainModule.fncSetPLCLaserFeedback: exception", Err.Number, Err.Source, Err.Description)
GoTo ExitFunc

End Function

'add. 2013/10/28 K.Kimura ﾚｰｻﾞ出力測定要求追加 --->
' ﾚｰｻﾞ出力測定要求処理
Public Function fncSetLeaserPowerCheck(ByRef intSNo As Integer) As Boolean

    Dim blnRet              As Boolean
    Dim lngPlcAddr          As Long
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim Iret                As Integer
    Dim intBit              As Integer
    Dim intWord             As Integer
    Dim strMeasure          As String
    Dim strData()           As String
    Dim strCmd              As String   ' ﾚｰｻﾞ用コマンド
    Dim strRcvData          As String   ' ﾚｰｻﾞ受信データ
    Dim strPower            As String   ' 計測値送信用
    Dim strLog              As String
    Static lngTime          As Long     ' タイムアウト用

    Select Case intSNo%
    Case 0
        lngPC_Addr& = 1009&
        lngReadCount& = 1
        ' ﾚｰｻﾞﾊﾟﾜｰ計測要求(OFF)
        intBit% = &H100 Or &H200
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
        End With
        Iret% = fncPLC_DynamicWrite("", lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetLeaserPowerCheck = False
            Exit Function
        End If
        intSNo% = intSNo% + 1
    Case 1
        ' ﾚｰｻﾞﾊﾟﾜｰ計測要求(ON)
        lngPlcAddr& = 1510&
        intBit% = &H4
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        
        
''' martin 20170613
        
        If (intWord% And intBit%) <> 0 Then
            ' 返信文初期化
            Call m_clsLaserEthernet.subLaserRecvClear
            ' MESUREコマンド作成
            strMeasure$ = "MEASURE"
            strCmd$ = m_clsLaserEthernet.fncPwcheckCommandMake(strMeasure$)
            ' Laser Ethernet通信 送受信
            blnRet = m_clsLaserEthernet.fncLaserSend(strCmd$)
'            Call WriteTxt2(Format(Now(), "yyyy-mm-dd-hh:nn:ss  ") & strCmd$) 'billy test
            lngTime& = GetNowTimer&()   ' ﾚｰｻﾞﾀｲﾑｱｳﾄ
            intSNo% = intSNo% + 1
        End If
        
'''
'''            lngTime& = GetNowTimer&()   ' ﾚｰｻﾞﾀｲﾑｱｳﾄ
'''            intSNo% = intSNo% + 1
'''
        
        
        
        
        
        
        
    Case 2
        ' ﾚｰｻﾞﾊﾟﾜｰ受信確認
        strRcvData$ = vbNullString
        blnRet = m_clsLaserEthernet.fncLaserRecv2(lngTime&, strRcvData$)     '''' laser return value (strRcvData$)
'        Call WriteTxt2(Format(Now(), "yyyy-mm-dd-hh:nn:ss  ") & strRcvData$) 'billy test
        'PWCHECK
        If InStr(strRcvData$, "PWCHECK;OK;AUTO_OFF") > 0 Then
            Dim tmp1() As String
            Dim tmp2() As String
            tmp1 = Split(strRcvData$, ";")
            If tmp1(4) <> "" Then
                tmp2 = Split(tmp1(4), Chr(10))
                tmp2 = Split(tmp1(4), Chr(13))
                If tmp2(0) <> "" Then
'                    Call WriteTxt2(Format(Now(), "yyyy-mm-dd hh:nn:ss") & "  " & tmp2(0) & "  " & tmp1(3))
                    g_LaserOffset = Val(tmp2(0)) 'billy test
                    g_LaserOffset2 = Val(tmp1(3)) 'billy test
                    
'                    frmmonitromain.Text1 = g_LaserOffset
'                    lblLaserOffset(11) = tmp1(3)
                End If
            End If
        End If
        If blnRet = False Then
            ' ﾚｰｻﾞﾊﾟﾜｰ計測異常
            lngPC_Addr& = 1009&
            lngReadCount& = 1
            intBit% = &H100
            With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
            End With
            fncSetLeaserPowerCheck = True
            intSNo% = intSNo% + 1
            Exit Function
        Else
            If strRcvData$ <> vbNullString And InStr(strRcvData$, "NK") = 0 Then
                ' 測定データの書込み
                strData$ = Split(strRcvData$, ";")
'rep. 2014/07/09 K.Kimura レーザーパワー値読み替え処理を変更 --->
                ' "," を "." に読み替える
'                strData$(3) = Left(Replace(strData$(3), ".", "") & "00", 4)
                strData$(3) = Left(Replace(strData$(3), ",", ".") & "00", 5)
'<--- rep. 2014/07/09 K.Kimura レーザーパワー値読み替え処理を変更
                
'rep. 2015/03/05 K.Kimura 数値チェックを追加 --->
'                If strData$(0) <> "PWCHECK" Or strData$(1) = "ERROR" Then
                If strData$(0) <> "PWCHECK" Or strData$(1) = "ERROR" Or IsNumeric(strData$(3)) = False Then
'<--- rep. 2015/03/05 K.Kimura 数値チェックを追加
                    ' ﾚｰｻﾞﾊﾟﾜｰ計測異常
                    lngPC_Addr& = 1009&
                    lngReadCount& = 1
                    intBit% = &H100                             '''' Laser Powerｲｧｱ` ｧｹｦｨ  (ｦｳｲｧｱ`)
                    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                        ' Bit ON
                        .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
                    End With
                    fncSetLeaserPowerCheck = True
                    intSNo% = intSNo% + 1
                    Exit Function
                End If
                
                
                
                
                ' 画面表示(小数点追加)
                frmMonitorMain.lblInitialPower.Caption = Left(strData$(3), 2) & "." & Right(strData$(3), 2)             ''' laser powerful value
                g_strLaserInitialPower$ = Left(strData$(3), 2) & "." & Right(strData$(3), 2)
                
                lngPlcAddr& = 1047&
                lngReadCount& = 1&
'rep. 2014/07/11 K.Kimura レーザーパワー値を修正 --->
'                SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&) = CInt(strData$(3))
                strPower = Replace(strData$(3), ".", "")
                SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&) = CInt(strPower)
'<--- rep. 2014/07/11 K.Kimura レーザーパワー値を修正
                Iret% = fncPLC_DynamicWrite("", lngPlcAddr&, lngReadCount&)
                If Iret% <> 0 Then
                    fncSetLeaserPowerCheck = False
                    Exit Function
                End If
                
                ' ﾚｰｻﾞﾊﾟﾜｰ計測完了
                lngPC_Addr& = 1009&
                lngReadCount& = 1
                intBit% = &H200                                                     ''' Laser Power･ｿｱ`ｧｹｦｨ (ｵLｲｧｱ`)
                With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                    ' Bit ON
                    .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
                End With
                intSNo% = intSNo% + 1
            End If
        End If
    Case 3
        ' ﾚｰｻﾞ測定完了書込み処理
        lngPC_Addr& = 1009&
        lngReadCount& = 1
        Iret% = fncPLC_DynamicWrite("", lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetLeaserPowerCheck = False
            Exit Function
        End If
        lngTime& = GetTickCount&() And &H7FFFFFFF
        intSNo% = intSNo% + 1
    Case 4
        ' ﾚｰｻﾞﾊﾟﾜｰ計測要求(OFF待ち)
        lngPlcAddr& = 1509&
        intBit% = &H4
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        If (intWord% And intBit%) <> 0 Then
            If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= MDEF_INTERFACE_TIMEOUT& Then
                ' TimeOut
            Else
                fncSetLeaserPowerCheck = True
                Exit Function
            End If
        End If
        lngPC_Addr& = 1009&
        lngReadCount& = 1
        ' ﾚｰｻﾞﾊﾟﾜｰ計測要求(OFF)
        intBit% = &H100 Or &H200
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
        End With
        Iret% = fncPLC_DynamicWrite("", lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetLeaserPowerCheck = False
            Exit Function
        End If
        intSNo% = intSNo% + 1
        Call fncWriteOpLog%("Laser Power Check", "", _
                            "Result: " & frmMonitorMain.lblInitialPower.Caption & " [W]", _
                            "Result: " & frmMonitorMain.lblInitialPower.Caption & " [W]", _
                            "0", GetCurrentLoginUserName$, intNowBilingalFlag%)
    Case Else
        intSNo% = 1
    End Select
    fncSetLeaserPowerCheck = True

End Function
'<--- add. 2013/10/28 K.Kimura ﾚｰｻﾞ出力測定要求追加

' 搬送供給ﾛﾎﾞｯﾄ ﾚｼﾋﾟﾃﾞｰﾀｾｯﾄ要求処理
Public Function fncSetPLCRobtRecipeDat(ByRef intSNo As Integer) As Boolean

    Dim Iret                As Integer
    Dim intLp1              As Integer
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim intBatNo            As Integer
    Dim intSlot             As Integer
    Dim intRcpNum           As Integer
    Dim intCasNum           As Integer
    Dim lngPlcAddr          As Long
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim strComMsg           As String

    Static lngTime          As Long

    strComMsg$ = "fncSetPLCRobtRecipeDat"
    Select Case intSNo%
    Case 0
        ' 搬送供給ﾛﾎﾞｯﾄ ﾚｼﾋﾟﾃﾞｰﾀｾｯﾄ要求(ON)
        lngPlcAddr& = 1503&
        intBit% = &H200
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        If (intWord% And intBit%) <> 0 Then
            ' 在荷情報 搬送供給ﾛﾎﾞｯﾄ
            ' ｶｾｯﾄ連番
            intBatNo% = GetStageBatchNumber(E_StageKind.TransferRobot)
            If (0 < intBatNo%) And (intBatNo% <= MDEF_BAT_MAX%) Then
                ' Loadｶｾｯﾄ/ｽﾛｯﾄNo.
                intSlot% = GetStageLDSlotNumber(E_StageKind.TransferRobot)
                If intSlot% <> 0 Then
                    ' レシピNo
                    intRcpNum% = g_typBatData(intBatNo%).typWafer(intSlot%).intRecipeNo%
                    intCasNum% = 1
                    ' PLCエリアにレシピデータセット
                    Call SetRecipeData(intRcpNum%, intCasNum%)
                    
                    'steven [test]
                    frmMonitorMain.lblMonitor(0).Caption = "SlotNo= " & intSlot & " ,BatNo= " & intBatNo
                    frmMonitorMain.lblMonitor(1).Caption = "RcpNum= " & intRcpNum
                    'steven [test]

                    lngPC_Addr& = 4000&
                    lngReadCount& = 250&
                    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
                    If Iret% <> 0 Then
                        fncSetPLCRobtRecipeDat = True
                        Exit Function
                    End If
                    ' 搬送供給ﾛﾎﾞｯﾄ ﾚｼﾋﾟﾃﾞｰﾀｾｯﾄ完了(ON)
                    intBit% = &H40
                Else
                    ' 搬送供給ﾛﾎﾞｯﾄ ﾚｼﾋﾟﾃﾞｰﾀｾｯﾄ異常(ON)
                    intBit% = &H80
                End If
            Else
                ' 搬送供給ﾛﾎﾞｯﾄ ﾚｼﾋﾟﾃﾞｰﾀｾｯﾄ異常(ON)
                intBit% = &H80
            End If
            lngPC_Addr& = 1009&
            lngReadCount& = 1
            With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                ' Bit ON
                .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
            End With
            intSNo% = intSNo% + 1
        End If
    Case 1
        lngPC_Addr& = 1009&
        lngReadCount& = 1
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetPLCRobtRecipeDat = False
            Exit Function
        End If
        lngTime& = GetTickCount&() And &H7FFFFFFF
        intSNo% = intSNo% + 1
    Case 2
        ' 搬送供給ﾛﾎﾞｯﾄ ﾚｼﾋﾟﾃﾞｰﾀｾｯﾄ要求(OFF待ち)
        lngPlcAddr& = 1503&
        intBit% = &H200
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        If (intWord% And intBit%) <> 0 Then
            If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= MDEF_INTERFACE_TIMEOUT& Then
                ' TimeOut
            Else
                fncSetPLCRobtRecipeDat = True
                Exit Function
            End If
        End If
        lngPC_Addr& = 1009&
        lngReadCount& = 1
        ' 搬送供給ﾛﾎﾞｯﾄ ﾚｼﾋﾟﾃﾞｰﾀｾｯﾄ完了/搬送供給ﾛﾎﾞｯﾄ ﾚｼﾋﾟﾃﾞｰﾀｾｯﾄ異常(OFF)
        intBit% = &H40 Or &H80
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetPLCRobtRecipeDat = False
            Exit Function
        End If
        intSNo% = intSNo% + 1
    Case Else
        intSNo% = 0
    End Select
    fncSetPLCRobtRecipeDat = True
End Function
'----------------------------------------------------------------------------

' Del. 2015/11/19 by Y.Tanabe ***>
'' IR Lamp読取要求処理
'Public Function fncGetPLCIRLampDat(ByRef intSNo As Integer) As Boolean
'
'    Dim Iret                As Integer
'    Dim intWord             As Integer
'    Dim intBit              As Integer
'    Dim intBatNo            As Integer
'    Dim intSlot             As Integer
'    Dim lngLp1              As Long
'    Dim lngPlcAddr          As Long
'    Dim lngPC_Addr          As Long
'    Dim lngReadCount        As Long
'    Dim strComMsg           As String
'
'    Static lngTime          As Long
'
'    strComMsg$ = "IRLampReadReq"
'
'    Select Case intSNo%
'    Case 0
'        ' ﾋﾟｰﾙ処理完了(ON)
'        lngPlcAddr& = 1510&
'        intBit% = &H20
'        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
'        If (intWord% And intBit%) <> 0 Then
'            ' 在荷情報 ﾋﾟｰﾙSt
'            intBatNo% = GetStageBatchNumber(E_StageKind.TurnTablePeel)
'            If (0 < intBatNo%) And (intBatNo% <= MDEF_BAT_MAX%) Then
'                ' Loadｶｾｯﾄ/ｽﾛｯﾄNo.
'                intSlot% = fncGetMelsecData_WordBCD(lngPlcAddr& + 1)
'                If (intSlot% Mod 100) <> 0 Then
'                    ' 在荷情報 ﾋﾟｰﾙSt
'                    lngPlcAddr& = 1760&
'                    ' IRﾗﾝﾌﾟｳｴﾊ中間温度
'                    g_intIRLampWaferMidTemp% = fncGetMelsecData_WordBCD(lngPlcAddr& + 0)
'                    ' IRﾗﾝﾌﾟ初期温度
'                    g_intIRLampInitialTemp% = fncGetMelsecData_WordBCD(lngPlcAddr& + 1)
'                    ' IRﾗﾝﾌﾟ現在温度
'                    g_intIRLampTemp% = fncGetMelsecData_WordBCD(lngPlcAddr& + 2)
'
'                    ' IRﾗﾝﾌﾟｳｴﾊ中間温度
'                    g_typBatData(intBatNo%).typWafer(intSlot% Mod 100).intIRLampWaferMidTemp% = g_intIRLampWaferMidTemp%
'                    ' IRﾗﾝﾌﾟ初期温度
'                    g_typBatData(intBatNo%).typWafer(intSlot% Mod 100).intIRLampInitialTemp% = g_intIRLampInitialTemp%
'                    Call subBatDataWrite(DEFP_BAT_DATA$, intBatNo%)
'                End If
'            End If
'
'            ' ﾋﾟｰﾙ処理後温度ﾃﾞｰﾀ読み取り完了(ON)
'            lngPC_Addr& = 1009&
'            lngReadCount& = 1
'            intBit% = &H20
'            With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
'                ' Bit ON
'                .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
'            End With
'            Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
'            If Iret% <> 0 Then
'                fncGetPLCIRLampDat = False
'                Exit Function
'            End If
'            lngTime& = GetTickCount&() And &H7FFFFFFF
'            intSNo% = intSNo% + 1
'        End If
'
'    Case 1
'        ' ﾋﾟｰﾙ処理完了(OFF待ち)
'        lngPlcAddr& = 1510&
'        intBit% = &H20
'        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
'        If (intWord% And intBit%) <> 0 Then
'            If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= MDEF_INTERFACE_TIMEOUT& Then
'                ' TimeOut
'            Else
'                fncGetPLCIRLampDat = True
'                Exit Function
'            End If
'        End If
'        ' ﾋﾟｰﾙ処理後温度ﾃﾞｰﾀ読み取り完了(OFF)
'        lngPC_Addr& = 1009&
'        lngReadCount& = 1
'        intBit% = &H20
'        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
'            ' Bit OFF
'            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
'        End With
'        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
'        If Iret% <> 0 Then
'            fncGetPLCIRLampDat = False
'            Exit Function
'        End If
'        intSNo% = intSNo% + 1
'
'    Case Else
'        intSNo% = 0
'
'    End Select
'
'    fncGetPLCIRLampDat = True
'
'End Function
''----------------------------------------------------------------------------
' <***

' Del. 2015/11/19 by Y.Tanabe ***>
'' 圧力読取要求処理
'Public Function fncGetPLCPressureDat(ByRef intSNo As Integer) As Boolean
'
'    Dim Iret                As Integer
'    Dim intWord             As Integer
'    Dim intBit              As Integer
'    Dim intBatNo            As Integer
'    Dim intSlot             As Integer
'    Dim lngLp1              As Long
'    Dim lngPlcAddr          As Long
'    Dim lngPC_Addr          As Long
'    Dim lngReadCount        As Long
'    Dim strComMsg           As String
'
'    Static lngTime          As Long
'
'    strComMsg$ = "PressureReadReq"
'
'    Select Case intSNo%
'    Case 0
'        ' ﾋﾟｰﾙ処理完了(圧力)(ON)
'        lngPlcAddr& = 1510&
'        intBit% = &H10
'        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
'        If (intWord% And intBit%) <> 0 Then
'            ' 在荷情報 ﾋﾟｰﾙSt
'            intBatNo% = GetStageBatchNumber(E_StageKind.TurnTablePeel)
'            If (0 < intBatNo%) And (intBatNo% <= MDEF_BAT_MAX%) Then
'                ' Loadｶｾｯﾄ/ｽﾛｯﾄNo.
'                intSlot% = GetStageLDSlotNumber(E_StageKind.TurnTablePeel)
'                If intSlot% <> 0 Then
'                    ' 在荷情報 ﾋﾟｰﾙSt
'                    lngPlcAddr& = 1765&
'                    ' ﾋﾟｰﾙ処理中ｳｴﾊ吸着圧最小値
'                    g_intPressureMin% = fncGetMelsecData_Word(lngPlcAddr& + 0)
'                    ' ﾋﾟｰﾙ処理中ｳｴﾊ吸着圧最大値
'                    g_intPressureMax% = fncGetMelsecData_Word(lngPlcAddr& + 1)
'
'                    ' ﾋﾟｰﾙ処理中ｳｴﾊ吸着圧最小値
'                    g_typBatData(intBatNo%).typWafer(intSlot%).intPressureMin% = g_intPressureMin%
'                    ' ﾋﾟｰﾙ処理中ｳｴﾊ吸着圧最大値
'                    g_typBatData(intBatNo%).typWafer(intSlot%).intPressureMax% = g_intPressureMax%
'                    Call subBatDataWrite(DEFP_BAT_DATA$, intBatNo%)
'                End If
'            End If
'
'            ' ﾋﾟｰﾙ処理後圧力ﾃﾞｰﾀ読み取り完了(ON)
'            lngPC_Addr& = 1009&
'            lngReadCount& = 1
'            intBit% = &H10
'            With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
'                ' Bit ON
'                .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
'            End With
'            Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
'            If Iret% <> 0 Then
'                fncGetPLCPressureDat = False
'                Exit Function
'            End If
'            lngTime& = GetTickCount&() And &H7FFFFFFF
'            intSNo% = intSNo% + 1
'        End If
'
'    Case 1
'        ' ﾋﾟｰﾙ処理完了(圧力)(OFF待ち)
'        lngPlcAddr& = 1510&
'        intBit% = &H10
'        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
'        If (intWord% And intBit%) <> 0 Then
'            If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= MDEF_INTERFACE_TIMEOUT& Then
'                ' TimeOut
'            Else
'                fncGetPLCPressureDat = True
'                Exit Function
'            End If
'        End If
'        ' ﾋﾟｰﾙ処理後圧力ﾃﾞｰﾀ読み取り完了(OFF)
'        lngPC_Addr& = 1009&
'        lngReadCount& = 1
'        intBit% = &H10
'        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
'            ' Bit OFF
'            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
'        End With
'        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
'        If Iret% <> 0 Then
'            fncGetPLCPressureDat = False
'            Exit Function
'        End If
'        intSNo% = intSNo% + 1
'
'    Case Else
'        intSNo% = 0
'
'    End Select
'
'    fncGetPLCPressureDat = True
'
'End Function
''----------------------------------------------------------------------------
' <***

' Rep. 2015/11/19 by Y.Tanabe ***>
'' TAIKO読取要求処理
'Public Function fncGetPLCThicknessDat(ByRef intSNo As Integer) As Boolean
'
'    Dim Iret            As Integer
'    Dim intWord         As Integer
'    Dim intBit          As Integer
'    Dim intBatNo        As Integer
'    Dim intSlot         As Integer
'    Dim intLen          As Integer
'    Dim intThickCnt     As Integer
'    Dim lngLp1          As Long
'    Dim lngPlcAddr      As Long
'    Dim lngPC_Addr      As Long
'    Dim lngReadCount    As Long
'    Dim lngReadDat      As Long
'    Dim strComMsg       As String
'    Dim strReadDat      As String
'    Dim strThickness    As String
'    Static lngTime      As Long
'
'    strComMsg$ = "ThicknessReadReq"
'    Select Case intSNo%
'    Case 0
'        ' TAIKO厚み測定値読取要求(ON)
'        lngPlcAddr& = 1510&
'        intBit% = &H40
'        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
'        If (intWord% And intBit%) <> 0 Then
'            ' 在荷情報(アライメントステージ)
'            intBatNo% = GetStageBatchNumber(E_StageKind.Alignment)
'            If (0 < intBatNo%) And (intBatNo% <= MDEF_BAT_MAX%) Then
'                ' Loadｶｾｯﾄ/ｽﾛｯﾄNo.
'                intSlot% = GetStageLDSlotNumber(E_StageKind.Alignment)
'                If 0 < intSlot% And intSlot% <= 25 Then
'                    ' TAIKO厚み測定値
'                    lngPlcAddr& = 1950&
'                    lngReadCount = eThickness.eThicknessEnd - 1
'                    intThickCnt = 0
'                    For lngLp1 = 0 To lngReadCount
'                        ' 測定値
'                        lngReadDat = fncGetMelsecData_DWord(lngPlcAddr& + lngLp1 * 2)
'                        strThickness = CStr(lngReadDat)
'                        g_typBatData(intBatNo%).typWafer(intSlot%).strThickness(lngLp1) = strThickness
'                        If lngLp1 = eThickness.eInnerAve Then
'                            frmMonitorMain.lblThicknessInnerData.Caption = strThickness
'                        ElseIf lngLp1 = eThickness.eOuterAve Then
'                            frmMonitorMain.lblThicknessOuterData.Caption = strThickness
'                        ElseIf lngLp1 = eThickness.eCorrection Then
'                            frmMonitorMain.lblThicknessGapData.Caption = strThickness
'                        End If
'                    Next lngLp1
'                    Call subBatDataWrite(DEFP_BAT_DATA$, intBatNo%)
'                End If
'            End If
'            ' TAIKO厚み測定値読取完了(ON)
'            lngPC_Addr& = 1009&
'            lngReadCount& = 1
'            intBit% = &H4
'            With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
'                ' Bit ON
'                .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
'            End With
'            Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
'            If Iret% <> 0 Then
'                fncGetPLCThicknessDat = False
'                Exit Function
'            End If
'            lngTime& = GetTickCount&() And &H7FFFFFFF
'            intSNo% = intSNo% + 1
'        End If
'    Case 1
'        ' TAIKO厚み測定値読取要求(OFF待ち)
'        lngPlcAddr& = 1510&
'        intBit% = &H40
'        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
'        If (intWord% And intBit%) <> 0 Then
'            If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= MDEF_INTERFACE_TIMEOUT& Then
'                ' TimeOut
'            Else
'                fncGetPLCThicknessDat = True
'                Exit Function
'            End If
'        End If
'        ' TAIKO厚み測定値読取完了(OFF)
'        lngPC_Addr& = 1009&
'        lngReadCount& = 1
'        intBit% = &H4
'        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
'            ' Bit OFF
'            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
'        End With
'        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
'        If Iret% <> 0 Then
'            fncGetPLCThicknessDat = False
'            Exit Function
'        End If
'        intSNo% = intSNo% + 1
'    Case Else
'        intSNo% = 0
'    End Select
'    fncGetPLCThicknessDat = True
'
'End Function
''----------------------------------------------------------------------------
' <***

Private Sub zsubDispLaserInfo(ByRef pList As StringListClass)
    
    Dim intCount    As Integer
    Dim intPos      As Integer
    Dim lngRet      As Long
    Dim strData     As String
    Dim pLine       As New StringListClass
    
    lngRet& = -1

    If pList Is Nothing Then
        lngRet& = -2
        GoTo ExitSub
    End If
    
    If pList.Count& <> 5 Then
        lngRet& = -3
        GoTo ExitSub
    End If
    
    frmMonitorMain.lblCurrent.Caption$ = pList.Strings$(0)
    frmMonitorMain.lblSpeed.Caption$ = pList.Strings$(1)
    frmMonitorMain.lbelExecTime.Caption$ = pList.Strings$(2)
    frmMonitorMain.lblFrequency.Caption$ = pList.Strings$(3)
    pLine.Delimiter$ = "\"
    pLine.CommaText$ = pList.Strings$(4)             ' パス付
    intCount% = pLine.Count&
    If intCount% < 1 Then
        ' "\"無し
        intPos% = 0
    Else
        ' "\"有り
        intPos% = intCount% - 1
    End If
    strData$ = pLine.Strings$(intPos%)               ' 拡張子付
    If 6 < Len(strData$) Then
        strData$ = Left(strData$, Len(strData$) - 6) ' 拡張子無(右4文字(+CrLf)を除外する)
    End If
    
    frmMonitorMain.lblFilename.Caption$ = strData$
    pList.Strings$(4) = strData$                     ' 元ﾃﾞｰﾀの置き換え
    
    lngRet& = 0
    
ExitSub:
    If lngRet& <> 0 Then
        Call zsubLog("zsubDispLaserInfo", "Ret:[" & lngRet& & "]", True)
    End If
End Sub

' ﾚｰｻﾞﾌｧｲﾙｾｯﾄ要求処理
Public Function fncSetPLCLeazerFileDat(ByRef intSNo As Integer) As Boolean

    Dim Iret                As Integer
    Dim intLp1              As Integer
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim intBatNo            As Integer
    Dim intSlot             As Integer
    Dim lngPlcAddr          As Long
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim strComMsg           As String
    
    Static lngTime          As Long

    strComMsg$ = "LeazerFileDataWrite"
    
    Select Case intSNo%
    Case 0
        ' ﾚｰｻﾞﾌｧｲﾙｾｯﾄ要求(ON)
        'Laser file set request (ON)
        
        lngPlcAddr& = 1502&
        intBit% = &H4
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        
        If (intWord% And intBit%) <> 0 Then
            ' ﾚｰｻﾞﾚｼﾋﾟ検索用ｶｾｯﾄ連番
            'Cassette serial number for laser recipe search
            
            lngPlcAddr& = 1750&
            intBatNo% = fncGetMelsecData_WordBCD(lngPlcAddr&)

            lngPC_Addr& = 1002&
            lngReadCount& = 1
            If (0 < intBatNo%) And (intBatNo% <= MDEF_BAT_MAX%) Then
                
                ' ﾚｰｻﾞﾚｼﾋﾟ検索用ｽﾛｯﾄNo
                'Laser Recipe Search Slot No
                
                lngPlcAddr& = 1751&
                intWord% = fncGetMelsecData_WordBCD(lngPlcAddr&)
                intSlot% = intWord Mod 100
                
                If (1 <= intSlot%) And (intSlot% <= 25) Then
                    If g_typBatData(intBatNo%).typWafer(intSlot%).intRecipeNo > 0 Then
                        If fncLaserEthernetDataSend(intBatNo%, intSlot%) = True Then
                            ' ﾚｰｻﾞﾌｧｲﾙｾｯﾄ正常完了(ON)
                            'Laser file set successful completion (ON)
                            intBit% = &H4
                        Else
                            ' ﾚｰｻﾞﾌｧｲﾙｾｯﾄ異常完了(ON)
                            'Laser file set abnormal completion (ON)
                            intBit% = &H8
                        End If
                    Else
                        ' ﾚｰｻﾞﾌｧｲﾙｾｯﾄ異常完了(ON)
                        intBit% = &H8
                    End If
                Else
                    ' ﾚｰｻﾞﾌｧｲﾙｾｯﾄ異常完了(ON)
                    intBit% = &H8
                End If
                
            ' 手動1サイクル
            ElseIf intBatNo% = 0 Then
                If fncLaserEthernetDataSend(intBatNo%, intSlot%) = True Then
                    ' ﾚｰｻﾞﾌｧｲﾙｾｯﾄ正常完了(ON)
                    intBit% = &H4
                Else
                    ' ﾚｰｻﾞﾌｧｲﾙｾｯﾄ異常完了(ON)
                    intBit% = &H8
                End If
            
            Else
                ' ﾚｰｻﾞﾌｧｲﾙｾｯﾄ異常完了(ON)
                intBit% = &H8
            End If
            
            With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                ' Bit ON
                .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
            End With
            intSNo% = intSNo% + 1
        End If
    
    Case 1
        lngPC_Addr& = 1002&
        lngReadCount& = 1
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetPLCLeazerFileDat = False
            Exit Function
        End If
        lngTime& = GetTickCount&() And &H7FFFFFFF
        intSNo% = intSNo% + 1
    
    Case 2
        ' ﾚｰｻﾞﾌｧｲﾙｾｯﾄ要求(OFF待ち)
        lngPlcAddr& = 1502&
        intBit% = &H4
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        If (intWord% And intBit%) <> 0 Then
            If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= MDEF_INTERFACE_TIMEOUT& Then
                ' TimeOut
            Else
                fncSetPLCLeazerFileDat = True
                Exit Function
            End If
        End If
        lngPC_Addr& = 1002&
        lngReadCount& = 1
        ' ﾚｰｻﾞﾌｧｲﾙｾｯﾄ正常完了/ﾚｰｻﾞﾌｧｲﾙｾｯﾄ異常完了(OFF)
        
        
        
        
        intBit% = &H4 Or &H8
        
        
      
        
        
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetPLCLeazerFileDat = False
            Exit Function
        End If
        intSNo% = intSNo% + 1
    
    Case Else
        intSNo% = 0
    
    End Select
    
    fncSetPLCLeazerFileDat = True

End Function
'----------------------------------------------------------------------------

' ﾃｨｰﾁﾝｸﾞﾃﾞｰﾀ読取要求処理
Public Function fncSetPLCTeachingDat(ByRef intSNo As Integer) As Boolean

    Dim intAxisNo           As Integer
    Dim intFileNo           As Integer
    Dim Iret                As Integer
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim lngLp1              As Long
    Dim lngPlcAddr          As Long
    Dim lngPlcAddr2         As Long
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim lngAddr1            As Long
    Dim lngCount1           As Long
    Dim lngAddrPLC1         As Long
    Dim lngAddr2            As Long
    Dim lngCount2           As Long
    Dim lngAddrPLC2         As Long
    Dim lngAddr3            As Long
    Dim lngCount3           As Long
    Dim lngAddrPLC3         As Long
    Dim strComMsg           As String
    
    Static lngTime          As Long

    strComMsg$ = "TeachingWriteReq"
    
    Select Case intSNo%

        Case 0

            ' データ?き?み?可取得
            If fncGetDataEntOK() = False Then
                fncSetPLCTeachingDat = True
                Exit Function
            End If

            ' ﾃｨｰﾁﾝｸﾞﾃﾞｰ???v?(ON)
            lngPlcAddr& = 1502&
            intBit% = &H100     ''bit 8
            intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)

            If (intWord% And intBit%) <> 0 Then
                ' ﾃｨｰﾁﾝｸﾞﾃﾞｰﾀｱｯﾌﾟﾛｰﾄﾞﾃﾞｰ?
                lngPlcAddr& = 1800&
                lngReadCount& = 130&
                Iret% = fncPLC_DynamicRead(strComMsg$, lngPlcAddr&, lngReadCount&)

                If Iret% <> 0 Then
                    fncSetPLCTeachingDat = False
                    Exit Function
                End If

                Iret% = 0
                ' 軸番?
                lngPlcAddr2& = 1928&
                intAxisNo% = fncGetMelsecData_Word(lngPlcAddr2&)
            
                Select Case intAxisNo%

                        ' Rep. 2015/10/01 by Y.Tanabe ***> Dresden 4Port対?
                    Case 5
                        ' 5軸 (ガ?ス?離上下)
                        lngPC_Addr& = MDEF_TEACHING_ADR& + 0
                        lngReadCount& = 100&
                        lngAddr1& = lngPC_Addr&
                        lngCount1& = 20& * 2
                        lngAddr2& = lngPC_Addr& + 50
                        lngCount2& = 20& * 2
                        lngAddr3& = lngPC_Addr& + 90
                        lngCount3& = 4& * 2
                        intFileNo% = 0
            
                    Case 6
                        ' 6軸 (ガ?ス?離旋回)
                        lngPC_Addr& = MDEF_TEACHING_ADR& + 100
                        lngReadCount& = 100&
                        lngAddr1& = lngPC_Addr&
                        lngCount1& = 20& * 2
                        lngAddr2& = lngPC_Addr& + 50
                        lngCount2& = 20& * 2
                        lngAddr3& = lngPC_Addr& + 90
                        lngCount3& = 4& * 2
                        intFileNo% = 1
                        
                    Case 8
                        ' 8軸 TT旋回
                        lngPC_Addr& = MDEF_TEACHING_ADR& + 200
                        lngReadCount& = 100&
                        lngAddr1& = lngPC_Addr&
                        lngCount1& = 20& * 2
                        lngAddr2& = lngPC_Addr& + 50
                        lngCount2& = 20& * 2
                        lngAddr3& = lngPC_Addr& + 90
                        lngCount3& = 4& * 2
                        intFileNo% = 2
                
                    Case 9
                        ' 9軸 (?ーザーフード上下)
                        lngPC_Addr& = MDEF_TEACHING_ADR& + 300
                        lngReadCount& = 100&
                        lngAddr1& = lngPC_Addr&
                        lngCount1& = 20& * 2
                        lngAddr2& = lngPC_Addr& + 50
                        lngCount2& = 20& * 2
                        lngAddr3& = lngPC_Addr& + 90
                        lngCount3& = 4& * 2
                        intFileNo% = 3
                
                    Case 12
                        ' 12軸 (ア?イ??ト旋回軸)
                        lngPC_Addr& = MDEF_TEACHING_ADR& + 400
                        lngReadCount& = 100&
                        lngAddr1& = lngPC_Addr&
                        lngCount1& = 20& * 2
                        lngAddr2& = lngPC_Addr& + 50
                        lngCount2& = 20& * 2
                        lngAddr3& = lngPC_Addr& + 90
                        lngCount3& = 4& * 2
                        intFileNo% = 4
            
                    Case 13
                        ' 13軸 (ア?イ??ト上下軸)
                        lngPC_Addr& = MDEF_TEACHING_ADR& + 500
                        lngReadCount& = 100&
                        lngAddr1& = lngPC_Addr&
                        lngCount1& = 20& * 2
                        lngAddr2& = lngPC_Addr& + 50
                        lngCount2& = 20& * 2
                        lngAddr3& = lngPC_Addr& + 90
                        lngCount3& = 4& * 2
                        intFileNo% = 5
                
                    Case 15
                        ' 15軸 (LP1上下軸)
                        lngPC_Addr& = MDEF_TEACHING_ADR& + 600
                        lngReadCount& = 100&
                        lngAddr1& = lngPC_Addr&
                        lngCount1& = 20& * 2
                        lngAddr2& = lngPC_Addr& + 50
                        lngCount2& = 20& * 2
                        lngAddr3& = lngPC_Addr& + 90
                        lngCount3& = 4& * 2
                        intFileNo% = 6
            
                    Case 16
                        ' 16軸 (LP2上下軸)
                        lngPC_Addr& = MDEF_TEACHING_ADR& + 700
                        lngReadCount& = 100&
                        lngAddr1& = lngPC_Addr&
                        lngCount1& = 20& * 2
                        lngAddr2& = lngPC_Addr& + 50
                        lngCount2& = 20& * 2
                        lngAddr3& = lngPC_Addr& + 90
                        lngCount3& = 4& * 2
                        intFileNo% = 7

                    Case 17
                        ' Alignment 2 rotate 20210217 allen add
                        lngPC_Addr& = MDEF_TEACHING_ADR& + 800
                        lngReadCount& = 50&
                        lngAddr1& = lngPC_Addr&
                        lngCount1& = 20
                        lngAddr2& = lngPC_Addr& + 20
                        lngCount2& = 20
                        lngAddr3& = lngPC_Addr& + 40
                        lngCount3& = 8
                        intFileNo% = 8
                        
                    Case 18
                        ' Alignment 2 rotate 20210217 allen add
                        lngPC_Addr& = MDEF_TEACHING_ADR& + 850
                        lngReadCount& = 50&
                        lngAddr1& = lngPC_Addr&
                        lngCount1& = 20
                        lngAddr2& = lngPC_Addr& + 20
                        lngCount2& = 20
                        lngAddr3& = lngPC_Addr& + 40
                        lngCount3& = 8
                        intFileNo% = 8
                    Case 19
                        ' 18軸 (FLU1 チ?ック前後軸)
                        lngPC_Addr& = MDEF_TEACHING_ADR& + 900
                        lngReadCount& = 100&
                        lngAddr1& = lngPC_Addr&
                        lngCount1& = 20& * 2
                        lngAddr2& = lngPC_Addr& + 50
                        lngCount2& = 20& * 2
                        lngAddr3& = lngPC_Addr& + 90
                        lngCount3& = 4& * 2
                        intFileNo% = 9
                
                    Case 20
                        ' 19軸 (FLU2 チ?ック前後軸)
                        lngPC_Addr& = MDEF_TEACHING_ADR& + 1000
                        lngReadCount& = 100&
                        lngAddr1& = lngPC_Addr&
                        lngCount1& = 20& * 2
                        lngAddr2& = lngPC_Addr& + 50
                        lngCount2& = 20& * 2
                        lngAddr3& = lngPC_Addr& + 90
                        lngCount3& = 4& * 2
                        intFileNo% = 10
            
                    Case 21
                        ' 22軸(LP1 カセット前後軸)
                        lngPC_Addr& = MDEF_TEACHING_ADR& + 1100
                        lngReadCount& = 100&
                        lngAddr1& = lngPC_Addr&
                        lngCount1& = 20& * 2
                        lngAddr2& = lngPC_Addr& + 50
                        lngCount2& = 20& * 2
                        lngAddr3& = lngPC_Addr& + 90
                        lngCount3& = 4& * 2
                        intFileNo% = 11
            
                    Case 22
                        ' 21軸(LP2 カセット前後軸)
                        lngPC_Addr& = MDEF_TEACHING_ADR& + 1200
                        lngReadCount& = 100&
                        lngAddr1& = lngPC_Addr&
                        lngCount1& = 20& * 2
                        lngAddr2& = lngPC_Addr& + 50
                        lngCount2& = 20& * 2
                        lngAddr3& = lngPC_Addr& + 90
                        lngCount3& = 4& * 2
                        intFileNo% = 12

'                    Case 18
'                        ' 18軸 (FLU1 チ?ック前後軸)
'                        lngPC_Addr& = MDEF_TEACHING_ADR& + 850
'                        lngReadCount& = 50&
'                        lngAddr1& = lngPC_Addr&
'                        lngCount1& = 20
'                        lngAddr2& = lngPC_Addr& + 20
'                        lngCount2& = 20
'                        lngAddr3& = lngPC_Addr& + 40
'                        lngCount3& = 8
'                        intFileNo% = 8
'                        '                    Case 18
'                        '                        ' 18軸 (FLU1 チ?ック前後軸)
'                        '                        lngPC_Addr& = MDEF_TEACHING_ADR& + 900
'                        '                        lngReadCount& = 100&
'                        '                        lngAddr1& = lngPC_Addr&
'                        '                        lngCount1& = 20& * 2
'                        '                        lngAddr2& = lngPC_Addr& + 50
'                        '                        lngCount2& = 20& * 2
'                        '                        lngAddr3& = lngPC_Addr& + 90
'                        '                        lngCount3& = 4& * 2
'                        '                        intFileNo% = 8
'
'                    Case 19
'                        ' 19軸 (FLU2 チ?ック前後軸)
'                        lngPC_Addr& = MDEF_TEACHING_ADR& + 1000
'                        lngReadCount& = 100&
'                        lngAddr1& = lngPC_Addr&
'                        lngCount1& = 20& * 2
'                        lngAddr2& = lngPC_Addr& + 50
'                        lngCount2& = 20& * 2
'                        lngAddr3& = lngPC_Addr& + 90
'                        lngCount3& = 4& * 2
'                        intFileNo% = 9
'
'                    Case 20
'                        ' 22軸(LP1 カセット前後軸)
'                        lngPC_Addr& = MDEF_TEACHING_ADR& + 1100
'                        lngReadCount& = 100&
'                        lngAddr1& = lngPC_Addr&
'                        lngCount1& = 20& * 2
'                        lngAddr2& = lngPC_Addr& + 50
'                        lngCount2& = 20& * 2
'                        lngAddr3& = lngPC_Addr& + 90
'                        lngCount3& = 4& * 2
'                        intFileNo% = 10
'
'                    Case 21
'                        ' 21軸(LP2 カセット前後軸)
'                        lngPC_Addr& = MDEF_TEACHING_ADR& + 1200
'                        lngReadCount& = 100&
'                        lngAddr1& = lngPC_Addr&
'                        lngCount1& = 20& * 2
'                        lngAddr2& = lngPC_Addr& + 50
'                        lngCount2& = 20& * 2
'                        lngAddr3& = lngPC_Addr& + 90
'                        lngCount3& = 4& * 2
'                        intFileNo% = 11
                
                    Case Else
                        Iret% = -1
            
                End Select

                If Iret% <> 0 Then
                    ' ﾃｨｰﾁﾝｸﾞﾃﾞｰ??o異常完了(ON)
                    lngPC_Addr& = 1002&
                    lngReadCount& = 1
                    intBit% = &H200

                    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                        ' Bit ON
                        .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
                    End With

                    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)

                    If Iret% <> 0 Then
                        fncSetPLCTeachingDat = False
                        Exit Function
                    End If

                Else
                    ' ﾃｨｰﾁﾝｸﾞﾃﾞｰﾀｱｯﾌﾟﾛｰﾄﾞﾃﾞｰ?
                    lngAddrPLC1& = 1800&
                    lngAddrPLC2& = 1860&
                    lngAddrPLC3& = 1920&

                    For lngLp1& = 1 To lngCount1&
                        SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngAddr1& + lngLp1& - 1) = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngAddrPLC1& + lngLp1& - 1)
                    Next lngLp1&

                    For lngLp1& = 1 To lngCount2&
                        SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngAddr2& + lngLp1& - 1) = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngAddrPLC2& + lngLp1& - 1)
                    Next lngLp1&

                    For lngLp1& = 1 To lngCount3&
                        SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngAddr3& + lngLp1& - 1) = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngAddrPLC3& + lngLp1& - 1)
                    Next lngLp1&

                    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)

                    If Iret% <> 0 Then
                        fncSetPLCTeachingDat = False
                        Exit Function
                    End If

                    Call subTeachingParaDataWrite(intFileNo%, MDEF_TEACHING_CNT&)

                    ' ﾃｨｰﾁﾝｸﾞﾃﾞｰ??o完了(ON)
                    lngPC_Addr& = 1002&
                    lngReadCount& = 1
                    intBit% = &H100

                    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                        ' Bit ON
                        .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
                    End With

                    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)

                    If Iret% <> 0 Then
                        fncSetPLCTeachingDat = False
                        Exit Function
                    End If
                End If

                lngTime& = GetTickCount&() And &H7FFFFFFF
                intSNo% = intSNo% + 1
            End If
    
        Case 1
            ' ﾃｨｰﾁﾝｸﾞﾃﾞｰ???v?(OFF待ち)
            lngPlcAddr& = 1502&
            intBit% = &H100
            intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)

            If (intWord% And intBit%) <> 0 Then
                If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= MDEF_INTERFACE_TIMEOUT& Then
                    ' TimeOut
                Else
                    fncSetPLCTeachingDat = True
                    Exit Function
                End If
            End If

            lngPC_Addr& = 1002&
            lngReadCount& = 1
            ' ﾃｨｰﾁﾝｸﾞﾃﾞｰ??o完了/ﾃｨｰﾁﾝｸﾞﾃﾞｰ??o異常完了(OFF)
            intBit% = &H100 Or &H200

            With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                ' Bit OFF
                .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
            End With

            Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)

            If Iret% <> 0 Then
                fncSetPLCTeachingDat = False
                Exit Function
            End If

            intSNo% = intSNo% + 1
        
        Case Else
            intSNo% = 0

            '========================akliu20181108
            If frmParamEdit.Appearance Then
                frmParamEdit.CmbParamType.ListIndex = 1
                frmParamEdit.CmbParamType.ListIndex = 0
                frmParamEdit.Refresh
            End If
  
    End Select
    
    fncSetPLCTeachingDat = True
    
End Function
'----------------------------------------------------------------------------

' ﾊﾟﾗﾒｰﾀ読取要求処理
Public Function fncSetPLCParameterDat(ByRef intSNo As Integer) As Boolean

    Dim Iret                As Integer
    Dim lngLp1              As Long
    Dim strComMsg           As String
    Dim lngPlcAddr          As Long
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim intWord             As Integer
    Dim intBit              As Integer
    Static lngTime          As Long

    strComMsg$ = "ParameterWriteReq"
    Select Case intSNo%
    Case 0
        ' データ書き込み許可取得
        If fncGetDataEntOK() = False Then
            fncSetPLCParameterDat = True
            Exit Function
        End If

        ' ﾊﾟﾗﾒｰﾀ読取要求(ON)
        lngPlcAddr& = 1502&
        intBit% = &H10
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        If (intWord% And intBit%) <> 0 Then
            ' ﾊﾟﾗﾒｰﾀ(ﾋﾟｰﾙ部装置定数/装置定数/その他/ﾀｲﾏ)ﾃﾞｰﾀ
            lngPlcAddr& = 1850&
            ' ﾊﾟﾗﾒｰﾀ(ﾋﾟｰﾙ部装置定数/装置定数/その他/ﾀｲﾏ)ﾃﾞｰﾀ
            lngPC_Addr& = MDEF_PARAMETER_ADR&
            lngReadCount& = MDEF_PARAMETER_CNT& + MDEF_PARATIMER_CNT&
            For lngLp1& = 1 To lngReadCount&
                SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPC_Addr& + lngLp1& - 1) = _
                    SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr& + lngLp1& - 1)
            Next lngLp1&
            Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
            If Iret% <> 0 Then
                fncSetPLCParameterDat = False
                Exit Function
            End If
            
            Call subParameterDataWrite(MDEF_PARAMETER_CNT&)
            Call subTimeDataWrite(MDEF_PARATIMER_CNT&)
            
            ' ﾊﾟﾗﾒｰﾀ読出完了(ON)
            lngPC_Addr& = 1002&
            lngReadCount& = 1
            intBit% = &H10
            With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                ' Bit ON
                .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
            End With
            Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
            If Iret% <> 0 Then
                fncSetPLCParameterDat = False
                Exit Function
            End If
            lngTime& = GetTickCount&() And &H7FFFFFFF
            intSNo% = intSNo% + 1
        End If
        
    Case 1
        ' ﾊﾟﾗﾒｰﾀ読取要求(OFF待ち)
        lngPlcAddr& = 1502&
        intBit% = &H10
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        If (intWord% And intBit%) <> 0 Then
            If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= MDEF_INTERFACE_TIMEOUT& Then
                ' TimeOut
            Else
                fncSetPLCParameterDat = True
                Exit Function
            End If
        End If
        lngPC_Addr& = 1002&
        lngReadCount& = 1
        ' ﾊﾟﾗﾒｰﾀ読出完了/ﾊﾟﾗﾒｰﾀ読出異常完了(OFF)
        intBit% = &H10 Or &H20
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncSetPLCParameterDat = False
            Exit Function
        End If
        intSNo% = intSNo% + 1
        
    Case Else
        intSNo% = 0
    
    End Select
    
    fncSetPLCParameterDat = True

End Function
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' 関数名：zsubCheckStartDat
' 機  能：着工データ(シグナル読取)
' 引  数：Integer : ｶｾｯﾄ番号
' ---------------------------------------------------------------------------
Public Sub zsubCheckStartDat(ByVal intCasNum As Integer)

    Dim lngPlcAddr          As Long
    Dim intCurr             As Integer
    Dim intPrev             As Integer
    Dim intBit              As Integer
    Dim blnCurr             As Boolean
    Dim blnPrev             As Boolean
    Dim blnSetVal           As Boolean
    Dim strLog              As String
    
    Call Err.Clear
    On Error GoTo ExitSub
    
    strLog$ = "zsubCheckStartDat"
    
    With m_typStartDat(intCasNum%)
        ' ﾚｼﾋﾟ位置不一致
        lngPlcAddr = 1503&
            intBit% = &H1
        GoSub GetWordData
        If intCurr% <> intPrev% Then
            GoSub CompareBitFlag
            .blnRcpMatchNG = blnSetVal
        End If
        '
        ' Mapping
        lngPlcAddr = 1504& + (intCasNum% - 1)
        GoSub GetWordData
        If intCurr% <> intPrev% Then
            ' Mapping OK
            intBit% = &H10
            GoSub CompareBitFlag
            If intCasNum% = 1 Then
                .blnMapping1CasComp = blnSetVal
            ElseIf intCasNum% = 2 Then
                .blnMapping2CasComp = blnSetVal
            ElseIf intCasNum% = 3 Then
                .blnMapping3CasComp = blnSetVal
            ElseIf intCasNum% = 4 Then
                .blnMapping4CasComp = blnSetVal
            End If
            
            ' Mapping NG
            intBit% = &H20
            GoSub CompareBitFlag
            
            If intCasNum% = 1 Then
                .blnMapping1CasNG = blnSetVal
            ElseIf intCasNum% = 2 Then
                .blnMapping2CasNG = blnSetVal
            ElseIf intCasNum% = 3 Then
                .blnMapping3CasNG = blnSetVal
            ElseIf intCasNum% = 4 Then
                .blnMapping4CasNG = blnSetVal
            End If

            ' 6Inch-13Slotｶｾｯﾄ/6Inch-25Slotｶｾｯﾄ/8Inch-13Slotｶｾｯﾄ/8Inch-25Slotｶｾｯﾄ検知
            intBit% = &H3C0
            If intCasNum% = 1 Then
                .int1CasType% = (intCurr% And intBit%) \ (2 ^ 6)
            ElseIf intCasNum% = 2 Then
                .int2CasType% = (intCurr% And intBit%) \ (2 ^ 6)
            ElseIf intCasNum% = 3 Then
                .int3CasType% = (intCurr% And intBit%) \ (2 ^ 6)
            ElseIf intCasNum% = 4 Then
                .int4CasType% = (intCurr% And intBit%) \ (2 ^ 6)
            End If
        End If
        '
        ' 着工中取得(1501&:&H1,&H2)
        blnCurr = fncGetProStart(intCasNum%)
        blnPrev = fncGetProStart(intCasNum%, True)
        If blnCurr <> blnPrev Then
            ' 現在ﾌﾗｸﾞをｾｯﾄ
            .blnProcessing = blnCurr
        End If
        '
        ' 着工完了取得(1501&:&H10,&H20)
        blnCurr = fncGetProEnd(intCasNum%)
        blnPrev = fncGetProEnd(intCasNum%, True)
        If blnCurr <> blnPrev Then
            ' 現在ﾌﾗｸﾞをｾｯﾄ
            .blnProcessEnd = blnCurr
        End If
        '
    End With

ExitSub:
    On Error GoTo 0
    If Err.Number& <> 0 Then
        Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    End If
Exit Sub

GetWordData:
    intCurr% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    intPrev% = SysMelsecResponseData_Old(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
Return

CompareBitFlag:
    If (intCurr% And intBit%) = 0 Then
        blnSetVal = False
    Else
        blnSetVal = True
    End If
Return
End Sub
'----------------------------------------------------------------------------

' Rep. 2015/12/01 by Y.Tanabe ***>
'' ---------------------------------------------------------------------------
'' 関数名：zfunSetWaferID
'' 機  能：ｳｪﾊID書込み
'' 引  数：Integer             : ｶｾｯﾄ番号
'' 引  数：E_HostControlStatus : ｵﾝﾗｲﾝｽﾃｰﾀｽ番号
'' 戻り値：Long : 結果 : 成功時:0, 失敗時:n
'' ---------------------------------------------------------------------------
'Public Function zfunSetWaferID(ByVal intBatNum As Integer, _
'                               ByVal intCasNum As Integer, _
'                      Optional ByVal blnBatchSave As Boolean = True) As Long
'    Dim lngRet      As Long
'    Dim lngAns      As Long
'    Dim intWafMax   As Integer
'    Dim intWafLp    As Integer
'    Dim strWork     As String
'    Dim strGlassID  As String
'    Dim strLog      As String
'    Dim strVid      As String
'    Dim pList       As New StringListClass
'
'    Call Err.Clear
'    On Error GoTo ExitFunc
'
'    strLog$ = "zfunSetWaferID"
'    lngRet& = -1
'
'    ' ﾊﾞｯﾁ番号取得
'    If intBatNum% < 1 Or MDEF_BAT_MAX% < intBatNum% Then
'        lngRet& = -2
'        GoTo ExitFunc
'    End If
'
'    ' ｶｾｯﾄｽﾀｰﾄ
'    If g_typBatData(intBatNum%).strStartDate$ <> "" Then
'        ' log(二重書き?)
'        Call zsubLog(strLog$, "Illegal cassette start action:BatNo:[" & intBatNum% & "], PrevStartTime:[" & Trim$(g_typBatData(intBatNum%).strStartDate$) & "]", True)
'    End If
'
'    g_typBatData(intBatNum%).strStartDate$ = Format(Now(), "yyyymmddhhnnss")
'
'    intWafMax% = g_typSystemParam.typWaferMax.intMaxWafer%(intCasNum% - 1)
'    intWafLp% = 1
'    Do While intWafLp% <= intWafMax%
'
'        strWork$ = ""
'        strGlassID$ = ""
'        If IsOnlineRemoteState() Then
'            If g_typSystemParam.typWaferMax.intWaferIdUse% <> 0 Then
'                strWork$ = g_typBatData(intBatNum%).typWafer(intWafLp%).strWaferID$
'            End If
'            If g_typSystemParam.typWaferMax.intGlassIdUse% <> 0 Then
'                strGlassID$ = g_typBatData(intBatNum%).typWafer(intWafLp%).strGlassID$
'            End If
'        End If
'
'        ' WaferIDをｾｯﾄ
'        If 0 < g_typBatData(intBatNum%).typWafer(intWafLp%).lngStatusCode& Then
'            ' mapping slot
'            lngAns& = fncSetWaferID&(intBatNum%, intCasNum%, intWafLp%, strWork$, strGlassID$)
'            If lngAns& <> 0 Then
'                ' log
'                Call zsubLog(strLog$, "Ret:[" & lngRet& & "], CasNo:[" & intCasNum% & "], SlotNo:[" & intWafLp% & "]", True)
'            End If
'        End If
'        intWafLp% = intWafLp% + 1
'    Loop
'
'    If blnBatchSave Then
'        Call subBatDataWrite(DEFP_BAT_DATA$, intBatNum%)
'    End If
'
'    ' 正常完了
'    lngRet& = 0
'
'ExitFunc:
'    If lngRet& <> 0 Then
'        ' ｴﾗｰﾛｸﾞ
'        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], CasNo:[" & intCasNum% & "]", True)
'    End If
'    On Error GoTo 0
'    zfunSetWaferID& = lngRet&
'End Function

' ---------------------------------------------------------------------------
' 関数名：zfunSetWaferID
' 機  能：ｳｪﾊID書込み
' 引  数：Integer             : ｶｾｯﾄ番号
' 引  数：E_HostControlStatus : ｵﾝﾗｲﾝｽﾃｰﾀｽ番号
' 戻り値：Long : 結果 : 成功時:0, 失敗時:n
' ---------------------------------------------------------------------------
Public Function zfunSetWaferID(ByVal intBatNum As Integer, _
                               ByVal intCasNum As Integer, _
                      Optional ByVal blnBatchSave As Boolean = True) As Long
    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim intWafMax   As Integer
    Dim intWafLp    As Integer
    Dim strWork     As String
    Dim strGlassID  As String
    Dim strLog      As String
    Dim strVid      As String
    Dim pList       As New StringListClass
    
    Call Err.Clear
    On Error GoTo ExitFunc

    strLog$ = "zfunSetWaferID"
    lngRet& = -1
    
    ' ﾊﾞｯﾁ番号取得
    If intBatNum% < 1 Or MDEF_BAT_MAX% < intBatNum% Then
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    ' ｶｾｯﾄｽﾀｰﾄ
    If g_typBatData(intBatNum%).strStartDate$ <> "" Then
        ' log(二重書き?)
        Call zsubLog(strLog$, "Illegal cassette start action:BatNo:[" & intBatNum% & "], PrevStartTime:[" & Trim$(g_typBatData(intBatNum%).strStartDate$) & "]", True)
    End If
    
    g_typBatData(intBatNum%).strStartDate$ = Format(Now(), "yyyymmddhhnnss")
    
    intWafMax% = g_typSystemParam.typWaferMax.intMaxWafer%(intCasNum% - 1)
    intWafLp% = 1
    Do While intWafLp% <= intWafMax%
        ' FrameIDとWaferIDを設定する
        If 0 < g_typBatData(intBatNum%).typWafer(intWafLp%).lngStatusCode& Then
            strWork$ = Get_PortCarrierID(intCasNum%) & "." & Format$(intWafLp%, "00")
            g_typBatData(intBatNum%).typWafer(intWafLp%).strFrameID$ = strWork$
            g_typBatData(intBatNum%).typWafer(intWafLp%).strWaferID$ = strWork$
            ' Ins. 2015/12/10 by Y.Tanabe ***>
            g_clsStatusCtrl.SetSVID_CarrierSlotWaferIDList(intCasNum%, intWafLp%) = strWork$
            ' <***
        End If
        intWafLp% = intWafLp% + 1
    Loop
    
    If blnBatchSave Then
        Call subBatDataWrite(DEFP_BAT_DATA$, intBatNum%)
    End If
    
    ' 正常完了
    lngRet& = 0
    
ExitFunc:
    If lngRet& <> 0 Then
        ' ｴﾗｰﾛｸﾞ
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], CasNo:[" & intCasNum% & "]", True)
    End If
    On Error GoTo 0
    zfunSetWaferID& = lngRet&
End Function
' <***

' ---------------------------------------------------------------------------
' 関数名：zfunSetStartSignal
' 機  能：着工データ(シグナル)書込
' 引  数：Integer : ｶｾｯﾄ番号
' 戻り値：Boolean : 結果 : 成功時:True, 失敗時:False
' ---------------------------------------------------------------------------
Private Function zfunSetStartSignal(ByVal intCasNum As Integer) As Boolean

    Dim blnRet      As Boolean
    Dim strComMsg   As String
    Dim strDesc     As String
    Dim intAns      As Integer
    Dim intMax      As Integer
    Dim intValue    As Integer
    Dim intBit      As Integer
    Dim lngPC_Addr  As Long
    Dim lngReadCount As Long
    
    Call Err.Clear
    On Error GoTo ExitFunc

    blnRet = False
    strComMsg$ = "zfunSetStartSignal"
    
    ' Loaderのみ処理
    intMax% = 2
    If intCasNum% < 1 Or intMax% < intCasNum% Then
        blnRet = True
        GoTo ExitFunc
    End If
    
    With m_typStartDat(intCasNum%)
        '
        ' ﾚｼﾋﾟﾃﾞｰﾀ書込完了
        If intCasNum% = 1 Then
            intValue% = .intRcpWrite1CasCompReq%
        ElseIf intCasNum% = 2 Then
            intValue% = .intRcpWrite2CasCompReq%
        End If
        
        If intValue% <> 0 Then
            lngPC_Addr& = 1001&
            lngReadCount& = 1
            If intCasNum% = 1 Then
                intBit% = &H400
            ElseIf intCasNum% = 2 Then
                intBit% = &H800
            End If
            
            If intValue% < 0 Then
                ' off要求
                GoSub SetSignalOff
            ElseIf 0 < intValue% Then
                ' on 要求
                GoSub SetSignalOn
            End If
            ' 0 に戻す
            
            If intCasNum% = 1 Then
                .intRcpWrite1CasCompReq% = 0
            ElseIf intCasNum% = 2 Then
                .intRcpWrite2CasCompReq% = 0
            End If
        End If
        
    End With
    
    blnRet = True

ExitFunc:
    On Error GoTo 0
    zfunSetStartSignal = blnRet
Exit Function

SetSignalOn:
    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
        ' Bit ON
        .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
    End With
    intAns% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
    If intAns% <> 0 Then
        Call zsubLog(strComMsg$, "fncPLC_DynamicWrite(On)NG:Ans[" & intAns% & "], Addr[" & lngPC_Addr& & "], Bit:[" & intBit% & "], SetCnt[" & lngReadCount& & "]", True)
    End If
Return
'
SetSignalOff:
    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
        ' Bit OFF
        .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
    End With
    intAns% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
    If intAns% <> 0 Then
        Call zsubLog(strComMsg$, "fncPLC_DynamicWrite(Off)NG:Ans[" & intAns% & "], Addr[" & lngPC_Addr& & "], Bit:[" & intBit% & "], SetCnt[" & lngReadCount& & "]", True)
    End If
Return

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncSetLotStartWafID
' 機  能：外部からﾛｯﾄｼｰｹﾝｽのWaferIDを設定します
' 引  数：Integer : ｶｾｯﾄ番号
'         Integer : ｽﾛｯﾄ番号
'         String　: ｾｯﾄするｳｪﾊID
' 戻り値：Long    : 実行結果, 成功時:0,失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncSetLotStartWafID(ByVal intCasNum As Integer, _
                                    ByVal intSlotNum As Integer, _
                                    ByVal strWafID As String) As Long
    
    Dim intMax  As Integer
    Dim lngRet  As Long
    
    Call Err.Clear
    On Error GoTo ExitFunc

    lngRet& = -1
    '
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    If intCasNum% < 1 Or intMax% < intCasNum% Then
        ' ｶｾｯﾄ番号範囲異常
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    intMax% = g_typSystemParam.typWaferMax.intMaxWafer(intCasNum% - 1)
    If intSlotNum% < 1 Or intMax% < intSlotNum% Then
        ' ｽﾛｯﾄ番号範囲異常
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    m_typStartDat(intCasNum%).strWaferID$(intSlotNum%) = strWafID$
    lngRet& = 0
    
ExitFunc:
    On Error GoTo 0
    fncSetLotStartWafID& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncGetLotStartWafID
' 機  能：外部からﾛｯﾄｼｰｹﾝｽのWaferIDを取得します
' 引  数：Integer : ｶｾｯﾄ番号
'         Integer : ｽﾛｯﾄ番号
'         String　: ｾｯﾄするｳｪﾊID
' 戻り値：Long    : 実行結果, 成功時:0,失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncGetLotStartWafID(ByVal intCasNum As Integer, _
                                    ByVal intSlotNum As Integer, _
                                    ByRef strWafID As String) As Long

    Dim intMax  As Integer
    Dim lngRet  As Long
    
    Call Err.Clear
    On Error GoTo ExitFunc

    lngRet& = -1
    
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    If intCasNum% < 1 Or intMax% < intCasNum% Then
        ' ｶｾｯﾄ範囲異常
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    intMax% = g_typSystemParam.typWaferMax.intMaxWafer(intCasNum% - 1)
    If intSlotNum% < 1 Or intMax% < intSlotNum% Then
        ' ｽﾛｯﾄ番号範囲異常
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    ' ｽﾃｰﾀｽ値をｾｯﾄ
    strWafID$ = m_typStartDat(intCasNum%).strWaferID$(intSlotNum%)
    lngRet& = 0
    
ExitFunc:
    On Error GoTo 0
    fncGetLotStartWafID& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncSetLotStartStatus
' 機  能：外部からﾛｯﾄｼｰｹﾝｽのｽﾃｰﾀｽを設定します
' 引  数：Integer       　 : ｶｾｯﾄ番号
'         E_LotSequenceAxn : ｽﾃｯﾌﾟﾀｲﾐﾝｸﾞeNum
'         Integer          : ｾｯﾄするｽﾃｰﾀｽ値
' 戻り値：Long    : 実行結果, 成功時:0,失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncSetLotStartStatus(ByVal intCasNum As Integer, _
                                     ByVal enmPos As E_LotSequenceAxn, _
                                     ByVal intStatus As Integer) As Long
    
    Dim intMax  As Integer
    Dim lngRet  As Long
    
    Call Err.Clear
    On Error GoTo ExitFunc

    lngRet& = -1
    '
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    If intCasNum% < 1 Or intMax% < intCasNum% Then
        ' ｶｾｯﾄ番号範囲異常
        lngRet& = -2
        GoTo ExitFunc
    End If
        
    If enmPos < 0 Or E_LotSequenceAxn.elsa_EndPos <= enmPos Then
        ' eNum範囲異常
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    m_typStartDat(intCasNum%).intSelectStep%(enmPos) = intStatus%
    
    lngRet& = 0
    
ExitFunc:
    On Error GoTo 0
    fncSetLotStartStatus& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncGetLotStartStatus
' 機  能：外部からﾛｯﾄｼｰｹﾝｽのｽﾃｰﾀｽを取得します
' 引  数：Integer       　 : ｶｾｯﾄ番号
'         E_LotSequenceAxn : ｽﾃｯﾌﾟﾀｲﾐﾝｸﾞeNum
'         Integer          : ｾｯﾄするｽﾃｰﾀｽ値
' 戻り値：Long    : 実行結果, 成功時:0,失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncGetLotStartStatus(ByVal intCasNum As Integer, _
                                     ByVal intPos As Integer, _
                                     ByRef intStatus As Integer) As Long

    Dim intMax  As Integer
    Dim lngRet  As Long
    
    Call Err.Clear
    On Error GoTo ExitFunc

    lngRet& = -1
    
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    If intCasNum% < 1 Or intMax% < intCasNum% Then
        ' ｶｾｯﾄ範囲異常
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    If intPos < 0 Or E_LotSequenceAxn.elsa_EndPos <= intPos% Then
        ' eNum範囲異常
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    ' ｽﾃｰﾀｽ値をｾｯﾄ
    intStatus% = m_typStartDat(intCasNum%).intSelectStep%(intPos%)
    lngRet& = 0
    
ExitFunc:
    On Error GoTo 0
    fncGetLotStartStatus& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncGetLotStartStep
' 機  能：外部からﾛｯﾄｼｰｹﾝｽのｽﾃｯﾌﾟ番号を取得します
' 引  数：Integer       　 : ｶｾｯﾄ番号
'         Integer          : ｾｯﾄするｽﾃｰﾀｽ値
' 戻り値：Long    : 実行結果, 成功時:0,失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncGetLotStartStep(ByVal intCasNum As Integer, _
                                   ByRef intStatus As Integer) As Long

    Dim intMax  As Integer
    Dim lngRet  As Long
    
    Call Err.Clear
    On Error GoTo ExitFunc

    lngRet& = -1
    
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    If intCasNum% < 1 Or intMax% < intCasNum% Then
        ' ｶｾｯﾄ範囲異常
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    ' ｽﾃｰﾀｽ値をｾｯﾄ
    intStatus% = m_typStartDat(intCasNum%).intStartStepNum%
    lngRet& = 0
    
ExitFunc:
    On Error GoTo 0
    fncGetLotStartStep& = lngRet&
End Function

' ---------------------------------------------------------------------------
' 関数名：zsubInitLotStartDat
' 機  能：ﾛｯﾄｼｰｹﾝｽﾃﾞｰﾀの初期化を行う
' 引  数：Integer : ｶｾｯﾄ番号
' ---------------------------------------------------------------------------
Private Sub zsubInitLotStartDat(ByVal intCasNum As Integer)
    
    Dim intLp   As Integer
    Dim intMax  As Integer
    Dim strErrMsg As String
    
    With m_typStartDat(intCasNum%)
        If intCasNum% = 1 Then
            .blnMapping1CasComp = False
            .blnMapping1CasNG = False
        Else
            .blnMapping2CasComp = False
            .blnMapping2CasNG = False
        End If
        .blnMIC = False
        .blnMOR = False
        .blnMOC = False
        .blnProcessEnd = False
        .blnProcessing = False
        .blnRcpMatchNG = False
        .blnRcpWriteComp = False
        If intCasNum% = 1 Then
            .intRcpWrite1CasCompReq% = 0
        ElseIf intCasNum% = 2 Then
            .intRcpWrite2CasCompReq% = 0
        End If
        
        .intRcpWriteDataReq% = 0
        .intStartStepNum% = 0
        ' ｾｯﾄ情報ｸﾘｱ
        intMax% = E_LotSequenceAxn.elsa_EndPos
        intLp% = 0
        Do While intLp% < intMax%
            .intSelectStep%(intLp%) = 0
            intLp% = intLp% + 1
        Loop
        ' WaferID情報ｸﾘｱ
        intMax% = g_typSystemParam.typWaferMax.intMaxWafer%(intCasNum% - 1)
        intLp% = 1
        Do While intLp% <= intMax%
            .strWaferID$(intLp%) = ""
            intLp% = intLp% + 1
        Loop
        
        ' エラーメッセージクリア
        strErrMsg$ = ""
        Call frmBarcodeRead.subSetErrMsg(strErrMsg$)
        
        .intLoadinMode% = 0
    End With
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubSlotInfo
' 機  能：ｶｾｯﾄ情報を報告する
' 引  数：Integer : ﾎﾟｰﾄ番号
' 戻り値：結果: 正常時:0,失敗時:n
' ---------------------------------------------------------------------------
Private Function zsubSlotInfo(ByVal intPortNum As Integer) As Long

    Dim intStatus       As Integer
    Dim intBatNum       As Integer
    Dim intCasNum       As Integer
    Dim intPortKind     As Integer
    Dim intMax          As Integer
    Dim intSetFlag      As Integer
    Dim lngLp           As Long
    Dim lngRet          As Long
    Dim lngPlcAddr      As Long
    Dim lngAns          As Long
    Dim strLog          As String
    Dim pList           As New StringListClass
        
    Const INT_ADD_RANGE As Integer = 5
    
    Call Err.Clear
    On Error GoTo ExitFunc

    strLog$ = "zsubSlotInfo"
    lngRet& = -1
    
    ' 指示ﾎﾟｰﾄのLotIDを取得
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    If intPortNum% < 1 Or intMax% < intPortNum% Then
        ' ﾎﾟｰﾄ番号範囲異常
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    intBatNum% = GetCarrierBatchNumber(intPortNum%)
    If intBatNum% < 1 Or MDEF_BAT_MAX < intBatNum% Then
        ' ﾊﾞｯﾁ番号範囲異常
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    ' 搬入ポートかどうか判定する
    intPortKind% = g_typSystemParam.typLoadPort(intPortNum%).intPortKind%
    If intPortKind% <> CInt(E_PortKind.LoadPort) Then   ' 1: Load Port
        ' 搬入側ポートでない場合は処理しない
        lngRet& = 0
        GoTo ExitFunc
    End If
    
    'ｳｪﾊ枚数に関わらずHostへの報告は25枚固定
    lngLp& = 1
    intMax% = g_typSystemParam.typWaferMax.intMaxWafer(intPortNum% - 1)
    Do While lngLp& <= 25
        
        ' ﾎﾟｼﾞｼｮﾝﾃﾞｰﾀを分解
        intStatus% = GetSlotProcStatus(intPortNum%, CInt(lngLp&))
        intCasNum% = GetSlotCarrierNumber(intPortNum%, CInt(lngLp&))
        
        If intStatus% = 0 Then
            ' ｳｪﾊ無し
            intSetFlag% = DEFP_WPS_00_RESERVED0%
        Else
            ' ｳｪﾊ有り
            intSetFlag% = DEFP_WPS_02_WAITSTART%
        End If
        '
        If lngLp& <= intMax% Then
            If 0 < intStatus% Then
                lngAns& = SetCurCarrierPosStatus&(intPortNum%, intSetFlag%, lngLp&)
                If lngAns& <> 0 Then
                    ' log
                    Call zsubLog(strLog$, "SetCurPosStatusNG(WAITSTART):Ans:[" & lngAns& & "]", True)
                End If
            End If
        End If
        
        lngLp& = lngLp& + 1
    Loop
    
    lngRet& = 0

ExitFunc:
    On Error GoTo 0
    zsubSlotInfo& = lngRet&
End Function
' <===

' ---------------------------------------------------------------------------
' 関数名：zfunSetWaferStatusInCas
' 機  能：ｶｾｯﾄ情報を報告する
' 引  数：Integer : ﾊﾞｯﾁ番号
' 　  　：Integer : ｶｾｯﾄ番号
' 　  　：Integer : ｽﾛｯﾄ番号
' 　  　：Integer : ｳｪﾊｽﾃｰﾀｽﾌﾗｸﾞID
' 戻り値：結果: 正常時:0,失敗時:n
' ---------------------------------------------------------------------------
Private Function zfunSetWaferStatusInCas(ByVal intBatNum As Integer, ByVal intCasNum As Integer, ByVal intSltNum As Integer, ByVal intSetFlag As Integer) As Long

    Dim lngRet      As Long
    Dim lngCurStat  As Long
    Dim lngSetStat  As Long
    Dim intMax      As Integer
    Dim strLog      As String
    
    Call Err.Clear
    On Error GoTo ExitFunc

    strLog$ = "zfunSetWaferStatusInCas"
    lngRet& = -1
    
    If intBatNum% < 1 Or MDEF_BAT_MAX% < intBatNum% Then
        ' ﾊﾞｯﾁ番号異常
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    If intCasNum% < 1 Or 2 < intCasNum% Then
        ' ｶｾｯﾄ番号異常
        lngRet& = -4
        GoTo ExitFunc
    End If
    
    intMax% = g_typSystemParam.typWaferMax.intMaxWafer(intCasNum% - 1)
    If intSltNum% < 1 Or intMax% < intSltNum% Then
        ' ｽﾛｯﾄ番号異常
        lngRet& = -5
        GoTo ExitFunc
    End If
    
    If DEFP_WPS_01_RESERVED1% < intSetFlag% Then
        ' ｽﾃｰﾀｽをｳｪﾊにｾｯﾄ
        lngCurStat& = g_typBatData(intBatNum%).typWafer(intSltNum%).lngStatusCode&
        lngSetStat& = m_clsOpal.LBitOn&(lngCurStat&, intSetFlag%)
    Else
        ' Wafer無し(無効なﾌﾗｸﾞがｾｯﾄされた)
        lngSetStat& = 0
    End If
    
    g_typBatData(intBatNum%).typWafer(intSltNum%).lngStatusCode& = lngSetStat&
    
    lngRet& = 0

ExitFunc:
    On Error GoTo 0
    zfunSetWaferStatusInCas& = lngRet&
End Function

' 枚数データチェック
Private Function fncCasNumCheck(ByVal intCasNum As Integer) As Boolean

    Dim intLp1              As Integer
    Dim lngPC_Addr          As Long
    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim intCount            As Integer
    Dim intBatNo            As Integer
    Dim intNum              As Integer
    
    Dim blnRet              As Boolean
    Dim intMax              As Integer
    Dim strLog              As String
    Dim lngAns              As Long
    Dim pList               As New NumericListClass
    Dim blnRecipeErr        As Boolean
    '
    Call Err.Clear
    On Error GoTo ExitFunc
    
    blnRet = False
    blnRecipeErr = False
    strLog$ = "fncCasNumCheck"
    
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    If intCasNum% < 1 Or intMax% < intCasNum% Then
        Call zsubLog(strLog$, "out of range cassette number:CasNo:[" & intCasNum% & "]", True)
        GoTo ExitFunc
    End If
    
    intMax% = g_typSystemParam.typWaferMax.intMaxWafer%(intCasNum% - 1)
    ' カセットx 連番
    lngPC_Addr& = 1040& + intCasNum% - 1
    intBatNo% = fncGetMelsecData_WordBCD%(lngPC_Addr&)
    If (0 < intBatNo%) And (intBatNo% <= MDEF_BAT_MAX%) Then
        intNum% = g_typBatData(intBatNo%).intProNum%
        ' ｶｾｯﾄ ｽﾃｰﾀｽ
        intCount% = 0
        
        ' キャリア内の基板枚数を取得する
        intCount% = GetCarrierWorkCount(intCasNum%)
        
        If IsOnlineRemoteState() Or g_typSystemParam.typWaferMax.intWaferCountUse% = 0 Then
            ' ｵﾝﾗｲﾝﾘﾓｰﾄ時、Wafer Count 未使用時は枚数ﾁｪｯｸを行わない
            g_typBatData(intBatNo%).intProNum% = intCount%
            intNum% = intCount%
        End If
        
        If (intNum% = intCount%) And (blnRecipeErr = False) Then
            ' ｳｪﾊｽﾃｰﾀｽはzsubSlotInfo&内で改めて行う
            blnRet = True
        Else
            ' log
            Call zsubLog(strLog$, "Number Matching NG:BatNo:[" & intBatNo% & "], SetNum:[" & intNum% & "], DetectNum:[" & intCount% & "]")
        End If
    End If
ExitFunc:
    On Error GoTo 0
    fncCasNumCheck = blnRet
End Function
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' 関数名：fncCasProcessEnd
' 機  能：ｶｾｯﾄ自動着工完了要求処理
' 引  数：Integer : ｶｾｯﾄ番号
' 戻り値：Boolean : 結果 : 成功時:True, 失敗時:False
' ---------------------------------------------------------------------------
Public Function fncCasProcessEnd(ByVal intCasNum As Integer) As Boolean

    Dim blnRet              As Boolean
    Dim blnCurr             As Boolean
    Dim blnPrev             As Boolean
    Dim blnFindResult       As Boolean
    Dim intLp1              As Integer
    Dim Iret                As Integer
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim intBatNo            As Integer
    Dim intPrvBatNo         As Integer
    Dim intMax              As Integer
    Dim intSNo              As Integer
    Dim intSlotMax          As Integer
    Dim lngPlcAddr          As Long
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim lngAns              As Long
    Dim strVid              As String
    Dim strComMsg           As String
    Dim strPRJobID          As String
    Dim pList               As New StringListClass
    '
    Const COMMA As String = ","
    
    Static lngTime(1 To 4)  As Long

    Call Err.Clear
    On Error GoTo ErrExit
    
    strComMsg$ = "CasProcessEnd" & intCasNum%
    
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    If intCasNum% < 1 Or intMax% < intCasNum% Then
        intSNo% = -1
        Call zsubLog(strComMsg$, "cassette number out of range:[" & intCasNum% & "]", True)
        GoTo ExitFunc
    End If
    
    If intCasNum% = 1 Then
        ' ｶｾｯﾄ1
        intBit% = &H100
    ElseIf intCasNum% = 2 Then
        ' ｶｾｯﾄ2
        intBit% = &H200
    
    Else
        ' ｶｾｯﾄ3/4は不要!!
        intSNo% = -1
        blnRet = True
        GoTo ExitFunc
    End If

    intSNo% = m_typStartDat(intCasNum%).intEndStepNum%
    
    Select Case intSNo%
    Case 0
        ' ｶｾｯﾄ自動着工完了(ON)
        blnCurr = fncGetProEnd(intCasNum%, False)
        blnPrev = fncGetProEnd(intCasNum%, True)
        If blnCurr <> blnPrev Then
            If blnCurr Then
                ' カセットn 連番
                lngPC_Addr& = 1547& + (intCasNum% - 1)
                intBatNo% = fncGetMelsecData_WordBCD%(lngPC_Addr& + 0)
                intPrvBatNo% = fncGetMelsecData_WordBCD%(lngPC_Addr& + 0, True)
                If (0 < intBatNo%) And (intBatNo% <= MDEF_BAT_MAX%) Then
                    g_typBatData(intBatNo%).strEndDate$ = Format(Now(), "yyyymmddhhnnss")
                    Call subBatDataWrite(DEFP_BAT_DATA$, intBatNo%)
                    
                    If IsHostSupport() And IsOnlineState() Then
                        ' Ins. 2016/03/22 by Y.Tanabe ***>
                        strPRJobID$ = ""
                        intSlotMax% = g_typSystemParam.typWaferMax.intMaxWafer%(intCasNum% - 1)
                        For intLp1% = 1 To intSlotMax%
                            strPRJobID$ = Trim$(g_typBatData(intBatNo%).typWafer(intLp1%).strPRJobID$)
                            If strPRJobID$ <> "" Then
                                Exit For
                            End If
                        Next intLp1%
                        ' <***

                        ' Lot End Data 報告
                        ' Rep. 2016/03/22 by Y.Tanabe ***>
                        'Call g_clsEventCtrl.HostEvent_LotProcessCompeteData(intCasNum%, intBatNo%)
                        Call g_clsEventCtrl.HostEvent_LotProcessCompeteData(intCasNum%, intBatNo%, strPRJobID$)
                        ' <***
                        
                        ' Lot End 報告
                        ' Rep. 2016/03/22 by Y.Tanabe ***>
                        'Call g_clsEventCtrl.HostEvent_LotProcessCompete(intCasNum%, intBatNo%)
                        Call g_clsEventCtrl.HostEvent_LotProcessCompete(intCasNum%, intBatNo%, strPRJobID$)
                        ' <***
                    End If
                    
                    If Not IsOnlineRemoteState() Then
                        blnFindResult = fncGetFormLoaded("ProcessEndForm")
                        If blnFindResult = False Then
                            Load frmProcessEnd
                        End If
                        frmProcessEnd.Show , frmMonitorMain
                    End If
                    
                End If
                intSNo% = intSNo% + 1
            End If
        End If
        
    Case 1
        ' ｶｾｯﾄn自動着工完了確認(ON)
        lngPC_Addr& = 1001&
        lngReadCount& = 1
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            GoTo ExitFunc
        End If
        lngTime&(intCasNum%) = GetTickCount&() And &H7FFFFFFF
        intSNo% = intSNo% + 1
        
    Case 2
        ' ｶｾｯﾄn自動着工完了(OFF待ち)
        If m_typStartDat(intCasNum%).blnProcessEnd Then
            If (((GetTickCount&() And &H7FFFFFFF) - lngTime&(intCasNum%)) And &H7FFFFFFF) >= MDEF_INTERFACE_TIMEOUT& Then
                ' TimeOut
            Else
                blnRet = True
                GoTo ExitFunc
            End If
        End If
        '
        ' ｶｾｯﾄn自動着工完了確認(OFF)
        lngPC_Addr& = 1001&
        lngReadCount& = 1
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            GoTo ExitFunc
        End If
        intSNo% = intSNo% + 1
        
    Case Else
        intSNo% = 0
    
    End Select
    
    blnRet = True
    
ExitFunc:
    If -1 < intSNo% Then
        ' ｶｾｯﾄﾚﾝｼﾞｴﾗｰ以外は値をｾｯﾄ
        m_typStartDat(intCasNum%).intEndStepNum% = intSNo%
    End If
    On Error GoTo 0
    fncCasProcessEnd = blnRet
Exit Function
ErrExit:
    intSNo% = -1
    Call zsubErrLog(strComMsg$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

' カセットの処理完了枚数取得
Public Function fncGetCmpNum(ByRef intCas As Integer) As Integer

    Dim intLp1              As Integer
    Dim intCount            As Integer
    Dim intMax              As Integer
    Dim intStatus           As Integer

    intCount% = 0
        
    intMax% = g_typSystemParam.typWaferMax.intMaxWafer%(intCas% - 1)
    For intLp1% = 1 To intMax%
        intStatus% = GetSlotProcStatus(intCas%, intLp1%)
        ' 10:処理完了 or 30:ガラス処理完了
        If (intStatus% = CInt(E_SlotProcStatus.processEnd)) Or _
           (intStatus% = CInt(E_SlotProcStatus.GlassProcessEnd)) Then
            intCount% = intCount% + 1
        End If
    Next intLp1%
    
    fncGetCmpNum% = intCount%
End Function
'----------------------------------------------------------------------------

' モニターシステム メイン
Public Sub SysMainLoop()

    Dim blnResult       As Boolean
    Dim Iret            As Integer
    Dim strTempMess1    As String
    Dim strTempMess2    As String
    Dim strStartTime    As String
    Dim strEndTime      As String
    Dim lngPlcAddr          As Long
    Dim lngWord             As Long
    
    Dim intWord As Integer        ''' martin 20170618
    
    Static lngTime      As Long
    
    '    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(1040)        ''' martin 20170618
    '    frmMonitorMain.lblLP1.Caption = "LP1=" & intWord%           ''' martin 20170618
    '
    '    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(1041)        ''' martin 20170618
    '    frmMonitorMain.lblLP2.Caption = "LP2=" & intWord%            ''' martin 20170618
    '
    '    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(1042)        ''' martin 20170618
    '    frmMonitorMain.lblULP1.Caption = "ULP1=" & intWord%            ''' martin 20170618
    '
    '    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(1043)        ''' martin 20170618
    '    frmMonitorMain.lblULP2.Caption = "ULP2=" & intWord%            ''' martin 20170618
    
    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(1040)        ''' martin 20170623

    strTempMess1$ = ""
    strTempMess2$ = ""
    strStartTime$ = ""
    strEndTime$ = ""
    
    If (Not gblnNowExit) Then
        If mintScanCount% = 0 Then
            ' ?期化??
            Call subLocalLogPrint("STEP 00-01 END,m_SysInitBufferSize")
            Call m_SysInitScanCount                     ' イベ?トフ?グ?期化
            Call subLocalLogPrint("STEP 00-06 END,m_SysInitScanCount")

            If Not SYS_DEBUG_FLAG Then
                Call m_SysActiveApplication             ' アプ?起動
                Call subLocalLogPrint("STEP 00-10 END,m_SysActiveApplication")
            End If

            mintScanCount% = mintScanCount% + 1

            m_blnDataInit = False                       ' PLC イ?ターフェースとの接続?期??フ?グ
            m_blnDataInit_Old = False                   ' PLC イ?ターフェースとの接続?期??フ?グ
            g_blnDataLink = False                       ' PLC イ?ターフェースとの接続?期??フ?グ
            m_CurrentLoginUserNo% = -1

            m_lngServiceWatch&(1) = GetNowTimer&()
            m_lngServiceWatch&(2) = GetNowTimer&()
            m_lngServiceWatch&(3) = GetNowTimer&()
            m_lngServiceWatch&(4) = GetNowTimer&()
            m_lngServiceWatch&(5) = GetNowTimer&()

            ' ?期化??
            Call subInitSetFlagData
            
            Call subInitSetOtherData
            
            If GetCurrentLoginUserName$ = "" Then
                If fncGetFormLoaded("AccountInputForm") = False Then
                    ' LOG-IN
                    Call frmMonitorMain.mnuLogin_Click(0)
                End If
            End If
            
        ElseIf mintScanCount% = 1 Then

            m_lngLoopTime(1) = GetNowTimer&()

            m_lngServiceWatch&(3) = GetNowTimer&()
            strTempMess1$ = Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & " Step 1 Start"

            Call SysGetScanCount        ' イベ?トフ?グ設定(0.5秒,1秒,5秒,10秒,1分,10分)
            Call subLocalLogPrint("STEP 01-01 END,SysGetScanCount ")

            If mintHarfSecTimer > 0 Then
                ' Time Data Panel
                Call subDrawTime(m_RedrawRequest, m_typMonitorScanEvent)
                Call subLocalLogPrint("STEP 01-02 END,DrawTimeData ")
            End If

            If mint10MinuteTimer > 0 Then
                ' TCPのOpen保?の為に定期的に通信を行う
                Call fncLaserEthernetGetSVID
                Call subLocalLogPrint("STEP 01-03 END,fncLaserEthernetGetSVID ")
            End If

            ' <読?ｺﾏﾝﾄ??M>
            Iret% = SendSystemUsuallyRelayCommand()
            Call subLocalLogPrint("STEP 01-04 END,SendSystemUsuallyRelayCommand (" & Iret% & ")")
            
            'Iret% = 0    ''' akliu20241018 [for test run] zzz
            
            If Iret% = 0 Then
                ' 正常Command?信
                lngTime& = GetTickCount&() And &H7FFFFFFF
                ' ﾃﾞｰﾀ受信前にﾊﾞｯｸｱｯﾌﾟを取る
                Call zsubBackupResponseData
                mintScanCount% = mintScanCount% + 1
                

            Else
                g_blnDataLink = False                           ' PLC イ?ターフェースとの接続フ?グ
                ' 未??Command強制受信
                Call AbnormalReciveProcess(1, False)

                ' ?ニタータイマーフ?グク?ア??
                Call m_SysMonitorTimerClear
                
            End If

            strTempMess2$ = Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & " Step 1 End"

        ElseIf mintScanCount% = 2 Then

            m_lngServiceWatch&(3) = GetNowTimer&()
            strTempMess1$ = Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & " Step 2 Start"

            ' <<< データ受信>>>
            Iret% = ReciveSystemUsuallyRelay()

            If Iret% = 2 Then

                ' 受信待ち
                If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= MDEF_PLC_READ_TIMEOUT& Then
                    ' Time Out
                    Iret% = 1
                    Call subLocalLogPrint("STEP 02-01 Timeout,ReciveSystemUsuallyRelay ")
                End If
            End If

            If Iret% = 0 Then
                Call subLocalLogPrint("STEP 02-01 END,ReciveSystemUsuallyRelay ")
                
                ' 受信完了
                If m_blnDataInit_Old = False Then
                    m_blnDataInit = True                        ' PLC イ?ターフェースとの接続?期??フ?グ
                End If

                g_blnDataLink = True                            ' PLC イ?ターフェースとの接続フ?グ

                If m_blnPLCInitRW = False Then
                    m_blnPLCInitRW = fncInitPLC_RW()
                End If

                If GetCurrentLoginUserNo% <> m_CurrentLoginUserNo% Then
                    ' ﾕｰｻﾞﾚﾍﾞﾙ設定
                    Call fncSetUserLevel(GetCurrentLoginUserNo%)
                End If

                ' ?置?ード取得
                Call subGetEqMode
                ' ウェハ?ード取得
                Call subGetWaferMode

                Call subGetParamID
                
                mintScanCount% = mintScanCount% + 1
            ElseIf Iret% = 1 Then
                ' 受信異常
                g_blnDataLink = False                           ' PLC イ?ターフェースとの接続フ?グ
                ' 未??Command強制受信
                Call AbnormalReciveProcess(1, True)
                mintScanCount% = mintScanCount% - 1

                ' ?ニタータイマーフ?グク?ア??
                Call m_SysMonitorTimerClear
            ElseIf Iret% = 2 Then
                ' 受信待ち
            End If

            strTempMess2$ = Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & " Step 2 End"

        ElseIf mintScanCount% = 3 Then

            m_lngServiceWatch&(3) = GetNowTimer&()
            strTempMess1$ = Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & " Step 3 Start"

            ' System Flag, Scan Flag設定??
            '----------タイ?アップlog出力(ここから)----------
            strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"

            If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                Call ServiceTimeUpWrite("STEP 03-01 Start", strTempMess1$ & " - " & strTempMess2$)
            End If

            strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"
            '----------タイ?アップlog出力log出力(ここまで)----------
            Call SysGetSystemFlag
            Call subLocalLogPrint("STEP 03-01 END,SysGetSystemFlag ")

            ' Read Request設定??
            '----------タイ?アップlog出力(ここから)----------
            strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"

            If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                Call ServiceTimeUpWrite("STEP 03-02 Start", strTempMess1$ & " - " & strTempMess2$)
            End If

            strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"
            '----------タイ?アップlog出力log出力(ここまで)----------
            Call SetReadRequest_Timing
            Call subLocalLogPrint("STEP 03-02 END,SetReadRequest_Timing ")

            ' 信?の変化を設定する イ??イ??ードの設定など取り出した値の変?セット
            '----------タイ?アップlog出力(ここから)----------
            strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"

            If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                Call ServiceTimeUpWrite("STEP 03-03 Start", strTempMess1$ & " - " & strTempMess2$)
            End If

            strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"
            '----------タイ?アップlog出力log出力(ここまで)----------
            blnResult = SysRelayConvert
            Call subLocalLogPrint("STEP 03-03 END,SysRelayConvert ")

            ' ア?ー?ステータス??
            '----------タイ?アップlog出力(ここから)----------
            strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"

            If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                Call ServiceTimeUpWrite("STEP 03-04 Start", strTempMess1$ & " - " & strTempMess2$)
            End If

            strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"
            '----------タイ?アップlog出力log出力(ここまで)----------
            Call m_SetEquipmentAlarmStatus
            
            Call subLocalLogPrint("STEP 03-04 END,m_SetEqipmentAlarmStatus ")

            ' 定周期??
            '----------タイ?アップlog出力(ここから)----------
            strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"

            If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                Call ServiceTimeUpWrite("STEP 03-05 Start", strTempMess1$ & " - " & strTempMess2$)
            End If

            strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"
            '----------タイ?アップlog出力log出力(ここまで)----------
            Call TimerEventControl
            Call subLocalLogPrint("STEP 03-05 END,EventControl ")
            mintScanCount% = mintScanCount% + 1

            strTempMess2$ = Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & " Step 3 End"

        ElseIf mintScanCount% = 4 Then

            '----------タイ?アップlog出力(ここから)----------
            strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"

            If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                Call ServiceTimeUpWrite("STEP 04 Start", strTempMess1$ & " - " & strTempMess2$)
            End If

            strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"
            '----------タイ?アップlog出力log出力(ここまで)----------
            m_lngServiceWatch&(3) = GetNowTimer&()
            strTempMess1$ = Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & " Step 4 Start"

            ' イベ?ト??

            ' ?置の状態変化
            If m_blnDataInit Then

                ' PLCの?期値設定
                If Not m_blnDataInit_Old Then
                    Call subInitPLC_Signal
                    Call subLocalLogPrint("STEP 04-01 END,subInitPLC_Signal ")
                End If
                
                ' ﾛｯﾄｲﾝｼｰｹﾝｽの管?
                Call zfunLotStartEventCtrl
                
                ' キ??ーオ??出
                Call zfunDetectCarryOn
                
                ' Unloaderﾃﾞｰﾀを構造体にｾｯ???
                Call zfunSetWaferUnloadStatus
                
                ' Glass Unload Status
                Call zfunSetGlassUnloadStatus
                
                ' ﾘｶﾊﾞﾘｰﾀﾞｲｱﾛｸ???
                Call zfunDialogControl

                ' ?置  イベ?ト??
                Call EquipmentEventControl(m_typMonitorScanEvent, m_typSystemEvent, SysMelsecResponseData())
                
                ' Svid更新ﾁｪｯｸ(ﾎｽ???
                Call subCheckSvid
                
                Call Check_AccessMode    'steven 20170816
                
                Call subLocalLogPrint("STEP 04-02 END,EquipmentEventControl ")
            End If

            mintScanCount% = mintScanCount% + 1

            strTempMess2$ = Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & " Step 4 End"

        ElseIf mintScanCount% = 5 Then
            '----------タイ?アップlog出力(ここから)----------
            strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"

            If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                Call ServiceTimeUpWrite("STEP 05 Start", strTempMess1$ & " - " & strTempMess2$)
            End If

            strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"
            '----------タイ?アップlog出力log出力(ここまで)----------

            m_lngServiceWatch&(3) = GetNowTimer&()
            strTempMess1$ = Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & " Step 5 Start"

            ' 表示??
            If CheckWaitTimer%(mlngScanTimerStack&(1), 5) > 0 Or mintFirstSecTimer > 0 Then
                ' ?置ステータスデータの更新
                Call subDrawEQState(m_RedrawRequest, m_typMonitorScanEvent)
                Call subLocalLogPrint("STEP 05-01 END,subDrawEQState ")

                m_RedrawRequest = False
            End If

            ' ?ニ?ーイネーブ???
            Call subCheckMenuEnableStatus
            Call subLocalLogPrint("STEP 05-02 END,subCheckMenuEnableStatus ")

            mintScanCount% = mintScanCount% + 1

            strTempMess2$ = Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & " Step 5 End"

        ElseIf mintScanCount% = 6 Then
            '----------タイ?アップlog出力(ここから)----------
            strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"

            If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
                Call ServiceTimeUpWrite("STEP 06 Start", strTempMess1$ & " - " & strTempMess2$)
            End If

            strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"
            '----------タイ?アップlog出力log出力(ここまで)----------

            m_lngServiceWatch&(3) = GetNowTimer&()
            strTempMess1$ = Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & " Step 6 Start"

            ' データ?き?み
            Call m_SysMonitorScanDataSet                        ' スキ??データ同期??
            Call subLocalLogPrint("STEP 06-01 END,m_SysMonitorScanDataSet ")

            If mintFirstSecTimer > 0 Then
                m_lngServiceWatch&(4) = GetNowTimer&()
                strStartTime$ = Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & " m_SysMonitorScanDataSet Start"
            End If

            Call m_SysMonitorScanDataClear                      ' スキ??データ?期化
            Call subLocalLogPrint("STEP 06-02 END,m_SysMonitorScanDataClear ")

            strEndTime$ = Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & " m_SysMonitorScanDataClear End"
            GoSub GoSubCheckTimer

            mintScanCount% = 1

            strTempMess2$ = Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & " Step 6 End"

            m_lngLoopTime(2) = GetNowTimer&()

            If m_lngLoopTime(2) - m_lngLoopTime(1) > 0 Then
                Call subLocalLogPrintAlways("LoopTime = " & Format$((m_lngLoopTime(2) - m_lngLoopTime(1)) / 10, "00000.0"))
            Else
                Call subLocalLogPrintAlways("LoopTime = " & Format$(0, "00000.0"))
            End If

        End If
    End If

    ' ?回??
    If mintScanCount% > 1 Then
        ' Del. 2015/11/10 by Y.Tanabe ***>
        'Call ScreenSaverRefreshMain                         ' ScreenSaver更新判定
        'Call subLocalLogPrint("STEP ----- END,ScreenSaverRefreshMain ")
        ' <***
    End If

    If fncServiceWatch(3, DEF_SERVICEWATCH) = False Then
        Call ServiceTimeUpWrite(strTempMess1$, strTempMess2$)
    End If

    ''''''''''''''''''''''''''''''''''''''''''''''''''
    
    ' allen 20181206
    lngPlcAddr& = 1964&
    lngWord& = fncGetMelsecData_Word(lngPlcAddr&)

    If lngWord& <> 0 Then
        LaserFramMax = Format$(CDbl(lngWord&) / 10, "0.0")
    End If

    lngPlcAddr& = 1965&
    lngWord& = fncGetMelsecData_Word(lngPlcAddr&)

    If lngWord& <> 0 Then
        LaserFramMin = Format$(CDbl(lngWord&) / 10, "0.0")
    End If

    lngPlcAddr& = 1974&
    lngWord& = fncGetMelsecData_Word(lngPlcAddr&)

    If lngWord& <> 0 Then
        PeelFramMax = Format$(CDbl(lngWord&) / 10, "0.0")
    End If

    lngPlcAddr& = 1975&
    lngWord& = fncGetMelsecData_Word(lngPlcAddr&)

    If lngWord& <> 0 Then
        PeelFramMin = Format$(CDbl(lngWord&) / 10, "0.0")
    End If

    ' allen 20181206
    lngTimeRelese = lngTimeRelese + 1
        
If lngTimeRelese >= 1800 Then
         SetProcessWorkingSetSize GetCurrentProcess(), -1&, -1&
        lngTimeRelese = 0
End If

    Exit Sub

    ' ?間チェック
GoSubCheckTimer:

    If fncServiceWatch(4, DEF_SERVICEWATCH) = False Then
        ' タイ?アップしたら??み
        Call ServiceTimeUpWrite(strStartTime$, strEndTime$)
    End If

    Return

End Sub
'----------------------------------------------------------------------------

'*** ============================================================ ***
'*** ＵＰＳ退避動作終了要求処理                                   ***
'*** 譲渡パラメータ説明                                           ***
'***     P_ExitMode [I]: True =終了手続きなしによるシャットダウン ***
'***                     False=終了手続き後シャットダウン         ***
'*** ============================================================ ***
Public Sub SysUpsExitMonitorRequest(P_blnExitMode As Boolean)

    Dim intRet          As Integer
    Dim strMessEng      As String
    Dim strMessJpn      As String

    ' 終了中は DoEvents抜けを待つ
    If gblnNowExit Then Exit Sub
    gblnNowExit = True

    If g_typSystemParam.typFunction.intUPSService% <> 0 Then
        strMessEng$ = "Emergency shutdown by the UPS signal."
        strMessJpn$ = "Emergency shutdown by the UPS signal."    '''  "無停電電源装置 停電信号による終了"
    Else
        strMessEng$ = "Shutdown by Equipment power-failure evacuation."
        strMessJpn$ = "Shutdown by Equipment power-failure evacuation."     '''  "装置停電待避動作による強制終了"
    End If
    
    
    intRet% = fncWriteOpLog("EXIT MONITOR", "EXIT MONITOR", _
                            strMessEng$, strMessJpn$, "0", _
                            GetCurrentLoginUserName$, intNowBilingalFlag%)

    gblnNowExit = False
    
    intRet% = SysExitMonitor%(1, P_blnExitMode, SYS_DEBUG_FLAG)    '*** おしまい

End Sub
'----------------------------------------------------------------------------

' モニターシステム終了処理
Public Function SysExitMonitor( _
    ByVal intType As Integer, ByVal bExitMode As Boolean, _
    ByVal bDebug As Boolean) As Integer

    Dim blnSend         As Boolean
    Dim blnEnd          As Boolean
    Dim blnResult       As Boolean
    Dim intLp1          As Integer
    Dim intTask         As Integer
    Dim intResult       As Integer
    Dim intValue()      As Integer
    Dim lngResult       As Long
    Dim lngStatus       As Long
    Dim lngCloseOut     As Long
    Dim lngValue()      As Long
    Dim strCommand      As String
    Dim strCaption      As String
    Dim strMessage      As String
    Dim pWdt            As New TimeScaleClass

    ' 強制終了でない
    If Not bExitMode Then
        ' ホストと非接続の時のみ終了する
        ' >>> 要検討 >>>
        If g_typSystemParam.typFunction.intHsmsSuport% <> 0 Or _
           g_typSystemParam.typFunction.intSecsSuport% <> 0 Then

            If Not (g_clsSemiControl.SessionCtrl Is Nothing) Then
                ' ｾｯｼｮﾝ開始時はｵﾝﾗｲﾝｽﾃｰﾀｽを参照するように
                ' 接続移行中は未接続とみなす(接続確立時のみ終了中止)
                If fncGetOnLineStat(False) Or fncGetOnLineStat(True) Then

                    strCaption = "Shutdown stop"
                    strMessage = "A host is On-Line."

                    ' エラーメッセージ表示
                    Call frmMsgBox.ShowMessageBox(strCaption, strMessage, 5000)
                    Exit Function
                End If
            End If

        End If
        ' <<< 要検討 <<<
    End If

    ' 終了ボタンのDisable
    frmExitMonitor.ExitButton.Enabled = False
    frmExitMonitor.CancelButton.Enabled = False
    frmExitMonitor.ShutDownButton.Enabled = False
    frmExitMonitor.RebootButton.Enabled = False

    ' 終了中は DoEvents抜けを待つ
    If gblnNowExit Then Exit Function
    gblnNowExit = True

    Call subBatDataWrite(DEFP_BAT_DATA$)

    Call Unload(mfrmHostMonitor)
    
    ' Monitor起動中信号Off処理
    blnSend = False
    lngCloseOut& = GetNowTimer&()
    ReDim intValue(1 To 1) As Integer
    intValue%(1) = 0

    ' Window Positon UnLock
    Call SystemWindowLock(False)
    intResult% _
        = fncWriteOpLog("EXIT MONITOR", "EXIT MONITOR", _
        "Exit monitor system.", "Exit monitor system.", "0", _
        GetCurrentLoginUserName$, intNowBilingalFlag%)


    If Not bExitMode Then
        ' 強制終了でない
    End If

    m_blnDataInit = False

    If bExitMode Then
        ' 強制終了
        If g_typSystemParam.typFunction.intHsmsSuport% <> 0 Or _
           g_typSystemParam.typFunction.intSecsSuport% <> 0 Then
            If Not (g_clsSemiControl.SessionCtrl Is Nothing) Then
                Call g_clsSemiControl.SessionCtrl.ExecTerminate(True)
            End If
            Call g_clsSemiControl.ExecTerminate
            Call Unload(g_clsSemiControl)
        End If
        ' ﾕｰｻﾞﾚﾍﾞﾙ設定
        Call fncSetUserLevel(0)
        Call subBatDataWrite(DEFP_BAT_DATA$)
        
        ' BatNo設定
        blnResult = fncSetBatNo(g_intBatNo%)

        ' シャットダウン判定
        If Not bDebug Then
            Force = True
            If g_typSystemParam.typFunction.intUPSService% <> 0 Then
                ' OSの終了はUPS Serviceに任せる。
            Else
                intResult% = PowerOff()
            End If
        End If

        ' Melsec Ethernet Communicatoin Terminate
        Call MelsecEthernetTerminate

        ' Laser Ethernet Communicatoin Close
        Call fncLaserEthernetClose
    
        ' RFID Ethernet Communicatoin Terminate
        Call RFIDEthernetTerminate
        
        Call Terminate_HostObjectData

        ' Del. 2015/12/08 by Y.Tanabe ***> 使用していないので、削除する
        '' RAS終了処理
        'Call fncRasEnd
        ' <***

        If g_typSystemParam.typFunction.intOHTSupport <> 0 Then
            Set g_clsOHT = Nothing
        End If

        End     '*** 強制終了
    Else
        ' 通常終了
        If g_typSystemParam.typFunction.intHsmsSuport% <> 0 Or _
           g_typSystemParam.typFunction.intSecsSuport% <> 0 Then
            If Not (g_clsSemiControl.SessionCtrl Is Nothing) Then
                Call g_clsSemiControl.SessionCtrl.ExecTerminate(True)
            End If
            Call g_clsSemiControl.ExecTerminate
            Call Unload(g_clsSemiControl)
        End If
        
        ' ﾕｰｻﾞﾚﾍﾞﾙ設定
        Call fncSetUserLevel(0)
        Call subBatDataWrite(DEFP_BAT_DATA$)
        
        ' BatNo設定
        blnResult = fncSetBatNo(g_intBatNo%)

        Unload frmSystemMenu
        Call TerminateAccountLogin(g_typSystemParam.typOther.blnAutoLogin)  ' アカウント情報の開放
        Call FuncLevelInfoTerminate                     ' 機能レベル情報の開放
            
        ' ｼｸﾞﾅﾙﾀﾜｰ管理ｸﾗｽの終了
        Call SgnlTowerFileControl.InitSgnlTowerMap(False)
        Call zfunInitRecoveryDlg(False)

        ' Melsec Ethernet Communicatoin Terminate
        Call MelsecEthernetTerminate

        ' Laser Ethernet Communicatoin Close
        Call fncLaserEthernetClose
        
        ' RFID Ethernet Communicatoin Terminate
        Call RFIDEthernetTerminate
        
        If IsHostSupport() Then
            Call Terminate_HostObjectData
        End If

        ' Del. 2015/12/08 by Y.Tanabe ***> 使用していないので、削除する
        '' RAS終了処理
        'Call fncRasEnd
        ' <***

        If g_typSystemParam.typFunction.intOHTSupport <> 0 Then
            Set g_clsOHT = Nothing
        End If

        ' STEPログモジュールの終了
        Call subTermEventLog

        ' ON ERRORログモジュールの終了
        Call subTermEventLogER

        Call subTextDatabaseTerm

        ' シャットダウン判定
        If (Not bDebug) And (Not DebugCheck()) Then
            Force = True
            
            If intType% = 1 Then
                ' PC Power Off
                lngResult& = PowerOff&()
            ElseIf intType% = 2 Then
                ' PC Reboot
                lngResult& = ReBoot&()
            Else
                ' Monitorのみ終了
            End If
        End If

        Call GF_LogEvtTerm

        ' 通常終了
        End
    End If

End Function
'----------------------------------------------------------------------------

' モニタースキャン終了処理
Private Sub m_SysMonitorScanDataSet()

    Dim intLp1       As Integer

    ' 一部のSystemEventは外部指示の為、取得する。
    With m_typSystemEvent

        .blnClockUpdate _
            = .blnClockUpdate Or g_typSystemEvent.blnClockUpdate
    End With

    ' イベント関係
    g_typMonitorScanEvent = m_typMonitorScanEvent
    g_typSystemEvent = m_typSystemEvent
' 20200218 allen for alarm extend
    ' Rep. 2015/10/05 by Y.Tanabe ***>
    'g_typAlarm = m_typAlarm
    For intLp1% = 1 To UBound(g_typAlarm())
        g_typAlarm(intLp1%) = m_typAlarm(intLp1%)
    Next intLp1%
    ' <***

    ' アラーム発生状況
    g_typAlarmStatus = m_typAlarmStatus

    m_blnDataInit_Old = m_blnDataInit

End Sub
'----------------------------------------------------------------------------

' モニタースキャン RollBack
Private Sub m_SysMonitorScanData_Rollback()

    Dim intLp1       As Integer

    ' イベント関係
    m_typMonitorScanEvent = g_typMonitorScanEvent
    m_typSystemEvent = g_typSystemEvent
' 20200218 allen for alarm extend
    ' Rep. 2015/10/05 by Y.Tanabe ***>
    'm_typAlarm = g_typAlarm
    For intLp1% = 1 To UBound(m_typAlarm())
        m_typAlarm(intLp1%) = g_typAlarm(intLp1%)
    Next intLp1%
    ' <***

    ' アラーム発生状況
    m_typAlarmStatus = g_typAlarmStatus

End Sub
'----------------------------------------------------------------------------

' モニタースキャン終了処理
Private Sub m_SysMonitorScanDataClear()

    Dim intLp1      As Integer
    Dim intMax      As Integer
    Dim typClear    As SysMonitorScanEventType

    ' フラグ クリアー
    m_typMonitorScanEvent = typClear

    ' モニタータイマーフラグクリア処理
    Call m_SysMonitorTimerClear

    ' 一部のSystemEventは外部指示の為、取得する。
    With m_typSystemEvent

        .blnClockUpdate _
            = .blnClockUpdate Or g_typSystemEvent.blnClockUpdate
        g_typSystemEvent.blnClockUpdate = False
    End With

End Sub
'----------------------------------------------------------------------------

' モニタータイマーフラグクリア処理
Private Sub m_SysMonitorTimerClear()

    ' タイマークリアー
    mintFirstSecTimer% = 0
    mintFifthSecTimer% = 0
    mintTenthSecTimer% = 0
    mintMinuteTimer% = 0
    mint10MinuteTimer% = 0

End Sub
'----------------------------------------------------------------------------
' 20200218 allen for alarm extend
' データバッファ サイズ の 設定
Private Sub m_SysInitBufferSize()

    Dim intLp1  As Integer
    Dim intLp2  As Integer
    Dim intMin  As Integer
    Dim intMax  As Integer
    Dim intPortMax  As Integer

    ' Rep. 2015/10/05 by Y.Tanabe ***>
    'Erase m_typAlarm.intAlarmRelay%()
    'ReDim m_typAlarm.intAlarmRelay%(1 To SYS_EQ_ALARM_MAX%)
    '
    'Erase g_typAlarm.intAlarmRelay%()
    'ReDim g_typAlarm.intAlarmRelay%(1 To SYS_EQ_ALARM_MAX%)
    
    For intLp1% = 1 To UBound(m_typAlarm())
        Erase m_typAlarm(intLp1%).intAlarmRelay%()
        ReDim m_typAlarm(intLp1%).intAlarmRelay%(1 To SYS_EQ_ALARM_MAX%)
    
        Erase g_typAlarm(intLp1%).intAlarmRelay%()
        ReDim g_typAlarm(intLp1%).intAlarmRelay%(1 To SYS_EQ_ALARM_MAX%)
    Next intLp1%
    ' <***

End Sub
'----------------------------------------------------------------------------

Private Sub subInitSetFlagData()
    Dim intLp1      As Integer
    Dim blnRet      As Boolean
    Dim intRet      As Integer

    ' 初回読み込み完了かどうか判別する為
    ReDim m_blnIsPLCReadCheckOn(1 To g_typSystemParam.typEq.intEqCount%)
    For intLp1% = 1 To g_typSystemParam.typEq.intEqCount%
        m_blnIsPLCReadCheckOn(intLp1%) = False
    Next intLp1%

    ' Log削除時間
    m_strLogDeleteDate$ = Now

    m_blnPLCInitRW = fncInitPLC_RW()

    ' BatDataFile読込み
    Call subBatDataRead(DEFP_BAT_DATA$)

    ' システムパラメータデータ読込(ALL)
    Call SysParaFileControl.SysParaDataAllFileRead
    ' レシピデータ読込(ALL)
    Call RecipeDataAllFileRead
        
    ' パラメータFile読込み
    Call ParamDataAllFileRead

End Sub
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' 関数名：subInitSetOtherData
' 機  能：その他のﾃﾞｰﾀの初期化
' 引  数：なし
' 戻り値：Long　:
' ---------------------------------------------------------------------------
Private Function subInitSetOtherData() As Long

    Dim blnRet  As Boolean
    Dim lngAns  As Long
    Dim strLog  As String
    Dim intLp   As Integer
    Dim intMax  As Integer
    
    strLog$ = "subInitSetOtherData"
    
    
    If g_typSystemParam.typFunction.intHsmsSuport% <> 0 Or _
       g_typSystemParam.typFunction.intSecsSuport% <> 0 Then
        lngAns& = g_clsSemiControl.SessionStart&
        If lngAns& <> 0 Then
            Call zsubLog(strLog$, "SessionStart - NG:Ans[" & lngAns& & "]", True)
        End If
    End If
        
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    For intLp% = 1 To intMax%
        lngAns& = modLotCarryEventModule.InitWaferStat&(intLp%)
        If lngAns& <> 0 Then
            Call zsubLog(strLog$, "InitWaferStat - NG:Ans[" & lngAns& & "],PortNum[" & intLp% & "]", True)
        End If
    Next intLp%

End Function

Private Function fncInitPLC_RW() As Boolean
    Dim intLp1      As Integer
    Dim intRet      As Integer
    Dim lngCount    As Long
    Dim blnRet      As Boolean

    'PC Bit Data initialization   ''' ' PC Bit Data初期化
    blnRet = fncInitPC_BitData()

    If blnRet = True Then
        'Read previous cassette 1/2 sequential number    '''' 以前書込んだカセット1/2 連番読込み
        lngCount& = g_typSystemParam.typWaferMax.intPortCount%
        intRet% = fncPLC_DynamicRead("InitRecipeRead", 1040&, lngCount&)
        If intRet% <> 0 Then
            blnRet = False
        End If
    End If
    If blnRet = True Then
        'Recipe reading previously written    '''' ' 以前書込んだレシピ読込み
        intRet% = fncPLC_DynamicRead("InitRecipeRead", 4000&, 500&)
        If intRet% <> 0 Then
            blnRet = False
        End If
    End If

    If blnRet = True Then
        'User level setting   '''' ﾕｰｻﾞﾚﾍﾞﾙ設定
        blnRet = fncSetUserLevel(GetCurrentLoginUserNo%)
    End If

    If blnRet = True Then
        'BatNo Acquired   '''' BatNo取得
        blnRet = fncGetBatNo(g_intBatNo%)
        If blnRet Then
            If (0 >= g_intBatNo%) Or (g_intBatNo% > MDEF_BAT_MAX%) Then
                g_intBatNo% = 1
                'BatNo setting    '''' BatNo設定
                blnRet = fncSetBatNo(g_intBatNo%)
            End If
        Else
            g_intBatNo% = 1
        End If
    Else
        g_intBatNo% = 1
    End If
    fncInitPLC_RW = blnRet

End Function
'----------------------------------------------------------------------------

Public Sub MelsecEthernetInitialize()
    Dim blnRet          As Boolean
    Dim blnErr          As Boolean
    Dim Lp1             As Integer
    Dim lngRet          As Long
    Dim strRcvData      As String
    Dim strRet          As String
    Dim strPort         As String
    Dim blnHexFlag      As Boolean
    Dim blnBitFlag      As Boolean

    ' MelsecEthernet.iniﾌｧｲﾙを読み込む
    blnRet = InitMelsecEthernetParameterType(SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST1_DIR$ & SYS_PLCSETTING_INI$)
    If Dir(g_typMelsecPara.strComLogPath, vbDirectory) = "" Then
        Call MkDir(g_typMelsecPara.strComLogPath)
    End If

    For Lp1% = emdDeviceMin To emdDeviceMax
        With g_typMelsecPara.typDeviceData(Lp1%)

            blnHexFlag = CBool(fncCheckAddressType(CLng(Lp1%)) = 1)
            blnBitFlag = CBool(fncCheckAccessType(CLng(Lp1%)) = 1)
            If .blnDeviceAccess = True Then
                If blnBitFlag = True Then
                    ReDim SysMelsecResponseData(Lp1%).RelayData((.lngTopAddress& + 15) \ 16 To (.lngLastAddress& + 15) \ 16)
                    ReDim SysMelsecResponseData_Old(Lp1%).RelayData((.lngTopAddress& + 15) \ 16 To (.lngLastAddress& + 15) \ 16)
                Else
                    ReDim SysMelsecResponseData(Lp1%).RelayData(.lngTopAddress& To .lngLastAddress&)
                    ReDim SysMelsecResponseData_Old(Lp1%).RelayData(.lngTopAddress& To .lngLastAddress&)
                End If
            End If
        End With
    Next Lp1%

    ReDim m_clsMelsecEthernet(1 To g_typMelsecPara.intMelsecPortMax%) As MelsecEthernetClass
    ReDim m_typMelsecStatus(g_typMelsecPara.intMelsecPortMax%, MDEF_MELSEC_COMM_BUFFER_MAX%) As MelsecStatusType

    For Lp1% = 1 To g_typMelsecPara.intMelsecPortMax%
        Set m_clsMelsecEthernet(Lp1%) = New MelsecEthernetClass

        strPort$ = "Port" & Right$("00" & CStr(Lp1%), 2)
        With g_typMelsecPara.typMelsecPort(Lp1%)
            blnRet = m_clsMelsecEthernet(Lp1%).fncMelsecInitialize(strPort$, 1, .lngSocketPort&, .strIpAddress$, g_typMelsecPara.strComLogPath$)
        End With
    Next Lp1%

    For Lp1% = 1 To g_typMelsecPara.intMelsecWritePortMax%
        Set m_clsMelsecWrite(Lp1%) = New MelsecEthernetClass

        strPort$ = "Port" & Right$("00" & CStr(Lp1%), 2)
        With g_typMelsecPara.typMelsecWritePort(Lp1%)
            blnRet = m_clsMelsecWrite(Lp1%).fncMelsecInitialize(strPort$, 1, .lngSocketPort&, .strIpAddress$, g_typMelsecPara.strComLogPath$)
        End With
    Next Lp1%
End Sub
'----------------------------------------------------------------------------

Public Sub MelsecEthernetTerminate()
    Dim blnRet          As Boolean
    Dim blnErr          As Boolean
    Dim Lp1             As Integer
    Dim lngRet          As Long
    Dim strRcvData      As String
    Dim strRet          As String
    Dim strPort         As String
    
    ' <<<<< Communication port off >>>>>
    For Lp1% = 1 To g_typMelsecPara.intMelsecPortMax%
        ' Melsec Ethernet communication use.
        If TypeName(m_clsMelsecEthernet(Lp1%)) <> "Nothing" Then
            ' Portを開放
            Call m_clsMelsecEthernet(Lp1%).subMelsecTerminate
            ' Classを開放
            Set m_clsMelsecEthernet(Lp1%) = Nothing
        End If
    Next Lp1%
End Sub
'----------------------------------------------------------------------------

' イベント タイマー フラグ初期化
Private Sub m_SysInitScanCount()

    Dim intLp1      As Integer
    Dim intMax      As Integer
    Dim lngNowTime  As Long

    lngNowTime& = GetNowTimer&()
    intMax% = UBound(mlngScanTimerStack&)
    For intLp1% = 1 To intMax%
        mlngScanTimerStack&(intLp1%) = lngNowTime&
    Next intLp1%

End Sub
'----------------------------------------------------------------------------

' イベント タイミング フラグ 設定
Private Sub SysGetScanCount()

    Dim intResult       As Integer
    Dim lngOverCount    As Long
    Dim lngNowTime      As Long
    Dim lngScanTime     As Long

    lngNowTime& = GetNowTimer&()

    With m_typMonitorScanEvent
        lngOverCount& = 0
        lngScanTime& = mlngScanTimerStack&(1)
        lngOverCount& = CheckWaitCountLong(lngScanTime&, 5)
        If lngOverCount& > 0 Then
            mintHarfSecTimer% = 1                   ' 0.5 Second time up
            lngScanTime& = lngScanTime& + (5 * lngOverCount&) ' Timer initalize
            mlngScanTimerStack&(1) = lngScanTime&
        End If

        lngScanTime& = mlngScanTimerStack&(2)
        lngOverCount& = CheckWaitCountLong(lngScanTime&, 10)
        If lngOverCount& > 0 Then
            mintFirstSecTimer% = 1                  ' 1 Second time up
            lngScanTime& = lngScanTime& + 10 * lngOverCount&  ' Timer initalize
            lngScanTime& = lngNowTime&    ' Timer initalize
            mlngScanTimerStack&(2) = lngScanTime&
        End If

        lngScanTime& = mlngScanTimerStack&(3)
        lngOverCount& = CheckWaitCountLong(lngScanTime&, 50)
        If lngOverCount& > 0 Then
            mintFifthSecTimer% = 1                  ' 5 Second time up
            lngScanTime& = lngScanTime& + 50 * lngOverCount&  ' Timer initalize
            mlngScanTimerStack&(3) = lngScanTime&
        End If

        lngScanTime& = mlngScanTimerStack&(4)
        lngOverCount& = CheckWaitCountLong(lngScanTime&, 100)
        If lngOverCount& > 0 Then
            mintTenthSecTimer% = 1                  ' 10 Second time up
            lngScanTime& = lngScanTime& + 100 * lngOverCount&  ' Timer initalize
            mlngScanTimerStack&(4) = lngScanTime&
        End If

        lngScanTime& = mlngScanTimerStack&(5)
        lngOverCount& = CheckWaitCountLong(lngScanTime&, 600)
        If lngOverCount& > 0 Then
            mintMinuteTimer% = 1                    ' 1 Mini time up
            lngScanTime& = lngScanTime& + 600 * lngOverCount&  ' Timer initalize
            mlngScanTimerStack&(5) = lngScanTime&
        End If

        lngScanTime& = mlngScanTimerStack&(6)
        lngOverCount& = CheckWaitCountLong(lngScanTime&, 6000)
        If lngOverCount& > 0 Then
            mint10MinuteTimer% = 1                  ' 10 Mini time up
                lngScanTime& = lngScanTime& + 6000 * lngOverCount&  ' Timer initalize
            mlngScanTimerStack&(6) = lngScanTime&
        End If

        Call GetNowLocalDate(.strSystemDate$, .strSystemTime$, .intWeek%, 2, 1)
    End With

End Sub
'----------------------------------------------------------------------------

' System Flagの生成
Private Sub SysGetSystemFlag()

    ' 現状処理は特に無し

End Sub
'----------------------------------------------------------------------------

' 定期監視Rutin
Private Sub TimerEventControl()

    ' 変数宣言
    Dim strLogDeleteDate    As String

    ' <<<<< 1 second flag time up >>>>>
    If mintFirstSecTimer% <> 0 Then
        ' PLC/IFと接続している
        If m_blnDataInit Then

        Else
            ' 正常
        End If
    End If

    ' <<<<< 5 second flag time up >>>>>
    If mintFifthSecTimer% <> 0 Then

        ' PLC/IFと接続している
        If m_blnDataInit Then

        End If
    End If

    ' <<<<< 10 Second flag time up >>>>>
    If mintTenthSecTimer% <> 0 Then

    End If

    ' <<<<< 1 Minute flag time up >>>>>
    If mintMinuteTimer% <> 0 Then
        ' 3時間ごとにLog削除を行う
        strLogDeleteDate$ = Now
        If strLogDeleteDate$ >= DateAdd("h", 3, m_strLogDeleteDate$) Then
            m_strLogDeleteDate$ = strLogDeleteDate$
            ' Lot
            Call subDeleteLotLog

            ' Alarm
            Call subDeleteAlarmLog

            ' Operation
            Call subDeleteOpLog

            ' Pro
            Call subDeleteProLog
        End If
    End If

End Sub
'----------------------------------------------------------------------------

' 他のアプリケーションを起動する
Public Sub m_SysActiveApplication()

    ' 変数宣言
    Dim lngResult       As Long
    Dim strExeDirName   As String
    Dim strExeFileName  As String

    strExeDirName$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_EXE_DIR$

    With g_typSystemParam.typFunction

    If .intDBSuport% <> 0 Then
        ' DB Utilityは 必要時のみ 起動する。
    End If

    End With

End Sub
'----------------------------------------------------------------------------

' LinkRelayData読込処理
Private Function readLinkRelayData() As Boolean

    Dim blnResult           As Boolean
    Dim blnFindResult       As Boolean
    Dim blnNewDat           As Boolean
    Dim blnRet              As Boolean
    Dim Iret                As Integer
    Dim intBit              As Integer
    Dim intAxnPos           As Integer
    Dim intSetStat          As Integer
    Dim intLp               As Integer
    Dim intMax              As Integer
    Dim intAns              As Integer
    Dim intPrev             As Integer
    Dim intBatNo            As Integer
    Dim intCasNum           As Integer
    Dim intSltNum           As Integer
    Dim intWord             As Integer
    Dim intPortKind         As Integer
    Dim intPortGrp          As Integer
    Dim intQRLen            As Integer
    Dim intIndex            As Integer
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim lngIOSSRes          As Long
    Dim strCode             As String
    Dim strDt               As String
    Dim strImageFile        As String
    Dim strCaption          As String
    Dim strMsg              As String
    Dim strComMsg           As String
    Dim strData             As String
    Dim strVid              As String
    Dim strLog              As String
    Dim pList               As New StringListClass

    Static blnOldDat(7)     As Boolean  ' 4:ｱﾗｲﾅ? 偏芯異常,5:ﾋﾟｰﾙ? 開始位置異常,7:ﾉｯ??o異常
    '
    Dim lngAns              As Long     ' 汎用     受値
    Dim intNewDat           As Integer  ' int型用 受値
    Dim blnCurr             As Boolean
    Dim blnPrev             As Boolean
    Static intOldDat        As Integer  ' QRｺｰﾄﾞ 読取?果
    
    Dim strTempMess1    As String
    Dim strTempMess2    As String
    
    strLog$ = "readLinkRelayData"
    readLinkRelayData = False

    ' 未?期化?は未??
    If (Not m_blnDataInit) Then Exit Function

    ' ?工?取得
    intMax% = g_typSystemParam.typWaferMax.intPortCount%

    For intLp% = 1 To intMax%
    
        intPortKind% = g_typSystemParam.typLoadPort(intLp%).intPortKind%
        intPortGrp% = g_typSystemParam.typLoadPort(intLp%).intPortGroup%

        If intPortKind% = CInt(E_PortKind.LoadPort) Then
            blnCurr = fncGetProStart(intLp%, False)
            blnPrev = fncGetProStart(intLp%, True)

            If blnCurr <> blnPrev Then

                ' 変化有り
                If blnCurr Then
                    ' ?工?ON
                    ' 新規?工要?(OFF)
                    strComMsg$ = "ProStartOFF"
                    lngPC_Addr& = 1001&
                    lngReadCount& = 1

                    If intPortGrp% = 1 Then
                        intBit% = &H1
                    Else
                        intBit% = &H2
                    End If

                    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                        ' Bit OFF
                        .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
                    End With

                    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)

                    If Iret% <> 0 Then
                        readLinkRelayData = blnResult
                        Exit Function
                    End If
                End If
            End If
        End If

    Next intLp%

    ' 再起動可取得
    blnNewDat = fncGetRestartOK()

    If blnOldDat(1) <> blnNewDat Then
        ' 変化有り
        blnOldDat(1) = blnNewDat

        If blnNewDat = False Then
            ' 再起動可OFF
            ' 継続?工要?/払出?工要?(OFF)
            strComMsg$ = "ProStartOFF"
            lngPC_Addr& = 1001&
            lngReadCount& = 1
            intBit% = &H4 Or &H8

            With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                ' Bit OFF
                .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
            End With

            Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)

            If Iret% <> 0 Then
                readLinkRelayData = blnResult
                Exit Function
            End If
        End If
    End If
    
    ' MIC取得
    For intLp% = 1 To intMax%

        intPortKind% = g_typSystemParam.typLoadPort(intLp%).intPortKind%
        intPortGrp% = g_typSystemParam.typLoadPort(intLp%).intPortGroup%

        If intPortKind% = CInt(E_PortKind.LoadPort) Then
        
            blnCurr = Get_MIC(intLp%)
            blnPrev = Get_MIC(intLp%, E_PosState.eOld)
    
            If blnCurr <> blnPrev Then

                ' 変化有り
                If Not blnCurr Then
                    ' MIC OFF
                    ' ?工ｷｬﾝｾ?v?/新規?工??不一致(OFF)
                    strComMsg$ = "MICOFF"
                    lngPC_Addr& = 1001&
                    lngReadCount& = 1

                    If intPortGrp% = 1 Then
                        intBit% = &H40 Or &H10 Or &H400
                    ElseIf intPortGrp% = 2 Then
                        intBit% = &H80 Or &H20 Or &H800
                    End If
    
                    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                        ' Bit OFF
                        .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
                    End With

                    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)

                    If Iret% <> 0 Then
                        readLinkRelayData = blnResult
                        Exit Function
                    End If
                End If
            End If
        End If
        
    Next intLp%
    
    ' MOR取得
    For intLp% = 1 To intMax%
    
        intPortKind% = g_typSystemParam.typLoadPort(intLp%).intPortKind%
        intPortGrp% = g_typSystemParam.typLoadPort(intLp%).intPortGroup%

        If intPortKind% = CInt(E_PortKind.LoadPort) Then
            
            blnCurr = Get_MOR(intLp%)
            blnPrev = Get_MOR(intLp%, E_PosState.eOld)

            If blnCurr <> blnPrev Then

                ' 変化有り
                If Not blnCurr Then
                    ' MOR OFF
                    ' ?工ｷｬﾝｾ?v?/新規?工??不一致(OFF)
                    strComMsg$ = "MICOFF"
                    lngPC_Addr& = 1001&
                    lngReadCount& = 1

                    If intPortGrp% = 1 Then
                        intBit% = &H40 Or &H10
                    ElseIf intPortGrp% = 2 Then
                        intBit% = &H80 Or &H20
                    End If
                    
                    Call ClearCJPJ(intLp%)          '''' steven new 20170717
'                    Call InitPRJobData ' 20230307 allen
                    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                        ' Bit OFF
                        .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
                    End With
                    
                    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
                    
                    If Iret% <> 0 Then
                        readLinkRelayData = blnResult
                        Exit Function
                    End If
                End If
            End If
        End If

    Next intLp%

    ' GlassRemove表示要?取得
    blnNewDat = fncGetGlassRemove()

    If blnOldDat(2) <> blnNewDat Then
        ' 変化有り
        blnOldDat(2) = blnNewDat

        If blnNewDat = True Then
            ' GlassRemove表示要? ON
            strCaption$ = "Caution!"
            strMsg$ = "Please remove the carrier glass before resume"
            ' GlassRemove表示(?ッセージボックス)を表示する
            Call frmMsgBox.ShowMessageBox(strCaption$, strMsg$)
        Else
            ' GlassRemove表示要? OFF
            ' GlassRemove表示??設定
            Call frmMsgBox.HideMessageBox
        End If
    End If

    ' Qrｺｰﾄﾞ読取?果
    ' QR?ーダー:OMRON社製
    If g_typSystemParam.typFunction.intQRReaderSupport = 0 Then
        intNewDat% = fncGetQrResult%()
        intOldDat% = fncGetQrResult%(True)

        If intOldDat% <> intNewDat% Then

            ' 変化有り
            If 0 < intNewDat Then
                If intNewDat% = 2 Then
                    ' エ?ー?カバ?表示(?ッセージボックス)を表示する
                    g_clsDlg(E_RecoveryProcType.erpt_QrCode).NgFlag = True
                    
                    If IsHostSupport() Then
                        ' QrRecovery 待受ﾌﾗｸﾞ設定
                        intCasNum% = GetStageLDCarrierNumber(E_StageKind.TransferRobot)
                        intSltNum% = GetStageLDSlotNumber(E_StageKind.TransferRobot)
                        intBatNo% = GetStageBatchNumber(E_StageKind.TransferRobot)
                        intAxnPos% = E_LotSequenceAxn.elsa_WaitRecovQr
                        intSetStat% = 1
                        GoSub SetExecTiming
                        Call g_clsEventCtrl.HostEvent_QRReadError(intCasNum%, intBatNo%, intSltNum%)
                    End If
                    
                Else
                    ' 読取?果On
                    lngAns& = QrReadCheck&(intNewDat%)

                    If lngAns& <> 0 Then
                        ' 読取失敗？
                        Call zsubLog(strLog$, ".QrReadCheck-NG(QrCodeReadFail),Ans:[" & lngAns& & "], Flag:[" & intNewDat% & "]", True)
                    End If

                    ' 読取完了要?ﾌﾗｸﾞをｾｯ?
                    lngAns& = zfunSetQRReadComp&(1, 0)

                    If lngAns& <> 0 Then
                        readLinkRelayData = blnResult
                        Exit Function
                    End If
                End If
            
            Else

                If intOldDat% = 2 Then
                    If g_clsDlg(E_RecoveryProcType.erpt_QrCode).StepStatus = E_RecoveryStepType.erst_WaitAnsLocal Then
                        ' Qr異常ﾌﾗｸﾞの立下りを?出した?はﾘｶﾊﾞ????????
                        g_clsDlg(E_RecoveryProcType.erpt_QrCode).AnsType = E_RecoveryAnsType.erat_SignalOff
                    End If
                End If

                ' 読取完了要?ﾌﾗｸﾞをﾘｾｯﾄ
                lngAns& = zfunSetQRReadComp&(0, 0)

                If lngAns& <> 0 Then
                    readLinkRelayData = blnResult
                    Exit Function
                End If
            End If
        End If
    End If
    
    ' Ins. 2015/10/26 by Y.Tanabe ***>
    ' QR?ーダー:IOSS社製
    If g_typSystemParam.typFunction.intQRReaderSupport = 1 Then
        '----------タイ?アップlog出力(ここから)----------
        strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"

        If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
            Call ServiceTimeUpWrite("fncIOSSRead Start", strTempMess1$ & " - " & strTempMess2$)
        End If

        strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"
        '----------タイ?アップlog出力log出力(ここまで)----------
        ' QR Code
        intIndex% = E_IOSSReadType.iossQRCode
        lngAns = fncIOSSRead(intIndex%, m_intIossReadStep(intIndex%), g_intTestIOSSReadReq(intIndex%))
        '----------タイ?アップlog出力(ここから)----------
        strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"

        If CheckWaitCountLong(m_lngServiceWatch(1), 30) > 0 Then
            Call ServiceTimeUpWrite("fncIOSSRead End", strTempMess1$ & " - " & strTempMess2$)
        End If

        strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(time$, "hhmmss") & "]"

        '----------タイ?アップlog出力log出力(ここまで)----------
        If lngAns <> 0 Then
            Call zsubLog("fncIOSSRead.", "Res:[" & lngAns & "], IOSSNo[QRCode]", True)
        End If
    
    End If
    
    ' WaferID 読取判定
    If g_typSystemParam.typFunction.intWaferIDReaderSupport <> 0 Then
        ' Wafer ID
        intIndex% = E_IOSSReadType.iossWaferID
        lngAns = fncIOSSRead(intIndex%, m_intIossReadStep(intIndex%), g_intTestIOSSReadReq(intIndex%))

        If lngAns <> 0 Then
            Call zsubLog("fncIOSSRead.", "Res:[" & lngAns & "], IOSSNo[WaferID]", True)
        End If
        
    End If
    
    ' FrameID 読取判定
    If g_typSystemParam.typFunction.intFrameIDReaderSupport <> 0 Then
        ' Frame ID
        intIndex% = E_IOSSReadType.iossFrameID
        lngAns = fncIOSSRead(intIndex%, m_intIossReadStep(intIndex%), g_intTestIOSSReadReq(intIndex%))

        If lngAns <> 0 Then
            Call zsubLog("fncIOSSRead.", "Res:[" & lngAns & "], IOSSNo[FrameID]", True)
        End If
    End If

    blnNewDat = fncGetPlErrorRecovery()

    If blnOldDat(5) <> blnNewDat Then
        ' 変化有り
        blnOldDat(5) = blnNewDat

        If blnNewDat = True Then
            ' エ?ー?カバ?表示要? ON
            g_clsDlg(E_RecoveryProcType.erpt_Peel).NgFlag = True
            
            ' Ins. 2015/11/04 by Y.Tanabe ***>
            If IsHostSupport() Then
                intCasNum% = GetStageLDCarrierNumber(E_StageKind.TurnTablePeel)
                intSltNum% = GetStageLDSlotNumber(E_StageKind.TurnTablePeel)
                intBatNo% = GetStageLDSlotNumber(E_StageKind.TurnTablePeel)
                intAxnPos% = E_LotSequenceAxn.elsa_WaitRecovPl
                intSetStat% = 1
                GoSub SetExecTiming
                Call g_clsEventCtrl.HostEvent_PeelStartPosDetectError(intCasNum%, intBatNo%, intSltNum%)
            
'                Call WriteTxt2("intCasNum%=" & intCasNum% & "intBatNo%=" & intBatNo% & "intSltNum%=" & intSltNum%) 'billy test
            End If

            ' <***
        Else

            If g_clsDlg(E_RecoveryProcType.erpt_Peel).StepStatus = E_RecoveryStepType.erst_WaitAnsLocal Then
                ' ﾋﾟｰﾙ異常ﾌﾗｸﾞの立下りを?出した?はﾘｶﾊﾞ????????
                g_clsDlg(E_RecoveryProcType.erpt_Peel).AnsType = E_RecoveryAnsType.erat_SignalOff
            End If
        End If
    End If
    
    ' ｳｪﾊｱﾗｲﾒﾝ???
    blnNewDat = fncGetWaferAlignmentErrorRecovery()

    If blnOldDat(4) <> blnNewDat Then
        ' 変化有り
        blnOldDat(4) = blnNewDat

        If blnNewDat = True Then
            g_clsDlg(E_RecoveryProcType.erpt_Wafer).NgFlag = True
            
            If IsHostSupport() Then
                intCasNum% = GetStageLDCarrierNumber(E_StageKind.Alignment)
                intSltNum% = GetStageLDSlotNumber(E_StageKind.Alignment)
                intBatNo% = GetStageLDSlotNumber(E_StageKind.Alignment)
                intAxnPos% = E_LotSequenceAxn.elsa_WaitRecovWf
                intSetStat% = 1
                GoSub SetExecTiming
                Call g_clsEventCtrl.HostEvent_WaferAlignmentError(intCasNum%, intBatNo%, intSltNum%)
            End If
            
        Else

            If g_clsDlg(E_RecoveryProcType.erpt_Wafer).StepStatus = E_RecoveryStepType.erst_WaitAnsLocal Then
                ' ｳｪ??c異常ﾌﾗｸﾞの立下りを?出した?はﾘｶﾊﾞ????????
                g_clsDlg(E_RecoveryProcType.erpt_Wafer).AnsType = E_RecoveryAnsType.erat_SignalOff
            End If
        End If
    End If
    
    ' ?置Auto がOffした?、?工画面を閉じる
    blnNewDat = fncGetAutoStartup()

    If blnOldDat(6) <> blnNewDat Then
        ' 変化有り
        blnOldDat(6) = blnNewDat

        If blnNewDat = False Then
            blnFindResult = fncGetFormLoaded("BarcodeReadForm")

            If blnFindResult Then

                ' ﾛｯﾄｲﾝｼｰｹﾝｽの強制解?ﾌﾗｸﾞをｾｯ?
                For intLp% = 1 To g_typSystemParam.typWaferMax.intPortCount%
                    lngAns& = fncSetLotStartStatus&(intLp%, E_LotSequenceAxn.elsa_EqManual, 1)

                    If lngAns& <> 0 Then
                        Call zsubLog(strLog$, "fncSetLotStartStatus:Ans:[" & lngAns& & "], CasNo:[" & intLp% & "]", True)
                    End If

                Next intLp%

                Call frmBarcodeRead.subWindowUnlock(True)
                Call frmBarcodeRead.subWindowClose
            End If
        End If
    End If
    
    ' Ins. 2015/10/14 by Y.Tanabe ***>
    Call subCheckSubstIDReaderAvailable
    ' <***
    
    ' Del. 2015/11/18 by Y.Tanabe ***> 不使用のため削?
    'strComMsg$ = "PCError"
    '' PC Error
    'lngPC_Addr& = 1011&
    'lngReadCount& = 1
    'With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
    '    ' RASｽﾃｰﾀ??????
    '    intWord% = fncRasStatusRead()
    '    If intWord% <> .RelayData%(lngPC_Addr&) Then
    '        .RelayData%(lngPC_Addr&) = intWord%
    '        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
    '        If Iret% <> 0 Then
    '            Exit Function
    '        End If
    '    End If
    'End With
    ' <***
    
    ' Ins. 2015/11/18 by Y.Tanabe ***>
    ' ?査?ニット判定画面表示
    Call subViewInspectUnit
    ' <***
    
    'add. 2013/12/06 K.Kimura OHT?グ追加(移動してきた) --->
    ' この場?が適さないときは、別の場?へ移動する
    If g_typSystemParam.typFunction.intOHTSupport <> 0 Then
        If g_clsOHT.fncProcess <> 0 Then
            Call zsubLog("", "g_clsOHT.fncProcess ", True)
            Exit Function
        End If
    End If

    '<--- add. 2013/12/06 K.Kimura OHT?グ追加(移動してきた)
    

    blnResult = True

    readLinkRelayData = blnResult
    
    
    ' 20230307 allen auto del CJPJ
    For intLp% = 1 To g_typSystemParam.typWaferMax.intPortCount%
    
        intPortKind% = g_typSystemParam.typLoadPort(intLp%).intPortKind%
        intPortGrp% = g_typSystemParam.typLoadPort(intLp%).intPortGroup%

        If intPortKind% = CInt(E_PortKind.LoadPort) Then
            
            blnCurr = Get_PortCarrierOff(intLp%)
            blnPrev = Get_PortCarrierOff(intLp%, E_PosState.eOld)
If Get_PortCarrierOff(intLp%) Then
            If blnCurr <> blnPrev Then
                If intLp = 1 Or intLp = 2 Then
                    Call ClearCJPJ(intLp%)
                    End If
'                    Call InitPRJobData
'                    Call InitCtrlJobData
' RFID clear 20230309
                    frmMonitorMain.lblCID(intLp% - 1).Caption = ""
                    NPort_RFID(intLp%) = ""
                End If
            End If
        End If
    Next intLp
    
    
    
    
    Exit Function
    
SetExecTiming:
    ' ﾎｽ??s要?ｾｯ?
    lngAns& = fncSetLotStartStatus&(intCasNum%, intAxnPos%, intSetStat%)

    If lngAns& <> 0 Then
        Call zsubLog(strLog$, "fncSetLotStartStatus:Ans:[" & lngAns& & "], CasNo:[" & intLp% & "], Status:[" & intSetStat% & "]", True)
    End If

    Return
End Function
'----------------------------------------------------------------------------

Private Function zfunSetQRReadComp(ByVal intSetOn As Integer, ByVal lngRes As Long) As Long
    Dim lngRet          As Long
    Dim lngPC_Addr      As Long
    Dim lngWriteCount   As Long
    Dim intBit          As Integer
    Dim intAns          As Integer

    lngRet& = -1
    lngWriteCount& = 1
    
    If g_typSystemParam.typFunction.intQRReaderSupport = 0 Then
        ' OMRON
        lngPC_Addr& = 1002
        intBit% = &H8000
    ElseIf g_typSystemParam.typFunction.intQRReaderSupport = 1 Then
        ' IOSS
        lngPC_Addr& = 1009
        If intSetOn <> 0 Then
            Select Case lngRes&
            Case 0      ' OK
                intBit = &H4000
            Case -1     ' QR Read Error
                intBit = &H8000
            End Select
        Else
            intBit = &H4000 Or &H8000
        End If
    End If
    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
        If intSetOn <> 0 Then
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
        Else
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
        End If
    End With
    intAns% = fncPLC_DynamicWrite%("", lngPC_Addr&, lngWriteCount&)
    lngRet& = intAns%

ExitFunc:
    zfunSetQRReadComp& = lngRet&

End Function

Private Function zfunSetPeelGapComp(ByVal blnSetOn As Boolean) As Long

    Dim lngRet      As Long
    Dim lngPC_Addr  As Long
    Dim lngReadCount As Long
    Dim intBit      As Integer
    Dim intAns      As Integer
    Dim strComMsg   As String
    
    lngRet& = -1
    strComMsg$ = "QrComp"

    ' PeelGap Complete
    lngPC_Addr& = 1009&
    lngReadCount& = 1
    intBit% = &H8
    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
        If blnSetOn Then
            ' Bit ON
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
        Else
            ' Bit OFF
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
        End If
    End With
    intAns% = fncPLC_DynamicWrite%(strComMsg$, lngPC_Addr&, lngReadCount&)
    
    lngRet& = intAns%

ExitFunc:
    zfunSetPeelGapComp& = lngRet&
End Function

' ---------------------------------------------------------------------------
' 関数名：fncRecoveryCancel
' 機  能：ｷｬﾝｾﾙ処理を行う
' 引  数：E_RecoveryProcType : 処理型列挙値
' 戻り値：結果 : 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Public Function fncRecoveryCancel(ByVal enmProcType As E_RecoveryProcType) As Long

    Dim blnAns      As Boolean
    Dim intAns      As Integer
    Dim lngAns      As Long
    Dim lngRet      As Long
    Dim strOpeE     As String
    Dim strOpeJ     As String
    Dim strFunction As String
    Dim strDummy    As String
    
    Call Err.Clear
    On Error GoTo ExitFunc

    lngRet = -1
    blnAns = True
    strOpeE$ = "The back to cassette execution."
    strOpeJ$ = "The back to cassette execution."     '' "カセット収納を実行しました"
    
    Call zsubGetRecoveryLogString(enmProcType, strFunction$, strDummy$)

    Select Case enmProcType
    Case E_RecoveryProcType.erpt_Peel
        ' ﾋﾟｰﾙｷｬﾝｾﾙ
        g_typWriteReq.blnPlErrBackReq = blnAns
        ' zfunDetectCarryOn へ移動
        lngAns& = SetCurPosStatus&(E_StageKind.TurnTablePeel, DEFP_WPS_22_NG_PEEL%)
        
    Case E_RecoveryProcType.erpt_QrCode
        ' QRｷｬﾝｾﾙ
        g_typWriteReq.blnQrErrBackReq = blnAns
        ' zfunDetectCarryOn へ移動
        lngAns& = SetCurPosStatus&(E_StageKind.TransferRobot, DEFP_WPS_10_NG_QRREAD%)
        
    ' Rep. 2015/11/04 by Y.Tanabe ***>
    'Case E_RecoveryProcType.erpt_Notch
    '    ' ﾉｯﾁ検出ｷｬﾝｾﾙ
    '    g_typWriteReq.blnNtchErrBackReq = blnAns
    '    ' zfunDetectCarryOn へ移動
    '    lngAns& = SetCurPosStatus&(E_StageKind.Alignment, DEFP_WPS_06_NG_LDALGN%)
    
    Case E_RecoveryProcType.erpt_Wafer
        ' ｳｪﾊ偏芯異常ｷｬﾝｾﾙ
        g_typWriteReq.blnAlignErrBackReq = blnAns
    
    Case E_RecoveryProcType.erpt_WaferID
        ' WaferIDｷｬﾝｾﾙ
        g_typWriteReq.blnWaferIDErrBackReq = blnAns
    
    Case E_RecoveryProcType.erpt_FrameID
        ' FrameIDｷｬﾝｾﾙ
        g_typWriteReq.blnFrameIDErrBackReq = blnAns
    ' <***
    Case Else
        lngRet& = -2
        GoTo ExitFunc
        
    End Select
    
    If lngAns& <> 0 Then
        ' ｽﾃｰﾀｽｾｯﾄ異常
        Call zsubLog("fncRecoveryCancel", "SetCurPosStatusNG:Ans:[" & lngAns& & "], Type:[" & enmProcType & "]", True)
    End If
    
    ' ｵﾍﾟﾛｸﾞ書込み
    If Not fncGetOnLineStat(True) Then
    
    intAns% = fncWriteOpLog%(strFunction$, strDummy$, strOpeE$, strOpeJ$, "0", _
                             GetCurrentLoginUserName$, intNowBilingalFlag%)
    
    
    
    
    
    End If
    
    lngRet& = 0
                             
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog("fncRecoveryCancel", "Ret:[" & lngRet& & "], TypeNum:[" & enmProcType & "]", blnAns)
    End If
    On Error GoTo 0
    fncRecoveryCancel& = lngRet&
End Function

' ---------------------------------------------------------------------------
' 関数名：fncRecoveryForce
' 機  能：続行処理を行う
' 引  数：E_RecoveryProcType : 処理型列挙値
' 戻り値：結果 : 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Public Function fncRecoveryForce(ByVal enmProcType As E_RecoveryProcType) As Long

    Dim blnAns      As Boolean
    Dim intAns      As Integer
    Dim lngAns      As Long
    Dim lngRet      As Long
    Dim strOpeE     As String
    Dim strOpeJ     As String
    Dim strFunction As String
    Dim strDummy    As String
    
    Call Err.Clear
    On Error GoTo ExitFunc

    lngRet = -1
    blnAns = True
    strOpeE$ = "The force continue execution."
    strOpeJ$ = "The force continue execution."    '''"強制続行を実行しました"
    
    Call zsubGetRecoveryLogString(enmProcType, strFunction$, strDummy$)

    Select Case enmProcType
    Case E_RecoveryProcType.erpt_Peel
        ' ﾋﾟｰﾙｽｷｯﾌﾟ
        g_typWriteReq.blnPlErrContinueReq = blnAns
        ' zfunDetectCarryOn へ移動
        lngAns& = SetCurPosStatus&(E_StageKind.TurnTablePeel, DEFP_WPS_21_SKIP_PEEL%)
    
    Case E_RecoveryProcType.erpt_QrCode
        ' QRｽｷｯﾌﾟ
        g_typWriteReq.blnQrErrContinueReq = blnAns
        ' zfunDetectCarryOn へ移動
        lngAns& = SetCurPosStatus&(E_StageKind.TransferRobot, DEFP_WPS_09_SKIP_QRREAD%)
    
    ' Rep. 2015/11/04 by Y.Tanabe ***>
    'Case E_RecoveryProcType.erpt_Notch
    '    ' ﾉｯﾁ検出ｽｷｯﾌﾟ
    '    g_typWriteReq.blnNtchErrContinueReq = blnAns
    '    ' zfunDetectCarryOn へ移動
    '    lngAns& = SetCurPosStatus&(E_StageKind.Alignment, DEFP_WPS_05_SKIP_LDALGN%)
    
    Case E_RecoveryProcType.erpt_Wafer
        ' ｳｪﾊ偏芯異常ｽｷｯﾌﾟ
        g_typWriteReq.blnAlignErrContinueReq = blnAns
        
    Case E_RecoveryProcType.erpt_WaferID
        ' WaferID検出ｽｷｯﾌﾟ
        g_typWriteReq.blnWaferIDErrContinueReq = blnAns
    
    Case E_RecoveryProcType.erpt_FrameID
        ' FrameID検出ｽｷｯﾌﾟ
        g_typWriteReq.blnFrameIDErrContinueReq = blnAns
    ' <***
    Case Else
        lngRet& = -2
        GoTo ExitFunc
            
    End Select
    
    If lngAns& <> 0 Then
        ' ｽﾃｰﾀｽｾｯﾄ異常
        Call zsubLog("fncRecoveryCancel", "SetCurPosStatusNG:Ans:[" & lngAns& & "], Type:[" & enmProcType & "]", True)
    End If
    
    ' ｵﾍﾟﾛｸﾞ書込み
    If Not fncGetOnLineStat(True) Then
        intAns% = fncWriteOpLog%(strFunction$, strDummy$, strOpeE$, strOpeJ$, "0", _
                             GetCurrentLoginUserName$, intNowBilingalFlag%)
    End If
    
    If lngAns& <> 0 Then
        lngRet& = -3
        
    End If
    lngRet& = 0
                             
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog("fncRecoveryForce", "Ret:[" & lngRet& & "], TypeNum:[" & enmProcType & "]", blnAns)
    End If
    On Error GoTo 0
    fncRecoveryForce& = lngRet&
End Function

' ---------------------------------------------------------------------------
' 関数名：fncRecoveryRetry
' 機  能：ﾘﾄﾗｲ処理を行う
' 引  数：E_RecoveryProcType : 処理型列挙値
' 戻り値：結果 : 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Public Function fncRecoveryRetry(ByVal enmProcType As E_RecoveryProcType) As Long

    Dim blnAns      As Boolean
    Dim intAns      As Integer
    Dim lngAns      As Long
    Dim lngRet      As Long
    Dim strOpeE     As String
    Dim strOpeJ     As String
    Dim strFunction As String
    Dim strDummy    As String
    
    Call Err.Clear
    On Error GoTo ExitFunc

    lngRet& = -1
    blnAns = True
    strOpeE$ = "The retry continue execution."
    strOpeJ$ = "The retry continue execution."     ''''"再試行を実行しました"
    
    Call zsubGetRecoveryLogString(enmProcType, strFunction$, strDummy$)

    Select Case enmProcType
    Case E_RecoveryProcType.erpt_Peel
        ' ﾋﾟｰﾙﾘﾄﾗｲ
        g_typWriteReq.blnPlErrRetryReq = blnAns
        
    Case E_RecoveryProcType.erpt_QrCode
        ' QRﾘﾄﾗｲ
        g_typWriteReq.blnQrErrRetryReq = blnAns
                    
    ' Rep. 2015/11/04 by Y.Tanabe ***>
    'Case E_RecoveryProcType.erpt_Notch
    '    ' ﾉｯﾁ検出ﾘﾄﾗｲ
    '    g_typWriteReq.blnNtchErrRetryReq = blnAns
    
    Case E_RecoveryProcType.erpt_Wafer
        ' ｳｪﾊ偏芯異常ﾘﾄﾗｲ
        g_typWriteReq.blnAlignErrRetryReq = blnAns
    
    Case E_RecoveryProcType.erpt_WaferID
        ' WaferIDﾘﾄﾗｲ
        g_typWriteReq.blnWaferIDErrRetryReq = blnAns
    
    Case E_RecoveryProcType.erpt_FrameID
        ' FrameIDﾘﾄﾗｲ
        g_typWriteReq.blnFrameIDErrRetryReq = blnAns
    ' <***
    Case Else
        lngRet& = -2
        GoTo ExitFunc
        
    End Select
    
    If lngAns& <> 0 Then
        ' ｽﾃｰﾀｽｾｯﾄ異常
        Call zsubLog("fncRecoveryCancel", "SetCurPosStatusNG:Ans:[" & lngAns& & "], Type:[" & enmProcType & "]", True)
    End If
    
    ' ｵﾍﾟﾛｸﾞ書込み
    If Not fncGetOnLineStat(True) Then
        intAns% = fncWriteOpLog%(strFunction$, strDummy$, strOpeE$, strOpeJ$, "0", _
                             GetCurrentLoginUserName$, intNowBilingalFlag%)
    End If

    lngRet& = 0
                             
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog("fncRecoveryRetry", "Ret:[" & lngRet& & "], TypeNum:[" & enmProcType & "]", blnAns)
    End If
    On Error GoTo 0
    fncRecoveryRetry& = lngRet&
End Function

' ---------------------------------------------------------------------------
' 関数名：zsubGetRecoveryLogString
' 機  能：ﾘｶﾊﾞﾘ処理のﾛｸﾞ用文字列の取得
' 引  数：E_RecoveryProcType : 処理型列挙値
' 　  　：String : 英語文字列
' 　  　：String : 日本語文字列
' ---------------------------------------------------------------------------
Private Sub zsubGetRecoveryLogString(ByVal enmProcType As E_RecoveryProcType, _
                                     ByRef strFunction As String, _
                                     ByRef strDummy As String)
    strFunction$ = ""
    strDummy$ = ""
    
    If enmProcType = E_RecoveryProcType.erpt_Peel Then
        strFunction$ = "Wafer edge recovery."
        strDummy$ = "Peel start position abnormal recovery"
        
    ElseIf enmProcType = E_RecoveryProcType.erpt_QrCode Then
        strFunction$ = "QR code read recovery."
        strDummy$ = "QR code reading abnormal recovery"
    
    ElseIf enmProcType = E_RecoveryProcType.erpt_Wafer Then
        strFunction$ = "Wafer deflection recovery."
        strDummy$ = "Wafer eccentricity error recovery"
    
    ' Rep. 2015/10/11 by Y.Tanabe ***>
    'ElseIf enmProcType = E_RecoveryProcType.erpt_Notch Then
    '    strFunction$ = "Notch detection error recovery."
    '    strDummy$ = "Notch detection abnormal recovery"
    
    ElseIf enmProcType = E_RecoveryProcType.erpt_WaferID Then
        strFunction$ = "Wafer ID recovery."
        strDummy$ = "Wafer ID abnormal recovery"
        
    ElseIf enmProcType = E_RecoveryProcType.erpt_FrameID Then
        strFunction$ = "Frame ID recovery."
        strDummy$ = "Frame ID abnormal recovery"
    ' <***
    Else
        ' LOG
        Exit Sub
    End If
    
End Sub

' LinkRelayData書込処理
Private Function writeLinkRelayData() As Boolean

    Dim blnResult       As Boolean
    Dim Iret            As Integer
    Dim intBit          As Integer
    Dim intMax          As Integer
    Dim intLp           As Integer
    Dim lngAddr         As Long
    Dim lngReadCount    As Long
    Dim lngAns          As Long
    Dim lngARWAddr      As Long
    Dim strComMsg       As String
    
'<--- ins. 2018/12/11 J.Hsieh
    blnResult = False
    lngAddr& = 1003&
    intBit = &H0
    If g_typWriteReq.blnAllClearReqTape = True Then
            With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) And intBit
            blnResult = True
        End With
        g_typWriteReq.blnAllClearReqTape = False
    End If
    
    lngAddr& = 1003&
    intBit% = &H10
    If g_typWriteReq.blnTapeLengthReset = True Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnTapeLengthReset = False
        ' Bit OFF request
        g_typWriteReq.blnAllClearReqTape = True
    End If
    
    If blnResult = True Then
        lngReadCount& = 1
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngAddr&, lngReadCount&)
        If Iret% <> 0 Then
            writeLinkRelayData = False
            Exit Function
        End If
    End If
' --->
    
    ' 書込要求
    blnResult = False
    lngAddr& = 1000&
    strComMsg$ = "SwOff"
    
    If g_typWriteReq.blnAllClearReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) And &HD
            blnResult = True
        End With
        g_typWriteReq.blnAllClearReq = False
    End If
    
    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
         If IsOfflineState() And g_intOldLineMode% <> 0 Then
            ' Local Bit OFF
                        intBit% = &H2
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) And (Not (intBit%))

            ' Remote Bit OFF
                        intBit% = &H4
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) And (Not (intBit%))
            g_intOldLineMode% = 0
            blnResult = True
            
        ElseIf IsOnlineLocalState() And g_intOldLineMode% <> 1 Then
            ' Remote Bit OFF
            intBit% = &H4
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) And (Not (intBit%))
    
            ' Local Bit ON
            intBit% = &H2
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            g_intOldLineMode% = 1
            blnResult = True
            
        ElseIf IsOnlineRemoteState() And g_intOldLineMode% <> 2 Then
            ' Local Bit OFF
            intBit% = &H2
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) And (Not (intBit%))
    
            ' Remote Bit ON
            intBit% = &H4
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            g_intOldLineMode% = 2
            blnResult = True
    
        End If
    End With

    strComMsg$ = "SwOn"
    intBit% = &H10
    If g_typWriteReq.blnAutoRunReq Then     ' 自動起動要求
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnAutoRunReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClearReq = True
    End If
    intBit% = &H20
    If g_typWriteReq.blnEqInitReq Then      ' 装置初期化要求
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnEqInitReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClearReq = True
    End If
    ' Ins. 2015/11/13 by Y.Tanabe ***>
    intBit% = &H40
    If g_typWriteReq.blnHostStopReq Then  ' 装置停止要求
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnHostStopReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClearReq = True
    End If
    intBit% = &H80
    If g_typWriteReq.blnHostPauseReq Then  ' 装置一時停止要求
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnHostPauseReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClearReq = True
    End If
    ' <***
    intBit% = &H100
    If g_typWriteReq.blnAlarmResetReq Then  ' ｱﾗｰﾑﾘｾｯﾄ要求
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnAlarmResetReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClearReq = True
    End If
    intBit% = &H200
    If g_typWriteReq.blnBuzzerStopReq Then  ' ﾌﾞｻﾞｰﾘｾｯﾄ要求
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnBuzzerStopReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClearReq = True
    End If
    intBit% = &H400
    If g_typWriteReq.blnTapeSwReq Then      ' ﾃｰﾌﾟｵﾝｽｲｯﾁ要求
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnTapeSwReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClearReq = True
    End If
    intBit% = &H800
    If g_typWriteReq.blnHostStopReq Then    ' ﾎｽﾄ停止要求
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnHostStopReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClearReq = True
    End If
    intBit% = &H1000
    If g_typWriteReq.blnHostSgnlResetReq Then    ' ｼｸﾞﾅﾙﾀﾜｰ制御解除要求
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnHostSgnlResetReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClearReq = True
    End If
    
    intBit% = &H2000
    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
        If IsHostSupport() Then
            If m_lngEstablishStatus <> g_clsSemiControl.SessionCtrl.Status_Connect Then
                If g_clsSemiControl.SessionCtrl.Status_Connect = E_SessionConnectStatus.eSCS_Connected Then
                    ' Establish Bit ON
                    .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
                    blnResult = True
                Else
                    ' Establish Bit OFF
                    .RelayData%(lngAddr&) = .RelayData%(lngAddr&) And (Not (intBit%))
                    blnResult = True
                End If
                m_lngEstablishStatus = g_clsSemiControl.SessionCtrl.Status_Connect
            End If
        
        Else
            ' Establish Bit OFF
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) And (Not (intBit%))
            blnResult = True
        End If
    End With

    ' TEST画面
    intBit% = &H4000
    If g_typWriteReq.blnCountResetReq Then ' ｶｳﾝﾀﾘｾｯﾄ
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnCountResetReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClearReq = True
    End If
    
    '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''

    ' Ins. 2015/12/01 by Y.Tanabe ***>
    intBit% = &H8000
    If g_typWriteReq.blnHostResumeReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnHostResumeReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClearReq = True
    End If
    ' <***

    If blnResult Then
        lngReadCount& = 1
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngAddr&, lngReadCount&)
        If Iret% <> 0 Then
            writeLinkRelayData = False
            Exit Function
        End If
    End If

    blnResult = False
    lngAddr& = 1001&
    strComMsg$ = "PLCReqOff"
    If g_typWriteReq.blnAllClear2Req Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) And &HFF00
            blnResult = True
        End With
        g_typWriteReq.blnAllClear2Req = False
    End If

    strComMsg$ = "PLCReqOn"
    intBit% = &H1
    If g_typWriteReq.blnStart1Req Then      ' 新規着工要求(1Cas)
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnStart1Req = False
    End If
    intBit% = &H2
    If g_typWriteReq.blnStart2Req Then      ' 新規着工要求(2Cas)
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnStart2Req = False
    End If
    
    intBit% = &H4
    If g_typWriteReq.blnRestartReq Then     ' 継続着工要求
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnRestartReq = False
    End If
    intBit% = &H8
    If g_typWriteReq.blnStart3Req Then      ' 払出着工要求
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnStart3Req = False
    End If
    intBit% = &H10
    If g_typWriteReq.blnNumError1Req Then   ' 新規着工枚数不一致(1Cas)
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnNumError1Req = False
    End If
    intBit% = &H20
    If g_typWriteReq.blnNumError2Req Then   ' 新規着工枚数不一致(2Cas)
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnNumError2Req = False
    End If
    
    intBit% = &H40
    If g_typWriteReq.blnCancel1Req Then     ' ｷｬﾝｾﾙ要求(1Cas)
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnCancel1Req = False
    End If
    intBit% = &H80
    If g_typWriteReq.blnCancel2Req Then     ' ｷｬﾝｾﾙ要求(2Cas)
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnCancel2Req = False
    End If
    
    If blnResult Then
        lngReadCount& = 1
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngAddr&, lngReadCount&)
        If Iret% <> 0 Then
            writeLinkRelayData = False
            Exit Function
        End If
    End If
    
    '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    
    blnResult = False
    lngAddr& = 1002&
    strComMsg$ = "QrSetComp"
    intBit% = &H8000
    If g_typWriteReq.blnQrCompleteReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnQrCompleteReq = False
    End If
    If blnResult Then
        lngReadCount& = 1
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngAddr&, lngReadCount&)
        If Iret% <> 0 Then
            writeLinkRelayData = False
            Exit Function
        End If
    End If
    
    
    '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    
    strComMsg$ = "DataClearSetOff"
    If g_typWriteReq.blnDataClearRstReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) And &HDFFF
            blnResult = True
        End With
        g_typWriteReq.blnDataClearRstReq = False
    End If
    
    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    
    strComMsg$ = "DataClearSetOn"
    intBit% = &H2000                  ' DataClear
    If g_typWriteReq.blnDataClearSetReq Then
    
        ' シーケンスステップクリア
        Call ClearSeqAllStep
    
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnDataClearSetReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnDataClearRstReq = True
    End If
    
    If blnResult Then
        lngReadCount& = 1
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngAddr&, lngReadCount&)
        If Iret% <> 0 Then
            writeLinkRelayData = False
            Exit Function
        End If
    End If
    
    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    
    blnResult = False
    lngAddr& = 1003&
    strComMsg$ = "ErrSwOff"
    If g_typWriteReq.blnAllClear3Req Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) And &H1FF0
            blnResult = True
        End With
        g_typWriteReq.blnAllClear3Req = False
    End If

    strComMsg$ = "ErrSwOn"
    intBit% = &H1
    If g_typWriteReq.blnErrRetryReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            Call fncSetAlarmID(CInt(g_typWriteReq.lngErrRecoverALID&))
            blnResult = True
        End With
        g_typWriteReq.blnErrRetryReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear3Req = True
    End If
    intBit% = &H2
    If g_typWriteReq.blnErrContinueReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            Call fncSetAlarmID(CInt(g_typWriteReq.lngErrRecoverALID&))
            blnResult = True
        End With
        g_typWriteReq.blnErrContinueReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear3Req = True
    End If
    intBit% = &H4
    If g_typWriteReq.blnErrForceReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            Call fncSetAlarmID(CInt(g_typWriteReq.lngErrRecoverALID&))
            blnResult = True
        End With
        g_typWriteReq.blnErrForceReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear3Req = True
    End If
    intBit% = &H8
    If g_typWriteReq.blnErrStopReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            Call fncSetAlarmID(CInt(g_typWriteReq.lngErrRecoverALID&))
            blnResult = True
        End With
        g_typWriteReq.blnErrStopReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear3Req = True
    End If
        
    If blnResult Then
        lngReadCount& = 1
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngAddr&, lngReadCount&)
        If Iret% <> 0 Then
            writeLinkRelayData = False
            Exit Function
        End If
    End If
    
    '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    '
    blnResult = False
    lngAddr& = 1004&
    strComMsg$ = "QrErrOff"             ' Qrｺｰﾄﾞｴﾗｰﾘｾｯﾄ
    If g_typWriteReq.blnAllClear4Req Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) And &HFFF8
            blnResult = True
        End With
        g_typWriteReq.blnAllClear4Req = False
    End If
    '
    strComMsg$ = "QrErrOn"
    intBit% = &H1                       ' QRｺｰﾄﾞ ﾘﾄﾗｲ
    If g_typWriteReq.blnQrErrRetryReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnQrErrRetryReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear4Req = True
    End If
    intBit% = &H2                       ' QRｺｰﾄﾞ 続行
    If g_typWriteReq.blnQrErrContinueReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnQrErrContinueReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear4Req = True
    End If
    intBit% = &H4                       ' QRｺｰﾄﾞ ｶｾｯﾄ収納
    If g_typWriteReq.blnQrErrBackReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnQrErrBackReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear4Req = True
    End If
    '
    ' Rep. 2015/10/11 by Y.Tanabe ***>
    'strComMsg$ = "NtchErrOff"           ' ﾉｯﾁ検出ｴﾗｰﾘｾｯﾄ
    'If g_typWriteReq.blnAllClear5Req Then
    '    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
    '        ' Bit OFF
    '         .RelayData%(lngAddr&) = .RelayData%(lngAddr&) And &HFFC7
    '        blnResult = True
    '    End With
    '    g_typWriteReq.blnAllClear5Req = False
    'End If
    ''
    'strComMsg$ = "NtchErrOn"
    'intBit% = &H8                       ' ﾉｯﾁ検出 ﾘﾄﾗｲ
    'If g_typWriteReq.blnNtchErrRetryReq Then
    '    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
    '        ' Bit ON
    '        .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
    '        blnResult = True
    '    End With
    '    g_typWriteReq.blnNtchErrRetryReq = False
    '    ' 1ｼｮｯﾄ
    '    g_typWriteReq.blnAllClear5Req = True
    'End If
    'intBit% = &H10                      ' ﾉｯﾁ検出 続行
    'If g_typWriteReq.blnNtchErrContinueReq Then
    '    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
    '        ' Bit ON
    '        .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
    '        blnResult = True
    '    End With
    '    g_typWriteReq.blnNtchErrContinueReq = False
    '    ' 1ｼｮｯﾄ
    '    g_typWriteReq.blnAllClear5Req = True
    'End If
    'intBit% = &H20                      ' ﾉｯﾁ検出 ｶｾｯﾄ収納
    'If g_typWriteReq.blnNtchErrBackReq Then
    '    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
    '        ' Bit ON
    '        .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
    '        blnResult = True
    '    End With
    '    g_typWriteReq.blnNtchErrBackReq = False
    '    ' 1ｼｮｯﾄ
    '    g_typWriteReq.blnAllClear5Req = True
    'End If
    strComMsg$ = "ALErrOff"           ' ｳｪﾊ偏芯ｴﾗｰﾘｾｯﾄ
    If g_typWriteReq.blnAllClear5Req Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
             .RelayData%(lngAddr&) = .RelayData%(lngAddr&) And &HFFC7
            blnResult = True
        End With
        g_typWriteReq.blnAllClear5Req = False
    End If
    '
    strComMsg$ = "ALErrOn"
    intBit% = &H8                       ' ｳｪﾊ偏芯 ﾘﾄﾗｲ
    If g_typWriteReq.blnAlignErrRetryReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnAlignErrRetryReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear5Req = True
    End If
    intBit% = &H10                      ' ｳｪﾊ偏芯 続行
    If g_typWriteReq.blnAlignErrContinueReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnAlignErrContinueReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear5Req = True
    End If
    intBit% = &H20                      ' ｳｪﾊ偏芯 ｶｾｯﾄ収納
    If g_typWriteReq.blnAlignErrBackReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnAlignErrBackReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear5Req = True
    End If
    ' <***
    '
    strComMsg$ = "PlErrOff"             ' ﾋﾟｰﾙ部ｴﾗｰﾘｾｯﾄ
    If g_typWriteReq.blnAllClear6Req Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) And &HFE3F
            blnResult = True
        End With
        g_typWriteReq.blnAllClear6Req = False
    End If
    '
    strComMsg$ = "PlErrOn"
    intBit% = &H40                      ' ﾋﾟｰﾙ部 ﾘﾄﾗｲ
    If g_typWriteReq.blnPlErrRetryReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnPlErrRetryReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear6Req = True
    End If
    intBit% = &H80                      ' ﾋﾟｰﾙ部 続行
    If g_typWriteReq.blnPlErrContinueReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnPlErrContinueReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear6Req = True
    End If
    intBit% = &H100                     ' ﾋﾟｰﾙ部 ｶｾｯﾄ収納
    If g_typWriteReq.blnPlErrBackReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnPlErrBackReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear6Req = True
    End If
    
    ' Ins. 2015/10/26 by Y.Tanabe ***>
    strComMsg$ = "WaferIDErrOff"             ' WaferIDｴﾗｰﾘｾｯﾄ
    If g_typWriteReq.blnAllClear11Req Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) And &HF1FF
            blnResult = True
        End With
        g_typWriteReq.blnAllClear11Req = False
    End If
    '
    strComMsg$ = "WaferIDErrOn"
    intBit% = &H200                      ' WaferID ﾘﾄﾗｲ
    If g_typWriteReq.blnWaferIDErrRetryReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnWaferIDErrRetryReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear11Req = True
    End If
    intBit% = &H400                      ' WaferID 続行
    If g_typWriteReq.blnWaferIDErrContinueReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnWaferIDErrContinueReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear11Req = True
    End If
    intBit% = &H800                     ' WaferID ｶｾｯﾄ収納
    If g_typWriteReq.blnWaferIDErrBackReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnWaferIDErrBackReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear11Req = True
    End If
    
    strComMsg$ = "FrameIDErrOff"             ' FrameIDｴﾗｰﾘｾｯﾄ
    If g_typWriteReq.blnAllClear12Req Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) And &HFFF
            blnResult = True
        End With
        g_typWriteReq.blnAllClear12Req = False
    End If
    '
    strComMsg$ = "FrameIDErrOn"
    intBit% = &H1000                      ' FrameID ﾘﾄﾗｲ
    If g_typWriteReq.blnFrameIDErrRetryReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnFrameIDErrRetryReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear12Req = True
    End If
    intBit% = &H2000                      ' FrameID 続行
    If g_typWriteReq.blnFrameIDErrContinueReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnFrameIDErrContinueReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear12Req = True
    End If
    intBit% = &H4000                     ' FrameID ｶｾｯﾄ収納
    If g_typWriteReq.blnFrameIDErrBackReq Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnFrameIDErrBackReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear12Req = True
    End If
    ' <***
    If blnResult Then
        lngReadCount& = 1
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngAddr&, lngReadCount&)
        If Iret% <> 0 Then
            writeLinkRelayData = False
            Exit Function
        End If
    End If
    
    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    '
    blnResult = False
    lngAddr& = 1005&
    strComMsg$ = "SgnlTwrOff"                   ' ｼｸﾞﾅﾙﾀﾜｰ部ﾘｾｯﾄ
    If g_typWriteReq.blnAllClear7Req Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) And &HC000
            blnResult = True
        End With
        g_typWriteReq.blnAllClear7Req = False
    End If
    '
    strComMsg$ = "SgnlTwrReq"
    
    intBit% = &H1
    If g_typWriteReq.blnSgnlBuzOnReq Then       ' ﾎｽﾄﾌﾞｻﾞｰ要求
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnSgnlBuzOnReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear7Req = True
    End If
    intBit% = &H4
    If g_typWriteReq.blnSgnlRedOnReq Then       ' ﾎｽﾄ赤灯要求
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnSgnlRedOnReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear7Req = True
    End If
    intBit% = &H10
    If g_typWriteReq.blnSgnlRedOffReq Then      ' ﾎｽﾄ赤消要求
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnSgnlRedOffReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear7Req = True
    End If
    intBit% = &H20
    If g_typWriteReq.blnSgnlYelOnReq Then       ' ﾎｽﾄ黄灯要求
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnSgnlYelOnReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear7Req = True
    End If
    intBit% = &H80
    If g_typWriteReq.blnSgnlYelOffReq Then      ' ﾎｽﾄ黄消要求
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnSgnlYelOffReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear7Req = True
    End If
    intBit% = &H100
    If g_typWriteReq.blnSgnlGrnOnReq Then       ' ﾎｽﾄ緑灯要求
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnSgnlGrnOnReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear7Req = True
    End If
    intBit% = &H400
    If g_typWriteReq.blnSgnlGrnOffReq Then      ' ﾎｽﾄ緑消要求
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnSgnlGrnOffReq = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClear7Req = True
    End If
        
    If blnResult Then
        lngReadCount& = 1
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngAddr&, lngReadCount&)
        If Iret% <> 0 Then
            writeLinkRelayData = False
            Exit Function
        End If
    End If
    
    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    
    ' Ins. 2015/12/04 by Y.Tanabe ***>
    blnResult = False
    lngAddr& = 1010&
    strComMsg$ = "IDAnsClear"
    If g_typWriteReq.blnAllClearIDAns Then
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) And &HC000
            blnResult = True
        End With
        g_typWriteReq.blnAllClearIDAns = False
    End If
    '
    strComMsg$ = "IDAnsReq"
    intBit% = &H1
    If g_typWriteReq.blnQRCodeOK Then   ' QR OK
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnQRCodeOK = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClearIDAns = True
    End If
    
    intBit% = &H2
    If g_typWriteReq.blnQRCodeNG Then   ' QR NG
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnQRCodeNG = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClearIDAns = True
    End If
    
    intBit% = &H4
    If g_typWriteReq.blnQRCodeMatchNG Then   ' QR Matching NG
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnQRCodeMatchNG = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClearIDAns = True
    End If
    
    intBit% = &H8
    If g_typWriteReq.blnWaferIDOK Then   ' WaferID OK
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnWaferIDOK = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClearIDAns = True
    End If
    
    intBit% = &H10
    If g_typWriteReq.blnWaferIDNG Then   ' WaferID NG
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnWaferIDNG = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClearIDAns = True
    End If
    
    intBit% = &H20
    If g_typWriteReq.blnWaferIDMatchNG Then   ' WaferID Matching NG
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnWaferIDMatchNG = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClearIDAns = True
    End If
    
    intBit% = &H40
    If g_typWriteReq.blnFrameIDOK Then   ' FrameID OK
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnFrameIDOK = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClearIDAns = True
    End If
    
    intBit% = &H80
    If g_typWriteReq.blnFrameIDNG Then   ' FrameID NG
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnFrameIDNG = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClearIDAns = True
    End If
    
    intBit% = &H100
    If g_typWriteReq.blnFrameIDMatchNG Then   ' FrameID Matching NG
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnFrameIDMatchNG = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClearIDAns = True
    End If
    
    intBit% = &H200
    If g_typWriteReq.blnFrameIDHostCheck Then   ' ホスト照合中
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
            blnResult = True
        End With
        g_typWriteReq.blnFrameIDHostCheck = False
        ' 1ｼｮｯﾄ
        g_typWriteReq.blnAllClearIDAns = True
    End If
    
    If blnResult Then
        lngReadCount& = 1
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngAddr&, lngReadCount&)
        If Iret% <> 0 Then
            writeLinkRelayData = False
            Exit Function
        End If
    End If
    
    '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    ' <***
    
    ' データ書き込み許可取得
    If fncGetDataEntOK() = True Then
        ' ステータス書き込み(メンテナンス機能)
        If fncSetStageStatusDat(g_typWriteReq.intSetStageStatusReq%, g_typWriteReq.intSetStageStatusReqD1%, g_typWriteReq.intSetStageStatusReqD2%) = False Then
            writeLinkRelayData = False
            Exit Function
        End If
        
        ' Ins. 2015/12/08 by Y.Tanabe ***>
        If fncSetDataMoveDat(g_typWriteReq.intSetDataMoveReq%, g_typWriteReq.intSetReqSource%, g_typWriteReq.intSetReqDestination%) = False Then
            writeLinkRelayData = False
            Exit Function
        End If
        ' <***

        ' ﾃｨｰﾁﾝｸﾞﾃﾞｰﾀ書込
        If fncSetTeachingDat(g_typWriteReq.intSetTeachingReq%) = False Then
            writeLinkRelayData = False
            Exit Function
        End If

         ' ﾊﾟﾗﾒｰﾀ書込
        If fncSetParameterDat(g_typWriteReq.intSetParameterReq%) = False Then
            writeLinkRelayData = False
            Exit Function
        End If

        ' ﾊﾟﾗﾒｰﾀ(ﾀｲﾏ)書込
        If fncSetParaTimerDat(g_typWriteReq.intSetParaTimerReq%) = False Then
            writeLinkRelayData = False
            Exit Function
        End If

        ' ﾚｼﾋﾟﾃﾞｰﾀ書込
        If fncSetRecipeDat(g_typWriteReq.intSetRecipeReq%) = False Then
            writeLinkRelayData = False
            Exit Function
        End If
        
        ' ｼｽﾃﾑﾊﾟﾗﾒｰﾀ書込
        If fncSetSysParaDat(g_typWriteReq.intSetSysParaReq%) = False Then
            writeLinkRelayData = False
            Exit Function
        End If
        
    End If
    
   
    ' PLC要求処理
    ' PCｱﾗｰﾑﾘｾｯﾄ要求処理
    If fncPCAlarmClear(g_typWriteReq.intPCAlarmClearReq%) = False Then
        writeLinkRelayData = False
        Exit Function
    End If
    
    '  ﾚｰｻﾞ出力測定要求処理
    If fncSetLeaserPowerCheck(g_typWriteReq.intSetLsrPowerCheckReq%) = False Then
        writeLinkRelayData = False
        Exit Function
    End If
    
    ' ﾚｰｻﾞﾌｧｲﾙｾｯﾄ要求処理
    If fncSetPLCLeazerFileDat(g_typWriteReq.intSetPLCLeazerFileReq%) = False Then
        writeLinkRelayData = False
        Exit Function
    End If

    ' ﾚｰｻﾞｰﾃﾞｰﾀﾌｨｰﾄﾞﾊﾞｯｸ処理
    If Not fncSetPLCLaserFeedback(g_typWriteReq.intSetPLCLaserFeedback%) Then
        writeLinkRelayData = False
        Exit Function
    End If

    ' 搬送供給ﾛﾎﾞｯﾄ ﾚｼﾋﾟﾃﾞｰﾀｾｯﾄ要求処理
    If fncSetPLCRobtRecipeDat(g_typWriteReq.intSetPLCRobtRecipeReq%) = False Then
        writeLinkRelayData = False
        Exit Function
    End If
    
    ' Ins. 2015/11/26 by Y.Tanabe ***>
    ' 履歴データ保存
    Call fncGetALStageHistorySaveData(g_typWriteReq.intALHistorySaveIndex%)
    Call fncGetLaserStageHistorySaveData(g_typWriteReq.intLSHistorySaveIndex%)
    Call fncGetPeelStageHistorySaveData(g_typWriteReq.intPLHistorySaveIndex%)
    ' <***
    
    ' Ins. 2015/12/01 by Y.Tanabe ***>
    Call subClearALLWafeProcSlotReportReq(g_typWriteReq.intCJAllClearIndex%)
    ' <***
    
    ' Del. 2015/11/19 by Y.Tanabe ***>
    '' IR Lamp読取要求処理
    'If fncGetPLCIRLampDat(g_typWriteReq.intGetPLCIRLampDatReq%) = False Then
    '    writeLinkRelayData = False
    '    Exit Function
    'End If
    '
    '' 圧力読取要求処理
    'If fncGetPLCPressureDat(g_typWriteReq.intGetPLCPressureDatReq%) = False Then
    '    writeLinkRelayData = False
    '    Exit Function
    'End If
    ' <***
    
    ' Del. 2015/11/19 by Y.Tanabe ***> LinkMapのエリア削除のため不要
    '' TAIKO厚み測定値読取要求
    'If fncGetPLCThicknessDat(g_typWriteReq.intGetPLCThicknessDatReq) = False Then
    '    writeLinkRelayData = False
    '    Exit Function
    'End If
    ' <***
    
    ' 基板動作指示変更要求
    If fncChangeWaferTakeoutReq(g_typWriteReq.intSetWaferOutChgReq%, g_typWriteReq.intSetWaferOutChgIndex%) = False Then
        writeLinkRelayData = False
        Exit Function
    End If
    
    ' 基板動作報告ｴﾘｱ初期化要求
    If fncClearWafeProcSlotReportReq(g_typWriteReq.intSetWaferRptClearReq%, g_typWriteReq.intSetWaferClearIndex%) = False Then
        writeLinkRelayData = False
        Exit Function
    End If
    
    '    'akliu20241025 insert function in writeLinkRelayData
    If fncSetPLC_CCD_File(g_typWriteReq.intSetPLC_CCD_FileReq%) = False Then
        writeLinkRelayData = False
        Exit Function
    End If
    
    
    Call zsubLogStatusWrite
    
    ' ﾒﾝﾃﾅﾝｽﾓｰﾄﾞ中
    If g_intEQMode = 1 Then
        ' ﾃｨｰﾁﾝｸﾞﾃﾞｰﾀ読取要求処理
        If fncSetPLCTeachingDat(g_typWriteReq.intSetPLCTeachingReq%) = False Then
            writeLinkRelayData = False
            Exit Function
        End If
    
        ' ﾊﾟﾗﾒｰﾀ読取要求処理
        If fncSetPLCParameterDat(g_typWriteReq.intSetPLCParameterReq%) = False Then
            writeLinkRelayData = False
            Exit Function
        End If
    End If

    writeLinkRelayData = True

End Function
'----------------------------------------------------------------------------

' 定期的に読込
Private Sub SetReadRequest_Timing()

    ' 定周期でSetするものは無い。

End Sub
'----------------------------------------------------------------------------


' 信号の変化を設定
Private Function SysRelayConvert() As Boolean

    Dim blnRet  As Boolean

    blnRet = readLinkRelayData()
    If blnRet Then
        ' LinkRelayData書込処理
        blnRet = writeLinkRelayData()
    End If
    
    ' 装置の信号を取得する
    Call subSet_EquipmentStatus
    
    SysRelayConvert = blnRet

End Function
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' 関数名：zfunDialogControl
' 機  能：ﾘｶﾊﾞﾘｰﾀﾞｲｱﾛｸﾞのｽﾃｯﾌﾟ処理を行う
' 引  数：なし
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunDialogControl() As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim intLp   As Integer
    
    Call Err.Clear
    On Error GoTo ExitFunc

    lngRet& = -1
    
    Do While intLp% < E_RecoveryProcType.erpt_EndPos
                
        lngAns& = g_clsDlg(intLp%).ProcessEvent
        If lngAns& <> 0 Then
            lngRet& = -2
            Call zsubLog("zfunDialogControl", "Ans:[" & lngAns& & "], Lp:[" & intLp% & "]", True)
        End If
        intLp% = intLp% + 1
    Loop
    
    lngRet& = 0

ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog("zfunDialogControl", "Ans:[" & lngAns& & "], Lp:[" & intLp% & "]", True)
    End If
    On Error GoTo 0
    zfunDialogControl& = lngRet&
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunDetectCarryOn
' 機  能：ﾎﾟｼﾞｼｮﾝﾃﾞｰﾀの変化を構造体にｾｯﾄする
' 引  数：なし
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunDetectCarryOn() As Long

    Dim lngRet          As Long
    Dim lngAns          As Long
    Dim intLp           As Integer
    Dim intSetFlag      As Integer
    Dim intCurStatus    As Integer
    Dim intPrvStatus    As Integer
    Dim intStageMax     As Integer
    Dim strLog          As String

    Call Err.Clear
    On Error Resume Next

    lngRet& = -1

    intStageMax% = g_typSystemParam.typWaferMax.intStageMax%
    For intLp% = 0 To intStageMax% - 1

        ' ｽﾃｰﾀｽ比較
        intCurStatus% = GetStageProcStatus(intLp%)
        intPrvStatus% = GetStageProcStatus(intLp%, E_PosState.eOld)

        If intPrvStatus% <> intCurStatus% Then
            ' 変化あり
            intSetFlag% = -1    ' ﾌﾗｸﾞの初期化

            If intPrvStatus% = 0 Then
                ' 新規CarryOn
                Call SetCurPosStatus(intLp%)

            ElseIf intCurStatus% = 0 Then
                ' 新規CarryOff
                Call zfunSetPrvPosStatus(intLp%) ' ｳｪﾊｽﾃｰﾀｽ更新
                
                Select Case intLp%
                ' 搬送供給ﾛﾎﾞｯﾄ
                Case E_StageKind.TransferRobot
                    ' QR読取異常の解除      (CarryOff)
                    g_clsDlg(E_RecoveryProcType.erpt_QrCode).Release = True
                    
                ' ｱﾗｲﾒﾝﾄｽﾃｰｼﾞ
                Case E_StageKind.Alignment
                    ' Rep. 2015/11/04 by Y.Tanabe ***>
                    '' ﾉｯﾁ検出異常の解除
                    'g_clsDlg(E_RecoveryProcType.erpt_Notch).Release = True
                    ' 異常の解除
                    g_clsDlg(E_RecoveryProcType.erpt_Wafer).Release = True
                    g_clsDlg(E_RecoveryProcType.erpt_FrameID).Release = True
                    g_clsDlg(E_RecoveryProcType.erpt_WaferID).Release = True
                    ' <***
                
                ' ﾋﾟｰﾙSt
                Case E_StageKind.TurnTablePeel
                    ' ﾋﾟｰﾙ位置異常の解除 (ﾋﾟｰﾙの正常完了による解除)
                    g_clsDlg(E_RecoveryProcType.erpt_Peel).Release = True
                End Select

            ElseIf 0 < intCurStatus% And 0 < intPrvStatus% Then
                ' CarryOn状態のままｽﾃｰﾀｽ変化があった
                Call SetCurPosStatus(intLp%)

                Select Case intLp%
                ' 搬送供給ﾛﾎﾞｯﾄ
                Case E_StageKind.TransferRobot
                    ' QRｺｰﾄﾞ読取異常の解除 (QRｺｰﾄﾞ読取の正常完了による解除)
                    ' Ins. 2015/11/25 by Y.Tanabe ***>
                    If intCurStatus% = CInt(E_LoadRobotStatus.QRReadOK) Then
                    ' <***
                        g_clsDlg(E_RecoveryProcType.erpt_QrCode).Release = True
                    ' Ins. 2015/11/25 by Y.Tanabe ***>
                    End If
                    ' <***
                    
                ' ｱﾗｲﾒﾝﾄｽﾃｰｼﾞ
                Case E_StageKind.Alignment
                    ' Rep. 2015/11/04 by Y.Tanabe ***>
                    '' ﾉｯﾁ検出異常の解除
                    'g_clsDlg(E_RecoveryProcType.erpt_Notch).Release = True
                    
                    ' ｳｪﾊ偏芯異常の解除
                    ' Ins. 2015/11/25 by Y.Tanabe ***>
                    If intCurStatus% = CInt(E_ALStageStatus.AlignmentOK) Or intCurStatus% = CInt(E_ALStageStatus.ReturnAlignOK) Then
                        g_clsDlg(E_RecoveryProcType.erpt_Wafer).Release = True
                    
                    ElseIf intCurStatus% = CInt(E_ALStageStatus.FrameIDOK) Then
                        g_clsDlg(E_RecoveryProcType.erpt_FrameID).Release = True
                                            
                    ElseIf intCurStatus% = CInt(E_ALStageStatus.WaferIDOK) Then
                        g_clsDlg(E_RecoveryProcType.erpt_WaferID).Release = True
                        
                    End If
                    ' <***
                    
                ' ﾋﾟｰﾙSt
                Case E_StageKind.TurnTablePeel
                    ' ﾋﾟｰﾙ位置異常の解除 (ﾋﾟｰﾙの正常完了による解除)
                    g_clsDlg(E_RecoveryProcType.erpt_Peel).Release = True
                End Select
            End If
        End If
    
    Next intLp%

    lngRet& = 0

ExitFunc:
    On Error GoTo 0
    zfunDetectCarryOn& = lngRet&
Exit Function

End Function

' Rep. 2015/10/09 by Y.Tanabe ***>
' ---------------------------------------------------------------------------
' 関数名：SetCurPosStatus
' 機  能：ﾎﾟｼﾞｼｮﾝﾃﾞｰﾀの変化を構造体にｾｯﾄする
' 引  数：Integer : ﾎﾟｼﾞｼｮﾝ番号
' 　  　：Integer : ｾｯﾄするﾋﾞｯﾄ位置
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Public Function SetCurPosStatus(ByVal eStageKind As E_StageKind, _
                       Optional ByVal intSetFlag As Integer = -1, _
                       Optional ByVal intSlotPos As Integer = 0) As Long
    
    Dim lngRet      As Long
    Dim intAns      As Integer
    Dim intMax      As Integer
    Dim intBatNum   As Integer
    Dim intCasNum   As Integer
    Dim intSltNum   As Integer
    Dim intStatus   As Integer
    Dim intTableId  As Integer
    Dim intCount    As Integer
    Dim Lp1         As Integer
    Dim intPortNum  As Integer
    Dim intGroupNum As Integer
    Dim intPortKind As Integer
    Dim lngCurStat  As Long
    Dim lngSetStat  As Long
    Dim lngMaskVal  As Long
    Dim lngAns      As Long
    Dim lngStatus   As Long
    Dim strEndData  As String
    Dim strVid      As String
    Dim strData     As String
    Dim strLog      As String
    Dim strLocID    As String
    Dim strPRJobID  As String
    Dim pData       As BatDataType
    Dim pList       As New StringListClass
    
    Const COMMA     As String = ","
    
    Call Err.Clear
    On Error GoTo ExitFunc

    strLog$ = "SetCurPosStatus"
    lngRet& = -1
       
    intStatus% = GetStageProcStatus(eStageKind)
    intCasNum% = GetStageLDCarrierNumber(eStageKind)
    intSltNum% = GetStageLDSlotNumber(eStageKind)
    intBatNum% = GetStageBatchNumber(eStageKind)
    
    intPortNum% = fncGetLPNumber(intCasNum%)
    
    If intBatNum% < 1 Or MDEF_BAT_MAX% < intBatNum% Then
        ' ﾊﾞｯﾁ番号異常
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    If intCasNum% < 1 Or 4 < intCasNum% Then
        ' ｶｾｯﾄ番号異常
        lngRet& = -4
        GoTo ExitFunc
    End If
    
    intMax% = g_typSystemParam.typWaferMax.intMaxWafer(intCasNum% - 1)
    If intSltNum% < 1 Or intMax% < intSltNum% Then
        ' ｽﾛｯﾄ番号異常
        lngRet& = -5
        GoTo ExitFunc
    End If
    
    ' ｳｪﾊｽﾃｰﾀｽ取得
    lngCurStat& = g_typBatData(intBatNum%).typWafer(intSltNum%).lngStatusCode&
    
    lngSetStat& = lngCurStat&
    
    ' ﾎﾟｼﾞｼｮﾝに応じたﾏｽｸ値の取得
    ' Rep. GEM300対応 ===>
    'lngMaskVal& = m_lngPosStatus&(intPos%)
    lngMaskVal& = &HFFFFFFFF
    ' <===
    
    If intSetFlag% < 0 Then
        ' Carry on 発生時に行う処理
        Select Case eStageKind
        ' 中間ローダー1,2
        Case E_StageKind.FrameLoader1, E_StageKind.FrameLoader2
        
            If intStatus% = CInt(E_FrameLoaderStatus.WithWafer) Then
                lngSetStat& = (lngCurStat& And lngMaskVal&)
                '
                If Trim$(g_typBatData(intBatNum%).typWafer(intSltNum%).strStartDate$) = "" Then
                    ' WaferStart
                    lngAns& = fncSetWaferDate&(intBatNum%, intPortNum%, intSltNum%, True)
                    If lngAns <> 0 Then
                        Call zsubLog(strLog$, "FrameLoaderPos:fncSetWafer[Start]Date - Ans:[" & lngAns& & "], BatNo:[" & intBatNum% & "], CasNo:[" & intCasNum% & "], SlotNo:[" & intSltNum% & "]", True)
                    End If
                    
                    If IsHostSupport() Then
                        ' ウェハー処理開始報告
                        ' Rep. 2016/03/23 by Y.Tanabe ***>
                        'Call g_clsEventCtrl.HostEvent_WaferProcessStart(intCasNum%, intBatNum%, intSltNum%)
                        strPRJobID$ = g_typBatData(intBatNum%).typWafer(intSltNum%).strPRJobID$
                        
'                        Call WriteTxt2(Format(Now(), "yyyy-mm-dd-hh:nn:ss") & "intCasNum%=" & CStr(intCasNum%) & "intSltNum%=" & CStr(intSltNum%) & "intSetFlag=" & CStr(intSetFlag)) 'billy test
                        Call g_clsEventCtrl.HostEvent_WaferProcessStart(intCasNum%, intBatNum%, intSltNum%, strPRJobID$)
                        ' <***
                    End If
                Else
                    ' 開始済みのｳｪﾊが再度ｶｾｯﾄから取り出された?
                    Call zsubLog(strLog$, "Illegal wafer start action:BatNo:[" & intBatNum% & "],SlotNo:[" & intSltNum% & "],PrevBackTime:[" & Trim$(g_typBatData(intBatNum%).typWafer(intSltNum%).strStartDate$) & "]", True)
                End If
            End If
        
        ' 搬送供給ﾛﾎﾞｯﾄ
        Case E_StageKind.TransferRobot
            ' QRコード読取完了
            If intStatus% = CInt(E_LoadRobotStatus.QRReadOK) Then
                intSetFlag% = DEFP_WPS_11_COMP_QRREAD%
                
                ' Del. 2015/10/19 by Y.Tanabe ***>
                '' QRコード読取完了後にガラスの基板ｵﾌﾞｼﾞｪｸﾄを生成する
                'strLocID$ = g_typBatData(intBatNum%).typWafer(intSltNum%).typSubstGlass.strSubstSubstLocID$
                'g_typBatData(intBatNum%).typWafer(intSltNum%).typSubstGlass.strSubstHistory$ = strLocID$ & "|" & GetNowTime_TimeFormat()
                '
                '' SOSM#01:NoState⇒AtSource
                '' SOSM#10:NoState⇒NeedsProcessing
                'Call Set_SubstrateTransferState(intBatNum%, intSltNum%, E_SubstType.Glass, E_SubstState.AtSource)
                'Call Set_SubstProcState(intBatNum%, intSltNum%, E_SubstType.Glass, E_SubstProcState.NeedsProcessing)
                'Call Check_SubstrateObjectState_Glass(intBatNum%, intSltNum%)
                '
                '' SOSM#02:AtSource⇒AtWork
                '' SOSM#11:NeedsProcessing⇒InProcess
                'Call Set_SubstrateTransferState(intBatNum%, intSltNum%, E_SubstType.Glass, E_SubstState.AtWork)
                'Call Set_SubstProcState(intBatNum%, intSltNum%, E_SubstType.Glass, E_SubstProcState.InProcess)
                'Call Check_SubstrateObjectState_Glass(intBatNum%, intSltNum%)
                '
                '' SLSM#01:Unoccupied⇒Occupied
                'g_typBatData(intBatNum%).typWafer(intSltNum%).typSubstGlass.lngSubstLocState& = E_SubstLocState.Occupied
                'Call g_clsEventCtrl.HostEvent_SLSM(1, intBatNum%, intSltNum%, E_SubstType.Glass)
                ' <***
            End If
            
        ' ｱﾗｲﾒﾝﾄｽﾃｰｼﾞ
        Case E_StageKind.Alignment
            ' アライメント完了
            If intStatus% = CInt(E_ALStageStatus.AlignmentOK) Then
                 intSetFlag% = DEFP_WPS_07_COMP_LDALGN%
            End If
            
        ' ﾚｰｻﾞｽﾃｰｼﾞ
        Case E_StageKind.TurnTableLaser
            ' ﾚｰｻﾞ照射完了
            If intStatus% = CInt(E_LaserStageStatus.LaserOK) Then
                intSetFlag% = DEFP_WPS_15_COMP_LASER%
                 
            ' ｶﾞﾗｽ剥離完了
            ElseIf intStatus% = CInt(E_LaserStageStatus.GlassDemounted) Then
                intSetFlag% = DEFP_WPS_19_COMP_GLASS%
            End If
            
            If intStatus% <> 0 Then
                ' ﾜｰｸ有
                intTableId% = 1 ' ﾃｰﾌﾞﾙIDをｾｯﾄ(初期化)
                If fncGetTableDir Then
                    ' ﾀｰﾝﾃｰﾌﾞﾙ回転中
                    intTableId% = 2
                End If
                g_typBatData(intBatNum%).typWafer(intSltNum%).strTableID$ = CStr(intTableId%)
            End If
            
        ' ﾋﾟｰﾙｽﾃｰｼﾞ
        Case E_StageKind.TurnTablePeel
            ' ﾋﾟｰﾙ処理完了
            If intStatus% = CInt(E_PeelStageStatus.PeelOK) Then
                 intSetFlag% = DEFP_WPS_23_COMP_PEEL%
            End If
                    
        Case Else
            lngRet& = 0
            GoTo ExitFunc
        End Select
        
        If intSetFlag% >= 0 Then
            lngSetStat& = (m_clsOpal.LBitOn&(lngCurStat&, intSetFlag%) And lngMaskVal&)
        End If
    Else
        ' 指定ﾀｲﾐﾝｸﾞ発生時に行う処理(ｽﾃｰﾀｽ引数が有効)
        lngMaskVal& = &H1FFFFFFF ' 何もﾏｽｸしない
        
        ' 関連ﾌﾗｸﾞをﾘｾｯﾄ後,指定ﾋﾞｯﾄをｵﾝする
        lngSetStat& = lngCurStat& And lngMaskVal&
        lngSetStat& = m_clsOpal.LBitOn&(lngSetStat&, intSetFlag%)
        '
    End If
    
    If lngSetStat& <> 0 And g_typBatData(intBatNum%).typWafer(intSltNum%).lngStatusCode& <> lngSetStat& Then
        ' 0or同じ値以外の時にｽﾃｰﾀｽ値を更新する
        g_typBatData(intBatNum%).typWafer(intSltNum%).lngStatusCode& = lngSetStat&
        Call zsubLog("SetCurPosStatus", ".BatNo:[" & intBatNum% & "], SlotNo:[" & intSltNum% & "], Status:[" & lngSetStat& & "], StagePos:[" & CStr(eStageKind) & "]")
    End If
    
    lngRet& = 0

ExitFunc:
    If lngRet& <> 0 Then
        ' 処理失敗時はﾛｸﾞ
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], StagePos:[" & CStr(eStageKind) & "], SetFlag:[" & intSetFlag & "], BatNo:[" & intBatNum% _
                       & "], CasNo:[" & intCasNum% & "], SlotNo:[" & intSltNum% & "], PLCStatus:[" & intStatus% _
                       & "], Mask:[" & lngMaskVal& & "], WaferStatus:[" & lngCurStat& & "], SetStatus:[" & lngSetStat& & "]", True)
    End If
    On Error GoTo 0
    SetCurPosStatus& = lngRet&
    Exit Function

End Function
' <***

Public Function SetCurCarrierPosStatus(ByVal intPortNum As Integer, _
                                       ByVal intSetFlag As Integer, _
                                       ByVal intSltNum As Integer) As Long
    
    Dim lngRet      As Long
    Dim intAns      As Integer
    Dim intMax      As Integer
    Dim intBatNum   As Integer
    Dim intCasNum   As Integer
    Dim intStatus   As Integer
    Dim intCount    As Integer
    Dim lngCurStat  As Long
    Dim lngSetStat  As Long
    Dim lngMaskVal  As Long
    Dim lngAns      As Long
    Dim lngStatus   As Long
    Dim strEndData  As String
    Dim strVid      As String
    Dim strData     As String
    Dim strLog      As String
    Dim pData       As BatDataType
        
    Call Err.Clear
    On Error GoTo ExitFunc

    strLog$ = "SetCurCarrierPosStatus"
    lngRet& = -1
    
    intStatus% = GetCarrierProcStatus(intPortNum%)
    intBatNum% = GetCarrierBatchNumber(intPortNum%)
    
    If intBatNum% < 1 Or MDEF_BAT_MAX% < intBatNum% Then
        ' ﾊﾞｯﾁ番号異常
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    If intPortNum% < 1 Or 4 < intPortNum% Then
        ' ｶｾｯﾄ番号異常
        lngRet& = -4
        GoTo ExitFunc
    End If
    
    intMax% = g_typSystemParam.typWaferMax.intMaxWafer(intPortNum% - 1)
    If intSltNum% < 1 Or intMax% < intSltNum% Then
        ' ｽﾛｯﾄ番号異常
        lngRet& = -5
        GoTo ExitFunc
    End If
    
    ' ｳｪﾊｽﾃｰﾀｽ取得
    lngCurStat& = g_typBatData(intBatNum%).typWafer(intSltNum%).lngStatusCode&
    lngSetStat& = lngCurStat&
        
    ' 指定ﾀｲﾐﾝｸﾞ発生時に行う処理(ｽﾃｰﾀｽ引数が有効)
    lngMaskVal& = &H1FFFFFFF ' 何もﾏｽｸしない
    
    ' 関連ﾌﾗｸﾞをﾘｾｯﾄ後,指定ﾋﾞｯﾄをｵﾝする
    lngSetStat& = lngCurStat& And lngMaskVal&
    lngSetStat& = m_clsOpal.LBitOn&(lngSetStat&, intSetFlag%)
    
    If lngSetStat& <> 0 And g_typBatData(intBatNum%).typWafer(intSltNum%).lngStatusCode& <> lngSetStat& Then
        ' 0or同じ値以外の時にｽﾃｰﾀｽ値を更新する
        g_typBatData(intBatNum%).typWafer(intSltNum%).lngStatusCode& = lngSetStat&
        Call zsubLog("SetCurPosStatus", ".BatNo:[" & intBatNum% & "], SlotNo:[" & intSltNum% & "], Status:[" & lngSetStat& & "], PortNo :[" & CStr(intPortNum%) & "]")
    End If
    
    lngRet& = 0

ExitFunc:
    If lngRet& <> 0 Then
        ' 処理失敗時はﾛｸﾞ
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], PortNo:[" & CStr(intPortNum%) & "], SetFlag:[" & intSetFlag & "], BatNo:[" & intBatNum% _
                       & "], PortNo:[" & intPortNum% & "], SlotNo:[" & intSltNum% & "], PLCStatus:[" & intStatus% _
                       & "], Mask:[" & lngMaskVal& & "], WaferStatus:[" & lngCurStat& & "], SetStatus:[" & lngSetStat& & "]", True)
    End If
    On Error GoTo 0
    SetCurCarrierPosStatus& = lngRet&
    Exit Function

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunSetPrvPosStatus
' 機  能：ﾎﾟｼﾞｼｮﾝﾃﾞｰﾀの変化を構造体にｾｯﾄする
' 引  数：Integer : ﾎﾟｼﾞｼｮﾝ番号
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunSetPrvPosStatus(ByVal intPos As Integer) As Long
    
    Dim lngRet      As Long
    Dim intAns      As Integer
    Dim intMax      As Integer
    Dim intBatNum   As Integer
    Dim intCasNum   As Integer
    Dim intSltNum   As Integer
    Dim intStatus   As Integer
    Dim intCount    As Integer
    Dim intLp       As Integer
    Dim intPortKind As Integer
    Dim intGroupNum As Integer
    Dim intPortNum  As Integer
    Dim intWorkType As Integer
    Dim lngPrvStat  As Long
    Dim lngSetStat  As Long
    Dim lngMaskVal  As Long
    Dim lngAns      As Long
    Dim lngStatus   As Long
    Dim lngEndData  As Long
    Dim strEndData  As String
    Dim strVid      As String
    Dim strData     As String
    Dim strLog      As String
    Dim blnUnSetld  As Boolean
    Dim pData       As BatDataType
    Dim pList       As New StringListClass
    
    Call Err.Clear
    On Error GoTo ExitFunc

    strLog$ = "zfunSetPrvPosStatus"
    lngRet& = -1
    
    ' 対象ﾎﾟｼﾞｼｮﾝﾃﾞｰﾀを取得 (前回ﾃﾞｰﾀを参照)
    intStatus% = GetStageProcStatus(CLng(intPos), E_PosState.eOld)
    intCasNum% = GetStageLDCarrierNumber(CLng(intPos), E_PosState.eOld)
    intSltNum% = GetStageLDSlotNumber(CLng(intPos), E_PosState.eOld)
    intBatNum% = GetStageBatchNumber(CLng(intPos), E_PosState.eOld)
    
    intPortNum% = fncGetLPNumber(intCasNum%)
    
'    Call WriteTxt2(Format(Now(), "yyyy-mm-dd-hh:nn:ss") & "intCasNum%=" & CStr(intCasNum%) & "intSltNum%=" & CStr(intSltNum%))    'billy test
    
    intWorkType% = GetStageExistStatus(CLng(intPos), E_PosState.eOld)
    
    If intBatNum% < 1 Or MDEF_BAT_MAX% < intBatNum% Then
        ' ﾊﾞｯﾁ番号異常
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    If intCasNum% < 1 Or 2 < intCasNum% Then
        ' ｶｾｯﾄ番号異常
        lngRet& = -4
        GoTo ExitFunc
    End If
    
    intMax% = g_typSystemParam.typWaferMax.intMaxWafer%(intCasNum% - 1)
    If intSltNum% < 1 Or intMax% < intSltNum% Then
        ' ｽﾛｯﾄ番号異常
        lngRet& = -5
        GoTo ExitFunc
    End If
    
    ' ｳｪﾊｽﾃｰﾀｽ取得(CarryOff直前のﾃﾞｰﾀ)
    lngPrvStat& = g_typBatData(intBatNum%).typWafer(intSltNum%).lngStatusCode&
    lngSetStat& = lngPrvStat&
    
    Select Case intPos%
    ' Rep. 2015/10/09 by Y.Tanabe ***>
    '' 搬送供給ﾛﾎﾞｯﾄ
    'Case E_StageKind.TransferRobot
    ' 中間アンローダー1,2
    Case E_StageKind.FrameUnloader1, E_StageKind.FrameUnloader2
    ' <***
        ' 3.NGｳｴﾊ
        If intStatus% = (CInt(E_FrameUnloaderStatus.NGWafer)) Then
            ' ｳｪﾊがｶｾｯﾄに戻されたﾀｲﾐﾝｸﾞ
            If Trim$(g_typBatData(intBatNum%).typWafer(intSltNum%).strEndDate$) <> "" Then
                ' 収納済みのｳｪﾊが再度ｶｾｯﾄに収納された?
                Call zsubLog(strLog$, "Illegal wafer back action:BatNo:[" & intBatNum% & "],SlotNo:[" & intSltNum% & "],PrevBackTime:[" & Trim$(g_typBatData(intBatNum%).typWafer(intSltNum%).strEndDate$) & "]", True)
            Else    ' ← 上書きさせない
                    ' ｷｬﾝｾﾙｳｪﾊの WaferUnsettled,WaferEndData,WaferEnd 情報はｷｬﾝｾﾙ時に送信済 (fix_op)
                                    
                ' 新規キャリーオフがWaferEndだった
                ' ｳｪﾊ処理完了時刻を書き込む
                lngAns& = fncSetWaferDate(intBatNum%, intPortNum%, intSltNum%, False)
                If lngAns <> 0 Then
                    Call zsubLog(strLog$, "RobtPos:fncSetWafer[End]Date - Ans:[" & lngAns& & "], BatNo:[" & intBatNum% & "], CasNo:[" & intCasNum% & "], SlotNo:[" & intSltNum% & "]", True)
                End If
                
                ' WaferStatus を WaferEndData へ変換する
                lngStatus& = g_typBatData(intBatNum%).typWafer(intSltNum%).lngStatusCode&
                lngAns& = fncConvWaferStatus&(lngStatus&, strEndData$)
                If lngAns& <> 0 Then
                    ' ｳｪﾊｴﾝﾄﾞﾃﾞｰﾀ取得失敗
                    Call zsubLog(strLog$, "fncConvWaferStatusNG,Ans:[" & lngAns& & "], Status:[" & lngStatus& & "]", True)
                End If
                g_typBatData(intBatNum%).typWafer(intSltNum%).strWaferEndData$ = strEndData$
                
                ' ﾌﾟﾛｾｽﾛｸﾞを書き込む
                g_typBatData(intBatNum%).intProNum2% = fncGetCmpNum%(intPortNum%)
                pData = g_typBatData(intBatNum%)
                intAns% = fncSaveTheLotHistory%(pData, intSltNum%)
                If intAns% <> 0 Then
                    ' log
                    Call zsubLog(strLog$, "Ans:[" & intAns% & "], BatNo:[" & intBatNum% & "], SlotNo:[" & intSltNum% & "]", True)
                End If
                ' log
                Call zsubLog(strLog$, "Wafer End Log, Batch:[" & intBatNum% & "], Cas:[" & intCasNum% & "], Slot:[" & intSltNum% & _
                                                 "], Status:[" & intStatus% & "], Q/R:[" & g_typBatData(intBatNum%).typWafer(intSltNum%).strQRCode$ & _
                                                 "], WaferId:[" & g_typBatData(intBatNum%).typWafer(intSltNum%).strWaferID$ & "]")
                
                If IsHostSupport() Then
                    ' ｷｬﾝｾﾙ時はUnsetteled送信する
                    blnUnSetld = True
                    
                    lngAns& = fncSendWaferEnd(blnUnSetld, intBatNum%, intCasNum%, intSltNum%, intWorkType%)
                    If lngAns& <> 0 Then
                        Call zsubLog(strLog$, "fncSendWaferEndNG-Ans:[" & lngAns& & "], Status:[" & lngPrvStat& & "], Unsetteled:[" & blnUnSetld & "]", True)
                    End If
                End If
            End If
        End If
    Case Else
        lngRet& = 0
        GoTo ExitFunc
    End Select
    
    ' ｳｪﾊｽﾃｰﾀｽ設定
    g_typBatData(intBatNum%).typWafer(intSltNum%).lngStatusCode& = lngSetStat&
    Call zsubLog("zfunSetPrvPosStatus", ".BatNo:[" & intBatNum% & "], SlotNo:[" & intSltNum% & "], Status:[" & lngSetStat& & "], SetPos:[" & intPos% & "]")
    
    lngRet& = 0

ExitFunc:
    If lngRet& <> 0 Then
        ' 処理失敗時はﾛｸﾞ
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], Pos:[" & intPos% & "], BatNo:[" & intBatNum% _
                       & "], CasNo:[" & intCasNum% & "], SlotNo:[" & intSltNum% & "], PLCStatus:[" & intStatus% _
                       & "], Mask:[" & lngMaskVal& & "], WaferStatus:[" & lngPrvStat& & "], SetStatus:[" & lngSetStat& & "]", True)
    End If
    On Error GoTo 0
    zfunSetPrvPosStatus& = lngRet&
    Exit Function

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunSetWaferUnloadStatus
' 機  能：Unloaderﾃﾞｰﾀを構造体にｾｯﾄする
' 引  数：Integer : ﾎﾟｼﾞｼｮﾝ番号
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunSetWaferUnloadStatus() As Boolean

    Dim intLp1          As Integer
    Dim intLp2          As Integer
    Dim intLp3          As Integer
    Dim intWord         As Integer
    Dim intBit          As Integer
    Dim Iret            As Integer
    Dim intPortMax      As Integer
    Dim intPortGrp      As Integer
    Dim intULDNum       As Integer
    Dim intBatNum       As Integer
    Dim intCasNum       As Integer
    Dim intSltNum       As Integer
    Dim intSltNumC      As Integer
    Dim intStatus       As Integer
    Dim intAns          As Integer
    Dim intPortKind     As Integer
    Dim intCount        As Integer
    Dim intPortNum      As Integer
    Dim intWorkType     As Integer
    Dim lngPcAddr       As Long
    Dim lngPlcAddr      As Long
    Dim lngPlcAddr2     As Long
    Dim lngReadCount    As Long
    Dim lngAns          As Long
    Dim lngStatus       As Long
    Dim strComMsg       As String
    Dim strEndData      As String
    Dim strLog          As String
    Dim blnUnSetld      As Boolean
    Dim pData           As BatDataType
    Static intWord_Old(1 To 2)  As Integer

    Call Err.Clear
    On Error GoTo ExitFunc

    strLog$ = "zfunSetWaferUnloadStatus"
    
    ' ULD動作完了
    lngPcAddr& = 1001&
    lngPlcAddr& = 1501&
    intBit% = &H1000
    
    For intLp1% = 1 To 2
        intPortMax% = g_typSystemParam.typWaferMax.intPortCount
        intULDNum% = 0
        For intLp2% = 1 To intPortMax%
            intPortGrp% = g_typSystemParam.typLoadPort(intLp2%).intPortGroup
            intPortKind% = g_typSystemParam.typLoadPort(intLp2%).intPortKind%
            ' Rep. 2015/10/01 by Y.Tanabe ***> UPがないので、LPに変更
            'If intPortKind% = CInt(E_PortKind.UnloadPort) Then ' 2:Unload Port
            If intPortKind% = CInt(E_PortKind.LoadPort) Then ' 1:Load Port
            ' <***
                If intPortGrp% = intLp1% Then
                    intULDNum% = intLp1%
                    intPortNum% = g_typSystemParam.typLoadPort(intLp2%).intPortNum%
                    Exit For
                End If
            End If
        Next intLp2%
        
        If intULDNum% > 0 Then
            intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
            
            
            
'            frmMonitorMain.lblw5.Caption = "W5:" & intWord%         ''' martin 20170618



            
'ZZZ T.HYODO 20151214 対象ビットの比較にする
            intWord% = intWord% And intBit%
'ZZZ T.HYODO 20151214
            If intWord_Old%(intLp1%) <> intWord% Then
                If (intWord% And intBit%) <> 0 Then
                    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                        ' Bit ON
                        .RelayData%(lngPcAddr&) = .RelayData%(lngPcAddr&) Or intBit%
                    End With
                    
                    ' ULDスロットNo.
                    lngPlcAddr2& = 1545& + (intLp1% - 1)
                    intSltNumC% = fncGetMelsecData_WordBCD(lngPlcAddr2&)
                    Debug.Print "intSltNumC% : " & intSltNumC%
                    If (1 <= intSltNumC%) And (intSltNumC% <= 25) Then
                        ' Unload Slot
                        intCasNum% = intLp1%
                        intStatus% = GetSlotProcStatus(intPortNum%, intSltNumC%)
                        intSltNum% = GetSlotLDSlotNumber(intPortNum%, intSltNumC%)
                        intBatNum% = GetSlotBatchNumber(intPortNum%, intSltNumC%)
                        intWorkType% = CInt(E_SlotExistStatus.WaferIn)
                        
                        If 1 <= intBatNum% And intBatNum% <= MDEF_BAT_MAX% Then
                            g_typBatData(intBatNum%).typWafer(intSltNum%).intUnloadPortID% = intPortNum%
                            g_typBatData(intBatNum%).typWafer(intSltNum%).intUnloadSlotNum = intSltNumC%
            
                            ' ｳｪﾊがｶｾｯﾄに収納されたﾀｲﾐﾝｸﾞ
                            If Trim$(g_typBatData(intBatNum%).typWafer(intSltNum%).strEndDate$) <> "" Then
                                ' 収納済みのｳｪﾊが再度ｶｾｯﾄに収納された?
                                Call zsubLog(strLog$, "Illegal wafer back action:BatNo:[" & intBatNum% & "],SlotNo:[" & intSltNum% & "],PrevBackTime:[" & Trim$(g_typBatData(intBatNum%).typWafer(intSltNum%).strEndDate$) & "]", True)
                            Else    ' ← 上書きさせない
                                ' 新規キャリーオフがWaferEndだった
                                ' ｳｪﾊ処理完了時刻を書き込む
                                lngAns& = fncSetWaferDate(intBatNum%, intPortNum%, intSltNum%, False)
                                If lngAns <> 0 Then
                                    Call zsubLog(strLog$, "RobtPos:fncSetWafer[End]Date - Ans:[" & lngAns& & "], BatNo:[" & intBatNum% & "], PortNo:[" & intPortNum% & "], SlotNo:[" & intSltNum% & "]", True)
                                End If
                                
                                ' UPに収納した枚数を更新する
                                g_typBatData(intBatNum%).intProNum2% = fncGetCmpNum%(intPortNum%)
                                g_typBatData(intBatNum%).intUPNum% = intPortNum%
                                ' Ins 2016/03/21 by Y.Tanabe ***>
                                g_typBatData(intBatNum%).strUnloadingCarrierID$ = Get_PortCarrierID(intPortNum%)
                                ' <***
                                
                                ' WaferStatus を WaferEndData へ変換する
                                lngStatus& = g_typBatData(intBatNum%).typWafer(intSltNum%).lngStatusCode&
                                lngAns& = fncConvWaferStatus&(lngStatus&, strEndData$)
                                If lngAns& <> 0 Then
                                    ' ｳｪﾊｴﾝﾄﾞﾃﾞｰﾀ取得失敗
                                    Call zsubLog(strLog$, "fncConvWaferStatusNG,Ans:[" & lngAns& & "], Status:[" & lngStatus& & "]", True)
                                End If
                                g_typBatData(intBatNum%).typWafer(intSltNum%).strWaferEndData$ = strEndData$
                                
                                ' ﾌﾟﾛｾｽﾛｸﾞを書き込む
                                pData = g_typBatData(intBatNum%)
                                intAns% = fncSaveTheLotHistory%(pData, intSltNum%)
                                If intAns% <> 0 Then
                                    ' log
                                    Call zsubLog(strLog$, "Ans:[" & intAns% & "], BatNo:[" & intBatNum% & "], SlotNo:[" & intSltNum% & "]", True)
                                End If
                                ' log
                                Call zsubLog(strLog$, "Wafer End Log, Batch:[" & intBatNum% & "], PortNo:[" & intPortNum% & "], Slot:[" & intSltNum% & _
                                                                 "], Status:[" & intStatus% & "], Q/R:[" & g_typBatData(intBatNum%).typWafer(intSltNum%).strQRCode$ & _
                                                                 "], WaferId:[" & g_typBatData(intBatNum%).typWafer(intSltNum%).strWaferID$ & "]")
                                
                                If IsHostSupport() And IsOnlineState() Then
                                    ' 通常時はUnsetteled送信しない
                                    blnUnSetld = False
                                    
                                    lngAns& = fncSendWaferEnd(blnUnSetld, intBatNum%, intPortNum%, intSltNum%, intWorkType%)
                                    If lngAns& <> 0 Then
                                        Call zsubLog(strLog$, "fncSendWaferEndNG-Ans:[" & lngAns& & "], Status:[" & lngStatus& & "], Unsetteled:[" & blnUnSetld & "]", True)
                                    End If
                                End If
                                
                            End If
                            
                        Else
                            Call zsubLog(strLog$, "Wafer Batch Number Error, UP No:[" & CStr(intLp1%) & "], Slot No:[" & CStr(intSltNumC%) & "] , Batch No:[" & intBatNum% & "]", True)
                        End If
        
                        ' ULD動作完了確認(ON)
                        lngReadCount& = 1
                        strComMsg$ = "UloadCmpOn"
                        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPcAddr&, lngReadCount&)
                        If Iret% <> 0 Then
                            zfunSetWaferUnloadStatus = False
                            Exit Function
                        End If
                    
                    Else
                        Call zsubLog(strLog$, "SlotNo NG : UP No:[" & CStr(intLp1%) & "], SlotNo:[" & CStr(intSltNumC%) & "]", True)
                    End If
                Else
                    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                        ' Bit OFF
                        .RelayData%(lngPcAddr&) = .RelayData%(lngPcAddr&) And (Not (intBit%))
                    End With
                    ' ULD動作完了確認(OFF)
                    lngReadCount& = 1
                    strComMsg$ = "UloadCmpOff"
                    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPcAddr&, lngReadCount&)
                    If Iret% <> 0 Then
                        zfunSetWaferUnloadStatus = False
                        Exit Function
                    End If
                End If
                intWord_Old%(intLp1%) = intWord%
            End If
            
        End If
        
        intBit% = intBit% * 2
    Next intLp1%

    zfunSetWaferUnloadStatus = True
    Exit Function

ExitFunc:
    Call zsubLog(strLog$, "Error Number :[" & CStr(Err.Number) & "], Error Description:[" & Err.Description & "], UP No:[" & CStr(intLp1%) & "]", True)
    On Error GoTo 0
    zfunSetWaferUnloadStatus = False
    Exit Function
End Function
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' 関数名：zfunSetGlassUnloadStatus
' 機  能：Unloaderﾃﾞｰﾀを構造体にｾｯﾄする
' 引  数：Integer : ﾎﾟｼﾞｼｮﾝ番号
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunSetGlassUnloadStatus() As Boolean

    Dim intLp1          As Integer
    Dim intLp2          As Integer
    Dim intLp3          As Integer
    Dim intWord         As Integer
    Dim intBit          As Integer
    Dim Iret            As Integer
    Dim intPortMax      As Integer
    Dim intPortGrp      As Integer
    Dim intULDNum       As Integer
    Dim intBatNum       As Integer
    Dim intCasNum       As Integer
    Dim intSltNum       As Integer
    Dim intSltNumC      As Integer
    Dim intSlotMax      As Integer
    Dim intStatus       As Integer
    Dim intAns          As Integer
    Dim intPortKind     As Integer
    Dim intCount        As Integer
    Dim intPortNum      As Integer
    Dim lngPcAddr       As Long
    Dim lngPlcAddr      As Long
    Dim lngPlcAddr2     As Long
    Dim lngReadCount    As Long
    Dim lngAns          As Long
    Dim lngStatus       As Long
    Dim strComMsg       As String
    Dim strEndData      As String
    Dim strLog          As String
    Dim strData         As String
    Dim strDestination  As String
    Dim blnUnSetld      As Boolean
    Dim pData           As BatDataType
    Dim intLp As Integer ' 20230109 allen add
    Static intWord_Old(1 To 2)  As Integer

    Call Err.Clear
    On Error GoTo ExitFunc

    strLog$ = "zfunSetGlassUnloadStatus"
    
    ' Glass ULD動作完了
    lngPcAddr& = 1001&
    lngPlcAddr& = 1501&
    intBit% = &H4000
    
    For intLp1% = 1 To 2
    
        intPortMax% = g_typSystemParam.typWaferMax.intPortCount  ''4ｭﾓPort
        intULDNum% = 0
        
        For intLp2% = 1 To intPortMax%  '' 1~4
            intPortGrp% = g_typSystemParam.typLoadPort(intLp2%).intPortGroup
            intPortKind% = g_typSystemParam.typLoadPort(intLp2%).intPortKind%
            If intPortKind% = CInt(E_PortKind.GlassUnloadPort) Then ' 3:Glass Unload Port
                If intPortGrp% = intLp1% Then  '' 1<->3  Or  2<->4
                    intULDNum% = intLp1%
                    intSlotMax% = g_typSystemParam.typWaferMax.intMaxWafer(intPortKind%) '' 25 ､�
                    intPortNum% = g_typSystemParam.typLoadPort(intLp2%).intPortNum%  ''3 Or 4
                   
                    Exit For
                End If
            End If
        Next intLp2%
        
        If intULDNum% > 0 And intSlotMax% > 0 Then
    
            intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
            
'            frmMonitorMain.lblg5.Caption = "G5:" & intWord%         ''' martin 20170618

            
            
            
            If intWord_Old%(intLp1%) <> intWord% Then
                If (intWord% And intBit%) <> 0 Then
                    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                        ' Bit ON
                        .RelayData%(lngPcAddr&) = .RelayData%(lngPcAddr&) Or intBit%
                    End With
                        Call zsubLog(strLog$, "D1501.H4000(intWord%):[" & intWord% & "], intULDNum%:[" & intULDNum% & "]", True) ' 20230307 allen add
                    ' Glass ULDスロットNo.
                    lngPlcAddr2& = 1543& + (intLp1% - 1)
                    intSltNumC% = fncGetMelsecData_WordBCD(lngPlcAddr2&)
'    Debug.Print "intSltNumC% : " & intSltNumC%
                    If (1 <= intSltNumC%) And (intSltNumC% <= intSlotMax%) Then
                        ' Unload Slot
                        intStatus% = GetSlotProcStatus(intPortNum%, intSltNumC%)
                        intSltNum% = GetSlotLDSlotNumber(intPortNum%, intSltNumC%)
                        intBatNum% = GetSlotBatchNumber(intPortNum%, intSltNumC%)
                        
                        
                        ' ------------------ ｵｴｹ�ｨｾｿm｡GｽTｫOｰ}ｦCｯﾁ､ﾞｦXｪk､~･hｼｴｸ�ｮﾆ ------------------
                        If (1 <= intBatNum% And intBatNum% <= MDEF_BAT_MAX%) And (intSltNum% > 0) Then
                            intLp = g_typBatData(intBatNum%).typWafer(intSltNum%).intLoadPortID
                        Else
                            ' ｦpｪGｧ螯ｸｸ�ｮﾆｿ｢(BatNumｬｰ0ｩﾎｭtｼﾆ)｡Aｵｹ､ｩｹwｳ]ｭﾈ 0｡Aｵｴｹ�､｣ﾅｵ{ｦ｡ Crash
                            intLp = 0
                        End If
                        ' --------------------------------------------------------------------------
                        
                        
                        intCasNum% = intLp
                        Call zsubLog(strLog$, "intSltNumC%:[" & intSltNumC% & "], intCasNum%:[" & intCasNum% & "]" & intBatNum% & "[" & intBatNum% & "]", True) ' 20230307 allen add
                                                ' 20190826 allen add for glass data lose---------------------top 20230109
'                        If intBatNum <= 0 Then
'
'                            Select Case intPortNum
'
'                                Case 3
'                                    intBatNum% = g_lastBatNum1
'
'                                Case 4
'                                    intBatNum% = g_lastBatNum2
'                            End Select
'
'                        End If
                        ' 20190826 allen add for glass data lose----------------------down
                        If 1 <= intBatNum% And intBatNum% <= MDEF_BAT_MAX% Then
                            g_typBatData(intBatNum%).typWafer(intSltNum%).intGlassULDPortID% = intPortNum%
                            g_typBatData(intBatNum%).typWafer(intSltNum%).intGlassULDSlotNum = intSltNumC%
            
                            ' ｶﾞﾗｽがｶｾｯﾄに収納されたﾀｲﾐﾝｸﾞ
                            If Trim$(g_typBatData(intBatNum%).typWafer(intSltNum%).strGlassEndDate$) <> "" Then
                                ' 収納済みのｶﾞﾗｽが再度ｶｾｯﾄに収納された?
                                Call zsubLog(strLog$, "Illegal glass back action:BatNo:[" & intBatNum% & "],SlotNo:[" & intSltNum% & "],PrevBackTime:[" & Trim$(g_typBatData(intBatNum%).typWafer(intSltNum%).strGlassEndDate$) & "]", True)
                            Else    ' ← 上書きさせない
                                ' 新規キャリーオフがWaferEndだった
                                ' ｶﾞﾗｽ処理完了時刻を書き込む
                                g_typBatData(intBatNum%).typWafer(intSltNum%).strGlassEndDate$ = Format(Now(), "yyyymmddhhnnss")
                                
                                ' GUPに収納した枚数を更新する
                                g_typBatData(intBatNum%).intProGlassNum% = fncGetCmpNum%(intPortNum%)
                                g_typBatData(intBatNum%).intGUPNum% = intPortNum%
                                
                                
                                'g_typBatData(intBatNum%).strGlassULDCarrierID$ = Get_PortCarrierID(intPortNum%) ' 20201016 allen add
                                'g_typBatData(intBatNum%).strGlassUnloadCarrierID = Get_PortCarrierID(intPortNum%) ' 20201016 allen add
                                'g_typBatData(intBatNum%).typWafer(intSltNum%).strGlassUnloadCarrierID = Get_PortCarrierID(intPortNum%) ' 20230309 allen fix
                                'Debug.Print "Unload RFID : " & g_typBatData(intBatNum%).strGlassULDCarrierID$
                                ' ｲﾄ､G､ｭ､|ｬ~ｱｼ
                                
                                ''g_typSystemParam.typLoadPort(intLp).intGlassUnloadPort = intPortNum% ' 20230109 allen add
                                
                                
                                ' =========================================================
                                ' ･[､Jｨｾﾅ@ｸn｡Aｨｾ､鉷XｳQｲｧｱ`ｪｺｪﾅｦrｦ�ｬ~ｱｼ
                                Dim strCurrentPortID As String
                                strCurrentPortID = Get_PortCarrierID(intPortNum%)
                                
                                ' ･uｦｳｧ�ｨ�ｦｳｮﾄｱXｮﾉ｡A､~ｧsｰOｾﾐﾅ�
                                If Trim$(strCurrentPortID) <> "" Then
                                    ' 1. ｼg､J Batch ｦ@･ﾎｼhｯﾅ
                                    g_typBatData(intBatNum%).strGlassULDCarrierID$ = strCurrentPortID
                                    g_typBatData(intBatNum%).strGlassUnloadCarrierID = strCurrentPortID
                                    
                                    ' 2. ｼg､J Slot ｳ讀Mﾄﾝｼhｯﾅ (ｵｹ Process Log ･ﾎｪｺ｡I)
                                    g_typBatData(intBatNum%).typWafer(intSltNum%).strGlassUnloadCarrierID = strCurrentPortID
                                End If
                                ' =========================================================

                                Debug.Print "Unload RFID : " & g_typBatData(intBatNum%).strGlassULDCarrierID$
                                
                                
                                
                                
                                ''--------------------------- Chester ･[､JｧPﾂ_｡Aｨｾ､銧}ｦCｶW･Xｯﾁ､ﾞｾﾉｭPCEID308ｵo､｣･X -----------------------------------
                                
                                If intLp > 0 And intLp <= g_typSystemParam.typWaferMax.intPortCount Then
                                    g_typSystemParam.typLoadPort(intLp).intGlassUnloadPort = intPortNum% ' 20230109 allen add
                                Else
                                    ' ｦpｪGｸ�ｮﾆｲｧｱ`｡A･uｦL Log ﾄｵｧi｡A､｣､､ﾂ_ｵ{ｦ｡｡AｽTｫOｫ皴ｱｪｺ Event ｯ牴e･X
                                    Call zsubLog(strLog$, "Warning: Invalid LoadPortID (intLp=[" & intLp & "]) for BatNo:[" & intBatNum% & "]", True)
                                End If
                                
                                ''-------------------------------------------------------------------------------------------------------------------
                                
                                
                                
                                
                                GlassBat = intBatNum% ' allen 20201016 fix last carrierSlot
                                
                                ' ﾌﾟﾛｾｽﾛｸﾞを書き込む
                                pData = g_typBatData(intBatNum%)
                                intAns% = fncSaveTheLotHistory%(pData, intSltNum%)
                                If intAns% <> 0 Then
                                    ' log
                                    Call zsubLog(strLog$, "Ans:[" & intAns% & "], BatNo:[" & intBatNum% & "], SlotNo:[" & intSltNum% & "]", True)
                                End If
                                ' log
                                Call zsubLog(strLog$, "Glass End Log, Batch:[" & intBatNum% & "], PortNo:[" & intPortNum% & "], Slot:[" & intSltNum% & _
                                                                 "], Status:[" & intStatus% & "], Q/R:[" & g_typBatData(intBatNum%).typWafer(intSltNum%).strQRCode$ & _
                                                                 "], GlassID:[" & g_typBatData(intBatNum%).typWafer(intSltNum%).strGlassID$ & "]")
                                If IsHostSupport() And IsOnlineState Then
                                    ' Rep. 2015/10/19 by Y.Tanabe ***>
                                    '' 収納先
                                    '' SubstDestination = CarrierID + ｽﾛｯﾄ番号
                                    'strData$ = Get_PortCarrierID(intPortNum%) + Format$(intSltNum%, "00")
                                    'g_typBatData(intBatNum%).typWafer(intSltNum%).typSubstGlass.strSubstDestination$ = strData$
                                    '
                                    '' 基板オブジェクトステータスを設定する
                                    'Call Set_SubstrateTransferState(intBatNum%, intSltNum%, E_SubstType.Glass, E_SubstState.AtDestination)
                                    'Call Set_SubstProcState(intBatNum%, intSltNum%, E_SubstType.Glass, E_SubstProcState.Processed)
                                
                                    ' Del. 2015/12/10 by Y.Tanabe ===>
                                    '' 収納先:SubstDestination = CarrierID + ｽﾛｯﾄ番号
                                    'strDestination$ = Get_PortCarrierID(intPortNum%) + Format$(intSltNum%, "00")
                                    'Call Set_SubstrateTransferState_Glass(E_SubstState.AtDestination, strDestination$, intBatNum%, intSltNum%, E_SubstType.Glass)
                                    '' <***
                                    ' <===
                                    ' Ins. 2015/12/10 by Y.Tanabe ***>
                                    g_clsStatusCtrl.SetSVID_CarrierSlotGlassIDList(intPortNum%, intSltNum%) = g_typBatData(intBatNum%).typWafer(intSltNum%).strGlassID$
                                    ' <***
                                
                                    ' ガラス処理完了データ報告
                                    Call g_clsEventCtrl.HostEvent_GlassProcessCompleteData(intPortNum%, intBatNum%, intSltNum%)
                                    
                                    ' ガラス処理完了報告
                                    Call g_clsEventCtrl.HostEvent_GlassProcessComplete(intPortNum%, intBatNum%, intSltNum%)
                                End If
                            End If
                            
                        Else
                            Call zsubLog(strLog$, "Glass Batch Number Error, GUP No:[" & CStr(intLp1%) & "], Slot No:[" & CStr(intSltNumC%) & "] , Batch No:[" & intBatNum% & "]", True)
                        End If
        
                        ' Glass ULD動作完了確認(ON)
                        lngReadCount& = 1
                        strComMsg$ = "GlassUloadCmpOn"
                        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPcAddr&, lngReadCount&)
                        If Iret% <> 0 Then
                            zfunSetGlassUnloadStatus = False
                            Exit Function
                        End If
                        
                    Else
                        Call zsubLog(strLog$, "SlotNo NG : GUP No:[" & CStr(intLp1%) & "], SlotNo:[" & CStr(intSltNumC%) & "]", True)
                    End If
                
                Else
                    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                        ' Bit OFF
                        .RelayData%(lngPcAddr&) = .RelayData%(lngPcAddr&) And (Not (intBit%))
                    End With
                    ' Glass ULD動作完了確認(OFF)
                    lngReadCount& = 1
                    strComMsg$ = "GlassUloadCmpOff"
                    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPcAddr&, lngReadCount&)
                    If Iret% <> 0 Then
                        zfunSetGlassUnloadStatus = False
                        Exit Function
                    End If
                End If
                intWord_Old%(intLp1%) = intWord%
            End If
            
        End If
        
        intBit% = BitShiftLeft(intBit%, 1)
        
    Next intLp1%

    zfunSetGlassUnloadStatus = True
    Exit Function

ExitFunc:
    Call zsubLog(strLog$, "Error Number :[" & CStr(Err.Number) & "], Error Description:[" & Err.Description & "], GUP No:[" & CStr(intLp1%) & "]", True)
    On Error GoTo 0
    zfunSetGlassUnloadStatus = False
    Exit Function
End Function

' Rep. 2015/11/19 by Y.Tanabe ***>
'' ---------------------------------------------------------------------------
'' 関数名：fncSetPeelPosGap
'' 機  能：ﾋﾟｰﾙ開始位置ｽﾞﾚ量をﾊﾞｯﾁﾃﾞｰﾀに反映する
'' 引  数：Integer : ﾎﾟｼﾞｼｮﾝ番号
'' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
'' ---------------------------------------------------------------------------
'Public Function fncSetPeelPosGap() As Long
'
'    Dim blnMinus    As Boolean
'    Dim intLen      As Integer
'    Dim intBatNum   As Integer
'    Dim intCasNum   As Integer
'    Dim intSlotNum  As Integer
'    Dim intWord     As Integer
'    Dim intSlotMax  As Integer
'    Dim lngRet      As Long
'    Dim lngAddr     As Long
'    Dim lngAns      As Long
'    Dim strGapSize  As String
'
'    Call Err.Clear
'    On Error GoTo ExitFunc
'
'    lngRet& = -1
'
'    ' ﾊﾞｯﾁ番号取得
'    intBatNum% = GetStageBatchNumber(E_StageKind.TurnTablePeel)
'    If intBatNum% < 1 Or MDEF_BAT_MAX% < intBatNum% Then
'        lngRet& = -2
'        GoTo ExitFunc
'    End If
'    ' ｽﾛｯﾄ番号取得
'    intSlotNum% = GetStageLDSlotNumber(E_StageKind.TurnTablePeel)
'    intSlotMax% = g_typSystemParam.typWaferMax.intMaxWafer(0)       ' LP1の最大枚数を取得する
'    If intSlotNum% < 1 Or intSlotMax% < intSlotNum% Then
'        lngRet& = -3
'        GoTo ExitFunc
'    End If
'
'    ' ﾋﾟｰﾙｽﾞﾚ長取得
'    lngAddr& = 1756&
'    intWord% = fncGetMelsecData_Word%(lngAddr&)
'    strGapSize$ = CStr(intWord%)
'    If Left(strGapSize$, 1) = "-" Then
'        ' ﾏｲﾅｽ記号を外す
'        blnMinus = True
'        strGapSize$ = Right(strGapSize$, Len(strGapSize$) - 1)
'    End If
'
'    intLen% = Len(strGapSize$)
'    If intLen% < 3 Then
'        ' 先頭に"0."を付ける
'        strGapSize$ = "0." & Right("00" & strGapSize$, 2)
'    Else
'        ' 小数点を補う
'        strGapSize$ = Left(strGapSize$, intLen% - 2) & "." & Right(strGapSize$, 2)
'    End If
'
'    If blnMinus Then
'        ' ﾏｲﾅｽ記号をｾｯﾄし直す
'        strGapSize$ = "-" & strGapSize$
'    End If
'
'    ' ﾊﾞｯﾁﾃﾞｰﾀに保存
'    g_typBatData(intBatNum%).typWafer(intSlotNum%).strPeelGapSize$ = strGapSize$
'
'    lngRet& = 0
'
'ExitFunc:
'    On Error GoTo 0
'    fncSetPeelPosGap& = lngRet&
'End Function
' <***

' 画面全体の再描写を設定する。
Public Property Let ptySetRedraw(ByVal blnTrdrawRequest As Boolean)

    m_RedrawRequest = m_RedrawRequest Or blnTrdrawRequest

End Property
' ----------------------------------------------------------------------------

Public Function fncServiceWatch(P_intPointer As Integer, _
                                P_lngWachSec As Long) As Boolean
    Dim lngOverCount    As Long
    Dim lngScanTime     As Long
    Dim lngWatchSecond  As Long
    Dim blnRtc          As Boolean
    '
    blnRtc = True
    If m_lngServiceWatch&(P_intPointer%) = 0 Then
        fncServiceWatch = blnRtc
        Exit Function
    End If
    '
    lngWatchSecond& = P_lngWachSec& * 10
    lngScanTime& = m_lngServiceWatch&(P_intPointer%)
    '
    lngOverCount& = CheckWaitCountLong(lngScanTime&, lngWatchSecond&)
    If lngOverCount& > 0 Then
        lngScanTime& = lngScanTime& + lngWatchSecond& * lngOverCount&
        '
        m_lngServiceWatch&(P_intPointer%) = lngScanTime&
        '
        blnRtc = False
    Else
        m_lngServiceWatch&(P_intPointer%) = GetNowTimer&()
    End If
    '
    fncServiceWatch = blnRtc
    '
End Function

Public Sub ServiceTimeUpWrite(ByVal P_strMessage1 As String, ByVal P_strMessage2 As String)

    Dim intFileNum      As Integer
    Dim intWeek         As Integer
    Dim strFileName     As String
    Dim strDirName      As String
    Dim strDate         As String
    Dim strTime         As String
    Dim strWriteMessage As String
    '
    Err.Clear: On Error Resume Next
    '
    Call GetNowLocalDate(strDate$, strTime$, intWeek%)
    '
    strDirName$ = g_typSystemParam.typLOG.strTimeUpLogDir$
    '
    ' 現在のエラーログファイル名
    ' 日付を追加
    strFileName$ = strDirName$ & "TimeUpLog-" & Right$(strDate$, 2) & ".txt"
    ' エラーファイルに保存する。
    intFileNum% = FreeFile
    Open strFileName$ For Append As #intFileNum%
    strWriteMessage$ = strDate$ & "_" & strTime$ & Space$(6) & "Message:[" & Trim$(P_strMessage1$) & " " & Trim$(P_strMessage2$) & "]"
    Print #intFileNum%, strWriteMessage$
    '' 最終送信データの保存
    Close #intFileNum%
    '
End Sub
'----------------------------------------------------------------------------
' 20200218 allen for alarm extend
' アラーム On/Off 処理
Private Sub m_SetEquipmentAlarmStatus()

    Dim blnUpDate           As Boolean              ' 更新ﾌﾗｸﾞ
    Dim intLp1              As Integer
    Dim intLp2              As Integer
    Dim intLp3              As Integer
    Dim intLp4              As Integer
    Dim intXor              As Integer
    Dim intOff              As Integer
    Dim intWork             As Integer
    Dim intResult           As Integer
    Dim lngRecNo            As Integer
    Dim intEqNo             As Integer
    Dim intPosNo            As Integer
    Dim lngMax              As Long
    Dim lngAns              As Long
    Dim lngIndex            As Long
    Dim lngLp               As Long
    Dim lngAdd              As Long
    Dim lngItemNo           As Long
    Dim strLog              As String
    Dim pOnList             As New NumericListClass ' 発生?ｱﾗｰﾑ番?ﾘｽ?
    Dim pStrList            As New StringListClass  ' 発生?ｱﾗｰﾑIDﾘｽ?
    Dim pNumList            As New NumericListClass ' 発生?ｱﾗｰﾑIDﾘｽ?
    Dim AlarmList           As AlarmListFileType
    Dim typAlmData          As SysAlarmDataType
    Dim typClrAlmData       As SysAlarmDataType ' 構造体の?身消?用
    Dim typAlarmHistory     As DbAlarmBodyType  ' データベース保存用?ーク
    Dim pAlmOnList          As New NumericListClass
    Dim pAlmNowList         As New NumericListClass
    Dim pAlmOffList         As New NumericListClass
    Dim pAlmOnEqList        As New NumericListClass
    Dim pAlmOffEqList       As New NumericListClass
    
    blnUpDate = False
    strLog$ = "m_SetEquipmentAlarmStatus"
' 20200218 allen for alarm extend
    ' Rep. 2015/10/05 by Y.Tanabe ***>
    'For intLp1% = 1 To g_typSystemParam.typEq.intEqCount%
    For intLp1% = 1 To SYS_EQ_ALARM_FILE_MAX%
        ' <***
        intEqNo% = intLp1%
        ' ア?ー?データク?ア用データ
        typClrAlmData.typArmList.EqNo% = intEqNo%
' 20200218 allen for alarm extend
        ' Ins. 2015/10/05 by Y.Tanabe ***>
        lngAdd& = MDEF_ALARM_ADD& + CLng((SYS_EQ_ALARM_MAX% * (intLp1% - 1)))
        ' <***
        ' 20230103 allen add for Bosch AL2 add
        If intLp1% = SYS_EQ_ALARM_FILE_MAX% Then
            lngAdd& = 30070
        End If
        
        For intLp2% = 1 To SYS_EQ_ALARM_MAX%

            ' PLCデータのAlarmビット?分だけを??用変?に保存
            With SysMelsecResponseData(enumMelsecDevice.emdDeviceR&)
            ' 20200218 allen for alarm extend
                ' Rep. 2015/10/05 by Y.Tanabe ***> ア?ー?拡張
                'm_typAlarm.intAlarmRelay(intLp2%) = .RelayData%(MDEF_ALARM_ADD& + (intLp2% - 1))
                m_typAlarm(intEqNo%).intAlarmRelay(intLp2%) = .RelayData%(lngAdd& + (intLp2% - 1))
                ' <***
            End With

            intXor% = 0
' 20200218 allen for alarm extend
            ' Rep. 2015/10/05 by Y.Tanabe ***>
            'With m_typAlarm
            With m_typAlarm(intEqNo%)
                ' <***
                ' 1スキ??前のデータと比較し、?違が?れば、データ更
                ' 20200218 allen for alarm extend新
                ' Rep. 2015/10/05 by Y.Tanabe ***> ア?ー?拡張
                'intXor% = g_typAlarm.intAlarmRelay(intLp2%) Xor .intAlarmRelay(intLp2%)
                intXor% = g_typAlarm(intEqNo%).intAlarmRelay(intLp2%) Xor .intAlarmRelay(intLp2%)

                ' <***
                If 0 <> intXor% Then

                    For intLp3% = 1 To SYS_PLC_ALARM_BIT%

                        typAlmData = typClrAlmData

                        If 0 <> BitGet(intXor%, intLp3% - 1) Then
                            ' 違うビット?分を抜き出し
                            lngRecNo% = ((intLp2% - 1) * SYS_PLC_ALARM_BIT%) + intLp3%

                            If 0 <> BitGet(.intAlarmRelay(intLp2%), intLp3% - 1) Then
                                Call pAlmOnList.Add(CLng(lngRecNo))
                                ' 20200218 allen for alarm extend
                                ' Ins. 2016/01/06 by Y.Tanabe ***>
                                Call pAlmOnEqList.Add(CLng(intEqNo%))

                                ' <***
                                ' 今回ONした
                                ' 配列の番?から、AlarmIDを取ってきて、そのIDのデータを追加する
                                If 0 <> GetAlarmDatafromAlarmNo(intEqNo%, lngRecNo%, AlarmList) Then
                                    GoSub LEventAlarmStatus_OnSet
                                    GoSub LEventAlarmStatus_Inc
                                    blnUpDate = True
                                End If

                            Else
                                Call pAlmOffList.Add(CLng(lngRecNo))
                                ' 20200218 allen for alarm extend
                                ' Ins. 2016/01/06 by Y.Tanabe ***>
                                Call pAlmOffEqList.Add(CLng(intEqNo%))

                                ' <***
                                ' 今回OFFした
                                ' 配列の番?から、AlarmIDを取ってきて、そのIDのデータを?索して、削?する
                                If 0 <> GetAlarmDatafromAlarmNo(intEqNo%, lngRecNo%, AlarmList) Then
                                    ' ア?ー?発生記憶のデータ番?を取ってくる
                                    intOff% = fncGetStatusNo(AlarmList.lngAlmID&)

                                    If 0 <> intOff% Then
                                        ' OFFするデータを取ってくる
                                        typAlmData = m_typAlarmStatus.typData(intOff%)
                                        GoSub LEventAlarmStatus_OffSet
                                        GoSub LEventAlarmStatus_Del             ' ONした記憶を消?
                                        GoSub LEventAlarmStatus_Db              ' Alarm data-base set
                                        blnUpDate = True
                                    End If
                                End If
                            End If
                        End If

                    Next intLp3%

                End If

            End With

        Next intLp2%

    Next intLp1%
    
    If IsHostSupport() Then
        If blnUpDate Then
        
            Call pAlmNowList.Clear
            lngLp = 1

            Do While (lngLp <= m_typAlarmStatus.intOnCount)
                Call pAlmNowList.Add(m_typAlarmStatus.typData(lngLp).typArmList.lngAlmID)
                lngLp = lngLp + 1
            Loop

            Call g_clsStatusCtrl.ExecUpdateAlarmState(pAlmNowList)
            
            lngLp = 0

            Do While (lngLp < pAlmOnList.Count)
            
                lngIndex = pAlmOnList.Numeric(lngLp)

                If lngIndex& < 1 Or SYS_ALARM_MAX% < lngIndex& Then
                    ' ｲﾝﾃﾞｯｸ??ﾍｴﾗｰ
                    Call zsubLog(strLog$, "AlarmOn-IndexRangeError, IndexNo:[" & lngIndex& & "]", True)
                Else
                ' 20200218 allen for alarm extend
                    ' Rep. 2015/10/05 by Y.Tanabe ***>
                    'If GetAlarmDatafromAlarmNo(1, lngIndex, AlarmList) <> 0 Then
                    ' 20200218 allen for alarm extend
                    ' Rep. 2016/01/06 by Y.Tanabe ===>
                    'intPosNo% = m_typAlarmStatus.typData(lngLp + 1).typArmList.EqNo%
                    intPosNo% = pAlmOnEqList.Numeric(lngLp)
                    ' <===
                    
                    If GetAlarmDatafromAlarmNo(intPosNo%, lngIndex, AlarmList) <> 0 Then

                        ' <***
                        With AlarmList
                            Call pStrList.Clear
                            Call pStrList.Add&(CStr(.SECSCode% Or &H80))
                            Call pStrList.Add&(CStr(.lngAlmID&))
                            Call pStrList.Add&(Trim$(.AlarmTextE$))
                            lngAns& = g_clsAlarmCtrl.CreateAlarmReport&(pStrList)
' 20200218 allen for alarm extend
                            ' Rep. 2015/11/30 by Y.Tanabe ***>
                            'If lngAns& <> 0 Then
                            If lngAns& < 0 Then
                                ' <***
                                ' ﾎｽ??清ﾗｰ
                                Call zsubLogEx(strLog$, pStrList, "AlarmOn-CreateAlarmReportError, Ans:[" & lngAns& & "]", True)
                            End If

                            g_clsStatusCtrl.SetSVID_AlarmID = .lngAlmID
                            g_clsAlarmCtrl.AlarmID = .lngAlmID
                            ' 20200218 allen for alarm extend
                            ' Rep. 2016/01/06 by Y.Tanabe ***>
                            'Call g_clsEventCtrl.HostEvent_AlarmCleared
                            Call g_clsEventCtrl.HostEvent_AlarmDetected
                            ' <***
                        End With

                    End If
                End If

                lngLp = lngLp + 1
            Loop
            
            lngLp = 0

            Do While (lngLp < pAlmOffList.Count)
            
                lngIndex = pAlmOffList.Numeric(lngLp)

                If lngIndex& < 1 Or SYS_ALARM_MAX% < lngIndex& Then
                    ' ｲﾝﾃﾞｯｸ??ﾍｴﾗｰ
                    Call zsubLog(strLog$, "AlarmOff-IndexRangeError, IndexNo:[" & lngIndex& & "]", True)
                Else
                ' 20200218 allen for alarm extend
                    ' Rep. 2015/10/05 by Y.Tanabe ***>
                    'If GetAlarmDatafromAlarmNo(1, lngIndex, AlarmList) <> 0 Then
                    ' Rep. 2016/01/06 by Y.Tanabe ==>
                    'intPosNo% = m_typAlarmStatus.typData(lngLp + 1).typArmList.EqNo%
                    intPosNo% = pAlmOffEqList.Numeric(lngLp)

                    ' <===
                    If GetAlarmDatafromAlarmNo(intPosNo%, lngIndex, AlarmList) <> 0 Then

                        ' <***
                        With AlarmList
                            Call pStrList.Clear
                            Call pStrList.Add&(CStr(.SECSCode% And &H7F))
                            Call pStrList.Add&(CStr(.lngAlmID&))
                            Call pStrList.Add&(Trim$(.AlarmTextE$))
                            lngAns& = g_clsAlarmCtrl.CreateAlarmReport&(pStrList)
' 20200218 allen for alarm extend
                            ' Rep. 2015/11/30 by Y.Tanabe ***>
                            'If lngAns& <> 0 Then
                            If lngAns& < 0 Then
                                ' <***
                                ' ﾎｽ??清ﾗｰ
                                Call zsubLogEx(strLog$, pStrList, "AlarmOff-CreateAlarmReportError, Ans:[" & lngAns& & "]", True)
                            End If

                            g_clsStatusCtrl.SetSVID_AlarmID = .lngAlmID
                            g_clsAlarmCtrl.AlarmID = .lngAlmID
                            ' 20200218 allen for alarm extend
                            ' Rep. 2016/01/06 by Y.Tanabe **>
                            'Call g_clsEventCtrl.HostEvent_AlarmDetected
                            Call g_clsEventCtrl.HostEvent_AlarmCleared
                            ' <***
                        End With

                    End If
                End If

                lngLp = lngLp + 1
            Loop
        
            Call Set_AlarmOnCount(m_typAlarmStatus.intOnCount)
        End If
    End If
    
    Exit Sub

    ' Alarm data-base set
LEventAlarmStatus_Db:

    ' DB使用判定
    If g_typSystemParam.typFunction.intDBSuport% <> 0 Then

        ' History DB Use
        If typAlmData.typArmList.AlarmHistory% <> 0 Then

            ' ア?ー?記録内容設定
            typAlarmHistory.AlmNum& = typAlmData.typArmList.lngAlmID&
            typAlarmHistory.AlmText$ = LengthLeft$(typAlmData.typArmList.AlarmTextE$, DEF_ALARM_TEXTLEN%)

            typAlarmHistory.AlmColor% = typAlmData.typArmList.DisplayColor%
            typAlarmHistory.AlmTime.StartDt$ = Left$(Trim$(typAlmData.strOnTime$) & Space$(8), 8)
            typAlarmHistory.AlmTime.StartTm$ = Right$(Space$(6) & Trim$(typAlmData.strOnTime$), 6)
            typAlarmHistory.AlmTime.EndDt$ = Left$(Trim$(typAlmData.strOffTime$) & Space$(8), 8)
            typAlarmHistory.AlmTime.EndTm$ = Right$(Space$(6) & Trim$(typAlmData.strOffTime$), 6)
            typAlarmHistory.AlmAccount$ = GetCurrentLoginUserName$
            typAlarmHistory.EqName$ = ""

            ' 記録
            intResult% = fncSaveTheAlarmHistory(g_typSystemParam.typOther.intBilingal%, typAlarmHistory)
            
            
            
        End If
    End If

    Return

    ' Alarm Data set
LEventAlarmStatus_OnSet:
    typAlmData.typArmList = AlarmList

    typAlmData.strOnTime$ = Format$(m_typMonitorScanEvent.strSystemDate$, "yyyymmdd") & Format$(m_typMonitorScanEvent.strSystemTime$, "hhnnss")
    typAlmData.strDispOnTime$ = Format$(m_typMonitorScanEvent.strSystemDate$, "yyyy/mm/dd") & " " & Format$(m_typMonitorScanEvent.strSystemTime$, "hh:nn:ss")
    typAlmData.strOffTime$ = ""
    
    ' 20230324 allen add alarm logs
            strLog$ = "m_SetEquipmentAlarmStatus"
            ' ア?ー?記録内容設定
            typAlarmHistory.AlmNum& = typAlmData.typArmList.lngAlmID&
            typAlarmHistory.AlmText$ = LengthLeft$(typAlmData.typArmList.AlarmTextE$, DEF_ALARM_TEXTLEN%)

            typAlarmHistory.AlmColor% = typAlmData.typArmList.DisplayColor%
            typAlarmHistory.AlmTime.StartDt$ = Left$(Trim$(typAlmData.strOnTime$) & Space$(8), 8)
            typAlarmHistory.AlmTime.StartTm$ = Right$(Space$(6) & Trim$(typAlmData.strOnTime$), 6)
            If typAlarmHistory.AlmNum& >= 2025 And typAlarmHistory.AlmNum& <= 2032 Then
                Dim lngPlcAddr         As Long
                Dim lngValue           As Long
                Dim intCount           As Integer
                lngPlcAddr& = 1780&
                Dim AlarmStep(16) As String
                intCount = 0
                
                For lngPlcAddr& = 1780 To 1796
                    lngValue& = fncGetMelsecData_Word(lngPlcAddr&)
                    '        lblStepNo(intCount%).Caption = CStr(lngValue&)
                    AlarmStep(intCount) = lngValue&
                    intCount = intCount + 1
                Next lngPlcAddr&
            
                Call zsubLog(strLog$, "[ALID] : " & typAlarmHistory.AlmNum & ", [AlmText] : " & typAlarmHistory.AlmText$ _
                & ", [Preparation] : " & AlarmStep(0) _
                & ", [Alignment Step] : " & AlarmStep(1) _
                & ", [Laser Step] : " & AlarmStep(2) _
                & ", [Glass Demount] : " & AlarmStep(3) _
                & ", [Turn Table Step] : " & AlarmStep(4) _
                & ", [Peel Unit Step] : " & AlarmStep(5) _
                & ", [Transfer Robot] : " & AlarmStep(6) _
                & ", [Glass Unloader Preparation]  : " & AlarmStep(7) _
                & ", [Glass Storage Robot] : " & AlarmStep(8) _
                & ", [Load Port 1] : " & AlarmStep(9) _
                & ", [Load Port 2] : " & AlarmStep(10) _
                & ", [Frame Loader1] : " & AlarmStep(11) _
                & ", [Frame Loader2] : " & AlarmStep(12) _
                & ", [Glass Unload Port 1] : " & AlarmStep(13) _
                & ", [Glass Unload Port 2] : " & AlarmStep(14) _
                & ", [Inspection Unit] : " & AlarmStep(15))
                
            End If

            '***>
    Return

    ' Alarm buffer set
LEventAlarmStatus_Inc:
    intWork% = m_typAlarmStatus.intOnCount% + 1

    If intWork% <= SYS_ALARM_MAX% Then
        m_typAlarmStatus.typData(intWork%) = typAlmData
        m_typAlarmStatus.intOnCount% = intWork%
    End If

    Return

    ' Alarm Off Time Set
LEventAlarmStatus_OffSet:
    typAlmData.strOffTime$ = Format$(m_typMonitorScanEvent.strSystemDate$, "yyyymmdd") & Format$(m_typMonitorScanEvent.strSystemTime$, "hhnnss")
    Return

    ' Alarm buffer delete
LEventAlarmStatus_Del:

    If m_typAlarmStatus.intOnCount% > 0 Then

        If intOff% = m_typAlarmStatus.intOnCount% Then

            m_typAlarmStatus.typData(intOff%) = typClrAlmData
        Else

            intWork% = intOff% + 1

            For intLp4% = intWork% To m_typAlarmStatus.intOnCount%
                ' Buffer を詰める
                m_typAlarmStatus.typData(intLp4% - 1) = m_typAlarmStatus.typData(intLp4%)
            Next intLp4%

            m_typAlarmStatus.typData(m_typAlarmStatus.intOnCount%) = typClrAlmData
        End If

        m_typAlarmStatus.intOnCount% = m_typAlarmStatus.intOnCount% - 1
    End If

    Return

End Sub
'----------------------------------------------------------------------------

' AlarmIDからアラーム発生記憶のどこに積まれているかを調べる
Private Function fncGetStatusNo(ByVal lngAlmID As Long) As Integer
    Dim intLp1          As Integer
    Dim intPosNo        As Integer

    intPosNo% = 0
    With m_typAlarmStatus
        For intLp1% = 1 To .intOnCount%
            If .typData(intLp1%).typArmList.lngAlmID& = lngAlmID& Then
                ' 発見！
                intPosNo% = intLp1%
                Exit For
            End If
        Next intLp1%
    End With

    fncGetStatusNo% = intPosNo%
End Function
'----------------------------------------------------------------------------

' ALCDの値を取得する
Public Function fncGetALCD(ByVal lngAlmID As Long, ByVal intSecsCode As Integer) As Integer
    Dim intRet      As Integer
    
    If fncGetStatusNo(lngAlmID&) > 0 Then
        intRet% = intSecsCode% Or &H80
    
    Else
        intRet% = intSecsCode%
    End If
    
    fncGetALCD% = intRet%

End Function

' 時間データの更新
Public Sub subDrawTime( _
    ByVal blnRedraw As Boolean, _
    ByRef typScanEvent As SysMonitorScanEventType)

    Dim strTime         As String
    
        strTime$ = Format$(typScanEvent.strSystemDate$, "mm/dd/yyyy") & Space$(1) & Format$(typScanEvent.strSystemTime$, "hh:nn:ss AM/PM")
    If frmMonitorMain.pnlTime.Caption <> strTime$ Or blnRedraw Then _
        frmMonitorMain.pnlTime.Caption = strTime$

    If g_blnDataLink Then
        frmMonitorMain.lblEQstate(0).Caption = "ON-LINK"
    Else
        frmMonitorMain.lblEQstate(0).Caption = "OFF-LINK"
    End If
    frmMonitorMain.lblEQstate(2).Caption = GetCurrentLoginUserName$
End Sub
'----------------------------------------------------------------------------

' 装置ステータスデータの更新
Private Sub subDrawEQState(ByVal blnRedraw As Boolean, _
                           ByRef typScanEvent As SysMonitorScanEventType)

    Dim intPos              As Integer
    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim lngPlcAddr2         As Long
    Dim intWord2            As Integer
    Dim strCaption          As String

    ' Mode
    Select Case g_intEQMode

        Case 1
                frmMonitorMain.lblEQstate(1).Caption = "MAINTENANCE"
        Case 2
                frmMonitorMain.lblEQstate(1).Caption = "MANUAL"
        Case 3
            frmMonitorMain.lblEQstate(1).Caption = "AUTO"

            If fncGetAutoStartup() = True Then
                frmMonitorMain.lblEQstate(1).Caption = frmMonitorMain.lblEQstate(1).Caption & " (During automatic start)"
            End If

        Case Else
            frmMonitorMain.lblEQstate(1).Caption = "None"
    End Select
    
    Select Case g_typSystemParam.typEquipment.strEquipmentModel

        Case "8101"

            If g_intWaferMode% = 1 Then
                frmMonitorMain.lblEQstate(3).Caption = "6 Inch"
            Else
                frmMonitorMain.lblEQstate(3).Caption = "8 Inch"
            End If
        
        Case "12102"

            If g_intWaferMode% = 1 Then

                ' Rep. 2015/10/08 by Y.Tanabe ***>
                'frmMonitorMain.lblEQstate(3).Caption = "8 Inch"
                If g_typSystemParam.typRecipe.intRecipeTypeCount = 1 Then
                    frmMonitorMain.lblEQstate(3).Caption = "12 Inch"
                Else
                    frmMonitorMain.lblEQstate(3).Caption = "8 Inch"
                End If

                ' <***
            Else
                frmMonitorMain.lblEQstate(3).Caption = "12Inch"
            End If
        
        Case Else
            frmMonitorMain.lblEQstate(3).Caption = "Unknown"
    End Select
    
    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    ''' >> martin 20170723
    '
    '    If g_clsSemiControl.Status_HostCtrl <> E_HostControlStatus.ehcs_ModeRemote Then
    '
    '        If frmBarcodeRead.OptProcessMode(1).Visible = False Then frmBarcodeRead.OptProcessMode(1).Visible = True                   '''martin 20170722
    '        If frmBarcodeRead.OptProcessMode(2).Visible = False Then frmBarcodeRead.OptProcessMode(2).Visible = True          '''martin 20170722
    '
    '    End If
    
    ''' << martin 20170723
    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    
    ' ﾎｽﾄﾓｰﾄ?\示
    If g_typSystemParam.typFunction.intHsmsSuport% <> 0 Or g_typSystemParam.typFunction.intSecsSuport% <> 0 Then
        strCaption$ = zfunGetOnlineStatus$
        frmMonitorMain.lblEQstate(5).Caption$ = strCaption$

        If g_clsSemiControl.Status_HostLine <> E_HostLineStatus.ehls_OnLine Then
            frmMonitorMain.lblEQstate(5).ForeColor = RGB(0, 0, 0)
            
        ElseIf g_clsSemiControl.Status_HostCtrl = E_HostControlStatus.ehcs_ModeRemote Then
            frmMonitorMain.lblEQstate(5).ForeColor = RGB(255, 0, 0)
    
            ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
            ''' >> martin 20170723
            '                 frmBarcodeRead.OptProcessMode(0).Value = True
            '            frmBarcodeRead.OptProcessMode(1).Visible = False         '''martin 20170722
            '            frmBarcodeRead.OptProcessMode(2).Visible = False         '''martin 20170722
    
            '    Dim lngValue            As Long
            '    Dim lngPC_Addr1         As Long
            '    Dim lngCount            As Long
            '    Dim strComMsg           As String
            '    Dim intRet              As Integer
            '    Dim lngProcessMode     As Long
            '
            '
            '    frmBarcodeRead.OptProcessMode(0).Value = True     ''' martin 20170722
            '
            '    lngProcessMode& = 0&             ''' Production
            '
            '    '''
            '
            '    lngPC_Addr1& = 1045&
            '    lngValue& = lngProcessMode&
            '
            '    Call subSetMelsecData_Word(lngPC_Addr1&, lngValue&)                         ''' , enumMelsecDevice.emdDeviceR)
            '
            '    lngCount& = 1
            '    strComMsg$ = "Write To D1045"
            '    intRet% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr1, lngCount&)                   '''', enumMelsecDevice.emdDeviceR)
            '
    
            ''' << martin 20170723
            ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
            
        ElseIf g_clsSemiControl.Status_HostCtrl = E_HostControlStatus.ehcs_ModeLocal Then
            frmMonitorMain.lblEQstate(5).ForeColor = RGB(0, 0, 255)
        End If
    End If
    
    ' パ??ータID表示
    If 0 < g_intParamNo% Then
        frmMonitorMain.lblEQstate(4).Caption = g_typParamData(g_intParamNo%).strParamID$
    End If
    
    ' ?置ステータスデータの表示
    Call subDispEQState
    
    Call subDispControlJobID

    ' カセットステータスデータの表示
    Call subDispCasState

    ' ?イ?画面?ーザ情報表示
    Call subMainFormLeazer

    ' ?イ?画面現在値データ情報表示
    Call subMainFormRealData
    
    ' ?ッセージテキスト表示
    Call subMsgTextDisp

End Sub
'----------------------------------------------------------------------------

' 装置ステータスデータの表示
Private Sub subDispEQState()
        '<EhHeader>
        On Error GoTo PROC_ERROR
        '</EhHeader>

        Dim Lp1                 As Integer
        Dim intPosMax           As Integer
        Dim intPosKind          As Integer
        Dim intPortNum          As Integer
        Dim intPosIndex         As Integer
        Dim intProcStatus       As Integer
        Dim intCoverStatus      As Integer
        Dim intCarrierKind      As Integer
        Dim intCasNum           As Integer
        Dim intSlotNum          As Integer
        Dim intBatchNum         As Integer
        Dim intExistStatus      As Integer
        Dim intWord             As Integer
        Dim Lp2                 As Long
        Dim lngPlcAddr          As Long
        Dim lngPlcAddr2         As Long
        Dim lngBackColor        As Long
        Dim lngLp2              As Long
        Dim strStatus           As String
        Dim strInsStatus        As String
        Dim strCaption          As String
        Dim strTag              As String
        Dim blnVisible          As Boolean
        ' allen 20181206 PL occupied
        Dim strPrePL           As String    ' previously PL
        Dim strCurPL           As String    ' current PL
        Dim intCurSlot          As Integer
        Dim intCurCas           As Integer
        Dim intPreSlot          As Integer
        Dim intPreCas           As Integer
        Dim intLDSlotNum     As Integer
        Dim strWaferID            As String
        Static lngTime1         As Long
        Static bPeelStart       As Boolean
    '    Dim Old_ClearPJ(0 To 3) As String ' allen 20210803
    '    Dim New_ClearPJ(0 To 3) As String ' allen 20210803
    '    Dim ClearPJ As Integer ' allen 20210803
        ' 20230223 allen CJPJ del
        Dim strPreLP1          As String
        Dim strPreLP2          As String
        Dim strCurLP1          As String
        Dim strCurLP2          As String
    
100     strPreLP1 = frmMonitorMain.lblCID(0)
102     strPreLP2 = frmMonitorMain.lblCID(1)


104     strPrePL = frmMonitorMain.lblState(5).Caption
        ' allen 20181206 PL occupied
        ' ?ードポート?
    
106     intPosMax% = g_typSystemParam.typWaferMax.intPortCount%
    
108     For Lp1% = 1 To intPosMax%
    
110         intPortNum% = g_typSystemParam.typLoadPort(Lp1%).intPortNum%
112         intPosKind% = g_typSystemParam.typLoadPort(Lp1%).intPosKind%
        
114         intProcStatus% = GetCarrierProcStatus(intPortNum%)
116         strStatus$ = GetCarrierStatusName(intPortNum%)
118         lngBackColor& = GetCarrierStatusBackColor(intPortNum%)
        
120         If intProcStatus% <> 0 Then
122             frmMonitorMain.picCasette(intPortNum% - 1).Visible = True
124             frmMonitorMain.shpCasPosition(intPortNum% - 1).BackColor = lngBackColor&
126             frmMonitorMain.lblSlotInfo1(intPortNum% - 1).Caption = strStatus$
128             frmMonitorMain.lblSlotInfo1(intPortNum% - 1).BackColor = lngBackColor&
            Else
130             frmMonitorMain.picCasette(intPortNum% - 1).Visible = False
132             frmMonitorMain.shpCasPosition(intPortNum% - 1).BackColor = vbWhite
134             frmMonitorMain.lblSlotInfo1(intPortNum% - 1).Caption = ""
136             frmMonitorMain.lblSlotInfo1(intPortNum% - 1).BackColor = vbWhite
            End If
        
            ' ｶｾｯﾄ ｶﾊﾞｰﾛｯ?ｱﾝﾛｯ?
138         intCoverStatus% = (Get_OpenerDoorState(Lp1%) * 2) + Get_CarrierDockStatus(Lp1%) '==========akliu20181108

140         If intCoverStatus% = 0 Then
142             frmMonitorMain.lblLUPCover(intPortNum% - 1).Caption = "Close"
144             frmMonitorMain.lblLUPCover2(intPortNum% - 1).Caption = "Undock"

146             frmMonitorMain.lblLUPCover(intPortNum% - 1).BackColor = vbGreen
148             frmMonitorMain.lblLUPCover2(intPortNum% - 1).BackColor = vbRed
        
150         ElseIf intCoverStatus% = 1 Then

152             frmMonitorMain.lblLUPCover(intPortNum% - 1).Caption = "Close"
154             frmMonitorMain.lblLUPCover2(intPortNum% - 1).Caption = "Undock" '=======akliu20181108

156             frmMonitorMain.lblLUPCover(intPortNum% - 1).BackColor = vbGreen
158             frmMonitorMain.lblLUPCover2(intPortNum% - 1).BackColor = vbGreen
        
160         ElseIf intCoverStatus% = 2 Then

162             frmMonitorMain.lblLUPCover(intPortNum% - 1).Caption = "Open"
164             frmMonitorMain.lblLUPCover2(intPortNum% - 1).Caption = "Undock"

166             frmMonitorMain.lblLUPCover(intPortNum% - 1).BackColor = vbRed
168             frmMonitorMain.lblLUPCover2(intPortNum% - 1).BackColor = vbRed
        
170         ElseIf intCoverStatus% = 3 Then

172             frmMonitorMain.lblLUPCover(intPortNum% - 1).Caption = "Open"
174             frmMonitorMain.lblLUPCover2(intPortNum% - 1).Caption = "Dock"

176             frmMonitorMain.lblLUPCover(intPortNum% - 1).BackColor = vbRed
178             frmMonitorMain.lblLUPCover2(intPortNum% - 1).BackColor = vbGreen
        
            Else
180             frmMonitorMain.lblLUPCover(intPortNum% - 1).Caption = ""
182             frmMonitorMain.lblLUPCover2(intPortNum% - 1).Caption = ""
184             frmMonitorMain.lblLUPCover(intPortNum% - 1).BackColor = vbWhite
186             frmMonitorMain.lblLUPCover2(intPortNum% - 1).BackColor = vbWhite
            End If
    
            ' ｶｾｯﾄ種別ｽﾃｰﾀ?
188         intCarrierKind% = GetCarrierKind(Lp1%)

190         If intCarrierKind% = 1 Then
192             frmMonitorMain.lblSlotInfo2(intPortNum% - 1).Caption = "12Inch25Slot"
        
194         ElseIf intCarrierKind% = 2 Then

196             frmMonitorMain.lblSlotInfo2(intPortNum% - 1).Caption = "12Inch13Slot"
        
198         ElseIf intCarrierKind% = 3 Then

200             frmMonitorMain.lblSlotInfo2(intPortNum% - 1).Caption = "8Inch25Slot"
            
202         ElseIf intCarrierKind% = 4 Then

204             frmMonitorMain.lblSlotInfo2(intPortNum% - 1).Caption = "8Inch13Slot"

            Else
206             frmMonitorMain.lblSlotInfo2(intPortNum% - 1).Caption = ""
            End If
        
208     Next Lp1%
    
        '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    
        ' ステージの状態を表示する
210     intPosMax% = g_typSystemParam.typWaferMax.intStageMax%                      '''' wafer picture
    
212     For Lp2& = 0 To intPosMax% - 1
    
214         intProcStatus% = GetStageProcStatus(Lp2&)
        
216         If intProcStatus% <> 0 Then
                ' ｶｾｯﾄ/ｽﾛｯﾄNo.
218             intCasNum% = GetStageLDCarrierNumber(Lp2&)
220             intSlotNum% = GetStageLDSlotNumber(Lp2&)
222             intBatchNum% = GetStageBatchNumber(Lp2&)
            
                ' WaferID取得
224             frmMonitorMain.lblWaferID(Lp2&).Caption = fncGetWaferID(intBatchNum%, intCasNum% * 100 + intSlotNum%)
226             frmMonitorMain.lblSlot(Lp2&).Caption = Format$(intSlotNum%, "00")
                ' ポジシ??ステータス名称取得
228             strStatus$ = GetStageStatusName(Lp2&)
                ' Ins. 2015/10/13 by Y.Tanabe ***>
230             strInsStatus$ = GetStageInspectPosName(Lp2&)
232             strStatus$ = strStatus$ & " " & strInsStatus$
                ' <***
234             lngBackColor& = GetStageStatusBackColor(Lp2&)
236             frmMonitorMain.lblState(Lp2&).Caption = strStatus$
238             frmMonitorMain.lblState(Lp2&).BackColor = lngBackColor&
            
240             intExistStatus = GetStageExistStatus(Lp2&)
242             frmMonitorMain.uiWfrGls1(Lp2&).iPortNo = intCasNum%

                ' ウェハのみ
244             If intExistStatus = E_SlotExistStatus.WaferIn Then
246                 frmMonitorMain.uiWfrGls1(Lp2&).iStaWfrGls = [1.Wafer]
248                 If Lp2 = 13 Or Lp2 = 14 Or Lp2 = 15 Or Lp2 = 16 Then
250                 frmInspect.uiWfrGls1(Lp2&).iPortNo = intCasNum%
252                 frmInspect.uiWfrGls1(Lp2&).iStaWfrGls = [1.Wafer] '[1.Wafer] ' 20230104 allen add
                    End If

            
                    ' ガ?スのみ
254             ElseIf intExistStatus = E_SlotExistStatus.GlassIn Then
256                 frmMonitorMain.uiWfrGls1(Lp2&).iStaWfrGls = [2.Glass]
258                 If Lp2 = 13 Or Lp2 = 14 Or Lp2 = 15 Or Lp2 = 16 Then
260                 frmInspect.uiWfrGls1(Lp2&).iPortNo = intCasNum%
262                 frmInspect.uiWfrGls1(Lp2&).iStaWfrGls = [2.Glass] ' 20230104 allen add
                    End If

                Else
264                 frmMonitorMain.uiWfrGls1(Lp2&).iStaWfrGls = [3.WfrGls]
266                 If Lp2 = 13 Or Lp2 = 14 Or Lp2 = 15 Or Lp2 = 16 Then
268                 frmInspect.uiWfrGls1(Lp2&).iPortNo = intCasNum%
270                 frmInspect.uiWfrGls1(Lp2&).iStaWfrGls = [3.WfrGls] ' 20230104 allen add
                    End If

                End If

            Else
        
                '''''' nothing , no wafer
        
272             frmMonitorMain.lblWaferID(Lp2&).Caption = ""
274             frmMonitorMain.lblSlot(Lp2&).Caption = ""
276             frmMonitorMain.lblState(Lp2&).Caption = ""
278             frmMonitorMain.lblState(Lp2&).BackColor = vbWhite
            
280             frmMonitorMain.uiWfrGls1(Lp2&).iStaWfrGls = [0.None]
            
                '20230104 allen add
282             If Lp2 = 13 Or Lp2 = 14 Or Lp2 = 15 Or Lp2 = 16 Then
                'frmInspect.lblWaferID(Lp2&).Caption = ""
284             frmInspect.lblSlot(Lp2&).Caption = ""
286             frmInspect.lblState(Lp2&).Caption = ""
288             frmInspect.lblState(Lp2&).BackColor = vbWhite
            
290             frmInspect.uiWfrGls1(Lp2&).iStaWfrGls = [0.None]
                End If

            End If
        
            ' allen 20181206 pccupied PL
292         If Lp2& = 5 Then
294             strCurPL = strStatus$
            End If
            ' allen 20181206 pccupied PL
        
296     Next Lp2&
    
        ' allen 20181206 pccupied PL
    ' ---- Unoccupied -> Occupied SLSM01
        '---------------------------------billy 0215--------------------------------
298     If g_clsSemiControl.Status_HostCtrl = E_HostControlStatus.ehcs_ModeRemote Then
300         If 1 = fncGetMelsecData_Word(1774&) Then
302             If Trim(frmMonitorMain.lblState(5).Caption) <> "" Then
304                 lngPlcAddr& = 1585
306                 intWord% = fncGetMelsecData_WordBCD(lngPlcAddr& + 1)
308                 intLDSlotNum = intWord% Mod 100
    '                Call WriteTxt2(Format(Now(), "yyyy-mm-dd-hh:nn:ss") & " Peel1   intLDSlotNum=" & intLDSlotNum & " intBatchNum%=" & intBatchNum%)
310                 intBatchNum% = fncGetMelsecData_WordBCD(lngPlcAddr& + 3)
                
                    'Call WriteTxt2(Format(Now(), "yyyy-mm-dd-hh:nn:ss") & " Peel2   start ok   intPreSlot%=" & intPreSlot% & "  intCurSlot%=" & intCurSlot% & "  intCurCas%=" & intCurCas% & "  intPreCas%=" & intPreCas% & intCurCas% & "  intPreCas%=" & intPreCas% & "  intBatchNum%=" & intBatchNum% & "  intLDSlotNum=" & intLDSlotNum & "  .strWaferID$=" & g_typBatData(intBatchNum%).typWafer(intLDSlotNum%).strWaferID$)
                
312                 strWaferID$ = g_typBatData(intBatchNum%).typWafer(intLDSlotNum%).strWaferID$
314                 g_typBatData(intBatchNum%).typWafer(intLDSlotNum).typSubstWafer.strSubstLocSubstID$ = strWaferID$       ' WID 3503
316                 g_typBatData(intBatchNum%).typWafer(intLDSlotNum).typSubstWafer.strSubstLocID = "PL" & g_typBatData(intBatchNum%).typWafer(intLDSlotNum).strTableID  ' allen 20190730 for Dresden -> PL + TableNum' 3501
                
318                 Call g_clsEventCtrl.HostEvent_SLSM(1, intBatchNum%, intLDSlotNum, E_SubstType.Wafer)
                        
                
320                 With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
322                     .RelayData%(1774&) = 0
                    End With
                
324                 Call fncPLC_DynamicWrite("1774 Peel Start", 1774&, 1&)
                End If
            
        
            End If
        End If
    
    '---- Occupied -> Unoccupied SLSM02
326     If (strCurPL = "No wafer" Or strCurPL = "With wafer" Or strCurPL = "") And strPrePL = "Peeling completed" Then
328                 lngPlcAddr& = 1585
    '                intBatchNum% = Me.BatchNumber
    '                intBatchNum% = m_typPosData(eOld).intBatNum%
    '                intLDSlotNum% = m_typPosData(eOld).intSlotNum%
330                 intWord% = fncGetMelsecData_WordBCD(lngPlcAddr& + 1)
332                 intLDSlotNum = intWord% Mod 100
334                 intBatchNum% = fncGetMelsecData_WordBCD(lngPlcAddr& + 3)
336                 If intBatchNum% <> 0 And intLDSlotNum <> 0 Then
338                     strWaferID$ = g_typBatData(intBatchNum%).typWafer(intLDSlotNum%).strWaferID$
340                     g_typBatData(intBatchNum%).typWafer(intLDSlotNum).typSubstWafer.strSubstLocSubstID$ = strWaferID$       ' WID 3503
342                     g_typBatData(intBatchNum%).typWafer(intLDSlotNum).typSubstWafer.strSubstLocID = "PL" & g_typBatData(intBatchNum%).typWafer(intLDSlotNum).strTableID ' allen 20190730 for Dresden -> PL + TableNum' 3501
344                     Call g_clsEventCtrl.HostEvent_SLSM(2, intBatchNum%, intLDSlotNum%, E_SubstType.Wafer)
    '                   Call g_clsEventCtrl.HostEvent_SLSM(intSLSM%, intBatchNum%, intLDSlotNum%, E_SubstType.Wafer)
                    End If
        End If


346     For Lp1% = 1 To g_typSystemParam.typWaferMax.intPortCount%                      '''' status text
    
348         intPortNum% = g_typSystemParam.typLoadPort(Lp1%).intPortNum%
350         intPosKind% = g_typSystemParam.typLoadPort(Lp1%).intPosKind%
    
            ' Port Transfer State
352         Select Case Get_PortTransferState(intPortNum%)

                Case E_LP_TransferState.OutOfService
354                 strCaption$ = "OUT OF SERVICE"
356                 lngBackColor& = &H8000000F
            
358             Case E_LP_TransferState.TransferBlocked
360                 strCaption$ = "TRANSFER BLOCKED"
362                 lngBackColor& = &H8000000F
            
364             Case E_LP_TransferState.ReadyToLoad
366                 strCaption$ = "READY TO LOAD"
368                 lngBackColor& = vbGreen
            
370             Case E_LP_TransferState.ReadyToUnload
372                 strCaption$ = "READY TO UNLOAD"
374                 lngBackColor& = vbCyan
        
376             Case E_LP_TransferState.NoState
378                 strCaption$ = "NO STATE"
380                 lngBackColor& = &H8000000F
            End Select
        
382         strTag$ = frmMonitorMain.pnlPortTransferState(intPortNum% - 1).Tag

384         If strTag$ <> strCaption$ Then
386             frmMonitorMain.pnlPortTransferState(intPortNum% - 1).Caption = strCaption$
388             frmMonitorMain.pnlPortTransferState(intPortNum% - 1).BackColor = lngBackColor&
390             frmMonitorMain.pnlPortTransferState(intPortNum% - 1).Tag = strCaption$
            End If
        
392         If g_typSystemParam.typFunction.intOHTSupport% <> 0 Then

                ' OHT Auto/Manual
394             If Get_AccessModeState(intPortNum%) = AccessModeAuto Then
396                 strCaption$ = "AUTO"
398                 lngBackColor& = vbGreen
                Else
400                 strCaption$ = "MANUAL"
402                 lngBackColor& = &H8000000F
                End If

404             strTag$ = frmMonitorMain.pnlAccessMode(intPortNum% - 1).Tag

406             If strTag$ <> strCaption$ Then
408                 frmMonitorMain.pnlAccessMode(intPortNum% - 1).Caption = "OHT"
410                 frmMonitorMain.pnlAccessMode(intPortNum% - 1).BackColor = lngBackColor&
412                 frmMonitorMain.pnlAccessMode(intPortNum% - 1).Tag = strCaption$
                End If
            End If
        
            ' ポート予約状態
414         Select Case Get_PortReserveState(intPortNum%)

                Case E_PortReserveState.NotReserved
416                 strCaption$ = "NOT RESERVED"
418                 lngBackColor& = &H8000000F
            
420             Case E_PortReserveState.Reserved
422                 strCaption$ = "RESERVED"
424                 lngBackColor& = vbGreen
            End Select

426         strTag$ = frmMonitorMain.pnlReserveState(intPortNum% - 1).Tag

428         If strTag$ <> strCaption$ Then
430             frmMonitorMain.pnlReserveState(intPortNum% - 1).Caption = strCaption$
432             frmMonitorMain.pnlReserveState(intPortNum% - 1).BackColor = lngBackColor&
434             frmMonitorMain.pnlReserveState(intPortNum% - 1).Tag = strCaption$
            End If
        
436         If g_typSystemParam.typFunction.intRFIDSupport% <> 0 Then
    
                ' RFID Use/Unuse
438             If Get_RFIDState(intPortNum%) = E_RFIDState.Use Then
440                 strCaption$ = "RFID Enable"
442                 lngBackColor& = vbGreen
                Else
444                 strCaption$ = "RFID Disable"
446                 lngBackColor& = &H8000000F
                End If

448             strTag$ = frmMonitorMain.pnlRFIDMode(intPortNum% - 1).Tag

450             If strTag$ <> strCaption$ Then
452                 frmMonitorMain.pnlRFIDMode(intPortNum% - 1).Caption = "RFID"
454                 frmMonitorMain.pnlRFIDMode(intPortNum% - 1).BackColor = lngBackColor&
456                 frmMonitorMain.pnlRFIDMode(intPortNum% - 1).Tag = strCaption$
                End If
        
                ' RFID 読取状態
458             Select Case Get_CarrierIDStatus(intPortNum%)

                    Case E_CarrierIDStatus.ID_VerificationOK
460                     strCaption$ = "ID READ OK"
462                     lngBackColor& = vbGreen
                
464                 Case E_CarrierIDStatus.ID_VerificationFailed
466                     strCaption$ = "ID READ NG"
468                     lngBackColor& = vbRed
                
470                 Case E_CarrierIDStatus.WaitingForHost

472                     If IsOnlineRemoteState() Then
474                         strCaption$ = "WAITING FOR HOST"
                        Else
476                         strCaption$ = "WAITING FOR RECOVERY"
                        End If

478                     lngBackColor& = vbGreen
                
480                 Case Else

482                     If Get_RFIDReadReq(intPortNum%) Then
484                         If fncGetRFIDResultNG(intPortNum%) Then
486                             strCaption$ = "ID READ NG"
488                             lngBackColor& = vbRed
                            Else
490                             strCaption$ = "ID READ"
492                             lngBackColor& = vbGreen
                            End If

                        Else
494                         strCaption$ = "ID NOT READ"
496                         lngBackColor& = &H8000000F
                        End If

                End Select

498             strTag$ = frmMonitorMain.pnlRFIDReadState(intPortNum% - 1).Tag

500             If strTag$ <> strCaption$ Then
502                 frmMonitorMain.pnlRFIDReadState(intPortNum% - 1).Caption = strCaption$
504                 frmMonitorMain.pnlRFIDReadState(intPortNum% - 1).BackColor = lngBackColor&
506                 frmMonitorMain.pnlRFIDReadState(intPortNum% - 1).Tag = strCaption$
                End If
        
                ' ID Data
508             strCaption$ = Get_PortCarrierID(intPortNum%)
510             strTag$ = frmMonitorMain.lblCID(intPortNum% - 1).Tag

512             If strTag$ <> strCaption$ Then
514                 frmMonitorMain.lblCID(intPortNum% - 1).Caption = strCaption$
516                 frmMonitorMain.lblCID(intPortNum% - 1).Tag = strCaption$
                End If
            
            End If
        
518     Next Lp1%
    

        ' ﾚｰｻﾞ ｽﾃｰﾀ?
520     lngPlcAddr& = 1532&                               ''' laser   0:･ｼｳBｲz 1:ｳBｲz､､
522     intWord% = fncGetMelsecData_WordBCD(lngPlcAddr&)

524     If intWord% <> 0 Then
526         frmMonitorMain.lblLaserONOFF.Caption = "Laser ON"

528         frmMonitorMain.lblLaserONOFF.BackColor = vbMagenta
        
            ' Ins. 2015/10/01 by Y.Tanabe ***>
530         If mblnLaserWarningFlag Then
532             frmMonitorMain.lblLaserWarning.Visible = True
            End If

            ' <***
        Else

534         frmMonitorMain.lblLaserONOFF.Caption = "Laser OFF"

536         frmMonitorMain.lblLaserONOFF.BackColor = vbCyan
            ' Ins. 2015/10/01 by Y.Tanabe ***>
538         frmMonitorMain.lblLaserWarning.Visible = False
            ' <***
        End If
    
540     lngPlcAddr& = 1535&                                     '''' 0:Table1 ｬｰLaser､隕V      1:Table2 ｬｰLaser､隕V
542     intWord% = fncGetMelsecData_WordBCD(lngPlcAddr&)

544     If intWord% = 0 Then
546         frmMonitorMain.lblTTID(0).Caption = "TT-1"
548         frmMonitorMain.lblTTID(1).Caption = "TT-2"
        Else
550         frmMonitorMain.lblTTID(0).Caption = "TT-2"
552         frmMonitorMain.lblTTID(1).Caption = "TT-1"
        End If
    
        'Peelのプ?グ?スバー最大値設定
554     lngPlcAddr& = 1776&                                 ''''' Peelｵｲｧ�?Em   mm
556     intWord% = fncGetMelsecData_Word(lngPlcAddr&)

558     If 0 < intWord% Then
560         frmMonitorMain.pgbPeel.Max = intWord%
        End If
    
        'Peelのプ?グ?スバー現在値表示
562     lngPlcAddr& = 1775&
564     intWord% = fncGetMelsecData_Word(lngPlcAddr&)

566     If frmMonitorMain.pgbPeel.Max < intWord% Then
568         intWord% = frmMonitorMain.pgbPeel.Max
570     ElseIf intWord% < 0 Then
572         intWord% = 0
        Else
574         frmMonitorMain.pgbPeel.Value = intWord%
        End If
    
        ' Ins. 2015/10/06 by Y.Tanabe ***>
        ' ア?イ??トオフセットX(0.00mm)
   
576     lngPlcAddr& = 1772&
578     intWord% = fncGetMelsecData_Word(lngPlcAddr&)
        Dim tmp1 As String
580     tmp1 = Format((CSng(intWord%) / 100!), "0.00")
582     tmp1 = Replace$(tmp1, ",", ".")
    
584     frmMonitorMain.lblALOffsetX.Caption = tmp1
    
        ' ???????????Y(0.00mm)
586     lngPlcAddr& = 1773&
588     intWord% = fncGetMelsecData_Word(lngPlcAddr&)
590     tmp1 = Format((CSng(intWord%) / 100!), "0.00")
592     tmp1 = Replace$(tmp1, ",", ".")
    
594     frmMonitorMain.lblALOffsetY.Caption = tmp1
        ' <***
    
        ' Ins. 2015/10/07 by Y.Tanabe ***>
        ' ?置ドア開閉状態表示
596     lngPlcAddr& = 1524&
598     intWord% = fncGetMelsecData_Word(lngPlcAddr&)

600     For Lp1% = 0 To 13
602         blnVisible = BitGet(intWord%, Lp1%) > 0
604         frmMonitorMain.shpDoorOverall(Lp1%).Visible = blnVisible
606         frmMonitorMain.shpDoor(Lp1%).Visible = blnVisible
608     Next Lp1%
        ' 20230223 allen CJPJ del
    
610     strCurLP1 = frmMonitorMain.lblCID(0)
612     strCurLP2 = frmMonitorMain.lblCID(1)

    
          ' 20211018 allen add
614     lngPlcAddr& = 4228&
616     intWord% = fncGetMelsecData_Word(lngPlcAddr&)
618     tmp1 = Format((CSng(intWord%) / 100), "0.00")
620     frmMonitorMain.ALAngle.Caption = tmp1
        ' <***
    

    


    '<EhFooter>
PROC_EXIT:
        Exit Sub

PROC_ERROR:

'akliu20241119 insert error handling in form display
        Call zsubLog("subDispEQState", " at Line " & Erl, True)
        GoTo PROC_EXIT
    '</EhFooter>
End Sub
'----------------------------------------------------------------------------

Private Sub subDispControlJobID()
    Dim Lp1             As Integer
    Dim intPortMax      As Integer
    Dim intPosKind      As Integer
    Dim intPortNum      As Integer
    Dim intBatchNum     As Integer
    Dim strCJID         As String
    Dim strTag          As String
    
    ' Control Job ID を表示する
    intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
    For Lp1% = 1 To intPortMax%
        intPortNum% = g_typSystemParam.typLoadPort(Lp1%).intPortNum%
        intBatchNum% = GetCarrierBatchNumber(intPortNum%)
        
        strCJID$ = ""
        intPosKind% = g_typSystemParam.typLoadPort(Lp1%).intPosKind%
        If intPosKind% = CInt(E_LoadPortPosKind.LoadPort1) Then
            strTag$ = frmMonitorMain.lblCJID1.Tag ' allen 20190730 mark
            If Get_PortCarrierOn(intPortNum%) Then
                If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
                    strCJID$ = Trim$(g_typBatData(intBatchNum%).strConrolJobID$)
                End If
            End If
            If strCJID$ = "" Then
                strCJID$ = String(16, "-")
            End If
            If strCJID$ <> strTag Then
                frmMonitorMain.lblCJID1.Tag$ = strCJID$ ' allen 20190730 mark
                frmMonitorMain.lblCJID1.Caption = strCJID$
            End If
            
        ElseIf intPosKind% = CInt(E_LoadPortPosKind.LoadPort2) Then
            strTag$ = frmMonitorMain.lblCJID2.Tag
            If Get_PortCarrierOn(intPortNum%) Then
                If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
                    strCJID$ = Trim$(g_typBatData(intBatchNum%).strConrolJobID$)
                End If
            End If
            If strCJID$ = "" Then
                strCJID$ = String(16, "-")
            End If
            If strCJID$ <> strTag Then
                frmMonitorMain.lblCJID2.Tag$ = strCJID$
                frmMonitorMain.lblCJID2.Caption = strCJID$
            End If
        End If
    Next Lp1

End Sub

' Ins. 2015/10/13 by Y.Tanabe ***>
' FrameID取得
Public Function fncGetFrameID(ByVal intBatNo As Integer, ByVal intCasSlot As Integer) As String
    
    Dim strRet      As String
    Dim intCasNo    As Integer
    Dim intSlotNo   As Integer
    Dim intMaxSlot  As Integer
    
    Call Err.Clear
    On Error GoTo ExitFunc

    intCasNo% = intCasSlot% \ 100
    intSlotNo% = intCasSlot% Mod 100
    
    If intCasNo < 1 Or 2 < intCasNo Then
        ' ｶｾｯﾄﾚﾝｼﾞｵｰﾊﾞｰ
        GoTo ExitFunc
    End If
    
    intMaxSlot% = g_typSystemParam.typWaferMax.intMaxWafer(intCasNo% - 1)
    If intSlotNo% < 1 Or intMaxSlot% < intSlotNo% Then
        ' ｽﾛｯﾄﾚﾝｼﾞｵｰﾊﾞｰ
        GoTo ExitFunc
    End If
    '
    If intBatNo% < 1 Or MDEF_BAT_MAX% < intBatNo% Then
        ' ﾊﾞｯﾁﾚﾝｼﾞｵｰﾊﾞｰ
        GoTo ExitFunc
    End If
    '
    strRet$ = g_typBatData(intBatNo%).typWafer(intSlotNo%).strFrameID$
    
ExitFunc:
    On Error GoTo 0
    If strRet$ = "" Then
        strRet$ = "-----------------"
    End If
    fncGetFrameID$ = strRet$
    
End Function
'----------------------------------------------------------------------------
' <***

' WaferID取得
Public Function fncGetWaferID(ByVal intBatNo As Integer, ByVal intCasSlot As Integer) As String
    
    Dim strRet      As String
    Dim intCasNo    As Integer
    Dim intSlotNo   As Integer
    Dim intMaxSlot  As Integer
    
    Call Err.Clear
    On Error GoTo ExitFunc

    intCasNo% = intCasSlot% \ 100
    intSlotNo% = intCasSlot% Mod 100
    
    If intCasNo < 1 Or 2 < intCasNo Then
        ' ｶｾｯﾄﾚﾝｼﾞｵｰﾊﾞｰ
        GoTo ExitFunc
    End If
    
    intMaxSlot% = g_typSystemParam.typWaferMax.intMaxWafer(intCasNo% - 1)
    If intSlotNo% < 1 Or intMaxSlot% < intSlotNo% Then
        ' ｽﾛｯﾄﾚﾝｼﾞｵｰﾊﾞｰ
        GoTo ExitFunc
    End If
    '
    If intBatNo% < 1 Or MDEF_BAT_MAX% < intBatNo% Then
        ' ﾊﾞｯﾁﾚﾝｼﾞｵｰﾊﾞｰ
        GoTo ExitFunc
    End If
    '
    strRet$ = g_typBatData(intBatNo%).typWafer(intSlotNo%).strWaferID$
    
ExitFunc:
    On Error GoTo 0
    If strRet$ = "" Then
        strRet$ = "-----------------"
    End If
    fncGetWaferID$ = strRet$
End Function
'----------------------------------------------------------------------------

' Ins. GEM300対応===>
' WaferID取得
Public Function fncGetGlassID(ByVal intBatNo As Integer, ByVal intCasSlot As Integer) As String
    
    Dim strRet      As String
    Dim intCasNo    As Integer
    Dim intSlotNo   As Integer
    Dim intMaxSlot  As Integer
    
    Call Err.Clear
    On Error GoTo ExitFunc

    intCasNo% = intCasSlot% \ 100
    intSlotNo% = intCasSlot% Mod 100
    
    If intCasNo < 1 Or 2 < intCasNo Then
        ' ｶｾｯﾄﾚﾝｼﾞｵｰﾊﾞｰ
        GoTo ExitFunc
    End If
    
    intMaxSlot% = g_typSystemParam.typWaferMax.intMaxWafer(intCasNo% - 1)
    If intSlotNo% < 1 Or intMaxSlot% < intSlotNo% Then
        ' ｽﾛｯﾄﾚﾝｼﾞｵｰﾊﾞｰ
        GoTo ExitFunc
    End If
    '
    If intBatNo% < 1 Or MDEF_BAT_MAX% < intBatNo% Then
        ' ﾊﾞｯﾁﾚﾝｼﾞｵｰﾊﾞｰ
        GoTo ExitFunc
    End If
    '
    strRet$ = g_typBatData(intBatNo%).typWafer(intSlotNo%).strGlassID$
    
ExitFunc:
    On Error GoTo 0
    If strRet$ = "" Then
        strRet$ = "-----------------"
    End If
    fncGetGlassID$ = strRet$
End Function
'----------------------------------------------------------------------------

' LotID取得
Public Function fncGetLotID(ByVal intBatNo As Integer, ByVal intCasSlot As Integer) As String
    
    Dim strRet      As String
    Dim intCasNo    As Integer
    Dim intSlotNo   As Integer
    Dim intMaxSlot  As Integer
    
    Call Err.Clear
    On Error GoTo ExitFunc

    intCasNo% = intCasSlot% \ 100
    intSlotNo% = intCasSlot% Mod 100
    
    If intCasNo < 1 Or 2 < intCasNo Then
        ' ｶｾｯﾄﾚﾝｼﾞｵｰﾊﾞｰ
        GoTo ExitFunc
    End If
    
    intMaxSlot% = g_typSystemParam.typWaferMax.intMaxWafer(intCasNo% - 1)
    If intSlotNo% < 1 Or intMaxSlot% < intSlotNo% Then
        ' ｽﾛｯﾄﾚﾝｼﾞｵｰﾊﾞｰ
        GoTo ExitFunc
    End If
    '
    If intBatNo% < 1 Or MDEF_BAT_MAX% < intBatNo% Then
        ' ﾊﾞｯﾁﾚﾝｼﾞｵｰﾊﾞｰ
        GoTo ExitFunc
    End If
    '
    strRet$ = g_typBatData(intBatNo%).strLot
    
ExitFunc:
    On Error GoTo 0
    If strRet$ = "" Then
        strRet$ = "-----------------"
    End If
    fncGetLotID$ = strRet$
End Function
'----------------------------------------------------------------------------

' Del. 2015/12/01 by Y.Tanabe ***>
'' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'' 関数名：fncSetWaferIDWord
'' 引  数：Integer : ﾊﾞｯﾁ番号
'' 　  　：Integer : ｶｾｯﾄｽﾛｯﾄ番号
'' 　  　：String  : ｳｪﾊID文字列
'' 戻り値：Long : 結果 正常時:0, 失敗時:n
'' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'Public Function fncSetWaferIDWord(ByVal intBatNo As Integer, _
'                                  ByVal intCasSlot As Integer, _
'                         Optional ByVal strWaferID As String = "") As Long
'
'    fncSetWaferIDWord& = fncSetWaferID&(intBatNo%, intCasSlot% \ 100, intCasSlot% Mod 100, strWaferID$)
'
'End Function
''----------------------------------------------------------------------------
' <***

' Rep. 2015/12/01 by Y.Tanabe ***>
'' WaferID設定
'' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'' 関数名：fncSetWaferDate
'' 機  能：Wafer処理(開始/終了)時刻をｾｯﾄする
'' 引  数：Integer : ﾊﾞｯﾁ番号
'' 　  　：Integer : ｶｾｯﾄ番号
'' 　  　：Integer : ｽﾛｯﾄ番号
'' 　  　：String  : ｳｪﾊID文字列
'' 戻り値：Long : 結果 正常時:0, 失敗時:n
'' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'Public Function fncSetWaferID(ByVal intBatNo As Integer, _
'                              ByVal intCasNo As Integer, _
'                              ByVal intSlotNo As Integer, _
'                     Optional ByVal strWaferID As String = "", _
'                     Optional ByVal strGlassID As String = "") As Long
'
'    Dim lngRet      As Long
'    Dim intMax      As Integer
'    Dim intGroupNum As Integer
'    Dim strData     As String
'    Dim strGlass    As String
'
'    Call Err.Clear
'    On Error GoTo ExitFunc
'
'    lngRet& = -1
'    '
'    If intBatNo% < 1 Or MDEF_BAT_MAX% < intBatNo% Then
'        ' ﾊﾞｯﾁﾚﾝｼﾞｵｰﾊﾞｰ
'        lngRet& = -2
'        GoTo ExitFunc
'    End If
'
'    intMax% = g_typSystemParam.typWaferMax.intPortCount%
'    If intCasNo% < 1 Or intMax% < intCasNo% Then
'        ' ｶｾｯﾄﾚﾝｼﾞｵｰﾊﾞｰ
'        lngRet& = -3
'        GoTo ExitFunc
'    End If
'
'    intMax% = g_typSystemParam.typWaferMax.intMaxWafer(intCasNo% - 1)
'    If intSlotNo% < 1 Or intMax% < intSlotNo% Then
'        ' ｽﾛｯﾄﾚﾝｼﾞｵｰﾊﾞｰ
'        lngRet& = -4
'        GoTo ExitFunc
'    End If
'    '
'    intGroupNum% = g_typSystemParam.typLoadPort(intCasNo%).intPortGroup%
'
'    If IsOnlineRemoteState() Then
'        ' On-Line Remote
'        If g_typSystemParam.typWaferMax.intWaferIdUse% <> 0 Then
'            ' WaferID受信あり
'            strData$ = strWaferID$
'        Else
'            ' 自動生成
'            strData$ = "W" & Trim$(g_typBatData(intBatNo%).strStartDate$) & Format$(intGroupNum%, "0") & Format$(intSlotNo%, "00")
'        End If
'
'    Else
'        ' 自動生成
'        strData$ = "W" & Trim$(g_typBatData(intBatNo%).strStartDate$) & Format$(intGroupNum%, "0") & Format$(intSlotNo%, "00")
'    End If
'
'    g_typBatData(intBatNo%).typWafer(intSlotNo%).strWaferID$ = strData$
'
'    lngRet& = 0
'
'ExitFunc:
'    On Error GoTo 0
'    fncSetWaferID& = lngRet&
'End Function
''----------------------------------------------------------------------------
' <***

' WaferID設定
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncSetWaferDateWord
' 引  数：Integer : ﾊﾞｯﾁ番号
' 　  　：Integer : ｶｾｯﾄｽﾛｯﾄ番号
' 　  　：Boolean : 開始時刻ﾌﾗｸﾞ True:開始時刻をｾｯﾄ, False:終了時刻をｾｯﾄ
' 戻り値：Long : 結果 正常時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncSetWaferDateWord(ByVal intBatNo As Integer, _
                                    ByVal intCasSlot As Integer, _
                                    ByVal blnStartTime As Boolean) As Long
    
    fncSetWaferDateWord& = fncSetWaferDate&(intBatNo%, intCasSlot% \ 100, intCasSlot% Mod 100, blnStartTime)
    
End Function

' WaferID設定
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncSetWaferDate
' 機  能：Wafer処理(開始/終了)時刻をｾｯﾄする
' 引  数：Integer : ﾊﾞｯﾁ番号
' 　  　：Integer : ｶｾｯﾄ番号
' 　  　：Integer : ｽﾛｯﾄ番号
' 　  　：Boolean : 開始時刻ﾌﾗｸﾞ True:開始時刻をｾｯﾄ, False:終了時刻をｾｯﾄ
' 戻り値：Long : 結果 正常時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncSetWaferDate(ByVal intBatNo As Integer, _
                                ByVal intCasNo As Integer, _
                                ByVal intSlotNo As Integer, _
                                ByVal blnStartTime As Boolean) As Long
    
    Dim lngRet      As Long
    Dim intMax      As Integer
    Dim strData     As String
    
    Call Err.Clear
    On Error GoTo ExitFunc

    lngRet& = -1
    '
    If intBatNo% < 1 Or MDEF_BAT_MAX% < intBatNo% Then
        ' ﾊﾞｯﾁﾚﾝｼﾞｵｰﾊﾞｰ
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    If intCasNo% < 1 Or intMax% < intCasNo% Then
        ' ｶｾｯﾄﾚﾝｼﾞｵｰﾊﾞｰ
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    intMax% = g_typSystemParam.typWaferMax.intMaxWafer(intCasNo% - 1)
    If intSlotNo% < 1 Or intMax% < intSlotNo% Then
        ' ｽﾛｯﾄﾚﾝｼﾞｵｰﾊﾞｰ
        lngRet& = -4
        GoTo ExitFunc
    End If
    '
    strData$ = Format(Now(), "yyyymmddhhnnss")
    
    If blnStartTime Then
        ' ｳｪﾊ処理開始時刻をｾｯﾄ
        g_typBatData(intBatNo%).typWafer(intSlotNo%).strStartDate$ = strData$
        g_typBatData(intBatNo%).typWafer(intSlotNo%).intLoadPortID% = intCasNo%
        g_typBatData(intBatNo%).typWafer(intSlotNo%).intLoadSlotNum% = intSlotNo%
    
    Else
        ' ｳｪﾊ処理終了時刻をｾｯﾄ
        g_typBatData(intBatNo%).typWafer(intSlotNo%).strEndDate$ = strData$
        g_typBatData(intBatNo%).typWafer(intSlotNo%).intUnloadPortID% = intCasNo%
        g_typBatData(intBatNo%).typWafer(intSlotNo%).intUnloadSlotNum% = intSlotNo%
    End If
    
    lngRet& = 0
    
ExitFunc:
    On Error GoTo 0
    fncSetWaferDate& = lngRet&
End Function
'----------------------------------------------------------------------------

' Qrｺｰﾄﾞ取得
Public Function fncGetQrCode(ByVal intBatNo As Integer, ByVal intCasSlot As Integer) As String

    Dim strRet  As String

    If (0 < intBatNo%) And (intBatNo% <= MDEF_BAT_MAX%) Then
        If 0 < intCasSlot% And intCasSlot% <= 25 Then
            strRet$ = Trim$(g_typBatData(intBatNo%).typWafer(intCasSlot%).strQRCode$)
        End If
    Else
        strRet$ = ""
    End If

    fncGetQrCode$ = strRet$

End Function
'----------------------------------------------------------------------------

' カセットステータスデータの表示
Private Sub subDispCasState()

    Dim intLp1                              As Integer
    Dim intLp2                              As Integer
    Dim intCount                            As Integer
    Dim intMax                              As Integer
    Dim intWaferMax                         As Integer
    Dim intRows                             As Integer
    Dim intPortCount                        As Integer
    Dim intPortNum                          As Integer
    Dim intStatus                           As Integer
    Dim intColIndex                         As Integer
    Dim intPortKind                         As Integer
    Dim intInsStatus                        As Integer
    Dim lngBackColor                        As Long
    Dim lngRowPos                           As Long
    Dim lngColPos                           As Long
    Dim lngPosKind                          As Long
    Dim lngNum                              As Long
    Dim strStatus                           As String
    Dim strInsPosName                       As String
    
    intColIndex% = 0
    intMax% = g_typSystemParam.typWaferMax.intPortCount
    For intLp1% = 1 To intMax%
    
        intWaferMax% = g_typSystemParam.typWaferMax.intMaxWafer%(intLp1% - 1)
        intPortKind% = g_typSystemParam.typLoadPort(intLp1%).intPortKind%
                
        For intLp2% = 1 To intWaferMax%
        
            ' スロットステータス名称取得
            intStatus% = GetSlotProcStatus(intLp1%, intLp2%)
            strStatus$ = "----"
            If intStatus% > 0 Then
                strStatus$ = GetSlotStatusName(intLp1%, intLp2%)
            End If
            ' Ins. 2015/10/13 by Y.Tanabe ***>
            strInsPosName$ = GetSlotInspectPosName(intLp1%, intLp2%)
            strStatus$ = strStatus$ & " " & strInsPosName$
            ' <***
            lngBackColor& = GetSlotStatusBackColor(intLp1%, intLp2%)
            lngRowPos& = (frmMonitorMain.VSFlexGrid2.Rows& - 2) - intLp2%
            frmMonitorMain.VSFlexGrid2.Cell(flexcpText&, lngRowPos&, intLp1%) = strStatus$
            frmMonitorMain.VSFlexGrid2.Cell(flexcpBackColor&, lngRowPos&, intLp1%) = lngBackColor&
        Next intLp2%
        
        ' 基板枚数を表示する
        intCount% = GetCarrierWorkCount(intLp1%)
        
        lngRowPos& = frmMonitorMain.VSFlexGrid2.Rows& - 1
        frmMonitorMain.VSFlexGrid2.Cell(flexcpText&, lngRowPos&, intLp1%) = Format(intCount%, "00")
    
    Next intLp1%

End Sub
'----------------------------------------------------------------------------

' メイン画面LOT-ID表示
Private Sub subMainFormLotID()

    Dim lngPC_Addr          As Long
    Dim intBatNo            As Integer
    Dim strLotID            As String

'ins. 2012/12/15 H.Imano ｵﾝﾗｲﾝﾘﾓｰﾄ中はﾓﾆﾀ画面のﾛｯﾄID表示更新しない(ﾎｽﾄからのﾛｯﾄID表示のため) --->
    If fncGetOnLineStat(True) = True Then
        Exit Sub
    End If
'<--- ins. 2012/12/15 H.Imano ｵﾝﾗｲﾝﾘﾓｰﾄ中はﾓﾆﾀ画面のﾛｯﾄID表示更新しない(ﾎｽﾄからのﾛｯﾄID表示のため)

    lngPC_Addr& = 1040&
    ' カセット1 連番
    intBatNo% = fncGetMelsecData_WordBCD(lngPC_Addr& + 0)
    If (0 < intBatNo%) And (intBatNo% <= MDEF_BAT_MAX%) Then
        strLotID$ = g_typBatData(intBatNo%).strLot$
    Else
        strLotID$ = ""
    End If
    Call subDispMainFormLotID(1, strLotID$)
    
    ' カセット2 連番
    intBatNo% = fncGetMelsecData_WordBCD(lngPC_Addr& + 1)
    If (0 < intBatNo%) And (intBatNo% <= MDEF_BAT_MAX%) Then
        strLotID$ = g_typBatData(intBatNo%).strLot$
    Else
        strLotID$ = ""
    End If
    Call subDispMainFormLotID(2, strLotID$)

End Sub
'----------------------------------------------------------------------------

'ins. 2012/12/15 H.Imano ﾒｲﾝ画面ﾛｯﾄID表示追加 --->
' メイン画面LOT-ID表示
Private Sub subDispMainFormLotID(ByVal intCasNum As Integer, ByVal strLotID As String)

    If intCasNum% >= 1 And intCasNum% <= 2 Then
        frmMonitorMain.lblPeelST2(intCasNum% - 1).Caption = Left$(strLotID$, 12) & vbCrLf & Mid$(strLotID$, 13)
    End If

End Sub
'----------------------------------------------------------------------------
'<--- ins. 2012/12/15 H.Imano ﾒｲﾝ画面ﾛｯﾄID表示追加

' メッセージテキスト表示
Public Sub subMsgTextDisp()

    Dim intLp1              As Integer
    Dim intLp2              As Integer
    Dim strText             As String
    Dim lngPlcAddr          As Long
    Dim intWord             As Integer

    ' 画面メッセージ
    For intLp1% = 1 To m_typMsgTextIndex.intFileMaxCount%
        If intLp1% > (frmMonitorMain.lblMsgText.UBound + 1) Then
            Exit For
        End If
        strText$ = ""
        lngPlcAddr& = m_typMsgTextIndex.intAddress%(intLp1%)
        If lngPlcAddr& <> 0 Then
            intWord% = fncGetMelsecData_WordBCD(lngPlcAddr&)
            If intWord% <> 0 Then
                For intLp2% = LBound(m_typMsgText, 2) To UBound(m_typMsgText, 2)
                    If (m_typMsgText(intLp1%, intLp2%).intTextNo% = 0) Then
                        Exit For
                    End If
                    If (m_typMsgText(intLp1%, intLp2%).intTextNo% = intWord%) Then
                        strText$ = m_typMsgText(intLp1%, intLp2%).strText$
                        Exit For
                    End If
                Next intLp2%
                If strText$ = "" Then
                    strText$ = "Unknown No: " & Right$(String$(4, "0") & CStr(intWord%), 4)
                End If
            End If
            frmMonitorMain.lblMsgText(intLp1% - 1).Caption = strText$
        End If
    Next intLp1%
End Sub
'----------------------------------------------------------------------------

' メイン画面レーザ情報表示
Private Sub subMainFormLeazer()

    Dim lngPlcAddr          As Long
    Dim intBatNo            As Integer
    Dim intWord             As Integer
    Dim intPrgMax           As Integer
    Dim intPrgVal           As Integer
    
    'ﾚｰｻﾞのﾌﾟﾛｸﾞﾚｽﾊﾞｰ表示処理
    lngPlcAddr& = 1754&
    intPrgMax% = fncGetMelsecData_Word(lngPlcAddr&)
    If intPrgMax% <= 0 Then
        intPrgMax% = 1800
    End If
    frmMonitorMain.ProgressBar1.Max = intPrgMax%
    
    lngPlcAddr& = 1753&
    intPrgVal% = fncGetMelsecData_Word(lngPlcAddr&)
    If 0 > intPrgVal% Or intPrgVal% > intPrgMax% Then
        intPrgVal% = intPrgMax%
    End If
    frmMonitorMain.ProgressBar1.Value = intPrgVal%

End Sub
'----------------------------------------------------------------------------

' メイン画面現在値データ情報表示
Private Sub subMainFormRealData()

    Dim lngWork             As Long
    Dim lngPlcAddr          As Long
    Dim intIp               As Integer
    Dim strString           As String
    
    With frmMonitorMain
        ' Rep. 2015/11/18 by Y.Tanabe ***> Wafer Tape Frameの6個に変更
        'lngPlcAddr& = 1768&
        
        '<--- del. 2018/11/27 J.Hsieh
        '        lngPlcAddr& = 1757&
        ' <***
        '        For intIp = .lblPres.LBound To .lblPres.UBound
        '            lngWork& = fncGetMelsecData_Word(lngPlcAddr&)
        '            If lngWork& < 0 Then
        '                strString$ = "-" & CStr(Abs(lngWork \ 10)) & "." & CStr(Abs(lngWork Mod 10))
        '            Else
        '                strString$ = CStr(Abs(lngWork \ 10)) & "." & CStr(Abs(lngWork Mod 10))
        '            End If
        ' Rep. 2015/11/18 by Y.Tanabe ***>
        '.lblPres(intIp%).Caption = strString$ & " [kPa]"
        '            .lblPres(intIp%).Caption = strString$
        ' <***
        '            lngPlcAddr& = lngPlcAddr + 1
        '        Next intIp
        ' --->

        '<--- ins. 2018/11/27 J.Hsieh
        lngPlcAddr& = 1757&

        For intIp = .lblPres.LBound To 5
            lngWork& = fncGetMelsecData_Word(lngPlcAddr&)

            If lngWork& < 0 Then
                strString$ = "-" & CStr(Abs(lngWork \ 10)) & "." & CStr(Abs(lngWork Mod 10))
            Else
                strString$ = CStr(Abs(lngWork \ 10)) & "." & CStr(Abs(lngWork Mod 10))
            End If

            .lblPres(intIp%).Caption = strString$
            lngPlcAddr& = lngPlcAddr + 1
            '-------------------------billy 1215----------------------------
            
            Select Case intIp
            
                Case 1

                    If g_lblPres1_min < CDbl(strString$) Then
                        g_lblPres1_min = strString$
                    End If

                    If g_lblPres1_max > CDbl(strString$) Then
                        g_lblPres1_max = strString$
                    End If

                Case 2

                    If g_lblPres2_min < CDbl(strString$) Then
                        g_lblPres2_min = strString$
                    End If

                    If g_lblPres2_max > CDbl(strString$) Then
                        g_lblPres2_max = strString$
                    End If

                Case 3

                    If g_lblPres3_min < CDbl(strString$) Then
                        g_lblPres3_min = strString$
                    End If

                    If g_lblPres3_max > CDbl(strString$) Then
                        g_lblPres3_max = strString$
                    End If

                Case 4

                    If g_lblPres4_min < CDbl(strString$) Then
                        g_lblPres4_min = strString$
                    End If

                    If g_lblPres4_max > CDbl(strString$) Then
                        g_lblPres4_max = strString$
                    End If

                Case 5

                    If g_lblPres5_min < CDbl(strString$) Then
                        g_lblPres5_min = strString$
                    End If

                    If g_lblPres5_max > CDbl(strString$) Then
                        g_lblPres5_max = strString$
                    End If

                Case 6

                    If g_lblPres6_min < CDbl(strString$) Then
                        g_lblPres6_min = strString$
                    End If

                    If g_lblPres6_max > CDbl(strString$) Then
                        g_lblPres6_max = strString$
                    End If

            End Select
            
            '-------------------------billy 1215----------------------------
        Next intIp
        
        '-------------------------billy 0215----------------------------
        lngPlcAddr& = 1734&
        lngWork& = fncGetMelsecData_DWord(lngPlcAddr&)
        frmMonitorMain.lbl4.Caption = CStr(lngWork&)
        '-------------------------billy 0215----------------------------
        
        lngPlcAddr& = 1730&

        For intIp = 6 To .lblPres.UBound
            lngWork& = fncGetMelsecData_Word(lngPlcAddr&)

            If lngWork& < 0 Then
                strString$ = "-" & CStr(Abs(lngWork \ 10)) & "." & CStr(Abs(lngWork Mod 10))
            Else
                strString$ = CStr(Abs(lngWork \ 10)) & "." & CStr(Abs(lngWork Mod 10))
            End If

            .lblPres(intIp%).Caption = strString$
            lngPlcAddr& = lngPlcAddr + 1
        Next intIp

        ' --->

        '<--- ins. 2018/11/27 J.Hsieh
        lngPlcAddr& = 1770&
        lngWork& = fncGetMelsecData_Word(lngPlcAddr&)

        If lngWork& < 0 Then
            strString$ = "-" & CStr(Abs(lngWork \ 10)) & "." & CStr(Abs(lngWork Mod 10))
        Else
            strString$ = CStr(Abs(lngWork \ 10)) & "." & CStr(Abs(lngWork Mod 10))
        End If

        .lblPeelCount2.Caption = strString$
        g_clsStatusCtrl.SetSVID_PeelLength = strString
        ' --->
        
        ' Ins. 2015/11/18 by Y.Tanabe ***>
        lngPlcAddr& = 1540&
        lngWork& = fncGetMelsecData_Word(lngPlcAddr&)

        If .Tag <> CStr(lngWork&) Then
            g_clsStatusCtrl.SetSVID_PeelCount = lngWork&
            .lblPeelCount.Caption = CStr(lngWork&)
        End If

'''        ' <*** 20210\1202 allen mark
'''        '  20210720 allen add ***>
'''        Dim Lp1 As Integer
'''            Dim intBit As Integer
'''     intBit% = &H1
'''     lngPlcAddr& = 30000
'''
''''            lngWork& = fncPLC_DynamicRead("PJ_Abort", lngPlcAddr&, 1, 9)
'''lngWork& = fncGetMelsecData_Word(lngPlcAddr&, 10)
'''            If (lngWork& And intBit%) <> 0 Then
'''
'''                For Lp1% = 1 To 75
'''                    Call Set_RPJobAbort(Lp1%)
'''                Next Lp1%
'''
'''            End If
'''
'''
'''
'''        ' <***
        
    End With
    
End Sub
'----------------------------------------------------------------------------

Public Function fncLaserEthernetOpen() As Boolean
    Dim blnRet          As Boolean
    Dim strPort         As String
    Dim strLogDir       As String
    
    Set m_clsLaserEthernet = New LaserEthernetClass

    strPort$ = "Port01"
    With g_typSystemParam.typLaserPort
        If .blnCommLog = True Then
            strLogDir$ = g_typSystemParam.typLOG.strLeazrCommLogDir$
        Else
            strLogDir$ = ""
        End If
        blnRet = m_clsLaserEthernet.fncLaserInitialize(strPort$, 1, .lngSocketPort&, .strIpAddress$, strLogDir$)
    End With
    fncLaserEthernetOpen = blnRet
End Function
'----------------------------------------------------------------------------

Public Function fncLaserEthernetClose() As Boolean
    Dim blnRet          As Boolean

    blnRet = True
    ' <<<<< Communication port off >>>>>
    ' Laser Ethernet communication use.
    If TypeName(m_clsLaserEthernet) <> "Nothing" Then
        ' Portを開放
        Call m_clsLaserEthernet.subLaserTerminate
        ' Classを開放
        Set m_clsLaserEthernet = Nothing
    End If
    fncLaserEthernetClose = blnRet
End Function
'----------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncLaserEthernetDataRead
' 機  能：ﾚｰｻﾞｰPCから特定のﾃﾞｰﾀを取得する
' 引  数：StringListClass : ﾃﾞｰﾀ格納ﾘｽﾄ
' 戻り値：Boolean : 実行成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncLaserEthernetDataRead(ByRef pResult As StringListClass) As Boolean

    Dim lngLp   As Long                 ' 汎用ｶｳﾝﾀ
    Dim blnRet  As Boolean              ' この関数の戻り値
    Dim blnAns  As Boolean              ' 汎用戻り値
    Dim strCmd  As String               ' 送信ｺﾏﾝﾄﾞ
    Dim strRsp  As String               ' 受信ﾚｽﾎﾟﾝｽ
    Dim strSVID As String               ' ｺﾏﾝﾄﾞﾀｲﾌﾟ
    Dim strVal  As String               ' ﾚｽﾎﾟﾝｽ値
    Dim strID   As String               ' ﾄｰｸﾝ分解用
    Dim pLine   As New StringListClass  ' ﾚｽﾎﾟﾝｽ分解ﾘｽﾄ

    ' 電流、速度、時間、ﾌｧｲﾙ がこれで正しいｺﾏﾝﾄﾞなのか要確認 (違えばここで治して)
    Const MDEF_LZCMD_CURRENT    As String = "CURRENT"  ' POWER?
    Const MDEF_LZCMD_SPEED      As String = "SPEED"
    Const MDEF_LZCMD_TIME       As String = "EXECTIME"
    Const MDEF_LZCMD_FREQUENCY       As String = "FREQUENCY"

    blnRet = False
    
    If (pResult Is Nothing) Then
        blnRet = False
        Call GS_LogEvt("MonitorMainModule.fncLaserEthernetDataRead: laser communication result storage list can not be referred", True)
        GoTo ExitFunc
    End If
    
    ' 受信ﾃﾞｰﾀの初期化
    Call m_clsLaserEthernet.subLaserRecvClear

    ' ｺﾏﾝﾄﾞ文字列作成
    Call pLine.Clear
    pLine.Delimiter = ";"
    Call pLine.Add(MDEF_LZCMD_CURRENT)
    Call pLine.Add(MDEF_LZCMD_SPEED)
    Call pLine.Add(MDEF_LZCMD_TIME)
    Call pLine.Add(MDEF_LZCMD_FREQUENCY)
    strSVID = pLine.CommaText
    strCmd = m_clsLaserEthernet.fncStatusCommandMake(strSVID, True) ' STATUSLIST;
    
    ' 送受信
    blnAns = m_clsLaserEthernet.fncLaserSendRecv2(strCmd, strRsp)
'    Call WriteTxt2(Format(Now(), "yyyy-mm-dd-hh:nn:ss  ") & "Laser5=" & blnAns & "    " & strCmd$ & "    " & strRsp)
    
    If Not blnAns Then
        blnRet = False
        Call GS_LogEvt("MonitorMainModule.fncLaserEthernetDataRead: laser communication disable command [" & strCmd & "]", True)
        GoTo ExitFunc
    End If
    
    ' ﾚｽﾎﾟﾝｽ分解 (ﾚｽﾎﾟﾝｽは 'STATUSLIST;SVID1;Value1;SVID2;Value2...' という格好で ";" 区切りの文字列と思われる)
    Call pLine.Clear
    pLine.Delimiter = ";"
    pLine.CommaText = strRsp
    If pLine.Count < 8 Then
        ' 最低必要なﾌｨｰﾙﾄﾞ数を満たしていない
        blnRet = False
        Call GS_LogEvt("MonitorMainModule.fncLaserEthernetDataRead: laser communication impossible response [" & strRsp & "]", True)
        GoTo ExitFunc
    Else
        Call GS_LogEvt("MonitorMainModule.fncLaserEthernetDataRead: laser communication completion response [" & strRsp & "]")
    End If
    
    Call pLine.SetTrim
    
    ' 以下、ﾃﾞｰﾀの取得を行うが、ﾃﾞｰﾀの順序がｺﾏﾝﾄﾞの順序とは限らないので全てｺﾏﾝﾄﾞ文字との一致比較を行って取得している
    ' (毎回1から開始しているのは無駄なﾙｰﾌﾟではないので一巡で処理するような強引な修正は禁止します)
    
    
    ' 結果格納ﾘｽﾄの初期化
    Call pResult.Clear
    
    ' 電流値 取得
    lngLp = 1
    Do While (lngLp < (pLine.Count - 1))
        strID = UCase(pLine.Strings(lngLp))
        strVal = pLine.Strings(lngLp + 1)
        If strID = MDEF_LZCMD_CURRENT Then
            ' レーザーマーカーから"."ではなく","で送られてくるので編集を追加
            strVal = Replace(strVal, ",", ".")
            Call pResult.Add(strVal)
            Exit Do
        End If
        lngLp = lngLp + 2
    Loop
    
    ' 速度値 取得
    lngLp = 1
    Do While (lngLp < (pLine.Count - 1))
        strID = UCase(pLine.Strings(lngLp))
        strVal = pLine.Strings(lngLp + 1)
        If strID = MDEF_LZCMD_SPEED Then
            Call pResult.Add(strVal)
            Exit Do
        End If
        lngLp = lngLp + 2
    Loop
    
    ' 照射時間値 取得
    lngLp = 1
    Do While (lngLp < (pLine.Count - 1))
        strID = UCase(pLine.Strings(lngLp))
        strVal = pLine.Strings(lngLp + 1)
        If strID = MDEF_LZCMD_TIME Then
            
            ' 行末の改行を除去
            If 0 < InStr(strVal, vbCrLf) Then
                strVal = Left(strVal, InStr(strVal, vbCrLf) - 1)
            End If

            ' Rep. 2015/11/19 by Y.Tanabe ***>
            If g_typSystemParam.typLaserPort.blnDecimalCharComma Then
            ' <***
                ' レーザーマーカーから"."ではなく","で送られてくるので編集を追加
                strVal = Replace(strVal, ",", ".")
            ' Ins. 2015/11/19 by Y.Tanabe ***>
            End If
            ' <***
            Call pResult.Add(strVal)
            Exit Do
        End If
        lngLp = lngLp + 2
    Loop
    
    ' 周波数 取得
    lngLp = 1
    Do While (lngLp < (pLine.Count - 1))
        strID = UCase(pLine.Strings(lngLp))
        strVal = pLine.Strings(lngLp + 1)
        If strID = MDEF_LZCMD_FREQUENCY Then
            ' 行末の改行を除去
            If 0 < InStr(strVal, vbCrLf) Then
                strVal = Left(strVal, InStr(strVal, vbCrLf) - 1)
            End If
            Call pResult.Add(strVal)
            Exit Do
        End If
        lngLp = lngLp + 2
    Loop
    
    ' 結果確認
    If pResult.Count < 4 Then
        ' fix_op 結果ﾃﾞｰﾀﾌｨｰﾙﾄﾞが不足の場合でも成功と見なすには以下を有効に
        If False Then
            Call GS_LogEvt("MonitorMainModule.fncLaserEthernetDataRead: correct laser communication response decomposition defect value")
            lngLp = pResult.Count
            Do While (lngLp < 4)
                Call pResult.Add("")
                lngLp = lngLp + 1
            Loop
        Else
            Call GS_LogEvt("MonitorMainModule.fncLaserEthernetDataRead: laser communication unavailable Response decomposition failure [" & strRsp & "]", True)
            blnRet = False
            GoTo ExitFunc
        End If
    End If
    
    blnRet = True
    
ExitFunc:
    fncLaserEthernetDataRead = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncLaserEthernetDataRead
' 機  能：ﾚｰｻﾞｰPCから特定のﾃﾞｰﾀを取得する
' 引  数：StringListClass : ﾃﾞｰﾀ格納ﾘｽﾄ
' 戻り値：Boolean : 実行成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncLaserPowerEthernetDataRead(ByRef pResult As StringListClass) As Boolean

    Dim lngLp   As Long                 ' 汎用ｶｳﾝﾀ
    Dim blnRet  As Boolean              ' この関数の戻り値
    Dim blnAns  As Boolean              ' 汎用戻り値
    Dim strCmd  As String               ' 送信ｺﾏﾝﾄﾞ
    Dim strRsp  As String               ' 受信ﾚｽﾎﾟﾝｽ
    Dim strSVID As String               ' ｺﾏﾝﾄﾞﾀｲﾌﾟ
    Dim strVal  As String               ' ﾚｽﾎﾟﾝｽ値
    Dim strID   As String               ' ﾄｰｸﾝ分解用
    Dim pLine   As New StringListClass  ' ﾚｽﾎﾟﾝｽ分解ﾘｽﾄ

    ' 電流、速度、時間、ﾌｧｲﾙ がこれで正しいｺﾏﾝﾄﾞなのか要確認 (違えばここで治して)
    Const MDEF_LZCMD_POWER      As String = "POWER"

    blnRet = False
    
    If (pResult Is Nothing) Then
        blnRet = False
        Call GS_LogEvt("MonitorMainModule.fncLaserPowerEthernetDataRead: laser communication result storage list can not be referred", True)
        GoTo ExitFunc
    End If
    
    ' 受信ﾃﾞｰﾀの初期化
    Call m_clsLaserEthernet.subLaserRecvClear

    ' ｺﾏﾝﾄﾞ文字列作成
    Call pLine.Clear
    pLine.Delimiter = ";"
    Call pLine.Add(MDEF_LZCMD_POWER)
    strSVID = pLine.CommaText
    strCmd = m_clsLaserEthernet.fncStatusCommandMake(strSVID, True) ' STATUSLIST;
'    Call WriteTxt2(Format(Now(), "yyyy-mm-dd-hh:nn:ss  ") & "Laser7=" & strSVID & "    " & strCmd$)
    
    ' 送受信
    blnAns = m_clsLaserEthernet.fncLaserSendRecv2(strCmd, strRsp)
    If Not blnAns Then
        blnRet = False
        Call GS_LogEvt("MonitorMainModule.fncLaserPowerEthernetDataRead: laser Communication Disable Command [" & strCmd & "]", True)
        GoTo ExitFunc
    End If
    
    ' ﾚｽﾎﾟﾝｽ分解 (ﾚｽﾎﾟﾝｽは 'STATUSLIST;SVID1;Value1;SVID2;Value2...' という格好で ";" 区切りの文字列と思われる)
    Call pLine.Clear
    pLine.Delimiter = ";"
    pLine.CommaText = strRsp
    If pLine.Count < 3 Then
        ' 最低必要なﾌｨｰﾙﾄﾞ数を満たしていない
        blnRet = False
        Call GS_LogEvt("MonitorMainModule.fncLaserPowerEthernetDataRead: laser communication impossible response [" & strRsp & "]", True)
        GoTo ExitFunc
    Else
        Call GS_LogEvt("MonitorMainModule.fncLaserPowerEthernetDataRead: laser communication completion response [" & strRsp & "]")
    End If
    
    Call pLine.SetTrim
    
    ' 以下、ﾃﾞｰﾀの取得を行うが、ﾃﾞｰﾀの順序がｺﾏﾝﾄﾞの順序とは限らないので全てｺﾏﾝﾄﾞ文字との一致比較を行って取得している
    ' (毎回1から開始しているのは無駄なﾙｰﾌﾟではないので一巡で処理するような強引な修正は禁止します)
    
    
    ' 結果格納ﾘｽﾄの初期化
    Call pResult.Clear
    
    ' パワー取得
    lngLp = 1
    Do While (lngLp < (pLine.Count - 1))
        strID = UCase(pLine.Strings(lngLp))
        strVal = pLine.Strings(lngLp + 1)
        If strID = MDEF_LZCMD_POWER Then
            ' レーザーマーカーから"."ではなく","で送られてくるので編集を追加
            strVal = Replace(strVal, ",", ".")
            Call pResult.Add(strVal)
            Exit Do
        End If
        lngLp = lngLp + 2
    Loop
    
    ' 結果確認
    If pResult.Count < 1 Then
        ' fix_op 結果ﾃﾞｰﾀﾌｨｰﾙﾄﾞが不足の場合でも成功と見なすには以下を有効に
        If False Then
            Call GS_LogEvt("MonitorMainModule.fncLaserPowerEthernetDataRead: correct laser communication response decomposition defect value")
            lngLp = pResult.Count
            Do While (lngLp < 4)
                Call pResult.Add("")
                lngLp = lngLp + 1
            Loop
        Else
            Call GS_LogEvt("MonitorMainModule.fncLaserPowerEthernetDataRead: laser communication unavailable response decomposition failure [" & strRsp & "]", True)
            blnRet = False
            GoTo ExitFunc
        End If
    End If
    
    blnRet = True
    
ExitFunc:
    fncLaserPowerEthernetDataRead = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncLaserEthernetFileNameRead
' 機  能：ﾚｰｻﾞｰPCから特定のﾃﾞｰﾀを取得する
' 引  数：StringListClass : ﾃﾞｰﾀ格納ﾘｽﾄ
' 戻り値：Boolean : 実行成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncLaserEthernetFileNameRead(ByRef strFileName As String) As Boolean

    Dim lngLp   As Long                 ' 汎用ｶｳﾝﾀ
    Dim blnRet  As Boolean              ' この関数の戻り値
    Dim blnAns  As Boolean              ' 汎用戻り値
    Dim strCmd  As String               ' 送信ｺﾏﾝﾄﾞ
    Dim strRsp  As String               ' 受信ﾚｽﾎﾟﾝｽ
    Dim strSVID As String               ' ｺﾏﾝﾄﾞﾀｲﾌﾟ
    Dim strVal  As String               ' ﾚｽﾎﾟﾝｽ値
    Dim strID   As String               ' ﾄｰｸﾝ分解用
    Dim pLine   As New StringListClass  ' ﾚｽﾎﾟﾝｽ分解ﾘｽﾄ

    ' debug_op 電流、速度、時間、ﾌｧｲﾙ がこれで正しいｺﾏﾝﾄﾞなのか要確認 (違えばここで治して)
    Const MDEF_LZCMD_FILE       As String = "FILENAME"

    blnRet = False
    
    ' 受信ﾃﾞｰﾀの初期化
    Call m_clsLaserEthernet.subLaserRecvClear

    ' ｺﾏﾝﾄﾞ文字列作成
    Call pLine.Clear
    pLine.Delimiter = ";"
    Call pLine.Add(MDEF_LZCMD_FILE)
    strSVID = pLine.CommaText
    strCmd = m_clsLaserEthernet.fncStatusCommandMake(strSVID)
'    Call WriteTxt2(Format(Now(), "yyyy-mm-dd-hh:nn:ss  ") & "Laser6=" & strSVID & "    " & strCmd$)
    
    ' 送受信
    blnAns = m_clsLaserEthernet.fncLaserSendRecv2(strCmd, strRsp)
    If Not blnAns Then
        blnRet = False
        Call GS_LogEvt("MonitorMainModule.fncLaserEthernetFileNameRead: laser communication disable command [" & strCmd & "]", True)
        GoTo ExitFunc
    End If
    
    ' ﾚｽﾎﾟﾝｽ分解 (ﾚｽﾎﾟﾝｽは 'STATUSLIST;SVID1;Value1;SVID2;Value2...' という格好で ";" 区切りの文字列と思われる)
    Call pLine.Clear
    pLine.Delimiter = ";"
    pLine.CommaText = strRsp
    If pLine.Count < 2 Then
        ' 最低必要なﾌｨｰﾙﾄﾞ数を満たしていない
        blnRet = False
        Call GS_LogEvt("MonitorMainModule.fncLaserEthernetFileNameRead: laser communication impossible response [" & strRsp & "]", True)
        GoTo ExitFunc
    Else
        Call GS_LogEvt("MonitorMainModule.fncLaserEthernetFileNameRead: laser communication completion response [" & strRsp & "]")
    End If
    
    Call pLine.SetTrim
    
    ' 以下、ﾃﾞｰﾀの取得を行うが、ﾃﾞｰﾀの順序がｺﾏﾝﾄﾞの順序とは限らないので全てｺﾏﾝﾄﾞ文字との一致比較を行って取得している
    ' (毎回1から開始しているのは無駄なﾙｰﾌﾟではないので一巡で処理するような強引な修正は禁止します)
    
    
    ' 結果格納ﾘｽﾄの初期化
    strFileName$ = ""
    
    ' ﾌｧｲﾙ値 取得
    lngLp = 0
    Do While (lngLp < (pLine.Count - 1))
        strID = UCase(pLine.Strings(lngLp))
        strVal = pLine.Strings(lngLp + 1)
        If strID = MDEF_LZCMD_FILE Then
            strFileName$ = strVal$
            Exit Do
        End If
        lngLp = lngLp + 2
    Loop
    
    ' 結果確認
    If strFileName$ = "" Then
        ' fix_op 結果ﾃﾞｰﾀﾌｨｰﾙﾄﾞが不足の場合でも成功と見なすには以下を有効に
        If False Then
            Call GS_LogEvt("MonitorMainModule.fncLaserEthernetFileNameRead: correct laser communication response decomposition defect value")
        Else
            Call GS_LogEvt("MonitorMainModule.fncLaserEthernetFileNameRead: laser communication unavailable Response decomposition failure [" & strRsp & "]", True)
            blnRet = False
            GoTo ExitFunc
        End If
    End If
    
    blnRet = True
    
ExitFunc:
    fncLaserEthernetFileNameRead = blnRet
End Function

Public Function fncLaserEthernetDataSend(ByVal intBatNo As Integer, _
                                         ByVal intSlotNo As Integer) As Boolean
    Dim blnRet          As Boolean
    Dim strCmd          As String
    Dim strLaserFile    As String
    Dim strCurrent      As String
    Dim strSpeed        As String
    Dim strFrequency    As String
    Dim intRcpNo        As Integer

    Call m_clsLaserEthernet.subLaserRecvClear

    ' 自動??
    If intBatNo% <> 0 Then
        intRcpNo = g_typBatData(intBatNo).typWafer(intSlotNo).intRecipeNo

        If intRcpNo < 1 Then
            fncLaserEthernetDataSend = False
            Exit Function
        End If

        strLaserFile = Trim$(g_typRecipeData(intRcpNo).strRecipeData(3, 9))
        ' Lot Command生成
        strCmd$ = m_clsLaserEthernet.fncLotCommandMake(strLaserFile$)           '''' laser command (LOT)
        
        ' Laser Ethernet通信 ?受信
        blnRet = m_clsLaserEthernet.fncLaserSendRecv(strCmd$)
        '        Call WriteTxt2(Format(Now(), "yyyy-mm-dd-hh:nn:ss  ") & "Laser4=" & CStr(blnRet) & "    " & strCmd$)
    
        ' allen 20210811 #2
        If g_typBatData(intBatNo).typWafer(intSlotNo).SetTPJ_USE_Laser_Current Then
            strCurrent = g_typBatData(intBatNo).typWafer(intSlotNo).SetTPJ_UES_Laser_Current_Value
            Debug.Print Now
            Debug.Print intBatNo
            Debug.Print intSlotNo
        Else
            strCurrent = Trim$(g_typRecipeData(intRcpNo).strRecipeData(3, 6))
        End If

        ' SETQPSET Command生成
        If blnRet Then
        '            strCurrent = Trim$(g_typRecipeData(intRcpNo).strRecipeData(3, 6)) ' allen 20210811 allen mark
        ' Rep. 2015/11/19 by Y.Tanabe ***>
        'strCurrent = Replace(strCurrent, ".", ",")
        ' 小?点を"."ではなく","に変換して?信する
        If g_typSystemParam.typLaserPort.blnDecimalCharComma Then
            strCurrent = Replace(strCurrent, ".", ",")
        End If

        ' <***
            
        '''
        '''
        '''
        strSpeed = Trim$(g_typRecipeData(intRcpNo).strRecipeData(3, 7))
        strFrequency = Trim$(g_typRecipeData(intRcpNo).strRecipeData(3, 8))
        strCmd$ = m_clsLaserEthernet.fncSETQPSETCommandMake(strCurrent$, strSpeed$, strFrequency$)  ' 20200206 allen recover
            
        '''''''
        ''' martin
        '''
        strLaserFile$ = Trim$(g_typRecipeData(intRcpNo%).strRecipeData(3, 9))
        '            strCmd$ = m_clsLaserEthernet.fncLot2CommandMake(strLaserFile$) ' 20200206 allen mark
            
        '''
        '''
        '''
            
        blnRet = m_clsLaserEthernet.fncLaserSendRecv(strCmd$)
        '            Call WriteTxt2(Format(Now(), "yyyy-mm-dd-hh:nn:ss  ") & "Laser3=" & CStr(blnRet) & "    " & strCmd$)
            
        ' Ins. 2015/10/01 by Y.Tanabe ***>
        mblnLaserWarningFlag = (strFrequency$ <> "0")
        ' <***
    End If
    
    ' 手動1サイク?
Else
    intRcpNo% = fncGetManuRcpNo()

    If intRcpNo% > 0 Then
        strLaserFile$ = Trim$(g_typRecipeData(intRcpNo%).strRecipeData(3, 9))

        If strLaserFile$ <> "" Then
            strCmd$ = m_clsLaserEthernet.fncLotCommandMake(strLaserFile$)
            ' Laser Ethernet通信 ?受信
            blnRet = m_clsLaserEthernet.fncLaserSendRecv(strCmd$)

            '                Call WriteTxt2(Format(Now(), "yyyy-mm-dd-hh:nn:ss  ") & "Laser2=" & blnRet & "    " & strCmd$)
            If blnRet = True Then
                ' SETQPSET Command生成
                ' allen 20210811 manual laser
                strCurrent$ = Trim$(g_typRecipeData(intRcpNo%).strRecipeData(3, 6))

                ' Rep. 2015/11/19by Y.Tanabe ***>
                'strCurrent = Replace(strCurrent, ".", ",")
                ' 小?点を"."ではなく","に変換して?信する
                If g_typSystemParam.typLaserPort.blnDecimalCharComma Then
                    strCurrent = Replace(strCurrent, ".", ",")
                End If

                ' <***
                '''
                '''
                '''
                strSpeed$ = Trim$(g_typRecipeData(intRcpNo%).strRecipeData(3, 7))
                strFrequency$ = Trim$(g_typRecipeData(intRcpNo%).strRecipeData(3, 8))
                strCmd$ = m_clsLaserEthernet.fncSETQPSETCommandMake(strCurrent$, strSpeed$, strFrequency$)     ' 200206 allen recover
                    
                '''
                '''martin
                '''
                strLaserFile$ = Trim$(g_typRecipeData(intRcpNo%).strRecipeData(3, 9))
                '                    strCmd$ = m_clsLaserEthernet.fncLot2CommandMake(strLaserFile$)  '  20200206 allen recover
                '''
                '''
                '''
                blnRet = m_clsLaserEthernet.fncLaserSendRecv(strCmd$)
                ' Ins. 2015/10/01 by Y.Tanabe ***>
                mblnLaserWarningFlag = (strFrequency$ <> "0")
                '                    Call WriteTxt2(Format(Now(), "yyyy-mm-dd-hh:nn:ss  ") & "Laser1=" & blnRet & "    " & strCmd$)
                ' <***
            End If

        Else
            blnRet = False
        End If

    Else
        blnRet = False
    End If
End If
    
fncLaserEthernetDataSend = blnRet
End Function
'----------------------------------------------------------------------------

Public Function fncLaserEthernetGetSVID() As Boolean
    Dim blnRet          As Boolean
    Dim strCmd          As String
    Dim strRecv         As String
    Dim strSVID         As String

    Call m_clsLaserEthernet.subLaserRecvClear

    strSVID$ = "SYSTEMREADY"
    ' Status Command生成
    strCmd$ = m_clsLaserEthernet.fncStatusCommandMake(strSVID$)
    ' Laser Ethernet通信 送受信
    blnRet = m_clsLaserEthernet.fncLaserSendRecv2(strCmd$, strRecv$)
    
    fncLaserEthernetGetSVID = blnRet
'    Call WriteTxt2(Format(Now(), "yyyy-mm-dd-hh:nn:ss  ") & "Laser8=" & blnRet & "    " & strCmd$ & "    " & strRecv$)
    
End Function
'----------------------------------------------------------------------------

' 未処理Command強制受信
Private Sub AbnormalReciveProcess(ByVal intPortNo As Integer, Optional ByVal blnWait As Boolean = True)
    Dim blnRet          As Boolean
    Dim blnErr          As Boolean
    Dim Lp1             As Integer
    Dim intPort         As Integer
    Dim intStackNo      As Integer
    Dim lngRet          As Long
    Dim strRcvData      As String
    Dim strRet          As String
    Dim eErrStatus      As enumMelsecErrorStatus
    Dim eStackStatus    As enumMelsecBufferStatus
    Static lngTime      As Long

    If TypeName(m_clsMelsecEthernet(intPortNo%)) <> "Nothing" Then
        lngRet& = m_clsMelsecEthernet(intPortNo%).fncMelsecPortStatusExGet&()
        strRet$ = m_clsMelsecEthernet(intPortNo%).fncMelsecPortErrMesGet$(lngRet&)
    End If

    lngTime& = GetTickCount&() And &H7FFFFFFF
    For Lp1% = 1 To MDEF_MELSEC_COMM_BUFFER_MAX%
        intStackNo% = CInt(m_typMelsecStatus(intPortNo%, Lp1%).lngSockerNo&)
        If intStackNo% > 0 Then
            If blnWait = True Then
                Do
                    blnRet = m_clsMelsecEthernet(intPortNo%).fncMelsecRecvStatusGet(intStackNo%, blnErr)
                    If ((blnRet <> False) Or (blnErr <> False)) Then
                        If blnErr = False Then _
                            blnRet = m_clsMelsecEthernet(intPortNo%).fncMelsecRecvDataGet(intStackNo%, blnErr, strRcvData$, eStackStatus, eErrStatus)
                        m_typMelsecStatus(intPortNo%, Lp1%).intPortNo% = 0
                        m_typMelsecStatus(intPortNo%, Lp1%).lngSockerNo& = 0&
                        Exit Do
                    Else
                        If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= MDEF_PLC_READ_TIMEOUT2& Then
                            ' Time Out
                            m_typMelsecStatus(intPortNo%, Lp1%).intPortNo% = 0
                            m_typMelsecStatus(intPortNo%, Lp1%).lngSockerNo& = 0&
                            Exit Do
                        Else
                            DoEvents
                        End If
                    End If
                Loop
            Else
                blnRet = m_clsMelsecEthernet(intPortNo%).fncMelsecRecvStatusGet(intStackNo%, blnErr)
                If ((blnRet <> False) Or (blnErr <> False)) Then
                    If blnErr = False Then _
                        blnRet = m_clsMelsecEthernet(intPortNo%).fncMelsecRecvDataGet(intStackNo%, blnErr, strRcvData$, eStackStatus, eErrStatus)
                End If
                m_typMelsecStatus(intPortNo%, Lp1%).intPortNo% = 0
                m_typMelsecStatus(intPortNo%, Lp1%).lngSockerNo& = 0&
            End If
        End If
    Next Lp1%

End Sub
'----------------------------------------------------------------------------

Public Function SendSystemUsuallyRelayCommand() As Integer
    Dim blnRet          As Boolean
    Dim intStackNo      As Integer
    Dim intPortNo       As Integer
    Dim lngCommand      As Long
    Dim lngDevice       As Long
    Dim lngFirstAdd     As Long
    Dim lngCount        As Long
    Dim lngNetworkNo    As Long
    Dim lngPcNo         As Long
    Dim lngUnitIoNo     As Long
    Dim lngUnit         As Long
    Dim intLp1          As Integer
    Dim intLp2          As Integer
    Dim intLp3          As Integer
    Dim intLp4          As Integer
    
    ' <<< PLCデータ受信 >>>
    For intLp4% = 1 To g_typMelsecPara.intMelsecProcMax%
        With g_typMelsecPara.typDeviceProc(intLp4%)
            If .intMelsecStation% > 0 Then
                lngNetworkNo& = g_typMelsecPara.typMelsecStation(.intMelsecStation%).intNetWorkNo%
                lngPcNo& = g_typMelsecPara.typMelsecStation(.intMelsecStation%).intStationNo%
                lngUnitIoNo = MDEF_MEI_REQUNIT_IO_NO&
                lngUnit& = g_typMelsecPara.typMelsecStation(.intMelsecStation%).intNetworkKind%
            Else
                lngNetworkNo& = MDEF_MEI_NETWORK_NO_DEF&
                lngPcNo& = MDEF_MEI_PC_NO_DEF&
                lngUnitIoNo& = MDEF_MEI_REQUNIT_IO_NO&
                lngUnit& = MDEF_MEI_REQUNIT_KYOKU_NO&
            End If
            intPortNo% = .intPortNo%
    
            If intPortNo% > 0 Then
                For intLp1% = 1 To .intCommandCount%
                    For intLp2% = emdDeviceMin To emdDeviceMax
                        With .typDeviceData(intLp1%).typOneCommand(intLp2%)
                            For intLp3% = 1 To .intItemCount%
                                Select Case g_typMelsecPara.typDeviceProc(intLp4%).lngDeviceAccessType&
                                Case edaNormalRead&
                                    If fncCheckAccessType(.intDeviceType%) = 1 Then
                                        ' Bit Device
                                        lngCommand& = enumMelsecCommand.enmcBitRead&
                                    Else
                                        ' Word Device
                                        lngCommand& = enumMelsecCommand.enmcWordRead&
                                    End If
                                    lngDevice& = CLng(.intDeviceType%)
                                    lngFirstAdd& = CLng(.lngDeviceStart&(intLp3%))
                                    lngCount& = CLng(.intDeviceCount%(intLp3%))
                                    GoSub MelsecCommandSend
                                Case edaNormalWrite&
                                    ' 未対応
                                Case edaRandomRead&
                                    ' 未対応
                                Case edaRandomWrite&
                                    ' 未対応
                                Case edaMultiRead&
                                    ' 未対応
                                Case edaMultiWrite&
                                    ' 未対応
                                End Select
                            Next intLp3%
                        End With
                    Next intLp2%
                Next intLp1%
            End If
        End With
    Next intLp4%

Exit Function

' <<<< ｺﾏﾝﾄﾞ送信 >>>>
MelsecCommandSend:

    blnRet = m_clsMelsecEthernet(intPortNo%).fncMelsecCommandSet(lngCommand&, _
                                                     lngDevice&, _
                                                     lngFirstAdd&, _
                                                     lngCount&, _
                                                     "", _
                                                     intStackNo%, _
                                                     lngNetworkNo&, _
                                                     lngPcNo&, _
                                                     lngUnitIoNo&, _
                                                     lngUnit&)

    If blnRet Then
        With m_typMelsecStatus(intPortNo%, intStackNo%)
            .intPortNo% = intPortNo%
            .lngSockerNo& = CLng(intStackNo%)
            .lngCommand& = lngCommand&
            .lngDevice& = lngDevice&
            .strAddress$ = CStr(lngFirstAdd&)
            .lngCount& = lngCount&
        End With

        SendSystemUsuallyRelayCommand = 0
    Else

        SendSystemUsuallyRelayCommand = -1
        Exit Function
    End If

Return

End Function
'----------------------------------------------------------------------------

Public Function ReciveSystemUsuallyRelay() As Integer
    Dim blnRet          As Boolean
    Dim blnErr          As Boolean
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim intPort         As Integer
    Dim intStackNo      As Integer
    Dim intErrFlag      As Integer
    Dim intNoRecvCount  As Integer
    Dim lngRet          As Long
    Dim strRcvData      As String
    Dim strRet          As String
    Dim eErrStatus      As enumMelsecErrorStatus
    Dim eStackStatus    As enumMelsecBufferStatus

    intErrFlag% = 0
    
    For Lp2% = 1 To g_typMelsecPara.intMelsecProcMax%
        If TypeName(m_clsMelsecEthernet(Lp2%)) <> "Nothing" Then
            ' ④ SockerのConnect Statusを取得
            lngRet& = m_clsMelsecEthernet(Lp2%).fncMelsecPortStatusExGet&()
            ' ⑤ SockerのConnect Status Messageを取得
            strRet$ = m_clsMelsecEthernet(Lp2%).fncMelsecPortErrMesGet$(lngRet&)
        End If
        
        intNoRecvCount% = 0
        For Lp1% = 1 To MDEF_MELSEC_COMM_BUFFER_MAX%
            ' ⑥ 受信状況を監視
            intStackNo% = CInt(m_typMelsecStatus(Lp2%, Lp1%).lngSockerNo&)
            If intStackNo% > 0 Then
                blnRet = m_clsMelsecEthernet(Lp2%).fncMelsecRecvStatusGet(intStackNo%, blnErr)
                If (blnRet <> False) Or (blnErr <> False) Then
                    If blnErr = False Then
                        ' ⑦ 受信Dataを取得
                        blnRet = m_clsMelsecEthernet(Lp2%).fncMelsecRecvDataGet(intStackNo%, blnErr, strRcvData$, eStackStatus, eErrStatus)
                        If blnRet Then
                            '読み取り
                            Select Case m_typMelsecStatus(Lp2%, Lp1%).lngCommand&
                                Case enumMelsecCommand.enmcBitRead&
                                    ' 未使用
                                Case enumMelsecCommand.enmcWordRead&
                                    Call SysMelsecRecvDataConvert(SysMelsecResponseData(m_typMelsecStatus(Lp2%, Lp1%).lngDevice&), _
                                                               m_typMelsecStatus(Lp2%, Lp1%).lngCommand&, _
                                                               m_typMelsecStatus(Lp2%, Lp1%).lngDevice&, _
                                                               m_typMelsecStatus(Lp2%, Lp1%).strAddress$, _
                                                               m_typMelsecStatus(Lp2%, Lp1%).lngCount&, _
                                                                                strRcvData$)
                                Case enumMelsecCommand.enmcWordReadRnd&
                                    ' 未使用
                                Case enumMelsecCommand.enmcWordReadMulti&
                                    ' 未使用
                                Case Else
                                    ' 書込み
                            End Select
                        Else
                            intErrFlag% = 1
                        End If
                    Else
                        intErrFlag% = 1
                    End If

                    If eStackStatus = enumMelsecBufferStatus.embErrorCode Then
                        ' ⑧ 受信Error Messageを取得
                        strRet$ = m_clsMelsecEthernet(Lp2%).fncMelsecBufferErrMesGet(eErrStatus)
                    End If

                    m_typMelsecStatus(Lp2%, Lp1%).intPortNo% = 0
                    m_typMelsecStatus(Lp2%, Lp1%).lngSockerNo& = 0&

                Else
                    ' 受信未完了
                    intNoRecvCount% = intNoRecvCount% + 1
                End If

            End If

        Next Lp1%
    Next Lp2%

    If intErrFlag% = 0 Then
        If intNoRecvCount% = 0 Then
            ' 受信完了
            ReciveSystemUsuallyRelay = 0
        Else
            ' 受信待ち
            ReciveSystemUsuallyRelay = 2
        End If
    Else
        ' 受信異常
        ReciveSystemUsuallyRelay = 1
    End If

End Function
'----------------------------------------------------------------------------

Public Function ReadMelsecDynamicAccessCommand(strType As String, lngAddress As Long, _
                                               lngCnt As Long, strRcvData As String, _
                                               Optional ByVal eMelDev As enumMelsecDevice = enumMelsecDevice.emdDeviceD) As Integer
    Dim blnRet          As Boolean
    Dim blnErr          As Boolean
    Dim strRet          As String
    Dim eErrStatus      As enumMelsecErrorStatus
    Dim eStackStatus    As enumMelsecBufferStatus
    Dim intStackNo      As Integer
    Dim intPortNo       As Integer
    Dim lngCommand      As Long
    Dim lngDevice       As Long
    Dim lngFirstAdd     As Long
    Dim lngCount        As Long
    Dim lngNetworkNo    As Long
    Dim lngPcNo         As Long
    Dim lngUnitIoNo     As Long
    Dim lngUnit         As Long
    Dim strSendCmd      As String

    strRcvData$ = ""

    ' DeviceDから読込み
    With g_typMelsecPara.typDeviceProc(1)
        If .intMelsecStation% > 0 Then
            lngNetworkNo& = g_typMelsecPara.typMelsecStation(.intMelsecStation%).intNetWorkNo%
            lngPcNo& = g_typMelsecPara.typMelsecStation(.intMelsecStation%).intStationNo%
            lngUnitIoNo = MDEF_MEI_REQUNIT_IO_NO&
            lngUnit& = g_typMelsecPara.typMelsecStation(.intMelsecStation%).intNetworkKind%
        Else
            lngNetworkNo& = MDEF_MEI_NETWORK_NO_DEF&
            lngPcNo& = MDEF_MEI_PC_NO_DEF&
            lngUnitIoNo& = MDEF_MEI_REQUNIT_IO_NO&
            lngUnit& = MDEF_MEI_REQUNIT_KYOKU_NO&
        End If
    End With
    lngCommand& = enumMelsecCommand.enmcWordRead&
    lngDevice& = eMelDev
    lngFirstAdd& = lngAddress&
    lngCount& = lngCnt&
    strSendCmd$ = ""
    intPortNo% = 3
    GoSub MelsecCommandSend

Exit Function

' <<< ｺﾏﾝﾄﾞ送信>>>
MelsecCommandSend:

    blnRet = m_clsMelsecEthernet(intPortNo%).fncMelsecDynamicAccess(lngCommand&, _
                                                       lngDevice&, _
                                                       lngFirstAdd&, _
                                                       lngCount&, _
                                                       strSendCmd$, _
                                                       intStackNo%, _
                                                       lngNetworkNo&, _
                                                       lngPcNo&, _
                                                       lngUnitIoNo&, _
                                                       lngUnit&)
    If blnRet Then
        With m_typMelsecStatus(intPortNo%, intStackNo%)
            .intPortNo% = intPortNo%
            .lngSockerNo& = CLng(intStackNo%)
            .lngCommand& = lngCommand&
            .lngDevice& = lngDevice&
            .strAddress$ = CStr(lngFirstAdd&)
            .lngCount& = lngCount&
        End With

        ' ⑥ 受信状況を監視
        blnRet = m_clsMelsecEthernet(intPortNo%).fncMelsecRecvStatusGet(intStackNo%, blnErr)
        If (blnRet Or blnErr) Then
            ' ⑦ 受信Dataを取得
            blnRet = m_clsMelsecEthernet(intPortNo%).fncMelsecRecvDataGet(intStackNo%, blnErr, strRcvData$, eStackStatus, eErrStatus)
            If eStackStatus = enumMelsecBufferStatus.embErrorCode Then
                ' ⑧ 受信Error Messageを取得
                strRet$ = m_clsMelsecEthernet(intPortNo%).fncMelsecBufferErrMesGet(eErrStatus)
            End If
            m_typMelsecStatus(intPortNo%, intStackNo%).intPortNo% = 0
            m_typMelsecStatus(intPortNo%, intStackNo%).lngSockerNo& = 0&
        End If
    End If
    If blnRet Then
        ReadMelsecDynamicAccessCommand = 0
    Else
        ReadMelsecDynamicAccessCommand = -1
    End If

Return

End Function
'----------------------------------------------------------------------------

Public Function WriteMelsecDynamicAccessCommand(strType As String, lngAddress As Long, _
                                               lngCnt As Long, strCommand As String, _
                                               Optional ByVal eMelDev As enumMelsecDevice = enumMelsecDevice.emdDeviceD) As Integer
    Dim blnRet          As Boolean
    Dim intStackNo      As Integer
    Dim intPortNo       As Integer
    Dim lngCommand      As Long
    Dim lngDevice       As Long
    Dim lngFirstAdd     As Long
    Dim lngCount        As Long
    Dim lngNetworkNo    As Long
    Dim lngPcNo         As Long
    Dim lngUnitIoNo     As Long
    Dim lngUnit         As Long
    Dim strSendCmd      As String

    ' DeviceDへ書き込み
    With g_typMelsecPara.typDeviceProc(1)
        If .intMelsecStation% > 0 Then
            lngNetworkNo& = g_typMelsecPara.typMelsecStation(.intMelsecStation%).intNetWorkNo%
            lngPcNo& = g_typMelsecPara.typMelsecStation(.intMelsecStation%).intStationNo%
            lngUnitIoNo = MDEF_MEI_REQUNIT_IO_NO&
            lngUnit& = g_typMelsecPara.typMelsecStation(.intMelsecStation%).intNetworkKind%
        Else
            lngNetworkNo& = MDEF_MEI_NETWORK_NO_DEF&
            lngPcNo& = MDEF_MEI_PC_NO_DEF&
            lngUnitIoNo& = MDEF_MEI_REQUNIT_IO_NO&
            lngUnit& = MDEF_MEI_REQUNIT_KYOKU_NO&
        End If
    End With
    lngCommand& = enumMelsecCommand.enmcWordWrite&
    lngDevice& = eMelDev
    lngFirstAdd& = lngAddress&
    lngCount& = lngCnt&
    strSendCmd$ = strCommand$
    intPortNo% = 3
    GoSub MelsecCommandSend

Exit Function

' <<< ｺﾏﾝﾄﾞ送信>>>
MelsecCommandSend:

    blnRet = m_clsMelsecEthernet(intPortNo%).fncMelsecDynamicAccess(lngCommand&, _
                                                       lngDevice&, _
                                                       lngFirstAdd&, _
                                                       lngCount&, _
                                                       strSendCmd$, _
                                                       intStackNo%, _
                                                       lngNetworkNo&, _
                                                       lngPcNo&, _
                                                       lngUnitIoNo&, _
                                                       lngUnit&)
    If blnRet Then
        With m_typMelsecStatus(intPortNo%, intStackNo%)
            .intPortNo% = intPortNo%
            .lngSockerNo& = CLng(intStackNo%)
            .lngCommand& = lngCommand&
            .lngDevice& = lngDevice&
            .strAddress$ = CStr(lngFirstAdd&)
            .lngCount& = lngCount&
        End With
    End If
    If blnRet Then
        WriteMelsecDynamicAccessCommand = 0
    Else
        WriteMelsecDynamicAccessCommand = -1
    End If

Return

End Function
'----------------------------------------------------------------------------

Private Sub SysMelsecRecvDataConvert(SysResponseData As SysMelsecResponseDataType, _
                                  lngMelsecCommand As Long, _
                                  lngMelsecDevice As Long, strAddress As String, lngCount As Long, _
                                  strRecvData As String)
    Dim Lp1                 As Integer
    Dim Lp2                 As Integer
    Dim intFirstCount       As Integer
    Dim intEndCount         As Integer

    Select Case lngMelsecDevice&
        Case enumMelsecDevice.emdDeviceD&, enumMelsecDevice.emdDeviceW&
            intFirstCount% = CInt("0" & strAddress$)
            intEndCount% = CInt(lngCount&)
            For Lp1% = 0 To intEndCount% - 1
                SysResponseData.RelayData%(intFirstCount% + Lp1%) = CInt("&H0" & Mid$(strRecvData$, Lp1% * 4 + 1, 4))
            Next Lp1%
        Case enumMelsecDevice.emdDeviceB&
            ' 未使用

        Case enumMelsecDevice.emdDeviceF&
            ' 未使用

        Case enumMelsecDevice.emdDeviceR&
            ' Rep. GEM300対応 ===>
            '' 未使用
            intFirstCount% = CInt("0" & strAddress$)
            intEndCount% = CInt(lngCount&)
            For Lp1% = 0 To intEndCount% - 1
                SysResponseData.RelayData%(intFirstCount% + Lp1%) = CInt("&H0" & Mid$(strRecvData$, Lp1% * 4 + 1, 4))
            Next Lp1%
            ' <===
        Case Else

    End Select

End Sub
'----------------------------------------------------------------------------

Public Function fncPLC_DynamicRead(ByRef strComMsg As String, ByVal lngAddr As Long, ByVal lngCount As Long, Optional ByVal eMelDev As enumMelsecDevice = enumMelsecDevice.emdDeviceD) As Integer

    Dim intLp1              As Integer
    Dim Iret                As Integer
    Dim lngCount2           As Long
    Dim strRcvData          As String

    Do While (lngCount& > 0&)
        If lngCount& > M_DEF_INT_ONE_COMMAND_WORD_COUT% Then
            lngCount2& = M_DEF_INT_ONE_COMMAND_WORD_COUT%
        Else
            lngCount2& = lngCount&
        End If
        Iret% = ReadMelsecDynamicAccessCommand(strComMsg$, lngAddr&, lngCount2&, strRcvData$, eMelDev)
        If Iret% <> 0 Then
            fncPLC_DynamicRead = -1
            Exit Function
        End If
        For intLp1% = 1 To lngCount2&
            SysMelsecResponseData(eMelDev).RelayData%(lngAddr& + (intLp1% - 1)) = CInt("&h0" & Mid$(strRcvData$, (intLp1% - 1) * 4 + 1, 4))
        Next intLp1%
        lngAddr& = lngAddr& + lngCount2&
        lngCount& = lngCount& - lngCount2&
    Loop
    fncPLC_DynamicRead = 0
End Function
'----------------------------------------------------------------------------

Public Function fncPLC_DynamicWrite(ByRef strComMsg As String, ByVal lngAddr As Long, ByVal lngCount As Long, Optional ByVal eMelDev As enumMelsecDevice = enumMelsecDevice.emdDeviceD) As Integer

    Dim intLp1              As Integer
    Dim Iret                As Integer
    Dim lngCount2           As Long
    Dim strCommand          As String

    Do While (lngCount& > 0&)
        lngCount2& = 0&
        strCommand$ = ""
        For intLp1% = 1 To M_DEF_INT_ONE_COMMAND_WORD_COUT%
            If lngCount& <= 0 Then Exit For
            strCommand$ = strCommand$ & Right$("0000" & Hex$(SysMelsecResponseData(eMelDev).RelayData%(lngAddr& + lngCount2&)), 4)
            lngCount& = lngCount& - 1
            lngCount2& = lngCount2& + 1
        Next intLp1%
        Iret% = WriteMelsecDynamicAccessCommand(strComMsg$, lngAddr&, lngCount2&, strCommand$, eMelDev)
        If Iret% <> 0 Then
            fncPLC_DynamicWrite = -1
            Exit Function
        End If
        lngAddr& = lngAddr& + lngCount2&
    Loop
    fncPLC_DynamicWrite = 0
End Function
'----------------------------------------------------------------------------

Public Sub subParaDataRead(ByRef strFileName As String, ByVal lngAddr As Long, ByVal lngReadCount As Long)
    Dim Iret        As Integer
    Dim intNum      As Integer
    Dim strFile     As String
    Dim blnFileOpen As Boolean
    Dim lngLp1      As Long

    blnFileOpen = False
    On Error GoTo subParaDataRead_Err
    
    strFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_DATABASE_DIR$ & strFileName$
    
    'File存在チェック
    If Len(Dir$(strFile$, 0)) = 0 Then
        ' Fileが存在しない時PLCのエリアを読む
        Iret% = fncPLC_DynamicRead("subParaDataRead", lngAddr&, lngReadCount&)
        If Iret% <> 0 Then
            Exit Sub
        End If
        Exit Sub
    End If

    'File読み込み
    intNum% = FreeFile
    Open strFile$ For Random As #intNum% Len = 2
    blnFileOpen = True
    For lngLp1& = 1 To lngReadCount&
        Get #intNum%, lngLp1&, SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngAddr& + lngLp1& - 1)
    Next lngLp1&
    Close #intNum%
    blnFileOpen = False
    Exit Sub

subParaDataRead_Err:
    If blnFileOpen = True Then
        Close #intNum%
    End If

End Sub
'----------------------------------------------------------------------------

Public Sub subParaDataWrite(ByRef strFileName As String, ByVal lngAddr As Long, ByVal lngReadCount As Long)
    Dim intNum      As Integer
    Dim strFile     As String
    Dim blnFileOpen As Boolean
    Dim lngLp1      As Long

    blnFileOpen = False
    On Error GoTo subParaDataWrite_Err
    
    strFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_DATABASE_DIR$ & strFileName$
    
    'File書き込み
    intNum% = FreeFile
    Open strFile$ For Random As #intNum% Len = 2
    blnFileOpen = True
    For lngLp1& = 1 To lngReadCount&
        Put #intNum%, lngLp1&, SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngAddr& + lngLp1& - 1)
    Next lngLp1&
    Close #intNum%
    blnFileOpen = False
    Exit Sub

subParaDataWrite_Err:
    If blnFileOpen = True Then
        Close #intNum%
    End If

End Sub
'----------------------------------------------------------------------------

Public Sub subTeachingParaDataWrite(ByVal intFileNo As Integer, ByVal lngReadCount As Long, _
                        Optional ByVal strFileName As String = "", _
                        Optional ByVal blnEndDate As Boolean = True)

    Dim blnAns              As Boolean
    Dim lngAddr             As Long
    Dim lngTemp             As Long
    Dim intIp2              As Integer
    Dim intIp3              As Integer
    Dim intMax              As Integer
    Dim intParamNo          As Integer
    Dim intDiff             As Integer
    Dim strTemp             As String
    Dim strLog              As String
    Dim strDigit            As String
    Dim strHex              As String
    Dim strMin              As String
    Dim strMax              As String
    Dim typParameterData    As ParamDataType
    Dim pOpal               As New OpalClass
    Dim pLine               As New StringListClass
    Dim pFile               As New StringListClass
    '
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "ParaDataWrite"
    intMax% = DEFP_PARAM_MAX
    
    If (g_intParamNo% < 1) Or (intMax% < g_intParamNo%) Then
        ' ｲﾝﾃﾞｯｸｽ範囲外
        Exit Sub
    End If
    
    intParamNo% = g_intParamNo%
    typParameterData = g_typParamData(intParamNo%)
    
    pFile.Clear
    
    ' テキストファイル名取得
    If strFileName = "" Then
        strFileName$ = SYS_PARAMETER_DIR & "Parameter" & Format$(intParamNo%, "000") & ".Dat"
    End If
    Call pFile.Add(Trim$(Str$(typParameterData.intModeFrag))) ' を保存
    Call pFile.Add(typParameterData.strParamID) ' ParameterIDを保存
    
    intDiff% = -1
    ' ティーチングData保存
    For intIp2% = 1 To g_typParamListIndex.typTeachingIndex.intFileMaxCount%
        ' 対象ﾃﾞｰﾀ (ﾚｼﾋﾟ種別番号が一致)
        If intDiff% < 0 Then
            intDiff% = intIp2% - 1
        End If
        Call pLine.Clear
        For intIp3% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
            strTemp$ = typParameterData.strTeachingData(intIp2% - intDiff%, intIp3%)
            If strTemp$ = "" Then
                Exit For
            Else
                If (intFileNo% + 1) = intIp2% Then
                    lngAddr& = g_typParamListText.typTeachingText(intIp2%, intIp3%).intSetLAddr%
                    strDigit$ = CStr(g_typParamListText.typTeachingText(intIp2%, intIp3%).intDigit%)
                    strHex$ = "0"
                    strMin$ = CStr(g_typParamListText.typTeachingText(intIp2%, intIp3%).lngMin&)
                    strMax$ = CStr(g_typParamListText.typTeachingText(intIp2%, intIp3%).lngMax&)
                    strTemp$ = CStr(Hex(SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngAddr&)))
                    lngTemp& = CLng("&H0" & strTemp$)
                    strTemp$ = CStr(lngTemp&)
                    If g_typParamListText.typTeachingText(intIp2%, intIp3%).strAt$ <> "@" Then
                        strTemp$ = fncCheckInputData(strTemp$, strDigit$, strHex$, strMin$, strMax$)
                    End If
                End If
                Call pLine.Add(strTemp$)
            End If
        Next intIp3%
        Call pFile.Add(pLine.CommaText) ' RecipeDataを保存
    Next intIp2%
    '
    ' パラメータData保存
    For intIp2% = 1 To g_typParamListIndex.typParameterIndex.intFileMaxCount%
        ' 対象ﾃﾞｰﾀ (ﾚｼﾋﾟ種別番号が一致)
        If intDiff% < 0 Then
            intDiff% = intIp2% - 1
        End If
        Call pLine.Clear
        For intIp3% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
            strTemp$ = typParameterData.strModeData(intIp2% - intDiff%, intIp3%)
            If strTemp$ = "" Then
                Exit For
            Else
                Call pLine.Add(strTemp$)
            End If
        Next intIp3%
        Call pFile.Add(pLine.CommaText) ' RecipeDataを保存
    Next intIp2%
    '
    ' タイムData保存
    For intIp2% = 1 To g_typParamListIndex.typTimerIndex.intFileMaxCount%
        ' 対象ﾃﾞｰﾀ (ﾚｼﾋﾟ種別番号が一致)
        If intDiff% < 0 Then
            intDiff% = intIp2% - 1
        End If
        Call pLine.Clear
        For intIp3% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
            strTemp$ = typParameterData.strTimerData(intIp2% - intDiff%, intIp3%)
            If strTemp$ = "" Then
                Exit For
            Else
                Call pLine.Add(strTemp$)
            End If
        Next intIp3%
        Call pFile.Add(pLine.CommaText) ' RecipeDataを保存
    Next intIp2%
    '
    ' 最終更新日保存
    If blnEndDate Then
        typParameterData.strParamEntDate$ = Format(Now(), "yyyymmddhhnnss")
    End If
    strTemp$ = typParameterData.strParamEntDate$
    
    Call pFile.Add(strTemp$) ' 更新日を保存
    blnAns = pFile.SaveToFile(strFileName$)  ' 一括書き込み
    If Not blnAns Then
        ' ﾌｧｲﾙ書き込み失敗
        Call zsubLog(strLog$, "pFile.SaveToFile: FileName:[" & strFileName$ & "]", True)
    End If
    
    Call ParamDataAllFileRead
    
ExitSub:
    On Error GoTo 0
Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitSub

End Sub
'----------------------------------------------------------------------------

Public Sub subParameterDataWrite(ByVal lngReadCount As Long, _
                        Optional ByVal strFileName As String = "", _
                        Optional ByVal blnEndDate As Boolean = True)

    Dim blnAns              As Boolean
    Dim lngAddr             As Long
    Dim intIp2              As Integer
    Dim intIp3              As Integer
    Dim intMax              As Integer
    Dim intParamNo          As Integer
    Dim intDiff             As Integer
    Dim intCounter          As Integer
    Dim strTemp             As String
    Dim strLog              As String
    Dim typParameterData    As ParamDataType
    Dim pOpal               As New OpalClass
    Dim pLine               As New StringListClass
    Dim pFile               As New StringListClass
    '
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "ParaDataWrite"
    intMax% = DEFP_PARAM_MAX
    
    If (g_intParamNo% < 1) Or (intMax% < g_intParamNo%) Then
        ' ｲﾝﾃﾞｯｸｽ範囲外
        Exit Sub
    End If
    
    intParamNo% = g_intParamNo%
    typParameterData = g_typParamData(intParamNo%)
    
    pFile.Clear
    
    ' テキストファイル名取得
    If strFileName = "" Then
        strFileName$ = SYS_PARAMETER_DIR & "Parameter" & Format$(intParamNo%, "000") & ".Dat"
    End If
    Call pFile.Add(Trim$(Str$(typParameterData.intModeFrag)))
    Call pFile.Add(typParameterData.strParamID) ' ParameterIDを保存
    
    intDiff% = -1
    ' ティーチングData保存
    For intIp2% = 1 To g_typParamListIndex.typTeachingIndex.intFileMaxCount%
        ' 対象ﾃﾞｰﾀ (ﾚｼﾋﾟ種別番号が一致)
        If intDiff% < 0 Then
            intDiff% = intIp2% - 1
        End If
        Call pLine.Clear
        For intIp3% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
            strTemp$ = typParameterData.strTeachingData(intIp2% - intDiff%, intIp3%)
            If strTemp$ = "" Then
                Exit For
            Else
                Call pLine.Add(strTemp$)
            End If
        Next intIp3%
        Call pFile.Add(pLine.CommaText) ' RecipeDataを保存
    Next intIp2%
    '
    ' パラメータData保存
    intCounter% = 1
    For intIp2% = 1 To g_typParamListIndex.typParameterIndex.intFileMaxCount%
        ' 対象ﾃﾞｰﾀ (ﾚｼﾋﾟ種別番号が一致)
        If intDiff% < 0 Then
            intDiff% = intIp2% - 1
        End If
        Call pLine.Clear
        For intIp3% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
            strTemp$ = typParameterData.strModeData(intIp2% - intDiff%, intIp3%)
            If strTemp$ = "" Then
                Exit For
            Else
                strTemp$ = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(MDEF_PARAMETER_ADR& + intCounter% - 1)
                Call pLine.Add(strTemp$)
            End If
            If g_typParamListText.typParameterText(intIp2%, intIp3%).intSetLAddr% = _
                g_typParamListText.typParameterText(intIp2%, intIp3%).intSetUAddr% Then
                intCounter% = intCounter% + 1
            Else
                intCounter% = intCounter% + 2
            End If
        Next intIp3%
        Call pFile.Add(pLine.CommaText) ' RecipeDataを保存
    Next intIp2%
    '
    ' タイムData保存
    For intIp2% = 1 To g_typParamListIndex.typTimerIndex.intFileMaxCount%
        ' 対象ﾃﾞｰﾀ (ﾚｼﾋﾟ種別番号が一致)
        If intDiff% < 0 Then
            intDiff% = intIp2% - 1
        End If
        Call pLine.Clear
        For intIp3% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
            strTemp$ = typParameterData.strTimerData(intIp2% - intDiff%, intIp3%)
            If strTemp$ = "" Then
                Exit For
            Else
                Call pLine.Add(strTemp$)
            End If
        Next intIp3%
        Call pFile.Add(pLine.CommaText) ' RecipeDataを保存
    Next intIp2%
    '
    ' 最終更新日保存
    If blnEndDate Then
        typParameterData.strParamEntDate$ = Format(Now(), "yyyymmddhhnnss")
    End If
    strTemp$ = typParameterData.strParamEntDate$
    
    Call pFile.Add(strTemp$) ' 更新日を保存
    blnAns = pFile.SaveToFile(strFileName$)  ' 一括書き込み
    If Not blnAns Then
        ' ﾌｧｲﾙ書き込み失敗
        Call zsubLog(strLog$, "pFile.SaveToFile: FileName:[" & strFileName$ & "]", True)
    End If
    
    Call ParamDataAllFileRead
    
ExitSub:
    On Error GoTo 0
Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitSub

End Sub
'----------------------------------------------------------------------------

Public Sub subTimeDataWrite(ByVal lngReadCount As Long, _
                        Optional ByVal strFileName As String = "", _
                        Optional ByVal blnEndDate As Boolean = True)

    Dim blnAns              As Boolean
    Dim lngAddr             As Long
    Dim intIp2              As Integer
    Dim intIp3              As Integer
    Dim intMax              As Integer
    Dim intParamNo          As Integer
    Dim intDiff             As Integer
    Dim intCounter          As Integer
    Dim strTemp             As String
    Dim strLog              As String
    Dim typParameterData    As ParamDataType
    Dim pOpal               As New OpalClass
    Dim pLine               As New StringListClass
    Dim pFile               As New StringListClass
    '
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "ParaDataWrite"
    intMax% = DEFP_PARAM_MAX
    
    If (g_intParamNo% < 1) Or (intMax% < g_intParamNo%) Then
        ' ｲﾝﾃﾞｯｸｽ範囲外
        Exit Sub
    End If
    
    intParamNo% = g_intParamNo%
    typParameterData = g_typParamData(intParamNo%)
    
    pFile.Clear
    
    ' テキストファイル名取得
    If strFileName = "" Then
        strFileName$ = SYS_PARAMETER_DIR & "Parameter" & Format$(intParamNo%, "000") & ".Dat"
    End If
    Call pFile.Add(Trim$(Str$(typParameterData.intModeFrag)))
    Call pFile.Add(typParameterData.strParamID) ' ParameterIDを保存
    
    intDiff% = -1
    ' ティーチングData保存
    For intIp2% = 1 To g_typParamListIndex.typTeachingIndex.intFileMaxCount%
        ' 対象ﾃﾞｰﾀ (ﾚｼﾋﾟ種別番号が一致)
        If intDiff% < 0 Then
            intDiff% = intIp2% - 1
        End If
        Call pLine.Clear
        For intIp3% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
            strTemp$ = typParameterData.strTeachingData(intIp2% - intDiff%, intIp3%)
            If strTemp$ = "" Then
                Exit For
            Else
                Call pLine.Add(strTemp$)
            End If
        Next intIp3%
        Call pFile.Add(pLine.CommaText) ' RecipeDataを保存
    Next intIp2%
    '
    ' パラメータData保存
    For intIp2% = 1 To g_typParamListIndex.typParameterIndex.intFileMaxCount%
        ' 対象ﾃﾞｰﾀ (ﾚｼﾋﾟ種別番号が一致)
        If intDiff% < 0 Then
            intDiff% = intIp2% - 1
        End If
        Call pLine.Clear
        For intIp3% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
            strTemp$ = typParameterData.strModeData(intIp2% - intDiff%, intIp3%)
            If strTemp$ = "" Then
                Exit For
            Else
                Call pLine.Add(strTemp$)
            End If
        Next intIp3%
        Call pFile.Add(pLine.CommaText) ' RecipeDataを保存
    Next intIp2%
    '
    ' タイムData保存
    For intIp2% = 1 To g_typParamListIndex.typTimerIndex.intFileMaxCount%
        ' 対象ﾃﾞｰﾀ (ﾚｼﾋﾟ種別番号が一致)
        If intDiff% < 0 Then
            intDiff% = intIp2% - 1
        End If
        Call pLine.Clear
        For intIp3% = FRM_TEXTLINEMIN% To FRM_TEXTLINEMAX%
            strTemp$ = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(MDEF_PARATIMER_ADR + intIp3% - 1)
            If strTemp$ = "" Then
                Exit For
            Else
                Call pLine.Add(strTemp$)
            End If
        Next intIp3%
        Call pFile.Add(pLine.CommaText) ' RecipeDataを保存
    Next intIp2%
    '
    ' 最終更新日保存
    If blnEndDate Then
        typParameterData.strParamEntDate$ = Format(Now(), "yyyymmddhhnnss")
    End If
    strTemp$ = typParameterData.strParamEntDate$
    
    Call pFile.Add(strTemp$) ' 更新日を保存
    blnAns = pFile.SaveToFile(strFileName$)  ' 一括書き込み
    If Not blnAns Then
        ' ﾌｧｲﾙ書き込み失敗
        Call zsubLog(strLog$, "pFile.SaveToFile: FileName:[" & strFileName$ & "]", True)
    End If
    
    Call ParamDataAllFileRead
    
ExitSub:
    On Error GoTo 0
Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitSub

End Sub
'----------------------------------------------------------------------------

Public Sub subParaDataBuffSave(ByRef intBuff() As Integer, ByVal lngAddr As Long, ByVal lngReadCount As Long)
    Dim lngLp1      As Long

    ReDim intBuff(lngAddr& To lngAddr& + lngReadCount& - 1) As Integer
    For lngLp1& = 1 To lngReadCount&
        intBuff%(lngAddr& + lngLp1& - 1) = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngAddr& + lngLp1& - 1)
    Next lngLp1&
End Sub
'----------------------------------------------------------------------------

Public Sub subParaDataBuffLoad(ByRef intBuff() As Integer)
    Dim lngLp1      As Long
    Dim lngMin      As Long
    Dim lngMax      As Long
    
    lngMin& = LBound(intBuff%)
    lngMax& = UBound(intBuff%)
    
    For lngLp1& = lngMin& To lngMax&
        SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngLp1&) = intBuff%(lngLp1&)
    Next lngLp1&
End Sub
'----------------------------------------------------------------------------

Public Sub subBatDataRead(ByVal strFileName As String, Optional ByVal intBatchNum As Integer = 0)
    
    Dim intNum      As Integer
    Dim strFile     As String
    Dim blnFileOpen As Boolean
    Dim lngLp1      As Long

    If intBatchNum% < 0 Or MDEF_BAT_MAX < intBatchNum% Then
        Exit Sub
    End If

    blnFileOpen = False
    On Error GoTo subBatDataRead_Err

    strFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_DATABASE_DIR$ & strFileName$

    'File存在チェック
    If Len(Dir$(strFile$, 0)) = 0 Then
        Exit Sub
    End If

    'File読み込み
    intNum% = FreeFile
    Open strFile$ For Binary As #intNum%
    blnFileOpen = True
    If intBatchNum% = 0 Then
        Get #intNum%, , g_typBatData
    Else
        Get #intNum%, intBatchNum%, g_typBatData(intBatchNum%)
    End If
    Close #intNum%
    blnFileOpen = False
    Exit Sub

subBatDataRead_Err:
    If blnFileOpen = True Then
        Close #intNum%
    End If

End Sub
'----------------------------------------------------------------------------

Public Sub subBatDataWrite(ByVal strFileName As String, Optional ByVal intBatchNum As Integer = 0)
    
    Dim intNum      As Integer
    Dim strFile     As String
    Dim blnFileOpen As Boolean

    If intBatchNum% < 0 Or MDEF_BAT_MAX < intBatchNum% Then
        Exit Sub
    End If
    
    blnFileOpen = False
    On Error GoTo subBatDataWrite_Err

    strFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_DATABASE_DIR$ & strFileName$

    'File書き込み
    intNum% = FreeFile
    Open strFile$ For Binary As #intNum%
    blnFileOpen = True
    If intBatchNum% = 0 Then
        Put #intNum%, , g_typBatData
    Else
        Put #intNum%, intBatchNum%, g_typBatData(intBatchNum%)
    End If
    Close #intNum%
    blnFileOpen = False
    Exit Sub

subBatDataWrite_Err:
    If blnFileOpen = True Then
        Close #intNum%
    End If

End Sub
'----------------------------------------------------------------------------

' バッチファイルを初期化する
Private Sub subInitBatData()
    
    Dim Lp1             As Integer
    Dim typBatData      As BatDataType

    For Lp1% = 1 To MDEF_BAT_MAX%
        g_typBatData(Lp1%) = typBatData
    Next Lp1%
    
    Call subBatDataWrite(DEFP_BAT_DATA$)

End Sub

Public Function fncGetMelsecData_Word(ByVal lngAddr As Long, _
                             Optional ByVal blnOldValue As Boolean = False, _
                             Optional ByVal eMelDev As enumMelsecDevice = enumMelsecDevice.emdDeviceD) As Integer
If lngAddr = 30000 Or lngAddr = 30001 Or lngAddr = 30002 Or lngAddr = 30003 Then
eMelDev = 10
End If

    If blnOldValue Then
        fncGetMelsecData_Word% = SysMelsecResponseData_Old(eMelDev).RelayData%(lngAddr)
    Else
        fncGetMelsecData_Word% = SysMelsecResponseData(eMelDev).RelayData%(lngAddr&)
    End If

End Function
'----------------------------------------------------------------------------

Public Function fncGetMelsecData_DWord(ByVal lngAddr As Long, _
                              Optional ByVal blnOldValue As Boolean = False, _
                              Optional ByVal eMelDev As enumMelsecDevice = enumMelsecDevice.emdDeviceD) As Long
    Dim lngValue            As Long

    If blnOldValue Then
        lngValue& = SysMelsecResponseData_Old(eMelDev).RelayData%(lngAddr& + 1)
        lngValue& = lngValue& * &H10000
        lngValue& = lngValue& + (CLng(SysMelsecResponseData_Old(eMelDev).RelayData%(lngAddr& + 0)) And &HFFFF&)
    Else
        lngValue& = SysMelsecResponseData(eMelDev).RelayData%(lngAddr& + 1)
        lngValue& = lngValue& * &H10000
        lngValue& = lngValue& + (CLng(SysMelsecResponseData(eMelDev).RelayData%(lngAddr& + 0)) And &HFFFF&)
    End If
    fncGetMelsecData_DWord& = lngValue&

End Function
'----------------------------------------------------------------------------

' fncGetMelsecData_Word,fncGetMelsecData_DWord のﾗｯﾊﾟｰ関数
Public Function fncGetMelsecData_WDW(ByVal lngLAddr As Long, _
                                     ByVal lngUAddr As Long, _
                            Optional ByVal lngLowLimitValue As Long = 0, _
                            Optional ByVal blnOldValue As Boolean = False, _
                            Optional ByVal eMelDev As enumMelsecDevice = enumMelsecDevice.emdDeviceD) As Long
    Dim lngValue            As Long

    If lngLAddr& = lngUAddr& Then
        ' Single Word
        lngValue& = fncGetMelsecData_Word%(lngLAddr&, blnOldValue, eMelDev)
    ElseIf lngLAddr& + 1 = lngUAddr& Then
        ' Double Word
        lngValue& = fncGetMelsecData_DWord&(lngLAddr&, blnOldValue, eMelDev)
    Else
        ' Error (out of range)
        lngValue& = lngLowLimitValue& - 1
    End If
    
    fncGetMelsecData_WDW& = lngValue&

End Function
'----------------------------------------------------------------------------

Public Function fncGetMelsecData_WordBCD(ByVal lngAddr As Long, _
                                Optional ByVal blnOldValue As Boolean = False, _
                                Optional ByVal eMelDev As enumMelsecDevice = enumMelsecDevice.emdDeviceD) As Integer
    Dim intResult       As Integer
    Dim strS1           As String
    
    If blnOldValue Then
        strS1$ = Right$("0000" & Hex$(SysMelsecResponseData_Old(eMelDev).RelayData%(lngAddr&)), 4)
    Else
        strS1$ = Right$("0000" & Hex$(SysMelsecResponseData(eMelDev).RelayData%(lngAddr&)), 4)
    End If
    If DegitCheck%(strS1$) = 1 Then
        ' BCD変換可
        intResult% = CInt("0" & strS1$)
    Else
        ' BCD変換不可
        intResult% = 0
    End If
    fncGetMelsecData_WordBCD% = intResult%

End Function
'----------------------------------------------------------------------------

Public Function fncGetMelsecData_DWordBCD(ByVal lngAddr As Long, _
                                 Optional ByVal blnOldValue As Boolean = False, _
                                 Optional ByVal eMelDev As enumMelsecDevice = enumMelsecDevice.emdDeviceD) As Long
    Dim lngResult       As Long
    Dim strS1           As String

    If blnOldValue Then
        strS1$ = Right$("0000" & Hex$(SysMelsecResponseData_Old(eMelDev).RelayData%(lngAddr& + 1)), 4)
        strS1$ = strS1$ & Right$("0000" & Hex$(SysMelsecResponseData_Old(eMelDev).RelayData%(lngAddr& + 0)), 4)
    Else
        strS1$ = Right$("0000" & Hex$(SysMelsecResponseData(eMelDev).RelayData%(lngAddr& + 1)), 4)
        strS1$ = strS1$ & Right$("0000" & Hex$(SysMelsecResponseData(eMelDev).RelayData%(lngAddr& + 0)), 4)
    End If
    If DegitCheck%(strS1$) = 1 Then
        ' BCD変換可
        lngResult& = CLng("0" & strS1$)
    Else
        ' BCD変換不可
        lngResult& = 0
    End If
    fncGetMelsecData_DWordBCD& = lngResult&

End Function
'----------------------------------------------------------------------------

Public Function fncGetMelsecData_Str(ByVal lngAddr As Long, ByVal lngCount As Long, _
                            Optional ByVal blnOldValue As Boolean = False, _
                            Optional ByVal eMelDev As enumMelsecDevice = enumMelsecDevice.emdDeviceD) As String
    Dim intI1           As Integer
    Dim lngLp1          As Long
    Dim strS1           As String
    Dim strData         As String

    strData$ = ""
    For lngLp1& = lngAddr& To lngAddr& + lngCount& - 1
        If blnOldValue Then
            strS1$ = Right$("0000" & Hex$(SysMelsecResponseData_Old(eMelDev).RelayData%(lngLp1&)), 4)
        Else
            strS1$ = Right$("0000" & Hex$(SysMelsecResponseData(eMelDev).RelayData%(lngLp1&)), 4)
        End If
        ' 下位
        intI1% = CInt("&H0" & Right$(strS1$, 2))
        ' [']と["]はDatabaseに登録がややこしい！(このSoftは上位で対応していない)
        If intI1% >= &H20 And intI1% <= &H7F _
        And intI1% <> &H22 And intI1% <> &H27 Then
            strData$ = strData$ & Chr$(intI1%)
        Else
            ' ASCIIでないコードが含まれていた場合の処理
            ' SPとする
            strData$ = strData$ & " "
        End If
        ' 上位
        intI1% = CInt("&H0" & Left$(strS1$, 2))
        ' [']と["]はDatabaseに登録がややこしい！(このSoftは上位で対応していない)
        If intI1% >= &H20 And intI1% <= &H7F _
        And intI1% <> &H22 And intI1% <> &H27 Then
            strData$ = strData$ & Chr$(intI1%)
        Else
            ' ASCIIでないコードが含まれていた場合の処理
            ' SPとする
            strData$ = strData$ & " "
        End If
    Next lngLp1&
    fncGetMelsecData_Str = strData$

End Function
'----------------------------------------------------------------------------

Public Sub subSetMelsecData_Word(ByVal lngAddr As Long, ByVal intValue As Integer, Optional ByVal eMelDev As enumMelsecDevice = enumMelsecDevice.emdDeviceD)

    SysMelsecResponseData(eMelDev).RelayData%(lngAddr&) = intValue%

End Sub
'----------------------------------------------------------------------------

Public Sub subSetMelsecData_DWord(ByVal lngAddr As Long, ByVal lngValue As Long, Optional ByVal eMelDev As enumMelsecDevice = enumMelsecDevice.emdDeviceD)
    Dim strS1           As String

    strS1$ = Right$("00000000" & Hex$(lngValue&), 8)
    SysMelsecResponseData(eMelDev).RelayData%(lngAddr& + 0) = CInt("&H0" & Right$(strS1$, 4))
    SysMelsecResponseData(eMelDev).RelayData%(lngAddr& + 1) = CInt("&H0" & Left$(strS1$, 4))

End Sub
'----------------------------------------------------------------------------

Public Sub subSetMelsecData_WordBCD(ByVal lngAddr As Long, ByVal intValue As Integer, Optional ByVal eMelDev As enumMelsecDevice = enumMelsecDevice.emdDeviceD)

    SysMelsecResponseData(eMelDev).RelayData%(lngAddr&) = CInt("&H0" & CStr(intValue%))

End Sub
'----------------------------------------------------------------------------

Public Sub subSetMelsecData_DWordBCD(ByVal lngAddr As Long, ByVal lngValue As Long, Optional ByVal eMelDev As enumMelsecDevice = enumMelsecDevice.emdDeviceD)
    Dim strS1           As String

    strS1$ = Right$("00000000" & CStr(lngValue&), 8)
    SysMelsecResponseData(eMelDev).RelayData%(lngAddr& + 0) = CInt("&H0" & Right$(strS1$, 4))
    SysMelsecResponseData(eMelDev).RelayData%(lngAddr& + 1) = CInt("&H0" & Left$(strS1$, 4))

End Sub
'----------------------------------------------------------------------------

Public Sub subSetMelsecData_Str_16(ByVal lngAddr As Long, ByVal lngCount As Long, strStr As String, Optional ByVal eMelDev As enumMelsecDevice = enumMelsecDevice.emdDeviceD)
    Dim lngLp1          As Long
    Dim strS1           As String
    Dim strS2           As String
     
    
    For lngLp1& = 1 To lngCount&
    
        strS2$ = Mid$(strStr$, (lngLp1& - 1) * 2 + 1, 1)
        
        If strS2$ <> "" Then
            strS1$ = Right$("00" & Hex$(Asc(strS2$)), 2)
        Else
            strS1$ = "00"
        End If
        
        strS2$ = Mid$(strStr$, (lngLp1& - 1) * 2 + 2, 1)
        
        If strS2$ <> "" Then
            strS1$ = strS1$ & Right$("00" & Hex$(Asc(strS2$)), 2)
        Else
            strS1$ = "00" & strS1$
        End If
        
        
         strS1$ = Hex$(strS1$)
'
'
'
'        If lngLp1& = 1 Then
'            strS1$ = "0C9E"
'            ElseIf lngLp1& = 2 Then
'        strS1$ = "0C41"
'        ElseIf lngLp1& = 3 Then
'        strS1$ = "0BDB"
'        ElseIf lngLp1& = 4 Then
'        strS1$ = "0C3A"
'        End If
'
        
        
        SysMelsecResponseData(eMelDev).RelayData%(lngAddr& + lngLp1& - 1) = CInt("&H0" & strS1$)
    Next lngLp1&

End Sub
'----------------------------------------------------------------------------


Public Sub subSetMelsecData_Str(ByVal lngAddr As Long, ByVal lngCount As Long, strStr As String, Optional ByVal eMelDev As enumMelsecDevice = enumMelsecDevice.emdDeviceD)
    Dim lngLp1          As Long
    Dim strS1           As String
    Dim strS2           As String

    For lngLp1& = 1 To lngCount&
        strS2$ = Mid$(strStr$, (lngLp1& - 1) * 2 + 1, 1)
        If strS2$ <> "" Then
            strS1$ = Right$("00" & Hex$(Asc(strS2$)), 2)
        Else
            strS1$ = "00"
        End If
        strS2$ = Mid$(strStr$, (lngLp1& - 1) * 2 + 2, 1)
        If strS2$ <> "" Then
            strS1$ = Right$("00" & Hex$(Asc(strS2$)), 2) & strS1$
        Else
            strS1$ = "00" & strS1$
        End If
        SysMelsecResponseData(eMelDev).RelayData%(lngAddr& + lngLp1& - 1) = CInt("&H0" & strS1$)
    Next lngLp1&
End Sub

' ---------------------------------------------------------------------------
' 関数名：zfunInitHost
' 機  能：g_clsSemiControlのロードを行う
' 引  数：なし
' 戻り値：Long    : ｴﾗｰ番号
' ---------------------------------------------------------------------------
Private Function zfunInitHost() As Long
    
    Dim lngRet  As Long
    
    On Error Resume Next
    
    lngRet = -1
    
    If g_typSystemParam.typFunction.intHsmsSuport% <> 0 Or _
       g_typSystemParam.typFunction.intSecsSuport% <> 0 Then
        Call Load(g_clsSemiControl)
        
        If Err.Number = 0 Then
            lngRet& = 0
        End If
    End If

    zfunInitHost& = lngRet&

End Function

' ---------------------------------------------------------------------------
' 関数名：zsubBackupResponseData
' 機  能：PLCｼｸﾞﾅﾙのﾊﾞｯｸｱｯﾌﾟ作成
' 引  数：無し
' ---------------------------------------------------------------------------
Private Sub zsubBackupResponseData()

    Dim lngLp   As Long
    
    ' ResponseDataのﾊﾞｯｸｱｯﾌﾟ作成
    lngLp& = enumMelsecDevice.emdDeviceMin
    Do Until enumMelsecDevice.emdDeviceMax < lngLp&
        SysMelsecResponseData_Old(lngLp&) = SysMelsecResponseData(lngLp&)
        lngLp& = lngLp& + 1
    Loop

End Sub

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
    Call GS_LogError("MonitorMainModule." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLogEx
' 機  能：ﾓｼﾞｭｰﾙ専用ﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String           : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：StringListClass  : ﾛｸﾞ文字列ﾘｽﾄ(詳細)
' 　  　：Boolean          : ｴﾗｰ用ﾌﾗｸﾞ
' ---------------------------------------------------------------------------
Private Sub zsubLogEx(ByVal strModName As String, _
                      ByRef pList As StringListClass, _
                      Optional ByVal strDesc As String = "", _
                      Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' 対象ﾃﾞｰﾀ無し
    If pList Is Nothing Then Exit Sub         ' 対象ﾘｽ???
    
    If strModName$ = "" Then Exit Sub         ' 対象ﾃﾞｰﾀ無し
    
    If blnErr Then
        strFail$ = ": ProcessFail "
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
        
    strLog$ = "MonitorMainModule." & strLog$
    Call pList.Insert&(0, strLog$)
    
    Call GS_LogEvtEx(pList, blnErr)
    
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
        
    Call GS_LogEvt("MonitorMainModule." & strLog$, blnErr)
    
End Sub

' パラメータID設定
Public Function fncSetParameterID(ByVal intParamId As Integer) As Boolean

    Dim Iret                As Integer
    Dim strComMsg           As String
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long

    ' パラメータID
    lngPC_Addr& = 1033&
    lngReadCount& = 1
    strComMsg$ = "ParamIDWrite"
    Call subSetMelsecData_WordBCD(lngPC_Addr&, intParamId%)
    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
    If Iret% <> 0 Then
        fncSetParameterID = False
        Exit Function
    End If
    fncSetParameterID = True
End Function
'----------------------------------------------------------------------------

' アラームID設定
Public Function fncSetAlarmID(ByVal intAlarmId As Integer) As Boolean

    Dim Iret                As Integer
    Dim strComMsg           As String
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long

    ' アラームID
    lngPC_Addr& = 1032&
    lngReadCount& = 1
    strComMsg$ = "AlarmIDWrite"
    Call subSetMelsecData_WordBCD(lngPC_Addr&, intAlarmId%)
    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
    If Iret% <> 0 Then
        fncSetAlarmID = False
        Exit Function
    End If
    fncSetAlarmID = True
End Function

' レシピID設定
Public Function fncSetRecipeID(ByVal intRecipeId As Integer) As Boolean

    Dim Iret                As Integer
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long

    ' レシピID
    lngPC_Addr& = 1034&
    lngReadCount& = 1
    Call subSetMelsecData_Word(lngPC_Addr&, intRecipeId%)
    Iret% = fncPLC_DynamicWrite("", lngPC_Addr&, lngReadCount&)
    If Iret% <> 0 Then
        fncSetRecipeID = False
        Exit Function
    End If
    fncSetRecipeID = True

End Function

Private Function fncCheckInputData( _
    strInputData As String, _
    strDigit As String, _
    strHex As String, _
    Optional ByVal strMin As String = "", _
    Optional ByVal strMax As String = "" _
    ) As String
    '
    ' 定数宣言
    Const CHECK_STR10 = "0123456789."
    Const CHECK_STR16 = "0123456789ABCDEFabcdef"
    Const GRID_VALINPUTLEN = 7
    '
    On Error GoTo Err:
    '
    ' 変数宣言
    Dim ERROR_STRINGS       As String
    Dim intCounter          As Integer
    Dim intAscii            As Integer
    Dim intDigit            As Integer
    Dim intHex              As Integer
    Dim intPeriodLoc        As Integer
    Dim lngInteger          As Long
    Dim curDecimal          As Currency
    Dim curCheckNo          As Currency
    Dim curMax              As Currency
    Dim curMin              As Currency
    Dim strCheckStr         As String
    Dim strInteger          As String
    Dim strDecimal          As String
    Dim blnMi               As Boolean
    '
    ERROR_STRINGS$ = String$(GRID_VALINPUTLEN%, "-")
    ' 小数点以下桁数取得
    intDigit% = CInt("0" & Trim$(strDigit$))
    '
    ' 小数点以下設定が4桁以上の場合は小数点以下0に補正
    If intDigit% > 4 Then
        intDigit% = 0
    End If
    '
    ' BCD/HEX設定取得
    intHex% = CInt("0" & Trim$(strHex$))
    '
    If intDigit% <> 0 And intHex% = 1 Then
        fncCheckInputData$ = ERROR_STRINGS$                   ' 小数点以下設定あり/HEX表示エラー
        Exit Function
    End If
    '
    If intDigit% = 0 And Len(Trim$(strInputData$)) > (GRID_VALINPUTLEN% - 1) Then
        fncCheckInputData$ = ERROR_STRINGS$                   ' 小数点以下設定なし/入力桁数４桁以上エラー
        Exit Function
    End If
    '
    ' HEX判定
    If intHex% <> 0 Then
        strInputData$ = Right$(String$(GRID_VALINPUTLEN% - 1, "0") & strInputData$, GRID_VALINPUTLEN%)
    End If
    '
    ' 入力文字チェック
    For intCounter% = 1 To Len(strInputData$)
        '
        strCheckStr$ = Mid$(strInputData$, intCounter%, 1)
        '
        ' BCD/16判定
        If intHex% = 0 Then
            '
            ' BCD
            If InStr(CHECK_STR10, strCheckStr$) = 0 Then
                If (intCounter% = 1) And (strCheckStr$ = "-") Then
                    If Len(strInputData$) = 1 Then
                        fncCheckInputData$ = ERROR_STRINGS       ' 入力文字エラー
                        Exit Function
                    End If
                Else
                    '
                    fncCheckInputData$ = ERROR_STRINGS       ' 入力文字エラー
                    Exit Function
                    '
                End If
            End If
            '
        Else
            ' 16
            If InStr(CHECK_STR16, strCheckStr$) = 0 Then
                '
                fncCheckInputData$ = ERROR_STRINGS           ' 入力文字エラー
                Exit Function
                '
            End If
            '
        End If
        '
        ' 小文字判定
        intAscii% = Asc(strCheckStr$)
        If intAscii% >= 97 And intAscii% <= 102 Then
            ' 小文字→大文字変換
            intAscii% = intAscii% - 32
            strCheckStr$ = Chr$(intAscii%)
            '
        End If
        '
        fncCheckInputData$ = fncCheckInputData$ & strCheckStr$
        '
    Next intCounter%
    '
    ' 小数点判定
    If intDigit% <> 0 Then
        '
        curCheckNo@ = CCur(fncCheckInputData$)                  ' 数値化
        '
        blnMi = False
        If 0 > curCheckNo@ Then
            curCheckNo@ = curCheckNo@ * -1
            blnMi = True
        End If
        lngInteger& = Fix(curCheckNo@)                          ' 整数部抽出
        curDecimal@ = curCheckNo@ - lngInteger&                 ' 小数部抽出
        '
        ' 整数部有効/無効判定
        If lngInteger& = 0 Then
            strInteger$ = "0"                                   ' 整数部設定(無効)
        Else
            strInteger$ = Trim$(CStr(lngInteger&))              ' 整数部設定(有効)
        End If
        '
        strDecimal$ = Trim$(Mid$(CStr(curDecimal@), 3))         ' 小数部設定
        '
        ' 小数部桁数判定
        If Len(strDecimal$) > intDigit% Then
            fncCheckInputData$ = ERROR_STRINGS                  ' 小数部桁オーバーフロー
            Exit Function
        Else
            ' 整数部桁判定
            If Len(strInteger$) > GRID_VALINPUTLEN% - intDigit% Then
                fncCheckInputData$ = ERROR_STRINGS              ' 整数部桁オーバーフロー
                Exit Function
            End If
            '
            ' 小数部'0'フィル
            strDecimal$ = Left$(strDecimal$ & String$(intDigit%, "0"), intDigit%)
            '
        End If
        '
        If Len(strInteger$) > intDigit% Then
            fncCheckInputData$ = Left$(strInteger$, Len(strInteger$) - intDigit%) & "." & Right$(strInteger$, intDigit%)
        Else
            fncCheckInputData$ = "0." & Right$(String(intDigit%, "0") & strInteger$, intDigit%)
        End If
        If blnMi Then
            fncCheckInputData$ = "-" & fncCheckInputData$
        End If
        '
    Else
        '
        ' 整数項目に小数が入力されている場合の判定
        If InStr(fncCheckInputData$, ".") <> 0 Then
            '
            fncCheckInputData$ = ERROR_STRINGS                  ' 小数部桁数エラー
            Exit Function
            '
        End If
        ' HEX判定
        If intHex% <> 0 Then
            lngInteger& = CLng("&H0" & fncCheckInputData$)      ' 変換出来なければError
        Else
            lngInteger& = CLng(fncCheckInputData$)              ' 変換出来なければError
            fncCheckInputData$ = Trim$(CStr(lngInteger&))       ' 整数部設定
        End If
        '
    End If
    
    Exit Function
    '
Err:
    fncCheckInputData$ = ERROR_STRINGS
    Resume ErrExit
    '
ErrExit:
    Exit Function
    '
End Function
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' 関数名：zsubLogStatusWrite
' 機  能：ﾛｸﾞﾌｧｲﾙのｽﾃｰﾀｽに併せてﾋﾞｯﾄをｵﾝ,ｵﾌする
' 引  数：なし
' ---------------------------------------------------------------------------
Private Sub zsubLogStatusWrite()

    Dim lngAddr     As Long
    Dim intAns      As Integer
    Dim intBit      As Integer
    Dim blnAns      As Boolean
    
    Static blnOld   As Boolean
    
    blnAns = GlobalProcedure.GP_LogError
    
    If blnOld <> blnAns Then
        lngAddr& = 1006&
        intBit% = 0
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD)
            If blnAns Then
                .RelayData%(lngAddr&) = m_clsOpal.BitOn%(.RelayData%(lngAddr&), intBit%)
            Else
                .RelayData%(lngAddr&) = m_clsOpal.BitOff%(.RelayData%(lngAddr&), intBit%)
            End If
        End With
        intAns% = fncPLC_DynamicWrite%("", lngAddr&, 1)
        blnOld = blnAns
    End If

End Sub

' ---------------------------------------------------------------------------
' 関数名：zfunSetLaserData
' 機  能：ﾚｰｻﾞｰﾃﾞｰﾀ(電流,速度,時間)をﾊﾞｯﾁﾃﾞｰﾀに保存する
' 引  数：Integer         : ﾊﾞｯﾁ番号
' 　  　：Integer         : ｽﾛｯﾄ番号
' 　  　：StringListClass : ﾃﾞｰﾀ格納ﾘｽﾄ
' 戻り値：Long            : 結果 , 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Private Function zfunSetLaserData(ByVal intBatNum As Integer, ByVal intSlotNum As Integer, ByRef pList As StringListClass) As Long

    Dim lngRet  As Long
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet& = -1
    
    If pList Is Nothing Then
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    If pList.Count& <> 4 Then
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    With g_typBatData(intBatNum%).typWafer(intSlotNum%)
        ' 呼び出し元で既に使用しているﾊﾞｯﾁ番号,ｽﾛｯﾄ番号なのでここではcheckしない
        .strLaserCurrent$ = pList.Strings$(0)
        .strLaserSpeed$ = pList.Strings$(1)
        .strLaserTime$ = pList.Strings$(2)
        .strLaserFrequency$ = pList.Strings$(3)
    End With
    
    lngRet& = 0
    
ExitFunc:
    On Error GoTo 0
    zfunSetLaserData& = lngRet&
End Function
'
' ---------------------------------------------------------------------------
' 関数名：zfunSetLaserName
' 機  能：ﾚｰｻﾞｰﾌｧｲﾙ名をﾊﾞｯﾁﾃﾞｰﾀに保存する
' 引  数：Integer         : ﾊﾞｯﾁ番号
' 　  　：Integer         : ｽﾛｯﾄ番号
' 　  　：StringListClass : ﾃﾞｰﾀ格納ﾘｽﾄ
' 戻り値：Long            : 結果 , 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Private Function zfunSetLaserName(ByVal intBatNum As Integer, ByVal intSlotNum As Integer, ByVal strFileName As String) As Long

    Dim lngRet      As Long
    Dim intCount    As Integer
    Dim intPos      As Integer
    Dim strData     As String
    Dim pWork       As New StringListClass
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet& = -1
    
    If strFileName$ = "" Then
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    With g_typBatData(intBatNum%).typWafer(intSlotNum%)
        ' 呼び出し元で既に使用しているﾊﾞｯﾁ番号,ｽﾛｯﾄ番号なのでここではcheckしない
        If False Then
            ' ﾌﾙﾊﾟｽで保存する?
            strData$ = strFileName$                         ' パス付
        Else
            Call pWork.Clear
            pWork.Delimiter$ = "\"
            pWork.CommaText$ = strFileName$                 ' パス付
            intCount% = pWork.Count&
            If 0 < intCount% Then
                ' "\"有り
                intPos% = intCount% - 1
            Else
                ' "\"無し
                intPos% = 0
            End If
            strData$ = pWork.Strings$(intPos%)               ' 拡張子付
            If 6 < Len(strData$) Then
                strData$ = Left(strData$, Len(strData$) - 6) ' 拡張子無(右4文字(+CrLf)を除外する)
            End If
        End If
        '
        .strLaserFilename$ = strData$
    End With
    
    lngRet& = 0
    
ExitFunc:
    On Error GoTo 0
    zfunSetLaserName& = lngRet&
End Function

' ---------------------------------------------------------------------------
' 関数名：fncConvWaferStatus
' 機  能：ｳｪﾊｽﾃｰﾀｽをﾛｸﾞ用に切り替える
' 引  数：Integer         : ﾊﾞｯﾁ番号
' 　  　：Integer         : ｽﾛｯﾄ番号
' 　  　：StringListClass : ﾃﾞｰﾀ格納ﾘｽﾄ
' 戻り値：Long            : 結果 , 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Public Function fncConvWaferStatus(ByVal lngStatus As Long, _
                                   ByRef strEndData As String) As Long

    Dim blnComp     As Boolean
    Dim intAns      As Integer
    Dim lngRet      As Long
    Dim lngCheck    As Long
    Dim lngWait     As Long
    Dim strWork     As String
    
    Const INT_VOID   As Integer = 0 ' Unprocessed, invalid
    Const INT_COMP   As Integer = 1 ' Processing successful completion
    Const INT_CANCEL As Integer = 2 ' Processing cancellation
    Const INT_FORCE  As Integer = 3 ' Continue processing
    
    lngRet& = -1
    strWork$ = ""
    blnComp = True


    ' 空き
    lngCheck& = 0: lngWait& = &H10
    GoSub BitCheck
    
    ' Qrｺｰﾄﾞ処理完了ﾋﾞｯﾄのｾｯﾄ
    lngCheck& = (lngStatus& And &HF00&): lngWait& = &H100
    GoSub BitCheck

    ' ﾋﾟｰﾙ処理完了ﾋﾞｯﾄのｾｯﾄ
    lngCheck& = (lngStatus& And &HF00000): lngWait& = &H100000
    GoSub BitCheck

    ' 処理完了ﾋﾞｯﾄのｾｯﾄ
    If blnComp Then
        ' 正常終了(続行,ｷｬﾝｾﾙﾋﾞｯﾄが無効)
        strWork$ = strWork$ & CStr(INT_COMP%)
    Else
        ' 異常終了(続行,ｷｬﾝｾﾙﾋﾞｯﾄが有効)
        strWork$ = strWork$ & CStr(INT_VOID%)
    End If

    strEndData$ = strWork$
    lngRet& = 0

ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog("fncConvWaferStatus", "Ret:[" & lngRet& & "], Status:[" & lngStatus & "]", True)
    End If
    fncConvWaferStatus& = lngRet&
Exit Function

BitCheck:
    
    ' 未処理で初期化する
    intAns% = INT_VOID%
    
    If lngCheck& <> INT_VOID% Then
        ' 有効な処理ｽﾃｰﾀｽを持っていた
        If (lngWait& * 4 And lngCheck&) Then
            ' 処理中止(Cancel)
            intAns% = INT_CANCEL%
            blnComp = False     ' 正常完了ﾌﾗｸﾞを落とす
            
        ElseIf (lngWait& * 2 And lngCheck&) Then
            ' 強制続行(Force)
            intAns% = INT_FORCE%
            blnComp = False     ' 正常完了ﾌﾗｸﾞを落とす
            
        ElseIf (lngWait& * 8 And lngCheck&) Then
            ' 処理成功(Complete)
            intAns% = INT_COMP%
        End If
    End If
    '
    ' ｽﾃｰﾀｽを戻り値用に変換,保存する
    strWork$ = CStr(intAns%) & strWork$
    '
Return
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunGetWaferStatusStr
' 機  能：ﾚｰｻﾞｰﾌｧｲﾙ名をﾊﾞｯﾁﾃﾞｰﾀに保存する
' 引  数：Long    : ﾊﾞｯﾁ番号
' 　  　：Integer : 取得結果
' 　  　：String  : 結果文字列
' ---------------------------------------------------------------------------
Private Sub zsubGetWaferStatusStr(ByVal lngEndData As Long, _
                                  ByVal intPos As Integer, _
                                  ByRef strResult As String)
    Dim strRet  As String
    Dim blnAns  As Boolean
    Dim intAns  As Integer
    
    strRet$ = ""
    
    blnAns = m_clsOpal.LBitGet(lngEndData&, intPos%)

    If Not blnAns Then
        ' ﾌﾗｸﾞ:ｵﾌ
        Exit Sub
    End If
    
    ' 英語文?列
    If intPos% = 0 Then
        strRet$ = "Process Complete."
    ElseIf intPos% = 1 Then
        strRet$ = "Wafer center pos NG."
    ElseIf intPos% = 2 Then
        strRet$ = "QR code read fail."
    ElseIf intPos% = 3 Then
        strRet$ = "Peel start pos NG."
    End If
    
    If strRet$ <> "" Then
        If strResult$ = "" Then
            strResult$ = strRet$
        Else
            strResult$ = strResult$ & "_" & strRet$
        End If
    End If
    
End Sub
'
' ﾀｰﾝﾃｰﾌﾞﾙの回転状態取得
Public Function fncGetTableDir(Optional ByVal blnOldValue As Boolean = False) As Boolean

    Dim blnRet              As Boolean
    Dim intWord             As Integer
    Dim lngPlcAddr          As Long

    blnRet = False
    
    lngPlcAddr& = 1535&
    
    If blnOldValue Then
        intWord% = SysMelsecResponseData_Old(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    Else
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    End If
    
    If 0 < intWord% Then
        blnRet = True
    End If
    
    fncGetTableDir = blnRet
    
End Function
'----------------------------------------------------------------------------

' Del. 2015/11/19 by Y.Tanabe ***>
'' PeelGap読取要求検出
'Private Function zfunGetPeelGap(Optional ByVal blnOldValue As Boolean = False) As Boolean
'
'    Dim lngPlcAddr          As Long
'    Dim intWord             As Integer
'    Dim intBit              As Integer
'
'    lngPlcAddr& = 1510&
'    intBit% = &H8&
'
'    If blnOldValue Then
'        intWord% = SysMelsecResponseData_Old(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
'    Else
'        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
'    End If
'    If (intWord% And intBit%) <> 0 Then
'        zfunGetPeelGap = True
'    Else
'        zfunGetPeelGap = False
'    End If
'
'End Function
' <***

Public Function fncGet2CasMode() As Boolean

    fncGet2CasMode = True
    
End Function

Private Function zfunGetOnlineStatus() As String

    Dim strRet          As String
    Dim enmOpe          As E_SessionOperateStatus
    Dim enmLine         As E_HostLineStatus
    Dim enmCtrl         As E_HostControlStatus
    Dim enmEstablish    As E_EstablishControlState
    strRet$ = UCase$("Off-line")
        
    If Not (g_clsSemiControl.SessionCtrl Is Nothing) Then
    
        enmOpe = g_clsSemiControl.SessionCtrl.Status_Operate
        enmLine = g_clsSemiControl.Status_HostLine
        enmCtrl = g_clsSemiControl.Status_HostCtrl
        enmEstablish = g_clsSemiControl.Status_Establish
        
        If E_EstablishControlState.eecs_Comp = enmEstablish Or E_EstablishControlState.eecs_Wait = enmEstablish Then
'        If E_EstablishControlState.eecs_Comp = enmEstablish Then
            
            If E_SessionOperateStatus.esm_Start = enmOpe Then
                If enmLine = E_HostLineStatus.ehls_EqOffLine Then
                    ' ?置ｵﾌﾗｲ?
                    strRet$ = UCase$("Equipment Off-line")
                        
                ElseIf enmLine = E_HostLineStatus.ehls_HostOffLine Then
                    ' Hostｵﾌﾗｲ?
                    strRet$ = UCase$("Host Off-line")
                        
                ElseIf enmLine = E_HostLineStatus.ehls_AttemptOnLine Then
                    ' Attemptｵﾝﾗｲ?
                    strRet$ = UCase$("Attempt On-line")
                        
                ElseIf enmLine = E_HostLineStatus.ehls_AttemptChange Then
                    ' 切り替え?
                    strRet$ = UCase$("Mode changing now ...")
                Else

                    ' ｵﾝﾗｲ?
                    If enmCtrl = E_HostControlStatus.ehcs_ModeLocal Then
                        ' ﾛｰｶﾙ
                        strRet$ = UCase$("On-line Local")
                    ElseIf enmCtrl = E_HostControlStatus.ehcs_ModeRemote Then
                        ' ﾘﾓｰﾄ
                        strRet$ = UCase$("On-line Remote")
                    Else
                        ' 切り替え?
                        strRet$ = UCase$("Mode changing now ...")
                    End If
                End If
            End If
                
        Else
            strRet$ = UCase$("Not Connected")
        End If

    End If
    
    zfunGetOnlineStatus$ = strRet$

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncUpdateWaferParam
' 機  能：ﾊﾟﾗﾒｰﾀ番号,個別ﾊﾟﾗﾒｰﾀｱｲﾃﾑ更新時のｳｪﾊ関連ﾊﾟﾗﾒｰﾀ更新関数
' 引  数：なし
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncUpdateWaferParam() As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim intLp   As Integer
    Dim intMax  As Integer
    Dim intVal  As Integer
    Dim intWork As Integer
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet& = -1
    
    With g_typSystemParam.typWaferMax
        
        ' ｶｾｯﾄ毎の設定項目を更新
        intMax% = .intPortCount%
        intLp% = 1
        Do While intLp% <= intMax%
            
            ' ｳｪﾊ最大枚数
            intWork% = fncGetMaxWafer%(intLp%)
            If intWork% = 13 Or intWork% = 25 Then
                .intMaxWafer%(intLp% - 1) = intWork%
            Else
                lngRet& = -2
                GoTo ExitFunc
            End If
            
            intLp% = intLp% + 1
        Loop
        
        ' 2ｶｾｯﾄ時のｶｾｯﾄﾓｰﾄﾞの取得
        intWork% = fncGetCasMode
        intVal = .intOneWayMode + 1
        If Not (intWork% = 1 Or intWork% = 2) Then
            lngRet& = -3
            GoTo ExitFunc
        End If
        If intVal% <> intWork% Then
            .intOneWayMode% = intWork% - 1
        End If
        
    End With
    
    lngRet& = 0

ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog("fncUpdateWaferParam", "Ret:[" & lngRet& & "]", True)
    End If
    On Error GoTo 0
    fncUpdateWaferParam& = lngRet&
End Function














'''''
'''''
'''''
'''''Private Function zfunLotStartEventCtrl()
'''''
'''''    Dim intPortMax  As Integer
'''''    Dim intLp       As Integer
'''''
'''''    intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
'''''    For intLp% = 1 To intPortMax%
'''''        ' ｽﾃｰﾀｽ信号ﾁｪｯｸ
'''''        Call zsubCheckStartDat(intLp%)
'''''
'''''        ' キャリアID読み取り
'''''        Call CarrierIDRead_Sequence(intLp%)
'''''
'''''        ' マッピング
'''''        Call Mapping_Sequence(intLp%)
'''''    Next intLp%
'''''
'''''    For intLp% = 1 To intPortMax%
'''''        ' 着工ステップ管理
'''''        Call CarrierIn_Sequence(intLp%)
'''''
'''''        ' 着工データ書込
'''''        Call zfunSetStartSignal(intLp%)
'''''    Next intLp%
'''''
'''''End Function
'''''
'''''








' ---------------------------------------------------------------------------
' 関数名：zfunLotStartEventCtrl
' 機  能：ﾛｯﾄｽﾀｰﾄｲﾍﾞﾝﾄの管理を行う
' 引  数：なし
' ---------------------------------------------------------------------------
Private Function zfunLotStartEventCtrl()

    Dim intPortMax  As Integer
    Dim intLp       As Integer
        
    intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
    For intLp% = 1 To intPortMax%
        ' ｽﾃｰﾀｽ信号ﾁｪｯｸ
        Call zsubCheckStartDat(intLp%)
        
        ' キャリアID読み取り
        Call CarrierIDRead_Sequence(intLp%)
        
        ' マッピング
        Call Mapping_Sequence(intLp%)
    Next intLp%
        
'    For intLp% = 1 To intPortMax%
'        ' 着工ステップ管理
'        Call CarrierIn_Sequence(intLp%)
'
'        ' 着工データ書込
'        Call zfunSetStartSignal(intLp%)
'    Next intLp%
    
    ''''''''''''''''''''''''''''''''''''''''
    
    
    Dim FlagWrite As Boolean
    
    
    Dim intWord         As Integer
    Dim intWord0         As Integer
    Dim intWord1         As Integer
    
    Dim intBit              As Integer
    
    Dim strComMsg As String
    Dim lngPC_Addr As Long
    Dim lngReadCount As Long
    Dim Iret As Integer
    Dim intNextNo As Integer
        
'    intWord0% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(1501 And &H1)
'    intWord1% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(1501 And &H2)
'
'    FlagWrite = False
'
'
'    If intWord0% = 0 And intWord1% = 0 Then
'        FlagWrite = True
'    End If
        
        
' LP1       R18000 - 18029
' LP2       R18030 - 18059
        
'
'
' strComMsg$ = "D1501read"
'lngPC_Addr& = 1501&
' lngReadCount& = 1
'Iret% = fncPLC_DynamicRead(strComMsg$, lngPC_Addr&, lngReadCount&)
'
''         intWord0% = Iret% And &H1
''         intWord1% = Iret% And &H2
'


        FlagWrite = False

        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(1501)


        intWord0% = intWord% And &H1
        intWord1% = intWord% And &H2

'        intNextNo = 0

        If intWord0% = 0 And intWord1% = 0 Then
            FlagWrite = True

'        ElseIf intWord0% <> 0 And intWord1% = 0 Then        '''  LP1:run  LP2:standby
'            intNextNo = 2
'        ElseIf intWord0% = 0 And intWord1% <> 0 Then        '''  LP1:standby  LP2:run
'            intNextNo = 1
        End If


'        g_OKno = g_OKno
        
    For intLp% = 1 To intPortMax%
    
'        If FlagWrite Then
        
            ' ?工ステップ管?
            Call CarrierIn_Sequence(intLp%)                 ''' write to R18000 / R18030
            
            
'''
'''            lngPcAddr& = DEF_PC_REQ_ADDR + CLng((intCJIndex% - 1) * DEF_SLOT_PROC_AREA_MAX)  ' R18000～
'''            ' <***
'''            lngCount& = CLng(DEF_SLOT_PROC_AREA_MAX)
'''            intRet% = fncPLC_DynamicWrite(strComMsg$, lngPcAddr&, lngCount&, enumMelsecDevice.emdDeviceR)
'''            If intRet% <> 0 Then
'''            blnResult = False
'''            GoTo ExitFunc
'''            End If

            
            
            
        
            
            ' ?工データ??
            Call zfunSetStartSignal(intLp%)
            
            
'        End If
            
'''
''''
''''            ''''''''''''
''''            '''''''''''''
''''            If intNextNo = 1 Then
'''''                intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(1001)
'''''                intWord0% = intWord% Or &H1
'''''
''''                strComMsg$ = "D1001.0 on trigger LP1"
''''
''''                lngPC_Addr& = 1001&
''''                lngReadCount& = 1
''''                 intBit% = &H1
''''                With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
''''                    .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
''''                End With
''''                Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
''''
''''
''''            ElseIf intNextNo = 2 Then
'''''                intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(1001)
'''''                intWord0% = intWord% Or &H2
'''''
''''
''''                strComMsg$ = "D1001.1 on trigger LP1"
''''
''''                lngPC_Addr& = 1001&
''''                lngReadCount& = 1
''''                 intBit% = &H2
''''                With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
''''                    .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
''''                End With
''''                Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
''''
''''            End If
'''
'''
'''
'''        End If
        
        
    Next intLp%
    
    
    
End Function

' HSOT未接続の時IP Address を取得する
Public Function GetRemoteIPAddress(ByRef strIP As String) As Boolean

    GetRemoteIPAddress = False
    
    If g_typSystemParam.typFunction.intHsmsSuport% = 0 Then
        Exit Function
    End If
    
    If Not g_typSystemParam.typeHostIp.blnGetAutoIpAddress Then
        Exit Function
    End If
    
    ' パソコン名を指定し、IP Address を取得する
    strIP$ = GetIpAddress(g_typSystemParam.typeHostIp.strHostPCName$)
    If strIP$ = "" Then
        Exit Function
    End If
    
    GetRemoteIPAddress = True

End Function

' 有効なローカルIPアドレスを全て取得する
Private Function GetIPAddressList(ByRef pList As StringListClass, Optional ByVal blnFlag As Boolean = False, Optional ByVal lngHndl As Long = 0) As Long
    Dim intIndex            As Integer
    Dim lngHndlSession      As Long
    Dim lngRet              As Long
    Dim strIpList           As String
    Dim strList             As String

    strIpList$ = Space(1024)
    
    If blnFlag Then
        lngHndlSession& = lngHndl&
    Else
        lngRet& = HciSessionLibraryStart(lngHndlSession&)
    End If
        
    lngRet& = HcislGetValidateLocalIP(lngHndlSession&, 1024&, strIpList$)

    If lngRet& = DEF_HCI_RESULT_SUCCESS Then
        Call pList.Clear
        intIndex% = InStr(1, strIpList$, vbNullChar)
        strList$ = Left$(strIpList$, intIndex% - 1)

        pList.CommaText$ = strList$
    End If
    
    If Not blnFlag Then
        lngRet& = HciSessionLibraryEnd(lngHndlSession&)
    End If

    GetIPAddressList& = lngRet&

End Function

' 自パソコンのIP アドレスを取得する
Public Function GetLocalIpAddress(ByRef strIP As String, Optional ByVal blnFlag As Boolean = False, Optional ByVal lngHndl As Long = 0) As Boolean
    
    Dim Lp1         As Long
    Dim lngRet      As Long
    Dim pList       As New StringListClass
    
    GetLocalIpAddress = False
        
    If blnFlag Then
        lngRet& = GetIPAddressList(pList, True, lngHndl&)
    Else
        lngRet& = GetIPAddressList(pList)
    End If
    
    If lngRet& <> 0 Then
        Exit Function
    End If

    strIP$ = ""
    
    For Lp1& = 0 To pList.Count - 1
        Select Case pList.Strings(Lp1&)
        Case g_typSystemParam.typLaserPort.strIpAddress$
            ' レーザーIP
            
        Case g_typSystemParam.typPLC.strIpAddress$
            ' Melsec IP
            
        Case "127.0.0.1"
            If m_clsOpal.CheckIdeMode Then
                ' ﾃﾞﾊﾞｯｸﾞ時のみHost用 LocalIPとして許可(内部ﾙｰﾌﾟﾊﾞｯｸ)
                strIP$ = pList.Strings(Lp1&)
                GetLocalIpAddress = True
                Exit For
            End If
        
        Case Else
            ' Host用 LocalIP
            strIP$ = pList.Strings(Lp1&)
            GetLocalIpAddress = True
            Exit For
        End Select
    Next Lp1&

End Function

' ---------------------------------------------------------------------------
' 関数名：Get_ChangedEcidList
' 機  能：変更されたｱｲﾃﾑのEcid収集を行う
' 引  数：StringListClass : ｲﾍﾞﾝﾄｽﾀｯｸのｲﾝﾃﾞｯｸｽ
' 　  　：Boolean         : 一括登録ﾌﾗｸﾞ
' ---------------------------------------------------------------------------
Public Function Get_ChangedEcidList(ByRef pItemList As StringListClass, ByRef pList As StringListClass, ByVal blnOnce As Boolean) As Long
    Dim intFileMax      As Integer
    Dim Lp1             As Long
    Dim Lp2             As Long
    Dim lngRet          As Long
    Dim lngFileMax      As Long
    Dim lngItemMax      As Long
    Dim lngUnitCount    As Long
    Dim lngAns          As Long
    Dim strLine         As String
    Dim pUnit           As EcidUnit

    Const PARAM_ID As String = "01,"
    Const TIMER_ID As String = "02,"
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet& = -1
    Call pList.Clear
    
    ' パラメータデータを一括でCopy or Delete された
    If blnOnce Then
        Call pItemList.Clear
        lngFileMax& = CLng(g_typParamListIndex.typParameterIndex.intFileMaxCount%)
        
        ' パラメータファイル「Text\Parameter\*.txt」を検索する
        For Lp1& = 1 To lngFileMax&
        
            ' アイテムを検索する
            lngItemMax& = UBound(g_typParamListText.typParameterText, 2)
            For Lp2& = 1 To lngItemMax&
            
                With g_typParamListText.typParameterText(Lp1&, Lp2&)
                    If .strAt$ <> "@" And .intSetLAddr <> 0 Then
                        strLine$ = PARAM_ID$ & Format(Lp1&, "00") & "," & Format(Lp2&, "0000")
                        ' 登録済みの全てのﾊﾟﾗﾒｰﾀｱｲﾃﾑをｾｯﾄ
                        Call pItemList.Add&(strLine$)
                    End If
                End With
            Next Lp2&
        Next Lp1&
        
        ' タイムーファイル「Text\Timer\*.txt」を検索する
        lngFileMax& = g_typParamListIndex.typTimerIndex.intFileMaxCount%
        For Lp1& = 1 To lngFileMax&
        
            ' アイテムを検索する
            lngItemMax& = UBound(g_typParamListText.typParameterText, 2)
            For Lp2& = 1 To lngItemMax&
            
                With g_typParamListText.typParameterText(Lp1&, Lp2&)
                    If .strAt$ <> "@" And .intSetLAddr <> 0 Then
                        strLine$ = TIMER_ID$ & Format(Lp1&, "00") & "," & Format(Lp2&, "0000")
                        ' 登録済みの全てのﾀｲﾏｰｱｲﾃﾑをｾｯﾄ
                        Call pItemList.Add&(strLine$)
                    End If
                End With
                
            Next Lp2&
        Next Lp1&
        
    End If
    
    ' ECIDの定義アイテムで検索
    lngUnitCount& = g_clsEcidFolder.UnitCount&
    For Lp1& = 0 To lngUnitCount& - 1
    
        Set pUnit = g_clsEcidFolder.UnitByIndex(Lp1&)
        
        If Not (pUnit Is Nothing) Then
        
            '  PLCﾊﾟﾗﾒｰﾀｴﾘｱ
            If pUnit.enmArea = E_EcidAreaType.eeat_PlcParam Then
                strLine$ = PARAM_ID$ & Format(pUnit.lngGroup& + 1, "00") & "," & Format(pUnit.lngDeviceNo&, "0000")
                
                lngAns& = pItemList.SearchStrings&(strLine$, True, 1)
                If lngAns& >= 0 Then
                    Call pList.Add&(pUnit.strECID$)
                End If
            
            '  PLCﾀｲﾏｰｴﾘｱ
            ElseIf pUnit.enmArea = E_EcidAreaType.eeat_PlcTimer Then
                strLine$ = TIMER_ID$ & Format(pUnit.lngGroup& + 1, "00") & "," & Format(pUnit.lngDeviceNo&, "0000")
                
                lngAns& = pItemList.SearchStrings&(strLine$, True, 1)
                If lngAns& >= 0 Then
                    Call pList.Add&(pUnit.strECID$)
                End If
            End If
        
        End If
        
        Set pUnit = Nothing
        
    Next Lp1&
        
    lngRet& = 0
    
ExitFunc:
    On Error GoTo 0
    Set pItemList = Nothing
    Get_ChangedEcidList = lngRet&

End Function

' ---------------------------------------------------------------------------
' 関数名：SetHostEvent_MessageReconnition
' 機  能：ホストメッセージ確認イベント
' 引  数：なし
' ---------------------------------------------------------------------------
Public Sub SetHostEvent_MessageReconnition()

    ' メッセージ確認報告
    Call g_clsEventCtrl.HostEvent_MessageRecognition

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetAccessModeChange
' 機  能：アクセスﾓｰﾄﾞを変更する
' 引  数：Integer : ポート番号
'       ：Boolean : True=Auto ,Flase=Manua;
' 戻り値：Integer : 変更結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SetAccessModeChange(ByVal intPortNo As Integer, _
                                    ByVal bFlag As Boolean) As Boolean
    
    Dim blnRet              As Boolean
    Dim intBit              As Integer
    Dim Iret                As Integer
    Dim lngAddr             As Long
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim lngPosKind          As Long
    Dim strComMsg           As String
    Dim typHSMSSystemParam  As HSMSSystemParamType
    
    If intPortNo% < 1 Or intPortNo% > g_typSystemParam.typWaferMax.intPortCount% Then
        Exit Function
    End If
    
    blnRet = False
    
    lngPC_Addr& = 1012&
    lngReadCount& = 1&
    intBit% = &H2
    strComMsg$ = "Access Mode"
    
    lngPosKind = CLng(g_typSystemParam.typLoadPort(intPortNo%).intPosKind)
    lngAddr& = lngPC_Addr& + lngPosKind&
    
    If bFlag Then

        ' Change To Auto
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
        End With
        
    Else

        ' Change To Manual
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) And (Not (intBit%))
        End With
        
    End If
    
    Iret% = fncPLC_DynamicWrite(strComMsg$, lngAddr&, lngReadCount&)

'    Call GetHostSystemDataType(typHSMSSystemParam)    'steven 20170816 del

    If Iret% = 0 Then
        Call GetHostSystemDataType(typHSMSSystemParam)    'steven 20170816
        'steven 20170810
        If bFlag Then
            '                        Call Set_AccessModeState(intPortNo%, E_AccessModeState.AccessModeAuto)
            typHSMSSystemParam.intInitPortMode(intPortNo%) = CInt(E_AccessModeState.AccessModeAuto)
        
        Else
            '                        Call Set_AccessModeState(intPortNo%, E_AccessModeState.AccessModeManual)
            typHSMSSystemParam.intInitPortMode(intPortNo%) = CInt(E_AccessModeState.AccessModeManual)
        
        End If

        g_lngChkAscModeOK(intPortNo) = 1  'WaitPLC Change ok
        
        
        blnRet = True
        Call PutHostSystemDataType(typHSMSSystemParam, True)    'steven 20170816
    End If
    
    ' ホストデータ保存
'    Call PutHostSystemDataType(typHSMSSystemParam, True)    'steven 20170816 del
    
    
    SetAccessModeChange = blnRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetRFIDModeChange
' 機  能：RFID使用状態を変更する
' 引  数：Integer : ポート番号
'       ：Boolean : 使用/未使用
' 戻り値：Integer : 変更結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SetRFIDModeChange(ByVal intPortNo As Integer, ByVal bFlag As Boolean) As Boolean
    
    Dim blnRet              As Boolean
    Dim intBit              As Integer
    Dim Iret                As Integer
    Dim lngAddr             As Long
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim lngPosKind          As Long
    Dim strComMsg           As String
    Dim typHSMSSystemParam  As HSMSSystemParamType

    If intPortNo% < 1 Or intPortNo% > g_typSystemParam.typWaferMax.intPortCount% Then
        Exit Function
    End If

    blnRet = False

    lngPC_Addr& = 1012&
    lngReadCount& = 2&
    intBit% = &H1
    strComMsg$ = "RFID Mode"
    
    lngPosKind& = CLng(g_typSystemParam.typLoadPort(intPortNo%).intPosKind)
    lngAddr& = lngPC_Addr& + lngPosKind&
    
    If bFlag Then
        ' Change To Use
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) Or intBit%
        End With
        
    Else
        ' Change To Unuse
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngAddr&) = .RelayData%(lngAddr&) And (Not (intBit%))
        End With
        
    End If
    
    Iret% = fncPLC_DynamicWrite(strComMsg$, lngAddr&, lngReadCount&)

    Call GetHostSystemDataType(typHSMSSystemParam)
    
    If Iret% = 0 Then
        If bFlag Then
            Call Set_RFIDState(intPortNo%, E_RFIDState.Use)
            typHSMSSystemParam.intInitRFIDMode(intPortNo%) = 1
        Else
            Call Set_RFIDState(intPortNo%, E_RFIDState.Unuse)
            typHSMSSystemParam.intInitRFIDMode(intPortNo%) = 0
        End If
        blnRet = True
    End If
    
    ' ホストデータ保存
    Call PutHostSystemDataType(typHSMSSystemParam, True)

    SetRFIDModeChange = blnRet

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncGetPortStatus
' 機  能：ロードポートのステータスを取得する
' 引  数：Integer : ポート番号
' 戻り値：Integer : ポートステータス
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncGetPortBitStatus(ByVal intPortNum As Integer) As Integer
    Dim intStatus       As Integer
    Dim lngPlcAddr      As Long
    
    ' ポートステータス読み取り開始アドレス
    If 1 <= intPortNum% And intPortNum% <= 4 Then
        lngPlcAddr& = 1504& + CLng(intPortNum - 1)
        
    ElseIf 5 <= intPortNum% And intPortNum% <= 6 Then
        lngPlcAddr& = 1528& + CLng(intPortNum - 5)
    End If
    
    intStatus% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    fncGetPortBitStatus = intStatus%

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncGetPortBitStatus2
' 機  能：ロードポートのステータスを取得する
' 引  数：Integer : ポート番号
' 戻り値：Integer : ポートステータス
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncGetPortBitStatus2(ByVal intPortNum As Integer) As Integer
    Dim intStatus       As Integer
    Dim lngPlcAddr      As Long
    
    ' ポートステータス読み取り開始アドレス
    lngPlcAddr& = 1512& + CLng(intPortNum - 1)
    
    intStatus% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    fncGetPortBitStatus2 = intStatus%

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncGetLotCancel
' 機  能：ロットキャンセルステータスを取得する
' 引  数：Integer : 搬入グループ番号
' 戻り値：Boolean : ポートステータスﾌﾗｸﾞ結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncGetLotCancel(ByVal intGroupNum As Integer) As Boolean
    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim intBit              As Integer

    lngPlcAddr& = 1501&
    If intGroupNum = 2 Then
        intBit% = &H200
    Else
        intBit% = &H100
    End If

    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    
    fncGetLotCancel = (intWord% And intBit%)

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncSetRFIDReadResult
' 機  能：RFID読み取り結果を設定する
' 引  数：Integer : ポート番号
'       ：Boolean : 読み取り結果
' 戻り値：Boolean : 結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncSetRFIDReadResult(ByVal intPortNum As Integer, _
                                     ByVal blnReadNG As Boolean, _
                                     Optional ByVal blnHostMatchingNG As Boolean = False) As Integer
    Dim blnRet              As Boolean
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim Iret                As Integer
    Dim intBitOff           As Integer
    Dim lngPosKind          As Long
    Dim strComMsg           As String
    
    blnRet = True
    
    lngPosKind& = CLng(g_typSystemParam.typLoadPort(intPortNum%).intPosKind)
    lngPC_Addr& = 1012& + lngPosKind&
    lngReadCount& = 1
    
    intBitOff% = &H4 Or &H8 Or &H10
    If blnReadNG Then
        intBit% = &H8
    ElseIf blnHostMatchingNG Then
        intBit% = &H10
    Else
        intBit% = &H4
    End If
    
    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
        ' Bit ON
        .RelayData%(lngPC_Addr&) = (.RelayData%(lngPC_Addr&) And (Not intBitOff)) Or intBit%
    End With
    
    strComMsg$ = "fncSetRFIDReadResult"
    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
    
    fncSetRFIDReadResult = Iret%
    
    ' allen 20210816
    Dim strLog As String
    Dim strStepMsg As String
    Dim strList As String
    strList = "D1012_Port1/H4_OK/H8_NG/H10_HNG," ' 20230828 allen add
    strLog = strList & "@@@ RFID : D" & lngPC_Addr & ", H" & intBit% & ", " ' & fncSetRFIDReadResult ' 20230309
    strStepMsg$ = CStr(fncGetMelsecData_Word(lngPC_Addr&))
    
    Call zsubLog(strLog$, strStepMsg$)
    
End Function

Public Function fncGetRFIDResultNG(ByVal intPortNum As Integer) As Boolean
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim lngPcAddr           As Long
    Dim lngPosKind          As Long

    lngPosKind& = CLng(g_typSystemParam.typLoadPort(intPortNum%).intPosKind)
    lngPcAddr& = 1012& + lngPosKind&
    intBit = &H8
    
    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPcAddr&)
    If (intWord% And intBit%) <> 0 Then
        fncGetRFIDResultNG = True
    Else
        fncGetRFIDResultNG = False
    End If
    
End Function

Public Function fncGetRFIDResultClearComp(ByVal intPortNum As Integer) As Boolean
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim lngPcAddr           As Long
    Dim lngPosKind          As Long

    lngPosKind& = CLng(g_typSystemParam.typLoadPort(intPortNum%).intPosKind)
    lngPcAddr& = 1012& + lngPosKind&
    intBit = &H4 Or &H8 & &H10
    
    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPcAddr&)
    If (intWord% And intBit%) = 0 Then
        fncGetRFIDResultClearComp = True
    Else
        fncGetRFIDResultClearComp = False
    End If
    
End Function
'----------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncResetRFIDReadResult
' 機  能：RFID読み取り結果をクリアする
' 引  数：Integer : ポート番号
' 戻り値：Boolean : 結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncResetRFIDReadResult(ByVal intPortNum As Integer) As Boolean
    Dim blnRet              As Boolean
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim Iret                As Integer
    Dim lngPosKind          As Long
    Dim strComMsg           As String
    
    blnRet = True
    
    lngPosKind& = CLng(g_typSystemParam.typLoadPort(intPortNum%).intPosKind)
    lngPC_Addr& = 1012& + lngPosKind&
    lngReadCount& = 1
    intBit% = &H4 Or &H8 Or &H10
    
    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
        ' Bit ON
        .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not intBit%)
    End With
    
    strComMsg$ = "fncSetRFIDReadResult"
    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
    
    fncResetRFIDReadResult = (Iret% = 0)

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncGetPortProEnd
' 機  能：ポートの着工完了状態を取得する
' 引  数：Integer : ポート番号
' 戻り値：Boolean : 着工中状態
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncGetPortProEnd(ByVal intPortNum As Integer) As Boolean
    Dim Lp1         As Integer
    Dim intPortMax  As Integer
    Dim intIndex    As Integer
    Dim ingGroupNum As Integer
    Dim intPortNo   As Integer
    
    intIndex% = 1
    intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
    For Lp1% = 1 To intPortMax%
        ingGroupNum% = g_typSystemParam.typLoadPort(Lp1%).intPortGroup%
        intPortNo% = g_typSystemParam.typLoadPort(Lp1%).intPortNum%
        If intPortNo% = intPortNum% Then
            intIndex% = ingGroupNum%
        End If
    Next Lp1%
    
    fncGetPortProEnd = fncGetProEnd(intIndex%)
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetInfoIDList
' 機  能：キャリア内の全スロットのWaferIDを取得する
' 引  数：Integer : ポート番号
'       ：Integer : バッチ番号
'       ：String  : WaferID一覧
'       ：String  : PPID一覧
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub GetInfoIDList(ByVal intLDNum As Integer, _
                         ByVal intBatchNum As Integer, _
                         ByRef strWaferID() As String, _
                         ByRef strPPID() As String)
                         
    Dim Lp1             As Integer
    Dim intBatNo        As Integer
    Dim intWaferMax     As Integer
    Dim lngPC_Addr      As Long
    
    intWaferMax% = g_typSystemParam.typWaferMax.intMaxWafer(intLDNum% - 1)
    ReDim strWaferID(1 To intWaferMax%)
    ReDim strPPID(1 To intWaferMax%)
    
    If (0 < intBatchNum%) And (intBatchNum% <= MDEF_BAT_MAX%) Then
        ' Wafer IDを取得する
        For Lp1% = 1 To intWaferMax%
            strWaferID(Lp1%) = g_typBatData(intBatchNum).typWafer(Lp1%).strWaferID$
            strPPID(Lp1%) = g_typBatData(intBatchNum).typWafer(Lp1%).strRecipeID$
        Next Lp1%
        
    End If

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncGetProStartReq
' 機  能：新規着工要求中かどうか判定する
' 引  数：Integer : ポート番号
' 戻り値：Boolean : 状態
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncGetProStartReq(ByVal intPortNum As Integer) As Boolean
    Dim intBit          As Integer
    Dim intWord         As Integer
    Dim lngPC_Addr      As Long
    Dim blnRequest      As Boolean
    Dim blnRet          As Boolean
    
    If (intPortNum% Mod 2) = 1 Then
        intBit% = &H1
        blnRequest = g_typWriteReq.blnStart1Req
    Else
        intBit% = &H2
        blnRequest = g_typWriteReq.blnStart2Req
    End If
    
    lngPC_Addr& = 1001&
    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPC_Addr&)
    blnRet = (intWord% And intBit%)

    fncGetProStartReq = blnRet Or blnRequest
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncResetProStartReq
' 機  能：新規着工要求をOffする
' 引  数：Integer : ポート番号
' 戻り値：Boolean : 状態
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncResetProStartReq(ByVal intPortNum As Integer) As Boolean
    
    Dim intRet          As Integer
    Dim intBit          As Integer
    Dim lngPC_Addr      As Long
    Dim lngCount        As Long
    Dim strComMsg       As String
    
    If (intPortNum% Mod 2) = 1 Then
        intBit% = &H1
        g_typWriteReq.blnStart1Req = False
    Else
        intBit% = &H2
        g_typWriteReq.blnStart2Req = False
    End If
    lngPC_Addr& = 1001&

    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
        ' Bit OFF
        .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not intBit%)
    End With
    
    strComMsg$ = "fncResetProStartReq"
    lngCount& = 1
    intRet = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngCount&)

    fncResetProStartReq = (intRet% = 0)
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncGetLotCancelReq
' 機  能：LotCancel要求中かどうか判定する
' 引  数：Integer : ポート番号
' 戻り値：Boolean : 状態
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncGetLotCancelReq(ByVal intPortNum As Integer) As Boolean
    Dim intBit          As Integer
    Dim intWord         As Integer
    Dim lngPC_Addr      As Long
    Dim blnRequest      As Boolean
    Dim blnRet          As Boolean
    
    If (intPortNum% Mod 2) = 1 Then
        intBit% = &H40
        blnRequest = g_typWriteReq.blnCancel1Req
    Else
        intBit% = &H80
        blnRequest = g_typWriteReq.blnCancel2Req
    End If
    
    lngPC_Addr& = 1001&
    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPC_Addr&)
    blnRet = (intWord% And intBit%)

    fncGetLotCancelReq = blnRet Or blnRequest
    
End Function

' 指定したキャリアIDがポートキャリアIDと一致しているかどうか判定する
Public Function Check_CarrierID(ByVal strLDCarrierID As String, ByRef intBatchNum As Integer) As Integer
    Dim Lp1                 As Integer
    Dim intMax              As Integer
    Dim intPortNum          As Integer
    Dim intPortKind         As Integer
    Dim intLDPortNum        As Integer

    intLDPortNum% = 0
    
    If strLDCarrierID$ <> "" Then
        intMax% = g_typSystemParam.typWaferMax.intPortCount
        For Lp1% = 1 To intMax%
            intPortNum% = g_typSystemParam.typLoadPort(Lp1%).intPortNum%
            intPortKind% = g_typSystemParam.typLoadPort(Lp1%).intPortKind%
            
            If intPortKind% = CInt(E_PortKind.LoadPort) Then
                If strLDCarrierID$ = Trim$(Get_PortCarrierID(intPortNum%)) Then
                    intBatchNum% = GetCarrierBatchNumber(intPortNum%)
                    intLDPortNum% = intPortNum%
                    Exit For
                End If
            End If
        Next Lp1%
    End If
    
    Check_CarrierID = intLDPortNum%
    
End Function

' キャリアIDからポート番号を取得する
Public Function GetPortNumber(ByVal strCarrierID As String) As Integer
    Dim Lp1                 As Integer
    Dim intMax              As Integer
    Dim intPortNum          As Integer
    Dim intNum              As Integer

    intPortNum% = 0
    
    If strCarrierID$ <> "" Then
        intMax% = g_typSystemParam.typWaferMax.intPortCount
        For Lp1% = 1 To intMax%
            intNum% = g_typSystemParam.typLoadPort(Lp1%).intPortNum%
            
            If strCarrierID = Trim$(Get_PortCarrierID(intNum%)) Then
                intPortNum% = intNum%
                Exit For
            End If
        Next Lp1%
    End If
    
    GetPortNumber = intPortNum%

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：IsExists_PortNum
' 機  能：指定した番号がポート番号として正しいかどうか判定する
' 引  数：Long    : ポート番号
' 戻り値：Boolean : True:正常
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function IsExists_PortNum(ByVal lngPortNum As Long) As Boolean
    Dim blnRet          As Boolean
    Dim lngPortMax      As Long

    lngPortMax& = CLng(g_typSystemParam.typWaferMax.intPortCount%)
    
    Select Case lngPortNum&
    ' ポート番号
    Case 1 To lngPortMax&
        blnRet = True
        
    ' ポート番号異常
    Case Else
        blnRet = False
        
    End Select
    
    IsExists_PortNum = blnRet

End Function

Public Function IsCarrierIDNoState(ByVal intPortNum As Integer) As Boolean
    Dim blnRet              As Boolean

    blnRet = False

    If Get_CarrierIDStatus(intPortNum%) = E_CarrierIDStatus.NoState Then
        ' キャリアデータ確認完了
        blnRet = True
    End If

    IsCarrierIDNoState = blnRet

End Function

Public Function IsCarrierIDNotRead(ByVal intPortNum As Integer) As Boolean
    Dim blnRet              As Boolean

    blnRet = False

    If Get_CarrierIDStatus(intPortNum%) = E_CarrierIDStatus.ID_NotRead Then
        ' キャリアデータ確認完了
        blnRet = True
    End If
    
    IsCarrierIDNotRead = blnRet
    
End Function

Public Function IsCarrierIDWaitingForHost(ByVal intPortNum As Integer) As Boolean
    Dim blnRet              As Boolean

    blnRet = False

    If Get_CarrierIDStatus(intPortNum%) = E_CarrierIDStatus.WaitingForHost Then
        ' キャリアデータ確認完了
        blnRet = True
    End If
    
    IsCarrierIDWaitingForHost = blnRet
    
End Function

Public Function IsCarrierIDVerificationFailed(ByVal intPortNum As Integer) As Boolean
    Dim blnRet              As Boolean

    blnRet = False

    If Get_CarrierIDStatus(intPortNum%) = E_CarrierIDStatus.ID_VerificationFailed Then
        ' キャリアデータ確認完了
        blnRet = True
    End If
    
    IsCarrierIDVerificationFailed = blnRet
    
End Function

' キャリアIDの照合が完了しているかどうか判定する
Public Function IsCarrierIDReadComp(ByVal intPortNum As Integer) As Boolean
    Dim blnRet              As Boolean

    blnRet = False

    If Get_CarrierIDStatus(intPortNum%) = E_CarrierIDStatus.ID_VerificationOK Then
        ' キャリアデータ確認完了
        blnRet = True
    End If
    
    IsCarrierIDReadComp = blnRet
    
End Function

' マッピング状態がNoStateかどうか判定する
Public Function IsSlotMapNoState(ByVal intPortNum As Integer) As Boolean
    Dim blnRet              As Boolean

    blnRet = False

    If Get_SlotMapState(intPortNum%) = E_SlotMapState.NoState Then
        blnRet = True
    End If

    IsSlotMapNoState = blnRet

End Function

' マッピング状態がNotReadかどうか判定する
Public Function IsSlotMapNotRead(ByVal intPortNum As Integer) As Boolean
    Dim blnRet              As Boolean

    blnRet = False

    If Get_SlotMapState(intPortNum%) = E_SlotMapState.SlotMap_NotRead Then
        blnRet = True
    End If

    IsSlotMapNotRead = blnRet

End Function

' マッピング状態がVerification OKかどうか判定する
Public Function IsSlotMapVerificationOK(ByVal intPortNum As Integer) As Boolean
    Dim blnRet              As Boolean

    blnRet = False

    If Get_SlotMapState(intPortNum%) = E_SlotMapState.SlotMap_VerificationOK Then
        ' キャリアデータ確認完了
        blnRet = True
    End If
    
    IsSlotMapVerificationOK = blnRet
    
End Function

' マッピング状態がVerification Failedかどうか判定する
Public Function IsSlotMapVerificationFailed(ByVal intPortNum As Integer) As Boolean
    Dim blnRet              As Boolean

    blnRet = False

    If Get_SlotMapState(intPortNum%) = E_SlotMapState.SlotMap_VerificationFailed Then
        ' キャリアデータ確認完了
        blnRet = True
    End If
    
    IsSlotMapVerificationFailed = blnRet
    
End Function

' マッピング状態がNotRead状態かどうか判定する
Public Function IsSlotMappingNotRead(ByVal intLotNum As Integer) As Boolean
    Dim blnRet              As Boolean

    blnRet = False

    If Get_SlotMapState(intLotNum%) = E_SlotMapState.SlotMap_NotRead Then
        ' キャリアデータ確認完了
        blnRet = True
    End If
    
    IsSlotMappingNotRead = blnRet
    
End Function

' キャリアID読み取りシーケンス
Private Sub CarrierIDRead_Sequence(ByVal intPortNum As Integer)
    Dim blnRet              As Boolean
    Dim blnError            As Boolean
    Dim blnNewBatch         As Boolean
    Dim intSeqStep          As Integer
    Dim Lp1                 As Integer
    Dim intLotNum           As Integer
    Dim intBatchNum         As Integer
    Dim intPortKind         As Integer
    Dim lngAns              As Long
    Dim lngRet              As Long
    Dim strLog              As String
    Dim strCarrierID        As String
    Dim strStepMsg          As String
    Dim strRecvData()       As String
    Dim eStackStatus        As enumRFIDBufferStatus
    Dim eErrStatus          As enumRFIDErrorStatus
    Dim buf    As String ' 20200206
    'Dim buf(0 To 32)     As String ' 20200206
    strLog$ = "CarrierIDRead_Sequence"
    
    intLotNum% = g_typSystemParam.typLoadPort(intPortNum%).intPortGroup%
    intPortKind% = g_typSystemParam.typLoadPort(intPortNum%).intPortKind%

    intSeqStep% = m_intIDReadSeqStep(intPortNum%)

    Select Case intSeqStep%

            ' [キ??ア有無判定]
        Case 0

            ' キ??ア?り
            If Get_PortCarrierOn(intPortNum%) Then

                ' MIC On
                If Get_MIC(intPortNum%) Then
                    If IsCarrierIDNoState(intPortNum%) Then
                        intSeqStep% = 1     ' Determine the presence/absence of RFID reading
                        strStepMsg$ = "Determine the presence/absence of RFID reading"
                    End If
                End If
        
                ' キ??アなし
            Else

                If Get_PortCarrierID(intPortNum%) <> "" Then
                    ' キ??アIDク?ア
                    Call Set_PortCarrierID(intPortNum%, "")
                End If
            
                m_intCarrBatchNum(intPortNum%) = 0
            End If

            ' [RFID読み取り有無判定]
        Case 1

            ' RFID 使用判定を行う
            If Get_RFIDState(intPortNum%) = E_RFIDState.Use Then

                ' PLCからRFID読み取り要?が?るか判定する
                If intPortNum% < 3 Then ' 20200206 omron
                    If Get_RFIDReadReq(intPortNum%) Then ' 20200206 original code
                        intSeqStep% = 11        ' RFID read request wait
                        strStepMsg$ = "RFID read request wait"

                    Else

                        ' MIC Off 判定
                        If Not Get_MIC(intPortNum%) Then
                            intSeqStep% = 98        'To clear ID reading result
                            strStepMsg$ = "To clear ID reading result"
                        End If
                    End If

                Else 'NPort
'                    Call RRFIDIni ' 20200206
'
'''                    If OpenNport(intPortNum% - 2) Then
                        intSeqStep% = 11        ' RFID read request wait
                        strStepMsg$ = "RFID read request wait"
'''                    Else
'''                        ' MIC Off 判定
'''                        If Not Get_MIC(intPortNum%) Then
'''                            intSeqStep% = 98        'To clear ID reading result
'''                            strStepMsg$ = "To clear ID reading result"
'''                        End If
                    End If


            Else

                    If CheckExecuteEnabled(eCarrierIDInput&) Then
                        If fncGetFormLoaded("InputCarrierIDForm") Then
                            Load frmInputCarrierID
                        End If

                        frmInputCarrierID.Show , frmMonitorMain
                
                        intSeqStep% = 51        ' ID状態判定へ
                        strStepMsg$ = "Waiting for Carrier ID input"
                    End If
                End If

                ' [RFID 読み取り要?待ち]
            Case 11

                '''
                ''' GUI 11 -> ｭnｨDﾅｪ?\FID
                '''
                ' ID Reader へ読み取りコマ?ドを?信する(Page1のみ)
                ' 20200206 NPort_RFID--
                If intPortNum% < 3 Then
                    blnRet = fncRFIDRead(intPortNum%, m_RFIDStack(intPortNum%), &H1)   '  20200206original code
                Else
                    NPort_RFID(intPortNum% - 2) = "" ' 0230309
                    If ReadRFIDReq(intPortNum% - 2) Then   ' 20200206
                        blnRet = True
'                        Debug.Print blnRet
                        
                    End If
                End If

                ' 20200206 NPort_RFID--
                ' 読み取りコマ?ド?信OK
                If blnRet Then
                    intSeqStep% = 12    ' Wait for RFID reading result
                    strStepMsg$ = "Wait for RFID reading result"

                    ' 読み取りコマ?ド?信失敗
                Else
                    ' データなしをセットする
                    strCarrierID$ = ""
                    Call Set_PortCarrierID(intPortNum%, strCarrierID$)
                
                    ' 読取エ?ーをセットする
                    Call Set_PortCarrierIDReadErr(intPortNum%, True)
                    Call g_clsEventCtrl.HostEvent_CarrierIDReadFail(intPortNum%) ' 20200206 new
                    ' 20230912 allen add
'                    strCarrierID$ = ""
                    Call Create_CarrierObject(intPortNum%, E_CarrierIDStatus.ID_VerificationFailed, strCarrierID$)
                    ' オ??イ???ート
                    If IsOnlineRemoteState() Then
                        intSeqStep% = 51    ' ID status determination
                        strStepMsg$ = "ID status determination"
                
                        ' オフ?イ? or オ??イ??ーカ?
                    Else
                        intSeqStep% = 31    ' To ID Recovery screen display
                        strStepMsg$ = "To ID Recovery screen display"
                    End If
                End If

                ' [RFID 読み取り?果待ち]
            Case 12
    
                '''
                ''' GUI ｱｵｦｬ RFID ﾅｪｨ嶹ｲｪG
                '''
                If intPortNum% < 3 Then ' Omron
                    '''
                    ''' GUI ｱｵｦｬ RFID ﾅｪｨ嶹ｲｪG
                    '''
        
                    ' キ??アIDの読み取りが完了したかどうか判定する
                    blnRet = fncRFIDReadIDGet(intPortNum%, m_RFIDStack(intPortNum%), blnError, strRecvData(), eStackStatus, eErrStatus)



                    If Not blnRet And (eStackStatus = enumRFIDBufferStatus.erbRecvWait) Then ' original code (･､｣･[)

        

                    ElseIf blnRet And (eStackStatus = enumRFIDBufferStatus.erbRecvComp) Then ' original code

                        ' データ正常受信完了
                        strCarrierID$ = ""

                        For Lp1% = 1 To UBound(strRecvData)
                            strCarrierID$ = strCarrierID$ & strRecvData(Lp1%)
                        Next Lp1%
                        
                        ' キ??アオブジェクトを生成する
                        If IsOnlineRemoteState Then
                            Call Create_CarrierObject(intPortNum%, E_CarrierIDStatus.WaitingForHost, strCarrierID$)
                        Else
                            Call Create_CarrierObject(intPortNum%, E_CarrierIDStatus.ID_VerificationOK, strCarrierID$)
                        End If
            
                        intSeqStep% = 51    ' ID状態判定へ
                        strStepMsg$ = "The operator ID is successfully read and the ID status is determined."
                        Call Set_PortCarrierID(intPortNum%, strCarrierID$) ' 20200206 original code
                        ' データ受信失敗
                    ElseIf blnError Or (eErrStatus > enumRFIDBufferStatus.erbErrorCode) Then    ' 20200206 original code

                        ' データなしをセットする
                        Call Set_PortCarrierID(intPortNum%, "")

                        ' PLCへ読み取りNG通知
                        lngAns& = fncSetRFIDReadResult(intPortNum%, True)

                        If lngAns& = 0 Then
                            ' キ??アID読取異常イベ?ト報?
                            '                Call g_clsEventCtrl.HostEvent_CarrierIDReadFail(intPortNum%)
                            Call Set_PortCarrierIDReadErr(intPortNum%, True)

                            ' オ??イ???ート
                            If IsOnlineRemoteState Then
                                intSeqStep% = 51    ' ID状態判定へ
                                strStepMsg$ = "Wait for the carrier ID to read NG, ID status is determined"
    
                                ' オ??イ??ーカ? or オフ?イ?
                            Else
                                intSeqStep% = 31    ' ID?カバ?ー画面表示へ
                                strStepMsg$ = "ID recovery screen display"
                            End If

                        Else
                            Call zsubLog(strLog$, "fncSetRFIDReadResult-NG, Ans:[" & lngAns& & "], CarrierNum:[" & intPortNum% & "]", True)
            
                            ' MIC Off 判定
                            If Not Get_MIC(intPortNum) Then
                                intSeqStep% = 98        ' ID 読み取り?果ク?アへ
                                strStepMsg$ = "MIC Off ID read result clear"
                            End If
                
                        End If
    
                        ' MIC Off 判定
                    ElseIf Not Get_MIC(intPortNum) Then
                        intSeqStep% = 98        ' ID 読み取り?果ク?アへ
                        strStepMsg$ = "MIC Off ID read result clear"
                    End If

                Else ' Nport
         
                    ' キ??アIDの読み取りが完了したかどうか判定する
                    '        blnRet = fncRFIDReadIDGet(intPortNum%, m_RFIDStack(intPortNum%), blnError, strRecvData(), eStackStatus, eErrStatus)
                    blnRet = GetRFID(intPortNum% - 2) '(portRFID) 20200206
                    ' データ受信待ち
                    '        If Not blnRet And (eStackStatus = enumRFIDBufferStatus.erbRecvWait) Then ' original code (･､｣･[)
                    ' 受信完了または受信失敗待ち
        
                    ' データ正常受信完了
                    '        ElseIf blnRet And (eStackStatus = enumRFIDBufferStatus.erbRecvComp) Then ' original code
                    If blnRet Then   ' 20200206 read ok
                        ' データ正常受信完了
                        ''            'strCarrierID$ = ""
                        ''            For Lp1% = 1 To UBound(strRecvData)
                        ''                strCarrierID$ = strCarrierID$ & strRecvData(Lp1%)
                        ''            Next Lp1%
                        strCarrierID$ = NPort_RFID(intPortNum% - 2) ' 20200206
                        
                        ' キ??アオブジェクトを生成する
                        If IsOnlineRemoteState Then
                            Call Create_CarrierObject(intPortNum%, E_CarrierIDStatus.WaitingForHost, strCarrierID$)
                        Else
                            Call Create_CarrierObject(intPortNum%, E_CarrierIDStatus.ID_VerificationOK, strCarrierID$)
                        End If
            
                        intSeqStep% = 51    ' ID状態判定へ
                        strStepMsg$ = "The operator ID is successfully read and the ID status is determined."
                        Call Set_PortCarrierID(intPortNum%, strCarrierID$) ' 20200206
                        ' データ受信失敗
                        '            ElseIf blnError Or (eErrStatus > enumRFIDBufferStatus.erbErrorCode) Then    ' 20200206 original code
                    ElseIf Not blnRet Then ' 20200206 read ng
                        ' データなしをセットする
                        Call Set_PortCarrierID(intPortNum%, "")

                        ' PLCへ読み取りNG通知
                        lngAns& = fncSetRFIDReadResult(intPortNum%, True)   ' ｻﾝｭnｪ`ｷN

                        If lngAns& = 0 Then
                            ' キ??アID読取異常イベ?ト報?
                            '                Call g_clsEventCtrl.HostEvent_CarrierIDReadFail(intPortNum%)
                            Call Set_PortCarrierIDReadErr(intPortNum%, True)

                            ' オ??イ???ート
                            If IsOnlineRemoteState Then
                                intSeqStep% = 51    ' ID状態判定へ
                                strStepMsg$ = "Wait for the carrier ID to read NG, ID status is determined"
    
                                ' オ??イ??ーカ? or オフ?イ?
                            Else
                                intSeqStep% = 31    ' ID?カバ?ー画面表示へ
                                strStepMsg$ = "ID recovery screen display"
                            End If

                        Else
                            Call zsubLog(strLog$, "fncSetRFIDReadResult-NG, Ans:[" & lngAns& & "], CarrierNum:[" & intPortNum% & "]", True)
            
                            ' MIC Off 判定
                            If Not Get_MIC(intPortNum) Then
                                intSeqStep% = 98        ' ID 読み取り?果ク?アへ
                                strStepMsg$ = "MIC Off ID read result clear"
                            End If
                
                        End If
    
                        ' MIC Off 判定
                    ElseIf Not Get_MIC(intPortNum) Then
                        intSeqStep% = 98        ' ID 読み取り?果ク?アへ
                        strStepMsg$ = "MIC Off ID read result clear"
                    End If
                End If

                ' [ID?カバ?ー画面表示]
            Case 31

                ' ?カバ?ー画面を表示する
                If CheckExecuteEnabled(eCarrierIDInput&) Then
                    Call CarrierIDRecoveryFormShow(intPortNum%)
                    intSeqStep% = 32     ' ?カバ?ー?作へ
                    strStepMsg$ = "Waiting for recovery operation"
                End If

                ' [?カバ?ー?作]
            Case 32

                ' OKボタ?選択?
                If ptyCarrierIDRecoveryMode(intPortNum%) = LID_ERROR_OK Then
                    ' ?カバ?ー画面Hide判定を行う
                    Call CarrierIDRecoveryFormHide(intPortNum%)
            
                    ' OKボタ??下?にセットされたキ??アIDを取得する
                    strCarrierID$ = Get_PortCarrierID(intPortNum%)
                    ' キ??アオブジェクトを生成する
                    Call Create_CarrierObject(intPortNum%, E_CarrierIDStatus.ID_VerificationOK, strCarrierID$)
            
                    intSeqStep% = 51     ' ID状態判定へ
                    strStepMsg$ = "Confirm button selection, ID status determination"

                    ' Cancelボタ?選択?
                ElseIf ptyCarrierIDRecoveryMode(intPortNum%) = LID_ERROR_CANCEL Then
                    Call CarrierIDRecoveryFormHide(intPortNum%)
            
                    ' キ??アオブジェクトを生成する
                    strCarrierID$ = ""
                    Call Create_CarrierObject(intPortNum%, E_CarrierIDStatus.ID_VerificationFailed, strCarrierID$)
            
                    intSeqStep% = 71     ' キ??アキ??セ?指示へ
                    strStepMsg$ = "Cancel button to select carrier command"

                    ' Retryボタ?選択?
                ElseIf ptyCarrierIDRecoveryMode(intPortNum%) = LID_ERROR_RETRY Then
                    Call CarrierIDRecoveryFormHide(intPortNum%)

                    ' ID読み取り?果ク?ア
                    blnRet = fncResetRFIDReadResult(intPortNum%)

                    If blnRet Then
            
                        intSeqStep% = 11     ' RFID 読み取り要?待ちへ
                        strStepMsg$ = "Retry button and choose to wait for an RFID read request"
                    Else
                        Call zsubLog(strLog$, "fncResetRFIDReadResult, Ans:[" & lngAns& & "], CarrierNum:[" & intPortNum% & "]", True)
                    End If

                Else

                    ' キ??ア在荷判定を行う
                    If Not Get_MIC(intPortNum%) Then
                        ' ?カバ?ー画面消?
                        Call CarrierIDRecoveryFormHide(intPortNum%)

                        intSeqStep% = 98        ' ID 読み取り?果ク?アへ
                        strStepMsg$ = "MIC Off ID read result clear"
                    End If
                End If

                ' [ID状態判定]
            Case 51

                ' ID Verification OK 状態かどうか判定する
                If IsCarrierIDReadComp(intPortNum%) Then
'                    RFID_Step6(intPortNum%) = True ' allen 20210825
                    intSeqStep% = 61        ' キ??アバッチ番?設定へ
                    strStepMsg$ = "Carrier ID normal carrier batch number setting"

                    ' ID Verification Failed 状態かどうか判定する
                ElseIf IsCarrierIDVerificationFailed(intPortNum%) Then

                    ' PLCへMatching NG通知
                    lngAns& = fncSetRFIDReadResult(intPortNum%, False, True)

                    If lngAns& = 0 Then
                        intSeqStep% = 71        ' キ??アキ??セ?指示へ
                        strStepMsg$ = "ID failed carrier cancel instruction"
            
                    Else

                        If Not Get_MIC(intPortNum%) Then
                            intSeqStep% = 98        ' ID 読み取り?果ク?アへ
                            strStepMsg$ = "MIC Off ID read result clear"
                        End If
                    End If
            
                ElseIf Not Get_MIC(intPortNum%) Then
                    intSeqStep% = 98        ' ID 読み取り?果ク?アへ
                    strStepMsg$ = "MIC Off ID read result clear"
                End If

                ' [キ??アバッチ番?設定]
            Case 61
                ' キ??アに?り?てるバッチ番?を取得する
                intBatchNum% = fncGetStartCarrierBatchNo(intPortNum%, blnNewBatch)
        
                If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then

                    ' バッチデータを?期化する
                    If blnNewBatch Then
                        Call InitBatchData(intBatchNum%)
                    End If
        
                    ' キ??アにバッチ番?を設定する
                    blnRet = fncSetStartBatNo(intBatchNum%, intPortNum%)

                    If blnRet Then
                        ' ｷｬﾘｱのﾊﾞｯﾁ番?を格納する
                        m_intCarrBatchNum(intPortNum%) = intBatchNum%
                
                        If intPortKind% = CInt(E_PortKind.LoadPort) Then
                            g_typBatData(intBatchNum%).intLPNum% = intPortNum%
                            g_typBatData(intBatchNum%).strLoadingCarrierID$ = Get_PortCarrierID(intPortNum%)
                    
                        ElseIf intPortKind% = CInt(E_PortKind.UnloadPort) Then
                            g_typBatData(intBatchNum%).intUPNum% = intPortNum%
                            g_typBatData(intBatchNum%).strUnloadingCarrierID$ = Get_PortCarrierID(intPortNum%)
                
                        ElseIf intPortKind% = CInt(E_PortKind.GlassUnloadPort) Then
                            g_typBatData(intBatchNum%).intGUPNum% = intPortNum%
                            g_typBatData(intBatchNum%).strGlassULDCarrierID$ = Get_PortCarrierID(intPortNum%)
                        End If
                
                        Call subBatDataWrite(DEFP_BAT_DATA$, intBatchNum%)
            
                        intSeqStep% = 62        'Reading completion notification
                        strStepMsg$ = "Reading completion notification"
                    Else
                        ' Error Log
                        Call zsubLog(strLog$, "fncSetStartBatNo Error : BatNo:[" & intBatchNum% & "], LotNo:[" & intPortNum% & "]", True)
                    End If
            
                Else
                    ' Error Log
                    Call zsubLog(strLog$, "fncGetStartCarrierBatchNo Error : BatNo:[" & intBatchNum% & "], LotNo:[" & intPortNum% & "]", True)
                End If
                
                ' [読み取り完了通知]
            Case 62
                ' PLCへ読み取り完了通知
                lngAns& = fncSetRFIDReadResult(intPortNum%, False)

                If lngAns& = 0 Then
                    intSeqStep% = 98        ' ID 読み取り?果ク?アへ
                    strStepMsg$ = "ID OK clear reading result"
        
                ElseIf Not Get_MIC(intPortNum%) Then
                    intSeqStep% = 98        ' ID 読み取り?果ク?アへ
                    strStepMsg$ = "MIC Off ID Read result clear"
                End If

                ' [キ??アキ??セ?指示]
            Case 71

                ' キ??アキ??セ?指示を通知する
                If fncSetCarrierCancelReq(intPortNum%, True) Then
                    intSeqStep% = 72    ' Carrier cancellation start determination
                    strStepMsg$ = "Carrier cancellation start determination"
                End If

                ' [キ??アキ??セ?開始判定]
            Case 72

                ' キ??アキ??セ?開始判定を行う
                If Get_CarrierCancel(intPortNum%) Then

                    ' キ??アキ??セ?指示を解?する
                    If fncSetCarrierCancelReq(intPortNum%, False) Then

                        ' オ??イ?
                        If IsOnlineState() Then
                            ' キ??アキ??セ?イベ?ト報?
                            Call g_clsEventCtrl.HostEvent_CarrierCancel(intPortNum%, intBatchNum%)
                        End If
    
                        intSeqStep% = 98    ' ID 読み取り?果ク?アへ
                        strStepMsg$ = "ID reading result clear"
                    End If
        
                    ' Carrier Off
                ElseIf Get_PortCarrierOff(intPortNum%) Then
                    intSeqStep% = 98    ' ID 読み取り?果ク?アへ
                    strStepMsg$ = "ID reading result clear"
                End If

                ' ID 読み取り?果ク?ア
            Case 98

                ' ID 読み取り要?Off判定
                If Not Get_RFIDReadReq(intPortNum%) Then
                    ' ID読み取り?果ク?ア
                    blnRet = fncResetRFIDReadResult(intPortNum%)

                    If blnRet Then
                        intSeqStep% = 99    'End processing
                        strStepMsg$ = "End processing"
                    Else
                        Call zsubLog(strLog$, "fncResetRFIDReadResult, Ans:[" & lngAns& & "], CarrierNum:[" & intPortNum% & "]", True)
                    End If
                End If

                ' 終了??
            Case 99

                If Get_PortCarrierOff(intPortNum%) Then
                    ' 読取エ?ーを?セットする
                    Call Set_PortCarrierIDReadErr(intPortNum%, False)
            
                    If fncSetCarrierCancelReq(intPortNum%, False) Then
                        intSeqStep% = 0     ' initial state
                        strStepMsg$ = "initial state"
                    End If
                End If
        
                ' 手動ク?ア
            Case 9999
                intSeqStep% = 99     ' 終了??へ
                strStepMsg$ = "Manual clear end processing"
        End Select

        If m_intIDReadSeqStep(intPortNum%) <> intSeqStep% Then
            ' ?グに残す
            strStepMsg$ = " :<" & CStr(intPortNum%) & "> :[" & CStr(m_intIDReadSeqStep(intPortNum%)) & "] ---> [" & CStr(intSeqStep%) & "], " & strStepMsg$ & ", Batch Number=" & CStr(intBatchNum%)
            Call zsubLog(strLog$, strStepMsg$)
        End If

        m_intIDReadSeqStep(intPortNum%) = intSeqStep%

    End Sub

' キャリアキャンセルステップへ(Host用)
Public Sub SetCsttirtIDSeq_CancelStep(ByVal intPortNum As Integer)

    m_intIDReadSeqStep(intPortNum%) = 71
    
End Sub

' マッピング動作シーケンス
Private Sub Mapping_Sequence(ByVal intPortNum As Integer)

    Dim blnAns              As Boolean
    Dim intSeqStep          As Integer
    Dim intLotNum           As Integer
    Dim intBatchNum         As Integer
    Dim lngAns              As Long
    Dim strLog              As String
    Dim strStepMsg          As String

    strLog$ = "Mapping_Sequence"
    
    intLotNum% = g_typSystemParam.typLoadPort(intPortNum%).intPortGroup%
    intBatchNum% = GetCarrierBatchNumber(intPortNum%)
    intSeqStep% = m_intMappingSeqStep(intPortNum%)

    ' 20190826 allen add for glass data lose---------------------top
    Select Case intPortNum

        Case 1
            g_lastBatNum1 = intBatchNum%

        Case 2
            g_lastBatNum2 = intBatchNum%
    End Select

    ' 20190826 allen add for glass data lose---------------------down

    Select Case intSeqStep%

            ' [キ??ア有無判定]
        Case 0

            ' キ??ア?り
            If Get_PortCarrierOn(intPortNum%) Then

                ' MIC On
                If Get_MIC(intPortNum%) Then
                    'akliu20200205
                    Call Set_SlotMapState(intPortNum%, E_SlotMapState.SlotMap_NotRead)

                    If IsSlotMapNotRead(intPortNum%) Then
                        intSeqStep% = 1    ' RFID reading completion determination
                        strStepMsg$ = "RFID reading completion determination"
                    End If
                End If
        
                ' キ??アなし
            Else

                If Not IsSlotMapNoState(intPortNum%) Then
                    Call Set_SlotMapState(intPortNum%, E_SlotMapState.NoState)
                End If
            End If
    
            ' [RFID読取完了判定]
        Case 1

            ' RFID読取完了
            If IsCarrierIDReadComp(intPortNum%) Then

                ' ID 読み取りシーケ?スが完了しているか判定する
                If Not Get_RFIDReadReq(intPortNum%) Then
                    If fncGetRFIDResultClearComp(intPortNum%) Then
'                        If RFID_Step6(intPortNum%) = True Then ' allen 20210825
                            intSeqStep% = 2    ' To mapping start request instruction
                            strStepMsg$ = "To mapping start request instruction"
'                            RFID_Step6(intPortNum%) = False ' allen 20210825
'                        End If 'allen 20210825
                    End If
                End If
            End If
        
            ' MIC Off
            If Not Get_MIC(intPortNum%) Then
                intSeqStep% = 99    ' To finish processing
                strStepMsg$ = "To finish processing"
            End If
    
            ' [マッピ?グ開始要?指示]
        Case 2

            ' マッピ?グ開始指示
            If fncSetMappingReq(intPortNum%, True) Then
                intSeqStep% = 3     ' To batch number normality judgment
                strStepMsg$ = "To batch number normality judgment"
            End If
        
            ' [バッチ番?正常判定]
        Case 3

            If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX Then
                intSeqStep% = 4     ' To the mapping start judgment
                strStepMsg$ = "To the mapping start judgment"
            Else

                ' MIC Off
                If Not Get_MIC(intPortNum%) Then
                    intSeqStep% = 99    ' To finish processing
                    strStepMsg$ = "To finish processing"
                End If
            End If
    
            ' [マッピ?グ開始判定]
        Case 4

            ' マッピ?グ?
            If Get_Mapping(intPortNum%) Then

                ' Mapping開始要?をOffする
                If fncSetMappingReq(intPortNum%, False) Then
                    intSeqStep% = 5     ' To mapping result judgment
                    strStepMsg$ = "To mapping result judgment"
                End If
                        
            ElseIf Not Get_MIC(intPortNum%) Then
                intSeqStep% = 99        ' To finish processing
                strStepMsg$ = "MIC Off finish processing"
            End If
    
            ' [マッピ?グ?果判定]
        Case 5

            ' マッピ?グ?果正常 or 異常
            If Get_MappingOK(intPortNum%) Or Get_MappingNG(intPortNum%) Then
        
                ' マッピ?グ?果をセットする
                Call Set_CarrierSlotMap(intPortNum%)
            
                ' オ??イ???ート
                If IsOnlineRemoteState() Then
                    If Get_MappingOK(intPortNum%) Then
                        ' Slot Map Waiting For Host へ移行する
                        Call Set_SlotMapReason(intPortNum%, E_Reason.VerfNeeded)    ' ?証必要
                        Call Set_SlotMapState(intPortNum%, E_SlotMapState.WaitingForHost)
                    
                        intSeqStep% = 11    ' Waiting for host instruction
                        strStepMsg$ = "Waiting for host instruction"
                                
                    Else

                        If IsDoubleCrossSlot(intPortNum%) Then
                            Call Set_SlotMapReason(intPortNum%, E_Reason.ImproperSubstratePosition) ' 不適?な基板位置
                        Else
                            Call Set_SlotMapReason(intPortNum%, E_Reason.ReadFail) ' 読み取り失敗
                        End If

                        ' Slot Map Waiting For Host へ移行する
                        Call Set_SlotMapState(intPortNum%, E_SlotMapState.WaitingForHost)
                    
                        intSeqStep% = 11    ' Waiting for host instruction
                        strStepMsg$ = "Waiting for host instruction(Waiting for Carrier Cancel indication)"
                    End If
                                
                    ' オ??イ??ーカ? or オフ?イ?
                Else

                    ' マッピ?グ?果正常
                    If Get_MappingOK(intPortNum%) Then
                        ' Slot Map Verification OK へ移行する
                        Call Set_SlotMapState(intPortNum%, E_SlotMapState.SlotMap_VerificationOK)
                    
                        ' ウェハー基板オブジェクトを生成する
                        If g_typSystemParam.typLoadPort(intPortNum%).intPortKind = CInt(E_PortKind.LoadPort) Then
                            Call CreateWaferObject_ForLocal(intPortNum%)
                        End If
                    
                        intSeqStep% = 21    ' To mapping successful completion
                        strStepMsg$ = "To mapping successful completion"
                
                        ' マッピ?グ?果異常
                    Else
                        ' Slot Map Verification Failed へ移行する
                        Call Set_SlotMapState(intPortNum%, E_SlotMapState.SlotMap_VerificationFailed)
                    
                        intSeqStep% = 31    ' To carrier cancellation order
                        strStepMsg$ = "LP" & CStr(intPortNum%) & "To carrier cancellation order"
                    End If
                End If
            
            ElseIf Not Get_MIC(intPortNum%) Then
                intSeqStep% = 99        ' To finish processing
                strStepMsg$ = "MIC Off finish processing"
            End If
               
            ' [ホスト指示待ち]  S3F17指示待ち
        Case 11
        
            ' ス?ットマップ?証OK
            If IsSlotMapVerificationOK(intPortNum%) Then
                intSeqStep% = 21        ' Mapping successful completion
                strStepMsg$ = "Mapping successful completion"
    
                ' ス?ットマップ異常
            ElseIf IsSlotMapVerificationFailed(intPortNum%) Then
                ' ス?ットマップ照?異常
                blnAns = fncSetSlotMapMatcingNG(intPortNum%, True)

                If blnAns Then
                    intSeqStep% = 31    ' To carrier cancellation order
                    strStepMsg$ = "Slot map verification abnormal carrier cancellation instruction"
                End If

                ' Carrier Off 判定
            ElseIf Get_PortCarrierOff(intPortNum%) Then
                intSeqStep% = 99        ' To finish processing
                strStepMsg$ = "Carrier Off finish processing"
            End If
        
            ' [マッピ?グ正常完了]
        Case 21

            ' マッピ?グ正常完了を設定する(キ??アアクセスが可能)
            If fncSetMappingAnsOK(intPortNum%, True) Then
        
                lngAns& = zsubSlotInfo&(intPortNum%)

                If lngAns& = 0 Then
                    intSeqStep% = 22        ' Mapping result Normal Off
                    strStepMsg$ = "Mapping result Normal Off"
                Else
                    ' log
                    Call zsubLog(strLog$, "zsubSlotInfo-NG, Ans:[" & lngAns& & "], PortNo :[" & intPortNum% & "]", True)
                
                    ' バッチ番?異常
                    intSeqStep% = 31    ' To carrier cancellation order
                    strStepMsg$ = "Batch number abnormal carrier cancellation instruction"
                End If
            
            End If
        
            ' [マッピ?グ?果正常Off]
        Case 22

            ' マッピ?グ?果正常Off
            If Not Get_MappingOK(intPortNum%) Then

                ' マッピ?グ正常完了をOfする
                If fncSetMappingAnsOK(intPortNum%, False) Then
                    intSeqStep% = 99        ' 終了??へ
                    strStepMsg$ = "Mapping success completion process"
                
                    ' Carrier Off 判定
                ElseIf Get_PortCarrierOff(intPortNum%) Then
                    intSeqStep% = 99        ' To finish processing
                    strStepMsg$ = "Carrier Off finish processing"
                End If
            
                ' Carrier Off 判定
            ElseIf Get_PortCarrierOff(intPortNum%) Then
                intSeqStep% = 99        ' To finish processing
                strStepMsg$ = "Carrier Off finish processing"
            End If
    
            ' [キ??アキ??セ?指示]
        Case 31

            ' キ??アキ??セ?指示を通知する
            If fncSetCarrierCancelReq(intPortNum%, True) Then
                intSeqStep% = 32    ' Begin judgment on the carrier
                strStepMsg$ = "Begin judgment on the carrier"
            End If

            '------------------billy 0515-----------------------
            If intPortNum% = 3 Or intPortNum% = 4 Then
                Call fncSetCarrierCancelReq1(intPortNum%, True)
                '            Call WriteTxt2(Format(Now(), "yyyy-mm-dd-hh:nn:ss") & " Case 31 intSeqStep2% = 32")
            End If

            '------------------billy 0515-----------------------

            ' [キ??アキ??セ?開始判定]
        Case 32

            ' キ??アキ??セ?開始判定を行う
            If Get_CarrierCancel(intPortNum%) Then

                ' キ??アキ??セ?指示を解?する
                If fncSetCarrierCancelReq(intPortNum%, False) Then

                    ' オ??イ?
                    If IsOnlineState() Then
                        ' キ??アキ??セ?イベ?ト報?
                        Call g_clsEventCtrl.HostEvent_CarrierCancel(intPortNum%, intBatchNum%)
                    End If
                
                    intSeqStep% = 99    ' To finish processing
                    strStepMsg$ = "Carrier cancellation finish processing"
                End If
                        
                ' Carrier Off 判定
            ElseIf Get_PortCarrierOff(intPortNum%) Then
                intSeqStep% = 99    ' To finish processing
                strStepMsg$ = "Carrier Off finish processing"
            End If

            ' 終了??
        Case 99

            If Get_PortCarrierOff(intPortNum%) Then

                ' Mapping開始要?をOffする
                If fncSetMappingReq(intPortNum%, False) Then

                    ' マッピ?グ正常完了をOffする
                    If fncSetMappingAnsOK(intPortNum%, False) Then

                        ' SlotMap照?異常解?
                        If fncSetSlotMapMatcingNG(intPortNum%, False) Then
                            ' Slot Map No State へ移行する
                            Call Set_SlotMapState(intPortNum%, E_SlotMapState.NoState)
                        
                            intSeqStep% = 0     ' To initial state
                            strStepMsg$ = "initial state"
                        End If
                    End If
                End If
            End If

            '------------------billy 0515-----------------------
            If intPortNum% = 3 Or intPortNum% = 4 Then
                Call fncSetCarrierCancelReq1(intPortNum%, False)
                '            Call WriteTxt2(Format(Now(), "yyyy-mm-dd-hh:nn:ss") & " Case 99 intSeqStep2% = 32")
            End If

            '------------------billy 0515-----------------------
            ' 手動ク?ア
        Case 9999
            intSeqStep% = 99     ' To finish processing
            strStepMsg$ = "Manual clear end processing"
    
    End Select

    If m_intMappingSeqStep(intPortNum%) <> intSeqStep% Then
        ' ?グに残す
        strStepMsg$ = " :<" & CStr(intPortNum%) & "> :[" & CStr(m_intMappingSeqStep(intPortNum%)) & "] ---> [" & CStr(intSeqStep%) & "], " & strStepMsg$ & ", Batch Number= " & CStr(intBatchNum%)
        Call zsubLog(strLog$, strStepMsg$)
    End If

    m_intMappingSeqStep(intPortNum%) = intSeqStep%

End Sub

' キャリアキャンセルステップへ(Host用)
Public Sub SetMappingSeq_CancelStep(ByVal intPortNum As Integer)

    m_intMappingSeqStep(intPortNum%) = 31
    
End Sub

'Carrier loading sequence      ' キャリア搬入シーケンス
Private Sub CarrierIn_Sequence(ByVal intPortNum As Integer)

    Dim intLDNum            As Integer
    Dim intPortKind         As Integer
    Dim intSeqStep          As Integer
    Dim intAns              As Integer
    Dim intBatchNum         As Integer
    Dim intGroupNum         As Integer
    Dim intCJIndex          As Integer
    Dim intIns1SlotNum      As Integer
    Dim intIns2SlotNum      As Integer
    Dim Lp1                 As Integer
    Dim intMax              As Integer
    Dim lngAns              As Long
    Dim blnAns              As Boolean
    Dim strLog              As String
    Dim strErrMsg           As String
    Dim strStepMsg          As String
    Dim strPRJobID          As String

    Call Err.Clear
    On Error GoTo ExitFunc

    strLog$ = "CarrierIn_Sequence"

    intPortKind% = g_typSystemParam.typLoadPort(intPortNum%).intPortKind%
    If intPortKind% <> CInt(E_PortKind.LoadPort) Then
        'Not a loading port     ''' ' 搬入ポートではない
        Exit Sub
    End If

    intBatchNum% = GetCarrierBatchNumber(intPortNum%)
    intGroupNum% = g_typSystemParam.typLoadPort(intPortNum%).intPortGroup%
    intLDNum% = g_typSystemParam.typLoadPort(intPortNum%).intPortNum%
    intSeqStep% = m_intNSeqStep%(intGroupNum%)

    Select Case intSeqStep%
    
    '[Determination of Carrier ID Verification Completion] '''''[ｸ・飆Dｮﾕﾅ遘ｹｦｨｧPﾂ_]      ' [キャリアID照合完了判定]
    
    Case 0
        'Judging under construction or lot cancellation judgment '''ｦbｧPｨMｩﾎｨ峵ﾜｦhｨM､ﾟｶ}ｩl     ' 着工中判定 or ロットキャンセル判定
        If fncGetProStart(intLDNum%) Or fncGetLotCancel(intGroupNum%) Then
            'No treatment   '''､｣ｳBｲz    ' 処理なし
            
        ElseIf intBatchNum% <= 0 And MDEF_BAT_MAX% < intBatchNum% Then
            'Batch number has not been assigned yet   '･ｦｩ|･ｼ､ﾀｰt｡ｧｧ蟶ｹ  '''  ' バッチ番号がまだ割り当てられていない
        
        Else
            'LD side MIC    ''''' ' LD側 MIC
            If Get_MIC(intLDNum%) Then
                'Carrier ID verification completed    ''' ' キャリアID照合完了
                If Not IsCarrierIDReadComp(intLDNum%) Then
                    'No treatment   '''､｣ｳBｲz     ' 処理なし

                'Mapping complete     ' マッピング完了
                ElseIf Not IsSlotMapVerificationOK(intLDNum%) Then
                     'No treatment   '''､｣ｳBｲz   ' 処理なし

                Else
                    intSeqStep% = 201  'Batch data input screen display judgment     ' ロットデータ入力画面表示判定へ
                    strStepMsg$ = "Batch data input screen display judgment "        ''' "ロットデータ入力画面表示判定"
                End If
            End If
        End If
    'Ins. 2016/02/10 Y.Tanabe ***>
    If g_blnLotStartProcess(intLDNum%) Then
        g_blnLotStartProcess(intLDNum%) = False
    End If
    '<***

    '[Batch data input screen display judgment]   '' ' [ロットデータ入力画面表示判定]
    Case 201
        'Online Remote       ' オンラインリモート
        If IsOnlineRemoteState() Then
            'Online loading was on-line remotely     '' ' ロードイン開始時はオンラインリモード状態であった
            m_typStartDat(intLDNum%).intLoadinMode% = 1

        'Online Local or Offline     ' オンラインローカル or オフライン
        Else
            'Carrier ID input screen erase    ' キャリアID入力画面消去
            If fncGetFormLoaded("InputCarrierIDForm") Then
                'Unload frmInputCarrierID                    ' ID入力待ちのポートがなければ画面を消去する
                If Not frmInputCarrierID.IsFormInputWait Then
                    Unload frmInputCarrierID
                End If
            End If

            'Display the lot data input screen     '' ' ロットデータ入力画面を表示する
            If Not fncGetFormLoaded("BarcodeReadForm") Then
                Load frmBarcodeRead
            End If

            'Clear PJID CJID    ''' ' PJID CJIDをクリアする
            Call frmBarcodeRead.subClearLotInfo(intLDNum%)

            frmBarcodeRead.Show , frmMonitorMain
            Call frmBarcodeRead.DisplayForm
        End If
    ' 20240116 allen modify
'        intSeqStep% = 212      'Wait for CJ Executing      ' CJ Executing待ちへ
        intSeqStep% = 230      'Wait for CJ Executing      ' CJ Executing待ち
        strStepMsg$ = "Waiting for CJ Executing"    '''  "CJ Executing待ち"
        
    ''''[Wait for CJ Executing]     ' [CJ Executing待ち]
    Case 212
        ' Rep. 2015/01/07 by Y.Tanabe ===>
        '' 先頭コントロールジョブがCJ Executing状態かどうか判定する
        'If IsCJExecuting_TopCtrlJob(intLDNum%, intBatchNum%) Then
        
        'Determine if control job is in CJ Executing state      ' コントロールジョブがCJ Executing状態かどうか判定する
        If IsCJExecuting_CtrlJob(intLDNum%, intBatchNum%) Then
        ' <===
            ' 20240116 allen modify
'            intSeqStep% = 230    'Substrate operation instruction initialization request     '''ｦVｰOｾﾞｧ@ｫ・Oｪ・l､ﾆｽﾐｨD     ' 基板動作指示初期化要求へ
            intSeqStep% = 231    'Substrate operation instruction initialization request     '''ｦVｰOｾﾞｧ@ｫ・Oｪ・l､ﾆｽﾐｨD     ' 基板動作指示初期化要求へ
            strStepMsg$ = "Substrate action indication initial requirement"    ''' "基板動作指示初期化要求"
            
            ' 20210706 allen del.
'<--- 2018/12/21 J.Hsieh Increase DBSVID
'''        Dim i As Integer
'''        Dim strDBMsg(1 To 53)            As String
'''        For i = 0 To (UBound(strDBMsg) - 1)
'''            Call g_clsStatusCtrl.SetSVID_DBData(E_SvidList.DBProcessStart + i, strDBMsg(i + 1))
'''        Next i
' --->

        Else
            'MIC Off judgment    ' MIC Off 判定
            If Not Get_MIC(intLDNum%) Then
                intSeqStep% = 999       'End processing   '''  ' 終了処理へ
                strStepMsg$ = "MIC Off termination processing"    '''' "MIC Off 終了処理"
            End If
        End If
        
        
    '[Substrate operation instruction initialization request]   ''｡ｧｰOｾﾞｧ@ｫ・Oｪ・l､ﾆｽﾐｨD ' [基板動作指示初期化要求]
    Case 230
        ' Rep. 2016/01/07 by Y.Tanabe ===>
        'g_typWriteReq.intSetWaferClearIndex% = GetCtrlJobTopIndex()
        
        'intCJIndex% = GetCtrlJobIndex_Executing(intLDNum%, intBatchNum%)   ''' martin 20170703 del
        
        intCJIndex% = intLDNum%             ''' martin 20170703 ｱjｨ鋐・,2
        
        g_typWriteReq.intSetWaferClearIndex% = intCJIndex%
        ' <===
        ' allen 20190730 for Peel stop at cycle
'        '-----------------------billy 0715-------------------------------
'        If 1 <> fncGetMelsecData_Word(1767&) Then
'            g_typWriteReq.intSetWaferRptClearReq% = 1
'        End If
'        'original code
        g_typWriteReq.intSetWaferRptClearReq% = 1 ' 20240109 allen recover
        Call zsubLog("R18000 clear intCJIndex% : " & intCJIndex% & ", intSetWaferRptClearReq% : " & g_typWriteReq.intSetWaferRptClearReq%, True)
        '-----------------------billy 0715-------------------------------
    ' 20240116 allen modify
'        intSeqStep% = 231      'Wait for completion of initialization of board operation report area    '''   ' 基板動作報告エリアの初期化完了待ちへ
        intSeqStep% = 212      'Wait for completion of initialization of board operation report area    '''   ' 基板動作報告エリアの初期化完了待ちへ
        strStepMsg$ = "Waiting for completion of initialization of board operation report area"    ''' "基板動作報告エリアの初期化完了待ち"
    
    
    '[Waiting for completion of initialization of board operation report area]  '''｡ｧ[ｪ・l､ﾆｵ･ｫﾝｸｳｨﾆｷ|ｪｺｦ豌ﾊｳiｵ､､uｭｱｿn]   ''''' [基板動作報告エリアの初期化完了待ち]
    Case 231
        If g_typWriteReq.intSetWaferRptClearReq% = 0 Then
            intSeqStep% = 232    '''Substrate removal operation instruction area write        ' 基板取り出し動作指示エリア書き込みへ
            strStepMsg$ = "Board takeout operation instruction area write"   ''  "基板取り出し動作指示エリア書き込み"
            
        Else
            '-----------------------billy 0515-------------------------------
'            If 1 = fncGetMelsecData_Word(1767&) Then ' 20230323 allen mark
'                With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
'                    .RelayData%(1767&) = 0
'                End With
'
'                Call fncPLC_DynamicWrite("1767 Peel Start", 1767&, 1&)
                
'                intSeqStep% = 232    '''Substrate removal operation instruction area write        ' 基板取り出し動作指示エ?ア?き?みへ
'                strStepMsg$ = "Board takeout operation instruction area write"   ''  "基板取り出し動作指示エ?ア?き?み"
'            Else' 20230323 allen mark
                'MIC Off judgment     ' MIC Off 判定
                If Not Get_MIC(intLDNum%) Then
                    intSeqStep% = 999       'End processing   ''' 終了??へ
                    strStepMsg$ = "MIC Off termination processing"  '''' "MIC Off 終了??"
                End If
'            End If' 20230323 allen mark
            
'            'original code
'            'MIC Off judgment     ' MIC Off 判定
'            If Not Get_MIC(intLDNum%) Then
'                intSeqStep% = 999       'End processing   ''' 終了??へ
'                strStepMsg$ = "MIC Off termination processing"  '''' "MIC Off 終了??"
'            End If
            '-----------------------billy 0515-------------------------------
            
        End If
     
    '[Substrate removal operation instruction area writing]   '[ｰOｨ・ﾞｧ@ｫ・ﾜｰﾏｰ・g      '' ' [基板取り出し動作指示エリア書き込み]
    Case 232
        'Substrate removal operation instruction area write     ''' ' 基板取り出し動作指示エリア書き込み
        ' Rep. 2016/01/07 by Y.Tanabe ===>
        'intCJIndex% = GetCtrlJobTopIndex()
        
        ''intCJIndex% = GetCtrlJobIndex_Executing(intLDNum%, intBatchNum%)   ''' martin 20170703 del
        
        intCJIndex% = intLDNum%             ''' martin 20170703 ｱjｨ鋐・,2
        '-----------------------billy 0515-------------------------------
'        If 1 = fncGetMelsecData_Word(1767&) Then ' 20230323 allen mark
'                With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
'                    .RelayData%(1767&) = 0
'                End With
'                Dim Iret As Integer
'                Iret = fncPLC_DynamicWrite("CarrierIn_Sequence", 1767&, 1&)
'        End If
'        bCancelJob = True
        '-----------------------billy 0515-------------------------------
        ' <===
        ' Rep. 2015/10/16 by Y.Tanabe ***>
        'blnAns = fncSetWaferProcSlotList(intCJIndex%, intGroupNum%, intBatchNum%)
        Call GetInspectSlotNumber(intCJIndex%, intIns1SlotNum%, intIns2SlotNum%)
        blnAns = fncSetWaferProcSlotList(intCJIndex%, intGroupNum%, intBatchNum%, intIns1SlotNum%, intIns2SlotNum%)
        ' <***
        If blnAns Then
            intSeqStep% = 241       'To start construction request   '' ' 着工開始要求へ
            strStepMsg$ = "Construction start request"     '''"着工開始要求"
        End If


    '[Start of construction request]    ''  ' [着工開始要求]
    Case 241
        'Construction start request    '' ' 着工開始要求
        Call SetProcStartReq(intGroupNum%)
        intSeqStep% = 242   'Waiting for start of construction   ' 着工開始待ちへ
        strStepMsg$ = "'Waiting for start of construction"      '' "着工開始待ち"
        
        
    'LP is judging whether it is in starting work    ''' ' [着工開始待ち]
    Case 242
        ' LPが着工開始状態かどうか判定する
        If fncGetProStart(intLDNum%) Then
            ' Rep. 2016/03/23 by Y.Tanabe ===>
            '' Ins. 2015/11/30 by Y.Tanabe ***>
            'Call g_clsEventCtrl.HostEvent_LotStart(intGroupNum%, intBatchNum%)
            '' <***
            
            If g_typBatData(intBatchNum%).strStartDate$ = "" Then
                g_typBatData(intBatchNum%).strStartDate$ = Format$(Now(), "yyyymmddhhnnss")
            End If
            
            strPRJobID$ = ""
            intMax% = g_typSystemParam.typWaferMax.intMaxWafer(intPortNum% - 1)
            For Lp1% = 1 To intMax%
                strPRJobID$ = Trim$(g_typBatData(intBatchNum%).typWafer(Lp1%).strPRJobID$)
                If strPRJobID$ <> "" Then
                    Exit For
                End If
            Next Lp1%
            
            'Lot Start event report    '' ' Lot Startイベント報告
            Call g_clsEventCtrl.HostEvent_LotStart(intGroupNum%, intBatchNum%, strPRJobID$)
            ' <===
            
            intSeqStep% = 999      'End processing    ' 終了処理へ
            strStepMsg$ = "Start of work completion completion process"    ''' "着工開始完了 終了処理"

        ' MOR On 判定
        ElseIf Get_MOR(intLDNum%) Then
            intSeqStep% = 999       ' 終了処理へ
            strStepMsg$ = "MOR On termination processing"

        ' Carrier Off 判定
        ElseIf Get_PortCarrierOff(intLDNum%) Then
            intSeqStep% = 999       ' 終了処理へ
            strStepMsg$ = "Carrier Off termination processing"
        End If


    ' [ロットキャンセル指示]
    Case 301
        ' PLCへロットキャンセル指示を通知する
        Call SetCancelReq(intGroupNum%)
        Call fncWriteOpLog("Lot Cancel", _
                  "Lot Cancel", _
                  "Stop to start. [Cassette:" & CStr(intGroupNum%) & "]", _
                  "Stop to start. [Cassette:" & CStr(intGroupNum%) & "]", _
                  "0", GetCurrentLoginUserName$, intNowBilingalFlag%)
                  

        intSeqStep% = 302   ' ロットキャンセル開始判定へ
        strStepMsg$ = "Lot cancellation start determination"


    ' [ロットキャンセル開始判定]
    Case 302
        ' ロットキャンセル開始判定を行う
        If fncGetLotCancel(intGroupNum%) Then
            intSeqStep% = 999       ' 終了処理へ
            strStepMsg$ = "Batch cancellation start - -> End processing"

        ' MIC Off 判定
        ElseIf Not Get_MIC(intLDNum%) Then
            intSeqStep% = 999       ' 終了処理へ
            strStepMsg$ = "MIC Off termination processing"
        End If


    ' [終了処理]
    Case 999
        ' MIC Off
        If Not Get_MIC(intLDNum%) Then

            If fncGetFormLoaded("BarcodeReadForm") Then
                Call frmBarcodeRead.subSetErrMsg("")
                Call frmBarcodeRead.subWindowClose
            End If
            
            ' 新規着工要求Off判定
            blnAns = True
            If fncGetProStartReq(intGroupNum%) Then
                blnAns = fncResetProStartReq(intGroupNum%)
            End If

            If blnAns Then
                ' SlotMap照合異常解除
                blnAns = fncSetSlotMapMatcingNG(intLDNum%, False)
                If blnAns Then
                    intSeqStep% = 0     ' initial state
                    strStepMsg$ = "Initial state"
                End If
            End If
            
'            Call ClearCJPJ                  '''' martin 20170624

        End If


    ' 手動クリア
    Case 9999
        intSeqStep% = 999     ' To finish processing
        strStepMsg$ = "Manual clear end processing"
    End Select

ExitFunc:
    ' 異常終了?
    If Err.Number& <> 0 Then
        ' ｴﾗｰ有り
        Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    End If
    On Error GoTo 0

    If m_intNSeqStep%(intGroupNum%) <> intSeqStep% Then
        ' ログに残す
        strStepMsg$ = " :<" & CStr(intGroupNum%) & "> :[" & CStr(m_intNSeqStep%(intGroupNum%)) & "] ---> [" & CStr(intSeqStep%) & "], " & strStepMsg$ & " ,Batch Number= " & CStr(intBatchNum%)
        Call zsubLog(strLog$, strStepMsg$)
    End If

    m_intNSeqStep%(intGroupNum%) = intSeqStep%

End Sub

Private Sub ClearSeqAllStep()
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim Lp3             As Integer
    Dim intPortNum      As Integer
    Dim intPortKind     As Integer
    Dim intGroupNum     As Integer
    Dim intMax          As Integer
    Dim intSeqStep      As Integer
    Dim intWorkMax      As Integer
    Dim strLog          As String
    Dim strStepMsg      As String
    Dim ePJSate         As E_PJ_State
    Dim eSubstProcState As E_SubstProcState
    
    strLog$ = "ClearSeqAllStep"
    
    ' オペレータ操作イベント報告
    Call SetHostEvent_OperatorCmd(E_OperatorCmd.AllDataClear)
    
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    For Lp1% = 1 To intMax%
        intPortNum% = g_typSystemParam.typLoadPort(Lp1%).intPortNum%
        intPortKind% = g_typSystemParam.typLoadPort(Lp1%).intPortKind%
        intGroupNum% = g_typSystemParam.typLoadPort(Lp1%).intPortGroup%
        
        intSeqStep% = m_intIDReadSeqStep(intPortNum%)
        m_intIDReadSeqStep(intPortNum%) = 9999
        If m_intIDReadSeqStep(intPortNum%) <> intSeqStep% Then
            strStepMsg$ = " CarrierIDRead_Sequence :<" & CStr(intPortNum%) & "> :[" & CStr(intSeqStep%) & "] ---> [9999]"
            Call zsubLog(strLog$, strStepMsg$)
        End If
        
        intSeqStep% = m_intMappingSeqStep(intPortNum%)
        m_intMappingSeqStep(intPortNum%) = 9999
        If m_intMappingSeqStep(intPortNum%) <> intSeqStep% Then
            strStepMsg$ = " Mapping_Sequence :<" & CStr(intPortNum%) & "> :[" & CStr(intSeqStep%) & "] ---> [9999]"
            Call zsubLog(strLog$, strStepMsg$)
        End If
        
        If intPortKind% = CInt(E_PortKind.LoadPort) Then
            intSeqStep% = m_intNSeqStep(intGroupNum%)
            m_intNSeqStep(intGroupNum%) = 9999
            If m_intNSeqStep%(intGroupNum%) <> intSeqStep% Then
                ' ログに残す
                strStepMsg$ = " CarrierIn_Sequence :<" & CStr(intGroupNum%) & "> :[" & CStr(intSeqStep%) & "] ---> [9999]"
                Call zsubLog(strLog$, strStepMsg$)
            End If
        End If
    Next Lp1%
    
    ' プロセスジョブを中断状態へ移行する
    Call Set_AllRPJobAbort
        
    ' Rep. 2015/10/19 by Y.Tanabe ***>
    '' 基板ステータスを初期状態へ移行する
    'intMax% = g_typSystemParam.typWaferMax.intPortCount%
    'For Lp1% = 1 To intMax%
    '    intPortKind% = g_typSystemParam.typLoadPort(Lp1%).intPortKind
    '    ' LP1 or LP2
    '    If intPortKind% = CInt(E_PortKind.LoadPort) Then
    '        intWorkMax% = g_typSystemParam.typWaferMax.intMaxWafer(Lp1% - 1)
    '
    '        For Lp3% = 1 To MDEF_BAT_MAX%
    '            For Lp2% = 1 To intWorkMax%
    '                eSubstProcState = Get_SubstProcState(Lp3%, Lp2%, E_SubstType.Wafer)
    '                Select Case eSubstProcState
    '                Case E_SubstProcState.NeedsProcessing
    '                    Call Set_SubstProcState(Lp3%, Lp2%, E_SubstType.Wafer, E_SubstProcState.Skipped)
    '                Case E_SubstProcState.InProcess
    '                    Call Set_SubstProcState(Lp3%, Lp2%, E_SubstType.Wafer, E_SubstProcState.Aborted)
    '                End Select
    '
    '                eSubstProcState = Get_SubstProcState(Lp3%, Lp2%, E_SubstType.Glass)
    '                Select Case eSubstProcState
    '                Case E_SubstProcState.NeedsProcessing
    '                    Call Set_SubstProcState(Lp3%, Lp2%, E_SubstType.Glass, E_SubstProcState.Skipped)
    '                Case E_SubstProcState.InProcess
    '                    Call Set_SubstProcState(Lp3%, Lp2%, E_SubstType.Glass, E_SubstProcState.Aborted)
    '                End Select
    '            Next Lp2%
    '        Next Lp3%
    '
    '        Exit For
    '    End If
    'Next Lp1%
    '
    '' バッチデータをクリアすると基板情報が削除されるので、ここで２回基板オブジェクトの変化をチェックする
    'Call Check_SubstrateObject
    'Call Check_SubstrateObject
    
    intWorkMax% = g_typSystemParam.typWaferMax.intMaxWafer(0)
    For Lp1% = 1 To MDEF_BAT_MAX%
        For Lp2% = 1 To intWorkMax%
            Call Dispose_WaferObject(Lp1%, Lp2%)
            Call Dispose_GlassObject(Lp1%, Lp2%)
        Next Lp2%
    Next Lp1%
    ' <***
    
    Call ClearCJPJ(1)    'steven 20170822
    Call ClearCJPJ(2)    'steven 20170822
    
    ' Ins. 2015/12/01 by Y.Tanabe ***>
    g_typWriteReq.intCJAllClearIndex% = 1
    ' <***
    
    ' Ins. 2015/12/03 by Y.Tanabe ***>
    For Lp1% = 1 To 3
        Call subClearReaderResult(Lp1%)
    Next Lp1%
    ' <***
    
    ' バッチデータ初期化
    Call subInitBatData
        
End Sub

Private Sub ShowBarcodeReadForm_AlarmMsg(ByVal strMsg As String)

    If Not fncGetFormLoaded("BarcodeReadForm") Then

        Load frmBarcodeRead
    End If
    ' エラーメッセージ表示
    Call frmBarcodeRead.subSetErrMsg(strMsg)
    frmBarcodeRead.Show
    
End Sub

' 着工開始要求セット
Public Sub SetProcStartReq(ByVal intCasNum As Integer)

    If intCasNum% = 1 Then
        ' カセット１着工開始要求
        g_typWriteReq.blnStart1Req = True
    
    ElseIf intCasNum% = 2 Then
        ' カセット２着工開始要求
        g_typWriteReq.blnStart2Req = True
    End If

End Sub

Public Sub SetCancelReq(ByVal intGroupNum As Integer)

    If intGroupNum% = 1 Then
        ' カセット１着工キャンセル要求
        g_typWriteReq.blnCancel1Req = True
        
    ElseIf intGroupNum% = 2 Then
        ' カセット２着工キャンセル要求
        g_typWriteReq.blnCancel2Req = True
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetRecipeID
' 機  能：レシピIDを取得する
' 引  数：Integer : ポート番号
' 戻り値：レシピID
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetRecipeID(ByVal intLotNum As Integer) As String
    Dim intBatNo        As Integer
    Dim lngPC_Addr      As Long
    
    ' 現在使用中のバッチ番号を取得する
    lngPC_Addr& = 1040& + CLng(intLotNum% - 1)
    intBatNo% = fncGetMelsecData_WordBCD%(lngPC_Addr&)
    
    If (0 < intBatNo%) And (intBatNo% <= MDEF_BAT_MAX%) Then
        GetRecipeID = g_typBatData(intBatNo%).strRecipeID$
    Else
        GetRecipeID = ""
    End If

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncSetSlotMapMatcingNG
' 機  能：HostSlotMap照合結果を設定する
' 引  数：Integer : ポート番号
'       ：Boolean : SlotMap照合結果
' 戻り値：Boolean : 結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncSetSlotMapMatcingNG(ByVal intPortNum As Integer, _
                                       ByVal blnMatchingNG As Boolean) As Boolean
    Dim blnRet              As Boolean
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim intBitOff           As Integer
    Dim Iret                As Integer
    Dim intPosKind          As Integer
    Dim strComMsg           As String
    
    blnRet = True
    
    intPosKind% = g_typSystemParam.typLoadPort(intPortNum%).intPosKind%
    lngPC_Addr& = 1012& + CLng(intPosKind%)
    intBit% = &H20
    lngReadCount& = 1

    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
        ' Bit ON
        If blnMatchingNG Then
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
        
        ' Bit OFF
        Else
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not intBit%)
        End If
    End With
    
    strComMsg$ = "fncSetSlotMapMatcingNG"
    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
    
    fncSetSlotMapMatcingNG = (Iret% = 0)

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncSetMappingReq
' 機  能：指定したキャリアのマッピング要求を設定/解除する
' 引  数：Integer : ポート番号
'       ：Boolean : True:マッピング要求, False:マッピング要求解除
' 戻り値：Boolean : 結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncSetMappingReq(ByVal intPortNum As Integer, _
                                 ByVal blnRequest As Boolean) As Boolean
    Dim blnRet              As Boolean
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim Iret                As Integer
    Dim intPosKind          As Integer
    Dim strComMsg           As String
    
    blnRet = True
    
    intPosKind% = g_typSystemParam.typLoadPort(intPortNum%).intPosKind%
    lngPC_Addr& = 1012& + CLng(intPosKind%)
    lngReadCount& = 1
    intBit% = &H20

    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
        If blnRequest Then
            ' Bit ON
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
        Else
            ' Bit OFF
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not intBit%)
        End If
    End With
    '20230828 allen add
        Dim strLog As String
    Dim strStepMsg As String
    Dim strList As String
    strList = "D1012_Port1/H20_Mapping Req,"
    strLog = strList & "@@@ Mapping : D" & lngPC_Addr & "," & blnRequest & " H" & intBit% & ", "
    strStepMsg$ = CStr(fncGetMelsecData_Word(lngPC_Addr&))
    Call zsubLog(strLog$, strStepMsg$)
    
    
    strComMsg$ = "fncSetMappingReq"
    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
    
    fncSetMappingReq = (Iret% = 0)

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncSetMappingAnsOK
' 機  能：指定したキャリアのマッピング正常完了を設定/解除する
' 引  数：Integer : ポート番号
'       ：Boolean : True:マッピング正常完了設定, False:マッピング正常完了解除
' 戻り値：Boolean : 結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncSetMappingAnsOK(ByVal intPortNum As Integer, _
                                 ByVal blnRequest As Boolean) As Boolean
    Dim blnRet              As Boolean
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim Iret                As Integer
    Dim intPosKind          As Integer
    Dim strComMsg           As String
    
    blnRet = True
    
    intPosKind% = g_typSystemParam.typLoadPort(intPortNum%).intPosKind%
    lngPC_Addr& = 1012& + CLng(intPosKind%)
    lngReadCount& = 1
    intBit% = &H100

    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
        If blnRequest Then
            ' Bit ON
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
        Else
            ' Bit OFF
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not intBit%)
        End If
    End With
    
    strComMsg$ = "fncSetMappingAnsOK"
    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
    
    fncSetMappingAnsOK = (Iret% = 0)

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncSetCarrierCancelReq
' 機  能：指定したキャリアのキャンセル要求を設定/解除する
' 引  数：Integer : ポート番号
'       ：Boolean : True:ｷｬﾘｱｷｬﾘｱ要求, False:ｷｬﾘｱｷｬﾝｾﾙ要求解除
' 戻り値：Boolean : 結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncSetCarrierCancelReq(ByVal intPortNum As Integer, _
                                       ByVal blnRequest As Boolean) As Boolean
    Dim blnRet              As Boolean
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim Iret                As Integer
    Dim intPosKind          As Integer
    Dim strComMsg           As String
    
    blnRet = True
    
    intPosKind% = g_typSystemParam.typLoadPort(intPortNum%).intPosKind%
    lngPC_Addr& = 1012& + CLng(intPosKind%)
    lngReadCount& = 1
    intBit% = &H80

    
    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
        If blnRequest Then
            ' Bit ON
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
        Else
            ' Bit OFF
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not intBit%)
        End If
    End With
    
    strComMsg$ = "fncSetCarrierCancelReq"
    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
    
    fncSetCarrierCancelReq = (Iret% = 0)

End Function
'-------------------------billy 0515-------------------------
Public Function fncSetCarrierCancelReq1(ByVal intPortNum As Integer, _
                                       ByVal blnRequest As Boolean) As Boolean
    Dim blnRet              As Boolean
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim Iret                As Integer
    Dim intPosKind          As Integer
    Dim strComMsg           As String
    
    blnRet = True
    
'    intPosKind% = g_typSystemParam.typLoadPort(intPortNum%).intPosKind%
    If intPortNum = 3 Then
        lngPC_Addr& = 1016&
    Else
        lngPC_Addr& = 1017&
    End If
'    lngPC_Addr& = 1016& + CLng(intPortNum) - 1
    lngReadCount& = 1
    intBit% = &H80

    
    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
        If blnRequest Then
            ' Bit ON
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
        Else
            ' Bit OFF
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not intBit%)
        End If
    End With
    
    strComMsg$ = "fncSetCarrierCancelReq"
    Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
    
    fncSetCarrierCancelReq1 = (Iret% = 0)

End Function
'-------------------------billy 0515-------------------------


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncGetSignalLightStatus
' 機  能：シグナルタワーの状態を取得する
' 引  数：E_SignalColor : シグナルタワーカラー
' 戻り値：Integer       : シグナルタワー状態(0:消灯,1:点灯,2:点滅)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncGetSignalLightStatus(ByVal eColor As E_SignalColor) As Integer
    Dim intStatus       As Integer
    Dim lngPlcAddr      As Long
    
    lngPlcAddr& = 1700& + CLng(eColor - 1)
    intStatus% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    fncGetSignalLightStatus = intStatus%

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncGetLPNumber
' 機  能：指定したグループのLPポート番号を取得する
' 引  数：Integer   : グループ番号
' 戻り値：Integer   : LPポート番号
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncGetLPNumber(ByVal intGroup As Integer) As Integer
    Dim Lp1             As Integer
    Dim intPortKind     As Integer
    Dim intGroupNum     As Integer
    Dim intPortNum      As Integer
    Dim intPortMax      As Integer
    
    intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
    For Lp1% = 1 To intPortMax%
        intPortKind% = g_typSystemParam.typLoadPort(Lp1%).intPortKind%
        intGroupNum% = g_typSystemParam.typLoadPort(Lp1%).intPortGroup%
        
        If intGroupNum% = intGroup% Then
            If intPortKind% = CInt(E_PortKind.LoadPort) Then
                intPortNum% = g_typSystemParam.typLoadPort(Lp1%).intPortNum%
                Exit For
            End If
        End If
    Next Lp1%
    
    fncGetLPNumber = intPortNum%

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：fncGetPortNumber
' 機  能：指定したグループのポート番号を取得する
' 引  数：Integer   : グループ番号
'       ：E_PortKind: ポート種別
' 戻り値：Integer   : ポート番号
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncGetPortNumber(ByVal intGroup As Integer, ByVal ePortKind As E_PortKind) As Integer
    Dim Lp1             As Integer
    Dim intPortKind     As Integer
    Dim intGroupNum     As Integer
    Dim intPortNum      As Integer
    Dim intPortMax      As Integer
    
    intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
    For Lp1% = 1 To intPortMax%
        intPortKind% = g_typSystemParam.typLoadPort(Lp1%).intPortKind%
        intGroupNum% = g_typSystemParam.typLoadPort(Lp1%).intPortGroup%
        
        If intGroupNum% = intGroup% Then
            If intPortKind% = CInt(ePortKind) Then
                intPortNum% = g_typSystemParam.typLoadPort(Lp1%).intPortNum%
                Exit For
            End If
        End If
    Next Lp1%
    
    fncGetPortNumber = intPortNum%

End Function

Public Function GetNowTime_TimeFormat() As String

    Dim intFormatType       As Integer
    Dim intExType           As Integer

    If IsHostSupport() Then
        
        GetNowTime_TimeFormat = fncGetNowTime_byTimeFormat()

    End If
    
End Function

Public Sub SetHostEvent_OperatorCmd(ByVal intOperatorCmd As Integer)

    If Not IsHostSupport() Then
        Exit Sub
    End If

    ' メッセージ確認報告
    Call g_clsEventCtrl.HostEvent_OperatorCmdIssued(intOperatorCmd%)

End Sub

' 現在使用中のバッチ番号一覧を取得する
Public Function GetUsedBatchNumber(ByRef pList As StringListClass) As Long

    Dim Lp1             As Integer
    Dim intBatchNum     As Integer
    Dim intMax          As Integer
    Dim Lp2             As Long
    Dim lngRet          As Long
    Dim lngMax          As Long
    Dim lngCount        As Long
    Dim strBatchNum     As String
    
    lngCount& = 0
    Call pList.Clear

    ' キャリアで使用中のバッチ番号を取得する
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    For Lp1% = 1 To intMax%
        intBatchNum% = GetCarrierBatchNumber(Lp1%)
        If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
            strBatchNum$ = CStr(intBatchNum%)
            lngRet& = pList.SearchStrings(strBatchNum$)
            If lngRet& = -1 Then
                Call pList.Add(strBatchNum$)
            End If
        End If
    Next Lp1%
    
    ' ステージで使用中のバッチ番号を取得する
    lngMax& = CLng(g_typSystemParam.typWaferMax.intStageMax%)
    For Lp2& = 0 To lngMax& - 1
        intBatchNum% = GetStageBatchNumber(Lp2&)
        If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
            strBatchNum$ = CStr(intBatchNum%)
            lngRet& = pList.SearchStrings(strBatchNum$)
            If lngRet& = -1 Then
                Call pList.Add(strBatchNum$)
            End If
        End If
    Next Lp2&
    
    GetUsedBatchNumber = pList.Count

End Function

' LP1/LP2で使用中のバッチ番号を取得する
Public Function GetUsedLoaderBatchNumber(ByRef pList As StringListClass) As Long

    Dim Lp1             As Integer
    Dim intBatchNum     As Integer
    Dim intMax          As Integer
    Dim intPortKind     As Integer
    Dim Lp2             As Long
    Dim lngRet          As Long
    Dim lngMax          As Long
    Dim lngCount        As Long
    Dim strBatchNum     As String
    
    lngCount& = 0
    Call pList.Clear

    ' キャリアで使用中のバッチ番号を取得する
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    For Lp1% = 1 To intMax%
        intPortKind% = g_typSystemParam.typLoadPort(Lp1%).intPortKind%
        
        If intPortKind% = CInt(E_PortKind.LoadPort) Then
        
            intBatchNum% = GetCarrierBatchNumber(Lp1%)
            If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
                strBatchNum$ = CStr(intBatchNum%)
                lngRet& = pList.SearchStrings(strBatchNum$)
                If lngRet& = -1 Then
                    Call pList.Add(strBatchNum$)
                End If
            End If
            
        End If
    Next Lp1%
        
    GetUsedLoaderBatchNumber = pList.Count

End Function

' Del. 2015/10/19 by Y.Tanabe ***>
'' ステージで処理中の基板プロセス状態を変更する
'Public Sub SetStageSubstProcState(ByVal intReqBatchNum As Integer, ByVal eState As E_SubstProcState)
'
'    Dim intBatchNum     As Integer
'    Dim intSlotNum      As Integer
'    Dim intSubstType    As Integer
'    Dim Lp1             As Long
'    Dim lngMax          As Long
'
'    ' ステージで使用中のバッチ番号を取得する
'    lngMax& = CLng(g_typSystemParam.typWaferMax.intStageMax%)
'    For Lp1& = 0 To lngMax& - 1
'        intBatchNum% = GetStageBatchNumber(Lp1&)
'        intSlotNum% = GetStageLDSlotNumber(Lp1&)
'        intSubstType% = GetStageExistStatus(Lp1&)
'        If intReqBatchNum% = intBatchNum% Then
'            If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
'                If 0 < intSlotNum% And intSlotNum% <= 25 Then
'
'                    Call Set_SubstProcState(intBatchNum%, intSlotNum%, intSubstType%, eState)
'
'                End If
'            End If
'        End If
'    Next Lp1&
'
'End Sub
' <***

' ｺﾝﾄﾛｰﾙｼﾞｮﾌﾞ内の指定ｲﾝﾃﾞｯｸｽの動作指示を設定する
Private Sub SetProcSlotList(ByVal intCJIndex As Integer, _
                            ByVal intIndex As Integer, _
                            ByVal intReqStatus As Integer, _
                            ByVal intLDNum As Integer, _
                            ByVal intSlotNum As Integer)
    
    Dim lngPcAddr       As Long
    Dim lngValue        As Long
    Dim intValue        As Integer
    Dim strValue        As String
    
    lngPcAddr& = DEF_PC_REQ_ADDR + CLng((intCJIndex% - 1) * DEF_SLOT_PROC_AREA_MAX) + CLng(intIndex%)
    
    intValue% = CInt("&H" & Hex(intReqStatus) & CStr(intLDNum) & Format$(intSlotNum%, "00"))
    Call subSetMelsecData_Word(lngPcAddr&, intValue%, enumMelsecDevice.emdDeviceR)

End Sub
'----------------------------------------------------------------------------

' 指定したｺﾝﾄﾛｰﾙｼﾞｮﾌﾞｲﾝﾃﾞｯｸｽの報告情報を取得する
Public Sub GetProcSlotList(ByVal intCJIndex As Integer, _
                           ByVal intIndex As Integer, _
                           ByRef intStatus As Integer, _
                           ByRef intLDNum As Integer, _
                           ByRef intSlotNum As Integer, _
                           ByRef intBatchNum As Integer)
    
    Dim intValue        As Integer
    Dim lngAddr         As Long
    Dim strValue        As String
    
    lngAddr& = DEF_PLC_REPORT_ADDR + CLng((intCJIndex% - 1) * DEF_SLOT_PROC_AREA_MAX)
    intValue = fncGetMelsecData_Word(lngAddr&, False, enumMelsecDevice.emdDeviceR)
    ' Rep. 2015/12/08 by Y.Tanabe ***>
    'intBatchNum% = Hex(intValue%)
    intBatchNum% = Hex(&HFF And intValue%)
    ' <***
    lngAddr& = DEF_PLC_REPORT_ADDR + CLng((intCJIndex% - 1) * DEF_SLOT_PROC_AREA_MAX) + CLng(intIndex%)

    intValue% = fncGetMelsecData_Word(lngAddr&, False, enumMelsecDevice.emdDeviceR)
    strValue$ = Right$("0000" & Hex(intValue%), 4)
    intStatus% = CInt("&H" & Left$(strValue$, 1))
    intLDNum% = CInt(Mid$(strValue$, 2, 1))
    intSlotNum% = CInt(Right$(strValue$, 2))

End Sub
'----------------------------------------------------------------------------

' Ins. 2015/11/11 by Y.Tanabe ***>
' 指定したｺﾝﾄﾛｰﾙｼﾞｮﾌﾞｲﾝﾃﾞｯｸｽの指示情報を取得する
Public Sub GetProReqSlotList(ByVal intCJIndex As Integer, _
                           ByVal intIndex As Integer, _
                           ByRef intStatus As Integer, _
                           ByRef intLDNum As Integer, _
                           ByRef intSlotNum As Integer, _
                           ByRef intBatchNum As Integer)
    
    Dim intValue        As Integer
    Dim lngAddr         As Long
    Dim strValue        As String
    
    lngAddr& = DEF_PC_REQ_ADDR + CLng((intCJIndex% - 1) * DEF_SLOT_PROC_AREA_MAX)
    intValue = fncGetMelsecData_Word(lngAddr&, False, enumMelsecDevice.emdDeviceR)
    intBatchNum% = Hex(intValue%)
    
    lngAddr& = DEF_PC_REQ_ADDR + CLng((intCJIndex% - 1) * DEF_SLOT_PROC_AREA_MAX) + CLng(intIndex%)
    intValue% = fncGetMelsecData_Word(lngAddr&, False, enumMelsecDevice.emdDeviceR)
    strValue$ = Right$("0000" & Hex(intValue%), 4)
    intStatus% = CInt("&H" & Left$(strValue$, 1))
    intLDNum% = CInt(Mid$(strValue$, 2, 1))
    intSlotNum% = CInt(Right$(strValue$, 2))

End Sub
' <***

' 基板取り出し動作指示を設定する
' Rep. 2015/11/05 by Y.Tanabe ***>
'Private Function fncSetWaferProcSlotList(ByVal intCJIndex As Integer, _
'                                         ByVal intGrpNum As Integer, _
'                                         ByVal intBatchNum As Integer) As Boolean
Private Function fncSetWaferProcSlotList(ByVal intCJIndex As Integer, _
                                         ByVal intGrpNum As Integer, _
                                         ByVal intBatchNum As Integer, _
                                         ByVal intIns1SlotNum As Integer, _
                                         ByVal intIns2SlotNum As Integer) As Boolean
' <***
    Dim blnResult           As Boolean
    Dim blnRet              As Boolean
    Dim blnCJPaused         As Boolean
    Dim Lp1                 As Integer
    Dim intRet              As Integer
    Dim intReq              As Integer
    Dim intPcStatus         As Integer
    Dim intPCLDNum          As Integer
    Dim intPcSlot           As Integer
    Dim intPLCStatus        As Integer
    Dim intPLCLDNum         As Integer
    Dim intPlcSlot          As Integer
    Dim intPLCBatchNum      As Integer
    Dim intSlotCount        As Integer
    Dim intValue            As Integer
    Dim lngValue            As Long
    Dim lngCount            As Long
    Dim lngPcAddr           As Long
    Dim lngSlotPJState      As Long
    Dim strComMsg           As String
    Dim pSlot               As StringListClass
    Dim pSlotPJState        As StringListClass
    Dim strStatus As String ' 20230607
    strComMsg$ = "fncSetWaferProcSlotList"
    
    Set pSlot = New StringListClass
    Set pSlotPJState = New StringListClass
    
    ' 各ｽﾛｯﾄのﾌﾟﾛｾｽｼﾞｮﾌﾞ状態を取得する
    blnRet = GetCtrlJobSlotList(intCJIndex%, pSlot, pSlotPJState)
    
    ' 基板取り出し、Stop、Abort指示
    intSlotCount% = CInt(pSlot.Count)
    For Lp1% = 1 To intSlotCount%
    ' 20230607
    strStatus = ""
        ' PLCの動作報告を取得する
        Call GetProcSlotList(intCJIndex%, Lp1%, intPLCStatus%, intPLCLDNum%, intPlcSlot%, intPLCBatchNum%)
        
        ' ﾌﾟﾛｾｽｼﾞｮﾌﾞｽﾃｰﾀｽを取得し、PCの動作指示を判定する
        lngSlotPJState& = CLng(pSlotPJState.Strings(Lp1% - 1))
        intPcSlot% = CInt(pSlot.Strings(Lp1% - 1))
            
        Select Case CLng(intPLCStatus%) ' PC←PLC動作報告
        ' 0:未処理
        Case E_SlotProState.NoProcess
            Select Case lngSlotPJState&
            Case E_PJ_State.NoState
                strStatus = "E_PJ_State.NoState" ' 20230607
                intReq% = CInt(E_SlotProState.NoProcess)    ' 0:指示なし
            Case E_PJ_State.Queued
                ' Rep. 2015/11/13 by Y.Tanabe ***>
                'intReq% = CInt(E_SlotProState.ProcessReq)   ' 2:基板取り出し要求
                blnCJPaused = IsCJState_Paused(intCJIndex%)
                If blnCJPaused Then
                    strStatus = "E_PJ_State.Queued" ' 20230607
                    intReq% = CInt(E_SlotProState.NoProcess)    ' 0:指示なし
                Else
                    intReq% = CInt(E_SlotProState.ProcessReq)   ' 2:基板取り出し要求
                End If
                ' <***
            Case E_PJ_State.SettingUp
                intReq% = CInt(E_SlotProState.ProcessReq)   ' 2:基板取り出し要求
            Case E_PJ_State.Stopping, E_PJ_State.Stopped
                strStatus = "E_PJ_State.Stopping" ' 20230607
                intReq% = CInt(E_SlotProState.NoProcess)    ' 0:指示なし
            Case E_PJ_State.Aborting, E_PJ_State.Aborted
                strStatus = "E_PJ_State.Aborting" ' 20230607
                intReq% = CInt(E_SlotProState.NoProcess)    ' 0:指示なし
            ' Ins. 2015/12/03 by Y.Tanabe ***>
            Case E_PJ_State.Pausing, E_PJ_State.Paused
                strStatus = "E_PJ_State.Pausingg" ' 20230607
                intReq% = CInt(E_SlotProState.NoProcess)    ' 0:指示なし
            ' <***
            Case Else ' 20230607
                strStatus = CStr(intPLCStatus%) & ", " & CStr(lngSlotPJState&)
                intReq% = 2
            
            End Select
        
        ' 3:処理中
        Case E_SlotProState.Processing
            Select Case lngSlotPJState&
            Case E_PJ_State.Processing
                intReq% = CInt(E_SlotProState.ProcessReq)   ' 2:基板取り出し要求
            Case E_PJ_State.Stopping
                intReq% = CInt(E_SlotProState.StopReq)      ' 7:Stop要求
            Case E_PJ_State.Aborting
                intReq% = CInt(E_SlotProState.AbortReq)     ' A:Abort要求
            ' Ins. 2015/12/03 by Y.Tanabe ***>
            Case E_PJ_State.Pausing, E_PJ_State.Paused
                intReq% = CInt(E_SlotProState.PauseReq)     ' D:Pause要求
            ' <***
            Case Else ' 20230607
                strStatus = CStr(lngSlotPJState&)
                intReq% = 2
            End Select
        
        ' 4:処理完了
        Case E_SlotProState.Complete
            Select Case lngSlotPJState&
            Case E_PJ_State.NoState
                intReq% = CInt(E_SlotProState.ProcessReq)   ' 2:基板取り出し要求
            Case E_PJ_State.Processing, E_PJ_State.ProcessComplete
                intReq% = CInt(E_SlotProState.ProcessReq)   ' 2:基板取り出し要求
            Case Else ' 20230607
                strStatus = CStr(lngSlotPJState&)
                intReq% = 2
            End Select
                    
        ' 8:停止動作中
        Case E_SlotProState.Stopping
            Select Case lngSlotPJState&
            Case E_PJ_State.Stopping
                intReq% = CInt(E_SlotProState.StopReq)      ' 7:Stop要求
            Case E_PJ_State.Aborting
                intReq% = CInt(E_SlotProState.AbortReq)     ' A:Abort要求
            Case Else ' 20230607
                strStatus = CStr(lngSlotPJState&)
'                intReq% = 2
            End Select
        
        ' 9:Stop動作完了
        Case E_SlotProState.Stopped
            Select Case lngSlotPJState&
            Case E_PJ_State.NoState
                intReq% = CInt(E_SlotProState.StopReq)      ' 7:Stop要求
                
            Case E_PJ_State.Stopping, E_PJ_State.Stopped
                intReq% = CInt(E_SlotProState.StopReq)      ' 7:Stop要求
                            Case Else ' 20230607
                strStatus = CStr(lngSlotPJState&)
'                intReq% = 2
            End Select
        
        ' B:Abort動作中, C:Abort動作完了
        Case E_SlotProState.Aborting, E_SlotProState.Aborted
            Select Case lngSlotPJState&
            Case E_PJ_State.NoState
                intReq% = CInt(E_SlotProState.AbortReq)     ' A:Abort要求
                
            Case E_PJ_State.Aborting
                intReq% = CInt(E_SlotProState.AbortReq)     ' A:Abort要求
                            Case Else ' 20230607
                strStatus = CStr(lngSlotPJState&)
'                intReq% = 2
            End Select
            
        ' Ins. 2015/12/03 by Y.Tanabe ***>
        ' F:Paused
        Case E_SlotProState.Paused
            Select Case lngSlotPJState&
            Case E_PJ_State.Queued
                intReq% = CInt(E_SlotProState.ProcessReq)   ' 2:基板取り出し要求
            Case E_PJ_State.SettingUp
                intReq% = CInt(E_SlotProState.ProcessReq)   ' 2:基板取り出し要求
            Case E_PJ_State.Processing
                intReq% = CInt(E_SlotProState.ProcessReq)   ' 2:基板取り出し要求
            Case E_PJ_State.Stopping, E_PJ_State.Stopped
                intReq% = CInt(E_SlotProState.StopReq)      ' 7:Stop要求
            Case E_PJ_State.Aborting, E_PJ_State.Aborted
                intReq% = CInt(E_SlotProState.AbortReq)     ' A:Abort要求
            Case Else ' 20230607
                strStatus = CStr(lngSlotPJState&)
'                intReq% = 2
            End Select
        ' <***
        End Select
        ' 20230607 ｰOｿｨCｧ蠑g､J Data
            strStatus = "intPLCStatus%, " & CStr(intPLCStatus%) & ", lngSlotPJState&, " & CStr(lngSlotPJState&)
        ' 動作指示を設定する
        Call SetProcSlotList(intCJIndex%, Lp1%, intReq%, intGrpNum%, intPcSlot%)
            ' 20230607 ｰOｿｨCｧ蠑g､J Data
            Call zsubLog("DebugCJComplete, intCJIndex% : " & intCJIndex% & ", intReq% : " & intReq% & ", intPcSlot% : " & intPcSlot%, strStatus)
            ' 20231211 allen add
             Dim lngPlcAddr As Long
'             Dim lngValue As Long
'            For lngPlcAddr& = 18000 To 18060
'                lngValue& = fncGetMelsecData_Word(lngPlcAddr&)
'                Call zsubLog("CJCompleteDebug2 : " & lngPlcAddr & ", ", lngValue&, True)
'            Next lngPlcAddr&
'            For lngPlcAddr& = 18300 To 18360
'                lngValue& = fncGetMelsecData_Word(lngPlcAddr&)
'                Call zsubLog("CJCompleteDebug2: " & lngPlcAddr & ", ", lngValue&, True)
'            Next lngPlcAddr&
    Call zsubLog("CJCompleteDebug", strStatus, True)
    Next Lp1%
    
    '
    'Set batch number     ' バッチ番号を設定する
    '
    lngPcAddr& = DEF_PC_REQ_ADDR + CLng((intCJIndex% - 1) * DEF_SLOT_PROC_AREA_MAX)  ' R18000～
    lngValue& = intBatchNum
    Call subSetMelsecData_WordBCD(lngPcAddr, lngValue&, enumMelsecDevice.emdDeviceR)
    
    ' Ins. 2017/04/21 by Y.Tomita ***>
    If g_clsSemiControl.Status_HostCtrl <> E_HostControlStatus.ehcs_ModeRemote Then
        ' Ins. 2015/10/16 by Y.Tanabe ***>
        '
        ''Set inspection cassette bound    ' 検査ｶｾｯﾄ行きを設定する
        '
        If intIns1SlotNum% > 0 Then
            lngPcAddr& = DEF_PC_INS1_REQ_ADDR + CLng((intCJIndex% - 1) * DEF_SLOT_PROC_AREA_MAX)  ' R18026
            intValue% = CInt("&H" & CStr(intGrpNum%) & Format(intIns1SlotNum%, "00"))
            Call subSetMelsecData_Word(lngPcAddr, intValue%, enumMelsecDevice.emdDeviceR)
        End If
        If intIns2SlotNum% > 0 Then
            lngPcAddr& = DEF_PC_INS2_REQ_ADDR + CLng((intCJIndex% - 1) * DEF_SLOT_PROC_AREA_MAX)  ' R18027
            intValue% = CInt("&H" & CStr(intGrpNum%) & Format(intIns2SlotNum%, "00"))
            Call subSetMelsecData_Word(lngPcAddr, intValue%, enumMelsecDevice.emdDeviceR)
        End If
        ' <***
    End If
    ' <***
    
    '
    'ｼg､JｸﾓｪOｪｺｾﾞｧ@ｫ・OｫHｮｧｶﾇｰeｨ・LC'R18000｡・                       ' PLCへ基板動作指示情報を書き込む ' R18000～
    '
    ' Ins. 2015/11/05 by Y.Tanabe ***>
    lngPcAddr& = DEF_PC_REQ_ADDR + CLng((intCJIndex% - 1) * DEF_SLOT_PROC_AREA_MAX)  ' R18000～
    ' <***
    lngCount& = CLng(DEF_SLOT_PROC_AREA_MAX)
    intRet% = fncPLC_DynamicWrite(strComMsg$, lngPcAddr&, lngCount&, enumMelsecDevice.emdDeviceR)
    If intRet% <> 0 Then
        blnResult = False
        GoTo ExitFunc
    End If
        
    '''''martin 20170705 '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    '''' set skip wafer  --- No recipe
    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    Dim shfN As Long
    Dim lngPC_Addr As Long
    Dim lngPC_Addr1 As Long
    Dim intStatus As Integer
    Dim ChkSlot As Integer
    Dim FgFnd As Boolean
    Dim i As Integer

    If intCJIndex% = 1 Then
        lngPC_Addr& = 10000&
    ElseIf intCJIndex% = 2 Then
        lngPC_Addr& = 10130&
    End If
        
    For shfN = 0 To 24
            lngPC_Addr1 = lngPC_Addr + (shfN * 5)
'            Iret% = fncPLC_DynamicRead(strComMsg$, lngPC_Addr& + (shfN * 5), lngReadCount&, enumMelsecDevice.emdDeviceR)
            intStatus% = SysMelsecResponseData(enumMelsecDevice.emdDeviceR&).RelayData%(lngPC_Addr1)
            
            If intStatus% = 0 Then
            Else
                ChkSlot = (shfN + 1)
                FgFnd = False
                For i = 1 To intSlotCount%
                    If ChkSlot = CInt(pSlot.Strings(i - 1)) Then
                        FgFnd = True
                        Exit For
                    End If
                Next i

                If Not (FgFnd) Then
'                    lngCount& = 1
'                    intRet% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr1, lngCount&, enumMelsecDevice.emdDeviceR)
'
                    '''''''
'                     lngPcAddr& =lngPC_Addr1～
                    lngValue& = 23   '17
        
                    Call subSetMelsecData_Word(lngPC_Addr1&, lngValue&, enumMelsecDevice.emdDeviceR)
                    
                    
                    lngCount& = 1    'steven add
                    strComMsg$ = "Write To R"    'steven add
                    intRet% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr1, lngCount&, enumMelsecDevice.emdDeviceR)   'steven add


                End If
            End If
    Next
    
    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    
    
    ''
    'ｭnｳ]ｸmｦbﾅｨｩｳｪｺｾﾞｧ@ｫ・Oｪｺｰﾏｰ・sｸｹD1060/ D1061                        ' 基板動作指示エリア番号を設定する D1060/D1061
    ''
    lngPcAddr& = DEF_LP1_REQ_ADDR + CLng(intGrpNum% - 1)
    lngValue& = CLng(intCJIndex%)
    lngCount& = 1
    Call subSetMelsecData_WordBCD(lngPcAddr, lngValue&, enumMelsecDevice.emdDeviceD)

    intRet% = fncPLC_DynamicWrite(strComMsg$, lngPcAddr&, lngCount&)
    If intRet% <> 0 Then
        blnResult = False
        GoTo ExitFunc
    End If

    blnResult = True

ExitFunc:
    Set pSlot = Nothing
    Set pSlotPJState = Nothing
    
    fncSetWaferProcSlotList = blnResult
    
End Function
'----------------------------------------------------------------------------

' 基板取り出し指示が変更中かどうか判定する
Public Function IsChanging_WaferOutChgReq() As Boolean

    IsChanging_WaferOutChgReq = (g_typWriteReq.intSetWaferOutChgReq% > 0)

End Function

' 基板取り出し指示変更要求を設定する
Public Sub Set_WaferOutChgReq(ByVal intCJIndex As Integer)

    g_typWriteReq.intSetWaferOutChgReq% = 1
    g_typWriteReq.intSetWaferOutChgIndex% = intCJIndex%

End Sub

' 基板取り出し指示変更処理
Public Function fncChangeWaferTakeoutReq(ByRef intSNo As Integer, ByVal intCJIndex As Integer) As Boolean

    Dim blnRet              As Boolean
    Dim Iret                As Integer
    Dim lngLp1              As Long
    Dim strComMsg           As String
    Dim lngPlcAddr          As Long
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim intGroupNum         As Integer
    Dim intPortNum          As Integer
    Dim intBatchNum         As Integer
    Dim intIns1SlotNum      As Integer
    Dim intIns2SlotNum      As Integer

    strComMsg$ = "fncChangeWaferTakeoutReq"
    Select Case intSNo%
    Case 0
        ' 待ち
    Case 1
        ' 基板取り出し指示変更可問い合わせ(ON)
        lngPC_Addr& = 1009&
        lngReadCount& = 1
        intBit% = &H800
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncChangeWaferTakeoutReq = False
            Exit Function
        End If
        intSNo% = intSNo% + 1
        
    Case 2
        ' 基板動作指示変更可能(ON待ち)
        lngPlcAddr& = 1510&
        intBit% = &H800
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        If (intWord% And intBit%) = 0 Then
            fncChangeWaferTakeoutReq = True
            Exit Function
        End If

        ' 基板取出動作変更指示の書き込み
        Call GetCtrlJobData(intCJIndex%, intGroupNum%, intBatchNum%)
        ' Rep. 2015/11/05 by Y.Tanabe ***>
        'blnRet = fncSetWaferProcSlotList(intCJIndex%, intGroupNum%, intBatchNum%)
        Call GetInspectSlotNumber(intCJIndex%, intIns1SlotNum%, intIns2SlotNum%)
        blnRet = fncSetWaferProcSlotList(intCJIndex%, intGroupNum%, intBatchNum%, intIns1SlotNum%, intIns2SlotNum%)
        ' <***
        If Not blnRet Then
            fncChangeWaferTakeoutReq = False
            Exit Function
        End If
        
        ' 基板取り出し指示変更要求(ON)
        lngPC_Addr& = 1009&
        lngReadCount& = 1
        intBit% = &H1000
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncChangeWaferTakeoutReq = False
            Exit Function
        End If
        intSNo% = intSNo% + 1
        
    Case 3
        ' 基板動作指示変更確認(ON待ち)
        lngPlcAddr& = 1510&
        intBit% = &H1000
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        If (intWord% And intBit%) = 0 Then
            fncChangeWaferTakeoutReq = True
            Exit Function
        End If

        ' 基板取り出し指示変更可問い合わせ (OFF) &
        ' 基板取り出し指示変更要求(OFF)
        lngPC_Addr& = 1009&
        lngReadCount& = 1
        intBit% = &H1800
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncChangeWaferTakeoutReq = False
            Exit Function
        End If
        intSNo% = 0
    End Select
    
    fncChangeWaferTakeoutReq = True
    
End Function
'----------------------------------------------------------------------------

' 基板動作報告エリアの初期化要求
Private Function fncClearWafeProcSlotReportReq(ByRef intSNo As Integer, ByVal intCJIndex As Integer) As Boolean
    
    Dim Lp1             As Integer
    Dim intRet          As Integer
    Dim intBit          As Integer
    Dim intWord         As Integer
    Dim lngPcAddr       As Long
    Dim lngPlcAddr      As Long
    Dim lngAddr         As Long
    Dim lngValue        As Long
    Dim lngCount        As Long
    Dim strComMsg       As String
    
    
    
    
    strComMsg$ = "fncClearWafeProcSlotReportReq"
    Select Case intSNo%
    
    Case 0
      'Wait    '' ' 待ち
        
'''
'''        '''' >>  martin 20170624
'''
'''        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(1516) And &H20
'''
'''        If intWord% = 32 Then
'''            fg = True
'''        End If
'''
'''        If fg Then
'''            intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(1516) And &H20
'''            If intWord% = 0 Then
'''
'''                intSNo% = intSNo% + 1
'''            End If
'''        End If
'''
'''        '''' <<  martin 20170624
'''

        
    Case 1
        'Clear substrate operation instruction    '''ｭnｲMｰ｣｡ｧｪOｾﾞｧ@ｫ・O  'Wait      ' 基板動作指示をクリアする
        
        lngPcAddr& = DEF_PC_REQ_ADDR + CLng((intCJIndex% - 1) * DEF_SLOT_PROC_AREA_MAX)  ' R18000～
        lngValue& = 0
        For Lp1% = 1 To DEF_SLOT_PROC_AREA_MAX
            lngAddr& = lngPcAddr& + CLng(Lp1% - 1)
            Call subSetMelsecData_Word(lngAddr&, lngValue&, enumMelsecDevice.emdDeviceR)
        Next Lp1%
            
        'Write the board operation instruction information to the PLC with "0000"    ｦbｼgｧ@｡ｧｪOｰﾊｧ@ｫ・OｫHｮｧｪｺPLC｡ｨ0000   ''' ' PLCへ基板動作指示情報を"0000"で書き込む
        
        intRet% = fncPLC_DynamicWrite(strComMsg$, lngPcAddr&, DEF_SLOT_PROC_AREA_MAX, enumMelsecDevice.emdDeviceR)
        If intRet% <> 0 Then
            fncClearWafeProcSlotReportReq = False
            Exit Function
        End If
        
        intSNo% = intSNo% + 1
    
    Case 2
        ' 基板動作指示初期化エリア番号を設定する D1062
        'Set substrate operation instruction initialization area number D1062
        ''ｳ]ｸmｰOｾﾞｧ@ｫ・Oｪ・l､ﾆｰﾏｰ・sｸｹD1062
        '
        lngPcAddr& = DEF_CLEAR_REQ_ADDR
        lngValue& = CLng(intCJIndex%)
        lngCount& = 1
        Call subSetMelsecData_WordBCD(lngPcAddr, lngValue&, enumMelsecDevice.emdDeviceD)
    
        intRet% = fncPLC_DynamicWrite(strComMsg$, lngPcAddr&, lngCount&)
        If intRet% <> 0 Then
            fncClearWafeProcSlotReportReq = False
            Exit Function
        End If
    
        ' 基板動作報告エリアの初期化要求(ON)
        '' 'Request to initialize board operation report area (ON)
        '' ｡ｧｽﾐｨDｪ・l､ﾆｹqｸOｹBｦ豕iｰﾏ｡]ON｡^
        ''
        ''D1009,A  X79A
        ''
        lngPcAddr& = 1009&
        lngCount& = 1
        intBit% = &H400
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit ON
            .RelayData%(lngPcAddr&) = .RelayData%(lngPcAddr&) Or intBit%
        End With
        intRet% = fncPLC_DynamicWrite(strComMsg$, lngPcAddr&, lngCount&)
        Call zsubLog("R18000 clear req D1009.H400 : " & intRet%, True) ' 20240109 allen add
        If intRet% <> 0 Then
            fncClearWafeProcSlotReportReq = False
            Exit Function
        End If
        
        intSNo% = intSNo% + 1
        
        
'''        Call ClearCJPJ     ''''   martin 20170624

        
    Case 3
        'Initialization of board operation report area completed (ON wait)  '''ｪOｾﾞｧ@ｰﾏｰ・i｡]ONｵ･ｫﾝ｡^ｪｺ｡ｧｪ・l､ﾆｧｹｦｨ      ' 基板動作報告エリアの初期化完了(ON待ち)
        
        
        lngPlcAddr& = 1510&
        intBit% = &H400
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        Call zsubLog("R18000 clear D1510.H400 : " & intWord%, True) ' 20240109 allen add
        
        If (intWord% And intBit%) = 0 Then
            fncClearWafeProcSlotReportReq = False
            
            Exit Function
        End If
        
        'Request to initialize board operation report area (OFF)    '''｡ｧｪ・l､ﾆｽﾐｨDｰOｾﾞｧ@ｳiｰﾏｰ・]OFF｡^  ' 基板動作報告エリアの初期化要求(OFF)
        lngPcAddr& = 1009&
        lngCount& = 1
        intBit% = &H400
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngPcAddr&) = .RelayData%(lngPcAddr&) And (Not (intBit%))
        End With
        intRet% = fncPLC_DynamicWrite(strComMsg$, lngPcAddr&, lngCount&)
        
        Call zsubLog("R18000 clear off D1009.H400 : " & intRet%, True) ' 20240109 allen add
        
        If intRet% <> 0 Then
            fncClearWafeProcSlotReportReq = False
            Exit Function
        End If
        
        intSNo% = 0
        
'''         fg = False   ''''   martin 20170624
    
    End Select
    
    fncClearWafeProcSlotReportReq = True
    
End Function

' Ins. 2015/12/01 by Y.Tanabe ***>
' 基板指示の全エリアをクリアする
Private Sub subClearALLWafeProcSlotReportReq(ByRef intSNo As Integer)


    
    Dim Lp1             As Integer
    Dim intRet          As Integer
    Dim intBit          As Integer
    Dim intWord         As Integer
    Dim intMax          As Integer
    Dim lngPcAddr       As Long
    Dim lngPlcAddr      As Long
    Dim lngAddr         As Long
    Dim lngValue        As Long
    Dim lngCount        As Long
    Dim strComMsg       As String
    
    strComMsg$ = "subClearALLWafeProcSlotReportReq"
    Select Case intSNo%
    Case 0
        ' 待ち
        
    Case 1
        ' 基板動作指示をクリアする
        
        lngPcAddr& = DEF_PC_REQ_ADDR   ' R18000
        lngValue& = 0
        intMax% = DEF_CTRLJOB_MAX% * CInt(DEF_SLOT_PROC_AREA_MAX)
        For Lp1% = 1 To intMax%
            lngAddr& = lngPcAddr& + CLng(Lp1% - 1)
            Call subSetMelsecData_Word(lngAddr&, lngValue&, enumMelsecDevice.emdDeviceR)
        Next Lp1%
            
        ' PLCへ基板動作指示情報を"0000"で書き込む
        intRet% = fncPLC_DynamicWrite(strComMsg$, lngPcAddr&, intMax%, enumMelsecDevice.emdDeviceR)
        If intRet% <> 0 Then
            Exit Sub
        End If
        
        intSNo% = 0
    
    End Select
        
End Sub
' <***

' ステージで処理中の基板が存在するかどうか判定する
Public Function IsProcessing_Stage(ByVal intBatchNum As Integer, _
                                   ByVal intLDNum As Integer, _
                                   ByVal intSlotNum As Integer) As Boolean
                                  
    Dim blnRet              As Boolean
    Dim Lp1                 As Long
    Dim lngStageMax         As Long
    Dim intStgLDNum         As Integer
    Dim intStgSlotNum       As Integer
    Dim intStgBatchNum      As Integer
    Dim intStatus           As Integer
    
    blnRet = False
    lngStageMax& = CLng(g_typSystemParam.typWaferMax.intStageMax% - 1)
    For Lp1& = 0 To lngStageMax&

        intStatus% = GetStageProcStatus(Lp1&)
        If intStatus% > 0 Then
            intStgBatchNum% = GetStageBatchNumber(Lp1&)
            intStgLDNum% = GetStageLDCarrierNumber(Lp1&)
            intStgSlotNum% = GetStageLDSlotNumber(Lp1&)
            
            If intBatchNum% = intStgBatchNum% Then
                If intLDNum% = intStgLDNum% Then
                    If intSlotNum% = intStgSlotNum% Then
                        ' ｽﾃｰｼﾞで処理中の基板が見つかった
                        blnRet = True
                        Exit For
                    End If
                End If
            End If
        End If
        
    Next Lp1&
    
    IsProcessing_Stage = blnRet
                                  
End Function

Private Sub InitBatchData(ByVal intBatchNum As Integer)
    Dim typInitBatData  As BatDataType

    If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
        g_typBatData(intBatchNum%) = typInitBatData
    End If

End Sub

' Ins. 2015/10/06 by Y.Tanabe ***>
' ---------------------------------------------------------------------------
' 関数名：zfunSetAlignCorrectionComp
' 機  能：アライメント補正量読取完了
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunSetAlignCorrectionComp(ByVal blnSetOn As Boolean) As Long

    Dim lngRet          As Long     ' 戻り値
    Dim lngPC_Addr      As Long     ' PLCｱﾄﾞﾚｽ
    Dim lngWriteCount   As Long     ' 書込ﾜｰﾄﾞ数
    Dim intBit          As Integer  ' ﾋﾞｯﾄ値
    Dim intAns          As Integer  ' 受け値

    lngRet& = -1
    lngPC_Addr& = 1010&
    lngWriteCount& = 1
    intBit% = &H8000
    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
        If blnSetOn Then
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
        Else
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
        End If
    End With
    intAns% = fncPLC_DynamicWrite%("", lngPC_Addr&, lngWriteCount&)
    lngRet& = intAns%

ExitFunc:
    zfunSetAlignCorrectionComp& = lngRet&

End Function

' Del. 2015/11/19 by Y.Tanabe ***>
'' ---------------------------------------------------------------------------
'' 関数名：fncSetAlignCorrection
'' 機  能：アライメント補正量をﾊﾞｯﾁﾃﾞｰﾀに反映する
'' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
'' ---------------------------------------------------------------------------
'Public Function fncSetAlignCorrection() As Long
'
'    Dim lngRet      As Long     ' 戻り値
'    Dim lngAddr     As Long     ' PLCｱﾄﾞﾚｽ
'    Dim intBatNum   As Integer  ' ﾊﾞｯﾁ番号
'    Dim intCasNum   As Integer  ' ｶｾｯﾄ番号
'    Dim intSlotNum  As Integer  ' ｽﾛｯﾄ番号
'    Dim intWord     As Integer
'    Dim intMax      As Integer
'    Dim strTemp     As String   ' 補正値文字列
'
'    Call Err.Clear
'    On Error GoTo ExitFunc
'
'    lngRet& = -1
'
'    intBatNum% = GetStageBatchNumber(E_StageKind.Alignment)
'    intCasNum% = GetStageLDCarrierNumber(E_StageKind.Alignment)
'    intSlotNum% = GetStageLDSlotNumber(E_StageKind.Alignment)
'    If intBatNum% < 1 Or MDEF_BAT_MAX% < intBatNum% Then
'        lngRet& = -2
'        GoTo ExitFunc
'    End If
'
'    If intCasNum% < 1 Or 2 < intCasNum% Then
'        lngRet& = -3
'        GoTo ExitFunc
'    End If
'
'    intMax% = g_typSystemParam.typWaferMax.intMaxWafer(intCasNum% - 1)
'    If intSlotNum% < 1 Or intMax% < intSlotNum% Then
'        lngRet& = -4
'        GoTo ExitFunc
'    End If
'
'    ' アライメント補正量X取得
'    lngAddr& = 1772&
'    intWord = fncGetMelsecData_Word(lngAddr&)
'    strTemp$ = Format$(CSng(intWord%) / 100!, "0.00")
'    g_typBatData(intBatNum%).typWafer(intSlotNum%).strAlignCorrectionX$ = strTemp$  ' 補正量X
'
'    ' アライメント補正量X取得
'    lngAddr& = 1773&
'    intWord = fncGetMelsecData_Word(lngAddr&)
'    strTemp$ = Format$(CSng(intWord%) / 100!, "0.00")
'    g_typBatData(intBatNum%).typWafer(intSlotNum%).strAlignCorrectionY$ = strTemp$  ' 補正量Y
'
'    lngRet& = 0
'
'ExitFunc:
'    On Error GoTo 0
'    fncSetAlignCorrection& = lngRet&
'
'End Function
'
'' ---------------------------------------------------------------------------
'' 関数名：zfunGetAlignCorrection
'' 機  能：アライメント補正量読取要求検出
'' 戻り値：Boolean : 結果 True:正常 False:ｴﾗｰ
'' ---------------------------------------------------------------------------
'Private Function zfunGetAlignCorrection(Optional ByVal blnOldValue As Boolean = False) As Boolean
'
'    Dim blnRet      As Boolean  ' 戻り値
'    Dim lngPlcAddr  As Long     ' PLCｱﾄﾞﾚｽ
'    Dim intWord     As Integer  ' ﾜｰﾄﾞ値
'    Dim intBit      As Integer  ' ﾋﾞｯﾄ値
'
'    lngPlcAddr& = 1510&
'    intBit% = &H8000
'    If blnOldValue Then
'        intWord% = SysMelsecResponseData_Old(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
'    Else
'        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
'    End If
'    blnRet = False
'    If (intWord% And intBit%) <> 0 Then
'        blnRet = True
'    End If
'    zfunGetAlignCorrection = blnRet
'
'End Function
' <***

' OCR読取要求
Public Function fncGetOCRReadReq(ByVal intLine As Integer, _
                        Optional ByVal blnOldValue As Boolean = False) As Integer

    Dim lngPlcAddr          As Long
    Dim intRet              As Integer
    Dim intValue            As Integer

    intRet = 0
    lngPlcAddr = 1510
    If blnOldValue Then
        intValue = SysMelsecResponseData_Old(enumMelsecDevice.emdDeviceD).RelayData(lngPlcAddr)
    Else
        intValue = SysMelsecResponseData(enumMelsecDevice.emdDeviceD).RelayData(lngPlcAddr)
    End If
    Select Case intLine
    ' QRコード
    Case 1
        If (intValue And &H80) <> 0 Then
            intRet = 1
        End If
        
    ' WaferID
    Case 2
        If (intValue And &H100) <> 0 Then
            intRet = 1
        End If
        
    ' FrameID
    Case 3
        If (intValue And &H200) <> 0 Then
            intRet = 1
        End If
        
    End Select
    fncGetOCRReadReq = intRet

End Function

Public Function zfunSetIOSSReadComp(ByVal intLine As Integer, ByVal intSetOn As Integer, ByVal lngRes As Long) As Long

    Dim lngRet          As Long
    Dim lngPC_Addr      As Long
    Dim lngWriteCount   As Long
    Dim intBit          As Integer
    Dim intAns          As Integer

    lngRet& = -1
    lngPC_Addr& = 1010
    lngWriteCount& = 1
    If intSetOn <> 0 Then
        Select Case intLine
        ' QRコード
        Case 1
            Select Case lngRes&
            Case 0:     intBit = &H1    ' QRコード読取 正常
            Case -1:    intBit = &H2    ' QRコード読取 異常
            Case -2:    intBit = &H4    ' QRコード読取 不一致
            End Select
        ' WaferID
        Case 2
            Select Case lngRes&
            Case 0:     intBit = &H8    ' WaferID読取 正常
            Case -1:    intBit = &H10   ' WaferID読取 異常
            Case -2:    intBit = &H20   ' WaferID読取 不一致
            End Select
        ' FrameID
        Case 3
            Select Case lngRes&
            Case 0:     intBit = &H40   ' FrameID読取 正常
            Case -1:    intBit = &H80   ' FrameID読取 異常
            Case -2:    intBit = &H100  ' FrameID読取 不一致
            ' Ins. 2015/12/04 by Y.Tanabe ***>
            Case -3:    intBit = &H200  ' FrameID HOST照合
            ' <***
            End Select
        End Select
    Else
        Select Case intLine
        Case 1:     intBit = &H1 Or &H2 Or &H4
        Case 2:     intBit = &H8 Or &H10 Or &H20
        ' Rep. 2015/12/04 by Y.Tanabe ***>
        'Case 3:     intBit = &H40 Or &H80 Or &H100
        Case 3:     intBit = &H40 Or &H80 Or &H100 Or &H200
        ' <***
        End Select
    End If
    
    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
        If intSetOn <> 0 Then
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
        Else
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
        End If
    End With
    intAns% = fncPLC_DynamicWrite%("", lngPC_Addr&, lngWriteCount&)
    lngRet& = intAns%

ExitFunc:
    zfunSetIOSSReadComp& = lngRet&

End Function
' <***

' Ins. 2015/10/14 by Y.Tanabe ***>
' 基板ID読取有効/無効の変化チェック
Public Sub subCheckSubstIDReaderAvailable()

    Dim lngPlcAddr          As Long
    Dim intOldWord          As Integer
    Dim intNewWord          As Integer
    Dim intOld              As Integer
    Dim intNew              As Integer

    If Not IsHostSupport() Then
        Exit Sub
    End If

    ' ID読取有効フラグを取得する
    lngPlcAddr& = 1511&
    intOldWord% = SysMelsecResponseData_Old(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    intNewWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    
    '　QR Codeリーダー有効/無効判定
    intOld% = BitGet(intOldWord%, 0)
    intNew% = BitGet(intNewWord, 0)
    If intOld% <> intNew% Then
        If intNew% > 0 Then
            Call g_clsEventCtrl.HostEvent_QRCodeReaderAvailable
        Else
            Call g_clsEventCtrl.HostEvent_QRCodeReaderUnavailable
        End If
    End If
    
    '　WaferIDリーダー有効/無効判定
    intOld% = BitGet(intOldWord%, 1)
    intNew% = BitGet(intNewWord, 1)
    If intOld% <> intNew% Then
        If intNew% > 0 Then
            Call g_clsEventCtrl.HostEvent_WaferIDReaderAvailable
        Else
            Call g_clsEventCtrl.HostEvent_WaferIDReaderUnavailable
        End If
    End If
    
    '　FrameIDリーダー有効/無効判定
    intOld% = BitGet(intOldWord%, 2)
    intNew% = BitGet(intNewWord, 2)
    If intOld% <> intNew% Then
        If intNew% > 0 Then
            Call g_clsEventCtrl.HostEvent_FrameIDReaderAvailable
        Else
            Call g_clsEventCtrl.HostEvent_FrameIDReaderUnavailable
        End If
    End If
    
End Sub
' <***

' Ins. 2015/11/17 by Y.Tanabe ***>
Public Sub subSetTP(ByRef intData() As Integer)

    Dim lngPcAddr       As Long
    Dim lngCount        As Long

    lngPcAddr& = 1090&
    lngCount& = 6
    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
        .RelayData%(lngPcAddr& + 0) = intData(0)
        .RelayData%(lngPcAddr& + 1) = intData(1)
        .RelayData%(lngPcAddr& + 2) = intData(2)
        .RelayData%(lngPcAddr& + 3) = intData(3)
        .RelayData%(lngPcAddr& + 4) = intData(4)
        .RelayData%(lngPcAddr& + 5) = intData(5)
    End With
    
    Call fncPLC_DynamicWrite("Set TP", lngPcAddr&, lngCount&)

End Sub

' 検査ユニット結果判定画面表示
Private Sub subViewInspectUnit()

    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim intWordOld          As Integer
    Dim intBit              As Integer
    Dim blnOld1             As Boolean
    Dim blnNew1             As Boolean
    Dim blnOld2             As Boolean
    Dim blnNew2             As Boolean
    Dim intStatus           As Integer
    Dim intSlotNum          As Integer
    Dim intBatchNum         As Integer
    
    lngPlcAddr& = 1511&
    intWordOld% = SysMelsecResponseData_Old(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
    
    ' 検査ﾕﾆｯﾄ1 判定
    blnOld1 = intWordOld% And &H100
    blnNew1 = intWord% And &H100
    If (Not blnOld1) And blnNew1 Then
        If Not fncGetFormLoaded("frmWeferCheck") Then
            Load frmWeferCheck
        End If
        
        Call frmWeferCheck.Initial(1)
        intStatus% = GetStageProcStatus(E_StageKind.InspectionTray1_Upper)
        intSlotNum% = GetStageLDSlotNumber(E_StageKind.InspectionTray1_Upper)
        intBatchNum% = GetStageBatchNumber(E_StageKind.InspectionTray1_Upper)
        If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
            If 0 < intSlotNum% And intSlotNum% <= 25 Then
                With g_typBatData(intBatchNum%).typWafer(intSlotNum%)
                    frmWeferCheck.UpperFrameID$ = .strFrameID$
                    frmWeferCheck.UpperCarrierNo = 1
                    frmWeferCheck.UpperSlotNo = intSlotNum%
                End With
            End If
        End If
        intStatus% = GetStageProcStatus(E_StageKind.InspectionTray1_Lower)
        intSlotNum% = GetStageLDSlotNumber(E_StageKind.InspectionTray1_Lower)
        intBatchNum% = GetStageBatchNumber(E_StageKind.InspectionTray1_Lower)
        If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
            If 0 < intSlotNum% And intSlotNum% <= 25 Then
                With g_typBatData(intBatchNum%).typWafer(intSlotNum%)
                    frmWeferCheck.LowerFrameID$ = .strFrameID$
                    frmWeferCheck.LowerCarrierNo = 1
                    frmWeferCheck.LowerSlotNo = intSlotNum%
                End With
            End If
        End If
        Call frmWeferCheck.Show
    End If
    
    blnOld2 = intWordOld% And &H200
    blnNew2 = intWord% And &H200
    If (Not blnOld2) And blnNew2 Then
        If Not fncGetFormLoaded("frmWeferCheck") Then
            Load frmWeferCheck
        End If
        Call frmWeferCheck.Initial(2)
        intStatus% = GetStageProcStatus(E_StageKind.InspectionTray2_Upper)
        intSlotNum% = GetStageLDSlotNumber(E_StageKind.InspectionTray2_Upper)
        intBatchNum% = GetStageBatchNumber(E_StageKind.InspectionTray2_Upper)
        If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
            If 0 < intSlotNum% And intSlotNum% <= 25 Then
                With g_typBatData(intBatchNum%).typWafer(intSlotNum%)
                    frmWeferCheck.UpperFrameID$ = .strFrameID$
                    frmWeferCheck.UpperCarrierNo = 1
                    frmWeferCheck.UpperSlotNo = intSlotNum%
                End With
            End If
        End If
        intStatus% = GetStageProcStatus(E_StageKind.InspectionTray2_Lower)
        intSlotNum% = GetStageLDSlotNumber(E_StageKind.InspectionTray2_Lower)
        intBatchNum% = GetStageBatchNumber(E_StageKind.InspectionTray2_Lower)
        If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX% Then
            If 0 < intSlotNum% And intSlotNum% <= 25 Then
                With g_typBatData(intBatchNum%).typWafer(intSlotNum%)
                    frmWeferCheck.LowerFrameID$ = .strFrameID$
                    frmWeferCheck.LowerCarrierNo = 1
                    frmWeferCheck.LowerSlotNo = intSlotNum%
                End With
            End If
        End If
        Call frmWeferCheck.Show
    End If

    If (blnOld1 And Not blnNew1 And Not blnNew2) Or _
       (blnOld2 And Not blnNew2 And Not blnNew1) Then
        If fncGetFormLoaded("frmWeferCheck") Then
            Unload frmWeferCheck
            Call subSetInspectionResult(0)
        End If
    End If

End Sub

Public Sub subSetInspectionResult(ByVal intValue As Integer)
    
    Dim lngPC_Addr      As Long
    Dim intRet          As Integer
    Dim strComMsg       As String
    
    lngPC_Addr& = 1018&
    strComMsg$ = "Inspection Result"
    
    With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
        .RelayData%(lngPC_Addr&) = intValue%
    End With
        
    intRet% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, 1&)
    
End Sub
' <***

' Ins. 2015/11/19 by Y.Tanabe ***>
' ｱﾗｲﾒﾝﾄｽﾃｰｼﾞ履歴ﾃﾞｰﾀ読取判定
Public Function fncGetALStageHistorySaveData(ByRef intSNo As Integer) As Boolean

    Dim Lp1                 As Integer
    Dim Iret                As Integer
    Dim intWord             As Integer
    Dim intBit              As Integer
    Dim intBatNo            As Integer
    Dim intSlot             As Integer
    Dim lngLp1              As Long
    Dim lngPlcAddr          As Long
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim strComMsg           As String
    
    Static lngTime          As Long

    strComMsg$ = "fncGetALStageHistorySaveData"
    
    Select Case intSNo%
    Case 0
        lngPlcAddr& = 1509&
        intBit% = &H1
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        If (intWord% And intBit%) <> 0 Then

            intBatNo% = GetStageBatchNumber(E_StageKind.Alignment)
            
            '--------------------billy 0215------------------------
            
'            If 0 < intSlot% And intSlot <= 25 Then
'                ' 在荷情報 ﾋﾟｰﾙSt
'                lngPlcAddr& = 1950&
'                With g_typBatData(intBatNo%).typWafer(intSlot%)
'                    ' ｱﾗｲﾒﾝﾄ補正量X(±#.##) mm, Y(±#.##) mm
'                    For Lp1% = 1 To 2
'                        intWord% = fncGetMelsecData_Word(lngPlcAddr& + CLng(Lp1% - 1))
'                        Call WriteTxt2("tets=" & intWord%)
'                        .strAlingHistory(Lp1%) = Format$(CSng(intWord%) / 100!, "0.00")
'                        Call WriteTxt2("tets=" & Format$(CSng(intWord%) / 100!, "0.00"))
'                    Next Lp1%
'                End With
'                Call subBatDataWrite(DEFP_BAT_DATA$, intBatNo%)
'            End If
            
'            'original code
            If (0 < intBatNo%) And (intBatNo% <= MDEF_BAT_MAX%) Then
                intSlot% = GetStageLDSlotNumber(E_StageKind.Alignment)
'                Call WriteTxt2("testw=" & intSlot% & "   " & intBatNo%)
                If 0 < intSlot% And intSlot <= 25 Then
                    ' 在荷情報 ﾋﾟｰﾙSt
                    lngPlcAddr& = 1950&
                    With g_typBatData(intBatNo%).typWafer(intSlot%)
                        ' ｱﾗｲﾒﾝﾄ補正量X(±#.##) mm, Y(±#.##) mm
                        
                        For Lp1% = 1 To 2
                            intWord% = fncGetMelsecData_Word(lngPlcAddr& + CLng(Lp1% - 1))
                            Dim tmp1 As String
                            tmp1 = Format$(CSng(intWord%) / 100!, "0.00")
                            tmp1 = Replace$(tmp1, ",", ".")
                            .strAlingHistory(Lp1%) = tmp1
                        Next Lp1%
                    End With
                    Call subBatDataWrite(DEFP_BAT_DATA$, intBatNo%)
                End If
            End If
            '--------------------billy 0215------------------------
            
            lngPC_Addr& = 1011&
            lngReadCount& = 1
            intBit% = &H1
            With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                ' Bit ON
                .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
            End With

            Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
            If Iret% <> 0 Then
                fncGetALStageHistorySaveData = False
                Exit Function
            End If
            lngTime& = GetTickCount&() And &H7FFFFFFF
            intSNo% = intSNo% + 1
        End If
        
    Case 1
        lngPlcAddr& = 1509&
        intBit% = &H1
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        If (intWord% And intBit%) <> 0 Then
            If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= MDEF_INTERFACE_TIMEOUT& Then
                ' TimeOut
            Else
                fncGetALStageHistorySaveData = True
                Exit Function
            End If
        End If
        lngPC_Addr& = 1011&
        lngReadCount& = 1
        intBit% = &H1
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncGetALStageHistorySaveData = False
            Exit Function
        End If
        intSNo% = intSNo% + 1
        
    Case Else
        intSNo% = 0
    
    End Select
    
    fncGetALStageHistorySaveData = True
    
End Function
'----------------------------------------------------------------------------

' ﾚｰｻﾞｰｽﾃｰｼﾞ履歴ﾃﾞｰﾀ読取判定
Public Function fncGetLaserStageHistorySaveData(ByRef intSNo As Integer) As Boolean

    Dim Lp1                 As Integer
    Dim Iret                As Integer
    Dim intWord             As Integer
    Dim intValue            As Integer
    Dim intBit              As Integer
    Dim intBatNo            As Integer
    Dim intSlot             As Integer
    Dim lngLp1              As Long
    Dim lngWork             As Long
    Dim lngPlcAddr          As Long
    Dim lngPlcAddr2         As Long
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim strValue            As String
    Dim strComMsg           As String
    
    Static lngTime          As Long

    strComMsg$ = "fncGetLaserStageHistorySaveData"
    
    Select Case intSNo%

        Case 0
            lngPlcAddr& = 1509&
            intBit% = &H2
            intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)

            If (intWord% And intBit%) <> 0 Then
            
                intBatNo% = GetStageBatchNumber(E_StageKind.TurnTableLaser)

                If (0 < intBatNo%) And (intBatNo% <= MDEF_BAT_MAX%) Then
                    intSlot% = GetStageLDSlotNumber(E_StageKind.TurnTableLaser)

                    If 0 < intSlot% And intSlot <= 25 Then
                        lngPlcAddr& = 1960&
                        lngPlcAddr2& = 1757&

                        With g_typBatData(intBatNo%).typWafer(intSlot%)

                            ' ﾚｰｻﾞ?z?圧(PLCからマイナス値を取得し、表示はプ?スに変換して表示する)
                            For Lp1% = 1 To 6
                                intWord% = fncGetMelsecData_Word(lngPlcAddr& + CLng(Lp1% - 1))
                                intValue% = intWord% ' And &H7FFF 20230109 allen mark
                                strValue$ = Format$(CSng(intValue%) / 10!, "#0.0")

                                If intWord% > 0 Then
                                    strValue$ = "-" & strValue$
                                End If

                                .strLaserHistory(Lp1%) = strValue$
                                '---------------------billy 1215-------------------------
                                '                            lngPlcAddr& = 1757&
                                '                            For intIp = .lblPres.LBound To 5
                                '                                lngWork& = fncGetMelsecData_Word(lngPlcAddr&)
                                '                                If lngWork& < 0 Then
                                '                                    strString$ = "-" & CStr(Abs(lngWork \ 10)) & "." & CStr(Abs(lngWork Mod 10))
                                '                                Else
                                '                                    strString$ = CStr(Abs(lngWork \ 10)) & "." & CStr(Abs(lngWork Mod 10))
                                '                                End If
                                '                                .lblPres(intIp%).Caption = strString$
                                '                                lngPlcAddr& = lngPlcAddr + 1
                                '                            Next intIp
                            
                                '                            lngWork& = fncGetMelsecData_Word(lngPlcAddr2& + CLng(Lp1% - 1))
                                '                            If lngWork& < 0 Then
                                '                                strValue$ = "-" & CStr(Abs(lngWork& \ 10)) & "." & CStr(Abs(lngWork& Mod 10))
                                '                            Else
                                '                                strValue$ = CStr(Abs(lngWork& \ 10)) & "." & CStr(Abs(lngWork& Mod 10))
                                '                            End If
                                '                            .strLaserHistory(Lp1%) = strValue$
                                '                            lngPlcAddr2& = lngPlcAddr2& + 1
                                ' 20230109 allen mark
                                '                            Select Case Lp1%
                                '
                                '                                Case 1
                                '                                    g_lblPres1_min = g_lblPres1_min 'g_lblPres1_min = g_lblPres1_min / 10 20230104 allen mark for wilson
                                '                                    .strLaserHistory(Lp1%) = CStr(g_lblPres1_min)
                                '                                Case 2
                                '                                    g_lblPres1_max = g_lblPres1_max 'g_lblPres1_max = g_lblPres1_max / 10
                                '                                    .strLaserHistory(Lp1%) = CStr(g_lblPres1_max)
                                '                                Case 3
                                '                                    g_lblPres2_min = g_lblPres2_min 'g_lblPres2_min = g_lblPres2_min / 10
                                '                                    .strLaserHistory(Lp1%) = CStr(g_lblPres2_min)
                                '                                Case 4
                                '                                    g_lblPres2_max = g_lblPres2_max 'g_lblPres2_max = g_lblPres2_max / 10
                                '                                    .strLaserHistory(Lp1%) = CStr(g_lblPres2_max)
                                '                                Case 5
                                '                                    .strLaserHistory(Lp1%) = CStr(g_lblPres3_min)
                                '                                Case 6
                                '                                    .strLaserHistory(Lp1%) = CStr(g_lblPres3_max)
                                '
                                '                            End Select

                                '---------------------billy 1215-------------------------
                                '20230109 allen add
                                Select Case Lp1%
                            
                                    Case 1
                                        .strLaserHistory(Lp1%) = strValue$

                                    Case 2

                                        .strLaserHistory(Lp1%) = strValue$

                                    Case 3

                                        .strLaserHistory(Lp1%) = strValue$

                                    Case 4

                                        .strLaserHistory(Lp1%) = strValue$

                                    Case 5
                                        .strLaserHistory(Lp1%) = strValue$

                                    Case 6
                                        .strLaserHistory(Lp1%) = strValue$
                                    
                                End Select

                            Next Lp1%

                        End With

                        Call subBatDataWrite(DEFP_BAT_DATA$, intBatNo%)
                    End If
                End If
            
                lngPC_Addr& = 1011&
                lngReadCount& = 1
                intBit% = &H2

                With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                    ' Bit ON
                    .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
                End With

                Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)

                If Iret% <> 0 Then
                    fncGetLaserStageHistorySaveData = False
                    Exit Function
                End If

                lngTime& = GetTickCount&() And &H7FFFFFFF
                intSNo% = intSNo% + 1
            End If
        
        Case 1
            lngPlcAddr& = 1509&
            intBit% = &H2
            intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)

            If (intWord% And intBit%) <> 0 Then
                If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= MDEF_INTERFACE_TIMEOUT& Then
                    ' TimeOut
                Else
                    fncGetLaserStageHistorySaveData = True
                    Exit Function
                End If
            End If

            lngPC_Addr& = 1011&
            lngReadCount& = 1
            intBit% = &H2

            With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                ' Bit OFF
                .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
            End With

            Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)

            If Iret% <> 0 Then
                fncGetLaserStageHistorySaveData = False
                Exit Function
            End If

            intSNo% = intSNo% + 1
        
        Case Else
            intSNo% = 0
    
    End Select
    
    fncGetLaserStageHistorySaveData = True
    
End Function
'----------------------------------------------------------------------------

' ﾋﾟｰﾙｽﾃｰｼﾞ履歴ﾃﾞｰﾀ読取判定
Public Function fncGetPeelStageHistorySaveData(ByRef intSNo As Integer) As Boolean

    Dim Lp1                 As Integer
    Dim Iret                As Integer
    Dim intWord             As Integer
    Dim intValue            As Integer
    Dim intBit              As Integer
    Dim intBatNo            As Integer
    Dim intSlot             As Integer
    Dim lngLp1              As Long
    Dim lngPlcAddr          As Long
    Dim lngPC_Addr          As Long
    Dim lngReadCount        As Long
    Dim strValue            As String
    Dim strComMsg           As String
    
    Static lngTime          As Long

    strComMsg$ = "fncGetPeelStageHistorySaveData"
    
    Select Case intSNo%
    Case 0
        lngPlcAddr& = 1509&
        intBit% = &H4
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        If (intWord% And intBit%) <> 0 Then
            
            intBatNo% = GetStageBatchNumber(E_StageKind.TurnTablePeel)
            If (0 < intBatNo%) And (intBatNo% <= MDEF_BAT_MAX%) Then
                intSlot% = GetStageLDSlotNumber(E_StageKind.TurnTablePeel)
                If 0 < intSlot% And intSlot <= 25 Then
                    ' 在荷情報 ﾋﾟｰﾙSt
                    lngPlcAddr& = 1970&
                    With g_typBatData(intBatNo%).typWafer(intSlot%)
                        ' ﾋﾟｰﾙ吸着圧(PLCからマイナス値を取得し、表示はプラスに変換して表示する)
                        For Lp1% = 1 To 6
                            intWord% = fncGetMelsecData_Word(lngPlcAddr& + CLng(Lp1% - 1))
                            intValue% = intWord% 'And &H7FFF ' 20230109 allen mark
                            strValue$ = Format$(CSng(intValue%) / 10!, "#0.0")
                            
                            If intWord% > 0 Then
                                strValue$ = "-" & strValue$
                            End If
                            .strPeelHistory(Lp1%) = strValue$
                            '20230109 allen mark
                            '----------------------------billy 1215------------------------------
'                            Select Case Lp1%
'
'                                Case 1
'                                    g_lblPres4_min = g_lblPres4_min 'g_lblPres4_min = g_lblPres4_min / 10 20230104 allen mark for wilson
'                                    .strPeelHistory(Lp1%) = CStr(g_lblPres4_min)
'                                Case 2
'                                    g_lblPres4_max = g_lblPres4_max 'g_lblPres4_max = g_lblPres4_max / 10
'                                    .strPeelHistory(Lp1%) = CStr(g_lblPres4_max)
'                                Case 3
'                                    g_lblPres5_min = g_lblPres5_min 'g_lblPres5_min = g_lblPres5_min / 10
'                                    .strPeelHistory(Lp1%) = CStr(g_lblPres5_min)
'                                Case 4
'                                    g_lblPres5_max = g_lblPres5_max 'g_lblPres5_max = g_lblPres5_max / 10
'                                    .strPeelHistory(Lp1%) = CStr(g_lblPres5_max)
'                                Case 5
'                                    .strPeelHistory(Lp1%) = CStr(g_lblPres6_min)
'                                Case 6
'                                    .strPeelHistory(Lp1%) = CStr(g_lblPres6_max)
'
'                            End Select
'
                            '----------------------------billy 1215------------------------------
                                                            '20230109 allen add
                                Select Case Lp1%
                            
                                    Case 1
                                        .strPeelHistory(Lp1%) = strValue$

                                    Case 2

                                        .strPeelHistory(Lp1%) = strValue$

                                    Case 3

                                        .strPeelHistory(Lp1%) = strValue$

                                    Case 4

                                        .strPeelHistory(Lp1%) = strValue$

                                    Case 5
                                        .strPeelHistory(Lp1%) = strValue$

                                    Case 6
                                        .strPeelHistory(Lp1%) = strValue$
                                    
                                End Select
                        Next Lp1%
                    End With
                    Call subBatDataWrite(DEFP_BAT_DATA$, intBatNo%)
                End If
            End If
            
            lngPC_Addr& = 1011&
            lngReadCount& = 1
            intBit% = &H4
            With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                ' Bit ON
                .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or intBit%
            End With
            Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
            If Iret% <> 0 Then
                fncGetPeelStageHistorySaveData = False
                Exit Function
            End If
            lngTime& = GetTickCount&() And &H7FFFFFFF
            intSNo% = intSNo% + 1
        End If
        
    Case 1
        lngPlcAddr& = 1509&
        intBit% = &H4
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)
        If (intWord% And intBit%) <> 0 Then
            If (((GetTickCount&() And &H7FFFFFFF) - lngTime&) And &H7FFFFFFF) >= MDEF_INTERFACE_TIMEOUT& Then
                ' TimeOut
            Else
                fncGetPeelStageHistorySaveData = True
                Exit Function
            End If
        End If
        lngPC_Addr& = 1011&
        lngReadCount& = 1
        intBit% = &H4
        With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
            ' Bit OFF
            .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
        End With
        Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)
        If Iret% <> 0 Then
            fncGetPeelStageHistorySaveData = False
            Exit Function
        End If
        intSNo% = intSNo% + 1
        
    Case Else
        intSNo% = 0
    
    End Select
    
    fncGetPeelStageHistorySaveData = True
    
End Function
'----------------------------------------------------------------------------
' <***


''
''''' >> martin 20170622

'steven 20170622 [test]
Public Sub GetPLCSlot(ByVal intCJIndex As Integer, _
                           ByVal intIndex As Integer, _
                           ByRef intStatus As Integer, _
                           ByRef intLDNum As Integer, _
                           ByRef intSlotNum As Integer, _
                           ByRef intBatchNum As Integer)
    
    Dim intValue        As Integer
    Dim lngAddr         As Long
    Dim strValue        As String
    
    lngAddr& = DEF_PLC_REPORT_ADDR + CLng((intCJIndex% - 1) * DEF_SLOT_PROC_AREA_MAX)
    intValue = fncGetMelsecData_Word(lngAddr&, False, enumMelsecDevice.emdDeviceR)

    intBatchNum% = Hex(&HFF And intValue%)

    lngAddr& = DEF_PLC_REPORT_ADDR + CLng((intCJIndex% - 1) * DEF_SLOT_PROC_AREA_MAX) + CLng(intIndex%)

    intValue% = fncGetMelsecData_Word(lngAddr&, False, enumMelsecDevice.emdDeviceR)
    strValue$ = Right$("0000" & Hex(intValue%), 4)
    intStatus% = CInt("&H" & Left$(strValue$, 1))
    intLDNum% = CInt(Mid$(strValue$, 2, 1))
    intSlotNum% = CInt(Right$(strValue$, 2))

End Sub



'steven 20170622 [test]
Public Sub GetPCSlot(ByVal intCJIndex As Integer, _
                           ByVal intIndex As Integer, _
                           ByRef intStatus As Integer, _
                           ByRef intLDNum As Integer, _
                           ByRef intSlotNum As Integer, _
                           ByRef intBatchNum As Integer)
    
    Dim intValue        As Integer
    Dim lngAddr         As Long
    Dim strValue        As String
    
    lngAddr& = DEF_PC_REQ_ADDR + CLng((intCJIndex% - 1) * DEF_SLOT_PROC_AREA_MAX)
    intValue = fncGetMelsecData_Word(lngAddr&, False, enumMelsecDevice.emdDeviceR)
    intBatchNum% = Hex(intValue%)
    
    lngAddr& = DEF_PC_REQ_ADDR + CLng((intCJIndex% - 1) * DEF_SLOT_PROC_AREA_MAX) + CLng(intIndex%)
    intValue% = fncGetMelsecData_Word(lngAddr&, False, enumMelsecDevice.emdDeviceR)
    strValue$ = Right$("0000" & Hex(intValue%), 4)
    intStatus% = CInt("&H" & Left$(strValue$, 1))
    intLDNum% = CInt(Mid$(strValue$, 2, 1))
    intSlotNum% = CInt(Right$(strValue$, 2))

End Sub

''
''''' << martin 20170622

''

'steven 20170810 top
'access mode､ﾁｴｫｧｹｦｨ､~､Wｳ・
Public Sub Check_AcsModeOK(ByVal intPTN As Integer, _
                            ByVal blnAuto As Boolean)
    Dim typHSMSSystemParam  As HSMSSystemParamType
    
    If fncGetAscModeOK(intPTN, blnAuto) Then
        If blnAuto Then
            Call Set_AccessModeState(intPTN, E_AccessModeState.AccessModeAuto)
'            typHSMSSystemParam.intInitPortMode(intPTN) = CInt(E_AccessModeState.AccessModeAuto)

        Else
            Call Set_AccessModeState(intPTN, E_AccessModeState.AccessModeManual)
'            typHSMSSystemParam.intInitPortMode(intPTN) = CInt(E_AccessModeState.AccessModeManual)

        End If
        g_lngChkAscModeOK(intPTN) = 2 'change ok & event report ok
    End If

End Sub

Private Function fncGetAscModeOK(ByVal intPTN As Integer, _
                                 ByVal blnAuto As Boolean)
    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim intBit              As Integer
'<--- del. 2018/11/27 J.Hsieh --->
    If intPTN <= 2 Then
        lngPlcAddr& = 1540 + intPTN  'LP1:1541,LP2:1542
        intBit% = IIf(blnAuto, &H2, &H1)
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)

        If (intWord% And intBit%) <> 0 Then
            fncGetAscModeOK = True
        Else
            fncGetAscModeOK = False
        End If

    Else
        lngPlcAddr& = 1525 + intPTN   'LP3:1528.12,LP4:1529.12
        intBit% = &H1000
        intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)

        If (Get_AccessModeState(intPTN) = AccessModeAuto) Then
            If (intWord% And intBit%) = 0 Then
                fncGetAscModeOK = True
            Else
                fncGetAscModeOK = False
            End If

        ElseIf (Get_AccessModeState(intPTN) = AccessModeManual) Then
            If (intWord% And intBit%) <> 0 Then
                fncGetAscModeOK = True
            Else
                fncGetAscModeOK = False
            End If
        End If
    End If

End Function

Public Function fncGetTapeEmpty() As Boolean
    Dim lngPlcAddr          As Long
    Dim intWord             As Integer
    Dim intBit              As Integer

    ' 自動起動可
    lngPlcAddr& = 30025
    intBit% = &HC000
    intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceR).RelayData%(lngPlcAddr&)

    If (intWord% And intBit%) <> 0 Then
        fncGetTapeEmpty = True
    Else
        fncGetTapeEmpty = False
    End If
End Function

'steven 20170810 down

'steven 20170816 top
Public Sub Check_AccessMode()
    Dim lngPTN     As Long
    Dim blnAuto    As Boolean
    Dim blnRet     As Boolean
    
    
    For lngPTN = 1 To 4
        blnRet = False
        If g_blnSetAscMode(lngPTN) Then
'        Debug.Print Format(Now, "nnss")
            blnAuto = g_blnChangeMode(lngPTN)
            blnRet = SetAccessModeChange(lngPTN, blnAuto)
            If blnRet Then
                g_blnSetAscMode(lngPTN) = False
            Else
'                Debug.Print "PTN= " & lngPTN & " ,blnRet= " & blnRet
            End If
'            Debug.Print Format(Now, "nnss")
        End If
    Next lngPTN
    
'    Debug.Print Format(FileDateTime("D:\Scientech\Regist300\Exe\" & App.EXEName & ".exe"), "yymmdd")
End Sub

                
'steven 20170816 down
Public Sub WriteTxt2(s As String) 'billy 1015
    Dim sFileText As String
    Dim sFinal As String
    Dim iFileNo As Integer
    iFileNo = FreeFile
    
    'make dir
    If Dir("D:\Scientech\" & SYS_SUB_DIR & "Logs\MonitorSystem\EventLOG\" & Format$(Date$, "yyyyddmm") & "\") = "" Then
        MkDir "D:\Scientech\" & SYS_SUB_DIR & "Logs\MonitorSystem\EventLOG\" & Format$(Date$, "yyyyddmm") & "\"
    End If
    
    If Dir("D:\Scientech\" & SYS_SUB_DIR & "Logs\MonitorSystem\EventLOG\" & Format$(Date$, "yyyyddmm") & "\test.log") = "" Then
        Open "d:\Test.txt" For Output As #iFileNo
        Close #iFileNo
    End If

    iFileNo = FreeFile 'Don't assume the last file number is free to use
    Open "D:\Scientech\" & SYS_SUB_DIR & "Logs\MonitorSystem\EventLOG\" & Format$(Date$, "yyyyddmm") & "\test.log" For Append As #iFileNo
'    Debug.Print "D:\Scientech\K018040217\Logs\MonitorSystem\EventLOG\" & Format$(Date$, "yyyyddmm") & "\test.log"
    Write #iFileNo, s
    Close #iFileNo
End Sub
'Sub CancelJobFinish() ' 20230323 allen mark
'    If 1 = fncGetMelsecData_Word(1767&) Then
'            With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
'                .RelayData%(1767&) = 0
'            End With
'            Call fncPLC_DynamicWrite("CarrierIn_Sequence", 1767&, 1&)
'    End If
'End Sub
'

'akliu20240822 insert with CCD trigger step function
Public Function fncSetPLC_CCD_File(ByRef intSNo As Integer) As Boolean
        '<EhHeader>
        On Error GoTo PROC_ERROR
        '</EhHeader>

        Dim Iret                As Integer
        Dim intLp1              As Integer
        Dim strComMsg           As String
        Dim lngPlcAddr          As Long
        Dim lngPC_Addr          As Long
        Dim lngReadCount        As Long
        Dim intWord             As Integer
        Dim intBit              As Integer
        Dim intBatNo            As Integer
        Dim intSlot             As Integer
        Static lngTime          As Long
    
        Dim strCmd              As String
        
        Dim intLastSNo As Integer 'akliu20241101 keep intSNo
        
        intLastSNo% = intSNo%

100     strComMsg$ = "CCD_FileDataWrite"

102     Select Case intSNo%

            Case 0
104             lngPlcAddr& = 1510&
106             intBit% = &H2000 'bitD
108             intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)

110             If (intWord% And intBit%) <> 0 Then
            
112                 If commCCD.Winsock.State <> 7 Then
                        'disconnect
114                     intSNo% = 99
                    Else
                
                        'get STW, give CCD trun on mode
116                     strCmd$ = "R0"
                
118                     Call commCCD.Winsock.SendData(strCmd$ & vbCr)
120                     Call WriteLogCCD(strCmd$, [1.Send])
122                     commCCD.lngTimeout = 0
124                     intSNo% = 9 'temp to timeout

                    End If

                End If

                Exit Function
            
126         Case 1

                'recv R0,send STW get passed last 2 Lot from PLC
                'Modify By Guoyan 20241224 PLCｨ岺ﾈ10671 -> 10673
128             lngPlcAddr& = 10673&
130             intBatNo% = fncGetMelsecData_WordBCD(lngPlcAddr&, , emdDeviceR)

                'akliu20230621 insert first 2 batch data 0
132             If intBatNo = 0 Then intBatNo = 1
134             modCCD.intBatch = intBatNo

136             If (0 < intBatNo%) And (intBatNo% <= MDEF_BAT_MAX%) Then
                    'get slot No
138                 lngPlcAddr& = 10671&
140                 intWord% = fncGetMelsecData_WordBCD(lngPlcAddr&, , emdDeviceR)
142                 intLp1% = intWord \ 100 'akliu20241206 modify intWord mod 100 to intWord \100

144                 If intLp1 = 0 Then intLp1 = 1
                                
146                 intSlot% = intWord Mod 100

                    'akliu20230621 insert first 2 batch data 0
148                 If intSlot = 0 Then intSlot = 1
150                 modCCD.intPort = intLp1
152                 modCCD.intSlot = intSlot

154                 modCCD.strImgName = g_typBatData(intBatNo%).strLot
                    
156                 If (1 <= intSlot%) And (intSlot% <= 25) Then
                        
                        'Modify By Guoyan 20241224 ｨⅢotIDｧ�ｦｨWaferID
158                     strCmd$ = "STW,0," & Chr(34) & g_typBatData(intBatNo%).typWafer(intSlot%).strWaferID & "_" & Format(intSlot, "00")
                            
160                     Call commCCD.Winsock.SendData(strCmd$ & vbCr)
                        
                        'Modify By Guoyan 20241224 LogｷsｼWR10671ｭﾈ
162                     Call WriteLogCCD(strCmd$ & " - R10671 = " & intWord%, [1.Send])
                        
                        'send OK
164                     commCCD.lngTimeout = 0
166                     intSNo% = 9 'temp to timeout

                    Else
                        'wrong slot No
168                     intSNo% = 99

                    End If

                Else
                    'Wrong Batch No
170                 intSNo% = 99

                End If

                Exit Function

172         Case 2
        
                'get STW, give CCD trigger command
174             strCmd$ = "TA"
                
176             Call commCCD.Winsock.SendData(strCmd$ & vbCr)
178             Call WriteLogCCD(strCmd$, [1.Send])
            
180             commCCD.lngTimeout = 0
182             intSNo% = 9 'temp to timeout

                Exit Function

184         Case 3
        
186             If commCCD.blnGetBMP Then
188                 commCCD.blnGetBMP = False

190                 lngPC_Addr& = 1010&
192                 lngReadCount& = 1

                    'reset result
194                 intBit% = &H2000

196                 With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                        ' Bit On
198                     .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or (intBit%)
                    End With

200                 Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)

202                 If Iret% = 0 Then
204                     intSNo% = 10
                    End If

                End If

                Exit Function

206         Case 9

208             commCCD.lngTimeout = commCCD.lngTimeout + 1

210             If commCCD.lngTimeout >= 3 Then
212                 commCCD.lngTimeout = 0
            
214                 intSNo% = 99
                End If

216         Case 10

                'confirm PLC off
218             lngPlcAddr& = 1510&
220             intBit% = &H2000
222             intWord% = SysMelsecResponseData(enumMelsecDevice.emdDeviceD&).RelayData%(lngPlcAddr&)

224             If (intWord% And intBit%) = 0 Then

226                 lngPC_Addr& = 1010&
228                 lngReadCount& = 1

                    'reset result
230                 intBit% = &H2000 Or &H4000

232                 With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                        ' Bit OFF
234                     .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) And (Not (intBit%))
                    End With

236                 Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)

238                 If Iret% = 0 Then
240                     intSNo% = 0
                    End If

                End If

                Exit Function

242         Case 99
        
244             lngPC_Addr& = 1010&
246             lngReadCount& = 1

                'NG
248             intBit% = &H4000

250             With SysMelsecResponseData(enumMelsecDevice.emdDeviceD&)
                    ' Bit On
252                 .RelayData%(lngPC_Addr&) = .RelayData%(lngPC_Addr&) Or (intBit%)
                End With

254             Iret% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr&, lngReadCount&)

256             If Iret% = 0 Then
                
258                 intSNo% = 10

                End If

                Exit Function

260         Case Else
262             intSNo% = 0
                Exit Function
        End Select

264     fncSetPLC_CCD_File = True

        'akliu20241101 insert
        If intLastSNo% <> intSNo% Then
        Call zsubLog("MonitorMainModule.fncSetPLC_CCD_File", "[" & intLastSNo% & "] ->[" & intSNo% & "]")
        End If


    '<EhFooter>
PROC_EXIT:
        Exit Function

PROC_ERROR:
'        Call WriteLogCCD("MonitorMainModule.fncSetPLC_CCD_File" & Erl)
        Call zsubLog("MonitorMainModule.fncSetPLC_CCD_File", Erl, True)
        
        GoTo PROC_EXIT
    '</EhFooter>
End Function
