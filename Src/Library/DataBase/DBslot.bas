Attribute VB_Name = "DbslotModule"
'============================================================================
'
'       ウェハー剥離装置
'
'           [ Lot history Code Module ]
'
'           ロット履歴記録(コードモジュール)
'
'----------------------------------------------------------------------------
'
'
'                           V2.1  1st-Revision  2001/02/14  by s.tosa
'                                               ロット履歴記録
'
'============================================================================
Option Explicit


' ==================================================================
'   定数宣言
' ==================================================================
Private Const MDEF_OP_DEF_LOG_DATE_MAX  As Integer = 30

' ==================================================================
'   構造体宣言
' ==================================================================


Private m_strLotHisDir              As String

Private m_clsLotLog                 As TextLogClass     ' TextLogClass
' ------------------------------------------------------------------
Public PeelCount2           As String '1001
Public PeelLength2          As String '1002
Public DBProcessStart2      As String '4001
Public DBProcessEnd2        As String '4002
Public DBProcessJobID2      As String '4003
Public DBControlJobID2      As String '4004
Public DBLoadPortNo2        As String '4005
Public DBUnloadPortNo2      As String '4006
Public DBGlassUnloadPortNo2 As String '4007
Public DBLoadCarrierID2     As String '4008
Public DBWaferUnloadCarrierID2     As String '4009
Public DBGlassUnloadCarrierID2     As String '4010
Public DBParameterID2       As String '4011
Public DBProcessNumber2     As String '4012
Public DBProcessNumberResults2      As String '4013
Public DBGlassUnloadNumber2     As String '4014
Public DBRecipeNo2          As String '4015
Public DBRecipeID2          As String '4016
Public DBRecipeEntry2       As String '4017
Public DBFrameID2           As String '4018
Public DBReadingFrameID2    As String '4019
Public DBWaferID2           As String '4020
Public DBReadingWaferID2    As String '4021
Public DBGlassID2           As String '4022
Public DBReadingQRCode2     As String '4023
Public DBTableID2           As String '4024
Public DBLaserCurrent2      As String '4025
Public DBLaserSpeed2        As String '4026
Public DBLaserFrequency2    As String '4027
Public DBLaserTime2         As String '4028
Public DBLaserFileName2     As String '4029
Public DBLaserInitialPower2 As String '4030
Public DBLaserOffset2       As String '4031
Public DBAlignmentXOffset2  As String '4032
Public DBAlignmentYOffset2  As String '4033
Public DBLaserStageWaferPressureMin2     As String '4034
Public DBLaserStageWaferPressureMax2     As String '4035
Public DBLaserStageTapePressureMin2      As String '4036
Public DBLaserStageTapePressureMax2      As String '4037
Public DBLaserStageFramePressureMin2     As String '4038
Public DBLaserStageFramePressureMax2     As String '4039
Public DBPeelStageWaferPressureMin2      As String '4040
Public DBPeelStageWaferPressureMax2      As String '4041
Public DBPeelStageTapePressureMin2       As String '4042
Public DBPeelStageTapePressureMax2       As String '4043
Public DBPeelStageFramePressureMin2      As String '4044
Public DBPeelStageFramePressureMax2      As String '4045
Public DBPeelTorqueMax2     As String '4046
Public DBDemountTorqueMax2  As String '4047
Public DBWaferEndData2      As String '4048
Public DBWaferUnloadPort2   As String '4049
Public DBWaferUnloadSlot2   As String '4050
Public DBGlassUnloadPort2   As String '4051
Public DBGlassUnloadSlot2   As String '4052
Public DBAccount2           As String '4053

' Host Log Classの初期化
Public Sub subInitLotLog( _
    Optional ByVal intLimit As Integer = MDEF_OP_DEF_LOG_DATE_MAX%)

    Dim strLogFolder    As String

    Err.Clear: On Error Resume Next

    Set m_clsLotLog = Nothing
    Set m_clsLotLog = New TextLogClass

    strLogFolder$ _
        = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_DATABASE_DIR$ & SYS_LOT_LOG_DIR$

    m_strLotHisDir$ = strLogFolder$

    If Len(Trim$(Dir$(strLogFolder$, vbDirectory))) <= 0 Then

        MkDir strLogFolder$
    End If

    Call m_clsLotLog.subInitLogSetting(strLogFolder$, intLimit%)

End Sub
' ------------------------------------------------------------------

Public Sub subDeleteLotLog()

    Call m_clsLotLog.subDeleteLog

End Sub
' ------------------------------------------------------------------

Public Sub subTerminateLotLog()

    Set m_clsLotLog = Nothing

End Sub
' ------------------------------------------------------------------

' ロットヒストリ記録
Public Function fncSaveTheLotHistory(ByRef typBatData As BatDataType, _
                                     Optional ByVal intSlotNum As Integer = 0) As Integer

    Dim strTitle            As String
    Dim intResult           As Integer
    Dim intGroupNum         As Integer
    Dim strMsg              As String
    Dim blnRet              As Boolean
    Dim intRet              As Integer
    Dim strEventTime        As String
    Dim strStatTime         As String
    Dim strEndTime          As String
    Dim strTimework         As String
    Dim strRecipe           As String
    Dim strWaferID          As String

    On Error Resume Next

    intResult% = 0

    ' 記録判定(DB使用有無)
    If g_typSystemParam.typFunction.intDBSuport% = 0 Then
        Exit Function
    End If

    ' ?ット?歴データをセットする
    strMsg$ = ""
'20210706 allen del.
'<--- 2018/12/21 Increase DBSVID
'    ' 52 =  SVID Number After 4000
'    Dim strDBMsg(1 To 53)            As String
'
'    '<--- 2018/12/21 J.Hsieh Increase DBSVID
'    Dim i As Integer
'        For i = 0 To (UBound(strDBMsg) - 1)
'            Call g_clsStatusCtrl.SetSVID_DBData(E_SvidList.DBProcessStart + i, strDBMsg(i + 1))
'        Next i
' --->

'<*** 2018/12/21 Increase DBSVID
    With typBatData
        strMsg$ = ""
        Dim processStart As String
        ' Process Start
        strMsg$ = strMsg$ & "Process Start" & ","
        If Len(.typWafer(intSlotNum%).strStartDate$) = 14 Then
            strTimework$ = .typWafer(intSlotNum%).strStartDate$
            strTimework$ = Left$(strTimework$, 4) & "/" & Mid$(strTimework$, 5, 2) & "/" & Mid$(strTimework$, 7, 2) & " " & Mid$(strTimework$, 9, 2) & ":" & Mid$(strTimework$, 11, 2) & ":" & Mid$(strTimework$, 13, 2)
            strMsg$ = strMsg$ & strTimework$ & vbCrLf
            processStart = strTimework$
'            DBProcessStart2 = strTimework$
        ElseIf Len(.typWafer(intSlotNum%).strStartDate$) = 19 Then
            strMsg$ = strMsg$ & .typWafer(intSlotNum%).strStartDate$ & vbCrLf
            processStart = .typWafer(intSlotNum%).strStartDate$
'            DBProcessStart2 = .typWafer(intSlotNum%).strStartDate$
        Else
            strMsg$ = strMsg$ & "    /  /  _  :  :  " & vbCrLf
            processStart = "    /  /  _  :  :  "
'            DBProcessStart2 = "    /  /  _  :  :  "
        End If
'        strDBMsg(1) = processStart
        
        Dim processEnd As String
        ' Process End
        strMsg$ = strMsg$ & "Process End" & ","
        If Len(.typWafer(intSlotNum%).strEndDate$) = 14 Then
            strTimework$ = .typWafer(intSlotNum%).strEndDate$
            strTimework$ = Left$(strTimework$, 4) & "/" & Mid$(strTimework$, 5, 2) & "/" & Mid$(strTimework$, 7, 2) & " " & Mid$(strTimework$, 9, 2) & ":" & Mid$(strTimework$, 11, 2) & ":" & Mid$(strTimework$, 13, 2)
            strMsg$ = strMsg$ & strTimework$ & vbCrLf
            processEnd = strTimework$
'            DBProcessEnd2 = strTimework$
        ElseIf Len(.typWafer(intSlotNum%).strEndDate$) = 19 Then
            strMsg$ = strMsg$ & .typWafer(intSlotNum%).strEndDate$ & vbCrLf
            processEnd = .typWafer(intSlotNum%).strEndDate$
'            DBProcessEnd2 = .typWafer(intSlotNum%).strEndDate$
        Else
            strMsg$ = strMsg$ & "    /  /  _  :  :  " & vbCrLf
            processEnd = "    /  /  _  :  :  "
'            DBProcessEnd2 = "    /  /  _  :  :  "
        End If
'        strDBMsg(2) = processEnd
        
        ' Process Job ID
        strMsg$ = strMsg$ & "Process Job ID" & ","
        If 0 < intSlotNum% And intSlotNum% <= 25 Then

            With .typWafer(intSlotNum%)
                strMsg$ = strMsg$ & .strPRJobID$ & vbCrLf
'                DBProcessJobID2 = .strPRJobID$
            End With

        End If
'        strDBMsg(3) = .typWafer(intSlotNum%).strPRJobID$
            
        ' Control Job ID
        strMsg$ = strMsg$ & "Control Job ID" & ","
        strMsg$ = strMsg$ & .strConrolJobID$ & vbCrLf
'        strDBMsg(4) = .strConrolJobID$
'        DBControlJobID2 = .strConrolJobID$
        
        ' LP No.
        strMsg$ = strMsg$ & "Load Port No." & ","
        If IsExists_PortNum(.intLPNum%) Then
            intGroupNum% = g_typSystemParam.typLoadPort(.intLPNum).intPortGroup%
        Else
            intGroupNum% = 0
        End If
        strMsg$ = strMsg$ & CStr(intGroupNum%) & vbCrLf
'        strDBMsg(5) = CStr(intGroupNum%)
'        DBLoadPortNo2 = CStr(intGroupNum%)
        
        ' UP No.
        strMsg$ = strMsg$ & "Unload Port No." & ","
        If IsExists_PortNum(.intUPNum%) Then
            intGroupNum% = g_typSystemParam.typLoadPort(.intLPNum).intPortGroup%
        Else
            intGroupNum% = 0
        End If
        strMsg$ = strMsg$ & CStr(intGroupNum%) & vbCrLf
'        strDBMsg(6) = CStr(intGroupNum%)
'        DBUnloadPortNo2 = CStr(intGroupNum%)
    
        ' GUP No.
        Dim intGUPUNload As Integer
        strMsg$ = strMsg$ & "Glass Unload Port No." & ","
        If IsExists_PortNum(.intGUPNum%) Then
            intGUPUNload = g_typSystemParam.typLoadPort(.intLPNum).intGlassUnloadPort
'            intGroupNum% = g_typSystemParam.typLoadPort(.intLPNum).intPortGroup%
        Else
            intGroupNum% = 0
        End If
        
'        If intGUPUNload = 3 Then
'        ElseIf intGUPUNload = 4 Then
'        End If
        strMsg$ = strMsg$ & CStr(intGUPUNload) & vbCrLf '20230109
'        strDBMsg(7) = CStr(intGroupNum%)
'        DBGlassUnloadPortNo2 = CStr(intGroupNum%)
        
        ' Load Carrier ID
        strMsg$ = strMsg$ & "Load CarrierID" & ","
        strMsg$ = strMsg$ & .strLoadingCarrierID$ & vbCrLf
'        strDBMsg(8) = .strLoadingCarrierID$
'        DBLoadCarrierID2 = .strLoadingCarrierID$
        
        ' Wafer Unload Carrier ID
'<--- ins. 2018/12/12 J.Hsieh --->
        strMsg$ = strMsg$ & "Wafer Unload CarrierID" & ","
'<--- del. 2018/12/12 J.Hsieh --->
        'strMsg$ = strMsg$ & "Wafer Unlaod CarrierID" & ","
        strMsg$ = strMsg$ & .strUnloadingCarrierID$ & vbCrLf
'        strDBMsg(9) = .strUnloadingCarrierID$
'        DBWaferUnloadCarrierID2 = .strUnloadingCarrierID$
        
        ' Glass Unload Carrier ID
        strMsg$ = strMsg$ & "Glass Unload CarrierID" & ","
        Debug.Print "Log RFID : " & .strGlassULDCarrierID$ ' 20230109 allen add
        strMsg$ = strMsg$ & .strGlassULDCarrierID$ & vbCrLf
        
'        strDBMsg(10) = .strGlassULDCarrierID$
'        DBGlassUnloadCarrierID2 = .strGlassULDCarrierID$
        
        ' Parameter ID
        strMsg$ = strMsg$ & "Parameter ID" & ","
        strMsg$ = strMsg$ & .strParamID$ & vbCrLf
'        strDBMsg(11) = .strParamID$
'        DBParameterID2 = .strParamID$
        
        ' ProNum
        strMsg$ = strMsg$ & "ProcessNumber" & ","
        strMsg$ = strMsg$ & Format$(.intProNum%, "00") & vbCrLf
'        strDBMsg(12) = Format$(.intProNum%, "00")
'        DBProcessNumber2 = Format$(.intProNum%, "00")
        
        ' ProNum2
        strMsg$ = strMsg$ & "ProcessNumber(results)" & ","
        strMsg$ = strMsg$ & Format$(.intProNum2%, "00") & vbCrLf
'        strDBMsg(13) = Format$(.intProNum2%, "00")
'        DBProcessNumberResults2 = Format$(.intProNum2%, "00")
        
        ' Glass Uload Number
        strMsg$ = strMsg$ & "Glass Unload Number" & ","
        strMsg$ = strMsg$ & Format$(intGUPUNload, "00") & vbCrLf 'strMsg$ & Format$(.intProGlassNum%, "00") & vbCrLf'20230109
'        strDBMsg(14) = Format$(.intProGlassNum%, "00")
'        DBGlassUnloadNumber2 = Format$(.intProGlassNum%, "00")
        
        If 0 < intSlotNum% And intSlotNum% <= 25 Then

            With .typWafer(intSlotNum%)
            
                ' Recipe No.
                strMsg$ = strMsg$ & "Recipe No" & ","
                strMsg$ = strMsg$ & Format$(.intRecipeNo%, "000") & vbCrLf
'                strDBMsg(15) = Format$(.intRecipeNo%, "000")
'                DBRecipeNo2 = Format$(.intRecipeNo%, "000")
                
                ' Recipe ID
                strMsg$ = strMsg$ & "Recipe ID" & ","
                strMsg$ = strMsg$ & .strRecipeID$ & vbCrLf
'                strDBMsg(16) = .strRecipeID$
'                DBRecipeID2 = .strRecipeID$
                
                ' Recipe Ent
                Dim recipeEnt As String
                strMsg$ = strMsg$ & "Recipe Entry" & ","
                If Len(.strRecipeEntDate$) = 14 Then
                    strTimework$ = .strRecipeEntDate$
                    strTimework$ = Left$(strTimework$, 4) & "/" & Mid$(strTimework$, 5, 2) & "/" & Mid$(strTimework$, 7, 2) & " " & Mid$(strTimework$, 9, 2) & ":" & Mid$(strTimework$, 11, 2) & ":" & Mid$(strTimework$, 13, 2)
                    strMsg$ = strMsg$ & strTimework$ & vbCrLf
                    recipeEnt = strTimework$
'                    DBRecipeEntry2 = strTimework$
                ElseIf Len(.strRecipeEntDate$) = 19 Then
                    strMsg$ = strMsg$ & .strRecipeEntDate$ & vbCrLf
                    recipeEnt = .strRecipeEntDate$
'                    DBRecipeEntry2 = .strRecipeEntDate$
                Else
                    strMsg$ = strMsg$ & "    /  /  _  :  :  " & vbCrLf
                    recipeEnt = "    /  /  _  :  :  "
'                    DBRecipeEntry2 = "    /  /  _  :  :  "
                End If
'                strDBMsg(17) = recipeEnt
                    
                ' Frame ID
                strMsg$ = strMsg$ & "Frame ID" & ","
                strMsg$ = strMsg$ & .strFrameID$ & vbCrLf
'                strDBMsg(18) = .strFrameID$
'                DBFrameID2 = .strFrameID$
                
                ' 読取FrameID
                strMsg$ = strMsg$ & "Reading Frame ID" & ","
                strMsg$ = strMsg$ & .strFrameID_OCR$ & vbCrLf
'                strDBMsg(19) = .strFrameID_OCR$
'                DBReadingFrameID2 = .strFrameID_OCR$
                
                ' Wafer ID
                strMsg$ = strMsg$ & "Wafer ID" & ","
                strMsg$ = strMsg$ & .strWaferID$ & vbCrLf
'                strDBMsg(20) = .strWaferID$
'                DBWaferID2 = .strWaferID$
                
                ' 読取WaferID
                strMsg$ = strMsg$ & "Reading Wafer ID" & ","
                strMsg$ = strMsg$ & .strWaferID_OCR$ & vbCrLf
'                strDBMsg(21) = .strWaferID_OCR$
'                DBReadingWaferID2 = .strWaferID_OCR$
                
                ' GlassID

                strMsg$ = strMsg$ & "Glass ID" & ","
                strMsg$ = strMsg$ & .strGlassID$ & vbCrLf
'                strDBMsg(22) = .strGlassID$
'                DBGlassID2 = .strGlassID$
                
                ' QR Code
                strMsg$ = strMsg$ & "Reading QR-Code" & ","
                strMsg$ = strMsg$ & .strQRCode_OCR$ & vbCrLf
'                strDBMsg(23) = .strQRCode_OCR$
'                DBReadingQRCode2 = .strQRCode_OCR$
                
                ' Table ID
                strMsg$ = strMsg$ & "Table ID" & ","
                strMsg$ = strMsg$ & .strTableID$ & vbCrLf
'                strDBMsg(24) = .strTableID$
'                DBTableID2 = .strTableID$
'<--- add. 2018/12/18 J.Hsith Increase unit
                ' Laser Current
                strMsg$ = strMsg$ & "Laser Current[A]" & ","
                strMsg$ = strMsg$ & .strLaserCurrent$ & vbCrLf
'                strDBMsg(25) = .strLaserCurrent$
'                DBLaserCurrent2 = .strLaserCurrent$
                
                ' Laser Speed
                strMsg$ = strMsg$ & "Laser Speed[mm/sec]" & ","
                strMsg$ = strMsg$ & .strLaserSpeed$ & vbCrLf
'                strDBMsg(26) = .strLaserSpeed$
'                DBLaserSpeed2 = .strLaserSpeed$
                
                ' Laser Frequency
                strMsg$ = strMsg$ & "Laser Frequency[Hz]" & ","
                strMsg$ = strMsg$ & .strLaserFrequency$ & vbCrLf
'                strDBMsg(27) = .strLaserFrequency$
'                DBLaserFrequency2 = .strLaserFrequency$
                
                ' Laser Time
                strMsg$ = strMsg$ & "Laser Time[sec]" & ","
                strMsg$ = strMsg$ & .strLaserTime$ & vbCrLf
'                strDBMsg(28) = .strLaserTime$
'                DBLaserTime2 = .strLaserTime$
                
                ' Laser Filename
                strMsg$ = strMsg$ & "Laser file name" & ","
                strMsg$ = strMsg$ & .strLaserFilename$ & vbCrLf
'                strDBMsg(29) = .strLaserFilename$
'                DBLaserFileName2 = .strLaserFilename$
'--->
'<--- add. 2018/12/18 J.Hsith
                ' Laser Initial Power
                strMsg$ = strMsg$ & "Laser Initial Power[W]" & ","
                strMsg$ = strMsg$ & .strLaserInitialPower$ & vbCrLf
'                strDBMsg(30) = Trim$(frmMonitorMain.Text2.Text)
'                DBLaserInitialPower2 = .strLaserInitialPower$
                
                ' Laser Offset
                strMsg$ = strMsg$ & "Laser Offset[A]" & ","
                strMsg$ = strMsg$ & Trim$(frmMonitorMain.Text1.Text) & vbCrLf
'                strDBMsg(31) = Trim$(frmMonitorMain.Text1.Text)
'                DBLaserOffset2 = Trim$(frmMonitorMain.Text1.Text)
'--->
                strMsg$ = strMsg$ & "Alignment X Offset[mm]" & ","
                
                '-------------------billy 0215------------------------
'                strMsg$ = strMsg$ & g_AlignOffsetX & vbCrLf
'                strDBMsg(32) = g_AlignOffsetX
'                DBAlignmentXOffset2 = g_AlignOffsetX
                
''                'original code
                strMsg$ = strMsg$ & .strAlingHistory(1) & vbCrLf
'                strDBMsg(32) = .strAlingHistory(1)
'
                strMsg$ = strMsg$ & "Alignment Y Offset[mm]" & ","
                
'                strMsg$ = strMsg$ & g_AlignOffsetY & vbCrLf
'                strDBMsg(33) = g_AlignOffsetY
'                DBAlignmentYOffset2 = g_AlignOffsetY

''                'original code
                strMsg$ = strMsg$ & .strAlingHistory(2) & vbCrLf
'                strDBMsg(33) = .strAlingHistory(2)
                '-------------------billy 0215-----------------------
                    
'<--- add. 2018/12/12 J.Hsith Increase unit
                strMsg$ = strMsg$ & "Laser stage wafer pressure min[kPa]" & ","
                strMsg$ = strMsg$ & .strLaserHistory(1) & vbCrLf
'                strDBMsg(34) = .strLaserHistory(1)
'                DBLaserStageWaferPressureMin2 = .strLaserHistory(1)
                
                strMsg$ = strMsg$ & "Laser stage wafer pressure max[kPa]" & ","
                strMsg$ = strMsg$ & .strLaserHistory(2) & vbCrLf
'                strDBMsg(35) = .strLaserHistory(2)
'                DBLaserStageWaferPressureMax2 = .strLaserHistory(2)
                
                strMsg$ = strMsg$ & "Laser stage tape pressure min[kPa]" & ","
                strMsg$ = strMsg$ & .strLaserHistory(3) & vbCrLf
'                strDBMsg(36) = .strLaserHistory(3)
'                DBLaserStageTapePressureMin2 = .strLaserHistory(3)
                
                strMsg$ = strMsg$ & "Laser stage tape pressure max[kPa]" & ","
                strMsg$ = strMsg$ & .strLaserHistory(4) & vbCrLf
'                strDBMsg(37) = .strLaserHistory(4)
'                DBLaserStageTapePressureMax2 = .strLaserHistory(4)
                
                strMsg$ = strMsg$ & "Laser stage frame pressure min[kPa]" & ","
                strMsg$ = strMsg$ & .strLaserHistory(5) & vbCrLf   ' allen 20181206 20230109
'                strDBMsg(38) = CStr(LaserFramMin)
'                DBLaserStageFramePressureMin2 = CStr(LaserFramMin)
                
                strMsg$ = strMsg$ & "Laser stage frame pressure max[kPa]" & ","
                strMsg$ = strMsg$ & .strLaserHistory(6) & vbCrLf   ' allen 20181206 20230109
'                strDBMsg(39) = CStr(LaserFramMax)
'                DBLaserStageFramePressureMax2 = CStr(LaserFramMax)
                
                strMsg$ = strMsg$ & "Peel stage wafer pressure min[kPa]" & ","
                strMsg$ = strMsg$ & .strPeelHistory(1) & vbCrLf
'                strDBMsg(40) = .strPeelHistory(1)
'                DBPeelStageWaferPressureMin2 = .strPeelHistory(1)
                
                strMsg$ = strMsg$ & "Peel stage wafer pressure max[kPa]" & ","
                strMsg$ = strMsg$ & .strPeelHistory(2) & vbCrLf
'                strDBMsg(41) = .strPeelHistory(2)
'                DBPeelStageWaferPressureMax2 = .strPeelHistory(2)
                
                strMsg$ = strMsg$ & "Peel stage tape pressure min[kPa]" & ","
                strMsg$ = strMsg$ & .strPeelHistory(3) & vbCrLf
'                strDBMsg(42) = .strPeelHistory(3)
'                DBPeelStageTapePressureMin2 = .strPeelHistory(3)
                
                strMsg$ = strMsg$ & "Peel stage tape pressure max[kPa]" & ","
                strMsg$ = strMsg$ & .strPeelHistory(4) & vbCrLf
'                strDBMsg(43) = .strPeelHistory(4)
'                DBPeelStageTapePressureMax2 = .strPeelHistory(4)
                
                strMsg$ = strMsg$ & "Peel stage frame pressure min[kPa]" & ","
                strMsg$ = strMsg$ & .strPeelHistory(5) & vbCrLf     ' allen 20181206
'                strDBMsg(44) = CStr(PeelFramMin)
'                DBPeelStageFramePressureMin2 = CStr(PeelFramMin)
                
                strMsg$ = strMsg$ & "Peel stage frame pressure max[kPa]" & ","
                strMsg$ = strMsg$ & .strPeelHistory(6) & vbCrLf     ' allen 20181206
'                strDBMsg(45) = CStr(PeelFramMax)
'                DBPeelStageFramePressureMax2 = CStr(PeelFramMax)
                
                ' Torque allen 20181206
                strMsg$ = strMsg$ & "Peel Torque Max[N*m]" & ","
                strMsg$ = strMsg$ & Trim$(frmMonitorMain.lblPres(7).Caption) & vbCrLf
'                strDBMsg(46) = frmMonitorMain.lblPres(7).Caption
'                DBPeelTorqueMax2 = Trim$(frmMonitorMain.lblPres(7).Caption)
                
                strMsg$ = strMsg$ & "Demount Torque Max[N*m]" & ","
                strMsg$ = strMsg$ & Trim$(frmMonitorMain.lblPres(9).Caption) & vbCrLf
'                strDBMsg(47) = frmMonitorMain.lblPres(9).Caption
'                DBDemountTorqueMax2 = Trim$(frmMonitorMain.lblPres(9).Caption)
                    
                ' Torque allen 20181206
' --->
                
                ' Wafer End Data
                strMsg$ = strMsg$ & "Wafer End Data" & ","
                strMsg$ = strMsg$ & .strWaferEndData$ & vbCrLf
'                strDBMsg(48) = .strWaferEndData$
'                DBWaferEndData2 = .strWaferEndData$
                
                ' Wafer Unload Port
                strMsg$ = strMsg$ & "Wafer Unload Port" & ","
                If IsExists_PortNum(.intUnloadPortID%) Then
                    intGroupNum% = g_typSystemParam.typLoadPort(.intUnloadPortID%).intPortGroup%
                Else
                    intGroupNum% = 0
                End If
                strMsg$ = strMsg$ & CStr(intGroupNum%) & vbCrLf
'                strDBMsg(49) = CStr(intGroupNum%)
'                DBWaferUnloadPort2 = CStr(intGroupNum%)
                
                ' Wafer Unload Slot
                strMsg$ = strMsg$ & "Wafer Unload Slot" & ","
                strMsg$ = strMsg$ & CStr(.intUnloadSlotNum%) & vbCrLf
'                strDBMsg(50) = CStr(.intUnloadSlotNum%)
'                DBWaferUnloadSlot2 = CStr(.intUnloadSlotNum%)
                
                ' Glass Unload Port
                strMsg$ = strMsg$ & "Glass Unload Port" & ","
                If IsExists_PortNum(.intGlassULDPortID%) Then
                    intGroupNum% = g_typSystemParam.typLoadPort(.intGlassULDPortID%).intPortGroup%
                Else
                    intGroupNum% = 0
                End If
                strMsg$ = strMsg$ & CStr(intGroupNum%) & vbCrLf
'                strDBMsg(51) = CStr(intGroupNum%)
'                DBGlassUnloadPort2 = CStr(intGroupNum%)
                
                ' Glass Unload Slot
                strMsg$ = strMsg$ & "Glass Unload Slot" & ","
                strMsg$ = strMsg$ & CStr(.intGlassULDSlotNum%) & vbCrLf
'                strDBMsg(52) = CStr(.intGlassULDSlotNum%)
'                DBGlassUnloadSlot2 = CStr(.intGlassULDSlotNum%)
                
            End With
                
        End If

        ' Login User
        strMsg$ = strMsg$ & "Account" & ","
        strMsg$ = strMsg$ & .strLoginUser$
'        strDBMsg(53) = .strLoginUser$
'        DBAccount2 = .strLoginUser$
' ***>

'<--- 2018/12/21 J.Hsieh Increase DBSVID
'    Dim j As Integer
'    For j = 0 To (UBound(strDBMsg) - 1)
'        Call g_clsStatusCtrl.SetSVID_DBData(E_SvidList.DBProcessStart + j, strDBMsg(j + 1))
'    Next j
' ---->
    
        ' Process Start Date Time
        If Len(.typWafer(intSlotNum%).strStartDate$) = 14 Then
            strTimework = .typWafer(intSlotNum%).strStartDate$
            strStatTime$ = Left$(strTimework, 4) & "_" & Mid$(strTimework, 5, 2) & "_" & Mid$(strTimework, 7, 2) & "_" & Mid$(strTimework, 9, 2) & "_" & Mid$(strTimework, 11, 2) & "_" & Mid$(strTimework, 13, 2)
        ElseIf Len(.typWafer(intSlotNum%).strStartDate$) = 19 Then
            strTimework = .typWafer(intSlotNum%).strStartDate$
            strStatTime$ = Left$(strTimework, 4) & "_" & Mid$(strTimework, 6, 2) & "_" & Mid$(strTimework, 9, 2) & "_" & Mid$(strTimework, 12, 2) & "_" & Mid$(strTimework, 15, 2) & "_" & Mid$(strTimework, 18, 2)
        Else
            strStatTime$ = "    _  _  _  _  _  "
        End If

        ' Process End Date Time
        If Len(.typWafer(intSlotNum%).strEndDate$) = 14 Then
            strTimework$ = .typWafer(intSlotNum%).strEndDate$
            strEndTime$ = Left$(strTimework, 4) & "_" & Mid$(strTimework, 5, 2) & "_" & Mid$(strTimework, 7, 2) & "_" & Mid$(strTimework, 9, 2) & "_" & Mid$(strTimework, 11, 2) & "_" & Mid$(strTimework, 13, 2)
        ElseIf Len(.typWafer(intSlotNum%).strEndDate$) = 19 Then
            strTimework$ = .typWafer(intSlotNum%).strEndDate$
            strEndTime$ = Left$(strTimework, 4) & "_" & Mid$(strTimework, 6, 2) & "_" & Mid$(strTimework, 9, 2) & "_" & Mid$(strTimework, 12, 2) & "_" & Mid$(strTimework, 15, 2) & "_" & Mid$(strTimework, 18, 2)
        Else
            strEndTime$ = "    _  _  _  _  _  "
        End If

        strEventTime$ = strEndTime$

        GoSub L_Write

    End With

    fncSaveTheLotHistory% = intResult%
    
    ' allen 20181206
    LaserFramMin = 0#
    LaserFramMax = 0#
    PeelFramMin = 0#
    PeelFramMax = 0#
    
    Exit Function

L_Write:

    With typBatData
        ' ファイ?名作成
        ' allen 20190730 Save Log LotID modify
        If IsOnlineRemoteState() Then
            .strHOSTLotID = .typWafer(intSlotNum).typSubstWafer.strSubstLotID
        Else
            .strHOSTLotID = .strLot
        End If

        strTitle$ = strEventTime$ & "_" & strStatTime$ & "_" & strEndTime$ & "_"    ' "Event Date"_"Proces Start"_"Process End" ' original code
        '        strTitle$ = strTitle$ & Left$(.strLot$ & Space$(20), 20) & "_"                           ' Lot ID   ' original code
        strTitle$ = strTitle$ & Left$(.strHOSTLotID$ & Space$(20), 20) & "_"
        ' Lot ID    ' allen 20190730 Save Log LotID modify ---------------------
'''        strTitle$ = strEventTime$ & "_" & strStatTime$ & "_" & strEndTime$ & "_"    ' "Event Date"_"Proces Start"_"Process End"  ' original code
'''        strTitle$ = strTitle$ & Left$(.strLot$ & Space$(20), 20) & "_"          ' Lot ID ' original code
        strRecipe$ = ""

        If 0 < intSlotNum% And intSlotNum% <= 25 Then
            strRecipe$ = .typWafer(intSlotNum%).strRecipeID$
        End If

        strTitle$ = strTitle$ & Left$(strRecipe$ & Space$(20), 20) & "_"            ' Recipe ID
        strWaferID$ = ""

        If 0 < intSlotNum% And intSlotNum% <= 25 Then
            strWaferID$ = .typWafer(intSlotNum%).strWaferID$                          ' WaferID
        End If

        strTitle$ = strTitle$ & Left$(strWaferID$ & Space$(18), 18) & "_"            ' Recipe ID
        strTitle$ = strTitle$ & Left$(.strLoginUser$ & Space$(16), 16)              ' Login User

        ' ?グ??
        blnRet = m_clsLotLog.fncWriteLotLog(strMsg$, True, strTitle$, "yyyy_mm_dd_hh_nn_ss")

        ' 通信異常?の??
        If (Not blnRet) Then

                            
            intRet% = fncWriteOpLog%("LOT HISTORY", "", "Lot History save error", "Lot History save error", "0", GetCurrentLoginUserName$, intNowBilingalFlag%)
                            
        End If

        Return
    End With

End Function
' ------------------------------------------------------------------
