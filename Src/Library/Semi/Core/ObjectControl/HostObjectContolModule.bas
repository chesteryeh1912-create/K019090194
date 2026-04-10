Attribute VB_Name = "HostObjectContolModule"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ”ºﬁ≠∞ŸñºèÃÅFObjectêßå‰”ºﬁ≠∞Ÿ
' Ãß≤Ÿê≥éÆñºÅFHostObjectContolModule.bas
' Ãß≤ŸÇÃê‡ñæÅF≤Õﬁ›ƒì‡óeÇä«óùÇ∑ÇÈ”ºﬁ≠∞Ÿ
'
'
' ===========================================================================
'
' +--------------------------------------------------------------------+
' |                                                                    |
' | Ç±ÇÃÉ\ÉtÉgÉEÉFÉAÇÃíòçÏå†ÇÕÅAÉZÉtÉ@ÉeÉNÉmÉçÉWÅ[äîéÆâÔé–Ç…Ç†ÇËÇ‹Ç∑ÅB |
' | ÉZÉtÉ@ÉeÉNÉmÉçÉWÅ[äîéÆâÔé–ÇÃèëñ Ç…ÇÊÇÈãñë¯ÇéÛÇØÇÈÇ±Ç∆Ç»Ç≠ÅA       |
' | ï°é ÅEì]ç⁄ÅEì]ópÇ∑ÇÈÇ±Ç∆ÅAï°êªÇ∑ÇÈéñÅAãyÇ—îzïzÇ∑ÇÈéñÇÕã÷é~ÇµÇ‹Ç∑ÅB |
' | Ç±ÇÃÉ\ÉtÉgÉEÉFÉAÇ…ìãç⁄Ç≥ÇÍÇΩã@î\ÅEèÓïÒÇÃégópÇ…ÇÊÇÈëÊéOé“ÇÃ         |
' | ì¡ãñå†ÅEé¿ópêVàƒå†ÅEà”è†å†ÅEíòçÏå†ÇÃêNäQÇ…Ç¬Ç¢ÇƒÅA                 |
' | ïæé–ÇÕÇªÇÃê”îCÇïâÇ¢Ç‹ÇπÇÒÅB                                       |
' | Ç±ÇÃÉ\ÉtÉgÉEÉFÉAÇ…ìãç⁄Ç≥ÇÍÇΩã@î\ÅEì‡óeÇÕÅAì¡Ç…óùóRÇíËÇﬂÇÈéñÇ‚ ÅA  |
' | ó\çêÇ∑ÇÈéñÇ»Ç≠è´óàïœçXÇ∑ÇÈèÍçáÇ™Ç†ÇËÇ‹Ç∑ÅB                         |
' |                                                                    |
' +--------------------------------------------------------------------+
'
Option Explicit
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ì‡ïîíËêî
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Const DEF_HOST_WORK_MAX                  As Integer = 25                     ' ÉèÅ[ÉNç≈ëÂñáêî
Public Const DEF_CTRLJOB_MAX                    As Integer = 3                      ' Control Job
Public QueueAvailableSpace2                     As Integer 'billy 0615ëÂç≈ëÂ
Private Const DEF_PRJOB_MAX                     As Integer = 75                     ' PRJobç≈ëÂ(25*3)

Private Const DEF_OBJEXT_FILE_LEN               As Integer = 8000

Private Const DEF_OBJECT_FILE                   As String = "ControlObject.DAT"     ' Control Job DataÇï€ë∂
Private Const DEF_PROCJOB_FILE                  As String = "ProcessJob.DAT"        ' Process Job DataÇï€ë∂

' Object Viewer Item Type
Public Type HostObjectViewItemType
    strProcJobID                                As String
    strCtrlJobID                                As String
    strLPCarrierID                              As String
    strPJState                                  As String
    strCJState                                  As String
End Type

' Object Viewer Type
Public Type HostObjectViewType
    intCount                                    As Integer
    typObJView()                                As HostObjectViewItemType
End Type

' ÉtÉ@ÉCÉãì«çû/ï€ë∂óp
Private Type HostCtrlJobData
    strCtrlJobID                                As String
    strLPCarrierID                              As String
    strUPCarrierID                              As String
    strGUPCarrierID                             As String
    blnStartMethod                              As Boolean
    intGroupNumber                              As Integer
    intPortNumber                               As Integer
    intPRJobCount                               As Integer
    strPRJobID(1 To DEF_HOST_WORK_MAX)          As String
    eCJState(0 To 1)                            As Long
    eCJCmpState                                 As Long
    varCreateTime                               As Variant      ' YYYYMMDDHHmmssccc
    intBatchNum                                 As Integer
End Type

' ÉtÉ@ÉCÉãì«çû/ï€ë∂óp
Private Type HostPRJobData
    strPRJobID                                  As String
    strLPCarrierID                              As String
    intPortNumber                               As Integer
    intSubstCount                               As Integer
    intSlotID(1 To DEF_HOST_WORK_MAX)           As Integer
    strPPID                                     As String
    ePJState(0 To 1)                            As Long
End Type







' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ì‡ïîïœêî
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private m_typObjectViewData                     As HostObjectViewType
Private m_clsPRJobData(1 To DEF_PRJOB_MAX%)     As PRJobData
Private m_clsCtrlJobData(1 To DEF_CTRLJOB_MAX%) As CtrlJobData
Private m_clsCtrlJobIndexList                   As StringListClass  ' ∫›ƒ€∞ŸºﬁÆÃﬁégópíÜ≤›√ﬁØ∏Ωäiî[

Private m_strCtrlJobFileFullPath                As String
Private m_strPRJobFileFullPath                  As String
Private m_intQueueAvailableSpace                As Integer
Private m_intControlJobs                        As Integer
' Ins. 2015/12/08 by Y.Tanabe ***>
Private m_clsPJIndexList                        As StringListClass
' <***
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' CtrlJobData Çèâä˙âªÇ∑ÇÈ
Public Function InitCtrlJobData() As Long
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim intCount        As Integer
    Dim intCJIndex      As Integer
    Dim lngRet          As Long
    Dim varTime         As Variant
    Dim blnInsert       As Boolean
        
    Err.Clear
    On Error GoTo LErr
    
    Set m_clsCtrlJobIndexList = New StringListClass
             
    ' CtrlJobDataÇ?ä˙âªÇ∑ÇÈ
    For Lp1% = 1 To DEF_CTRLJOB_MAX%
        Set m_clsCtrlJobData(Lp1%) = New CtrlJobData
        Call m_clsCtrlJobData(Lp1%).Init_ObjectData
    Next Lp1%
    
    m_strCtrlJobFileFullPath$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST2_DIR$ & DEF_OBJECT_FILE$

    If Dir$(m_strCtrlJobFileFullPath$, vbNormal&) = DEF_OBJECT_FILE$ Then

        ' ÉtÉ@ÉC?Ç™ë∂ç›Ç∑ÇÈ
        For Lp1% = 1 To DEF_CTRLJOB_MAX%
            lngRet& = m_ReadCtrlJobData&(Lp1%, m_clsCtrlJobData(Lp1%))
        Next Lp1%
        
        For Lp1% = 1 To DEF_CTRLJOB_MAX%

            If m_clsCtrlJobData(Lp1%).CJState > E_CJ_State.NoState Then
                intCount% = CInt(m_clsCtrlJobIndexList.Count)

                If intCount% > 0 Then
                    blnInsert = False

                    For Lp2% = intCount% To 1 Step -1
                        'steven 20170817 top
                        intCJIndex% = m_clsCtrlJobIndexList.Strings(Lp2% - 1)    'steven 20170817

                        If CInt(m_clsCtrlJobIndexList.Strings(Lp2% - 1)) = m_clsCtrlJobData(1).PortNumber Then
                            intCJIndex% = 1
                        ElseIf CInt(m_clsCtrlJobIndexList.Strings(Lp2% - 1)) = m_clsCtrlJobData(2).PortNumber Then
                            intCJIndex% = 2
                        Else
'                            Debug.Print "InitCtrlData-" & m_clsCtrlJobIndexList.Strings(Lp2% - 1)
                        End If

                        'steven 20170817 down
                        If CDec(m_clsCtrlJobData(Lp1%).CreateTime) < CDec(m_clsCtrlJobData(intCJIndex%).CreateTime) Then
                            Call m_clsCtrlJobIndexList.Insert(Lp2%, CStr(Lp1%))
                            blnInsert = True
                            Exit For
                        End If

                    Next Lp2%
                    
                    If Not blnInsert Then
                        Call m_clsCtrlJobIndexList.Add(CStr(Lp1%))
                    End If

                Else
                    Call m_clsCtrlJobIndexList.Add(CStr(Lp1%))
                End If
            End If

        Next Lp1%

    Else

        ' ÉtÉ@ÉC?êVãKçÏê¨
        For Lp1% = 1 To DEF_CTRLJOB_MAX%
            lngRet& = m_SaveCtrlJobData&(Lp1%, m_clsCtrlJobData(Lp1%))
        Next Lp1%

    End If
        
    m_intControlJobs = -1
    m_intQueueAvailableSpace = -1
            
LErr:

    If Err.Number& <> 0& Then
        lngRet& = Err.Number&
    End If

    InitCtrlJobData = lngRet&
    
End Function
'----------------------------------------------------------------------------

' PRJobData èâä˙âª
Public Function InitPRJobData() As Long

    Dim Lp1             As Integer
    Dim lngRet          As Long

    Err.Clear: On Error GoTo LErr

    ' PRJobDataÇÃèâä˙âª
    For Lp1% = 1 To DEF_PRJOB_MAX%
        Set m_clsPRJobData(Lp1%) = New PRJobData
        Call m_clsPRJobData(Lp1%).Init_ObjectData
    Next Lp1%

    m_strPRJobFileFullPath$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST2_DIR$ & DEF_PROCJOB_FILE$

    If (Dir$(m_strPRJobFileFullPath$, vbNormal&) = DEF_PROCJOB_FILE$) Then
        ' ÉtÉ@ÉCÉãÇ™ë∂ç›Ç∑ÇÈ
        For Lp1% = 1 To DEF_PRJOB_MAX%
            lngRet& = m_ReadPRJobData&(Lp1%, m_clsPRJobData(Lp1%))
        Next Lp1%
    Else
        ' ÉtÉ@ÉCÉãêVãKçÏê¨
        For Lp1% = 1 To DEF_PRJOB_MAX%
            lngRet& = m_SavePRJobData&(Lp1%, m_clsPRJobData(Lp1%))
        Next Lp1%

    End If

LErr:
    If (Err.Number& <> 0&) Then
        lngRet& = Err.Number&
    End If
    
    InitPRJobData = lngRet&

End Function

' Host Object DataÇÃçXêV
Public Sub PutHostObject(ByVal lngNo As Long, ByRef typObject As CtrlJobData)

    Dim lngResult   As Long

    If 0 < lngNo& And lngNo <= DEF_CTRLJOB_MAX% Then
        lngResult& = m_SaveCtrlJobData&(lngNo&, typObject)
    End If

End Sub
'----------------------------------------------------------------------------

' Host Process Job DataÇÃçXêV
Public Sub PutHostProcJob(ByVal lngNo As Long, ByRef typObject As PRJobData)

    Dim lngResult   As Long

    If 0 < lngNo& And lngNo <= DEF_PRJOB_MAX Then
        lngResult& = m_SavePRJobData&(lngNo&, typObject)
    End If

End Sub
'----------------------------------------------------------------------------

' ÉIÉuÉWÉFÉNÉgèÛë‘ÉNÉâÉXÇÃäJï˙ÇçsÇ§
Public Sub Terminate_HostObjectData()
    Dim Lp1             As Integer
    
    For Lp1% = 1 To DEF_PRJOB_MAX
        Call PutHostProcJob(Lp1%, m_clsPRJobData(Lp1%))
        Set m_clsPRJobData(Lp1%) = Nothing
    Next Lp1%
    
    For Lp1% = 1 To DEF_CTRLJOB_MAX%
        Call PutHostObject(Lp1%, m_clsCtrlJobData(Lp1%))
        Set m_clsCtrlJobData(Lp1%) = Nothing
    Next Lp1%
    
    Set m_clsCtrlJobIndexList = Nothing
    
    Erase m_clsPRJobData()
    Erase m_clsCtrlJobData()
    Erase m_typObjectViewData.typObJView()
   
End Sub

' ÉvÉçÉZÉXÉWÉáÉuèÛë‘ÇéÊìæÇ∑ÇÈ
Public Function Get_PRJobStatus(ByVal intNum As Integer) As E_PJ_State

    Get_PRJobStatus = m_clsPRJobData(intNum%).PJState
    
End Function

' ÉvÉçÉZÉXÉWÉáÉuèÛë‘Çê›íËÇ∑ÇÈ
Public Sub Set_PRJobStatus(ByVal intNum As Integer, ByVal eState As E_PJ_State)
    
    m_clsPRJobData(intNum%).PJState = eState
    
End Sub

' éwíËÇµÇΩPRJobIDÇÃèÛë‘ÇéÊìæÇ∑ÇÈ
Public Function Get_PJState(ByVal strPRJobID As String, _
                            ByRef ePJState As E_PJ_State, _
                   Optional ByRef intPJIndex As Integer) As Boolean
    
    Dim blnRet      As Boolean
    Dim Lp1         As Integer
    
    blnRet = False
    ePJState = E_PJ_State.NoState
    For Lp1% = 1 To DEF_PRJOB_MAX%
        If strPRJobID$ = m_clsPRJobData(Lp1%).PRJobID$ Then
            ePJState = m_clsPRJobData(Lp1%).PJState
            intPJIndex% = Lp1%
            blnRet = True
            Exit For
        End If
    Next Lp1%
    
    Get_PJState = blnRet
    
End Function

' ÉvÉçÉZÉXÉWÉáÉuèÛë‘Çê›íËÇ∑ÇÈ
Public Sub Set_PRJobState(ByVal strPRJobID As String, ByVal eState As E_PJ_State)
    
    Dim Lp1         As Integer
    
    For Lp1% = 1 To DEF_PRJOB_MAX%
        If strPRJobID$ = m_clsPRJobData(Lp1%).PRJobID$ Then
            m_clsPRJobData(Lp1%).PJState = eState
            Exit For
        End If
    Next Lp1%
    
End Sub

' ÉvÉçÉZÉXÉWÉáÉuÇèâä˙èÛë‘Ç…à⁄çsÇ∑ÇÈ
Public Function Set_RPJobCancel(ByVal intPJIndex As Integer) As Boolean
    
    Dim blnRet      As Boolean
    
    blnRet = False
    
    ' PJ Queued
    If m_clsPRJobData(intPJIndex).PJState = E_PJ_State.Queued Then
        m_clsPRJobData(intPJIndex).PJState = E_PJ_State.NoState
        blnRet = True
    End If
    
    Set_RPJobCancel = blnRet

End Function

' ÉvÉçÉZÉXÉWÉáÉuÇíÜífèÛë‘Ç…à⁄çsÇ∑ÇÈ
Public Function Set_RPJobAbort(ByVal intPJIndex As Integer) As Boolean
    
    Dim blnRet      As Boolean
    
    blnRet = False
    
    Select Case m_clsPRJobData(intPJIndex).PJState
    ' Queued
    Case E_PJ_State.Queued
        m_clsPRJobData(intPJIndex).PJState = E_PJ_State.NoState
        blnRet = True
    
    ' SettingUp, WaitingForStart, Processing, Stopping
    Case E_PJ_State.SettingUp, _
         E_PJ_State.WaitingForStart, _
         E_PJ_State.Processing, _
         E_PJ_State.Stopping
        m_clsPRJobData(intPJIndex).PJState = E_PJ_State.Aborting
        blnRet = True
    
    ' Ins. 2015/11/12 by Y.Tanabe ***>
    Case E_PJ_State.Pausing, E_PJ_State.Paused
        m_clsPRJobData(intPJIndex).PJState = E_PJ_State.Aborting
        blnRet = True
    ' <***
        ' 20210720 allen add ***>
    Case E_PJ_State.Aborting
        m_clsPRJobData(intPJIndex).PJState = E_PJ_State.Aborted
        blnRet = True
    ' <***
    End Select
    
    Set_RPJobAbort = blnRet

End Function

' ëSÇƒÇÃÉvÉçÉZÉXÉXÉeÅ[É^ÉXÇíÜífèÛë‘Ç÷à⁄çsÇ∑ÇÈ(√ﬁ∞¿∏ÿ±Œﬁ¿›∏ÿØ∏êÍóp)
Public Sub Set_AllRPJobAbort()
    Dim Lp1             As Integer
    
    For Lp1% = 1 To DEF_PRJOB_MAX
        Call Set_RPJobAbort(Lp1%)
    Next Lp1%

End Sub

' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩëSÃﬂ€æΩºﬁÆÃﬁÇíÜífèÛë‘Ç÷à⁄çsÇ∑ÇÈ
Public Function Set_CJLinkRPJobAbort(ByVal intCJIndex As Integer) As Boolean
    
    Dim blnRet          As Boolean
    Dim blnAbort        As Boolean
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim intPRJobCount   As Integer
    Dim strPRJobID      As String
    
    blnAbort = False
    
    intPRJobCount = m_clsCtrlJobData(intCJIndex%).PRJobCount
    For Lp1% = 1 To intPRJobCount
        strPRJobID$ = m_clsCtrlJobData(intCJIndex%).PRJobID(Lp1%)
        For Lp2% = 1 To DEF_PRJOB_MAX%
            If strPRJobID$ = m_clsPRJobData(Lp2%).PRJobID Then
                blnRet = Set_RPJobAbort(Lp2%)
                blnAbort = blnAbort Or blnRet
            End If
        Next Lp2%
    Next Lp1%
    
    Set_CJLinkRPJobAbort = blnAbort

End Function

' ÉvÉçÉZÉXÉWÉáÉuÇí‚é~èÛë‘Ç…à⁄çsÇ∑ÇÈ
Public Function Set_RPJobStop(ByVal intPJIndex As Integer) As Boolean
    
    Dim blnRet      As Boolean
    
    blnRet = False
    
    Select Case m_clsPRJobData(intPJIndex).PJState
    ' Queued
    Case E_PJ_State.Queued
        m_clsPRJobData(intPJIndex).PJState = E_PJ_State.NoState
        blnRet = True
    
    ' SettingUp, WaitingForStart, Processing
    Case E_PJ_State.SettingUp, _
         E_PJ_State.WaitingForStart, _
         E_PJ_State.Processing
        m_clsPRJobData(intPJIndex).PJState = E_PJ_State.Stopping
        blnRet = True
        
    ' Ins. 2015/12/03 by Y.Tanabe ***>
    Case E_PJ_State.Pausing, E_PJ_State.Paused
        m_clsPRJobData(intPJIndex).PJState = E_PJ_State.Stopping
        blnRet = True
    ' <***
    
    End Select
    
    Set_RPJobStop = blnRet

End Function

' Ins. 2015/11/13 by Y.Tanabe ***>
' ÉvÉçÉZÉXÉWÉáÉuÇàÍéûí‚é~èÛë‘Ç…à⁄çsÇ∑ÇÈ
Public Function Set_RPJobPause(ByVal intPJIndex As Integer) As Boolean
    
    Dim blnRet      As Boolean
    
    blnRet = False
    
    Select Case m_clsPRJobData(intPJIndex).PJState
    Case E_PJ_State.SettingUp, _
         E_PJ_State.WaitingForStart, _
         E_PJ_State.Processing
        
        ' PauseéÛêMëOÇÃÉXÉeÅ[É^ÉXÇãLâØÇ∑ÇÈ
        m_clsPRJobData(intPJIndex).PJStateBeforePause = m_clsPRJobData(intPJIndex).PJState
        
        m_clsPRJobData(intPJIndex).PJState = E_PJ_State.Pausing
        
        blnRet = True
    
    End Select
    
    Set_RPJobPause = blnRet

End Function

' ÉvÉçÉZÉXÉWÉáÉuÇçƒäJèÛë‘Ç…à⁄çsÇ∑ÇÈ
Public Function Set_RPJobResume(ByVal intPJIndex As Integer) As Boolean
    
    Dim blnRet      As Boolean
    
    blnRet = False
    
    Select Case m_clsPRJobData(intPJIndex).PJState
    Case E_PJ_State.Paused
        ' PauseéÛêMëOÇÃÉXÉeÅ[É^ÉXÇ…ñﬂÇ∑
        m_clsPRJobData(intPJIndex).PJState = m_clsPRJobData(intPJIndex).PJStateBeforePause
        blnRet = True
    
    End Select
    
    Set_RPJobResume = blnRet

End Function
' <***

' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩëSÃﬂ€æΩºﬁÆÃﬁÇí‚é~èÛë‘Ç÷à⁄çsÇ∑ÇÈ
Public Function Set_CJLinkRPJobStop(ByVal intCJIndex As Integer) As Boolean
    
    Dim blnRet          As Boolean
    Dim blnStop         As Boolean
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim intPRJobCount   As Integer
    Dim strPRJobID      As String
    
    blnStop = False
    
    intPRJobCount = m_clsCtrlJobData(intCJIndex%).PRJobCount
    For Lp1% = 1 To intPRJobCount
        strPRJobID$ = m_clsCtrlJobData(intCJIndex%).PRJobID(Lp1%)
        For Lp2% = 1 To DEF_PRJOB_MAX%
            If strPRJobID$ = m_clsPRJobData(Lp2%).PRJobID Then
                blnRet = Set_RPJobStop(Lp2%)
                blnStop = blnStop Or blnRet
            End If
        Next Lp2%
    Next Lp1%
    
    Set_CJLinkRPJobStop = blnStop

End Function

' Ins. 2015/11/12 by Y.Tanabe ***>
' CJ Executing èÛë‘ÇÃÃﬂ€æΩºﬁÆÃﬁÇëSÇƒàÍéûí‚é~èÛë‘Ç÷à⁄çsÇ∑ÇÈ
Public Function Set_CJAllPause() As Boolean

    Dim blnRet              As Boolean
    Dim Lp1                 As Integer
    Dim Lp2                 As Integer
    Dim Lp3                 As Integer
    Dim intCJIndex          As Integer
    Dim intCtrlJobCount     As Integer
    Dim intRPJobCount       As Integer
    Dim strPRJobID          As String
    Dim blnPJNoState        As Boolean

    intCtrlJobCount% = GetCtrlJobCreateCount
    If intCtrlJobCount% = 0 Then
        Set_CJAllPause = False
        Exit Function
    End If
    
    blnRet = False
    For Lp1% = 1 To intCtrlJobCount%
        'steven 20170817 top
        intCJIndex% = CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1))    'steven 20170817

        If CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1)) = m_clsCtrlJobData(1).PortNumber Then
            intCJIndex% = 1
        ElseIf CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1)) = m_clsCtrlJobData(2).PortNumber Then
            intCJIndex% = 2
        End If
        'steven 20170817 down
        If m_clsCtrlJobData(intCJIndex%).CJState = E_CJ_State.Executing Then
            blnRet = blnRet Or Set_CJLinkRPJobPause(intCJIndex%)
        End If
    Next Lp1%
    
    Set_CJAllPause = blnRet
    
End Function

' CJ Pause èÛë‘ÇÃÃﬂ€æΩºﬁÆÃﬁÇëSÇƒãNìÆèÛë‘Ç÷à⁄çsÇ∑ÇÈ
Public Function Set_CJAllResume() As Boolean

    Dim blnRet              As Boolean
    Dim Lp1                 As Integer
    Dim Lp2                 As Integer
    Dim Lp3                 As Integer
    Dim intCJIndex          As Integer
    Dim intCtrlJobCount     As Integer
    Dim intRPJobCount       As Integer
    Dim strPRJobID          As String
    Dim blnPJNoState        As Boolean

    intCtrlJobCount% = GetCtrlJobCreateCount
    If intCtrlJobCount% = 0 Then
        Set_CJAllResume = False
        Exit Function
    End If
    
    blnRet = False
    For Lp1% = 1 To intCtrlJobCount%
        'steven 20170817 top
        intCJIndex% = CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1))    'steven 20170817
        
        If CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1)) = m_clsCtrlJobData(1).PortNumber Then
            intCJIndex% = 1
        ElseIf CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1)) = m_clsCtrlJobData(2).PortNumber Then
            intCJIndex% = 2
        
        End If
        'steven 20170817 down
        If m_clsCtrlJobData(intCJIndex%).CJState = E_CJ_State.Paused Then
            blnRet = blnRet Or Set_CJLinkRPJobResume(intCJIndex%)
        End If
    Next Lp1%
    
    Set_CJAllResume = blnRet
    
End Function
' <***

' Ins. 2015/10/01 by Y.Tanabe ***>
' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩëSÃﬂ€æΩºﬁÆÃﬁÇàÍéûí‚é~èÛë‘Ç÷à⁄çsÇ∑ÇÈ
Public Function Set_CJLinkRPJobPause(ByVal intCJIndex As Integer) As Boolean
    
    Dim blnRet          As Boolean
    Dim blnPause        As Boolean
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim intPRJobCount   As Integer
    Dim strPRJobID      As String
    
    blnPause = False
    
    intPRJobCount = m_clsCtrlJobData(intCJIndex%).PRJobCount
    For Lp1% = 1 To intPRJobCount
        strPRJobID$ = m_clsCtrlJobData(intCJIndex%).PRJobID(Lp1%)
        For Lp2% = 1 To DEF_PRJOB_MAX%
            If strPRJobID$ = m_clsPRJobData(Lp2%).PRJobID Then
                blnRet = Set_RPJobPause(Lp2%)
                blnPause = blnPause Or blnRet
            End If
        Next Lp2%
    Next Lp1%
    
    Set_CJLinkRPJobPause = blnPause

End Function

' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩëSÃﬂ€æΩºﬁÆÃﬁÇResume(àÍéûí‚é~ëOÇÃ)èÛë‘Ç÷à⁄çsÇ∑ÇÈ
Public Function Set_CJLinkRPJobResume(ByVal intCJIndex As Integer) As Boolean
    
    Dim blnRet          As Boolean
    Dim blnResume       As Boolean
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim intPRJobCount   As Integer
    Dim strPRJobID      As String
    
    blnResume = False
    
    intPRJobCount = m_clsCtrlJobData(intCJIndex%).PRJobCount
    For Lp1% = 1 To intPRJobCount
        strPRJobID$ = m_clsCtrlJobData(intCJIndex%).PRJobID(Lp1%)
        For Lp2% = 1 To DEF_PRJOB_MAX%
            If strPRJobID$ = m_clsPRJobData(Lp2%).PRJobID Then
                blnRet = Set_RPJobResume(Lp2%)
                blnResume = blnResume Or blnRet
            End If
        Next Lp2%
    Next Lp1%
    
    Set_CJLinkRPJobResume = blnResume

End Function

' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩëSÃﬂ€æΩºﬁÆÃﬁÇNoStateèÛë‘Ç÷à⁄çsÇ∑ÇÈ
Public Function Set_CJLinkRPJobCancel(ByVal intCJIndex As Integer) As Boolean
    
    Dim blnRet          As Boolean
    Dim blnCancel       As Boolean
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim intPRJobCount   As Integer
    Dim strPRJobID      As String
    
    blnCancel = False
    
    intPRJobCount = m_clsCtrlJobData(intCJIndex%).PRJobCount
    For Lp1% = 1 To intPRJobCount
        strPRJobID$ = m_clsCtrlJobData(intCJIndex%).PRJobID(Lp1%)
        For Lp2% = 1 To DEF_PRJOB_MAX%
            If strPRJobID$ = m_clsPRJobData(Lp2%).PRJobID Then
                blnRet = Set_RPJobCancel(Lp2%)
                blnCancel = blnCancel Or blnRet
            End If
        Next Lp2%
    Next Lp1%
    
    Set_CJLinkRPJobCancel = blnCancel

End Function
' <***

' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩÃﬂ€æΩºﬁÆÃﬁÇ™AbortingèÛë‘Ç©Ç«Ç§Ç©îªíËÇ∑ÇÈ
Public Function IsAborting_CJLinkRPJob(ByVal intCJIndex As Integer) As Boolean
    
    Dim blnRet          As Boolean
    Dim blnAborting     As Boolean
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim intPRJobCount   As Integer
    Dim strPRJobID      As String
    
    blnAborting = False
    intPRJobCount = m_clsCtrlJobData(intCJIndex%).PRJobCount
    For Lp1% = 1 To intPRJobCount
        strPRJobID$ = m_clsCtrlJobData(intCJIndex%).PRJobID(Lp1%)
        For Lp2% = 1 To DEF_PRJOB_MAX%
            If strPRJobID$ = m_clsPRJobData(Lp2%).PRJobID Then
                If m_clsPRJobData(Lp2%).PJState = E_PJ_State.Aborting Then
                    blnAborting = True
                    Exit For
                End If
                Exit For
            End If
        Next Lp2%
        
        If blnAborting Then
            Exit For
        End If
    Next Lp1%
    
    IsAborting_CJLinkRPJob = blnAborting

End Function

' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩÃﬂ€æΩºﬁÆÃﬁÇ™StoppingèÛë‘Ç©Ç«Ç§Ç©îªíËÇ∑ÇÈ
Public Function IsStopping_CJLinkRPJob(ByVal intCJIndex As Integer) As Boolean
    
    Dim blnRet          As Boolean
    Dim blnStopping     As Boolean
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim intPRJobCount   As Integer
    Dim strPRJobID      As String
    
    blnStopping = False
    intPRJobCount = m_clsCtrlJobData(intCJIndex%).PRJobCount
    For Lp1% = 1 To intPRJobCount
        strPRJobID$ = m_clsCtrlJobData(intCJIndex%).PRJobID(Lp1%)
        For Lp2% = 1 To DEF_PRJOB_MAX%
            If strPRJobID$ = m_clsPRJobData(Lp2%).PRJobID Then
                If m_clsPRJobData(Lp2%).PJState = E_PJ_State.Stopping Then
                    blnStopping = True
                    Exit For
                End If
            End If
        Next Lp2%
        
        If blnStopping Then
            Exit For
        End If
    Next Lp1%
    
    IsStopping_CJLinkRPJob = blnStopping

End Function

' Ins. 2015/10/01 by Y.Tanabe ***>
' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩÃﬂ€æΩºﬁÆÃﬁÇ™PausingèÛë‘Ç©Ç«Ç§Ç©îªíËÇ∑ÇÈ
Public Function IsPausing_CJLinkRPJob(ByVal intCJIndex As Integer) As Boolean
    
    Dim blnRet          As Boolean
    Dim blnPausing      As Boolean
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim intPRJobCount   As Integer
    Dim strPRJobID      As String
    
    blnPausing = False
    intPRJobCount = m_clsCtrlJobData(intCJIndex%).PRJobCount
    For Lp1% = 1 To intPRJobCount
        strPRJobID$ = m_clsCtrlJobData(intCJIndex%).PRJobID(Lp1%)
        For Lp2% = 1 To DEF_PRJOB_MAX%
            If strPRJobID$ = m_clsPRJobData(Lp2%).PRJobID Then
                If m_clsPRJobData(Lp2%).PJState = E_PJ_State.Pausing Then
                    blnPausing = True
                    Exit For
                End If
            End If
        Next Lp2%
        
        If blnPausing Then
            Exit For
        End If
    Next Lp1%
    
    IsPausing_CJLinkRPJob = blnPausing

End Function

' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩÃﬂ€æΩºﬁÆÃﬁÇ™PausedèÛë‘Ç©Ç«Ç§Ç©îªíËÇ∑ÇÈ
Public Function IsPaused_CJLinkRPJob(ByVal intCJIndex As Integer) As Boolean
    
    Dim blnRet          As Boolean
    Dim blnPaused       As Boolean
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim intPRJobCount   As Integer
    Dim strPRJobID      As String
    
    blnPaused = False
    intPRJobCount = m_clsCtrlJobData(intCJIndex%).PRJobCount
    For Lp1% = 1 To intPRJobCount
        strPRJobID$ = m_clsCtrlJobData(intCJIndex%).PRJobID(Lp1%)
        For Lp2% = 1 To DEF_PRJOB_MAX%
            If strPRJobID$ = m_clsPRJobData(Lp2%).PRJobID Then
                If m_clsPRJobData(Lp2%).PJState = E_PJ_State.Paused Then
                    blnPaused = True
                    Exit For
                End If
            End If
        Next Lp2%
        
        If blnPaused Then
            Exit For
        End If
    Next Lp1%
    
    IsPaused_CJLinkRPJob = blnPaused

End Function
' <***

' CJ Executing Å® PJ SettingUp
' PJ Queued    Å® PJ SettingUp ÇÃà⁄çsÇäƒéãÇ∑ÇÈ
Public Sub Check_PJQueuedToSettingUp()
        
    Dim Lp1                 As Integer
    Dim Lp2                 As Integer
    Dim Lp3                 As Integer
    Dim intCJIndex          As Integer
    Dim intRPJobCount       As Integer
    Dim intCtrlJobCount     As Integer
    Dim intMax              As Integer
    Dim blnSettingUp        As Boolean
    
    ' Rep. 2016/01/07 by Y.Tanabe ===>
    'If GetCtrlJobCreateCount = 0 Then
    '    Exit Sub
    'End If
    '
    '' êÊì™ÇÃ∫›ƒ€∞ŸºﬁÆÃﬁÇÃÇ›äƒéãÇ∑ÇÈ
    'intCJIndex% = CInt(m_clsCtrlJobIndexList.Strings(0))
    'If m_clsCtrlJobData(intCJIndex%).CJState(0) = E_CJ_State.Executing Then
    '    If m_clsCtrlJobData(intCJIndex%).CJState = E_CJ_State.Executing Then
    '
    '        intRPJobCount% = m_clsCtrlJobData(intCJIndex%).PRJobCount
    '        For Lp1% = 1 To intRPJobCount%
    '            For Lp2% = 1 To DEF_PRJOB_MAX%
    '                If m_clsCtrlJobData(intCJIndex%).PRJobID(Lp1%) = m_clsPRJobData(Lp2%).PRJobID$ Then
    '                    If m_clsPRJobData(Lp2%).PJState = E_PJ_State.SettingUp Then
    '                        ' SettingUpÇÃÃﬂ€æΩºﬁÆÃﬁÇ™Ç†ÇÈèÍçáÇÕÅAéüÇÃÃﬂ€æΩºﬁÆÃﬁÇSettinUpÇ÷à⁄çsÇµÇ»Ç¢
    '                        blnSettingUp = True
    '                        Exit For
    '                    ElseIf m_clsPRJobData(Lp2%).PJState = E_PJ_State.Queued Then
    '                        ' ëOÇÃÃﬂ€æΩºﬁÆÃﬁäJénÇ≥ÇÍÇΩÇÃÇ≈ÅAéüÇÃÃﬂ€æΩºﬁÆÃﬁÇSettingUpÇ÷à⁄çsÇ∑ÇÈ
    '                        m_clsPRJobData(Lp2%).PJState = E_PJ_State.SettingUp
    '                        blnSettingUp = True
    '                        Exit For
    '                    End If
    '                End If
    '            Next Lp2%
    '
    '            If blnSettingUp Then
    '                Exit For
    '            End If
    '        Next Lp1%
    '    End If
    'End If
    
    intCtrlJobCount% = GetCtrlJobCreateCount
    If intCtrlJobCount% = 0 Then
        Exit Sub
    End If
    
    intMax% = intCtrlJobCount% - 1
    For Lp3% = 0 To intMax%
        'steven 20170817 top
        intCJIndex% = CInt(m_clsCtrlJobIndexList.Strings(Lp3%))
        
        If CInt(m_clsCtrlJobIndexList.Strings(Lp3%)) = m_clsCtrlJobData(1).PortNumber Then
            intCJIndex% = 1
        ElseIf CInt(m_clsCtrlJobIndexList.Strings(Lp3%)) = m_clsCtrlJobData(2).PortNumber Then
            intCJIndex% = 2
        Else
'            Debug.Print "PJQueuedToSettingUp-" & m_clsCtrlJobIndexList.Strings(Lp3%)
        End If
        'steven 20170817 down
        If m_clsCtrlJobData(intCJIndex%).CJState(0) = E_CJ_State.Executing Then
            If m_clsCtrlJobData(intCJIndex%).CJState = E_CJ_State.Executing Then
        
                intRPJobCount% = m_clsCtrlJobData(intCJIndex%).PRJobCount
                For Lp1% = 1 To intRPJobCount%
                    For Lp2% = 1 To DEF_PRJOB_MAX%
                        If m_clsCtrlJobData(intCJIndex%).PRJobID(Lp1%) = m_clsPRJobData(Lp2%).PRJobID$ Then
                            If m_clsPRJobData(Lp2%).PJState = E_PJ_State.SettingUp Then
                                ' SettingUpÇÃÃﬂ€æΩºﬁÆÃﬁÇ™Ç†ÇÈèÍçáÇÕÅAéüÇÃÃﬂ€æΩºﬁÆÃﬁÇSettinUpÇ÷à⁄çsÇµÇ»Ç¢
                                blnSettingUp = True
                                Exit For
                            ElseIf m_clsPRJobData(Lp2%).PJState = E_PJ_State.Queued Then
                                ' ëOÇÃÃﬂ€æΩºﬁÆÃﬁäJénÇ≥ÇÍÇΩÇÃÇ≈ÅAéüÇÃÃﬂ€æΩºﬁÆÃﬁÇSettingUpÇ÷à⁄çsÇ∑ÇÈ
                                m_clsPRJobData(Lp2%).PJState = E_PJ_State.SettingUp
                                blnSettingUp = True
                                Exit For
                            End If
                        End If
                    Next Lp2%
                    
                    If blnSettingUp Then
                        Exit For
                    End If
                Next Lp1%
            End If
        End If
    Next Lp3%
    ' <===
    
End Sub

' Ins. 2015/11/12 by Y.Tanabe ***>
' PJ Pausing Å® PJ PausedÇÃà⁄çsÇäƒéãÇ∑ÇÈ
Private Sub Check_PJPausingToPaused()

    Dim Lp1                 As Integer
    Dim Lp2                 As Integer
    Dim Lp3                 As Integer
    Dim Lp4                 As Integer
    Dim intCount            As Integer
    Dim intCJIndex          As Integer
    Dim intCtrlJobCount     As Integer
    Dim intRPJobCount       As Integer
    Dim intSubstCount       As Integer
    Dim intBatchNum         As Integer
    Dim intSlotNum          As Integer
    Dim intStatus           As Integer
    Dim intPlcSlot          As Integer
    Dim intPLCBatchNum      As Integer
    Dim intPLCLDNum         As Integer
    Dim intPLCStatus        As Integer
    Dim blnPJPausing        As Boolean
    Dim strPRJobID          As String
    
    intCtrlJobCount% = GetCtrlJobCreateCount
    If intCtrlJobCount% = 0 Then
        Exit Sub
    End If
            
    For Lp1% = 1 To intCtrlJobCount%
        'steven 20170817 top
        ' CJ≤›√ﬁØ∏Ω
        intCJIndex% = CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1))    'steven 20170817
        
        If CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1)) = m_clsCtrlJobData(1).PortNumber Then
            intCJIndex% = 1
        ElseIf CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1)) = m_clsCtrlJobData(2).PortNumber Then
            intCJIndex% = 2
        End If
        'steven 20170817 down
        intRPJobCount% = m_clsCtrlJobData(intCJIndex%).PRJobCount
        intBatchNum% = m_clsCtrlJobData(intCJIndex%).BatchNumber%
        intCount% = 0
        
        If m_clsCtrlJobData(intCJIndex%).CJState = E_CJ_State.Paused Then
            For Lp2% = 1 To intRPJobCount%
            
                strPRJobID$ = m_clsCtrlJobData(intCJIndex%).PRJobID(Lp2%)
                For Lp3% = 1 To DEF_PRJOB_MAX%
                    
                    If strPRJobID$ = m_clsPRJobData(Lp3%).PRJobID$ Then
                        ' PRJobÇÃäÓî¬êîÇéÊìæÇ∑ÇÈ
                        intSubstCount% = m_clsPRJobData(Lp3%).SubstrateCount
                        
                        ' ÉvÉçÉZÉXÉWÉáÉuÇ™äJénÇ≥ÇÍÇΩÇ©Ç«Ç§Ç©îªíËÇ∑ÇÈ
                        blnPJPausing = False
                        For Lp4% = 1 To intSubstCount%
                            ' Ω€Øƒî‘çÜÇéÊìæÇ∑ÇÈ
                            intSlotNum% = m_clsPRJobData(Lp3%).SlotID(Lp4%)
                            intCount% = intCount% + 1
                            Call GetProcSlotList(intCJIndex%, intCount%, intPLCStatus%, intPLCLDNum%, intPlcSlot%, intPLCBatchNum%)
                            
                            If intBatchNum% = intPLCBatchNum% Then
                                If intSlotNum% = intPlcSlot% Then
                                    Select Case CLng(intPLCStatus%)
                                    Case E_SlotProState.Pausing, E_SlotProState.Processing
                                        ' Ç‹ÇæàÍéûí‚é~èàóùíÜ
                                        blnPJPausing = True
                                        Exit For
                                    End Select
        
                                End If
                            End If
                        Next Lp4%
                        
                        If Not blnPJPausing Then
                            If m_clsPRJobData(Lp3%).PJState = E_PJ_State.Pausing Then
                                ' PJ SettingUp Å® PJ Processing Ç÷à⁄çsÇ∑ÇÈ
                                m_clsPRJobData(Lp3%).PJState = E_PJ_State.Paused
                            End If
                        End If
                        
                        Exit For
                    End If
                Next Lp3%
            Next Lp2%
        End If
        
    Next Lp1%


End Sub
' <***

' PJ SettingUp Å® PJ Processing ÇäƒéãÇ∑ÇÈ
Private Sub Check_PJSettingUpToProcessing()

    Dim Lp1                 As Integer
    Dim Lp2                 As Integer
    Dim Lp3                 As Integer
    Dim Lp4                 As Integer
    Dim intCount            As Integer
    Dim intCJIndex          As Integer
    Dim intCtrlJobCount     As Integer
    Dim intRPJobCount       As Integer
    Dim intSubstCount       As Integer
    Dim intBatchNum         As Integer
    Dim intSlotNum          As Integer
    Dim intStatus           As Integer
    Dim intPlcSlot          As Integer
    Dim intPLCBatchNum      As Integer
    Dim intPLCLDNum         As Integer
    Dim intPLCStatus        As Integer
    Dim blnPJProcessing     As Boolean
    Dim strPRJobID          As String
    
    ' PJ Processing Å® PJ Process Compelte, PJ Stopping Å® PJ Stopped, PJ Aborting PJ Aborted
    intCtrlJobCount% = GetCtrlJobCreateCount
    If intCtrlJobCount% = 0 Then
        Exit Sub
    End If
            
    For Lp1% = 1 To intCtrlJobCount%
        'steven 20170817 top
        'CJ index   ' CJ≤›√ﬁØ∏
        intCJIndex% = CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1))    'steven 20170817
        
        If CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1)) = m_clsCtrlJobData(1).PortNumber Then
            intCJIndex% = 1
        ElseIf CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1)) = m_clsCtrlJobData(2).PortNumber Then
            intCJIndex% = 2
        Else
'            Debug.Print "PJSettingUpToProcessing-" & m_clsCtrlJobIndexList.Strings(Lp1% - 1)
        End If
        'steven 20170817 down
        intRPJobCount% = m_clsCtrlJobData(intCJIndex%).PRJobCount
        intBatchNum% = m_clsCtrlJobData(intCJIndex%).BatchNumber%
        intCount% = 0
        For Lp2% = 1 To intRPJobCount%
        
            strPRJobID$ = m_clsCtrlJobData(intCJIndex%).PRJobID(Lp2%)
            For Lp3% = 1 To DEF_PRJOB_MAX%
                
                If strPRJobID$ = m_clsPRJobData(Lp3%).PRJobID$ Then
                    ' PRJobÇÃäÓî¬êîÇéÊìæÇ∑ÇÈ
                    intSubstCount% = m_clsPRJobData(Lp3%).SubstrateCount
                    
                    ' ÉvÉçÉZÉXÉWÉáÉuÇ™äJénÇ≥ÇÍÇΩÇ©Ç«Ç§Ç©îªíËÇ∑ÇÈ
                    blnPJProcessing = False
                    For Lp4% = 1 To intSubstCount%
                        ' Ω€Øƒî‘çÜÇéÊìæÇ∑ÇÈ
                        intSlotNum% = m_clsPRJobData(Lp3%).SlotID(Lp4%)
                        intCount% = intCount% + 1
                        Call GetProcSlotList(intCJIndex%, intCount%, intPLCStatus%, intPLCLDNum%, intPlcSlot%, intPLCBatchNum%)
                        
                        If intBatchNum% = intPLCBatchNum% Then
                            If intSlotNum% = intPlcSlot% Then
                                Select Case CLng(intPLCStatus%)
                                Case E_SlotProState.Processing, E_SlotProState.Complete, E_SlotProState.Skiped
                                    ' ÉvÉçÉZÉXÉWÉáÉuÇ™äJénÇ≥ÇÍÇΩ
                                    blnPJProcessing = True
                                End Select
    
                            End If
                        End If
                    Next Lp4%
                    
                    If blnPJProcessing Then
                        If m_clsPRJobData(Lp3%).PJState = E_PJ_State.SettingUp Then
                            ' PJ SettingUp Å® PJ Processing Ç÷à⁄çsÇ∑ÇÈ
                            m_clsPRJobData(Lp3%).PJState = E_PJ_State.Processing
                        End If
                    End If
                    
                    Exit For
                End If
            Next Lp3%
        Next Lp2%
    Next Lp1%

End Sub

' Del. 2015/11/12 by Y.Tanabe ***>
'' äÓî¬SkipÇäƒéãÇ∑ÇÈ
'Private Sub Check_SubstrateSkip()
'
'    Dim Lp1                 As Integer
'    Dim Lp2                 As Integer
'    Dim Lp3                 As Integer
'    Dim Lp4                 As Integer
'    Dim intCount            As Integer
'    Dim intCJIndex          As Integer
'    Dim intCtrlJobCount     As Integer
'    Dim intRPJobCount       As Integer
'    Dim intSubstCount       As Integer
'    Dim intBatchNum         As Integer
'    Dim intPCSlotNum        As Integer
'    Dim intPCLDNum          As Integer
'    Dim intPLCStatus        As Integer
'    Dim intPLCLDNum         As Integer
'    Dim intPLCSlotNum       As Integer
'    Dim intPLCBatchNum      As Integer
'    Dim blnPJComp           As Boolean
'    Dim blnSkip             As Boolean
'    Dim strPRJobID          As String
'    Dim eSlotProState       As E_SlotProState
'    Dim eSubstProcState     As E_SubstProcState
'
'    intCtrlJobCount% = GetCtrlJobCreateCount
'    If intCtrlJobCount% = 0 Then
'        Exit Sub
'    End If
'
'    For Lp1% = 1 To intCtrlJobCount%
'        ' CJ≤›√ﬁØ∏Ω
'        intCJIndex% = CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1))
'        intRPJobCount% = m_clsCtrlJobData(intCJIndex%).PRJobCount
'        intPCLDNum% = m_clsCtrlJobData(intCJIndex%).GroupNumber%
'        intBatchNum% = m_clsCtrlJobData(intCJIndex%).BatchNumber%
'        intCount% = 0
'        For Lp2% = 1 To intRPJobCount%
'
'            strPRJobID$ = m_clsCtrlJobData(intCJIndex%).PRJobID(Lp2%)
'            For Lp3% = 1 To DEF_PRJOB_MAX%
'
'                If strPRJobID$ = m_clsPRJobData(Lp3%).PRJobID$ Then
'                    ' PRJobÇÃäÓî¬êîÇéÊìæÇ∑ÇÈ
'                    intSubstCount% = m_clsPRJobData(Lp3%).SubstrateCount
'
'                    For Lp4% = 1 To intSubstCount%
'                        ' Ω€Øƒî‘çÜÇéÊìæÇ∑ÇÈ
'                        intPCSlotNum% = m_clsPRJobData(Lp3%).SlotID(Lp4%)
'
'                        ' PLCÇ©ÇÁΩ€ØƒìÆçÏïÒçêÇéÊìæÇ∑ÇÈ
'                        intCount% = intCount% + 1
'                        Call GetProcSlotList(intCJIndex%, intCount%, intPLCStatus%, intPLCLDNum%, intPLCSlotNum%, intPLCBatchNum%)
'
'                        If 0 < intPLCBatchNum% And intPLCBatchNum% <= MDEF_BAT_MAX% Then
'                            If intBatchNum% = intPLCBatchNum% Then
'                                If 0 < intPCSlotNum% And intPCSlotNum% <= DEF_HOST_WORK_MAX% Then
'                                    If intPCSlotNum% = intPLCSlotNum% And intPCLDNum% = intPLCLDNum% Then
'
'                                        ' Ω√∞ºﬁÇ…Ç‹ÇæäÓî¬Ç™Ç†ÇÈèÍçá
'                                        If IsProcessing_Stage(intBatchNum%, intPCLDNum%, intPCSlotNum%) Then
'                                            ' Ω€ØƒÇÃèàóùÇ™Ç‹ÇæèIÇÌÇ¡ÇƒÇ¢Ç»Ç¢
'
'                                        ' Ω√∞ºﬁÇ©ÇÁäÓî¬Ç™Ç»Ç≠Ç»Ç¡ÇΩèÍçá
'                                        Else
'                                            Select Case CLng(intPLCStatus%)
'                                            Case E_SlotProState.Skiped
'                                                If 0 < intBatchNum% And intBatchNum% <= MDEF_BAT_MAX Then
'                                                    ' Rep. 2015/11/06 by Y.Tanabe ***>
'                                                    'eSubstProcState = Get_SubstProcState(intBatchNum%, intPCSlotNum%, E_SubstType.Wafer)
'                                                    'If eSubstProcState = E_SubstProcState.NeedsProcessing Or _
'                                                    '   eSubstProcState = E_SubstProcState.InProcess Then
'                                                    '    Call Set_SubstProcState(intBatchNum%, intPCSlotNum%, E_SubstType.Wafer, E_SubstProcState.Skipped)
'                                                    'End If
'                                                    ' <***
'                                                End If
'                                            End Select
'                                        End If
'
'                                    End If
'                                End If
'                            End If
'                        End If
'                    Next Lp4%
'
'                    Exit For
'                End If
'            Next Lp3%
'        Next Lp2%
'    Next Lp1%
'
'End Sub
' <***

' PJ Processing Å® PJ Process Compelte
' PJ Stopping   Å® PJ Stopped
 'PJ Aborting °˜ Monitor PJ Aborted      ' PJ Aborting   Å® PJ Aborted ÇäƒéãÇ∑ÇÈ
'Private Sub Check_ProcessComplete()
'
'    Dim Lp1                 As Integer
'    Dim Lp2                 As Integer
'    Dim Lp3                 As Integer
'    Dim Lp4                 As Integer
'    Dim intCount            As Integer
'    Dim intCJIndex          As Integer
'    Dim intCtrlJobCount     As Integer
'    Dim intRPJobCount       As Integer
'    Dim intSubstCount       As Integer
'    Dim intBatchNum         As Integer
'    Dim intPCSlotNum        As Integer
'    Dim intPCLDNum          As Integer
'    Dim intPLCStatus        As Integer
'    Dim intPLCLDNum         As Integer
'    Dim intPLCSlotNum       As Integer
'    Dim intPLCBatchNum      As Integer
'    Dim intPCStatus2        As Integer
'    Dim intPCLDNum2         As Integer
'    Dim intPCSlotNum2       As Integer
'    Dim intPCBatchNum2      As Integer
'    Dim blnPJComp           As Boolean
'    Dim blnSkip             As Boolean
'    Dim strPRJobID          As String
'    Dim eSlotProState       As E_SlotProState
'    Dim blnCheck            As Boolean
'
'    intCtrlJobCount% = GetCtrlJobCreateCount
'    If intCtrlJobCount% = 0 Then
'        Exit Sub
'    End If
'
'    For Lp1% = 1 To intCtrlJobCount%
'        'steven 20170817 top
'        'CJ index   ' CJ≤›√ﬁØ∏
'        intCJIndex% = CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1))    'steven 20170817
'
'        If CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1)) = m_clsCtrlJobData(1).PortNumber Then
'            intCJIndex% = 1
'        ElseIf CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1)) = m_clsCtrlJobData(2).PortNumber Then
'            intCJIndex% = 2
'        Else
''            Debug.Print "ProcessComplete-" & m_clsCtrlJobIndexList.Strings(Lp1% - 1)
'        End If
'        'steven 20170817 down
'        intRPJobCount% = m_clsCtrlJobData(intCJIndex%).PRJobCount
'        intPCLDNum% = m_clsCtrlJobData(intCJIndex%).GroupNumber%
'        intBatchNum% = m_clsCtrlJobData(intCJIndex%).BatchNumber%
'        intCount% = 0
'        For Lp2% = 1 To intRPJobCount%
'
'            strPRJobID$ = m_clsCtrlJobData(intCJIndex%).PRJobID(Lp2%)
'            For Lp3% = 1 To DEF_PRJOB_MAX%
'
'                If strPRJobID$ = m_clsPRJobData(Lp3%).PRJobID$ Then
'                    ' PRJobÇÃäÓî¬êîÇéÊìæÇ∑ÇÈ
'                    intSubstCount% = m_clsPRJobData(Lp3%).SubstrateCount
'
'                    ' ÉvÉçÉZÉXÉWÉáÉuÇ™äÆóπÇµÇƒÇ¢ÇÈÇ©îªíËÇ∑ÇÈ
'                    blnPJComp = True
'                    blnCheck = False
'                    For Lp4% = 1 To intSubstCount%
'                        ' Ω€Øƒî‘çÜÇéÊìæÇ∑ÇÈ
'                        intPCSlotNum% = m_clsPRJobData(Lp3%).SlotID(Lp4%)
'
'                        ' PLCÇ©ÇÁΩ€ØƒìÆçÏïÒçêÇéÊìæÇ∑ÇÈ
'                        intCount% = intCount% + 1
'                        Call GetProcSlotList(intCJIndex%, intCount%, intPLCStatus%, intPLCLDNum%, intPLCSlotNum%, intPLCBatchNum)
'
'                        ' Rep. 2015/11/11 by Y.Tanabe ***>
'                        'If 0 < intPCSlotNum% And intPCSlotNum% <= DEF_HOST_WORK_MAX% Then
'                        '    If intPCSlotNum% = intPLCSlotNum% And intPCLDNum% = intPLCLDNum% Then
'                        '        blnCheck = True
'                        '        ' Ω√∞ºﬁÇ…Ç‹ÇæäÓî¬Ç™Ç†ÇÈèÍç
'                        '        If IsProcessing_Stage(intBatchNum%, intPCLDNum%, intPCSlotNum%) Then
'                        '            ' Ãﬂ€æΩºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩΩ€ØƒÇÃèàóùÇ™Ç‹ÇæèIÇÌÇ¡ÇƒÇ¢Ç»Ç¢
'                        '            blnPJComp = False
'                        '            Exit For
'                        '
'                        '        ' Ω√∞ºﬁÇ©ÇÁäÓî¬Ç™Ç»Ç≠Ç»Ç¡ÇΩèÍç
'                        '        Else
'                        '            If intBatchNum% = intPLCBatchNum% Then
'                        '                Select Case CLng(intPLCStatus%)
'                        '                Case E_SlotProState.SettingUp, _
'                        '                     E_SlotProState.Processing, _
'                        '                     E_SlotProState.Stopping, _
'                        '                     E_SlotProState.Aborting
'                        '
'                        '                     ' Ãﬂ€æΩºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩΩ€ØƒÇÃèàóùÇ™Ç‹ÇæèIÇÌÇ¡ÇƒÇ¢Ç»Ç¢
'                        '                     blnPJComp = False
'                        '                     Exit For
'                        '
'                        '                Case E_SlotProState.Complete
'                        '                    If eSlotProState < E_SlotProState.Complete Then
'                        '                        eSlotProState = E_SlotProState.Complete
'                        '                    End If
'                        '
'                        '                Case E_SlotProState.Stopped
'                        '                    If eSlotProState < E_SlotProState.Stopped Then
'                        '                        eSlotProState = E_SlotProState.Stopped
'                        '                    End If
'                        '
'                        '                Case E_SlotProState.Aborted
'                        '                    If eSlotProState < E_SlotProState.Aborted Then
'                        '                        eSlotProState = E_SlotProState.Aborted
'                        '                    End If
'                        '
'                        '                Case E_SlotProState.Skiped
'                        '                    blnSkip = True
'                        '                End Select
'                        '            End If
'                        '        End If
'                        '
'                        '    Else
'                        '
'                        '        ' ëïíuì‡Ç©ÇÁéËÇ≈äÓî¬ÇéÊÇËèoÇµÅA√ﬁ∞¿∏ÿ±Œﬁ¿›∏ÿØ∏ÇµÇΩèÍçáÇÃîªí
'                        '        If intPLCSlotNum% = 0 Then
'                        '            If m_clsPRJobData(Lp3%).PJState = E_PJ_State.Aborting Then
'                        '                If eSlotProState < E_SlotProState.Aborted Then
'                        '                    eSlotProState = E_SlotProState.Aborted
'                        '                    blnCheck = True
'                        '                End If
'                        '            End If
'                        '        End If
'                        '    End If
'                        'End If
'
'                        ' PCÇ©ÇÁÇÃéwé¶ÇéÊìæÇ∑ÇÈ
'                        Call GetProReqSlotList(intCJIndex%, intCount%, intPCStatus2%, intPCLDNum2%, intPCSlotNum2%, intPCBatchNum2)
'
'                        If 0 < intPCSlotNum% And intPCSlotNum% <= DEF_HOST_WORK_MAX% Then
'                            If intPCSlotNum% = intPLCSlotNum% And intPCLDNum% = intPLCLDNum% Then
'                                If intBatchNum% = intPLCBatchNum% Then
'                                    Select Case CLng(intPCStatus2%)
'                                    ' éÊÇËèoÇµéwé¶Ç»Çµ
'                                    Case E_SlotProState.NoProcess
'
'
'                                    ' äÓî¬éÊÇËèoÇµóvãÅ
'                                    Case E_SlotProState.ProcessReq
'                                        Select Case CLng(intPLCStatus%)
'                                        ' 20210720 allen fix
'                                        Case E_SlotProState.Complete
'                                            blnPJComp = True
'                                            ' ***>
'                                        Case E_SlotProState.Stopped, E_SlotProState.Aborted 'E_SlotProState.Complete,
'                                            ' èàóùäÆóπ
'
'                                        Case Else
'                                            ' èàóùë“ÇøÇ‹ÇΩÇÕèàóùíÜ
'                                            blnPJComp = False
'                                        End Select
'
'                                    Case E_SlotProState.StopReq
'                                        If CLng(intPLCStatus%) <> E_SlotProState.Stopped Then
'                                            ' StopèàóùíÜ
'                                            blnPJComp = False
'                                        End If
'
'                                    Case E_SlotProState.AbortReq
'                                        If CLng(intPLCStatus%) <> E_SlotProState.Aborted Then
'                                            ' AbortèàóùíÜ
'                                            blnPJComp = False
'                                        End If
'
'                                    Case E_SlotProState.PauseReq
'                                        blnPJComp = False
'
'                                    End Select
'                                End If
'                            End If
'                        End If
'                        ' <***
'                    Next Lp4%
'
'                    ' Rep. 2015/11/11 by Y.Tanabe ***>
'                    '' Ãﬂ€æΩºﬁÆÃﬁÇ™äÆóπÇµÇƒÇ¢ÇÈ
'                    '' ¡™Ø∏ÇµÇΩè„Ç≈Ãﬂ€æΩºﬁÆÃﬁÇ™äÆóπÇµÇƒÇ¢ÇÈ
'                    'If (blnCheck) And (blnPJComp) Then
'                    '    If m_clsPRJobData(Lp3%).PJState(0) = m_clsPRJobData(Lp3%).PJState(1) Then
'                    '        Select Case m_clsPRJobData(Lp3%).PJState
'                    '        Case E_PJ_State.Processing
'                    '            If eSlotProState = E_SlotProState.Complete Then
'                    '                ' PJ Processing Å® PJ Process CompelteÇ÷à⁄çsÇ∑ÇÈ
'                    '                m_clsPRJobData(Lp3%).PJState = E_PJ_State.ProcessComplete
'                    '            ElseIf eSlotProState = E_SlotProState.NoProcess Then
'                    '                If blnSkip Then
'                    '                    ' PJ Processing Å® PJ Process CompelteÇ÷à⁄çsÇ∑ÇÈ
'                    '                    m_clsPRJobData(Lp3%).PJState = E_PJ_State.ProcessComplete
'                    '                End If
'                    '            End If
'                    '
'                    '        Case E_PJ_State.Stopping
'                    '            If eSlotProState = E_SlotProState.Stopped Then
'                    '                ' PJ Stopping Å® PJ StoppedÇ÷à⁄çsÇ∑ÇÈ
'                    '                m_clsPRJobData(Lp3%).PJState = E_PJ_State.Stopped
'                    '
'                    '            ElseIf eSlotProState = E_SlotProState.NoProcess Then
'                    '                ' PJ Stopping Å® PJ StoppedÇ÷à⁄çsÇ∑ÇÈ
'                    '                m_clsPRJobData(Lp3%).PJState = E_PJ_State.Stopped
'                    '
'                    '            End If
'                    '
'                    '        Case E_PJ_State.Aborting
'                    '            If eSlotProState = E_SlotProState.Aborted Then
'                    '                ' PJ Aborting Å® PJ AbortedÇ÷à⁄çsÇ∑ÇÈ
'                    '                m_clsPRJobData(Lp3%).PJState = E_PJ_State.Aborted
'                    '
'                    '            ElseIf eSlotProState = E_SlotProState.NoProcess Then
'                    '                ' PJ Aborting Å® PJ AbortedÇ÷à⁄çsÇ∑ÇÈ
'                    '                m_clsPRJobData(Lp3%).PJState = E_PJ_State.Aborted
'                    '            End If
'                    '
'                    '        End Select
'                    '    End If
'                    'End If
'                    '
'                    'Exit For
'
'                    ' Ãﬂ€æΩºﬁÆÃﬁÇ™äÆóπÇµÇƒÇ¢ÇÈ
'                    If blnPJComp Then
'                        If m_clsPRJobData(Lp3%).PJState(0) = m_clsPRJobData(Lp3%).PJState(1) Then
'                            Select Case m_clsPRJobData(Lp3%).PJState
'                            Case E_PJ_State.Processing
'                                ' PJ Processing Å® PJ Process CompelteÇ÷à⁄çsÇ∑ÇÈ
'                                m_clsPRJobData(Lp3%).PJState = E_PJ_State.ProcessComplete
'
'                            Case E_PJ_State.Stopping
'                                ' PJ Stopping Å® PJ StoppedÇ÷à⁄çsÇ∑ÇÈ
'                                m_clsPRJobData(Lp3%).PJState = E_PJ_State.Stopped
'
'                            Case E_PJ_State.Aborting
'                                ' PJ Aborting Å® PJ AbortedÇ÷à⁄çsÇ∑ÇÈ
'                                m_clsPRJobData(Lp3%).PJState = E_PJ_State.Aborted
'                            End Select
'                        End If
'                    End If
'
'                    Exit For
'                    ' <***
'                End If
'            Next Lp3%
'        Next Lp2%
'    Next Lp1%
'
'End Sub

' 20230307 allen fix

Private Sub Check_ProcessComplete()

    Dim Lp1                 As Integer
    Dim Lp2                 As Integer
    Dim Lp3                 As Integer
    Dim Lp4                 As Integer
    Dim intCount            As Integer
    Dim intCJIndex          As Integer
    Dim intCtrlJobCount     As Integer
    Dim intRPJobCount       As Integer
    Dim intSubstCount       As Integer
    Dim intBatchNum         As Integer
    Dim intPCSlotNum        As Integer
    Dim intPCLDNum          As Integer
    Dim intPLCStatus        As Integer
    Dim intPLCLDNum         As Integer
    Dim intPLCSlotNum       As Integer
    Dim intPLCBatchNum      As Integer
    Dim intPCStatus2        As Integer
    Dim intPCLDNum2         As Integer
    Dim intPCSlotNum2       As Integer
    Dim intPCBatchNum2      As Integer
    Dim blnPJComp           As Boolean
    Dim blnSkip             As Boolean
    Dim strPRJobID          As String
    Dim eSlotProState       As E_SlotProState
    Dim blnCheck            As Boolean
    Dim strLog As String ' 20230307 allen
    '    Dim strBeforeStart As String ' 20230420 allen add
    ' 20231214 allen add
    Dim lngPlcAddr As Long
    Dim lngValue As Long
    Dim blnPJCompleteCheck As Boolean
    Dim blnCurr As Boolean
    Dim blnPrev As Boolean
    
    '***>
    strLog = "Check_ProcessComplete"
    
    intCtrlJobCount% = GetCtrlJobCreateCount

    If intCtrlJobCount% = 0 Then
        Exit Sub
    End If
            
    For Lp1% = 1 To intCtrlJobCount%
        'steven 20170817 top
        'CJ index   ' CJ≤›√ﬁØ∏
        intCJIndex% = CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1))    'steven 20170817
        
        If CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1)) = m_clsCtrlJobData(1).PortNumber Then
            intCJIndex% = 1
        ElseIf CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1)) = m_clsCtrlJobData(2).PortNumber Then
            intCJIndex% = 2
        Else
            '            Debug.Print "ProcessComplete-" & m_clsCtrlJobIndexList.Strings(Lp1% - 1)
        End If

        'steven 20170817 down
        intRPJobCount% = m_clsCtrlJobData(intCJIndex%).PRJobCount
        intPCLDNum% = m_clsCtrlJobData(intCJIndex%).GroupNumber%
        intBatchNum% = m_clsCtrlJobData(intCJIndex%).BatchNumber%
        intCount% = 0

        For Lp2% = 1 To intRPJobCount%
        
            strPRJobID$ = m_clsCtrlJobData(intCJIndex%).PRJobID(Lp2%)

            For Lp3% = 1 To DEF_PRJOB_MAX%
            
                If strPRJobID$ = m_clsPRJobData(Lp3%).PRJobID$ Then
                    ' PRJobÇÃäÓî¬?ÇéÊìæÇ∑ÇÈ
                    intSubstCount% = m_clsPRJobData(Lp3%).SubstrateCount
                                    
                    ' Év?ÉZÉXÉW?ÉuÇ™äÆóπÇµÇƒÇ¢ÇÈÇ©îªíËÇ∑ÇÈ
                    blnPJComp = True
                    blnCheck = False

                    For Lp4% = 1 To intSubstCount%
                        ' Ω€Øƒî‘?ÇéÊìæÇ∑ÇÈ
                        intPCSlotNum% = m_clsPRJobData(Lp3%).SlotID(Lp4%)
                        
                        ' PLCÇ©ÇÁΩ€ØƒìÆçÏïÒ?ÇéÊìæÇ∑ÇÈ
                        intCount% = intCount% + 1
                        Call GetProcSlotList(intCJIndex%, intCount%, intPLCStatus%, intPLCLDNum%, intPLCSlotNum%, intPLCBatchNum)
                        
                        ' PCÇ©ÇÁÇÃéwé¶ÇéÊìæÇ∑ÇÈ
                        Call GetProReqSlotList(intCJIndex%, intCount%, intPCStatus2%, intPCLDNum2%, intPCSlotNum2%, intPCBatchNum2)
                        
                        If 0 < intPCSlotNum% And intPCSlotNum% <= DEF_HOST_WORK_MAX% Then
                            If intPCSlotNum% = intPLCSlotNum% And intPCLDNum% = intPLCLDNum% Then
                                If intBatchNum% = intPLCBatchNum% Then

                                    ' 20230327 allen fix CJ complete problem
                                    Select Case CLng(intPCStatus2%)

                                            ' No removal instruction
                                        Case E_SlotProState.NoProcess
                                    
                                            ' Substrate removal request
                                        Case E_SlotProState.ProcessReq

                                            Select Case CLng(intPLCStatus%)

                                                    'S 20150819 T.HYODO Addition of judgment on the presence / absence of carrier of port
                                                    '                                        Case E_SlotProState.Complete, E_SlotProState.Stopped, E_SlotProState.Aborted
                                                    ' Processing complete
                                                Case E_SlotProState.Complete

                                                    ' 20231215 allen add
                                                    If intCJIndex% = 1 Then
                                                        If frmMonitorMain.lblSlotInfo1(0).Caption <> "Process end" Then
                                                            blnPJComp = False
                                                            '                                                            Exit Sub
                                                        Else

                                                            If eSlotProState < E_SlotProState.Complete Then
                                                                eSlotProState = E_SlotProState.Complete
                                                                ' blnPJComp = True
                                                                '                                                        Call zsubLog("LP :  " & intCJIndex & ", Set Process Complete", True)
                                                            End If
                                                        End If

                                                    ElseIf intCJIndex% = 2 Then

                                                        If frmMonitorMain.lblSlotInfo1(1).Caption <> "Process end" Then
                                                            '                                                            Exit Sub
                                                            blnPJComp = False
                                                        Else

                                                            If eSlotProState < E_SlotProState.Complete Then
                                                                eSlotProState = E_SlotProState.Complete
                                                                ' blnPJComp = True
                                                                '                                                        Call zsubLog("LP :  " & intCJIndex & ", Set Process Complete", True)
                                                            End If
                                                        End If
                                                    End If

                                                    ' 20231215***>

                                                    '                                                    If eSlotProState < E_SlotProState.Complete Then
                                                    '                                                        eSlotProState = E_SlotProState.Complete
                                                    '                                                        ' blnPJComp = True
                                                    ''                                                        Call zsubLog("LP :  " & intCJIndex & ", Set Process Complete", True)
                                                    '                                                    End If

                                                    ' 20230420 allen add ***>
                                                    '                                                    strBeforeStart = ""
                                                    '
                                                    '                                                    If intCJIndex% = 1 Then
                                                    ''                                                        strBeforeStart = frmMonitorMain.lblSlotInfo1(0).Caption
                                                    '                                                    ElseIf intCJIndex% = 2 Then
                                                    ''                                                        strBeforeStart = frmMonitorMain.lblSlotInfo1(1).Caption
                                                    '                                                    End If
                                                    '
                                                    '                                                    ' ***>
                                                    '                                                    ' 20231214 allen add ***>
                                                    '                                                                                                            ' ?çHäÆóπéÊìæ(1501&:&H10,&H20)
                                                    '                                                        blnCurr = fncGetProEnd(intCJIndex%)
                                                    '                                                        blnPrev = fncGetProEnd(intCJIndex%, True)
                                                    '
                                                    '                                                        If blnCurr <> blnPrev Then
                                                    '                                                            ' åªç›Ã◊∏ﬁÇæØ?
                                                    '                                                            blnPJCompleteCheck = blnCurr
                                                    '                                                        End If
                                                    '
                                                    '                                                    If blnPrev Or blnPJCompleteCheck Then   ' 20231211 allen add
                                                    '

                                                    '
                                                    '                                                    Else
                                                    '                                                        ' 20231211 allen add
                                                    '                                                        blnPJComp = False
                                                    ''                                                        For lngPlcAddr& = 18000 To 18060
                                                    ''                                                            lngValue& = fncGetMelsecData_Word(lngPlcAddr&)
                                                    ''                                                            Call zsubLog("CJCompleteDebug3 : " & lngPlcAddr & ", ", lngValue&, True)
                                                    ''                                                        Next lngPlcAddr&
                                                    ''
                                                    ''                                                        For lngPlcAddr& = 18300 To 18360
                                                    ''                                                            lngValue& = fncGetMelsecData_Word(lngPlcAddr&)
                                                    ''                                                            Call zsubLog("CJCompleteDebug3: " & lngPlcAddr & ", ", lngValue&, True)
                                                    ''                                                        Next lngPlcAddr&
                                                    '
                                                    '                                                    End If ' 20231214 allen add ***>
                                                    '

                                                    ' Processing complete
                                                Case E_SlotProState.Stopped

                                                    If eSlotProState < E_SlotProState.Stopped Then
                                                        eSlotProState = E_SlotProState.Stopped
                                                    End If
                                        
                                                Case E_SlotProState.Aborted

                                                    If eSlotProState < E_SlotProState.Aborted Then
                                                        eSlotProState = E_SlotProState.Aborted
                                                    End If

                                                    'E 20150819 T.HYODO É|Å[ÉgÇÃÉL??ÉAóLñ≥îªífí«â¡
                                        
                                                Case Else
                                                    ' Waiting for processing or processing
                                                    blnPJComp = False
                                                    eSlotProState = E_SlotProState.Processing    'steven 20170920
                                                    
                                            End Select
                                             
                                        Case E_SlotProState.StopReq

                                            If CLng(intPLCStatus%) <> E_SlotProState.Stopped Then
                                                ' Stop processing
                                                blnPJComp = False
                                            End If
                                    
                                        Case E_SlotProState.AbortReq

                                            If CLng(intPLCStatus%) <> E_SlotProState.Aborted Then
                                                ' Abort processing
                                                blnPJComp = False
                                            End If
                                        
                                    End Select

                                    '                                    Select Case CLng(intPCStatus2%)
                                    '                                    ' éÊÇËèoÇµéwé¶Ç»Çµ
                                    '                                    Case E_SlotProState.NoProcess
                                    '                                        blnPJComp = False ' 20230323 allen add
                                    '
                                    '                                    ' äÓî¬éÊÇËèoÇµóv?
                                    '                                    Case E_SlotProState.ProcessReq
                                    '                                        Select Case CLng(intPLCStatus%)
                                    '                                        Case E_SlotProState.Complete, E_SlotProState.Stopped, E_SlotProState.Aborted
                                    '                                            ' ??äÆóπ
                                    ''                                        Call zsubLog(strLog$, "intPCStatus2%:[" & intPCStatus2% & "], intPLCStatus%:[" & intPLCStatus% & "], " & intCJIndex% & "[" & intCJIndex% & "]", True) ' 20230307 allen add
                                    '                                        Case Else
                                    '                                            ' ??ë“ÇøÇ‹ÇΩÇÕ???
                                    '                                            blnPJComp = False
                                    '                                        End Select
                                    '
                                    '                                    Case E_SlotProState.StopReq
                                    '                                        If CLng(intPLCStatus%) <> E_SlotProState.Stopped Then
                                    '                                            ' Stop???
                                    '                                            blnPJComp = False
                                    '                                        End If
                                    '
                                    '                                    Case E_SlotProState.AbortReq
                                    '                                        If CLng(intPLCStatus%) <> E_SlotProState.Aborted Then
                                    '                                            ' Abort???
                                    '                                            blnPJComp = False
                                    '                                        End If
                                    '
                                    '                                    Case E_SlotProState.PauseReq
                                    '                                        blnPJComp = False
                                    '
                                    '                                    End Select
                                End If
                            End If
                        End If

                        ' <***
                    Next Lp4%
                    
                    ' Ãﬂ€æΩºﬁÆÃﬁÇ™äÆóπÇµÇƒÇ¢ÇÈ
                    If blnPJComp Then
                        If m_clsPRJobData(Lp3%).PJState(0) = m_clsPRJobData(Lp3%).PJState(1) Then

                            Select Case m_clsPRJobData(Lp3%).PJState

                                Case E_PJ_State.Processing
                                    ' PJ Processing Å® PJ Process CompelteÇ÷à⁄çsÇ∑ÇÈ
                                    ' 20230320 allen
                                    m_clsPRJobData(Lp3%).PJState = E_PJ_State.ProcessComplete
                            
                                Case E_PJ_State.Stopping
                                    ' PJ Stopping Å® PJ StoppedÇ÷à⁄çsÇ∑ÇÈ
                                    m_clsPRJobData(Lp3%).PJState = E_PJ_State.Stopped
                                
                                Case E_PJ_State.Aborting
                                    ' PJ Aborting Å® PJ AbortedÇ÷à⁄çsÇ∑ÇÈ
                                    m_clsPRJobData(Lp3%).PJState = E_PJ_State.Aborted
                            End Select

                        End If
                    End If
                
                    Exit For
                    ' <***
                End If

            Next Lp3%
        Next Lp2%
    Next Lp1%

End Sub

' CJ StopéÛêM Å® PJ StoppingÇ÷ÇÃà⁄çsÇäƒéãÇ∑ÇÈ
Private Sub Check_CJStopToPJStopping()

    Dim Lp1                 As Integer
    Dim Lp2                 As Integer
    Dim Lp3                 As Integer
    Dim intCJIndex          As Integer
    Dim intCtrlJobCount     As Integer
    Dim intRPJobCount       As Integer
    Dim strPRJobID          As String

    intCtrlJobCount% = GetCtrlJobCreateCount
    If intCtrlJobCount% = 0 Then
        Exit Sub
    End If
    
    For Lp1% = 1 To intCtrlJobCount%
        'steven 20170817 top
        intCJIndex% = CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1))    'steven 20170817
        
        If CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1)) = m_clsCtrlJobData(1).PortNumber Then
            intCJIndex% = 1
        ElseIf CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1)) = m_clsCtrlJobData(2).PortNumber Then
            intCJIndex% = 2
        Else
'            Debug.Print "CJStopToPJStopping-" & m_clsCtrlJobIndexList.Strings(Lp1% - 1)
        End If
        'steven 20170817 down
        ' CJ StopÇéÛêMÇµÇΩ
        If m_clsCtrlJobData(intCJIndex%).CJCmpState = E_CJCompleteState.Recv_CJStop Then
            ' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩëSÃﬂ€æΩºﬁÆÃﬁÇStopÇ÷à⁄çsÇ∑ÇÈ
            intRPJobCount = m_clsCtrlJobData(intCJIndex%).PRJobCount
            For Lp2% = 1 To intRPJobCount
                strPRJobID$ = m_clsCtrlJobData(intCJIndex%).PRJobID(Lp2%)
                For Lp3% = 1 To DEF_PRJOB_MAX%
                    If strPRJobID$ = m_clsPRJobData(Lp3%).PRJobID$ Then
                        Call Set_RPJobStop(Lp3%)
                        Exit For
                    End If
                Next Lp3%
            Next Lp2%
        End If
    Next Lp1%
    
End Sub

' CJ AbortéÛêM Å® PJ AbortingÇ÷ÇÃà⁄çsÇäƒéãÇ∑ÇÈ
Private Sub Check_CJAbortToPJAborting()

    Dim Lp1                 As Integer
    Dim Lp2                 As Integer
    Dim Lp3                 As Integer
    Dim intCJIndex          As Integer
    Dim intCtrlJobCount     As Integer
    Dim intRPJobCount       As Integer
    Dim strPRJobID          As String

    intCtrlJobCount% = GetCtrlJobCreateCount
    If intCtrlJobCount% = 0 Then
        Exit Sub
    End If
    
    For Lp1% = 1 To intCtrlJobCount%
        'steven 20170817 top
        'CJ index   ' CJ≤›√ﬁØ∏
        intCJIndex% = CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1))    'steven 20170817
        
        If CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1)) = m_clsCtrlJobData(1).PortNumber Then
            intCJIndex% = 1
        ElseIf CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1)) = m_clsCtrlJobData(2).PortNumber Then
            intCJIndex% = 2
        Else
'            Debug.Print "CJAbortToPJAborting-" & m_clsCtrlJobIndexList.Strings(Lp1% - 1)
        End If
        'steven 20170817 down
        
        ' CJ AbortÇéÛêMÇµÇΩ
        ' Rep. 2015/11/13 by Y.Tanabe ***>
        'If m_clsCtrlJobData(Lp1%).CJCmpState = E_CJCompleteState.Recv_CJAbort Then
        If m_clsCtrlJobData(intCJIndex%).CJCmpState = E_CJCompleteState.Recv_CJAbort Then
        ' <***
            ' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩëSÃﬂ€æΩºﬁÆÃﬁÇAbortÇ÷à⁄çsÇ∑ÇÈ
            intRPJobCount = m_clsCtrlJobData(intCJIndex%).PRJobCount
            For Lp2% = 1 To intRPJobCount
                strPRJobID$ = m_clsCtrlJobData(intCJIndex%).PRJobID(Lp2%)
                For Lp3% = 1 To DEF_PRJOB_MAX%
                    If strPRJobID$ = m_clsPRJobData(Lp3%).PRJobID$ Then
                        Call Set_RPJobAbort(Lp3%)
                        Exit For
                    End If
                Next Lp3%
            Next Lp2%
        End If
    Next Lp1%
    
End Sub

'PJ NoState °˜ Monitor PJ initialization (when control job generation is zero)      ''' ' PJ NoState Å® PJèâä˙âªÇäƒéãÇ∑ÇÈ(∫›ƒ€∞ŸºﬁÆÃﬁê∂ê¨æﬁ€ÇÃèÍçá)
Private Sub Check_PJNoStateToInit()

    Dim Lp1     As Integer
    Dim Lp2             As Integer
    Dim Lp3             As Integer
    Dim intCtrlJobCount As Integer
    Dim intCJIndex      As Integer
    Dim intPRJobCount   As Integer
    Dim blnCJLink       As Boolean

    intCtrlJobCount = GetCtrlJobCreateCount
    
    For Lp1% = 1 To DEF_PRJOB_MAX%

        If m_clsPRJobData(Lp1%).PJState(0) = E_PJ_State.NoState Then
            If m_clsPRJobData(Lp1%).PJState(1) = E_PJ_State.NoState Then
                'Determine if linked to control job    '''  ' ∫›ƒ€∞ŸºﬁÆÃ?…ÿ›∏Ç≥ÇÍÇƒÇ¢ÇÈÇ©Ç«Ç§Ç©îªíËÇ∑ÇÈ
                blnCJLink = False

                If intCtrlJobCount% > 0 Then

                    For Lp2% = 0 To intCtrlJobCount% - 1
                        'steven 20170817 top
                        intCJIndex% = CInt(m_clsCtrlJobIndexList.Strings(Lp2%))    'steven 20170817

                        If CInt(m_clsCtrlJobIndexList.Strings(Lp2%)) = m_clsCtrlJobData(1).PortNumber Then
                            intCJIndex% = 1
                        ElseIf CInt(m_clsCtrlJobIndexList.Strings(Lp2%)) = m_clsCtrlJobData(2).PortNumber Then
                            intCJIndex% = 2
                        Else
'                            Debug.Print "PJNoStateToInit-" & m_clsCtrlJobIndexList.Strings(Lp2%)
                        End If

                        'steven 20170817 down
                        intPRJobCount% = m_clsCtrlJobData(intCJIndex%).PRJobCount

                        For Lp3% = 1 To intPRJobCount%

                            If m_clsPRJobData(Lp1%).PRJobID$ = m_clsCtrlJobData(intCJIndex%).PRJobID(Lp3%) Then
                                blnCJLink = True
                                Exit For
                            End If

                        Next Lp3%
                        
                        If blnCJLink Then
                            Exit For
                        End If

                    Next Lp2%

                End If
                
                ' ∫›ƒ€∞ŸºﬁÆÃ?…ÿ›∏ÇµÇƒÇ¢Ç»Ç¢Ãﬂ€æΩºﬁÆÃﬁÇ?ä˙âªÇ∑ÇÈ
                If Not blnCJLink Then
                    If m_clsPRJobData(Lp1%).PRJobID$ <> "" Then
                        Call m_clsPRJobData(Lp1%).Init_ObjectData
                    End If
                End If
                                        
            End If
        End If

    Next Lp1%
    
End Sub

' CJ AbortéÛêM Å® CJ Queued Å® CJ NoStateÇ÷ÇÃà⁄çsÇäƒéãÇ∑ÇÈ
' CJ StopéÛêM  Å® CJ Queued Å® CJ NoStateÇ÷ÇÃà⁄çsÇäƒéãÇ∑ÇÈ
Private Sub Check_CJQueuedToCJNoState()

    Dim Lp1                 As Integer
    Dim Lp2                 As Integer
    Dim Lp3                 As Integer
    Dim intCJIndex          As Integer
    Dim intCtrlJobCount     As Integer
    Dim intRPJobCount       As Integer
    Dim strPRJobID          As String
    Dim blnPJNoState        As Boolean

    intCtrlJobCount% = GetCtrlJobCreateCount
    If intCtrlJobCount% = 0 Then
        Exit Sub
    End If
    
    For Lp1% = 1 To intCtrlJobCount%
        'steven 20170817 top
        intCJIndex% = CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1))    'steven 20170817
        If CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1)) = m_clsCtrlJobData(1).PortNumber Then
            intCJIndex% = 1
        ElseIf CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1)) = m_clsCtrlJobData(2).PortNumber Then
            intCJIndex% = 2
        End If
        'steven 20170817 down
        ' Rep. 2015/12/03 by Y.Tanabe ***>
        'If m_clsCtrlJobData(Lp1%).CJState = E_CJ_State.Queued Then
        '    Select Case m_clsCtrlJobData(Lp1%).CJCmpState
        If m_clsCtrlJobData(intCJIndex%).CJState(0) = E_CJ_State.Queued Then
            If m_clsCtrlJobData(intCJIndex%).CJState(1) = E_CJ_State.Queued Then
                Select Case m_clsCtrlJobData(intCJIndex%).CJCmpState
        ' <***
                ' CJ Abort Ç‹ÇΩÇÕCJ StopÇéÛêMÇµÇΩ
                Case E_CJCompleteState.Recv_CJAbort, E_CJCompleteState.Recv_CJStop
                    ' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩëSÃﬂ€æΩºﬁÆÃﬁÇNoStateÇ÷à⁄çsÇµÇΩÇ©Ç«Ç§Ç©îªíËÇ∑ÇÈ
                    blnPJNoState = True
                    intRPJobCount = m_clsCtrlJobData(intCJIndex%).PRJobCount
                    For Lp2% = 1 To intRPJobCount
                        strPRJobID$ = m_clsCtrlJobData(intCJIndex%).PRJobID(Lp2%)
                        For Lp3% = 1 To DEF_PRJOB_MAX%
                            If strPRJobID$ = m_clsPRJobData(Lp3%).PRJobID$ Then
                                If m_clsPRJobData(Lp3%).PJState <> E_PJ_State.NoState Then
                                    blnPJNoState = False
                                    Exit For
                                End If
                            End If
                        Next Lp3%
                        If Not blnPJNoState Then
                            Exit For
                        End If
                    Next Lp2%
                    
                    ' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩëSÃﬂ€æΩºﬁÆÃﬁÇNoStateÇ÷à⁄çsÇµÇΩ
                    If blnPJNoState Then
                        ' CJ Queued Å® CJ NoStateÇ÷à⁄çsÇ∑ÇÈ
                        ' Rep. 2015/11/13 by Y.Tanabe ***>
                        'm_clsCtrlJobData(Lp1%).CJState = E_CJ_State.NoState
                        m_clsCtrlJobData(intCJIndex%).CJState = E_CJ_State.NoState
                        ' <***
                        ' Ins. 2015/12/03 by Y.Tanabe ***>
                        m_clsCtrlJobData(intCJIndex%).PRJobCount = 0
                        ' <***
                    End If
                End Select
            End If
        ' Ins. 2015/12/03 by Y.Tanabe ***>
        End If
        ' <***
        
    Next Lp1%
    
End Sub

' CJ Queued Å® CJ Selected ÇÃà⁄çsÇäƒéãÇ∑ÇÈ
Private Sub Check_CJQueuedToSelected()

    Dim Lp1                     As Integer
    Dim intCJIndex              As Integer
    Dim intCtrlJobCount         As Integer
    Dim intMax                  As Integer

    ' Rep. 2016/01/07 by Y.Tanabe ===>
    'If GetCtrlJobCreateCount = 0 Then
    '    Exit Sub
    'End If
    '
    '' InfineonédólÇ≈ÇÕÅA∫›ƒ€∞ŸºﬁÆÃﬁÇÕÇPÇ¬ÇµÇ©ãNìÆÇµÇ»Ç¢ÇÃÇ≈ÅAêÊì™ÇÃÇ›äƒéãÇ∑ÇÈ
    '' êÊì™ÇÃ∫›ƒ€∞ŸºﬁÆÃﬁÇ™ãNìÆíÜÇÃèÍçáÇÕÅAéüÇÃ∫›ƒ€∞ŸºﬁÆÃﬁÇãNìÆÇµÇ»Ç¢
    'intCJIndex% = m_clsCtrlJobIndexList.Strings(0)
    'If m_clsCtrlJobData(intCJIndex%).CJState >= E_CJ_State.Selected Then
    '    Exit Sub
    'End If
    '
    'If m_clsCtrlJobData(intCJIndex%).CJState(0) = E_CJ_State.Queued Then
    '    If m_clsCtrlJobData(intCJIndex%).CJState(1) = E_CJ_State.Queued Then
    '        ' SelectedèÛë‘Ç÷à⁄çsÇ∑ÇÈ
    '        m_clsCtrlJobData(intCJIndex%).CJState = E_CJ_State.Selected
    '    End If
    'End If
    
    intCtrlJobCount% = GetCtrlJobCreateCount
    If intCtrlJobCount% = 0 Then
        Exit Sub
    End If
    ' èàóùíÜÇÃëSÇƒÇÃ∫›ƒ€∞ŸºﬁÆÃﬁÇäƒéãÇ∑ÇÈ
    intMax% = intCtrlJobCount% - 1
    For Lp1% = 0 To intMax%
        'steven 20170817 top
        'CJ index   ' CJ≤›√ﬁØ∏
        intCJIndex% = CInt(m_clsCtrlJobIndexList.Strings(Lp1%))    'steven 20170817
        
        If CInt(m_clsCtrlJobIndexList.Strings(Lp1%)) = m_clsCtrlJobData(1).PortNumber Then
            intCJIndex% = 1
        ElseIf CInt(m_clsCtrlJobIndexList.Strings(Lp1%)) = m_clsCtrlJobData(2).PortNumber Then
            intCJIndex% = 2
        Else
'            Debug.Print "CJQueuedToSeleccted-" & m_clsCtrlJobIndexList.Strings(Lp1%)
        End If
        'steven 20170817 down
        
        If m_clsCtrlJobData(intCJIndex%).CJState(0) = E_CJ_State.Queued Then
            If m_clsCtrlJobData(intCJIndex%).CJState(1) = E_CJ_State.Queued Then
                ' SelectedèÛë‘Ç÷à⁄çsÇ∑ÇÈ
                m_clsCtrlJobData(intCJIndex%).CJState = E_CJ_State.Selected
            End If
        End If
        
                '-------------------------------------------------------------------------------------------------------------------------------------------------
        ' 20260211 Chester add         '--->

        Select Case intCJIndex%
        
            Case 1
                If m_clsCtrlJobData(2).PRJobCount > 0 Then
                    If m_clsCtrlJobData(2).CJState(0) < E_CJ_State.Queued Then
                        m_clsCtrlJobData(2).CJState(1) = E_CJ_State.Queued

                    End If
                    If m_clsCtrlJobData(2).CJState(0) < E_CJ_State.Selected And m_clsCtrlJobData(2).CJState(0) = m_clsCtrlJobData(2).CJState(1) Then
                        m_clsCtrlJobData(2).CJState(1) = E_CJ_State.Selected
                            
                    End If
                    If m_clsCtrlJobData(2).CJState(0) < E_CJ_State.WaitingForStart And m_clsCtrlJobData(2).CJState(0) = m_clsCtrlJobData(2).CJState(1) Then
                        m_clsCtrlJobData(2).CJState(1) = E_CJ_State.WaitingForStart
                    End If
                End If
 
'                If m_clsCtrlJobData(2).PRJobCount <> 0 Then
'                    If m_clsCtrlJobData(1).CJState(0) > E_CJ_State.Selected And m_clsCtrlJobData(2).CJState(0) < E_CJ_State.Queued Then
'                        m_clsCtrlJobData(2).CJState(1) = E_CJ_State.Queued
'                    End If
'
'                    If m_clsCtrlJobData(1).CJState(0) > E_CJ_State.Selected And m_clsCtrlJobData(2).CJState(0) < E_CJ_State.Selected Then
'                        m_clsCtrlJobData(2).CJState(1) = E_CJ_State.Selected
'                    End If
'
'                    If m_clsCtrlJobData(1).CJState(0) > E_CJ_State.Selected And m_clsCtrlJobData(2).CJState(0) = E_CJ_State.Selected Then
'                        m_clsCtrlJobData(2).CJState(1) = E_CJ_State.WaitingForStart
'                    End If
'                End If
        
            Case 2

'                If m_clsCtrlJobData(2).PRJobCount <> 0 Then
'                    If m_clsCtrlJobData(2).CJState(0) > E_CJ_State.Selected And m_clsCtrlJobData(1).CJState(0) < E_CJ_State.Queued Then
'                        m_clsCtrlJobData(1).CJState(1) = E_CJ_State.Queued
'                    End If
'
'                    If m_clsCtrlJobData(2).CJState(0) > E_CJ_State.Selected And m_clsCtrlJobData(1).CJState(0) < E_CJ_State.Selected Then
'                        m_clsCtrlJobData(1).CJState(1) = E_CJ_State.Selected
'                    End If
'
'                    If m_clsCtrlJobData(2).CJState(0) > E_CJ_State.Selected And m_clsCtrlJobData(1).CJState(0) = E_CJ_State.Selected Then
'                        m_clsCtrlJobData(1).CJState(1) = E_CJ_State.WaitingForStart
'                    End If
'                End If
                If m_clsCtrlJobData(1).PRJobCount > 0 Then
                    If m_clsCtrlJobData(1).CJState(0) < E_CJ_State.Queued Then
                        m_clsCtrlJobData(1).CJState(1) = E_CJ_State.Queued

                    End If
                    If m_clsCtrlJobData(1).CJState(0) < E_CJ_State.Selected And m_clsCtrlJobData(1).CJState(0) = m_clsCtrlJobData(1).CJState(1) Then
                        m_clsCtrlJobData(1).CJState(1) = E_CJ_State.Selected
                            
                    End If
                    If m_clsCtrlJobData(1).CJState(0) < E_CJ_State.WaitingForStart And m_clsCtrlJobData(1).CJState(0) = m_clsCtrlJobData(1).CJState(1) Then
                        m_clsCtrlJobData(1).CJState(1) = E_CJ_State.WaitingForStart
                    End If
                End If
 
        End Select
 
        '***>
        
        '-------------------------------------------------------------------------------------------------------------------------------------------------
        
        
        If m_clsCtrlJobData(intCJIndex%).CJState < E_CJ_State.Complete Then
            Exit For
        End If
        
    Next Lp1%
    ' <===
    
End Sub

' CJ îCà”èÛë‘ Å® CJ Complete ÇÃà⁄çsÇäƒéãÇ∑ÇÈ
Private Sub Check_CJAnyStateToComplete()

    Dim Lp1                     As Integer
    Dim Lp2                     As Integer
    Dim Lp3                     As Integer
    Dim intCJIndex              As Integer
    Dim intRPJobCount           As Integer
    Dim intCtrlJobCount         As Integer
    Dim intMax                  As Integer
    Dim blnAllPJComp            As Boolean

    ' Rep. 2016/01/07 by Y.Tanabe ===>
    'If GetCtrlJobCreateCount = 0 Then
    '    Exit Sub
    'End If
    '
    'intCJIndex% = m_clsCtrlJobIndexList.Strings(0)
    '
    '' Rep. 2015/10/20 by Y.Tanabe ***>
    ''If m_clsCtrlJobData(intCJIndex%).CJState > E_CJ_State.NoState Then
    'If m_clsCtrlJobData(intCJIndex%).CJState <> E_CJ_State.Complete Then
    '' <***
    
    ' èàóùíÜÇÃëSÇƒÇÃ∫›ƒ€∞ŸºﬁÆÃﬁÇäƒéãÇ∑ÇÈ
    intCtrlJobCount% = GetCtrlJobCreateCount
    If intCtrlJobCount% = 0 Then
        Exit Sub
    End If
    
    intMax% = intCtrlJobCount% - 1
    For Lp3% = 0 To intMax%
        'steven 20170817 top
        intCJIndex% = CInt(m_clsCtrlJobIndexList.Strings(Lp3%))
        
        If CInt(m_clsCtrlJobIndexList.Strings(Lp3%)) = m_clsCtrlJobData(1).PortNumber Then
            intCJIndex% = 1
        ElseIf CInt(m_clsCtrlJobIndexList.Strings(Lp3%)) = m_clsCtrlJobData(2).PortNumber Then
            intCJIndex% = 2
        Else
'            Debug.Print "CJAnyStateToComplete-" & m_clsCtrlJobIndexList.Strings(Lp3%)
        End If
        'steven 20170817 down
        If m_clsCtrlJobData(intCJIndex%).CJState <> E_CJ_State.Complete Then
    ' <===
        
            ' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩëSÃﬂ€æΩºﬁÆÃﬁÇ™äÆóπÇµÇƒÇ¢ÇÈÇ©îªíËÇ∑ÇÈ
            blnAllPJComp = True
            intRPJobCount% = m_clsCtrlJobData(intCJIndex%).PRJobCount
            For Lp1% = 1 To intRPJobCount%
                For Lp2% = 1 To DEF_PRJOB_MAX%
                    If m_clsCtrlJobData(intCJIndex%).PRJobID(Lp1%) = m_clsPRJobData(Lp2%).PRJobID$ Then
                        If m_clsPRJobData(Lp2%).PJState > E_PJ_State.NoState Then
                            ' Rep. 2015/10/20 by Y.Tanabe ***>
                            '' ñ¢äÆóπ
                            'blnAllPJComp = False
                            'Exit For
                            
                            Select Case m_clsPRJobData(Lp2%).PJState
                            Case E_PJ_State.ProcessComplete
                                ' äÆóπ
                            Case E_PJ_State.Aborted
                                ' Aborted
                            Case E_PJ_State.Stopped
                                ' Stopped
                            Case E_PJ_State.NoState
                                ' NoState
                            Case Else
                                ' ñ¢äÆóπ
                                blnAllPJComp = False
                            End Select
                            ' <***
                        End If
                        
                    End If
                Next Lp2%
                
                If Not blnAllPJComp Then
                    Exit For
                End If
            Next Lp1%
            
            ' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩëSÃﬂ€æΩºﬁÆÃﬁÇ™äÆóπÇµÇΩ
            If blnAllPJComp Then
            
                Select Case m_clsCtrlJobData(intCJIndex%).CJState
                ' CJ Selected        Å® CJ Complete
                ' CJ WaitingForStart Å® CJ Complete
                Case E_CJ_State.Selected, _
                     E_CJ_State.WaitingForStart
                     m_clsCtrlJobData(intCJIndex%).CJState = E_CJ_State.Complete
                     
                     ' CJ StopÅACJ AbortéûÇ…ÇÕä˘Ç…
                     ' E_CJCompleteState.Recv_CJStop Ç‹ÇΩÇÕ
                     ' E_CJCompleteState.Recv_CJAbort Ç™ê›íËÇ≥ÇÍÇƒÇ¢ÇÈÇÃÇ≈ÅAÇ±Ç±Ç≈ÇÕê›íËÇµÇ»Ç¢
                     
                ' CJ Executing Å® CJ Complete
                Case E_CJ_State.Executing
                    m_clsCtrlJobData(intCJIndex%).CJState = E_CJ_State.Complete
                    If m_clsCtrlJobData(intCJIndex%).CJCmpState = E_CJCompleteState.NoState Then
                        m_clsCtrlJobData(intCJIndex%).CJCmpState = E_CJCompleteState.PJCompleted
                    End If
                    
                ' Ins. 2015/11/12 by Y.Tanabe ***>
                Case E_CJ_State.Paused
                    m_clsCtrlJobData(intCJIndex%).CJState = E_CJ_State.Complete
                ' <***
                End Select
                
                ' Del. 2015/10/20 by Y.Tanabe ***>
                '' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩÃﬂ€æΩºﬁÆÃﬁÇÃ√ﬁ∞¿Çèâä˙âªÇ∑ÇÈ
                'intRPJobCount% = m_clsCtrlJobData(intCJIndex%).PRJobCount
                'For Lp1% = 1 To intRPJobCount%
                '    For Lp2% = 1 To DEF_PRJOB_MAX%
                '        If m_clsCtrlJobData(intCJIndex%).PRJobID(Lp1%) = m_clsPRJobData(Lp2%).PRJobID$ Then
                '            ' Ãﬂ€æΩºﬁÆÃﬁ√ﬁ∞¿Çèâä˙âªÇ∑ÇÈ
                '            Call m_clsPRJobData(Lp2%).Init_ObjectData
                '        End If
                '    Next Lp2%
                'Next Lp1%
                '
                '' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩÃﬂ€æΩºﬁÆÃﬁÇÃêîÇÉ[ÉçÇ…ê›íËÇ∑ÇÈ
                'm_clsCtrlJobData(intCJIndex%).PRJobCount = 0
                ' <***
            End If
        End If
    ' Ins. 2016/01/07 by Y.Tanabe ***>
    Next Lp3%
    ' <===
    
End Sub

' Ins. 2015/10/20 by Y.Tanabe ***>
' CJÇ…LinkÇµÇΩPJÇ™ëSÇƒNoStateÇ÷à⁄çsÇµÇΩÇ©Ç«Ç§Ç©îªíËÇ∑ÇÈ
Private Sub Check_CJLinkAllPJNoState()

    Dim Lp1                 As Integer
    Dim Lp2                 As Integer
    Dim Lp3                 As Integer
    Dim intCJIndex          As Integer
    Dim intRPJobCount       As Integer
    Dim intCtrlJobCount     As Integer
    Dim intMax              As Integer
    Dim blnAllPJNoState     As Boolean
    
    intCtrlJobCount% = GetCtrlJobCreateCount
    If intCtrlJobCount% = 0 Then
        Exit Sub
    End If
    
    ' èàóùíÜÇÃëSÇƒÇÃ∫›ƒ€∞ŸºﬁÆÃﬁÇäƒéãÇ∑ÇÈ
    intMax% = intCtrlJobCount% - 1
    For Lp3% = 0 To intMax%
        'steven 20170817 top
        intCJIndex% = CInt(m_clsCtrlJobIndexList.Strings(Lp3%))    'steven 20170817
        
        If CInt(m_clsCtrlJobIndexList.Strings(Lp3%)) = m_clsCtrlJobData(1).PortNumber Then
            intCJIndex% = 1
        ElseIf CInt(m_clsCtrlJobIndexList.Strings(Lp3%)) = m_clsCtrlJobData(2).PortNumber Then
            intCJIndex% = 2
        Else
'            Debug.Print "CJLinkAllPJNoState-" & m_clsCtrlJobIndexList.Strings(Lp3%)
        End If
        'steven 20170817 down
        If m_clsCtrlJobData(intCJIndex%).CJState = E_CJ_State.Complete Then
            
            ' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩëSÃﬂ€æΩºﬁÆÃﬁÇ™NoStateÇ…à⁄çsÇµÇƒÇ¢ÇÈÇ©îªíËÇ∑ÇÈ
            blnAllPJNoState = True
            intRPJobCount% = m_clsCtrlJobData(intCJIndex%).PRJobCount
            For Lp1% = 1 To intRPJobCount%
                For Lp2% = 1 To DEF_PRJOB_MAX%
                    If m_clsCtrlJobData(intCJIndex%).PRJobID(Lp1%) = m_clsPRJobData(Lp2%).PRJobID$ Then
                        If m_clsPRJobData(Lp2%).PJState > E_PJ_State.NoState Then
                            ' NoStateÇ÷à⁄çsÇµÇƒÇ»Ç¢
                            blnAllPJNoState = False
                            Exit For
                        End If
                    End If
                Next Lp2%
                
                If Not blnAllPJNoState Then
                    Exit For
                End If
            Next Lp1%
            
            ' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩëSÃﬂ€æΩºﬁÆÃﬁÇ™NoStateÇ…à⁄çsÇµÇΩ
            If blnAllPJNoState Then
                ' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩÃﬂ€æΩºﬁÆÃﬁÇÃ√ﬁ∞¿Çèâä˙âªÇ∑ÇÈ
                intRPJobCount% = m_clsCtrlJobData(intCJIndex%).PRJobCount
                For Lp1% = 1 To intRPJobCount%
                    For Lp2% = 1 To DEF_PRJOB_MAX%
                        If m_clsCtrlJobData(intCJIndex%).PRJobID(Lp1%) = m_clsPRJobData(Lp2%).PRJobID$ Then
                            ' Ãﬂ€æΩºﬁÆÃﬁ√ﬁ∞¿Çèâä˙âªÇ∑ÇÈ
                            Call m_clsPRJobData(Lp2%).Init_ObjectData
                        End If
                    Next Lp2%
                Next Lp1%
                
                ' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇΩÃﬂ€æΩºﬁÆÃﬁÇÃêîÇÉ[ÉçÇ…ê›íËÇ∑ÇÈ
                m_clsCtrlJobData(intCJIndex%).PRJobCount = 0
            End If
        End If
    Next Lp3%
    
End Sub
' <***

' CJ NoState Å® CJèâä˙âªÇäƒéãÇ∑ÇÈ
Private Sub Check_CJNoStateToInit()

    Dim intCJIndex          As Integer
    Dim Lp1                 As Integer
    Dim intCJCount          As Integer
    Dim intDelCount         As Integer
    Dim intDelIndex         As Integer
    Dim intDelListIndex     As Integer
    Dim pDelCJNumList       As StringListClass

    intCJCount% = GetCtrlJobCreateCount
    If intCJCount% = 0 Then
        Exit Sub
    End If
    
    Set pDelCJNumList = New StringListClass
    
    ' çÌèúë“ÇøÇÃ∫›ƒ€∞ŸºﬁÆÃﬁÇåüçıÇ∑ÇÈ
    For Lp1% = 1 To intCJCount%
        'steven 20170817 top
        intCJIndex% = CInt(m_clsCtrlJobIndexList.Strings(Lp1% - 1))    'steven 20170817
        
        If m_clsCtrlJobIndexList.Strings(Lp1% - 1) = m_clsCtrlJobData(1).PortNumber Then
            intCJIndex% = 1
        ElseIf m_clsCtrlJobIndexList.Strings(Lp1% - 1) = m_clsCtrlJobData(2).PortNumber Then
            intCJIndex% = 2
        Else
'            Debug.Print "CJNoStateToInit-" & m_clsCtrlJobIndexList.Strings(Lp1% - 1)
        End If
        'steven 20170817 down
        If m_clsCtrlJobData(intCJIndex%).CJState(0) = E_CJ_State.NoState Then
            If m_clsCtrlJobData(intCJIndex%).CJState(1) = E_CJ_State.NoState Then
                If m_clsCtrlJobData(intCJIndex%).CtrlJobID$ <> "" Then
                    If m_clsCtrlJobData(intCJIndex%).PRJobCount = 0 Then
                        Call pDelCJNumList.Add(CStr(intCJIndex%))
                    End If
                End If
            End If
        End If
    Next Lp1%
    
    ' ∫›ƒ€∞ŸºﬁÆÃﬁÇçÌèúÇ∑ÇÈ
    intDelCount% = CInt(pDelCJNumList.Count)
    If intDelCount% > 0 Then
        For Lp1% = intDelCount% To 1 Step -1
            intDelIndex% = CInt(pDelCJNumList.Strings(Lp1% - 1))
            Call m_clsCtrlJobData(intDelIndex%).Init_ObjectData
            intDelListIndex% = m_clsCtrlJobIndexList.SearchStrings(CStr(intDelIndex%))
            Call m_clsCtrlJobIndexList.Delete(intDelListIndex%)
        Next Lp1%
    End If
    
    Set pDelCJNumList = Nothing
    
End Sub

' ÉIÉuÉWÉFÉNÉgèÛë‘ÇÃïœâªÇäƒéãÇ∑ÇÈ
Public Sub Check_JobStatus()
    ' Del. 2015/12/01 by Y.Tanabe ***>
    'Dim Lp1                 As Integer
    'Dim lngRet              As Long
    'Dim blnRet              As Boolean
    ' <***
    
    ' PJ Processing Å® PJ Process Compelte
    ' PJ Stopping   Å® PJ Stopped
    ' PJ Aborting   Å® PJ Aborted ÇÃà⁄çsÇäƒéãÇ∑ÇÈ

        Call Check_ProcessComplete

    
    ' CJAbortéÛêM Å® PJ AbortingÇ÷ÇÃà⁄çsÇäƒéãÇ∑ÇÈ
    Call Check_CJAbortToPJAborting
        
    ' CJStopéÛêM Å® PJ StoppingÇ÷ÇÃà⁄çsÇäƒéãÇ∑ÇÈ
    Call Check_CJStopToPJStopping
    
    ' Del. 2015/11/12 by Y.Tanabe ***>
    '' äÓî¬Skip ÇäƒéãÇ∑ÇÈ
    'Call Check_SubstrateSkip
    ' <***
    
    ' Ins. 2015/11/12 by Y.Tanabe ***>
    ' PJ Pausing Å® PJ PausedÇÃà⁄çsÇäƒéãÇ∑ÇÈ
    Call Check_PJPausingToPaused
    ' <***
    
    ' PJ SettingUp Å® PJ Processing ÇÃà⁄çsÇäƒéãÇ∑ÇÈ
    Call Check_PJSettingUpToProcessing
    
    ' CJ Executing Å® PJ Settingup
    ' PJ Queued    Å® PJ SettingUp ÇÃà⁄çsÇäƒéãÇ∑ÇÈ
    Call Check_PJQueuedToSettingUp
    
    ' PJ NoState Å® PJèâä˙âªÇäƒéãÇ∑ÇÈ(∫›ƒ€∞ŸºﬁÆÃﬁê∂ê¨æﬁ€ÇÃèÍçá)
    Call Check_PJNoStateToInit
    
    ' CJ AbortéÛêM Å® CJ Queued Å® CJ NoStateÇ÷ÇÃà⁄çsÇäƒéãÇ∑ÇÈ
    ' CJ StopéÛêM  Å® CJ Queued Å® CJ NoStateÇ÷ÇÃà⁄çsÇäƒéãÇ∑ÇÈ
    Call Check_CJQueuedToCJNoState
    
    ' ÉvÉçÉZÉXÉWÉáÉuïœâªèÛë‘ÇäƒéãÇ∑ÇÈ
    ' Rep. 2015/12/01 by Y.Tanabe ***>
    'For Lp1% = 1 To DEF_PRJOB_MAX%
    '    blnRet = m_clsPRJobData(Lp1%).Check_PRJobState()
    '    If blnRet Then
    '        lngRet& = m_SavePRJobData(Lp1%, m_clsPRJobData(Lp1%))
    '    End If
    'Next Lp1%
    Call Check_PRJobState_EventReport
    ' <***
    
    ' Ins. 2015/10/20 by Y.Tanabe ***>
    ' CJÇ…LinkÇµÇΩPJÇ™ëSÇƒNoStateÇ÷à⁄çsÇµÇΩÇ©Ç«Ç§Ç©îªíËÇ∑ÇÈ
    Call Check_CJLinkAllPJNoState
    ' <***
    
    ' CJîCà”ÇÃèÛë‘ Å® CJ CpmpelteÇäƒéãÇ∑ÇÈ
    Call Check_CJAnyStateToComplete
    
    ' CJ Queued Å® CJ Selected ÇÃà⁄çsÇäƒéãÇ∑ÇÈ
    Call Check_CJQueuedToSelected
    
    ' CJ NoState Å® CJèâä˙âªÇäƒéãÇ∑ÇÈ
    Call Check_CJNoStateToInit

    ' ÉRÉìÉgÉçÅ[ÉãÉWÉáÉuèÛë‘ïœâªÇäƒéãÇ∑ÇÈ
    ' Rep. 2015/12/01 by Y.Tanabe ***>
    'For Lp1% = 1 To DEF_CTRLJOB_MAX%
    '    blnRet = m_clsCtrlJobData(Lp1%).Check_CtrlJobState()
    '    If blnRet Then
    '        lngRet& = m_SaveCtrlJobData(Lp1%, m_clsCtrlJobData(Lp1%))
    '    End If
    'Next Lp1%
    Call Check_CtrlJobState_EventReport
    ' <***
    
    '  ÉRÉìÉgÉçÅ[ÉãÉWÉáÉuê∂ê¨â¬î\Ç»êîÇéÊìæÇ∑ÇÈ
    Call Check_QueueAvailableSpace

End Sub

' Ins. 2015/12/01 by Y.Tanabe ***>
' ÉvÉçÉZÉXÉWÉáÉuïœâªèÛë‘ÇäƒéãÇ∑ÇÈ
Public Sub Check_PRJobState_EventReport()
    
    Dim Lp1         As Integer
    Dim blnRet      As Boolean
    Dim lngRet      As Long
        
    For Lp1% = 1 To DEF_PRJOB_MAX%
        blnRet = m_clsPRJobData(Lp1%).Check_PRJobState()
        If blnRet Then
            lngRet& = m_SavePRJobData(Lp1%, m_clsPRJobData(Lp1%))
        End If
    Next Lp1%
    
End Sub

' ÉRÉìÉgÉçÅ[ÉãÉWÉáÉuèÛë‘ïœâªÇäƒéãÇ∑ÇÈ
Public Sub Check_CtrlJobState_EventReport()

    Dim Lp1         As Integer
    Dim blnRet      As Boolean
    Dim lngRet      As Long
    
    For Lp1% = 1 To DEF_CTRLJOB_MAX%
        blnRet = m_clsCtrlJobData(Lp1%).Check_CtrlJobState()
        If blnRet Then
            lngRet& = m_SaveCtrlJobData(Lp1%, m_clsCtrlJobData(Lp1%))
        End If
    Next Lp1%
    
End Sub
' <***

' ÉvÉçÉZÉXÉWÉáÉuÇ™ê∂ê¨â¬î\Ç»ÉCÉìÉfÉbÉNÉXÇéÊìæÇ∑ÇÈ
Private Property Get PJCreateNewIndex() As Integer

    Dim Lp1             As Integer
    Dim intPJIndex      As Integer

    For Lp1% = 1 To DEF_PRJOB_MAX%
        If m_clsPRJobData(Lp1%).PJState = E_PJ_State.NoState Then
            If m_clsPRJobData(Lp1%).PRJobID$ = "" Then
                intPJIndex% = Lp1%
                Exit For
            End If
        End If
    Next Lp1%
    
    PJCreateNewIndex = intPJIndex%
        
End Property

' Rep. 2015/12/01 by Y.Tanabe ***>
'' ÉvÉçÉZÉXÉWÉáÉuÇê∂ê¨Ç∑ÇÈ(ÉçÅ[ÉJÉãéû)
'Public Sub Create_PRJob_Local(ByVal intPortNum As Integer, _
'                              ByVal intBatchNum As Integer, _
'                              ByVal strLPCarrierID As String, _
'                              ByVal pPRJOBID As StringListClass, _
'                              ByVal pPPID As StringListClass)
'
'    Dim Lp1                 As Integer
'    Dim intIndex            As Integer
'    Dim strWaferID()        As String
'    Dim strGlassID()        As String
'    Dim strPPID()           As String
'
'    ' WaferID, GlassID, ÉåÉVÉsIDÇ∆ÇéÊìæÇ∑ÇÈ
'    Call GetInfoIDList(intPortNum%, intBatchNum%, strWaferID(), strPPID())
'
'    For Lp1% = 1 To DEF_HOST_WORK_MAX%
'        ' ãÛÇ´ÉGÉäÉAÇ…PJÉfÅ[É^Çäiî[Ç∑ÇÈ
'        intIndex% = PJCreateNewIndex()
'        If intIndex% > 0 Then
'            If strPPID(Lp1%) <> "" Then
'                m_clsPRJobData(intIndex%).PRJobID$ = pPRJOBID.Strings(Lp1% - 1)
'                m_clsPRJobData(intIndex%).PortNumber% = intPortNum%
'                m_clsPRJobData(intIndex%).LPCarrierID$ = strLPCarrierID$
'                m_clsPRJobData(intIndex%).PPID$ = strPPID(Lp1%)
'                m_clsPRJobData(intIndex%).SubstrateCount% = 1           ' ÉçÅ[ÉJÉãéûÇÕ1PJÇ≈1Ω€Øƒå≈íËÇ∆Ç∑ÇÈ
'                m_clsPRJobData(intIndex%).SlotID(1) = Lp1%
'                m_clsPRJobData(intIndex%).PJState = E_PJ_State.Queued
'            End If
'        End If
'
'    Next Lp1%
'
'End Sub

' ÉvÉçÉZÉXÉWÉáÉuÇê∂ê¨Ç∑ÇÈ(ÉçÅ[ÉJÉãéû)
Public Sub Create_PRJob_Local(ByVal intPortNum As Integer, _
                              ByVal intBatchNum As Integer, _
                              ByVal strLPCarrierID As String, _
                              ByVal pPRJOBID As StringListClass, _
                              ByVal pPPID As StringListClass, _
                              ByVal intInsSlot1 As Integer, _
                              ByVal intInsSlot2 As Integer)
                                     
    Dim Lp1                 As Integer
    Dim intIndex            As Integer
    Dim strWaferID()        As String
    Dim strGlassID()        As String
    Dim strPPID()           As String
    
    ' WaferID, GlassID, ÉåÉVÉsIDÇ∆ÇéÊìæÇ∑ÇÈ
    Call GetInfoIDList(intPortNum%, intBatchNum%, strWaferID(), strPPID())
    
    If 1 <= intInsSlot1% And intInsSlot1% <= DEF_HOST_WORK_MAX% Then
        ' ãÛÇ´ÉGÉäÉAÇ…PJÉfÅ[É^Çäiî[Ç∑ÇÈ
        intIndex% = PJCreateNewIndex()
        If intIndex% > 0 Then
            m_clsPRJobData(intIndex%).PRJobID$ = pPRJOBID.Strings(intInsSlot1% - 1)
            m_clsPRJobData(intIndex%).PortNumber% = intPortNum%
            m_clsPRJobData(intIndex%).LPCarrierID$ = strLPCarrierID$
            m_clsPRJobData(intIndex%).PPID$ = strPPID(intInsSlot1%)
            m_clsPRJobData(intIndex%).SubstrateCount% = 1           ' ÉçÅ[ÉJÉãéûÇÕ1PJÇ≈1Ω€Øƒå≈íËÇ∆Ç∑ÇÈ
            m_clsPRJobData(intIndex%).SlotID(1) = intInsSlot1%
            m_clsPRJobData(intIndex%).PJState = E_PJ_State.Queued
        End If
    End If
    If 1 <= intInsSlot2% And intInsSlot2% <= DEF_HOST_WORK_MAX% Then
        ' ãÛÇ´ÉGÉäÉAÇ…PJÉfÅ[É^Çäiî[Ç∑ÇÈ
        intIndex% = PJCreateNewIndex()
        If intIndex% > 0 Then
            m_clsPRJobData(intIndex%).PRJobID$ = pPRJOBID.Strings(intInsSlot2% - 1)
            m_clsPRJobData(intIndex%).PortNumber% = intPortNum%
            m_clsPRJobData(intIndex%).LPCarrierID$ = strLPCarrierID$
            m_clsPRJobData(intIndex%).PPID$ = strPPID(intInsSlot2%)
            m_clsPRJobData(intIndex%).SubstrateCount% = 1           ' ÉçÅ[ÉJÉãéûÇÕ1PJÇ≈1Ω€Øƒå≈íËÇ∆Ç∑ÇÈ
            m_clsPRJobData(intIndex%).SlotID(1) = intInsSlot2%
            m_clsPRJobData(intIndex%).PJState = E_PJ_State.Queued
        End If
    End If
    
    For Lp1% = 1 To DEF_HOST_WORK_MAX%
        If Lp1% <> intInsSlot1% And Lp1% <> intInsSlot2% Then
            ' ãÛÇ´ÉGÉäÉAÇ…PJÉfÅ[É^Çäiî[Ç∑ÇÈ
            intIndex% = PJCreateNewIndex()
            If intIndex% > 0 Then
                If strPPID(Lp1%) <> "" Then
                    m_clsPRJobData(intIndex%).PRJobID$ = pPRJOBID.Strings(Lp1% - 1)
                    m_clsPRJobData(intIndex%).PortNumber% = intPortNum%
                    m_clsPRJobData(intIndex%).LPCarrierID$ = strLPCarrierID$
                    m_clsPRJobData(intIndex%).PPID$ = strPPID(Lp1%)
                    m_clsPRJobData(intIndex%).SubstrateCount% = 1           ' ÉçÅ[ÉJÉãéûÇÕ1PJÇ≈1Ω€Øƒå≈íËÇ∆Ç∑ÇÈ
                    m_clsPRJobData(intIndex%).SlotID(1) = Lp1%
                    m_clsPRJobData(intIndex%).PJState = E_PJ_State.Queued
                End If
            End If
        End If
    Next Lp1%
        
End Sub
' <***

'' ÉvÉçÉZÉXÉWÉáÉuÇê∂ê¨Ç∑ÇÈ (ÉäÉÇÅ[Égéû)
'Public Sub Create_PRJob_Remote(ByVal intPRJobCount As Integer, _
'                               ByVal intPortNum As Integer, _
'                               ByVal pLPCarrierID As StringListClass, _
'                               ByVal pPRJOBID As StringListClass, _
'                               ByVal pSubstCountList As StringListClass, _
'                               ByVal pSlotIDList As StringListClass, _
'                               ByRef pSlotID() As StringListClass, _
'                               ByVal pPPIDList As StringListClass)
    ' allen 20210811
    Public Sub Create_PRJob_Remote(ByVal intPRJobCount As Integer, _
                               ByVal intPortNum As Integer, _
                               ByVal pLPCarrierID As StringListClass, _
                               ByVal pPRJOBID As StringListClass, _
                               ByVal pSubstCountList As StringListClass, _
                               ByVal pSlotIDList As StringListClass, _
                               ByRef pSlotID() As StringListClass, _
                               ByVal pPPIDList As StringListClass, _
                               ByVal pTPPID As StringListClass, _
                               ByVal pTPPIDVALUE As StringListClass)
    
    Dim Lp1                 As Integer
    Dim Lp2                 As Integer
    Dim intIndex            As Integer
    Dim intSubstCount       As Integer
    Dim strSlotID()         As String

    For Lp1% = 0 To intPRJobCount% - 1
        ' ãÛÇ´ÉGÉäÉAÇ…PJÉfÅ[É^Çäiî[Ç∑ÇÈ
        intIndex% = PJCreateNewIndex()
        If intIndex% > 0 Then
            m_clsPRJobData(intIndex%).PRJobID$ = pPRJOBID.Strings(Lp1%)
            m_clsPRJobData(intIndex%).PortNumber% = intPortNum%
            m_clsPRJobData(intIndex%).LPCarrierID$ = pLPCarrierID.Strings(Lp1%)
            m_clsPRJobData(intIndex%).PPID$ = pPPIDList.Strings(Lp1%)
'20210811
            TPJ_PPID(intIndex%).TP_PPRJID = pPRJOBID.Strings(Lp1%)
            TPJ_PPID(intIndex%).TPJ_Item = pTPPID.Strings(Lp1%)
            TPJ_PPID(intIndex%).TPJ_Value = pTPPIDVALUE.Strings(Lp1%)

            If TPJ_PPID(intIndex%).TPJ_Item <> "" Then
                TPJ_PPID(intIndex%).TPJ_Use = True

            Else
                TPJ_PPID(intIndex%).TPJ_Use = False
            End If
            ' ***>
            intSubstCount% = CInt(pSubstCountList.Strings(Lp1%))
            m_clsPRJobData(intIndex%).SubstrateCount% = intSubstCount%
            For Lp2% = 1 To intSubstCount%
                m_clsPRJobData(intIndex%).SlotID(Lp2%) = CInt(pSlotID(Lp1%).Strings(Lp2% - 1))
            Next Lp2%
            m_clsPRJobData(intIndex%).PJState = E_PJ_State.Queued
        End If

    Next Lp1%

End Sub

' ÉRÉìÉgÉçÅ[ÉãÉWÉáÉuê∂ê¨â¬î\Ç»êîÇéÊìæÇ∑ÇÈ
Public Sub Check_QueueAvailableSpace()

    Dim Lp1             As Integer
    Dim intJobCount     As Integer
    Dim intJobSpace     As Integer
    Dim strCtrlJobs()   As String
    
    intJobCount% = 0
    For Lp1% = 1 To 2 'DEF_CTRLJOB_MAX%    'steven 20171002
        ' Rep. 2015/12/03 by Y.Tanabe ***>
        If E_CJ_State.Queued <= m_clsCtrlJobData(Lp1%).CJState And m_clsCtrlJobData(Lp1%).CJState <= E_CJ_State.Paused Then 'steven 20171002 ¥_≠Ï
'        If E_CJ_State.NoState < m_clsCtrlJobData(Lp1%).CJState Then 'steven 20171002 del
        ' <***
            intJobCount% = intJobCount% + 1
            ReDim Preserve strCtrlJobs(1 To intJobCount%) As String
            strCtrlJobs(intJobCount%) = m_clsCtrlJobData(Lp1%).CtrlJobID$
        End If
    Next Lp1%
    
    intJobSpace% = DEF_CTRLJOB_MAX% - intJobCount%
    If intJobSpace% <> m_intQueueAvailableSpace Then
        m_intQueueAvailableSpace = intJobSpace%
        g_clsStatusCtrl.SetSVID_QueueAvailableSpace = intJobSpace%
    End If
        
    If intJobCount% <> m_intControlJobs% Then
        m_intControlJobs% = intJobCount%
        Call g_clsStatusCtrl.SetSVID_QueuedCJobs(intJobCount%, strCtrlJobs())
        Call zsubLog("JobCount=" & intJobCount)    'steven 20171002
    End If
    '---------------------billy 0615-----------------------
     QueueAvailableSpace2 = 2 - intJobCount
    '---------------------billy 0615-----------------------
End Sub

' ÉvÉçÉZÉXÉWÉáÉuê∂ê¨â¬î\èÛë‘Ç©Ç«Ç§Ç©îªíËÇ∑ÇÈ
Public Function Check_CreatePRJob(ByVal intLDNum As Integer) As Boolean
    Dim blnRet      As Boolean
    
    blnRet = False
    
    If Not IsExists_PortNum(intLDNum%) Then
        Check_CreatePRJob = False
        Exit Function
    End If

    ' IDèÓïÒÅ@HostämîFçœÇ›
    If IsCarrierIDReadComp(intLDNum%) Then
        ' Slot Map ì«éÊäÆóπ
        If IsSlotMapVerificationOK(intLDNum%) Then
            blnRet = True
        End If
    End If
    
    Check_CreatePRJob = blnRet
        
End Function

' ÉvÉçÉZÉXÉWÉáÉuÇ™ê∂ê¨â¬î\Ç»ÉXÉyÅ[ÉXÇéÊìæÇ∑ÇÈ
Public Function GetPRJobSpace() As Integer
    
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim Lp3             As Integer
    Dim intPortMax      As Integer
    Dim intPortNum      As Integer
    Dim intJobSpace     As Integer
    Dim intSubstCount   As Integer
    Dim blnRet          As Boolean
    
    intJobSpace% = 0
    intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
    
    For Lp1% = 1 To intPortMax%
        If g_typSystemParam.typLoadPort(Lp1%).intPortKind% = CInt(E_PortKind.LoadPort) Then
            intPortNum% = g_typSystemParam.typLoadPort(Lp1%).intPortNum%
            
            ' LPÇ…∑¨ÿ±Ç™Ç†ÇËÅAÃﬂ€æΩºﬁÆÃﬁê∂ê¨â¬î\Ç»Ω√∞¿ΩÇ≈Ç†ÇÈÇ©îªíËÇ∑ÇÈ
            blnRet = Check_CreatePRJob(intPortNum%)
            If blnRet Then
                For Lp2% = 1 To DEF_HOST_WORK_MAX%
                    ' ê≥èÌÇ…åüèoÇ≈Ç´ÇΩΩ€ØƒÇæÇØéÊÇËèoÇµâ¬î\Ç∆Ç∑ÇÈ
                    If Get_CarrierSlotMap(intPortNum%, Lp2%) = E_SlotMap.CorrectlyOccupied Then
                        intJobSpace% = intJobSpace% + 1
                    End If
                Next Lp2%
                
                ' ä˘Ç…Ãﬂ€æΩºﬁÆÃﬁê∂ê¨çœÇ›ÇÃΩ€Øƒï™Çå∏éZÇ∑ÇÈ
                For Lp2% = 1 To DEF_PRJOB_MAX%
                    If intPortNum% = m_clsPRJobData(Lp2%).PortNumber Then
                        If E_PJ_State.Queued <= m_clsPRJobData(Lp2%).PJState And m_clsPRJobData(Lp2%).PJState <= E_PJ_State.WaitingForStart Then
                            intSubstCount% = m_clsPRJobData(Lp2%).SubstrateCount
                            For Lp3% = 1 To intSubstCount%
                                intJobSpace% = intJobSpace% - 1
                            Next Lp3%
                        End If
                    End If
                Next Lp2%
            End If
        End If
    Next Lp1%

    GetPRJobSpace = intJobSpace%

End Function

' éwíËÇµÇΩΩ€ØƒÇ™QueuedèÛë‘Ç©Ç«Ç§Ç©îªíËÇ∑ÇÈ
Public Function IsPJQueued(ByVal intPortNum As Integer, ByVal intSlotNum As Integer) As Boolean
    
    Dim blnRet          As Boolean
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim intSubstCount   As Integer
    
    blnRet = False
    For Lp1% = 1 To DEF_PRJOB_MAX%
        If intPortNum% = m_clsPRJobData(Lp1%).PortNumber Then
            If m_clsPRJobData(Lp1%).PJState = E_PJ_State.Queued Then
                
                intSubstCount% = m_clsPRJobData(Lp1%).SubstrateCount
                For Lp2% = 1 To intSubstCount
                    If intSlotNum% = m_clsPRJobData(Lp1%).SlotID(Lp2%) Then
                        ' éwíËÇµÇΩÉXÉçÉbÉgÇÕÉvÉçÉZÉXÉWÉáÉuÇ…ÉäÉìÉNÇ≥ÇÍÇƒÇ¢ÇÈ
                        blnRet = True
                        Exit For
                    End If
                Next Lp2%
                
                If blnRet Then
                    Exit For
                End If
            End If
        End If
    Next Lp1%
    
    IsPJQueued = blnRet

End Function

' PJ QueuedèÛë‘Ç≈∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏ÇµÇƒÇ¢Ç»Ç¢Ãﬂ€æΩºﬁÆÃﬁÇ†ÇÈÇ©Ç«Ç§Ç©îªíËÇ∑ÇÈ
Public Function IsPossible_CreateNewPRJob(ByVal intPortNum As Integer) As Boolean
    
    Dim blnRet          As Boolean
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim Lp3             As Integer
    Dim intCJCount      As Integer
    Dim intCJIndex      As Integer
    Dim intPRJobCount   As Integer
    
    intCJCount% = GetCtrlJobCreateCount()
    
    For Lp1% = 1 To DEF_PRJOB_MAX%
        blnRet = False

        If intPortNum% = m_clsPRJobData(Lp1%).PortNumber Then
            If m_clsPRJobData(Lp1%).PJState = E_PJ_State.Queued Then
                blnRet = True   ' ∫›ƒ€∞ŸºﬁÆÃ?…ÿ›∏Ç≥ÇÍÇƒÇ¢Ç»Ç¢Ãﬂ€æΩºﬁÆÃﬁ?ÇË

                For Lp2% = 1 To intCJCount%
                    'steven 20170817 top
                    intCJIndex% = m_clsCtrlJobIndexList.Strings(Lp2% - 1)

                    If CInt(m_clsCtrlJobIndexList.Strings(Lp2% - 1)) = m_clsCtrlJobData(1).PortNumber Then
                        intCJIndex% = 1
                    ElseIf CInt(m_clsCtrlJobIndexList.Strings(Lp2% - 1)) = m_clsCtrlJobData(2).PortNumber Then
                        intCJIndex% = 2
                    Else
'                        Debug.Print "CreateNewPRJob-" & m_clsCtrlJobIndexList.Strings(Lp2% - 1)
                    End If

                    'steven 20170817 down
                    intPRJobCount% = m_clsCtrlJobData(intCJIndex%).PRJobCount

                    For Lp3% = 1 To intPRJobCount%

                        If m_clsPRJobData(Lp1%).PRJobID$ = m_clsCtrlJobData(intCJIndex%).PRJobID(Lp3%) Then
                            ' ä˘Ç…∫›ƒ€∞ŸºﬁÆÃ?…ÿ›∏Ç≥ÇÍÇƒÇ¢ÇÈÃﬂ€æΩºﬁÆÃﬁÇ™å©Ç¬Ç©Ç¡ÇΩ
                            blnRet = False   ' PRJobê∂ê¨ïsâ¬
                            Exit For
                        End If

                    Next Lp3%
                    
                    If Not blnRet Then
                        Exit For
                    End If

                Next Lp2%
                
                ' ∫›ƒ€∞ŸºﬁÆÃ?…ÿ›∏Ç≥ÇÍÇƒÇ¢Ç»Ç¢Ãﬂ€æΩºﬁÆÃﬁÇ™?Ç¡ÇΩ
                If blnRet Then
                    Exit For
                End If
            End If
        End If

    Next Lp1%
    
    IsPossible_CreateNewPRJob = blnRet

End Function

' ÉRÉìÉçÉgÅ[ÉãÉWÉáÉuÇ™ê∂ê¨â¬î\Ç©Ç«Ç§Ç©îªíËÇ∑ÇÈ
Public Function IsPossible_CreateNewObject(ByVal intPortNum As Integer) As Boolean

    Dim blnRet              As Boolean
    Dim blnResult           As Boolean
    Dim blnUsed             As Boolean
    Dim Lp1                 As Integer
    Dim intBatchNum         As Integer
        
    If GetCtrlJobCreateCount >= DEF_CTRLJOB_MAX Then
        IsPossible_CreateNewObject = False
        Exit Function
    End If
    
    blnResult = True
    blnRet = IsSlotMapVerificationOK(intPortNum%)
    intBatchNum% = GetCarrierBatchNumber(intPortNum%)
    
    If blnRet Then
        For Lp1% = 1 To DEF_CTRLJOB_MAX%
            If m_clsCtrlJobData(Lp1%).CJState > E_CJ_State.NoState Then
                If intPortNum% = m_clsCtrlJobData(Lp1%).PortNumber% Then
                    If intBatchNum% = m_clsCtrlJobData(Lp1%).BatchNumber% Then
                        ' égópíÜÇÃÉWÉáÉuÇ™Ç†ÇÈ
                        blnResult = False
                        Exit For
                    End If
                End If
            End If
        Next Lp1%
    Else
        blnResult = False
    End If
    
    IsPossible_CreateNewObject = blnResult

End Function

' Control Job IDÇ™égópíÜÇ≈Ç†ÇÈÇ©Ç«Ç§Ç©îªíËÇ∑ÇÈ
Public Function IsUsed_CtrlJobID(ByVal strCtrlJobID As String) As Boolean
    
    Dim blnRet              As Boolean
    Dim Lp1                 As Integer
    
    blnRet = False
    For Lp1% = 1 To DEF_CTRLJOB_MAX%
        If m_clsCtrlJobData(Lp1%).CJState > E_CJ_State.NoState Then
            If Trim$(strCtrlJobID) = Trim$(m_clsCtrlJobData(Lp1%).CtrlJobID$) Then
                ' égópíÜ
                blnRet = True
            End If
        End If
    Next Lp1%
    
    IsUsed_CtrlJobID = blnRet
    
End Function

' éwíËÇµÇΩÉvÉçÉZÉXÉWÉáÉuIDÇ™égópíÜÇ≈Ç†ÇÈÇ©Ç«Ç§Ç©îªíËÇ∑ÇÈ
Public Function IsUsed_PRJobID(ByVal strPRJobID As String) As Boolean

    Dim blnRet              As Boolean
    Dim Lp1                 As Integer
    
    blnRet = False
    For Lp1% = 1 To DEF_PRJOB_MAX%
        If strPRJobID$ = m_clsPRJobData(Lp1%).PRJobID$ Then
            ' ä˘Ç…égópíÜ
            blnRet = True
            Exit For
        End If
    Next Lp1%
        
    IsUsed_PRJobID = blnRet
    
End Function

' ÉRÉìÉgÉçÅ[ÉãÉWÉáÉuê∂ê¨êîÇéÊìæÇ∑ÇÈ
Public Property Get GetCtrlJobCreateCount() As Integer

    GetCtrlJobCreateCount = m_clsCtrlJobIndexList.Count
    
End Property

' ÉRÉìÉgÉçÅ[ÉãÉWÉáÉuÇ™ê∂ê¨â¬î\Ç»ÉCÉìÉfÉbÉNÉXÇéÊìæÇ∑ÇÈ
Private Property Get CJCreateNewIndex() As Integer

    Dim Lp1             As Integer
    Dim intCJIndex      As Integer

    intCJIndex% = 0
    For Lp1% = 1 To DEF_CTRLJOB_MAX%
        If m_clsCtrlJobData(Lp1%).CJState = E_CJ_State.NoState Then
            intCJIndex% = Lp1%
            Exit For
        End If
    Next Lp1%
    
    CJCreateNewIndex% = intCJIndex%
    
End Property

' êVÇµÇ¢ÉIÉuÉWÉFÉNÉgÇê∂ê¨Ç∑ÇÈ(ÉçÅ[ÉJÉãéû)
' Rep. 2015/11/05 by Y.Tanabe ***>
'Public Sub Create_CtrlJob_Local(ByVal intGrpNum As Integer, _
'                                ByVal intPortNum As Integer, _
'                                ByVal intBatchNum As Integer, _
'                                ByVal strCtrlJobID As String, _
'                                ByVal intPRJobCount As Integer, _
'                                ByVal pPRJOBID As StringListClass, _
'                                ByVal strLPCarrierID As String, _
'                                ByVal strUPCarrierID As String, _
'                                ByVal strGUPCarrierID As String)
Public Sub Create_CtrlJob_Local(ByVal intGrpNum As Integer, _
                                ByVal intPortNum As Integer, _
                                ByVal intBatchNum As Integer, _
                                ByVal strCtrlJobID As String, _
                                ByVal intPRJobCount As Integer, _
                                ByVal pPRJOBID As StringListClass, _
                                ByVal strLPCarrierID As String, _
                                ByVal strUPCarrierID As String, _
                                ByVal strGUPCarrierID As String, _
                                ByVal intInsSlot1 As Integer, _
                                ByVal intInsSlot2 As Integer)
' <***
                                
    Dim Lp1             As Integer
    Dim intCJIndex      As Integer
    Dim intCount        As Integer
    Dim intCJCnt        As Integer
    
'    intCJIndex% = CJCreateNewIndex()      ''' martin 20170703 del
    
    intCJIndex% = intPortNum             ''' martin 20170703
    
    
    
    If intCJIndex% > 0 Then
        ' ÉIÉuÉWÉFÉNÉgÉfÅ[É^ÇÉZÉbÉgÇ∑ÇÈ
        With m_clsCtrlJobData(intCJIndex%)
            .CtrlJobID$ = strCtrlJobID$
            .GroupNumber% = intGrpNum%
            .PortNumber% = intPortNum%
            .BatchNumber% = intBatchNum%
            .LPCarrierID$ = strLPCarrierID$
            .UPCarrierID$ = strUPCarrierID$
            .GUPCarrierID$ = strGUPCarrierID$
            .StartMethod = True                 ' ÉçÅ[ÉJÉãéûÇÕTrue=AutoStartå≈íË
            .PRJobCount = intPRJobCount%
            intCount% = 0
            ' Rep. 2015/12/01 by Y.Tanabe ***>
            'For Lp1% = 1 To DEF_HOST_WORK_MAX%
            '    If pPRJOBID.Strings(Lp1% - 1) <> "" Then
            '        intCount% = intCount% + 1
            '        .PRJobID(intCount%) = pPRJOBID.Strings(Lp1% - 1)
            '    End If
            'Next Lp1%
            If 1 <= intInsSlot1% And intInsSlot1% <= DEF_HOST_WORK_MAX% Then
                If pPRJOBID.Strings(intInsSlot1% - 1) <> "" Then
                    intCount% = intCount% + 1
                    .PRJobID(intCount%) = pPRJOBID.Strings(intInsSlot1% - 1)
                End If
            End If
            If 1 <= intInsSlot2% And intInsSlot2% <= DEF_HOST_WORK_MAX% Then
                If pPRJOBID.Strings(intInsSlot2% - 1) <> "" Then
                    intCount% = intCount% + 1
                    .PRJobID(intCount%) = pPRJOBID.Strings(intInsSlot2% - 1)
                End If
            End If
            For Lp1% = 1 To DEF_HOST_WORK_MAX%
                If Lp1% <> intInsSlot1% And Lp1% <> intInsSlot2% Then
                    If pPRJOBID.Strings(Lp1% - 1) <> "" Then
                        intCount% = intCount% + 1
                        .PRJobID(intCount%) = pPRJOBID.Strings(Lp1% - 1)
                    End If
                End If
            Next Lp1%
            ' <***
            .CJState = E_CJ_State.Queued
            ' Ins. 2015/11/05 by Y.Tanabe ***>
            .Inspect1SlotNo% = intInsSlot1%
            .Inspect2SlotNo% = intInsSlot2%
            ' <***
            .CreateTime = CDec(fncGetTime(501))
        End With
        
        ' ∫›ƒ€∞ŸºﬁÆÃﬁÇÃ≤›√ﬁØ∏ΩÇÿΩƒÇ…í«â¡Ç∑Ç
        Call m_clsCtrlJobIndexList.Add(CStr(intCJIndex%))

    End If

End Sub

' êVÇµÇ¢ÉIÉuÉWÉFÉNÉgÇê∂ê¨Ç∑ÇÈ (ÉäÉÇÅ[Égéû)
Public Sub Create_CtrlJob_Remote(ByVal intGrpNum As Integer, _
                                 ByVal intPortNum As Integer, _
                                 ByVal intBatchNum As Integer, _
                                 ByVal strCtrlJobID As String, _
                                 ByVal intPRJobCount As Integer, _
                                 ByRef pPRJOBID As StringListClass, _
                                 ByVal strLPCarrierID As String, _
                                 ByVal strUPCarrierID As String, _
                                 ByVal strGUPCarrierID As String, _
                        Optional ByVal blnStatMethod As Boolean = True)

    Dim Lp1             As Integer
    Dim intCJIndex      As Integer
    Dim intCJCnt        As Integer
    
'    intCJIndex% = CJCreateNewIndex()
    intCJIndex% = intPortNum    'steven 20170811
    If intCJIndex% > 0 Then
        ' ÉIÉuÉWÉFÉNÉgÉfÅ[É^ÇÉZÉbÉgÇ∑ÇÈ
        With m_clsCtrlJobData(intCJIndex%)
            .CtrlJobID$ = strCtrlJobID$
            .GroupNumber% = intGrpNum%
            .PortNumber% = intPortNum%
            .BatchNumber% = intBatchNum%
            .LPCarrierID$ = strLPCarrierID$
            .UPCarrierID$ = strUPCarrierID$
            .GUPCarrierID$ = strGUPCarrierID$
            .StartMethod = blnStatMethod             ' True=Auto Start, False=User Start
            .PRJobCount = intPRJobCount%
            For Lp1% = 1 To intPRJobCount%
                .PRJobID(Lp1%) = pPRJOBID.Strings(Lp1% - 1)
            Next Lp1%
            .CJState = E_CJ_State.Queued
            .CreateTime = CDec(fncGetTime(501))
        End With
        
        ' ∫›ƒ€∞ŸºﬁÆÃﬁÿΩƒÇ…í«â¡Ç∑ÇÈ
        Call m_clsCtrlJobIndexList.Add(CStr(intCJIndex%))
    End If

End Sub

' PJ Setting UpèÛë‘Ç©Ç«Ç§Ç©îªíËÇ∑ÇÈ
Public Function IsPJState_SettingUp() As Boolean

    Dim blnSettingUp    As Boolean
    Dim Lp1             As Integer

    blnSettingUp = False
    For Lp1% = 1 To DEF_PRJOB_MAX%
        If m_clsPRJobData(Lp1%).PJState = E_PJ_State.SettingUp Then
            ' èàóùäJénë“Çø
            blnSettingUp = True
            
        ElseIf m_clsPRJobData(Lp1%).PJState >= E_PJ_State.Processing Then
            blnSettingUp = False
            Exit For
        End If
    Next Lp1%
    
    IsPJState_SettingUp = blnSettingUp
    
End Function

' Executing èÛë‘Ç©Ç«Ç§Ç©îªíËÇ∑ÇÈ
Public Function IsPJState_Executing() As Boolean

    Dim blnExec     As Boolean
    Dim Lp1         As Integer
    
    blnExec = False
    For Lp1% = 1 To DEF_PRJOB_MAX%
        If m_clsPRJobData(Lp1%).PJState >= E_PJ_State.Processing Then
           ' Ãﬂ€æΩºﬁÆÃﬁé¿çsíÜ
           blnExec = True
           Exit For
        End If
    Next Lp1%
    
    IsPJState_Executing = blnExec
    
End Function

' ÉLÉÉÉäÉAÇ™ÉLÉÉÉìÉZÉãâ¬î\Ç©Ç«Ç§Ç©ÇîªíËÇ∑ÇÈ
Public Function IsPossible_CancelCarrier(ByVal intPortNum As Integer) As Boolean
    Dim blnRet          As Boolean
    Dim intBatchNum     As Integer
    Dim Lp1             As Integer
    Dim Lp2             As ItemFolder
    
    ' ÉLÉÉÉäÉAÉLÉÉÉìÉZÉãâ¬
    blnRet = True
      
    ' ÉLÉÉÉäÉAÇ™Ç†ÇÈÇ©Ç«Ç§Ç©îªíËÇ∑ÇÈ
    If Get_PortCarrierOff(intPortNum%) Then
        IsPossible_CancelCarrier = False
        Exit Function
    End If
 
    ' íÖçHíÜÇ©Ç«Ç§Ç©îªíËÇ∑ÇÈ
    If IsPortProcessStart(intPortNum%) Then
        IsPossible_CancelCarrier = False
        Exit Function
    End If
    
    ' ÉLÉÉÉìÉZÉãèàóùÇ©Ç«Ç§Ç©îªíËÇ∑ÇÈ
    If Get_CarrierCancel(intPortNum%) Then
        IsPossible_CancelCarrier = False
        Exit Function
    End If
    
    If Get_CarrierIDStatus(intPortNum%) = E_CarrierIDStatus.NoState Then
    
    ElseIf Get_CarrierIDStatus(intPortNum%) = E_CarrierIDStatus.WaitingForHost Then
        ' ∑¨›æŸâ¬î\
    ElseIf Get_SlotMapState(intPortNum%) = E_SlotMapState.WaitingForHost Then
        ' ∑¨›æŸâ¬î\
    
    ' Ãﬂ€æΩºﬁÆÃﬁê∂ê¨ÇÃëOÇÕ∑¨›æŸâ¬î\
    ElseIf IsSlotMapVerificationOK(intPortNum%) Then
        '  PJ Create éÛêMëOÇ©Ç«Ç§Ç©îªíËÇ∑ÇÈ
        For Lp1% = 1 To DEF_PRJOB_MAX%
            If intPortNum% = m_clsPRJobData(Lp1%).PortNumber Then
                If m_clsPRJobData(Lp1%).PJState >= E_PJ_State.Queued Then
                    ' Ãﬂ€æΩºﬁÆÃﬁê∂ê¨çœÇ›Ç»ÇÃÇ≈ÅA∑¨›æŸïsâ¬
                    blnRet = False
                    Exit For
                End If
            End If
        Next Lp1%
    End If
    
    IsPossible_CancelCarrier = blnRet
    
End Function

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubLog
' ã@  î\ÅF”ºﬁ≠∞ŸêÍóp€∏ﬁ◊Ø ﬂ∞ä÷êî
' à¯  êîÅFString  : €∏ﬁï∂éöóÒ(”ºﬁ≠∞Ÿñº)
' Å@  Å@ÅFString  : €∏ﬁï∂éöóÒ(è⁄ç◊)
' Å@  Å@ÅFBoolean : ¥◊∞ópÃ◊∏ﬁ
' statusÅFêVãKçÏê¨
' ---------------------------------------------------------------------------
Private Sub zsubLog(ByVal strModName As String, _
                    Optional ByVal strDesc As String = "", _
                    Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' ëŒè€√ﬁ∞¿ñ≥Çµ
    
    If blnErr Then
        strFail$ = ": ProcessFail "
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    Call GS_LogEvt("HostObjectModule." & strLog$, blnErr)
    
End Sub

' ---------------------------------------------------------------------------
' ä÷êîñºÅFRecvHostCmd_ExecData
' ã@  î\ÅF ﬁØ¡î‘çÜÇçXêVÇ∑ÇÈ
' à¯  êîÅFInteger : ÉoÉbÉ`î‘çÜ
' à¯  êîÅFstring  : CJID
' Å@Å@Å@ÅFstring  : PJID
' ñﬂÇËílÅFLong : åãâ  : ê≥èÌéû:0, é∏îséû:n
' ---------------------------------------------------------------------------
Public Function RecvHostCmd_ExecData(ByVal intPortNum As Integer, _
                                     ByVal intBatchNum As Integer, _
                                     ByVal strCJID As String, _
                                     ByVal intPRJobCount As Integer, _
                                     ByRef pPRJOBID As StringListClass) As Long
                                     
    Dim Lp1                     As Integer
    Dim Lp2                     As Integer
    Dim Lp3                     As Integer
    Dim intRcpNo()              As Integer
    Dim intGropuNum             As Integer
    Dim intCount                As Integer
    Dim intSlotNum              As Integer
    Dim intWaferCount           As Integer
    Dim lngRet                  As Long
    Dim lngAns                  As Long
    Dim strLog                  As String
    Dim strPPID                 As String
    Dim strWork                 As String
    Dim clsPRJobID              As StringListClass

    strLog$ = "RecvHostCmd_ExecData"
    lngRet& = -1
    
    Set clsPRJobID = New StringListClass
    ReDim intRcpNo(1 To DEF_HOST_WORK_MAX%) As Integer
        
    If intBatchNum% < 1 Or MDEF_BAT_MAX% < intBatchNum% Then
        ' ÉoÉbÉ`î‘?àŸèÌ
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    For Lp1% = 1 To DEF_HOST_WORK_MAX%
        Call clsPRJobID.Add("")
    Next Lp1%
    
    intWaferCount = 0

    For Lp1% = 1 To DEF_PRJOB_MAX%
        For Lp2% = 0 To intPRJobCount% - 1

            If m_clsPRJobData(Lp1%).PRJobID$ = pPRJOBID.Strings(Lp2%) Then
                strPPID$ = m_clsPRJobData(Lp1%).PPID$
                
                intCount% = m_clsPRJobData(Lp1%).SubstrateCount

                For Lp3% = 1 To intCount%
                    intSlotNum% = CInt(m_clsPRJobData(Lp1%).SlotID(Lp3%))

                    If 0 < intSlotNum% And intSlotNum% <= DEF_HOST_WORK_MAX% Then
                        intWaferCount% = intWaferCount + 1
                        intRcpNo(intSlotNum%) = zfunCheckPPID%(strPPID$)
                        clsPRJobID.Strings(intSlotNum% - 1) = pPRJOBID.Strings(Lp2%)
                    End If

                Next Lp3%

            End If

        Next Lp2%
    Next Lp1%

    '    ' allen 20210811
    Dim Set_TPJ As String

    For Lp1% = 1 To 75 'DEF_PRJOB_MAX%
        
       Do While (TPJ_PPID(Lp1%).TP_PPRJID = pPRJOBID.Strings(0)) 'Then  'm_clsPRJobData(Lp1%).PRJobID Then
            
            If TPJ_PPID(Lp1%).TPJ_Item <> "" Then
                Set_TPJ = TPJ_PPID(Lp1%).TPJ_Value
                
                Exit For
            Else
                Set_TPJ = "9487" '
                Exit For ' Bug
            End If
        Loop
        Next

        '        ' ***>
        intGropuNum% = g_typSystemParam.typLoadPort(intPortNum%).intPortGroup%
        ' allen 20210811 remote #1 set
        lngAns& = SetCasData(intGropuNum%, intBatchNum%, strCJID$, clsPRJobID, intWaferCount%, intRcpNo(), Set_TPJ)

        If lngAns& <> 0 Then
            ' Error Log
            Call zsubLog(strLog$, "SetCasData - Ans:[" & lngAns& & "], CasNo:[" & intPortNum% & "], CJID:[" & strCJID & "]", True)
            lngRet& = -2
            GoTo ExitFunc
        End If
    
        lngRet& = 0

ExitFunc:
        On Error GoTo 0
        Set clsPRJobID = Nothing
        RecvHostCmd_ExecData& = lngRet&
    
    End Function

Public Sub GetObjectViewData(typObjectViewData As HostObjectViewType)

    typObjectViewData = m_typObjectViewData

End Sub

' åªç›é¿çsíÜÇÃÉvÉçÉZÉXÉfÅ[É^ÇéÊìæÇ∑ÇÈ
' Rep. 2015/12/08 by Y.Tanabe **>
'Public Sub GetAllProcJobData()
'
'    Dim Lp1             As Integer
'    Dim Lp2             As Integer
'    Dim Lp3             As Integer
'    Dim intIndex        As Integer
'    Dim intStageMax     As Integer
'    Dim intPortNum      As Integer
'    Dim intBatchNum     As Integer
'    Dim intCount        As Integer
'    Dim intPRJobCount   As Integer
'    Dim ePJState        As E_PJ_State
'    Dim eCJState        As E_CJ_State
'    Dim strPJState      As String
'    Dim strCJState      As String
'    Dim strCarrierID    As String
'
'    If g_clsStatusCtrl Is Nothing Then
'        Exit Sub
'    End If
'
'    intCount% = 0
'    For Lp1% = 1 To DEF_PRJOB_MAX%
'        If m_clsPRJobData(Lp1%).PJState > E_PJ_State.NoState Then
'            intCount% = intCount% + 1
'        ElseIf m_clsPRJobData(Lp1%).PRJobID$ <> "" Then
'            intCount% = intCount% + 1
'        End If
'    Next Lp1%
'
'    If intCount% > 0 Then
'        m_typObjectViewData.intCount = intCount%
'        ReDim m_typObjectViewData.typObJView(1 To intCount%) As HostObjectViewItemType
'
'        intIndex% = 0
'        For Lp1% = 1 To DEF_PRJOB_MAX%
'            If m_clsPRJobData(Lp1%).PJState > E_PJ_State.NoState Or _
'               m_clsPRJobData(Lp1%).PRJobID$ <> "" Then
'                intIndex% = intIndex% + 1
'
'                ePJState = m_clsPRJobData(Lp1%).PJState
'                strPJState$ = g_clsStatusCtrl.GetPJStateName(ePJState)
'                strCJState$ = g_clsStatusCtrl.GetCJStateName(E_CJ_State.NoState)
'                For Lp2% = 1 To DEF_CTRLJOB_MAX
'                    intPRJobCount% = m_clsCtrlJobData(Lp2%).PRJobCount
'                    For Lp3% = 1 To intPRJobCount%
'                        If m_clsCtrlJobData(Lp2%).PRJobID(Lp3%) = m_clsPRJobData(Lp1%).PRJobID$ Then
'                            m_typObjectViewData.typObJView(intIndex%).strCtrlJobID$ = m_clsCtrlJobData(Lp2%).CtrlJobID$
'                            eCJState = m_clsCtrlJobData(Lp2%).CJState
'                            strCJState$ = g_clsStatusCtrl.GetCJStateName(eCJState)
'                            Exit For
'                        End If
'                    Next Lp3%
'                Next Lp2%
'
'                m_typObjectViewData.typObJView(intIndex%).strLPCarrierID$ = m_clsPRJobData(Lp1%).LPCarrierID$
'                m_typObjectViewData.typObJView(intIndex%).strProcJobID$ = m_clsPRJobData(Lp1%).PRJobID
'                m_typObjectViewData.typObJView(intIndex%).strPJState = strPJState$
'                m_typObjectViewData.typObJView(intIndex%).strCJState = strCJState$
'            End If
'        Next Lp1%
'
'    Else
'        If m_typObjectViewData.intCount > 0 Then
'            m_typObjectViewData.intCount = 0
'        End If
'    End If
'
'End Sub

Public Sub GetAllProcJobData()
    
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim Lp3             As Integer
    Dim intIndex        As Integer
    Dim intCount        As Integer
    Dim intPRJobCount   As Integer
    Dim intCJIndex      As Integer
    Dim intCJCount      As Integer
    Dim ePJState        As E_PJ_State
    Dim eCJState        As E_CJ_State
    Dim strPJState      As String
    Dim strCJState      As String
    Dim strCarrierID    As String
    
    If g_clsStatusCtrl Is Nothing Then
        Exit Sub
    End If
    
    If m_clsPJIndexList Is Nothing Then
        Set m_clsPJIndexList = New StringListClass
    End If
    
    Call m_clsPJIndexList.Clear
    intCount% = 0
    intCJCount% = GetCtrlJobCreateCount
    For Lp1% = 0 To intCJCount% - 1
        'steven 20170817 top
        'CJ index   ' CJ≤›√ﬁØ∏
        intCJIndex% = CInt(m_clsCtrlJobIndexList.Strings(Lp1%))     'steven 20170817
        
        If CInt(m_clsCtrlJobIndexList.Strings(Lp1%)) = m_clsCtrlJobData(1).PortNumber Then
            intCJIndex% = 1
        ElseIf CInt(m_clsCtrlJobIndexList.Strings(Lp1%)) = m_clsCtrlJobData(2).PortNumber Then
            intCJIndex% = 2
        Else
'            Debug.Print "GetAllProcJobData-" & m_clsCtrlJobIndexList.Strings(Lp1%)
        End If
        'steven 20170817 down
        intPRJobCount% = m_clsCtrlJobData(intCJIndex%).PRJobCount
'        Debug.Print m_clsCtrlJobData(intCJIndex).BatchNumber & "-" & intCJIndex
        intPRJobCount% = 1
        If intPRJobCount% > 0 Then
            intCount% = intCount% + intPRJobCount%
            For Lp2% = 1 To intPRJobCount%
                For Lp3% = 1 To DEF_PRJOB_MAX%
                    If m_clsPRJobData(Lp3%).PRJobID$ = m_clsCtrlJobData(intCJIndex%).PRJobID(Lp2%) Then
                        Call m_clsPJIndexList.Add(CStr(Lp3))
                    End If
                Next Lp3%
            Next Lp2%
        End If
    Next Lp1%
    
    For Lp1% = 1 To DEF_PRJOB_MAX%
        If m_clsPRJobData(Lp1%).PJState > E_PJ_State.NoState Or m_clsPRJobData(Lp1%).PRJobID$ <> "" Then
            ' PJIndexListÇ…ë∂ç›ÇµÇ»Ç¢ÉCÉìÉfÉbÉNÉXÇéÊìæÇ∑ÇÈ
            If m_clsPJIndexList.SearchStrings(CStr(Lp1%)) < 0 Then
                Call m_clsPJIndexList.Add(CStr(Lp1%))
            End If
        End If
    Next Lp1%
    
    intCount% = CInt(m_clsPJIndexList.Count)
            
    If intCount% > 0 Then
        m_typObjectViewData.intCount = intCount%
        ReDim m_typObjectViewData.typObJView(1 To intCount%) As HostObjectViewItemType
        
        intIndex% = 0
        For Lp1% = 0 To intCount% - 1
            intIndex% = CInt(m_clsPJIndexList.Strings(Lp1%))
            ePJState = m_clsPRJobData(intIndex%).PJState
            strPJState$ = g_clsStatusCtrl.GetPJStateName(ePJState)
            strCJState$ = g_clsStatusCtrl.GetCJStateName(E_CJ_State.NoState)
            For Lp2% = 1 To DEF_CTRLJOB_MAX
                intPRJobCount% = m_clsCtrlJobData(Lp2%).PRJobCount
                For Lp3% = 1 To intPRJobCount%
                    If m_clsCtrlJobData(Lp2%).PRJobID(Lp3%) = m_clsPRJobData(intIndex%).PRJobID$ Then
                        'm_typObjectViewData.typObJView(LintIndex%).strCtrlJobID$ = m_clsCtrlJobData(Lp2%).CtrlJobID$
                        m_typObjectViewData.typObJView(Lp1% + 1).strCtrlJobID$ = m_clsCtrlJobData(Lp2%).CtrlJobID$
                        eCJState = m_clsCtrlJobData(Lp2%).CJState
                        strCJState$ = g_clsStatusCtrl.GetCJStateName(eCJState)
                        Exit For
                    End If
                Next Lp3%
            Next Lp2%
            
            'm_typObjectViewData.typObJView(intIndex%).strLPCarrierID$ = m_clsPRJobData(intIndex%).LPCarrierID$
            'm_typObjectViewData.typObJView(intIndex%).strProcJobID$ = m_clsPRJobData(intIndex%).PRJobID
            'm_typObjectViewData.typObJView(intIndex%).strPJState = strPJState$
            'm_typObjectViewData.typObJView(intIndex%).strCJState = strCJState$
            m_typObjectViewData.typObJView(Lp1% + 1).strLPCarrierID$ = m_clsPRJobData(intIndex%).LPCarrierID$
            m_typObjectViewData.typObJView(Lp1% + 1).strProcJobID$ = m_clsPRJobData(intIndex%).PRJobID
            m_typObjectViewData.typObJView(Lp1% + 1).strPJState = strPJState$
            m_typObjectViewData.typObJView(Lp1% + 1).strCJState = strCJState$
        Next Lp1%
    
    Else
        If m_typObjectViewData.intCount > 0 Then
            m_typObjectViewData.intCount = 0
        End If
    End If
        
End Sub
' <***

' Control Job Data ÇÃì«Ç›çûÇ›
Private Function m_ReadCtrlJobData(ByVal lngNo As Long, ByRef typObject As CtrlJobData) As Long

    Dim intNum          As Integer
    Dim Lp1             As Integer
    Dim typCJData       As HostCtrlJobData

    Err.Clear: On Error GoTo LErr

    intNum% = 0
    intNum% = FreeFile
    Open m_strCtrlJobFileFullPath$ For Random As #intNum% Len = DEF_OBJEXT_FILE_LEN%
    Get #intNum%, lngNo&, typCJData
    
    With typObject
        .CtrlJobID = typCJData.strCtrlJobID
        .LPCarrierID = typCJData.strLPCarrierID
        .UPCarrierID = typCJData.strUPCarrierID
        .GUPCarrierID = typCJData.strGUPCarrierID
        .StartMethod = typCJData.blnStartMethod
        .GroupNumber = typCJData.intGroupNumber
        .PortNumber = typCJData.intPortNumber
        .PRJobCount = typCJData.intPRJobCount
        For Lp1% = 1 To DEF_HOST_WORK_MAX%
            .PRJobID(Lp1%) = typCJData.strPRJobID(Lp1%)
        Next Lp1%
        .CJState(0) = typCJData.eCJState(0)
        .CJState(1) = typCJData.eCJState(1)
        .CJCmpState = typCJData.eCJCmpState
        .CreateTime = typCJData.varCreateTime
        .BatchNumber% = typCJData.intBatchNum
    End With

LErr:
    If intNum% <> 0 Then Close #intNum%

    m_ReadCtrlJobData = Err.Number&

End Function
'----------------------------------------------------------------------------

' Control Job Data ÇÃï€ë∂
Private Function m_SaveCtrlJobData(ByVal lngNo As Long, ByVal typObject As CtrlJobData) As Long

    Dim intNum          As Integer
    Dim Lp1             As Integer
    Dim typCJData       As HostCtrlJobData

    Err.Clear: On Error GoTo LErr

    With typCJData
        .strCtrlJobID = typObject.CtrlJobID
        .strLPCarrierID = typObject.LPCarrierID
        .strUPCarrierID = typObject.UPCarrierID
        .strGUPCarrierID = typObject.GUPCarrierID
        .blnStartMethod = typObject.StartMethod
        .intGroupNumber = typObject.GroupNumber
        .intPortNumber = typObject.PortNumber
        .intPRJobCount = typObject.PRJobCount
        For Lp1% = 1 To DEF_HOST_WORK_MAX%
            .strPRJobID(Lp1%) = typObject.PRJobID(Lp1%)
        Next Lp1%
        .eCJState(0) = typObject.CJState(0)
        .eCJState(1) = typObject.CJState(1)
        .eCJCmpState = typObject.CJCmpState
        .varCreateTime = typObject.CreateTime
        .intBatchNum = typObject.BatchNumber
    End With

    intNum% = 0
    intNum% = FreeFile
    Open m_strCtrlJobFileFullPath$ For Random As #intNum% Len = DEF_OBJEXT_FILE_LEN%
    Put #intNum%, lngNo&, typCJData

LErr:
    If intNum% <> 0 Then Close #intNum%

    m_SaveCtrlJobData = Err.Number&

End Function
'----------------------------------------------------------------------------

' Process Job Data ÇÃì«Ç›çûÇ›
Private Function m_ReadPRJobData(ByVal lngNo As Long, ByRef typObject As PRJobData) As Long

    Dim intNum          As Integer
    Dim Lp1             As Integer
    Dim typPJData       As HostPRJobData

    Err.Clear: On Error GoTo LErr

    intNum% = 0
    intNum% = FreeFile
    Open m_strPRJobFileFullPath$ For Random As #intNum% Len = DEF_OBJEXT_FILE_LEN%
    Get #intNum%, lngNo&, typPJData

    With typObject
        .PRJobID = typPJData.strPRJobID
        .LPCarrierID = typPJData.strLPCarrierID
        .PortNumber = typPJData.intPortNumber
        .SubstrateCount = typPJData.intSubstCount
        For Lp1% = 1 To DEF_HOST_WORK_MAX%
            .SlotID(Lp1%) = typPJData.intSlotID(Lp1%)
        Next Lp1%
        .PPID = typPJData.strPPID
        .PJState(0) = typPJData.ePJState(0)
        .PJState(1) = typPJData.ePJState(1)
    End With

LErr:
    If intNum% <> 0 Then Close #intNum%

    m_ReadPRJobData = Err.Number&

End Function

'----------------------------------------------------------------------------

' Process Job Data ÇÃï€ë∂
Private Function m_SavePRJobData(ByVal lngNo As Long, ByVal typObject As PRJobData) As Long

    Dim intNum          As Integer
    Dim Lp1             As Integer
    Dim typPJData       As HostPRJobData
    
    Err.Clear: On Error GoTo LErr

    With typPJData
        .strPRJobID = typObject.PRJobID
        .strLPCarrierID = typObject.LPCarrierID
        .intPortNumber = typObject.PortNumber
        .intSubstCount = typObject.SubstrateCount
        For Lp1% = 1 To DEF_HOST_WORK_MAX%
            .intSlotID(Lp1%) = typObject.SlotID(Lp1%)
        Next Lp1%
        .strPPID = typObject.PPID
        .ePJState(0) = typObject.PJState(0)
        .ePJState(1) = typObject.PJState(1)
    End With
    
    intNum% = 0
    intNum% = FreeFile
    Open m_strPRJobFileFullPath$ For Random As #intNum% Len = DEF_OBJEXT_FILE_LEN%
    Put #intNum%, lngNo&, typPJData

LErr:
    If intNum% <> 0 Then Close #intNum%

    m_SavePRJobData = Err.Number&

End Function
'----------------------------------------------------------------------------

' ÉRÉìÉgÉçÅ[ÉãÉWÉáÉuèÛë‘ÇéÊìæÇ∑ÇÈ
Public Function Get_CJStartMethod(ByVal intCJIndex As Integer) As Boolean
    
    Get_CJStartMethod = m_clsCtrlJobData(intCJIndex%).StartMethod
    
End Function

' éwíËÇµÇΩÉRÉìÉgÉçÅ[ÉãÉWÉáÉuIDÇ…ëŒâûÇ∑ÇÈCJStateÇéÊìæÇ∑ÇÈ
Public Function IsCJState_WaitingForStart(ByVal strCJID As String, ByRef intCJIndex As Integer) As Boolean

    Dim blnRet      As Boolean
    Dim Lp1         As Integer
    
    blnRet = False
    For Lp1% = 1 To DEF_CTRLJOB_MAX%
        If strCJID$ = Trim$(m_clsCtrlJobData(Lp1%).CtrlJobID$) Then
            If m_clsCtrlJobData(Lp1%).CJState = E_CJ_State.WaitingForStart Then
                intCJIndex% = Lp1%
                blnRet = True
            End If
            Exit For
        End If
    Next Lp1%
    
    IsCJState_WaitingForStart = blnRet

End Function

' Ins. 2015/11/13 by Y.Tanabe ***>
Public Function IsCJState_Paused(ByVal intCJIndex As Integer) As Boolean
    
    IsCJState_Paused = (m_clsCtrlJobData(intCJIndex).CJState = E_CJ_State.Paused)

End Function
' <***

' ÉRÉìÉgÉçÅ[ÉãÉWÉáÉuèÛë‘Çê›íËÇ∑ÇÈ
Public Sub Set_CtrlJobState(ByVal intCJIndex As Integer, ByVal eState As E_CJ_State)
    
    m_clsCtrlJobData(intCJIndex%).CJState = eState
    
End Sub

' CJ Completeà⁄çsèåèÇê›íËÇ∑ÇÈ
Public Sub Set_CJCompleteCondition(ByVal intCJIndex As Integer, ByVal eState As E_CJCompleteState)
    
    m_clsCtrlJobData(intCJIndex%).CJCmpState = eState
    
End Sub

' éwíËÇµÇΩÉRÉìÉgÉçÅ[ÉãÉWÉáÉuIDÇ…ëŒâûÇ∑ÇÈCJStateÇéÊìæÇ∑ÇÈ
Public Function Get_CJState(ByVal strCJID As String, _
                            ByRef eCJState As E_CJ_State, _
                   Optional ByRef intCJIndex As Integer = 0) As Boolean

    Dim blnRet      As Boolean
    Dim Lp1         As Integer
    
    blnRet = False
    
    For Lp1% = 1 To DEF_CTRLJOB_MAX%
        If strCJID$ = Trim$(m_clsCtrlJobData(Lp1%).CtrlJobID$) Then
            eCJState = m_clsCtrlJobData(Lp1%).CJState
            intCJIndex% = Lp1%
            blnRet = True
            Exit For
        End If
    Next Lp1%
    
    Get_CJState = blnRet

End Function

' åªç›égópíÜÇÃÉRÉìÉgÉçÅ[ÉãÉWÉáÉuIDÇ∆CJStateÇéÊìæÇ∑ÇÈ
Public Function Get_NowCJData(ByRef pCJList As StringListClass, ByRef pCJState As StringListClass) As Long

    Dim Lp1         As Integer
    Dim lngCount    As Long
    Dim lngRet      As Long
    
    lngCount& = 0
    Call pCJList.Clear
    Call pCJState.Clear
    
    lngRet& = -1
    For Lp1% = 1 To DEF_CTRLJOB_MAX
        If Trim$(m_clsCtrlJobData(Lp1%).CtrlJobID$) <> "" Then
            Call pCJState.Add(CStr(m_clsCtrlJobData(Lp1%).CJState))
            lngCount& = lngCount& + 1
        End If
    Next Lp1%
    
    Get_NowCJData = lngCount&

End Function

' ÉRÉìÉgÉçÅ[ÉãÉWÉáÉuÇÃêÊì™Ç…Ç†ÇÈÉCÉìÉfÉbÉNÉXî‘çÜÇéÊìæÇ∑ÇÈ
Public Function GetCtrlJobTopIndex() As Integer

    GetCtrlJobTopIndex = 0
    If m_clsCtrlJobIndexList.Count > 0 Then
        GetCtrlJobTopIndex = CInt(m_clsCtrlJobIndexList.Strings(0))
    End If

End Function

' Ins. 2016/01/06 by Y.Tanabe ***>
Public Function GetCtrlJobIndex_Executing(ByVal intPortNum As Integer, _
                                          ByVal intBatchNum As Integer) As Integer

    Dim intCJCount      As Integer
    Dim intCJIndex      As Integer
    Dim Lp1             As Integer

    GetCtrlJobIndex_Executing = 0
    
    intCJCount% = m_clsCtrlJobIndexList.Count

    If intCJCount% > 0 Then

        For Lp1% = 0 To intCJCount% - 1
            'steven 20170817 top
            intCJIndex% = CInt(m_clsCtrlJobIndexList.Strings(Lp1%))    'steven 20170817

            If CInt(m_clsCtrlJobIndexList.Strings(Lp1%)) = m_clsCtrlJobData(1).PortNumber Then
                intCJIndex% = 1
            ElseIf CInt(m_clsCtrlJobIndexList.Strings(Lp1%)) = m_clsCtrlJobData(2).PortNumber Then
                intCJIndex% = 2
            Else
'                Debug.Print "GetCtrlJobIndex_Executing-" & m_clsCtrlJobIndexList.Strings(Lp1%)
            End If

            'steven 20170817 down
            If intPortNum% = m_clsCtrlJobData(intCJIndex%).PortNumber% Then
                If intBatchNum% = m_clsCtrlJobData(intCJIndex%).BatchNumber% Then
                    If m_clsCtrlJobData(intCJIndex%).CJState = E_CJ_State.Executing Then
                        GetCtrlJobIndex_Executing = intCJIndex%
                        Exit For
                    End If
                End If
            End If

        Next Lp1%

    End If

End Function
' <***

' ÉRÉìÉgÉçÅ[ÉãÉWÉáÉuÇÃÉfÅ[É^ÇéÊìæÇ∑ÇÈ
Public Sub GetCtrlJobData(ByVal intCJIndex As Integer, _
                          ByRef intGrpNum As Integer, _
                          ByRef intBatchNum As Integer)

    intGrpNum% = m_clsCtrlJobData(intCJIndex%).GroupNumber
    intBatchNum% = m_clsCtrlJobData(intCJIndex%).BatchNumber

End Sub

' Ins. 2015/11/05 by Y.Tanabe ***>
Public Sub GetInspectSlotNumber(ByVal intCJIndex As Integer, _
                                ByRef intIns1 As Integer, _
                                ByRef intIns2 As Integer)

    intIns1% = m_clsCtrlJobData(intCJIndex%).Inspect1SlotNo%
    intIns2% = m_clsCtrlJobData(intCJIndex%).Inspect2SlotNo%
    
End Sub
' <***

' êÊì™ÇÃÉRÉìÉgÉçÅ[ÉãÉWÉáÉuÇ™CJ ExecutingèÛë‘Ç©Ç«Ç§Ç©îªíËÇ∑ÇÈ
Public Function IsCJExecuting_TopCtrlJob(ByVal intPortNum As Integer, ByVal intBatchNum As Integer) As Boolean

    Dim blnRet          As Boolean
    Dim Lp1             As Integer
    Dim intCJIndex      As Integer
    Dim strCtrlJobID    As String
    
    blnRet = False
    
    ' ∫›ƒ€∞ŸºﬁÆÃﬁê∂ê¨êîÇéÊìæÇ∑ÇÈ
    If GetCtrlJobCreateCount = 0 Then
        IsCJExecuting_TopCtrlJob = False
        Exit Function
    End If
    
    intCJIndex% = GetCtrlJobTopIndex()
    If intPortNum% = m_clsCtrlJobData(intCJIndex%).PortNumber% Then
        If intBatchNum% = m_clsCtrlJobData(intCJIndex%).BatchNumber% Then
            If m_clsCtrlJobData(intCJIndex%).CJState = E_CJ_State.Executing Then
                blnRet = True
            End If
        End If
    End If
    
    IsCJExecuting_TopCtrlJob = blnRet

End Function



' 20260211 chester edit for continue runÇ©îªíËÇ∑ÇÈ
Public Function IsCJExecuting_CtrlJob(ByVal intPortNum As Integer, ByVal intBatchNum As Integer) As Boolean


    Dim blnRet          As Boolean
    Dim Lp1             As Integer
    Dim intCJIndex      As Integer
    Dim intCJCount      As Integer
    Dim intMax          As Integer
    Dim strCtrlJobID    As String

    blnRet = False

    ' ∫›ƒ€∞ŸºﬁÆÃﬁê∂ê¨êîÇéÊìæÇ∑Ç
    intCJCount% = GetCtrlJobCreateCount
    If intCJCount% = 0 Then
        IsCJExecuting_CtrlJob = False
        Exit Function
    End If

    intMax% = intCJCount% - 1
    For Lp1% = 0 To intMax%
        'steven 20170817 top
        'CJ index   ' CJ≤›√ﬁØ∏
        intCJIndex% = CInt(m_clsCtrlJobIndexList.Strings(Lp1%))    'steven 20170817

        If CInt(m_clsCtrlJobIndexList.Strings(Lp1%)) = m_clsCtrlJobData(1).PortNumber Then
            intCJIndex% = 1
        ElseIf CInt(m_clsCtrlJobIndexList.Strings(Lp1%)) = m_clsCtrlJobData(2).PortNumber Then
            intCJIndex% = 2
        Else
'            Debug.Print "IsCJExecuting_CtrlJob-" & m_clsCtrlJobIndexList.Strings(Lp1%)
        End If
        'steven 20170817 down
        If intPortNum% = m_clsCtrlJobData(intCJIndex%).PortNumber% Then

            If intBatchNum% = m_clsCtrlJobData(intCJIndex%).BatchNumber% Then
            
            
            
            '' ContinueRun•u∑|¶blocal§~∑|¨OTrue°A≠Y¨OHost§U≥f•iØ‡§£∑|ContinueRun?•˝ºg¶n≥o¨q®√µ˘∏—°A¶≥ª›≠n¶A∏—∂}
            
                'If m_clsCtrlJobData(intCJIndex%).CJState <> E_CJ_State.Executing Then
                    'If ContinueRun(intCJIndex% - 1) = False Then
                        'ContinueRun(intCJIndex% - 1) = True

                    'End If
                'End If
                
                ''-----------------------------------------------------------------------------------------------------
                
                

                            ' 20210325 allen --->
                If ContinueRun(intCJIndex% - 1) = True Then
                    If m_clsCtrlJobData(intCJIndex%).CJState <> E_CJ_State.Executing Then
                        m_clsCtrlJobData(intCJIndex%).CJState = E_CJ_State.Executing

                    End If
                End If
                If m_clsCtrlJobData(intCJIndex%).CJState = E_CJ_State.Executing Then
                    ContinueRun(intCJIndex% - 1) = False ' 20210325
                    blnRet = True
                    Exit For
                End If
            End If
        End If
    Next Lp1%

    IsCJExecuting_CtrlJob = blnRet

End Function


'' <===
' 20230104 allen mark
'Public Function IsCJExecuting_CtrlJob(ByVal intPortNum As Integer, ByVal intBatchNum As Integer) As Boolean
'
'    Dim blnRet          As Boolean
'    Dim Lp1             As Integer
'    Dim intCJIndex      As Integer
'    Dim intCJCount      As Integer
'    Dim intMax          As Integer
'    Dim strCtrlJobID    As String
'
'    blnRet = False
'
'    ' ∫›ƒ€∞ŸºﬁÆÃﬁê∂ê¨êîÇéÊìæÇ∑ÇÈ

'    intCJCount% = GetCtrlJobCreateCount
'    If intCJCount% = 0 Then
'        IsCJExecuting_CtrlJob = False
'        Exit Function
'    End If
'
'    intMax% = intCJCount% - 1
'    For Lp1% = 0 To intMax%
'        'steven 20170817 top
'        'CJ index   ' CJ≤›√ﬁØ∏
'        intCJIndex% = CInt(m_clsCtrlJobIndexList.Strings(Lp1%))    'steven 20170817
'
'        If CInt(m_clsCtrlJobIndexList.Strings(Lp1%)) = m_clsCtrlJobData(1).PortNumber Then
'            intCJIndex% = 1
'        ElseIf CInt(m_clsCtrlJobIndexList.Strings(Lp1%)) = m_clsCtrlJobData(2).PortNumber Then
'            intCJIndex% = 2
'        Else
''            Debug.Print "IsCJExecuting_CtrlJob-" & m_clsCtrlJobIndexList.Strings(Lp1%)
'        End If
'        'steven 20170817 down
'        If intPortNum% = m_clsCtrlJobData(intCJIndex%).PortNumber% Then
'
'            If intBatchNum% = m_clsCtrlJobData(intCJIndex%).BatchNumber% Then
'
'                If m_clsCtrlJobData(intCJIndex%).CJState = E_CJ_State.Executing Then
'
'                    blnRet = True
'                    Exit For
'                End If
'            End If
'        End If
'    Next Lp1%
'
'    IsCJExecuting_CtrlJob = blnRet
'
'End Function

' ∫›ƒ€∞ŸºﬁÆÃﬁÇ…ÿ›∏Ç≥ÇÍÇΩÃﬂ€æΩºﬁÆÃﬁÇÃî‘çÜàÍóóÇéÊìæÇ∑ÇÈ
Public Function GetCtrlJobSlotList(ByVal intCJIndex As Integer, _
                                   ByRef pSlot As StringListClass, _
                                   ByRef pSlotPJState As StringListClass) As Boolean

    Dim blnRet          As Boolean
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim Lp3             As Integer
    Dim intPRJobCount   As Integer
    Dim intSubstCount   As Integer
    Dim intSlotNum      As Integer
    Dim ePJState        As E_PJ_State
    Dim strPRJobID      As String
    
    blnRet = False
    Call pSlot.Clear
    Call pSlotPJState.Clear
    If 0 < intCJIndex% And intCJIndex% <= DEF_CTRLJOB_MAX% Then
        intPRJobCount% = m_clsCtrlJobData(intCJIndex%).PRJobCount
        If intPRJobCount% > 0 Then
            For Lp1% = 1 To intPRJobCount%
                strPRJobID$ = m_clsCtrlJobData(intCJIndex%).PRJobID(Lp1%)
                For Lp2% = 1 To DEF_PRJOB_MAX%
                    If strPRJobID$ = m_clsPRJobData(Lp2%).PRJobID$ Then
                        ePJState = m_clsPRJobData(Lp2%).PJState
                        intSubstCount% = m_clsPRJobData(Lp2%).SubstrateCount
                        For Lp3% = 1 To intSubstCount%
                            intSlotNum% = m_clsPRJobData(Lp2%).SlotID(Lp3%)
                            Call pSlot.Add(CStr(intSlotNum%))
                            Call pSlotPJState.Add(CStr(ePJState))
                        Next Lp3%
                    End If
                Next Lp2%
            Next Lp1%
        End If
        blnRet = True
    End If
    
    GetCtrlJobSlotList = blnRet

End Function


''
''''''>> martin 20170622
''
Public Function GetPJStates(ByVal intSlot As Integer) As E_PJ_State  'steven 20170622 [test]
    GetPJStates = m_clsPRJobData(intSlot).PJState
End Function

''
'''''' << martin 20170622
''

''
''''' >> martin 20170623

''

Public Sub ClearCJPJ(ByVal intPortNo As Integer)     'steven [test0623]
    Dim intCJ As Integer
    Dim intPJ As Integer
    Dim intBatchNo As Integer
    Dim intLp As Integer
    Dim intPJCnt As Integer
    Dim Lp1 As Integer


'    Debug.Print "intPortNo=" & intPortNo

    For intCJ = 1 To DEF_CTRLJOB_MAX%
        intBatchNo = GetCarrierBatchNumber(intPortNo)

        '            If m_clsCtrlJobData(intCJ).BatchNumber = intBatchNo Then
        If m_clsCtrlJobData(intCJ).PortNumber = intPortNo Then
'            Debug.Print "intCJ=" & intCJ
'            Debug.Print "intBatchNo=" & intBatchNo

            intPJCnt = m_clsCtrlJobData(intCJ).PRJobCount

            For Lp1 = 1 To intPJCnt

                For intPJ = 1 To DEF_PRJOB_MAX%

                    If m_clsPRJobData(intPJ).PRJobID = m_clsCtrlJobData(intCJ).PRJobID(Lp1) Then
                        m_clsPRJobData(intPJ).PRJobID = vbNullString
                        m_clsPRJobData(intPJ).PJState = E_PJ_State.NoState
                    End If

                Next intPJ
            Next Lp1

            m_clsCtrlJobData(intCJ).CJState(0) = E_CJ_State.NoState
            m_clsCtrlJobData(intCJ).CJState(1) = E_CJ_State.NoState
            '                m_clsCtrlJobData(intCJ).CtrlJobID = vbNullString
            m_clsCtrlJobData(intCJ).PRJobCount = 0
            Exit For
        End If

    Next intCJ

    
    '''    '''''''
    '''
    '''    Call Set_AllRPJobAbort  '''' add
    '''
    '''    g_typWriteReq.intCJAllClearIndex% = 1  '''' add
    '''
    ''''    Call subInitBatData   '''' add
    '''
    '''
    '''
    ''''''''''''''''
    '''
    '''
    '''  Dim Lp1             As Integer
    '''    Dim typBatData      As BatDataType
    '''
    '''    For Lp1% = 1 To MDEF_BAT_MAX%
    '''        g_typBatData(Lp1%) = typBatData
    '''    Next Lp1%
    '''
    '''    Call subBatDataWrite(DEFP_BAT_DATA$)
    '''

End Sub


''
''''' << martin 20170623

''
'steven 20170731 top [s16f5]
Public Function Get_PJStatus(ByVal strPJID As String, ByRef ePJState As E_PJ_State) As Integer
    Dim intRet  As Integer
    Dim Lp1     As Integer
    
    intRet = 0
    ePJState = E_PJ_State.NoState
    
    For Lp1% = 1 To MDEF_BAT_MAX%
    
        If Trim$(m_clsPRJobData(Lp1%).PRJobID) = strPJID$ Then
            ePJState = m_clsPRJobData(Lp1%).PJState
            intRet = Lp1%
            Exit For
        End If
    
    Next Lp1%
    
    Get_PJStatus = intRet%
End Function

Public Function Get_CJStatus(ByVal intBatchNo As Integer) As E_CJ_State
    Dim CJState As E_CJ_State
    Dim Lp1     As Integer
    
    CJState = E_CJ_State.NoState
    For Lp1% = 1 To DEF_CTRLJOB_MAX%
        If m_clsCtrlJobData(Lp1%).BatchNumber = intBatchNo Then
            CJState = m_clsCtrlJobData(Lp1%).CJState
            Exit For
        End If
    Next Lp1%
    Get_CJStatus = CJState
End Function

Public Sub Set_PJStatus(ByVal strPJID As String, ByVal eState As E_PJ_State)
    Dim intPJ As Integer
    
    For intPJ = 1 To DEF_PRJOB_MAX
        If m_clsPRJobData(intPJ).PRJobID = strPJID Then
            m_clsPRJobData(intPJ).PJState = E_PJ_State.NoState
            Exit For
        End If
    Next intPJ
End Sub
'steven 20170731 down
