Attribute VB_Name = "modTermCommandControl"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' Ó¼Ş­°Ù–¼ÌFƒ^[ƒ~ƒiƒ‹ƒRƒ}ƒ“ƒh§Œäƒ‚ƒWƒ…[ƒ‹
' Ì§²Ù³®–¼FmodTermCommandControl.mod
' Ì§²Ù‚Ìà–¾FƒzƒXƒg‚©‚çóM‚µ‚½ƒ^[ƒ~ƒiƒ‹ƒRƒ}ƒ“ƒh‚ğ§Œä‚·‚é‹@”\‚ğ’ñ‹Ÿ‚·‚éÓ¼Ş­°Ù
'
'                       FirstRev.   2009/04/01 By H.Tokieda.   İŒv
'
' ===========================================================================
'
' +--------------------------------------------------------------------+
' |                                                                    |
' | ‚±‚Ìƒ\ƒtƒgƒEƒFƒA‚Ì’˜ìŒ ‚ÍAƒZƒtƒ@ƒeƒNƒmƒƒW[Š”®‰ïĞ‚É‚ ‚è‚Ü‚·B |
' | ƒZƒtƒ@ƒeƒNƒmƒƒW[Š”®‰ïĞ‚Ì‘–Ê‚É‚æ‚é‹–‘ø‚ğó‚¯‚é‚±‚Æ‚È‚­A       |
' | •¡ÊE“]ÚE“]—p‚·‚é‚±‚ÆA•¡»‚·‚é–A‹y‚Ñ”z•z‚·‚é–‚Í‹Ö~‚µ‚Ü‚·B |
' | ‚±‚Ìƒ\ƒtƒgƒEƒFƒA‚É“‹Ú‚³‚ê‚½‹@”\Eî•ñ‚Ìg—p‚É‚æ‚é‘æOÒ‚Ì         |
' | “Á‹–Œ EÀ—pVˆÄŒ EˆÓ Œ E’˜ìŒ ‚ÌNŠQ‚É‚Â‚¢‚ÄA                 |
' | •¾Ğ‚Í‚»‚ÌÓ”C‚ğ•‰‚¢‚Ü‚¹‚ñB                                       |
' | ‚±‚Ìƒ\ƒtƒgƒEƒFƒA‚É“‹Ú‚³‚ê‚½‹@”\E“à—e‚ÍA“Á‚É——R‚ğ’è‚ß‚é–‚â A  |
' | —\‚·‚é–‚È‚­«—ˆ•ÏX‚·‚éê‡‚ª‚ ‚è‚Ü‚·B                         |
' |                                                                    |
' +--------------------------------------------------------------------+
'
Option Explicit

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ŠO•”’è”
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Const DEF_HOST_MSG_COUNT         As Integer = 50    ' Host Message‚Ì•Û‘¶”
Public Const DEF_HOST_MSG_MAX_LEN       As Integer = 80     ' Host Message‚Ì•¶š”
Public Const DEF_HOST_MSG_DATETIME_LEN  As Integer = 20     ' Host Message‚Ì•¶š”

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' “à•”’è”
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' TID ŠÖ˜A’è”
Private Const MDEF_HOST_MSG_TID         As Integer = 1
' ƒl[ƒ€ƒtƒ@ƒCƒ‹–¼
Private Const MDEF_HOST_MSG_FILE        As String = "HOSTMESSAGE.DAT"

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' “à•”•Ï”
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private m_clsOpal       As New OpalClass
Private m_clsHostMsg    As New StringListClass
Private m_clsHostMsgSin As New StringListClass

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ŠÖ”–¼FRecvTermCommand
' ‹@  ”\FÎ½Ä‚©‚ç‚ÌÀ°ĞÅÙºÏİÄŞ‚ğˆ—‚·‚é
' ˆø  ”FStringListClass : À°ĞÅÙºÏİÄŞØ½Ä (pList‚Í 0:TID 1:TEXT ‚Å‚ ‚é)
' –ß‚è’lFLong : Œ‹‰Ê(0:—¹‰ğ  1:•\¦¸”s  2:TID•s³)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RecvTermCommand(ByRef pTermList As StringListClass) As Long
    
    Dim lngLp       As Long
    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim intCount    As Integer
    Dim intWork     As Integer
    Dim strWork     As String
    Dim strLog      As String
    Dim pList       As New StringListClass
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "RecvTermCommand"
    lngRet& = 1   ' Message cannot be shown. (ÃŞÌ«ÙÄAckc)
    
    If pTermList Is Nothing Then
        ' óMØ½ÄˆÙí
        GoTo ExitFunc
    End If
        
    strWork$ = pTermList.Strings$(0)
    intWork% = m_clsOpal.CIntDef%(strWork$)
    If intWork% <> MDEF_HOST_MSG_TID% Then
        ' TIDˆÙí
        GoTo DisableExit
    End If
    
    Call pList.Clear
    lngLp& = 1
    Do While lngLp& < pTermList.Count&
        ' «—ˆ‚Ì•¡”s‘Î‰
        Call pList.Add&(pTermList.Strings$(lngLp&))
        lngLp& = lngLp& + 1
    Loop
    
    lngAns& = subSetHostMessage(pList)
    If lngAns& <> 0 Then
        ' ¾¯Ä¸”s
        GoTo ExitFunc
    End If
    Unload frmHostMessage
    Load frmHostMessage
    Call frmHostMessage.subIniHostMegForm(1)
    
    lngRet& = 0 ' —¹‰ğ (³íAckc)
    
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLogEx(strLog$, pTermList, "Ret:[" & lngRet& & "]", True)
    End If
    On Error GoTo 0
    RecvTermCommand& = lngRet&
Exit Function

ErrExit:
    ' ´×°Û¸Ş
    lngRet& = 1  ' Message cannot be shown.
    If Err.Number <> 0 Then
        Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    End If
GoTo ExitFunc

DisableExit:
    lngRet& = 2  ' Terminal is disabled.
GoTo ExitFunc
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ŠÖ”–¼FRecvTermCommandSingle
' ‹@  ”\FÎ½Ä‚©‚ç‚ÌÀ°ĞÅÙºÏİÄŞ‚ğˆ—‚·‚é
' ˆø  ”FStringListClass : À°ĞÅÙºÏİÄŞØ½Ä (pList‚Í 0:TID 1:TEXT ‚Å‚ ‚é)
' –ß‚è’lFLong : Œ‹‰Ê(0:—¹‰ğ  1:•\¦¸”s  2:TID•s³)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RecvTermCommandSingle(ByRef pTermList As StringListClass) As Long
    
    Dim lngLp       As Long
    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim intCount    As Integer
    Dim intWork     As Integer
    Dim strWork     As String
    Dim strLog      As String
    Dim pList       As New StringListClass
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "RecvTermCommandSingle"
    lngRet& = 1   ' Message cannot be shown. (ÃŞÌ«ÙÄAckc)
    
    
'     GoTo ExitFunc          ''''' for test (PG)  ¥­®É­n¨ú®ø³o¦æ ¤£¨Ï¥Î
    
    
    
    If pTermList Is Nothing Then
        ' óMØ½ÄˆÙí
        GoTo ExitFunc
    End If
    
    strWork$ = pTermList.Strings$(0)
    intWork% = m_clsOpal.CIntDef%(strWork$)
    If intWork% <> MDEF_HOST_MSG_TID% Then
        ' TIDˆÙí
        GoTo DisableExit
    End If
    
    Debug.Print Asc(pTermList.Strings(1))   'steven new 20170706
    
    Call pList.Clear
    lngLp& = 1
    
    Call pList.Add&(pTermList.Strings$(lngLp&))

    lngAns& = subSetHostMessageSingle(pList)
    If lngAns& <> 0 Then
        ' ¾¯Ä¸”s
        GoTo ExitFunc
    End If

    Unload frmTermRecvSingleForm
    Load frmTermRecvSingleForm
    
    lngRet& = 0 ' —¹‰ğ (³íAckc)
    
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLogEx(strLog$, pTermList, "Ret:[" & lngRet& & "]", True)
    End If
    On Error GoTo 0
    RecvTermCommandSingle& = lngRet&
Exit Function

ErrExit:
    ' ´×°Û¸Ş
    lngRet& = 1  ' Message cannot be shown.
    If Err.Number <> 0 Then
        Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    End If
GoTo ExitFunc

DisableExit:
    lngRet& = 2  ' Terminal is disabled.
GoTo ExitFunc
End Function
' -----------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ŠÖ”–¼FsubGetHostMessage
' ‹@  ”\FMessage‹L‰¯
' ˆø  ”FStringListClass : Ø½Ä
' –ß‚è’lFŒ‹‰Ê: ¬Œ÷:0, ¸”s:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function subSetHostMessage(ByRef pList As StringListClass) As Long

    Dim lngRet      As Long
    Dim lngLp       As Long
    Dim lngDatCnt   As Long
    Dim lngCount    As Long
    Dim strWork     As String
    Dim strLog      As String
    Dim pWork       As New StringListClass
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet& = -1
    strLog$ = "subSetHostMessage"
    
    Call pWork.Clear
    lngCount& = m_clsHostMsg.Count&
    Call pList.DelEmptyLine ' ‹ó”’s‚ğíœ‚·‚é?
    lngDatCnt& = pList.Count&
    
    lngLp& = 0
    Do While 0 < lngCount& + lngDatCnt&
        ' •\¦‚ÍMAXs‚Ü‚Å
        If DEF_HOST_MSG_COUNT% <= lngLp& Then Exit Do
        
        If lngLp& < lngDatCnt& Then
            ' ˆø”•ª‚ÌÒ¯¾°¼Ş
            strWork$ = CStr(Now) & "," & pList.Strings$(lngLp&)
        Else
            ' Ó¼Ş­°Ù“à‚Å•Û‚µ‚Ä‚¢‚é—š—ğÒ¯¾°¼Ş
            strWork$ = m_clsHostMsg.Strings$(lngLp& - lngDatCnt&)
        End If
        '
        If Trim(strWork$) <> "" Then
            ' “o˜^‚·‚é
            Call pWork.Add&(strWork$)
        End If
        lngLp& = lngLp& + 1
    Loop
    
    Call m_clsHostMsg.Clear
    Call m_clsHostMsg.CopyFrom(pWork)
    
    ' Host ƒƒbƒZ[ƒW‚ğƒtƒ@ƒCƒ‹‚É•Û‘¶‚·‚é
    Call fncSaveHostMessage
    
    lngRet& = 0
    
ExitFunc:
    On Error GoTo 0
    subSetHostMessage& = lngRet&
End Function
' -----------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ŠÖ”–¼FsubGetHostMessageSingle
' ‹@  ”\FMessage‹L‰¯
' ˆø  ”FStringListClass : Ø½Ä
' –ß‚è’lFŒ‹‰Ê: ¬Œ÷:0, ¸”s:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function subSetHostMessageSingle(ByRef pList As StringListClass) As Long

    Dim lngRet      As Long
    Dim lngLp       As Long
    Dim lngDatCnt   As Long
    Dim lngCount    As Long
    Dim strWork     As String
    Dim strLog      As String
    Dim pWork       As New StringListClass
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet& = -1
    strLog$ = "subSetHostMessageSingle"
    
    Call pWork.Clear
    lngCount& = m_clsHostMsgSin.Count&
    Call pList.DelEmptyLine ' ‹ó”’s‚ğíœ‚·‚é?
    lngDatCnt& = pList.Count&
    
    strWork$ = pList.Strings$(0)
    '
    If Trim(strWork$) <> "" Then
        ' “o˜^‚·‚é
        Call pWork.Add&(strWork$)
    End If
    
    Call m_clsHostMsgSin.Clear
    Call m_clsHostMsgSin.CopyFrom(pWork)
    
    lngRet& = 0
    
ExitFunc:
    On Error GoTo 0
    subSetHostMessageSingle& = lngRet&
End Function
' -----------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ŠÖ”–¼FsubGetHostMessageSingle
' ‹@  ”\FMessageæ“¾
' ˆø  ”FStringListClass : Ø½Ä
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub subGetHostMessageSingle(ByRef pList As StringListClass)

    If pList Is Nothing Then
        ' log
        Call zsubLog("subGetHostMessageSingle", "List Nothing", True)
    End If

    Call pList.Clear
    Call pList.CopyFrom(m_clsHostMsgSin)
End Sub
' ---------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ŠÖ”–¼FsubGetHostMessage
' ‹@  ”\FMessageæ“¾
' ˆø  ”FStringListClass : Ø½Ä
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub subGetHostMessage(ByRef pList As StringListClass)

    If pList Is Nothing Then
        ' log
        Call zsubLog("subGetHostMessage", "List Nothing", True)
    End If

    Call pList.Clear
    Call pList.CopyFrom(m_clsHostMsg)
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FfncSaveHostMessage
' ‹@  ”\FHost ƒƒbƒZ[ƒW‚ğƒtƒ@ƒCƒ‹‚É•Û‘¶‚·‚é
' ˆø  ”F‚È‚µ
' –ß‚è’lFŒ‹‰Ê: ¬Œ÷:True, ¸”s:False
' ---------------------------------------------------------------------------
Private Function fncSaveHostMessage() As Boolean

    Dim strFile     As String
    Dim blnRet      As Boolean
    
    ' ƒtƒ@ƒCƒ‹–¼æ“¾
    strFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST2_DIR & MDEF_HOST_MSG_FILE$
    
    blnRet = m_clsHostMsg.SaveToFile(strFile$)
    
    fncSaveHostMessage = blnRet

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ŠÖ”–¼FfncReadHostMessage
' ‹@  ”\FHost ƒƒbƒZ[ƒW‚ğƒtƒ@ƒCƒ‹‚©‚ç“Ç‚İo‚·
' ˆø  ”F‚È‚µ
' –ß‚è’lFŒ‹‰Ê: ¬Œ÷:True, ¸”s:False
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function fncReadHostMessage() As Boolean

    Dim strFile     As String
    Dim blnRet      As Boolean
    
    ' ƒtƒ@ƒCƒ‹–¼æ“¾
    strFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST2_DIR & MDEF_HOST_MSG_FILE$
    '
    blnRet = m_clsHostMsg.LoadFromFile(strFile$)
    fncReadHostMessage = blnRet

End Function

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzsubErrLog
' ‹@  ”\FÓ¼Ş­°Ùê—p´×°Û¸Ş×¯Êß°ŠÖ”
' ˆø  ”FString  : Û¸Ş•¶š—ñ(Ó¼Ş­°Ù–¼)
' @  @FBoolean : ´×°—pÌ×¸Ş
' ---------------------------------------------------------------------------
Private Sub zsubErrLog(ByVal strModName As String, _
                       ByVal lngErrNum As Long, _
                       ByVal strErrSrc As String, _
                       ByVal strErrDesc As String)

    Dim strLog  As String
    
    If strModName$ = "" Then Exit Sub          ' ‘ÎÛÃŞ°À–³‚µ
    
        strLog$ = strModName$ & ": Error Occured "
    
    Call GS_LogError("modTermCommandControl." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzsubLogEx
' ‹@  ”\FÓ¼Ş­°Ùê—pÛ¸Ş×¯Êß°ŠÖ”
' ˆø  ”FString           : Û¸Ş•¶š—ñ(Ó¼Ş­°Ù–¼)
' @  @FStringListClass  : Û¸Ş•¶š—ñØ½Ä(Ú×)
' @  @FBoolean          : ´×°—pÌ×¸Ş
' ---------------------------------------------------------------------------
Private Sub zsubLogEx(ByVal strModName As String, _
                      ByRef pList As StringListClass, _
             Optional ByVal strDesc As String = "", _
             Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' ‘ÎÛÃŞ°À–³‚µ
    If pList Is Nothing Then Exit Sub         ' ‘ÎÛØ½Ä–³‚µ
    
    If strModName$ = "" Then Exit Sub         ' ‘ÎÛÃŞ°À–³‚µ
    
    If blnErr Then
            strFail$ = ": ProcessFail "
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    strLog$ = "modTermCommandControl." & strLog$
    Call pList.Insert&(0, strLog$)
    
    Call GS_LogEvtEx(pList, blnErr)
    
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzsubLog
' ‹@  ”\FÓ¼Ş­°Ùê—pÛ¸Ş×¯Êß°ŠÖ”
' ˆø  ”FString  : Û¸Ş•¶š—ñ(Ó¼Ş­°Ù–¼)
' @  @FString  : Û¸Ş•¶š—ñ(Ú×)
' @  @FBoolean : ´×°—pÌ×¸Ş
' ---------------------------------------------------------------------------
Private Sub zsubLog(ByVal strModName As String, _
           Optional ByVal strDesc As String = "", _
           Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' ‘ÎÛÃŞ°À–³‚µ
    
    If blnErr Then
            strFail$ = ": ProcessFail "
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    Call GS_LogEvt("modTermCommandControl." & strLog$, blnErr)
    
End Sub

