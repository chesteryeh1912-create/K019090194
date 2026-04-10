VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmInlineMode 
   BorderStyle     =   1  '≥ÊΩu©T©w
   Caption         =   "EQUIPMENT MODE CHANGE"
   ClientHeight    =   3150
   ClientLeft      =   3465
   ClientTop       =   1830
   ClientWidth     =   6075
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "MS PGothic"
      Size            =   12
      Charset         =   128
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   3150
   ScaleWidth      =   6075
   Tag             =   "EquipmentModeChange"
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  'πÔªÙ™Ì≥Ê§W§Ë
      Height          =   630
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   6075
      _ExtentX        =   10716
      _ExtentY        =   1111
      ButtonWidth     =   609
      ButtonHeight    =   953
      Appearance      =   1
      _Version        =   393216
      Begin VB.Timer Timer1 
         Left            =   1080
         Top             =   120
      End
      Begin MSComctlLib.ImageList ilsMenu 
         Left            =   0
         Top             =   0
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         MaskColor       =   12632256
         _Version        =   393216
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&XIT"
      Height          =   555
      Left            =   60
      TabIndex        =   1
      Top             =   60
      Width           =   1815
   End
   Begin VB.Frame fraInlineMode 
      Caption         =   "In-Line Mode"
      Height          =   2055
      Index           =   0
      Left            =   60
      TabIndex        =   0
      Top             =   960
      Width           =   5990
      Begin VB.CommandButton cmdInlineMode 
         Caption         =   "Command1"
         Height          =   915
         Index           =   1
         Left            =   3420
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   4
         Top             =   360
         Width           =   1335
      End
      Begin VB.CommandButton cmdInlineMode 
         Caption         =   "Command1"
         Height          =   915
         Index           =   0
         Left            =   1200
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   3
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label LblMsg 
         BorderStyle     =   1  '≥ÊΩu©T©w
         Height          =   375
         Left            =   1200
         TabIndex        =   5
         Top             =   1440
         Width           =   3550
      End
   End
End
Attribute VB_Name = "frmInlineMode"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'--------------------------------------------------------------------
'
'       In-Line Mode Form Module
'
'                       Code By ERD T.Fujii
'                       First Rivision      03.May.2001
'
'--------------------------------------------------------------------
Option Explicit
'
' ÉçÉOÉÅÉbÉZÅ[ÉW
Private Const DEF_OPLOG_FUNCTION_NAME_ENG           As String = "In-Line MODE CHANGE OPERATION."
Private Const DEF_OPLOG_FUNCTION_NAME_JPN           As String = "In-Line MODE CHANGE OPERATION."     '''"ÉCÉìÉâÉCÉìÉÇÅ[ÉhïœçXëÄçÏ"

Private Const DEF_OPLOG_OFFMODE_NAME_ENG            As String = "Off-Line"
Private Const DEF_OPLOG_OFFMODE_NAME_JPN            As String = "Off-Line"      '''"ÉIÉtÉâÉCÉì"

Private Const DEF_OPLOG_ONMODE_NAME_ENG             As String = "On-Line"
Private Const DEF_OPLOG_ONMODE_NAME_JPN             As String = "On-Line"      '''"ÉIÉìÉâÉCÉì"

Private Const DEF_OPLOG_LOCALMODE_NAME_ENG          As String = "Local"
Private Const DEF_OPLOG_LOCALMODE_NAME_JPN          As String = "Local"      ''''"ÉçÅ[ÉJÉã"

Private Const DEF_OPLOG_REMOTEMODE_NAME_ENG         As String = "Remote"
Private Const DEF_OPLOG_REMOTEMODE_NAME_JPN         As String = "Remote"      '''"ÉäÉÇÅ[Ég"

Private Const DEF_OPLOG_MAINTENANCEMODE_NAME_ENG    As String = "Maintenance"
Private Const DEF_OPLOG_MAINTENANCEMODE_NAME_JPN    As String = "Maintenance"     ''''"ÉÅÉìÉeÉiÉìÉX"

Private Const DEF_OPLOG_CONTENTS1_ENG               As String = "Mode Changed."
Private Const DEF_OPLOG_CONTENTS1_JPN               As String = "Mode Changed."     '''''"ÉÇÅ[Éhà⁄çs"

Private Const DEF_OPLOG_ACCESSMODE_NAME_ENG         As String = "ACCESS MODE"
Private Const DEF_OPLOG_ACCESSMODE_NAME_JPN         As String = "ACCESS MODE"       ''''"ÉAÉNÉZÉXÉÇÅ[Éh"

Private Const DEF_OPLOG_ACCESSMODE_MANUAL_ENG       As String = "MANUAL"
Private Const DEF_OPLOG_ACCESSMODE_MANUAL_JPN       As String = "MANUAL"      '''' "É}ÉjÉÖÉAÉã"

Private Const DEF_OPLOG_ACCESSMODE_AUTO_ENG         As String = "AUTO"
Private Const DEF_OPLOG_ACCESSMODE_AUTO_JPN         As String = "AUTO"      '''' "ÉIÅ[Ég"

' âÊñ ï\é¶ÉÅÉbÉZÅ[ÉW
Private Const DEF_FRAME_HOSTMODE1_ENG               As String = "In-Line Mode"
Private Const DEF_FRAME_HOSTMODE1_JPN               As String = "In-Line Mode"      '''' "ÉCÉìÉâÉCÉìÉÇÅ[Éh"

' Information(2çsñ⁄)
Private Const DEF_INFO2_CURMODE_ENG                As String = "Current Mode : "
Private Const DEF_INFO2_CURMODE_JPN                As String = "Current Mode : "      ''''"åªç›ÇÃÉÇÅ[Éh : "

' ÉÅÉjÉÖÅ[
Private Const MENU_MENU_ENG                         As String = "MENU(&M)"
Private Const MENU_MENU_JPN                         As String = "MENU(&M)"       ''' "ÉÅÉjÉÖÅ[(&M)"

Private Const MENU_EXIT_ENG                         As String = "EXIT"
Private Const MENU_EXIT_JPN                         As String = "EXIT"       '''"èIóπ"

' ÉRÉ}ÉìÉhÉ{É^Éì
Private Const CMD_EXIT_ENG                          As String = "EXIT"
Private Const CMD_EXIT_JPN                          As String = "EXIT"       '''' "èIóπ"

Private Const DEF_IDREADER_SEPARATE                 As Integer = 0
'
'Pass Word
Private Const DEFP_MY_PWFUNCNO1 As Integer = 771    ' ÉCÉìÉâÉCÉìÉÇÅ[Éhêÿë÷Ç¶ÇÃãNìÆÇÃã@î\î‘çÜ

Private WithEvents m_frmPassIn  As frmPasswordInput ' ÉpÉXÉèÅ[Éhì¸óÕÉtÉHÅ[ÉÄÇ÷ÇÃéQè∆
Attribute m_frmPassIn.VB_VarHelpID = -1

Private bytInitialized          As Byte
Private bytOwnChange            As Byte
Private m_hPassIn               As Integer
Private m_eAuthState            As AuthStateConst   ' îFèÿèÛë‘Åi0:Ç‹Çæ 1:îFèÿíÜ 2:îFèÿçœÇ›)

Public MsgSendReqFlg            As Boolean          ' InLine-RemoteêÿÇËë÷Ç¶óvãÅÉtÉâÉO

Private Sub CMDExit_Click()
    
    Unload Me
    
End Sub

'
'   ÉtÉHÅ[ÉJÉXÇëºÇÃÉ{É^ÉìÇ…ì¶Ç™Ç∑
Private Sub FocusOut()

    If cmdExit.Enabled And cmdExit.Visible Then
        cmdExit.SetFocus
    End If
    
End Sub

Private Sub Form_Activate()
    Dim intLevel            As Integer
    Dim intResult           As Integer

    If m_eAuthState = AUTH_NONE Then
        
        Me.Enabled = False
        ' PassInÇÃêVÇµÇ¢Én?Éh?ÇéÊìæÇ∑ÇÈÅB
        m_hPassIn = GetNewPassInHandle()
        ' PassInÉtÉHÅ[?Ç÷ÇÃéQè∆ÇéÊìæÇ∑ÇÈÅB
        Set m_frmPassIn = GetPassInFormInstance(m_hPassIn)
        ' îFèÿ?Éx?ÇÃéÊìæ
        intLevel% = GetFunctionPasswordLevel(DEFP_MY_PWFUNCNO1)
        ' ÉpÉX?Å[Éhì¸óÕÉ`ÉFÉbÉNÇçsÇ§
        intResult% = Password.PasswordCheck(m_hPassIn%, intLevel%)
        
        If intResult% = 0 And intLevel% <> 0 Then
            ' îFèÿ?Ç…
            m_eAuthState = AUTH_NOW
        Else
            ' Én?Éh?ÇÃäJï˙
            Call Password.ReleasePassInHandle(m_hPassIn%)
            Set m_frmPassIn = Nothing
            ' ã≠êßìIÇ… îFèÿê¨å˜
            m_eAuthState = AUTH_FINISHED
            Me.Enabled = True
        End If
    End If

    '
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    
    Call OperationKeyPanelService(KeyCode%, Shift%)
    
    If KeyCode = vbKeyEscape Then
        Call CMDExit_Click
    End If

End Sub

Private Sub Form_Load()
    Dim intHeaderHeight     As Integer
    Dim Ip1                 As Integer
    Dim intResult           As Integer
    Dim intHostFrameNo      As Integer
    
    ' ÉcÅ[?ÉoÅ[ÇÃÉ{É^??ÇË?Çƒ
    Dim lngArrayIndex()     As Long
    Dim strArrayTag()       As String

    ReDim lngArrayIndex&(1)
    ReDim strArrayTag$(1)
    lngArrayIndex&(0) = eTBR_Separator
    lngArrayIndex&(1) = eTBR_ExitSub
    
    ' ÉcÅ[?ÉoÅ[?ä˙âª
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&, strArrayTag$)
    
    bytOwnChange = 0
    bytInitialized = 0
    intHeaderHeight = Me.Height - Me.ScaleHeight

    Me.Caption = DEF_OPLOG_FUNCTION_NAME_ENG$
        
    fraInlineMode(0).Caption = "In-Line Mode"
        
    cmdInlineMode(0).Caption = UCase(DEF_OPLOG_REMOTEMODE_NAME_ENG)
    cmdInlineMode(1).Caption = UCase(DEF_OPLOG_LOCALMODE_NAME_ENG)
    
    '?ä˙ê›íË
    Call DispModeChangeFormStatus
    
    ' ÉcÅ[?ÉoÅ[ÇÃÉ{É^??ÇË?Çƒ
    If SYS_TOUCH_PANEL_ENABLED Then
        Call subChangeVisibleMenu(False)
    End If

    ' É{É^?âÊ?ÇÃ?Å[Éh
    cmdInlineMode(0).Picture = LoadPicture(ToolBerBmpData(eTBR_InLineRemote).strFilename)
    cmdInlineMode(1).Picture = LoadPicture(ToolBerBmpData(eTBR_InLineLocal).strFilename)
    
    cmdInlineMode(0).ToolTipText = ToolBerBmpData(eTBR_InLineRemote).strText
    cmdInlineMode(1).ToolTipText = ToolBerBmpData(eTBR_InLineLocal).strText
    
    ' É{É^?ÇÃÉAÉNÉZÉXâ¬î€
    cmdInlineMode(0).Enabled = False
    cmdInlineMode(1).Enabled = False
    
    Call CenterMovetoForm(Me)
    
    bytInitialized = 1
    m_eAuthState = AUTH_NONE
    
    ' É^ÉCÉ}Å[ê›íË
    Timer1.Interval = 2000  ' mSec
    Timer1.Enabled = True
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    
    m_eAuthState = AUTH_NONE

End Sub

'
Private Sub m_frmPassIn_AuthTerminate(intResult As PasswordAuthResultConst)

    ' ÉnÉìÉhÉãÇÃäJï˙
    Call Password.ReleasePassInHandle(m_hPassIn%)
    Set m_frmPassIn = Nothing
    
    Select Case intResult
        Case PASS_AUTH_OK, PASS_AUTH_SUPERUSER

            ' îFèÿê¨å˜
            m_eAuthState = AUTH_FINISHED
            '
            ' ï\é¶
            Me.Enabled = True
            If Me.Visible Then
                ' ç≈ëOñ Ç…ï\é¶Ç∑ÇÈ
                 Me.SetFocus
            End If
        Case Else

            ' ñ¢îFèÿèÛë‘
            m_eAuthState = AUTH_NONE
    
            Unload Me

    End Select

End Sub

' ÉtÉHÅ[ÉÄëSî èÛë‘ï\é¶
Public Sub DispModeChangeFormStatus()

        
        cmdExit.Caption = CMD_EXIT_ENG$
        
        fraInlineMode(0).Caption = DEF_FRAME_HOSTMODE1_ENG$
    

    
End Sub

' ÉÇÅ[ÉhÉ`ÉFÉìÉWëÄçÏÉçÉOèëÇ´çûÇ›
Public Function fncModeChangeOperationLogWrite(inLineMode As Integer) As Integer

    Dim intResult           As Integer
    Dim strLogContentsE     As String
    Dim strLogContentsJ     As String

    intResult% = 0

    Select Case inLineMode%

        Case 0  ' InLine-Remtoe
            strLogContentsE$ = DEF_OPLOG_REMOTEMODE_NAME_ENG$ & " " & DEF_OPLOG_CONTENTS1_ENG$
                           
            strLogContentsJ$ = DEF_OPLOG_REMOTEMODE_NAME_JPN$ & " " & DEF_OPLOG_CONTENTS1_JPN$

        Case 1  ' InLine=Local
            strLogContentsE$ = DEF_OPLOG_LOCALMODE_NAME_ENG$ & " " & DEF_OPLOG_CONTENTS1_ENG$
            strLogContentsJ$ = DEF_OPLOG_LOCALMODE_NAME_JPN$ & " " & DEF_OPLOG_CONTENTS1_JPN$

    End Select

    If LenB(Trim$(strLogContentsE$)) > 0 Then
        ' ?çÏ?ÉOãLò^
        intResult% = fncWriteOpLog(DEF_OPLOG_FUNCTION_NAME_ENG$, DEF_OPLOG_FUNCTION_NAME_JPN$, strLogContentsE$, strLogContentsJ$, 0, GetCurrentLoginUserName$, intNowBilingalFlag%)

    Else
        intResult% = -1

    End If

    fncModeChangeOperationLogWrite% = intResult%

End Function

' ÉÅÉjÉÖÅ[ÇÃï\é¶êÿë÷
Private Sub subChangeVisibleMenu(ByVal blnVisible As Boolean)

    ' ÉRÉ}ÉìÉhÉ{É^ÉìÇÃï\é¶ê›íË
    cmdExit.Visible = blnVisible        ' ÇdÇòÇâÇî(Exit)
    
End Sub

' É{É^ÉìÇÃÉAÉNÉZÉXâ¬î€Çê›íËÇ∑ÇÈ
Private Sub Timer1_Timer()
    
    Dim intLp           As Integer
    Dim inLineMode      As Integer
    Dim blnEqChkClockNG As Boolean
    
    ' InLine-Remote
    ' >>> óvåüì¢ >>>
'    If inLineMode = enmInlineMode.eRemote Then
'        cmdInlineMode(0).Enabled = False    ' Remote
'        cmdInlineMode(1).Enabled = True     ' Local
'        lblMSG.Caption = ""
'    End If
'
'    ' InLine-Local
'    If inLineMode <> enmInlineMode.eRemote Then
'        ' Ç∑Ç◊ÇƒÇÃëïíuÇÃInterface Check Clock OKÇ™ïKóv
'        blnEqChkClockNG = False
'        For intLp% = 1 To enmEqNo.enmEqMax
'            If g_typEqPara(intLp%).intLinkMapEqNo% <> 0 Then
'                ' Interface Chceck ClockämîF
'                If Not EqBase(g_typEqPara(intLp%).intLinkMapEqNo%).blnEqBit(enmEqSigNo.eChkClock) Then
'                    blnEqChkClockNG = True
'                    Exit For
'                End If
'            End If
'        Next intLp%
'
'        If Not blnEqChkClockNG Then
'            ' InLine-RemoteÉ{É^ÉìÉAÉNÉZÉXâ¬
'            cmdInlineMode(0).Enabled = True     ' Remote
'            cmdInlineMode(1).Enabled = False    ' Local
'            lblMSG.Caption = ""
'        Else
'            ' InLine-RemoteÉ{É^ÉìÉAÉNÉZÉXïsâ¬
'            cmdInlineMode(0).Enabled = False    ' Remote
'            cmdInlineMode(1).Enabled = False    ' Local
'            lblMSG.Caption = "Need All I/F Check Clock OK"
'        End If
'
'    End If
'
'
'    If MsgSendReqFlg Then
'        ' InLine-RemoteêÿÇËë÷Ç¶óvãÅ
'        g_uReq_ChgInline_Msg.iInlineMode = enmInlineMode.eRemote
'        g_uReq_ChgInline_Msg.uHead.iSeqID = g_MsgClsConnect.MsgCtrl.SeqID
'        Call g_MsgClsConnect.MsgCtrl.SendMsg(g_uReq_ChgInline_Msg, enTaskID.TASKID_PLCREADWRITE)
'        MsgSendReqFlg = False
'    End If
    ' <<< óvåüì¢ <<<
    
End Sub

' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

    Select Case Button.Tag
        Case eTBR_ExitSub               ' ÇdÇòÇâÇî(Exit)
            CMDExit_Click
    End Select

End Sub

Private Sub cmdInlineMode_Click(Index As Integer)
    
    ' >>> óvåüì¢ >>>
'    Dim intResult       As Integer
'    Dim blnEqGlsExist   As Boolean
'    Dim intLp           As Integer
'    Dim intRet          As Integer
'    Dim strMsg          As String
'    Dim strEqName       As String
'
'    If bytInitialized = 0 Or bytOwnChange <> 0 Then Exit Sub
'
'    Select Case Index%
'
'    Case 0                  ' Remote
'        For intLp% = 1 To enmEqNo.enmEqMax
'            If g_typEqPara(intLp%).intLinkMapEqNo% <> 0 Then
'                ' GlassÇÃämîF
'                If 0 < EqData(g_typEqPara(intLp%).intLinkMapEqNo%).lngEqWord&(enmEqDatNo.eGlsCnt) Then
'                    blnEqGlsExist = True
'                    Exit For
'                End If
'            End If
'        Next intLp%
'        If blnEqGlsExist Then
'            ' ämîFâÊñ ï\é¶
'            frmWarning.Show , Me
'        Else
'            g_uReq_ChgInline_Msg.iInlineMode = enmInlineMode.eRemote
'            g_uReq_ChgInline_Msg.uHead.iSeqID = g_MsgClsConnect.MsgCtrl.SeqID
'            Call g_MsgClsConnect.MsgCtrl.SendMsg(g_uReq_ChgInline_Msg, enTaskID.TASKID_PLCREADWRITE)
'        End If
'    Case 1                  ' Local
'        g_uReq_ChgInline_Msg.iInlineMode = enmInlineMode.eLocal
'        g_uReq_ChgInline_Msg.uHead.iSeqID = g_MsgClsConnect.MsgCtrl.SeqID
'        Call g_MsgClsConnect.MsgCtrl.SendMsg(g_uReq_ChgInline_Msg, enTaskID.TASKID_PLCREADWRITE)
'    End Select
'
'
'    ' Glass I/F Log
'    For intLp% = enmEqNo.enmM_PLC To enmEqNo.enmEqMax
'        strEqName$ = fncGetEqName(intLp%)
'        If Trim(strEqName$) <> "" Then
'            If g_uReq_ChgInline_Msg.iInlineMode = enmInlineMode.eRemote Then
'                strMsg$ = "(C > E) In-Line Remote Mode On"
'            Else
'                strMsg$ = "(C > E) In-Line Remote Mode Off"
'            End If
'            Call g_clsGlassIFLog(intLp%).mSetEventLog(strMsg$, False)
'        End If
'    Next intLp%
'
'    ' OpeLogèoóÕ
'    fncModeChangeOperationLogWrite (Index%)
' <<< óvåüì¢ <<<

End Sub

