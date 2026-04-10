VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmModeChange 
   BorderStyle     =   1  '³æ½u©T©w
   Caption         =   "EQUIPMENT MODE CHANGE"
   ClientHeight    =   5055
   ClientLeft      =   3465
   ClientTop       =   1830
   ClientWidth     =   13605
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
   Icon            =   "frmModeChange.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¦Û­q½Õ¦â½L
   ScaleHeight     =   5055
   ScaleWidth      =   13605
   Tag             =   "EquipmentModeChange"
   Begin VB.Timer timRefresh 
      Left            =   45
      Top             =   600
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  '¹ï»ôªí³æ¤W¤è
      Height          =   630
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   13605
      _ExtentX        =   23998
      _ExtentY        =   1111
      ButtonWidth     =   609
      ButtonHeight    =   953
      Appearance      =   1
      _Version        =   393216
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
   Begin VB.CommandButton cmdCancel 
      Caption         =   "CANCEL"
      Height          =   915
      Left            =   5280
      Picture         =   "frmModeChange.frx":08CA
      Style           =   1  '¹Ï¤ù¥~Æ[
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   1980
      Width           =   1335
   End
   Begin VB.Frame fraRFIDMode 
      Caption         =   "In-Port1 RFID Mode"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1995
      Index           =   0
      Left            =   6840
      TabIndex        =   5
      Top             =   3000
      Width           =   3315
      Begin VB.CommandButton cmdLoaderRFIDMode 
         Caption         =   "DISABLE"
         Height          =   915
         Index           =   1
         Left            =   1860
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   15
         Top             =   1020
         Width           =   1335
      End
      Begin VB.CommandButton cmdLoaderRFIDMode 
         Caption         =   "ENABLE"
         Height          =   915
         Index           =   0
         Left            =   120
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   14
         Top             =   1020
         Width           =   1335
      End
      Begin VB.Label lblRFIDInforMode 
         BackColor       =   &H0080FF80&
         BorderStyle     =   1  '³æ½u©T©w
         Caption         =   "Mode Information"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   0
         Left            =   120
         TabIndex        =   17
         Top             =   600
         Width           =   3075
      End
      Begin VB.Label lblRFIDInformation 
         Caption         =   "Information"
         Height          =   315
         Index           =   0
         Left            =   120
         TabIndex        =   6
         Top             =   300
         Width           =   3075
      End
   End
   Begin VB.Frame fraAccessMode 
      Caption         =   "In-Port1 Access Mode"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1995
      Index           =   0
      Left            =   60
      TabIndex        =   3
      Top             =   3000
      Width           =   3315
      Begin VB.CommandButton cmdInAccessMode 
         Caption         =   "AUTO"
         Height          =   915
         Index           =   1
         Left            =   1860
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   13
         Top             =   1020
         Width           =   1335
      End
      Begin VB.CommandButton cmdInAccessMode 
         Caption         =   "MANUAL"
         Height          =   915
         Index           =   0
         Left            =   120
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   12
         Top             =   1020
         Width           =   1335
      End
      Begin VB.Label lblAccessInforMode 
         BackColor       =   &H0080FF80&
         BorderStyle     =   1  '³æ½u©T©w
         Caption         =   "Mode Information"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   0
         Left            =   120
         TabIndex        =   18
         Top             =   600
         Width           =   3075
      End
      Begin VB.Label lblAccessInformation 
         Caption         =   "Information"
         Height          =   315
         Index           =   0
         Left            =   120
         TabIndex        =   4
         Top             =   300
         Width           =   3075
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "E&XIT"
      Height          =   555
      Left            =   60
      TabIndex        =   2
      Top             =   60
      Width           =   1815
   End
   Begin VB.Frame fraHostMode 
      Caption         =   "EAP Port-1 On-Line Mode"
      Height          =   1995
      Index           =   0
      Left            =   60
      TabIndex        =   0
      Top             =   960
      Width           =   6690
      Begin VB.CommandButton cmdHostMode 
         Caption         =   "REMOTE"
         Height          =   915
         Index           =   2
         Left            =   3120
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   10
         Top             =   1020
         Width           =   1335
      End
      Begin VB.CommandButton cmdHostMode 
         Caption         =   "LOCAL"
         Height          =   915
         Index           =   1
         Left            =   1620
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   9
         Top             =   1020
         Width           =   1335
      End
      Begin VB.CommandButton cmdHostMode 
         Caption         =   "OFF-LINE"
         Height          =   915
         Index           =   0
         Left            =   135
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   8
         Top             =   1020
         Width           =   1335
      End
      Begin VB.Label lblHostInformation 
         BackColor       =   &H0080FF80&
         BorderStyle     =   1  '³æ½u©T©w
         Caption         =   "Mode Information"
         Height          =   315
         Index           =   2
         Left            =   120
         TabIndex        =   16
         Top             =   600
         Width           =   6435
      End
      Begin VB.Label lblHostInformation 
         Caption         =   "Information"
         Height          =   315
         Index           =   0
         Left            =   120
         TabIndex        =   1
         Top             =   300
         Width           =   6435
      End
   End
End
Attribute VB_Name = "frmModeChange"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'--------------------------------------------------------------------
'
'       Mode Change Form Module
'
'
'--------------------------------------------------------------------
Option Explicit
'
' ƒƒOƒƒbƒZ[ƒW
Private Const DEF_OPLOG_FUNCTION_NAME_ENG           As String = "MODE CHANGE OPERATION."
Private Const DEF_OPLOG_FUNCTION_NAME_JPN           As String = "MODE CHANGE OPERATION."     ''  "ƒ‚[ƒh•ÏX‘€ì"

Private Const DEF_OPLOG_EQOFFMODE_NAME_ENG          As String = "Equipment Off-Line"
Private Const DEF_OPLOG_EQOFFMODE_NAME_JPN          As String = "Equipment Off-Line"     ''  "‘•’uƒIƒtƒ‰ƒCƒ“"

Private Const DEF_OPLOG_HOSTOFFMODE_NAME_ENG        As String = "Host Off-Line"
Private Const DEF_OPLOG_HOSTOFFMODE_NAME_JPN        As String = "Host Off-Line"    ''  "ƒzƒXƒgƒIƒtƒ‰ƒCƒ“"

Private Const DEF_OPLOG_ATTON_NAME_ENG              As String = "Attempt On-Line"
Private Const DEF_OPLOG_ATTON_NAME_JPN              As String = "Attempt On-Line"    ''  "ƒAƒeƒ“ƒvƒgƒIƒ“ƒ‰ƒCƒ“"

Private Const DEF_OPLOG_ONMODE_NAME_ENG             As String = "On-Line"
Private Const DEF_OPLOG_ONMODE_NAME_JPN             As String = "On-Line"   '''  "ƒIƒ“ƒ‰ƒCƒ“"

Private Const DEF_OPLOG_LOCALMODE_NAME_ENG          As String = "Local"
Private Const DEF_OPLOG_LOCALMODE_NAME_JPN          As String = "Local"    ''  "ƒ[ƒJƒ‹"

Private Const DEF_OPLOG_REMOTEMODE_NAME_ENG         As String = "Remote"
Private Const DEF_OPLOG_REMOTEMODE_NAME_JPN         As String = "Remote"   ''  "ƒŠƒ‚[ƒg"

Private Const DEF_OPLOG_EQOFFBTN_NAME_ENG           As String = "Eq Off"
Private Const DEF_OPLOG_EQOFFBTN_NAME_JPN           As String = "Eq Off"    '''  "‘•’uƒIƒtƒ‰ƒCƒ“"

Private Const DEF_OPLOG_ACCESSMODE_MANUAL_ENG       As String = "MANUAL"
Private Const DEF_OPLOG_ACCESSMODE_MANUAL_JPN       As String = "MANUAL"    ''  "ƒ}ƒjƒ…ƒAƒ‹"

Private Const DEF_OPLOG_ACCESSMODE_AUTO_ENG         As String = "AUTO"
Private Const DEF_OPLOG_ACCESSMODE_AUTO_JPN         As String = "AUTO"    ''  "ƒI[ƒg"

Private Const DEF_OPLOG_USE_ENG                     As String = "ENABLE"
Private Const DEF_OPLOG_USE_JPN                     As String = "ENABLE"      ''  "g—p"

Private Const DEF_OPLOG_UNUSE_ENG                   As String = "DISABLE"
Private Const DEF_OPLOG_UNUSE_JPN                   As String = "DISABLE"    '''   "•sg—p"

' Information(2s–Ú)
Private Const DEF_INFO2_CURMODE_ENG                As String = "Current Mode : "
Private Const DEF_INFO2_CURMODE_JPN                As String = "Current Mode : "    ''  "Œ»İ‚Ìƒ‚[ƒh : "

'Pass Word
Private Const DEFP_MY_PWFUNCNO1 As Integer = 511    ' ƒ_ƒ~[ƒ[ƒhƒCƒ“Às‚Ì‹@”\”Ô†
Private Const DEFP_MY_ACCFUNCNO As Integer = 510
' Ins. 2015/10/01 by Y.Tanabe ***>
Private Const DEFP_MY_ACCFUNCNO2 As Integer = 512   ' Off-Line ¨ On-Line
Private Const DEFP_MY_ACCFUNCNO3 As Integer = 513   ' On-Line  ¨ Off-Line
Private Const DEFP_MY_ACCFUNCNO4 As Integer = 514   ' Local    ¨ Remote
Private Const DEFP_MY_ACCFUNCNO5 As Integer = 515   ' Remote   ¨ Local
' <***

Private Const DEFP_FRAME_INTERVAL As Integer = 75   ' ƒtƒŒ[ƒ€ŠÔŠu

Private WithEvents m_frmPassIn  As frmPasswordInput ' ƒpƒXƒ[ƒh“ü—ÍƒtƒH[ƒ€‚Ö‚ÌQÆ
Attribute m_frmPassIn.VB_VarHelpID = -1

Private bytInitialized          As Byte
Private bytOwnChange            As Byte
Private m_hPassIn               As Integer
Private m_eAuthState            As AuthStateConst   ' ”FØó‘Ôi0:‚Ü‚¾ 1:”FØ’† 2:”FØÏ‚İ)
' ------------------------------------------------------------------------

Private Sub CMDCancel_Click()
    
    Call g_clsSemiControl.EstablishStop&
    
    Call FocusOut
    cmdCancel.Enabled = False
    
    Call DispOnlineStatus
    
End Sub
' ------------------------------------------------------------------------

Private Sub CMDExit_Click()
    
    Unload Me
    
End Sub
' ------------------------------------------------------------------------

' ƒtƒH[ƒJƒX‚ğ‘¼‚Ìƒ{ƒ^ƒ“‚É“¦‚ª‚·
Private Sub FocusOut()

    If CmdExit.Enabled And CmdExit.Visible Then
        CmdExit.SetFocus
    End If
    
End Sub
' ------------------------------------------------------------------------

Private Sub Form_Activate()
    
    Dim intLevel            As Integer
    Dim intResult           As Integer

    If m_eAuthState = AUTH_NONE Then
        
        Me.Enabled = False
        ' PassIn‚ÌV‚µ‚¢ƒnƒ“ƒhƒ‹‚ğæ“¾‚·‚éB
        m_hPassIn = GetNewPassInHandle()
        ' PassInƒtƒH[ƒ€‚Ö‚ÌQÆ‚ğæ“¾‚·‚éB
        Set m_frmPassIn = GetPassInFormInstance(m_hPassIn)
        ' ”FØƒŒƒxƒ‹‚Ìæ“¾
        intLevel% = GetFunctionPasswordLevel(DEFP_MY_PWFUNCNO1)
        ' ƒpƒXƒ[ƒh“ü—Íƒ`ƒFƒbƒN‚ğs‚¤
        intResult% = Password.PasswordCheck(m_hPassIn%, intLevel%)
        
        If intResult% = 0 And intLevel% <> 0 Then
            ' ”FØ’†‚É
            m_eAuthState = AUTH_NOW
        Else
            ' ƒnƒ“ƒhƒ‹‚ÌŠJ•ú
            Call Password.ReleasePassInHandle(m_hPassIn%)
            Set m_frmPassIn = Nothing
            ' ‹­§“I‚É ”FØ¬Œ÷
            m_eAuthState = AUTH_FINISHED
            Me.Enabled = True
        End If
    End If
    '
End Sub
' ------------------------------------------------------------------------

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    
    Call OperationKeyPanelService(KeyCode%, Shift%)
    
    If KeyCode = vbKeyEscape Then
        Call CMDExit_Click
    End If

End Sub
' ------------------------------------------------------------------------

Private Sub Form_Load()
    
    Dim blnVisible          As Boolean
    Dim intHeaderHeight     As Integer
    Dim intHeaderWidth      As Integer
    Dim Ip1                 As Integer
    Dim intResult           As Integer
    Dim intPortMax          As Integer
    '
    ' ƒc[ƒ‹ƒo[‚Ìƒ{ƒ^ƒ“Š„‚è“–‚Ä
    Dim lngArrayIndex()     As Long
    Dim strArrayTag()       As String

    ReDim lngArrayIndex&(1)
    ReDim strArrayTag$(1)
    lngArrayIndex&(0) = eTBR_Separator
    lngArrayIndex&(1) = eTBR_ExitSub
    
    ' ƒc[ƒ‹ƒo[‰Šú‰»
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&, strArrayTag$)
    
    bytOwnChange = 0
    bytInitialized = 0
    intHeaderHeight = Me.Height - Me.ScaleHeight
    intHeaderWidth = Me.Width - Me.ScaleWidth
    
    ' ƒtƒH[ƒ€‰Šú‰»
    Call subFormInit

    intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
    
    With g_typSystemParam.typFunction
        blnVisible = (.intOHTSupport% <> 0)
        For Ip1% = 0 To intPortMax% - 1
            fraAccessMode(Ip1%).Visible = blnVisible
            fraAccessMode(Ip1%).Visible = blnVisible
        Next Ip1%

        blnVisible = (.intRFIDSupport% <> 0)
        For Ip1% = 0 To intPortMax% - 1
            fraRFIDMode(Ip1%).Visible = blnVisible
            fraRFIDMode(Ip1%).Visible = blnVisible
        Next Ip1%

    End With

        Me.Caption = DEF_OPLOG_FUNCTION_NAME_ENG$
        fraHostMode(0).Caption = "HOST On-Line Mode"
        cmdHostMode(0).Caption = UCase(DEF_OPLOG_EQOFFBTN_NAME_ENG$)
        cmdHostMode(1).Caption = UCase(DEF_OPLOG_LOCALMODE_NAME_ENG$)
        cmdHostMode(2).Caption = UCase(DEF_OPLOG_REMOTEMODE_NAME_ENG$)
    Call DispOnlineStatus
    Call DispAccessStatus
    Call DispRFIDStatus
    '
    timRefresh.Interval& = 1000
    timRefresh.Enabled = True
    '
    ' ƒc[ƒ‹ƒo[‚Ìƒ{ƒ^ƒ“Š„‚è“–‚Ä
    If SYS_TOUCH_PANEL_ENABLED Then
        Call subChangeVisibleMenu(False)
    End If

    ' ƒ{ƒ^ƒ“‰æ‘œ‚Ìƒ[ƒh
    ' HOST
    cmdHostMode(0).Picture = LoadPicture(ToolBerBmpData(eTBR_HostOff).strFilename)
    cmdHostMode(1).Picture = LoadPicture(ToolBerBmpData(eTBR_HostLocal).strFilename)
    cmdHostMode(2).Picture = LoadPicture(ToolBerBmpData(eTBR_HostRemote).strFilename)
    cmdCancel.Picture = LoadPicture(ToolBerBmpData(eTBR_Cancel).strFilename)
    
    Call CenterMovetoForm(Me)
    Call TopSetWindow(Me)
    '
    bytInitialized = 1
    m_eAuthState = AUTH_NONE
    '
End Sub
' ------------------------------------------------------------------------

Private Sub Form_Unload(Cancel As Integer)
    
    m_eAuthState = AUTH_NONE

End Sub
' ------------------------------------------------------------------------

Private Sub m_frmPassIn_AuthTerminate(intResult As PasswordAuthResultConst)

    ' ƒnƒ“ƒhƒ‹‚ÌŠJ•ú
    Call Password.ReleasePassInHandle(m_hPassIn%)
    Set m_frmPassIn = Nothing
    
    Select Case intResult
        Case PASS_AUTH_OK, PASS_AUTH_SUPERUSER

            ' ”FØ¬Œ÷
            m_eAuthState = AUTH_FINISHED
            '
            ' •\¦
            Me.Enabled = True
            If Me.Visible Then
                ' Å‘O–Ê‚É•\¦‚·‚é
                 Me.SetFocus
            End If
        Case Else

            ' –¢”FØó‘Ô
            m_eAuthState = AUTH_NONE
    
            Unload Me

    End Select

End Sub
' ------------------------------------------------------------------------

Public Sub DispOnlineStatus()
    
    Dim blnHostEnable       As Boolean
    Dim enmOpe              As E_SessionOperateStatus
    Dim enmLine             As E_HostLineStatus
    Dim enmCtrl             As E_HostControlStatus
    Dim enmConnect          As E_SessionConnectStatus
    Dim enmSelect           As E_SessionSelectStatus
    
    If Not (g_clsSemiControl.SessionCtrl Is Nothing) Then
        enmConnect = g_clsSemiControl.SessionCtrl.Status_Connect
        enmSelect = g_clsSemiControl.SessionCtrl.Status_Selected
        If (enmConnect = eSCS_Connected) And (enmSelect = eSSS_Select) Then
            enmOpe = g_clsSemiControl.SessionCtrl.Status_Operate
            enmLine = g_clsSemiControl.Status_HostLine
            enmCtrl = g_clsSemiControl.Status_HostCtrl
            
            If enmLine = E_HostLineStatus.ehls_EqOffLine Then
                
                ' ‘•’uƒIƒtƒ‰ƒCƒ“ƒ‚[ƒh’†
                fraHostMode(0).Enabled = True
                lblHostInformation(2).Enabled = True
                lblHostInformation(2).Caption = UCase(DEF_INFO2_CURMODE_ENG$) & UCase(DEF_OPLOG_EQOFFMODE_NAME_ENG$)
                cmdHostMode(0).Enabled = False
                cmdHostMode(1).Enabled = True
                GoSub fncCheckRemoteEnabled
                cmdHostMode(2).Enabled = blnHostEnable
                cmdCancel.Enabled = False
                lblHostInformation(0).Caption = "Please select the changed mode."
                
            ElseIf enmLine = E_HostLineStatus.ehls_HostOffLine Then
                
                ' HOSTƒIƒtƒ‰ƒCƒ“ƒ‚[ƒh’†
                fraHostMode(0).Enabled = True
                lblHostInformation(2).Enabled = True
                lblHostInformation(2).Caption = UCase(DEF_INFO2_CURMODE_ENG$) & UCase(DEF_OPLOG_HOSTOFFMODE_NAME_ENG$)
                cmdHostMode(0).Enabled = True
                cmdHostMode(1).Enabled = False
                cmdHostMode(2).Enabled = False
                cmdCancel.Enabled = False
                lblHostInformation(0).Caption = "Please select the changed mode."
                
            ElseIf enmLine = E_HostLineStatus.ehls_AttemptOnLine Then
                
                ' AttemptƒIƒ“ƒ‰ƒCƒ“ƒ‚[ƒh’†
                fraHostMode(0).Enabled = True
                lblHostInformation(2).Enabled = True
                lblHostInformation(2).Caption = UCase(DEF_INFO2_CURMODE_ENG$) & UCase(DEF_OPLOG_ATTON_NAME_ENG$)
                cmdHostMode(0).Enabled = False
                cmdHostMode(1).Enabled = True
                GoSub fncCheckRemoteEnabled
                cmdHostMode(2).Enabled = blnHostEnable
                cmdCancel.Enabled = False
                lblHostInformation(0).Caption = "Please select the changed mode."
                
            ElseIf enmLine = E_HostLineStatus.ehls_AttemptChange Then
                
                ' ƒ‚[ƒh•ÏX’†
                fraHostMode(0).Enabled = False
                lblHostInformation(2).Enabled = False
                lblHostInformation(2).Caption = UCase(DEF_INFO2_CURMODE_ENG$)
                cmdHostMode(0).Enabled = False
                cmdHostMode(1).Enabled = False
                cmdHostMode(2).Enabled = False
                cmdCancel.Enabled = True
                lblHostInformation(0).Caption = "HOST Mode Under shift."
                
            Else
                ' µİ×²İ
                If enmCtrl = E_HostControlStatus.ehcs_ModeLocal Then
                    
                    ' ƒ[ƒJƒ‹ƒ‚[ƒh’†
                    fraHostMode(0).Enabled = True
                    lblHostInformation(2).Enabled = True
                    lblHostInformation(2).Caption = UCase(DEF_INFO2_CURMODE_ENG$) & UCase(DEF_OPLOG_LOCALMODE_NAME_ENG$)
                    cmdHostMode(0).Enabled = True
                    cmdHostMode(1).Enabled = False
                    GoSub fncCheckRemoteEnabled
                    cmdHostMode(2).Enabled = blnHostEnable
                    cmdCancel.Enabled = False
                    lblHostInformation(0).Caption = "Please select the changed mode."
                    
                ElseIf enmCtrl = E_HostControlStatus.ehcs_ModeRemote Then
                    
                    ' ƒŠƒ‚[ƒgƒ‚[ƒh’†
                    fraHostMode(0).Enabled = True
                    lblHostInformation(2).Enabled = True
                    lblHostInformation(2).Caption = UCase(DEF_INFO2_CURMODE_ENG$) & UCase(DEF_OPLOG_REMOTEMODE_NAME_ENG$)
                    cmdHostMode(0).Enabled = True
                    cmdHostMode(1).Enabled = True
                    cmdHostMode(2).Enabled = False
                    cmdCancel.Enabled = False
                    lblHostInformation(0).Caption = "Please select the changed mode."
                    
                Else
                    
                    ' ƒ‚[ƒh•ÏX’†
                    fraHostMode(0).Enabled = False
                    lblHostInformation(2).Enabled = False
                    lblHostInformation(2).Caption = UCase(DEF_INFO2_CURMODE_ENG$)
                    cmdHostMode(0).Enabled = False
                    cmdHostMode(1).Enabled = False
                    cmdHostMode(2).Enabled = False
                    cmdCancel.Enabled = True
                    lblHostInformation(0).Caption = "HOST Mode Under shift."
                    
                End If
            End If
        
        ' ƒ‚[ƒh•ÏX•s‰Â
        Else
            fraHostMode(0).Enabled = False
            lblHostInformation(2).Enabled = False
            lblHostInformation(2).Caption = UCase(DEF_INFO2_CURMODE_ENG$)
            cmdHostMode(0).Enabled = False
            cmdHostMode(1).Enabled = False
            cmdHostMode(2).Enabled = False
            cmdCancel.Enabled = False
            lblHostInformation(0).Caption = "Can not change host mode."
        End If
    End If
    
Exit Sub

fncCheckRemoteEnabled:

    If g_blnDataLink And (g_blnPosDataFlag And fncCheckRemoteEnabled()) Then
        blnHostEnable = True
    Else
        blnHostEnable = False
    End If
    
Return

End Sub
' ------------------------------------------------------------------------

Public Sub DispAccessStatus()

    Dim intPortNo           As Integer
    Dim intCount            As Integer
    Dim Lp1                 As Integer

    If g_typSystemParam.typFunction.intOHTSupport% = 0 Then Exit Sub

    For Lp1% = 1 To g_typSystemParam.typWaferMax.intPortCount%
        
        intPortNo% = g_typSystemParam.typLoadPort(Lp1%).intPortNum%
        
        ' ƒRƒ}?ƒhƒ{ƒ^?—p
        intCount% = (intPortNo% - 1) * 2
    
        ' On-Line/Off-Line‚ÉŠÖŒW‚È‚­•ÏX‰Â”\‚Æ‚·‚é
        ' ƒ|[ƒg—\–ñ?‹y‚ÑOHT‚Æ‚Ì’ÊM?‚Í•ÏX•s‰Â‚Æ‚·‚éB
        If Get_OHTArrive(intPortNo%) Or Get_PortReserveState(intPortNo%) = E_PortReserveState.Reserved Then
            
            'Œ»İ?[ƒhˆÚs•s‰Â
            bytOwnChange = 1
            fraAccessMode(intPortNo% - 1).Enabled = False           ''' true martin 20170722
            lblAccessInforMode(intPortNo% - 1).Enabled = False        ''' true martin  20170722
            cmdInAccessMode(intCount%).Enabled = False            ''' true martin  20170722
            cmdInAccessMode(intCount% + 1).Enabled = False            ''' true  martin 20170722

                lblAccessInformation(intPortNo% - 1).Caption = "Can't change mode now."            '''   martin 20170722  "Please select mode."
            
            lblAccessInformation(intPortNo% - 1).ForeColor = vbRed            '''   martin 20170722 vbBlack
            
            ' ‰æ–Ê•\¦
            If Get_AccessModeState(intPortNo%) = E_AccessModeState.AccessModeAuto Then
                lblAccessInforMode(intPortNo% - 1).Caption = UCase(DEF_INFO2_CURMODE_ENG) & UCase(DEF_OPLOG_ACCESSMODE_AUTO_ENG)
            Else
                lblAccessInforMode(intPortNo% - 1).Caption = UCase(DEF_INFO2_CURMODE_ENG) & UCase(DEF_OPLOG_ACCESSMODE_MANUAL_ENG)
            End If

            bytOwnChange = 0
        Else
            
            'Œ»İ?[ƒh•ÏX‰Â”\
            bytOwnChange = 1
            fraAccessMode(intPortNo% - 1).Enabled = True
            lblAccessInforMode(intPortNo% - 1).Enabled = True

            If Get_AccessModeState(intPortNo%) = E_AccessModeState.AccessModeAuto Then
                cmdInAccessMode(intCount%).Enabled = True
                cmdInAccessMode(intCount% + 1).Enabled = False
                lblAccessInforMode(intPortNo% - 1).Caption = UCase(DEF_INFO2_CURMODE_ENG) & UCase(DEF_OPLOG_ACCESSMODE_AUTO_ENG)
            Else
                cmdInAccessMode(intCount%).Enabled = False
                cmdInAccessMode(intCount% + 1).Enabled = True
                lblAccessInforMode(intPortNo% - 1).Caption = UCase(DEF_INFO2_CURMODE_ENG) & UCase(DEF_OPLOG_ACCESSMODE_MANUAL_ENG)
            End If
            
            lblAccessInformation(intPortNo% - 1).Caption = "Please select mode."
                            
            lblAccessInformation(intPortNo% - 1).ForeColor = vbBlack
            
            bytOwnChange = 0
        
        End If
    
    Next Lp1%
    
End Sub














' ------------------------------------------------------------------------









Public Sub DispRFIDStatus()
    
    Dim intPortNo           As Integer
    Dim intCount            As Integer
    Dim Lp1                 As Integer
    
    Dim lngRFIDStatus       As Long
    
    If g_typSystemParam.typFunction.intRFIDSupport% = 0 Then Exit Sub
    
    For Lp1% = 1 To g_typSystemParam.typWaferMax.intPortCount%
    
        intPortNo% = g_typSystemParam.typLoadPort(Lp1%).intPortNum%
    
        ' ƒRƒ}ƒ“ƒhƒ{ƒ^ƒ“—p•Ï”
        intCount% = (intPortNo% - 1) * 2
        
        ' Port
        
        ' Rep. 2015/10/01 by Y.Tanabe ***> ƒLƒƒƒŠƒA”À“üˆ—’†‚Ì‚İ•ÏX•s‰Â‚Æ‚·‚é
        'If Get_PortCarrierOn(intPortNo%) <> 0 Or Get_MIC(intPortNo%) Then
        If Get_MIC(intPortNo%) Then
        ' <***
            
            'Œ»İƒ‚[ƒhˆÚs•s‰Â
            fraRFIDMode(intPortNo% - 1).Enabled = False
            lblRFIDInforMode(intPortNo% - 1).Enabled = False
            cmdLoaderRFIDMode(intCount%).Enabled = False
            cmdLoaderRFIDMode(intCount% + 1).Enabled = False
            
                lblRFIDInformation(intPortNo% - 1).Caption = "Can't change mode now."
            lblRFIDInformation(intPortNo% - 1).ForeColor = vbRed
            '
            ' ‰æ–Ê•\¦
            If Get_RFIDState(intPortNo%) = E_RFIDState.Use Then
                lblRFIDInforMode(intPortNo% - 1).Caption = UCase(DEF_INFO2_CURMODE_ENG) & UCase(DEF_OPLOG_USE_ENG)
            Else
                lblRFIDInforMode(intPortNo% - 1).Caption = UCase(DEF_INFO2_CURMODE_ENG) & UCase(DEF_OPLOG_UNUSE_ENG)
            End If
        
        Else
            'Œ»İƒ‚[ƒh•ÏX‰Â”\
            fraRFIDMode(intPortNo% - 1).Enabled = True
            lblRFIDInforMode(intPortNo% - 1).Enabled = True
            If Get_RFIDState(intPortNo%) = E_RFIDState.Unuse Then
                cmdLoaderRFIDMode(intCount%).Enabled = True
                cmdLoaderRFIDMode(intCount% + 1).Enabled = False
                lblRFIDInforMode(intPortNo% - 1).Caption = UCase(DEF_INFO2_CURMODE_ENG) & UCase(DEF_OPLOG_UNUSE_ENG)
            Else
                cmdLoaderRFIDMode(intCount%).Enabled = False
                cmdLoaderRFIDMode(intCount% + 1).Enabled = True
                lblRFIDInforMode(intPortNo% - 1).Caption = UCase(DEF_INFO2_CURMODE_ENG) & UCase(DEF_OPLOG_USE_ENG)
            End If
            
                lblRFIDInformation(intPortNo% - 1).Caption = "Please select mode."
            lblRFIDInformation(intPortNo% - 1).ForeColor = vbBlack
        
        End If

    Next Lp1%
   
End Sub
' ------------------------------------------------------------------------

Private Sub optHostMode_GotFocus(Index As Integer)
    Call FocusOut
End Sub
' ------------------------------------------------------------------------

' ƒƒjƒ…[‚Ì•\¦Ø‘Ö
Private Sub subChangeVisibleMenu(ByVal blnVisible As Boolean)

    ' ƒRƒ}ƒ“ƒhƒ{ƒ^ƒ“‚Ì•\¦İ’è
    CmdExit.Visible = blnVisible        ' ‚d‚˜‚‰‚”(Exit)
    
End Sub
' ------------------------------------------------------------------------

Private Sub timRefresh_Timer()

    ' •\¦XV
    Call DispOnlineStatus
    Call DispAccessStatus
    Call DispRFIDStatus

End Sub

'
' ƒc[ƒ‹ƒo[‚Ìƒ{ƒ^ƒ“Š„‚è“–‚Ä
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

    Select Case Button.Tag
        Case eTBR_ExitSub               ' ‚d‚˜‚‰‚”(Exit)
            Call CMDExit_Click
        Case eTBR_Cancel                 ' ƒLƒƒƒ“ƒZƒ‹(Cancel)
            Call CMDCancel_Click
    End Select

End Sub
' ------------------------------------------------------------------------

Private Sub cmdInAccessMode_Click(Index As Integer)

    Dim intAns      As Integer
    Dim strOpLogEn  As String
    Dim strOpLogJp  As String
    
    If bytInitialized = 0 Or bytOwnChange <> 0 Then Exit Sub

    If CheckExecutable(DEFP_MY_ACCFUNCNO%) <> True Then
        Exit Sub
    End If
    
    ' ƒIƒyƒŒ[ƒ^‘€ìƒCƒxƒ“ƒg•ñ
    Call SetHostEvent_OperatorCmd(E_OperatorCmd.AccessModeChg)

    Select Case Index%
    Case 0      ' Port-1 Manual Change
        'steven 20170816 top
'        Call SetAccessModeChange(E_PortNum.Port1, False)
        g_blnChangeMode(E_PortNum.Port1) = False
        g_blnSetAscMode(E_PortNum.Port1) = True
        'steven 20170816 down
        strOpLogEn$ = "Change to Port1 Access Mode Manual"
        strOpLogJp$ = "Change to Port1 Access Mode Manual"    '''"Port1 ƒAƒNƒZƒXƒ‚[ƒh ƒ}ƒjƒ…ƒAƒ‹‚ÖˆÚs"
    
    Case 1      ' Port-1 Auto Change
        'steven 20170816 top
'        Call SetAccessModeChange(E_PortNum.Port1, True)
        g_blnChangeMode(E_PortNum.Port1) = True
        g_blnSetAscMode(E_PortNum.Port1) = True
        'steven 20170816 down
        strOpLogEn$ = "Change to Port1 Access Mode Auto"
        strOpLogJp$ = "Change to Port1 Access Mode Auto"     ''''"Port1 ƒAƒNƒZƒXƒ‚[ƒh ƒI[ƒg‚ÖˆÚs"
    
    Case 2      ' Port-2 Manual Change
        'steven 20170816 top
'        Call SetAccessModeChange(E_PortNum.Port2, False)
        g_blnChangeMode(E_PortNum.Port2) = False
        g_blnSetAscMode(E_PortNum.Port2) = True
        'steven 20170816 down
        strOpLogEn$ = "Change to Port2 Access Mode Manual"
        strOpLogJp$ = "Change to Port2 Access Mode Manual"     ''''"Port2 ƒAƒNƒZƒXƒ‚[ƒh ƒ}ƒjƒ…ƒAƒ‹‚ÖˆÚs"
    
    Case 3      ' Port-2 Auto Change
        'steven 20170816 top
'        Call SetAccessModeChange(E_PortNum.Port2, True)
        g_blnChangeMode(E_PortNum.Port2) = True
        g_blnSetAscMode(E_PortNum.Port2) = True
        'steven 20170816 down
        strOpLogEn$ = "Change to Port2 Access Mode Auto"
        strOpLogJp$ = "Change to Port2 Access Mode Auto"      '''"Port2 ƒAƒNƒZƒXƒ‚[ƒh ƒI[ƒg‚ÖˆÚs"
    
    Case 4      ' Port-3 Manual Change
        'steven 20170816 top
'        Call SetAccessModeChange(E_PortNum.Port3, False)
        g_blnChangeMode(E_PortNum.Port3) = False
        g_blnSetAscMode(E_PortNum.Port3) = True
        'steven 20170816 down
        strOpLogEn$ = "Change to Port3 Access Mode Manual"
        strOpLogJp$ = "Change to Port3 Access Mode Manual"     ''''"Port3 ƒAƒNƒZƒXƒ‚[ƒh ƒ}ƒjƒ…ƒAƒ‹‚ÖˆÚs"
    
    Case 5      ' Port-3 Auto Change
        'steven 20170816 top
'        Call SetAccessModeChange(E_PortNum.Port3, True)
        g_blnChangeMode(E_PortNum.Port3) = True
        g_blnSetAscMode(E_PortNum.Port3) = True
        'steven 20170816 down
        strOpLogEn$ = "Change to Port3 Access Mode Auto"
        strOpLogJp$ = "Change to Port3 Access Mode Auto"      '''''"Port3 ƒAƒNƒZƒXƒ‚[ƒh ƒI[ƒg‚ÖˆÚs"
    
    Case 6      ' Port-4 Manual Change
        'steven 20170816 top
'        Call SetAccessModeChange(E_PortNum.Port4, False)
        g_blnChangeMode(E_PortNum.Port4) = False
        g_blnSetAscMode(E_PortNum.Port4) = True
        'steven 20170816 down
        strOpLogEn$ = "Change to Port4 Access Mode Manual"
        strOpLogJp$ = "Change to Port4 Access Mode Manual"    '''''"Port4 ƒAƒNƒZƒXƒ‚[ƒh ƒ}ƒjƒ…ƒAƒ‹‚ÖˆÚs"
    
    Case 7      ' Port-4 Auto Change
        'steven 20170816 top
'        Call SetAccessModeChange(E_PortNum.Port4, True)
        g_blnChangeMode(E_PortNum.Port4) = True
        g_blnSetAscMode(E_PortNum.Port4) = True
        'steven 20170816 down
        strOpLogEn$ = "Change to Port4 Access Mode Auto"
        strOpLogJp$ = "Change to Port4 Access Mode Auto"      ''''"Port4 ƒAƒNƒZƒXƒ‚[ƒh ƒI[ƒg‚ÖˆÚs"
        
    Case 8      ' Port-5 Manual Change
        'steven 20170816 top
'        Call SetAccessModeChange(E_PortNum.Port5, False)
        g_blnChangeMode(E_PortNum.Port5) = False
        g_blnSetAscMode(E_PortNum.Port5) = True
        'steven 20170816 down
        strOpLogEn$ = "Change to Port5 Access Mode Manual"
        strOpLogJp$ = "Change to Port5 Access Mode Manual"    ''''"Port4 ƒAƒNƒZƒXƒ‚[ƒh ƒ}ƒjƒ…ƒAƒ‹‚ÖˆÚs"
    
    Case 9      ' Port-5 Auto Change
        'steven 20170816 top
'        Call SetAccessModeChange(E_PortNum.Port5, True)
        g_blnChangeMode(E_PortNum.Port5) = True
        g_blnSetAscMode(E_PortNum.Port5) = True
        'steven 20170816 down
        strOpLogEn$ = "Change to Port5 Access Mode Auto"
        strOpLogJp$ = "Change to Port5 Access Mode Auto"     '''"Port4 ƒAƒNƒZƒXƒ‚[ƒh ƒI[ƒg‚ÖˆÚs"
        
    Case 10      ' Port-6 Manual Change
        'steven 20170816 top
'        Call SetAccessModeChange(E_PortNum.Port6, False)
        g_blnChangeMode(E_PortNum.Port6) = False
        g_blnSetAscMode(E_PortNum.Port6) = True
        'steven 20170816 down
        strOpLogEn$ = "Change to Port6 Access Mode Manual"
        strOpLogJp$ = "Change to Port6 Access Mode Manual"     ''''"Port6 ƒAƒNƒZƒXƒ‚[ƒh ƒ}ƒjƒ…ƒAƒ‹‚ÖˆÚs"
    
    Case 11     ' Port-6 Auto Change
        'steven 20170816 top
'        Call SetAccessModeChange(E_PortNum.Port6, True)
        g_blnChangeMode(E_PortNum.Port6) = True
        g_blnSetAscMode(E_PortNum.Port6) = True
        'steven 20170816 down
        strOpLogEn$ = "Change to Port6 Access Mode Auto"
        strOpLogJp$ = "Change to Port6 Access Mode Auto"     '''''"Port6 ƒAƒNƒZƒXƒ‚[ƒh ƒI[ƒg‚ÖˆÚs"
    
    End Select
    
    ' OpeLog
    intAns% = fncWriteOpLog("Access mode changed", "Access mode changed", _
                            strOpLogEn$, strOpLogJp$, _
                            "0", GetCurrentLoginUserName$, intNowBilingalFlag%)


End Sub
' ------------------------------------------------------------------------

Private Sub cmdHostMode_Click(Index As Integer)
    
    Dim intResult   As Integer
    Dim intAns      As Integer
    Dim lngRet      As Long
    Dim strLog      As String
    Dim strDesc     As String
    Dim strOpLogEn  As String
    Dim strOpLogJp  As String
    Dim pList       As New StringListClass
    
    strLog$ = "cmdHostMode_Click"
    If bytInitialized = 0 Or bytOwnChange <> 0 Then Exit Sub
    
    If CheckExecutable(DEFP_MY_ACCFUNCNO%) <> True Then
        Exit Sub
    End If
        
    Select Case Index%
    ' Off-Line
    Case 0
        ' Ins. 2015/10/01 by Y.Tanabe ***>
        ' Off-Line‚Ö‚ÌˆÚsŒ ŒÀ‚ª‚ ‚é‚©”»’è‚·‚é
        If CheckExecutable(DEFP_MY_ACCFUNCNO3%) <> True Then
            Exit Sub
        End If
        ' <***
    
        ' Del. 2016/03/21 by Y.Tanabe ***>
        'If IsHostSupport() Then
        '    ' µİ×²İ¨‘•’uµÌ×²İ‚Ì‚Ì‚İ•ñ‚·‚é‚æ‚¤‚É‚·‚é
        '    If g_clsSemiControl.Status_HostLine = E_HostLineStatus.ehls_OnLine Then
        '        ' ƒIƒyƒŒ[ƒ^‘€ìƒCƒxƒ“ƒg•ñ
        '        Call SetHostEvent_OperatorCmd(E_OperatorCmd.HostModeChg)
        '    End If
        'End If
        ' <***
        
        ' Del. 2016/03/21 by Y.Tanabe ***>
        'g_clsSemiControl.SessionCtrl.Status_LineMode% = 0
        ' <***
        Call g_clsSemiControl.SetOnlineMode(ehls_EqOffLine)
        
        strOpLogEn$ = "Change to off-line mode"
        strOpLogJp$ = "Change to off-line mode"      ''"ƒIƒtƒ‰ƒCƒ“ƒ‚[ƒh‚ÖˆÚs"
        If lngRet& < 0 Then
            ' log
            strDesc$ = ""
        End If
        
    ' On-Line Local
    Case 1
                    
        If g_clsSemiControl.Status_HostLine = E_HostLineStatus.ehls_EqOffLine Then
            ' Ins. 2015/10/01 by Y.Tanabe ***>
            ' On-Line‚Ö‚ÌˆÚsŒ ŒÀ‚ª‚ ‚é‚©”»’è‚·‚é
            If CheckExecutable(DEFP_MY_ACCFUNCNO2) <> True Then
                Exit Sub
            End If
            ' <***
        
            ' Equipment Off-Line ¨ On-Line Local
            g_clsSemiControl.SessionCtrl.Status_LineMode% = 1
            Call g_clsSemiControl.SetOnlineMode(ehls_AttemptOnLine)
            Call g_clsSemiControl.zsubControlState(False, True)       ' ƒRƒ“ƒgƒ[ƒ‹ó‘ÔŠÇ—
        
        ElseIf g_clsSemiControl.Status_HostLine = E_HostLineStatus.ehls_OnLine And _
            g_clsSemiControl.Status_HostCtrl = E_HostControlStatus.ehcs_ModeRemote Then
            
            ' Ins. 2015/10/01 by Y.Tanabe ***>
            ' Local‚Ö‚ÌˆÚsŒ ŒÀ‚ª‚ ‚é‚©”»’è‚·‚é
            If CheckExecutable(DEFP_MY_ACCFUNCNO5) <> True Then
                Exit Sub
            End If
            ' <***
            
            ' Remote ¨ Local
            Call g_clsSemiControl.SetControlMode(ehcs_ModeLocal)
            
        End If
        
        strOpLogEn$ = "Change to on-line local mode"
        strOpLogJp$ = "Change to on-line local mode"
        If lngRet& < 0 Then
            ' log
            strDesc$ = ""
        End If
        
        ' Del. 2016/03/21 by Y.Tanabe ***>
        '' ƒIƒyƒŒ[ƒ^‘€ìƒCƒxƒ“ƒg•ñ
        'Call SetHostEvent_OperatorCmd(E_OperatorCmd.HostModeChg)
        ' <***
        
    ' On-Line Remote
    Case 2
                    
        If g_clsSemiControl.Status_HostLine = E_HostLineStatus.ehls_EqOffLine Then
        
            ' Ins. 2015/10/01 by Y.Tanabe ***>
            ' On-Line‚Ö‚ÌˆÚsŒ ŒÀ‚ª‚ ‚é‚©”»’è‚·‚é
            If CheckExecutable(DEFP_MY_ACCFUNCNO2) <> True Then
                Exit Sub
            End If
            ' <***
            
            ' Equipment Off-Line ¨ On-Line Remote
            g_clsSemiControl.SessionCtrl.Status_LineMode% = 1
            Call g_clsSemiControl.SetOnlineMode(ehls_AttemptOnLine)
            Call g_clsSemiControl.zsubControlState(True, True)        ' ƒRƒ“ƒgƒ[ƒ‹ó‘ÔŠÇ—
        
        ElseIf g_clsSemiControl.Status_HostLine = E_HostLineStatus.ehls_OnLine And _
            g_clsSemiControl.Status_HostCtrl = E_HostControlStatus.ehcs_ModeLocal Then
            
            ' Ins. 2015/10/01 by Y.Tanabe ***>
            ' Remote‚Ö‚ÌˆÚsŒ ŒÀ‚ª‚ ‚é‚©”»’è‚·‚é
            If CheckExecutable(DEFP_MY_ACCFUNCNO4) <> True Then
                Exit Sub
            End If
            ' <***
            
            ' Local ¨ Remote
            Call g_clsSemiControl.SetControlMode(ehcs_ModeRemote)
            
        End If
        strOpLogEn$ = "Change to on-line remote mode"
        strOpLogJp$ = "Change to on-line remote mode"
        If lngRet& < 0 Then
            ' log
            strDesc$ = ""
        End If
            
    End Select
    
    If IsHostSupport() Then
        ' ƒIƒyƒŒ[ƒ^‘€ìƒCƒxƒ“ƒg•ñ
        Call SetHostEvent_OperatorCmd(E_OperatorCmd.HostModeChg)
    
        ' ƒRƒ“ƒgƒ[ƒ‹ó‘Ô•Ï‰»ƒCƒxƒ“ƒg•ñ
        Call Check_ControlState
    End If
    
    Call DispOnlineStatus
    
    ' OpeLog
                   
    intAns% = fncWriteOpLog("Line mode changed", "Line mode changed", _
                            strOpLogEn$, strOpLogJp$, _
                            "0", GetCurrentLoginUserName$, intNowBilingalFlag%)
                            
                            
End Sub
' ------------------------------------------------------------------------

Private Sub cmdLoaderRFIDMode_Click(Index As Integer)
    
    Dim intAns          As Integer
    Dim intPortNum      As Integer
    Dim blnEnable       As Boolean
    Dim strOpLogEn      As String
    Dim strOpLogJp      As String
    
    If bytInitialized = 0 Or bytOwnChange <> 0 Then Exit Sub

    If CheckExecutable(DEFP_MY_ACCFUNCNO%) <> True Then
        Exit Sub
    End If

    Select Case Index%
    Case 0      ' Port-1 Enable Change
        Call SetRFIDModeChange(E_PortNum.Port1, True)
        strOpLogEn$ = "Change to Port1 RFID Enable"
        strOpLogJp$ = "Change to Port1 RFID Enable"    ''''"Port1 RFID g—p‚ÖˆÚs"

    Case 1      ' Port-1 Disable Change
        Call SetRFIDModeChange(E_PortNum.Port1, False)
        strOpLogEn$ = "Change to Port1 RFID Disable"
        strOpLogJp$ = "Change to Port1 RFID Disable"     ''''"Port1 RFID –¢g—p‚ÖˆÚs"

    Case 2      ' Port-2 Enable Change
        Call SetRFIDModeChange(E_PortNum.Port2, True)
        strOpLogEn$ = "Change to Port2 RFID Enable"
        strOpLogJp$ = "Change to Port2 RFID Enable"     ''''"Port2 RFID g—p‚ÖˆÚs"

    Case 3      ' Port-2 Disable Change
        Call SetRFIDModeChange(E_PortNum.Port2, False)
        strOpLogEn$ = "Change to Port2 RFID Disable"
        strOpLogJp$ = "Change to Port2 RFID Disable"    ''''"Port2 RFID –¢g—p‚ÖˆÚs"

    Case 4      ' Port-3 Enable Change
        Call SetRFIDModeChange(E_PortNum.Port3, True)
        strOpLogEn$ = "Change to Port3 RFID Enable"
        strOpLogJp$ = "Change to Port3 RFID Enable"   ''''' "Port3 RFID g—p‚ÖˆÚs"

    Case 5      ' Port-3 Disable Change
        Call SetRFIDModeChange(E_PortNum.Port3, False)
        strOpLogEn$ = "Change to Port3 RFID Disable"
        strOpLogJp$ = "Change to Port3 RFID Disable"     ''''"Port3 RFID –¢g—p‚ÖˆÚs"

    Case 6      ' Port-4 Enable Change
        Call SetRFIDModeChange(E_PortNum.Port4, True)
        strOpLogEn$ = "Change to Port4 RFID Enable"
        strOpLogJp$ = "Change to Port4 RFID Enable"     ''''"Port4 RFID g—p‚ÖˆÚs"

    Case 7      ' Port-4 Disable Change
        Call SetRFIDModeChange(E_PortNum.Port4, False)
        strOpLogEn$ = "Change to Port4 RFID Disable"
        strOpLogJp$ = "Change to Port4 RFID Disable"    '''''"Port4 RFID –¢g—p‚ÖˆÚs"

    Case 8      ' Port-5 Enable Change
        Call SetRFIDModeChange(E_PortNum.Port5, True)
        strOpLogEn$ = "Change to Port5 RFID Use"
        strOpLogJp$ = "Change to Port5 RFID Use"      ''''''"Port5 RFID g—p‚ÖˆÚs"

    Case 9      ' Port-5 Disable Change
        Call SetRFIDModeChange(E_PortNum.Port5, False)
        strOpLogEn$ = "Change to Port5 RFID Disable"
        strOpLogJp$ = "Change to Port5 RFID Disable"     ''''"Port5 RFID –¢g—p‚ÖˆÚs"

    Case 10     ' Port-6 Enable Change
        Call SetRFIDModeChange(E_PortNum.Port6, True)
        strOpLogEn$ = "Change to Port6 RFID Enable"
        strOpLogJp$ = "Change to Port6 RFID Enable"      ''''''"Port6 RFID g—p‚ÖˆÚs"

    Case 11     ' Port-6 Disable Change
        Call SetRFIDModeChange(E_PortNum.Port6, False)
        strOpLogEn$ = "Change to Port6 RFID Disable"
        strOpLogJp$ = "Change to Port6 RFID Disable"     '''''"Port6 RFID –¢g—p‚ÖˆÚs"

    End Select

    ' OpeLog
    intAns% = fncWriteOpLog("RFID mode changed", "RFID mode changed", strOpLogEn$, strOpLogJp$, _
                            "0", GetCurrentLoginUserName$, intNowBilingalFlag%)

    
End Sub
' ------------------------------------------------------------------------

' ƒtƒH[ƒ€‚Ì‰Šú‰»
Private Sub subFormInit()
    
    Dim intCount        As Integer
    Dim intUseNumber    As Integer
    Dim intUnUseNumber  As Integer
    Dim intLoopCount    As Integer
    Dim intPrevCount    As Integer
    Dim intPortMax      As Integer
    Dim intHeaderHeight As Integer
    Dim intHeaderWidth  As Integer
    Dim intPosKind      As Integer

    intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
    For intLoopCount% = 0 To intPortMax% - 1
        
        ' •Ï”‰Šú‰»
        intPrevCount% = intLoopCount% - 1
        intUseNumber% = intLoopCount% * 2
        intUnUseNumber% = intLoopCount% * 2 + 1
        
        intPosKind% = g_typSystemParam.typLoadPort(intLoopCount% + 1).intPosKind%
        
        If 0 < intLoopCount% Then
            
            ' ƒtƒŒ[ƒ€’Ç‰Á (Access Mode)
            Load fraAccessMode(intLoopCount%)
            ' ‚Q—ñ‚¸‚Â”z’u‚·‚é
            If intLoopCount% Mod 2 = 0 Then
                Call subAdjCtrlTopPos(fraAccessMode(intLoopCount%), fraAccessMode(intPrevCount% - 1))
            Else
                Call subAdjCtrlPos(fraAccessMode(intLoopCount%), fraAccessMode(intPrevCount%))
            End If
            ' ƒ^ƒCƒgƒ‹ƒ‰ƒxƒ‹’Ç‰Á
            Load lblAccessInformation(intLoopCount%)
            Call subAdjCtrlPos(lblAccessInformation(intLoopCount%), _
                               lblAccessInformation(0), fraAccessMode(intLoopCount%))
            Load lblAccessInforMode(intLoopCount%)
            Call subAdjCtrlPos(lblAccessInforMode(intLoopCount%), _
                               lblAccessInforMode(1), fraAccessMode(intLoopCount%))
            ' ‚n‚jƒ{ƒ^ƒ“’Ç‰Á
            Load cmdInAccessMode(intUseNumber%)
            Call subAdjCtrlPos(cmdInAccessMode(intUseNumber%), _
                               cmdInAccessMode(0), fraAccessMode(intLoopCount%))
            Load cmdInAccessMode(intUnUseNumber%)
            Call subAdjCtrlPos(cmdInAccessMode(intUnUseNumber%), _
                               cmdInAccessMode(1), fraAccessMode(intLoopCount%))
            
            ' ƒtƒŒ[ƒ€’Ç‰Á (RFID Mode)
            Load fraRFIDMode(intLoopCount%)
            ' ‚Q—ñ‚¸‚Â”z’u‚·‚é
            If intLoopCount% Mod 2 = 0 Then
                Call subAdjCtrlTopPos(fraRFIDMode(intLoopCount%), fraRFIDMode(intPrevCount% - 1))
            Else
                Call subAdjCtrlPos(fraRFIDMode(intLoopCount%), fraRFIDMode(intPrevCount%))
            End If
            ' ƒ^ƒCƒgƒ‹ƒ‰ƒxƒ‹’Ç‰Á
            Load lblRFIDInformation(intLoopCount%)
            Call subAdjCtrlPos(lblRFIDInformation(intLoopCount%), _
                               lblRFIDInformation(0), fraRFIDMode(intLoopCount%))
            Load lblRFIDInforMode(intLoopCount%)
            Call subAdjCtrlPos(lblRFIDInforMode(intLoopCount%), _
                               lblRFIDInforMode(1), fraRFIDMode(intLoopCount%))
            ' ‚n‚jƒ{ƒ^ƒ“’Ç‰Á
            Load cmdLoaderRFIDMode(intUseNumber%)
            Call subAdjCtrlPos(cmdLoaderRFIDMode(intUseNumber%), _
                               cmdLoaderRFIDMode(0), fraRFIDMode(intLoopCount%))
            Load cmdLoaderRFIDMode(intUnUseNumber%)
            Call subAdjCtrlPos(cmdLoaderRFIDMode(intUnUseNumber%), _
                               cmdLoaderRFIDMode(1), fraRFIDMode(intLoopCount%))
            
                fraAccessMode(intLoopCount%).Caption = Get_PortName(intPosKind%) & " Access Mode(OHT)"     ''' martin 20170721    & " Access Mode"
                fraRFIDMode(intLoopCount%).Caption = Get_PortName(intPosKind%) & " RFID Mode"
                cmdInAccessMode(intUnUseNumber%).Caption = UCase(DEF_OPLOG_ACCESSMODE_AUTO_ENG)
                cmdLoaderRFIDMode(intUnUseNumber%).Caption = UCase(DEF_OPLOG_UNUSE_ENG)
            '
            ' ƒ{ƒ^ƒ“‰æ‘œ/ƒ`ƒbƒvƒeƒLƒXƒg/ƒLƒƒƒvƒVƒ‡ƒ“‚Ìİ’è (UnUse Only)
            cmdInAccessMode(intUnUseNumber%).Picture = LoadPicture(ToolBerBmpData(eTBR_Auto).strFilename)
            cmdInAccessMode(intUnUseNumber%).ToolTipText = ToolBerBmpData(eTBR_Auto).strText
            cmdLoaderRFIDMode(intUnUseNumber%).Picture = LoadPicture(ToolBerBmpData(eTBR_UnUse).strFilename)
            cmdLoaderRFIDMode(intUnUseNumber%).ToolTipText = ToolBerBmpData(eTBR_UnUse).strText
        Else
            ' Index0 ‚ÌƒRƒ“ƒgƒ[ƒ‹İ’è
                Me.Caption = DEF_OPLOG_FUNCTION_NAME_ENG$
                fraAccessMode(0).Caption = Get_PortName(intPosKind%) & " Access Mode(OHT)"                   ''' martin 20170721    & " Access Mode"
                fraRFIDMode(0).Caption = Get_PortName(intPosKind%) & " RFID Mode"
                cmdInAccessMode(intUseNumber%).Caption = UCase(DEF_OPLOG_ACCESSMODE_MANUAL_ENG)
                cmdInAccessMode(intUnUseNumber%).Caption = UCase(DEF_OPLOG_ACCESSMODE_AUTO_ENG)
                cmdLoaderRFIDMode(intUseNumber%).Caption = UCase(DEF_OPLOG_USE_ENG)
                cmdLoaderRFIDMode(intUnUseNumber%).Caption = UCase(DEF_OPLOG_UNUSE_ENG)
            
            
            ' ƒ{ƒ^ƒ“‰æ‘œ/ƒ`ƒbƒvƒeƒLƒXƒg‚Ìƒ[ƒh (Use/UnUse)
            ' InPort Access
            cmdInAccessMode(intUseNumber%).Picture = LoadPicture(ToolBerBmpData(eTBR_Manual).strFilename)
            cmdInAccessMode(intUseNumber%).ToolTipText = ToolBerBmpData(eTBR_Manual).strText
            cmdInAccessMode(intUnUseNumber%).Picture = LoadPicture(ToolBerBmpData(eTBR_Auto).strFilename)
            cmdInAccessMode(intUnUseNumber%).ToolTipText = ToolBerBmpData(eTBR_Auto).strText
            ' RFID
            cmdLoaderRFIDMode(intUseNumber%).Picture = LoadPicture(ToolBerBmpData(eTBR_Use).strFilename)
            cmdLoaderRFIDMode(intUseNumber%).ToolTipText = ToolBerBmpData(eTBR_Use).strText
            cmdLoaderRFIDMode(intUnUseNumber%).Picture = LoadPicture(ToolBerBmpData(eTBR_UnUse).strFilename)
            cmdLoaderRFIDMode(intUnUseNumber%).ToolTipText = ToolBerBmpData(eTBR_UnUse).strText
            With g_typSystemParam.typFunction
                If .intOHTSupport% = 0 And .intRFIDSupport% = 1 Then
                    fraRFIDMode(0).Left = fraAccessMode(0).Left
                    fraRFIDMode(0).Top = fraAccessMode(0).Top
                End If
            End With
            
        End If
        
    Next intLoopCount%
    
    ' ƒtƒH[ƒ€ƒTƒCƒY‚ÌC³
    intCount% = intPortMax% / 2
    intHeaderWidth = Me.Width - Me.ScaleWidth
    intHeaderHeight% = Me.Height - Me.ScaleHeight
    With g_typSystemParam.typFunction
        If .intOHTSupport = 1 Or .intRFIDSupport% = 1 Then
            Me.Height = fraAccessMode(0).Top + (fraAccessMode(0).Height + DEFP_FRAME_INTERVAL) * intCount% + intHeaderHeight%
        Else
            Me.Height = fraHostMode(0).Top + fraHostMode(0).Height + intHeaderHeight% + DEFP_FRAME_INTERVAL
        End If
        
        If .intOHTSupport = 0 Or .intRFIDSupport% = 0 Then
            Me.Width = fraHostMode(0).Left + fraHostMode(0).Width + intHeaderWidth + DEFP_FRAME_INTERVAL
        End If
            
    End With
    
End Sub
' -----------------------------------------------------------------------

' ƒRƒ“ƒgƒ[ƒ‹ˆÊ’u‚ÌC³ƒ‚ƒWƒ…[ƒ‹ (‰¡•ûŒü‚É•À‚×‚éƒo[ƒWƒ‡ƒ“)
' ˆø”  FctrSetControl FˆÊ’u‚ğC³‚³‚¹‚éƒRƒ“ƒgƒ[ƒ‹
'       FctrRefControl FˆÊ’uC³‚ÉQÆ‚·‚éƒRƒ“ƒgƒ[ƒ‹
'       FctrBaseControlFƒRƒ“ƒeƒi•ÏX‚ÌˆÚ“®æƒx[ƒXƒRƒ“ƒgƒ[ƒ‹
Private Sub subAdjCtrlPos(ByVal ctrSetControl As Control, _
                          ByVal ctrRefControl As Control, _
                 Optional ByVal ctrBaseControl As Control = Nothing)

    With ctrSetControl
        
        If ctrBaseControl Is Nothing Then
            ' ƒRƒ“ƒeƒi‚ğ•ÏX‚µ‚È‚¢
            .Left = ctrRefControl.Left + ctrRefControl.Width + DEFP_FRAME_INTERVAL
        Else
            ' ƒRƒ“ƒeƒi‚ğ•ÏX‚·‚é
            Set .Container = ctrBaseControl
            .Left = ctrRefControl.Left
        End If
        .Top = ctrRefControl.Top
        .Height = ctrRefControl.Height
        .Width = ctrRefControl.Width
        .Visible = True
    End With

End Sub
' -----------------------------------------------------------------------

' ƒRƒ“ƒgƒ[ƒ‹ˆÊ’u‚ÌC³ƒ‚ƒWƒ…[ƒ‹ (c•ûŒü‚É•À‚×‚éƒo[ƒWƒ‡ƒ“)
' ˆø”  FctrSetControl FˆÊ’u‚ğC³‚³‚¹‚éƒRƒ“ƒgƒ[ƒ‹
'       FctrRefControl FˆÊ’uC³‚ÉQÆ‚·‚éƒRƒ“ƒgƒ[ƒ‹
'       FctrBaseControlFƒRƒ“ƒeƒi•ÏX‚ÌˆÚ“®æƒx[ƒXƒRƒ“ƒgƒ[ƒ‹
Private Sub subAdjCtrlTopPos(ByVal ctrSetControl As Control, _
                          ByVal ctrRefControl As Control, _
                 Optional ByVal ctrBaseControl As Control = Nothing)

    With ctrSetControl
        
        If ctrBaseControl Is Nothing Then
            ' ƒRƒ“ƒeƒi‚ğ•ÏX‚µ‚È‚¢
            .Top = ctrRefControl.Top + ctrRefControl.Height + DEFP_FRAME_INTERVAL
        Else
            ' ƒRƒ“ƒeƒi‚ğ•ÏX‚·‚é
            Set .Container = ctrBaseControl
            .Top = ctrRefControl.Top
        End If
        .Left = ctrRefControl.Left
        .Height = ctrRefControl.Height
        .Width = ctrRefControl.Width
        .Visible = True
    End With

End Sub
' -----------------------------------------------------------------------


