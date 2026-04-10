VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmExitMonitor 
   BorderStyle     =   3  '¬˘Ωu©T©wπÔ∏‹§Ë∂Ù
   Caption         =   "EXIT MONITOR"
   ClientHeight    =   1635
   ClientLeft      =   2595
   ClientTop       =   2565
   ClientWidth     =   6270
   ControlBox      =   0   'False
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   1635
   ScaleWidth      =   6270
   Tag             =   "ExitMonitorForm"
   Visible         =   0   'False
   Begin VB.CommandButton HideCancelButton 
      Appearance      =   0  '•≠≠±
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   195
      Left            =   10920
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   8280
      Width           =   855
   End
   Begin Threed.SSPanel MessagePanel 
      Height          =   555
      Left            =   120
      TabIndex        =   3
      Top             =   60
      Width           =   6075
      _Version        =   65536
      _ExtentX        =   10716
      _ExtentY        =   979
      _StockProps     =   15
      Caption         =   "Do You Exit Monitor System?"
      ForeColor       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   2
      BorderWidth     =   2
      BevelOuter      =   1
      BevelInner      =   1
      Font3D          =   4
   End
   Begin Threed.SSCommand CancelButton 
      Height          =   915
      Left            =   3855
      TabIndex        =   2
      Top             =   660
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1614
      _StockProps     =   78
      Caption         =   "CANCEL"
      ForeColor       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Font3D          =   2
      Outline         =   0   'False
   End
   Begin Threed.SSCommand ExitButton 
      Height          =   915
      Left            =   1425
      TabIndex        =   1
      Top             =   660
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1614
      _StockProps     =   78
      Caption         =   "EXIT"
      ForeColor       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Font3D          =   2
      Outline         =   0   'False
   End
   Begin Threed.SSCommand SpCmd 
      Height          =   435
      Left            =   1200
      TabIndex        =   4
      Top             =   1650
      Width           =   3080
      _Version        =   65536
      _ExtentX        =   5433
      _ExtentY        =   767
      _StockProps     =   78
      Caption         =   "Monitor stop and no shutdown"
      ForeColor       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Font3D          =   1
      Outline         =   0   'False
   End
   Begin Threed.SSCommand ShutDownButton 
      Height          =   915
      Left            =   1680
      TabIndex        =   5
      Top             =   660
      Visible         =   0   'False
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1614
      _StockProps     =   78
      Caption         =   "SHUTDOWN"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSCommand RebootButton 
      Height          =   915
      Left            =   3240
      TabIndex        =   6
      Top             =   660
      Visible         =   0   'False
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1614
      _StockProps     =   78
      Caption         =   "REBOOT"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
End
Attribute VB_Name = "frmExitMonitor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ÉEÉFÉnÅ[îçó£ëïíu
'
'           [ frmExitMonitor ]
'
'
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit

' *** PasswordîFèÿóp
Private Const DEFP_MY_PWFUNCNO  As Integer = 101        ' ÉÇÉjÉ^èIóπÇÃã@î\î‘çÜ

Private WithEvents m_frmPassIn  As frmPasswordInput
Attribute m_frmPassIn.VB_VarHelpID = -1
                                                        ' ÉpÉXÉèÅ[Éhì¸óÕÉtÉHÅ[ÉÄÇ÷ÇÃéQè∆
Private m_hPassIn               As Integer
Private m_intAuthState          As Integer              ' îFèÿèÛë‘Åi0:Ç‹Çæ 1:îFèÿíÜ 2:îFèÿçœÇ›)


Private Sub CancelButton_Click()

    ' ÉLÉÉÉìÉZÉã
    Unload Me

End Sub

Private Sub ExitButton_Click()

    ' ïœêîêÈåæ
    Dim intResult As Integer

    ' ÉÇÉjÉ^èIóπâÊñ ï\é¶
    intResult = SysExitMonitor%(0, False, SYS_DEBUG_FLAG)

End Sub

Private Sub Form_Activate()

    ' ïœêîêÈåæ
    Dim intLevel        As Integer
    Dim intResult       As Integer

    If m_intAuthState = AUTH_NONE Then

        Me.Enabled = False
        ' PassInÇÃêVÇµÇ¢ÉnÉìÉhÉãÇéÊìæÇ∑ÇÈÅB
        m_hPassIn = GetNewPassInHandle()
        ' PassInÉtÉHÅ[ÉÄÇ÷ÇÃéQè∆ÇéÊìæÇ∑ÇÈÅB
        Set m_frmPassIn = GetPassInFormInstance(m_hPassIn)
        ' îFèÿÉåÉxÉãÇÃéÊìæ
        intLevel% = GetFunctionPasswordLevel(DEFP_MY_PWFUNCNO%)
        ' ÉpÉXÉèÅ[Éhì¸óÕÉ`ÉFÉbÉNÇçsÇ§
        intResult% = Password.PasswordCheck(m_hPassIn%, intLevel%, , , , Me)

        If intResult% = 0 Then
            If m_intAuthState = AUTH_NONE Then      ' îFèÿíÜÇ…
                m_intAuthState = AUTH_NOW
            End If
        Else
            Call m_frmPassIn_AuthTerminate(PASS_AUTH_NG)
        End If
    End If

End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)

End Sub

' ÉtÉHÅ[ÉÄÉçÅ[Éh
Private Sub Form_Load()

    ' ïœêîêÈåæ
    Dim I1 As Integer


    Me.Caption = "System Exit"
    CancelButton.Caption = "Cancel"
    ExitButton.Caption = "Exit"
    ShutDownButton.Caption = "Shutdown"
    RebootButton.Caption = "Reboot"
        
    MessagePanel.Caption = "Do You Exit Monitor System?"


    CancelButton.Picture = LoadPicture(ToolBerBmpData(eTBR_Cancel).strFileName)
    CancelButton.ToolTipText = ToolBerBmpData(eTBR_Cancel).strText
    ExitButton.Picture = LoadPicture(ToolBerBmpData(eTBR_ExitMain).strFileName)
    ExitButton.ToolTipText = ToolBerBmpData(eTBR_ExitMain).strText
    ShutDownButton.Picture = LoadPicture(ToolBerBmpData(eTBR_Shutdown).strFileName)
    ShutDownButton.ToolTipText = ToolBerBmpData(eTBR_Shutdown).strText
    RebootButton.Picture = LoadPicture(ToolBerBmpData(eTBR_Reboot).strFileName)
    RebootButton.ToolTipText = ToolBerBmpData(eTBR_Reboot).strText

    ' MassagePanel
    MessagePanel.ForeColor = MessagePanel.BackColor

    ' ExitButton
    ExitButton.Enabled = False
    SpCmd.Visible = False
    ShutDownButton.Enabled = False
    RebootButton.Enabled = False

    Call CenterMovetoForm(Me)
    Call TopSetWindow(Me)

    ' îFèÿÇ‹Çæ
    m_intAuthState = AUTH_NONE

End Sub

Private Sub HideCancelButton_Click()

    ' ÉtÉHÅ[ÉÄÉAÉìÉçÅ[Éh
    Unload Me

End Sub

Private Sub RebootButton_Click()
    
    Dim intResult As Integer

    ' ÉÇÉjÉ^èIóπâÊñ ï\é¶
    intResult = SysExitMonitor%(2, False, SYS_DEBUG_FLAG)
    
End Sub

Private Sub ShutDownButton_Click()
    
    Dim intResult As Integer

    ' ÉÇÉjÉ^èIóπâÊñ ï\é¶
    intResult = SysExitMonitor%(1, False, SYS_DEBUG_FLAG)
    
End Sub

' ÉXÉyÉVÉÉÉãÉÇÅ[Éh
Private Sub SpCmd_Click()

    Dim intResult As Integer

    ' OSÉVÉÉÉbÉgÉ_ÉEÉìÇµÇ»Ç¢ ÉÇÉjÉ^ÉVÉÉÉbÉgÉ_ÉEÉì
    intResult = SysExitMonitor%(0, False, True)

End Sub

Private Sub m_frmPassIn_AuthTerminate(intResult As PasswordAuthResultConst)

    'ÉnÉìÉhÉãÇÃäJï˙
    Call Password.ReleasePassInHandle(m_hPassIn)
    Set m_frmPassIn = Nothing

    Me.Enabled = True

    Select Case intResult
        Case PASS_AUTH_NG
            m_intAuthState = AUTH_NONE
            'èIóπÇ∑ÇÈ
            Unload Me
            Exit Sub
        Case PASS_AUTH_OK
            m_intAuthState = AUTH_FINISHED

            'É{É^ÉìÇÃóLå¯âª
            ExitButton.Enabled = True
            ShutDownButton.Enabled = True
            RebootButton.Enabled = True
            ExitButton.SetFocus
            MessagePanel.ForeColor = RGB(0, 0, 0)

        Case PASS_AUTH_SUPERUSER
            m_intAuthState = AUTH_FINISHED

            'É{É^ÉìÇÃóLå¯âª
            ExitButton.Enabled = True
            ShutDownButton.Enabled = True
            RebootButton.Enabled = True
            ExitButton.SetFocus
            MessagePanel.ForeColor = RGB(0, 0, 0)

            SpCmd.Visible = True
            Me.Height = Me.Height + 600

    End Select

End Sub
