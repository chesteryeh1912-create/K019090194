VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmStationInfo 
   BorderStyle     =   3  '¬˘Ωu©T©wπÔ∏‹§Ë∂Ù
   Caption         =   "Station Information"
   ClientHeight    =   6990
   ClientLeft      =   1650
   ClientTop       =   2100
   ClientWidth     =   7440
   ControlBox      =   0   'False
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   6990
   ScaleWidth      =   7440
   Tag             =   "StationInfoForm"
   Begin VB.Timer tmrMain 
      Enabled         =   0   'False
      Left            =   0
      Top             =   0
   End
   Begin VB.Frame Frame1 
      Height          =   4935
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   7215
      Begin VB.Label lblFrameID 
         Alignment       =   2  '∏m§§πÔªÙ
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '≥ÊΩu©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2235
         TabIndex        =   20
         Top             =   1260
         Width           =   4695
      End
      Begin VB.Label lblTitole03 
         Caption         =   "Frame ID"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   135
         TabIndex        =   19
         Top             =   1260
         Width           =   1995
      End
      Begin VB.Label lblPJID 
         Alignment       =   2  '∏m§§πÔªÙ
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '≥ÊΩu©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2235
         TabIndex        =   18
         Top             =   760
         Width           =   4695
      End
      Begin VB.Label lblTitole02 
         Caption         =   "Process Job ID"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   135
         TabIndex        =   17
         Top             =   760
         Width           =   1995
      End
      Begin VB.Label lblLotID 
         Alignment       =   2  '∏m§§πÔªÙ
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '≥ÊΩu©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2220
         TabIndex        =   16
         Top             =   255
         Width           =   4695
      End
      Begin VB.Label lblTitole01 
         Caption         =   "Control Job ID"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   135
         TabIndex        =   15
         Top             =   240
         Width           =   1995
      End
      Begin VB.Label lblQRCode 
         Alignment       =   2  '∏m§§πÔªÙ
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '≥ÊΩu©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2235
         TabIndex        =   14
         Top             =   2265
         Width           =   4695
      End
      Begin VB.Label lblTitole06 
         Caption         =   "QR Code"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   135
         TabIndex        =   13
         Top             =   2250
         Width           =   1995
      End
      Begin VB.Label lblCasNo 
         Alignment       =   2  '∏m§§πÔªÙ
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '≥ÊΩu©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2235
         TabIndex        =   12
         Top             =   3285
         Width           =   495
      End
      Begin VB.Label lblTitole08 
         Caption         =   "Carrier No."
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   135
         TabIndex        =   11
         Top             =   3285
         Width           =   1995
      End
      Begin VB.Label lblRecipeID 
         Alignment       =   2  '∏m§§πÔªÙ
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '≥ÊΩu©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2235
         TabIndex        =   9
         Top             =   2760
         Width           =   4695
      End
      Begin VB.Label lblTitole07 
         Caption         =   "Recipe ID"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   135
         TabIndex        =   8
         Top             =   2760
         Width           =   1995
      End
      Begin VB.Label lblTitole09 
         Caption         =   "State"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   135
         TabIndex        =   7
         Top             =   3810
         Width           =   1995
      End
      Begin VB.Label lblTitole4 
         Caption         =   "Slot No."
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4110
         TabIndex        =   6
         Top             =   3285
         Width           =   1335
      End
      Begin VB.Label lblTitole04 
         Caption         =   "Wafer ID"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   135
         TabIndex        =   5
         Top             =   1755
         Width           =   1995
      End
      Begin VB.Label lblWaferID 
         Alignment       =   2  '∏m§§πÔªÙ
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '≥ÊΩu©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2235
         TabIndex        =   4
         Top             =   1755
         Width           =   4695
      End
      Begin VB.Label lblSlot 
         Alignment       =   2  '∏m§§πÔªÙ
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '≥ÊΩu©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   5520
         TabIndex        =   3
         Top             =   3285
         Width           =   495
      End
      Begin VB.Label lblState 
         Alignment       =   2  '∏m§§πÔªÙ
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '≥ÊΩu©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2235
         TabIndex        =   2
         Top             =   3810
         Width           =   4695
      End
   End
   Begin Threed.SSPanel lblStation 
      Height          =   555
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7215
      _Version        =   65536
      _ExtentX        =   12726
      _ExtentY        =   979
      _StockProps     =   15
      Caption         =   "Transfer Robot(Upper Hand)"
      ForeColor       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   15.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   2
      BorderWidth     =   2
      BevelInner      =   1
      Font3D          =   4
   End
   Begin Threed.SSCommand Command_OK 
      Height          =   915
      Left            =   3053
      TabIndex        =   10
      Tag             =   "StationInfoForm"
      Top             =   5910
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1614
      _StockProps     =   78
      Caption         =   "OK"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Font3D          =   2
      AutoSize        =   1
   End
End
Attribute VB_Name = "frmStationInfo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ÉEÉFÉnÅ[îçó£ëïíu
'
'           [ frmStationInfo ]
'
'
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit

Private Const DEF_FONT_BOLD         As Integer = True
Private Const DEF_FONT_NAME         As String = "Courier New"  '''''   "ÇlÇr ÉSÉVÉbÉN"
Private Const DEF_FONT_SIZE         As Integer = 12

Private Const FORM_CAPTION_E        As String = "Station Information"
Private Const FORM_CAPTION_J        As String = "Station Information"   ''   "ÉXÉeÅ[ÉVÉáÉìèÓïÒ"

Private Const CMD_OK_E              As String = "OK"
Private Const CMD_OK_J              As String = "OK"

'============================================================================
' ïœêîêÈåæ
'============================================================================
Private m_intSelectStage                As Integer  ' åªç›ëIëíÜÇÃÉXÉeÅ[ÉW
Private m_intCasSlot                    As Integer


Private Sub Command_OK_Click()

    ' É^ÉCÉ}Å[èIóπ
    tmrMain.Enabled = False
    'é©ï™ÇÉAÉìÉçÅ[ÉhÇµÇ‹Ç∑ÅB
    Unload Me

End Sub
'----------------------------------------------------------------------------

'
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)

    If KeyCode = vbKeyEscape Then
        Call Command_OK_Click
    End If
End Sub
'----------------------------------------------------------------------------

' É_ÉCÉAÉçÉOÇï\é¶Ç∑ÇÈ
Public Sub ShowDialog(ByVal intStationPos As Integer)

    m_intSelectStage = intStationPos - frmMonitorMain.uiWfrGls1.LBound

    Command_OK.FontName = DEF_FONT_NAME$
    Command_OK.FontSize = DEF_FONT_SIZE%
    Command_OK.FontBold = DEF_FONT_BOLD%

    ' ÉtÉHÅ[ÉÄèâä˙âª
    Call subInitForm

    ' ÉtÉHÅ[ÉÄà íuê›íË
    Call CenterMovetoForm(Me)

    ' ÉtÉHÅ[ÉÄç≈ëOñ ï\é¶
    Call TopSetWindow(Me)

    ' ÉtÉHÅ[ÉJÉXÇÃê›íË
    Command_OK.SetFocus

End Sub
'----------------------------------------------------------------------------

Private Sub Form_Initialize()

    m_intSelectStage = 0

End Sub
'----------------------------------------------------------------------------

' ÉtÉHÅ[ÉÄÉçÅ[Éh
Private Sub Form_Load()

    ' É^ÉCÉ}Å[äJén
    tmrMain.Interval = 500
    tmrMain.Enabled = True

End Sub
'----------------------------------------------------------------------------

' ÉtÉHÅ[ÉÄèâä˙âª
Private Sub subInitForm()
'    Dim intStatus As Integer
    
    ' BMPÉçÅ[Éh
    Command_OK.Picture = LoadPicture(ToolBerBmpData(eTBR_Ok).strFilename)

        Me.Caption = FORM_CAPTION_E
        Command_OK.Caption = CMD_OK_E
    ' Configï\é¶
    Call subConfigDisplay
    Command_OK.ToolTipText = Command_OK.Caption
End Sub
'----------------------------------------------------------------------------

' ÉtÉHÅ[ÉÄÉNÉçÅ[ÉY
Public Sub subWindowClose()

    Call Command_OK_Click

End Sub
'----------------------------------------------------------------------------

' Configï\é¶
Private Sub subConfigDisplay()
    Dim intStatus           As Integer
    Dim intBatNo            As Integer
    Dim intWaferSlot        As Integer
    Dim intCasNo            As Integer
    Dim lngPlcAddr          As Long
    Dim lngBackColor        As Long
    Dim strStatus           As String
    Dim intMax              As Integer
        
    intStatus% = GetStageProcStatus(m_intSelectStage%)          ' Ω√∞¿ΩïœëJ
    intCasNo% = GetStageLDCarrierNumber(m_intSelectStage%)      ' ∂æØƒî‘çÜ
    intWaferSlot% = GetStageLDSlotNumber(m_intSelectStage%)     ' Ω€Øƒî‘çÜ
    intBatNo% = GetStageBatchNumber(m_intSelectStage%)          ' ∂æØƒòAî‘(1Å`99)
    
    ' Stationï\é¶
    lblStation.Caption = GetStageName(m_intSelectStage%)
    
    If 0 < intBatNo% And intBatNo% <= MDEF_BAT_MAX% Then

        lblLotID.Caption = g_typBatData(intBatNo%).strConrolJobID$
    
        If 0 < intWaferSlot% And intWaferSlot% <= 25 Then
            lblFrameID.Caption = g_typBatData(intBatNo%).typWafer(intWaferSlot%).strFrameID$
            lblWaferID.Caption = g_typBatData(intBatNo%).typWafer(intWaferSlot%).strWaferID$
            lblQRCode.Caption = g_typBatData(intBatNo%).typWafer(intWaferSlot%).strQRCode$
            lblRecipeID.Caption = g_typBatData(intBatNo%).typWafer(intWaferSlot%).strRecipeID$
            lblPJID.Caption = g_typBatData(intBatNo%).typWafer(intWaferSlot%).strPRJobID$
        Else
            lblQRCode.Caption = "------------------"
            lblRecipeID.Caption = "------------------"
            lblPJID.Caption = "------------------"
            lblFrameID.Caption = "------------------"
        End If
    Else
        lblLotID.Caption = "------------------"
        lblPJID.Caption = "------------------"
        lblFrameID.Caption = "------------------"
        lblWaferID.Caption = "------------------"
        lblQRCode.Caption = "------------------"
        lblRecipeID.Caption = "------------------"
    End If
    
    ' ∂æØƒî‘çÜÇÃîÕàÕ¡™Ø∏
    If intCasNo% < 1 Or 2 < intCasNo% Then
        lblCasNo.Caption = "--"
    Else
        lblCasNo.Caption = Format$(intCasNo%, "00")
    End If
    
    ' Ω€ØƒNo.(Wafer)
    If 0 < intWaferSlot% And intWaferSlot% <= 25 Then
        lblSlot.Caption = Format$(intWaferSlot%, "00")
    Else
        lblSlot.Caption = "--"
    End If

    ' Ω√∞¿Ωï\é¶
    strStatus$ = GetStageStatusName(m_intSelectStage%)
    lngBackColor& = GetStageStatusBackColor(m_intSelectStage%)
    lblState.Caption = strStatus$
    lblState.BackColor = lngBackColor&

    ' ï\é¶ÉfÅ[É^ãLâØ
    m_intCasSlot% = intCasNo% * 100 + intWaferSlot%

End Sub
'----------------------------------------------------------------------------

Private Sub tmrMain_Timer()
    
    Dim blnFlag             As Boolean
    Dim intLp               As Integer
    Dim intCasNum           As Integer
    Dim intSlotNum          As Integer
    Dim intStageMax         As Integer
    
    ' ∂æØƒ/Ω€ØƒNo.
    intCasNum% = GetStageLDCarrierNumber(m_intSelectStage%)
    intSlotNum% = GetStageLDSlotNumber(m_intSelectStage%)
    
    blnFlag = False
    If m_intCasSlot% <> 0 Then
    
        ' ëIëÇµÇΩà íuÇÃèÓïÒÇï\é¶Ç∑ÇÈ
        If m_intCasSlot% = (intCasNum% * 100 + intSlotNum%) Then
            Call subConfigDisplay
            
        ' ëIëÇµÇΩà íuÇ©ÇÁÉLÉÉÉäÉAÇ™à⁄ìÆÇµÇΩèÍçá
        Else
            intStageMax% = g_typSystemParam.typWaferMax.intStageMax%
            For intLp% = 0 To intStageMax% - 1
                ' à⁄ìÆêÊÇÃà íuÇåüçıÇ∑ÇÈ
                intCasNum% = GetStageLDCarrierNumber(CLng(intLp%))
                intSlotNum% = GetStageLDSlotNumber(CLng(intLp%))
                If m_intCasSlot% = (intCasNum% * 100 + intSlotNum%) Then
                    m_intSelectStage = intLp%
                    Call subConfigDisplay
                    blnFlag = True
                    Exit For
                End If
            Next intLp%
    
            ' äÓî¬Ç™å©Ç¬Ç©ÇÁÇ»Ç©Ç¡ÇΩ
            If Not blnFlag Then
                m_intCasSlot% = 0
                Call Unload(Me)
            End If

        End If
    End If
End Sub
'----------------------------------------------------------------------------

