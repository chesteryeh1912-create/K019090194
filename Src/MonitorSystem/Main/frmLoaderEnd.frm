VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmLoaderEnd 
   BorderStyle     =   3  '¬˘Ωu©T©wπÔ∏‹§Ë∂Ù
   Caption         =   "LoadPortEnd"
   ClientHeight    =   3495
   ClientLeft      =   1650
   ClientTop       =   2100
   ClientWidth     =   7455
   ControlBox      =   0   'False
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   3495
   ScaleWidth      =   7455
   Tag             =   "LoaderEndForm"
   Begin VB.Frame Frame1 
      Height          =   2655
      Left            =   120
      TabIndex        =   2
      Top             =   720
      Width           =   7215
      Begin Threed.SSCommand Command_OK 
         Height          =   915
         Left            =   2880
         TabIndex        =   3
         Tag             =   "LoaderEndForm"
         Top             =   1560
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
      Begin VB.Label lblMsg 
         BackStyle       =   0  '≥z©˙
         Caption         =   "Please remove a load port cassette."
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
         Index           =   1
         Left            =   240
         TabIndex        =   5
         Top             =   720
         Width           =   6735
      End
      Begin VB.Label lblMsg 
         BackStyle       =   0  '≥z©˙
         Caption         =   "---"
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
         Index           =   0
         Left            =   240
         TabIndex        =   4
         Top             =   240
         Width           =   6735
      End
   End
   Begin VB.CommandButton DummyCmdCancel 
      Appearance      =   0  '•≠≠±
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   555
      Left            =   2940
      TabIndex        =   0
      Top             =   5820
      Width           =   1035
   End
   Begin Threed.SSPanel MessagePanel 
      Height          =   555
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   7215
      _Version        =   65536
      _ExtentX        =   12726
      _ExtentY        =   979
      _StockProps     =   15
      Caption         =   "Loader MOR"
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
End
Attribute VB_Name = "frmLoaderEnd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ÉEÉFÉnÅ[îçó£ëïíu
'
'           [ frmLoaderEnd ]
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
Private Const DEF_FONT_NAME         As String = "Courier New"    ''' "ÇlÇr ÉSÉVÉbÉN"
Private Const DEF_FONT_SIZE         As Integer = 12

Private Const FORM_CAPTION_E        As String = "LoadPortEnd"
Private Const FORM_CAPTION_J        As String = "LoadPortEnd"      '' "ÉçÅ[ÉhÉ|Å[ÉgäÆóπ"

Private Const FORM_TITLE_E          As String = "Load port completed"
Private Const FORM_TITLE_J          As String = "Load port completed"   '''  "ÉçÅ[ÉhÉ|Å[ÉgäÆóπ"

Private Const FORM_MSG1_E           As String = ""
Private Const FORM_MSG1_J           As String = ""

Private Const FORM_MSG2_E           As String = "Please remove a load port cassette."
Private Const FORM_MSG2_J           As String = "Please remove a load port cassette."    ''' "ÉçÅ[ÉhÉ|Å[ÉgÉJÉZÉbÉgÇéÊÇËèoÇµÇƒâ∫Ç≥Ç¢ÅB"

Private Const CMD_OK_E              As String = "OK"
Private Const CMD_OK_J              As String = "OK"

Private Sub Command_OK_Click()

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

' ÉtÉHÅ[ÉÄÉçÅ[Éh
Private Sub Form_Load()

    Command_OK.FontName = DEF_FONT_NAME$
    Command_OK.FontSize = DEF_FONT_SIZE%
    Command_OK.FontBold = DEF_FONT_BOLD%

    ' ÉtÉHÅ[ÉÄèâä˙âª
    Call subInitForm

    ' ÉtÉHÅ[ÉÄà íuê›íË
    Call CenterMovetoForm(Me)

    ' ÉtÉHÅ[ÉÄç≈ëOñ ï\é¶
    Call TopSetWindow(Me)

End Sub
'----------------------------------------------------------------------------

' ÉtÉHÅ[ÉÄèâä˙âª
Private Sub subInitForm()

    ' BMP?Å[Éh
    Command_OK.Picture = LoadPicture(ToolBerBmpData(eTBR_Ok).strFilename)

    Me.Caption = FORM_CAPTION_E
    MessagePanel.Caption = FORM_TITLE_E
    lblMSG(0).Caption = FORM_MSG1_E
    lblMSG(1).Caption = FORM_MSG2_E
    Command_OK.Caption = CMD_OK_E
    Command_OK.ToolTipText = Command_OK.Caption
End Sub
'----------------------------------------------------------------------------

' ÉtÉHÅ[ÉÄÉNÉçÅ[ÉY
Public Sub subWindowClose()

    Call Command_OK_Click

End Sub
'----------------------------------------------------------------------------

