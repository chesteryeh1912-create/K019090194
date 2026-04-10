VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmRecipeHelp 
   BorderStyle     =   3  '¬˘Ωu©T©wπÔ∏‹§Ë∂Ù
   Caption         =   "RecipeHelp"
   ClientHeight    =   2220
   ClientLeft      =   1650
   ClientTop       =   2100
   ClientWidth     =   1560
   ControlBox      =   0   'False
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   2220
   ScaleWidth      =   1560
   Tag             =   "RecipeHelpForm"
   Begin VB.Frame frmHelp 
      Height          =   975
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   855
      Begin VB.Image imgHelp 
         Height          =   600
         Left            =   120
         Top             =   240
         Width           =   600
      End
   End
   Begin Threed.SSCommand Command_EXIT 
      Height          =   915
      Left            =   120
      TabIndex        =   1
      Tag             =   "ProcessEndForm"
      Top             =   1200
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1614
      _StockProps     =   78
      Caption         =   "Exit Sub"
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
Attribute VB_Name = "frmRecipeHelp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ÉEÉFÉnÅ[îçó£ëïíu
'
'           [ frmRecipeHelp ]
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
Private Const DEF_FONT_NAME         As String = "Courier New"   '''  "ÇlÇr ÉSÉVÉbÉN"
Private Const DEF_FONT_SIZE         As Integer = 12

Private Const FORM_CAPTION_E        As String = "RecipeHelp"
Private Const FORM_CAPTION_J        As String = "RecipeHelp"    ''  "ÉåÉVÉsÉwÉãÉv"

Private Const CMD_EXIT_E            As String = "Exit Sub"
Private Const CMD_EXIT_J            As String = "Exit Sub"

Private Sub Command_EXIT_Click()

    'é©ï™ÇÉAÉìÉçÅ[ÉhÇµÇ‹Ç∑ÅB
    Unload Me

End Sub
'----------------------------------------------------------------------------

'
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)

    If KeyCode = vbKeyEscape Then
        Call Command_EXIT_Click
    End If
End Sub
'----------------------------------------------------------------------------

' ÉtÉHÅ[ÉÄÉçÅ[Éh
Private Sub Form_Load()

    Command_EXIT.FontName = DEF_FONT_NAME$
    Command_EXIT.FontSize = DEF_FONT_SIZE%
    Command_EXIT.FontBold = DEF_FONT_BOLD%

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

    Const strFilename As String = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_BMP_DIR$ & "RecipeHelp.bmp"

    ' BMPÉçÅ[Éh
    imgHelp.Picture = LoadPicture(strFilename$)
    ' BMPÇÃëÂÇ´Ç≥Ç≈çƒîzíu
    frmHelp.Height = imgHelp.Height + 375
    frmHelp.Width = imgHelp.Width + 255
    frmRecipeHelp.Height = frmHelp.Height + 1710
    frmRecipeHelp.Width = frmHelp.Width + 315
    Command_EXIT.Top = frmHelp.Top + frmHelp.Height + 105

    ' BMPÉçÅ[Éh
    Command_EXIT.Picture = LoadPicture(ToolBerBmpData(eTBR_ExitSub).strFilename)

        Me.Caption = FORM_CAPTION_E
        Command_EXIT.Caption = CMD_EXIT_E
    Command_EXIT.ToolTipText = Command_EXIT.Caption
End Sub
'----------------------------------------------------------------------------

' ÉtÉHÅ[ÉÄÉNÉçÅ[ÉY
Public Sub subWindowClose()

    Call Command_EXIT_Click

End Sub
'----------------------------------------------------------------------------

