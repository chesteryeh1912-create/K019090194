VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmTermRecvSingleForm 
   BorderStyle     =   3  '¬˘Ωu©T©wπÔ∏‹§Ë∂Ù
   Caption         =   "TERMINAL DISPLAY, SINGLE (S10F3) <TID:1>"
   ClientHeight    =   2205
   ClientLeft      =   1980
   ClientTop       =   4020
   ClientWidth     =   10215
   ControlBox      =   0   'False
   Icon            =   "frmTermRecvSingle.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   147
   ScaleMode       =   3  'π≥Ø¿
   ScaleWidth      =   681
   Tag             =   "TermRecvSingle2"
   Begin VB.PictureBox TermRecvPicture 
      AutoRedraw      =   -1  'True
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   915
      Left            =   0
      ScaleHeight     =   57
      ScaleMode       =   3  'π≥Ø¿
      ScaleWidth      =   677
      TabIndex        =   0
      Top             =   0
      Width           =   10215
   End
   Begin Threed.SSCommand cmdOK 
      Cancel          =   -1  'True
      Height          =   915
      Left            =   4800
      TabIndex        =   1
      Top             =   1140
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1614
      _StockProps     =   78
      Caption         =   "&O.K"
      ForeColor       =   -2147483640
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
   End
End
Attribute VB_Name = "frmTermRecvSingleForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ÉEÉFÉnÅ[îçó£ëïíu
'
'           [ Terminal Recv Single Form ]
'
'
'============================================================================
'----------------------------------------------------------------------------
Option Explicit
'
Private m_clsHostMsgSin                 As New StringListClass
'
Private DispMsg As String
'----------------------------------------------------------------------------

Private Sub cmdOK_Click()

    ' ÉzÉXÉgÉCÉxÉìÉgämîFïÒçê
    Call SetHostEvent_MessageReconnition

    Unload Me

End Sub
'----------------------------------------------------------------------------

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)

End Sub
'----------------------------------------------------------------------------

Private Sub Form_Load()
    '
    Dim MaxLen  As Integer
    Dim pLine   As New StringListClass
    '
    On Error Resume Next
    '
    Call subGetHostMessageSingle(m_clsHostMsgSin)
    pLine.CommaText$ = m_clsHostMsgSin.Strings$(0)
    DispMsg$ = m_clsHostMsgSin.Strings$(0)
    '
    ' ç≈í∑ÇÃï∂éöóÒÇíTÇ∑ÅB
    MaxLen% = Len(DispMsg$)
    If MaxLen% < 80 Then
        MaxLen% = 80
    End If
    '
    Me.Width = (TermRecvPicture.TextWidth!("#") * (MaxLen% + 2) + 8) * m_Screen.sngTwipsPerPixelX
    Me.Height = (TermRecvPicture.TextHeight("#") * 3 + Me.cmdOK.Height + 50) * m_Screen.sngTwipsPerPixelY

    Me.TermRecvPicture.Height = TermRecvPicture.TextHeight("#") * 3
    Me.TermRecvPicture.Width = Me.ScaleWidth
    Me.TermRecvPicture.Top = 0
    Me.TermRecvPicture.Left = 0
    Me.cmdOK.Left = (Me.ScaleWidth - Me.cmdOK.Width) \ 2
    Me.cmdOK.Top = Me.TermRecvPicture.Height + (Me.ScaleHeight - Me.TermRecvPicture.Height - Me.cmdOK.Height) \ 2

    cmdOK.Picture = LoadPicture(ToolBerBmpData(eTBR_Execute).strFilename)
    cmdOK.ToolTipText = ToolBerBmpData(eTBR_Execute).strText

    TermRecvPicture.CurrentX = TermRecvPicture.TextWidth!("#")
    TermRecvPicture.CurrentY = TermRecvPicture.TextHeight("#")
    TermRecvPicture.Print DispMsg$
    '
    Call CenterMovetoForm(Me)
    Call TopSetWindow(Me)
    '
End Sub
'----------------------------------------------------------------------------

Private Sub TermRecvPicture_GotFocus()

    On Error Resume Next
    cmdOK.SetFocus

End Sub
'----------------------------------------------------------------------------

Private Sub TermRecvPicture_Paint()
    '
    If Not TermRecvPicture.AutoRedraw Then
        TermRecvPicture.CurrentX = TermRecvPicture.TextWidth!("#")
        TermRecvPicture.CurrentY = TermRecvPicture.TextHeight("#")
        TermRecvPicture.Print DispMsg$
    End If
    '
End Sub
'----------------------------------------------------------------------------

