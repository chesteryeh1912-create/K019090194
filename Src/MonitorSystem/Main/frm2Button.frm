VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frm2Button 
   BorderStyle     =   1  'å≈íË(é¿ê¸)
   Caption         =   "Ok/CANCEL?"
   ClientHeight    =   2130
   ClientLeft      =   1785
   ClientTop       =   3225
   ClientWidth     =   5985
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   PaletteMode     =   1  'Z µ∞¿ﬁ∞
   ScaleHeight     =   2130
   ScaleWidth      =   5985
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'µ∞≈∞ Ã´∞—ÇÃíÜâõ
   Begin Threed.SSPanel pnlMes1 
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   120
      Width           =   5535
      _Version        =   65536
      _ExtentX        =   9763
      _ExtentY        =   661
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "ÇlÇr ÇoÉSÉVÉbÉN"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   0
   End
   Begin Threed.SSCommand cmdButtonRight 
      Height          =   495
      Left            =   3120
      TabIndex        =   0
      Top             =   1560
      Width           =   2655
      _Version        =   65536
      _ExtentX        =   4683
      _ExtentY        =   873
      _StockProps     =   78
      Caption         =   "CANCEL"
      ForeColor       =   255
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "ÇlÇr ÇoÉSÉVÉbÉN"
         Size            =   14.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSCommand cmdButtonLeft 
      Height          =   495
      Left            =   240
      TabIndex        =   1
      Top             =   1560
      Width           =   2655
      _Version        =   65536
      _ExtentX        =   4683
      _ExtentY        =   873
      _StockProps     =   78
      Caption         =   "OK"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "ÇlÇr ÇoÉSÉVÉbÉN"
         Size            =   14.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSPanel pnlMes2 
      Height          =   375
      Left            =   240
      TabIndex        =   3
      Top             =   600
      Width           =   5535
      _Version        =   65536
      _ExtentX        =   9763
      _ExtentY        =   661
      _StockProps     =   15
      ForeColor       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "ÇlÇr ÇoÉSÉVÉbÉN"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   0
   End
   Begin Threed.SSPanel pnlMes3 
      Height          =   375
      Left            =   240
      TabIndex        =   4
      Top             =   1080
      Width           =   5535
      _Version        =   65536
      _ExtentX        =   9763
      _ExtentY        =   661
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "ÇlÇr ÇoÉSÉVÉbÉN"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   0
   End
End
Attribute VB_Name = "frm2Button"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'
' 2Button Form
' Ok/CancelëIëÃ´∞—Çï\é¶
'
Option Explicit
' ïœêîíËã`
Private intRet  As Integer      ' ñﬂÇËíl
Private blnTopSetWinFlag As Boolean
'------------------------------------------------------------------------------

' 2Button Form ï\é¶
Public Function fncShowMessage(ByRef strCaption As String, ByRef strBtn1Caption As String, ByRef strBtn2Caption As String, ByRef strMes1 As String, ByRef strColor1 As String, ByRef strMes2 As String, ByRef strColor2 As String, ByRef strMes3 As String, ByRef strColor3 As String) As Integer
    ' íËêîêÈåæ
    Dim intCounter          As Integer
    Dim intColor(2)         As Integer
    Dim lngColor(2)         As Long
    Dim strColor(2)         As String
    '
    ' êFíËã`
    lngColor&(0) = &H0&          ' çï
    lngColor&(1) = &HFF&         ' ê‘
    lngColor&(2) = &HFF0000      ' ê¬
    '
    strColor$(0) = strColor1$
    strColor$(1) = strColor2$
    strColor$(2) = strColor3$
    '
    ' Ã´∞—∑¨ÃﬂºÆ›ê›íË
    Me.Caption = UCase$(strCaption$)
    
    ' ∫œ›ƒﬁŒﬁ¿›∑¨ÃﬂºÆ›ê›íË
    Me.cmdButtonLeft.Caption = strBtn1Caption$
    Me.cmdButtonRight.Caption = strBtn2Caption$
    '
    ' êFê›íË
    For intCounter% = 0 To 2
        Select Case strColor$(intCounter%)
        Case "BLACK"
            intColor%(intCounter%) = 0
        Case "RED"
            intColor%(intCounter%) = 1
        Case "BLUE"
            intColor%(intCounter%) = 2
        Case Else
            intColor%(intCounter%) = 0
        End Select
    Next intCounter%
    '
    ' “Øæ∞ºﬁÇÃæØƒ
    pnlMes1.Caption = strMes1$
    pnlMes1.ForeColor = lngColor&(intColor%(0))
    pnlMes2.Caption = strMes2$
    pnlMes2.ForeColor = lngColor&(intColor%(1))
    pnlMes3.Caption = strMes3$
    pnlMes3.ForeColor = lngColor&(intColor%(2))
    '
    ' √ﬁ®Ã´ŸƒñﬂÇËílÇÃæØƒ
    intRet% = 0
    '
    ' Ã´∞—ÇÃï\é¶
    Show 1
    '
    ' ñﬂÇËílÇÃæØƒ
    fncShowMessage% = intRet%
    '
End Function
'------------------------------------------------------------------------------

' Right Button ∏ÿØ∏
Private Sub cmdButtonRight_Click()
    ' ñﬂÇËílæØƒ
    intRet = 0
    ' Ã´∞—è¡ãé
    Unload Me
    '
    Set frm2Button = Nothing
    '
End Sub
'------------------------------------------------------------------------------

' Left Button ∏ÿØ∏
Private Sub cmdButtonLeft_Click()
    ' ñﬂÇËílæØƒ
    intRet = 1
    ' Ã´∞—è¡ãé
    Unload Me
    '
    Set frm2Button = Nothing
    '
End Sub
'------------------------------------------------------------------------------

Private Sub Form_Activate()
    '
    If blnTopSetWinFlag Then
        Call TopSetWindow(Me)
        blnTopSetWinFlag = False
    End If
    '
End Sub
'------------------------------------------------------------------------------

' Esc key ckeck
Private Sub Form_KeyDown(ByRef KeyCode As Integer, ByRef Shift As Integer)
    '
    If KeyCode% = vbKeyEscape Then
        ' Exit∫œ›ƒﬁèàóù
        Call cmdButtonRight_Click
    End If
    '
End Sub
'------------------------------------------------------------------------------

Private Sub Form_Load()
    '
    blnTopSetWinFlag = True
    '
End Sub
'------------------------------------------------------------------------------
