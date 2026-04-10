VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmDbUtilityTitle 
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   4  'ŒÅ’èÂ°Ù ³¨ÝÄÞ³
   ClientHeight    =   1200
   ClientLeft      =   2805
   ClientTop       =   4800
   ClientWidth     =   3630
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1200
   ScaleWidth      =   3630
   ShowInTaskbar   =   0   'False
   Visible         =   0   'False
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Left            =   0
      Top             =   0
   End
   Begin Threed.SSPanel SSPnlTitle 
      Height          =   495
      Left            =   -120
      TabIndex        =   4
      Top             =   120
      Width           =   3855
      _Version        =   65536
      _ExtentX        =   6800
      _ExtentY        =   873
      _StockProps     =   15
      Caption         =   "DataBase Utility"
      ForeColor       =   12582912
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "‚l‚r ‚oƒSƒVƒbƒN"
         Size            =   18
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   2
      BorderWidth     =   5
      BevelOuter      =   0
      FloodColor      =   8421504
      Font3D          =   4
   End
   Begin VB.Label Label1 
      Alignment       =   2  '’†‰›‘µ‚¦
      BackStyle       =   0  '“§–¾
      Caption         =   " DataBase File Access Now ... Please Wait"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Index           =   3
      Left            =   120
      TabIndex        =   3
      Top             =   720
      Width           =   3375
   End
   Begin VB.Label Label1 
      Alignment       =   2  '’†‰›‘µ‚¦
      BackStyle       =   0  '“§–¾
      Caption         =   "DataBase Utility"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "‚l‚r ‚oƒSƒVƒbƒN"
         Size            =   18
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   495
      Index           =   2
      Left            =   60
      TabIndex        =   2
      Top             =   180
      Visible         =   0   'False
      Width           =   3735
   End
   Begin VB.Label Label1 
      Alignment       =   2  '’†‰›‘µ‚¦
      BackStyle       =   0  '“§–¾
      Caption         =   "DataBase Utility"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "‚l‚r ‚oƒSƒVƒbƒN"
         Size            =   18
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FF80&
      Height          =   495
      Index           =   1
      Left            =   90
      TabIndex        =   1
      Top             =   240
      Visible         =   0   'False
      Width           =   3735
   End
   Begin VB.Label Label1 
      Alignment       =   2  '’†‰›‘µ‚¦
      BackStyle       =   0  '“§–¾
      Caption         =   "DataBase Utility"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "‚l‚r ‚oƒSƒVƒbƒN"
         Size            =   18
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFF80&
      Height          =   495
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   300
      Visible         =   0   'False
      Width           =   3735
   End
End
Attribute VB_Name = "frmDbUtilityTitle"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'
Private Const MDEF_DBTITLE_COLOR0 As Long = &HFFFF80
Private Const MDEF_DBTITLE_COLOR1 As Long = &H80FF80
Private Const MDEF_DBTITLE_COLOR2 As Long = &H808080
Private Const MDEF_DBTITLE_COLOR3 As Long = &H0
Private Const MDEF_DBTITLE_COLOR4 As Long = &HFFFFFF
'
Private DBTitleColor() As Long
' -------------------------------------------------------------

Private Sub Form_Load()
    Dim intLp1 As Integer
    Dim intMin As Integer
    Dim intMax As Integer
    '
    intMin% = Label1.LBound
    intMax% = Label1.UBound
    '
    ReDim DBTitleColor(intMin% To intMax%) As Long
    '
    DBTitleColor&(0) = MDEF_DBTITLE_COLOR0&
    DBTitleColor&(1) = MDEF_DBTITLE_COLOR1&
    DBTitleColor&(2) = MDEF_DBTITLE_COLOR2&
    DBTitleColor&(3) = MDEF_DBTITLE_COLOR3&
    '
    For intLp1% = intMin% To intMax%
        Label1(intLp1%).ForeColor = DBTitleColor&(intLp1%)
    Next intLp1%
    '
    Timer1.Interval = 500&
    Timer1.Enabled = True
    '
End Sub
' -------------------------------------------------------------

Private Sub Timer1_Timer()
    Dim intLp1          As Integer
    Dim intMin          As Integer
    Dim intMax          As Integer
    Dim intNext         As Integer
    Dim lngWorkColor    As Long
    '
    intMin% = LBound(DBTitleColor&())
    intMax% = UBound(DBTitleColor&())
    '
    For intLp1% = intMin% To intMax%
        Label1(intLp1%).ForeColor = DBTitleColor&(intLp1%)
        If intLp1% = intMin% Then
            lngWorkColor& = DBTitleColor&(intLp1%)
        End If
        '
        If intLp1% = intMax% Then
            DBTitleColor&(intLp1%) = lngWorkColor&
        Else
            DBTitleColor&(intLp1%) = DBTitleColor&(intLp1% + 1)
        End If
    Next intLp1%
    '
    Select Case SSPnlTitle.Font3D
    Case 0
        SSPnlTitle.Font3D = 2
    Case 2
        SSPnlTitle.Font3D = 4
    Case Else
        SSPnlTitle.Font3D = 2
    End Select
    '
End Sub
' -------------------------------------------------------------
