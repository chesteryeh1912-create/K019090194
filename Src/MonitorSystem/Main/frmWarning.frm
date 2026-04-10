VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmWarning 
   BorderStyle     =   3  '固定ﾀﾞｲｱﾛｸﾞ
   Caption         =   "Warning"
   ClientHeight    =   3630
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   13275
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Courier New"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3630
   ScaleWidth      =   13275
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows の既定値
   Visible         =   0   'False
   Begin Threed.SSPanel SSPanel1 
      Height          =   3450
      Left            =   120
      TabIndex        =   0
      Top             =   90
      Width           =   13050
      _Version        =   65536
      _ExtentX        =   23019
      _ExtentY        =   6085
      _StockProps     =   15
      BackColor       =   12648384
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   2
      BorderWidth     =   1
      BevelInner      =   1
      RoundedCorners  =   0   'False
      FloodShowPct    =   -1  'True
      Begin Threed.SSPanel pnlCommand 
         Height          =   1215
         Left            =   2325
         TabIndex        =   1
         Top             =   2130
         Width           =   8430
         _Version        =   65536
         _ExtentX        =   14870
         _ExtentY        =   2143
         _StockProps     =   15
         ForeColor       =   16711680
         BackColor       =   12648384
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   0
         BorderWidth     =   0
         BevelOuter      =   0
         RoundedCorners  =   0   'False
         Font3D          =   1
         Alignment       =   0
         Begin Threed.SSCommand cmdCommand 
            Height          =   645
            Index           =   0
            Left            =   1680
            TabIndex        =   2
            Top             =   0
            Width           =   2115
            _Version        =   65536
            _ExtentX        =   3731
            _ExtentY        =   1138
            _StockProps     =   78
            Caption         =   "OK"
            ForeColor       =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Courier New"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSCommand cmdCommand 
            Height          =   645
            Index           =   1
            Left            =   4200
            TabIndex        =   6
            Top             =   0
            Width           =   2115
            _Version        =   65536
            _ExtentX        =   3731
            _ExtentY        =   1138
            _StockProps     =   78
            Caption         =   "NG"
            ForeColor       =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Courier New"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
      End
      Begin Threed.SSPanel pnlText 
         Height          =   1935
         Index           =   1
         Left            =   90
         TabIndex        =   3
         Top             =   135
         Width           =   12870
         _Version        =   65536
         _ExtentX        =   22701
         _ExtentY        =   3413
         _StockProps     =   15
         ForeColor       =   16711680
         BackColor       =   12648384
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   0
         BorderWidth     =   0
         BevelOuter      =   0
         RoundedCorners  =   0   'False
         Alignment       =   1
         Begin Threed.SSPanel pnlWarning 
            Height          =   600
            Index           =   1
            Left            =   135
            TabIndex        =   4
            Top             =   300
            Width           =   12645
            _Version        =   65536
            _ExtentX        =   22304
            _ExtentY        =   1058
            _StockProps     =   15
            Caption         =   "There are Glasses IN-Line. Are you sure to"
            ForeColor       =   255
            BackColor       =   12648384
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Courier New"
               Size            =   20.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BevelWidth      =   0
            RoundedCorners  =   0   'False
            Font3D          =   1
         End
         Begin Threed.SSPanel pnlWarning 
            Height          =   525
            Index           =   2
            Left            =   135
            TabIndex        =   5
            Top             =   1050
            Width           =   12645
            _Version        =   65536
            _ExtentX        =   22304
            _ExtentY        =   926
            _StockProps     =   15
            Caption         =   "change the In-Line Local Mode to Remote Mode???"
            ForeColor       =   255
            BackColor       =   12648384
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Courier New"
               Size            =   20.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BevelWidth      =   0
            RoundedCorners  =   0   'False
            Font3D          =   1
         End
      End
   End
End
Attribute VB_Name = "frmWarning"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ウェハー剥離装置
'
'           [ frmWarning ]
'
'           Warning画面 Form
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit
'-----------------------------------------------------------------------

' コマンドボタンクリック処理
Private Sub cmdcommand_Click(Index As Integer)

    If Index = 0 Then   ' OK
        frmInlineMode.MsgSendReqFlg = True
    End If
    Unload Me

End Sub
'-----------------------------------------------------------------------

Private Sub Form_Load()

    Call CenterMovetoForm(Me)
    Call TopSetWindow(Me)

End Sub
