VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frm3ButtonResetTapeLength 
   BorderStyle     =   1  '單線固定
   Caption         =   "OK/CANCEL"
   ClientHeight    =   2130
   ClientLeft      =   1785
   ClientTop       =   3225
   ClientWidth     =   5985
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "新細明體"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   PaletteMode     =   1  '最上層控制項的調色盤
   ScaleHeight     =   2130
   ScaleMode       =   0  '使用者自訂
   ScaleWidth      =   7855.313
   ShowInTaskbar   =   0   'False
   Begin Threed.SSPanel pnlMes1ResetTapeLength 
      Height          =   735
      Left            =   240
      TabIndex        =   2
      Top             =   360
      Width           =   5295
      _Version        =   65536
      _ExtentX        =   9340
      _ExtentY        =   1296
      _StockProps     =   15
      ForeColor       =   0
      BackColor       =   15790320
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "微軟正黑體"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   0
   End
   Begin Threed.SSCommand cmdButtonRightCancel 
      Height          =   495
      Left            =   3200
      TabIndex        =   0
      Top             =   1560
      Width           =   2286
      _Version        =   65536
      _ExtentX        =   4032
      _ExtentY        =   873
      _StockProps     =   78
      Caption         =   "CANCEL"
      ForeColor       =   255
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "微軟正黑體"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSCommand cmdButtonLeftOK 
      Height          =   495
      Left            =   328
      TabIndex        =   1
      Top             =   1560
      Width           =   2286
      _Version        =   65536
      _ExtentX        =   4032
      _ExtentY        =   873
      _StockProps     =   78
      Caption         =   "OK"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "微軟正黑體"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
End
Attribute VB_Name = "frm3ButtonResetTapeLength"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'-------------------------------------------------------
'
'<--- ins. 2018/12/13 J.Hsieh increase this form --->
'
'-------------------------------------------------------

Public Function frm3ButtonShowMessage(Optional oForm As Form = Nothing)

    pnlMes1ResetTapeLength.Caption = "Would you want to reset peel tape length?"

    Call CenterMovetoForm(Me)
    
    Call TopSetWindow(Me)
    
    Me.Show , frmTest
    
End Function
'------------------------------------------------------------------------------

Private Sub cmdButtonLeftOK_Click()

    g_typWriteReq.blnTapeLengthReset = True
    
    Unload Me
    
End Sub

Private Sub cmdButtonRightCancel_Click()

    Unload Me
    
End Sub

