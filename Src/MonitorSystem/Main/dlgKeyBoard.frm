VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form dlgKeyBoard 
   BackColor       =   &H00FFECEF&
   BorderStyle     =   3  '固定ﾀﾞｲｱﾛｸﾞ
   Caption         =   "KeyBoard"
   ClientHeight    =   5325
   ClientLeft      =   2955
   ClientTop       =   3735
   ClientWidth     =   9795
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5325
   ScaleWidth      =   9795
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   50
      Left            =   795
      TabIndex        =   37
      Top             =   4545
      Width           =   1005
      _Version        =   65536
      _ExtentX        =   1764
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "ESC"
      BackColor       =   -2147483633
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   1335
      Index           =   49
      Left            =   8400
      TabIndex        =   36
      Top             =   2475
      Width           =   1290
      _Version        =   65536
      _ExtentX        =   2275
      _ExtentY        =   2355
      _StockProps     =   15
      Caption         =   "Enter"
      BackColor       =   -2147483633
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   48
      Left            =   7365
      TabIndex        =   35
      Top             =   4545
      Width           =   960
      _Version        =   65536
      _ExtentX        =   1693
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "CAPS"
      BackColor       =   -2147483633
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   45
      Left            =   7365
      TabIndex        =   34
      Top             =   3855
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "."
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   44
      Left            =   6675
      TabIndex        =   33
      Top             =   3855
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   ">"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   43
      Left            =   5985
      TabIndex        =   32
      Top             =   3855
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "<"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   42
      Left            =   5295
      TabIndex        =   31
      Top             =   3855
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "M"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   41
      Left            =   4605
      TabIndex        =   30
      Top             =   3855
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "N"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   40
      Left            =   3915
      TabIndex        =   29
      Top             =   3855
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "B"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   39
      Left            =   3225
      TabIndex        =   28
      Top             =   3855
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "V"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   38
      Left            =   2535
      TabIndex        =   27
      Top             =   3855
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "C"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   37
      Left            =   1845
      TabIndex        =   26
      Top             =   3855
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "X"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   36
      Left            =   1155
      TabIndex        =   25
      Top             =   3855
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "Z"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   24
      Left            =   7665
      TabIndex        =   24
      Top             =   1785
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   ")"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   23
      Left            =   6975
      TabIndex        =   23
      Top             =   1785
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "("
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   22
      Left            =   6645
      TabIndex        =   22
      Top             =   2475
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "P"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   21
      Left            =   5955
      TabIndex        =   21
      Top             =   2475
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "O"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   20
      Left            =   5265
      TabIndex        =   20
      Top             =   2475
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "I"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   19
      Left            =   4575
      TabIndex        =   19
      Top             =   2475
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "U"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   18
      Left            =   3885
      TabIndex        =   18
      Top             =   2475
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "Y"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   17
      Left            =   3195
      TabIndex        =   17
      Top             =   2475
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "T"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   16
      Left            =   2505
      TabIndex        =   16
      Top             =   2475
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "R"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   15
      Left            =   1815
      TabIndex        =   15
      Top             =   2475
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "E"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   14
      Left            =   1125
      TabIndex        =   14
      Top             =   2475
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "W"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   13
      Left            =   435
      TabIndex        =   13
      Top             =   2475
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "Q"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   12
      Left            =   9045
      TabIndex        =   12
      Top             =   1785
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1147
      _ExtentY        =   1147
      _StockProps     =   15
      Caption         =   "BS"
      BackColor       =   -2147483633
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   11
      Left            =   7695
      TabIndex        =   11
      Top             =   3165
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "/"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   10
      Left            =   8355
      TabIndex        =   10
      Top             =   1785
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "-"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   9
      Left            =   6285
      TabIndex        =   9
      Top             =   1785
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "0"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   8
      Left            =   5595
      TabIndex        =   8
      Top             =   1785
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "9"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   7
      Left            =   4905
      TabIndex        =   7
      Top             =   1785
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "8"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   6
      Left            =   4215
      TabIndex        =   6
      Top             =   1785
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "7"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   5
      Left            =   3525
      TabIndex        =   5
      Top             =   1785
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "6"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   4
      Left            =   2835
      TabIndex        =   4
      Top             =   1785
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "5"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   3
      Left            =   2145
      TabIndex        =   3
      Top             =   1785
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "4"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   2
      Left            =   1455
      TabIndex        =   2
      Top             =   1785
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "3"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   1
      Left            =   765
      TabIndex        =   1
      Top             =   1785
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "2"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   0
      Left            =   75
      TabIndex        =   0
      Top             =   1785
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1147
      _ExtentY        =   1147
      _StockProps     =   15
      Caption         =   "1"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   25
      Left            =   795
      TabIndex        =   48
      Top             =   3165
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "A"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   26
      Left            =   1485
      TabIndex        =   47
      Top             =   3165
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "S"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   27
      Left            =   2175
      TabIndex        =   46
      Top             =   3165
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "D"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   28
      Left            =   2865
      TabIndex        =   45
      Top             =   3165
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "F"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   29
      Left            =   3555
      TabIndex        =   44
      Top             =   3165
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "G"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   30
      Left            =   4245
      TabIndex        =   43
      Top             =   3165
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "H"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   31
      Left            =   4935
      TabIndex        =   42
      Top             =   3165
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "J"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   32
      Left            =   5625
      TabIndex        =   41
      Top             =   3165
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "K"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   33
      Left            =   6315
      TabIndex        =   40
      Top             =   3165
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "L"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   34
      Left            =   7335
      TabIndex        =   39
      Top             =   2475
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   ":"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   35
      Left            =   7005
      TabIndex        =   38
      Top             =   3165
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "+"
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   46
      Left            =   1845
      TabIndex        =   50
      Top             =   4545
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "CLS"
      BackColor       =   -2147483633
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   47
      Left            =   2535
      TabIndex        =   49
      Top             =   4545
      Width           =   4770
      _Version        =   65536
      _ExtentX        =   8414
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "SPACE"
      BackColor       =   -2147483633
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   51
      Left            =   8355
      TabIndex        =   57
      Top             =   4545
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "←"
      BackColor       =   -2147483633
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   14.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin Threed.SSPanel sspKeyBtn 
      Height          =   645
      Index           =   53
      Left            =   9045
      TabIndex        =   58
      Top             =   4545
      Width           =   645
      _Version        =   65536
      _ExtentX        =   1138
      _ExtentY        =   1138
      _StockProps     =   15
      Caption         =   "→"
      BackColor       =   -2147483633
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   14.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Outline         =   -1  'True
   End
   Begin VB.Frame fraKeyBoard 
      BackColor       =   &H00F2E1D9&
      Height          =   5325
      Left            =   0
      TabIndex        =   51
      Top             =   0
      Width           =   9780
      Begin VB.TextBox txtInputData 
         Alignment       =   1  '右揃え
         BackColor       =   &H00E0E0E0&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   14.25
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         IMEMode         =   3  'ｵﾌ固定
         Left            =   120
         PasswordChar    =   "*"
         TabIndex        =   56
         Top             =   480
         Width           =   9480
      End
      Begin VB.TextBox txtInputAfterData 
         Alignment       =   1  '右揃え
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   14.25
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         IMEMode         =   3  'ｵﾌ固定
         Left            =   120
         TabIndex        =   55
         Top             =   1245
         Width           =   9480
      End
      Begin VB.Frame fraKey 
         BackColor       =   &H00F2E1D9&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3620
         Left            =   45
         TabIndex        =   52
         Top             =   1665
         Width           =   9690
      End
      Begin VB.Label lblInputData 
         Alignment       =   1  '右揃え
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   14.25
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0C000&
         Height          =   390
         Left            =   120
         TabIndex        =   54
         Top             =   465
         Width           =   9480
      End
      Begin VB.Label lblInputName 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00FF8080&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   12
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   120
         TabIndex        =   53
         Top             =   150
         Width           =   9480
      End
   End
End
Attribute VB_Name = "dlgKeyBoard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ウェハー剥離装置
'
'           [ dlgKeyBoard ]
'
'           キーボード入力機能
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit

#Const DEF_KEY_KOR = 0                                          ' 韓国キーボード
#Const DEF_KEY_ENG = 0                                          ' 英語キーボード

' キーボード入力フォーム内定数
Private Const BEVELOUTER_INSET          As Integer = 1
Private Const BEVELOUTER_RAISED         As Integer = 2
Private Const FONT3D_NONE               As Integer = 0
Private Const FONT3D_INSETHEAVY         As Integer = 4

' キーボード入力フォーム内変数
Public mKeyBoardFlag                    As Integer              ' 対象入力オブジェクト識別子()
Public mKeyBoardMaxLen                  As Integer              ' 対象入力最大入力数
Public mKeyBoardCntl                    As Control              ' 対象入力コントロール
Public mSecurity                        As Boolean              ' TRUE:入力項目マスク / FALSE
Public mPPIDFlg                         As Boolean              ' TRUE:PPID / FALSE:
Private bCpas                           As Boolean              ' Caps Lock フラグ
Private mInitInputFlag                  As Boolean              ' 一文字目の入力時True
Private intFocus                        As Integer

'-----------------------------------------------------------------------
' 機能      : フォームアクティブ処理関数
'
' 返り値    : なし
'
' 引き数    : ARG1 -
'
' 機能説明  : 画面が表示された時の処理を行います
'
' 備考      :
'
'-----------------------------------------------------------------------
Private Sub Form_Activate()

    ' 画面を前面に持ってきます
    Call TopSetWindow(Me)

End Sub

'-----------------------------------------------------------------------
' 機能      : フォームキーアップ処理関数
'
' 返り値    : なし
'
' 引き数    : ARG1 -
'
' 機能説明  : キーボードのキーが上げられたときの処理を行います
'
' 備考      :
'
'-----------------------------------------------------------------------
Public Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)

    ' キーボードによる入力処理
    Call KeyboardInput(KeyCode%, Shift%)

    ' キーコードを一度クリアします
    KeyCode% = 0

End Sub

'-----------------------------------------------------------------------
' 機能      : フォームロードイベント処理関数
'
' 返り値    : なし
'
' 引き数    : ARG1 -
'
' 機能説明  : 画面がロードされた時の処理を行います
'
' 備考      :
'
'-----------------------------------------------------------------------
Private Sub Form_Load()

    'キーボード入力画面初期化処理
    Call InitMyForm

    ' テンキー入力画面センタリング処理(中央下)
    Call FormCenteringDown(Me)
    
    ' 画面を前面に持ってきます
    Call TopSetWindow(Me)

    ' 一文字目の入力時フラグセット
    mInitInputFlag = True

End Sub

'-----------------------------------------------------------------------
' 機能      : フォームアンロードイベント処理関数
'
' 返り値    : なし
'
' 引き数    : ARG1 -
'
' 機能説明  : 画面の終了処理を行います
'
' 備考      :
'
'-----------------------------------------------------------------------
Private Sub Form_Unload(Cancel As Integer)

    ' 入力項目セキュリティ　リセット
    mSecurity = False

    ' PPID フラグリセット
    mPPIDFlg = False

    'パラメータ用のコントロールを解放します
    Set mKeyBoardCntl = Nothing

End Sub

'-----------------------------------------------------------------------
' 機能      : キーボード入力画面初期化関数
'
' 返り値    : なし
'
' 引き数    : ARG1 -
'
' 機能説明  : キーボード入力画面初期化処理を行います
'
' 備考      :
'
'-----------------------------------------------------------------------
Public Sub InitMyForm()

    '入力最大値設定(MAX=50Char)
    If Me.mKeyBoardMaxLen > 50 Or Me.mKeyBoardMaxLen <= 0 Then
        Me.mKeyBoardMaxLen = 50
    End If

    '入力項目名&編集データ表示処理
    Call InputInfoDisplay

    ' キーボード入力制限
    sspKeyBtn(11).Enabled = True
    sspKeyBtn(35).Enabled = True

    ' PPID 入力制限 判定
    If mPPIDFlg = True Then
        sspKeyBtn(11).Enabled = False
        sspKeyBtn(34).Enabled = False
        sspKeyBtn(35).Enabled = False
        sspKeyBtn(43).Enabled = False
        sspKeyBtn(44).Enabled = False
    End If

    '画面上のキーボードフォントを大文字に設定します
    bCpas = True

End Sub

'-----------------------------------------------------------------------
' 機能      : 大／小文字変換処理関数
'
' 返り値    : なし
'
' 引き数    : ARG1 -
'
' 機能説明  : 大文字／小文字変換を行います
'
' 備考      :
'
'-----------------------------------------------------------------------
Private Sub KeyCapsChange()

    Dim i                   As Integer

    '大文字にするか小文字に変換するかを判定します
    If bCpas Then
        For i% = 0 To sspKeyBtn.UBound
            Select Case i%
            Case 0 To 11, 13 To 45
                sspKeyBtn(i%).Caption = LCase$(sspKeyBtn(i%).Caption)
                sspKeyBtn(i%).ToolTipText = LCase$(sspKeyBtn(i%).Caption)
            End Select
'韓国キーボードに対応させる　→
#If DEF_KEY_KOR <> 0 Then
            If i% = 10 Then
                sspKeyBtn(i%).Caption = "_"
                sspKeyBtn(i%).ToolTipText = LCase$(sspKeyBtn(i%).Caption)
            End If
#End If
'韓国キーボードに対応させる　←
        Next i%
        bCpas = False
    Else
        For i% = 0 To sspKeyBtn.UBound
            Select Case i%
            Case 0 To 11, 13 To 45
                sspKeyBtn(i%).Caption = UCase$(sspKeyBtn(i%).Caption)
                sspKeyBtn(i%).ToolTipText = UCase$(sspKeyBtn(i%).Caption)
            End Select
'韓国キーボードに対応させる　→
#If DEF_KEY_KOR <> 0 Then
            If i% = 10 Then
                sspKeyBtn(i%).Caption = "-"
                sspKeyBtn(i%).ToolTipText = LCase$(sspKeyBtn(i%).Caption)
            End If
#End If
'韓国キーボードに対応させる　←
        Next i%
        bCpas = True
    End If

End Sub

'-----------------------------------------------------------------------
' 機能      : 入力項目名&編集データ表示関数
'
' 返り値    : なし
'
' 引き数    : ARG1 -
'
' 機能説明  : 入力項目名&編集データ表示処理を行います
'
' 備考      :
'
'-----------------------------------------------------------------------
Private Sub InputInfoDisplay()

    Dim cLocalControl                   As Control

    ' 入力項目セキュリティ　判定
    If mSecurity = True Then
        txtInputAfterData.PasswordChar = "*"
        Set cLocalControl = txtInputAfterData
        txtInputAfterData.Visible = True
    Else
        Set cLocalControl = txtInputAfterData
        txtInputAfterData.Visible = True
    End If

    ' 関連付けコントロール振り分け処理
    Select Case Me.mKeyBoardFlag
    Case INPUTFLAG_LBL:                     ' ラベルコントロール
        ' ツールトピックス
        lblInputName = mKeyBoardCntl.ToolTipText

        ' 入力項目セキュリティ判定
        If mSecurity = True Then
            txtInputData = mKeyBoardCntl.Caption
            lblInputData.Visible = False
        Else
            lblInputData = mKeyBoardCntl.Caption
            txtInputData.Visible = False
        End If

        cLocalControl = mKeyBoardCntl.Caption
    Case INPUTFLAG_TXT, INPUTFLAG_TXT2:     ' テキストコントロール
        ' ツールトピックス
        lblInputName = mKeyBoardCntl.ToolTipText

        ' 入力項目セキュリティ判定
        If mSecurity = True Then
            txtInputData = mKeyBoardCntl.Text
            lblInputData.Visible = False
        Else
            lblInputData = mKeyBoardCntl.Text
            txtInputData.Visible = False
        End If

        cLocalControl = mKeyBoardCntl.Text
    Case Else:                              ' 未対応コントロール
        lblInputName = "**********"
        lblInputData = vbNullString$
        txtInputData.Visible = False
        cLocalControl = vbNullString$
    End Select

    '表示データを入力最大値内になる様に編集する(入力最大値 < 現在データ)
    If (Me.mKeyBoardMaxLen < Len(lblInputName.Caption)) Then
        lblInputData.Caption = Mid(lblInputData.Caption, 1, Me.mKeyBoardMaxLen)
        cLocalControl = lblInputData.Caption
    End If
    
    txtInputAfterData.SelStart = Me.mKeyBoardMaxLen

End Sub

'-----------------------------------------------------------------------
' 機能      : 入力項目名&編集データ設定関数
'
' 返り値    : なし
'
' 引き数    : ARG1 -
'
' 機能説明  : 入力項目名&編集データ設定処理を行います
'
' 備考      :
'
'-----------------------------------------------------------------------
Private Sub InputInfoSet(sSetText As String)

    ' 関連付けコントロール振り分け処理
    Select Case Me.mKeyBoardFlag
    Case INPUTFLAG_LBL:                     ' ラベルコントロール
        Me.mKeyBoardCntl.Caption = sSetText
    Case INPUTFLAG_TXT, INPUTFLAG_TXT2:     ' テキストコントロール
        Me.mKeyBoardCntl.Text = sSetText
        ' 擬似的にKey入力させた事でイベントを発生させる
        Call ToControlSendKey(vbKeyReturn)
    Case Else:                              ' 未対応コントロール
    End Select

End Sub

'-----------------------------------------------------------------------
' 機能      : マウスボタン押下時処理関数
'
' 返り値    : なし
'
' 引き数    : ARG1 -
'
' 機能説明  : フォームのキーボード上でマウスボタンが押された時の処理を行います
'
' 備考      :
'
'-----------------------------------------------------------------------
Private Sub sspKeyBtn_MouseDown(Index As Integer, Button As Integer, _
                                Shift As Integer, X As Single, Y As Single)

On Error GoTo Err_Execute

    ' キーをクリックした時にボタン押下時のような外見にします
    sspKeyBtn(Index%).BevelOuter = BEVELOUTER_INSET%

    ' ラベル文字をボタン押下時のときのような外見にします
    sspKeyBtn(Index%).Font3D = FONT3D_INSETHEAVY%

Err_Ret:
    Exit Sub

Err_Execute:
    Resume Err_Ret

End Sub

'-----------------------------------------------------------------------
' 機能      : マウスボタン押上時処理関数
'
' 返り値    : なし
'
' 引き数    : ARG1 -
'
' 機能説明  : フォームのキーボード上でマウスボタンが上げられたときの処理を行います
'
' 備考      :
'
'-----------------------------------------------------------------------
Private Sub sspKeyBtn_MouseUp(Index As Integer, Button As Integer, _
                                Shift As Integer, X As Single, Y As Single)

    ' キーをクリックした時にボタン通常時のような外見にします
    sspKeyBtn(Index%).BevelOuter = BEVELOUTER_RAISED%

    ' ラベル文字をボタン通常時のときのような外見にします
    sspKeyBtn(Index%).Font3D = FONT3D_NONE%

    ' 選択された文字を表示ラベルにセットします
    Call InputSet(Index%, True)

End Sub

'-----------------------------------------------------------------------
' 機能      : 選択文字セット処理関数
'
' 返り値    : なし
'
' 引き数    : ARG1 - コントロールインデックス
'
' 機能説明  : 選択された文字を表示ラベルにセットします
'
' 備考      :
'
'-----------------------------------------------------------------------
Private Sub InputSet(Index As Integer, Optional ByVal blnFlag As Boolean = False)

    Dim iLen                            As Integer
    Dim strText                         As String
    Dim cLocalControl                   As Control          ' 編集表示用コントロール

    ' 入力項目セキュリティ　判定
    If mSecurity = True Then
        txtInputAfterData.PasswordChar = "*"
        Set cLocalControl = txtInputAfterData
    Else
        Set cLocalControl = txtInputAfterData
    End If

    '入力済み文字列長さ取得
    iLen% = Len(cLocalControl)

    '画面上で選択されたキーの判定を行います
    Select Case Index%
    Case 0 To 11, 13 To 45          ' 英数
        strText$ = txtInputAfterData.Text
        If blnFlag Then
            If intFocus% = 0 Then
                cLocalControl = sspKeyBtn(Index%).Caption + cLocalControl
            ElseIf intFocus% = Me.mKeyBoardMaxLen Then
                cLocalControl = cLocalControl + sspKeyBtn(Index%).Caption
            Else
                cLocalControl = Left$(strText$, intFocus%) & sspKeyBtn(Index%).Caption & Mid$(strText$, intFocus% + 1)
            End If
        Else
            cLocalControl = cLocalControl
        End If
        If blnFlag Then
            txtInputAfterData.SelStart = intFocus% + 1
            intFocus% = txtInputAfterData.SelStart
        Else
            txtInputAfterData.SelStart = txtInputAfterData.SelStart
            intFocus% = txtInputAfterData.SelStart
        End If
        txtInputAfterData.SetFocus
    Case 12                         ' BS
        If (iLen% > 0) Then
            strText$ = txtInputAfterData.Text
            If intFocus% = 0 Then
                cLocalControl = cLocalControl
            ElseIf intFocus% = Me.mKeyBoardMaxLen Then
                cLocalControl = Mid(cLocalControl, 1, iLen% - 1)
            Else
                cLocalControl = Left$(strText$, intFocus% - 1) & Mid$(strText$, intFocus% + 1)
            End If
            If blnFlag Then
                If intFocus% <> 0 Then
                    txtInputAfterData.SelStart = intFocus% - 1
                    intFocus% = txtInputAfterData.SelStart
                End If
            Else
                txtInputAfterData.SelStart = txtInputAfterData.SelStart
                intFocus% = txtInputAfterData.SelStart
            End If
        End If
        txtInputAfterData.SetFocus
    Case 46                         ' CLS
        cLocalControl = vbNullString
    Case 47                         ' SPACE
        If Me.mKeyBoardMaxLen < (iLen% + 1) Then
            Exit Sub
        End If
        strText$ = txtInputAfterData.Text
        If intFocus% > 0 Then
            If iLen = intFocus Then
                cLocalControl = cLocalControl & " "
            Else
                cLocalControl = Left$(strText$, intFocus%) & " " & Mid$(strText$, intFocus% + 1)
            End If
            txtInputAfterData.SelStart = intFocus% + 1
        End If
        intFocus% = txtInputAfterData.SelStart
        txtInputAfterData.SetFocus
    Case 48                         ' "CAPS"
        Call KeyCapsChange
    Case 49                         ' Return
        Dim SStr$
        SStr = cLocalControl
        'テキストコントロール
        Call InputInfoSet(SStr)
        Unload Me
    Case 50                         ' "ESC"
        If Me.mKeyBoardFlag = INPUTFLAG_TXT2 Then
            ' 擬似的にKey入力させた事でイベントを発生させる
            Call ToControlSendKey(vbKeyEscape)
        End If
        Unload Me
    Case 55                         ' _　アンダ－スコア
        ' 一文字目の入力?
        If mInitInputFlag = True Then
            cLocalControl = "_"
        Else
            If Me.mKeyBoardMaxLen < (iLen% + 1) Then
                Exit Sub
            End If
            cLocalControl = cLocalControl & "_"
        End If
    Case 51
        txtInputAfterData.SetFocus
        If intFocus% > 0 Then
            If blnFlag Then
                txtInputAfterData.SelStart = intFocus% - 1
                intFocus% = txtInputAfterData.SelStart
            Else
                txtInputAfterData.SelStart = txtInputAfterData.SelStart
                intFocus% = txtInputAfterData.SelStart
            End If
        End If
        txtInputAfterData.SetFocus
    Case 52
        '
    Case 53
        txtInputAfterData.SetFocus
        strText$ = txtInputAfterData.Text
        If blnFlag Then
            intFocus% = txtInputAfterData.SelStart
        End If
        If intFocus% < Len(strText$) Then
            If blnFlag Then
                txtInputAfterData.SelStart = intFocus% + 1
                intFocus% = txtInputAfterData.SelStart
            Else
                txtInputAfterData.SelStart = txtInputAfterData.SelStart
                intFocus% = txtInputAfterData.SelStart
            End If
        End If
        txtInputAfterData.SetFocus
    Case 54
        '
    End Select
    
    If Index% <> 48 Then             ' "CAPS"
        ' 一文字目の入力時フラグリセット
        mInitInputFlag = False
    End If

End Sub

'-----------------------------------------------------------------------
' 機能      : 入力キーコード振り分け処理関数
'
' 返り値    : なし
'
' 引き数    : ARG1 - キーコード
' 引き数    : ARG2 - シフトコード
'
' 機能説明  : 押下されたキーボードによってセットする文字を振り分けます
'
' 備考      :
'
'-----------------------------------------------------------------------
Private Sub KeyboardInput(KeyCode As Integer, Shift As Integer)

    Dim iShift          As Integer

    ' シフトコード
    iShift% = (Shift% And vbShiftMask)

'英語キーボード入力に合わせる →
#If DEF_KEY_ENG <> 0 Then
    '英語キーボード用
    ' （　（シフト ＋ 9）
    If (KeyCode% = vbKey9) And (iShift% > 0) Then
        Call InputSet(23)
        Exit Sub
    End If

    ' ）　（シフト ＋ 0）
    If (KeyCode% = vbKey0) And (iShift% > 0) Then
        Call InputSet(24)
        Exit Sub
    End If
#Else
    ' （　（シフト ＋ 8）
    If (KeyCode% = vbKey8) And (iShift% > 0) Then
        Call InputSet(23)
        Exit Sub
    End If

    ' ）　（シフト ＋ 9）
    If (KeyCode% = vbKey9) And (iShift% > 0) Then
        Call InputSet(24)
        Exit Sub
    End If
#End If
'英語キーボード入力に合わせる ←

    ' ＜　（シフト ＋ ,）
    If (KeyCode% = 188) And (iShift% > 0) Then
        Call InputSet(43)
        Exit Sub
    End If

    ' ＞　（シフト ＋ .）
    If (KeyCode% = 190) And (iShift% > 0) Then
        Call InputSet(44)
        Exit Sub
    End If

    ' ＊　（シフト ＋ :）
    If (KeyCode% = 186) And (iShift% > 0) Then
        If sspKeyBtn(35).Enabled = True Then
            Call InputSet(35)
            Exit Sub
        Else
            Exit Sub
        End If
    End If

    ' _　（シフト ＋ \）
    If (KeyCode% = 226) And (iShift% > 0) Then
        Call InputSet(51)
        Exit Sub
    End If

    Select Case KeyCode
        Case vbKey0                     ' 0
            Call InputSet(9)
        Case vbKey1                     ' 1
            Call InputSet(0)
        Case vbKey2                     ' 2
            Call InputSet(1)
        Case vbKey3                     ' 3
            Call InputSet(2)
        Case vbKey4                     ' 4
            Call InputSet(3)
        Case vbKey5                     ' 5
            Call InputSet(4)
        Case vbKey6                     ' 6
            Call InputSet(5)
        Case vbKey7                     ' 7
            Call InputSet(6)
        Case vbKey8                     ' 8
            Call InputSet(7)
        Case vbKey9                     ' 9
            Call InputSet(8)
        Case vbKeyA                     ' A
            Call InputSet(25)
        Case vbKeyB                     ' B
            Call InputSet(40)
        Case vbKeyC                     ' C
            Call InputSet(38)
        Case vbKeyD                     ' D
            Call InputSet(27)
        Case vbKeyE                     ' E
            Call InputSet(15)
        Case vbKeyF                     ' F
            Call InputSet(28)
        Case vbKeyG                     ' G
            Call InputSet(29)
        Case vbKeyH                     ' H
            Call InputSet(30)
        Case vbKeyI                     ' I
            Call InputSet(20)
        Case vbKeyJ                     ' J
            Call InputSet(31)
        Case vbKeyK                     ' K
            Call InputSet(32)
        Case vbKeyL                     ' L
            Call InputSet(33)
        Case vbKeyM                     ' M
            Call InputSet(42)
        Case vbKeyN                     ' N
            Call InputSet(41)
        Case vbKeyO                     ' O
            Call InputSet(21)
        Case vbKeyP                     ' P
            Call InputSet(22)
        Case vbKeyQ                     ' Q
            Call InputSet(13)
        Case vbKeyR                     ' R
            Call InputSet(16)
        Case vbKeyS                     ' S
            Call InputSet(26)
        Case vbKeyT                     ' T
            Call InputSet(17)
        Case vbKeyU                     ' U
            Call InputSet(19)
        Case vbKeyV                     ' V
            Call InputSet(39)
        Case vbKeyW                     ' W
            Call InputSet(14)
        Case vbKeyX                     ' X
            Call InputSet(37)
        Case vbKeyY                     ' Y
            Call InputSet(18)
        Case vbKeyZ                     ' Z
            Call InputSet(36)
        Case vbKeyBack                  ' BackSpace
            Call InputSet(12)
        Case vbKeyReturn                ' Return
            Call InputSet(49)
        Case vbKeyEscape                ' Escape
            Call InputSet(50)
        Case vbKeyDelete                ' Delete
            Call InputSet(46)
        Case vbKeySpace                 ' Space
            Call InputSet(47)
        Case vbKeyCapital               ' Capital
            Call InputSet(48)
        Case vbKeyLeft                  ' ←
            Call InputSet(51)
        Case vbKeyDown                  ' ↓
            Call InputSet(52)
        Case vbKeyRight                 ' →
            Call InputSet(53)
        Case vbKeyUp                    ' ↑
            Call InputSet(54)
        Case 186                        ' :
            Call InputSet(34)
        Case 187                        ' +
            Call InputSet(35)
        Case 189                        ' -
            Call InputSet(10)
        Case 220                        ' \
            If sspKeyBtn(11).Enabled = True Then
                Call InputSet(11)
            End If
        Case 190                        ' .
            Call InputSet(45)
    End Select

End Sub

Public Sub UnloadKeyBorad()

    Unload Me

End Sub

Private Sub ToControlSendKey(KeyCode As Integer)

    Const WM_KEYDOWN = &H100
    Const WM_KEYUP = &H101

    Call SendMessage(Me.mKeyBoardCntl.hWnd, WM_KEYDOWN, KeyCode%, 0&)
    Call SendMessage(Me.mKeyBoardCntl.hWnd, WM_KEYUP, KeyCode%, 0&)

End Sub

Private Sub txtInputAfterData_LostFocus()
    
    intFocus% = txtInputAfterData.SelStart
    
End Sub
