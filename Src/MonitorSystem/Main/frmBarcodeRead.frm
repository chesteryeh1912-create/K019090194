VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmBarcodeRead 
   BorderStyle     =   3  '¬˘Ωu©T©wπÔ∏‹§Ë∂Ù
   Caption         =   "QR code Read"
   ClientHeight    =   8415
   ClientLeft      =   2595
   ClientTop       =   2565
   ClientWidth     =   13575
   ControlBox      =   0   'False
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   8415
   ScaleWidth      =   13575
   Tag             =   "BarcodeReadForm"
   Visible         =   0   'False
   Begin VB.Frame frmAll 
      BorderStyle     =   0  '®S¶≥ÆÿΩu
      Height          =   7530
      Left            =   0
      TabIndex        =   0
      Top             =   960
      Width           =   13530
      Begin VB.Frame frmCas 
         Caption         =   "Casette1"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5445
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Top             =   0
         Width           =   6675
         Begin Threed.SSPanel pnlLPCarrierID 
            Height          =   450
            Index           =   0
            Left            =   2310
            TabIndex        =   40
            Top             =   4305
            Width           =   4215
            _Version        =   65536
            _ExtentX        =   7435
            _ExtentY        =   794
            _StockProps     =   15
            BackColor       =   16777215
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BevelOuter      =   1
            Alignment       =   1
         End
         Begin VB.TextBox txtPJID 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   450
            Index           =   0
            Left            =   2295
            MaxLength       =   14
            TabIndex        =   30
            Top             =   3090
            Width           =   4215
         End
         Begin VB.TextBox txtCJID 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   450
            Index           =   0
            Left            =   2310
            MaxLength       =   16
            TabIndex        =   31
            Top             =   3705
            Width           =   4215
         End
         Begin VB.ListBox lstRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1635
            Index           =   0
            Left            =   2310
            TabIndex        =   9
            Top             =   1320
            Width           =   4215
         End
         Begin VB.TextBox txtWafer 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   450
            Index           =   0
            Left            =   2295
            MaxLength       =   16
            TabIndex        =   27
            Top             =   3720
            Width           =   4215
         End
         Begin VB.ComboBox cmbProNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   0
            ItemData        =   "frmBarcodeRead.frx":0000
            Left            =   2310
            List            =   "frmBarcodeRead.frx":0002
            Style           =   2  '≥ÊØ¬§U©‘¶°
            TabIndex        =   21
            Top             =   3720
            Width           =   4215
         End
         Begin VB.TextBox txtLot 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   450
            Index           =   0
            Left            =   2295
            MaxLength       =   16
            TabIndex        =   10
            Top             =   3120
            Visible         =   0   'False
            Width           =   4215
         End
         Begin Threed.SSCommand ClearPortButton 
            Height          =   915
            Index           =   0
            Left            =   5160
            TabIndex        =   16
            Top             =   240
            Width           =   1305
            _Version        =   65536
            _ExtentX        =   2293
            _ExtentY        =   1614
            _StockProps     =   78
            Caption         =   "Clear P1"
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
            Font3D          =   2
            Outline         =   0   'False
         End
         Begin Threed.SSCommand CopyPortButton 
            Height          =   915
            Index           =   0
            Left            =   2370
            TabIndex        =   20
            Top             =   240
            Width           =   1330
            _Version        =   65536
            _ExtentX        =   2346
            _ExtentY        =   1614
            _StockProps     =   78
            Caption         =   "Copy P1"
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
            Font3D          =   2
            Outline         =   0   'False
         End
         Begin Threed.SSCommand SlotRcpButton 
            Height          =   915
            Index           =   0
            Left            =   3780
            TabIndex        =   18
            Top             =   240
            Width           =   1305
            _Version        =   65536
            _ExtentX        =   2293
            _ExtentY        =   1614
            _StockProps     =   78
            Caption         =   "Slot P1"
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
            Font3D          =   2
            Outline         =   0   'False
         End
         Begin Threed.SSPanel pnlGUPCarrierID 
            Height          =   450
            Index           =   0
            Left            =   2310
            TabIndex        =   42
            Top             =   4875
            Width           =   4215
            _Version        =   65536
            _ExtentX        =   7435
            _ExtentY        =   794
            _StockProps     =   15
            BackColor       =   16777215
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BevelOuter      =   1
            Alignment       =   1
         End
         Begin VB.Label lblGUPCarrierID 
            Caption         =   "GUP Carrier ID"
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
            Left            =   120
            TabIndex        =   39
            Top             =   4920
            Width           =   2150
         End
         Begin VB.Label lblLPCarrierID 
            Caption         =   "LP Carrier ID"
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
            Left            =   120
            TabIndex        =   38
            Top             =   4365
            Width           =   2150
         End
         Begin VB.Label lblPJID 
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
            Index           =   0
            Left            =   120
            TabIndex        =   34
            Top             =   3150
            Width           =   2150
         End
         Begin VB.Label lblCJID 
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
            Index           =   0
            Left            =   120
            TabIndex        =   32
            Top             =   3765
            Width           =   2150
         End
         Begin VB.Label lblProNum 
            Caption         =   "Wafer"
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
            Left            =   120
            TabIndex        =   22
            Top             =   3720
            Width           =   1335
         End
         Begin VB.Label lblLot 
            Caption         =   "Lot ID"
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
            Left            =   120
            TabIndex        =   6
            Top             =   3120
            Width           =   1335
         End
         Begin VB.Label lblRecipeID 
            Caption         =   "Recipe"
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
            Left            =   120
            TabIndex        =   5
            Top             =   1320
            Width           =   1335
         End
      End
      Begin VB.Frame frmCas 
         Caption         =   "Casette2"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5430
         Index           =   1
         Left            =   6870
         TabIndex        =   4
         Top             =   0
         Width           =   6675
         Begin VB.TextBox txtPJID 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   450
            Index           =   1
            Left            =   2310
            MaxLength       =   14
            TabIndex        =   35
            Top             =   3120
            Width           =   4215
         End
         Begin VB.TextBox txtCJID 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   450
            Index           =   1
            Left            =   2310
            MaxLength       =   16
            TabIndex        =   36
            Top             =   3705
            Width           =   4215
         End
         Begin VB.ListBox lstRcpNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1635
            Index           =   1
            Left            =   2310
            TabIndex        =   11
            Top             =   1320
            Width           =   4215
         End
         Begin VB.TextBox txtWafer 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   450
            Index           =   1
            Left            =   2310
            MaxLength       =   16
            TabIndex        =   28
            Top             =   3720
            Width           =   4215
         End
         Begin VB.ComboBox cmbProNum 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   1
            Left            =   2310
            Style           =   2  '≥ÊØ¬§U©‘¶°
            TabIndex        =   23
            Top             =   3720
            Width           =   4215
         End
         Begin VB.TextBox txtLot 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   450
            Index           =   1
            Left            =   2310
            MaxLength       =   16
            TabIndex        =   12
            Top             =   3120
            Visible         =   0   'False
            Width           =   4215
         End
         Begin Threed.SSCommand ClearPortButton 
            Height          =   915
            Index           =   1
            Left            =   5100
            TabIndex        =   17
            Top             =   240
            Width           =   1330
            _Version        =   65536
            _ExtentX        =   2346
            _ExtentY        =   1614
            _StockProps     =   78
            Caption         =   "Clear P2"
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
            Font3D          =   2
            Outline         =   0   'False
         End
         Begin Threed.SSCommand SlotRcpButton 
            Height          =   915
            Index           =   1
            Left            =   3690
            TabIndex        =   19
            Top             =   240
            Width           =   1330
            _Version        =   65536
            _ExtentX        =   2346
            _ExtentY        =   1614
            _StockProps     =   78
            Caption         =   "Slot P2"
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
            Font3D          =   2
            Outline         =   0   'False
         End
         Begin Threed.SSPanel pnlLPCarrierID 
            Height          =   450
            Index           =   1
            Left            =   2310
            TabIndex        =   41
            Top             =   4305
            Width           =   4215
            _Version        =   65536
            _ExtentX        =   7435
            _ExtentY        =   794
            _StockProps     =   15
            BackColor       =   16777215
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BevelOuter      =   1
            Alignment       =   1
         End
         Begin Threed.SSPanel pnlGUPCarrierID 
            Height          =   450
            Index           =   1
            Left            =   2310
            TabIndex        =   45
            Top             =   4860
            Width           =   4215
            _Version        =   65536
            _ExtentX        =   7435
            _ExtentY        =   794
            _StockProps     =   15
            BackColor       =   16777215
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BevelOuter      =   1
            Alignment       =   1
         End
         Begin VB.Label lblGUPCarrierID 
            Caption         =   "GUP Carrier ID"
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
            Left            =   120
            TabIndex        =   44
            Top             =   4905
            Width           =   2150
         End
         Begin VB.Label lblLPCarrierID 
            Caption         =   "LP Carrier ID"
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
            Left            =   120
            TabIndex        =   43
            Top             =   4350
            Width           =   2150
         End
         Begin VB.Label lblPJID 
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
            Index           =   1
            Left            =   120
            TabIndex        =   37
            Top             =   3150
            Width           =   2150
         End
         Begin VB.Label lblCJID 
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
            Index           =   1
            Left            =   120
            TabIndex        =   33
            Top             =   3765
            Width           =   2145
         End
         Begin VB.Label lblProNum 
            Caption         =   "Wafer"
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
            Left            =   120
            TabIndex        =   24
            Top             =   3720
            Visible         =   0   'False
            Width           =   1335
         End
         Begin VB.Label lblLot 
            Caption         =   "Lot ID"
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
            Left            =   120
            TabIndex        =   8
            Top             =   3120
            Visible         =   0   'False
            Width           =   1335
         End
         Begin VB.Label lblRecipeID 
            Caption         =   "Recipe"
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
            Left            =   120
            TabIndex        =   7
            Top             =   1320
            Width           =   1335
         End
      End
      Begin VB.Frame frmMsg 
         Height          =   735
         Left            =   120
         TabIndex        =   1
         Top             =   5505
         Width           =   13410
         Begin VB.Label lblError 
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   375
            Left            =   120
            TabIndex        =   2
            Top             =   210
            Width           =   13140
         End
      End
      Begin Threed.SSCommand CancelButton 
         Height          =   915
         Index           =   0
         Left            =   4320
         TabIndex        =   14
         Top             =   6405
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "CANCEL"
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
         Enabled         =   0   'False
         Font3D          =   2
         Outline         =   0   'False
      End
      Begin Threed.SSCommand OKButton 
         Height          =   915
         Index           =   0
         Left            =   2745
         TabIndex        =   13
         Top             =   6405
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "OK"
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
         Enabled         =   0   'False
         Font3D          =   2
         Outline         =   0   'False
      End
      Begin Threed.SSCommand ExitButton 
         Height          =   915
         Left            =   360
         TabIndex        =   15
         Top             =   6405
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "Exit"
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
         Font3D          =   2
         Outline         =   0   'False
      End
      Begin Threed.SSCommand CancelButton 
         Height          =   915
         Index           =   1
         Left            =   10200
         TabIndex        =   25
         Top             =   6405
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "CANCEL"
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
         Enabled         =   0   'False
         Font3D          =   2
         Outline         =   0   'False
      End
      Begin Threed.SSCommand OKButton 
         Height          =   915
         Index           =   1
         Left            =   8640
         TabIndex        =   26
         Top             =   6405
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "OK"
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
         Enabled         =   0   'False
         Font3D          =   2
         Outline         =   0   'False
      End
   End
   Begin VB.Timer timMain 
      Left            =   0
      Top             =   0
   End
   Begin Threed.SSPanel MessagePanel 
      Height          =   1000
      Left            =   0
      TabIndex        =   29
      Top             =   0
      Width           =   13510
      _Version        =   65536
      _ExtentX        =   23830
      _ExtentY        =   1764
      _StockProps     =   15
      Caption         =   "         Give the QR code of the work slip in Read"
      ForeColor       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   14.25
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
      Begin VB.OptionButton OptProcessMode 
         Caption         =   "Peeling"
         BeginProperty Font 
            Name            =   "Consolas"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Index           =   2
         Left            =   2220
         TabIndex        =   48
         Top             =   480
         Visible         =   0   'False
         Width           =   1400
      End
      Begin VB.OptionButton OptProcessMode 
         Caption         =   "Laser+Demount"
         BeginProperty Font 
            Name            =   "Consolas"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Index           =   1
         Left            =   810
         TabIndex        =   47
         Top             =   480
         Visible         =   0   'False
         Width           =   2200
      End
      Begin VB.OptionButton OptProcessMode 
         Caption         =   "Production"
         BeginProperty Font 
            Name            =   "Consolas"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Index           =   0
         Left            =   240
         TabIndex        =   46
         Top             =   390
         Value           =   -1  'True
         Visible         =   0   'False
         Width           =   2000
      End
      Begin VB.Label lblProcessMode 
         Caption         =   "processmode"
         BeginProperty Font 
            Name            =   "Consolas"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   210
         TabIndex        =   49
         Top             =   180
         Visible         =   0   'False
         Width           =   3600
      End
   End
End
Attribute VB_Name = "frmBarcodeRead"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ÉEÉFÉnÅ[îçó£ëïíu
'
'           [ frmBarcodeRead ]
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
' Ins. 2015/11/02 by Y.Tanabe ***>
Private Const DEFP_MY_PWFUNCNO2 As Integer = 105        ' ÉçÉbÉgÉXÉ^Å[ÉgÇÃã@î\î‘çÜ
' <***

Private WithEvents m_frmPassIn  As frmPasswordInput
Attribute m_frmPassIn.VB_VarHelpID = -1
                                                        ' ÉpÉXÉèÅ[Éhì¸óÕÉtÉHÅ[ÉÄÇ÷ÇÃéQè∆
Private m_hPassIn               As Integer
Private m_intAuthState          As Integer              ' îFèÿèÛë‘Åi0:Ç‹Çæ 1:îFèÿíÜ 2:îFèÿçœÇ›)

Private Const DEFP_SLOT_MIN  As Integer = 1             ' Slot Minñáêî
Private Const DEFP_SLOT_MAX  As Integer = 13            ' Slot Maxñáêî
Private Const DEFP_SLOT_MAX2  As Integer = 12           ' Slot Maxñáêî(25ñáÇÃéûPort2)
Private Const DEFP_LOT_MAX  As Integer = 25             ' Lot Maxñáêî

Private Const DEFP_FOCUS_COLOR  As Long = &HFFFFC0      ' åªç›ÉtÉHÅ[ÉJÉXÇÃÇ†ÇÈèÍèäï\é¶êF

' Ins. 2015/10/13 by Y.Tanabe ***>
Private Enum E_Inspected
    Upper = 1                                           ' 1:åüç∏∂æØƒè„íi
    Lower                                               ' 2:åüç∏∂æØƒâ∫íi
End Enum
' <***

Private m_lngNonFocusColor      As Long                 ' í èÌï\é¶êF

Private m_clsRcpList            As New StringListClass  ' åªç›”∞ƒﬁ⁄ºÀﬂÿΩƒ
Private m_intMode               As Integer              ' åªç›”∞ƒﬁî‘çÜ
Private m_intCasNum             As Integer              ' ∂æØƒî‘çÜ
Private m_clsOpal               As New OpalClass        ' îƒóp
Private m_clsSelectedRcp        As New StringListClass  ' ëIë⁄ºÀﬂì‡óe
Private m_intRecipeIdx(1 To 2, 1 To DEFP_LOT_MAX)   As Integer ' ÉåÉVÉsNo
' Ins. 2015/10/06 by Y.Tanabe ***>
Private m_intInsSlotNo(1 To 2, 1 To 2) As Integer       ' åüç∏éwíËΩ€Øƒ (∂æØƒî‘çÜ, è„íi/â∫íi)
' <***
'
'Private Sub Form_Unload(Cancel As Integer)
'
'
'    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'    ''' >> martin 20170723
'
'
'    Dim lngValue            As Long
'    Dim lngPC_Addr1         As Long
'    Dim lngCount            As Long
'    Dim strComMsg           As String
'    Dim intRet              As Integer
'    Dim lngProcessMode     As Long
'
'
'    frmBarcodeRead.OptProcessMode(0).Value = True     ''' martin 20170722
'
'    lngProcessMode& = 0&             ''' Production
'
'    '''
'
'    lngPC_Addr1& = 1045&
'    lngValue& = lngProcessMode&
'
'    Call subSetMelsecData_Word(lngPC_Addr1&, lngValue&)                         ''' , enumMelsecDevice.emdDeviceR)
'
'    lngCount& = 1
'    strComMsg$ = "Write To D1045"
'    intRet% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr1, lngCount&)                   '''', enumMelsecDevice.emdDeviceR)
'
'    ''' << martin 20170723
'    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'
'
'
'
'
'End Sub

Private Sub lstRcpNum_Click(Index As Integer)
    
    Dim pLine   As New StringListClass
    
    Call pLine.Clear
    
    pLine.CommaText$ = m_clsRcpList.Strings$(lstRcpNum(Index%).ListIndex%)
    If (pLine.Strings$(0) = "0") Or (m_clsSelectedRcp.Strings$(Index%) <> pLine.Strings$(0)) Then
        m_clsSelectedRcp.Strings$(Index%) = pLine.Strings$(0)   ' ëIë⁄ºÀﬂî‘çÜ
        Call SetRcpIndex(Index%)
        
        txtPJID(Index) = pLine.RecipeName               ''' martin 20170613

    End If
    
End Sub
'----------------------------------------------------------------------------

Public Sub DisplayForm()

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
        intResult% = password.PasswordCheck(m_hPassIn%, intLevel%, , , , Me)

        If intResult% = 0 Then
            If m_intAuthState = AUTH_NONE Then      ' îFèÿíÜÇ…
                m_intAuthState = AUTH_NOW
            End If
        Else
            Call m_frmPassIn_AuthTerminate(PASS_AUTH_NG)
        End If
    End If
    Call zsubInitRcpCombo
    lstRcpNum(0).SetFocus
    timMain.Interval = 500
    timMain.Enabled = True

End Sub
'----------------------------------------------------------------------------

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)

End Sub
'----------------------------------------------------------------------------


Public Sub GetSlotRcpData(ByRef intRecipeNo() As Integer, ByVal intCasNo As Integer, ByRef intInspectSlotNo() As Integer)
    Dim intNum      As Integer
    
    For intNum% = 1 To DEFP_LOT_MAX
        intRecipeNo(intNum%) = m_intRecipeIdx(intCasNo%, intNum%)
    Next
    
    intInspectSlotNo(E_Inspected.Upper) = m_intInsSlotNo(intCasNo%, E_Inspected.Upper)
    intInspectSlotNo(E_Inspected.Lower) = m_intInsSlotNo(intCasNo%, E_Inspected.Lower)
    
End Sub
'----------------------------------------------------------------------------

Public Sub SetSlotRcpData(ByRef intRecipeNo() As Integer, ByVal intCasNo As Integer, ByRef intInspectSlotNo() As Integer)
    Dim intNum      As Integer
    
    For intNum% = 1 To DEFP_LOT_MAX
        m_intRecipeIdx(intCasNo%, intNum%) = intRecipeNo(intNum%)
    Next
    
    m_intInsSlotNo(intCasNo%, E_Inspected.Upper) = intInspectSlotNo(E_Inspected.Upper)
    m_intInsSlotNo(intCasNo%, E_Inspected.Lower) = intInspectSlotNo(E_Inspected.Lower)
    
End Sub
'----------------------------------------------------------------------------

Private Sub SetRcpIndex(Index As Integer)
    Dim intLp       As Integer
    Dim intPortNum  As Integer
    
    For intLp% = 1 To DEFP_LOT_MAX%
        intPortNum% = fncGetLPNumber(Index% + 1)
        
        If IsExists_PortNum(intPortNum%) Then
            If GetSlotProcStatus(intPortNum%, intLp%) > 0 Then
                m_intRecipeIdx(Index% + 1, intLp%) = lstRcpNum(Index).ListIndex%
            Else
                m_intRecipeIdx(Index% + 1, intLp%) = 0
            End If
        End If
    Next intLp%
End Sub

' ÉtÉHÅ[ÉÄÉçÅ[Éh
Private Sub Form_Load()

    ' ïœêîêÈåæ
    Dim intLp       As Integer
    Dim intLp2      As Integer
    Dim lngAns      As Long
    Dim lngMax      As Long
    Dim lngLp       As Long
    Dim pLine       As New StringListClass
    Dim strNotSel   As String
    Dim intMax      As Integer
    Dim intPortCount As Integer
    
    intPortCount% = 2
    
    For intLp% = 1 To intPortCount%
        If g_typSystemParam.typWaferMax.intWaferCountUse% = 0 Then
            cmbProNum(intLp% - 1).Visible = False
            txtWafer(intLp% - 1).Visible = False
            lblProNum(intLp% - 1).Visible = False
            Call m_clsSelectedRcp.Add&("0") ' ëIë⁄ºÀﬂî‘çÜÇÃèâä˙ílÇæØƒ
        
        Else
            cmbProNum(intLp% - 1).Visible = False
        
            Call m_clsSelectedRcp.Add&("0") ' ëIë⁄ºÀﬂî‘çÜÇÃèâä˙ílÇæØƒ
        End If
    Next intLp%
    
    For intLp% = 1 To intPortCount%
        lblLot(intLp% - 1).Visible = False
        txtLot(intLp% - 1).Visible = False
    Next intLp%
    
    Me.Caption = "Lot Start"
    OKButton(0).Caption = "OK"
    CancelButton(0).Caption = "Cancel"
    OKButton(1).Caption = "OK"
    CancelButton(1).Caption = "Cancel"
    SlotRcpButton(0).Caption = "SlotRcp"
    SlotRcpButton(1).Caption = "SlotRcp"
    ExitButton.Caption = "Exit Sub"
    ClearPortButton(0).Caption = "Clear"
    ClearPortButton(1).Caption = "Clear"
    CopyPortButton(0).Caption = "Copy"
    If g_typSystemParam.typWaferMax.intWaferCountUse% = 0 Then
        MessagePanel.Caption = "Select recipe, input LotID"
    Else
        MessagePanel.Caption = "Select recipe, input LotID" & vbCrLf & "and Wafer numbers."
    End If
    frmCas(0).Caption = "LP1"
    frmCas(1).Caption = "LP2"
    lblRecipeID(0).Caption = "Recipe"
    lblRecipeID(1).Caption = "Recipe"
    lblProNum(0).Caption = "Wafer"
    lblProNum(1).Caption = "Wafer"
    lblLot(0).Caption = "Lot ID"
    lblLot(1).Caption = "Lot ID"
    lblPJID(0).Caption = "Process Job ID"
    lblPJID(1).Caption = "Process Job ID"
    lblCJID(0).Caption = "Control Job ID"
    lblCJID(1).Caption = "Control Job ID"

    OKButton(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Return).strFileName)
    OKButton(1).Picture = LoadPicture(ToolBerBmpData(eTBR_Return).strFileName)
    OKButton(0).ToolTipText = ToolBerBmpData(eTBR_Ok).strText
    OKButton(1).ToolTipText = ToolBerBmpData(eTBR_Ok).strText
    CancelButton(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Cancel).strFileName)
    CancelButton(0).ToolTipText = ToolBerBmpData(eTBR_Cancel).strText
    CancelButton(1).Picture = LoadPicture(ToolBerBmpData(eTBR_Cancel).strFileName)
    CancelButton(1).ToolTipText = ToolBerBmpData(eTBR_Cancel).strText
    ExitButton.Picture = LoadPicture(ToolBerBmpData(eTBR_ExitSub).strFileName)
    ExitButton.ToolTipText = ToolBerBmpData(eTBR_ExitSub).strText
    ClearPortButton(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Clear).strFileName)
    ClearPortButton(0).ToolTipText = ToolBerBmpData(eTBR_Clear).strText
    ClearPortButton(1).Picture = LoadPicture(ToolBerBmpData(eTBR_Clear).strFileName)
    ClearPortButton(1).ToolTipText = ToolBerBmpData(eTBR_Clear).strText
    CopyPortButton(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Copy).strFileName)
    CopyPortButton(0).ToolTipText = ToolBerBmpData(eTBR_Copy).strText
    SlotRcpButton(0).Picture = LoadPicture(ToolBerBmpData(eTBR_RecipeSelect).strFileName)
    SlotRcpButton(0).ToolTipText = ToolBerBmpData(eTBR_RecipeSelect).strText
    SlotRcpButton(1).Picture = LoadPicture(ToolBerBmpData(eTBR_RecipeSelect).strFileName)
    SlotRcpButton(1).ToolTipText = ToolBerBmpData(eTBR_RecipeSelect).strText

    ' MassagePanel
    MessagePanel.ForeColor = MessagePanel.BackColor

    ' Button
    OKButton(0).Enabled = False
    CancelButton(0).Enabled = False
    OKButton(1).Enabled = False
    CancelButton(1).Enabled = False
    If g_typSystemParam.typRecipe.intRecipeUnit% = 0 Then
        SlotRcpButton(0).Visible = False
        SlotRcpButton(1).Visible = False
    Else
        SlotRcpButton(0).Visible = True
        SlotRcpButton(1).Visible = True
    End If
    
    If intPortCount% = 1 Then
        frmCas(1).Visible = False
        CopyPortButton(0).Visible = False
        Me.Width = Me.Width - frmCas(0).Width
        MessagePanel.Width = frmCas(0).Width
        frmMsg.Width = frmCas(0).Width
        lblError.Width = frmCas(0).Width - 150
        ExitButton.Left = frmCas(0).Left
        CancelButton(0).Left = frmCas(0).Left + frmCas(0).Width - CancelButton(0).Width
        OKButton(0).Left = CancelButton(0).Left - OKButton(0).Width - 30
    End If
    '
    Call CenterMovetoForm(Me)
    ' SlotèÓïÒÇå©Ç¶ÇÈólÇ…Ç∑ÇÈà◊!!
    Me.Left = Me.Left + 1000

    ' îFèÿÇ‹Çæ
    m_intAuthState = AUTH_NONE
    
'
'
'    '''''''''''''''''''''''''''''''''''''''''''''''''''''
'    Dim i As Integer
'
'    For i = 0 To 1 Step 1
'        lstRcpNum(i).ListIndex% = 0
'    '    txtLot(Index%).Text = ""
'        cmbProNum(i).ListIndex% = -1
'    '    txtWafer(Index%).Text = ""
'    Next

    
    
    
    
'
'    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'    ''' >> martin 20170723
'
'
'    Dim lngValue            As Long
'    Dim lngPC_Addr1         As Long
'    Dim lngCount            As Long
'    Dim strComMsg           As String
'    Dim intRet              As Integer
'    Dim lngProcessMode     As Long
'
'
'    frmBarcodeRead.OptProcessMode(0).Value = True     ''' martin 20170722
'
'    lngProcessMode& = 0&             ''' Production
'
'    '''
'
'    lngPC_Addr1& = 1045&
'    lngValue& = lngProcessMode&
'
'    Call subSetMelsecData_Word(lngPC_Addr1&, lngValue&)                         ''' , enumMelsecDevice.emdDeviceR)
'
'    lngCount& = 1
'    strComMsg$ = "Write To D1045"
'    intRet% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr1, lngCount&)                   '''', enumMelsecDevice.emdDeviceR)
'
'    ''' << martin 20170723
    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    

    
End Sub
'----------------------------------------------------------------------------

Private Sub zsubInitRcpCombo()
        
    Dim lngAns      As Long
    Dim lngLp       As Long
    Dim intRcpNum   As Integer
    Dim intIndex    As Integer
    Dim intLp       As Integer
    Dim intMax      As Integer
    Dim strNotSel   As String
    Dim pLine       As New StringListClass
    
    intMax% = 2

    ' ⁄ºÀﬂ∫›ŒﬁÇÃ±≤√—æØƒ
    Call m_clsRcpList.Clear
    lngAns& = fncGetRcpIdList&(g_intWaferMode%, m_clsRcpList)
    If lngAns& <> 0 Then
        ' log
    End If
        strNotSel$ = "0,Not selected recipe,"
    Call m_clsRcpList.Insert(0, strNotSel$)
    
    For intLp% = 1 To intMax%
        lstRcpNum(intLp% - 1).Clear
        lngLp& = 0
        Do While lngLp& < m_clsRcpList.Count&
            Call pLine.Clear
            pLine.CommaText$ = m_clsRcpList.Strings$(lngLp&)
            lstRcpNum(intLp% - 1).AddItem Left(pLine.Strings$(1) & Space(25), 21)
            lngLp& = lngLp& + 1
        Loop
        intRcpNum% = m_clsOpal.CIntDef%(m_clsSelectedRcp.Strings$(intLp% - 1))
        If intRcpNum% = 0 Then
            intIndex% = 0
        Else
            lngAns& = zfunGetCmbNum(intRcpNum%, intIndex%)
            If lngAns& <> 0 Then
                ' äYìñ⁄ºÀﬂÇ™çÌèúÇ≥ÇÍÇΩ?
                intIndex% = 0
            End If
        End If
        lstRcpNum(intLp% - 1).ListIndex% = intIndex%
        lstRcpNum(intLp% - 1).ListIndex% = 0
        ' ëOâÒégópÇµÇΩÉåÉVÉsÇÉZÉbÉgÇ∑ÇÈ
        Call SetRcpIndex(intLp% - 1)
    Next intLp%
    
    m_intMode% = g_intWaferMode%
        

End Sub

Private Function zfunGetRcpIdList(ByVal intMode As Integer, _
                                  ByRef pList As StringListClass) As Long
    
    Dim lngRet      As Long
    Dim lngLp       As Long
    Dim lngMax      As Long
    Dim lngAns      As Long
    Dim lngType     As Long
    Dim strNotSelect As String
    Dim strRcpID    As String
    Dim strLog      As String
    Dim strDesc     As String
    Dim pLine       As New StringListClass
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "zfunGetRcpIdList"
    lngRet& = -1
    
    If pList Is Nothing Then
        GoTo ExitFunc
    End If
    
    lngMax& = RecipeFileControl.fncGetMaxRecipeCount&
    lngLp& = 1

        strNotSelect$ = "Not selected recipe"

    Call pList.Clear
    Call pList.Add&("0," & strNotSelect$)    ' êÊì™çsópÇ…ãÛ?ílÇó\ÇﬂæØ?????

    Do Until lngMax& < lngLp&
        Call RecipeFileControl.RecipeTypeGetByRcpNum&(lngLp&, lngType&)

        If lngType& = intMode% Then
            ' ”∞ƒﬁÇ™àÍívÇµÇΩ
            strRcpID$ = g_typRecipeData(lngLp&).strRecipeID$

            If Trim$(strRcpID$) <> "" Then
                ' ⁄ºÀﬂIDÇ™?ÇËñ¢égóp⁄ºÀﬂÇ≈ÇÕÇ»Ç¢
                Call pLine.Clear
                Call pLine.Add&(CStr(lngLp&))
                Call pLine.Add&(strRcpID$)
                Call pLine.Add&(g_typRecipeData(lngLp&).strRecipeEntDate$)
                Call pList.Add&(pLine.CommaText$)
            End If
        End If

        lngLp& = lngLp& + 1
    Loop
    
    lngRet& = 0
    
ExitFunc:

    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], Mode:[" & intMode% & "]", True)
    End If

    On Error GoTo 0
    zfunGetRcpIdList& = lngRet&
    Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitFunc
End Function

' ⁄ºÀﬂëIë∫›ŒﬁÇÃÿΩƒ≤›√ﬁØ∏ΩÇå≥Ç…,⁄ºÀﬂî‘çÜÇ∆⁄ºÀﬂï“èWì˙ÇéÊìæÇ∑ÇÈ
Private Function zfunGetRcpNum(ByVal intIndex As Integer, _
                               ByRef intRcpNum As Integer, _
                               ByRef strRcpEnt As String) As Long
    
    Dim lngRet      As Long
    Dim lngMax      As Long
    Dim lngLp       As Long
    Dim intAns      As Integer
    Dim strLog      As String
    Dim strDesc     As String
    Dim pOpal       As New OpalClass
    Dim pLine       As New StringListClass
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    lngRet& = -1
    strLog$ = "zfunGetRcpNum"
    
    intRcpNum% = 0
    strRcpEnt$ = ""
    
    If intIndex% < 0 Or m_clsRcpList.Count& <= intIndex% Then
        ' à¯êî≤›√ﬁØ∏ΩîÕàÕ¥◊∞
        GoTo ExitFunc
    End If
    
    Call pLine.Clear
    pLine.CommaText$ = m_clsRcpList.Strings$(intIndex%)
    intAns% = pOpal.CIntDef%(pLine.Strings$(0))
    
    If intAns% < 1 Then
        ' ⁄ºÀﬂî‘çÜ¥◊∞(Ç±Ç±Ç…ÇÕóàÇ»Ç¢ Ωﬁ)
        GoTo ExitFunc
    End If
    
    intRcpNum% = intAns%            ' ⁄ºÀﬂID
    strRcpEnt$ = pLine.Strings$(2)  ' ⁄ºÀﬂìoò^ì˙
    lngRet& = 0

ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], ID:[" & intIndex% & "]", True)
    End If
    On Error GoTo 0
    zfunGetRcpNum& = lngRet&
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

' ⁄ºÀﬂî‘çÜÇå≥Ç…,⁄ºÀﬂëIë∫›ŒﬁÇÃÿΩƒ≤›√ﬁØ∏Ωî‘çÜÇéÊìæÇ∑ÇÈ
Private Function zfunGetCmbNum(ByVal intRcpNum As Integer, _
                               ByRef intIndex As Integer) As Long
    
    Dim lngRet      As Long
    Dim lngMax      As Long
    Dim lngLp       As Long
    Dim strLog      As String
    Dim pOpal       As New OpalClass
    Dim pLine       As New StringListClass
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    lngRet& = -1
    strLog$ = "zfunGetCmbNum"
    intIndex% = 0
    
    lngMax& = m_clsRcpList.Count&
    lngLp& = 0
    Do While lngLp& < lngMax&
        pLine.CommaText$ = m_clsRcpList.Strings$(lngLp&)
        If pLine.Strings$(0) = CStr(intRcpNum%) Then
            intIndex% = CInt(lngLp&)
            lngRet& = 0
        End If
        lngLp& = lngLp& + 1
    Loop
    
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], RcpNo:[" & intRcpNum% & "]", True)
    End If
    On Error GoTo 0
    zfunGetCmbNum& = lngRet&
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

Private Sub m_frmPassIn_AuthTerminate(intResult As PasswordAuthResultConst)

    'ÉnÉìÉhÉãÇÃäJï˙
    Call password.ReleasePassInHandle(m_hPassIn)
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
            MessagePanel.ForeColor = RGB(0, 0, 0)

        Case PASS_AUTH_SUPERUSER
            m_intAuthState = AUTH_FINISHED

            'É{É^ÉìÇÃóLå¯âª
            MessagePanel.ForeColor = RGB(0, 0, 0)

    End Select

End Sub
'----------------------------------------------------------------------------

Private Sub SlotRcpButton_Click(Index As Integer)

    Load frmSlotRcpSelect
    Call frmSlotRcpSelect.DisplayForm(Index% + 1)
    ' Rep. 2015/10/06 by Y.Tanabe ***>
    'frmSlotRcpSelect.Show vbModal, frmBarcodeRead
    frmSlotRcpSelect.Show , frmBarcodeRead
    Call FormInputDisable
    ' <***

End Sub
'----------------------------------------------------------------------------

' Ins. 2015/10/06 by Y.Tanabe ***>
' ÉfÅ[É^ÇÃì¸óÕÇã÷é~Ç∑ÇÈ
Private Sub FormInputDisable()

    Dim Lp1             As Integer
    
    For Lp1% = 0 To 1
    
        ' åªç›ÇÃèÛë‘ÇãLâØÇ∑ÇÈ
        If OKButton(Lp1%).Enabled Then
            OKButton(Lp1%).Tag = "True"
        Else
            OKButton(Lp1%).Tag = ""
        End If
        If CancelButton(Lp1%).Enabled Then
            CancelButton(Lp1%).Tag = "True"
        Else
            CancelButton(Lp1%).Tag = ""
        End If
                    
        OKButton(Lp1%).Enabled = False
        CancelButton(Lp1%).Enabled = False
        frmCas(Lp1%).Enabled = False
    Next Lp1%
    
    timMain.Enabled = False

End Sub

' ÉfÅ[É^ÇÃì¸óÕÇãñâ¬Ç∑ÇÈ
Public Sub FormInputPossible()

    Dim Lp1             As Integer
    
    For Lp1% = 0 To 1
        ' ëOâÒÇÃèÛë‘ÇéÊìæÇ∑ÇÈ
        OKButton(Lp1%).Enabled = OKButton(Lp1%).Tag <> ""
        CancelButton(Lp1%).Enabled = CancelButton(Lp1%).Tag <> ""

        OKButton(Lp1%).Tag = ""
        CancelButton(Lp1%).Tag = ""
        frmCas(Lp1%).Enabled = True
    Next Lp1%
    
    timMain.Enabled = True

End Sub
' <***

Private Sub timMain_Timer()

    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim intPortMax      As Integer
    Dim intPortKind     As Integer
    Dim intPortGrp      As Integer
    Dim intLPNum        As Integer
    Dim intUPNum        As Integer
    Dim intGUPNum       As Integer
    Dim intLPBatchNum   As Integer
    Dim intUPBatchNum   As Integer
    Dim intGUPBatchNum  As Integer
    Dim intMax          As Integer
    Dim strLPID         As String
    Dim strUPID         As String
    Dim strGUPID        As String
    Dim blnOK           As Boolean
    Dim blnCancel       As Boolean
    
    intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
    
    intMax% = 2

    For Lp1% = 1 To intMax%
        blnOK = False
        blnCancel = False
    
        ' ÉIÉt?ÉC? or ÉI??ÉC??Å[ÉJ?
        If Not IsOnlineRemoteState() Then

            ' é©ìÆãNìÆ?
            If fncGetAutoStartup() Then
                
                intLPNum% = fncGetLPNumber(Lp1%)
                intLPBatchNum% = GetCarrierBatchNumber(intLPNum%)
                intPortGrp% = g_typSystemParam.typLoadPort(intLPNum%).intPortGroup%
                
                If intLPNum% > 0 And (0 < intLPBatchNum% And intLPBatchNum% <= MDEF_BAT_MAX%) Then
                
                    If Get_MIC(intLPNum%) Then
                        If IsPossible_CreateNewObject(intLPNum%) Then

                            ' CarreirID OK
                            If IsCarrierIDReadComp(intLPNum%) Then

                                ' MappingäÆóπ
                                If IsSlotMapVerificationOK(intLPNum%) Then
                                    If Not fncGetProStartReq(intPortGrp%) Then
                                        ' ?çHéwé¶â¬î\
                                        blnOK = True
                                    End If
                                End If
                            End If
                            
                            If Not fncGetProStartReq(intPortGrp%) Then
                                ' ÉL??ÉZ?â¬î\
                                blnCancel = True
                            End If
                        End If
                    End If
                End If
            End If
        End If
        
        'Ins. 2016/02/10 by Y.Tanabe ***>
        If g_blnLotStartProcess(Lp1%) Then
            blnOK = False
        End If

        '<***
        
        If OKButton(Lp1% - 1).Enabled <> blnOK Then
            OKButton(Lp1% - 1).Enabled = blnOK
        End If

        If CancelButton(Lp1% - 1).Enabled <> blnCancel Then
            CancelButton(Lp1% - 1).Enabled = blnCancel
        End If
        
        For Lp2% = 1 To intPortMax%
            intPortKind% = g_typSystemParam.typLoadPort(Lp2%).intPortKind%
            intPortGrp% = g_typSystemParam.typLoadPort(Lp2%).intPortGroup%
            
            ' ∏ﬁŸ∞Ãﬂî‘?Ç™àÍív
            If intPortGrp% = Lp1% Then
                If intPortKind% = CInt(E_PortKind.LoadPort) Then
                    intLPNum% = g_typSystemParam.typLoadPort(Lp2%).intPortNum%
                    intLPBatchNum% = GetCarrierBatchNumber(intLPNum%)
                    
                ElseIf intPortKind% = CInt(E_PortKind.UnloadPort) Then
                    intUPNum% = g_typSystemParam.typLoadPort(Lp2%).intPortNum%
                    intUPBatchNum% = GetCarrierBatchNumber(intUPNum%)
                
                ElseIf intPortKind% = CInt(E_PortKind.GlassUnloadPort) Then
                    intGUPNum% = g_typSystemParam.typLoadPort(Lp2%).intPortNum%
                    intGUPBatchNum% = GetCarrierBatchNumber(intGUPNum%)
                End If
            End If

        Next Lp2%
        
        ' LP MIC On
        If Get_MIC(intLPNum%) Then
            strLPID$ = Get_PortCarrierID(intLPNum%)

            If pnlLPCarrierID(Lp1% - 1).Tag <> strLPID$ Then
                pnlLPCarrierID(Lp1% - 1).Caption = strLPID$
                pnlLPCarrierID(Lp1% - 1).Tag = strLPID$
            End If
            
            strGUPID$ = ""

            ' î¿ì¸?ÇÃLPÇÃÉoÉbÉ`î‘?Ç∆ìØÇ∂
            If intGUPBatchNum% = intLPBatchNum% Then
                strGUPID$ = Get_PortCarrierID(intGUPNum%)
            End If

            If pnlGUPCarrierID(Lp1% - 1).Tag <> strGUPID$ Then
                pnlGUPCarrierID(Lp1% - 1).Caption = strGUPID$
                pnlGUPCarrierID(Lp1% - 1).Tag = strGUPID$
            End If
            
        Else

            If pnlLPCarrierID(Lp1% - 1).Tag <> "" Then
                pnlLPCarrierID(Lp1% - 1).Caption = ""
                pnlLPCarrierID(Lp1% - 1).Tag = ""
            End If

            If pnlGUPCarrierID(Lp1% - 1).Tag <> "" Then
                pnlGUPCarrierID(Lp1% - 1).Caption = ""
                pnlGUPCarrierID(Lp1% - 1).Tag = ""
            End If
        End If

    Next Lp1%

    ''''''''''''''''''
    '' >> martin 20170727

    Dim lngWork             As Long
    Dim lngPlcAddr          As Long

    lngPlcAddr& = 1361&

    lngWork& = fncGetMelsecData_Word(lngPlcAddr&)

    If lngWork& = 0 Then        ''' production
        frmBarcodeRead.lblProcessMode.Caption = "Production"
    ElseIf lngWork& = 1 Then    ''' laser+demount
        frmBarcodeRead.lblProcessMode.Caption = "Only Laser+Demount"
    ElseIf lngWork& = 2 Then    ''' peeling
        frmBarcodeRead.lblProcessMode.Caption = "Only Peeling"
    Else
        frmBarcodeRead.lblProcessMode.Caption = vbNullString
    End If

    '' << martin 20170727
    ''''''''''''''''''''''''''

End Sub
'----------------------------------------------------------------------------

Private Sub OKButton_Click(Index As Integer)
    
    ' ïœêîêÈåæ
    Dim blnRet                          As Boolean
    Dim intLp1                          As Integer
    Dim intRet                          As Integer
    Dim intMax                          As Integer
    Dim intCasNum                       As Integer
    Dim intWaferNum                     As Integer
    Dim intBatNum                       As Integer
    Dim intRcpNum                       As Integer
    Dim intProcNum                      As Integer
    Dim intPortNum                      As Integer
    Dim intPosKind                      As Integer
    Dim intPRJobCount                   As Integer
    Dim lngAns                          As Long
    Dim strLog                          As String
    Dim strMessage                      As String
    Dim strPJID                         As String
    Dim strCJID                         As String
    Dim strData                         As String
    Dim strLPCID                        As String
    Dim strUPCID                        As String
    Dim strGUPCID                       As String
    Dim intRecipeNo(1 To DEFP_LOT_MAX%) As Integer
    Dim pPPID                           As StringListClass
    Dim pPRJOBID                        As StringListClass
        
    ContinueRun(Index) = True ' 20260211 Chester
    
    
'    g_OKno = Index
    
    
    'S 20160316 T.HYODO ämíËÇµÇƒÇ©ÇÁñ≥å¯Ç…Ç∑ÇÈ
    g_blnLotStartProcess(Index% + 1) = True
    '<***

    ' Ins. 2015/11/02 by Y.Tanabe ***>
    blnRet = CheckExecuteEnabled(DEFP_MY_PWFUNCNO2%)
    If Not blnRet Then        ' No Account

        strMessage$ = "There is no executed authority."

        Call frmMsgBox.ShowMessageBox(, strMessage$, 5000)
        'S 20160316 T.HYODO ämíËÇµÇ»Ç¢Ç≈î≤ÇØÇΩèÍçáÇÕÅAÉtÉâÉOå≥Ç…ñﬂÇ∑
        g_blnLotStartProcess(Index% + 1) = False
        'E 20160316 T.HYODO ämíËÇµÇ»Ç¢Ç≈î≤ÇØÇΩèÍçáÇÕÅAÉtÉâÉOå≥Ç…ñﬂÇ∑
        Exit Sub
    End If
    ' <***
    
    Set pPRJOBID = New StringListClass
    Set pPPID = New StringListClass
    strLog$ = "OKButton_Click"
    lblError.Caption = ""
    
    ' ÉfÅ[É^èëÇ´çûÇ›ãñâ¬éÊìæ
    If (g_blnDataLink = False) Or (fncGetDataEntOK() = False) Then
            strMessage$ = "It isn't possible to write at present."
        Call frmMsgBox.ShowMessageBox("Start Failure", strMessage$, 5000)
       ' Ins. 2016/02/10 Y.Tanabe ***>
        g_blnLotStartProcess(Index% + 1) = False
        '<***
        Exit Sub
    End If
    
    ' ÉZÅ[ÉuÉ`ÉFÉbÉNèàóù
    lngAns& = zfunGetRcpNum&(lstRcpNum(Index%).ListIndex%, intRcpNum%, strData$)
    If lngAns& <> 0 Then
        Call zsubLog(strLog$, "zfunGetRcpNum-NG:Ans:[" & lngAns& & "], RcpID:[" & lstRcpNum(Index%).Text$ & "]", True)
    End If
    
    intProcNum% = 0
    intCasNum% = fncGetLPNumber(Index% + 1)
    intBatNum% = GetCarrierBatchNumber(intCasNum%)
    
    For intLp1% = 1 To DEFP_LOT_MAX
        lngAns& = zfunGetRcpNum&(m_intRecipeIdx%(Index% + 1, intLp1%), intRecipeNo%(intLp1%), strData$)
        If lngAns& = 0 Then
            intProcNum% = intProcNum% + 1
        End If
    Next intLp1%
    
    strPJID$ = Trim$(txtPJID(Index%).Text)
    strCJID$ = Trim$(txtCJID(Index%).Text)
    
    If Not fncSaveCheck(Index% + 1, intRcpNum%, strPJID$, strCJID$, intProcNum%, strMessage$) Then
        If strMessage$ <> "" Then
            lblError.Caption$ = strMessage$
        End If
        'S 20160316 T.HYODO ämíËÇµÇ»Ç¢Ç≈î≤ÇØÇΩèÍçáÇÕÅAÉtÉâÉOå≥Ç…ñﬂÇ∑
        g_blnLotStartProcess(Index% + 1) = False
        'E 20160316 T.HYODO ämíËÇµÇ»Ç¢Ç≈î≤ÇØÇΩèÍçáÇÕÅAÉtÉâÉOå≥Ç…ñﬂÇ∑
        Exit Sub
    End If

    Call zfunSetWaferID&(intBatNum%, intCasNum%, False)
    
    intPRJobCount = 0
    For intLp1% = 1 To DEFP_LOT_MAX%
        If intRecipeNo%(intLp1%) > 0 Then
            intPRJobCount = intPRJobCount + 1
            Call pPRJOBID.Add(strPJID$ & Format(intLp1%, "00"))
            Call pPPID.Add(g_typRecipeData(intRecipeNo%(intLp1%)).strRecipeID$)
        Else
            Call pPRJOBID.Add("")
            Call pPPID.Add("")
        End If
    Next intLp1%
    Dim Set_TPJ As String
    Set_TPJ = "9487" ' no use value data
'    lngAns& = SetCasData&(Index% + 1, intBatNum%, strCJID$, pPRJOBID, intProcNum%, intRecipeNo%())
        lngAns& = SetCasData&(Index% + 1, intBatNum%, strCJID$, pPRJOBID, intProcNum%, intRecipeNo%(), Set_TPJ)
    If lngAns& <> 0 Then
        ' Error Log
        Call zsubLog(strLog$, "SetCasData - Ans:[" & lngAns& & "], CasNo:[" & Index% + 1 & _
                                      "], RcpNo:[" & intRcpNum% & "], CJID:[" & strCJID$ & "]", True)
        'S 20160316 T.HYODO ämíËÇµÇ»Ç¢Ç≈î≤ÇØÇΩèÍçáÇÕÅAÉtÉâÉOå≥Ç…ñﬂÇ∑
        g_blnLotStartProcess(Index% + 1) = False
        'E 20160316 T.HYODO ämíËÇµÇ»Ç¢Ç≈î≤ÇØÇΩèÍçáÇÕÅAÉtÉâÉOå≥Ç…ñﬂÇ∑
        Exit Sub
    End If
    
    strLPCID$ = Get_PortCarrierID(intCasNum%)
    intPortNum% = fncGetPortNumber(Index% + 1, E_PortKind.GlassUnloadPort)
    ' Rep. 2015/11/04 by Y.Tanabe ***>
    'strUPCID$ = ""  ' UPÇÕÇ»Ç¢ÇÃÇ≈NULLÇ∆Ç∑ÇÈ
    strUPCID$ = strLPCID$
    ' <***
    strGUPCID$ = Get_PortCarrierID(intPortNum%)
    
    ' Rep. 2015/12/01 by Y.Tanabe ***>
    'Call Create_PRJob_Local(intCasNum%, intBatNum%, strLPCID$, pPRJOBID, pPPID)
    Call Create_PRJob_Local(intCasNum%, intBatNum%, strLPCID$, pPRJOBID, pPPID, m_intInsSlotNo(intCasNum%, E_Inspected.Upper), m_intInsSlotNo(intCasNum%, E_Inspected.Lower))
    ' <***
    ' Rep. 2015/11.05 by Y.Tanabe ***>
    'Call Create_CtrlJob_Local(Index + 1, intCasNum%, intBatNum%, strCJID$, intPRJobCount, pPRJOBID, strLPCID$, strUPCID$, strGUPCID$)
    Call Create_CtrlJob_Local(Index + 1, intCasNum%, intBatNum%, strCJID$, intPRJobCount, pPRJOBID, _
                              strLPCID$, strUPCID$, strGUPCID$, _
                              m_intInsSlotNo(intCasNum%, E_Inspected.Upper), m_intInsSlotNo(intCasNum%, E_Inspected.Lower))
    ' <***
    
    'S 20160316 T.HYODO ämíËÇµÇƒÇ©ÇÁñ≥å¯Ç…Ç∑ÇÈ
    OKButton(Index%).Enabled = False
    CancelButton(Index%).Enabled = False
    'E 20160316 T.HYODO ämíËÇµÇƒÇ©ÇÁñ≥å¯Ç…Ç∑ÇÈ
    
    ' ÉIÉyÉåÅ[É^ëÄçÏÉCÉxÉìÉgïÒçê
    Call SetHostEvent_OperatorCmd(E_OperatorCmd.LotStart_OP)
    
    
    
    ''''''''''''''''''''''''''''''''''
    ''' >>  martin 20170723
    
    
    
'
'
'
'
'   Dim lngValue            As Long
'    Dim lngPC_Addr1         As Long
'    Dim lngCount            As Long
'    Dim strComMsg           As String
''    Dim intRet              As Integer
'    Dim lngProcessMode     As Long
'
'
''    frmBarcodeRead.OptProcessMode(0).Value = True     ''' martin 20170722
'
'    If frmBarcodeRead.OptProcessMode(0).Value = True Then            ''' Production
'        lngProcessMode& = 0&
'    ElseIf frmBarcodeRead.OptProcessMode(1).Value = True Then            ''' Laser+Demount
'        lngProcessMode& = 1&
'    ElseIf frmBarcodeRead.OptProcessMode(2).Value = True Then            ''' Peeling
'        lngProcessMode& = 2&
'    End If
'
'
'
'    '''
'
'    lngPC_Addr1& = 1045&
'    lngValue& = lngProcessMode&
'
'    Call subSetMelsecData_Word(lngPC_Addr1&, lngValue&)                         ''' , enumMelsecDevice.emdDeviceR)
'
'    lngCount& = 1
'    strComMsg$ = "Write To D1045"
'    intRet% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr1, lngCount&)                   '''', enumMelsecDevice.emdDeviceR)
'
'
    
    
    ''' <<  martin 20170723
    ''''''''''''''''''''''''''''''''''
    
    
    
    Set pPRJOBID = Nothing
    Set pPPID = Nothing

End Sub
'----------------------------------------------------------------------------

Private Sub CancelButton_Click(Index As Integer)

    Dim blnRet      As Boolean
    Dim strMessage  As String
    
    ' Ins. 2015/11/04 by Y.Tanabe ***>
    blnRet = CheckExecuteEnabled(DEFP_MY_PWFUNCNO2%)
    If Not blnRet Then        ' No Account
    
        strMessage$ = "There is no executed authority."

        Call frmMsgBox.ShowMessageBox(, strMessage$, 5000)
        Exit Sub
    End If
    ' <***
    
    ' íÖçHÉLÉÉÉìÉZÉãóvãÅÇÉZÉbÉgÇ∑ÇÈ
    Call SetCancelReq(Index% + 1)
    
    ' ÉIÉyÉåÅ[É^ëÄçÏÉCÉxÉìÉgïÒçê
    Call SetHostEvent_OperatorCmd(E_OperatorCmd.LotCancel_OP)
    
    
    
    

'
'    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'    ''' >> martin 20170723
'
'
'    Dim lngValue            As Long
'    Dim lngPC_Addr1         As Long
'    Dim lngCount            As Long
'    Dim strComMsg           As String
'    Dim intRet              As Integer
'    Dim lngProcessMode     As Long
'
'
'    frmBarcodeRead.OptProcessMode(0).Value = True     ''' martin 20170722
'
'    lngProcessMode& = 0&             ''' Production
'
'    '''
'
'    lngPC_Addr1& = 1045&
'    lngValue& = lngProcessMode&
'
'    Call subSetMelsecData_Word(lngPC_Addr1&, lngValue&)                         ''' , enumMelsecDevice.emdDeviceR)
'
'    lngCount& = 1
'    strComMsg$ = "Write To D1045"
'    intRet% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr1, lngCount&)                   '''', enumMelsecDevice.emdDeviceR)
'
'    ''' << martin 20170723
'    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'
    


End Sub
'----------------------------------------------------------------------------

Private Sub ExitButton_Click()

    ' èIóπ
    timMain.Enabled = False
    Call Me.subWindowUnlock(True)
    frmAll.Enabled = True
    
    
    
'
'    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'    ''' >> martin 20170723
'
'
'    Dim lngValue            As Long
'    Dim lngPC_Addr1         As Long
'    Dim lngCount            As Long
'    Dim strComMsg           As String
'    Dim intRet              As Integer
'    Dim lngProcessMode     As Long
'
'
'    frmBarcodeRead.OptProcessMode(0).Value = True     ''' martin 20170722
'
'    lngProcessMode& = 0&             ''' Production
'
'    '''
'
'    lngPC_Addr1& = 1045&
'    lngValue& = lngProcessMode&
'
'    Call subSetMelsecData_Word(lngPC_Addr1&, lngValue&)                         ''' , enumMelsecDevice.emdDeviceR)
'
'    lngCount& = 1
'    strComMsg$ = "Write To D1045"
'    intRet% = fncPLC_DynamicWrite(strComMsg$, lngPC_Addr1, lngCount&)                   '''', enumMelsecDevice.emdDeviceR)
'
'    ''' << martin 20170723
'    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    
    Call Me.Hide

End Sub
'----------------------------------------------------------------------------

Private Sub ClearPortButton_Click(Index As Integer)

    lstRcpNum(Index%).ListIndex% = 0
    txtLot(Index%).Text = ""
    cmbProNum(Index%).ListIndex% = -1
    txtWafer(Index%).Text = ""
    lstRcpNum(Index%).SetFocus

End Sub
'----------------------------------------------------------------------------

Private Sub CopyPortButton_Click(Index As Integer)

    If Index% = 0 Then
        lstRcpNum(Index% + 1).ListIndex% = lstRcpNum(Index%).ListIndex%
        txtLot(Index% + 1).Text = txtLot(Index%).Text
        Call lstRcpNum_Click(Index% + 1)
        lstRcpNum(Index%).SetFocus
    End If

End Sub
'----------------------------------------------------------------------------

Private Sub txtPJID_DblClick(Index As Integer)
    
    ' ÉtÉHÅ[ÉÄÇ™ÉçÅ[ÉhÇ≥ÇÍÇƒÇ¢ÇÈÇ©í≤Ç◊ÇÈ
    If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
    Call InPutKeyBoard(txtPJID(Index%), INPUTFLAG_TXT, txtPJID(Index%).MaxLength&, , , True, Me)
    
End Sub
'----------------------------------------------------------------------------

Private Sub txtPJID_GotFocus(Index As Integer)

    txtPJID(Index%).SelStart = 0
    txtPJID(Index%).SelLength = Len(txtPJID(Index%).Text)
    ' ÉtÉHÅ[ÉJÉXï\é¶
    m_lngNonFocusColor& = txtPJID(Index%).BackColor
    txtPJID(Index%).BackColor = DEFP_FOCUS_COLOR&
    
End Sub
'----------------------------------------------------------------------------

Private Sub txtPJID_LostFocus(Index As Integer)
    ' ÉtÉHÅ[ÉJÉXï\é¶ÇñﬂÇ∑
    txtPJID(Index%).BackColor = m_lngNonFocusColor&
End Sub
'----------------------------------------------------------------------------

Private Sub txtCJID_DblClick(Index As Integer)
    
    ' ÉtÉHÅ[ÉÄÇ™ÉçÅ[ÉhÇ≥ÇÍÇƒÇ¢ÇÈÇ©í≤Ç◊ÇÈ
    If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
    Call InPutKeyBoard(txtCJID(Index%), INPUTFLAG_TXT, txtCJID(Index%).MaxLength&, , , True, Me)
    
End Sub
'----------------------------------------------------------------------------

Private Sub txtCJID_GotFocus(Index As Integer)

    txtCJID(Index%).SelStart = 0
    txtCJID(Index%).SelLength = Len(txtCJID(Index%).Text)
    ' ÉtÉHÅ[ÉJÉXï\é¶
    m_lngNonFocusColor& = txtCJID(Index%).BackColor
    txtCJID(Index%).BackColor = DEFP_FOCUS_COLOR&
    
End Sub
'----------------------------------------------------------------------------

Private Sub txtCJID_LostFocus(Index As Integer)
    ' ÉtÉHÅ[ÉJÉXï\é¶ÇñﬂÇ∑
    txtCJID(Index%).BackColor = m_lngNonFocusColor&
    
End Sub

Private Sub lstRcpNum_GotFocus(Index As Integer)
    ' ÉtÉHÅ[ÉJÉXï\é¶
    If lstRcpNum(Index%).BackColor = DEFP_FOCUS_COLOR& Then
        Exit Sub    ' ä˘Ç…êFÇ™ïœçXÇ≥ÇÍÇƒÇ¢ÇÈÇÃÇ≈âΩÇ‡ÇµÇ»Ç¢
    End If
    m_lngNonFocusColor& = lstRcpNum(Index%).BackColor
    lstRcpNum(Index%).BackColor = DEFP_FOCUS_COLOR&
End Sub

Private Sub lstRcpNum_LostFocus(Index As Integer)
    ' ÉtÉHÅ[ÉJÉXï\é¶ÇñﬂÇ∑
    lstRcpNum(Index%).BackColor = m_lngNonFocusColor&
End Sub

Private Sub cmbProNum_DropDown(Index As Integer)
    ' ÉtÉHÅ[ÉJÉXï\é¶
    If cmbProNum(Index%).BackColor = DEFP_FOCUS_COLOR& Then
        Exit Sub    ' ä˘Ç…êFÇ™ïœçXÇ≥ÇÍÇƒÇ¢ÇÈÇÃÇ≈âΩÇ‡ÇµÇ»Ç¢
    End If
    m_lngNonFocusColor& = cmbProNum(Index%).BackColor
    cmbProNum(Index%).BackColor = DEFP_FOCUS_COLOR&

End Sub

Private Sub cmbProNum_GotFocus(Index As Integer)
    ' ÉtÉHÅ[ÉJÉXï\é¶
    If cmbProNum(Index%).BackColor = DEFP_FOCUS_COLOR& Then
        Exit Sub    ' ä˘Ç…êFÇ™ïœçXÇ≥ÇÍÇƒÇ¢ÇÈÇÃÇ≈âΩÇ‡ÇµÇ»Ç¢
    End If
    m_lngNonFocusColor& = cmbProNum(Index%).BackColor
    cmbProNum(Index%).BackColor = DEFP_FOCUS_COLOR&

End Sub

Private Sub cmbProNum_LostFocus(Index As Integer)
    ' ÉtÉHÅ[ÉJÉXï\é¶ÇñﬂÇ∑
    cmbProNum(Index%).BackColor = m_lngNonFocusColor&

End Sub

' ÉtÉHÅ[ÉÄÉNÉçÅ[ÉY
Public Sub subWindowClose()

    Call ExitButton_Click

End Sub
'----------------------------------------------------------------------------

' ÉtÉHÅ[ÉÄÉAÉìÉçÉbÉN
Public Sub subWindowUnlock(ByVal blnLock As Boolean)
    '
End Sub
'----------------------------------------------------------------------------

' êVãK€ØƒæØƒ(€ØƒIDÇÃ∏ÿ±)
Public Sub subClearLotInfo(ByVal intCasNum As Integer, Optional ByVal strLotID As String = "")

    Dim intMax  As Integer

    intMax% = 2
    If intCasNum < 1 Or intMax% < intCasNum% Then
        ' ∂æØƒî‘çÜàŸèÌ
        Exit Sub
    End If

    txtCJID(intCasNum% - 1).Text$ = ""
    txtPJID(intCasNum% - 1).Text$ = ""
    
    ' Ins. 2016/03/22 by Y.Tanabe ===>
    m_intInsSlotNo(intCasNum%, E_Inspected.Upper) = 0
    m_intInsSlotNo(intCasNum%, E_Inspected.Lower) = 0
    ' <===

    If g_intWaferMode% <> m_intMode% Then
        Call zsubInitRcpCombo
    End If

End Sub
''----------------------------------------------------------------------------

' ÉGÉâÅ[ÉÅÉbÉZÅ[ÉWï\é¶
Public Sub subSetErrMsg(ByRef strErrMsg As String)

    lblError.Caption = strErrMsg$

End Sub
'----------------------------------------------------------------------------

' ===========================================================================
' Ãﬂ€ ﬂ√®ÅFPortNum
' èo   óÕÅFŒﬂ∞ƒî‘çÜ
' ===========================================================================
Public Property Get PortNum() As Integer

    PortNum% = m_intCasNum%
    
End Property

' ===========================================================================
' Ãﬂ€ ﬂ√®ÅFPortNum
' ì¸   óÕÅFŒﬂ∞ƒî‘çÜ
' ===========================================================================
Public Property Let PortNum(ByVal intPortNum As Integer)

    Dim intMax  As Integer
    
    intMax% = 2
    If intPortNum% < 1 Or intMax% < intPortNum% Then
        ' Œﬂ∞ƒîÕàÕ¥◊∞
        Exit Property
    End If
    
    m_intCasNum% = intPortNum%
    
End Property

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubErrLog
' ã@  î\ÅF”ºﬁ≠∞ŸêÍóp¥◊∞€∏ﬁ◊Ø ﬂ∞ä÷êî
' à¯  êîÅFString  : €∏ﬁï∂éöóÒ(”ºﬁ≠∞Ÿñº)
' Å@  Å@ÅFBoolean : ¥◊∞ópÃ◊∏ﬁ
' ---------------------------------------------------------------------------
Private Sub zsubErrLog(ByVal strModName As String, _
                       ByVal lngErrNum As Long, _
                       ByVal strErrSrc As String, _
                       ByVal strErrDesc As String)

    Dim strLog  As String
    
    If strModName$ = "" Then Exit Sub          ' ëŒè€√ﬁ∞¿ñ≥Çµ
    
        strLog$ = strModName$ & ": Error Occured "
    
    Call GS_LogError("frmBarcodeRead." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
End Sub

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubLog
' ã@  î\ÅF”ºﬁ≠∞ŸêÍóp€∏ﬁ◊Ø ﬂ∞ä÷êî
' à¯  êîÅFString  : €∏ﬁï∂éöóÒ(”ºﬁ≠∞Ÿñº)
' Å@  Å@ÅFString  : €∏ﬁï∂éöóÒ(è⁄ç◊)
' Å@  Å@ÅFBoolean : ¥◊∞ópÃ◊∏ﬁ
' ---------------------------------------------------------------------------
Private Sub zsubLog(ByVal strModName As String, _
                    Optional ByVal strDesc As String = "", _
                    Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' ëŒè€√ﬁ∞¿ñ≥Çµ
    
    If blnErr Then
        strFail$ = ": ProcessFail "
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    Call GS_LogEvt("frmBarcodeRead." & strLog$, blnErr)
    
End Sub

Private Sub txtWafer_DblClick(Index As Integer)
    
    ' ÉtÉHÅ[ÉÄÇ™ÉçÅ[ÉhÇ≥ÇÍÇƒÇ¢ÇÈÇ©í≤Ç◊ÇÈ
    If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
    Call InPutKeyBoard(txtWafer(Index%), INPUTFLAG_TXT, txtLot(Index%).MaxLength&, , , True, Me)
    
End Sub

Private Sub txtWafer_GotFocus(Index As Integer)

    txtWafer(Index%).SelStart = 0
    txtWafer(Index%).SelLength = Len(txtWafer(Index%).Text)
    
    ' ÉtÉHÅ[ÉJÉXï\é¶
    m_lngNonFocusColor& = txtWafer(Index%).BackColor
    txtWafer(Index%).BackColor = DEFP_FOCUS_COLOR&

End Sub

Private Sub txtWafer_LostFocus(Index As Integer)
    
    ' ÉtÉHÅ[ÉJÉXï\é¶ÇñﬂÇ∑
    txtWafer(Index%).BackColor = m_lngNonFocusColor&
    
End Sub
