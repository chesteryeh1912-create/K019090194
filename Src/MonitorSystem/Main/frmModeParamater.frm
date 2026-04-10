VERSION 5.00
Object = "{D76D7130-4A96-11D3-BD95-D296DC2DD072}#1.0#0"; "Vsflex7D.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmModeParamater 
   Caption         =   "ModeParamater"
   ClientHeight    =   6855
   ClientLeft      =   165
   ClientTop       =   810
   ClientWidth     =   13440
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "MS PGothic"
      Size            =   12
      Charset         =   128
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmModeParamater.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6855
   ScaleWidth      =   13440
   StartUpPosition =   3  '¨t²Î¹w³]­È
   Tag             =   "ModeParamaterForm"
   Begin Threed.SSFrame fraMessage 
      Height          =   1095
      Left            =   1920
      TabIndex        =   9
      Top             =   840
      Visible         =   0   'False
      Width           =   7095
      _Version        =   65536
      _ExtentX        =   12515
      _ExtentY        =   1931
      _StockProps     =   14
      Caption         =   "MessageFrame"
      ForeColor       =   16711680
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin Threed.SSCommand cmdCommand 
         Height          =   915
         Index           =   5
         Left            =   1680
         TabIndex        =   11
         Top             =   120
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "&OK"
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
         Outline         =   0   'False
      End
      Begin VB.TextBox txtEnter 
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9.75
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2160
         MaxLength       =   1
         TabIndex        =   10
         Top             =   480
         Width           =   255
      End
      Begin Threed.SSPanel pnlCancelMes 
         Height          =   375
         Left            =   4560
         TabIndex        =   12
         Top             =   420
         Visible         =   0   'False
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   661
         _StockProps     =   15
         Caption         =   "CancelMessage"
         ForeColor       =   255
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.74
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Alignment       =   1
      End
      Begin Threed.SSPanel pnlMessage 
         Height          =   375
         Left            =   120
         TabIndex        =   13
         Top             =   420
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   661
         _StockProps     =   15
         Caption         =   "Message"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.74
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Alignment       =   1
      End
      Begin Threed.SSCommand cmdCommand 
         Height          =   915
         Index           =   6
         Left            =   3120
         TabIndex        =   14
         Top             =   120
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "&Cancel"
         ForeColor       =   255
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
         Outline         =   0   'False
      End
      Begin Threed.SSCommand cmdCommand 
         Height          =   915
         Index           =   4
         Left            =   3120
         TabIndex        =   15
         Top             =   120
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "&OK"
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
         Outline         =   0   'False
      End
   End
   Begin VB.PictureBox picFileDialog 
      Height          =   3015
      Left            =   1440
      ScaleHeight     =   2955
      ScaleWidth      =   9915
      TabIndex        =   25
      Top             =   2520
      Visible         =   0   'False
      Width           =   9975
      Begin VB.DriveListBox drvDriveList 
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
         Left            =   3960
         TabIndex        =   30
         Top             =   2400
         Width           =   4455
      End
      Begin VB.FileListBox filFileList 
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1350
         Left            =   120
         TabIndex        =   29
         Top             =   840
         Width           =   3735
      End
      Begin VB.TextBox txtFileName 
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
         Left            =   120
         TabIndex        =   28
         Top             =   360
         Width           =   3735
      End
      Begin VB.ComboBox cboFileType 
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
         Left            =   120
         TabIndex        =   27
         Top             =   2400
         Width           =   3735
      End
      Begin VB.DirListBox dirDirectoryList 
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1815
         Left            =   3960
         TabIndex        =   26
         Top             =   360
         Width           =   4455
      End
      Begin Threed.SSCommand cmdCommand 
         Height          =   915
         Index           =   2
         Left            =   8520
         TabIndex        =   31
         Top             =   360
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "OK"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
         Outline         =   0   'False
      End
      Begin Threed.SSPanel pnlDriveList 
         Height          =   255
         Left            =   3960
         TabIndex        =   32
         Top             =   2160
         Width           =   4335
         _Version        =   65536
         _ExtentX        =   7646
         _ExtentY        =   450
         _StockProps     =   15
         Caption         =   "Drive"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Alignment       =   1
      End
      Begin Threed.SSPanel pnlFileList 
         Height          =   255
         Left            =   120
         TabIndex        =   33
         Top             =   120
         Width           =   2895
         _Version        =   65536
         _ExtentX        =   5106
         _ExtentY        =   450
         _StockProps     =   15
         Caption         =   "File Name"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.01
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Alignment       =   1
      End
      Begin Threed.SSPanel pnlDirList 
         Height          =   255
         Left            =   3960
         TabIndex        =   34
         Top             =   120
         Width           =   4335
         _Version        =   65536
         _ExtentX        =   7646
         _ExtentY        =   450
         _StockProps     =   15
         Caption         =   "Directory"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9.01
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Alignment       =   1
      End
      Begin Threed.SSCommand cmdCommand 
         Height          =   915
         Index           =   3
         Left            =   8520
         TabIndex        =   35
         Top             =   1920
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "Cancel"
         ForeColor       =   255
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
         Outline         =   0   'False
      End
      Begin Threed.SSPanel pnlTypeCombo 
         Height          =   255
         Left            =   120
         TabIndex        =   36
         Top             =   2160
         Width           =   2895
         _Version        =   65536
         _ExtentX        =   5106
         _ExtentY        =   450
         _StockProps     =   15
         Caption         =   "File type"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Alignment       =   1
      End
   End
   Begin Threed.SSFrame fraCondition 
      Height          =   1095
      Left            =   1920
      TabIndex        =   16
      Top             =   840
      Width           =   12135
      _Version        =   65536
      _ExtentX        =   21405
      _ExtentY        =   1931
      _StockProps     =   14
      Caption         =   "Condition"
      ForeColor       =   16711680
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.ComboBox cboIndexItem 
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Index           =   1
         Left            =   5160
         Style           =   2  '³æ¯Â¤U©Ô¦¡
         TabIndex        =   19
         Top             =   360
         Width           =   3015
      End
      Begin VB.ComboBox cboIndexItem 
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Index           =   0
         Left            =   1080
         Style           =   2  '³æ¯Â¤U©Ô¦¡
         TabIndex        =   18
         Top             =   360
         Width           =   3015
      End
      Begin VB.ComboBox cboIndexItem 
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   15.75
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Index           =   2
         Left            =   6960
         Style           =   2  '³æ¯Â¤U©Ô¦¡
         TabIndex        =   17
         Top             =   360
         Width           =   3015
      End
      Begin Threed.SSPanel pnlError 
         Height          =   375
         Left            =   10800
         TabIndex        =   20
         Top             =   420
         Visible         =   0   'False
         Width           =   975
         _Version        =   65536
         _ExtentX        =   1720
         _ExtentY        =   661
         _StockProps     =   15
         Caption         =   "Error"
         ForeColor       =   255
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   15.74
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Alignment       =   1
      End
      Begin Threed.SSPanel pnlCount 
         Height          =   375
         Left            =   11160
         TabIndex        =   21
         Top             =   420
         Width           =   855
         _Version        =   65536
         _ExtentX        =   1508
         _ExtentY        =   661
         _StockProps     =   15
         Caption         =   "COUNT"
         ForeColor       =   16711680
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   15.74
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Alignment       =   1
      End
      Begin Threed.SSPanel pnlAreaTitle 
         Height          =   375
         Left            =   120
         TabIndex        =   22
         Top             =   420
         Width           =   855
         _Version        =   65536
         _ExtentX        =   1508
         _ExtentY        =   661
         _StockProps     =   15
         Caption         =   "Area"
         ForeColor       =   12583104
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   15.74
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Alignment       =   4
      End
      Begin Threed.SSPanel pnlNameTitle 
         Height          =   375
         Left            =   9720
         TabIndex        =   24
         Top             =   420
         Width           =   855
         _Version        =   65536
         _ExtentX        =   1508
         _ExtentY        =   661
         _StockProps     =   15
         Caption         =   "Name"
         ForeColor       =   12583104
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   15.74
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Alignment       =   4
      End
      Begin Threed.SSPanel pnlIndexTitle 
         Height          =   375
         Left            =   4200
         TabIndex        =   23
         Top             =   420
         Width           =   1575
         _Version        =   65536
         _ExtentX        =   2778
         _ExtentY        =   661
         _StockProps     =   15
         Caption         =   "Function"
         ForeColor       =   12583104
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   15.74
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
         Alignment       =   4
      End
   End
   Begin VB.PictureBox Picture1 
      Height          =   375
      Left            =   600
      ScaleHeight     =   315
      ScaleWidth      =   315
      TabIndex        =   7
      Top             =   0
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton cmdScroll 
      Caption         =   "È"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   20.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Index           =   0
      Left            =   3720
      Style           =   1  '¹Ï¤ù¥~Æ[
      TabIndex        =   5
      Top             =   1680
      Width           =   555
   End
   Begin VB.CommandButton cmdScroll 
      Caption         =   "É"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   20.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Index           =   1
      Left            =   3720
      Style           =   1  '¹Ï¤ù¥~Æ[
      TabIndex        =   4
      Top             =   4320
      Width           =   555
   End
   Begin VB.VScrollBar ListScroll 
      Height          =   2640
      Left            =   3720
      TabIndex        =   6
      Top             =   1965
      Width           =   555
   End
   Begin VB.ListBox lstSortList 
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   8.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   8040
      Sorted          =   -1  'True
      TabIndex        =   2
      Top             =   2040
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.PictureBox picSetvalue 
      Height          =   375
      Left            =   9360
      ScaleHeight     =   315
      ScaleWidth      =   315
      TabIndex        =   1
      Top             =   3360
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Timer timSetvalue 
      Interval        =   100
      Left            =   8280
      Top             =   3000
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  '¹ï»ôªí³æ¤W¤è
      Height          =   630
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   13440
      _ExtentX        =   23707
      _ExtentY        =   1111
      ButtonWidth     =   609
      ButtonHeight    =   953
      Appearance      =   1
      _Version        =   393216
      Begin MSComctlLib.ImageList ilsMenu 
         Left            =   0
         Top             =   0
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         MaskColor       =   12632256
         _Version        =   393216
      End
   End
   Begin Threed.SSCommand cmdCommand 
      Height          =   915
      Index           =   0
      Left            =   120
      TabIndex        =   8
      Top             =   960
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1614
      _StockProps     =   78
      Caption         =   "E&xit"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Font3D          =   2
      Outline         =   0   'False
   End
   Begin Threed.SSCommand cmdCommand 
      Height          =   915
      Index           =   1
      Left            =   10800
      TabIndex        =   37
      Top             =   1320
      Visible         =   0   'False
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1614
      _StockProps     =   78
      Caption         =   "&Cancel"
      ForeColor       =   255
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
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
   Begin VSFlex7DAOCtl.VSFlexGrid fgrdGrid 
      Height          =   2295
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   2040
      Width           =   3495
      _cx             =   6165
      _cy             =   4048
      _ConvInfo       =   1
      Appearance      =   1
      BorderStyle     =   1
      Enabled         =   -1  'True
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MousePointer    =   0
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      BackColorFixed  =   -2147483633
      ForeColorFixed  =   -2147483630
      BackColorSel    =   -2147483635
      ForeColorSel    =   -2147483634
      BackColorBkg    =   -2147483636
      BackColorAlternate=   -2147483643
      GridColor       =   -2147483633
      GridColorFixed  =   -2147483632
      TreeColor       =   -2147483632
      FloodColor      =   192
      SheetBorder     =   -2147483642
      FocusRect       =   1
      HighLight       =   1
      AllowSelection  =   -1  'True
      AllowBigSelection=   -1  'True
      AllowUserResizing=   0
      SelectionMode   =   0
      GridLines       =   1
      GridLinesFixed  =   2
      GridLineWidth   =   1
      Rows            =   50
      Cols            =   10
      FixedRows       =   1
      FixedCols       =   1
      RowHeightMin    =   0
      RowHeightMax    =   0
      ColWidthMin     =   0
      ColWidthMax     =   0
      ExtendLastCol   =   0   'False
      FormatString    =   ""
      ScrollTrack     =   0   'False
      ScrollBars      =   3
      ScrollTips      =   0   'False
      MergeCells      =   0
      MergeCompare    =   0
      AutoResize      =   -1  'True
      AutoSizeMode    =   0
      AutoSearch      =   0
      AutoSearchDelay =   2
      MultiTotals     =   -1  'True
      SubtotalPosition=   1
      OutlineBar      =   0
      OutlineCol      =   0
      Ellipsis        =   0
      ExplorerBar     =   0
      PicturesOver    =   0   'False
      FillStyle       =   0
      RightToLeft     =   0   'False
      PictureType     =   0
      TabBehavior     =   0
      OwnerDraw       =   0
      Editable        =   0
      ShowComboButton =   -1  'True
      WordWrap        =   0   'False
      TextStyle       =   0
      TextStyleFixed  =   0
      OleDragMode     =   0
      OleDropMode     =   0
      DataMode        =   0
      VirtualData     =   -1  'True
      ComboSearch     =   3
      AutoSizeMouse   =   -1  'True
      FrozenRows      =   0
      FrozenCols      =   0
      AllowUserFreezing=   0
      BackColorFrozen =   0
      ForeColorFrozen =   0
      WallPaperAlignment=   9
      Begin VB.TextBox txtEdit 
         BackColor       =   &H0080FF80&
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         IMEMode         =   2  'Ãö³¬
         Left            =   0
         TabIndex        =   38
         Top             =   0
         Visible         =   0   'False
         Width           =   735
      End
   End
   Begin VB.Menu mnuEdit 
      Caption         =   "MENU(&M)"
      Begin VB.Menu mnuEditMenu 
         Caption         =   "SV-Edit"
         Index           =   0
         Shortcut        =   ^U
      End
      Begin VB.Menu mnuEditMenu 
         Caption         =   "Write"
         Enabled         =   0   'False
         Index           =   2
         Shortcut        =   ^S
      End
      Begin VB.Menu mnuEditMenu 
         Caption         =   "UnHidden"
         Index           =   3
         Shortcut        =   ^H
      End
      Begin VB.Menu mnuEditMenu 
         Caption         =   "-"
         Index           =   4
      End
      Begin VB.Menu mnuEditMenu 
         Caption         =   "E&xit"
         Index           =   5
         Shortcut        =   ^X
      End
   End
   Begin VB.Menu mnuOutput 
      Caption         =   "OUTPUT(&O)"
      Begin VB.Menu mnuOutputMenu 
         Caption         =   "Disk"
         Index           =   0
         Shortcut        =   ^D
      End
      Begin VB.Menu mnuOutputMenu 
         Caption         =   "Printer"
         Index           =   1
         Shortcut        =   ^P
      End
      Begin VB.Menu mnuOutputMenu 
         Caption         =   "All area"
         Index           =   2
         Shortcut        =   ^A
         Visible         =   0   'False
      End
      Begin VB.Menu mnuOutputMenu 
         Caption         =   "PagePrint"
         Checked         =   -1  'True
         Index           =   3
         Shortcut        =   ^K
         Visible         =   0   'False
      End
      Begin VB.Menu mnuOutputMenu 
         Caption         =   "ColorPrint"
         Checked         =   -1  'True
         Index           =   4
         Shortcut        =   ^T
      End
   End
   Begin VB.Menu mnuInput 
      Caption         =   "INPUT(&I)"
      Begin VB.Menu mnuInputMenu 
         Caption         =   "Disk"
         Index           =   0
         Shortcut        =   ^I
      End
   End
   Begin VB.Menu mnuCancel 
      Caption         =   "CANCEL(&C)"
      Begin VB.Menu mnuCancelMenu 
         Caption         =   "Authorization Cancel"
         Index           =   0
         Shortcut        =   ^C
      End
   End
End
Attribute VB_Name = "frmModeParamater"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ƒEƒFƒn[”—£‘•’u
'
'           [ frmModeParamater ]
'
'           ModeParamater‰æ–ÊƒtƒH[ƒ€
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit

' ’è”éŒ¾
Private Const GRID_CHANGECOLOR_0     As Long = vbWhite
Private Const GRID_CHANGECOLOR_1     As Long = vbCyan
Private Const GRID_CHANGECOLOR_2     As Long = vbYellow
Private Const GRID_CHANGECOLOR_3     As Long = vbGreen
Private Const GRID_CHANGECOLOR_4     As Long = vbBlue
Private Const GRID_CHANGECOLOR_5     As Long = vbMagenta
Private Const GRID_CHANGECOLOR_6     As Long = vbRed

' ƒƒOFunction–¼
Private Const FUNCTION_NAME_E           As String = "ModeParameter"             ' ‘€ìƒƒOƒtƒ@ƒ“ƒNƒVƒ‡ƒ“–¼ English"
Private Const FUNCTION_NAME_J           As String = "ModeParameter"     ''  "ƒ‚[ƒhƒpƒ‰ƒ[ƒ^"          ' ‘€ìƒƒOƒtƒ@ƒ“ƒNƒVƒ‡ƒ“–¼ Japanese

' ƒoƒbƒNƒAƒbƒvƒfƒBƒŒƒNƒgƒŠƒtƒ@ƒCƒ‹İ’è
Private Const BACKUP_DIR                As String = "EquipDir.txt"

' ƒoƒbƒNƒAƒbƒvƒtƒ@ƒCƒ‹–¼Šg’£qİ’è
Private Const BACKUP_EXT                As String = ".csv"

' ƒtƒ@ƒCƒ‹‘‚«‚İŒ‹‰ÊƒƒOƒtƒ@ƒCƒ‹–¼İ’è
Private Const BACKUP_LOG                As String = "EquipLog.txt"

' PLC,‹@”\ŠÖŒW
Private Const FRM_INTERVALTIMER         As Integer = 1000                       ' ƒ^ƒCƒ}ƒCƒ“ƒ^[ƒoƒ‹
Private Const FRM_AREAMAX               As Integer = 8                          ' Areaƒtƒ@ƒCƒ‹‚Ì”
Private Const FRM_OTHERMAX              As Integer = 0                          ' Otherƒtƒ@ƒCƒ‹‚Ì”
Private Const FRM_TEXTLINEMAX           As Integer = 100                        ' ƒeƒLƒXƒgƒtƒ@ƒCƒ‹Å‘ås”
Private Const FRM_NAMEMAX               As Integer = 50                         ' AreaNameí•ÊÅ‘å€–Ú”
Private Const FRM_FUNCTIONMAX           As Integer = 50                         ' Area’PˆÊFunctioní•ÊÅ‘å€–Ú”
Private Const FRM_READCOUNT             As Integer = 50                         ' Set’l˜A‘±“Ç”
Private Const FRM_WRITECOUNT            As Integer = 20                         ' Set’l˜A‘±‘”
Private Const FRM_RETRYCOUNT            As Integer = 0                          ' ’ÊMƒŠƒgƒ‰ƒCƒJƒEƒ“ƒg
Private Const FRM_ENGLISH               As Integer = 0                          ' Billingual’l(E)
Private Const FRM_JAPANESE              As Integer = 1                          ' BIllingual’l(J)
Private Const FRM_NODEMAX               As Integer = 4                          ' Å‘åƒm[ƒh”Ô†
Private Const FRM_DEFAULTNODE           As Integer = 1                          ' ƒfƒBƒtƒHƒ‹ƒg‚Å•\¦‚³‚ê‚éƒm[ƒh”Ô†
Private Const FRM_NODETITLELEN          As Integer = 10                         ' NODEƒ^ƒCƒgƒ‹•¶š’·


' •\¦ŠÖŒW
Private Const GRID_COLMAX               As Integer = 13                         ' 13—ñ (1ƒIƒŠƒWƒ“)
Private Const GRID_VALINPUTLEN          As Integer = 8                          ' 8Œ… “ü—Í‰Â”\Œ…”
Private Const GRID_NOCHANGECOLOR        As Long = &HFF                          ' •ÏX•s‰Â€–Ú‚Ì•¶šF
Private Const GRID_CHANGEDCOLOR         As Long = &HFF8080                      ' ƒZƒbƒg’l•ÏXŒã‚Ì•¶šF
'   Grid€–Ú’·İ’è
Private Const GRID_SETPC_LEN            As Integer = 8                          ' İ’è’lPLCƒAƒhƒŒƒX
Private Const GRID_NO_LEN               As Integer = 5                          ' No.
Private Const GRID_NAMETEXT_LEN         As Integer = 15                         ' NameText
Private Const GRID_FUNCTIONTEXT_LEN     As Integer = 20                         ' FunctionText
Private Const GRID_OTHERTEXT_LEN        As Integer = 35                         ' OtherText
Private Const GRID_UNITTEXT_LEN         As Integer = 15                         ' Unit
Private Const GRID_SET_LEN              As Integer = 8                          ' İ’è’l
Private Const GRID_MIN_LEN              As Integer = 8                          ' MIN’l
Private Const GRID_MAX_LEN              As Integer = 8                          ' MAX’l
Private Const GRID_SETATT_LEN           As Integer = 4                          ' Set‘‘®«
Private Const GRID_DIGIT_LEN            As Integer = 4                          ' ¬”“_ˆÈ‰ºŒ…”
Private Const GRID_HEX_LEN              As Integer = 4                          ' BCD/HEX‘®«
Private Const GRID_SHOWATT_LEN          As Integer = 4                          ' •\¦‘®«
Private Const GRID_ITEMNO_LEN           As Integer = 4                          ' SetValueItemNo(“Ç‚İo‚µ—p)
Private Const GRID_VALUE_LEN            As Integer = 8                          ' SetValue(“Ç‚İo‚µ—p)
'   GridƒJƒ‰ƒ€”Ô†İ’è
Private Const GRID_SETADRCOL            As Integer = 0                          ' İ’è’lPLCƒAƒhƒŒƒX(Lower)
Private Const GRID_NOCOL                As Integer = 1                          ' NO
Private Const GRID_NAMECOL              As Integer = 2                          ' NameText
Private Const GRID_FUNCTIONCOL          As Integer = 3                          ' FunctionText
Private Const GRID_OTHERCOL             As Integer = 4                          ' OtherText
Private Const GRID_SETVALCOL            As Integer = 6                          ' İ’è’l
Private Const GRID_MINCOL               As Integer = 7                          ' MIN’l
Private Const GRID_MAXCOL               As Integer = 8                          ' MAX’l
Private Const GRID_EDITCOL              As Integer = 9                          ' SET’l•ÒW‘®«
Private Const GRID_DIGITCOL             As Integer = 10                         ' ¬”“_ˆÈ‰ºŒ…”
Private Const GRID_HEXCOL               As Integer = 11                         ' BCD/HEX‘®«
Private Const GRID_SHOWCOL              As Integer = 12                         ' •\¦‘®«
Private Const GRID_ITEMNOCOL            As Integer = 13                         ' ItemNo
Private Const GRID_BACKSETVALCOL        As Integer = 14                         ' — İ’è’l
Private Const GRID_SETADRCOL_Up         As Integer = 15                         ' İ’è’lPLCƒAƒhƒŒƒX2(Upper)

'   Gridƒ^ƒCƒgƒ‹İ’è
Private Const GRID_TITLE_J              As String = "İ’è’lAD|NO|ƒeƒLƒXƒg|‹@”\|à–¾|’PˆÊ|^İ’è’l|MIN|MAX|S_AT|DIGI|HEXA|SHOW|ITEM|^SETV|İ’è’lAD_UP"
Private Const GRID_TITLE_E              As String = "SET_ADR|NO|TEXT|FUNCTION|CONTENTS|UNIT|^SET|MIN|MAX|S_AT|DIGI|HEXA|SHOW|ITEM|^SETV|SET_ADR_UP"
'   GridŒŸõƒL[(‘SŒŸõ—p)
Private Const CBO_ALL_NAME_J            As String = "ALL NAME"     ''  "‘Sƒl[ƒ€"
Private Const CBO_ALL_NAME_E            As String = "ALL NAME"

Private Const CBO_ALL_FUNCTION_J        As String = "ALL FUNCTIONS"    '' "‘S‹@”\"
Private Const CBO_ALL_FUNCTION_E        As String = "ALL FUNCTIONS"


' ˆóüŠÖŒW
Private Const PD_SETVALUE_SPACE         As Integer = 10                     ' ƒvƒŠƒ“ƒ^o—Í‚ÉƒXƒy[ƒX‚ğŠô‚Â“ü‚ê‚é‚©
Private Const PD_SETVALUE_LINEMAX       As Integer = 60                     ' 1ƒy[ƒW‚Å‰½so—Í‚Å‚«‚é‚©
Private Const PD_SETVALUE_CHARAMAX      As Integer = 110                    ' 1s‚Å‰½•¶š“ü—Í‚Å‚«‚é‚©
Private Const PD_SETVALUE_SCALEMODE     As Integer = 4                      ' ƒvƒŠƒ“ƒ^ƒ‚[ƒh‚Ìİ’è
Private Const PD_SETVALUE_FONT_NAME     As String = "Courier New"   '''''  "‚l‚r ƒSƒVƒbƒN"         ' ˆóšƒtƒHƒ“ƒg–¼
Private Const PD_SETVALUE_FONT_SIZE     As Integer = 9                      ' ˆóšƒtƒHƒ“ƒgƒTƒCƒY
Private Const PD_SETVALUE_FONT_BOLD     As Boolean = True                   ' ˆóšƒtƒHƒ“ƒg‘¾š
Private Const PD_SETVALUE_FONT_SIZE2    As Integer = 14                     ' ˆóšƒtƒHƒ“ƒgƒTƒCƒY
Private Const PD_TOP_SPACE              As Integer = 5                      ' ƒgƒbƒvƒ}[ƒWƒ“

Private Const DEFP_MY_PWFUNCNO  As Integer = 251                ' ƒpƒ‰ƒ[ƒ^ƒŠƒXƒg‚Ì•ÒW

Private Const DEFP_FORM_HEIGHT_MINSIZE As Integer = 4245        ' Form‚Å¬’l

Private WithEvents m_frmPassIn  As frmPasswordInput     ' ƒpƒXƒ[ƒh“ü—ÍƒtƒH[ƒ€‚Ö‚ÌQÆ
Attribute m_frmPassIn.VB_VarHelpID = -1
Private m_hPassIn               As Integer
Private m_intAuthState(1 To 3)  As Integer              ' ”FØó‘Ôi0:‚Ü‚¾ 1:”FØ’† 2:”FØÏ‚İ)
Private m_NowPass               As Integer              ' Œ»İ”FØ’†‚ÌƒpƒXƒ[ƒh

' •Ï”éŒ¾
' ƒeƒLƒXƒgƒtƒ@ƒCƒ‹ƒf[ƒ^ŠÖŒW
Private blnDataChangingFlag     As Boolean              ' IndexƒAƒCƒeƒ€ƒf[ƒ^€”õ’†(ƒRƒ“ƒ{ƒ{ƒbƒNƒX“à—eXV’†)
'Private strIndexItem()          As String               ' IndexƒAƒCƒeƒ€–¼(‘SBath)
Private strItemData()           As String               ' ŠO•”ƒ‚ƒWƒ…[ƒ‹‚©‚ç‚Ìƒf[ƒ^—v‹‚É‘Î‚·‚é’ñ‹Ÿ—p

' Grid,•\¦ŠÖŒW
Private intTextWidth            As Integer              ' 1Char•
Private intTextHeight           As Integer              ' 1Char‚‚³
Private Const intLabelTextWidth% = 195                  ' ƒ‰ƒxƒ‹•¶š•
Private nScrollIndex            As Integer              ' cmdScroll Index”Ô†
Private intMenuItemSelectNo     As Integer              ' ‘I‘ğ€–Ú¯•Ê”Ô†(‚Ç‚Ìˆ—‚ğˆ—’†‚©”»’è—p)
                                                        ' 01 : Set’l•ÒW
                                                        ' 02 : Real’l•ÒW
                                                        ' 03 : Set’l‘
                                                        ' 04 : Disk
                                                        ' 05 : Printero—Í

Private strNodeNameE()          As String               ' NoedNameE‹L‰¯
Private strNodeNameJ()          As String               ' NoedNameJ‹L‰¯
Private intFileItemCount()      As Integer              ' ƒtƒ@ƒCƒ‹€–Ú”
Private intNodeNo()             As Integer              ' ƒm[ƒh”Ô†‹L‰¯
Private strAreaType()           As String               ' PLCƒGƒŠƒA‹L‰¯
Private intAreaItemTable()      As Integer              ' AreaƒCƒ“ƒfƒbƒNƒX<->AreaNo•ÏŠ·ƒe[ƒuƒ‹
Private strSetStartAddr()       As String               ' SETŠJnƒAƒhƒŒƒX

Private strNameItem()           As String               ' Name’Šo€–Ú‹L‰¯
Private strFunctionItem()       As String               ' Function’Šo€–Ú‹L‰¯
Private strAllNameItem          As String               ' ‘SArea‚Ì•\¦
Private strAllFunctionName      As String               ' ‘SFunction‚Ì•\¦
Private blnKeyDownFlag          As Boolean              ' «·°‰Ÿ‰º‹L‰¯
Private blnKeyUpFlag            As Boolean              ' ª·°‰Ÿ‰º‹L‰¯
'
Private blnFormActivateFlag     As Boolean              ' ƒtƒH[ƒ€—LŒøó‘Ô (True : ƒtƒH[ƒ€—LŒø False : ƒtƒH[ƒ€–³Œø)
Private blnFncSort              As Boolean              ' Function CBO‚ğƒ\[ƒg‚·‚é

' PLCƒf[ƒ^ˆ—ŠÖŒW
Private intFormProcessStep      As Integer              ' ˆ—ƒXƒeƒbƒvƒtƒ‰ƒO
                                                        ' Bit_01 : PLCƒf[ƒ^“Ç‚İo‚µƒRƒ}ƒ“ƒh‘—M
                                                        ' Bit_02 : –¢g—p
                                                        ' Bit_03 : İ’è’l‘Às
                                                        ' Bit_04 : Disko—ÍÀs
                                                        ' Bit_05 : Printero—ÍÀs
                                                        ' Bit_13 : •\¦ğŒ•ÏXÀs(Set’l•ÏX)
                                                        ' Bit_14 : ExitÀs
                                                        ' Bit_15 : CancelÀs
Private intRealNodeNo           As Integer              ' Œ»İ‘I‘ğ‚³‚ê‚Ä‚¢‚éƒm[ƒh”Ô†
Private lngShowStartRowOld      As Long                 ' •\¦ŠJns(‹Œ)
Private lngShowStartRowNew      As Long                 ' •\¦ŠJns(V)
Private lngShowEndRowOld        As Long                 ' •\¦I—¹s(‹Œ)
Private lngShowEndRowNew        As Long                 ' •\¦I—¹s(V)
Private lngShowCount            As Long                 ' Œ»İ•\¦s”
'
' PasswordŠÖŒW
Private blnSetvalEditPermit     As Boolean              ' SetValueƒGƒfƒBƒbƒg‹–‰Â
Private blnSetvalIsSelected     As Boolean              ' SetValue•ÒW’†

' File,PrinterŠÖŒW
Private strSetFileName          As String               ' CSVo—Íƒtƒ@ƒCƒ‹–¼
Private strInputFileName        As String               ' “ü—Íƒtƒ@ƒCƒ‹–¼

' KeyBoardŠÖŒW
Private m_lngKeyBoard_Row       As Long
Private m_lngKeyBoard_TopRow    As Long

Private Enum enumMenuFunction
    eEdit = 1
    eSave
    eCancel
    eSend
    eDisk
    ePrinter
    eAllArea
    ePagePrint
    eColorPrint
    eFileLoad
    eExit
End Enum

Private Enum enumCommandNo                          ' ƒRƒ}ƒ“ƒhƒ{ƒ^ƒ“
    e_Separator1 = 1&
    e_ExitSub
    e_Separator2
    e_Edit
    e_Save
    e_Cancel
    e_Separator3
    e_Send
    e_Separator4
    e_Csv
    e_Load
End Enum

Private blnFunctionAuthComplete         As Boolean          ' FunctionÀs”FØ‚Ì”FØŠ®—¹ƒtƒ‰ƒO

Private m_intGridScrollCount            As Integer

Private m_intFormTopReal                As Integer      ' Form Top Real’l
Private m_intFormLeftReal               As Integer      ' Form Left Real’l

Private m_blnNoScroll       As Boolean
' ------------------------------------------------------------------------

' ƒƒOƒAƒEƒg“™‚É‚æ‚é‹­§I—¹
Public Function fncLogOutExit() As Integer
    '
    '
    Call password.AbortPasswordCheck(m_hPassIn%)
    Call cmdcommand_Click(0)
    '
End Function
' ------------------------------------------------------------------------

' SetValueFormŠJ‚­
Private Sub Form_Activate()
    '
    ' •Ï”éŒ¾
    '
    If Not blnFormActivateFlag Then
        '
        ' ƒtƒH[ƒ€‚ğˆê”Ôè‘O‚Éo‚·
        Call TopSetWindow(Me)

        ' ƒtƒH[ƒ€•\¦ˆÊ’uw’è
        Me.Top! = 10
        Me.Left! = 10

        blnFormActivateFlag = True                                          ' ƒtƒH[ƒ€ƒAƒNƒeƒBƒuƒtƒ‰ƒOOn
        timSetvalue.Enabled = True                                          ' ƒ^ƒCƒ}[‹N“®

    End If

End Sub
' ------------------------------------------------------------------------

' Esc key ckeck
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    '
    If KeyCode% = vbKeyEscape And mnuEdit.Enabled Then
        '
        ' ExitƒRƒ}ƒ“ƒhˆ—
        Call cmdcommand_Click(0)
        '
    End If
    '
End Sub
' ------------------------------------------------------------------------

' Set value form load
Private Sub Form_Load()
    '
    ' •Ï”éŒ¾
    Dim intRet          As Integer

    ' ƒc[ƒ‹ƒo[‚Ìƒ{ƒ^ƒ“Š„‚è“–‚Ä
    Dim lngArrayIndex()     As Long
    Dim strArrayTag()       As String

    'ó‘Ô‚ÌƒŠƒZƒbƒg
    intFormProcessStep% = 0

    blnSetvalIsSelected = False
    blnSetvalEditPermit = False

    ReDim lngArrayIndex&(10)
    ReDim strArrayTag$(10)

    lngArrayIndex&(0) = eToolFunction.eTBR_Separator&
    lngArrayIndex&(1) = eToolFunction.eTBR_ExitSub&
    lngArrayIndex&(2) = eToolFunction.eTBR_Separator&
    lngArrayIndex&(3) = eToolFunction.eTBR_Edit&
    lngArrayIndex&(4) = eToolFunction.eTBR_Save&
    lngArrayIndex&(5) = eToolFunction.eTBR_Cancel&
    lngArrayIndex&(6) = eToolFunction.eTBR_Separator&
    lngArrayIndex&(7) = eToolFunction.eTBR_Send&
    lngArrayIndex&(8) = eToolFunction.eTBR_Separator&
    lngArrayIndex&(9) = eToolFunction.eTBR_CSV&
    lngArrayIndex&(10) = eToolFunction.eTBR_Load&

    ' ƒc[ƒ‹ƒo[‰Šú‰»
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&, strArrayTag$)
    Call subEnableChange(0)

    cmdCommand(2).Picture = LoadPicture(ToolBerBmpData(eToolFunction.eTBR_Ok&).strFileName$)
    cmdCommand(3).Picture = LoadPicture(ToolBerBmpData(eToolFunction.eTBR_Cancel&).strFileName$)
    cmdCommand(2).ToolTipText = ToolBerBmpData(eToolFunction.eTBR_Ok&).strText$
    cmdCommand(3).ToolTipText = ToolBerBmpData(eToolFunction.eTBR_Cancel&).strText$
    cmdCommand(2).Caption$ = ToolBerBmpData(eToolFunction.eTBR_Ok&).strKey$
    cmdCommand(3).Caption$ = ToolBerBmpData(eToolFunction.eTBR_Cancel&).strKey$

    cmdCommand(5).Picture = LoadPicture(ToolBerBmpData(eToolFunction.eTBR_Ok&).strFileName$)
    cmdCommand(6).Picture = LoadPicture(ToolBerBmpData(eToolFunction.eTBR_Cancel&).strFileName$)
    cmdCommand(5).ToolTipText = ToolBerBmpData(eToolFunction.eTBR_Ok&).strText$
    cmdCommand(6).ToolTipText = ToolBerBmpData(eToolFunction.eTBR_Cancel&).strText$
    cmdCommand(5).Caption$ = ToolBerBmpData(eToolFunction.eTBR_Ok&).strKey$
    cmdCommand(6).Caption$ = ToolBerBmpData(eToolFunction.eTBR_Cancel&).strKey$

    intRealNodeNo% = FRM_DEFAULTNODE%                 ' ƒfƒBƒtƒHƒ‹ƒgƒoƒXİ’è
    blnFncSort = True

        strAllNameItem$ = CBO_ALL_NAME_E$
        strAllFunctionName$ = CBO_ALL_FUNCTION_E$
    intRet% = fncInitializeForm%()                        ' Form‰Šú‰»
    If intRet% = 0 Then
        intRet% = fncGetTextFileData%()                   ' ƒeƒLƒXƒgƒf[ƒ^æ“¾
    End If
    
    ' ƒc[ƒ‹ƒo[‚Ìƒ{ƒ^ƒ“Š„‚è“–‚Ä
    If SYS_TOUCH_PANEL_ENABLED Then
        Call subChangeVisibleMenu(False)
    End If

    ' ƒtƒH[ƒ€•\¦ˆÊ’uw’è
    Me.Top! = 10
    Me.Left! = 10

    ' ‰Šú‰»³íI—¹”»’è
    If intRet% <> 0 Then
        ' ˆÙíI—¹
    Else
        ' ³íI—¹
        ' ƒ^ƒCƒ}[‰Šú‰»
        timSetvalue.Interval& = FRM_INTERVALTIMER%        ' ƒ^ƒCƒ}[ƒCƒ“ƒ^[ƒoƒ‹İ’è
        timSetvalue.Enabled = False                     ' ƒ^ƒCƒ}[’â~İ’è
    End If

End Sub
' ------------------------------------------------------------------------

' SetValueFormƒTƒCƒY•ÏX
Private Sub Form_Resize()

    Dim blnFormPosSet       As Boolean

    With Me
        '
        ' ƒtƒH[ƒ€•k¬§ŒÀ
        If .Width! < intTextWidth% * 5 Then
            .Width! = intTextWidth% * 5
        End If
        '
        If m_intFormLeftReal% <> .Left! Then blnFormPosSet = True
        Call subMinimumSizeFixationWidth(Me, fgrdGrid(0).Width! + cmdScroll(0).Width! + fgrdGrid(0).Left!, .Width!, blnFormPosSet)

        .Width! = fgrdGrid(0).Width! + cmdScroll(0).Width! + fgrdGrid(0).Left!
        '
        ' ƒtƒH[ƒ€‚‚³k¬§ŒÀ
        If .Height! < intTextHeight% * 10 Then
            .Height! = intTextHeight% * 10
        End If
        '
        blnFormPosSet = False

        ' Form‚‚ğÅ¬’l‚Éİ’è
        If DEFP_FORM_HEIGHT_MINSIZE% > .Height! Then
            If m_intFormTopReal% <> .Top! Then blnFormPosSet = True
            Call subMinimumSizeFixation(Me, DEFP_FORM_HEIGHT_MINSIZE%, .Height!, blnFormPosSet)
            .Height! = DEFP_FORM_HEIGHT_MINSIZE%
        End If

        ' Grid‚‚³İ’è(Form‚‚³‚É‡‚í‚¹‚é)
        fgrdGrid(0).Height! = .Height! - fgrdGrid(0).Top! - intTextHeight% * 3

        If fgrdGrid(0).Rows& = 1 Then
            m_intGridScrollCount% = 1
        Else
            m_intGridScrollCount% = fncGetGridScrollCount(fgrdGrid(0).Height!, fgrdGrid(0).RowHeight&(1), fgrdGrid(0).RowHeight&(0), fgrdGrid(0).FixedRows&)
        End If

        ' ƒXƒNƒ[ƒ‹ƒo[‚‚³İ’è(Grid‚‚³‚É‡‚í‚¹‚é)
        Call subInitScrollBar

    End With
    '
End Sub
' ------------------------------------------------------------------------

' ƒtƒH[ƒ€ƒAƒ“ƒ[ƒhˆ—
Private Sub Form_Unload(Cancel As Integer)
    '
End Sub
' ------------------------------------------------------------------------

' Function”FØƒLƒƒƒ“ƒZƒ‹‚Ìˆ—
Private Sub mnuCancelMenu_Click(Index As Integer)
    '
End Sub
' ------------------------------------------------------------------------

' EDITƒƒjƒ…[ˆ—
Private Sub mnuEditMenu_Click(Index As Integer)

    Dim intMenuFunctionNo       As Integer
    Dim strMessage              As String

    Select Case Index%

        Case 0

            ' ƒf[ƒ^?‚«?‚İ?‰Âæ“¾
            If (g_blnDataLink = False) Or (fncGetDataEntOK() = False) Or Not ((g_typWriteReq.intSetParameterReq% = 0) Or (g_typWriteReq.intSetParameterReq% = 9999)) Then
                strMessage$ = "It isn't possible to write at present."
                Call frmMsgBox.ShowMessageBox("Edit Failure", strMessage$, 5000, Me)
                Exit Sub
            End If

            ' SV Edit
            intMenuFunctionNo% = enumMenuFunction.eEdit&

        Case 1

        Case 2

            ' ƒf[ƒ^?‚«?‚İ?‰Âæ“¾
            If (g_blnDataLink = False) Or (fncGetDataEntOK() = False) Or Not ((g_typWriteReq.intSetParameterReq% = 0) Or (g_typWriteReq.intSetParameterReq% = 9999)) Then
                strMessage$ = "It isn't possible to write at present."
                Call frmMsgBox.ShowMessageBox("Save Failure", strMessage$, 5000, Me)
                Exit Sub
            End If

            ' Write
            intMenuFunctionNo% = enumMenuFunction.eSave&

        Case 3

            ' ƒf[ƒ^?‚«?‚İ?‰Âæ“¾
            If (g_blnDataLink = False) Or (fncGetDataEntOK() = False) Or Not ((g_typWriteReq.intSetParameterReq% = 0) Or (g_typWriteReq.intSetParameterReq% = 9999)) Then
                strMessage$ = "It isn't possible to write at present."
                Call frmMsgBox.ShowMessageBox("Send Failure", strMessage$, 5000, Me)
                Exit Sub
            End If

            ' Send
            intMenuFunctionNo% = enumMenuFunction.eSend&

        Case 4
            ' Cancel
            intMenuFunctionNo% = enumMenuFunction.eCancel&

        Case 5
            ' Exit
            intMenuFunctionNo% = enumMenuFunction.eExit&

    End Select

    If intMenuFunctionNo% > 0 Then
        Call subFunctionAuthCheck(intMenuFunctionNo%)
    End If

End Sub
' ------------------------------------------------------------------------

' OUTPUTƒƒjƒ…[ˆ—
Private Sub mnuOutputMenu_Click(Index As Integer)
    Dim intFunctionNO       As Integer

    Select Case Index%
    Case 0
        ' File Save
        intFunctionNO% = enumMenuFunction.eDisk&

    Case 1
        ' Printer
        intFunctionNO% = enumMenuFunction.ePrinter&

    Case 2
        ' All Area
        intFunctionNO% = enumMenuFunction.eAllArea&

    Case 3
        ' Page Print Mode
        intFunctionNO% = enumMenuFunction.ePagePrint&

    Case 4
        ' Color Print Mode
        intFunctionNO% = enumMenuFunction.eColorPrint&

    End Select

    If intFunctionNO% > 0 Then
        Call subFunctionAuthCheck(intFunctionNO%)
    End If

End Sub
' ------------------------------------------------------------------------

' INPUTƒƒjƒ…[ˆ—
Private Sub mnuInputMenu_Click(Index As Integer)

    Dim intFunctionNO       As Integer
    Dim strMessage          As String

    Select Case Index%
    Case 0
        ' ƒf[ƒ^‘‚«‚İ‹–‰Âæ“¾
        If (g_blnDataLink = False) Or (fncGetDataEntOK() = False) Or _
        Not ((g_typWriteReq.intSetParameterReq% = 0) Or (g_typWriteReq.intSetParameterReq% = 9999)) Then
                strMessage$ = "It isn't possible to write at present."
            Call frmMsgBox.ShowMessageBox("Load Failure", strMessage$, 5000, Me)
            Exit Sub
        End If
        ' File Load
        intFunctionNO% = enumMenuFunction.eFileLoad&

    End Select

    If intFunctionNO% > 0 Then
        Call subFunctionAuthCheck(intFunctionNO%)
    End If

End Sub
' ------------------------------------------------------------------------

' Function”FØ”»’è/Àsˆ—
Private Sub subFunctionAuthCheck( _
    ByVal intMenuFunctionNo As Integer)

    Dim intResult       As Integer
    Dim lngResult       As Long

    ' Function”FØ•s—v‹@”\”»’è
    Select Case intMenuFunctionNo%
    Case enumMenuFunction.eSave&, _
         enumMenuFunction.eCancel&, _
         enumMenuFunction.eExit&, _
         enumMenuFunction.eDisk&, _
         enumMenuFunction.eAllArea&, _
         enumMenuFunction.ePagePrint&, _
         enumMenuFunction.ePagePrint&, _
         enumMenuFunction.eColorPrint&

        ' Function”FØ•s—v
        Call subCommandExec(intMenuFunctionNo%)
        Exit Sub

    End Select

    ' Function”FØ”»’è
    If g_typSystemParam.typOther.intAccountEnable% = 1 And _
       g_typSystemParam.typOther.intFunctionAccountEnable% = 1 And _
       Not blnFunctionAuthComplete Then

        ' ƒ‚ƒjƒ^–¢‹N“®‚Ü‚½‚ÍTCP/IP’ÊMˆÙí‚Í’Êíˆ—Œp‘±
        If intResult% = 0 Then
            Call subCommandExec(intMenuFunctionNo%)

        Else
            ' Enabled Change
            Call subEnableChange(8)

        End If

    Else
        ' ’Êíˆ—
        Call subCommandExec(intMenuFunctionNo%)

    End If

End Sub
' ------------------------------------------------------------------------

' ƒRƒ}ƒ“ƒhÀs
Public Sub subCommandExec(ByVal intFunctionNO As Integer)

    Dim intRet          As Integer
    Dim intLevel        As Integer
    Dim intResult       As Integer
    Dim intFuncNo       As Integer
    Dim intPSC          As Integer
    Dim blnRet          As Boolean
    Dim strFileName     As String
    Dim strCaption      As String

    intPSC% = intFormProcessStep%

    Select Case intFunctionNO%

        Case enumMenuFunction.eEdit&
            blnSetvalEditPermit = True          ' Set’l•ÒW?‰Â
            blnSetvalIsSelected = True          ' Set’l•ÒW?ƒt?ƒOƒZƒbƒg
            fgrdGrid(0).Col& = GRID_SETVALCOL%  ' Set’l‚ÌColumn‚ÉƒJ??ƒgƒZ?‚ğˆÚ“®
            Call fgrdGrid_LeaveCell(0)          ' ƒJ[ƒ\?‚ğÁ?
            Call fgrdGrid_EnterCell(0)          ' ƒJ[ƒ\?‚ğ•\¦
            blnRet = fncChangeEditMode
            Call subEnableChange(9)             ' •ÒWó‘Ô
            Me.Enabled = True

            If fgrdGrid(0).Visible And fgrdGrid(0).Enabled Then fgrdGrid(0).SetFocus

        Case enumMenuFunction.eSave&
            ' İ’è’l?‚«?‚İ
            fraMessage.Caption$ = "Data write"
            pnlMessage.Caption$ = "Data write OK ?"

            ' İ’è’l??‚İ
            Call subEnableChange(1)                 ' ??ó‘Ô‚ÉˆÚs

            ' ?ƒj?[‘I‘ğ?–Ú¯•Ê”Ô?ƒZƒbƒg
            intMenuItemSelectNo% = eSave

        Case enumMenuFunction.eCancel&
            blnSetvalEditPermit = False             ' Set’l•ÒW?‰Â
            blnSetvalIsSelected = False             ' Set’l•ÒW?ƒt?ƒOƒZƒbƒg
            blnRet = fncChangeEditMode
            ' •ÒWæÁ
            mnuEditMenu(2).Enabled = False          ' Write?ƒj?[Enabled-Off
            ' GridÃŞ°ÀXV
            intRet% = fncSetSearchData%(cboIndexItem(1).Text$, cboIndexItem(2).Text$)

            ' ’Êíó‘ÔˆÚs
            Call subEnableChange(0)

        Case enumMenuFunction.eSend&
            ' İ’è’l?M
            intRet% = fncSendingData%()

        Case enumMenuFunction.eExit&
            ' EqValue List Close
            cmdcommand_Click (0)
            Exit Sub

        Case enumMenuFunction.eDisk&
            ' Disko—Í
            strCaption$ = "List output to disk (CSV)"

            Call subEnableChange(4)                 ' ?ƒj?[‘I‘ğ•s‰Â

            ' ƒtƒ@ƒC?ƒ_ƒCƒA?ƒO•\¦
            intRet% = fncShowDialog%(strCaption$, "OK", "CANCEL", "CSV FILE (*.csv)", strFileName$)

            ' ?ƒj?[‘I‘ğ?–Ú¯•Ê”Ô?ƒZƒbƒg
            intMenuItemSelectNo% = eDisk

        Case enumMenuFunction.ePrinter&
            ' Printero—Í
            ' English/Japanese”»’è
            fraMessage.Caption$ = "Print out"
            pnlMessage.Caption$ = "Print out (Y/N) ?"
            Call subEnableChange(1)                 ' o—Íó‘Ô

            ' ?ƒj?[‘I‘ğ?–Ú¯•Ê”Ô?ƒZƒbƒg
            intMenuItemSelectNo% = ePrinter

        Case enumMenuFunction.eAllArea&

            ' All Area
            If mnuOutputMenu(2).Checked Then
                mnuOutputMenu(2).Checked = False
            Else
                mnuOutputMenu(2).Checked = True
            End If

        Case enumMenuFunction.ePagePrint&

            ' Printer Page Print
            If mnuOutputMenu(3).Checked Then
                mnuOutputMenu(3).Checked = False
            Else
                mnuOutputMenu(3).Checked = True
            End If

        Case enumMenuFunction.eColorPrint&

            ' Printer Color Print
            If mnuOutputMenu(4).Checked Then
                mnuOutputMenu(4).Checked = False
            Else
                mnuOutputMenu(4).Checked = True
            End If

        Case enumMenuFunction.eFileLoad&
            ' Disk“ü—Í
            strCaption$ = "List input to disk (CSV)"

            Call subEnableChange(4)                 ' ?ƒj?[‘I‘ğ•s‰Â

            ' ƒtƒ@ƒC?ƒ_ƒCƒA?ƒO•\¦
            intRet% = fncShowDialog%(strCaption$, "OK", "CANCEL", "CSV FILE (*.csv)", strFileName$)

            ' ?ƒj?[‘I‘ğ?–Ú¯•Ê”Ô?ƒZƒbƒg
            intMenuItemSelectNo% = eFileLoad

    End Select

    intFormProcessStep% = intPSC%

    Exit Sub

End Sub
' ------------------------------------------------------------------------

' ƒtƒ@ƒCƒ‹Šg’£q•ÏX
Private Sub cboFileType_Click()
    '
    cboFileType.Text$ = cboFileType.List$(cboFileType.ListIndex%)
    filFileList.Pattern$ = fncGetFilePattern$(cboFileType.List$(cboFileType.ListIndex%))
    '
End Sub
' ------------------------------------------------------------------------

' ƒtƒ@ƒCƒ‹ƒŠƒXƒgƒ{ƒbƒNƒXƒ_ƒuƒ‹ƒNƒŠƒbƒN
Private Sub filFileList_DblClick()
    '
    txtFileName = filFileList.List$(filFileList.ListIndex%)
    '
End Sub
' ------------------------------------------------------------------------

' ƒfƒBƒŒƒNƒgƒŠƒŠƒXƒgƒ{ƒbƒNƒX•ÏX
Private Sub dirDirectoryList_Change()
    '
    On Error GoTo Err:
    '
    filFileList.Path$ = dirDirectoryList.Path$
    Exit Sub

Err:
    Resume Err2:

Err2:
'    ' ƒfƒBƒtƒHƒ‹ƒg’lİ’è
End Sub
' ------------------------------------------------------------------------

' ƒhƒ‰ƒCƒuƒŠƒXƒgƒ{ƒbƒNƒX•ÏX
Private Sub drvDriveList_Change()
    '
    On Error GoTo Err:
    '
    dirDirectoryList.Path$ = drvDriveList.Drive$
    '
    Exit Sub
    '
Err:
    '
    Resume Err2
    '
Err2:
'    ' ƒfƒBƒtƒHƒ‹ƒg’lİ’è
End Sub
' ------------------------------------------------------------------------

' •\¦ğŒ•ÏX
Private Sub cboIndexItem_click(Index As Integer)
    '
    ' •Ï”éŒ¾
    Dim intRet              As Integer
    Dim intCounter          As Integer
    Dim intPSC              As Integer
    Dim strIndexData        As String
    '
    intPSC% = intFormProcessStep%
    '
    On Error GoTo Err
    
    If cboIndexItem(1).Text$ = "" Or blnDataChangingFlag Then
        Exit Sub
    End If
    '
    ' NODE/AREA‚ğØŠ·‚¦‚½ê‡‚Ì”»’è
    Select Case Index%
    Case 0
        '
        ' NODEØŠ·
        '
        intRealNodeNo% = cboIndexItem(0).ListIndex% + 1
        cboIndexItem(1).Clear                               ' NAMEƒRƒ“ƒ{‰Šú‰»
        '
        For intCounter% = 0 To FRM_NAMEMAX%

            ' NAME–¼—L–³”»’è
            strIndexData$ = Trim$(strNameItem$(intRealNodeNo%, intCounter%, intNowBilingalFlag%))

            If strIndexData$ <> "" Then
                cboIndexItem(1).AddItem strIndexData$
            End If
        
        Next intCounter%
        '
        cboIndexItem(1).ListIndex% = 0
        '
    Case 1

        ' NAMEØŠ·
        ' FUNCTIONƒRƒ“ƒ{ƒ{ƒbƒNƒX“à—eXV

        intRet% = fncFunctionCBOSort%(intNowBilingalFlag%, intRealNodeNo%, blnFncSort)
        cboIndexItem(2).ListIndex% = 0

    End Select
    '
    ' –¢‘İ’è’l—L–³”»’è
    If mnuEditMenu(2).Enabled Then
        '
        ' –¢‘İ’è’l‚ ‚è(İ’è’l‚ğ‘‚«‚ñ‚¾Œã‚ÅƒOƒŠƒbƒh‚ğXV‚·‚é)
        intPSC% = BitOn%(intPSC%, 13)
        intFormProcessStep% = intPSC%
        Call mnuEditMenu_Click(2)
        Exit Sub
        '
    End If
    '
    ' –¢‘İ’è’l‚È‚µ
    ' GridÃŞ°ÀXV
    intRet% = fncSetSearchData%(cboIndexItem(1).Text$, cboIndexItem(2).Text$)
    If 1 < fgrdGrid(0).Rows& Then
        m_intGridScrollCount% = fncGetGridScrollCount%(fgrdGrid(0).Height!, fgrdGrid(0).RowHeight&(1), fgrdGrid(0).RowHeight&(0), fgrdGrid(0).FixedRows&)
        
        If (fgrdGrid(0).Height! - intTextHeight% * 1.2) \ (intTextHeight% * 3 - 30) < fgrdGrid(0).Rows& - 2 Then
            Call P_ScrollbarModule.subChangeEnabledVScrollBar(True, cmdScroll(0), cmdScroll(1), ListScroll)
            Call P_ScrollbarModule.subInitVScrollBarValue(ListScroll, 1, fgrdGrid(0).Rows& - 1, fgrdGrid(0).Row&, 1, m_intGridScrollCount%)
        Else
            Call P_ScrollbarModule.subChangeEnabledVScrollBar(False, cmdScroll(0), cmdScroll(1), ListScroll)
        End If
    End If
    
    Exit Sub
    '
Err:
    Resume ErrExit

ErrExit:

End Sub
' ------------------------------------------------------------------------

' ƒRƒ}ƒ“ƒhƒ{ƒ^ƒ“ˆ—
Private Sub cmdcommand_Click(Index As Integer)
    '
    ' •Ï”éŒ¾
    Dim intRet          As Integer
    Dim intPSC          As Integer
    Dim lngRet          As Long
    Dim strDirectory    As String
    Dim strFileName     As String
    '
    intPSC% = intFormProcessStep%
    '
    Select Case Index%
    Case 0
        '
        ' –¢‘İ’è’l—L–³”»’è
        If mnuEditMenu(2).Enabled Then
            ' –¢‘İ’è’l‚ ‚è
            intPSC% = BitOn%(intPSC%, 14)
            intFormProcessStep% = intPSC%
            Call mnuEditMenu_Click(2)
            Exit Sub
        End If
        '
        ' Setvalue list I—¹
        ' Šg’£•\¦Off
        Call subColumnHidden(0)
        '
        fgrdGrid(0).ScrollBars = flexScrollBarBoth
        '
        blnFormActivateFlag = False
        timSetvalue.Enabled = False
        '
        intRealNodeNo% = FRM_DEFAULTNODE%                     ' ƒfƒBƒtƒHƒ‹ƒgƒoƒX”Ô†İ’è

        Unload Me

    Case 1
            pnlCancelMes.Caption$ = "Output Cancel (Y/N) ?"
        Call subEnableChange(2)
        '
        intPSC% = BitOn%(intPSC%, 15)                  ' Cancel Bit-On
    
    Case 2
        '
        ' ƒtƒ@ƒCƒ‹ƒ_ƒCƒAƒƒOƒ{ƒbƒNƒX 'OK'
        If Len(txtFileName.Text$) <= 0 Then
            '
            intFormProcessStep% = intPSC%
            Exit Sub
            '
        End If
        '
        ' ƒtƒ@ƒCƒ‹ƒ_ƒCƒAƒƒOƒ{ƒbƒNƒXÁ‹
        picFileDialog.Visible = False
        strDirectory$ = dirDirectoryList.Path$
        strFileName$ = txtFileName.Text$
        '
        ' Šg’£q—L–³”»’è
        If filFileList.Pattern$ <> "*.*" And InStr(strFileName$, ".") = 0 Then
            '
            ' Šg’£q‚ª“ü—Í‚³‚ê‚Ä‚¢‚È‚¢‚Íƒtƒ@ƒCƒ‹ƒpƒ^[ƒ“‚ÌŠg’£q‚ğ•t‚¯‚é
            strFileName$ = strFileName$ & Mid$(filFileList.Pattern$, 2)
            '
        End If
        '
        ' w’èÌ§²Ù–¼‚ÌƒZƒbƒg
        If Right$(strDirectory$, 1) = "\" Then
            strSetFileName$ = strDirectory$ & strFileName$
        Else
            strSetFileName$ = strDirectory$ & "\" & strFileName$
        End If
        strInputFileName$ = strFileName$

        ' English/Japanese”»’è
        If intMenuItemSelectNo% = eDisk Then
                fraMessage.Caption$ = "CSV File output"
                pnlMessage.Caption$ = "[" & strSetFileName$ & "] Output CSV File OK ?"

        ElseIf intMenuItemSelectNo% = eFileLoad Then
                fraMessage.Caption$ = "CSV File input"
                pnlMessage.Caption$ = "[" & strSetFileName$ & "] Input CSV File OK ?"
        End If
        '
        Call subEnableChange(1)
        '
    Case 3
        '
        Call subEnableChange(0)
        '
    Case 4
        '
        ' ƒGƒ‰[Šm”F
        Call subEnableChange(6)
        Call subEnableChange(0)
    
    Case 5
        txtEnter.Text$ = ""
        txtEnter.Text$ = "y"
        Call txtEnter_KeyDown(vbKeyReturn, 0)
        Exit Sub
    Case 6
        txtEnter.Text$ = ""
        txtEnter.Text$ = "n"
        Call txtEnter_KeyDown(vbKeyReturn, 0)
        Call txtEnter_KeyPress(vbKeyReturn)

    End Select
    '
    intFormProcessStep% = intPSC%
    '
End Sub
' ------------------------------------------------------------------------

' ExitƒRƒ}ƒ“ƒhˆ—
Private Sub cmdExt_Click()
    '
    fgrdGrid(0).ColHidden(0) = Not fgrdGrid(0).ColHidden(0)
    '
    If Not fgrdGrid(0).ColHidden(0) Then
        '
        fgrdGrid(0).ScrollBars = flexScrollBarBoth
        '
    Else
        '
        fgrdGrid(0).ScrollBars = flexScrollBarVertical
        '
    End If
    '
End Sub
' ------------------------------------------------------------------------

' FUNCTIONƒpƒlƒ‹ƒNƒŠƒbƒN
Private Sub pnlIndexTitle_Click()

    blnFncSort = Not blnFncSort

End Sub
' ------------------------------------------------------------------------

Private Sub txtEdit_Change()
    If m_lngKeyBoard_Row& >= 1 Then
        With fgrdGrid(0)
            .Row& = m_lngKeyBoard_Row&
            .TopRow& = m_lngKeyBoard_TopRow&
            If .TextMatrix$(.Row&, .Col&) <> txtEdit.Text Then
                .TextMatrix$(.Row&, .Col&) = txtEdit.Text
                Call fgrdGrid_AfterEdit(0, .Row&, .Col&)
            End If
        End With
    End If
End Sub

' ƒeƒLƒXƒgƒ{ƒbƒNƒXƒL[“ü—Í (Às/’†~”»’è)
Private Sub txtEnter_KeyDown(KeyCode As Integer, _
                             Shift As Integer)
    '
    ' •Ï?éŒ¾
    Dim intPSC              As Integer          ' ??ƒXƒeƒbƒvƒt?ƒOˆê?‹L‰¯
    Dim intRet              As Integer
    Dim intFileNameCheck    As Integer
    Dim strErrMes1          As String
    Dim strErrMes2          As String
    Dim lngRet              As Long
    '
    Static intReCall    As Integer              ' ÄŒÄ‚Ño‚µ‹L‰¯ bit04 : Disko—ÍŠù‘¶ƒtƒ@ƒC?Šm”F—p
    '
    On Error GoTo Err
    '
    intPSC% = intFormProcessStep%

    '
    ' EnterƒL[”»’è
    If KeyCode% = vbKeyReturn Then

        '
        ' “ü—Í”»’è
        Select Case Trim$(txtEnter.Text$)

            Case "y", "Y"

                '
                ' Cancel”»’è
                If BitGet%(intPSC%, 15) Then

                    '
                    ' Printer”»’è
                    If intMenuItemSelectNo% = ePrinter Then
                        ' ƒy[ƒW?ƒZƒbƒg
                        Printer.EndDoc
                    End If

                    '
                    ' CancelÀs
                    intPSC% = BitOff%(intPSC%, 4)                  ' Disko—Í?‰ÂBitOff
                    intPSC% = BitOff%(intPSC%, 15)                 ' Cancel Bit Off
                    '
                    intFormProcessStep% = intPSC%
                    '
                    Call subEnableChange(0)
                    '
                    Exit Sub
                    '
                End If

                '
                ' ‘I‘ğ???‚Ì”»’è
                Select Case intMenuItemSelectNo%

                    Case eSave
                        ' Set’l??
                        txtEnter.Visible = False
                        cmdCommand(4).Visible = False
                        cmdCommand(5).Visible = False
                        cmdCommand(6).Visible = False
                        pnlMessage.Caption$ = "Writing data."

                        pnlMessage.Width! = LenB(StrConv(pnlMessage.Caption$, vbFromUnicode)) * intLabelTextWidth%

                        fraMessage.Width! = pnlMessage.Width! + (intTextWidth% * 4)
                        '
                        intPSC% = BitOn%(intPSC%, 3)               ' İ’è’l???‰ÂBitOn

                        '
                    Case eSend
                        ' Set’l?M
                        txtEnter.Visible = False
                        cmdCommand(4).Visible = False
                        cmdCommand(5).Visible = False
                        cmdCommand(6).Visible = False

                        pnlMessage.Caption$ = "Sending data."

                        pnlMessage.Width! = LenB(StrConv(pnlMessage.Caption$, vbFromUnicode)) * intLabelTextWidth%

                        fraMessage.Width! = pnlMessage.Width! + (intTextWidth% * 4)
                        '
                        intPSC% = BitOn%(intPSC%, 3)               ' İ’è’l???‰ÂBitOn

                        '
                    Case eDisk

                        ' Disko—Í
                        ' Šù‘¶ƒtƒ@ƒC?”»’è
                        If Len(Trim$(Dir$(strSetFileName$))) > 0 And BitGet%(intReCall%, 4) = 0 Then
                            pnlMessage.Caption$ = "File already exist. Over write OK ?"

                            pnlMessage.Width! = Len(StrConv(pnlMessage.Caption$, vbFromUnicode)) * intLabelTextWidth%
                            txtEnter.Text$ = ""
                            intReCall% = BitOn%(intReCall%, 4)
                            Exit Sub
                            '
                        End If

                        intFileNameCheck% = FileNameCheck_Win(strInputFileName$, intNowBilingalFlag%, strErrMes1$, strErrMes2$)

                        If intFileNameCheck% = 0 Then
                            pnlMessage.Caption$ = "Illegal file name."
                            pnlMessage.Width! = LenB(StrConv(pnlMessage.Caption$, vbFromUnicode)) * intLabelTextWidth%

                            fraMessage.Width! = pnlMessage.Width! + (intTextWidth% * 4)
                            pnlMessage.ForeColor = &HFF                 ' ÔFİ’è
                            Call subEnableChange(5)                     ' ƒG?[Šm”Fó‘ÔˆÚs
                            intPSC% = 0                                 ' ??ƒXƒeƒbƒvƒt?ƒO?Šú‰»
                            intReCall% = BitOff%(intReCall%, 4)         ' Šù‘¶ƒtƒ@ƒC?Šm”FƒrƒbƒgOff
                            intMenuItemSelectNo% = 0                    ' ??‘I‘ğ”Ô??ƒZƒbƒg
                            intFormProcessStep% = intPSC%
                            Exit Sub
                        End If

                        ' Šù‘¶ƒtƒ@ƒC?í?”»’è
                        If BitGet%(intReCall%, 4) Then
                            '
                            Kill strSetFileName$                        ' ƒtƒ@ƒC?í?
                            intReCall% = BitOff%(intReCall%, 4)         ' Šù‘¶ƒtƒ@ƒC?Šm”FƒrƒbƒgOff
                            '
                        End If

                        '
                        txtEnter.Visible = False

                        pnlMessage.Caption$ = "Output CSV file now."

                        pnlMessage.Width! = Len(StrConv(pnlMessage.Caption$, vbFromUnicode)) * intLabelTextWidth%
                        fraMessage.Width! = pnlMessage.Width! + (intTextWidth% * 3)
                        '
                        cmdCommand(1).Enabled = True                    ' ƒL??ƒZ?ƒRƒ}?ƒhƒ{ƒ^?—LŒø
                        intPSC% = BitOn%(intPSC%, 4)                    ' Disko—Í?‰ÂBitOn

                        '
                    Case ePrinter
                        ' Printero—Í
                        txtEnter.Visible = False
                        pnlMessage.Caption$ = "Printing set-value list now."

                        pnlMessage.Width! = LenB(StrConv(pnlMessage.Caption$, vbFromUnicode)) * intLabelTextWidth%
                        fraMessage.Width! = pnlMessage.Width! + (intTextWidth% * 3)
                        '
                        cmdCommand(1).Enabled = True                ' ƒL??ƒZ?ƒRƒ}?ƒhƒ{ƒ^?—LŒø
                        intPSC% = BitOn%(intPSC%, 4)                   ' Disko—Í?‰ÂBitOn

                        '
                    Case eFileLoad

                        ' Disk“ü—Í
                        ' Šù‘¶ƒtƒ@ƒC?”»’è
                        If Len(Trim$(Dir$(strSetFileName$))) = 0 And BitGet%(intReCall%, 4) = 0 Then

                            pnlMessage.Caption$ = "File already not exist."

                            pnlMessage.Width! = LenB(StrConv(pnlMessage.Caption$, vbFromUnicode)) * intLabelTextWidth%

                            fraMessage.Width! = pnlMessage.Width! + (intTextWidth% * 4)
                            pnlMessage.ForeColor = &HFF                 ' ÔFİ’è
                            Call subEnableChange(5)                     ' ƒG?[Šm”Fó‘ÔˆÚs
                            intPSC% = 0                                 ' ??ƒXƒeƒbƒvƒt?ƒO?Šú‰»
                            intReCall% = BitOff%(intReCall%, 4)         ' Šù‘¶ƒtƒ@ƒC?Šm”FƒrƒbƒgOff
                            intMenuItemSelectNo% = 0                    ' ??‘I‘ğ”Ô??ƒZƒbƒg
                            intFormProcessStep% = intPSC%
                            Exit Sub
                        End If

                        txtEnter.Visible = False

                        pnlMessage.Caption$ = "Input CSV file now."

                        pnlMessage.Width! = Len(StrConv(pnlMessage.Caption$, vbFromUnicode)) * intLabelTextWidth%
                        fraMessage.Width! = pnlMessage.Width! + (intTextWidth% * 3)
                        '
                        cmdCommand(1).Enabled = True                    ' ƒL??ƒZ?ƒRƒ}?ƒhƒ{ƒ^?—LŒø
                        intPSC% = BitOn%(intPSC%, 4)                    ' Disko—Í?‰ÂBitOn
                        '
                End Select

                '
            Case "n", "N"

                '
                ' Cancel”»’è
                If BitGet%(intPSC%, 15) Then
                    intPSC% = BitOff%(intPSC%, 15)                 ' Cancel Bit Off
                    Call subEnableChange(3)                     ' Cancel•\¦Á?
                    '
                    ' İ’è’l–¢??”»’è
                ElseIf BitGet%(intPSC%, 13) Then
                    ' Gridƒf[ƒ^XV
                    intPSC% = BitOff%(intPSC%, 13)
                    Call subEnableChange(0)
                    mnuEditMenu(2).Enabled = False              ' Write?ƒj?[Enabled-Off
                    ' ƒc[?ƒo[‚Ìƒ{ƒ^??‚è?‚Ä
                    Call subButtonSpotDisable(tlbMenu, enumCommandNo.e_Save&)

                    intRet% = fncSetSearchData%(cboIndexItem(1).Text$, cboIndexItem(2).Text$)
                    '
                    ' ExitƒRƒ}?ƒhƒt?ƒO”»’è
                ElseIf BitGet%(intPSC%, 14) Then

                    'Exit‚·‚é?‚É–¢??ƒf[ƒ^‚ª?‚éê?A?‰ñEquipmentParameter‹N“®?‚É”FØ“®ì‚µ‚È‚¢‚Ì‚ğC³
                    '‚Ü‚½AExit‚·‚é?‚É–¢??ƒf[ƒ^‚ª‚È‚¢ê?‚Æ“¯‚¶??‚ğ‚µ‚ÄI—¹
                    ' EquipParameter list I—¹
                    ' Šg’£•\¦Off
                    Call subColumnHidden(0)
                    '
                    fgrdGrid(0).ScrollBars = flexScrollBarBoth
                    '
                    intRealNodeNo% = FRM_DEFAULTNODE%                     ' ƒfƒBƒtƒH?ƒgƒoƒX”Ô?İ’è

                    ' ’Êíó‘ÔˆÚs
                    Call subEnableChange(0)
                    mnuEditMenu(2).Enabled = False              ' Write?ƒj?[Enabled-Off
                    ' ƒc[?ƒo[‚Ìƒ{ƒ^??‚è?‚Ä
                    Call subButtonSpotDisable(tlbMenu, enumCommandNo.e_Save&)

                    blnFormActivateFlag = False
                    timSetvalue.Enabled = False
                    Unload Me
            
                Else
                    Call subEnableChange(0)                     ' ’Êíó‘Ô‚ÉˆÚs
                    intReCall% = 0                               ' ÄŒÄ‚Ño‚µ‹L‰¯?ƒZƒbƒg
                End If
        
            Case Else
                txtEnter.Text$ = ""                              ' Y,NˆÈŠO‚Ì“ü—Í–³?
        
        End Select
    
    End If
    
    intFormProcessStep% = intPSC%
    
    Exit Sub

Err:

    '
    ' ƒtƒ@ƒC?g—p?/ƒAƒNƒZƒX•s‰Â
    If Err.Number& = 70 Then

        fraMessage.Caption$ = "Error"
        pnlMessage.Caption$ = "File not accessable."
    Else

        fraMessage.Caption$ = "Error"
        pnlMessage.Caption$ = FUNCTION_NAME_E$ & " error."
    End If

    '
    pnlMessage.ForeColor = &HFF                 ' ÔFİ’è
    Call subEnableChange(5)                     ' ƒG?[Šm”Fó‘ÔˆÚs
    '
    intPSC% = 0                                  ' ??ƒXƒeƒbƒvƒt?ƒO?Šú‰»
    intReCall% = BitOff%(intReCall%, 4)            ' Šù‘¶ƒtƒ@ƒC?Šm”FƒrƒbƒgOff
    intMenuItemSelectNo% = 0                     ' ??‘I‘ğ”Ô??ƒZƒbƒg
    intFormProcessStep% = intPSC%
    '
    Resume ErrExit
    '
ErrExit:
End Sub
' ------------------------------------------------------------------------

' No sound
Private Sub txtEnter_KeyPress(KeyAscii As Integer)
    '
    Select Case KeyAscii%
    Case vbKeyReturn, vbKeyEscape
        '
        KeyAscii% = 0
        '
    End Select
    '
End Sub
' ------------------------------------------------------------------------

' ƒGƒfƒBƒbƒg‘O‚Ìİ’è
Private Sub fgrdGrid_BeforeEdit(Index As Integer, ByVal Row As Long, ByVal Col As Long, Cancel As Boolean)
    Dim strDigit    As String
    Dim intDigit    As Integer
    '
    With fgrdGrid(0)
        '
        strDigit$ = Right$("0000" & .TextMatrix$(.Row&, GRID_DIGITCOL%), 1)     ' ¬”“_ˆÈ‰º
        ' ¬”“_ˆÈ‰ºŒ…”æ“¾
        intDigit% = CInt("0" & Trim$(strDigit$))

        ' “ü—ÍŒ…”İ’è
        If intDigit% = 0 Then
            .EditMaxLength& = GRID_VALINPUTLEN% - 1
        Else
            .EditMaxLength& = GRID_VALINPUTLEN%
        End If
        '
        ' •ÏX•s‰Â‘®«”»’è
        If Not .Cell(flexcpFontBold, .Row&, .Col&) Then
            Cancel = True                                   ' •ÒW•s‰Â
        End If
        '
    End With
    '
End Sub
' ------------------------------------------------------------------------

' ƒGƒfƒBƒbƒgŒã‚Ìİ’è
Private Sub fgrdGrid_AfterEdit(Index As Integer, ByVal Row As Long, ByVal Col As Long)
    '
    ' •Ï”éŒ¾
    Dim strInputData        As String           ' “ü—Íƒf[ƒ^ˆê‹L‰¯
    Dim strDigit            As String           ' ¬”“_ˆÈ‰ºˆê‹L‰¯(Str)
    Dim strHex              As String           ' HEXƒ‚[ƒhˆê‹L‰¯(Str)
    Dim strMin              As String           ' MIN’lˆê‹L‰¯(Str)
    Dim strMax              As String           ' MAX’lˆê‹L‰¯(Str)
    Dim strSetData          As String           ' ƒ`ƒFƒbƒNŒã“ü—Íƒf[ƒ^
    '
    With fgrdGrid(0)
        If 0& >= .Row& Then
            .Row& = 1&
        End If
        '
        strInputData$ = .TextMatrix$(.Row&, .Col&)                              ' “ü—Íƒf[ƒ^ˆê‹L‰¯
        strDigit$ = Right$("0000" & .TextMatrix$(.Row&, GRID_DIGITCOL%), 1)     ' ¬”“_ˆÈ‰º
        strHex$ = Right$("0" & .TextMatrix$(.Row&, GRID_HEXCOL%), 2)            ' BCD/HEX
        strMin$ = .TextMatrix$(.Row&, GRID_MINCOL%)                             ' MIN’l
        strMax$ = .TextMatrix$(.Row&, GRID_MAXCOL%)                             ' MAX’l
        '
        ' “ü—Íƒf[ƒ^ƒ`ƒFƒbƒN
        strSetData$ = fncCheckInputData$(strInputData$, strDigit$, strHex$, strMin$, strMax$)
        '
        ' “ü—Íƒf[ƒ^”»’è
        If strSetData$ = String$(GRID_VALINPUTLEN%, "-") Then
            '
            ' ƒf[ƒ^ˆÙí
            .TextMatrix$(.Row&, .Col&) = strSetData$
            .Cell(flexcpBackColor, .Row&, GRID_SETVALCOL%) = &H400000               ' İ’è’l(”wŒiF)ƒfƒBƒtƒHƒ‹ƒg
            .Cell(flexcpFontItalic, .Row&, GRID_SETVALCOL%) = False                 ' İ’è’l‘®ƒfƒBƒtƒHƒ‹ƒg
            Exit Sub
            '
        End If
        '
        ' ƒf[ƒ^OK
        .TextMatrix$(.Row&, .Col&) = strSetData$
        '
        '
        Select Case .Col&
        Case GRID_SETVALCOL%
            '
            ' Set’l‚ª•ÏX‚³‚ê‚½
            ' Set’l•ÏX‹L‰¯(Font Italic‚É‚Ä•ÏX‹L‰¯)
            .Cell(flexcpBackColor, .Row&, GRID_SETVALCOL%) = GRID_CHANGEDCOLOR&     ' ”wŒiF•ÏX
            .Cell(flexcpFontItalic, .Row&, GRID_SETVALCOL%) = True                  ' ‘®ƒCƒ^ƒŠƒbƒN
            mnuEditMenu(2).Enabled = True                                           ' Writeƒƒjƒ…[Enable
            '' ƒc[ƒ‹ƒo[‚Ìƒ{ƒ^ƒ“Š„‚è“–‚Ä
            Call subButtonSpotEnable(tlbMenu, enumCommandNo.e_Save&)
            '
        End Select
        '
    End With
    '
End Sub
' ------------------------------------------------------------------------

' ƒZƒ‹ƒJ[ƒ\ƒ‹‚Ì•\¦(sƒJ[ƒ\ƒ‹‚Ì•\¦)
Private Sub fgrdGrid_EnterCell(Index As Integer)
    '
    '
    ' ƒJƒŒƒ“ƒgRow‚ª0‚Ì‚ÍƒJ[ƒ\ƒ‹‚ğ•\¦‚µ‚È‚¢
    If fgrdGrid(0).Row& <= 0 Then
        Exit Sub
    End If
    '
    With fgrdGrid(0)
        ' ƒ}ƒEƒXƒNƒŠƒbƒN‚É‚æ‚èƒZƒ‹‚ª‘I‘ğ‚³‚ê‚½‚ÌƒJƒŒƒ“ƒgƒZƒ‹”»’è
        If blnSetvalIsSelected Then
            .Col& = GRID_SETVALCOL%
        End If

        ' ƒJ[ƒ\ƒ‹•\¦
        .Cell(flexcpForeColor, .Row&, 0, .Row&, GRID_COLMAX% - 1) = &HFF&      ' ƒJ[ƒ\ƒ‹s‚Ì•¶šF(s‘S‘Ì)
        .Cell(flexcpBackColor, .Row&, 0, .Row&, GRID_COLMAX% - 1) = &HC0FFC0   ' ƒJ[ƒ\ƒ‹s‚Ì”wŒiF(s‘S‘Ì)

        ' Set’lEdit‹–‰Â”»’è(Edit‹–‰Â‚ªo‚Ä‚¢‚È‚¢‚ÍƒJƒŒƒ“ƒgƒZƒ‹ƒJ[ƒ\ƒ‹‚Í•\¦‚µ‚È‚¢)
        If blnSetvalEditPermit Then
            .Cell(flexcpBackColor, .Row&, .Col&) = &HFF00&                   ' ƒJƒŒƒ“ƒgƒZƒ‹‚Ì”wŒiF(¾Ù‚Ì‚İ)
        End If
    End With
    '
End Sub
' ------------------------------------------------------------------------

' ƒZƒ‹ƒJ[ƒ\ƒ‹‚ÌÁ‹
Private Sub fgrdGrid_LeaveCell(Index As Integer)
    '
    ' ƒJƒŒƒ“ƒgRow‚ª0‚Ì‚ÍƒJ[ƒ\ƒ‹‚ğÁ‹‚µ‚È‚¢
    If fgrdGrid(0).Row& <= 0 Then
        Exit Sub
    End If
    '
    With fgrdGrid(0)
        '
        ' Œ³‚ÌFó‘Ô•œŒ³(Set’l‚Ì‚İ)
        .Cell(flexcpForeColor, .Row&, 0, .Row&, GRID_COLMAX% - 1) = &HFFFFFF                ' s‘S‘ÌƒJ[ƒ\ƒ‹Á‹ (•¶šF)
        .Cell(flexcpBackColor, .Row&, 0, .Row&, GRID_COLMAX% - 1) = &H400000                ' s‘S‘ÌƒJ[ƒ\ƒ‹Á‹ (”wŒiF)

        ' ƒJ[ƒ\ƒ‹Á‹
        .Cell(flexcpForeColor, .Row&, 0, .Row&, GRID_COLMAX% - 1) = &HFFFF00                ' s‘S‘ÌƒJ[ƒ\ƒ‹Á‹ (•¶šF)
        If .Cell(flexcpFontItalic, .Row&, GRID_SETVALCOL%) Then
            .Cell(flexcpBackColor, .Row&, 0, .Row&, GRID_COLMAX% - 1) = GRID_CHANGEDCOLOR&  ' s‘S‘ÌƒJ[ƒ\ƒ‹Á‹ (”wŒiF)
        Else
            .Cell(flexcpBackColor, .Row&, 0, .Row&, GRID_COLMAX% - 1) = &H400000            ' s‘S‘ÌƒJ[ƒ\ƒ‹Á‹ (”wŒiF)
        End If

    End With
    '
End Sub
' ------------------------------------------------------------------------

' ƒL[“ü—Íˆ—
Private Sub fgrdGrid_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    '
    '
    With fgrdGrid(0)
        '
        Select Case KeyCode%
        Case vbKeyLeft
            '
            .Col& = GRID_SETVALCOL%
            '
        Case vbKeyRight
            '
            .Col& = GRID_SETVALCOL%
            '
        Case vbKeyUp
            '
            blnKeyUpFlag = True
            '
        Case vbKeyDown
            '
            blnKeyDownFlag = True
            '
        Case Else
            '
        End Select
        '
    End With
    '
End Sub
' ------------------------------------------------------------------------

' No sound
Private Sub fgrdGrid_KeyPress(Index As Integer, KeyAscii As Integer)
    '
    If KeyAscii% = vbKeyReturn Then
        '
        KeyAscii% = 0
        '
    End If
    '
End Sub
' ------------------------------------------------------------------------

' «,ªƒL[‰Ÿ‰º‚Ìƒy[ƒWƒXƒNƒ[ƒ‹ˆ—
' («,ªƒL[‚É‚ÄÅ‰ºs,Åãs‚ÖƒJ[ƒ\ƒ‹‚ªˆÚ“®‚µ‚½ƒy[ƒW’PˆÊ‚ÅƒXƒNƒ[ƒ‹‚·‚é)
Private Sub fgrdGrid_Scroll(Index As Integer)
    '
    With fgrdGrid(0)
        '
        ' «ƒL[”»’è
        If blnKeyDownFlag Then
            '
            .TopRow& = .Row&                          ' ƒJ[ƒ\ƒ‹‚ğƒXƒNƒ[ƒ‹Œã‚ÌˆÊ’u‚ÉƒZƒbƒg
            blnKeyDownFlag = False                  ' «·°‰Ÿ‰ºƒtƒ‰ƒOƒŠƒZƒbƒg
            '
        End If
        '
        ' ªƒL[”»’è
        If blnKeyUpFlag Then
            '
            ' Œ»İ•\¦‚³‚ê‚Ä‚¢‚és””»’è
            If .Row& - lngShowCount& > 1 Then
                .TopRow& = .Row& - lngShowCount& + 1   ' ƒJ[ƒ\ƒ‹‚ğ•\¦‚³‚ê‚Ä‚¢‚és‚Ìæ“ª‚ÉƒZƒbƒg
            Else
                .TopRow& = 1                         ' ƒJ[ƒ\ƒ‹‚ğƒf[ƒ^æ“ª‚ÉƒZƒbƒg
            End If
            '
            blnKeyUpFlag = False
            '
        End If
        '
    End With
    '
End Sub
' ------------------------------------------------------------------------

' ƒOƒŠƒbƒh€–Úƒ_ƒuƒ‹ƒNƒŠƒbƒN(ƒwƒ‹ƒvƒtƒH[ƒ€‚Ì•\¦)
Private Sub fgrdGrid_DblClick(Index As Integer)
    '
    ' •Ï”’è‹`
    Dim intRet              As Integer
    Dim intNo               As Integer
    Dim intType             As Integer
    Dim strHelpDir          As String
    Dim strSetFileNameImg   As String
    Dim strSetFileNameTxt   As String
    Dim strJpgFileName      As String
    Dim strBmpFileName      As String
    Dim strTxtFileName      As String
    Dim strName             As String
    Dim strFunction         As String
    Dim strOther            As String
    '

    ' Set’l•ÒW‹–‰Â
    If blnSetvalEditPermit = False Then Exit Sub

    If fgrdGrid(0).Col = GRID_SETVALCOL Then
        Call fgrdGrid_BeforeEdit(Index%, fgrdGrid(Index%).Row&, GRID_SETVALCOL%, False)
        m_lngKeyBoard_Row& = fgrdGrid(Index%).Row&
        m_lngKeyBoard_TopRow& = fgrdGrid(Index%).TopRow&
        txtEdit.Text = fgrdGrid(Index%).TextMatrix$(fgrdGrid(Index%).Row&, GRID_SETVALCOL%)
        ' ƒtƒH[ƒ€‚ªƒ[ƒh‚³‚ê‚Ä‚¢‚é‚©’²‚×‚é
        If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
        Call InPutKeyBoard(txtEdit, INPUTFLAG_TXT, GRID_VALINPUTLEN%, , , True, Me)
    End If
End Sub
' ------------------------------------------------------------------------

' ”ñ•\¦ƒJƒ‰ƒ€§Œä(Šg’£•\¦ON/OFF)
'   0:Hidden 1:Appear
Private Sub subColumnHidden(intFlag As Integer)
    '
    With fgrdGrid(0)
        '
        Select Case intFlag%
        Case 0
            '
            .ColHidden(GRID_SETADRCOL%) = True
            .ColHidden(GRID_SETADRCOL_Up%) = True
            .ColHidden(GRID_MINCOL%) = True
            .ColHidden(GRID_MAXCOL%) = True
            .ColHidden(GRID_EDITCOL%) = True
            .ColHidden(GRID_DIGITCOL%) = True
            .ColHidden(GRID_HEXCOL%) = True
            .ColHidden(GRID_SHOWCOL%) = True
            .ColHidden(GRID_ITEMNOCOL%) = True
            .ColHidden(GRID_BACKSETVALCOL%) = True

            .ColHidden(GRID_FUNCTIONCOL%) = True
            '
        Case 1
            '
            .ColHidden(GRID_SETADRCOL%) = False
            .ColHidden(GRID_SETADRCOL_Up%) = False
            .ColHidden(GRID_MINCOL%) = False
            .ColHidden(GRID_MAXCOL%) = False
            .ColHidden(GRID_EDITCOL%) = False
            .ColHidden(GRID_DIGITCOL%) = False
            .ColHidden(GRID_HEXCOL%) = False
            .ColHidden(GRID_SHOWCOL%) = False
            .ColHidden(GRID_ITEMNOCOL%) = False
            .ColHidden(GRID_BACKSETVALCOL%) = False

            .ColHidden(GRID_FUNCTIONCOL%) = False
            '
        End Select
        '
    End With
    '
End Sub
' ------------------------------------------------------------------------

' Form‰Šú‰»
Private Function fncInitializeForm() As Integer
    '
    ' •Ï”éŒ¾
    Dim intCounter      As Integer
    '
        Me.Caption$ = FUNCTION_NAME_E$
    intTextWidth% = picSetvalue.TextWidth!("#")                   ' 1Chara•æ“¾
    intTextHeight% = picSetvalue.TextHeight!("#")                 ' 1Chara‚‚³æ“¾
    '
    ' Grid‰Šú‰»
    With fgrdGrid(0)
            .FormatString$ = GRID_TITLE_E$                        ' ‰pŒêƒ^ƒCƒgƒ‹
        
        mnuOutputMenu(1).Visible = False
        mnuOutputMenu(3).Visible = False
        mnuOutputMenu(4).Visible = False
        
        .FixedCols& = 0                                         ' ŒÅ’è—ñ'0'
        .AllowSelection = False                                 ' ”ÍˆÍ‘I‘ğ•s‰Â”\
        .BackColor = &H400000                                   ' ”wŒiF
        .ForeColor = &HFFFFFF                                   ' •¶šF
        '
        ' ƒ^ƒCƒgƒ‹sİ’è
        .ColWidth&(0) = picSetvalue.TextWidth!(String$(GRID_SETPC_LEN% + 1, "#"))
        .ColWidth&(1) = picSetvalue.TextWidth!(String$(GRID_NO_LEN% + 1, "#"))
        .ColWidth&(2) = picSetvalue.TextWidth!(String$(GRID_NAMETEXT_LEN% + 1, "#"))
        .ColWidth&(3) = picSetvalue.TextWidth!(String$(GRID_FUNCTIONTEXT_LEN% + 1, "#"))
        .ColWidth&(4) = picSetvalue.TextWidth!(String$(GRID_OTHERTEXT_LEN% + 1, "#"))
        .ColWidth&(5) = picSetvalue.TextWidth!(String$(GRID_UNITTEXT_LEN% + 1, "#"))
        .ColWidth&(6) = picSetvalue.TextWidth!(String$(GRID_SET_LEN% + 1, "#"))
        .ColWidth&(7) = picSetvalue.TextWidth!(String$(GRID_MIN_LEN% + 1, "#"))
        .ColWidth&(8) = picSetvalue.TextWidth!(String$(GRID_MAX_LEN% + 1, "#"))
        .ColWidth&(9) = picSetvalue.TextWidth!(String$(GRID_SETATT_LEN% + 1, "#"))
        .ColWidth&(10) = picSetvalue.TextWidth!(String$(GRID_DIGIT_LEN% + 1, "#"))
        .ColWidth&(11) = picSetvalue.TextWidth!(String$(GRID_HEX_LEN% + 1, "#"))
        .ColWidth&(12) = picSetvalue.TextWidth!(String$(GRID_SHOWATT_LEN% + 1, "#"))
        .ColWidth&(13) = picSetvalue.TextWidth!(String$(GRID_ITEMNO_LEN% + 1, "#"))
        .ColWidth&(14) = picSetvalue.TextWidth!(String$(GRID_VALUE_LEN% + 1, "#"))
        .ColWidth&(15) = .ColWidth&(0)
        '
        ' ”ñ•\¦—ñİ’è
        Call subColumnHidden(0)
        '
        ' Grid•İ’è
        .Width! = intTextWidth% * 3                       ' ‚’¼ƒXƒNƒ[ƒ‹ƒo[ƒIƒtƒZƒbƒg
        For intCounter% = 0 To GRID_COLMAX% - 1
            If Not .ColHidden(intCounter%) Then
                .Width! = .Width! + .ColWidth&(intCounter%)
            End If
        Next intCounter%
        '
        ' Grid‚‚³İ’è
        .Height! = Me.Height! - intTextHeight% * 6
        '
        Me.Width! = .Width! + intTextWidth%                ' Form•İ’è
        ' ƒc[ƒ‹ƒo[‚Ìƒ{ƒ^ƒ“Š„‚è“–‚Ä
        If SYS_TOUCH_PANEL_ENABLED Then
            .Height! = Me.Height! - intTextHeight% * 9
            .Width! = .Width! - 75
            Me.Width! = .Width! + (intTextWidth% * 2)
        End If
        '
    End With
    '
    Me.KeyPreview = True
    
    ' ƒRƒ“ƒ{ƒ{ƒbƒNƒX1ŒÂ
    pnlAreaTitle.Visible = False
    cboIndexItem(0).Visible = False
    pnlIndexTitle.Visible = False
    cboIndexItem(2).Visible = False

    With picSetvalue
        cboIndexItem(0).Width! = intLabelTextWidth% * (FRM_NODETITLELEN% + 2)                   ' NODEƒCƒ“ƒfƒbƒNƒXƒRƒ“ƒ{•
        cboIndexItem(1).Width! = intLabelTextWidth% * (GRID_NAMETEXT_LEN% + 2)                  ' NAMEƒCƒ“ƒfƒbƒNƒXƒRƒ“ƒ{•
        cboIndexItem(2).Width! = intLabelTextWidth% * (GRID_FUNCTIONTEXT_LEN% + 2)              ' FUNCTIONƒCƒ“ƒfƒbƒNƒXƒRƒ“ƒ{•
    End With
    cboIndexItem(0).Left! = pnlAreaTitle.Left! + pnlAreaTitle.Width! + intTextWidth% * 2        ' NODEƒRƒ“ƒ{ˆÊ’u

    pnlNameTitle.Left! = pnlAreaTitle.Left!                                                     ' NAMEƒ^ƒCƒgƒ‹ˆÊ’u
    cboIndexItem(1).Left! = pnlNameTitle.Left! + pnlNameTitle.Width! + intTextWidth% * 2        ' NAMEƒRƒ“ƒ{ˆÊ’u

    pnlIndexTitle.Left! = cboIndexItem(1).Left! + cboIndexItem(1).Width! + intTextWidth% * 2    ' FUNCTIONƒ^ƒCƒgƒ‹ˆÊ’u
    cboIndexItem(2).Left! = pnlIndexTitle.Left! + pnlIndexTitle.Width! + intTextWidth% * 2      ' FUNCTIONƒRƒ“ƒ{ˆÊ’u
    pnlCount.Left! = cboIndexItem(1).Left! + cboIndexItem(1).Width! + intTextWidth% * 2         ' COUNTƒ^ƒCƒgƒ‹ˆÊ’u
    pnlCount.Width! = intLabelTextWidth% * 14                                                   ' COUNTƒpƒlƒ‹•
    If SYS_TOUCH_PANEL_ENABLED Then
        fraCondition.Left! = cmdCommand(0).Left!
    Else
        fraCondition.Left! = cmdCommand(0).Left! + cmdCommand(0).Width!
    End If
    fraCondition.Width! = cmdScroll(0).Left! + cmdScroll(0).Width! - fraCondition.Left!
    '
    pnlError.Width! = fraCondition.Width! - (intTextWidth% * 3)
    pnlError.Left! = pnlAreaTitle.Left!

    ' ¦Function”FØ‚ÌCANCEL‚ğ—LŒø‚É‚·‚é‚ÍAƒRƒƒ“ƒgƒAƒEƒg‚µ‚Ä‰º‚³‚¢B
    Me.mnuCancel.Visible = False

End Function
' ------------------------------------------------------------------------

' INIÌ§²Ù‚©‚çƒeƒLƒXƒgƒf[ƒ^‚ğ“Ç‚İ‚Ş
Private Function fncGetTextFileData() As Integer
    '
    ' •Ï”éŒ¾
    Dim blnNameItemSet      As Boolean              ' NameƒCƒ“ƒfƒbƒNƒXƒAƒCƒeƒ€“o˜^Ï‚İƒtƒ‰ƒO
    Dim blnIndexSet         As Boolean              ' FunctionƒCƒ“ƒfƒbƒNƒXƒAƒCƒeƒ€“o˜^Ï‚İƒtƒ‰ƒO
    Dim blnSkip             As Boolean              ' @ŒŸo ƒf[ƒ^“o˜^ƒXƒLƒbƒvƒtƒ‰ƒO
    Dim intRet              As Integer
    Dim intCounter          As Integer
    Dim intCounter2         As Integer              ' ƒCƒ“ƒfƒbƒNƒXƒAƒCƒeƒ€Ši”[—pƒJƒEƒ“ƒ^
    Dim intTextCounter      As Integer              ' ƒeƒLƒXƒgƒJƒEƒ“ƒ^
    Dim intFileMaxCount     As Integer
    Dim intFreeFile         As Integer
    Dim intFileNumber       As Integer
    Dim intLineCounter      As Integer              ' ƒGƒ‰[”­¶‚Ì•\¦—p
    '
    Dim intNameItemCounter  As Integer              ' NameƒCƒ“ƒfƒbƒNƒXŠi”[ƒ|ƒCƒ“ƒ^
    Dim intIndexItemCounter As Integer
    Dim intAllTextCounter   As Integer
    '
    Dim lngSetAddr          As Long
    Dim strIniFileName      As String
    Dim strData             As String
    Dim strConvertData()    As String
    Dim strErrorMsg         As String

    ' ƒm[ƒh‘I‘ğƒRƒ“ƒ{ƒ{ƒbƒNƒXİ’è
    For intCounter% = 1 To g_typParamListIndex.typParameterIndex.intFileMaxCount%
        If Len(Trim$(g_typParamListIndex.typParameterIndex.strFileNames$(intCounter%))) > 0 Then
            Me.cboIndexItem(0).AddItem Left$(Trim$(g_typParamListIndex.typParameterIndex.strAreaType$(intCounter%)) & Space$(12), 12)
        End If
    Next intCounter%
    '
    Me.cboIndexItem(0).Text$ = Me.cboIndexItem(0).List$(0)                    ' ƒm[ƒhæ“ª€–Úİ’è

    ' ALL NAMEƒRƒ“ƒ{ƒ{ƒbƒNƒXæ“ª•\¦ˆ—
    lstSortList.Clear
    For intCounter2% = 1 To g_typParamListIndex.typParameterIndex.intFileMaxCount%
        If (Len(Trim$(g_typParamListIndex.typParameterIndex.strFileNames$(intCounter2%))) > 0) And (Trim$(g_typParamListIndex.typParameterIndex.strAreaType$(intCounter2%)) <> "") Then
            Me.lstSortList.AddItem Left$(Trim$(g_typParamListIndex.typParameterIndex.strAreaType$(intCounter2%)) & Space$(12), 12)
        End If
    Next intCounter2%
    '
    Me.cboIndexItem(1).Clear
    Me.cboIndexItem(1).AddItem strAllNameItem$
    '
    For intCounter2% = 0 To lstSortList.ListCount% - 1
        '
        Me.cboIndexItem(1).AddItem lstSortList.List$(intCounter2%)
        '
    Next intCounter2%
    Me.cboIndexItem(1).Text$ = Me.cboIndexItem(1).List$(0)                    ' æ“ª€–Úİ’è

End Function
' ------------------------------------------------------------------------

' ğŒˆê’v€–ÚŒŸõ, Gridƒf[ƒ^XV
'   NAMEƒCƒ“ƒfƒbƒNƒXƒRƒ“ƒ{ƒ{ƒbƒNƒX‚Åw’è‚³‚ê‚½ƒCƒ“ƒfƒbƒNƒX”Ô†‚©‚çƒf[ƒ^ƒOƒŠƒbƒh‚É€–Ú“à—e‚ğƒZƒbƒg‚·‚éB
Private Function fncSetSearchData(strSetNameItem As String, _
                                  strFunctionItem As String) As Integer
    '
    ' •Ï?éŒ¾
    Dim intLp1              As Integer                      ' ƒJƒE?ƒ^
    Dim intCounter          As Integer                      ' ”Ä—pƒJƒE?ƒ^
    Dim intCounter2         As Integer                      ' ”Ä—pƒJƒE?ƒ^
    Dim intHidCount         As Integer                      ' •\¦‘®«(Pass“ü—Í)‚Å•\¦‚³‚ê‚éƒAƒCƒe??
    Dim strSearchItem       As String                       ' NameText‚Ì“à—eˆê?‹L‰¯
    Dim strDelimit          As String                       ' Additem—pƒf?ƒ~ƒ^ CHR$(9)
    Dim strName             As String                       ' NameƒeƒLƒXƒgˆê?‹L‰¯
    Dim strFunction         As String                       ' FunctionƒeƒLƒXƒgˆê?‹L‰¯
    Dim strOther            As String                       ' OtherƒeƒLƒXƒgˆê?‹L‰¯
    Dim blnAddNameItemFlag  As Boolean                      ' Name?–Ú’Ç‰Á?‰Âƒt?ƒO
    Dim blnAddFuncItemFlag  As Boolean                      ' Function?–Ú’Ç‰Á?‰Âƒt?ƒO
    Dim lngValue            As Long
    Dim strValue            As String
    '
    On Error GoTo Err
    '
    ' •Ï??Šú‰»
    strDelimit$ = Chr$(9)
    strSetNameItem$ = Trim$(strSetNameItem$)
    strFunctionItem$ = Trim$(strFunctionItem$)
    '
    ' s??ƒZƒbƒg
    fgrdGrid(0).Rows& = 1
    fgrdGrid(0).ScrollBars = flexScrollBarNone
    timSetvalue.Enabled = False

    '
    For intCounter2% = 1 To g_typParamListIndex.typParameterIndex.intFileMaxCount%
        For intCounter% = 1 To FRM_TEXTLINEMAX%

            '
            ' Œ¾Œê?[ƒh”»’è
            With g_typParamListText.typParameterText(intCounter2%, intCounter%)
                ' English
                strName$ = .strNameTextE$
                strOther$ = .strOtherTextE$
            
                ' NameItem”»’è
                Select Case strSetNameItem$

                    Case strAllNameItem$
                        '
                        blnAddNameItemFlag = True

                        '
                    Case Else
                        '
                        strSearchItem$ = Trim$(strName$)

                        '
                        ' '@'”»’è
                        ' @?–Ú”»’è(@?–Ú??)
                        If Len(Trim$(.strNo$)) > 0 And .strAt$ <> "@" Then

                            '
                            If strSearchItem$ = Trim$(strSetNameItem$) Then
                                ' Hit
                                blnAddNameItemFlag = True
                            Else
                                blnAddNameItemFlag = False
                            End If

                            '
                        Else
                            blnAddNameItemFlag = False
                        End If

                        '
                End Select

                '
                ' FunctionName”»’è
                Select Case strFunctionItem$

                    Case strAllFunctionName$
                        '
                        blnAddFuncItemFlag = True                       ' ‘SFunction‘ÎÛ

                        '
                    Case Else

                        '
                        ' Functionˆê’v”»’è
                        If Trim$(strFunction$) = strFunctionItem$ Then
                            ' HIt
                            blnAddFuncItemFlag = True
                        Else
                            blnAddFuncItemFlag = False
                        End If

                        '
                End Select

                '
                ' ?–Ú’Ç‰Á”»’è
                If blnAddNameItemFlag And blnAddFuncItemFlag Then

                    '
                    ' @?–Ú”»’è(@?–Ú??)
                    If Len(Trim$(.strNo$)) > 0 And .strAt$ <> "@" Then
                        '
                        ' ?–Ú’Ç‰Á
                        lngValue& = fncGetMelsecData_WDW&(.intSetLAddr%, .intSetUAddr%, .lngMin&)

                        If .intDigit% = 0 Then
                            strValue$ = CStr(lngValue&)
                        Else
                            strValue$ = Trim$(CStr(lngValue& \ (10 ^ .intDigit%))) & "." & Right$(String$(.intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ .intDigit%))), .intDigit%)
                        End If

                        fgrdGrid(0).AddItem Right$("0000" & CStr(.intSetLAddr%), 4) & strDelimit$ & .strNo$ & strDelimit$ & strName$ & strDelimit$ & strFunction$ & strDelimit$ & strOther$ & strDelimit$ & .strUnit$ & strDelimit$ & strValue$ & strDelimit$ & CStr(.lngMin&) & strDelimit$ & CStr(.lngMax&) & strDelimit$ & CStr(.intEdit%) & strDelimit$ & CStr(.intDigit%) & strDelimit$ & strDelimit$ & CStr(.intShow%) & strDelimit$ & CStr(.lngItemNo&) & strDelimit$ & "" & strDelimit$ & Right$("0000" & CStr(.intSetUAddr%), 4)
                        '
                        ' ƒO?ƒbƒh‚Ì?‚³‚ğ‚Q”{‚É‚·‚é
                        intLp1% = intLp1% + 1
                        fgrdGrid(0).RowHeight&(intLp1%) = fgrdGrid(0).RowHeight&(intLp1%) * 2

                        ' Set•ÏX•s‰Â‘®«”»’è
                        If .intEdit% = 1 Then
                            '
                            fgrdGrid(0).Cell(flexcpFontBold, fgrdGrid(0).Rows& - 1, GRID_SETVALCOL%) = False                  ' Set’l•ÏX•s‰Â(ƒtƒH?ƒg•W?)
                            fgrdGrid(0).Cell(flexcpForeColor, fgrdGrid(0).Rows& - 1, 0, fgrdGrid(0).Rows& - 1, GRID_SETVALCOL%) = GRID_NOCHANGECOLOR&    ' Set’l•ÏX•s‰Â(•¶?F•ÏX)

                        End If

                        '

                        ' 1sF‚ğ•ÏX‚·‚éAManual?‚Ì‚İ•ÏX‰Â”\?–Ú‚Ì•\¦F‚Ì•ÏX
                        If .intEdit% = 0 Then

                            fgrdGrid(0).Cell(flexcpFontBold, fgrdGrid(0).Rows& - 1, GRID_SETVALCOL%) = True                       ' Set’l•ÏX‰Â(ƒtƒH?ƒg•W?)
                            fgrdGrid(0).Cell(flexcpForeColor, fgrdGrid(0).Rows& - 1, 0, fgrdGrid(0).Rows& - 1, GRID_SETVALCOL%) = GRID_CHANGECOLOR_1&       ' Set’l•ÏX‰Â(•¶?F•ÏX)
                        End If

                        ' •\¦‘®«”»’è
                        If .intShow% = 1 Then
                            '
                            fgrdGrid(0).RowHidden(fgrdGrid(0).Rows& - 1) = True                          ' ’Êí•\¦‚µ‚È‚¢
                            intHidCount% = intHidCount% + 1                                               ' ‰B‚µƒAƒCƒe??ƒJƒE?ƒg
                            '
                        End If

                        '
                    End If

                    '
                End If

            End With

            '
            ' ƒt?ƒO?ƒZƒbƒg
            blnAddNameItemFlag = False              ' BathƒAƒCƒe?(NameText)?õğ?
            blnAddFuncItemFlag = False              ' IndexƒAƒCƒe?(FunctionText)?õğ?
            '
        Next intCounter%
    Next intCounter2%

    pnlCount.Caption$ = "COUNT " & CStr(fgrdGrid(0).Rows& - 1)

    If fgrdGrid(0).Rows& - 1 = 0 Then
        '
        mnuEdit.Enabled = False
        mnuOutput.Enabled = False
        Call subButtonSpotDisable(tlbMenu, enumCommandNo.e_Csv&)
        '
    Else
        '
        mnuEdit.Enabled = True
        mnuOutput.Enabled = True
        Call subButtonSpotEnable(tlbMenu, enumCommandNo.e_Csv&)
        '
    End If

    '
    ' •\¦?–Ú‚ª•ÏX‚³‚ê‚½?‚Í‰æ–ÊXV‚Ìˆ×A•\¦—Ìˆæ•Ï?‚ğ?Šú‰»‚·‚é
    lngShowStartRowNew& = 0
    lngShowStartRowOld& = 0
    lngShowEndRowNew& = 0
    lngShowEndRowOld& = 0

    '
    With fgrdGrid(0)
        '
        ' Šg’£•\¦Off
        Call subColumnHidden(0)
        '
        .ScrollBars = flexScrollBarBoth         ' ƒXƒN?[?ƒo[•\¦

        If .Visible And .Enabled Then .SetFocus                               ' GridƒtƒH[ƒJƒXƒZƒbƒg

        '
        ' GridƒJ[ƒ\?•\¦”»’è (?õ?‰Ê‚ª0?‚Ì?‚ÍƒJ[ƒ\?‚ğ•\¦‚µ‚È‚¢)
        If .Rows& >= 2 Then
            .Row& = 1&
            Call fgrdGrid_EnterCell(0)
        End If

        '
    End With

    '
    '
    ' SetValueTimer‹N“®
    Call timSetvalue_Timer
    '
    fncSetSearchData% = 0
    '
    Exit Function
    '
Err:
    '
    fncSetSearchData% = -1
    Resume ErrExit
    '
ErrExit:
    '
End Function
' ------------------------------------------------------------------------

' İ’è’l‘—M
Private Function fncSendingData() As Integer

        fraMessage.Caption$ = "Data Send"
        pnlMessage.Caption$ = "Data Send OK ?"
    Call subEnableChange(1)                 ' ‘ó‘Ô‚ÉˆÚs

    ' ƒƒjƒ…[‘I‘ğ€–Ú¯•Ê”Ô†ƒZƒbƒg
    intMenuItemSelectNo% = eSend

End Function
' ------------------------------------------------------------------------

' ƒZƒbƒgƒoƒŠƒ…[ƒ^ƒCƒ}[
Private Sub timSetvalue_Timer()
    '
    Dim blnColorFlag            As Boolean          ' ˆóü??ColorØŠ·—p
    Dim intRet                  As Integer          ' –ß‚è’l
    Dim intPSC                  As Integer          ' ??ƒXƒeƒbƒvƒt?ƒO•Ï? inrFormProcessStep‚ÌƒRƒs[
    Dim intCounter              As Integer          ' ”Ä—pƒJƒE?ƒ^
    Dim intCounter2             As Integer          ' ”Ä—pƒJƒE?ƒ^
    Dim intCounter3             As Integer          ' ”Ä—pƒJƒE?ƒ^
    Dim intDataCounter          As Integer          ' ƒf[ƒ^‘I‘ğƒJƒE?ƒ^
    Dim intFreeFile             As Integer          ' ƒtƒ@ƒC?”Ô?Ši”[—p
    Dim intWriteRowPosition()   As Integer          ' Set’l??RowCounter‹L‰¯—p
    Dim intDigit                As Integer          ' ¬?“_ˆÈ‰º??Ši”[—p
    Dim intHex                  As Integer          ' 10/16i?ƒt?ƒOŠi”[—p
    Dim intPeriodLoc            As Integer          ' ¬?“_İ’èê?‹L‰¯—p
    Dim intStartArea            As Integer          ' o—ÍŠJnƒG?ƒA‹L‰¯—p
    Dim intEndArea              As Integer          ' o—ÍI—¹ƒG?ƒA‹L‰¯—p
    Dim intAcNumber             As Integer          ' ƒAƒJƒE?ƒgƒtƒ@?ƒNƒV??”Ô?‹L‰¯—p
    Dim lngRet                  As Long
    Dim lngEqTitleColor         As Long             ' ˆóü??À²ÄÙFİ’è—p
    Dim lngEqEvenColor          As Long             ' ˆóü??‹ô??ƒC?Fİ’è—p
    Dim lngEqOddColor           As Long             ' ˆóü??Šï??ƒC?Fİ’è—p
    Dim strResult               As String           ' ’ÊM?‰Ê‹L‰¯—p
    Dim strWriteData()          As String           ' Set’l??Data‹L‰¯—p
    Dim strTitle                As String           ' ˆóü??ƒ^ƒCƒg?‹L‰¯—p
    Dim strLineData             As String           ' ˆóü???ƒC?ƒf[ƒ^‹L‰¯—p
    Dim strTemp                 As String           ' ˆê?‹L‰¯—p
    Dim strOpeJPN               As String
    Dim strOpeENG               As String
    Dim strStr                  As String

    Dim lngAddr                 As Long
    Dim lngAddrUp               As Long             ' İ’è±ÄŞÚ?ãˆÊ)
    Dim lngLowLimit             As Long             ' İ’è’l‰ºŒÀ
    Dim lngPlcValue             As Long             ' Plcæ“¾’lÜ°?
    Dim lngValue                As Long
    Dim strValue                As String           ' •\¦’l?[ƒN
    Dim blnRet                  As Boolean          ' –ß‚è’l(Boolean)
    Dim strMessage              As String
    Dim intBuff()               As Integer
    '
    Static intStackNo(1 To 4)   As Integer          ' ƒRƒ}?ƒh?MƒXƒ^ƒbƒN”Ô?Ši”[—p
    Static intRowCounter        As Integer          ' “Ç?Row—pƒJƒE?ƒ^
    Static intDataCount         As Integer          ' “Ç?ƒf[ƒ^ƒJƒE?ƒg‹L‰¯—p
    Static intPageCount         As Integer          ' ˆóü??Page”Ô?
    Static intLineCount         As Integer          ' ˆóü??LineƒJƒE?ƒ^
    '

    m_intFormTopReal% = Me.Top!
    m_intFormLeftReal% = Me.Left!

    'On Error GoTo Err:
    '
    ' ??ƒXƒeƒbƒvƒt?ƒOƒRƒs[
    intPSC% = intFormProcessStep%
    '
    ' Grid‚ªŒ»İ•\¦‚µ‚Ä‚¢‚éRow‚ÌStart,Endƒ|ƒC?ƒg,•\¦ƒf[ƒ^?æ“¾
    intRet% = fncGetShowArea%(lngShowStartRowNew&, lngShowEndRowNew&, lngShowCount&)

    '
    ' •\¦ƒG?ƒAXV”»’è
    If (lngShowStartRowNew& <> lngShowStartRowOld& Or lngShowEndRowNew& <> lngShowEndRowOld&) Then
        '
        ' •\¦ƒG?ƒA‚ªXV‚³‚ê‚Ä‚¢‚éˆ×AŠeƒG?ƒAÄ“Ç?‚İ
        lngShowStartRowOld& = lngShowStartRowNew&       ' •\¦ƒG?ƒAŠJn“_XV
        lngShowEndRowOld& = lngShowEndRowNew&           ' •\¦ƒG?ƒAI—¹“_XV
        '
    End If
    
    ' İ’è’l????”»’è (İ’è’l??ÀsBit On)
    If BitGet%(intPSC%, 3) Then

        ' İ’è’l??
        If intMenuItemSelectNo% = eSave Then
            Call subParaDataBuffSave(intBuff%(), MDEF_PARAMETER_ADR&, MDEF_PARAMETER_CNT&)
            ' ??ƒf[ƒ^‹[?ì¬
            intRowCounter% = 1

            With fgrdGrid(0)

                Do While (intRowCounter% < .Rows&)

                    If .Cell(flexcpFontItalic, intRowCounter%, GRID_SETVALCOL%) Then
                        ' ??ƒAƒh?ƒXƒZƒbƒg
                        lngAddr& = Trim$(.TextMatrix$(intRowCounter%, GRID_SETADRCOL%)) ' İ’è’lƒAƒh?ƒXColumn
                        ' ??ƒf[ƒ^ƒZƒbƒg
                        strValue$ = Trim$(.TextMatrix$(intRowCounter%, GRID_SETVALCOL%))
                        intPeriodLoc% = InStr(strValue$, ".")                           ' ¬?“_ˆÊ’uæ“¾

                        If intPeriodLoc% <> 0 Then
                            strValue$ = Left$(strValue$, intPeriodLoc% - 1) & Mid$(strValue$, intPeriodLoc% + 1)
                        End If

                        lngValue& = CLng(strValue$)
                        Call subSetMelsecData_DWord(lngAddr&, lngValue&)
                    End If

                    intRowCounter% = intRowCounter% + 1             ' RowƒJƒE?ƒ^ + 1
                Loop

            End With

            ' ?[ƒhƒp??[ƒ^”ÍˆÍƒ`ƒFƒbƒN+•â³
            blnRet = ParameterDataCheck(False)
            Call subParaDataBuffLoad(intBuff%())
            Erase intBuff%()

            If blnRet = True Then
                ' ??ƒf[ƒ^ì¬
                intRowCounter% = 1

                With fgrdGrid(0)

                    Do While (intRowCounter% < .Rows&)

                        If .Cell(flexcpFontItalic, intRowCounter%, GRID_SETVALCOL%) Then
                            ' ??ƒAƒh?ƒXƒZƒbƒg
                            lngAddr& = Trim$(.TextMatrix$(intRowCounter%, GRID_SETADRCOL%))         ' İ’è’lƒAƒh?ƒXColumn
                            lngAddrUp& = Trim$(.TextMatrix$(intRowCounter%, GRID_SETADRCOL_Up%))    ' İ’è’lƒAƒh?ƒXUpColumn
                            lngLowLimit& = Trim$(.TextMatrix$(intRowCounter%, GRID_MINCOL%))        ' İ’è’lÅ¬ØĞ¯ÄColumn
                            ' ??ƒf[ƒ^ƒZƒbƒg
                            strValue$ = Trim$(.TextMatrix$(intRowCounter%, GRID_SETVALCOL%))
                            intPeriodLoc% = InStr(strValue$, ".")                           ' ¬?“_ˆÊ’uæ“¾

                            If intPeriodLoc% <> 0 Then
                                strValue$ = Left$(strValue$, intPeriodLoc% - 1) & Mid$(strValue$, intPeriodLoc% + 1)
                            End If

                            If intMenuItemSelectNo% = eSave Then
                                lngPlcValue& = fncGetMelsecData_WDW&(lngAddr&, lngAddrUp&, lngLowLimit&)

                                If lngValue& <> lngPlcValue& Then
                                    strStr$ = Trim$(.TextMatrix$(intRowCounter%, GRID_NAMECOL%)) & " " & Trim$(.TextMatrix$(intRowCounter%, GRID_NOCOL%)) & ": " & CStr(lngPlcValue&) & "->" & CStr(lngValue&)

                                    intRet% = fncWriteOpLog("Mode Paramater Edit", "Mode Paramater Edit", strStr$, strStr$, "0", GetCurrentLoginUserName$, intNowBilingalFlag%)

                                End If
                            End If

                            lngValue& = CLng(strValue$)
                            Call subSetMelsecData_DWord(lngAddr&, lngValue&)
    
                            .Cell(flexcpFontItalic, intRowCounter%, GRID_SETVALCOL%) = False       ' •ÏX‘ÎÛİ’è’l(ƒtƒH?ƒgƒ^ƒCƒv)ƒfƒBƒtƒH?ƒg
                            .Cell(flexcpBackColor, intRowCounter%, 0, intRowCounter%, GRID_SETVALCOL%) = &H400000     ' İ’è’l(”wŒiF)ƒfƒBƒtƒH?ƒg
    
                        End If

                        intRowCounter% = intRowCounter% + 1             ' RowƒJƒE?ƒ^ + 1
                    Loop

                End With
    
                Call subParaDataWrite(DEFP_PARAMETER_DATA$, MDEF_PARAMETER_ADR&, MDEF_PARAMETER_CNT&)
                blnSetvalEditPermit = False                         ' Set’l•ÒW?‰Â
                blnSetvalIsSelected = False                         ' Set’l•ÒW?ƒt?ƒOƒZƒbƒg
                blnRet = fncChangeEditMode
                mnuEditMenu(2).Enabled = False                      ' Write?ƒj?[Enabled-Off
                g_typWriteReq.intSetParameterReq% = 1
                ' ’Êíó‘ÔˆÚs
                Call subEnableChange(0)
            Else
                Call subEnableChange(0)
                Call subEnableChange(9)                             ' •ÒWó‘Ô

                If mnuEditMenu(2).Enabled = True Then               ' Write?ƒj?[Enabled
                    '' ƒc[?ƒo[‚Ìƒ{ƒ^??‚è?‚Ä
                    Call subButtonSpotEnable(tlbMenu, enumCommandNo.e_Save&)
                End If
            End If
        End If

        If intMenuItemSelectNo% = eSend Then

            ' ?[ƒhƒp??[ƒ^”ÍˆÍƒ`ƒFƒbƒN+•â³
            If ParameterDataCheck(False) = True Then
                g_typWriteReq.intSetParameterReq% = 1
                intRet% = fncWriteOpLog("Mode Paramater Send", "Mode Paramater Send", "Mode parameter was saved in the sending.", "Mode parameter was saved in the sending.", "0", GetCurrentLoginUserName$, intNowBilingalFlag%)
            
            End If

            ' ’Êíó‘ÔˆÚs
            Call subEnableChange(0)
        End If

        intPSC% = BitOff(intPSC%, 3)                ' Œ»İ’l“Ç?ƒRƒ}?ƒh”­sOff
    End If

    '
    ' Disk,Printero—Í??”»’è (Disk,Printero—ÍBit On)
    If BitGet%(intPSC%, 4) Then
        
        Select Case intMenuItemSelectNo%

            Case eDisk
                ' <Disko—Í>
                blnRet = ParameterDataCSVWrite(strSetFileName$)

                If blnRet = True Then
                    intRet% = fncWriteOpLog("Mode Paramater Output", "Mode Paramater Output", "FileName: " & strSetFileName$, "FileName: " & strSetFileName$, "0", GetCurrentLoginUserName$, intNowBilingalFlag%)

                Else
                    strMessage$ = "The file writing malfunction"
                    Call frmMsgBox.ShowMessageBox("File Failure", strMessage$, 5000, Me)
                End If

            Case ePrinter

                ' <Printero—Í>
            Case eFileLoad
                ' <Disk“ü—Í>
                Call subParaDataBuffSave(intBuff%(), MDEF_PARAMETER_ADR&, MDEF_PARAMETER_CNT&)
            
                blnRet = ParameterDataCSVRead(strSetFileName$)

                If blnRet = True Then

                    ' ?[ƒhƒp??[ƒ^”ÍˆÍƒ`ƒFƒbƒN+•â³
                    If ParameterDataCheck(False) = True Then
                        Call subParaDataWrite(DEFP_PARAMETER_DATA$, MDEF_PARAMETER_ADR&, MDEF_PARAMETER_CNT&)
                        g_typWriteReq.intSetParameterReq% = 1
                        intRet% = fncWriteOpLog("Mode Paramater Input", "Mode Paramater Input", "FileName: " & strSetFileName$, "FileName: " & strSetFileName$, "0", GetCurrentLoginUserName$, intNowBilingalFlag%)

                    Else
                        Call subParaDataBuffLoad(intBuff%())
                        ' Grid‚ğŒ³‚Ì’l‚É–ß‚·
                        intRowCounter% = 1

                        Do While (intRowCounter% < fgrdGrid(0).Rows&)
                            ' ??ƒAƒh?ƒXƒZƒbƒg
                            lngAddr& = CLng(Trim$(fgrdGrid(0).TextMatrix$(intRowCounter%, GRID_SETADRCOL%)))
                            lngAddrUp& = CLng(Trim$(fgrdGrid(0).TextMatrix$(intRowCounter%, GRID_SETADRCOL_Up%)))    ' İ’è’lƒAƒh?ƒXUpColumn
                            lngLowLimit& = CLng(Trim$(fgrdGrid(0).TextMatrix$(intRowCounter%, GRID_MINCOL%)))        ' İ’è’lÅ¬ØĞ¯ÄColumn
                            lngValue& = fncGetMelsecData_WDW&(lngAddr&, lngAddrUp&, lngLowLimit&)
                            intDigit% = CInt(Trim$(fgrdGrid(0).TextMatrix$(intRowCounter%, GRID_DIGITCOL%)))

                            If intDigit% = 0 Then
                                strValue$ = CStr(lngValue&)
                            Else
                                strValue$ = Trim$(CStr(lngValue& \ (10 ^ intDigit%))) & "." & Right$(String$(intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ intDigit%))), intDigit%)
                            End If

                            fgrdGrid(0).TextMatrix$(intRowCounter%, GRID_SETVALCOL%) = strValue$
                            intRowCounter% = intRowCounter% + 1             ' RowƒJƒE?ƒ^ + 1
                        Loop

                    End If

                Else
                    Call subParaDataBuffLoad(intBuff%())
                    strMessage$ = "The file can not be extraordinarily read"
                    Call frmMsgBox.ShowMessageBox("File Failure", strMessage$, 5000, Me)
                End If

                Erase intBuff%()
        End Select

        '
        intPSC% = BitOff(intPSC%, 4)                ' o—Í??Š®—¹
        intPSC% = BitOff(intPSC%, 15)               ' Cancelƒrƒbƒg Off
        '
        intRowCounter = 0                           ' “Ç?Row—pƒJƒE?ƒ^
        intDataCount = 0                            ' “Ç?ƒf[ƒ^ƒJƒE?ƒg‹L‰¯—p
        intLineCount = 0                            ' ˆóü??Page”Ô?
        intPageCount = 0                            ' ˆóü??LineƒJƒE?ƒ^
        '
        intMenuItemSelectNo% = 0                    ' ??‘I‘ğ”Ô??ƒZƒbƒg
        '
        ' ’Êíó‘ÔˆÚs
        Call subEnableChange(0)
        '
    End If

    '
    intFormProcessStep% = intPSC%
    '
    timSetvalue.Enabled = True
    '
    Exit Sub
    '
    ' ƒv??ƒ^?Šú‰»??
PrintSetvalueList_Set:
    '
    Printer.ScaleMode = PD_SETVALUE_SCALEMODE%  ' ƒv??ƒ^?[ƒh‚Ìİ’è
    Printer.Font.Name = PD_SETVALUE_FONT_NAME$  ' ƒtƒH?ƒg–¼
    Printer.Font.Size = PD_SETVALUE_FONT_SIZE2% ' ƒ_ƒ~[‚Å ƒTƒCƒYİ’è
    Printer.Font.Bold = PD_SETVALUE_FONT_BOLD   ' ‘¾?/×?
    Printer.Font.Size = PD_SETVALUE_FONT_SIZE%  ' ‚±‚ê‚ªˆóü—pƒTƒCƒY
    'Printer.Orientation = vbPRORPortrait        ' ?–Ê‚Ì‹·‚¢•û‚ğã‚Éİ’è
    Return
    '
    ' ƒ^ƒCƒg?ˆóü??
PrintSetvalueList_Title:
    '
    Printer.ForeColor = lngEqTitleColor&

    ' Title1‚ÌƒZƒbƒg
        ' English
        strTitle = Space$(PD_SETVALUE_SPACE%) & FUNCTION_NAME_E & " List" & Space$(50) & "Date:" & Date$ & " Time:" & time$

    '
    Printer.Print strTitle

    '
    ' Title2‚ÌƒZƒbƒg
        ' English
        strTitle = LengthLeft$(Space$(PD_SETVALUE_SPACE%) & "No     TEXT                            " & Space$(2) & "        " & Space$(32) & Space$(2) & "UNIT      " & Space$(2) & "SET" & Space$(PD_SETVALUE_CHARAMAX%), PD_SETVALUE_CHARAMAX%)
    '
    Printer.Print strTitle
    '
    Return
    '
    ' ˆóüFİ’è
PrintSetvalueList_Set_Color:

    '
    If blnColorFlag Then
        ' ‹ô?s?
        Printer.ForeColor = lngEqEvenColor&
        blnColorFlag = False
    Else
        ' Šï?s?
        Printer.ForeColor = lngEqOddColor&
        blnColorFlag = True
    End If

    '
    Return
    '
    ' 1?ƒC?ˆóü
PrintSetvalueList_Print:
    '
    Printer.CurrentY = intLineCount
    GoSub PrintSetvalueList_Set_Color
    strLineData = LengthLeft$(Space$(PD_SETVALUE_SPACE%) & strLineData & Space$(PD_SETVALUE_CHARAMAX%), PD_SETVALUE_CHARAMAX%)
    Printer.Print strLineData
    '
    Return
    '
    ' ÅIsˆóü(ƒy[ƒW)
PrintSetvalueList_Page:

    '
    If intLineCount >= PD_SETVALUE_LINEMAX% - 1 Then ' ÅIƒy[ƒW
        '
        intPageCount = intPageCount + 1

        '
        If mnuOutputMenu(3).Checked Then
            ' PageNo‚ğƒv??ƒgƒAƒEƒg‚·‚é?
            intLineCount = 0
            Printer.CurrentY = PD_SETVALUE_LINEMAX%
            strTemp = "Page." & Str$(intPageCount)
            strTemp = Left$(Space$((PD_SETVALUE_CHARAMAX% - Len(strTemp)) \ 2) & strTemp & Space$(PD_SETVALUE_CHARAMAX%), PD_SETVALUE_CHARAMAX%)
            '
            Printer.ForeColor = lngEqTitleColor&
            Printer.Print strTemp
            Printer.EndDoc
            '
        Else
            ' PageNo‚ğƒv??ƒgƒAƒEƒg‚µ‚È‚¢?
            intLineCount = 0
            Printer.EndDoc
            '
        End If

        '
    End If

    '
    Return
    '
    ' ƒG?[”­¶?‚ÌƒG?[•\¦??
ErrShow:
    '
    pnlMessage.ForeColor = &HFF                 ' ÔFİ’è
    Call subEnableChange(5)                     ' ƒG?[Šm”Fó‘ÔˆÚs
    '
    intPSC = 0                                  ' ??ƒXƒeƒbƒvƒt?ƒO?Šú‰»
    '
    intRowCounter = 0                           ' “Ç?Row—pƒJƒE?ƒ^
    intDataCount = 0                            ' “Ç?ƒf[ƒ^ƒJƒE?ƒg‹L‰¯—p
    intLineCount = 0                            ' ˆóü??Page”Ô?
    intPageCount = 0                            ' ˆóü??LineƒJƒE?ƒ^
    intMenuItemSelectNo% = 0                    ' ??‘I‘ğ”Ô??ƒZƒbƒg
    intFormProcessStep% = intPSC%
    '
    Return
    '
Err:

    '
    If Err.Number = 396 Then
        Resume Next
    End If

    '
    ' ƒfƒBƒXƒN—e—Ê•s‘«”»’è
    If Err.Number = 61 Then
        Resume ErrClose
    End If

    '
    Select Case intMenuItemSelectNo%

        Case eSave
            fraMessage.Caption$ = "Error"
            pnlMessage.Caption$ = FUNCTION_NAME_E & " output error."

        Case eSend

            fraMessage.Caption$ = "Error"
            pnlMessage.Caption$ = FUNCTION_NAME_E & " send error."

        Case eDisk
            ' Disk???‚ÌƒG?[
            fraMessage.Caption$ = "Error"
            pnlMessage.Caption$ = FUNCTION_NAME_E & " disk output error."

        Case ePrinter
            ' Printer???‚ÌƒG?[
            fraMessage.Caption$ = "Error"
            pnlMessage.Caption$ = FUNCTION_NAME_E & " printer output error."

            '
        Case eFileLoad
            ' Disk“ü—Í???‚ÌƒG?[
            fraMessage.Caption$ = "Error"
            pnlMessage.Caption$ = FUNCTION_NAME_E & " disk input error."

            '
        Case Else
            '
            ' ‚»‚Ì‘¼‚ÌƒG?[
            fraMessage.Caption$ = "Error"
            pnlMessage.Caption$ = FUNCTION_NAME_E & " list process error."
    End Select

    '
    GoSub ErrShow
    '
    Resume ErrExit
    '
ErrClose:
    '
    ' ƒtƒ@ƒC?ƒN?[ƒY
    Close #intFreeFile
    ' İ’è’l??‚İDisk—e—Ê•s‘«•\¦
    fraMessage.Caption$ = "Error"
    pnlMessage.Caption$ = "Disk capacity error."
    '
    GoSub ErrShow
    '
    Exit Sub
    '
ErrExit:
    '
End Sub
' ------------------------------------------------------------------------

' ƒ‚[ƒhƒpƒ‰ƒ[ƒ^”ÍˆÍƒ`ƒFƒbƒN+•â³
Private Function ParameterDataCheck(ByVal blnDataEnt As Boolean) As Boolean

    Dim intIp1              As Integer
    Dim intIp2              As Integer
    Dim intFreeFile         As Integer              ' ƒtƒ@ƒC?”Ô?Ši”[—p
    Dim lngValue            As Long
    Dim strValue            As String
    Dim blnRet              As Boolean
    Dim blnExit             As Boolean
    Dim strMessage          As String

    blnRet = True
    blnExit = False

    For intIp1% = 1 To g_typParamListIndex.typParameterIndex.intFileMaxCount%

        ' DataCheck
        For intIp2% = LBound(g_typParamListText.typParameterText, 2) To UBound(g_typParamListText.typParameterText, 2)

            With g_typParamListText.typParameterText(intIp1%, intIp2%)

                ' –¢g—p?ƒC?/'@'”»’è
                If Len(Trim$(.strNo$)) > 0 And .strAt$ <> "@" Then
                    lngValue& = fncGetMelsecData_WDW&(.intSetLAddr%, .intSetUAddr%, .lngMin&)

                    If (.lngMin& <= lngValue&) And (lngValue& <= .lngMax&) Then
                    Else

                        If blnDataEnt = True Then
                            Call subSetMelsecData_DWord(.intSetLAddr%, .lngMin&)
                        Else
                            strMessage$ = Trim$(.strNameTextE$) & " " & .strNo$ & "=" & CStr(lngValue&) & ": The error in the range(" & CStr(.lngMin&) & "-" & CStr(.lngMax&) & ")"
                            Call frmMsgBox.ShowMessageBox("Save Failure", strMessage$, 5000, Me)
                            blnExit = True
                        End If

                        blnRet = False
                    End If
                End If

            End With

            If blnExit = True Then Exit For
        Next intIp2%

        If blnExit = True Then Exit For
    Next intIp1%

    ParameterDataCheck = blnRet
End Function
'----------------------------------------------------------------------------

' ƒ‚[ƒhƒpƒ‰ƒ[ƒ^“Ç
Private Function ParameterDataCSVRead(ByRef strFileName As String)

    Dim intIp1              As Integer
    Dim intIp2              As Integer
    Dim intFreeFile         As Integer              ' ƒtƒ@ƒCƒ‹”Ô†Ši”[—p
    Dim blnFileOpen         As Boolean
    Dim intPeriodLoc        As Integer
    Dim lngAddr             As Long
    Dim lngValue            As Long
    Dim strValue            As String
    Dim strTemp             As String
    Dim blnRet              As Boolean
    Dim strWriteData()      As String
    Dim intRowCounter       As Integer

    blnFileOpen = False
    On Error GoTo ParameterDataCSVRead_Err

    ParameterDataCSVRead = True
    ' ƒeƒLƒXƒgƒtƒ@ƒCƒ‹ƒI[ƒvƒ“
    If Len(Trim$(Dir$(strFileName$, 0))) > 0 Then
        intFreeFile% = FreeFile()
        Open strFileName$ For Input As #intFreeFile
        blnFileOpen = True

        ' ƒ^ƒCƒgƒ‹“ü—Í
        If EOF(intFreeFile%) <> True Then
            Line Input #intFreeFile, strTemp$
            If strTemp$ = "ParameterData" Then
                Do While (EOF(intFreeFile%) <> True)
                    Line Input #intFreeFile, strTemp$
                    strWriteData$ = Split(strTemp$, ",")
                    If UBound(strWriteData$) = 5 Then
                        If DegitCheck(strWriteData$(0)) = 1 Then
                            intIp1% = CInt(strWriteData$(0))
                            If (1 <= intIp1%) Or (intIp1% <= g_typParamListIndex.typParameterIndex.intFileMaxCount%) Then
                                blnRet = False
                                For intIp2% = LBound(g_typParamListText.typParameterText, 2) To UBound(g_typParamListText.typParameterText, 2)
                                    With g_typParamListText.typParameterText(intIp1%, intIp2%)
                                        ' –¢g—pƒ‰ƒCƒ“/'@'”»’è
                                        If Len(Trim$(.strNo$)) > 0 And .strAt$ <> "@" Then
                                            If strWriteData$(1) = .strNo$ Then
                                                ' ‘ƒAƒhƒŒƒXƒZƒbƒg
                                                lngAddr& = CLng(.intSetLAddr%)
                                                ' ‘ƒf[ƒ^ƒZƒbƒg
                                                strValue$ = strWriteData$(5)
                                                intPeriodLoc% = InStr(strValue$, ".")                           ' ¬”“_ˆÊ’uæ“¾
                                                If intPeriodLoc% <> 0 Then
                                                    strValue$ = Left$(strValue$, intPeriodLoc% - 1) & Mid$(strValue$, intPeriodLoc% + 1)
                                                End If
                                                If DegitCheck(strValue$) = 1 Then
                                                    lngValue& = CLng(strValue$)
                                                    Call subSetMelsecData_DWord(lngAddr&, lngValue&)
                                                End If
                                                blnRet = True
                                                intRowCounter% = 1
                                                Do While (intRowCounter% < fgrdGrid(0).Rows&)
                                                    ' ‘ƒAƒhƒŒƒXƒZƒbƒg
                                                    If lngAddr& = CLng(Trim$(fgrdGrid(0).TextMatrix$(intRowCounter%, GRID_SETADRCOL%))) Then
                                                        If .intDigit% = 0 Then
                                                            strValue$ = CStr(lngValue&)
                                                        Else
                                                            strValue$ = Trim$(CStr(lngValue& \ (10 ^ .intDigit%))) & "." _
                                                                & Right$(String$(.intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ .intDigit%))), .intDigit%)
                                                        End If
                                                        fgrdGrid(0).TextMatrix$(intRowCounter%, GRID_SETVALCOL%) = strValue$
                                                        Exit Do
                                                    End If
                                                    intRowCounter% = intRowCounter% + 1             ' RowƒJƒEƒ“ƒ^ + 1
                                                Loop
                                            End If
                                        End If
                                    End With
                                    If blnRet = True Then Exit For
                                Next intIp2%
                            End If
                        End If
                    End If
                Loop
            Else
                ParameterDataCSVRead = False
            End If
        Else
            ParameterDataCSVRead = False
        End If
        Close #intFreeFile
    Else
        ParameterDataCSVRead = False
    End If
    Exit Function

ParameterDataCSVRead_Err:
    If blnFileOpen = True Then
        Close #intFreeFile
    End If
    ParameterDataCSVRead = False
End Function
'----------------------------------------------------------------------------

' ƒ‚[ƒhƒpƒ‰ƒ[ƒ^‘
Private Function ParameterDataCSVWrite(ByVal strFileName As String)

    Dim intIp1              As Integer
    Dim intIp2              As Integer
    Dim intFreeFile         As Integer              ' ƒtƒ@ƒCƒ‹”Ô†Ši”[—p
    Dim blnFileOpen         As Boolean
    Dim lngValue            As Long
    Dim strValue            As String

    blnFileOpen = False
    On Error GoTo ParameterDataCSVWrite_Err

    ParameterDataCSVWrite = True
    ' ƒeƒLƒXƒgƒtƒ@ƒCƒ‹ƒI[ƒvƒ“
    intFreeFile% = FreeFile()
    Open strFileName$ For Output As #intFreeFile
    blnFileOpen = True

    ' ƒ^ƒCƒgƒ‹o—Í
    If LOF(intFreeFile%) = 0 Then
        Print #intFreeFile, "ParameterData"
            Print #intFreeFile, "GROUP,NO,NAME,CONTENTS,UNIT,SET"
    End If

    For intIp1% = 1 To g_typParamListIndex.typParameterIndex.intFileMaxCount%
        ' Data•Û‘¶
        For intIp2% = LBound(g_typParamListText.typParameterText, 2) To UBound(g_typParamListText.typParameterText, 2)
            With g_typParamListText.typParameterText(intIp1%, intIp2%)
                ' –¢g—pƒ‰ƒCƒ“/'@'”»’è
                If Len(Trim$(.strNo$)) > 0 And .strAt$ <> "@" Then
                    lngValue& = fncGetMelsecData_WDW&(.intSetLAddr%, .intSetUAddr%, .lngMin&)
                    If .intDigit% = 0 Then
                        strValue$ = CStr(lngValue&)
                    Else
                        strValue$ = Trim$(CStr(lngValue& \ (10 ^ .intDigit%))) & "." _
                            & Right$(String$(.intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ .intDigit%))), .intDigit%)
                    End If
                        Print #intFreeFile, Format$(intIp1%, "00") & "," _
                                    & .strNo$ & "," _
                                    & .strNameTextE$ & "," _
                                    & .strOtherTextE$ & "," _
                                    & .strUnit$ & "," _
                                    & strValue$
                End If
            End With
        Next intIp2%
    Next intIp1%
    Close #intFreeFile
    Exit Function

ParameterDataCSVWrite_Err:
    If blnFileOpen = True Then
        Close #intFreeFile
    End If
    ParameterDataCSVWrite = False
End Function
'----------------------------------------------------------------------------

' Œ»İ•\¦‚µ‚Ä‚¢‚éRow‚ÌStartƒ|ƒCƒ“ƒg‚ÆEndƒ|ƒCƒ“ƒg‚ğ‹‚ß‚é
Private Function fncGetShowArea(lngShowStartRow As Long, lngShowEndRow As Long, lngCurrentCount As Long) As Integer
    '
    ' •Ï”éŒ¾
    Dim lngCounter          As Long
    Dim lngMax              As Long
    Dim blnVisibleFlag      As Boolean
    '
    ' Œ»İ•\¦‚³‚ê‚Ä‚¢‚éƒGƒŠƒA‚ğ‹‚ß‚é Counter‚ª1ƒXƒ^[ƒg‚È‚Ì‚ÍRow=0‚ªƒ^ƒCƒgƒ‹Row‚Å‚ ‚éˆ× Rows-1‚È‚Ì‚Íƒ^ƒCƒgƒ‹Row‚ğRow‘”‚©‚çœŠO‚·‚éˆ×
    blnVisibleFlag = False
    lngMax& = fgrdGrid(0).Rows& - 1
    For lngCounter& = 1 To lngMax&
        '
        If fgrdGrid(0).RowIsVisible(lngCounter&) And Not blnVisibleFlag Then
            '
            lngShowStartRow& = lngCounter&
            blnVisibleFlag = True
            '
        End If
        '
        If Not fgrdGrid(0).RowIsVisible(lngCounter&) And blnVisibleFlag Then
            '
            lngShowEndRow& = lngCounter&
            blnVisibleFlag = False
            ' Œ»İ•\¦s”ŒvZ
            lngCurrentCount& = lngShowEndRow& - lngShowStartRow&
            '
            fncGetShowArea% = 0
            Exit Function
            '
        End If
        '
    Next lngCounter&
    '
    ' 1‰æ–ÊˆÈ“à‚Ìƒf[ƒ^”»’è(1‰æ–Ê‚Éû‚Ü‚Á‚Ä‚¢‚é‚Í‘S€–Ú‚ª•\¦‚³‚ê‚Ä‚¢‚éˆ×AƒJƒEƒ“ƒ^ÅI’l‚ª•\¦”‚Æ‚È‚é)
    If blnVisibleFlag Then
        lngShowEndRow& = lngCounter&
        ' Œ»İ•\¦s”ŒvZ
        lngCurrentCount& = lngCounter& - lngShowStartRow&
    End If
    '
    fncGetShowArea% = 0
    '
End Function
' ------------------------------------------------------------------------

' ƒZƒ‹‚É“ü—Í‚³‚ê‚½’l‚ª³‚µ‚¢‚©”»’è
' ³í:“ü—Í‚³‚ê‚½•¶š—ñ(HEX“ü—ÍA¬•¶š'abcdef'‚Í‘å•¶š'ABCDEF"‚É•ÏŠ·)
' ˆÙí:"----"
Private Function fncCheckInputData( _
    strInputData As String, _
    strDigit As String, _
    strHex As String, _
    Optional ByVal strMin As String = "", _
    Optional ByVal strMax As String = "" _
    ) As String
    '
    ' ’è”éŒ¾
    Const CHECK_STR10 = "0123456789."
    Const CHECK_STR16 = "0123456789ABCDEFabcdef"
    '
    On Error GoTo Err:
    '
    ' •Ï”éŒ¾
    Dim ERROR_STRINGS       As String
    Dim intCounter          As Integer
    Dim intAscii            As Integer
    Dim intDigit            As Integer
    Dim intHex              As Integer
    Dim intPeriodLoc        As Integer
    Dim lngInteger          As Long
    Dim curDecimal          As Currency
    Dim curCheckNo          As Currency
    Dim curMax              As Currency
    Dim curMin              As Currency
    Dim strCheckStr         As String
    Dim strInteger          As String
    Dim strDecimal          As String
    Dim blnMi               As Boolean
    '
    ERROR_STRINGS$ = String$(GRID_VALINPUTLEN%, "-")
    ' ¬”“_ˆÈ‰ºŒ…”æ“¾
    intDigit% = CInt("0" & Trim$(strDigit$))
    '
    ' ¬”“_ˆÈ‰ºİ’è‚ª4Œ…ˆÈã‚Ìê‡‚Í¬”“_ˆÈ‰º0‚É•â³
    If intDigit% > 4 Then
        intDigit% = 0
    End If
    '
    ' BCD/HEXİ’èæ“¾
    intHex% = CInt("0" & Trim$(strHex$))
    '
    If intDigit% <> 0 And intHex% = 1 Then
        fncCheckInputData$ = ERROR_STRINGS$                   ' ¬”“_ˆÈ‰ºİ’è‚ ‚è/HEX•\¦ƒGƒ‰[
        Exit Function
    End If
    '
    If intDigit% = 0 And Len(Trim$(strInputData$)) > (GRID_VALINPUTLEN% - 1) Then
        fncCheckInputData$ = ERROR_STRINGS$                   ' ¬”“_ˆÈ‰ºİ’è‚È‚µ/“ü—ÍŒ…”‚SŒ…ˆÈãƒGƒ‰[
        Exit Function
    End If
    '
    ' HEX”»’è
    If intHex% <> 0 Then
        strInputData$ = Right$(String$(GRID_VALINPUTLEN% - 1, "0") & strInputData$, GRID_VALINPUTLEN%)
    End If
    '
    ' “ü—Í•¶šƒ`ƒFƒbƒN
    For intCounter% = 1 To Len(strInputData$)
        '
        strCheckStr$ = Mid$(strInputData$, intCounter%, 1)
        '
        ' BCD/16”»’è
        If intHex% = 0 Then
            '
            ' BCD
            If InStr(CHECK_STR10, strCheckStr$) = 0 Then
                If (intCounter% = 1) And (strCheckStr$ = "-") Then
                Else
                    '
                    fncCheckInputData$ = ERROR_STRINGS       ' “ü—Í•¶šƒGƒ‰[
                    Exit Function
                    '
                End If
            End If
            '
        Else
            ' 16
            If InStr(CHECK_STR16, strCheckStr$) = 0 Then
                '
                fncCheckInputData$ = ERROR_STRINGS           ' “ü—Í•¶šƒGƒ‰[
                Exit Function
                '
            End If
            '
        End If
        '
        ' ¬•¶š”»’è
        intAscii% = Asc(strCheckStr$)
        If intAscii% >= 97 And intAscii% <= 102 Then
            ' ¬•¶š¨‘å•¶š•ÏŠ·
            intAscii% = intAscii% - 32
            strCheckStr$ = Chr$(intAscii%)
            '
        End If
        '
        fncCheckInputData$ = fncCheckInputData$ & strCheckStr$
        '
    Next intCounter%
    '
    ' ¬”“_”»’è
    If intDigit% <> 0 Then
        '
        curCheckNo@ = CCur(fncCheckInputData$)                  ' ”’l‰»
        '
        blnMi = False
        If 0 > curCheckNo@ Then
            curCheckNo@ = curCheckNo@ * -1
            blnMi = True
        End If
        lngInteger& = Fix(curCheckNo@)                          ' ®”•”’Šo
        curDecimal@ = curCheckNo@ - lngInteger&                 ' ¬”•”’Šo
        '
        ' ®”•”—LŒø/–³Œø”»’è
        If lngInteger& = 0 Then
            strInteger$ = "0"                                   ' ®”•”İ’è(–³Œø)
        Else
            strInteger$ = Trim$(CStr(lngInteger&))              ' ®”•”İ’è(—LŒø)
        End If
        '
        strDecimal$ = Trim$(Mid$(CStr(curDecimal@), 3))         ' ¬”•”İ’è
        '
        ' ¬”•”Œ…””»’è
        If Len(strDecimal$) > intDigit% Then
            fncCheckInputData$ = ERROR_STRINGS                  ' ¬”•”Œ…ƒI[ƒo[ƒtƒ[
            Exit Function
        Else
            ' ®”•”Œ…”»’è
            If Len(strInteger$) > GRID_VALINPUTLEN% - intDigit% - 1 Then
                fncCheckInputData$ = ERROR_STRINGS              ' ®”•”Œ…ƒI[ƒo[ƒtƒ[
                Exit Function
            End If
            '
            ' ¬”•”'0'ƒtƒBƒ‹
            strDecimal$ = Left$(strDecimal$ & String$(intDigit%, "0"), intDigit%)
            '
        End If
        '
        fncCheckInputData$ = strInteger$ & "." & strDecimal$    ' İ’è’lİ’è
        If blnMi Then
            fncCheckInputData$ = "-" & fncCheckInputData$
        End If
        '
    Else
        '
        ' ®”€–Ú‚É¬”‚ª“ü—Í‚³‚ê‚Ä‚¢‚éê‡‚Ì”»’è
        If InStr(fncCheckInputData$, ".") <> 0 Then
            '
            fncCheckInputData$ = ERROR_STRINGS                  ' ¬”•”Œ…”ƒGƒ‰[
            Exit Function
            '
        End If
        ' HEX”»’è
        If intHex% <> 0 Then
            lngInteger& = CLng("&H0" & fncCheckInputData$)      ' •ÏŠ·o—ˆ‚È‚¯‚ê‚ÎError
        Else
            lngInteger& = CLng(fncCheckInputData$)              ' •ÏŠ·o—ˆ‚È‚¯‚ê‚ÎError
            fncCheckInputData$ = Trim$(CStr(lngInteger&))       ' ®”•”İ’è
        End If
        '
    End If
    '
    ' Max/Min”»’è
    If (strMin$ <> "") Or (strMax$ <> "") Then
        curCheckNo@ = CCur(fncCheckInputData$)                  ' ”’l‰»
        curMin@ = CCur(strMin$)                                 ' ”’l‰»
        curMin@ = curMin@ / (10& ^ intDigit%)
        curMax@ = CCur(strMax$)                                 ' ”’l‰»
        curMax@ = curMax@ / (10& ^ intDigit%)
        If (curMin@ <= curCheckNo@) And (curCheckNo@ <= curMax@) Then
        Else
            fncCheckInputData$ = ERROR_STRINGS                  ' Max/MinƒGƒ‰[
            Exit Function
        End If
    End If
    '
    Exit Function
    '
Err:
    fncCheckInputData$ = ERROR_STRINGS
    Resume ErrExit
    '
ErrExit:
    Exit Function
    '
End Function
' ------------------------------------------------------------------------

'
' EditModeØŠ·ˆ—
Private Function fncChangeEditMode() As Boolean
    '
    If blnSetvalEditPermit Then
        '
        fgrdGrid(0).Editable = True             ' Edit mode
        '
    Else
        '
        fgrdGrid(0).Editable = False            ' Non edit mode
        '
    End If
    '
    fncChangeEditMode = fgrdGrid(0).Editable
    '
End Function
' ------------------------------------------------------------------------

' EnableChange(ˆ—“à—e‚É‚æ‚èƒRƒ“ƒgƒ[ƒ‹•\¦ó‘Ô‚ğ•ÏX‚·‚é)
Public Sub subEnableChange(intMode As Integer)
    
    Dim blnResult               As Boolean
    '
    Select Case intMode
    Case 0
        '
        ' ’Êíó‘Ô
        fraMessage.Visible = False                  ' ƒƒbƒZ[ƒWƒtƒŒ[ƒ€”ñ•\¦
        fraCondition.Visible = True                 ' ğŒ‘I‘ğƒtƒŒ[ƒ€•\¦
        mnuEdit.Enabled = True                      ' ƒGƒfƒBƒbƒgƒƒjƒ…[‘I‘ğ‰Â
        mnuOutput.Enabled = True                    ' o—Íƒƒjƒ…[‘I‘ğ‰Â
        mnuInput.Enabled = True
        mnuCancel.Enabled = False                   ' Function”FØƒLƒƒƒ“ƒZƒ‹g—p•s‰Â
        If Not SYS_TOUCH_PANEL_ENABLED Then
            cmdCommand(0).Enabled = True            ' I—¹ƒRƒ}ƒ“ƒhƒ{ƒ^ƒ“g—p‰Â
        End If

        ' Œ»İAccount‚ÉŒ ŒÀ‚ª—L‚é‚©‚ğ”FØ‚·‚é
        blnResult = CheckExecuteEnabled(DEFP_MY_PWFUNCNO%)

        If blnResult Then
            Call subButtonEnable(tlbMenu, e_ExitSub&, e_Edit&, e_Send&, e_Csv&, e_Load)
        Else
            Call subButtonEnable(tlbMenu, e_ExitSub&, e_Csv&)
        End If
        
        cmdCommand(1).Enabled = False               ' Cancelƒ{ƒ^ƒ“g—p•s‰Â
        cmdCommand(4).Visible = False               ' ƒGƒ‰[Šm”Fƒ{ƒ^ƒ“g—p•s‰Â
        pnlMessage.ForeColor = &H0                  ' ƒƒbƒZ[ƒWƒpƒlƒ‹ƒJƒ‰[‰Šú‰»
        pnlCancelMes.Visible = False                ' CancelƒƒbƒZ[ƒW”ñ•\¦
        picFileDialog.Visible = False               ' ƒtƒ@ƒCƒ‹ƒ_ƒCƒAƒƒOÁ‹
        fgrdGrid(0).Enabled = True                  ' Gridg—p‰Â
        If fgrdGrid(0).Visible And fgrdGrid(0).Enabled Then fgrdGrid(0).SetFocus
    
    Case 1
        '
        ' İ’è’l‘,Printero—Íó‘Ô
        fraMessage.Visible = True                   ' ƒƒbƒZ[ƒWƒtƒŒ[ƒ€•\¦
        fraCondition.Visible = False                ' ğŒ‘I‘ğƒtƒŒ[ƒ€”ñ•\¦
        fgrdGrid(0).Enabled = False                 ' Gridg—p‰Â
        mnuEdit.Enabled = False                     ' ƒGƒfƒBƒbƒgƒƒjƒ…[‘I‘ğ‰Â
        mnuOutput.Enabled = False                   ' o—Íƒƒjƒ…[‘I‘ğ‰Â
        mnuInput.Enabled = False
        txtEnter.Visible = True                     ' EnterƒeƒLƒXƒgƒ{ƒbƒNƒXg—p‰Â
        If Not SYS_TOUCH_PANEL_ENABLED Then
            cmdCommand(0).Enabled = False           ' I—¹ƒRƒ}ƒ“ƒhƒ{ƒ^ƒ“g—p‰Â
        End If
        cmdCommand(5).Visible = True                ' OKƒ{ƒ^ƒ“(Yes‘ã‘Ö)g—p‰Â
        cmdCommand(6).Visible = True                ' Cancelƒ{ƒ^ƒ“(No‘ã‘Ö)g—p‰Â

        Call subButtonEnable(tlbMenu, e_ExitSub&)
        '
        ' MessageFrame•\¦
        fraMessage.Top = fraCondition.Top
        If SYS_TOUCH_PANEL_ENABLED Then
            fraMessage.Left = intTextWidth
        Else
            fraMessage.Left = cmdCommand(0).Left + cmdCommand(0).Width + intTextWidth
        End If
        txtEnter.Text = ""
        pnlMessage.Width = Len(StrConv(pnlMessage.Caption$, vbFromUnicode)) * intLabelTextWidth%
        pnlMessage.Visible = True

        txtEnter.Left = pnlMessage.Left + pnlMessage.Width + intLabelTextWidth%
        fraMessage.Width = pnlMessage.Width + cmdCommand(5).Width * 2 + intTextWidth * 4
        cmdCommand(4).Left = pnlMessage.Width + intTextWidth
        cmdCommand(5).Left = cmdCommand(4).Left
        cmdCommand(6).Left = pnlMessage.Width + cmdCommand(5).Width + intTextWidth * 3
        fraMessage.Visible = True
        If txtEnter.Visible And txtEnter.Enabled Then txtEnter.SetFocus
        '
    Case 2
        '
        ' CancelƒƒbƒZ[ƒW•\¦
        cmdCommand(1).Enabled = False
        pnlMessage.Visible = False
        pnlCancelMes.Width = LenB(StrConv(pnlCancelMes.Caption$, vbFromUnicode)) * intTextWidth
        pnlCancelMes.Top = pnlMessage.Top
        pnlCancelMes.Left = pnlMessage.Left
        pnlCancelMes.Visible = True                 ' Cancel
        fraMessage.Width = pnlCancelMes.Width + (intTextWidth * 4)
        txtEnter.Text = ""
        txtEnter.Left = pnlCancelMes.Left + pnlCancelMes.Width
        txtEnter.Visible = True                     ' EnterƒeƒLƒXƒgƒ{ƒbƒNƒXg—p‰Â
        If txtEnter.Visible And txtEnter.Enabled Then txtEnter.SetFocus
        '
    Case 3
        '
        ' CancelƒƒbƒZ[ƒWÁ‹
        cmdCommand(1).Enabled = True
        pnlMessage.Visible = True
        pnlCancelMes.Visible = False
        txtEnter.Visible = False
        '
    Case 4
        '
        ' ƒƒjƒ…[‘I‘ğ•s‰Â(Disk“ü—Í/o—Í)
        fraCondition.Visible = False
        mnuEdit.Enabled = False
        mnuOutput.Enabled = False
        mnuInput.Enabled = False
        If Not SYS_TOUCH_PANEL_ENABLED Then
            cmdCommand(0).Enabled = False
        End If
        Call subButtonEnable(tlbMenu, e_ExitSub&)

        fgrdGrid(0).Enabled = False
        '
    Case 5
        '
        ' ƒGƒ‰[Šm”FƒƒbƒZ[ƒW•\¦
        If Not SYS_TOUCH_PANEL_ENABLED Then
            cmdCommand(0).Enabled = False               ' I—¹ƒRƒ}ƒ“ƒhƒ{ƒ^ƒ“g—p •s‰Â
        End If
        cmdCommand(1).Enabled = False
        cmdCommand(5).Visible = False               ' OKƒ{ƒ^ƒ“(Yes‘ã‘Ö)g—p‰Â
        cmdCommand(6).Visible = False               ' Cancelƒ{ƒ^ƒ“(No‘ã‘Ö)g—p‰Â
        fraCondition.Visible = False                ' ğŒ‘I‘ğƒtƒŒ[ƒ€”ñ•\¦
        fgrdGrid(0).Enabled = False                 ' Gridg—p•s‰Â
        mnuEdit.Enabled = False                     ' ƒGƒfƒBƒbƒgƒƒjƒ…[‘I‘ğ‰Â
        mnuOutput.Enabled = False                   ' o—Íƒƒjƒ…[‘I‘ğ‰Â
        mnuInput.Enabled = False
        Call subButtonSpotDisable(tlbMenu, e_ExitSub, e_Csv, e_Load)
        pnlCancelMes.Visible = False
        txtEnter.Visible = False                    ' EnterƒeƒLƒXƒgƒ{ƒbƒNƒXg—p‰Â
        fraMessage.Top = fraCondition.Top
        fraMessage.Left = fraCondition.Left
        pnlMessage.Width = LenB(StrConv(pnlMessage.Caption$, vbFromUnicode)) * intLabelTextWidth
        cmdCommand(4).Left = pnlMessage.Left + pnlMessage.Width + intTextWidth
        fraMessage.Width = pnlMessage.Width + cmdCommand(4).Width + intTextWidth * 3
        pnlMessage.Visible = True                   ' ƒGƒ‰[ƒƒbƒZ[ƒW
        fraMessage.Visible = True
        cmdCommand(4).Visible = True                ' ƒGƒ‰[Šm”FƒRƒ}ƒ“ƒhƒ{ƒ^ƒ“g—p‰Â
        If cmdCommand(4).Enabled Then
            cmdCommand(4).SetFocus
        End If
        '
    Case 6
        '
        ' ƒGƒ‰[Šm”FƒƒbƒZ[ƒWÁ‹
        cmdCommand(4).Visible = False
        fraMessage.Visible = False
        '
    Case 7
        ' Menu
        mnuEdit.Enabled = True
        mnuOutput.Enabled = True
        mnuInput.Enabled = True
        mnuCancel.Enabled = False

        ' Command
        If Not SYS_TOUCH_PANEL_ENABLED Then
            cmdCommand(0).Enabled = True
        End If
        Call subButtonSpotEnable(tlbMenu, e_ExitSub, e_Csv, e_Load)

        ' Frame
        fraCondition.Enabled = True

        ' Grid
        fgrdGrid(0).Enabled = True

    Case 8
        ' Menu
        mnuEdit.Enabled = False
        mnuOutput.Enabled = False
        mnuInput.Enabled = False
        mnuCancel.Enabled = True

        ' Command
        If Not SYS_TOUCH_PANEL_ENABLED Then
            cmdCommand(0).Enabled = False
        End If
        Call subButtonSpotDisable(tlbMenu, e_ExitSub, e_Csv, e_Load)

        ' Frame
        fraCondition.Enabled = False

        ' Grid
        fgrdGrid(0).Enabled = False

    Case 9
        '
        ' •ÒWó‘Ô
        fraCondition.Visible = False
        mnuEdit.Enabled = False
        mnuOutput.Enabled = False
        mnuInput.Enabled = False
        If Not SYS_TOUCH_PANEL_ENABLED Then
            cmdCommand(0).Enabled = False
        End If
        
        Call subButtonEnable(tlbMenu, e_Cancel&)

    End Select
    '
    ' ƒtƒH[ƒ€‚ªƒ[ƒh‚³‚ê‚Ä‚¢‚é‚©’²‚×‚é
    If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
End Sub
' ------------------------------------------------------------------------

' File Dialog Box•\¦
Private Function fncShowDialog(strCaption As String, strBtn1Caption As String, strBtn2Caption As String, strFilePat As String, strSetFileName As String) As Integer
    ' •Ï”éŒ¾
    Dim strAllFiles         As String
    '
    On Error Resume Next
    '
    strAllFiles = "All files (*.*)"
    '
    ' Combo Box‚ÌƒNƒŠƒA
    cboFileType.Clear
    '
    ' Japanese/English”»’è
        '
        pnlFileList.Caption$ = "File Name"
        pnlDirList.Caption$ = "Directory"
        pnlDriveList.Caption$ = "Drive"
        pnlTypeCombo.Caption$ = "File type"
        strAllFiles = "All files (*.*)"
    cboFileType.AddItem strFilePat
    cboFileType.AddItem strAllFiles
    cboFileType.Text = cboFileType.List(0)
    filFileList.Pattern$ = fncGetFilePattern(cboFileType.List(0))
    
    ' ƒRƒ}ƒ“ƒhƒ{ƒ^ƒ“ƒLƒƒƒvƒVƒ‡ƒ“İ’è
    Me.cmdCommand(2).Caption$ = strBtn1Caption
    Me.cmdCommand(3).Caption$ = strBtn2Caption
    '
    ' Leftİ’è
    picFileDialog.Left = (Me.Width - picFileDialog.Width) \ 2
    '
    ' “à—eXV
    dirDirectoryList.Refresh
    filFileList.Refresh
    '
    ' ƒ_ƒCƒAƒƒOƒsƒNƒ`ƒƒ‚Ì•\¦
    picFileDialog.Visible = True
    '
End Function
' ------------------------------------------------------------------------

' ƒtƒ@ƒCƒ‹ƒ^ƒCƒvƒeƒLƒXƒg‚©‚çƒpƒ^[ƒ“‚ğ’Šo
Private Function fncGetFilePattern(strFilePattern As String) As String
    '
    ' •Ï”éŒ¾
    Dim intCounter      As Integer
    Dim intStartPos     As Integer
    Dim intStringLen    As Integer
    Dim strString1      As String
    '
    On Error GoTo Err:
    '
    fncGetFilePattern = ""
    '
    intStringLen% = Len(strFilePattern$)
    '
    intStartPos% = InStr(strFilePattern$, "(")
    intStartPos% = intStartPos% + 1
    '
    For intCounter% = intStartPos% To intStringLen%
        '
        strString1$ = Mid$(strFilePattern$, intCounter%, 1)
        '
        If strString1$ = ")" Then
            Exit For
        End If
        '
        fncGetFilePattern$ = fncGetFilePattern$ & strString1$
        '
    Next intCounter%
    '
    Exit Function
    '
Err:
    '
    fncGetFilePattern$ = "*.*"           ' ƒGƒ‰[‚Í‘S‚Ä‚Ìƒtƒ@ƒCƒ‹
    Resume ErrExit
    '
ErrExit:
End Function
' ------------------------------------------------------------------------

' ƒtƒH[ƒ€ƒ^ƒCƒgƒ‹İ’è
'     0:English 1:Japanese
Private Sub subSetFormTitle(intFlag As Integer)

    Select Case intFlag
    Case 0
        '
        ' English
        strAllNameItem = CBO_ALL_NAME_E                 ' ƒGƒŠƒA‘I‘ğƒRƒ“ƒ{İ’è
        strAllFunctionName = CBO_ALL_FUNCTION_E         ' ƒtƒ@ƒ“ƒNƒVƒ‡ƒ“İ’èƒRƒ“ƒ{İ’è
        '
        Me.Caption$ = FUNCTION_NAME_E
        fraCondition.Caption$ = "Condition"
        pnlAreaTitle.Caption$ = "AREA"
        pnlNameTitle.Caption$ = "NAME"
        pnlIndexTitle.Caption$ = "FUNCTION"
        pnlCount.Caption$ = "COUNT"
        '
        mnuEdit.Caption$ = "MENU(&M)"
        mnuEditMenu(0).Caption$ = "SV-Edit"
        mnuEditMenu(2).Caption$ = "Write"
        mnuEditMenu(3).Caption$ = "UnHidden"
        mnuEditMenu(5).Caption$ = "EXIT"
        mnuOutput.Caption$ = "OUTPUT(&O)"
        mnuOutputMenu(0).Caption$ = "Disk"
        mnuOutputMenu(1).Caption$ = "Printer"
        mnuOutputMenu(2).Caption$ = "All area"
        mnuOutputMenu(3).Caption$ = "Page print"
        mnuOutputMenu(4).Caption$ = "Color print"
        mnuInput.Caption$ = "INPUT(&I)"
        mnuInputMenu(0).Caption$ = "Disk"
        mnuCancel.Caption$ = "CANCEL(&C)"
        mnuCancelMenu(0).Caption$ = "Authorization Cancel"
        '
        cmdCommand(0).Caption$ = "EXIT"
        cmdCommand(1).Caption$ = "CANCEL"

        pnlError.Caption$ = "PLC com error"
        '
    Case 1
        '
        ' Japanese
        strAllNameItem = CBO_ALL_NAME_J
        strAllFunctionName = CBO_ALL_FUNCTION_J
        '
        Me.Caption$ = FUNCTION_NAME_J
        fraCondition.Caption$ = "•\¦ğŒ"
        pnlAreaTitle.Caption$ = "ƒGƒŠƒA"
        pnlNameTitle.Caption$ = "ƒl[ƒ€"
        pnlIndexTitle.Caption$ = "‹@”\"
        pnlCount.Caption$ = "Œ”"
        '
        mnuEdit.Caption$ = "ƒƒjƒ…[(&M)"
        mnuEditMenu(0).Caption$ = "İ’è’lƒGƒfƒBƒbƒg"
        mnuEditMenu(2).Caption$ = "İ’è’l‘"
        mnuEditMenu(3).Caption$ = "‰B‚µ‰ğœ"
        mnuEditMenu(5).Caption$ = "I—¹"
        mnuOutput.Caption$ = "o—Í(&O)"
        mnuOutputMenu(0).Caption$ = "ƒfƒBƒXƒN"
        mnuOutputMenu(1).Caption$ = "ƒvƒŠƒ“ƒ^"
        mnuOutputMenu(2).Caption$ = "‘SƒGƒŠƒA"
        mnuOutputMenu(3).Caption$ = "ƒy[ƒWˆóü"
        mnuOutputMenu(4).Caption$ = "ƒJƒ‰[ˆóü"
        mnuInput.Caption$ = "“ü—Í(&I)"
        mnuInputMenu(0).Caption$ = "ƒfƒBƒXƒN"
        mnuCancel.Caption$ = "ƒLƒƒƒ“ƒZƒ‹(&C)"
        mnuCancelMenu(0).Caption$ = "”FØƒLƒƒƒ“ƒZƒ‹"
        '
        cmdCommand(0).Caption$ = "I—¹"
        cmdCommand(1).Caption$ = "ƒLƒƒƒ“ƒZƒ‹"

        pnlError.Caption$ = "PLC’ÊMƒGƒ‰["
        '
    End Select
    '
End Sub
' ------------------------------------------------------------------------

' FUNCTIONƒRƒ“ƒ{ƒ{ƒbƒNƒX‚Ì“à—e‚ğƒ\[ƒg‚µ‚ÄŠi”[‚·‚é
Private Function fncFunctionCBOSort(intBilinFlag As Integer, _
                                    intIndexNo As Integer, _
                                    blnSortEnable As Boolean) As Integer

    ' •Ï?éŒ¾
    Dim intCounter      As Integer
    Dim strItem         As String

    ' ALL FUNCTIONƒR?ƒ{ƒ{ƒbƒNƒXæ“ª•\¦??
    lstSortList.Clear
    Me.cboIndexItem(2).Clear

    ' ALL FUNCTION‚ğ”z—ñ'0'‚ÉƒZƒbƒg
    Me.cboIndexItem(2).AddItem CBO_ALL_FUNCTION_E$

    ' ƒ\[ƒg‚µ‚È‚¢ê?‚ÍExit‚·‚é
    If Not blnSortEnable Then
        Exit Function
    End If

    ' ƒ\[ƒgŠ®—¹ƒC?ƒfƒbƒNƒXƒAƒCƒe?‚ğƒZƒbƒg
    For intCounter% = 0 To lstSortList.ListCount - 1

        Me.cboIndexItem(2).AddItem lstSortList.List$(intCounter%)

    Next intCounter%

End Function
' ------------------------------------------------------------------------

' ƒpƒXƒ[ƒh”FØŒ‹‰Ê
Private Sub m_frmPassIn_AuthTerminate(intResult As PasswordAuthResultConst)
    '
    ' •Ï”éŒ¾
    Dim intRet      As Integer          ' –ß‚è’l(Integer)
    Dim blnRet      As Boolean          ' –ß‚è’l(Boolean)
    '
    ' ƒnƒ“ƒhƒ‹‚ÌŠJ•ú
    Call password.ReleasePassInHandle(m_hPassIn%)
    Set m_frmPassIn = Nothing
    '
    Select Case intResult
        Case PASS_AUTH_NG&
            ' ”FØ¸”s
            m_intAuthState(m_NowPass%) = AUTH_NONE&

        Case PASS_AUTH_OK&, PASS_AUTH_SUPERUSER&
            ' ”FØ¬Œ÷
            m_intAuthState(m_NowPass%) = AUTH_FINISHED&
            '
            Select Case m_NowPass%
            '
            Case 1          ' İ’è’l•ÏX‹–‰Â
                '
                ' ”FØŠ®—¹‚Ìˆ—
                blnSetvalEditPermit = True          ' Set’l•ÒW‹–‰Â
                blnSetvalIsSelected = True          ' Set’l•ÒW’†ƒtƒ‰ƒOƒZƒbƒg
                fgrdGrid(0).Col = GRID_SETVALCOL%   ' Set’l‚ÌColumn‚ÉƒJƒŒƒ“ƒgƒZƒ‹‚ğˆÚ“®
                Call fgrdGrid_LeaveCell(0)          ' ƒJ[ƒ\ƒ‹‚ğÁ‹
                Call fgrdGrid_EnterCell(0)          ' ƒJ[ƒ\ƒ‹‚ğ•\¦
                blnRet = fncChangeEditMode
                Call subEnableChange(9)             ' •ÒWó‘Ô
                Me.Show
                Me.Enabled = True
                If fgrdGrid(0).Visible And fgrdGrid(0).Enabled Then fgrdGrid(0).SetFocus
                '
            Case 2          ' İ’è’l‘—M
            '
            ' ”FØŠ®—¹‚Ìˆ—
            intRet% = fncSendingData%()            ' ‰B‚µƒpƒ‰ƒ[ƒ^•\¦
            '
            End Select
            '
        Case PASS_AUTH_ABORT&
            '
    End Select
    '
    Me.Enabled = True
    '
End Sub
' ------------------------------------------------------------------------

' ƒc[ƒ‹ƒo[‚Ìƒ{ƒ^ƒ“Š„‚è“–‚Ä
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

    Select Case Button.Index%

        Case e_ExitSub          ' I—¹(Exit)
            Call mnuEditMenu_Click(5)
        Case e_Edit             ' •ÒW(Edit)
            Call mnuEditMenu_Click(0)
        Case e_Save             ' •Û‘¶(Save)
            Call mnuEditMenu_Click(2)
        Case e_Cancel           ' æÁ(Cancel)
            Call mnuEditMenu_Click(4)
        Case e_Send             ' ‘—M(Send)
            Call mnuEditMenu_Click(3)
        Case e_Csv              ' •Û‘¶(Csv)
            Call mnuOutputMenu_Click(0)
        Case e_Load             ' “Ç(Load)
            Call mnuInputMenu_Click(0)

    End Select

End Sub
' ------------------------------------------------------------------------

' ƒc[ƒ‹ƒo[‚Ìƒ{ƒ^ƒ“Š„‚è“–‚Ä
Private Sub subToolbarInitialize()

    ' •ÒW•Û‘¶(EditSave)
    tlbMenu.Buttons(5).Enabled = False

End Sub
' ------------------------------------------------------------------------

' ƒƒjƒ…[‚Ì•\¦Ø‘Ö
Private Sub subChangeVisibleMenu(ByVal blnVisible As Boolean)

    ' ƒƒjƒ…[ƒo[‚Ì•\¦İ’è
    mnuEdit.Visible = blnVisible
    mnuOutput.Visible = blnVisible
    mnuInput.Visible = blnVisible
    mnuCancel.Visible = blnVisible

    ' ‚»‚Ì‘¼ƒRƒ“ƒgƒ[ƒ‹‚ÌC³
    cmdCommand(0).Visible = blnVisible
    fraCondition.Left! = 90

    ' ƒtƒH[ƒ€‚Ì‚‚³İ’è
    If Not blnVisible Then
        Me.Height! = Me.Height! - 285
    Else
        Me.Height! = Me.Height! + 285
    End If

End Sub
' ------------------------------------------------------------------------

' ƒXƒNƒ[ƒ‹ƒo[ˆÊ’u‚Ì‰Šú‰»
Private Sub subInitScrollBar()

    Call P_ScrollbarModule.subInitVScrollBarPos(fgrdGrid(0), cmdScroll(0), cmdScroll(1), ListScroll, 0, -300)
    Call P_ScrollbarModule.subChangeEnabledVScrollBar(False, cmdScroll(0), cmdScroll(1), ListScroll)

    If (fgrdGrid(0).Height - intTextHeight% * 1.2) \ (intTextHeight% * 2.5 - 30) < fgrdGrid(0).Rows& - 1 Then
        Call P_ScrollbarModule.subChangeEnabledVScrollBar(True, cmdScroll(0), cmdScroll(1), ListScroll)
        Call P_ScrollbarModule.subInitVScrollBarValue(ListScroll, 1, fgrdGrid(0).Rows& - 1, fgrdGrid(0).Row&, 1, m_intGridScrollCount%)
    Else
        Call P_ScrollbarModule.subChangeEnabledVScrollBar(False, cmdScroll(0), cmdScroll(1), ListScroll)
    End If

End Sub
' ------------------------------------------------------------------------

Private Sub txtFileName_Click()
    ' ƒtƒH[ƒ€‚ªƒ[ƒh‚³‚ê‚Ä‚¢‚é‚©’²‚×‚é
    If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
    Call InPutKeyBoard(txtFileName, INPUTFLAG_TXT, 50, , , True, Me)
End Sub
' ------------------------------------------------------------------------

Private Sub txtFileName_DblClick()
    '
End Sub
' ------------------------------------------------------------------------

' ƒXƒNƒ[ƒ‹ƒ{ƒ^ƒ“‚ÌƒNƒŠƒbƒN
Private Sub cmdScroll_Click(Index As Integer)
    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subChangeVScrollBarValue(Index%, ListScroll)
End Sub
' ------------------------------------------------------------------------

' ƒXƒNƒ[ƒ‹ƒo[‚Ì’l•ÏX
Private Sub ListScroll_Change()
    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subVScrollGrid(fgrdGrid(0), ListScroll)
    If fgrdGrid(0).TopRow > ListScroll.Value Then
        fgrdGrid(0).TopRow = ListScroll.Value
    End If
End Sub
' ------------------------------------------------------------------------

' ƒXƒNƒ[ƒ‹ƒo[‚ÌƒXƒNƒ[ƒ‹
Private Sub ListScroll_Scroll()
    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subVScrollGrid(fgrdGrid(0), ListScroll)
End Sub
' ------------------------------------------------------------------------

' ƒOƒŠƒbƒhƒZƒ‹•ÏX‚ÌƒXƒNƒ[ƒ‹ƒo[“¯Šú
Private Sub fgrdGrid_SelChange(Index As Integer)

    m_blnNoScroll = True

    Call P_ScrollbarModule.subGridScrollVScroll(fgrdGrid(0), ListScroll)

    m_blnNoScroll = False

End Sub
' ------------------------------------------------------------------------

' ƒZƒbƒg’l‘‚«‚İƒGƒ‰[Ú×‚ğ•Ô‚·
Private Function fncSetvalWriteErrorText(intErrCode As Integer) As String

    Select Case intErrCode
    Case 0
        fncSetvalWriteErrorText = "OK"
    Case -1
        fncSetvalWriteErrorText = "Illigal file number."
    Case -2
        fncSetvalWriteErrorText = "File not found."
    Case -3
        fncSetvalWriteErrorText = "ItemNo out of range."
    Case -4
        fncSetvalWriteErrorText = "Write protected."
    Case -5
        fncSetvalWriteErrorText = "Write data error."
    Case -6
        fncSetvalWriteErrorText = "Not hexadecimal."
    Case -7
        fncSetvalWriteErrorText = "Unuse ItemNo."
    Case -8
        fncSetvalWriteErrorText = "SV write error."
    Case Else
        fncSetvalWriteErrorText = "Undefined error."
    End Select

End Function
' ------------------------------------------------------------------------
