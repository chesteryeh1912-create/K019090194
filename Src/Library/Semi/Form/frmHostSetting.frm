VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmHostSetting 
   BorderStyle     =   3  '¬˘Ωu©T©wπÔ∏‹§Ë∂Ù
   Caption         =   "HOST PARAMETER SETTING"
   ClientHeight    =   9270
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   14940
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
   Icon            =   "frmHostSetting.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   9270
   ScaleWidth      =   14940
   StartUpPosition =   3  '®t≤Œπw≥]≠»
   Tag             =   "HSMS Parameter Setting for Host Line"
   Begin TabDlg.SSTab tabMain 
      Height          =   7515
      Left            =   75
      TabIndex        =   0
      Top             =   1740
      Width           =   14760
      _ExtentX        =   26035
      _ExtentY        =   13256
      _Version        =   393216
      Tabs            =   4
      Tab             =   2
      TabsPerRow      =   5
      TabHeight       =   882
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Interface"
      TabPicture(0)   =   "frmHostSetting.frx":08CA
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "fraInterface"
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Protocol Parameter"
      TabPicture(1)   =   "frmHostSetting.frx":08E6
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "fraProtocol"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "System Parameter"
      TabPicture(2)   =   "frmHostSetting.frx":0902
      Tab(2).ControlEnabled=   -1  'True
      Tab(2).Control(0)=   "fraSystem"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).ControlCount=   1
      TabCaption(3)   =   "OHT Parameter"
      TabPicture(3)   =   "frmHostSetting.frx":091E
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "fraOht"
      Tab(3).ControlCount=   1
      Begin VB.Frame fraOht 
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2940
         Left            =   -74880
         TabIndex        =   113
         Top             =   600
         Width           =   14520
         Begin VB.TextBox txtOht 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   5
            Left            =   8670
            MaxLength       =   3
            TabIndex        =   132
            Top             =   2415
            Width           =   1655
         End
         Begin VB.TextBox txtOht 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   4
            Left            =   8670
            MaxLength       =   3
            TabIndex        =   118
            Top             =   2055
            Width           =   1655
         End
         Begin VB.TextBox txtOht 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   3
            Left            =   8670
            MaxLength       =   3
            TabIndex        =   117
            Top             =   1695
            Width           =   1655
         End
         Begin VB.TextBox txtOht 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   2
            Left            =   8670
            MaxLength       =   3
            TabIndex        =   116
            Top             =   1335
            Width           =   1655
         End
         Begin VB.TextBox txtOht 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   1
            Left            =   8670
            MaxLength       =   3
            TabIndex        =   115
            Top             =   975
            Width           =   1655
         End
         Begin VB.TextBox txtOht 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   0
            Left            =   8670
            MaxLength       =   3
            TabIndex        =   114
            Top             =   615
            Width           =   1655
         End
         Begin VB.Label lblOhtItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "TP6"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   5
            Left            =   180
            TabIndex        =   134
            Top             =   2415
            Width           =   8490
         End
         Begin VB.Label lblOhtDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   5
            Left            =   10320
            TabIndex        =   133
            Top             =   2415
            Width           =   4005
         End
         Begin VB.Label lblOhtDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   4
            Left            =   10320
            TabIndex        =   131
            Top             =   2055
            Width           =   4005
         End
         Begin VB.Label lblOhtDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   3
            Left            =   10320
            TabIndex        =   130
            Top             =   1695
            Width           =   4005
         End
         Begin VB.Label lblOhtDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   2
            Left            =   10320
            TabIndex        =   129
            Top             =   1335
            Width           =   4005
         End
         Begin VB.Label lblOhtDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   1
            Left            =   10320
            TabIndex        =   128
            Top             =   975
            Width           =   4005
         End
         Begin VB.Label lblOhtDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   0
            Left            =   10320
            TabIndex        =   127
            Top             =   615
            Width           =   4005
         End
         Begin VB.Label lblOhtItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "TP5"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   4
            Left            =   180
            TabIndex        =   126
            Top             =   2055
            Width           =   8490
         End
         Begin VB.Label lblOhtItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "TP4"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   3
            Left            =   180
            TabIndex        =   125
            Top             =   1695
            Width           =   8490
         End
         Begin VB.Label lblOhtItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "TP3"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   2
            Left            =   180
            TabIndex        =   124
            Top             =   1335
            Width           =   8490
         End
         Begin VB.Label lblOhtItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "TP2"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   1
            Left            =   180
            TabIndex        =   123
            Top             =   975
            Width           =   8490
         End
         Begin VB.Label lblOhtItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "TP1"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   0
            Left            =   180
            TabIndex        =   122
            Top             =   615
            Width           =   8490
         End
         Begin VB.Label lblOhtTitle 
            BackColor       =   &H00FF0000&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "Item"
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   0
            Left            =   180
            TabIndex        =   121
            Top             =   300
            Width           =   8490
         End
         Begin VB.Label lblOhtTitle 
            BackColor       =   &H00FF0000&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "Define"
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   1
            Left            =   8670
            TabIndex        =   120
            Top             =   300
            Width           =   1650
         End
         Begin VB.Label lblOhtTitle 
            BackColor       =   &H00FF0000&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "Description"
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   2
            Left            =   10335
            TabIndex        =   119
            Top             =   300
            Width           =   4005
         End
         Begin VB.Shape shpOht 
            BackColor       =   &H00FF8080&
            BackStyle       =   1  '§£≥z©˙
            Height          =   2610
            Left            =   120
            Top             =   240
            Width           =   14265
         End
      End
      Begin VB.Frame fraSystem 
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   6825
         Left            =   120
         TabIndex        =   66
         Top             =   600
         Width           =   14520
         Begin VB.TextBox txtSystem 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   16
            Left            =   5400
            MaxLength       =   3
            TabIndex        =   138
            Top             =   6315
            Width           =   1000
         End
         Begin VB.TextBox txtSystem 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   15
            Left            =   5400
            MaxLength       =   3
            TabIndex        =   135
            Top             =   5955
            Width           =   1000
         End
         Begin VB.TextBox txtSystem 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   14
            Left            =   5400
            MaxLength       =   3
            TabIndex        =   110
            Top             =   5595
            Width           =   1000
         End
         Begin VB.TextBox txtSystem 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   13
            Left            =   5400
            MaxLength       =   3
            TabIndex        =   107
            Top             =   5235
            Width           =   1000
         End
         Begin VB.TextBox txtSystem 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   12
            Left            =   5400
            MaxLength       =   3
            TabIndex        =   104
            Top             =   4875
            Width           =   1000
         End
         Begin VB.TextBox txtSystem 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   11
            Left            =   5400
            MaxLength       =   3
            TabIndex        =   101
            Top             =   4515
            Width           =   1000
         End
         Begin VB.TextBox txtSystem 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   10
            Left            =   5400
            MaxLength       =   3
            TabIndex        =   98
            Top             =   4155
            Width           =   1000
         End
         Begin VB.TextBox txtSystem 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   9
            Left            =   5400
            MaxLength       =   3
            TabIndex        =   95
            Top             =   3795
            Width           =   1000
         End
         Begin VB.TextBox txtSystem 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   8
            Left            =   5400
            MaxLength       =   3
            TabIndex        =   92
            Top             =   3435
            Width           =   1000
         End
         Begin VB.TextBox txtSystem 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   7
            Left            =   5400
            MaxLength       =   3
            TabIndex        =   89
            Top             =   3135
            Width           =   1000
         End
         Begin VB.TextBox txtSystem 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   6
            Left            =   5400
            MaxLength       =   3
            TabIndex        =   86
            Top             =   2775
            Width           =   1000
         End
         Begin VB.TextBox txtSystem 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   5
            Left            =   5400
            MaxLength       =   3
            TabIndex        =   83
            Top             =   2415
            Width           =   1000
         End
         Begin VB.TextBox txtSystem 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   0
            Left            =   5400
            MaxLength       =   5
            TabIndex        =   17
            Top             =   615
            Width           =   1000
         End
         Begin VB.TextBox txtSystem 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   1
            Left            =   5400
            MaxLength       =   1
            TabIndex        =   18
            Top             =   975
            Width           =   1000
         End
         Begin VB.TextBox txtSystem 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   2
            Left            =   5400
            MaxLength       =   1
            TabIndex        =   19
            Top             =   1335
            Width           =   1000
         End
         Begin VB.TextBox txtSystem 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   3
            Left            =   5400
            MaxLength       =   1
            TabIndex        =   20
            Top             =   1695
            Width           =   1000
         End
         Begin VB.TextBox txtSystem 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   4
            Left            =   5400
            MaxLength       =   3
            TabIndex        =   21
            Top             =   2055
            Width           =   1000
         End
         Begin VB.Label lblSystemItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   16
            Left            =   180
            TabIndex        =   140
            Top             =   6315
            Width           =   5220
         End
         Begin VB.Label lblSystemDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   16
            Left            =   6400
            TabIndex        =   139
            Top             =   6315
            Width           =   7945
         End
         Begin VB.Label lblSystemItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   15
            Left            =   180
            TabIndex        =   137
            Top             =   5955
            Width           =   5220
         End
         Begin VB.Label lblSystemDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   15
            Left            =   6400
            TabIndex        =   136
            Top             =   5955
            Width           =   7945
         End
         Begin VB.Label lblSystemDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   14
            Left            =   6400
            TabIndex        =   112
            Top             =   5595
            Width           =   7945
         End
         Begin VB.Label lblSystemItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   14
            Left            =   180
            TabIndex        =   111
            Top             =   5595
            Width           =   5220
         End
         Begin VB.Label lblSystemDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   13
            Left            =   6400
            TabIndex        =   109
            Top             =   5235
            Width           =   7945
         End
         Begin VB.Label lblSystemItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   13
            Left            =   180
            TabIndex        =   108
            Top             =   5235
            Width           =   5220
         End
         Begin VB.Label lblSystemDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   12
            Left            =   6400
            TabIndex        =   106
            Top             =   4875
            Width           =   7945
         End
         Begin VB.Label lblSystemItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   12
            Left            =   180
            TabIndex        =   105
            Top             =   4875
            Width           =   5220
         End
         Begin VB.Label lblSystemDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   11
            Left            =   6400
            TabIndex        =   103
            Top             =   4515
            Width           =   7945
         End
         Begin VB.Label lblSystemItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   11
            Left            =   180
            TabIndex        =   102
            Top             =   4515
            Width           =   5220
         End
         Begin VB.Label lblSystemDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   10
            Left            =   6400
            TabIndex        =   100
            Top             =   4155
            Width           =   7945
         End
         Begin VB.Label lblSystemItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   10
            Left            =   180
            TabIndex        =   99
            Top             =   4155
            Width           =   5220
         End
         Begin VB.Label lblSystemDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   9
            Left            =   6400
            TabIndex        =   97
            Top             =   3795
            Width           =   7945
         End
         Begin VB.Label lblSystemItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   9
            Left            =   180
            TabIndex        =   96
            Top             =   3795
            Width           =   5220
         End
         Begin VB.Label lblSystemDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   8
            Left            =   6400
            TabIndex        =   94
            Top             =   3435
            Width           =   7945
         End
         Begin VB.Label lblSystemItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   8
            Left            =   180
            TabIndex        =   93
            Top             =   3435
            Width           =   5220
         End
         Begin VB.Label lblSystemDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   7
            Left            =   6400
            TabIndex        =   91
            Top             =   3135
            Width           =   7945
         End
         Begin VB.Label lblSystemItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   7
            Left            =   180
            TabIndex        =   90
            Top             =   3135
            Width           =   5220
         End
         Begin VB.Label lblSystemDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   6
            Left            =   6400
            TabIndex        =   88
            Top             =   2775
            Width           =   7945
         End
         Begin VB.Label lblSystemItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   6
            Left            =   180
            TabIndex        =   87
            Top             =   2775
            Width           =   5220
         End
         Begin VB.Label lblSystemDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   5
            Left            =   6400
            TabIndex        =   85
            Top             =   2415
            Width           =   7945
         End
         Begin VB.Label lblSystemItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   5
            Left            =   180
            TabIndex        =   84
            Top             =   2415
            Width           =   5220
         End
         Begin VB.Label lblSystemTitle 
            BackColor       =   &H00FF0000&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "Description"
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   2
            Left            =   6400
            TabIndex        =   79
            Top             =   285
            Width           =   7945
         End
         Begin VB.Label lblSystemTitle 
            BackColor       =   &H00FF0000&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "Define"
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   1
            Left            =   5415
            TabIndex        =   78
            Top             =   300
            Width           =   1000
         End
         Begin VB.Label lblSystemTitle 
            BackColor       =   &H00FF0000&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "Item"
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   0
            Left            =   195
            TabIndex        =   77
            Top             =   285
            Width           =   5220
         End
         Begin VB.Label lblSystemItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   0
            Left            =   180
            TabIndex        =   76
            Top             =   615
            Width           =   5220
         End
         Begin VB.Label lblSystemItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   1
            Left            =   180
            TabIndex        =   75
            Top             =   975
            Width           =   5220
         End
         Begin VB.Label lblSystemItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   2
            Left            =   180
            TabIndex        =   74
            Top             =   1335
            Width           =   5220
         End
         Begin VB.Label lblSystemItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   3
            Left            =   180
            TabIndex        =   73
            Top             =   1695
            Width           =   5220
         End
         Begin VB.Label lblSystemItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   4
            Left            =   180
            TabIndex        =   72
            Top             =   2055
            Width           =   5220
         End
         Begin VB.Label lblSystemDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   0
            Left            =   6400
            TabIndex        =   71
            Top             =   615
            Width           =   7945
         End
         Begin VB.Label lblSystemDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   1
            Left            =   6400
            TabIndex        =   70
            Top             =   975
            Width           =   7945
         End
         Begin VB.Label lblSystemDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   2
            Left            =   6400
            TabIndex        =   69
            Top             =   1335
            Width           =   7945
         End
         Begin VB.Label lblSystemDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   3
            Left            =   6400
            TabIndex        =   68
            Top             =   1695
            Width           =   7945
         End
         Begin VB.Label lblSystemDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   360
            Index           =   4
            Left            =   6400
            TabIndex        =   67
            Top             =   2055
            Width           =   7945
         End
         Begin VB.Shape shpSystem 
            BackColor       =   &H00FF8080&
            BackStyle       =   1  '§£≥z©˙
            Height          =   6510
            Left            =   120
            Top             =   240
            Width           =   14265
         End
      End
      Begin VB.Frame fraInterface 
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3810
         Left            =   -74880
         TabIndex        =   54
         Top             =   600
         Width           =   14520
         Begin VB.TextBox txtInterface 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   7
            Left            =   2775
            MaxLength       =   20
            TabIndex        =   80
            Top             =   3240
            Width           =   4000
         End
         Begin VB.TextBox txtInterface 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   6
            Left            =   2775
            MaxLength       =   1
            TabIndex        =   7
            Top             =   2865
            Width           =   4000
         End
         Begin VB.TextBox txtInterface 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   5
            Left            =   2775
            MaxLength       =   10
            TabIndex        =   6
            Top             =   2490
            Width           =   4000
         End
         Begin VB.TextBox txtInterface 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   0
            Left            =   2775
            MaxLength       =   21
            TabIndex        =   1
            Top             =   615
            Width           =   4000
         End
         Begin VB.TextBox txtInterface 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   1
            Left            =   2775
            MaxLength       =   21
            TabIndex        =   2
            Top             =   990
            Width           =   4000
         End
         Begin VB.TextBox txtInterface 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   2
            Left            =   2775
            MaxLength       =   1
            TabIndex        =   3
            Top             =   1365
            Width           =   4000
         End
         Begin VB.TextBox txtInterface 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   3
            Left            =   2775
            MaxLength       =   20
            TabIndex        =   4
            Top             =   1740
            Width           =   4000
         End
         Begin VB.TextBox txtInterface 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   4
            Left            =   2775
            MaxLength       =   20
            TabIndex        =   5
            Top             =   2115
            Width           =   4000
         End
         Begin VB.Label lblInterfaceDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   7
            Left            =   6785
            TabIndex        =   82
            Top             =   3240
            Width           =   7550
         End
         Begin VB.Label lblInterfaceItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "Message Interleave"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   7
            Left            =   180
            TabIndex        =   81
            Top             =   3240
            Width           =   2595
         End
         Begin VB.Label lblInterfaceDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   6
            Left            =   6785
            TabIndex        =   65
            Top             =   2865
            Width           =   7550
         End
         Begin VB.Label lblInterfaceItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "Transaction Max"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   6
            Left            =   180
            TabIndex        =   64
            Top             =   2865
            Width           =   2595
         End
         Begin VB.Label lblInterfaceDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   5
            Left            =   6785
            TabIndex        =   63
            Top             =   2490
            Width           =   7550
         End
         Begin VB.Label lblInterfaceItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "(SOFTREV)"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   5
            Left            =   180
            TabIndex        =   62
            Top             =   2490
            Width           =   2595
         End
         Begin VB.Label lblInterfaceTitle 
            BackColor       =   &H00FF0000&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "Item"
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   0
            Left            =   180
            TabIndex        =   35
            Top             =   300
            Width           =   2595
         End
         Begin VB.Label lblInterfaceItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "(Port or R-IP)"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   0
            Left            =   180
            TabIndex        =   25
            Top             =   615
            Width           =   2595
         End
         Begin VB.Label lblInterfaceItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "(Bps or L-IP)"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   1
            Left            =   180
            TabIndex        =   26
            Top             =   990
            Width           =   2595
         End
         Begin VB.Label lblInterfaceItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "(M/S or A/P)"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   2
            Left            =   180
            TabIndex        =   27
            Top             =   1365
            Width           =   2595
         End
         Begin VB.Label lblInterfaceItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "(EqpName)"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   3
            Left            =   180
            TabIndex        =   28
            Top             =   1740
            Width           =   2595
         End
         Begin VB.Label lblInterfaceItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "(MDLN)"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   4
            Left            =   180
            TabIndex        =   29
            Top             =   2115
            Width           =   2595
         End
         Begin VB.Label lblInterfaceTitle 
            BackColor       =   &H00FF0000&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "Define"
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   1
            Left            =   2775
            TabIndex        =   36
            Top             =   300
            Width           =   4000
         End
         Begin VB.Label lblInterfaceTitle 
            BackColor       =   &H00FF0000&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "Description"
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   2
            Left            =   6785
            TabIndex        =   37
            Top             =   300
            Width           =   7545
         End
         Begin VB.Label lblInterfaceDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   0
            Left            =   6785
            TabIndex        =   30
            Top             =   615
            Width           =   7550
         End
         Begin VB.Label lblInterfaceDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   1
            Left            =   6785
            TabIndex        =   31
            Top             =   990
            Width           =   7550
         End
         Begin VB.Label lblInterfaceDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   2
            Left            =   6785
            TabIndex        =   32
            Top             =   1365
            Width           =   7550
         End
         Begin VB.Label lblInterfaceDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   3
            Left            =   6785
            TabIndex        =   33
            Top             =   1740
            Width           =   7550
         End
         Begin VB.Label lblInterfaceDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   4
            Left            =   6785
            TabIndex        =   34
            Top             =   2115
            Width           =   7550
         End
         Begin VB.Shape shpInterface 
            BackColor       =   &H00FF8080&
            BackStyle       =   1  '§£≥z©˙
            Height          =   3450
            Left            =   120
            Top             =   240
            Width           =   14265
         End
      End
      Begin VB.Frame fraProtocol 
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4215
         Left            =   -74880
         TabIndex        =   38
         Top             =   600
         Width           =   14520
         Begin VB.TextBox txtProtocol 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   8
            Left            =   2775
            MaxLength       =   8
            TabIndex        =   16
            Top             =   3615
            Width           =   2400
         End
         Begin VB.TextBox txtProtocol 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   7
            Left            =   2775
            MaxLength       =   6
            TabIndex        =   15
            Top             =   3240
            Width           =   2400
         End
         Begin VB.TextBox txtProtocol 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   6
            Left            =   2775
            MaxLength       =   6
            TabIndex        =   14
            Top             =   2865
            Width           =   2400
         End
         Begin VB.TextBox txtProtocol 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   5
            Left            =   2775
            MaxLength       =   8
            TabIndex        =   13
            Top             =   2490
            Width           =   2400
         End
         Begin VB.TextBox txtProtocol 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   4
            Left            =   2775
            MaxLength       =   6
            TabIndex        =   12
            Top             =   2115
            Width           =   2400
         End
         Begin VB.TextBox txtProtocol 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   3
            Left            =   2775
            MaxLength       =   6
            TabIndex        =   11
            Top             =   1740
            Width           =   2400
         End
         Begin VB.TextBox txtProtocol 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   2
            Left            =   2775
            MaxLength       =   6
            TabIndex        =   10
            Top             =   1365
            Width           =   2400
         End
         Begin VB.TextBox txtProtocol 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   1
            Left            =   2775
            MaxLength       =   6
            TabIndex        =   9
            Top             =   990
            Width           =   2400
         End
         Begin VB.TextBox txtProtocol 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   0
            Left            =   2775
            MaxLength       =   4
            TabIndex        =   8
            Top             =   615
            Width           =   2400
         End
         Begin VB.Label lblProtocolDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   0
            Left            =   5175
            TabIndex        =   61
            Top             =   615
            Width           =   9135
         End
         Begin VB.Label lblProtocolDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   8
            Left            =   5175
            TabIndex        =   60
            Top             =   3615
            Width           =   9135
         End
         Begin VB.Label lblProtocolItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "T9"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   8
            Left            =   180
            TabIndex        =   59
            Top             =   3615
            Width           =   2600
         End
         Begin VB.Label lblProtocolDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   7
            Left            =   5175
            TabIndex        =   58
            Top             =   3240
            Width           =   9135
         End
         Begin VB.Label lblProtocolDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   6
            Left            =   5175
            TabIndex        =   57
            Top             =   2865
            Width           =   9135
         End
         Begin VB.Label lblProtocolItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "T8"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   7
            Left            =   180
            TabIndex        =   56
            Top             =   3240
            Width           =   2600
         End
         Begin VB.Label lblProtocolItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "(RTY/T7)"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   6
            Left            =   180
            TabIndex        =   55
            Top             =   2865
            Width           =   2600
         End
         Begin VB.Label lblProtocolDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   5
            Left            =   5175
            TabIndex        =   52
            Top             =   2490
            Width           =   9135
         End
         Begin VB.Label lblProtocolDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   4
            Left            =   5175
            TabIndex        =   51
            Top             =   2115
            Width           =   9135
         End
         Begin VB.Label lblProtocolDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   3
            Left            =   5175
            TabIndex        =   50
            Top             =   1740
            Width           =   9135
         End
         Begin VB.Label lblProtocolDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   2
            Left            =   5175
            TabIndex        =   46
            Top             =   1365
            Width           =   9135
         End
         Begin VB.Label lblProtocolDescription 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   1
            Left            =   5175
            TabIndex        =   44
            Top             =   990
            Width           =   9135
         End
         Begin VB.Label lblProtocolItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "(T9/T6)"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   5
            Left            =   180
            TabIndex        =   49
            Top             =   2490
            Width           =   2600
         End
         Begin VB.Label lblProtocolItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "(T4/T5)"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   4
            Left            =   180
            TabIndex        =   48
            Top             =   2115
            Width           =   2600
         End
         Begin VB.Label lblProtocolItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "T3"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   3
            Left            =   180
            TabIndex        =   47
            Top             =   1740
            Width           =   2600
         End
         Begin VB.Label lblProtocolItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "(T2/TLK)"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   2
            Left            =   180
            TabIndex        =   45
            Top             =   1365
            Width           =   2600
         End
         Begin VB.Label lblProtocolItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "(T1/TCP)"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   1
            Left            =   180
            TabIndex        =   43
            Top             =   990
            Width           =   2600
         End
         Begin VB.Label lblProtocolItem 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "Session ID"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   11.25
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   375
            Index           =   0
            Left            =   180
            TabIndex        =   42
            Top             =   615
            Width           =   2600
         End
         Begin VB.Label lblProtocolTitle 
            BackColor       =   &H00FF0000&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "Description"
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   2
            Left            =   5175
            TabIndex        =   41
            Top             =   300
            Width           =   9135
         End
         Begin VB.Label lblProtocolTitle 
            BackColor       =   &H00FF0000&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "Define"
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   1
            Left            =   2775
            TabIndex        =   40
            Top             =   300
            Width           =   2400
         End
         Begin VB.Label lblProtocolTitle 
            BackColor       =   &H00FF0000&
            BorderStyle     =   1  '≥ÊΩu©T©w
            Caption         =   "Item"
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Index           =   0
            Left            =   180
            TabIndex        =   39
            Top             =   300
            Width           =   2600
         End
         Begin VB.Shape shpProtocl 
            BackColor       =   &H00FF8080&
            BackStyle       =   1  '§£≥z©˙
            Height          =   3825
            Left            =   120
            Top             =   240
            Width           =   14265
         End
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "E&XIT"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   14.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   500
      Left            =   240
      TabIndex        =   22
      Top             =   1080
      Width           =   1575
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "&SAVE"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   14.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   500
      Left            =   1935
      TabIndex        =   23
      Top             =   1080
      Width           =   1575
   End
   Begin VB.Frame fraSelectLine 
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   120
      TabIndex        =   53
      Top             =   900
      Width           =   14655
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  'πÔªÙ™Ì≥Ê§W§Ë
      Height          =   630
      Left            =   0
      TabIndex        =   24
      Top             =   0
      Width           =   14940
      _ExtentX        =   26353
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
End
Attribute VB_Name = "frmHostSetting"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ”ºﬁ≠∞ŸñºèÃÅFHOSTí êMê›íËâÊñ 
' Ãß≤Ÿê≥éÆñºÅFfrmHostSetting.frm
' Ãß≤ŸÇÃê‡ñæÅFHOSTí êMÉpÉâÉÅÅ[É^Ç∆ä÷òAÉpÉâÉÅÅ[É^ÇÃê›íËã@î\ÇíÒãüÇ∑ÇÈâÊñ 
'
'                       FirstRev.   2009/03/27 By T.Tometsuka. ä˘ë∂ÇÃfrmHSMSSetting.frmÇ©ÇÁâ¸ë¢ÇµÇƒLibraryDLLÇ÷ëŒâû
'                       Rev 00      2009/04/07 By T.Tometsuka. ÿÿ∞Ω
'
' ===========================================================================
'
' +--------------------------------------------------------------------+
' |                                                                    |
' | Ç±ÇÃÉ\ÉtÉgÉEÉFÉAÇÃíòçÏå†ÇÕÅAÉZÉtÉ@ÉeÉNÉmÉçÉWÅ[äîéÆâÔé–Ç…Ç†ÇËÇ‹Ç∑ÅB |
' | ÉZÉtÉ@ÉeÉNÉmÉçÉWÅ[äîéÆâÔé–ÇÃèëñ Ç…ÇÊÇÈãñë¯ÇéÛÇØÇÈÇ±Ç∆Ç»Ç≠ÅA       |
' | ï°é ÅEì]ç⁄ÅEì]ópÇ∑ÇÈÇ±Ç∆ÅAï°êªÇ∑ÇÈéñÅAãyÇ—îzïzÇ∑ÇÈéñÇÕã÷é~ÇµÇ‹Ç∑ÅB |
' | Ç±ÇÃÉ\ÉtÉgÉEÉFÉAÇ…ìãç⁄Ç≥ÇÍÇΩã@î\ÅEèÓïÒÇÃégópÇ…ÇÊÇÈëÊéOé“ÇÃ         |
' | ì¡ãñå†ÅEé¿ópêVàƒå†ÅEà”è†å†ÅEíòçÏå†ÇÃêNäQÇ…Ç¬Ç¢ÇƒÅA                 |
' | ïæé–ÇÕÇªÇÃê”îCÇïâÇ¢Ç‹ÇπÇÒÅB                                       |
' | Ç±ÇÃÉ\ÉtÉgÉEÉFÉAÇ…ìãç⁄Ç≥ÇÍÇΩã@î\ÅEì‡óeÇÕÅAì¡Ç…óùóRÇíËÇﬂÇÈéñÇ‚ ÅA  |
' | ó\çêÇ∑ÇÈéñÇ»Ç≠è´óàïœçXÇ∑ÇÈèÍçáÇ™Ç†ÇËÇ‹Ç∑ÅB                         |
' |                                                                    |
' +--------------------------------------------------------------------+
'
Option Explicit
Option Base 0


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ì‡ïîíËêî
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Const DEFP_MY_PWFUNCNO      As Integer = 610            ' ÉtÉ@ÉìÉNÉVÉáÉìî‘çÜ
Private Const MDEF_CONFIG_FILE      As String = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST3_DIR & SYS_LIST3_DIR_SUB_SEMI & "SessionDefine" & DEF_SEMILIB_TDF_FILEEXT
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' äOïî≤Õﬁ›ƒéÊÇËçûÇ›êÈåæ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private WithEvents m_frmPassIn      As frmPasswordInput         ' ÉpÉXÉèÅ[Éhì¸óÕÉtÉHÅ[ÉÄÇ÷ÇÃéQè∆
Attribute m_frmPassIn.VB_VarHelpID = -1
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ì‡ïîïœêî
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mstrFilePath                As String                   ' ÉpÉâÉÅÅ[É^ÉtÉ@ÉCÉãÉpÉX
Private m_hPassIn                   As Integer                  ' ÉpÉXÉèÅ[Éhì¸óÕÉtÉHÅ[ÉÄÉnÉìÉhÉã
Private m_enmAuthState              As AuthStateConst           ' îFèÿèÛë‘Åi0:Ç‹Çæ 1:îFèÿíÜ 2:îFèÿçœÇ› 3:ÉXÅ[ÉoÅ[ÉÜÅ[ÉUÅ[Ç≈îFèÿçœÇ›)
Private m_NowMode                   As Integer                  ' ëIëíÜ ÉÇÅ[Éh
Private pWork                       As modSemiLibraryStd.T_SEMI_SessionConfigType
Private mtypConfig                  As modSemiLibraryStd.T_SEMI_SessionConfigType ' ÉZÉbÉVÉáÉìê›íËç\ë¢ëÃ
Private pEcidList                   As New StringListClass
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubDrawConfig
' ã@  î\ÅFê›íËì‡óeÇâÊñ Ç÷ìWäJÇ∑ÇÈ
' ---------------------------------------------------------------------------
Private Sub zsubDrawConfig()
    
    Call zsubDrawInterfaceTabData   ' InterfaceÉ^Éuï`âÊ
    Call zsubDrawProtocolTabData    ' ProtocolÉ^Éuï`âÊ
    Call zsubDrawSystemParamTabData ' SystemÉ^Éuï`âÊ
    ' Ins. 2015/11/04 by Y.Tanabe ***>
    Call zsubDrawOhtParamTabData    ' OHT É^Éuï`âÊ
    ' <***
    
End Sub

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubSaveConfig
' ã@  î\ÅFê›íËï€ë∂èàóù
' à¯  êîÅFÇ»Çµ
' ñﬂÇËílÅFÇ»Çµ
' ---------------------------------------------------------------------------
Private Sub zsubSaveConfig()

    Dim blnRet  As Boolean
    Dim blnSave As Boolean
    Dim lngLp   As Long
    Dim lngAns  As Long
    Dim strUser As String
    Dim pLine   As New StringListClass
    Dim pList   As New StringListClass
    Dim intData(0 To 5) As Integer
    Dim pOpal   As New OpalClass
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    Call GS_LogEvt("frmHostSetting.zsubSaveConfig:communication parameter preservation implementation")
    
    lngAns = modSemiLibraryStd.SEMILIB_SessionConfigSave(MDEF_CONFIG_FILE, pWork)
    If lngAns <> 0 Then
        Call GS_LogEvt("frmHostSetting.zsubSaveConfig:reasons for saving communication settings data:" & Trim(CStr(lngAns)), True)
        GoTo ExitFunc
    End If

    lngLp = 0
    Do While (lngLp < pEcidList.Count)
        pLine.CommaText = pEcidList.Strings(lngLp)
        If Not (g_clsEcidFolder.UnitByName(pLine.Strings(0)) Is Nothing) Then
        
            ' Rep. 2015/10/15 by Y.Tanabe ***> ECV F20ëŒâû
            'If g_clsEcidFolder.UnitByName(pLine.Strings(0)).lngValue <> CLng(pLine.Strings(1)) Then
            '    g_clsEcidFolder.UnitByName(pLine.Strings(0)).lngValue = CLng(pLine.Strings(1))
            blnSave = False
            If g_clsEcidFolder.UnitByName(pLine.Strings(0)).enmType = E_ItemMode.eim_F20_Ascii And _
               g_clsEcidFolder.UnitByName(pLine.Strings(0)).strFormat$ = "" Then
                ' F20Ç≈Ã´∞œØƒéwíËÇ™Ç»Ç¢èÍçá
                If g_clsEcidFolder.UnitByName(pLine.Strings(0)).strValue$ <> pLine.Strings(1) Then
                    g_clsEcidFolder.UnitByName(pLine.Strings(0)).strValue$ = pLine.Strings(1)
                    blnSave = True
                End If
                                
            Else
                If g_clsEcidFolder.UnitByName(pLine.Strings(0)).lngValue <> CLng(pLine.Strings(1)) Then
                    g_clsEcidFolder.UnitByName(pLine.Strings(0)).lngValue = CLng(pLine.Strings(1))
                    blnSave = True
                End If
            End If
            
            If blnSave Then
            ' <***
                blnRet = g_clsEcidFolder.WriteByName(pLine.Strings(0))
                If blnRet Then
                    ' ëïíuíËêîïœçXïÒçê
                    Call pList.Clear
                    Call pList.Add(pLine.Strings(0))
                    Call g_clsEventCtrl.HostEvent_EqConstChange(pList)
                
                Else
                    Call GS_LogEvt("frmHostSetting.zsubSaveConfig:reasons why system setup data could not be saved:" & Trim(CStr(lngAns)), True)
                    GoTo ExitFunc
                End If
            
            End If
        End If
        lngLp = lngLp + 1
    Loop
    
    ' Ins. 2015/11/17 by Y.Tanabe ***>
    intData(0) = pOpal.CIntDef(txtOht(0).Text, 2)
    intData(1) = pOpal.CIntDef(txtOht(1).Text, 2)
    intData(2) = pOpal.CIntDef(txtOht(2).Text, 60)
    intData(3) = pOpal.CIntDef(txtOht(3).Text, 60)
    intData(4) = pOpal.CIntDef(txtOht(4).Text, 2)
    intData(5) = pOpal.CIntDef(txtOht(5).Text, 2)
    Call subSetTP(intData)
    ' <***
        
    strUser = Trim(GetCurrentLoginUserName)
    If strUser = "" Then
        strUser = "Unknown"
    End If
'
'    lngAns = fncWriteOpLog("Host Setting", _
'                           "HOSTí êMê›íË", _
'                           "Edit Paramater Setting", _
'                           "ê›íËíl ï“èW", _
'                           "0", _
'                           strUser, _
'                           intNowBilingalFlag)
                           
    
    lngAns = fncWriteOpLog("Host Setting", _
                           "HOSTí êMê›íË", _
                           "Edit Paramater Setting", _
                           "Edit Paramater Setting", _
                           "0", _
                           strUser, _
                           intNowBilingalFlag)
                           
                           
                           
                           
                           

    ' fix_op è„ãLÇÃfncWriteOpLogä÷êîÇÕñﬂÇËílÇ™ñ≥åæÇ≈Ç†ÇÈÇΩÇﬂÅAà»â∫ÇÃîªíËÇÕïsóvÇ»ÇÁäOÇµÇƒÇÊÇ¢
    If lngAns <> 0 Then
        Call GS_LogEvt("frmHostSetting.zsubSaveConfig:the reason why the operation log output is impossible:" & Trim(CStr(lngAns)), True)
    End If
    
ExitFunc:
    On Error GoTo 0
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFCMDCancel_Click
' ã@  î\ÅFíÜé~É{É^Éìèàóù
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub CMDCancel_Click()
    Unload Me
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFCMDSave_Click
' ã@  î\ÅFï€ë∂É{É^Éìèàóù
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub CMDSave_Click()

    Dim intLevel        As Integer
    Dim intResult       As Integer
    Dim blnAns          As Boolean


    If m_enmAuthState = AuthStateConst.AUTH_NONE Then

        ' ïœçXãñâ¬îªíË
        Me.Enabled = False
        m_hPassIn = GetNewPassInHandle()
        Set m_frmPassIn = GetPassInFormInstance(m_hPassIn)

        intLevel = GetFunctionPasswordLevel(DEFP_MY_PWFUNCNO)
        If 0 < intLevel Then
            intResult = Password.PasswordCheck(m_hPassIn, intLevel)
            If intResult = 0 Then
                m_enmAuthState = AuthStateConst.AUTH_NOW        ' îFèÿíÜÇ…
                GoTo ExitFunc
            End If
        End If
        
        Call Password.ReleasePassInHandle(m_hPassIn)
        Set m_frmPassIn = Nothing
        m_enmAuthState = AuthStateConst.AUTH_FINISHED   ' îFèÿçœÇ›Ç…
        Me.Enabled = True

    ElseIf m_enmAuthState = AuthStateConst.AUTH_FINISHED Then
        ' ãñâ¬íÜ
        
    Else
        ' ÇªÇÃëº
        GoTo ExitFunc
    End If

    ' ë√ìñê´îªíË(Ç∆åxçêà íuÇ÷à⁄ìÆ)
    blnAns = zfunCheckAction
    If blnAns Then
        Call zsubSaveConfig
    End If

ExitFunc:
End Sub

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzfunCheckAction
' ã@  î\ÅFì¸óÕì‡óeÇîªíËÅAåxçêÇ∑ÇÈ
' à¯  êîÅFÇ»Çµ
' ñﬂÇËílÅFBoolean : îªíËçáî€
' îı  çlÅFïsê≥â”èäÇ÷ÉJÅ[É\ÉãîÚÇŒÇµÇ‹Ç∑
' ---------------------------------------------------------------------------
Private Function zfunCheckAction() As Boolean
    
    Dim lngAns  As Long
    Dim lngVal  As Long
    Dim blnRet  As Boolean
    Dim pOpal   As New OpalClass
    Dim pLine   As New StringListClass
    
    On Error GoTo ErrExit
    
    blnRet = False
    
    pLine.Delimiter = ":"
    
    pWork = mtypConfig
    
    With pWork
        
        If Not .blnType Then
            ' SECS
            With .typSecsSet
            
                .intComPort = pOpal.CIntDef(Trim(txtInterface(0).Text), -1)
                .intBps = pOpal.CIntDef(Trim(txtInterface(1).Text))
                .blnSlave = Not (pOpal.CIntDef(Trim(txtInterface(2).Text)) = 0)
                
                .lngTimerT1 = pOpal.CLngDef(Trim(txtProtocol(1).Text), -1)
                .lngTimerT2 = pOpal.CLngDef(Trim(txtProtocol(2).Text), -1)
                .lngTimerT4 = pOpal.CLngDef(Trim(txtProtocol(4).Text), -1)
                .intRetryCount = pOpal.CIntDef(Trim(txtProtocol(6).Text), -1)
            End With
            .lngTimerSeq = pOpal.CLngDef(Trim(txtProtocol(5).Text), -1)
        Else
            ' HSMS
            With .typHsmsSet
                
                pLine.CommaText = Trim(txtInterface(0).Text)
                If 1 < pLine.Count Then
                    .strRemoteIP = pLine.Strings(0)
                    .lngRemotePort = pOpal.CLngDef(pLine.Strings(1), -1)
                Else
                    If pOpal.CheckInetAddrStr(pLine.Strings(0)) = 0 Then
                        .strRemoteIP = pLine.Strings(0)
                        .lngRemotePort = 0
                    Else
                        .strRemoteIP = ""
                        .lngRemotePort = pOpal.CLngDef(pLine.Strings(0), -1)
                    End If
                End If
                
                pLine.CommaText = Trim(txtInterface(1).Text)
                If 1 < pLine.Count Then
                    .strLocalIp = pLine.Strings(0)
                    .lngLocalPort = pOpal.CLngDef(pLine.Strings(1), -1)
                Else
                    If pOpal.CheckInetAddrStr(pLine.Strings(0)) = 0 Then
                        Call pOpal.EncodeInetAddrByStr(pLine.Strings(0), lngAns)
                        If lngAns = 0 Then
                            .strLocalIp = ""
                        Else
                            .strLocalIp = pLine.Strings(0)
                        End If
                        .lngLocalPort = 0
                    Else
                        .strLocalIp = ""
                        .lngLocalPort = pOpal.CLngDef(pLine.Strings(0), -1)
                    End If
                End If
                
                .blnPassiveMode = Not (pOpal.CIntDef(Trim(txtInterface(2).Text)) = 0)
                
                .lngTimerTcp = pOpal.CLngDef(Trim(txtProtocol(1).Text), -1)
                .lngTimerLink = pOpal.CLngDef(Trim(txtProtocol(2).Text), -1)
                .lngTimerT5 = pOpal.CLngDef(Trim(txtProtocol(4).Text), -1)
                .lngTimerT6 = pOpal.CLngDef(Trim(txtProtocol(5).Text), -1)
                .lngTimerT7 = pOpal.CLngDef(Trim(txtProtocol(6).Text), -1)
                .lngTimerT8 = pOpal.CLngDef(Trim(txtProtocol(7).Text), -1)
            End With
            .lngTimerSeq = pOpal.CLngDef(Trim(txtProtocol(8).Text), -1)
        End If
        
        .intSessionID = pOpal.CIntDef("&H" & Trim(txtProtocol(0).Text), -1)
        .lngTimerT3 = pOpal.CLngDef(Trim(txtProtocol(3).Text), -1)
        
        ' Rep. 2015/10/14 by Y.Tanabe ***>
        '.strMDLN = Left(Trim(txtInterface(3).Text) & Space(6), 6)
        '.strSOFTREV = Left(Trim(txtInterface(4).Text) & Space(6), 6)
        '.intOpenTr = pOpal.CIntDef(Trim(txtInterface(5).Text), -1)
        '.blnSdInterLv = Not (pOpal.CIntDef(Trim(txtInterface(6).Text)) = 0)
        
        .strName = Trim(txtInterface(3).Text)
        .strMDLN = Trim(txtInterface(4).Text)
        .strSOFTREV = Trim(txtInterface(5).Text)
        .intOpenTr = pOpal.CIntDef(Trim(txtInterface(6).Text), -1)
        .blnSdInterLv = Not (pOpal.CIntDef(Trim(txtInterface(7).Text)) = 0)
        
    End With
            
    lngAns = modSemiLibraryStd.SEMILIB_SessionConfigCheck(pWork)
    If lngAns <> 0 Then
        Select Case lngAns
        
            ' ã§í ån¥◊∞
            Case E_SEMI_SessionConfigError.escs_bSessionID          '  √ﬁ ﬁ≤ΩID/æØºÆ›ID
                Me.tabMain.Tab = 1
                Call Me.txtProtocol(0).SetFocus
                
            Case E_SEMI_SessionConfigError.escs_bTimerT3            '  T3íl
                Me.tabMain.Tab = 1
                Call Me.txtProtocol(3).SetFocus
                
            Case E_SEMI_SessionConfigError.escs_bTimerSeq           '  âÔòbä‘¿≤œ∞
                Me.tabMain.Tab = 1
                If Not pWork.blnType Then
                    ' SECS
                    Call Me.txtProtocol(5).SetFocus
                Else
                    ' HSMS
                    Call Me.txtProtocol(8).SetFocus
                End If
                
            Case E_SEMI_SessionConfigError.escs_bOpenTransaction    '  ìØéûµ∞Ãﬂ›â¬î\Ç»ƒ◊›ªﬁ∏ºÆ›êîêßå¿
                Me.tabMain.Tab = 0
                ' Rep. 2015/10/14 by Y.Tanabe ***>
                'Call Me.txtInterface(5).SetFocus
                Call Me.txtInterface(6).SetFocus
                ' <***
            
            ' SECSån¥◊∞
            Case E_SEMI_SessionConfigError.escs_sComPort            '  Œﬂ∞ƒî‘çÜ
                Me.tabMain.Tab = 0
                Call Me.txtInterface(0).SetFocus
            
            Case E_SEMI_SessionConfigError.escs_sBps                '  Œﬁ∞⁄∞ƒíl
                Me.tabMain.Tab = 0
                Call Me.txtInterface(1).SetFocus
            
            Case E_SEMI_SessionConfigError.escs_sTimerT1            '  T1íl
                Me.tabMain.Tab = 1
                Call Me.txtProtocol(1).SetFocus
            
            Case E_SEMI_SessionConfigError.escs_sTimerT2            '  T2íl
                Me.tabMain.Tab = 1
                Call Me.txtProtocol(2).SetFocus
            
            Case E_SEMI_SessionConfigError.escs_sTimerT4            '  T4íl
                Me.tabMain.Tab = 1
                Call Me.txtProtocol(4).SetFocus
            
            Case E_SEMI_SessionConfigError.escs_sRetryCount         '  çƒééçsâÒêî
                Me.tabMain.Tab = 1
                Call Me.txtProtocol(6).SetFocus
            
            ' HSMSån
            Case E_SEMI_SessionConfigError.escs_hLocalIP            '  €∞∂ŸIP±ƒﬁ⁄Ωê›íË
                Me.tabMain.Tab = 0
                Call Me.txtInterface(0).SetFocus
            
            Case E_SEMI_SessionConfigError.escs_hLocalPort          '  €∞∂ŸIPŒﬂ∞ƒê›íË
                Me.tabMain.Tab = 0
                Call Me.txtInterface(0).SetFocus
            
            Case E_SEMI_SessionConfigError.escs_hRemoteIP           '  ÿ”∞ƒIP±ƒﬁ⁄Ωê›íË
                Me.tabMain.Tab = 0
                Call Me.txtInterface(1).SetFocus
            
            Case E_SEMI_SessionConfigError.escs_hRemotePort         '  ÿ”∞ƒIPŒﬂ∞ƒê›íË
                Me.tabMain.Tab = 0
                Call Me.txtInterface(1).SetFocus
            
            Case E_SEMI_SessionConfigError.escs_hTimerTcp           '  TCPê⁄ë±ë“Çø¿≤œ∞
                Me.tabMain.Tab = 1
                Call Me.txtProtocol(1).SetFocus
            
            Case E_SEMI_SessionConfigError.escs_hTimerLink          '  ÿ›∏íl
                Me.tabMain.Tab = 1
                Call Me.txtProtocol(2).SetFocus
            
            Case E_SEMI_SessionConfigError.escs_hTimerT5            '  T5íl
                Me.tabMain.Tab = 1
                Call Me.txtProtocol(4).SetFocus
            
            Case E_SEMI_SessionConfigError.escs_hTimerT6            '  T6íl
                Me.tabMain.Tab = 1
                Call Me.txtProtocol(5).SetFocus
            
            Case E_SEMI_SessionConfigError.escs_hTimerT7            '  T7íl
                Me.tabMain.Tab = 1
                Call Me.txtProtocol(6).SetFocus
            
            Case E_SEMI_SessionConfigError.escs_hTimerT8            '  T8íl
                Me.tabMain.Tab = 1
                Call Me.txtProtocol(7).SetFocus
            
            Case Else
                Call GS_LogEvt("frmHostSetting.zfunCheckAction:unknown result in configuration confirmation [" & Trim(CStr(lngAns)) & "]", True)
                            
        End Select
            
        GoTo ExitFunc
    
    End If
    
    
    lngVal = pOpal.CLngDef(Trim(txtSystem(0).Text), -1)
    If Not g_clsEcidFolder.UnitByName(CStr(E_EcidList.CommTimeout)) Is Nothing Then
        With g_clsEcidFolder.UnitByName(CStr(E_EcidList.CommTimeout))
            If lngVal < .lngValueMin Or .lngValueMax < lngVal Then
                Me.tabMain.Tab = 2
                Call txtSystem(0).SetFocus
                GoTo ExitFunc
            End If
        End With
    End If
    
    lngVal = pOpal.CLngDef(Trim(txtSystem(1).Text), -1)
    If Not g_clsEcidFolder.UnitByName(CStr(E_EcidList.TimeFormat)) Is Nothing Then
        With g_clsEcidFolder.UnitByName(CStr(E_EcidList.TimeFormat))
            If lngVal < .lngValueMin Or .lngValueMax < lngVal Then
                Me.tabMain.Tab = 2
                Call txtSystem(1).SetFocus
                GoTo ExitFunc
            End If
        End With
    End If
        
    lngVal = pOpal.CLngDef(Trim(txtSystem(2).Text), -1)
    If Not g_clsEcidFolder.UnitByName(CStr(E_EcidList.LocalRemoteState)) Is Nothing Then
        With g_clsEcidFolder.UnitByName(CStr(E_EcidList.LocalRemoteState))
            If lngVal < .lngValueMin Or .lngValueMax < lngVal Then
                Me.tabMain.Tab = 2
                Call txtSystem(2).SetFocus
                GoTo ExitFunc
            End If
        End With
    End If
        
    lngVal = pOpal.CLngDef(Trim(txtSystem(3).Text), -1)
    If Not g_clsEcidFolder.UnitByName(CStr(E_EcidList.InitControlState)) Is Nothing Then
        With g_clsEcidFolder.UnitByName(CStr(E_EcidList.InitControlState))
            If lngVal < .lngValueMin Or .lngValueMax < lngVal Then
                Me.tabMain.Tab = 2
                Call txtSystem(3).SetFocus
                GoTo ExitFunc
            End If
        End With
    End If
    
    lngVal = pOpal.CLngDef(Trim(txtSystem(4).Text), -1)
    If Not g_clsEcidFolder.UnitByName(CStr(E_EcidList.CommErrorState)) Is Nothing Then
        With g_clsEcidFolder.UnitByName(CStr(E_EcidList.CommErrorState))
            If lngVal < .lngValueMin Or .lngValueMax < lngVal Then
                Me.tabMain.Tab = 2
                Call txtSystem(4).SetFocus
                GoTo ExitFunc
            End If
        End With
    End If
    
    ' Ins. 2015/11/02 by Y.Tanabe ***>
    lngVal = pOpal.CLngDef(Trim(txtSystem(5).Text), -1)
    If Not g_clsEcidFolder.UnitByName(CStr(E_EcidList.FrameIDRecoveryWait)) Is Nothing Then
        With g_clsEcidFolder.UnitByName(CStr(E_EcidList.FrameIDRecoveryWait))
            If lngVal < .lngValueMin Or .lngValueMax < lngVal Then
                Me.tabMain.Tab = 2
                Call txtSystem(5).SetFocus
                GoTo ExitFunc
            End If
        End With
    End If
    
    lngVal = pOpal.CLngDef(Trim(txtSystem(6).Text), -1)
    If Not g_clsEcidFolder.UnitByName(CStr(E_EcidList.FrameIDRecoveryType)) Is Nothing Then
        With g_clsEcidFolder.UnitByName(CStr(E_EcidList.FrameIDRecoveryType))
            If lngVal < .lngValueMin Or .lngValueMax < lngVal Then
                Me.tabMain.Tab = 2
                Call txtSystem(6).SetFocus
                GoTo ExitFunc
            End If
        End With
    End If
    
        lngVal = pOpal.CLngDef(Trim(txtSystem(7).Text), -1)
    If Not g_clsEcidFolder.UnitByName(CStr(E_EcidList.WaferIDRecoveryWait)) Is Nothing Then
        With g_clsEcidFolder.UnitByName(CStr(E_EcidList.WaferIDRecoveryWait))
            If lngVal < .lngValueMin Or .lngValueMax < lngVal Then
                Me.tabMain.Tab = 2
                Call txtSystem(7).SetFocus
                GoTo ExitFunc
            End If
        End With
    End If
    
    lngVal = pOpal.CLngDef(Trim(txtSystem(8).Text), -1)
    If Not g_clsEcidFolder.UnitByName(CStr(E_EcidList.WaferIDRecoveryType)) Is Nothing Then
        With g_clsEcidFolder.UnitByName(CStr(E_EcidList.WaferIDRecoveryType))
            If lngVal < .lngValueMin Or .lngValueMax < lngVal Then
                Me.tabMain.Tab = 2
                Call txtSystem(8).SetFocus
                GoTo ExitFunc
            End If
        End With
    End If
    
    lngVal = pOpal.CLngDef(Trim(txtSystem(9).Text), -1)
    If Not g_clsEcidFolder.UnitByName(CStr(E_EcidList.QRRecoveryWait)) Is Nothing Then
        With g_clsEcidFolder.UnitByName(CStr(E_EcidList.QRRecoveryWait))
            If lngVal < .lngValueMin Or .lngValueMax < lngVal Then
                Me.tabMain.Tab = 2
                Call txtSystem(9).SetFocus
                GoTo ExitFunc
            End If
        End With
    End If
    
    lngVal = pOpal.CLngDef(Trim(txtSystem(10).Text), -1)
    If Not g_clsEcidFolder.UnitByName(CStr(E_EcidList.QRRecoveryType)) Is Nothing Then
        With g_clsEcidFolder.UnitByName(CStr(E_EcidList.QRRecoveryType))
            If lngVal < .lngValueMin Or .lngValueMax < lngVal Then
                Me.tabMain.Tab = 2
                Call txtSystem(10).SetFocus
                GoTo ExitFunc
            End If
        End With
    End If
    
    lngVal = pOpal.CLngDef(Trim(txtSystem(11).Text), -1)
    If Not g_clsEcidFolder.UnitByName(CStr(E_EcidList.ALRecoveryWait)) Is Nothing Then
        With g_clsEcidFolder.UnitByName(CStr(E_EcidList.ALRecoveryWait))
            If lngVal < .lngValueMin Or .lngValueMax < lngVal Then
                Me.tabMain.Tab = 2
                Call txtSystem(11).SetFocus
                GoTo ExitFunc
            End If
        End With
    End If
    
    lngVal = pOpal.CLngDef(Trim(txtSystem(12).Text), -1)
    If Not g_clsEcidFolder.UnitByName(CStr(E_EcidList.ALRecoveryType)) Is Nothing Then
        With g_clsEcidFolder.UnitByName(CStr(E_EcidList.ALRecoveryType))
            If lngVal < .lngValueMin Or .lngValueMax < lngVal Then
                Me.tabMain.Tab = 2
                Call txtSystem(12).SetFocus
                GoTo ExitFunc
            End If
        End With
    End If
    
    lngVal = pOpal.CLngDef(Trim(txtSystem(13).Text), -1)
    If Not g_clsEcidFolder.UnitByName(CStr(E_EcidList.PeelRecoveryWait)) Is Nothing Then
        With g_clsEcidFolder.UnitByName(CStr(E_EcidList.PeelRecoveryWait))
            If lngVal < .lngValueMin Or .lngValueMax < lngVal Then
                Me.tabMain.Tab = 2
                Call txtSystem(13).SetFocus
                GoTo ExitFunc
            End If
        End With
    End If
    
    lngVal = pOpal.CLngDef(Trim(txtSystem(14).Text), -1)
    If Not g_clsEcidFolder.UnitByName(CStr(E_EcidList.PeelRecoveryType)) Is Nothing Then
        With g_clsEcidFolder.UnitByName(CStr(E_EcidList.PeelRecoveryType))
            If lngVal < .lngValueMin Or .lngValueMax < lngVal Then
                Me.tabMain.Tab = 2
                Call txtSystem(14).SetFocus
                GoTo ExitFunc
            End If
        End With
    End If
    
    lngVal = pOpal.CLngDef(Trim(txtOht(0).Text), -1)
    If Not g_clsEcidFolder.UnitByName(CStr(E_EcidList.OHT_TP1)) Is Nothing Then
        With g_clsEcidFolder.UnitByName(CStr(E_EcidList.OHT_TP1))
            If lngVal < .lngValueMin Or .lngValueMax < lngVal Then
                Me.tabMain.Tab = 3
                Call txtOht(0).SetFocus
                GoTo ExitFunc
            End If
        End With
    End If
    
    lngVal = pOpal.CLngDef(Trim(txtOht(1).Text), -1)
    If Not g_clsEcidFolder.UnitByName(CStr(E_EcidList.OHT_TP2)) Is Nothing Then
        With g_clsEcidFolder.UnitByName(CStr(E_EcidList.OHT_TP2))
            If lngVal < .lngValueMin Or .lngValueMax < lngVal Then
                Me.tabMain.Tab = 3
                Call txtOht(1).SetFocus
                GoTo ExitFunc
            End If
        End With
    End If
    
    lngVal = pOpal.CLngDef(Trim(txtOht(2).Text), -1)
    If Not g_clsEcidFolder.UnitByName(CStr(E_EcidList.OHT_TP3)) Is Nothing Then
        With g_clsEcidFolder.UnitByName(CStr(E_EcidList.OHT_TP3))
            If lngVal < .lngValueMin Or .lngValueMax < lngVal Then
                Me.tabMain.Tab = 3
                Call txtOht(2).SetFocus
                GoTo ExitFunc
            End If
        End With
    End If
    
    lngVal = pOpal.CLngDef(Trim(txtOht(3).Text), -1)
    If Not g_clsEcidFolder.UnitByName(CStr(E_EcidList.OHT_TP4)) Is Nothing Then
        With g_clsEcidFolder.UnitByName(CStr(E_EcidList.OHT_TP4))
            If lngVal < .lngValueMin Or .lngValueMax < lngVal Then
                Me.tabMain.Tab = 3
                Call txtOht(3).SetFocus
                GoTo ExitFunc
            End If
        End With
    End If
    
    lngVal = pOpal.CLngDef(Trim(txtOht(4).Text), -1)
    If Not g_clsEcidFolder.UnitByName(CStr(E_EcidList.OHT_TP5)) Is Nothing Then
        With g_clsEcidFolder.UnitByName(CStr(E_EcidList.OHT_TP5))
            If lngVal < .lngValueMin Or .lngValueMax < lngVal Then
                Me.tabMain.Tab = 3
                Call txtOht(4).SetFocus
                GoTo ExitFunc
            End If
        End With
    End If
    
    lngVal = pOpal.CLngDef(Trim(txtOht(5).Text), -1)
    If Not g_clsEcidFolder.UnitByName(CStr(E_EcidList.OHT_TP6)) Is Nothing Then
        With g_clsEcidFolder.UnitByName(CStr(E_EcidList.OHT_TP6))
            If lngVal < .lngValueMin Or .lngValueMax < lngVal Then
                Me.tabMain.Tab = 3
                Call txtOht(5).SetFocus
                GoTo ExitFunc
            End If
        End With
    End If
    ' <***
        
    Call pEcidList.Clear
    Call pEcidList.Add(CStr(E_EcidList.CommTimeout) & "," & Trim(txtSystem(0).Text))
    Call pEcidList.Add(CStr(E_EcidList.TimeFormat) & "," & Trim(txtSystem(1).Text))
    Call pEcidList.Add(CStr(E_EcidList.LocalRemoteState) & "," & Trim(txtSystem(2).Text))
    Call pEcidList.Add(CStr(E_EcidList.InitControlState) & "," & Trim(txtSystem(3).Text))
    Call pEcidList.Add(CStr(E_EcidList.CommErrorState) & "," & Trim(txtSystem(4).Text))
    ' Ins. 2015/11/02 by Y.Tanabe ***>
    Call pEcidList.Add(CStr(E_EcidList.EqpName) & "," & Trim(txtInterface(3).Text))
    Call pEcidList.Add(CStr(E_EcidList.FrameIDRecoveryWait) & "," & Trim(txtSystem(5).Text))
    Call pEcidList.Add(CStr(E_EcidList.FrameIDRecoveryType) & "," & Trim(txtSystem(6).Text))
    Call pEcidList.Add(CStr(E_EcidList.WaferIDRecoveryWait) & "," & Trim(txtSystem(7).Text))
    Call pEcidList.Add(CStr(E_EcidList.WaferIDRecoveryType) & "," & Trim(txtSystem(8).Text))
    Call pEcidList.Add(CStr(E_EcidList.QRRecoveryWait) & "," & Trim(txtSystem(9).Text))
    Call pEcidList.Add(CStr(E_EcidList.QRRecoveryType) & "," & Trim(txtSystem(10).Text))
    Call pEcidList.Add(CStr(E_EcidList.ALRecoveryWait) & "," & Trim(txtSystem(11).Text))
    Call pEcidList.Add(CStr(E_EcidList.ALRecoveryType) & "," & Trim(txtSystem(12).Text))
    Call pEcidList.Add(CStr(E_EcidList.PeelRecoveryWait) & "," & Trim(txtSystem(13).Text))
    Call pEcidList.Add(CStr(E_EcidList.PeelRecoveryType) & "," & Trim(txtSystem(14).Text))
    ' Ins. 2015/12/01 by Y.Tanabe ===>
    Call pEcidList.Add(CStr(E_EcidList.EnableSubstReadingSM) & "," & Trim(txtSystem(15).Text))
    Call pEcidList.Add(CStr(E_EcidList.EnableFrameIDVerification) & "," & Trim(txtSystem(16).Text))
    ' <===
    '
    Call pEcidList.Add(CStr(E_EcidList.OHT_TP1) & "," & Trim(txtOht(0).Text))
    Call pEcidList.Add(CStr(E_EcidList.OHT_TP2) & "," & Trim(txtOht(1).Text))
    Call pEcidList.Add(CStr(E_EcidList.OHT_TP3) & "," & Trim(txtOht(2).Text))
    Call pEcidList.Add(CStr(E_EcidList.OHT_TP4) & "," & Trim(txtOht(3).Text))
    Call pEcidList.Add(CStr(E_EcidList.OHT_TP5) & "," & Trim(txtOht(4).Text))
    Call pEcidList.Add(CStr(E_EcidList.OHT_TP6) & "," & Trim(txtOht(5).Text))
    ' <***
    
    blnRet = True
    
ExitFunc:
    On Error GoTo 0
    zfunCheckAction = blnRet
Exit Function

ErrExit:
    blnRet = True
GoTo ExitFunc
End Function


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFForm_KeyDown
' ã@  î\ÅFÉtÉHÅ[ÉÄÇÃÉLÅ[âüâ∫èàóù
' à¯  êîÅFä˘íËíl
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    
    ' fix_op Å´ëºÇÃÉtÉHÅ[ÉÄÇ≈Ç‚Ç¡ÇƒÇÈÇ›ÇΩÇ¢ÇæÇ™ÅAâΩÇæÇ©âÇÁÇ»Ç¢Ç©ÇÁäOÇµÇΩ
    If False Then
        Call OperationKeyPanelService(KeyCode%, Shift%)
    End If
    
    If KeyCode = vbKeyEscape Then
        Call CMDCancel_Click
    End If

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFm_frmPassIn_AuthTerminate
' ã@  î\ÅFÉpÉXâÊñ ÉCÉxÉìÉg
' à¯  êîÅFä˘íËíl
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub m_frmPassIn_AuthTerminate(enmResult As PasswordAuthResultConst)

    ' ÉnÉìÉhÉãÇÃäJï˙
    Call Password.ReleasePassInHandle(m_hPassIn)
    Set m_frmPassIn = Nothing

    Select Case enmResult
        Case PasswordAuthResultConst.PASS_AUTH_NG
            ' îFèÿé∏îs
            m_enmAuthState = AuthStateConst.AUTH_NONE

        Case PasswordAuthResultConst.PASS_AUTH_OK, PasswordAuthResultConst.PASS_AUTH_SUPERUSER
            ' îFèÿê¨å˜
            m_enmAuthState = AuthStateConst.AUTH_FINISHED
            Call CMDSave_Click
            
        Case PasswordAuthResultConst.PASS_AUTH_ABORT
            
    End Select
    
    Me.Enabled = True

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFForm_Load
' ã@  î\ÅFÉtÉHÅ[ÉÄÉçÅ[Éh
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_Load()

    Dim lngAns          As Long
    Dim lngArrayIndex() As Long
    Dim strArrayTag()   As String

    
    ReDim lngArrayIndex&(3)
    ReDim strArrayTag$(3)

    lngArrayIndex&(0) = eTBR_Separator
    lngArrayIndex&(1) = eTBR_ExitSub
    lngArrayIndex&(2) = eTBR_Separator
    lngArrayIndex&(3) = eTBR_EditSave

    ' ÉcÅ[ÉãÉoÅ[èâä˙âª
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&, strArrayTag$)
    
    ' ÉZÉbÉVÉáÉìê›íËì«Ç›çûÇ›
    lngAns = modSemiLibraryStd.SEMILIB_SessionConfigLoad(MDEF_CONFIG_FILE, mtypConfig)
    If lngAns <> 0 Then
        Call GS_LogEvt("frmSemiSetting.Form_Load:Reason for getting the session settings file:" & Trim(CStr(lngAns)) & " (default initialization implementation)", True)
        Call SEMILIB_SessionConfigClear(mtypConfig)
        mtypConfig.blnType = False  ' ä˘íËÇ≈SECSÉ^ÉCÉv
        If g_typSystemParam.typFunction.intHsmsSuport <> 0 Then
            mtypConfig.blnType = True   ' HSMSëŒâûédólÇÃèÍçáÅAHSMSÉ^ÉCÉvÇ÷
        End If
    End If
    
    ' ê›íËÉfÅ[É^ìWäJ
    Call zsubDrawConfig
    
    m_hPassIn% = 0
    m_enmAuthState = AuthStateConst.AUTH_NONE

    Me.tabMain.Tab = 0
    
    If SYS_TOUCH_PANEL_ENABLED Then
        Call zsubChangeVisibleMenu(False)
    End If
    
    Call CenterMovetoForm(Me)
    Me.Top = 10
    Call TopSetWindow(Me)

    Erase lngArrayIndex
    Erase strArrayTag
    
End Sub

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubDrawInterfaceTabData
' ã@  î\ÅFÉCÉìÉ^Å[ÉtÉFÉCÉXånê›íËÉ^ÉuÇÃìWäJ
' ---------------------------------------------------------------------------
Private Sub zsubDrawInterfaceTabData()
    
    Dim strIpString As String
    
    
    Me.lblInterfaceTitle(0).Caption = "Item"
    Me.lblInterfaceTitle(1).Caption = "Define"
    Me.lblInterfaceTitle(2).Caption = "Description"

    
    If Not mtypConfig.blnType Then
        ' SECSå^
        

        Me.lblInterfaceItem(0).Caption = "SERIAL PORT"
        Me.lblInterfaceDescription(0).Caption = "SECS Comm port. 1 to 25"
            
        Me.lblInterfaceItem(1).Caption = "BAUD RATE"
        Me.lblInterfaceDescription(1).Caption = "BPS. 300/1200/2400/4800/9600"
        
        Me.lblInterfaceItem(2).Caption = "M/S"
        Me.lblInterfaceDescription(2).Caption = "Master/Slave. 0:Master 1:Slave (Recommend EQ:Master)"
        
        ' Rep. 2015/10/14 by Y.Tanabe ***>
        'Me.lblInterfaceItem(3).Caption = "MDLN"
        'Me.lblInterfaceDescription(3).Caption = "Model name."
        '
        'Me.lblInterfaceItem(4).Caption = "SOFTREV"
        'Me.lblInterfaceDescription(4).Caption = "Software Revision."
        '
        'Me.lblInterfaceItem(5).Caption = "TRANSACTION MAX"
        'Me.lblInterfaceDescription(5).Caption = "Open transaction limit. 0 to 32767 (0:free)"
        '
        'Me.lblInterfaceItem(6).Caption = "MESSAGE INTERLEAVE"
        'Me.lblInterfaceDescription(6).Caption = "To host interleave inhibit. (0:Permit 1:Inhibit)"
            
        Me.lblInterfaceItem(3).Caption = "EqpName"
        Me.lblInterfaceDescription(3).Caption = "Equipment name."
            
        Me.lblInterfaceItem(4).Caption = "MDLN"
        Me.lblInterfaceDescription(4).Caption = "Model name."
        
        Me.lblInterfaceItem(5).Caption = "SOFTREV"
        Me.lblInterfaceDescription(5).Caption = "Software Revision."
            
        Me.lblInterfaceItem(6).Caption = "TRANSACTION MAX"
        Me.lblInterfaceDescription(6).Caption = "Open transaction limit. 0 to 32767 (0:free)"
        
        Me.lblInterfaceItem(7).Caption = "MESSAGE INTERLEAVE"
        Me.lblInterfaceDescription(7).Caption = "To host interleave inhibit. (0:Permit 1:Inhibit)"

        
        Me.txtInterface(0).Text = Trim(CStr(mtypConfig.typSecsSet.intComPort))
        Me.txtInterface(1).Text = Trim(CStr(mtypConfig.typSecsSet.intBps))
        If Not mtypConfig.typSecsSet.blnSlave Then
            Me.txtInterface(2).Text = "0"
        Else
            Me.txtInterface(2).Text = "1"
        End If
        ' Rep. 2015/10/14 by Y.Tanabe ***>
        'Me.txtInterface(3).Text = mtypConfig.strMDLN
        'Me.txtInterface(4).Text = mtypConfig.strSOFTREV
        'Me.txtInterface(5).Text = Trim(CStr(mtypConfig.intOpenTr))
        'If Not mtypConfig.blnSdInterLv Then
        '    Me.txtInterface(6).Text = "0"
        'Else
        '    Me.txtInterface(6).Text = "1"
        'End If
        Me.txtInterface(3).Text = mtypConfig.strName
        Me.txtInterface(4).Text = mtypConfig.strMDLN
        Me.txtInterface(5).Text = mtypConfig.strSOFTREV
        Me.txtInterface(6).Text = Trim(CStr(mtypConfig.intOpenTr))
        If Not mtypConfig.blnSdInterLv Then
            Me.txtInterface(7).Text = "0"
        Else
            Me.txtInterface(7).Text = "1"
        End If
        ' <***
    
    Else
    
        Me.lblInterfaceItem(0).Caption = "REMOTE IP"
        Me.lblInterfaceDescription(0).Caption = "Remote Tcp/Ip Setting. (ex 127.0.0.1:5000)"
            
        Me.lblInterfaceItem(1).Caption = "LOCAL IP"
        Me.lblInterfaceDescription(1).Caption = "Blank(Default) or similar REMOTE IP."
        
        Me.lblInterfaceItem(2).Caption = "CONNECT MODE"
        Me.lblInterfaceDescription(2).Caption = "Active/Passive. 0:Active 1:Passive (Recommend EQ:Active)"
        
        ' Rep. 2015/10/14 by Y.Tanabe ***>
        'Me.lblInterfaceItem(3).Caption = "MDLN"
        'Me.lblInterfaceDescription(3).Caption = "Model name."
        '
        'Me.lblInterfaceItem(4).Caption = "SOFTREV"
        'Me.lblInterfaceDescription(4).Caption = "Software Revision."
        '
        'Me.lblInterfaceItem(5).Caption = "TRANSACTION MAX"
        'Me.lblInterfaceDescription(5).Caption = "Open transaction limit. 0 to 32767 (0:free)"
        '
        'Me.lblInterfaceItem(6).Caption = "MESSAGE INTERLEAVE"
        'Me.lblInterfaceDescription(6).Caption = "To host interleave inhibit. (0:Permit 1:Inhibit)"
            
        Me.lblInterfaceItem(3).Caption = "EqpName"
        Me.lblInterfaceDescription(3).Caption = "Equipment name."
            
        Me.lblInterfaceItem(4).Caption = "MDLN"
        Me.lblInterfaceDescription(4).Caption = "Model name."
        
        Me.lblInterfaceItem(5).Caption = "SOFTREV"
        Me.lblInterfaceDescription(5).Caption = "Software Revision."
        
        Me.lblInterfaceItem(6).Caption = "TRANSACTION MAX"
        Me.lblInterfaceDescription(6).Caption = "Open transaction limit. 0 to 32767 (0:free)"
        
        Me.lblInterfaceItem(7).Caption = "MESSAGE INTERLEAVE"
        Me.lblInterfaceDescription(7).Caption = "To host interleave inhibit. (0:Permit 1:Inhibit)"
        
        strIpString = ""
        If mtypConfig.typHsmsSet.strRemoteIP <> "" Then
            strIpString = mtypConfig.typHsmsSet.strRemoteIP
        Else
            strIpString = "0.0.0.0"
        End If
        If mtypConfig.typHsmsSet.lngRemotePort <> 0 Then
            strIpString = strIpString & ":" & Trim(CStr(mtypConfig.typHsmsSet.lngRemotePort))
        End If
        Me.txtInterface(0).Text = strIpString
        
        strIpString = ""
        If mtypConfig.typHsmsSet.strLocalIp <> "" Then
            strIpString = mtypConfig.typHsmsSet.strLocalIp
        Else
            strIpString = "0.0.0.0"
        End If
        If mtypConfig.typHsmsSet.lngLocalPort <> 0 Then
            strIpString = strIpString & ":" & Trim(CStr(mtypConfig.typHsmsSet.lngLocalPort))
        End If
        Me.txtInterface(1).Text = strIpString
        
        If Not mtypConfig.typHsmsSet.blnPassiveMode Then
            Me.txtInterface(2).Text = "0"
        Else
            Me.txtInterface(2).Text = "1"
        End If
        
        ' Rep. 2015/10/14 by Y.Tanabe ***>
        'Me.txtInterface(3).Text = mtypConfig.strMDLN
        'Me.txtInterface(4).Text = mtypConfig.strSOFTREV
        'Me.txtInterface(5).Text = Trim(CStr(mtypConfig.intOpenTr))
        'If Not mtypConfig.blnSdInterLv Then
        '    Me.txtInterface(6).Text = "0"
        'Else
        '    Me.txtInterface(6).Text = "1"
        'End If
        Me.txtInterface(3).Text = mtypConfig.strName
        Me.txtInterface(4).Text = mtypConfig.strMDLN
        Me.txtInterface(5).Text = mtypConfig.strSOFTREV
        Me.txtInterface(6).Text = Trim(CStr(mtypConfig.intOpenTr))
        If Not mtypConfig.blnSdInterLv Then
            Me.txtInterface(7).Text = "0"
        Else
            Me.txtInterface(7).Text = "1"
        End If
        ' <***
    End If
        
End Sub

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubDrawProtocolTabData
' ã@  î\ÅFê›íËì‡óeÇâÊñ Ç÷ìWäJÇ∑ÇÈ
' ---------------------------------------------------------------------------
Private Sub zsubDrawProtocolTabData()
    
    Me.lblProtocolTitle(0).Caption = "Item"
    Me.lblProtocolTitle(1).Caption = "Define"
    Me.lblProtocolTitle(2).Caption = "Description"
    
    If Not mtypConfig.blnType Then
        ' SECSå^
        
        Me.lblProtocolItem(7).Enabled = False
        Me.lblProtocolDescription(7).Enabled = False
        Me.lblProtocolItem(7).Visible = False
        Me.lblProtocolDescription(7).Visible = False
        Me.txtProtocol(7).Enabled = False
        Me.txtProtocol(7).Visible = False
        
        Me.lblProtocolItem(8).Enabled = False
        Me.lblProtocolDescription(8).Enabled = False
        Me.lblProtocolItem(8).Visible = False
        Me.lblProtocolDescription(8).Visible = False
        Me.txtProtocol(8).Enabled = False
        Me.txtProtocol(8).Visible = False
        
        Me.shpProtocl.Height = ((Me.lblProtocolItem(6).Top + Me.lblProtocolItem(6).Height) - Me.lblProtocolTitle(0).Top) + ((Screen.TwipsPerPixelY * 3) * 3)
        Me.fraProtocol.Height = (Me.shpProtocl.Top + Me.shpProtocl.Height) + (Screen.TwipsPerPixelY * 10)
        

        Me.lblProtocolItem(0).Caption = "DEVICE ID"
        Me.lblProtocolDescription(0).Caption = "Device ID. 0000(H) to 7FFF(H)"
            
        Me.lblProtocolItem(1).Caption = "T1 TIMER"
        Me.lblProtocolDescription(1).Caption = "Charactor timer. 100ms to 10000ms (Recommend 500ms)"
            
        Me.lblProtocolItem(2).Caption = "T2 TIMER"
        Me.lblProtocolDescription(2).Caption = "Protocol timer. 200ms to 25000ms (Recommend 10000ms)"
            
        Me.lblProtocolItem(3).Caption = "T3 TIMER"
        Me.lblProtocolDescription(3).Caption = "Reply timer. 1000ms to 120000ms (Recommend 45000ms)"
            
        Me.lblProtocolItem(4).Caption = "T4 TIMER"
        Me.lblProtocolDescription(4).Caption = "Block timer. 1000ms to 120000ms (Recommend same T3 or above T3)"
            
        Me.lblProtocolItem(5).Caption = "T9 TIMER"
        Me.lblProtocolDescription(5).Caption = "Conversation timer. 0ms to 86,400,000ms (0:OFF)"
            
        Me.lblProtocolItem(6).Caption = "RETRY COUNT"
        Me.lblProtocolDescription(6).Caption = "Retry count limit. 0 to 31 (Recommend 3)"
        
        Me.txtProtocol(0).Text = Right("0000" & Trim(Hex(mtypConfig.intSessionID)), 4)
        Me.txtProtocol(1).Text = Trim(CStr(mtypConfig.typSecsSet.lngTimerT1))
        Me.txtProtocol(2).Text = Trim(CStr(mtypConfig.typSecsSet.lngTimerT2))
        Me.txtProtocol(3).Text = Trim(CStr(mtypConfig.lngTimerT3))
        Me.txtProtocol(4).Text = Trim(CStr(mtypConfig.typSecsSet.lngTimerT4))
        Me.txtProtocol(5).Text = Trim(CStr(mtypConfig.lngTimerSeq))
        Me.txtProtocol(6).Text = Trim(CStr(mtypConfig.typSecsSet.intRetryCount))
        
    Else
        
        Me.lblProtocolItem(7).Enabled = True
        Me.lblProtocolDescription(7).Enabled = True
        Me.lblProtocolItem(7).Visible = True
        Me.lblProtocolDescription(7).Visible = True
        Me.txtProtocol(7).Enabled = True
        Me.txtProtocol(7).Visible = True
        
        Me.lblProtocolItem(8).Enabled = True
        Me.lblProtocolDescription(8).Enabled = True
        Me.lblProtocolItem(8).Visible = True
        Me.lblProtocolDescription(8).Visible = True
        Me.txtProtocol(8).Enabled = True
        Me.txtProtocol(8).Visible = True
        
        Me.shpProtocl.Height = ((Me.lblProtocolItem(8).Top + Me.lblProtocolItem(8).Height) - Me.lblProtocolTitle(0).Top) + ((Screen.TwipsPerPixelY * 3) * 3)
        Me.fraProtocol.Height = (Me.shpProtocl.Top + Me.shpProtocl.Height) + (Screen.TwipsPerPixelY * 10)
        
        Me.lblProtocolItem(0).Caption = "SESSION ID"
        Me.lblProtocolDescription(0).Caption = "Session ID. 0000(H) to 7FFF(H)"
            
        Me.lblProtocolItem(1).Caption = "TCP TIMER"
        Me.lblProtocolDescription(1).Caption = "Connection wait timer. 0ms to 240000ms (0:Free. This is not defind in the SEMI.)"
            
        Me.lblProtocolItem(2).Caption = "TLK TIMER"
        Me.lblProtocolDescription(2).Caption = "Link check interval. 0ms to 86,400,000ms (0:OFF)"
            
        Me.lblProtocolItem(3).Caption = "T3 TIMER"
        Me.lblProtocolDescription(3).Caption = "Reply timer. 1000ms to 120000ms (Recommend 45000ms)"
            
        Me.lblProtocolItem(4).Caption = "T5 TIMER"
        Me.lblProtocolDescription(4).Caption = "Connect separate timer. 1000ms to 240000ms (Recommend 10000ms)"
            
        Me.lblProtocolItem(5).Caption = "T6 TIMER"
        Me.lblProtocolDescription(5).Caption = "Control transaction timer. 1000ms to 240000ms (Recommend 5000ms)"
            
        Me.lblProtocolItem(6).Caption = "T7 TIMER"
        Me.lblProtocolDescription(6).Caption = "Not selected timer. 1000ms to 240000ms (Recommend 10000ms)"
            
        Me.lblProtocolItem(7).Caption = "T8 TIMER"
        Me.lblProtocolDescription(7).Caption = "Network charactor timer. 1000ms to 240000ms (Recommend 5000ms)"
            
        Me.lblProtocolItem(8).Caption = "T9 TIMER"
        Me.lblProtocolDescription(8).Caption = "Conversation timer. 0ms to 86,400,000ms (0:OFF)"
    
        Me.txtProtocol(0).Text = Right("0000" & Trim(Hex(mtypConfig.intSessionID)), 4)
        Me.txtProtocol(1).Text = Trim(CStr(mtypConfig.typHsmsSet.lngTimerTcp))
        Me.txtProtocol(2).Text = Trim(CStr(mtypConfig.typHsmsSet.lngTimerLink))
        Me.txtProtocol(3).Text = Trim(CStr(mtypConfig.lngTimerT3))
        Me.txtProtocol(4).Text = Trim(CStr(mtypConfig.typHsmsSet.lngTimerT5))
        Me.txtProtocol(5).Text = Trim(CStr(mtypConfig.typHsmsSet.lngTimerT6))
        Me.txtProtocol(6).Text = Trim(CStr(mtypConfig.typHsmsSet.lngTimerT7))
        Me.txtProtocol(7).Text = Trim(CStr(mtypConfig.typHsmsSet.lngTimerT8))
        Me.txtProtocol(8).Text = Trim(CStr(mtypConfig.lngTimerSeq))
        
    End If
    
End Sub

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubDrawSystemParamTabData
' ã@  î\ÅFÉVÉXÉeÉÄÉpÉâÉÅÅ[É^ånê›íËÉ^ÉuÇÃìWäJ
' ---------------------------------------------------------------------------
Private Sub zsubDrawSystemParamTabData()

    On Error Resume Next

    Me.lblSystemTitle(0).Caption = "Item"
    Me.lblSystemTitle(1).Caption = "Define"
    Me.lblSystemTitle(2).Caption = "Description"

    
    ' Ç±ÇÃ¿ÃﬁÇÕSECSÇ≈Ç‡HSMSÇ≈Ç‡ìØÇ∂
    

    Me.lblSystemItem(0).Caption = "Establish Communication Timeout"
' <---ins. 2018/11/27 J.Hsieh --->
    Me.lblSystemDescription(0).Caption = "Interval to send S1F13. 0s to 65535s"
' <---del. 2018/11/27 J.Hsieh --->
    'Me.lblSystemDescription(0).Caption = "Interval to send S1F13. 30s to 65535s"
        
    Me.lblSystemItem(1).Caption = "Time Format"
    Me.lblSystemDescription(1).Caption = "(0:YYMMDDhhmmss 1:YYYYMMDDhhmmsscc 2:YYYY-MM-DDThh:mm:ss.sTZD)"
        
    Me.lblSystemItem(2).Caption = "Local or Remote Mode"
    Me.lblSystemDescription(2).Caption = "Status of changing to On-Line. 0:Local 1:Remote"
        
    Me.lblSystemItem(3).Caption = "Initialize Control State"
    Me.lblSystemDescription(3).Caption = "Start up status. 0:Equipment Off-Line 1:Attempt On-line 2:HOST Off-Line 3:On-Line"
        
    Me.lblSystemItem(4).Caption = "Communication Error State"
    Me.lblSystemDescription(4).Caption = "On-Line failed status. 0:Equipment Off-Line 1:Host Off-Line"
        
    ' Ins. 2015/11/30 by Y.Tanabe ***>
    Me.lblSystemItem(5).Caption = "FrameID Recovery wait time"
    Me.lblSystemDescription(5).Caption = "FrameID recovery wait time. 0s to 240s (0s:unlimit)"

    Me.lblSystemItem(6).Caption = "FrameID Recovery action type"
    ' Rep. 2015/12/08 by Y.Tanabe ===>
    'Me.lblSystemDescription(6).Caption = "(0:Abort, 1:Abort after retry once, 2:Force, 3:Force after retry once)"
    Me.lblSystemDescription(6).Caption = "(0:Abort, 1:Abort after retry once, 2:Force, 3:Force after retry once, 4:Retry once)"
    ' <===
        
    Me.lblSystemItem(7).Caption = "WaferID Recovery wait time"
    Me.lblSystemDescription(7).Caption = "WaferID recovery wait time. 0s to 240s (0s:unlimit)"

    Me.lblSystemItem(8).Caption = "WaferID Recovery action type"
    Me.lblSystemDescription(8).Caption = "(0:Abort, 1:Abort after retry once, 2:Force, 3:Force after retry once)"
        
    Me.lblSystemItem(9).Caption = "QR Recovery wait time"
    Me.lblSystemDescription(9).Caption = "QR recovery wait time. 0s to 240s (0s:unlimit)"

    Me.lblSystemItem(10).Caption = "QR Recovery action type"
    Me.lblSystemDescription(10).Caption = "(0:Abort, 1:Abort after retry once, 2:Force, 3:Force after retry once)"
        
    Me.lblSystemItem(11).Caption = "Alignment Recovery wait time"
    Me.lblSystemDescription(11).Caption = "Alignment recovery wait time. 0s to 240s (0s:unlimit)"

    Me.lblSystemItem(12).Caption = "Alignemnt Recovery action type"
    Me.lblSystemDescription(12).Caption = "(0:Abort, 1:Abort after retry once, 2:Force, 3:Force after retry once)"
        
    Me.lblSystemItem(13).Caption = "Peel Recovery wait time"
    Me.lblSystemDescription(13).Caption = "Peel recovery wait time. 0s to 240s (0s:unlimit)"

    Me.lblSystemItem(14).Caption = "Peel Recovery action type"
    Me.lblSystemDescription(14).Caption = "(0:Abort, 1:Abort after retry once, 2:Force, 3:Force after retry once)"
    ' <**
    ' Ins. 2015/12/01 by Y.Tanabe ===>
    Me.lblSystemItem(15).Caption = "Substrate Reading State Model for FrameID"
    Me.lblSystemDescription(15).Caption = "(0:Disable, 1:Enable)"
        
    Me.lblSystemItem(16).Caption = "FrameID Verification"
    Me.lblSystemDescription(16).Caption = "(0:Disable, 1:Enable)"
    ' <===

    Me.txtSystem(0).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.CommTimeout)).lngValue))
    Me.txtSystem(1).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.TimeFormat)).lngValue))
    Me.txtSystem(2).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.LocalRemoteState)).lngValue))
    Me.txtSystem(3).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.InitControlState)).lngValue))
    Me.txtSystem(4).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.CommErrorState)).lngValue))
    ' Ins. 2015/11/02 by Y.Tanabe ***>
    Me.txtSystem(5).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.FrameIDRecoveryWait)).lngValue))
    Me.txtSystem(6).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.FrameIDRecoveryType)).lngValue))
    Me.txtSystem(7).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.WaferIDRecoveryWait)).lngValue))
    Me.txtSystem(8).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.WaferIDRecoveryType)).lngValue))
    Me.txtSystem(9).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.QRRecoveryWait)).lngValue))
    Me.txtSystem(10).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.QRRecoveryType)).lngValue))
    Me.txtSystem(11).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.ALRecoveryWait)).lngValue))
    Me.txtSystem(12).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.ALRecoveryType)).lngValue))
    Me.txtSystem(13).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.PeelRecoveryWait)).lngValue))
    Me.txtSystem(14).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.PeelRecoveryType)).lngValue))
    ' <***
    ' Ins. 2015/12/01 by Y.Tanabe ===>
    Me.txtSystem(15).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.EnableSubstReadingSM)).lngValue))
    Me.txtSystem(16).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.EnableFrameIDVerification)).lngValue))
    ' <===
    
    On Error GoTo 0

End Sub

' Ins. 2015/11/04 by Y.Tanabe ***>
' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubDrawOhtParamTabData
' ã@  î\ÅFOHTÉpÉâÉÅÅ[É^ånê›íËÉ^ÉuÇÃìWäJ
' ---------------------------------------------------------------------------
Private Sub zsubDrawOhtParamTabData()

    On Error Resume Next

    Me.lblOhtTitle(0).Caption = "Item"
    Me.lblOhtTitle(1).Caption = "Define"
    Me.lblOhtTitle(2).Caption = "Description"

    Me.lblOhtItem(0).Caption = "TP1 (L_REQ ON - TR_REQ ON) or (U_REQ ON - TR_REQ ON)"
    Me.lblOhtItem(1).Caption = "TP2 (READY ON - BUSY ON)"
    Me.lblOhtItem(2).Caption = "TP3 (BUSY ON - CARRIER DETECT) or (BUSY ON - CARRIER REMOVE)"
    Me.lblOhtItem(3).Caption = "TP4 (U_REQ OFF - BUSY OFF) or (L_REQ OFF - BUSY OFF)"
    Me.lblOhtItem(4).Caption = "TP5 (READY OFF - VALID OFF)"
    Me.lblOhtItem(5).Caption = "TP6 (VALID OFF - VALID ON)"
    Me.lblOhtDescription(0).Caption = "1 to 999sec (Recommend 2sec)"
    Me.lblOhtDescription(1).Caption = "1 to 999sec (Recommend 2sec)"
    Me.lblOhtDescription(2).Caption = "1 to 999sec (Recommend 60sec)"
    Me.lblOhtDescription(3).Caption = "1 to 999sec (Recommend 60sec)"
    Me.lblOhtDescription(4).Caption = "1 to 999sec (Recommend 2sec)"
    Me.lblOhtDescription(5).Caption = "1 to 999sec (Recommend 2sec)"
        
    Me.txtOht(0).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.OHT_TP1)).lngValue))
    Me.txtOht(1).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.OHT_TP2)).lngValue))
    Me.txtOht(2).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.OHT_TP3)).lngValue))
    Me.txtOht(3).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.OHT_TP4)).lngValue))
    Me.txtOht(4).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.OHT_TP5)).lngValue))
    Me.txtOht(5).Text = Trim(CStr(g_clsEcidFolder.UnitByName(CStr(E_EcidList.OHT_TP6)).lngValue))
    
    On Error GoTo 0
    
End Sub
' <***

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubChangeVisibleMenu
' ã@  î\ÅFÉÅÉjÉÖÅ[ÉoÅ[ÇÃï\é¶ê›íË
' à¯  êîÅFBoolean : ï\é¶ê›íËíl
' ñﬂÇËílÅFÇ»Çµ
' ---------------------------------------------------------------------------
Private Sub zsubChangeVisibleMenu(ByVal blnVisible As Boolean)

    cmdCancel.Visible = blnVisible
    CMDSave.Visible = blnVisible

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFtlbMenu_ButtonClick
' ã@  î\ÅFÉcÅ[ÉãÉoÅ[ÇÃÉ{É^Éìâüâ∫
' à¯  êîÅFä˘íËíl
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

    Select Case Button.Tag
        
        Case eTBR_ExitSub                   ' èIóπ(Exit)
            Call CMDCancel_Click
        
        Case eTBR_EditSave                  ' ï€ë∂(Save)
            Call CMDSave_Click
    
    End Select

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFtxtInterface_DblClick
' ã@  î\ÅFÉCÉìÉ^Å[ÉtÉFÉCÉXóÃàÊÉeÉLÉXÉgòAë≈èàóù
' à¯  êîÅFä˘íËíl
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub txtInterface_DblClick(Index As Integer)

    Dim intLen  As Integer
    
    
    If Not mtypConfig.blnType Then
        ' SECS
        Select Case Index
            Case 0: intLen = 2      ' ComPort No
            Case 1: intLen = 4      ' Bps
            Case 2: intLen = 1      ' M/S
            ' Rep. 2015/10/14 by Y.Tanabe **>
            'Case 3: intLen = 6      ' MDLN
            'Case 4: intLen = 6      ' SOFTREV
            'Case 5: intLen = 5      ' Transaction Max
            'Case 6: intLen = 1      ' Interleave ON/OFF
            Case 3: intLen = 20     ' EqpName
            Case 4: intLen = 20     ' MDLN
            Case 5: intLen = 10     ' SOFTREV
            Case 6: intLen = 5      ' Transaction Max
            Case 7: intLen = 1      ' Interleave ON/OFF
            
            ' <***
        End Select
    Else
        ' HSMS
        Select Case Index
            Case 0: intLen = 21     ' Remote Tcp/Ip:Port
            Case 1: intLen = 21     ' Local Tcp/Ip:Port
            Case 2: intLen = 1      ' A/P
            ' Rep. 2015/10/14 by Y.Tanabe ***>
            'Case 3: intLen = 6      ' MDLN
            'Case 4: intLen = 6      ' SOFTREV
            'Case 5: intLen = 5      ' Transaction Max
            'Case 6: intLen = 1      ' Interleave ON/OFF
            Case 3: intLen = 20     ' EqpName
            Case 4: intLen = 20     ' MDLN
            Case 5: intLen = 10     ' SOFTREV
            Case 6: intLen = 5      ' Transaction Max
            Case 7: intLen = 1      ' Interleave ON/OFF
            ' <***
        End Select
    End If

    If IsLoadForm(dlgKeyBoard) Then
        Call Unload(dlgKeyBoard)
    End If
    
    Call InPutKeyBoard(txtInterface(Index), EnumSetting.INPUTFLAG_TXT, intLen, , , True, Me)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFtxtProtocol_DblClick
' ã@  î\ÅFÉvÉçÉgÉRÉãóÃàÊÉeÉLÉXÉgòAë≈èàóù
' à¯  êîÅFä˘íËíl
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub txtProtocol_DblClick(Index As Integer)

    Dim intLen  As Integer
    
    
    If Not mtypConfig.blnType Then
        ' SECS
        Select Case Index
            Case 0: intLen = 4      ' Device ID
            Case 1: intLen = 5      ' T1
            Case 2: intLen = 5      ' T2
            Case 3: intLen = 6      ' T3
            Case 4: intLen = 6      ' T4
            Case 5: intLen = 8      ' T9
            Case 6: intLen = 2      ' Retry Limit
        End Select
    Else
        ' HSMS
        Select Case Index
            Case 0: intLen = 4      ' Session ID
            Case 1: intLen = 6      ' TCP
            Case 2: intLen = 8      ' TLK
            Case 3: intLen = 6      ' T3
            Case 4: intLen = 6      ' T5
            Case 5: intLen = 6      ' T6
            Case 6: intLen = 6      ' T7
            Case 7: intLen = 6      ' T8
            Case 8: intLen = 8      ' T9
        End Select
    End If

    If IsLoadForm(dlgKeyBoard) Then
        Call Unload(dlgKeyBoard)
    End If
    
    Call InPutKeyBoard(txtProtocol(Index), EnumSetting.INPUTFLAG_TXT, intLen, , , True, Me)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFtxtProtocol_DblClick
' ã@  î\ÅFÉvÉçÉgÉRÉãóÃàÊÉeÉLÉXÉgòAë≈èàóù
' à¯  êîÅFä˘íËíl
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub txtSystem_DblClick(Index As Integer)

    Dim intLen  As Integer
    
    ' HSMS
    Select Case Index
        Case 0: intLen = 5      ' Establish cycle
        Case 1: intLen = 1      ' Time Format
        Case 2: intLen = 1      ' Local/Remote
        Case 3: intLen = 1      ' OffLine/OnLine
        Case 4: intLen = 1      ' Cont/OffLine/Attempt
        ' Rep. 2015/12/08 by Y.Tanabe ***>
        Case 5: intLen = 3      ' Frame ID wdt
        Case 6: intLen = 1      ' Frame ID def
        Case 7: intLen = 3      ' Wafer ID wdt
        Case 8: intLen = 1      ' Wafer ID def
        Case 9: intLen = 3      ' Qr code wdt
        Case 10: intLen = 1     ' Qr code def
        Case 11: intLen = 3     ' AL wdt
        Case 12: intLen = 1     ' AL def
        Case 13: intLen = 3     ' Peel wdt
        Case 14: intLen = 1     ' Peel def
        ' <***
    End Select

    If IsLoadForm(dlgKeyBoard) Then
        Call Unload(dlgKeyBoard)
    End If
    
    Call InPutKeyBoard(txtSystem(Index), EnumSetting.INPUTFLAG_TXT, intLen, , , True, Me)
    
End Sub

' Ins. 2015/11/04 by Y.Tanabe ***>
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFtxtOht_DblClick
' ã@  î\ÅFÉvÉçÉgÉRÉãóÃàÊÉeÉLÉXÉgòAë≈èàóù
' à¯  êîÅFä˘íËíl
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub txtOht_DblClick(Index As Integer)

    Dim intLen  As Integer
    
    Select Case Index
        Case 0: intLen = 3      ' TP1
        Case 1: intLen = 3      ' TP2
        Case 2: intLen = 3      ' TP3
        Case 3: intLen = 3      ' TP4
        Case 4: intLen = 3      ' TP5
        Case 5: intLen = 3      ' TP6
    End Select

    If IsLoadForm(dlgKeyBoard) Then
        Call Unload(dlgKeyBoard)
    End If
    
    Call InPutKeyBoard(txtOht(Index), EnumSetting.INPUTFLAG_TXT, intLen, , , True, Me)
End Sub
' <***
