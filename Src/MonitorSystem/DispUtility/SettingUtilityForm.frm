VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Begin VB.Form SettingUtilityForm 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   1  '固定(実線)
   Caption         =   "Display Design Setting"
   ClientHeight    =   9210
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10050
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Times New Roman"
      Size            =   12
      Charset         =   128
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9210
   ScaleWidth      =   10050
   StartUpPosition =   2  '画面の中央
   Begin TabDlg.SSTab SSTab1 
      Height          =   8400
      Left            =   105
      TabIndex        =   0
      Top             =   700
      Width           =   9825
      _ExtentX        =   17330
      _ExtentY        =   14817
      _Version        =   327681
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      BackColor       =   12632256
      ForeColor       =   4194304
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Display Color Setting"
      TabPicture(0)   =   "SettingUtilityForm.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "ApplyCommand"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "SSFrame2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "SSFrame3"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "SSFrame4"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "SSFrame1"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "SSFrame5"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "DefCommand"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).ControlCount=   7
      TabCaption(1)   =   "Tool Bar Setting"
      TabPicture(1)   =   "SettingUtilityForm.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "lstUseFunc"
      Tab(1).Control(1)=   "lstUnUseFunc"
      Tab(1).Control(2)=   "cmdEdit(0)"
      Tab(1).Control(3)=   "fraBarSetting"
      Tab(1).Control(4)=   "fraDisplayPosition"
      Tab(1).Control(5)=   "cmdEdit(1)"
      Tab(1).Control(6)=   "cmdSave"
      Tab(1).Control(7)=   "cmdUpDown(0)"
      Tab(1).Control(8)=   "cmdUpDown(1)"
      Tab(1).Control(9)=   "lblFuncName(0)"
      Tab(1).Control(10)=   "lblFuncName(1)"
      Tab(1).ControlCount=   11
      Begin VB.ListBox lstUseFunc 
         BeginProperty Font 
            Name            =   "ＭＳ ゴシック"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4380
         Left            =   -70020
         TabIndex        =   67
         Top             =   1050
         Width           =   3405
      End
      Begin VB.ListBox lstUnUseFunc 
         BeginProperty Font 
            Name            =   "ＭＳ ゴシック"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4380
         Left            =   -74835
         TabIndex        =   66
         Top             =   1050
         Width           =   3405
      End
      Begin Threed.SSCommand DefCommand 
         Height          =   465
         Left            =   8250
         TabIndex        =   59
         Top             =   630
         Width           =   1005
         _Version        =   65536
         _ExtentX        =   1773
         _ExtentY        =   820
         _StockProps     =   78
         Caption         =   "&Default"
         Font3D          =   2
      End
      Begin Threed.SSFrame SSFrame5 
         Height          =   960
         Left            =   270
         TabIndex        =   48
         Top             =   7200
         Width           =   5775
         _Version        =   65536
         _ExtentX        =   10186
         _ExtentY        =   1693
         _StockProps     =   14
         Caption         =   "  Select Color Information  "
         ForeColor       =   -2147483635
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Times New Roman"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
         Begin Threed.SSPanel SSPanel1 
            Height          =   330
            Index           =   0
            Left            =   585
            TabIndex        =   55
            Top             =   450
            Width           =   2040
            _Version        =   65536
            _ExtentX        =   3598
            _ExtentY        =   582
            _StockProps     =   15
            Caption         =   "   Before :"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Times New Roman"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Font3D          =   2
            Alignment       =   0
            Begin VB.Label BColorLabel 
               BackColor       =   &H000000FF&
               BorderStyle     =   1  '実線
               Height          =   330
               Left            =   1170
               TabIndex        =   57
               Top             =   0
               Width           =   870
            End
         End
         Begin Threed.SSPanel SSPanel1 
            Height          =   330
            Index           =   1
            Left            =   3150
            TabIndex        =   56
            Top             =   450
            Width           =   2040
            _Version        =   65536
            _ExtentX        =   3598
            _ExtentY        =   582
            _StockProps     =   15
            Caption         =   "     Now :"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Times New Roman"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Font3D          =   2
            Alignment       =   0
            Begin VB.Label NColorLabel 
               BackColor       =   &H00FFFF00&
               BorderStyle     =   1  '実線
               Height          =   330
               Left            =   1170
               TabIndex        =   58
               Top             =   0
               Width           =   870
            End
         End
      End
      Begin Threed.SSFrame SSFrame1 
         Height          =   1455
         Left            =   270
         TabIndex        =   1
         Top             =   495
         Width           =   5775
         _Version        =   65536
         _ExtentX        =   10186
         _ExtentY        =   2566
         _StockProps     =   14
         Caption         =   "  Area  and   Item  Selected  "
         ForeColor       =   8388608
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
         Begin VB.ComboBox ItemKindCombo 
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   2925
            Style           =   2  'ﾄﾞﾛｯﾌﾟﾀﾞｳﾝ ﾘｽﾄ
            TabIndex        =   3
            Top             =   900
            Width           =   2625
         End
         Begin VB.ComboBox AreaKindCombo 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   345
            Left            =   225
            Style           =   2  'ﾄﾞﾛｯﾌﾟﾀﾞｳﾝ ﾘｽﾄ
            TabIndex        =   2
            Top             =   900
            Width           =   2625
         End
         Begin VB.Label Label1 
            Alignment       =   2  '中央揃え
            Appearance      =   0  'ﾌﾗｯﾄ
            BackColor       =   &H00C0FFFF&
            Caption         =   "Setting  Item  Select"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   285
            Index           =   1
            Left            =   2925
            TabIndex        =   5
            Top             =   585
            Width           =   2625
         End
         Begin VB.Label Label1 
            Alignment       =   2  '中央揃え
            BackColor       =   &H00C0FFFF&
            Caption         =   "Setting  Area  Select"
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Index           =   0
            Left            =   225
            TabIndex        =   4
            Top             =   585
            Width           =   2625
         End
      End
      Begin Threed.SSFrame SSFrame4 
         Height          =   5040
         Left            =   270
         TabIndex        =   6
         Top             =   2115
         Width           =   5775
         _Version        =   65536
         _ExtentX        =   10186
         _ExtentY        =   8890
         _StockProps     =   14
         Caption         =   "  Display Image   "
         ForeColor       =   -2147483635
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
         Begin VB.PictureBox ItemPicture 
            Height          =   3660
            Left            =   480
            Picture         =   "SettingUtilityForm.frx":0038
            ScaleHeight     =   240
            ScaleMode       =   3  'ﾋﾟｸｾﾙ
            ScaleWidth      =   321
            TabIndex        =   7
            Top             =   840
            Width           =   4875
         End
      End
      Begin Threed.SSFrame SSFrame3 
         Height          =   3210
         Left            =   6210
         TabIndex        =   8
         Top             =   1125
         Width           =   3435
         _Version        =   65536
         _ExtentX        =   6059
         _ExtentY        =   5662
         _StockProps     =   14
         Caption         =   "  Item Image  "
         ForeColor       =   8388608
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
         Begin VB.PictureBox ImagePicture 
            AutoRedraw      =   -1  'True
            BackColor       =   &H00C0FFFF&
            BeginProperty Font 
               Name            =   "Times New Roman"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2580
            Left            =   405
            ScaleHeight     =   168
            ScaleMode       =   3  'ﾋﾟｸｾﾙ
            ScaleWidth      =   177
            TabIndex        =   9
            Top             =   450
            Width           =   2715
         End
      End
      Begin Threed.SSFrame SSFrame2 
         Height          =   3705
         Left            =   6210
         TabIndex        =   10
         Top             =   4440
         Width           =   3435
         _Version        =   65536
         _ExtentX        =   6059
         _ExtentY        =   6535
         _StockProps     =   14
         Caption         =   " Color Palette "
         ForeColor       =   8388608
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
         Begin VB.Label ColorLabel 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   47
            Left            =   2745
            TabIndex        =   65
            Top             =   3120
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   46
            Left            =   2250
            TabIndex        =   64
            Top             =   3120
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00808080&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   45
            Left            =   1755
            TabIndex        =   63
            Top             =   3120
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00404040&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   44
            Left            =   1260
            TabIndex        =   62
            Top             =   3120
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00000000&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   43
            Left            =   765
            TabIndex        =   61
            Top             =   3120
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00C0C0C0&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   42
            Left            =   270
            TabIndex        =   60
            Top             =   3120
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00FFC0FF&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   41
            Left            =   2745
            TabIndex        =   54
            Top             =   2745
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00FF80FF&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   40
            Left            =   2250
            TabIndex        =   53
            Top             =   2745
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00C000C0&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   39
            Left            =   1755
            TabIndex        =   52
            Top             =   2745
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00800080&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   38
            Left            =   1260
            TabIndex        =   51
            Top             =   2745
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00400040&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   37
            Left            =   765
            TabIndex        =   50
            Top             =   2745
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00FF00FF&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   36
            Left            =   270
            TabIndex        =   49
            Top             =   2745
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00FFC0C0&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   35
            Left            =   2745
            TabIndex        =   46
            Top             =   2385
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00FF8080&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   34
            Left            =   2250
            TabIndex        =   45
            Top             =   2385
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00C00000&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   33
            Left            =   1755
            TabIndex        =   44
            Top             =   2385
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00800000&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   32
            Left            =   1260
            TabIndex        =   43
            Top             =   2385
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00400000&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   31
            Left            =   765
            TabIndex        =   42
            Top             =   2385
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00FF0000&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   30
            Left            =   270
            TabIndex        =   41
            Top             =   2385
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00FFFFC0&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   29
            Left            =   2745
            TabIndex        =   40
            Top             =   2025
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00FFFF80&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   28
            Left            =   2250
            TabIndex        =   39
            Top             =   2025
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00C0C000&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   27
            Left            =   1755
            TabIndex        =   38
            Top             =   2025
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00808000&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   26
            Left            =   1260
            TabIndex        =   37
            Top             =   2025
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00404000&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   25
            Left            =   765
            TabIndex        =   36
            Top             =   2025
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00FFFF00&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   24
            Left            =   270
            TabIndex        =   35
            Top             =   2025
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00C0FFC0&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   23
            Left            =   2745
            TabIndex        =   34
            Top             =   1665
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H0080FF80&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   22
            Left            =   2250
            TabIndex        =   33
            Top             =   1665
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H0000C000&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   21
            Left            =   1755
            TabIndex        =   32
            Top             =   1665
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00008000&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   20
            Left            =   1260
            TabIndex        =   31
            Top             =   1665
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00004000&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   19
            Left            =   765
            TabIndex        =   30
            Top             =   1665
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H0000FF00&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   18
            Left            =   270
            TabIndex        =   29
            Top             =   1665
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   17
            Left            =   2745
            TabIndex        =   28
            Top             =   1305
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H0080FFFF&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   16
            Left            =   2250
            TabIndex        =   27
            Top             =   1305
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H0000C0C0&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   15
            Left            =   1755
            TabIndex        =   26
            Top             =   1305
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00008080&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   14
            Left            =   1260
            TabIndex        =   25
            Top             =   1305
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00004040&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   13
            Left            =   765
            TabIndex        =   24
            Top             =   1305
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H0000FFFF&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   12
            Left            =   270
            TabIndex        =   23
            Top             =   1305
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00C0E0FF&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   11
            Left            =   2745
            TabIndex        =   22
            Top             =   945
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H0080C0FF&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   10
            Left            =   2250
            TabIndex        =   21
            Top             =   945
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H000040C0&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   9
            Left            =   1755
            TabIndex        =   20
            Top             =   945
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00004080&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   8
            Left            =   1260
            TabIndex        =   19
            Top             =   945
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00404080&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   7
            Left            =   765
            TabIndex        =   18
            Top             =   945
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H000000FF&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   6
            Left            =   270
            TabIndex        =   17
            Top             =   945
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00C0C0FF&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   5
            Left            =   2745
            TabIndex        =   16
            Top             =   585
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H008080FF&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   4
            Left            =   2250
            TabIndex        =   15
            Top             =   585
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H000000C0&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   3
            Left            =   1755
            TabIndex        =   14
            Top             =   585
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00000080&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   2
            Left            =   1260
            TabIndex        =   13
            Top             =   585
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H00000040&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   1
            Left            =   765
            TabIndex        =   12
            Top             =   585
            Width           =   465
         End
         Begin VB.Label ColorLabel 
            BackColor       =   &H000000FF&
            BorderStyle     =   1  '実線
            Height          =   330
            Index           =   0
            Left            =   270
            TabIndex        =   11
            Top             =   585
            Width           =   465
         End
      End
      Begin Threed.SSCommand ApplyCommand 
         Height          =   465
         Left            =   6660
         TabIndex        =   47
         Top             =   630
         Width           =   1005
         _Version        =   65536
         _ExtentX        =   1773
         _ExtentY        =   820
         _StockProps     =   78
         Caption         =   "&Apply"
         Font3D          =   2
      End
      Begin Threed.SSCommand cmdEdit 
         Height          =   510
         Index           =   0
         Left            =   -71335
         TabIndex        =   70
         Top             =   2340
         Width           =   1230
         _Version        =   65536
         _ExtentX        =   2170
         _ExtentY        =   900
         _StockProps     =   78
         Caption         =   "&Add→"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "ＭＳ ゴシック"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
      End
      Begin Threed.SSFrame fraBarSetting 
         Height          =   1695
         Left            =   -70020
         TabIndex        =   71
         Top             =   6015
         Width           =   3690
         _Version        =   65536
         _ExtentX        =   6509
         _ExtentY        =   2990
         _StockProps     =   14
         Caption         =   " Speed Bar Option "
         ForeColor       =   8388608
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
         Begin VB.CheckBox chkOption 
            Caption         =   "Display"
            Height          =   255
            Index           =   0
            Left            =   480
            TabIndex        =   73
            Top             =   525
            Width           =   2895
         End
         Begin VB.CheckBox chkOption 
            Caption         =   "Invisible"
            Height          =   255
            Index           =   1
            Left            =   480
            TabIndex        =   72
            Top             =   1125
            Width           =   2895
         End
      End
      Begin Threed.SSFrame fraDisplayPosition 
         Height          =   1695
         Left            =   -74835
         TabIndex        =   74
         Top             =   6015
         Width           =   3690
         _Version        =   65536
         _ExtentX        =   6509
         _ExtentY        =   2990
         _StockProps     =   14
         Caption         =   " Speed Bar Display Position "
         ForeColor       =   8388608
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
         Begin VB.OptionButton optBarPos 
            Caption         =   "Top"
            Height          =   375
            Index           =   0
            Left            =   1545
            TabIndex        =   78
            Top             =   450
            Width           =   975
         End
         Begin VB.OptionButton optBarPos 
            Caption         =   "Bottom"
            Height          =   375
            Index           =   1
            Left            =   1545
            TabIndex        =   77
            Top             =   1170
            Width           =   1215
         End
         Begin VB.OptionButton optBarPos 
            Caption         =   "Left"
            Height          =   375
            Index           =   2
            Left            =   585
            TabIndex        =   76
            Top             =   810
            Width           =   975
         End
         Begin VB.OptionButton optBarPos 
            Caption         =   "Right"
            Height          =   375
            Index           =   3
            Left            =   2385
            TabIndex        =   75
            Top             =   810
            Width           =   975
         End
      End
      Begin Threed.SSCommand cmdEdit 
         Height          =   510
         Index           =   1
         Left            =   -71335
         TabIndex        =   79
         Top             =   3690
         Width           =   1230
         _Version        =   65536
         _ExtentX        =   2170
         _ExtentY        =   900
         _StockProps     =   78
         Caption         =   "←&Del"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "ＭＳ ゴシック"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
      End
      Begin Threed.SSCommand cmdSave 
         Height          =   510
         Left            =   -66525
         TabIndex        =   80
         Top             =   1050
         Width           =   1230
         _Version        =   65536
         _ExtentX        =   2170
         _ExtentY        =   900
         _StockProps     =   78
         Caption         =   "A&pply"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "ＭＳ ゴシック"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
      End
      Begin Threed.SSCommand cmdUpDown 
         Height          =   510
         Index           =   0
         Left            =   -66525
         TabIndex        =   81
         Top             =   3060
         Width           =   1230
         _Version        =   65536
         _ExtentX        =   2170
         _ExtentY        =   900
         _StockProps     =   78
         Caption         =   "&Up"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "ＭＳ ゴシック"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
      End
      Begin Threed.SSCommand cmdUpDown 
         Height          =   510
         Index           =   1
         Left            =   -66525
         TabIndex        =   82
         Top             =   3690
         Width           =   1230
         _Version        =   65536
         _ExtentX        =   2170
         _ExtentY        =   900
         _StockProps     =   78
         Caption         =   "&Down"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "ＭＳ ゴシック"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
      End
      Begin VB.Label lblFuncName 
         Caption         =   "Usable Buttons"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Index           =   0
         Left            =   -74760
         TabIndex        =   69
         Top             =   735
         Width           =   2655
      End
      Begin VB.Label lblFuncName 
         Caption         =   "Buttons of speedbar"
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   375
         Index           =   1
         Left            =   -70020
         TabIndex        =   68
         Top             =   735
         Width           =   3015
      End
   End
   Begin Threed.SSCommand ExitCommand 
      Cancel          =   -1  'True
      Height          =   465
      Left            =   120
      TabIndex        =   83
      Top             =   105
      Width           =   1200
      _Version        =   65536
      _ExtentX        =   2117
      _ExtentY        =   820
      _StockProps     =   78
      Caption         =   "E&XIT"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "ＭＳ ゴシック"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Font3D          =   2
   End
   Begin VB.Menu SelectMenu 
      Caption         =   "Select Area"
      Visible         =   0   'False
      Begin VB.Menu SelectMenuItem 
         Caption         =   "Loader Conveyor"
         Index           =   0
         Visible         =   0   'False
      End
      Begin VB.Menu SelectMenuItem 
         Caption         =   "SMIF Cassette"
         Index           =   1
         Visible         =   0   'False
      End
      Begin VB.Menu SelectMenuItem 
         Caption         =   "BOAT Cassette"
         Index           =   2
         Visible         =   0   'False
      End
      Begin VB.Menu SelectMenuItem 
         Caption         =   "Other Panel"
         Index           =   3
      End
      Begin VB.Menu SelectMenuItem 
         Caption         =   "Chuck Wash"
         Index           =   4
      End
      Begin VB.Menu SelectMenuItem 
         Caption         =   "Delivery Position"
         Index           =   5
      End
   End
   Begin VB.Menu TimeDataMenu 
      Caption         =   "Time Data Area"
      Visible         =   0   'False
      Begin VB.Menu TimeDataMenuItem 
         Caption         =   "Over Time Display"
         Index           =   0
      End
      Begin VB.Menu TimeDataMenuItem 
         Caption         =   "ChemicalChange Display"
         Index           =   1
      End
      Begin VB.Menu TimeDataMenuItem 
         Caption         =   "BathOff Display"
         Index           =   2
      End
      Begin VB.Menu TimeDataMenuItem 
         Caption         =   "AutoAddition Display"
         Index           =   3
      End
   End
   Begin VB.Menu BathDataMenu 
      Caption         =   "Bath Data Area"
      Visible         =   0   'False
      Begin VB.Menu BathDataMenuItem 
         Caption         =   "HalfAuto Display"
         Index           =   0
      End
      Begin VB.Menu BathDataMenuItem 
         Caption         =   "ChemicalChange Display"
         Index           =   1
      End
      Begin VB.Menu BathDataMenuItem 
         Caption         =   "BathOff Display"
         Index           =   2
      End
      Begin VB.Menu BathDataMenuItem 
         Caption         =   "Manual Display"
         Index           =   3
      End
   End
   Begin VB.Menu ArmDataMenu 
      Caption         =   "Arm Data Area"
      Visible         =   0   'False
      Begin VB.Menu ArmDataMenuItem 
         Caption         =   "HalfAuto Display"
         Index           =   0
      End
      Begin VB.Menu ArmDataMenuItem 
         Caption         =   "Manual Display"
         Index           =   1
      End
   End
End
Attribute VB_Name = "SettingUtilityForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ===============================================================================
'
'           LEVEL-8 v2 Monitor System
'                       Setting Utility Form
'
'                       First Revision:1999.10.05 Y.Imoto    (画面カラー設定部分)
'                                      1999.10.05 S.Shiibashi(SpeedBar設定部分)
'
' ===============================================================================
Option Explicit

' <<<<< ｱｶｳﾝﾄ,ﾊﾟｽﾜｰﾄﾞ用 >>>>>
Private Const DEFP_MY_ACFUNCNO = 35                  'ログイン時に使用される機能番号
Private Const DEFP_MY_PWFUNCNO1 = 351
Private Const FUNC_LOGIN = 0
Private Const FUNC_EXEC = 1

' <<<<< 描画時の上下左右の余白 >>>>>
Private Const IMAGE_LEFT_SPACE! = 25
Private Const IMAGE_RIGHT_SPACE! = 25
Private Const IMAGE_TOP_SPACE! = 15
Private Const IMAGE_BOTTOM_SPACE! = 15

' 変更可能色数
Private Const COLOR_KIND_MAX% = 48
'
Private Const FORM_FONT_NAME$ = "ＭＳ ゴシック"
'
Private PointX      As Single    ' 現在ﾏｳｽﾎﾟｲﾝﾀＸ座標
Private PointY      As Single    ' 現在ﾏｳｽﾎﾟｲﾝﾀＹ座標

' ｴﾘｱ指定用座標構造体
Private Type AreaPointType
    AreaSX    As Single
    AreaSY    As Single
    DistanceX As Single
    DistanceY As Single
End Type

Private AreaPoint(1 To SET_AREA_MAX%) As AreaPointType

' 描画ｱｲﾃﾑ情報構造体
Private Type DrawImageType
    StartX     As Single
    StartY     As Single
    EndX       As Single
    EndY       As Single
    DrawHeight As Single
    DrawWidth  As Single
End Type

Private DrawImg(1 To 11) As DrawImageType

' 表示更新などのｴﾘｱ番号保存用
Private AreaNo As Integer
' 表示更新などのｱｲﾃﾑ番号保存用
Private ItemNo As Integer
' ｶﾗｰﾊﾟﾚｯﾄのｲﾝﾃﾞｯｸｽ番号保存用
Private IndexNo As Integer
' 一時記憶用ﾓﾆﾀ背景色
Private MonBackColor As Long
' 作業用設定項目構造体
Private DummyWorkSetItem As SettingItemType
' ｺﾒﾝﾄ用
Private ProcessFlag As Integer
' 場合分けﾌﾗｸﾞ
Private SelectFlag As Integer    ' 0:初期状態
                                 ' 1:確定ﾎﾞﾀﾝ
                                 ' 2:ﾃﾞﾌｫﾙﾄﾎﾞﾀﾝ
                                 
' ------------------------------------------------------------
Private Const LIST_UP% = 0      ' 上
Private Const LIST_DOWN% = 1    ' 下
'
Private Const DRAW_USE% = 0     ' lstUseを描画
Private Const DRAW_UNUSE% = 1   ' lstUnUseを描画
'
Private mblnLoadFlag        As Boolean  ' True:Loadし直す
Private mblnUnLoadFlag      As Boolean  ' True:UnLoadする
Private mblnFuncChgFlag     As Boolean  ' True:表示ボタン変更
Private mblnOptionChgFlag   As Boolean  ' True:Option設定変更
'
Private mintSelectlstIndex_Use      As Integer  ' lstUseで選択していた項目のIndexの番号
Private mintSelectlstIndex_UnUse    As Integer  ' lstUnUseで選択していた項目のIndexの番号
'
Private mSpeedBarCnfg       As SpeedBarConfigType   '
Private mSpeedBarCntl       As SpeedBarControlType
Private mSpeedBarSettingBak As SpeedBarSettingType  ' 初期設定保存用
' ------------------------------------------------------------

' 別のﾌｧﾝｸｼｮﾝと同じように...
' ｱｶｳﾝﾄ,ﾊﾟｽﾜｰﾄﾞ関係
Private WithEvents m_frmPassIn      As frmPasswordInput
Attribute m_frmPassIn.VB_VarHelpID = -1
Private m_hPassIn                   As Integer
' Ins. 2000/07/24 E.Harasawa **
Private WithEvents m_frmLogIn      As frmAccountInput
Attribute m_frmLogIn.VB_VarHelpID = -1
Private m_hLogIn                    As Integer
' **
Private m_intPassMode               As Integer  'FUNC_EXEC:起動時 FUNC_EDIT:編集時
Private m_fAuthState(0 To 1)        As Integer  '認証状態（0:まだ 1:認証中 2:認証済み)
Private m_fEditMode                 As Boolean
Private Enum AuthStateConst
    AUTH_NONE = 0                           '未認証
    AUTH_NOW = 1                            '認証中
    AUTH_FINISHED = 2                       '認証済み
    AUTH_STATUS_EXEC = 0
End Enum

Private Sub MonDisplaySetInitialize()
    
    ' 設定画面の初期化
    
    ' ｴﾘｱ番号、ｱｲﾃﾑ番号の初期設定
    AreaNo% = 1: ItemNo% = 1
    ' 背景色の指定
    MonBackColor& = MonAreaColor.MonitorBackColor&
    
    ' 読み出した設定を取得する
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    ' ｴﾘｱ指定座標の設定
    Call AreaPointSet
    ' ｴﾘｱの種類の設定
    Call AreaKindDisplaySetting
    ' 表示項目の設定
    Call ItemKindDisplaySetting
    ' 凡例ｲﾒｰｼﾞ描画
    Call ImagePictureDraw
    '
End Sub

'編集状態を設定します True:編集モード False:閲覧モード
Private Property Let EditMode(ByVal Mode As Boolean)
    
    Dim I1          As Integer
    Dim L1          As Integer
    Dim L2          As Integer
    Dim intReturn   As Integer
    Dim Ipage       As Integer
    Dim Counter     As Integer
    Dim intRet      As Integer
    Dim blnRet      As Boolean
    Dim Fname       As String
    Dim DefName     As String
    Dim ClearItem() As SettingItemType
    '
    m_fEditMode = Mode
    '
    Select Case m_fEditMode
        Case True                           'EditMode
                Select Case SelectFlag%
                    Case 0
                        '
                    Case 1
                        ' 設定されたﾃﾞｰﾀをﾌｧｲﾙに保存する
                        I1% = MonSetColorDataSave
                        If I1% <> 0 Then
                            ' 保存エラー
                            ' 失敗した場合はﾃﾞﾌｫﾙﾄのﾌｧｲﾙを読込む。
                            ' 画面の更新は行わない。
                            Call AreaColorInitialize
                            Exit Property
                        End If
                    
                        ' ﾓﾆﾀ用構造体に反映する
                        For L1% = 1 To UBound(SetItem)
                            Call GetSettingItemType(L1%, DummyWorkSetItem)
                            For L2% = 1 To DummyWorkSetItem.ItemCount%
                                ' 構造体に格納
                                intReturn% = AreaColorDataSettingInitialize(DummyWorkSetItem.sTitle$, DummyWorkSetItem.SItem$(L2%), DummyWorkSetItem.Sdata$(L2%))
                                '
                            Next L2%
                        Next L1%
            
                        ' 再描画要求
                        Call GetScreenPage(Ipage%)
                        Call ScreenRedraw(Ipage%)
                        Call ScreenRedrawReq
                    Case 2
                        '
                        Counter% = UBound(SetItem)
                        ReDim ClearItem(1 To Counter%) As SettingItemType
                        
                        ' 現在保持している設定色ﾃﾞｰﾀをｸﾘｱする
                        For L1% = 1 To Counter%
                            DummySetItem(L1%) = ClearItem(L1%)
                            SetItem(L1%) = ClearItem(L1%)
                        Next L1%
                        
                        ' 作業用設定ﾌｧｲﾙを削除する
                        Fname$ = SYS_SYSDRIVE$ & SYS_SCRNDIR$ & WORK_FILE_NAME$      ' 作業用設定ﾌｧｲﾙ
                        If Dir(Fname$) <> "" Then
                            Kill Fname$
                        End If
                        
                        ' ﾃﾞﾌｫﾙﾄ設定ﾌｧｲﾙ読み直し
                        DefName$ = SYS_SYSDRIVE$ & SYS_INIDIR$ & DEF_FILE_NAME$  ' ﾃﾞﾌｫﾙﾄ設定ﾌｧｲﾙ
                        I1% = ItemSetFileControl(DefName$)
                        
                        ' <<<<< 設定画面の初期設定 >>>>>
                        Call MonDisplaySetInitialize
                        
                        ' 再描画要求
                        Call GetScreenPage(Ipage%)
                        Call ScreenRedraw(Ipage%)
                        Call ScreenRedrawReq

                    Case 3
                        ' SpeedBar設定保存
                        ' 登録情報保存
                        Call SetSpeedBarControl(mSpeedBarCntl)
                        intRet% = SaveSpeedBarConfig(mSpeedBarCntl.SpeedBarConfig)
                        If intRet% <> 0 Then
                            ' Error
                            If SYS_DEBUGFLAG% = 1 Then
                                MsgBox "SpeedBar Config File Save Error!", vbOKOnly
                            End If
                        End If
                        intRet% = SaveSpeedBarSetting(mSpeedBarCntl.SpeedBarSetting)
                        If intRet% <> 0 Then
                            ' Error
                            If SYS_DEBUGFLAG% = 1 Then
                                MsgBox "SpeedBar Setting File Save Error!", vbOKOnly
                            End If
                        End If
                        '
                        ' 変更した設定を調べてFlagをSetする
                        Call SetFlag
                        '
                        ' SpeedBarの設定を反映させる
                        Call ReflectSetting
                        '
                        mSpeedBarSettingBak = mSpeedBarCntl.SpeedBarSetting ' 設定を保存
                    Case Else
                        '
                End Select
                '
        Case False                          'Not EditMode
    End Select
    
End Property

Private Property Get EditMode() As Boolean

    EditMode = m_fEditMode
    
End Property

'認証ステイタスの取得
Private Property Get AuthState(ByVal Index As Integer) As AuthStateConst

    AuthState = m_fAuthState%(Index)

End Property

'認証ステイタスの設定
Private Property Let AuthState(ByVal Index As Integer, ByVal State As AuthStateConst)

    m_fAuthState(Index) = State

End Property

Public Property Get MyFuncNo(Optional ByVal intNum As Integer = FUNC_LOGIN) As Integer

    Select Case intNum%
        Case FUNC_LOGIN
            MyFuncNo = DEFP_MY_ACFUNCNO
        Case FUNC_EXEC
            MyFuncNo = DEFP_MY_PWFUNCNO1
    End Select
    
End Property

Private Property Get PassMode() As Integer

    PassMode = m_intPassMode

End Property

Private Property Let PassMode(ByVal intmode As Integer)

    m_intPassMode = intmode%

End Property

' Ins. 2000/07/24 E.Harasawa **
Private Sub Form_Unload(Cancel As Integer)
    '
    Dim uAccount        As AccountDataType
    'カレントアカウント情報のクリア
    Call SetCurrentLoginAccount(uAccount)
    ' Ins. 2000/08/12 E.Harasawa **
    Call ReleaseLoginHandle(m_hLogIn%)
    ' **
    '
End Sub
' **

' Ins. 2000/07/24 E.Harasawa **
Private Sub m_frmLogIn_AuthTerminate(intResult As AccountAuthResultConst, strLogin As String, strGroup As String, intFuncs() As Integer)
    '
    Dim uOther      As SystemOtherType
    '
    Call getSystemOtherType(uOther)
    '
    ' Del. 2000/08/12 E.Harasawa **
    'Call Account.ReleaseLoginHandle(m_hLogIn)
    ' **
    Set m_frmLogIn = Nothing
    '
    Me.Enabled = True
    
    If PassMode = FUNC_EXEC Then
        Select Case intResult
            Case PASS_AUTH_NG
                '
                AuthState(AUTH_STATUS_EXEC) = AUTH_NONE
                Me.SetFocus
                '
                EditMode = False
            Case PASS_AUTH_OK, PASS_AUTH_SUPERUSER
                '
                AuthState(AUTH_STATUS_EXEC) = AUTH_FINISHED
                '
                If Not CheckExecuteEnabled(MyFuncNo) Then
                    Unload Me
                    '
                    If uOther.JorE_Flag = 0 Then
                        Call frmMsgBox.ShowMessageBox(, "実行権限が有りません", 5000)
                    Else
                        Call frmMsgBox.ShowMessageBox(, "Do not have a right to Execute", 5000)
                    End If
                    '
                    Exit Sub
                End If
                '
                EditMode = True
            Case Else
        End Select
        '
    End If
    '
End Sub
' **

Private Sub m_frmPassIn_AuthTerminate(intResult As PasswordAuthResultConst)
    
    Call Password.ReleasePassInHandle(m_hPassIn)
    Set m_frmPassIn = Nothing
    
    Me.Enabled = True
    
    If PassMode = FUNC_EXEC Then
        Select Case intResult
            Case PASS_AUTH_NG
                '
                AuthState(AUTH_STATUS_EXEC) = AUTH_NONE
                Me.SetFocus
                '
                EditMode = False
            Case PASS_AUTH_OK, PASS_AUTH_SUPERUSER
                '
                AuthState(AUTH_STATUS_EXEC) = AUTH_FINISHED
                
                EditMode = True
            Case Else
        End Select
        '
    End If
End Sub

Private Sub AreaPointSet()
    ' ｴﾘｱ指定用座標の設定
    ' 現在ｴﾘｱ指定の画面はﾋﾞｯﾄﾏｯﾌﾟなので座標は固定です。
    '
    '開始Ｘ,開始Ｙ,距離Ｘ,距離Ｙ
    '0003  ,0040  ,0042  ,0188  ,Loader Area
    '0048  ,0040  ,0044  ,0059  ,Equip Status Area
    '0020  ,0015  ,0283  ,0020  ,Conveyor Area
    '0094  ,0040  ,0050  ,0059  ,Alarm Area
    '0215  ,0040  ,0057  ,0059  ,Rex Data Area
    '0275  ,0040  ,0042  ,0188  ,Unloader Area
    '0048  ,0101  ,0224  ,0020  ,Arm Area
    '0101  ,0123  ,0171  ,0047  ,Bath Area
    '0101  ,0171  ,0171  ,0057  ,Time Data Area
    '0048  ,0171  ,0050  ,0057  ,Time Kind Area
    '0146  ,0040  ,0067  ,0059  ,Scheduler Data Area
    
    ' Loader
    AreaPoint(1).AreaSX! = 3
    AreaPoint(1).AreaSY! = 40
    AreaPoint(1).DistanceX! = 42
    AreaPoint(1).DistanceY! = 188
    ' Bath
    AreaPoint(2).AreaSX! = 101
    AreaPoint(2).AreaSY! = 123
    AreaPoint(2).DistanceX! = 171
    AreaPoint(2).DistanceY! = 47
    ' Unloader
    AreaPoint(3).AreaSX! = 275
    AreaPoint(3).AreaSY! = 40
    AreaPoint(3).DistanceX! = 42
    AreaPoint(3).DistanceY! = 188
    ' Conveyor
    AreaPoint(4).AreaSX! = 20
    AreaPoint(4).AreaSY! = 15
    AreaPoint(4).DistanceX! = 283
    AreaPoint(4).DistanceY! = 20
    ' Arm
    AreaPoint(5).AreaSX! = 48
    AreaPoint(5).AreaSY! = 101
    AreaPoint(5).DistanceX! = 224
    AreaPoint(5).DistanceY! = 20
    ' Equipment Status
    AreaPoint(6).AreaSX! = 48
    AreaPoint(6).AreaSY! = 40
    AreaPoint(6).DistanceX! = 44
    AreaPoint(6).DistanceY! = 59
    ' Alarm Display
    AreaPoint(7).AreaSX! = 94
    AreaPoint(7).AreaSY! = 40
    AreaPoint(7).DistanceX! = 50
    AreaPoint(7).DistanceY! = 59
    ' Rex Data
    AreaPoint(8).AreaSX! = 215
    AreaPoint(8).AreaSY! = 40
    AreaPoint(8).DistanceX! = 57
    AreaPoint(8).DistanceY! = 59
    ' Time Kind
    AreaPoint(9).AreaSX! = 48
    AreaPoint(9).AreaSY! = 171
    AreaPoint(9).DistanceX! = 50
    AreaPoint(9).DistanceY! = 57
    ' Time Data
    AreaPoint(10).AreaSX! = 101
    AreaPoint(10).AreaSY! = 171
    AreaPoint(10).DistanceX! = 171
    AreaPoint(10).DistanceY! = 57
    ' Scheduler Data
    AreaPoint(11).AreaSX! = 146
    AreaPoint(11).AreaSY! = 40
    AreaPoint(11).DistanceX! = 67
    AreaPoint(11).DistanceY! = 59
    '
End Sub

'
' ｲﾒｰｼﾞ画面の描画を行う
'
Private Sub ImagePictureDraw()
    
    Select Case AreaNo%
        Case MAIN_AREA_NO%:                Call ImagePictureDraw_Main
        Case LOADER_AREA_NO%:              Call ImagePictureDraw_Loader
        Case UNLOADER_AREA_NO%:            Call ImagePictureDraw_Unloader
        Case CONVEYER_AREA_NO%:            Call ImagePictureDraw_Conveyor
        Case LDCONV_AREA_NO%:              Call ImagePictureDraw_LdConv
        Case SMIF_AREA_NO%:                Call ImagePictureDraw_Smif
        Case BOAT_AREA_NO%:                Call ImagePictureDraw_Boat
        Case BATH_AREA_NO%:                Call ImagePictureDraw_Bath
        Case ARM_AREA_NO%:                 Call ImagePictureDraw_Arm
        Case EQ_STATUS_AREA_NO%:           Call ImagePictureDraw_EqStatus
        Case ALARM_DISP_AREA_NO%:          Call ImagePictureDraw_Alarm
        Case REX_DATA_DISP_AREA_NO%:       Call ImagePictureDraw_RexData
        Case TIME_DATA_KIND_DISP_AREA_NO%: Call ImagePictureDraw_TimeKind
        Case TIME_DATA_DISP_AREA_NO%:      Call ImagePictureDraw_TimeData
        Case OTHER_AREA_NO%:               Call ImagePictureDraw_OtherPanel
        Case CHUCKWASH_AREA_NO%:           Call ImagePictureDraw_ChuckWash
        Case SCHEDULER_AREA_NO%:           Call ImagePictureDraw_Scheduler
        Case DELIVERY_AREA_NO%:            Call ImagePictureDraw_Delivery
    End Select
    
    ' <<<<< ﾌｫﾝﾄｻｲｽﾞを元に戻す >>>>>
    Me.ImagePicture.Font = "Times New Roman"
    Me.ImagePicture.FontSize = 9
    
End Sub

Private Sub ImagePictureDraw_Main()
    
    Dim DrawCounter As Integer

    DrawCounter% = DrawCounter + 1
    MonBackColor& = DummyWorkSetItem.Sdata$(DrawCounter%)
    Me.ImagePicture.BackColor = MonBackColor&

End Sub

Private Sub ImagePictureDraw_ChuckWash()
    
    ' C/Cの描画
    
    Dim DX          As Single
    Dim DY          As Single
    Dim SsX         As Single
    Dim SsY         As Single
    Dim SeX         As Single
    Dim SeY         As Single
    Dim WidthX      As Single
    Dim HeightY     As Single
    Dim lp1         As Integer
    Dim CItem       As Integer
    Dim DrawCounter As Integer
    Dim ItemCounter As Integer
    Dim DrawColor1  As Long
    Dim DrawColor2  As Long
    Dim DispMes     As String
    
    ' 描画ｲﾒｰｼﾞの初期化
    Me.ImagePicture.Cls
    
    ' 背景色の設定
    Me.ImagePicture.BackColor = MonBackColor&
    
    ' 開始点、終了点より描画サイズを決定
    SsX! = IMAGE_LEFT_SPACE!
    SsY! = IMAGE_TOP_SPACE!
    SeX! = ImagePicture.ScaleWidth - IMAGE_RIGHT_SPACE!
    SeY! = ImagePicture.ScaleHeight - IMAGE_BOTTOM_SPACE!
    DX! = SeX! - SsX!    ' 全体の描画ｻｲｽﾞＸ
    DY! = SeY! - SsY!    ' 全体の描画ｻｲｽﾞＹ
    
    ' 設定項目情報を取得
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    ' 描画する項目数を取得
    CItem% = DummyWorkSetItem.ItemCount%
    
    DrawCounter% = 0: ItemCounter% = 0: DispMes$ = ""
    '
    ' Position Name Disp Area
    DrawCounter% = DrawCounter% + 1
    ItemCounter% = ItemCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DY! \ 3
    DrawImg(DrawCounter%).StartX! = SsX!
    DrawImg(DrawCounter%).StartY! = SsY!
    DrawImg(DrawCounter%).EndX! = SeX!
    DrawImg(DrawCounter%).EndY! = SsY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    ' 描画
    GoSub ImagePictureDraw_AreaKindPictureDraw
    
    ' Text表示場所の指定
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DrawImg(DrawCounter% - 1).DrawHeight! \ 4
    DrawImg(DrawCounter%).StartX! = DrawImg(DrawCounter% - 1).StartX! + 10
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter% - 1).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + (DrawImg(DrawCounter%).DrawHeight! * 2)
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    
    ' Position Name
    ' ﾃｷｽﾄ書き込み
    ItemCounter% = ItemCounter% + 1
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 25
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY!
    Me.ImagePicture.FontSize = 24
    DispMes$ = "C/C"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw

    ' Position Disp Area
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).StartX! = SsX!
    DrawImg(DrawCounter%).StartY! = SsY! + DrawImg(1).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX!
    DrawImg(DrawCounter%).EndY! = SeY!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    ' 描画
    GoSub ImagePictureDraw_AreaKindPictureDraw
    
    Me.ImagePicture.FontSize = 12
    
    Exit Sub
    
' <<<<< Picture Draw >>>>>
ImagePictureDraw_AreaKindPictureDraw:
    ' ｲﾒｰｼﾞ描画
    Me.ImagePicture.DrawMode = vbCopyPen
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), DrawColor1&, BF
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), &H0, B
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw (Position Data用) >>>>>
ImagePictureDraw_AreaKindTextDraw2:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawColor1& = &H0
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw3:
    ' ﾃｷｽﾄ書き込み
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
    DrawCounter% = DrawCounter% + 1
Return

End Sub

Private Sub ImagePictureDraw_Loader()

    Dim DX          As Single
    Dim DY          As Single
    Dim SsX         As Single
    Dim SsY         As Single
    Dim SeX         As Single
    Dim SeY         As Single
    Dim WidthX      As Single
    Dim HeightY     As Single
    Dim lp1         As Integer
    Dim CItem       As Integer
    Dim DrawCounter As Integer
    Dim ItemCounter As Integer
    Dim DrawColor1  As Long
    Dim DrawColor2  As Long
    Dim DispMes     As String
    
    ' 描画ｲﾒｰｼﾞの初期化
    Me.ImagePicture.Cls
    
    ' 背景色の設定
    Me.ImagePicture.BackColor = MonBackColor&
    
    ' 開始点、終了点より描画サイズを決定
    SsX! = IMAGE_LEFT_SPACE!
    SsY! = IMAGE_TOP_SPACE!
    SeX! = ImagePicture.ScaleWidth - IMAGE_RIGHT_SPACE!
    SeY! = ImagePicture.ScaleHeight - IMAGE_BOTTOM_SPACE!
    DX! = SeX! - SsX!    ' 全体の描画ｻｲｽﾞＸ
    DY! = SeY! - SsY!    ' 全体の描画ｻｲｽﾞＹ
    
    ' 設定項目情報を取得
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    ' 描画する項目数を取得
    CItem% = DummyWorkSetItem.ItemCount%
    
    DrawCounter% = 0: ItemCounter% = 0: DispMes$ = ""
    '
    ' Position Name Disp Area
    DrawCounter% = DrawCounter% + 1
    ItemCounter% = ItemCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DY! \ 3
    DrawImg(DrawCounter%).StartX! = SsX!
    DrawImg(DrawCounter%).StartY! = SsY!
    DrawImg(DrawCounter%).EndX! = SeX!
    DrawImg(DrawCounter%).EndY! = SsY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    ' 描画
    GoSub ImagePictureDraw_AreaKindPictureDraw
    
    ' Text表示場所の指定
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DrawImg(DrawCounter% - 1).DrawHeight! \ 4
    DrawImg(DrawCounter%).StartX! = DrawImg(DrawCounter% - 1).StartX! + 10
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter% - 1).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + (DrawImg(DrawCounter%).DrawHeight! * 2)
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    
    ' Position Name
    ' ﾃｷｽﾄ書き込み
    ItemCounter% = ItemCounter% + 1
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 7
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 3
    Me.ImagePicture.FontSize = 12
    DispMes$ = "Position Name"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw

    ' Position Disp Area
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).StartX! = SsX!
    DrawImg(DrawCounter%).StartY! = SsY! + DrawImg(1).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX!
    DrawImg(DrawCounter%).EndY! = SeY!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    ' 描画
    GoSub ImagePictureDraw_AreaKindPictureDraw
    
    ' Text表示場所の指定
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = (SeY! - (SsY! + DrawImg(1).DrawHeight!)) \ 4
    DrawImg(DrawCounter%).StartX! = DrawImg(DrawCounter% - 1).StartX! + 10
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter% - 1).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + (DrawImg(DrawCounter%).DrawHeight! * 2)
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    
    ' ﾃｷｽﾄ書き込み
    ItemCounter% = ItemCounter% + 1
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawCounter% = DrawCounter% + 1
    DispMes$ = "Position Data"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    '
    Exit Sub
    
' <<<<< Picture Draw >>>>>
ImagePictureDraw_AreaKindPictureDraw:
    ' ｲﾒｰｼﾞ描画
    Me.ImagePicture.DrawMode = vbCopyPen
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), DrawColor1&, BF
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), &H0, B
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw (Position Data用) >>>>>
ImagePictureDraw_AreaKindTextDraw2:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawColor1& = &H0
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw3:
    ' ﾃｷｽﾄ書き込み
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
    DrawCounter% = DrawCounter% + 1
Return

End Sub

Private Sub ImagePictureDraw_Bath()

    Dim DX          As Single
    Dim DY          As Single
    Dim SsX         As Single
    Dim SsY         As Single
    Dim SeX         As Single
    Dim SeY         As Single
    Dim WidthX      As Single
    Dim HeightY     As Single
    Dim lp1         As Integer
    Dim CItem       As Integer
    Dim DrawCounter As Integer
    Dim ItemCounter As Integer
    Dim DrawColor1  As Long
    Dim DrawColor2  As Long
    Dim DispMes     As String
    Dim strfuncMes  As String
    
    ' 描画ｲﾒｰｼﾞの初期化
    Me.ImagePicture.Cls
    
    ' 背景色の設定
    Me.ImagePicture.BackColor = MonBackColor&
    
    ' 開始点、終了点より描画サイズを決定
    SsX! = IMAGE_LEFT_SPACE!
    SsY! = IMAGE_TOP_SPACE!
    SeX! = ImagePicture.ScaleWidth - IMAGE_RIGHT_SPACE!
    SeY! = ImagePicture.ScaleHeight - IMAGE_BOTTOM_SPACE!
    DX! = SeX! - SsX!    ' 全体の描画ｻｲｽﾞＸ
    DY! = SeY! - SsY!    ' 全体の描画ｻｲｽﾞＹ
    
    ' 設定項目情報を取得
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    ' 描画する項目数を取得
    CItem% = DummyWorkSetItem.ItemCount%
    
    DrawCounter% = 0: ItemCounter% = 0: DispMes$ = ""
            
    ' Position Name Disp Area
    DrawCounter% = DrawCounter% + 1
    ItemCounter% = ItemCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DY! \ 3
    DrawImg(DrawCounter%).StartX! = SsX!
    DrawImg(DrawCounter%).StartY! = SsY!
    DrawImg(DrawCounter%).EndX! = SeX!
    DrawImg(DrawCounter%).EndY! = SsY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    ' 描画
    GoSub ImagePictureDraw_AreaKindPictureDraw
    
    ' Text表示場所の指定
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DrawImg(DrawCounter% - 1).DrawHeight! \ 4
    DrawImg(DrawCounter%).StartX! = DrawImg(DrawCounter% - 1).StartX! + 10
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter% - 1).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + (DrawImg(DrawCounter%).DrawHeight! * 2)
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    
    ' Position Name
    ' ﾃｷｽﾄ書き込み
    ItemCounter% = ItemCounter% + 1
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 7
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 3
    Me.ImagePicture.FontSize = 12
    DispMes$ = "Position Name"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    '
    ' Rep. 2000/06/10 by H.Tozawa ***
    ' 表示の種類によって画面を変更する
    strfuncMes$ = DummyWorkSetItem.SItem$(ItemNo%)
    If strfuncMes$ = "HalfAutoDisplay" _
    Or strfuncMes$ = "ChemicalChangeDisplay" _
    Or strfuncMes$ = "BathOffDisplay" _
    Or strfuncMes$ = "ManualDisplay" Then
        
        ItemCounter% = ItemNo%
        
        ' Position Disp Area
        DrawCounter% = DrawCounter% + 1
        DrawImg(DrawCounter%).StartX! = SsX!
        DrawImg(DrawCounter%).StartY! = SsY! + DrawImg(1).DrawHeight!
        DrawImg(DrawCounter%).EndX! = SeX!
        DrawImg(DrawCounter%).EndY! = SeY!
        DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
        ' 描画
        GoSub ImagePictureDraw_AreaKindPictureDraw
    Else
    ' ***
        ' Position Disp Area
        ItemCounter% = ItemCounter% + 1
        DrawCounter% = DrawCounter% + 1
        DrawImg(DrawCounter%).StartX! = SsX!
        DrawImg(DrawCounter%).StartY! = SsY! + DrawImg(1).DrawHeight!
        DrawImg(DrawCounter%).EndX! = SeX!
        DrawImg(DrawCounter%).EndY! = SeY!
        DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
        ' 描画
        GoSub ImagePictureDraw_AreaKindPictureDraw
        
        ' Text表示場所の指定
        DrawCounter% = DrawCounter% + 1
        DrawImg(DrawCounter%).DrawHeight! = (SeY! - (SsY! + DrawImg(1).DrawHeight!)) \ 4
        DrawImg(DrawCounter%).StartX! = DrawImg(DrawCounter% - 1).StartX! + 10
        DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter% - 1).StartY! + DrawImg(DrawCounter%).DrawHeight!
        DrawImg(DrawCounter%).EndX! = SeX! - 10
        DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + (DrawImg(DrawCounter%).DrawHeight! * 2)
        DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
        
        ' ﾃｷｽﾄ書き込み
        ItemCounter% = ItemCounter% + 1
        Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
        Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
        DrawCounter% = DrawCounter% + 1
        DispMes$ = "Position Data"
        DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
        GoSub ImagePictureDraw_AreaKindTextDraw
        '
    End If
    '
    Exit Sub
    
' <<<<< Picture Draw >>>>>
ImagePictureDraw_AreaKindPictureDraw:
    ' ｲﾒｰｼﾞ描画
    Me.ImagePicture.DrawMode = vbCopyPen
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), DrawColor1&, BF
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), &H0, B
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw (Position Data用) >>>>>
ImagePictureDraw_AreaKindTextDraw2:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawColor1& = &H0
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw3:
    ' ﾃｷｽﾄ書き込み
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
    DrawCounter% = DrawCounter% + 1
Return

End Sub

Private Sub ImagePictureDraw_Unloader()

    Dim DX          As Single
    Dim DY          As Single
    Dim SsX         As Single
    Dim SsY         As Single
    Dim SeX         As Single
    Dim SeY         As Single
    Dim WidthX      As Single
    Dim HeightY     As Single
    Dim lp1         As Integer
    Dim CItem       As Integer
    Dim DrawCounter As Integer
    Dim ItemCounter As Integer
    Dim DrawColor1  As Long
    Dim DrawColor2  As Long
    Dim DispMes     As String
    
    ' 描画ｲﾒｰｼﾞの初期化
    Me.ImagePicture.Cls
    
    ' 背景色の設定
    Me.ImagePicture.BackColor = MonBackColor&
    
    ' 開始点、終了点より描画サイズを決定
    SsX! = IMAGE_LEFT_SPACE!
    SsY! = IMAGE_TOP_SPACE!
    SeX! = ImagePicture.ScaleWidth - IMAGE_RIGHT_SPACE!
    SeY! = ImagePicture.ScaleHeight - IMAGE_BOTTOM_SPACE!
    DX! = SeX! - SsX!    ' 全体の描画ｻｲｽﾞＸ
    DY! = SeY! - SsY!    ' 全体の描画ｻｲｽﾞＹ
    
    ' 設定項目情報を取得
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    ' 描画する項目数を取得
    CItem% = DummyWorkSetItem.ItemCount%
    
    DrawCounter% = 0: ItemCounter% = 0: DispMes$ = ""
    '
    ' Position Name Disp Area
    DrawCounter% = DrawCounter% + 1
    ItemCounter% = ItemCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DY! \ 3
    DrawImg(DrawCounter%).StartX! = SsX!
    DrawImg(DrawCounter%).StartY! = SsY!
    DrawImg(DrawCounter%).EndX! = SeX!
    DrawImg(DrawCounter%).EndY! = SsY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    ' 描画
    GoSub ImagePictureDraw_AreaKindPictureDraw
    
    ' Text表示場所の指定
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DrawImg(DrawCounter% - 1).DrawHeight! \ 4
    DrawImg(DrawCounter%).StartX! = DrawImg(DrawCounter% - 1).StartX! + 10
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter% - 1).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + (DrawImg(DrawCounter%).DrawHeight! * 2)
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    
    ' Position Name
    ' ﾃｷｽﾄ書き込み
    ItemCounter% = ItemCounter% + 1
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 7
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 3
    Me.ImagePicture.FontSize = 12
    DispMes$ = "Position Name"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw

    ' Position Disp Area
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).StartX! = SsX!
    DrawImg(DrawCounter%).StartY! = SsY! + DrawImg(1).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX!
    DrawImg(DrawCounter%).EndY! = SeY!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    ' 描画
    GoSub ImagePictureDraw_AreaKindPictureDraw
    
    ' Text表示場所の指定
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = (SeY! - (SsY! + DrawImg(1).DrawHeight!)) \ 4
    DrawImg(DrawCounter%).StartX! = DrawImg(DrawCounter% - 1).StartX! + 10
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter% - 1).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + (DrawImg(DrawCounter%).DrawHeight! * 2)
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    
    ' ﾃｷｽﾄ書き込み
    ItemCounter% = ItemCounter% + 1
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawCounter% = DrawCounter% + 1
    DispMes$ = "Position Data"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    '
    Exit Sub
    
' <<<<< Picture Draw >>>>>
ImagePictureDraw_AreaKindPictureDraw:
    ' ｲﾒｰｼﾞ描画
    Me.ImagePicture.DrawMode = vbCopyPen
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), DrawColor1&, BF
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), &H0, B
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw (Position Data用) >>>>>
ImagePictureDraw_AreaKindTextDraw2:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawColor1& = &H0
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw3:
    ' ﾃｷｽﾄ書き込み
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
    DrawCounter% = DrawCounter% + 1
Return


End Sub

Private Sub ImagePictureDraw_Conveyor()

    Dim DX          As Single
    Dim DY          As Single
    Dim SsX         As Single
    Dim SsY         As Single
    Dim SeX         As Single
    Dim SeY         As Single
    Dim WidthX      As Single
    Dim HeightY     As Single
    Dim lp1         As Integer
    Dim CItem       As Integer
    Dim DrawCounter As Integer
    Dim ItemCounter As Integer
    Dim DrawColor1  As Long
    Dim DrawColor2  As Long
    Dim DispMes     As String
    
    ' 描画ｲﾒｰｼﾞの初期化
    Me.ImagePicture.Cls
    
    ' 背景色の設定
    Me.ImagePicture.BackColor = MonBackColor&
    
    ' 開始点、終了点より描画サイズを決定
    SsX! = IMAGE_LEFT_SPACE!
    SsY! = IMAGE_TOP_SPACE!
    SeX! = ImagePicture.ScaleWidth - IMAGE_RIGHT_SPACE!
    SeY! = ImagePicture.ScaleHeight - IMAGE_BOTTOM_SPACE!
    DX! = SeX! - SsX!    ' 全体の描画ｻｲｽﾞＸ
    DY! = SeY! - SsY!    ' 全体の描画ｻｲｽﾞＹ
    
    ' 設定項目情報を取得
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    ' 描画する項目数を取得
    CItem% = DummyWorkSetItem.ItemCount%
    
    DrawCounter% = 0: ItemCounter% = 0: DispMes$ = ""
    '
    ' Position Name Disp Area
    DrawCounter% = DrawCounter% + 1
    ItemCounter% = ItemCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DY! \ 3
    DrawImg(DrawCounter%).StartX! = SsX!
    DrawImg(DrawCounter%).StartY! = SsY!
    DrawImg(DrawCounter%).EndX! = SeX!
    DrawImg(DrawCounter%).EndY! = SsY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    ' 描画
    GoSub ImagePictureDraw_AreaKindPictureDraw
    
    ' Text表示場所の指定
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DrawImg(DrawCounter% - 1).DrawHeight! \ 4
    DrawImg(DrawCounter%).StartX! = DrawImg(DrawCounter% - 1).StartX! + 10
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter% - 1).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + (DrawImg(DrawCounter%).DrawHeight! * 2)
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    
    ' Position Name
    ' ﾃｷｽﾄ書き込み
    ItemCounter% = ItemCounter% + 1
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 7
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 3
    Me.ImagePicture.FontSize = 12
    DispMes$ = "Position Name"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw

    ' Position Disp Area
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).StartX! = SsX!
    DrawImg(DrawCounter%).StartY! = SsY! + DrawImg(1).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX!
    DrawImg(DrawCounter%).EndY! = SeY!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    ' 描画
    GoSub ImagePictureDraw_AreaKindPictureDraw
    
    ' Text表示場所の指定
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = (SeY! - (SsY! + DrawImg(1).DrawHeight!)) \ 4
    DrawImg(DrawCounter%).StartX! = DrawImg(DrawCounter% - 1).StartX! + 10
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter% - 1).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + (DrawImg(DrawCounter%).DrawHeight! * 2)
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    
    ' ﾃｷｽﾄ書き込み
    ItemCounter% = ItemCounter% + 1
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawCounter% = DrawCounter% + 1
    DispMes$ = "Position Data"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    '
    Exit Sub
    
' <<<<< Picture Draw >>>>>
ImagePictureDraw_AreaKindPictureDraw:
    ' ｲﾒｰｼﾞ描画
    Me.ImagePicture.DrawMode = vbCopyPen
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), DrawColor1&, BF
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), &H0, B
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw (Position Data用) >>>>>
ImagePictureDraw_AreaKindTextDraw2:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawColor1& = &H0
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw3:
    ' ﾃｷｽﾄ書き込み
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
    DrawCounter% = DrawCounter% + 1
Return

End Sub

Private Sub ImagePictureDraw_Arm()

    Dim DX          As Single
    Dim DY          As Single
    Dim SsX         As Single
    Dim SsY         As Single
    Dim SeX         As Single
    Dim SeY         As Single
    Dim WidthX      As Single
    Dim HeightY     As Single
    Dim lp1         As Integer
    Dim CItem       As Integer
    Dim DrawCounter As Integer
    Dim ItemCounter As Integer
    Dim DrawColor1  As Long
    Dim DrawColor2  As Long
    Dim DispMes     As String
    
    ' 描画ｲﾒｰｼﾞの初期化
    Me.ImagePicture.Cls
    
    ' 開始点、終了点より描画サイズを決定
    SsX! = IMAGE_LEFT_SPACE!
    SsY! = IMAGE_TOP_SPACE!
    SeX! = ImagePicture.ScaleWidth - IMAGE_RIGHT_SPACE!
    SeY! = ImagePicture.ScaleHeight - IMAGE_BOTTOM_SPACE!
    DX! = SeX! - SsX!    ' 全体の描画ｻｲｽﾞＸ
    DY! = SeY! - SsY!    ' 全体の描画ｻｲｽﾞＹ
    
    ' 設定項目情報を取得
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    ' 描画する項目数を取得
    CItem% = DummyWorkSetItem.ItemCount%
    
    DrawCounter% = 0: ItemCounter% = 0: DispMes$ = ""
    '
    ' Arm Move Area
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter + 1
    DrawImg(DrawCounter%).DrawHeight! = (Me.ImagePicture.ScaleHeight \ 7) * 5
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth
    DrawImg(DrawCounter%).StartX! = -2
    DrawImg(DrawCounter%).StartY! = Me.ImagePicture.ScaleHeight \ 7
    DrawImg(DrawCounter%).EndX! = Me.ImagePicture.Left + Me.ImagePicture.ScaleWidth
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    ' 描画
    GoSub ImagePictureDraw_AreaKindPictureDraw
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), &HFFFFFF, B
    
    ' Arm Stop Area
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DrawImg(DrawCounter% - 1).DrawHeight - (DrawImg(DrawCounter% - 1).DrawHeight! \ 7) * 2
    DrawImg(DrawCounter%).DrawWidth! = DrawImg(DrawCounter% - 1).DrawWidth - (DrawImg(DrawCounter% - 1).DrawWidth! \ 5) * 2
    DrawImg(DrawCounter%).StartX! = DrawImg(DrawCounter% - 1).DrawWidth! \ 5
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter% - 1).StartY! + (DrawImg(DrawCounter% - 1).DrawHeight \ 7)
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth!
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    
    ' Arm 描画
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter% - 1).StartX! + 20
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter% - 1).StartY! + 13
    Me.ImagePicture.Font = "ＭＳ ゴシック"
    Me.ImagePicture.FontSize = 48
    DispMes$ = ""
    ' Rep. 2000/06/10 by H.Tozawa ***
'    If DummyWorkSetItem.SItem$(ItemNo%) = "ArmHalf" Then
'        ItemCounter% = ItemCounter% + 1
'    ' Ins. 2000/06/03 E.Harasawa **
'    ElseIf DummyWorkSetItem.SItem$(ItemNo%) = "ManualDisplay" Then
'        ItemCounter% = 4
'    ' **
'    End If
    If DummyWorkSetItem.SItem$(ItemNo%) = "ArmColor" _
    Or DummyWorkSetItem.SItem$(ItemNo%) = "ArmHalf" _
    Or DummyWorkSetItem.SItem$(ItemNo%) = "ManualDisplay" Then
         ItemCounter% = ItemNo%
    End If
    ' ***
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    Me.ImagePicture.Font = "Times New Roman"
    Me.ImagePicture.FontSize = 8
    '
    Exit Sub
    
' <<<<< Picture Draw >>>>>
ImagePictureDraw_AreaKindPictureDraw:
    ' ｲﾒｰｼﾞ描画
    Me.ImagePicture.DrawMode = vbCopyPen
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), DrawColor1&, BF
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), &H0, B
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw (Position Data用) >>>>>
ImagePictureDraw_AreaKindTextDraw2:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawColor1& = &H0
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw3:
    ' ﾃｷｽﾄ書き込み
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
    DrawCounter% = DrawCounter% + 1
Return

End Sub

Private Sub ImagePictureDraw_EqStatus()

    Dim DX          As Single
    Dim DY          As Single
    Dim SsX         As Single
    Dim SsY         As Single
    Dim SeX         As Single
    Dim SeY         As Single
    Dim WidthX      As Single
    Dim HeightY     As Single
    Dim lp1         As Integer
    Dim CItem       As Integer
    Dim DrawCounter As Integer
    Dim ItemCounter As Integer
    Dim DrawColor1  As Long
    Dim DrawColor2  As Long
    Dim DispMes     As String
    
    ' 描画ｲﾒｰｼﾞの初期化
    Me.ImagePicture.Cls
    
    ' 開始点、終了点より描画サイズを決定
    SsX! = IMAGE_LEFT_SPACE!
    SsY! = IMAGE_TOP_SPACE!
    SeX! = ImagePicture.ScaleWidth - IMAGE_RIGHT_SPACE!
    SeY! = ImagePicture.ScaleHeight - IMAGE_BOTTOM_SPACE!
    DX! = SeX! - SsX!    ' 全体の描画ｻｲｽﾞＸ
    DY! = SeY! - SsY!    ' 全体の描画ｻｲｽﾞＹ
    
    ' 設定項目情報を取得
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    ' 描画する項目数を取得
    CItem% = DummyWorkSetItem.ItemCount%
    
    DrawCounter% = 0: ItemCounter% = 0: DispMes$ = ""
    '
    ' Equipment Status Panel
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter + 1
    DrawImg(DrawCounter%).DrawHeight! = Me.ImagePicture.ScaleHeight
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth
    DrawImg(DrawCounter%).StartX! = 0
    DrawImg(DrawCounter%).StartY! = 0
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth!
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindPictureDraw
    
    ' Text表示場所の指定
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = Me.ImagePicture.ScaleHeight \ 5
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth
    DrawImg(DrawCounter%).StartX! = 5
    DrawImg(DrawCounter%).StartY! = 1
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(1)
     
     ' Titleﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 25
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 10
    Me.ImagePicture.FontSize = 16
    DispMes$ = "Status Title"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    '
    '
    ' Text表示場所の指定
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = Me.ImagePicture.ScaleHeight \ 5
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth
    DrawImg(DrawCounter%).StartX! = 5
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(1)
     
     ' Titleﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 25
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 10
    Me.ImagePicture.FontSize = 16
    DispMes$ = "Status Kind"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    '
    ' Text表示場所の指定
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = Me.ImagePicture.ScaleHeight \ 5
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth
    DrawImg(DrawCounter%).StartX! = 5
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter%).DrawHeight! * 2
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(1)
     
    ' Dataﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 25
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 10
    DispMes$ = "Status Value"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    
    ' Text表示場所の指定
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = Me.ImagePicture.ScaleHeight \ 5
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth
    DrawImg(DrawCounter%).StartX! = 5
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter%).DrawHeight! * 3
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(1)
     
    ' Dataﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 20
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 10
    DispMes$ = "Special Value"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    
    Me.ImagePicture.FontSize = 9
    
    Exit Sub
    
' <<<<< Picture Draw >>>>>
ImagePictureDraw_AreaKindPictureDraw:
    ' ｲﾒｰｼﾞ描画
    Me.ImagePicture.DrawMode = vbCopyPen
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), DrawColor1&, BF
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), &H0, B
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw (Position Data用) >>>>>
ImagePictureDraw_AreaKindTextDraw2:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawColor1& = &H0
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw3:
    ' ﾃｷｽﾄ書き込み
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
    DrawCounter% = DrawCounter% + 1
Return

End Sub

Private Sub ImagePictureDraw_Alarm()

    Dim DX          As Single
    Dim DY          As Single
    Dim SsX         As Single
    Dim SsY         As Single
    Dim SeX         As Single
    Dim SeY         As Single
    Dim WidthX      As Single
    Dim HeightY     As Single
    Dim lp1         As Integer
    Dim CItem       As Integer
    Dim DrawCounter As Integer
    Dim ItemCounter As Integer
    Dim DrawColor1  As Long
    Dim DrawColor2  As Long
    Dim DispMes     As String
    
    ' 描画ｲﾒｰｼﾞの初期化
    Me.ImagePicture.Cls
    
    ' 開始点、終了点より描画サイズを決定
    SsX! = IMAGE_LEFT_SPACE!
    SsY! = IMAGE_TOP_SPACE!
    SeX! = ImagePicture.ScaleWidth - IMAGE_RIGHT_SPACE!
    SeY! = ImagePicture.ScaleHeight - IMAGE_BOTTOM_SPACE!
    DX! = SeX! - SsX!    ' 全体の描画ｻｲｽﾞＸ
    DY! = SeY! - SsY!    ' 全体の描画ｻｲｽﾞＹ
    
    ' 設定項目情報を取得
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    ' 描画する項目数を取得
    CItem% = DummyWorkSetItem.ItemCount%
    
    DrawCounter% = 0: ItemCounter% = 0: DispMes$ = ""
    '
    ' Alarm Display
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter + 1
    DrawImg(DrawCounter%).DrawHeight! = Me.ImagePicture.ScaleHeight
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth
    DrawImg(DrawCounter%).StartX! = 0
    DrawImg(DrawCounter%).StartY! = 0
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth!
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindPictureDraw
    '
    ' Text表示場所の指定
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = Me.ImagePicture.ScaleHeight \ 5
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth
    DrawImg(DrawCounter%).StartX! = 5
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter%).DrawHeight! * 2
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(1)
     
    ' Dataﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 35
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 5
    DrawCounter% = DrawCounter% + 1
    Me.ImagePicture.Font = "Times New Roman"
    Me.ImagePicture.FontSize = 16
    DispMes$ = "No Alarm."
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    Me.ImagePicture.Font = "Times New Roman"
    Me.ImagePicture.FontSize = 9
    '
    Exit Sub
    
' <<<<< Picture Draw >>>>>
ImagePictureDraw_AreaKindPictureDraw:
    ' ｲﾒｰｼﾞ描画
    Me.ImagePicture.DrawMode = vbCopyPen
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), DrawColor1&, BF
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), &H0, B
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw (Position Data用) >>>>>
ImagePictureDraw_AreaKindTextDraw2:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawColor1& = &H0
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw3:
    ' ﾃｷｽﾄ書き込み
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
    DrawCounter% = DrawCounter% + 1
Return

End Sub

Private Sub ImagePictureDraw_RexData()

    Dim DX          As Single
    Dim DY          As Single
    Dim SsX         As Single
    Dim SsY         As Single
    Dim SeX         As Single
    Dim SeY         As Single
    Dim WidthX      As Single
    Dim HeightY     As Single
    Dim lp1         As Integer
    Dim CItem       As Integer
    Dim DrawCounter As Integer
    Dim ItemCounter As Integer
    Dim DrawColor1  As Long
    Dim DrawColor2  As Long
    Dim DispMes     As String
    
    ' 描画ｲﾒｰｼﾞの初期化
    Me.ImagePicture.Cls
    
    ' 開始点、終了点より描画サイズを決定
    SsX! = IMAGE_LEFT_SPACE!
    SsY! = IMAGE_TOP_SPACE!
    SeX! = ImagePicture.ScaleWidth - IMAGE_RIGHT_SPACE!
    SeY! = ImagePicture.ScaleHeight - IMAGE_BOTTOM_SPACE!
    DX! = SeX! - SsX!    ' 全体の描画ｻｲｽﾞＸ
    DY! = SeY! - SsY!    ' 全体の描画ｻｲｽﾞＹ
    
    ' 設定項目情報を取得
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    ' 描画する項目数を取得
    CItem% = DummyWorkSetItem.ItemCount%
    
    DrawCounter% = 0: ItemCounter% = 0: DispMes$ = ""
    '
    ' Rex Panel Title Back
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter + 1
    DrawImg(DrawCounter%).DrawHeight! = Me.ImagePicture.ScaleHeight
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth
    DrawImg(DrawCounter%).StartX! = 0
    DrawImg(DrawCounter%).StartY! = 0
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth!
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindPictureDraw
    
    ' Text表示場所の指定
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = Me.ImagePicture.ScaleHeight \ 5
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth
    DrawImg(DrawCounter%).StartX! = 5
    DrawImg(DrawCounter%).StartY! = 1
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(1)
     
     ' Titleﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 15
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 10
    Me.ImagePicture.FontSize = 16
    DispMes$ = "Rex Panel Title"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    '
    '
    ' Text表示場所の指定
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = Me.ImagePicture.ScaleHeight \ 5
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth
    DrawImg(DrawCounter%).StartX! = 5
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(1)
     
     ' Titleﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 40
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 10
    Me.ImagePicture.FontSize = 16
    DispMes$ = "Rex Kind"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    '
    ' Text表示場所の指定
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = Me.ImagePicture.ScaleHeight \ 5
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth
    DrawImg(DrawCounter%).StartX! = 5
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter%).DrawHeight! * 2
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(1)
     
    ' Dataﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 40
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 10
    DispMes$ = "Rex Data1"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    
    ' Text表示場所の指定
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = Me.ImagePicture.ScaleHeight \ 5
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth
    DrawImg(DrawCounter%).StartX! = 5
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter%).DrawHeight! * 3
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(1)
     
    ' Dataﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 40
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 10
    DispMes$ = "Rex Etc Data"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    ' ===
    Me.ImagePicture.Font = "Times New Roman"
    Me.ImagePicture.FontSize = 9
    
    Exit Sub
    
' <<<<< Picture Draw >>>>>
ImagePictureDraw_AreaKindPictureDraw:
    ' ｲﾒｰｼﾞ描画
    Me.ImagePicture.DrawMode = vbCopyPen
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), DrawColor1&, BF
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), &H0, B
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw (Position Data用) >>>>>
ImagePictureDraw_AreaKindTextDraw2:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawColor1& = &H0
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw3:
    ' ﾃｷｽﾄ書き込み
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
    DrawCounter% = DrawCounter% + 1
Return

End Sub

Private Sub ImagePictureDraw_TimeKind()

    Dim DX          As Single
    Dim DY          As Single
    Dim SsX         As Single
    Dim SsY         As Single
    Dim SeX         As Single
    Dim SeY         As Single
    Dim WidthX      As Single
    Dim HeightY     As Single
    Dim lp1         As Integer
    Dim CItem       As Integer
    Dim DrawCounter As Integer
    Dim ItemCounter As Integer
    Dim DrawColor1  As Long
    Dim DrawColor2  As Long
    Dim DispMes     As String
    
    ' 描画ｲﾒｰｼﾞの初期化
    Me.ImagePicture.Cls
    
    ' 開始点、終了点より描画サイズを決定
    SsX! = IMAGE_LEFT_SPACE!
    SsY! = IMAGE_TOP_SPACE!
    SeX! = ImagePicture.ScaleWidth - IMAGE_RIGHT_SPACE!
    SeY! = ImagePicture.ScaleHeight - IMAGE_BOTTOM_SPACE!
    DX! = SeX! - SsX!    ' 全体の描画ｻｲｽﾞＸ
    DY! = SeY! - SsY!    ' 全体の描画ｻｲｽﾞＹ
    
    ' 設定項目情報を取得
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    ' 描画する項目数を取得
    CItem% = DummyWorkSetItem.ItemCount%
    
    DrawCounter% = 0: ItemCounter% = 0: DispMes$ = ""
    '
    ' Time Kind Panel
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter + 1
    DrawImg(DrawCounter%).DrawHeight! = Me.ImagePicture.ScaleHeight
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth
    DrawImg(DrawCounter%).StartX! = 0
    DrawImg(DrawCounter%).StartY! = 0
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth!
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindPictureDraw
    '
    ' Other Color
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = Me.ImagePicture.ScaleHeight \ 3
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth - 10
    DrawImg(DrawCounter%).StartX! = 1
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = Me.ImagePicture.ScaleWidth - 1
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    ' ｲﾒｰｼﾞ描画(枠無し)
    Me.ImagePicture.DrawMode = vbCopyPen
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), DrawColor1&, BF

    ' Text表示場所の指定(普通色)
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = (Me.ImagePicture.ScaleHeight \ 3) \ 3
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth - 20
    DrawImg(DrawCounter%).StartX! = 10
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth!
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(1)
     
    ' ﾃｷｽﾄ書き込み
    ItemCounter% = ItemCounter% + 1
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX!
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY!
    Me.ImagePicture.Font = "Times New Roman"
    Me.ImagePicture.FontSize = 14
    DispMes$ = "Process Time(PV):"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    '
    ' Text表示場所の指定(他の色)
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = (Me.ImagePicture.ScaleHeight \ 3) \ 3
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth - 20
    DrawImg(DrawCounter%).StartX! = 10
    DrawImg(DrawCounter%).StartY! = (Me.ImagePicture.ScaleHeight \ 3) + DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth!
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(2)
        
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX!
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY!
    Me.ImagePicture.Font = "Times New Roman"
    Me.ImagePicture.FontSize = 14
    DispMes$ = "Process Time(SV):"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    '
    Me.ImagePicture.FontSize = 9
    
    Exit Sub
    
' <<<<< Picture Draw >>>>>
ImagePictureDraw_AreaKindPictureDraw:
    ' ｲﾒｰｼﾞ描画
    Me.ImagePicture.DrawMode = vbCopyPen
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), DrawColor1&, BF
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), &H0, B
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw (Position Data用) >>>>>
ImagePictureDraw_AreaKindTextDraw2:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawColor1& = &H0
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw3:
    ' ﾃｷｽﾄ書き込み
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
    DrawCounter% = DrawCounter% + 1
Return

End Sub

Private Sub ImagePictureDraw_TimeData()

    Dim DX          As Single
    Dim DY          As Single
    Dim SsX         As Single
    Dim SsY         As Single
    Dim SeX         As Single
    Dim SeY         As Single
    Dim WidthX      As Single
    Dim HeightY     As Single
    Dim lp1         As Integer
    Dim CItem       As Integer
    Dim DrawCounter As Integer
    Dim ItemCounter As Integer
    Dim DrawColor1  As Long
    Dim DrawColor2  As Long
    Dim DispMes     As String
    
    ' 描画ｲﾒｰｼﾞの初期化
    Me.ImagePicture.Cls
    
    ' 開始点、終了点より描画サイズを決定
    SsX! = IMAGE_LEFT_SPACE! * 2
    SsY! = IMAGE_TOP_SPACE!
    SeX! = ImagePicture.ScaleWidth - IMAGE_RIGHT_SPACE! * 2
    SeY! = ImagePicture.ScaleHeight - IMAGE_BOTTOM_SPACE!
    DX! = SeX! - SsX!    ' 全体の描画ｻｲｽﾞＸ
    DY! = SeY! - SsY!    ' 全体の描画ｻｲｽﾞＹ
    
    ' 設定項目情報を取得
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    ' 描画する項目数を取得
    CItem% = DummyWorkSetItem.ItemCount%
    
    DrawCounter% = 0: ItemCounter% = 0: DispMes$ = ""
    '
    ' Time Data Draw Panel
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DY!
    DrawImg(DrawCounter%).DrawWidth! = DX!
    DrawImg(DrawCounter%).StartX! = SsX!
    DrawImg(DrawCounter%).StartY! = SsY!
    DrawImg(DrawCounter%).EndX! = SsX! + DrawImg(DrawCounter%).DrawWidth!
    DrawImg(DrawCounter%).EndY! = SsY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    ' 描画
    GoSub ImagePictureDraw_AreaKindPictureDraw
    
    ' ﾊﾟﾈﾙ内の他の色
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DrawImg(DrawCounter% - 1).DrawHeight! \ 3
    DrawImg(DrawCounter%).DrawWidth! = DrawImg(DrawCounter% - 1).DrawWidth! - 2
    DrawImg(DrawCounter%).StartX! = DrawImg(DrawCounter% - 1).StartX! + 1
    DrawImg(DrawCounter%).StartY! = SsY! + DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth!
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    ' ｲﾒｰｼﾞ描画(枠無し)
    Me.ImagePicture.DrawMode = vbCopyPen
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), DrawColor1&, BF
    
    ' Text表示場所の指定(普通色)
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = (DrawImg(DrawCounter% - 1).DrawHeight! \ 5) * 3
    DrawImg(DrawCounter%).DrawWidth! = DrawImg(DrawCounter% - 1).DrawWidth! - 20
    DrawImg(DrawCounter%).StartX! = DrawImg(DrawCounter% - 1).StartX! + 10
    DrawImg(DrawCounter%).StartY! = SsY! + (DrawImg(DrawCounter% - 1).DrawHeight! \ 5)
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth!
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(1)
     
    ' 通常ﾃﾞｰﾀ書き込み
    ItemCounter% = ItemCounter% + 1
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX!
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY!
    ' ﾃﾞｰﾀ表示色(槽状態表示色)
    Me.ImagePicture.FontSize = 20
    ' Rep. 2000/06/12 by H.Tozawa ***
'    Select Case Me.ItemKindCombo.List(ItemNo% - 1)
'        Case "OverTimeDisplay"
'            DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
'            DispMes$ = "0000"
'            GoSub ImagePictureDraw_AreaKindTextDraw
'            Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX!
'            Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + (DY! \ 3)
'            GoSub ImagePictureDraw_AreaKindTextDraw
'        Case "ChemicalChangeDisplay"
'            DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
'            DispMes$ = "Chg"
'            GoSub ImagePictureDraw_AreaKindTextDraw
'            Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX!
'            Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + (DY! \ 3)
'            GoSub ImagePictureDraw_AreaKindTextDraw
'        Case "BathOffDisplay"
'            DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
'            DispMes$ = "Off"
'            GoSub ImagePictureDraw_AreaKindTextDraw
'            Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX!
'            Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + (DY! \ 3)
'            GoSub ImagePictureDraw_AreaKindTextDraw
'        Case Else
'            DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
'            DispMes$ = "0000"
'            GoSub ImagePictureDraw_AreaKindTextDraw
'            Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX!
'            Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + (DY! \ 3)
'            GoSub ImagePictureDraw_AreaKindTextDraw
'    End Select
    Select Case DummyWorkSetItem.SItem$(ItemNo%)
        Case "OverTimeDisplay"
            DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
            DispMes$ = "0000"
        Case "ChemicalChangeDisplay"
            DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
            DispMes$ = DEF_CHEMICALCHANGE_DISP_ENG$
        Case "BathOffDisplay"
            DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
            DispMes$ = DEF_BATHOFF_DISP_ENG$
        Case "AutoAdditionDisplay"
            DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
            DispMes$ = "0000"
        Case Else
            DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
            DispMes$ = "0000"
    End Select
    GoSub ImagePictureDraw_AreaKindTextDraw
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX!
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + (DY! \ 3)
    GoSub ImagePictureDraw_AreaKindTextDraw
    ' ***
    '
    ' QDR Data Disp Area
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DY! \ 3
    DrawImg(DrawCounter%).DrawWidth! = DX! - 2
    DrawImg(DrawCounter%).StartX! = SsX! + 1
    DrawImg(DrawCounter%).StartY! = SsY! + (DrawImg(DrawCounter% - 2).DrawHeight! * 2)
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth!
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight! - 1
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    ' ｲﾒｰｼﾞ描画(枠無し)
    Me.ImagePicture.DrawMode = vbCopyPen
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), DrawColor1&, BF
    
    ' Text表示場所の指定(QDR用)
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = (DrawImg(DrawCounter% - 1).DrawHeight! \ 5) * 3
    DrawImg(DrawCounter%).DrawWidth! = DrawImg(DrawCounter% - 1).DrawWidth! - 20
    DrawImg(DrawCounter%).StartX! = DrawImg(DrawCounter% - 1).StartX! + 10
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter% - 1).StartY! + (DrawImg(DrawCounter% - 1).DrawHeight! \ 5)
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth!
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(4)
     
    ' 通常ﾃﾞｰﾀ書き込み
    ItemCounter% = ItemCounter% + 1
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX!
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY!
    Me.ImagePicture.FontSize = 20
    DispMes$ = "PT-1"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    Me.ImagePicture.FontSize = 9

    Exit Sub
    
' <<<<< Picture Draw >>>>>
ImagePictureDraw_AreaKindPictureDraw:
    ' ｲﾒｰｼﾞ描画
    Me.ImagePicture.DrawMode = vbCopyPen
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), DrawColor1&, BF
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), &H0, B
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw (Position Data用) >>>>>
ImagePictureDraw_AreaKindTextDraw2:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawColor1& = &H0
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw3:
    ' ﾃｷｽﾄ書き込み
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
    DrawCounter% = DrawCounter% + 1
Return

End Sub

Private Sub ImagePictureDraw_LdConv()

    Dim DX          As Single
    Dim DY          As Single
    Dim SsX         As Single
    Dim SsY         As Single
    Dim SeX         As Single
    Dim SeY         As Single
    Dim WidthX      As Single
    Dim HeightY     As Single
    Dim lp1         As Integer
    Dim CItem       As Integer
    Dim DrawCounter As Integer
    Dim ItemCounter As Integer
    Dim DrawColor1  As Long
    Dim DrawColor2  As Long
    Dim DispMes     As String
    
    ' 描画ｲﾒｰｼﾞの初期化
    Me.ImagePicture.Cls
    
    ' 背景色の設定
    Me.ImagePicture.BackColor = MonBackColor&
    
    ' 開始点、終了点より描画サイズを決定
    SsX! = IMAGE_LEFT_SPACE!
    SsY! = IMAGE_TOP_SPACE!
    SeX! = ImagePicture.ScaleWidth - IMAGE_RIGHT_SPACE!
    SeY! = ImagePicture.ScaleHeight - IMAGE_BOTTOM_SPACE!
    DX! = SeX! - SsX!    ' 全体の描画ｻｲｽﾞＸ
    DY! = SeY! - SsY!    ' 全体の描画ｻｲｽﾞＹ
    
    ' 設定項目情報を取得
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    ' 描画する項目数を取得
    CItem% = DummyWorkSetItem.ItemCount%
    
    DrawCounter% = 0: ItemCounter% = 0: DispMes$ = ""
    '
    ' Position Name Disp Area
    DrawCounter% = DrawCounter% + 1
    ItemCounter% = ItemCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DY! \ 3
    DrawImg(DrawCounter%).StartX! = SsX!
    DrawImg(DrawCounter%).StartY! = SsY!
    DrawImg(DrawCounter%).EndX! = SeX!
    DrawImg(DrawCounter%).EndY! = SsY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    ' 描画
    GoSub ImagePictureDraw_AreaKindPictureDraw
    
    ' Text表示場所の指定
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DrawImg(DrawCounter% - 1).DrawHeight! \ 4
    DrawImg(DrawCounter%).StartX! = DrawImg(DrawCounter% - 1).StartX! + 10
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter% - 1).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + (DrawImg(DrawCounter%).DrawHeight! * 2)
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    
    ' Position Name
    ' ﾃｷｽﾄ書き込み
    ItemCounter% = ItemCounter% + 1
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 7
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 3
    Me.ImagePicture.FontSize = 12
    DispMes$ = "Position Name"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw

    ' Position Disp Area
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).StartX! = SsX!
    DrawImg(DrawCounter%).StartY! = SsY! + DrawImg(1).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX!
    DrawImg(DrawCounter%).EndY! = SeY!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    ' 描画
    GoSub ImagePictureDraw_AreaKindPictureDraw
    
    ' Text表示場所の指定
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = (SeY! - (SsY! + DrawImg(1).DrawHeight!)) \ 4
    DrawImg(DrawCounter%).StartX! = DrawImg(DrawCounter% - 1).StartX! + 10
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter% - 1).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + (DrawImg(DrawCounter%).DrawHeight! * 2)
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    
    ' ﾃｷｽﾄ書き込み
    ItemCounter% = ItemCounter% + 1
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawCounter% = DrawCounter% + 1
    DispMes$ = "Position Data"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    '
    Exit Sub
    
' <<<<< Picture Draw >>>>>
ImagePictureDraw_AreaKindPictureDraw:
    ' ｲﾒｰｼﾞ描画
    Me.ImagePicture.DrawMode = vbCopyPen
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), DrawColor1&, BF
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), &H0, B
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw (Position Data用) >>>>>
ImagePictureDraw_AreaKindTextDraw2:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawColor1& = &H0
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw3:
    ' ﾃｷｽﾄ書き込み
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
    DrawCounter% = DrawCounter% + 1
Return


End Sub

Private Sub ImagePictureDraw_Smif()

    Dim DX          As Single
    Dim DY          As Single
    Dim SsX         As Single
    Dim SsY         As Single
    Dim SeX         As Single
    Dim SeY         As Single
    Dim WidthX      As Single
    Dim HeightY     As Single
    Dim lp1         As Integer
    Dim CItem       As Integer
    Dim DrawCounter As Integer
    Dim ItemCounter As Integer
    Dim DrawColor1  As Long
    Dim DrawColor2  As Long
    Dim DispMes     As String
    
    ' 描画ｲﾒｰｼﾞの初期化
    Me.ImagePicture.Cls
    
    ' 背景色の設定
    Me.ImagePicture.BackColor = MonBackColor&
    
    ' 開始点、終了点より描画サイズを決定
    SsX! = IMAGE_LEFT_SPACE!
    SsY! = IMAGE_TOP_SPACE!
    SeX! = ImagePicture.ScaleWidth - IMAGE_RIGHT_SPACE!
    SeY! = ImagePicture.ScaleHeight - IMAGE_BOTTOM_SPACE!
    DX! = SeX! - SsX!    ' 全体の描画ｻｲｽﾞＸ
    DY! = SeY! - SsY!    ' 全体の描画ｻｲｽﾞＹ
    
    ' 設定項目情報を取得
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    ' 描画する項目数を取得
    CItem% = DummyWorkSetItem.ItemCount%
    
    DrawCounter% = 0: ItemCounter% = 0: DispMes$ = ""
    '
    ' Position Name Disp Area
    DrawCounter% = DrawCounter% + 1
    ItemCounter% = ItemCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DY! \ 3
    DrawImg(DrawCounter%).StartX! = SsX!
    DrawImg(DrawCounter%).StartY! = SsY!
    DrawImg(DrawCounter%).EndX! = SeX!
    DrawImg(DrawCounter%).EndY! = SsY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    ' 描画
    GoSub ImagePictureDraw_AreaKindPictureDraw
    
    ' Text表示場所の指定
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DrawImg(DrawCounter% - 1).DrawHeight! \ 4
    DrawImg(DrawCounter%).StartX! = DrawImg(DrawCounter% - 1).StartX! + 10
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter% - 1).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + (DrawImg(DrawCounter%).DrawHeight! * 2)
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    
    ' Position Name
    ' ﾃｷｽﾄ書き込み
    ItemCounter% = ItemCounter% + 1
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 7
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 3
    Me.ImagePicture.FontSize = 12
    DispMes$ = "Position Name"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw

    ' Position Disp Area
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).StartX! = SsX!
    DrawImg(DrawCounter%).StartY! = SsY! + DrawImg(1).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX!
    DrawImg(DrawCounter%).EndY! = SeY!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    ' 描画
    GoSub ImagePictureDraw_AreaKindPictureDraw
    
    ' Text表示場所の指定
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = (SeY! - (SsY! + DrawImg(1).DrawHeight!)) \ 4
    DrawImg(DrawCounter%).StartX! = DrawImg(DrawCounter% - 1).StartX! + 10
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter% - 1).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + (DrawImg(DrawCounter%).DrawHeight! * 2)
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    
    ' ﾃｷｽﾄ書き込み
    ItemCounter% = ItemCounter% + 1
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawCounter% = DrawCounter% + 1
    DispMes$ = "Position Data"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    '
    Exit Sub
    
' <<<<< Picture Draw >>>>>
ImagePictureDraw_AreaKindPictureDraw:
    ' ｲﾒｰｼﾞ描画
    Me.ImagePicture.DrawMode = vbCopyPen
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), DrawColor1&, BF
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), &H0, B
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw (Position Data用) >>>>>
ImagePictureDraw_AreaKindTextDraw2:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawColor1& = &H0
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw3:
    ' ﾃｷｽﾄ書き込み
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
    DrawCounter% = DrawCounter% + 1
Return

End Sub

Private Sub ImagePictureDraw_Boat()

    Dim DX          As Single
    Dim DY          As Single
    Dim SsX         As Single
    Dim SsY         As Single
    Dim SeX         As Single
    Dim SeY         As Single
    Dim WidthX      As Single
    Dim HeightY     As Single
    Dim lp1         As Integer
    Dim CItem       As Integer
    Dim DrawCounter As Integer
    Dim ItemCounter As Integer
    Dim DrawColor1  As Long
    Dim DrawColor2  As Long
    Dim DispMes     As String
    
    ' 描画ｲﾒｰｼﾞの初期化
    Me.ImagePicture.Cls
    
    ' 背景色の設定
    Me.ImagePicture.BackColor = MonBackColor&
    
    ' 開始点、終了点より描画サイズを決定
    SsX! = IMAGE_LEFT_SPACE!
    SsY! = IMAGE_TOP_SPACE!
    SeX! = ImagePicture.ScaleWidth - IMAGE_RIGHT_SPACE!
    SeY! = ImagePicture.ScaleHeight - IMAGE_BOTTOM_SPACE!
    DX! = SeX! - SsX!    ' 全体の描画ｻｲｽﾞＸ
    DY! = SeY! - SsY!    ' 全体の描画ｻｲｽﾞＹ
    
    ' 設定項目情報を取得
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    ' 描画する項目数を取得
    CItem% = DummyWorkSetItem.ItemCount%
    
    DrawCounter% = 0: ItemCounter% = 0: DispMes$ = ""
    '
    ' Position Name Disp Area
    DrawCounter% = DrawCounter% + 1
    ItemCounter% = ItemCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DY! \ 3
    DrawImg(DrawCounter%).StartX! = SsX!
    DrawImg(DrawCounter%).StartY! = SsY!
    DrawImg(DrawCounter%).EndX! = SeX!
    DrawImg(DrawCounter%).EndY! = SsY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    ' 描画
    GoSub ImagePictureDraw_AreaKindPictureDraw
    
    ' Text表示場所の指定
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DrawImg(DrawCounter% - 1).DrawHeight! \ 4
    DrawImg(DrawCounter%).StartX! = DrawImg(DrawCounter% - 1).StartX! + 10
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter% - 1).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + (DrawImg(DrawCounter%).DrawHeight! * 2)
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    
    ' Position Name
    ' ﾃｷｽﾄ書き込み
    ItemCounter% = ItemCounter% + 1
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 7
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 3
    Me.ImagePicture.FontSize = 12
    DispMes$ = "Position Name"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw

    ' Position Disp Area
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).StartX! = SsX!
    DrawImg(DrawCounter%).StartY! = SsY! + DrawImg(1).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX!
    DrawImg(DrawCounter%).EndY! = SeY!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    ' 描画
    GoSub ImagePictureDraw_AreaKindPictureDraw
    
    ' Text表示場所の指定
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = (SeY! - (SsY! + DrawImg(1).DrawHeight!)) \ 4
    DrawImg(DrawCounter%).StartX! = DrawImg(DrawCounter% - 1).StartX! + 10
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter% - 1).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + (DrawImg(DrawCounter%).DrawHeight! * 2)
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    
    ' ﾃｷｽﾄ書き込み
    ItemCounter% = ItemCounter% + 1
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawCounter% = DrawCounter% + 1
    DispMes$ = "Position Data"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    '
    Exit Sub
    
' <<<<< Picture Draw >>>>>
ImagePictureDraw_AreaKindPictureDraw:
    ' ｲﾒｰｼﾞ描画
    Me.ImagePicture.DrawMode = vbCopyPen
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), DrawColor1&, BF
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), &H0, B
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw (Position Data用) >>>>>
ImagePictureDraw_AreaKindTextDraw2:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawColor1& = &H0
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw3:
    ' ﾃｷｽﾄ書き込み
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
    DrawCounter% = DrawCounter% + 1
Return

End Sub

Private Sub ImagePictureDraw_OtherPanel()

    Dim DX          As Single
    Dim DY          As Single
    Dim SsX         As Single
    Dim SsY         As Single
    Dim SeX         As Single
    Dim SeY         As Single
    Dim WidthX      As Single
    Dim HeightY     As Single
    Dim lp1         As Integer
    Dim CItem       As Integer
    Dim DrawCounter As Integer
    Dim ItemCounter As Integer
    Dim DrawColor1  As Long
    Dim DrawColor2  As Long
    Dim DispMes     As String
    
    ' 描画ｲﾒｰｼﾞの初期化
    Me.ImagePicture.Cls
    
    ' 開始点、終了点より描画サイズを決定
    SsX! = IMAGE_LEFT_SPACE!
    SsY! = IMAGE_TOP_SPACE!
    SeX! = ImagePicture.ScaleWidth - IMAGE_RIGHT_SPACE!
    SeY! = ImagePicture.ScaleHeight - IMAGE_BOTTOM_SPACE!
    DX! = SeX! - SsX!    ' 全体の描画ｻｲｽﾞＸ
    DY! = SeY! - SsY!    ' 全体の描画ｻｲｽﾞＹ
    
    ' 設定項目情報を取得
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    ' 描画する項目数を取得
    CItem% = DummyWorkSetItem.ItemCount%
    
    DrawCounter% = 0: ItemCounter% = 0: DispMes$ = ""
    '
    ' Equipment Status Panel
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter + 1
    DrawImg(DrawCounter%).DrawHeight! = Me.ImagePicture.ScaleHeight
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth
    DrawImg(DrawCounter%).StartX! = 0
    DrawImg(DrawCounter%).StartY! = 0
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth!
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindPictureDraw
    
    ' Text表示場所の指定
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = Me.ImagePicture.ScaleHeight \ 4
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth
    DrawImg(DrawCounter%).StartX! = 5
    DrawImg(DrawCounter%).StartY! = 1
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(1)
     
     ' Titleﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 33
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 10
    Me.ImagePicture.FontSize = 16
    DispMes$ = "Panel Title"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    '
    '
    ' Text表示場所の指定
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = Me.ImagePicture.ScaleHeight \ 4
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth
    DrawImg(DrawCounter%).StartX! = 5
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(1)
     
     ' Titleﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 35
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 10
    Me.ImagePicture.FontSize = 16
    DispMes$ = "Data Title"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    '
    ' Text表示場所の指定
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = Me.ImagePicture.ScaleHeight \ 4
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth
    DrawImg(DrawCounter%).StartX! = 5
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter%).DrawHeight! * 2
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(1)
     
    ' Dataﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 35
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 10
    DispMes$ = "Other Data"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    
    Me.ImagePicture.FontSize = 9
    
    Exit Sub
    
' <<<<< Picture Draw >>>>>
ImagePictureDraw_AreaKindPictureDraw:
    ' ｲﾒｰｼﾞ描画
    Me.ImagePicture.DrawMode = vbCopyPen
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), DrawColor1&, BF
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), &H0, B
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw (Position Data用) >>>>>
ImagePictureDraw_AreaKindTextDraw2:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawColor1& = &H0
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw3:
    ' ﾃｷｽﾄ書き込み
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
    DrawCounter% = DrawCounter% + 1
Return

End Sub

Private Sub ImagePictureDraw_Scheduler()

    Dim DX          As Single
    Dim DY          As Single
    Dim SsX         As Single
    Dim SsY         As Single
    Dim SeX         As Single
    Dim SeY         As Single
    Dim WidthX      As Single
    Dim HeightY     As Single
    Dim lp1         As Integer
    Dim CItem       As Integer
    Dim DrawCounter As Integer
    Dim ItemCounter As Integer
    Dim DrawColor1  As Long
    Dim DrawColor2  As Long
    Dim DispMes     As String
    ReDim strDisp(1 To 4) As String
    
    ' 描画ｲﾒｰｼﾞの初期化
    Me.ImagePicture.Cls
    
    strDisp$(1) = "Scheduler Title 1"
    strDisp$(2) = "Scheduler Title 2"
    strDisp$(3) = "Scheduler Message 1"
    strDisp$(4) = "Scheduler Wait Time"
    
    ' 開始点、終了点より描画サイズを決定
    SsX! = IMAGE_LEFT_SPACE!
    SsY! = IMAGE_TOP_SPACE!
    SeX! = ImagePicture.ScaleWidth - IMAGE_RIGHT_SPACE!
    SeY! = ImagePicture.ScaleHeight - IMAGE_BOTTOM_SPACE!
    DX! = SeX! - SsX!    ' 全体の描画ｻｲｽﾞＸ
    DY! = SeY! - SsY!    ' 全体の描画ｻｲｽﾞＹ
    
    ' 設定項目情報を取得
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    ' 描画する項目数を取得
    CItem% = DummyWorkSetItem.ItemCount%
    
    DrawCounter% = 0: ItemCounter% = 0: DispMes$ = ""
    '
    ' Scheduler Status Panel
    ItemCounter% = ItemCounter% + 1
    DrawCounter% = DrawCounter + 1
    DrawImg(DrawCounter%).DrawHeight! = Me.ImagePicture.ScaleHeight
    DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth
    DrawImg(DrawCounter%).StartX! = 0
    DrawImg(DrawCounter%).StartY! = 0
    DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth!
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindPictureDraw
    
    For lp1% = 1 To 4
        ' Text表示場所の指定
        ItemCounter% = ItemCounter% + 1
        DrawCounter% = DrawCounter% + 1
        DrawImg(DrawCounter%).DrawHeight! = Me.ImagePicture.ScaleHeight \ 5
        DrawImg(DrawCounter%).DrawWidth! = Me.ImagePicture.ScaleWidth
        DrawImg(DrawCounter%).StartX! = 5
        DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter%).DrawHeight! * CSng(lp1% - 1) + 1!
        DrawImg(DrawCounter%).EndX! = DrawImg(DrawCounter%).StartX! + DrawImg(DrawCounter%).DrawWidth! - 10
        DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + DrawImg(DrawCounter%).DrawHeight!
        DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
        
         ' Titleﾃｷｽﾄ書き込み
        Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 25
        Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 10
        Me.ImagePicture.FontSize = 10
        DispMes$ = strDisp$(lp1%)
        DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
        GoSub ImagePictureDraw_AreaKindTextDraw
    Next lp1%
    '
    Me.ImagePicture.FontSize = 9
    
    Exit Sub
    
' <<<<< Picture Draw >>>>>
ImagePictureDraw_AreaKindPictureDraw:
    ' ｲﾒｰｼﾞ描画
    Me.ImagePicture.DrawMode = vbCopyPen
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), DrawColor1&, BF
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), &H0, B
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw (Position Data用) >>>>>
ImagePictureDraw_AreaKindTextDraw2:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawColor1& = &H0
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw3:
    ' ﾃｷｽﾄ書き込み
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
    DrawCounter% = DrawCounter% + 1
Return

End Sub

Private Sub ImagePictureDraw_Delivery()

    Dim DX          As Single
    Dim DY          As Single
    Dim SsX         As Single
    Dim SsY         As Single
    Dim SeX         As Single
    Dim SeY         As Single
    Dim WidthX      As Single
    Dim HeightY     As Single
    Dim lp1         As Integer
    Dim CItem       As Integer
    Dim DrawCounter As Integer
    Dim ItemCounter As Integer
    Dim DrawColor1  As Long
    Dim DrawColor2  As Long
    Dim DispMes     As String
    
    ' 描画ｲﾒｰｼﾞの初期化
    Me.ImagePicture.Cls
    
    ' 背景色の設定
    Me.ImagePicture.BackColor = MonBackColor&
    
    ' 開始点、終了点より描画サイズを決定
    SsX! = IMAGE_LEFT_SPACE!
    SsY! = IMAGE_TOP_SPACE!
    SeX! = ImagePicture.ScaleWidth - IMAGE_RIGHT_SPACE!
    SeY! = ImagePicture.ScaleHeight - IMAGE_BOTTOM_SPACE!
    DX! = SeX! - SsX!    ' 全体の描画ｻｲｽﾞＸ
    DY! = SeY! - SsY!    ' 全体の描画ｻｲｽﾞＹ
    
    ' 設定項目情報を取得
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    ' 描画する項目数を取得
    CItem% = DummyWorkSetItem.ItemCount%
    
    DrawCounter% = 0: ItemCounter% = 0: DispMes$ = ""
            
    ' 表示の種類によって画面を変更する
    
    ItemCounter% = 0
    
    ' Delivery Position Name Disp Area
    DrawCounter% = DrawCounter% + 1
    ItemCounter% = ItemCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DY! \ 3
    DrawImg(DrawCounter%).StartX! = SsX!
    DrawImg(DrawCounter%).StartY! = SsY!
    DrawImg(DrawCounter%).EndX! = SeX!
    DrawImg(DrawCounter%).EndY! = SsY! + DrawImg(DrawCounter%).DrawHeight!
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    ' 描画
    GoSub ImagePictureDraw_AreaKindPictureDraw
    
    ' Text表示場所の指定
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).DrawHeight! = DrawImg(DrawCounter% - 1).DrawHeight! \ 4
    DrawImg(DrawCounter%).StartX! = DrawImg(DrawCounter% - 1).StartX! + 10
    DrawImg(DrawCounter%).StartY! = DrawImg(DrawCounter% - 1).StartY! + DrawImg(DrawCounter%).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX! - 10
    DrawImg(DrawCounter%).EndY! = DrawImg(DrawCounter%).StartY! + (DrawImg(DrawCounter%).DrawHeight! * 2)
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    
    ' Position Name
    ' ﾃｷｽﾄ書き込み
    ItemCounter% = ItemCounter% + 1
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 7
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 3
    Me.ImagePicture.FontSize = 12
    DispMes$ = "Delivery Name"
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemCounter%)
    GoSub ImagePictureDraw_AreaKindTextDraw
    
    ' Position Disp Area
    DrawCounter% = DrawCounter% + 1
    DrawImg(DrawCounter%).StartX! = SsX!
    DrawImg(DrawCounter%).StartY! = SsY! + DrawImg(1).DrawHeight!
    DrawImg(DrawCounter%).EndX! = SeX!
    DrawImg(DrawCounter%).EndY! = SeY!
    DrawColor1& = &HFFFFFF
    ' 描画
    GoSub ImagePictureDraw_AreaKindPictureDraw
    '
    Exit Sub
    
' <<<<< Picture Draw >>>>>
ImagePictureDraw_AreaKindPictureDraw:
    ' ｲﾒｰｼﾞ描画
    Me.ImagePicture.DrawMode = vbCopyPen
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), DrawColor1&, BF
    Me.ImagePicture.Line (DrawImg(DrawCounter%).StartX!, DrawImg(DrawCounter%).StartY!)-(DrawImg(DrawCounter%).EndX!, DrawImg(DrawCounter%).EndY!), &H0, B
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw (Position Data用) >>>>>
ImagePictureDraw_AreaKindTextDraw2:
    ' ﾃｷｽﾄ書き込み
    Me.ImagePicture.CurrentX = DrawImg(DrawCounter%).StartX! + 6
    Me.ImagePicture.CurrentY = DrawImg(DrawCounter%).StartY! + 15
    DrawColor1& = &H0
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
Return

' <<<<< Text Draw >>>>>
ImagePictureDraw_AreaKindTextDraw3:
    ' ﾃｷｽﾄ書き込み
    DrawColor1& = DummyWorkSetItem.Sdata$(ItemNo%)
    Me.ImagePicture.ForeColor = DrawColor1&
    Me.ImagePicture.Print DispMes$;
    DrawCounter% = DrawCounter% + 1
Return

End Sub

Private Sub ApplyCommand_Click()
    
    Dim I1        As Integer
    Dim L1        As Integer
    Dim L2        As Integer
    Dim intReturn As Integer
    Dim Ipage     As Integer
    Dim intRet          As Integer
    ' Rep. 2000/07/24 E.Harasawa **
    'Dim intResult       As Integer
    'Dim intLevel        As Integer
    Dim strLogName      As String
    Dim strGroup        As String
    Dim intFuncs()      As Integer
    Dim intResult       As AccountAuthResultConst
    ' **
    Dim blnRet          As Boolean
    
    ' 画面色変更確定ﾎﾞﾀﾝが押された
    SelectFlag% = 1
    If AuthState(AUTH_STATUS_EXEC) = AUTH_NONE Or AuthState(AUTH_STATUS_EXEC) = AUTH_NOW Then
        'まだ、認証していない
        
        'モードの設定
        PassMode = FUNC_EXEC
        
        'フォームの無効化
        Me.Enabled = False
        ' Rep. 2000/07/24 E.Harasawa **
        ''パスワード入力フォームの読込み
        'm_hPassIn% = Password.GetNewPassInHandle()
        'Set m_frmPassIn = Password.GetPassInFormInstance(m_hPassIn%)
        '認証レベルの取得
        'intLevel% = FunctionList.GetFunctionPasswordLevel(MyFuncNo(FUNC_EXEC))
        ''パスワード入力フォームの表示
        'intResult% = Password.PasswordCheck(m_hPassIn, intLevel%)
        'If intResult% = 0 Then
        m_hLogIn% = LoginCheckEx()
        ' Ins. 2000/08/12 E.Harasawa **
        Call SetCurrentLoginHandle(m_hLogIn%)
        ' **
        Set m_frmLogIn = GetLoginFormInstance(m_hLogIn%)
        intResult = LoginCheckStatusEx(m_hLogIn, strLogName, strGroup, intFuncs())
        If intResult = 0 Then
        ' **
            AuthState(AUTH_STATUS_EXEC) = AUTH_NOW
            Exit Sub
        Else
            ' Rep. 2000/07/24 E.Harasawa **
            'Call Password.ReleasePassInHandle(m_hPassIn%)
            'Set m_frmPassIn = Nothing
            ' Del. 2000/08/12 E.Harasawa **
            'Call Account.ReleaseLoginHandle(m_hLogIn)
            ' **
            Set m_frmLogIn = Nothing
            ' **
            Me.Enabled = True
            Me.SetFocus
            AuthState(AUTH_STATUS_EXEC) = AUTH_FINISHED
        End If
    Else
        EditMode = True
    End If
End Sub

Private Sub AreaKindCombo_Click()

    AreaNo% = Me.AreaKindCombo.ListIndex + 1
    ' 表示項目の設定
    Call ItemKindDisplaySetting
    
    ' 凡例ｲﾒｰｼﾞ描画
    Call ImagePictureDraw

End Sub

Private Sub ColorLabel_Click(Index As Integer)
    
    Dim SItemData As SettingItemType
    
    ' ｶﾗｰﾊﾟﾚｯﾄのｲﾝﾃﾞｯｸｽ番号保存
    IndexNo% = Index%
    
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    DummyWorkSetItem.Sdata$(ItemNo%) = Me.ColorLabel(Index%).BackColor
    Call SetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    ' 画面の描画
    Call ImagePictureDraw
    ' 画面情報
    Call DisplayColorSetting
    
End Sub

Private Sub DefCommand_Click()
    
    ' このﾎﾞﾀﾝが押されると全ての設定色を
    ' ﾃﾞﾌｫﾙﾄの設定色に戻す
    
    Dim I1          As Integer
    Dim L1          As Integer
    Dim Counter     As Integer
    Dim Ipage       As Integer
    Dim intRet          As Integer
    ' Rep. 2000/07/24 E.Harasawa **
    'Dim intResult       As Integer
    'Dim intLevel        As Integer
    Dim strLogName      As String
    Dim strGroup        As String
    Dim intFuncs()      As Integer
    Dim intResult       As AccountAuthResultConst
    ' **
    Dim blnRet          As Boolean
    Dim Fname       As String
    Dim DefName     As String
    Dim ClearItem() As SettingItemType
    
    ' ﾃﾞﾌｫﾙﾄﾎﾞﾀﾝが押された
    SelectFlag% = 2
    If AuthState(AUTH_STATUS_EXEC) = AUTH_NONE Or AuthState(AUTH_STATUS_EXEC) = AUTH_NOW Then
        'まだ、認証していない
        
        'モードの設定
        PassMode = FUNC_EXEC
        
        'フォームの無効化
        Me.Enabled = False
        ' Rep. 2000/07/24 E.Harasawa **
        ''パスワード入力フォームの読込み
        'm_hPassIn% = Password.GetNewPassInHandle()
        'Set m_frmPassIn = Password.GetPassInFormInstance(m_hPassIn%)
        ''認証レベルの取得
        'intLevel% = FunctionList.GetFunctionPasswordLevel(MyFuncNo(FUNC_EXEC))
        ''パスワード入力フォームの表示
        'intResult% = Password.PasswordCheck(m_hPassIn, intLevel%)
        'If intResult% = 0 Then
        m_hLogIn% = LoginCheckEx()
        ' Ins. 2000/08/12 E.Harasawa **
        Call SetCurrentLoginHandle(m_hLogIn%)
        ' **
        Set m_frmLogIn = GetLoginFormInstance(m_hLogIn%)
        intResult = LoginCheckStatusEx(m_hLogIn, strLogName, strGroup, intFuncs())
        If intResult = 0 Then
        ' **
            AuthState(AUTH_STATUS_EXEC) = AUTH_NOW
            Exit Sub
        Else
            ' Rep. 2000/07/24 E.Harasawa **
            'Call Password.ReleasePassInHandle(m_hPassIn%)
            'Set m_frmPassIn = Nothing
            ' Del. 2000/08/12 E.Harasawa **
            'Call Account.ReleaseLoginHandle(m_hLogIn)
            ' **
            Set m_frmLogIn = Nothing
            ' **
            Me.Enabled = True
            Me.SetFocus
            AuthState(AUTH_STATUS_EXEC) = AUTH_FINISHED
        End If
    Else
        EditMode = True
    End If
End Sub

Private Sub ExitCommand_Click()
        
    ' 初期状態
    SelectFlag% = 0
    '
    Unload Me

End Sub

Private Sub Form_Activate()
    
    ' Ins. 2000/08/12 E.Harasawa **
    Call SetCurrentLoginHandle(m_hLogIn%)
    ' **
    ' ﾌｫｰﾑを一番手前に出す
    Call TopSetWindow(Me)
    '
End Sub

Private Sub Form_Load()
    Dim OtherPara As SystemOtherType
    '
    ' 初期状態
    SelectFlag% = 0
    
    ' 色ﾃﾞｰﾀの取得
    Call AreaColorInitialize
        
    ' <<<<< 設定画面の初期設定 >>>>>
    Call MonDisplaySetInitialize
    
    ' <<<<< SpeedBar設定機能 >>>>>
    ' パラメータ初期化
    Call InitPara
    Call InitListBox
    '
    ' ﾊﾟｽﾜｰﾄﾞ処理のﾘｾｯﾄ
    EditMode = False
    PassMode = FUNC_EXEC
    AuthState(AUTH_STATUS_EXEC) = AUTH_NONE

    Call getSystemOtherType(OtherPara)
    If OtherPara.JorE_Flag% = 0 Then
        Call ChgJapanMode
    End If
End Sub

Private Sub ImagePicture_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    ' 左ｸﾘｯｸされた場所の判定を行う
    
    Dim L1           As Integer
    Dim L2           As Integer
    Dim L3           As Integer
    Dim I1           As Integer
    Dim I2           As Integer
    Dim I3           As Integer
    Dim CountItemNo  As Integer
        
    If Button% = 1 Then
        ' 左ｸﾘｯｸのみ
        PointX! = X!
        PointY! = Y!
        
        ' 念のためもう一度読み出す
        Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
        
        I1% = 0: I2% = 0: I3% = 0
        For L1% = 1 To DummyWorkSetItem.ItemCount%
            If DrawImg(L1%).StartX! <= PointX! And DrawImg(L1%).EndX! >= PointX! Then
                If DrawImg(L1%).StartY! <= PointY! And DrawImg(L1%).EndY! >= PointY! Then
                    I1% = L1%
                    Exit For
                End If
            End If
        Next L1%
        
        If I1% <> 0 Then
            For L2% = 1 To DummyWorkSetItem.ItemCount%
                If DrawImg(I1%).StartX! < DrawImg(L2%).StartX! And _
                                          DrawImg(I1%).EndX! > DrawImg(L2%).EndX! Then
                    If DrawImg(I1%).StartY! < DrawImg(L2%).StartY! And _
                                              DrawImg(I1%).EndY! > DrawImg(L2%).EndY! Then
                        ' 採った枠より更に小さい枠がある
                        If DrawImg(L2%).StartX! <= PointX! And DrawImg(L2%).EndX! >= PointX! Then
                            If DrawImg(L2%).StartY! <= PointY! And DrawImg(L2%).EndY! >= PointY! Then
                                I2% = L2%
                                Exit For
                            End If
                        End If
                    End If
                End If
            Next L2%
            
            If I2% <> 0 Then
                For L3% = 1 To DummyWorkSetItem.ItemCount%
                    If DrawImg(I2%).StartX! < DrawImg(L3%).StartX! And _
                                              DrawImg(I2%).EndX! > DrawImg(L3%).EndX! Then
                        If DrawImg(I2%).StartY! < DrawImg(L3%).StartY! And _
                                                  DrawImg(I2%).EndY! > DrawImg(L3%).EndY! Then
                            ' 採った枠より更に小さい枠がある
                            If DrawImg(L3%).StartX! <= PointX! And DrawImg(L3%).EndX! >= PointX! Then
                                If DrawImg(L3%).StartY! <= PointY! And DrawImg(L3%).EndY! >= PointY! Then
                                    I3% = L3%
                                    Exit For
                                End If
                            End If
                        End If
                    End If
                Next L3%
                If I3% <> 0 Then
                    CountItemNo% = I3%
                Else
                    CountItemNo% = I2%
                End If
            Else
                CountItemNo% = I1%
            End If
            
        End If
        
        If CountItemNo% <> 0 Then
            ' ｴﾘｱ毎に描画制御が必要な場合の設定
            Select Case AreaNo%
                Case MAIN_AREA_NO%    ' Main
                Case LOADER_AREA_NO%, UNLOADER_AREA_NO%, CONVEYER_AREA_NO%, LDCONV_AREA_NO%, SMIF_AREA_NO%, BOAT_AREA_NO%
                    ' 設定されている場所毎
                    Me.ItemKindCombo.text = DummyWorkSetItem.SItem$(CountItemNo%)
                Case BATH_AREA_NO%    ' Bath
                    ' If Me.ItemKindCombo.List(ItemNo% - 1) = "HalfAutoDisplay" Or _
                        Me.ItemKindCombo.List(ItemNo% - 1) = "ChemicalChangeDisplay" Or _
                        Me.ItemKindCombo.List(ItemNo% - 1) = "BathOffDisplay" Then
 
                    ' Else
                        Me.ItemKindCombo.text = DummyWorkSetItem.SItem$(CountItemNo%)
                    ' End If
                Case ARM_AREA_NO%    ' Arm
                    ' 設定されている場所毎
                    Me.ItemKindCombo.text = DummyWorkSetItem.SItem$(CountItemNo%)
                Case EQ_STATUS_AREA_NO%    ' Equipment Status
                    ' 設定されている場所毎
                    Me.ItemKindCombo.text = DummyWorkSetItem.SItem$(CountItemNo%)
                Case ALARM_DISP_AREA_NO%    ' Alarm Display
                    ' 設定されている場所毎
                    Me.ItemKindCombo.text = DummyWorkSetItem.SItem$(CountItemNo%)
                Case REX_DATA_DISP_AREA_NO%    ' Rex Data Panel
                    ' 設定されている場所毎
                    Me.ItemKindCombo.text = DummyWorkSetItem.SItem$(CountItemNo%)
                Case TIME_DATA_KIND_DISP_AREA_NO%   ' Time Name Panel
                    ' 設定されている場所毎
                    Me.ItemKindCombo.text = DummyWorkSetItem.SItem$(CountItemNo%)
                    '
                Case TIME_DATA_DISP_AREA_NO%   ' Time Data Panel
                    ' 設定されている場所毎
                    Me.ItemKindCombo.text = DummyWorkSetItem.SItem$(CountItemNo%)
                Case OTHER_AREA_NO%
                    ' 設定されている場所毎
                    Me.ItemKindCombo.text = DummyWorkSetItem.SItem$(CountItemNo%)
                Case CHUCKWASH_AREA_NO%
                    ' 設定されている場所毎
                    Me.ItemKindCombo.text = DummyWorkSetItem.SItem$(CountItemNo%)
                Case SCHEDULER_AREA_NO%
                    ' スケジューラ場所
                    Me.ItemKindCombo.text = DummyWorkSetItem.SItem$(CountItemNo%)
                Case DELIVERY_AREA_NO%
                    ' 受け渡し場所
                    Me.ItemKindCombo.text = DummyWorkSetItem.SItem$(CountItemNo%)
            End Select
        End If
        '
    ElseIf Button% = 2 Then
        ' 右ｸﾘｯｸ
        Select Case AreaNo%
            Case TIME_DATA_DISP_AREA_NO%
                Me.PopupMenu TimeDataMenu
            ' Ins. 2000/06/10 by H.Tozawa ***
            Case BATH_AREA_NO%
                Me.PopupMenu BathDataMenu
            Case ARM_AREA_NO%
                Me.PopupMenu ArmDataMenu
            ' ***
        End Select
    End If
    
End Sub

Private Sub ItemKindDisplaySetting()
    '
    ' ｴﾘｱ毎の設定項目を更新する
    '
    Dim Ip1 As Integer
    Dim DC As Integer
    
    ' ﾌｧｲﾙ情報の取得
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    ' ｺﾝﾎﾞﾘｽﾄの初期化
    Me.ItemKindCombo.Clear
    
    ' ｴﾘｱ毎のｱｲﾃﾑ種類をﾘｽﾄに追加
    DC% = DummyWorkSetItem.ItemCount%
    For Ip1% = 1 To DC%
        Me.ItemKindCombo.AddItem DummyWorkSetItem.SItem$(Ip1%)
    Next Ip1%
       
    If ItemNo% > DC% Then ItemNo% = 1
    Me.ItemKindCombo.text = DummyWorkSetItem.SItem$(ItemNo%)
    
    ' Select Color Information用
    ' Before Color
    Me.BColorLabel.BackColor = SetItem(AreaNo%).Sdata$(ItemNo%)
    ' Now Color
    Me.NColorLabel.BackColor = DummyWorkSetItem.Sdata$(ItemNo%)
    '
End Sub

Private Sub AreaKindDisplaySetting()
    '
    ' ｴﾘｱ名称をﾘｽﾄに追加する
    '
    Dim L1 As Integer
    
    ' ｺﾝﾎﾞﾘｽﾄの初期化
    Me.AreaKindCombo.Clear
    
    ' ｴﾘｱ名称をﾘｽﾄに設定
    For L1% = 1 To UBound(DummySetItem)
        Me.AreaKindCombo.AddItem DummySetItem(L1%).sTitle$
    Next L1%
    
    Me.AreaKindCombo.text = DummyWorkSetItem.sTitle$

End Sub

Private Sub ItemKindCombo_Click()
    
    ItemNo% = Me.ItemKindCombo.ListIndex + 1
    
    Call ImagePictureDraw
    Call DisplayColorSetting
    
End Sub

Private Sub DisplayColorSetting()
    '
    ' ﾘｽﾄの項目に応じて表示を変更する
    '
    ' ﾌｧｲﾙ情報の取得
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    ' Select Color Information用
    ' Before Color
    Me.BColorLabel.BackColor = SetItem(AreaNo%).Sdata$(ItemNo%)
    ' Now Color
    Me.NColorLabel.BackColor = DummyWorkSetItem.Sdata$(ItemNo%)
    '

End Sub

Private Sub ItemPicture_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    
    Dim L1        As Integer
    Dim SetFlag   As Integer
    Dim UnuseFlag As Integer
    
    If Button% = 1 Then
        ' 左ｸﾘｯｸ
        UnuseFlag% = 0
        SetFlag% = 0
        For L1% = 1 To UBound(AreaPoint)
            If AreaPoint(L1%).AreaSX! <= X! And _
               AreaPoint(L1%).AreaSX! + AreaPoint(L1%).DistanceX! >= X! Then
                If AreaPoint(L1%).AreaSY! <= Y! And _
                   AreaPoint(L1%).AreaSY! + AreaPoint(L1%).DistanceY! >= Y! Then
                    AreaNo% = L1%
                    SetFlag% = 1
                End If
            End If
        Next L1%
        
        If SetFlag% = 0 Then
            ' Main
            AreaNo% = MAIN_AREA_NO%
        End If
        
        Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
        Me.AreaKindCombo.text = DummyWorkSetItem.sTitle$
    ElseIf Button% = 2 Then
        ' 右ｸﾘｯｸ
        Me.PopupMenu SelectMenu
    End If
    
    Exit Sub
    
' ---------------------------------------------------------
' <<<<< ｴﾘｱの使用確認 >>>>>
ItemPicture_AreaUseCheck:
    Select Case AreaNo%
        Case LOADER_AREA_NO%
            If MonAreaColor.LdItemColor.AreaUseFlag% = 0 Then
                ' 使用しません
                UnuseFlag% = 1
            End If
        Case BATH_AREA_NO%
            If MonAreaColor.BathItemColor.AreaUseFlag% = 0 Then
                ' 使用しません
                UnuseFlag% = 1
            End If
        Case UNLOADER_AREA_NO%
            If MonAreaColor.UlItemColor.AreaUseFlag% = 0 Then
                ' 使用しません
                UnuseFlag% = 1
            End If
        Case CONVEYER_AREA_NO%
            If MonAreaColor.ConvItemColor.AreaUseFlag% = 0 Then
                ' 使用しません
                UnuseFlag% = 1
            End If
        Case ARM_AREA_NO%
            If MonAreaColor.ArmItemColor.AreaUseFlag% = 0 Then
                ' 使用しません
                UnuseFlag% = 1
            End If
        Case EQ_STATUS_AREA_NO%
            If MonAreaColor.EqStItemColor.AreaUseFlag% = 0 Then
                ' 使用しません
                UnuseFlag% = 1
            End If
        Case ALARM_DISP_AREA_NO%
            If MonAreaColor.AlarmItemColor.AreaUseFlag% = 0 Then
                ' 使用しません
                UnuseFlag% = 1
            End If
        Case REX_DATA_DISP_AREA_NO%
            If MonAreaColor.OtherRexDataItemColor.AreaUseFlag% = 0 Then
                ' 使用しません
                UnuseFlag% = 1
            End If
        Case TIME_DATA_KIND_DISP_AREA_NO%
            If MonAreaColor.TimeKindItemColor.AreaUseFlag% = 0 Then
                ' 使用しません
                UnuseFlag% = 1
            End If
        Case TIME_DATA_DISP_AREA_NO%
            If MonAreaColor.TimeDataItemColor.AreaUseFlag% = 0 Then
                ' 使用しません
                UnuseFlag% = 1
            End If
        Case LDCONV_AREA_NO%
            If MonAreaColor.LdConvItemColor.AreaUseFlag% = 0 Then
                ' 使用しません
                UnuseFlag% = 1
            End If
        Case SMIF_AREA_NO%
            If MonAreaColor.SmifItemColor.AreaUseFlag% = 0 Then
                ' 使用しません
                UnuseFlag% = 1
            End If
        Case BOAT_AREA_NO%
            If MonAreaColor.BoatCassItemColor.AreaUseFlag% = 0 Then
                ' 使用しません
                UnuseFlag% = 1
            End If
        Case OTHER_AREA_NO%
            If MonAreaColor.OtherItemColor.AreaUseFlag% = 0 Then
                ' 使用しません
                UnuseFlag% = 1
            End If
        Case SCHEDULER_AREA_NO%
            If MonAreaColor.wScItemColor.AreaUseFlag% = 0 Then
                ' 使用しません
                UnuseFlag% = 1
            End If
        Case DELIVERY_AREA_NO%
            If MonAreaColor.wDeliveryItemColor.AreaUseFlag% = 0 Then
                ' 使用しません
                UnuseFlag% = 1
            End If
    End Select

Return

End Sub

Private Sub lstUnUseFunc_Click()
    If lstUnUseFunc.ListIndex > -1 Then
        Call ChgEnable(6)
    End If
End Sub

Private Sub lstUseFunc_Click()
    If lstUseFunc.ListIndex > -1 Then
        Call ChgEnable(2)
    End If
End Sub

Private Sub SelectMenuItem_Click(Index As Integer)
    
    Select Case Index%
        Case 1
        Case 2
        Case 3
            ' Other
            AreaNo% = OTHER_AREA_NO%
        Case 4
            ' Chuck Wash
            AreaNo% = CHUCKWASH_AREA_NO%
        Case 5
            AreaNo% = DELIVERY_AREA_NO%
    End Select
    
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    Me.AreaKindCombo.text = DummyWorkSetItem.sTitle$
    
    ' 表示項目の設定
    Call ItemKindDisplaySetting
    
    ' 凡例ｲﾒｰｼﾞ描画
    Call ImagePictureDraw

End Sub

Private Sub TimeDataMenuItem_Click(Index As Integer)
    
    Dim intI1       As Integer
    Dim intLp1      As Integer
    Dim strFunction As String
    '
    ' Rep. 2000/06/10 by H.Tozawa ***
'    Select Case Index%
'        Case 0    ' Over Etch Display
'            ItemNo% = 6
'        Case 1    ' ChemicalChange Display
'            ItemNo% = 7
'        Case 2    ' BathOff Display
'            ItemNo% = 8
'    End Select
'
'    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
'
'    Me.ItemKindCombo.text = DummyWorkSetItem.SItem$(ItemNo%)
    '
    Select Case Index%
        Case 0  ' Over Etch Display
            strFunction$ = "OverTimeDisplay"
        Case 1  ' ChemicalChange Display
            strFunction$ = "ChemicalChangeDisplay"
        Case 2  ' BathOff Display
            strFunction$ = "BathOffDisplay"
        Case 3  ' AutoAddition Display
            strFunction$ = "AutoAdditionDisplay"
    End Select
    
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    intI1% = 0
    For intLp1% = LBound(DummyWorkSetItem.SItem$()) _
    To UBound(DummyWorkSetItem.SItem$())
        If DummyWorkSetItem.SItem$(intLp1%) = strFunction$ And strFunction$ <> "" Then
            intI1% = intLp1%
            Exit For
        End If
    Next intLp1%
    ' ***
    If intI1% > 0 Then
        ItemNo% = intI1%
        Me.ItemKindCombo.text = DummyWorkSetItem.SItem$(ItemNo%)
    End If
    '
End Sub

' Ins. 2000/06/10 by H.Tozawa ***
Private Sub ArmDataMenuItem_Click(Index As Integer)
    
    Dim intI1       As Integer
    Dim intLp1      As Integer
    Dim strFunction As String
    '
    Select Case Index%
        Case 0    ' Arm Half Display
            strFunction$ = "ArmHalf"
        Case 1    ' Manual Display
            strFunction$ = "ManualDisplay"
    End Select
    
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    intI1% = 0
    For intLp1% = LBound(DummyWorkSetItem.SItem$()) _
    To UBound(DummyWorkSetItem.SItem$())
        If DummyWorkSetItem.SItem$(intLp1%) = strFunction$ And strFunction$ <> "" Then
            intI1% = intLp1%
            Exit For
        End If
    Next intLp1%
    '
    If intI1% > 0 Then
        ItemNo% = intI1%
        Me.ItemKindCombo.text = DummyWorkSetItem.SItem$(ItemNo%)
    End If
    '
End Sub

Private Sub BathDataMenuItem_Click(Index As Integer)
    
    Dim intI1       As Integer
    Dim intLp1      As Integer
    Dim strFunction As String
    '
    Select Case Index%
        Case 0    ' Over Etch Display
            strFunction$ = "HalfAutoDisplay"
        Case 1    ' ChemicalChange Display
            strFunction$ = "ChemicalChangeDisplay"
        Case 2    ' BathOff Display
            strFunction$ = "BathOffDisplay"
        Case 3    ' Manual Display
            strFunction$ = "ManualDisplay"
    End Select
    
    Call GetSettingItemType(AreaNo%, DummyWorkSetItem)
    
    intI1% = 0
    For intLp1% = LBound(DummyWorkSetItem.SItem$()) _
    To UBound(DummyWorkSetItem.SItem$())
        If DummyWorkSetItem.SItem$(intLp1%) = strFunction$ And strFunction$ <> "" Then
            intI1% = intLp1%
            Exit For
        End If
    Next intLp1%
    '
    If intI1% > 0 Then
        ItemNo% = intI1%
        Me.ItemKindCombo.text = DummyWorkSetItem.SItem$(ItemNo%)
    End If
    '
End Sub
' ***

'============================================================================================
' ここより下がSpeed Bar設定機能
'============================================================================================
' 目的  ： 引数の機能がSpeedBarに登録されているか調べる
' 引数  ： 設定ファイルの記述順
' 戻り値： True=登録 False=未登録
Private Function RegistCheck(intFuncNo As Integer) As Boolean
    Dim intI As Integer
    '
    RegistCheck = False
    '
    With mSpeedBarCntl
    For intI% = 1 To UBound(.SpeedBarConfig)
        If .SpeedBarConfig(intI%).intRegistNo% = intFuncNo% Then
            If .SpeedBarFunc(intFuncNo%).blnSeparater = False Then
                RegistCheck = True
                Exit Function
            End If
        End If
    Next intI%
    End With
    '
End Function

' 目的  ： 変更した設定を反映させる
' 引数  ： なし
Private Sub ReflectSetting()
    '
    ' 現在Load中
    If mblnUnLoadFlag = True Then
        ' UnLoadする
        Unload frmSpeedBar
    End If
    ' 現在UnLoad中
    If mblnLoadFlag = True Then
        ' Loadする
        Load frmSpeedBar
    End If
    ' 自動で隠すの設定に変更が有った
    If mblnOptionChgFlag = True Then
        frmSpeedBar.Left = 0
    End If
    '
    ' Flag Reset
    mblnFuncChgFlag = False
    mblnLoadFlag = False
    mblnUnLoadFlag = False
    mblnOptionChgFlag = False
End Sub

' 目的  ： mSpeedBarCntl.SpeedBarFuncの配列を操作する
' 引数  ： intAddFlag 0:配列を1減らす 1:配列を1増やす
' 戻り値：       0=設定ファイルにない
'         それ以外=設定ファイルの記述順
Private Sub ChgArrangement(intAddFlag As Integer)
    Dim intMax As Integer
    
    With mSpeedBarCntl
    '
    If intAddFlag% = 1 Then
        ' 増やす
        .SpeedBarSetting.intEnableConfigCount% = .SpeedBarSetting.intEnableConfigCount% + 1
        ReDim Preserve .SpeedBarConfig(1 To .SpeedBarSetting.intEnableConfigCount%)
    Else
        ' 減らす
        intMax% = UBound(.SpeedBarConfig)
        If intMax% > 1 Then
            ReDim Preserve .SpeedBarConfig(1 To intMax% - 1)
        End If
        .SpeedBarSetting.intEnableConfigCount% = .SpeedBarSetting.intEnableConfigCount% - 1
    End If
    End With
End Sub

' 目的  ： ListIndexから設定ファイルの登録順を調べる
' 引数  ： 調べる添え字の数
' 戻り値：       0=設定ファイルにない
'         それ以外=設定ファイルの記述順
Private Function SearchFunc(intLstNo As Integer) As Integer
    Dim intI        As Integer
    Dim intCount    As Integer
    '
    SearchFunc = 0
    '
    With mSpeedBarCntl
    For intI% = 1 To UBound(.SpeedBarFunc)
        ' 機能使用未使用チェック
        If .SpeedBarFunc(intI%).blnEnable = True Then
            ' 機能未使用
            ' SpeedBar登録未登録チェック
            If RegistCheck(intI%) = False Then
                ' 未登録
                intCount% = intCount% + 1
                If intCount% = intLstNo% Then
                    SearchFunc = intI%
                    Exit Function
                End If
            End If
        End If
    Next intI%
    End With
End Function

' 目的： ControlのEnableを操作します。
' 引数： intCase  1:FormLoad時           2:lstUseFuncをClickした時
'                 3:AddButtonを押した時  4:DelButtonを押した時  5:Displayチェックボックスをクリックした時
'                 6:lstUnUseFuncをClickした時
Private Sub ChgEnable(intCase As Integer)
    Select Case intCase
        Case 1
            With mSpeedBarCntl.SpeedBarSetting
            Select Case .intDispPos%
                Case 1: optBarPos(0).Value = True    ' Top
                Case 2: optBarPos(1).Value = True    ' Bottom
                Case 3: optBarPos(2).Value = True    ' Left
                Case 4: optBarPos(3).Value = True    ' Right
            End Select
            '
            If .blnDisplay = True Then
                ' On
                chkOption(0).Value = 1
                chkOption(1).Enabled = True
            Else
                ' Off
                chkOption(0).Value = 0
                chkOption(1).Enabled = False
            End If
            If .blnAutoHide = True Then
                ' On
                chkOption(1).Value = 1
            Else
                ' Off
                chkOption(1).Value = 0
            End If
            
            CMDEdit(0).Enabled = False
            CMDEdit(1).Enabled = False
            cmdUpDown(0).Enabled = False
            cmdUpDown(1).Enabled = False
            End With
        Case 2
            CMDEdit(1).Enabled = True
            If lstUseFunc.ListIndex <= 0 Then
                cmdUpDown(0).Enabled = False
            Else
                cmdUpDown(0).Enabled = True
            End If
            If lstUseFunc.ListCount - 1 = lstUseFunc.ListIndex Then
                cmdUpDown(1).Enabled = False
            Else
                cmdUpDown(1).Enabled = True
            End If
        Case 3
            If lstUnUseFunc.ListCount <> 0 Then
                If lstUnUseFunc.ListCount > 1 Then
                    If mintSelectlstIndex_UnUse% > lstUnUseFunc.ListCount - 1 Then
                        mintSelectlstIndex_UnUse% = lstUnUseFunc.ListCount - 1
                    End If
                    lstUnUseFunc.Selected(mintSelectlstIndex_UnUse%) = True
                Else
                    lstUnUseFunc.Selected(0) = True
                End If
            End If
            If lstUseFunc.ListCount > 0 Then
                If mintSelectlstIndex_Use% < lstUseFunc.ListCount - 1 Then
                    mintSelectlstIndex_Use% = mintSelectlstIndex_Use% + 1
                End If
                If mintSelectlstIndex_Use% >= 0 Then
                    lstUseFunc.Selected(mintSelectlstIndex_Use%) = True
                End If
            End If
        Case 4
            If lstUseFunc.ListCount > 0 Then
                If mintSelectlstIndex_Use% > lstUseFunc.ListCount - 1 Then
                    mintSelectlstIndex_Use% = mintSelectlstIndex_Use% - 1
                End If
                If mintSelectlstIndex_Use% >= 0 Then
                    lstUseFunc.Selected(mintSelectlstIndex_Use%) = True
                End If
            Else
                CMDEdit(1).Enabled = False
                cmdUpDown(0).Enabled = False
                cmdUpDown(1).Enabled = False
            End If
            If lstUseFunc.ListCount > 0 Then
                If mintSelectlstIndex_UnUse% >= 0 Then
                    lstUnUseFunc.Selected(mintSelectlstIndex_UnUse%) = True
                End If
            Else
                lstUnUseFunc.Selected(0) = True
            End If
        Case 5
            If chkOption(0).Value = 1 Then
                chkOption(1).Enabled = True
            Else
                chkOption(1).Enabled = False
            End If
        Case 6
            CMDEdit(0).Enabled = True
        Case Else
    End Select
    
End Sub

' 目的： 変数の初期化を行います。
' 引数： なし
Private Sub InitPara()
    Dim intI As Integer
    Dim intCount As Integer
    '
    Call GetSpeedBarControl(mSpeedBarCntl)
    mSpeedBarSettingBak = mSpeedBarCntl.SpeedBarSetting ' 初期設定を保存
    '
    ' <<< 登録機能数取得 >>>
    With mSpeedBarCntl
        intCount% = 0
        For intI% = 1 To UBound(.SpeedBarConfig)
            If .SpeedBarConfig(intI%).blnRegist = True Then
                intCount% = intCount% + 1
            End If
        Next intI%
        .SpeedBarSetting.intEnableConfigCount% = intCount%
    End With
    
    ' <<< Control Enable Change >>>
    Call ChgEnable(1)
        
    ' Flag Reset
    mblnLoadFlag = False
    mblnUnLoadFlag = False
    mblnFuncChgFlag = False
    mblnOptionChgFlag = False
End Sub

' 目的： lstUseFuncに使用する機能の名称を追加します。
' 引数： なし
Private Sub DrawlstUseFunc()
    Dim intI As Integer
    '
    lstUseFunc.Clear
    '
    With mSpeedBarCntl
    For intI% = 1 To UBound(.SpeedBarConfig)
        If .SpeedBarConfig(intI%).blnRegist = True Then
            lstUseFunc.AddItem .SpeedBarFunc(.SpeedBarConfig(intI%).intRegistNo%).strFuncName$
        End If
    Next intI%
    End With
    '
End Sub

' 目的： lstUnUseFuncに使用する機能の名称を追加します。
' 引数： なし
Private Sub DrawlstUnUseFunc()
    Dim intI As Integer
    '
    lstUnUseFunc.Clear
    '
    With mSpeedBarCntl
    For intI% = 1 To UBound(.SpeedBarFunc)
        ' 機能使用未使用チェック
        If .SpeedBarFunc(intI%).blnEnable = True Then
            ' 使用
            ' SpeedBar登録未登録チェック
            If RegistCheck(intI%) = False Then
                ' 未登録
                lstUnUseFunc.AddItem .SpeedBarFunc(intI%).strFuncName$
            Else
                If .SpeedBarFunc(intI%).blnSeparater = True Then
                    ' 複製作成可能機能
                    lstUnUseFunc.AddItem .SpeedBarFunc(intI%).strFuncName$
                End If
            End If
        End If
    Next intI%
    End With
End Sub

' 目的： ListBoxに使用する機能の名称を表示します。
' 引数： なし
Private Sub InitListBox()
    Call DrawlstUseFunc
    Call DrawlstUnUseFunc
End Sub

' 目的： intRegistNoの配列の値を次の配列に移し替えます。
' 引数： intLstNo =選択しているListIndex + 1
Private Sub IncRegistNo(intLstNo As Integer)
    Dim intI As Integer
    '
    With mSpeedBarCntl
    If intLstNo% >= UBound(.SpeedBarConfig) Then
        Exit Sub
    End If
    For intI% = UBound(.SpeedBarConfig) - 1 To intLstNo% Step -1
        .SpeedBarConfig(intI% + 1) = .SpeedBarConfig(intI%)
    Next intI%
    End With
End Sub

' 目的： intRegistNoの配列の値を前の配列に移し替えます。
' 引数： intLstNo =選択しているListIndex + 1
Private Sub DecRegistNo(intLstNo As Integer)
    Dim intI As Integer
    '
    With mSpeedBarCntl
    For intI% = intLstNo% + 1 To UBound(.SpeedBarConfig)
        .SpeedBarConfig(intI% - 1) = .SpeedBarConfig(intI%)
    Next intI%
    End With
End Sub

' 目的： 選択した項目を上下に１つ移動させます。
' 引数： lstWork  =ListBoxコントロール
'        intUpDown=0:UP
'                  1:Down
'        intLstNo =選択しているListIndex + 1
Private Sub UpDownList(lstWork As ListBox, intUpDown As Integer, intLstNo As Integer)
    Dim mCnfg   As SpeedBarConfigType   '
    '
    If intUpDown% = 0 Then
        ' Up
        mCnfg = mSpeedBarCntl.SpeedBarConfig(intLstNo%)
        Call DecRegistNo(intLstNo%)
        Call IncRegistNo(intLstNo% - 1)
        mSpeedBarCntl.SpeedBarConfig(intLstNo% - 1) = mCnfg
        Call DrawlstUseFunc
        lstUseFunc.Selected(intLstNo% - 2) = True
    Else
        ' Down
        mCnfg = mSpeedBarCntl.SpeedBarConfig(intLstNo%)
        Call DecRegistNo(intLstNo%)
        Call IncRegistNo(intLstNo% + 1)
        mSpeedBarCntl.SpeedBarConfig(intLstNo% + 1) = mCnfg
        Call DrawlstUseFunc
        lstUseFunc.Selected(intLstNo%) = True
    End If
    '
    ' 変更Flag On
    mblnFuncChgFlag = True
End Sub

' 目的： ListBoxに項目を１つ追加します。
' 引数： intLstNo =選択しているListIndex 0～
'       mCnfg = 追加するData
Private Sub AddList(intLstNo As Integer, mCnfg As SpeedBarConfigType)
    Dim mWorkCnfg As SpeedBarConfigType
    Dim intI    As Integer
    '
    If intLstNo% < 0 Then
        ' 何も選択されていない又は、項目に何もない時
        intI% = mSpeedBarCntl.SpeedBarSetting.intEnableConfigCount%
    Else
        ' Listは０が１項目目なので変数の添え字に合わせる
        intI% = intLstNo% + 1
    End If
    Call IncRegistNo(intI%)
    '
    mWorkCnfg = mCnfg
    mWorkCnfg.blnRegist = True
    mSpeedBarCntl.SpeedBarConfig(intI%) = mWorkCnfg
End Sub

' 目的： ListBoxから項目を１つ削除します。
' 引数： lstWork  =ListBoxコントロール
'        intLstNo =選択しているListIndex
Private Sub DelList(intLstNo As Integer)
    Dim intI        As Integer
    Dim mWorkCnfg As SpeedBarConfigType
        '
    If intLstNo% >= 0 Then
        intLstNo% = intLstNo% + 1
    End If
    Call DecRegistNo(intLstNo%)
    '
    With mSpeedBarCntl
    If .SpeedBarSetting.intEnableConfigCount% = 1 Then
        ' 削除するListが最後の１つならFlagでのみ削除にしておく
        intI% = intLstNo%
        mWorkCnfg.blnRegist = False
        mWorkCnfg.intRegistNo% = 0
        mSpeedBarCntl.SpeedBarConfig(intI%) = mWorkCnfg
    End If
    End With
End Sub

' 目的： 機能を登録します。
' 引数： なし
Private Sub AddFunc()
    Dim intRet  As Integer
    Dim mCnfg   As SpeedBarConfigType
    
    ' 現在選択中のListIndexを取得
    mintSelectlstIndex_UnUse% = lstUnUseFunc.ListIndex
    mintSelectlstIndex_Use% = lstUseFunc.ListIndex
    '
    intRet% = SearchFunc%(mintSelectlstIndex_UnUse% + 1)
    If intRet% <> 0 Then
        '
        mCnfg.blnRegist = True
        mCnfg.intRegistNo% = intRet%
        Call ChgArrangement(1)
        Call AddList(lstUseFunc.ListIndex, mCnfg)
        Call DrawlstUseFunc
        Call DrawlstUnUseFunc
        '
        Call ChgEnable(3)
        '
        ' 変更Flag On
        mblnFuncChgFlag = True
    End If

End Sub

' 目的： 機能を１つ未登録にします。
' 引数： なし
Private Sub DelFunc()
    ' 現在選択中のListIndexを取得
    mintSelectlstIndex_Use% = lstUseFunc.ListIndex
    '
    Call DelList(lstUseFunc.ListIndex)
    Call ChgArrangement(0)
    Call DrawlstUseFunc
    Call DrawlstUnUseFunc
    '
    Call ChgEnable(4)
    ' 変更Flag On
    mblnFuncChgFlag = True
End Sub

' 目的： 変更した設定を調べてFlagをSetする
' 引数： なし
Private Sub SetFlag()
    Dim blnRet As Boolean
    
    ' SpeedBarのLoad状態取得
    Call GetSpeedBarLoadFlag(blnRet)
    If blnRet = True Then
        ' Load中
        If mSpeedBarSettingBak.intDispPos% <> mSpeedBarCntl.SpeedBarSetting.intDispPos% Then
            ' SpeedBar起動し直し
            mblnLoadFlag = True
            mblnUnLoadFlag = True
        End If
        If mSpeedBarSettingBak.blnDisplay <> mSpeedBarCntl.SpeedBarSetting.blnDisplay Then
            If mSpeedBarCntl.SpeedBarSetting.blnDisplay = False Then
                ' UnLoadFlag On
                mblnLoadFlag = False
                mblnUnLoadFlag = True
            End If
        End If
        If mblnUnLoadFlag = False Then
            If mSpeedBarSettingBak.blnAutoHide <> mSpeedBarCntl.SpeedBarSetting.blnAutoHide Then
                ' SpeedBar起動し直し
                mblnLoadFlag = True
                mblnUnLoadFlag = True
            End If
        End If
        If mblnUnLoadFlag = False Then
            ' 機能の変更があった時
            If mblnFuncChgFlag = True Then
                ' SpeedBar起動し直し
                mblnLoadFlag = True
                mblnUnLoadFlag = True
            End If
        End If
    Else
        ' UnLoad中
        If mSpeedBarSettingBak.intDispPos% <> mSpeedBarCntl.SpeedBarSetting.intDispPos% Then
            ' SpeedBarLoad
            mblnLoadFlag = True
            mblnUnLoadFlag = False
        End If
        If mSpeedBarSettingBak.blnDisplay <> mSpeedBarCntl.SpeedBarSetting.blnDisplay Then
            If mSpeedBarCntl.SpeedBarSetting.blnDisplay = True Then
                ' LoadFlag On
                mblnLoadFlag = True
                mblnUnLoadFlag = False
            End If
        End If
        If mblnLoadFlag = True Then
            If mSpeedBarSettingBak.blnAutoHide <> mSpeedBarCntl.SpeedBarSetting.blnAutoHide Then
                If mSpeedBarCntl.SpeedBarSetting.blnAutoHide = False Then
                    mblnOptionChgFlag = True
                End If
            End If
        End If
    End If

End Sub

Private Sub chkOption_Click(Index As Integer)
    With mSpeedBarCntl.SpeedBarSetting
    If Index% = 0 Then
        ' Display
        If chkOption(Index%).Value = 1 Then
            ' On
            .blnDisplay = True
        ElseIf chkOption(Index%).Value = 0 Then
            ' Off
            .blnDisplay = False
        End If
        Call ChgEnable(5)
    Else
        ' Invisible
        If chkOption(Index%).Value = 1 Then
            .blnAutoHide = True
        ElseIf chkOption(Index%).Value = 0 Then
            .blnAutoHide = False
        End If
    End If
    End With
End Sub

Private Sub CMDEdit_Click(Index As Integer)
    If Index% = 0 Then
        ' lstUseFuncに追加
        Call AddFunc
    Else
        ' lstUseFuncを削除
        Call DelFunc
    End If
End Sub

Private Sub CMDSave_Click()
    Dim intRet          As Integer
    ' Rep. 2000/07/24 E.Harasawa **
    'Dim intResult       As Integer
    'Dim intLevel        As Integer
    Dim strLogName      As String
    Dim strGroup        As String
    Dim intFuncs()      As Integer
    Dim intResult       As AccountAuthResultConst
    ' **
    Dim blnRet          As Boolean
    
    ' 適応（Apply）ﾎﾞﾀﾝが押された
    SelectFlag% = 3
    If AuthState(AUTH_STATUS_EXEC) = AUTH_NONE Or AuthState(AUTH_STATUS_EXEC) = AUTH_NOW Then
        'まだ、認証していない
        
        'モードの設定
        PassMode = FUNC_EXEC
        
        'フォームの無効化
        Me.Enabled = False
        ' Rep. 2000/07/24 E.Harasawa **
        ''パスワード入力フォームの読込み
        '_hPassIn% = Password.GetNewPassInHandle()
        'Set m_frmPassIn = Password.GetPassInFormInstance(m_hPassIn%)
        ''認証レベルの取得
        'intLevel% = FunctionList.GetFunctionPasswordLevel(MyFuncNo(FUNC_EXEC))
        ''パスワード入力フォームの表示
        'intResult% = Password.PasswordCheck(m_hPassIn, intLevel%)
        'If intResult% = 0 Then
        m_hLogIn% = LoginCheckEx()
        ' Ins. 2000/08/12 E.Harasawa **
        Call SetCurrentLoginHandle(m_hLogIn%)
        ' **
        Set m_frmLogIn = GetLoginFormInstance(m_hLogIn%)
        intResult = LoginCheckStatusEx(m_hLogIn, strLogName, strGroup, intFuncs())
        If intResult = 0 Then
        ' **
            AuthState(AUTH_STATUS_EXEC) = AUTH_NOW
            Exit Sub
        Else
            ' Rep. 2000/07/24 E.Harasawa **
            'Call Password.ReleasePassInHandle(m_hPassIn%)
            'Set m_frmPassIn = Nothing
            ' Del. 2000/08/12 E.Harasawa **
            'Call Account.ReleaseLoginHandle(m_hLogIn)
            ' **
            Set m_frmLogIn = Nothing
            ' **
            Me.Enabled = True
            Me.SetFocus
            AuthState(AUTH_STATUS_EXEC) = AUTH_FINISHED
        End If
    Else
        EditMode = True
    End If
    '
End Sub

Private Sub cmdUpDown_Click(Index As Integer)
    Dim intLstNo As Integer
    '
    intLstNo% = lstUseFunc.ListIndex + 1
    If Index% = 0 Then
        ' Up
        Call UpDownList(lstUseFunc, LIST_UP, intLstNo%)
    Else
        ' Down
        Call UpDownList(lstUseFunc, LIST_DOWN, intLstNo%)
    End If
    '
End Sub

Private Sub lstUnUseFunc_DblClick()
    ' lstUseFuncに追加
    Call CMDEdit_Click(0)
End Sub

Private Sub lstUseFunc_DblClick()
    ' lstUseFuncを削除
    Call CMDEdit_Click(1)
End Sub

Private Sub optBarPos_Click(Index As Integer)
    With mSpeedBarCntl.SpeedBarSetting
    Select Case Index%
        Case 0: .intDispPos% = 1    ' Top
        Case 1: .intDispPos% = 2    ' Bottom
        Case 2: .intDispPos% = 3    ' Left
        Case 3: .intDispPos% = 4    ' Right
    End Select
    End With
End Sub

' 目的：コントロールのキャプションを日本語にする
' 引数：なし
Private Sub ChgJapanMode()
    
    SSTab1.Tab = 1
    SSTab1.Caption = "スピードバーの設定"
    SSTab1.Tab = 0
    SSTab1.Caption = "モニタ カラー設定"
    '
    ExitCommand.Caption = "終了(&X)"
    CMDEdit(0).Caption = "追加(&A)→"
    CMDEdit(1).Caption = "←削除(&D)"
    cmdUpDown(0).Caption = "上(&U)"
    cmdUpDown(1).Caption = "下(&O)"
    cmdSave.Caption = "適用(&P)"
    lblFuncName(0).Caption = "利用できるボタン"
    lblFuncName(1).Caption = "ツールバーのボタン"
    chkOption(0).Caption = "スピードバーの表示"
    chkOption(1).Caption = "自動的に隠す"
    optBarPos(0).Caption = "上"
    optBarPos(1).Caption = "下"
    optBarPos(2).Caption = "左"
    optBarPos(3).Caption = "右"
    fraDisplayPosition.Caption = "スピードバー表示ポジション"
    fraBarSetting.Caption = "スピードバー オプション"
    '
    SSTab1.Font.Size = 12
    SSTab1.Font.Name = FORM_FONT_NAME$
    CMDEdit(0).Width = 1250
    CMDEdit(1).Width = 1250
    lblFuncName(0).Font.Size = 11
    lblFuncName(0).Font.Name = FORM_FONT_NAME$
    lblFuncName(1).Font.Size = 11
    lblFuncName(1).Font.Name = FORM_FONT_NAME$
    chkOption(0).Font.Name = FORM_FONT_NAME$
    chkOption(1).Font.Name = FORM_FONT_NAME$
    optBarPos(0).Font.Name = FORM_FONT_NAME$
    optBarPos(1).Font.Name = FORM_FONT_NAME$
    optBarPos(2).Font.Name = FORM_FONT_NAME$
    optBarPos(3).Font.Name = FORM_FONT_NAME$
    fraDisplayPosition.Font.Size = 12
    fraDisplayPosition.Font.Name = FORM_FONT_NAME$
    fraBarSetting.Font.Size = 12
    fraBarSetting.Font.Name = FORM_FONT_NAME$
    '
    ApplyCommand.Caption = "適用(&A)"
    DefCommand.Caption = "初期設定(&D)"
    SSFrame1.Caption = "エリア＆アイテム選択"
    SSFrame2.Caption = "カラーパレット"
    SSFrame3.Caption = "選択中カラー情報"
    SSFrame4.Caption = "モニタイメージ"
    SSFrame5.Caption = "選択カラー情報"
    SSPanel1(0).Caption = " 変更前"
    SSPanel1(1).Caption = "  現在"
    Label1(0).Caption = "エリア選択"
    Label1(1).Caption = "アイテム選択"
    '
    ApplyCommand.Font.Size = 11
    ApplyCommand.Font.Name = FORM_FONT_NAME$
    ApplyCommand.Width = 1400
    DefCommand.Font.Size = 11
    DefCommand.Font.Name = FORM_FONT_NAME$
    DefCommand.Width = 1400
    SSFrame1.Font.Size = 12
    SSFrame1.Font.Name = FORM_FONT_NAME$
    SSFrame2.Font.Size = 12
    SSFrame2.Font.Name = FORM_FONT_NAME$
    SSFrame3.Font.Size = 12
    SSFrame3.Font.Name = FORM_FONT_NAME$
    SSFrame4.Font.Size = 12
    SSFrame4.Font.Name = FORM_FONT_NAME$
    SSFrame5.Font.Size = 12
    SSFrame5.Font.Name = FORM_FONT_NAME$
    SSPanel1(0).Font.Size = 12
    SSPanel1(0).Font.Name = FORM_FONT_NAME$
    SSPanel1(1).Font.Size = 12
    SSPanel1(1).Font.Name = FORM_FONT_NAME$
    Label1(0).Font.Name = FORM_FONT_NAME$
    Label1(1).Font.Name = FORM_FONT_NAME$

End Sub
