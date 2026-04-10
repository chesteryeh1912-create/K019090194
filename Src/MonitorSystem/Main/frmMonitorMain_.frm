VERSION 5.00
Object = "{D76D7130-4A96-11D3-BD95-D296DC2DD072}#1.0#0"; "Vsflex7D.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmMonitorMain 
   BorderStyle     =   1  '固定(実線)
   Caption         =   "MONITOR MAIN FORM"
   ClientHeight    =   9840
   ClientLeft      =   -120
   ClientTop       =   7560
   ClientWidth     =   15345
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "ＭＳ Ｐゴシック"
      Size            =   9.75
      Charset         =   128
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmMonitorMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  'ﾕｰｻﾞｰ定義
   ScaleHeight     =   656
   ScaleMode       =   3  'ﾋﾟｸｾﾙ
   ScaleWidth      =   1023
   Visible         =   0   'False
   Begin VB.Frame frmSlotInfo 
      Caption         =   "[SlotInfo]"
      Height          =   6735
      Left            =   45
      TabIndex        =   63
      Top             =   3000
      Width           =   3135
      Begin VSFlex7DAOCtl.VSFlexGrid VSFlexGrid2 
         Height          =   6375
         Left            =   60
         TabIndex        =   102
         Top             =   240
         Width           =   3015
         _cx             =   5318
         _cy             =   11245
         _ConvInfo       =   1
         Appearance      =   1
         BorderStyle     =   1
         Enabled         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   0
         BackColor       =   16777215
         ForeColor       =   -2147483640
         BackColorFixed  =   -2147483633
         ForeColorFixed  =   -2147483630
         BackColorSel    =   16777215
         ForeColorSel    =   0
         BackColorBkg    =   -2147483636
         BackColorAlternate=   16777215
         GridColor       =   -2147483633
         GridColorFixed  =   -2147483632
         TreeColor       =   -2147483632
         FloodColor      =   192
         SheetBorder     =   -2147483642
         FocusRect       =   0
         HighLight       =   1
         AllowSelection  =   -1  'True
         AllowBigSelection=   -1  'True
         AllowUserResizing=   0
         SelectionMode   =   1
         GridLines       =   1
         GridLinesFixed  =   2
         GridLineWidth   =   1
         Rows            =   28
         Cols            =   3
         FixedRows       =   1
         FixedCols       =   0
         RowHeightMin    =   0
         RowHeightMax    =   0
         ColWidthMin     =   0
         ColWidthMax     =   0
         ExtendLastCol   =   0   'False
         FormatString    =   $"frmMonitorMain.frx":0442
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
      End
      Begin VB.Label lblSlotInfo1 
         Alignment       =   2  '中央揃え
         BorderStyle     =   1  '実線
         Caption         =   "LUP1"
         Height          =   255
         Index           =   0
         Left            =   510
         TabIndex        =   108
         Top             =   480
         Width           =   1215
      End
      Begin VB.Label lblSlotInfo2 
         Alignment       =   2  '中央揃え
         BorderStyle     =   1  '実線
         Caption         =   "LUP2"
         Height          =   255
         Index           =   0
         Left            =   1755
         TabIndex        =   107
         Top             =   480
         Width           =   1215
      End
   End
   Begin VB.Frame frmEQState 
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1935
      Left            =   45
      TabIndex        =   0
      Top             =   0
      Width           =   15210
      Begin VB.CommandButton cmdAlarmReset 
         Caption         =   "Alarm Reset"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9.75
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   13440
         TabIndex        =   62
         Top             =   135
         Width           =   1575
      End
      Begin VB.CommandButton cmdBuzzerStop 
         Caption         =   "Buzzer Stop"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9.75
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   11880
         TabIndex        =   61
         Top             =   135
         Width           =   1575
      End
      Begin VB.CommandButton cmdSgnlRelease 
         Caption         =   "Signal Tower Release"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9.75
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   10320
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   103
         Top             =   135
         Width           =   1575
      End
      Begin VB.CommandButton cmdTapeOnOff 
         Caption         =   "Tape Off"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9.75
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   8760
         TabIndex        =   60
         Top             =   135
         Width           =   1575
      End
      Begin VB.PictureBox Picture1 
         BeginProperty Font 
            Name            =   "Times New Roman"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1620
         Left            =   70
         Picture         =   "frmMonitorMain.frx":0493
         ScaleHeight     =   1560
         ScaleWidth      =   1965
         TabIndex        =   50
         Top             =   200
         Width           =   2025
      End
      Begin VB.Label lblEQstate1 
         Caption         =   "[Host Mode]"
         Height          =   195
         Index           =   5
         Left            =   120
         TabIndex        =   51
         Top             =   840
         Width           =   1230
      End
      Begin VB.Label lblEQstate 
         Caption         =   "-----"
         Height          =   195
         Index           =   5
         Left            =   1650
         TabIndex        =   52
         Top             =   840
         Width           =   2625
      End
      Begin VB.Label lblEQstate1 
         Caption         =   "[PLC]"
         Height          =   225
         Index           =   0
         Left            =   120
         TabIndex        =   58
         Top             =   120
         Width           =   1455
      End
      Begin VB.Label lblEQstate1 
         Caption         =   "[Mode]"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   57
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label lblEQstate1 
         Caption         =   "[Access Level]"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   56
         Top             =   600
         Width           =   1455
      End
      Begin VB.Label lblEQstate 
         Caption         =   "-----"
         Height          =   255
         Index           =   0
         Left            =   1650
         TabIndex        =   55
         Top             =   120
         Width           =   2350
      End
      Begin VB.Label lblEQstate 
         Caption         =   "-----"
         Height          =   255
         Index           =   1
         Left            =   1650
         TabIndex        =   54
         Top             =   360
         Width           =   2600
      End
      Begin VB.Label lblEQstate 
         Caption         =   "-----"
         Height          =   255
         Index           =   2
         Left            =   1650
         TabIndex        =   53
         Top             =   600
         Width           =   2355
      End
      Begin VB.Label lblMsgText 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  '透明
         ForeColor       =   &H000000FF&
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   99
         Top             =   840
         Width           =   8415
      End
      Begin VB.Label lblMsgText 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  '透明
         ForeColor       =   &H000000FF&
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   98
         Top             =   600
         Width           =   8415
      End
      Begin VB.Label lblMsgText 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  '透明
         ForeColor       =   &H000000FF&
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   97
         Top             =   360
         Width           =   8415
      End
      Begin VB.Label lblMsgText 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  '透明
         ForeColor       =   &H000000FF&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   96
         Top             =   120
         Width           =   8415
      End
   End
   Begin VB.Frame frmPeelST 
      Caption         =   "[Peel ST]"
      Height          =   7815
      Left            =   10170
      TabIndex        =   64
      Top             =   1920
      Width           =   5100
      Begin VB.Frame frmPeelST1 
         Caption         =   "[Class]"
         Height          =   6375
         Left            =   40
         TabIndex        =   67
         Top             =   1320
         Width           =   5000
         Begin VB.VScrollBar ListScroll 
            Height          =   1095
            Left            =   4200
            TabIndex        =   74
            TabStop         =   0   'False
            Top             =   1440
            Width           =   555
         End
         Begin VB.CommandButton cmdScroll0 
            Caption         =   "∧"
            Height          =   555
            Left            =   4200
            Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
            TabIndex        =   73
            Top             =   840
            Width           =   555
         End
         Begin VB.CommandButton cmdScroll1 
            Caption         =   "∨"
            Height          =   555
            Left            =   4200
            Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
            TabIndex        =   72
            Top             =   2520
            Width           =   555
         End
         Begin VB.OptionButton Option1 
            Caption         =   "Other"
            Height          =   495
            Index           =   2
            Left            =   3120
            TabIndex        =   71
            Top             =   240
            Width           =   1335
         End
         Begin VB.OptionButton Option1 
            Caption         =   "PeelHead"
            Height          =   495
            Index           =   1
            Left            =   1680
            TabIndex        =   70
            Top             =   240
            Width           =   1335
         End
         Begin VB.OptionButton Option1 
            Caption         =   "PeelSlide"
            Height          =   495
            Index           =   0
            Left            =   240
            TabIndex        =   69
            Top             =   240
            Value           =   -1  'True
            Width           =   1335
         End
         Begin VSFlex7DAOCtl.VSFlexGrid VSFlexGrid1 
            Height          =   5415
            Left            =   120
            TabIndex        =   68
            Top             =   840
            Width           =   4550
            _cx             =   8026
            _cy             =   9551
            _ConvInfo       =   1
            Appearance      =   1
            BorderStyle     =   1
            Enabled         =   -1  'True
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "ＭＳ Ｐゴシック"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MousePointer    =   0
            BackColor       =   12648447
            ForeColor       =   -2147483640
            BackColorFixed  =   -2147483633
            ForeColorFixed  =   -2147483630
            BackColorSel    =   65280
            ForeColorSel    =   0
            BackColorBkg    =   -2147483636
            BackColorAlternate=   8454143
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
            SelectionMode   =   1
            GridLines       =   1
            GridLinesFixed  =   2
            GridLineWidth   =   1
            Rows            =   50
            Cols            =   3
            FixedRows       =   1
            FixedCols       =   0
            RowHeightMin    =   0
            RowHeightMax    =   0
            ColWidthMin     =   0
            ColWidthMax     =   0
            ExtendLastCol   =   0   'False
            FormatString    =   $"frmMonitorMain.frx":A5B5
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
         End
      End
      Begin VB.Label lblPeelST2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '実線
         Height          =   255
         Index           =   3
         Left            =   1320
         TabIndex        =   95
         Top             =   840
         Width           =   3495
      End
      Begin VB.Label lblPeelST1 
         Caption         =   "Product 2"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   94
         Top             =   840
         Width           =   975
      End
      Begin VB.Label lblPeelST1 
         Caption         =   "Product 1"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   93
         Top             =   240
         Width           =   975
      End
      Begin VB.Label lblPeelST2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '実線
         Height          =   255
         Index           =   2
         Left            =   1320
         TabIndex        =   92
         Top             =   240
         Width           =   3495
      End
      Begin VB.Label lblPeelST1 
         Caption         =   "Recipe ID 2"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   83
         Top             =   1080
         Width           =   975
      End
      Begin VB.Label lblPeelST2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '実線
         Height          =   255
         Index           =   1
         Left            =   1320
         TabIndex        =   82
         Top             =   1080
         Width           =   3495
      End
      Begin VB.Label lblPeelST2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '実線
         Height          =   255
         Index           =   0
         Left            =   1320
         TabIndex        =   66
         Top             =   480
         Width           =   3495
      End
      Begin VB.Label lblPeelST1 
         Caption         =   "Recipe ID 1"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   65
         Top             =   480
         Width           =   975
      End
   End
   Begin VB.Timer timSubMain 
      Interval        =   50
      Left            =   480
      Top             =   0
   End
   Begin VB.Timer timMonitorMain 
      Enabled         =   0   'False
      Left            =   0
      Top             =   0
   End
   Begin VB.Frame frmMonitor 
      Height          =   7815
      Index           =   5
      Left            =   3180
      TabIndex        =   1
      Top             =   1920
      Width           =   6990
      Begin VB.PictureBox picWafer2 
         Appearance      =   0  'ﾌﾗｯﾄ
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   0  'なし
         ForeColor       =   &H80000008&
         Height          =   600
         Index           =   4
         Left            =   3360
         Picture         =   "frmMonitorMain.frx":A605
         ScaleHeight     =   600
         ScaleWidth      =   600
         TabIndex        =   89
         Top             =   2340
         Visible         =   0   'False
         Width           =   600
      End
      Begin VB.PictureBox picWafer 
         Appearance      =   0  'ﾌﾗｯﾄ
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   0  'なし
         ForeColor       =   &H80000008&
         Height          =   600
         Index           =   4
         Left            =   2700
         Picture         =   "frmMonitorMain.frx":B907
         ScaleHeight     =   600
         ScaleWidth      =   600
         TabIndex        =   79
         Top             =   2340
         Visible         =   0   'False
         Width           =   600
      End
      Begin VB.PictureBox picWafer2 
         Appearance      =   0  'ﾌﾗｯﾄ
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   0  'なし
         ForeColor       =   &H80000008&
         Height          =   600
         Index           =   6
         Left            =   5640
         Picture         =   "frmMonitorMain.frx":CC09
         ScaleHeight     =   600
         ScaleWidth      =   600
         TabIndex        =   91
         Top             =   2580
         Visible         =   0   'False
         Width           =   600
      End
      Begin VB.PictureBox picWafer2 
         Appearance      =   0  'ﾌﾗｯﾄ
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   0  'なし
         ForeColor       =   &H80000008&
         Height          =   600
         Index           =   5
         Left            =   360
         Picture         =   "frmMonitorMain.frx":DF0B
         ScaleHeight     =   600
         ScaleWidth      =   600
         TabIndex        =   90
         Top             =   2340
         Visible         =   0   'False
         Width           =   600
      End
      Begin VB.PictureBox picWafer2 
         Appearance      =   0  'ﾌﾗｯﾄ
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   0  'なし
         ForeColor       =   &H80000008&
         Height          =   600
         Index           =   3
         Left            =   3600
         Picture         =   "frmMonitorMain.frx":F20D
         ScaleHeight     =   600
         ScaleWidth      =   600
         TabIndex        =   88
         Top             =   4860
         Visible         =   0   'False
         Width           =   600
      End
      Begin VB.PictureBox picWafer2 
         Appearance      =   0  'ﾌﾗｯﾄ
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   0  'なし
         ForeColor       =   &H80000008&
         Height          =   600
         Index           =   2
         Left            =   5160
         Picture         =   "frmMonitorMain.frx":1050F
         ScaleHeight     =   600
         ScaleWidth      =   600
         TabIndex        =   87
         Top             =   5460
         Visible         =   0   'False
         Width           =   600
      End
      Begin VB.PictureBox picCasette 
         Appearance      =   0  'ﾌﾗｯﾄ
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   0  'なし
         ForeColor       =   &H80000008&
         Height          =   450
         Index           =   1
         Left            =   2640
         Picture         =   "frmMonitorMain.frx":11811
         ScaleHeight     =   450
         ScaleWidth      =   960
         TabIndex        =   86
         Top             =   6360
         Visible         =   0   'False
         Width           =   960
      End
      Begin VB.PictureBox picCasette 
         Appearance      =   0  'ﾌﾗｯﾄ
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   0  'なし
         ForeColor       =   &H80000008&
         Height          =   450
         Index           =   0
         Left            =   720
         Picture         =   "frmMonitorMain.frx":12ED3
         ScaleHeight     =   450
         ScaleWidth      =   960
         TabIndex        =   85
         Top             =   6360
         Visible         =   0   'False
         Width           =   960
      End
      Begin VB.PictureBox picWafer 
         Appearance      =   0  'ﾌﾗｯﾄ
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   0  'なし
         ForeColor       =   &H80000008&
         Height          =   600
         Index           =   5
         Left            =   1020
         Picture         =   "frmMonitorMain.frx":14595
         ScaleHeight     =   600
         ScaleWidth      =   600
         TabIndex        =   81
         Top             =   2340
         Visible         =   0   'False
         Width           =   600
      End
      Begin VB.PictureBox picWafer 
         Appearance      =   0  'ﾌﾗｯﾄ
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   0  'なし
         ForeColor       =   &H80000008&
         Height          =   600
         Index           =   6
         Left            =   4980
         Picture         =   "frmMonitorMain.frx":15897
         ScaleHeight     =   600
         ScaleWidth      =   600
         TabIndex        =   80
         Top             =   2580
         Visible         =   0   'False
         Width           =   600
      End
      Begin VB.PictureBox picWafer 
         Appearance      =   0  'ﾌﾗｯﾄ
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   0  'なし
         ForeColor       =   &H80000008&
         Height          =   600
         Index           =   3
         Left            =   2820
         Picture         =   "frmMonitorMain.frx":16B99
         ScaleHeight     =   600
         ScaleWidth      =   600
         TabIndex        =   78
         Top             =   4860
         Visible         =   0   'False
         Width           =   600
      End
      Begin VB.PictureBox picWafer 
         Appearance      =   0  'ﾌﾗｯﾄ
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   0  'なし
         ForeColor       =   &H80000008&
         Height          =   600
         Index           =   2
         Left            =   5820
         Picture         =   "frmMonitorMain.frx":17E9B
         ScaleHeight     =   600
         ScaleWidth      =   600
         TabIndex        =   77
         Top             =   5460
         Visible         =   0   'False
         Width           =   600
      End
      Begin VB.Frame frmLaser 
         Caption         =   "[Laser]"
         Height          =   1095
         Left            =   120
         TabIndex        =   2
         Top             =   120
         Width           =   6735
         Begin MSComctlLib.ProgressBar ProgressBar1 
            Height          =   255
            Left            =   1200
            TabIndex        =   59
            Top             =   720
            Width           =   4815
            _ExtentX        =   8493
            _ExtentY        =   450
            _Version        =   393216
            Appearance      =   1
            Scrolling       =   1
         End
         Begin VB.Label Label1 
            Caption         =   "Processing"
            Height          =   255
            Left            =   120
            TabIndex        =   111
            Top             =   720
            Width           =   975
         End
         Begin VB.Label lblFilename 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '実線
            Height          =   255
            Left            =   4200
            TabIndex        =   3
            Top             =   240
            Width           =   2175
         End
         Begin VB.Label lblCurrent1 
            Caption         =   "Current"
            Height          =   255
            Left            =   120
            TabIndex        =   13
            Top             =   240
            Width           =   975
         End
         Begin VB.Label lblSpeed1 
            Caption         =   "Speed"
            Height          =   255
            Left            =   120
            TabIndex        =   12
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblCurrent2 
            Caption         =   "A"
            Height          =   255
            Left            =   2160
            TabIndex        =   11
            Top             =   240
            Width           =   735
         End
         Begin VB.Label lblSpeed2 
            Caption         =   "mm/sec"
            Height          =   255
            Left            =   2160
            TabIndex        =   10
            Top             =   480
            Width           =   735
         End
         Begin VB.Label lbelExecTime1 
            Caption         =   "Exec time"
            Height          =   255
            Left            =   3120
            TabIndex        =   9
            Top             =   480
            Width           =   975
         End
         Begin VB.Label lblFilename1 
            Caption         =   "File name"
            Height          =   255
            Left            =   3120
            TabIndex        =   8
            Top             =   240
            Width           =   975
         End
         Begin VB.Label lbelExecTime2 
            Caption         =   "sec"
            Height          =   255
            Left            =   5160
            TabIndex        =   7
            Top             =   480
            Width           =   735
         End
         Begin VB.Label lblCurrent 
            Alignment       =   1  '右揃え
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '実線
            Height          =   255
            Left            =   1200
            TabIndex        =   6
            Top             =   240
            Width           =   855
         End
         Begin VB.Label lblSpeed 
            Alignment       =   1  '右揃え
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '実線
            Height          =   255
            Left            =   1200
            TabIndex        =   5
            Top             =   480
            Width           =   855
         End
         Begin VB.Label lbelExecTime 
            Alignment       =   1  '右揃え
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  '実線
            Height          =   255
            Left            =   4200
            TabIndex        =   4
            Top             =   480
            Width           =   855
         End
      End
      Begin VB.Label lblSlotInfo2 
         Alignment       =   2  '中央揃え
         Appearance      =   0  'ﾌﾗｯﾄ
         BackColor       =   &H80000005&
         BorderStyle     =   1  '実線
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   2520
         TabIndex        =   101
         Top             =   6840
         Width           =   1215
      End
      Begin VB.Label lblSlotInfo1 
         Alignment       =   2  '中央揃え
         Appearance      =   0  'ﾌﾗｯﾄ
         BackColor       =   &H80000005&
         BorderStyle     =   1  '実線
         ForeColor       =   &H80000008&
         Height          =   255
         Index           =   1
         Left            =   600
         TabIndex        =   100
         Top             =   6840
         Width           =   1215
      End
      Begin VB.Shape shpPosition 
         BackStyle       =   1  '不透明
         Height          =   975
         Index           =   4
         Left            =   2520
         Shape           =   3  '円
         Top             =   2160
         Width           =   975
      End
      Begin VB.Label lblState 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   6
         Left            =   5040
         TabIndex        =   34
         Top             =   4320
         Width           =   1695
      End
      Begin VB.Label lblSlot 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '実線
         Height          =   255
         Index           =   6
         Left            =   4560
         TabIndex        =   33
         Top             =   4320
         Width           =   495
      End
      Begin VB.Label lblWaferID 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '実線
         Height          =   255
         Index           =   6
         Left            =   4560
         TabIndex        =   32
         Top             =   3720
         Width           =   2190
      End
      Begin VB.Label lblWaferID1 
         Caption         =   "WaferID"
         Height          =   255
         Index           =   6
         Left            =   4560
         TabIndex        =   30
         Top             =   3480
         Width           =   1575
      End
      Begin VB.Label lblSlot1 
         Caption         =   "Slot   State"
         Height          =   255
         Index           =   6
         Left            =   4560
         TabIndex        =   31
         Top             =   4080
         Width           =   1335
      End
      Begin VB.Label lblLaserONOFF 
         Alignment       =   2  '中央揃え
         Appearance      =   0  'ﾌﾗｯﾄ
         BackColor       =   &H00FF00FF&
         BorderStyle     =   1  '実線
         Caption         =   "Laser ON"
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   2520
         TabIndex        =   84
         Top             =   3360
         Width           =   1455
      End
      Begin VB.Shape shpLaserHood 
         Height          =   2775
         Left            =   4440
         Top             =   2040
         Width           =   2415
      End
      Begin VB.Shape shpPosition 
         BackStyle       =   1  '不透明
         Height          =   975
         Index           =   5
         Left            =   4800
         Shape           =   3  '円
         Top             =   2400
         Width           =   975
      End
      Begin VB.Label lblLaserHood 
         Alignment       =   2  '中央揃え
         Caption         =   $"frmMonitorMain.frx":1919D
         Height          =   255
         Left            =   4560
         TabIndex        =   76
         Top             =   2160
         Width           =   2295
      End
      Begin VB.Label lblGlassCollection1 
         Alignment       =   2  '中央揃え
         Appearance      =   0  'ﾌﾗｯﾄ
         BackColor       =   &H0000FF00&
         BorderStyle     =   1  '実線
         Caption         =   $"frmMonitorMain.frx":191AD
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   4800
         TabIndex        =   75
         Top             =   1560
         Width           =   1695
      End
      Begin VB.Label lblLUPCover 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '実線
         Height          =   255
         Index           =   0
         Left            =   960
         TabIndex        =   49
         Top             =   7320
         Width           =   975
      End
      Begin VB.Label lblLUPCover1 
         Caption         =   "Cover"
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   48
         Top             =   7320
         Width           =   615
      End
      Begin VB.Label lblLUPCover 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '実線
         Height          =   255
         Index           =   1
         Left            =   2880
         TabIndex        =   47
         Top             =   7320
         Width           =   975
      End
      Begin VB.Shape shpGlassCollection 
         Height          =   700
         Left            =   4440
         Top             =   1250
         Width           =   2415
      End
      Begin VB.Label lblGlassCollection 
         Alignment       =   2  '中央揃え
         Caption         =   "Glass Collection"
         Height          =   255
         Left            =   4440
         TabIndex        =   45
         Top             =   1320
         Width           =   2415
      End
      Begin VB.Shape shpPosition 
         BackStyle       =   1  '不透明
         Height          =   975
         Index           =   0
         Left            =   480
         Top             =   6240
         Width           =   1455
      End
      Begin VB.Shape shpPosition 
         BackStyle       =   1  '不透明
         Height          =   975
         Index           =   1
         Left            =   2400
         Top             =   6240
         Width           =   1455
      End
      Begin VB.Shape shpPosition 
         BackStyle       =   1  '不透明
         Height          =   975
         Index           =   2
         Left            =   5640
         Shape           =   3  '円
         Top             =   5280
         Width           =   975
      End
      Begin VB.Label lblState 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   3
         Left            =   840
         TabIndex        =   44
         Top             =   5520
         Width           =   1695
      End
      Begin VB.Label lblSlot 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '実線
         Height          =   255
         Index           =   3
         Left            =   360
         TabIndex        =   43
         Top             =   5520
         Width           =   495
      End
      Begin VB.Label lblWaferID 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '実線
         Height          =   255
         Index           =   3
         Left            =   360
         TabIndex        =   42
         Top             =   4920
         Width           =   2160
      End
      Begin VB.Label lblSlot1 
         Caption         =   "Slot   State"
         Height          =   255
         Index           =   3
         Left            =   360
         TabIndex        =   41
         Top             =   5280
         Width           =   1335
      End
      Begin VB.Label lblWaferID1 
         Caption         =   "WaferID"
         Height          =   255
         Index           =   3
         Left            =   360
         TabIndex        =   40
         Top             =   4680
         Width           =   1575
      End
      Begin VB.Label lblState 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   5040
         TabIndex        =   39
         Top             =   7200
         Width           =   1695
      End
      Begin VB.Label lblSlot 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '実線
         Height          =   255
         Index           =   2
         Left            =   4560
         TabIndex        =   38
         Top             =   7200
         Width           =   495
      End
      Begin VB.Label lblWaferID 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '実線
         Height          =   255
         Index           =   2
         Left            =   4560
         TabIndex        =   37
         Top             =   6600
         Width           =   2175
      End
      Begin VB.Label lblSlot1 
         Caption         =   "Slot   State"
         Height          =   255
         Index           =   2
         Left            =   4560
         TabIndex        =   36
         Top             =   6960
         Width           =   1335
      End
      Begin VB.Label lblWaferID1 
         Caption         =   "WaferID"
         Height          =   255
         Index           =   2
         Left            =   4560
         TabIndex        =   35
         Top             =   6360
         Width           =   1575
      End
      Begin VB.Label lblState 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   4
         Left            =   2640
         TabIndex        =   24
         Top             =   1920
         Width           =   1695
      End
      Begin VB.Label lblSlot 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '実線
         Height          =   255
         Index           =   4
         Left            =   2160
         TabIndex        =   23
         Top             =   1920
         Width           =   495
      End
      Begin VB.Label lblWaferID 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '実線
         Height          =   255
         Index           =   4
         Left            =   2160
         TabIndex        =   22
         Top             =   1440
         Width           =   1935
      End
      Begin VB.Label lblSlot1 
         BackStyle       =   0  '透明
         Caption         =   "Slot   State"
         Height          =   255
         Index           =   4
         Left            =   2160
         TabIndex        =   21
         Top             =   1680
         Width           =   1335
      End
      Begin VB.Label lblWaferID1 
         Caption         =   "WaferID"
         Height          =   255
         Index           =   4
         Left            =   2160
         TabIndex        =   20
         Top             =   1200
         Width           =   1575
      End
      Begin VB.Shape shpPosition 
         BackStyle       =   1  '不透明
         Height          =   975
         Index           =   6
         Left            =   840
         Shape           =   3  '円
         Top             =   2160
         Width           =   975
      End
      Begin VB.Label lblLaserPosition 
         Alignment       =   2  '中央揃え
         Caption         =   "Laser Position"
         Height          =   255
         Left            =   2280
         TabIndex        =   19
         Top             =   3120
         Width           =   1455
      End
      Begin VB.Label lblPeelingPosition 
         Alignment       =   2  '中央揃え
         Caption         =   "Peeling Position"
         Height          =   255
         Left            =   600
         TabIndex        =   18
         Top             =   1920
         Width           =   1455
      End
      Begin VB.Label lblState 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '実線
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   5
         Left            =   600
         TabIndex        =   29
         Top             =   3960
         Width           =   1695
      End
      Begin VB.Label lblSlot 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '実線
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   28
         Top             =   3960
         Width           =   495
      End
      Begin VB.Label lblWaferID 
         Alignment       =   2  '中央揃え
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '実線
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   27
         Top             =   3345
         Width           =   2175
      End
      Begin VB.Label lblWaferID1 
         BackStyle       =   0  '透明
         Caption         =   "WaferID"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   25
         Top             =   3120
         Width           =   1575
      End
      Begin VB.Shape shpTransferRobot 
         Height          =   2775
         Left            =   4440
         Top             =   4920
         Width           =   2415
      End
      Begin VB.Shape shpPosition 
         BackStyle       =   1  '不透明
         Height          =   975
         Index           =   3
         Left            =   2640
         Shape           =   3  '円
         Top             =   4680
         Width           =   975
      End
      Begin VB.Shape shpAlignmentStage 
         Height          =   1575
         Left            =   240
         Top             =   4320
         Width           =   3855
      End
      Begin VB.Shape shpLUP2 
         Height          =   1815
         Left            =   2160
         Top             =   5880
         Width           =   1935
      End
      Begin VB.Shape shpLUP1 
         Height          =   1815
         Left            =   240
         Top             =   5880
         Width           =   1935
      End
      Begin VB.Label lblAlignmentStage1 
         Alignment       =   2  '中央揃え
         Caption         =   "Alignment Stage"
         Height          =   255
         Left            =   240
         TabIndex        =   14
         Top             =   4440
         Width           =   3735
      End
      Begin VB.Label lblLUP1 
         Alignment       =   2  '中央揃え
         Caption         =   "LUP1"
         Height          =   255
         Left            =   240
         TabIndex        =   15
         Top             =   6000
         Width           =   1815
      End
      Begin VB.Label lblLUP2 
         Alignment       =   2  '中央揃え
         Caption         =   "LUP2"
         Height          =   255
         Left            =   2160
         TabIndex        =   16
         Top             =   6000
         Width           =   1815
      End
      Begin VB.Label lblTransferRobot 
         Alignment       =   2  '中央揃え
         Caption         =   "Transfer Robot"
         Height          =   255
         Left            =   4440
         TabIndex        =   17
         Top             =   5040
         Width           =   2415
      End
      Begin VB.Label lblLUPCover1 
         Caption         =   "Cover"
         Height          =   255
         Index           =   1
         Left            =   2280
         TabIndex        =   46
         Top             =   7320
         Width           =   615
      End
      Begin VB.Shape shpTurnTable 
         BorderWidth     =   2
         Height          =   2775
         Left            =   720
         Shape           =   3  '円
         Top             =   1200
         Width           =   2895
      End
      Begin VB.Label lblSlot1 
         Caption         =   "Slot   State"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   26
         Top             =   3720
         Width           =   1335
      End
   End
   Begin VB.Frame fraWaferMode 
      Caption         =   "[ProcessMode]"
      Height          =   1035
      Left            =   45
      TabIndex        =   104
      Top             =   1920
      Width           =   3135
      Begin VB.Label lblEQstate 
         Caption         =   "-----"
         Height          =   375
         Index           =   4
         Left            =   1740
         TabIndex        =   110
         Top             =   615
         Width           =   1275
      End
      Begin VB.Label lblEQstate1 
         Caption         =   "[Parameter ID]"
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   109
         Top             =   615
         Width           =   1230
      End
      Begin VB.Label lblEQstate 
         Caption         =   "-----"
         Height          =   255
         Index           =   3
         Left            =   1740
         TabIndex        =   106
         Top             =   270
         Width           =   1275
      End
      Begin VB.Label lblEQstate1 
         Caption         =   "[Wafer Size]"
         Height          =   195
         Index           =   3
         Left            =   120
         TabIndex        =   105
         Top             =   270
         Width           =   1020
      End
   End
   Begin VB.Menu mnuSystems 
      Caption         =   "SYSTEM(&S)"
      Begin VB.Menu mnuSystem 
         Caption         =   "Account Edit"
         Index           =   0
         Shortcut        =   ^O
      End
      Begin VB.Menu mnuSystem 
         Caption         =   "Password"
         Index           =   1
         Begin VB.Menu mnuPassword 
            Caption         =   "Password Edit"
            Index           =   0
            Shortcut        =   ^P
         End
         Begin VB.Menu mnuPassword 
            Caption         =   "Function Level Edit"
            Index           =   1
            Shortcut        =   ^F
         End
      End
      Begin VB.Menu mnuSystem 
         Caption         =   "Clock Setting"
         Index           =   2
         Shortcut        =   ^T
      End
      Begin VB.Menu mnuSystem 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu mnuSystem 
         Caption         =   "Display Design Setting"
         Index           =   4
         Shortcut        =   ^D
      End
      Begin VB.Menu mnuSystem 
         Caption         =   "Bath Name Setting"
         Index           =   5
         Shortcut        =   {F5}
      End
      Begin VB.Menu mnuSystem 
         Caption         =   "-"
         Index           =   6
      End
      Begin VB.Menu mnuSystem 
         Caption         =   "HSMS Communication Parameter"
         Index           =   7
         Shortcut        =   {F4}
      End
      Begin VB.Menu mnuSystem 
         Caption         =   "-"
         Index           =   8
      End
      Begin VB.Menu mnuLogin 
         Caption         =   "Log-In"
         Index           =   0
         Shortcut        =   +^{F11}
      End
      Begin VB.Menu mnuLogin 
         Caption         =   "Log-Out"
         Index           =   1
      End
      Begin VB.Menu mnuLogin 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu mnuExitMonitor 
         Caption         =   "Exit Monitor"
         Index           =   0
         Shortcut        =   +^{F1}
      End
   End
   Begin VB.Menu mnuProcesss 
      Caption         =   "PROCESS(&P)"
      Begin VB.Menu mnuProcess 
         Caption         =   "Load-In"
         Index           =   0
         Shortcut        =   ^L
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "Lot-ID Input"
         Index           =   1
         Shortcut        =   {F6}
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "Lot Reserve Maintenance"
         Index           =   2
         Shortcut        =   ^Q
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "Lot Cancel"
         Index           =   3
         Shortcut        =   ^C
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "Lot Out"
         Index           =   4
         Shortcut        =   %{BKSP}
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "Data Maintenance"
         Index           =   5
         Shortcut        =   ^M
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "Positioner Editor"
         Index           =   6
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "Wafer Maintenance"
         Index           =   7
         Shortcut        =   +{F8}
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "Process Glass Information"
         Index           =   8
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "Recipe Table"
         Index           =   9
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "Erase Glass Data Monitor"
         Index           =   10
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "HSMS Communication Monitor"
         Index           =   11
      End
      Begin VB.Menu mnuProcess 
         Caption         =   "EQ Alarm Monitor"
         Index           =   12
      End
      Begin VB.Menu mnuPIOSignalMenu 
         Caption         =   "PIOSignalScreen"
         Begin VB.Menu mnuPIOSignal 
            Caption         =   "Loader"
            Index           =   0
         End
         Begin VB.Menu mnuPIOSignal 
            Caption         =   "Unloader"
            Index           =   1
         End
      End
      Begin VB.Menu mnuPopup 
         Caption         =   "Popup Menu"
         Begin VB.Menu mnuBatch 
            Caption         =   "Batch History"
            Index           =   0
         End
         Begin VB.Menu mnuMaintenances 
            Caption         =   "Data Maintenance"
            Begin VB.Menu mnuMaintenance 
               Caption         =   "Data Erase"
               Index           =   0
            End
            Begin VB.Menu mnuMaintenance 
               Caption         =   "Data Edit"
               Index           =   1
               Begin VB.Menu mnuMaintenanceEdit 
                  Caption         =   "Position Data"
                  Index           =   0
               End
               Begin VB.Menu mnuMaintenanceEdit 
                  Caption         =   "Batch Data"
                  Index           =   1
               End
            End
         End
         Begin VB.Menu mnuLotReserves 
            Caption         =   "Lot Reserve"
            Begin VB.Menu mnuLotReserve 
               Caption         =   "Input Reserve"
               Index           =   0
            End
            Begin VB.Menu mnuLotReserve 
               Caption         =   "Output Reserve"
               Index           =   1
            End
         End
      End
   End
   Begin VB.Menu mnuEqLists 
      Caption         =   "EQLIST(&L)"
      Begin VB.Menu mnuEqList 
         Caption         =   "Parameter List"
         Index           =   0
         Begin VB.Menu mnuParameter 
            Caption         =   "Set-Value List"
            Index           =   0
            Shortcut        =   ^V
         End
         Begin VB.Menu mnuParameter 
            Caption         =   "Equipment List"
            Index           =   1
            Shortcut        =   ^E
         End
         Begin VB.Menu mnuParameter 
            Caption         =   "PsiocsNT List"
            Index           =   2
            Shortcut        =   ^I
         End
      End
      Begin VB.Menu mnuEqList 
         Caption         =   "Etc Monitor"
         Index           =   1
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "Alarm List"
            Index           =   0
            Shortcut        =   ^A
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "Rex Analog Information"
            Index           =   1
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "Flow Analog Information"
            Index           =   2
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "Other Analog Information"
            Index           =   3
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "Arm List"
            Index           =   4
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "-"
            Index           =   5
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "Slot Information"
            Index           =   6
            Begin VB.Menu mnuSMIFMonitor 
               Caption         =   "LD-OPENNER"
               Index           =   0
               Shortcut        =   ^{F11}
            End
            Begin VB.Menu mnuSMIFMonitor 
               Caption         =   "ULD-OPENNER"
               Index           =   1
               Shortcut        =   ^{F12}
            End
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "RFID information"
            Index           =   7
            Begin VB.Menu mnuRFIDOperation 
               Caption         =   "Loader"
               Index           =   0
            End
            Begin VB.Menu mnuRFIDOperation 
               Caption         =   "Unloader"
               Index           =   1
            End
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "-"
            Index           =   8
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "Graph Monitor"
            Index           =   9
            Shortcut        =   ^G
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "PipeLine Monitor"
            Index           =   10
            Shortcut        =   {F7}
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "AGV Monitor"
            Index           =   11
            Shortcut        =   {F8}
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "IO Monitor"
            Index           =   12
            Shortcut        =   {F9}
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "FFU Monitor"
            Index           =   13
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "-"
            Index           =   14
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "Arm Moving Time"
            Index           =   15
            Shortcut        =   {F11}
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "Pump Status"
            Index           =   16
            Shortcut        =   {F12}
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "-"
            Index           =   17
         End
         Begin VB.Menu mnuEtcMonitor 
            Caption         =   "PsiocsNT Schedule"
            Index           =   18
            Shortcut        =   ^U
         End
      End
   End
   Begin VB.Menu mnuModes 
      Caption         =   "MODE(&M)"
      Begin VB.Menu mnuMode 
         Caption         =   "Mode Change"
         Index           =   0
         Shortcut        =   ^N
      End
      Begin VB.Menu mnuMode 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu mnuMode 
         Caption         =   "Bath Chemical Change"
         Index           =   2
         Shortcut        =   ^J
      End
      Begin VB.Menu mnuMode 
         Caption         =   "Bath On/Off Change"
         Index           =   3
         Shortcut        =   ^B
      End
      Begin VB.Menu mnuMode 
         Caption         =   "-"
         Index           =   4
      End
      Begin VB.Menu mnuMode 
         Caption         =   "In-Line Mode"
         Index           =   5
      End
   End
   Begin VB.Menu mnuRecipes 
      Caption         =   "RECIPE(&R)"
      Begin VB.Menu mnuRecipe 
         Caption         =   "Recipe Editer"
         Index           =   0
         Shortcut        =   ^R
      End
      Begin VB.Menu mnuRecipe 
         Caption         =   "StepQDR Editer"
         Index           =   1
         Shortcut        =   ^S
      End
      Begin VB.Menu mnuRecipe 
         Caption         =   "Protection Step Editer"
         Index           =   2
         Shortcut        =   +{F6}
      End
      Begin VB.Menu mnuRecipe 
         Caption         =   "StepFRD Editer"
         Index           =   3
      End
      Begin VB.Menu mnuRecipe 
         Caption         =   "-"
         Index           =   4
      End
      Begin VB.Menu mnuRecipe 
         Caption         =   "Step QDR Viewer"
         Index           =   5
         Shortcut        =   ^K
      End
      Begin VB.Menu mnuRecipe 
         Caption         =   "Protection Step Viewer"
         Index           =   6
         Shortcut        =   +{F7}
      End
   End
   Begin VB.Menu mnuDataBases 
      Caption         =   "DATA-BASE(&D)"
      Begin VB.Menu mnuDataBase 
         Caption         =   "DataBase Utility"
         Index           =   0
         Shortcut        =   ^H
      End
   End
   Begin VB.Menu mnuHosts 
      Caption         =   "HOST MENU(&H)"
      Begin VB.Menu mnuHost 
         Caption         =   "HostRealMessageList"
         Index           =   0
         Shortcut        =   {F2}
      End
      Begin VB.Menu mnuHost 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu mnuHost 
         Caption         =   "HostEventList"
         Index           =   2
         Shortcut        =   ^W
      End
      Begin VB.Menu mnuHost 
         Caption         =   "HostEventEnable"
         Index           =   3
         Shortcut        =   ^X
      End
      Begin VB.Menu mnuHost 
         Caption         =   "HostAlarmEventEnable"
         Index           =   4
         Shortcut        =   ^Y
      End
      Begin VB.Menu mnuHost 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu mnuHost 
         Caption         =   "HostSpoolData"
         Index           =   6
         Shortcut        =   ^Z
      End
      Begin VB.Menu mnuHost 
         Caption         =   "-"
         Index           =   7
      End
      Begin VB.Menu mnuHost 
         Caption         =   "HostTerminalRequest"
         Index           =   8
         Shortcut        =   {F3}
      End
      Begin VB.Menu mnuHost 
         Caption         =   "HostTerminalViewer"
         Index           =   9
      End
      Begin VB.Menu mnuHost 
         Caption         =   "-"
         Index           =   10
      End
      Begin VB.Menu mnuHost 
         Caption         =   "HostParameterSetting"
         Index           =   11
      End
   End
   Begin VB.Menu mnuKeys 
      Caption         =   "OPERATION KEY(&K)"
      Begin VB.Menu mnuKey 
         Caption         =   "Buzzer Off"
         Index           =   0
         Shortcut        =   {F1}
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Alarm Reset"
         Index           =   1
         Shortcut        =   ^{F2}
      End
      Begin VB.Menu mnuKey 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Carrier Stop"
         Index           =   3
         Shortcut        =   ^{F3}
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Input Stop"
         Index           =   4
         Shortcut        =   ^{F4}
      End
      Begin VB.Menu mnuKey 
         Caption         =   "-"
         Index           =   5
         Visible         =   0   'False
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Pause"
         Enabled         =   0   'False
         Index           =   6
         Shortcut        =   ^{F8}
         Visible         =   0   'False
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Buzzer On"
         Enabled         =   0   'False
         Index           =   7
         Shortcut        =   ^{F1}
         Visible         =   0   'False
      End
      Begin VB.Menu mnuKey 
         Caption         =   "-"
         Index           =   8
         Visible         =   0   'False
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Home Return"
         Enabled         =   0   'False
         Index           =   9
         Shortcut        =   +^{F2}
         Visible         =   0   'False
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Stand By Start"
         Enabled         =   0   'False
         Index           =   10
         Shortcut        =   +^{F3}
         Visible         =   0   'False
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Stand By Complete"
         Enabled         =   0   'False
         Index           =   11
         Shortcut        =   +^{F4}
         Visible         =   0   'False
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Auto"
         Enabled         =   0   'False
         Index           =   12
         Shortcut        =   ^{F5}
         Visible         =   0   'False
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Stand By"
         Enabled         =   0   'False
         Index           =   13
         Shortcut        =   ^{F6}
         Visible         =   0   'False
      End
      Begin VB.Menu mnuKey 
         Caption         =   "Manual"
         Enabled         =   0   'False
         Index           =   14
         Shortcut        =   ^{F7}
         Visible         =   0   'False
      End
   End
   Begin VB.Menu mnuScreens 
      Caption         =   "SCREEN(&C)"
      Begin VB.Menu mnuScreen 
         Caption         =   "Reserve Screen 1"
         Checked         =   -1  'True
         Index           =   0
         Shortcut        =   +{F1}
      End
      Begin VB.Menu mnuScreen 
         Caption         =   "Reserve Screen 2"
         Index           =   1
         Shortcut        =   +{F2}
      End
      Begin VB.Menu mnuScreen 
         Caption         =   "Reserve Screen 3"
         Index           =   2
         Shortcut        =   +{F3}
      End
      Begin VB.Menu mnuScreen 
         Caption         =   "Reserve Screen 4"
         Index           =   3
         Shortcut        =   +{F4}
      End
      Begin VB.Menu mnuScreen 
         Caption         =   "Reserve Screen 5"
         Index           =   4
         Shortcut        =   +{F5}
      End
   End
   Begin VB.Menu mnuAbouts 
      Caption         =   "ABOUT(&A)"
      Begin VB.Menu mnuLanguages 
         Caption         =   "Language"
         Begin VB.Menu mnuLanguage 
            Caption         =   "English"
            Index           =   0
            Shortcut        =   +{F11}
         End
         Begin VB.Menu mnuLanguage 
            Caption         =   "Japanese"
            Index           =   1
            Shortcut        =   +{F12}
         End
      End
      Begin VB.Menu mnuAbout 
         Caption         =   "About"
         Index           =   1
         Shortcut        =   +^{F9}
      End
   End
   Begin VB.Menu mnuDebugs 
      Caption         =   "DEBUG(&B)"
      Begin VB.Menu mnuDebug 
         Caption         =   "S02F41"
         Index           =   0
         Shortcut        =   +{F9}
      End
   End
End
Attribute VB_Name = "frmMonitorMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ウェハー剥離装置
'
'           [ frmMonitorMain ]
'
'
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit

'================================================================
'   定数宣言
'================================================================
Private Const SYS_MAIN_ICON         As String = "MONITOR.ICO"

Private Const DEFP_COLOR_LITEPINK   As Long = &HCCCCFF
Private Const DEFP_COLOR_BLACK      As Long = &H0&
Private Const DEFP_GRID_FONT_SIZE   As Integer = 9

' パスワード関係の処理
' ins.2009/04/28 h.tokieda --->
Private Const DEFP_MY_PWFUNCNO1     As Integer = 720    ' Tape on
' <--- ins.2009/04/28 h.tokieda
'
'============================================================================
'   変数定義
'============================================================================
Private m_hLogin                    As Integer
Private WithEvents M_LoginForm      As frmAccountInput
Attribute M_LoginForm.VB_VarHelpID = -1
Private m_AttestationNo             As Integer

Private Type LoginDataStruct
    intFunctionNO                   As Integer
    intFunctionCode                 As Integer
    intPageCode                     As Integer
    intLoginFunctionNo              As Integer
    blnMesCode                      As Boolean
End Type
Private m_LoginFunction(DEFP_LOGIN_MAXINST%)    As LoginDataStruct

Private m_LastButton                As Integer
Private m_LastShift                 As Integer
Private m_LastX                     As Single
Private m_LastY                     As Single

Private WithEvents mfrmInformation  As frmInformationForm
Attribute mfrmInformation.VB_VarHelpID = -1

Private m_blnNoScroll               As Boolean

Private WithEvents frmMsgD          As frmMsgDialog
Attribute frmMsgD.VB_VarHelpID = -1

' Del. Begin. 2009/04/23 By T.Tometsuka.
'Private dlgTerm(2)                  As frmTermSendForm  ' ﾀｰﾐﾅﾙﾀﾞｲｱﾛｸﾞ
'Private ctrlDlgTerm(2)              As DlgControl       ' ﾀｰﾐﾅﾙﾀﾞｲｱﾛｸﾞ用ｲﾍﾞﾝﾄ管理
' Del. End.

'============================================================================
' 列挙型定義
'============================================================================
Private Enum enumCommandNo                          ' コマンドボタン
    eSeparator1 = 1
    ePrev_L
    ePrev_S
    eSeparator2
    eNext_S
    eNext_L
    eSeparator3
    eCrick
    eFind
    eSeparator4
    eExit
    eReload
End Enum

Private Enum enmDate
    eStart = 0
    eEnd
End Enum
'----------------------------------------------------------------------------
'
Private Sub cmdAlarmReset_Click()

    ' AlarmReset
    g_typWriteReq.blnAlarmResetReq = True

End Sub

Private Sub cmdBuzzerStop_Click()

    ' BuzzerStop
    g_typWriteReq.blnBuzzerStopReq = True

End Sub

Private Sub cmdSgnlRelease_Click()
    
    ' Host Control Signal Tower Flag Reset
    g_typWriteReq.blnHostSgnlResetReq = True
    
    ' Ins. 2009/05/21 by T.Yamashita ===>
    Me.cmdSgnlRelease.BackColor = vbButtonFace
    ' <===
    
End Sub

Private Sub cmdTapeOnOff_Click()
    
    ' ins.2009/04/28 h.tokieda --->
    Dim blnAns  As Boolean
    Dim strMsg  As String
    
    blnAns = CheckExecuteEnabled(DEFP_MY_PWFUNCNO1%)
    If blnAns Then
    ' <--- ins.2009/04/28 h.tokieda
    
        ' TapeSw On,Off
        g_typWriteReq.blnTapeSwReq = True
        
    ' ins.2009/04/28 h.tokieda --->
    Else
        ' No Account
        If intNowBilingalFlag = 0 Then
            strMsg$ = "There is no executed authority."
        Else
            strMsg$ = "実行権限が有りません。"
        End If
        Call frmMsgBox.ShowMessageBox(, strMsg$, 5000)
    End If
    ' <--- ins.2009/04/28 h.tokieda
    
End Sub
'
Private Sub Form_Activate()

    Me.Top = 0
    Me.Left = 0

End Sub
'----------------------------------------------------------------------------

' フォーム ロード 処理
Private Sub Form_Load()

    Dim intIp1 As Integer
    Dim intMax As Integer
    ' Ins. 2009/03/17 by T.Yamashita ===>
    Dim intPortCount As Integer
    ' <===
    ' Ins. 2009/05/26 by T.Yamashita ===>
    Dim intWaferID   As Integer
    ' <===
    
    ' Ins. 2009/03/17 by T.Yamashita ===>
    intPortCount% = g_typSystemParam.typWaferMax.intPortCount%
    ' <===
    ' Ins. 2009/05/26 by T.Yamashita ===>
    intWaferID% = g_typSystemParam.typWaferMax.intWaferIdUse%
    ' <===
    
    ' タイマー起動
    timMonitorMain.Interval = 10
    timMonitorMain.Enabled = True
    timSubMain.Interval = 50
    timSubMain.Enabled = True

    ' 画面最小化時 キー操作有功(F12Key押下)
    Me.KeyPreview = True

    ' キャプション設定
    With g_typSystemParam
        Me.Caption _
            = Trim$(.typMonitor.strMonitorName$) _
            & Space$(1) _
            & Trim$(.typMonitor.strMonitorVersion$) _
            & Space$(1) _
            & "[ " & .typEquipment.strEquipmentName$ & " ]"
    End With

    'フォームの最大化
    Me.Move 0, 0, m_Screen.sngWidth, m_Screen.sngHeight

    ' 現在言語に印を付ける
    mnuLanguage(intNowBilingalFlag%).Checked = True

    Call TopSetWindow(Me, HWND_BOTTOM&)

    '画面の初期化
    For intIp1% = frmMonitorMain.picWafer2.LBound To frmMonitorMain.picWafer2.UBound
        frmMonitorMain.picWafer2(intIp1%).Top = frmMonitorMain.picWafer(intIp1%).Top
        frmMonitorMain.picWafer2(intIp1%).Left = frmMonitorMain.picWafer(intIp1%).Left
    Next intIp1%
    
    Call subIniGridStyle(VSFlexGrid1)
    Call subIniCassetteGridStyle(VSFlexGrid2)
    '
    ' Port1選択(レシピ表示)
    lblPeelST2(0).BackColor = vbCyan
    lblPeelST2(1).BackColor = vbWhite
    lblPeelST2(2).BackColor = lblPeelST2(0).BackColor
    lblPeelST2(3).BackColor = lblPeelST2(1).BackColor
    '
    ' Ins. 2009/05/26 by T.Yamashita ===>
    If intWaferID% = 0 Then
        For intIp1% = 2 To 6
            lblWaferID1(intIp1%).Caption = "Substrate ID"
        Next intIp1%
    End If
    ' <===
    
    ' Ins. 2009/03/17 by T.Yamashita ===>
    If intPortCount% = 1 Then
        lblPeelST1(1).Visible = False
        lblPeelST1(3).Visible = False
        lblPeelST2(1).Visible = False
        lblPeelST2(3).Visible = False
        shpLUP2.Visible = False
        lblLUP2.Visible = False
        shpPosition(1).Visible = False
        picCasette(1).Visible = False
        lblSlotInfo2(1).Visible = False
        lblLUPCover1(1).Visible = False
        lblLUPCover(1).Visible = False
    End If
    ' <===
    ' ins. 2009/04/23 h.tokieda --->
    If g_typSystemParam.typFunction.intHsmsSuport% = 0 And _
       g_typSystemParam.typFunction.intSecsSuport% = 0 Then
        ' ﾎｽﾄのｵﾝﾗｲﾝ表示を消す
        lblEQstate(5).Visible = False
        lblEQstate1(5).Visible = False
    End If
    ' <--- rep. 2009/04/23 h.tokieda
    '
    ' Ins. 2009/05/21 by T.Yamashita ===>
    If g_typSystemParam.typFunction.intHsmsSuport% = 0 And _
       g_typSystemParam.typFunction.intSecsSuport% = 0 Then
        ' ﾎｽﾄのｵﾝﾗｲﾝ表示を消す
        cmdSgnlRelease.Visible = False
        cmdSgnlRelease.Visible = False
        cmdTapeOnOff.Left = cmdTapeOnOff.Left + cmdTapeOnOff.Width
    End If
    ' <===
    '
    ' レシピ表示
    Call RecipeDisp(True)

    Call subChangeScrollbar

    Set frmMsgD = New frmMsgDialog
    
' Ins. Begin. 2009/04/08 By T.Tometsuka.(@02) HOST通信モニター画面変更
    Call Load(g_frmHostMonitor)
' Ins. End.

End Sub
'----------------------------------------------------------------------------

' メニュー設定
Public Property Let MenuSetting(ByVal intBilingal As Integer)

    If intBilingal% <> 0 Then
        ' 日本語
        Call setMenuJapanese
    Else
        ' 英語
        Call setMenuEnglish
    End If

    ' メニュー表示設定
    Call setMenuVisible(SYS_DEBUG_FLAG)

End Property
'----------------------------------------------------------------------------

' メニュー設定
Private Sub setMenuVisible(ByVal blnDebug As Boolean)

    Dim intIp1  As Integer
    Dim intMin  As Integer
    Dim intMax  As Integer

    ' ポップアップメニュー表示を消す
    mnuPopup.Visible = False

    ' ツールバーのボタン割り当て
    If SYS_TOUCH_PANEL_ENABLED Then
        Call subChangeVisibleMenu(False)
    End If

    mnuScreens.Enabled = False
    mnuScreens.Visible = False

    ' Account認証判定
    If g_typSystemParam.typOther.intAccountEnable% = 1 Then
        mnuSystem(1).Visible = False
        mnuSystem(6).Visible = False
        mnuLogin(0).Visible = False
        mnuLogin(1).Visible = False
    End If

End Sub
'----------------------------------------------------------------------------

Private Sub setMenuJapanese()

    ' 日本語
    ' ----- SYSTEM Menu -----
    mnuSystems.Caption = "システム(&S)"
    mnuSystem(0).Caption = "アカウント"
    mnuSystem(1).Caption = "パスワード"
    mnuPassword(0).Caption = "パスワード設定"
    mnuPassword(1).Caption = "機能レベル設定"
    mnuSystem(2).Caption = "システム日付/時刻"
    mnuSystem(3).Caption = "-"
    mnuSystem(4).Caption = "画面定義設定"
    mnuSystem(5).Caption = "槽名定義設定"
    mnuSystem(6).Caption = "-"
    mnuSystem(7).Caption = "ホスト通信設定"
    mnuLogin(0).Caption = "ログイン"
    mnuLogin(1).Caption = "ログアウト"
    mnuLogin(2).Caption = "-"
    mnuExitMonitor(0).Caption = "システム終了"

    ' ----- PROCESS Menu -----
    mnuProcesss.Caption = "プロセス(&P)"
    mnuProcess(0).Caption = "ロット搬入"
    mnuProcess(1).Caption = "ロットＩＤ 入力"
    mnuProcess(3).Caption = "ロット 払い出し"
    mnuProcess(4).Caption = "ロット 選択払い出し"
    mnuProcess(5).Caption = "データメンテナンス"
    mnuProcess(6).Caption = "ポジショナー編集"
    mnuProcess(7).Caption = "ウェハメンテナンス"
    mnuProcess(8).Caption = "装置状態表示"
    mnuProcess(9).Caption = "レシピテーブル"
    mnuProcess(10).Caption = "消去グラス情報表示"
    mnuProcess(11).Caption = "ホスト会話表示"
    mnuProcess(12).Caption = "アラーム表示"
    mnuPIOSignalMenu.Caption = "PIO信号"
    mnuPopup.Caption = "ポップアップメニュー"
    mnuBatch(0).Caption = "バッチ履歴"
    mnuMaintenances.Caption = "データメンテナンス"
    mnuMaintenance(0).Caption = "データ削除"
    mnuMaintenance(1).Caption = "データ編集"
    mnuMaintenanceEdit(0).Caption = "ポジションデータ"
    mnuMaintenanceEdit(1).Caption = "バッチデータ"
    mnuLotReserves.Caption = "ロットエントリー"
    mnuLotReserve(0).Caption = "搬入エントリー"
    mnuLotReserve(1).Caption = "搬出エントリー"

    ' ----- EQLIST Menu -----
    mnuEqLists.Caption = "装置リスト(&L)"
    mnuEqList(0).Caption = "パラメータリスト"
    mnuParameter(0).Caption = "設定値リスト"
    mnuParameter(1).Caption = "装置リスト"
    mnuParameter(2).Caption = "PsiocsNT リスト"
    mnuEqList(1).Caption = "その他 表示"

    mnuEtcMonitor(0).Caption = "アラーム表示"
    mnuEtcMonitor(1).Caption = "温調機情報表示"
    mnuEtcMonitor(2).Caption = "アーム情報表示"
    mnuEtcMonitor(4).Caption = "スロット情報表示"
    mnuEtcMonitor(5).Caption = "RFID情報表示"
    mnuEtcMonitor(7).Caption = "グラフ表示"
    mnuEtcMonitor(8).Caption = "パイプライン表示"
    mnuEtcMonitor(9).Caption = "AGV状態表示"
    mnuEtcMonitor(10).Caption = "IO状態表示"
    mnuEtcMonitor(11).Caption = "FFU状態表示"
    mnuEtcMonitor(13).Caption = "アーム移動時間表示"
    mnuEtcMonitor(14).Caption = "ポンプ状態表示"
    mnuEtcMonitor(16).Caption = "PsiocsNT状態表示"

    ' ----- MODE Menu -----
    mnuModes.Caption = "切替え(&M)"
    mnuMode(0).Caption = "ホストモード切替え"
    mnuMode(1).Caption = "-"
    mnuMode(2).Caption = "液交換 切替え"
    mnuMode(3).Caption = "槽 使用/不使用 切替え"
    mnuMode(4).Caption = "-"
    mnuMode(5).Caption = "インラインモード切替え"

    ' ----- RECIPE Menu -----
    mnuRecipes.Caption = "レシピ(&R)"
    mnuRecipe(0).Caption = "レシピ編集"
    mnuRecipe(1).Caption = "ステップＱＤＲ編集"
    mnuRecipe(2).Caption = "プロテクションステップ編集"
    mnuRecipe(3).Caption = "ドライ プログラム編集"
    mnuRecipe(4).Caption = "-"
    mnuRecipe(5).Caption = "ステップＱＤＲ表示"
    mnuRecipe(6).Caption = "プロテクションステップ表示"

    ' ----- DATA-BASE Menu -----
    mnuDataBases.Caption = "履歴(&D)"
    mnuDataBase(0).Caption = "履歴表示"

    ' ----- HOST Menu -----
    mnuHosts.Caption = "ホスト(&H)"
    mnuHost(0).Caption = "ホスト会話表示"
    mnuHost(1).Caption = "-"
    mnuHost(2).Caption = "ホストイベントリスト"
    mnuHost(3).Caption = "ホストイベント報告"
    mnuHost(4).Caption = "ホストアラーム報告"
    mnuHost(5).Caption = "-"
    mnuHost(6).Caption = "ホストスプールデータ"
    mnuHost(7).Caption = "-"
    mnuHost(8).Caption = "ホストターミナルメッセージ"
    mnuHost(9).Caption = "ホストメッセージ表示"
    mnuHost(10).Caption = "-"
    mnuHost(11).Caption = "ホスト通信設定"


    ' ----- OPERATION KEY Menu -----
    mnuKeys.Caption = "オペレーションキー(&K)"
    mnuKey(0).Caption = "ブザー停止"
    mnuKey(1).Caption = "アラーム解除"
    mnuKey(2).Caption = "-"
    mnuKey(3).Caption = "ウェハ投入禁止"
    mnuKey(4).Caption = "ロット搬入禁止"

    ' ----- SCREEN Menu -----
    mnuScreens.Caption = "画面(&C)"
'    ' Screen-1
'    mnuScreen(0).Caption = g_typSystemParam.typScreen.strScreeTitle$(1)
'    ' Screen-2
'    If m_intScreenCount% > 1 Then
'        mnuScreen(1).Caption = g_typSystemParam.typScreen.strScreeTitle$(2)
'    End If
'    ' Screen-3
'    If m_intScreenCount% > 2 Then
'        mnuScreen(2).Caption = g_typSystemParam.typScreen.strScreeTitle$(3)
'    End If
'    ' Screen-4
'    If m_intScreenCount% > 3 Then
'        mnuScreen(3).Caption = g_typSystemParam.typScreen.strScreeTitle$(4)
'    End If
'    ' Screen-5
'    If m_intScreenCount% > 4 Then
'        mnuScreen(4).Caption = g_typSystemParam.typScreen.strScreeTitle$(5)
'    End If

    ' ----- ABOUT Menu -----
    mnuAbouts.Caption = "その他(&A)"
    mnuLanguages.Caption = "言語"
    mnuLanguage(0).Caption = "英語"
    mnuLanguage(1).Caption = "日本語"
    mnuAbout(1).Caption = "バージョン情報"
    ' ----- DEBUG Menu -----
    mnuDebugs.Caption = "デバッグ"
'    mnuDebug(0).Caption = "TCP/IP 通信モニタ"
'    mnuDebug(1).Caption = "メイン画面 移動不可"
'    mnuDebug(2).Caption = "メイン画面 移動可"
'    mnuDebug(3).Caption = "-"
'    mnuDebug(4).Caption = "全モニタアプリケーション 起動"
'    mnuDebug(0).Caption = "S02F41"

    frmSlotInfo.Caption = "[スロット情報]"
    lblSlotInfo1(0).Caption = "カセット１"
    lblSlotInfo2(0).Caption = "カセット２"
'    lblSum.Caption = "枚数"

    frmLaser.Caption = "[レーザーユニット]"
    lblLUP1.Caption = "カセット１"
    lblLUP2.Caption = "カセット２"
    lblLUPCover1(0).Caption = "カバー"
    lblLUPCover1(1).Caption = "カバー"
    lblAlignmentStage1.Caption = "アライメントユニット"
    lblTransferRobot.Caption = "搬送ロボット"
    lblLaserPosition.Caption = "レーザーユニット"
'    lblLaserONOFF.Caption = "ﾚｰｻﾞｰOFF"
'    lblLaserONOFF.BackColor = vbCyan
    lblLaserONOFF.Caption = "-----"
    lblLaserONOFF.BackColor = vbWhite
    lblLaserHood.Caption = "レーザーフード"
    lblPeelingPosition.Caption = "ピールユニット"
    lblGlassCollection.Caption = "ガラスカセットユニット"
'    lblGlassCollection1.Caption = "正常"
'    lblGlassCollection1.BackColor = vbGreen
    lblGlassCollection1.Caption = "-----"
    lblGlassCollection1.BackColor = vbWhite

    frmPeelST.Caption = "[ピールユニット]"
    lblPeelST1(0).Caption = "レシピＩＤ１"
    lblPeelST1(1).Caption = "レシピＩＤ２"
    lblPeelST1(2).Caption = "ロットＩＤ１"
    lblPeelST1(3).Caption = "ロットＩＤ２"
    frmPeelST1.Caption = "[クラス]"

End Sub
'----------------------------------------------------------------------------

Private Sub setMenuEnglish()

    ' 英語
    ' ----- SYSTEM Menu -----
    mnuSystems.Caption = "SYSTEM(&S)"
    mnuSystem(0).Caption = "Account"
    mnuSystem(1).Caption = "Password"
    mnuPassword(0).Caption = "Password Setting"
    mnuPassword(1).Caption = "Function Setting"
    mnuSystem(2).Caption = "System Clock"
    mnuSystem(3).Caption = "-"
    mnuSystem(4).Caption = "Display Design Setting"
    mnuSystem(5).Caption = "BathName Setting"
    mnuSystem(6).Caption = "-"
    mnuSystem(7).Caption = "HSMS Communication Parameter"
    mnuLogin(0).Caption = "Login"
    mnuLogin(1).Caption = "Logout"
    mnuLogin(2).Caption = "-"
    mnuExitMonitor(0).Caption = "System Exit"

    ' ----- PROCESS Menu -----
    mnuProcesss.Caption = "PROCESS(&P)"
    mnuProcess(0).Caption = "Load-In"
    mnuProcess(1).Caption = "Foup-ID Input"
    mnuProcess(3).Caption = "Foup Cancel"
    mnuProcess(4).Caption = "Foup Out Select"
    mnuProcess(5).Caption = "Data Maintenance"
    mnuProcess(6).Caption = "Positioner Editor"
    mnuProcess(7).Caption = "Wafer Maintenance"
    mnuProcess(8).Caption = "Process Glass Information"
    mnuProcess(9).Caption = "Recipe Table"
    mnuProcess(10).Caption = "Erase Glass Data Monitor"
    mnuProcess(11).Caption = "HSMS Communication Monitor"
    mnuProcess(12).Caption = "EQ Alarm Monitor"
    mnuPIOSignalMenu.Caption = "PIO Signal Screen"
    mnuPopup.Caption = "Popup Menu"
    mnuBatch(0).Caption = "Batch History"
    mnuMaintenances.Caption = "Data Maintenance"
    mnuMaintenance(0).Caption = "Data Erase"
    mnuMaintenance(1).Caption = "Data Edit"
    mnuMaintenanceEdit(0).Caption = "Position Data"
    mnuMaintenanceEdit(1).Caption = "Batch Data"
    mnuLotReserves.Caption = "Foup Reserve"
    mnuLotReserve(0).Caption = "Input Reserve"
    mnuLotReserve(1).Caption = "Output Reserve"

    ' ----- EQLIST Menu -----
    mnuEqLists.Caption = "EQLIST(&L)"
    mnuEqList(0).Caption = "Parameter List"
    mnuParameter(0).Caption = "Set-Value List"
    mnuParameter(1).Caption = "Equipment List"
    mnuParameter(2).Caption = "PsiocsNT List"
    mnuEqList(1).Caption = "Etc Monitor"
    mnuEtcMonitor(0).Caption = "Alarm List"
    mnuEtcMonitor(1).Caption = "Rex Analog Information"
    mnuEtcMonitor(2).Caption = "Flow Analog Information"
    mnuEtcMonitor(3).Caption = "Other Analog Information"
    mnuEtcMonitor(4).Caption = "Arm Information"
    mnuEtcMonitor(5).Caption = "-"
    mnuEtcMonitor(6).Caption = "Slot Information"
    mnuEtcMonitor(7).Caption = "RFID Information"
    mnuEtcMonitor(8).Caption = "-"
    mnuEtcMonitor(9).Caption = "Graph Monitor"
    mnuEtcMonitor(10).Caption = "Pipeline Monitor"
    mnuEtcMonitor(11).Caption = "AGV Monitor"
    mnuEtcMonitor(12).Caption = "IO Monitor"
    mnuEtcMonitor(13).Caption = "FFU Monitor"
    mnuEtcMonitor(14).Caption = "-"
    mnuEtcMonitor(15).Caption = "Arm Moving Time"
    mnuEtcMonitor(16).Caption = "Pump Status"
    mnuEtcMonitor(17).Caption = "-"
    mnuEtcMonitor(18).Caption = "PsiocsNT Schedule"
    ' ---

    ' ----- MODE Menu -----
    mnuModes.Caption = "MODE(&M)"
    mnuMode(0).Caption = "HOST Mode"
    mnuMode(1).Caption = "-"
    mnuMode(2).Caption = "Bath Chemical Change"
    mnuMode(3).Caption = "Bath On/Off Change"
    mnuMode(4).Caption = "-"
    mnuMode(5).Caption = "In-Line Mode"

    ' ----- RECIPE Menu -----
    mnuRecipes.Caption = "RECIPE(&R)"
    mnuRecipe(0).Caption = "Recipe Editor"
    mnuRecipe(1).Caption = "Step QDR Editor"
    mnuRecipe(2).Caption = "Protection Step Editor"
    mnuRecipe(3).Caption = "Dry Program Editor"
    mnuRecipe(4).Caption = "-"
    mnuRecipe(5).Caption = "Step QDR Viewer"
    mnuRecipe(6).Caption = "Protection Step Viewer"

    ' ----- DATA-BASE Menu -----
    mnuDataBases.Caption = "DATA-BASE(&D)"
    mnuDataBase(0).Caption = "DataBase Utility"

    ' ----- HOST Menu -----
    mnuHosts.Caption = "HOST MENU(&H)"
    mnuHost(0).Caption = "Host RealMessage List"
    mnuHost(1).Caption = "-"
    mnuHost(2).Caption = "Host Event List"
    mnuHost(3).Caption = "Host Event Enable"
    mnuHost(4).Caption = "Host AlarmEvent Enable"
    mnuHost(5).Caption = "-"
    mnuHost(6).Caption = "Host Spool Data"
    mnuHost(7).Caption = "-"
    mnuHost(8).Caption = "Host Terminal Request"
    mnuHost(9).Caption = "Host Terminal Viewer"
    mnuHost(10).Caption = "-"
    mnuHost(11).Caption = "Host Parameter Setting"


    ' ----- OPERATION KEY Menu -----
    mnuKeys.Caption = "OPERATION KEY(&K)"
    mnuKey(0).Caption = "Buzzer Off"
    mnuKey(1).Caption = "Alarm Reset"
    mnuKey(2).Caption = "-"
    mnuKey(3).Caption = "Foup Stop"
    mnuKey(4).Caption = "Input Stop"

    ' ----- SCREEN Menu -----
    mnuScreens.Caption = "SCREEN(&C)"

    ' ----- ABOUT Menu -----
    mnuAbouts.Caption = "ABOUT(&A)"
    mnuLanguages.Caption = "Language"
    mnuLanguage(0).Caption = "English"
    mnuLanguage(1).Caption = "Japanese"
    mnuAbout(1).Caption = "About"

    ' ----- DEBUG Menu -----
    mnuDebugs.Caption = "DEBUG"
'    mnuDebug(0).Caption = "S02F41"

    frmSlotInfo.Caption = "[SlotInfo]"
    lblSlotInfo1(0).Caption = "Cassette1"
    lblSlotInfo2(0).Caption = "Cassette2"
'    lblSum.Caption = "Number"

    frmLaser.Caption = "[Laser]"
    lblLUP1.Caption = "Cassette1"
    lblLUP2.Caption = "Cassette2"
    lblLUPCover1(0).Caption = "Cover"
    lblLUPCover1(0).Caption = "Cover"
    lblAlignmentStage1.Caption = "Alignment Stage"
    lblTransferRobot.Caption = "Transfer Robot"
    lblLaserPosition.Caption = "Laser Position"
'    lblLaserONOFF.Caption = "Laser OFF"
'    lblLaserONOFF.BackColor = vbCyan
    lblLaserONOFF.Caption = "-----"
    lblLaserONOFF.BackColor = vbWhite
    lblLaserHood.Caption = "LaserHood"
    lblPeelingPosition.Caption = "Peeling Position"
    lblGlassCollection.Caption = "Glass Collection"
'    lblGlassCollection1.Caption = "Normality"
'    lblGlassCollection1.BackColor = vbGreen
    lblGlassCollection1.Caption = "-----"
    lblGlassCollection1.BackColor = vbWhite

' rep. 2009/04/29 k.okutani --->
'    frmPeelST.Caption = "[Peel ST]"
    frmPeelST.Caption = "[ProductInformation]"
'<--- 2009/04/29 k.okutani
    lblPeelST1(0).Caption = "Recipe ID 1"
    lblPeelST1(1).Caption = "Recipe ID 2"
    lblPeelST1(2).Caption = "Lot ID 1"
    lblPeelST1(3).Caption = "Lot ID 2"
' rep. 2009/04/29 k.okutani --->
'    frmPeelST1.Caption = "[Class]"
    frmPeelST1.Caption = "[RecipeParameter]"
'<--- 2009/04/29 k.okutani

End Sub
'----------------------------------------------------------------------------

' UPSシャットダウン処理
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
'*** ==================================================================== ***
'*** ＵＰＳ監視タスクから終了要求をＯＳに送り、このイベントを受けた場合、 ***
'*** 緊急停止を実施するため、ＣｏｍＰｏｒｔに対するＣｌｏｓｅ操作は       ***
'*** 実施しない仕様とする                                                 ***
'*** UnloadMode : vbFormControlMenu  0:ﾕｰｻﾞｰがﾌｫｰﾑのｺﾝﾄﾛｰﾙﾒﾆｭｰの          ***
'***                                  [閉じる]をｸﾘｯｸしました。            ***
'***              vbAppWindows       2:現在のWindowsｾｯｼｮﾝが終了します。   ***
'***              vbAppTaskManager   3:Windowsのﾀｽｸﾏﾈｰｼﾞｬによって         ***
'***                                   ｱﾌﾟﾘｹｰｼｮﾝが閉じられます。          ***
'*** ==================================================================== ***
    Dim intRet          As Integer
        ' 終了要因判定(閉じるｸﾘｯｸ,Windowsｾｯｼｮﾝ終了,ﾀｽｸﾏﾈｰｼﾞｬからのｸﾛｰｽﾞ判定)
    If UnloadMode = vbFormControlMenu _
    Or UnloadMode = vbAppWindows _
    Or UnloadMode = vbAppTaskManager Then
        '
        Call SysUpsExitMonitorRequest(True) ' *** 終了手順を踏まず終了する
        '
    End If
End Sub
'----------------------------------------------------------------------------

'フォーム サイズ変更処理
Private Sub Form_Resize()
    If WindowState <> vbMinimized Then
'@@@
'        picScreen.Move Me.ScaleLeft, Me.ScaleTop, Me.ScaleWidth, Me.ScaleHeight
'@@@
    End If
End Sub
'----------------------------------------------------------------------------

' フォームサイズ最大化キー処理
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF12 Then
        Me.WindowState = vbNormal
        Me.Top = 0
        Me.Left = 0
    End If
End Sub
'----------------------------------------------------------------------------

Private Sub lblPeelST2_Click(Index As Integer)

    If lblPeelST2(Index%).BackColor = vbWhite Then
        If Index% = 0 Or Index% = 2 Then
            lblPeelST2(0).BackColor = vbCyan
            lblPeelST2(1).BackColor = vbWhite
        Else
            lblPeelST2(0).BackColor = vbWhite
            lblPeelST2(1).BackColor = vbCyan
        End If
        lblPeelST2(2).BackColor = lblPeelST2(0).BackColor
        lblPeelST2(3).BackColor = lblPeelST2(1).BackColor
        ' レシピ表示
        Call RecipeDisp(False)
    End If

End Sub

Private Sub mfrmInformation_InfoExitEvent()

    ' 詳細フォーム 終了処理
    Set mfrmInformation = InformationFormHide(mfrmInformation)

End Sub
'----------------------------------------------------------------------------

Private Sub pnlTitle_Click()

End Sub

Private Sub Option1_Click(Index As Integer)

    ' レシピ表示
    Call RecipeDisp(True)
    '
    ' Ins. 2009/03/02 by T.Yamashita ===>
    Call subChangeScrollbar
    ' <===
    '
End Sub

'@@@
'' 画面リサイズ
'Private Sub picScreen_Resize()
'
'    Dim intScreenNo As Integer
'
'    intScreenNo% = ptyScreenNo
'
'    Call DrawScreen(intScreenNo%, picScreen)
'
'End Sub
''----------------------------------------------------------------------------
'@@@

' モニターメイン タイマー
Private Sub timMonitorMain_Timer()

    Dim strTempMess1 As String
    Dim strTempMess2 As String
    Static strTempMess3 As String
    strTempMess1$ = ""
    strTempMess2$ = ""

    timMonitorMain.Enabled = False


    If fncServiceWatch(1, DEF_SERVICEWATCH) = False Then
        strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"
        Call ServiceTimeUpWrite("SysMainLoop  Start Timeup", strTempMess3$ & strTempMess1$)
    End If
    strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "] -"


    Call SysMainLoop        ' モニターメイン処理


    strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"
    If fncServiceWatch(1, DEF_SERVICEWATCH) = False Then
        Call ServiceTimeUpWrite("SysMainLoop    End Timeup", strTempMess2$ & strTempMess1$)
    End If
    strTempMess3$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "] -"

    timMonitorMain.Enabled = True

End Sub
'----------------------------------------------------------------------------

Private Sub timSubMain_Timer()

    Dim strTempMess1 As String
    Dim strTempMess2 As String

    Static strTempMess3 As String

    strTempMess1$ = ""
    strTempMess2$ = ""

    timSubMain.Enabled = False

    If fncServiceWatch(2, DEF_SERVICEWATCH) = False Then
        strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"
        Call ServiceTimeUpWrite("HostMainLoop Start Timeup", strTempMess3$ & strTempMess1$)
    End If
    strTempMess2$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "] -"

'@@@ Host
'    If g_typSystemParam.typFunction.intHsmsSuport% = 1 _
'    Or g_typSystemParam.typFunction.intSecsSuport = 1 Then
'        Call HostMainLoop   ' ホスト通信処理
'    End If
'@@@ Host

    strTempMess1$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "]"

    If fncServiceWatch(2, DEF_SERVICEWATCH) = False Then
        Call ServiceTimeUpWrite("HostMainLoop End   Timeup", strTempMess2$ & strTempMess1$)
    End If

    Call WindowLockProcNormal(0, SYS_MAINMENU_HEIGHT&)

    timSubMain.Enabled = True

    ' タイマーを出る時の時間を記録
    strTempMess3$ = " [" & Format$(Date$, "yyyymmdd") & Format$(Time$, "hhmmss") & "] -"

End Sub

Private Sub Form_Unload(Cancel As Integer)
    
    Dim intMax  As Integer
    Dim intLp   As Integer
    
    Set frmMsgD = New frmMsgDialog
    If TypeName(frmMsgD) <> "Nothing" Then
        Set frmMsgD = Nothing
    End If

    ' 詳細フォーム 終了処理
    Set mfrmInformation = InformationFormHide(mfrmInformation)

End Sub
'----------------------------------------------------------------------------

' Systems Menu Click
Private Sub mnuSystems_Click()

    Dim int1        As Integer
    Dim strName     As String
    Dim clsAccount  As CAccount

    Set clsAccount = New CAccount

    Call GetCurrentLoginAccount(clsAccount)     ' 現在アカウントの取得

    strName$ = mnuLogin(1).Caption
    int1% = InStr(strName$, " - ")
    If int1% > 0 Then
        strName$ = Left$(strName$, (int1% - 1))
    End If

    If Len(clsAccount.Name) > 0 Then
        ' ログイン中
        mnuLogin(0).Enabled = False
        mnuLogin(1).Enabled = True
        mnuLogin(1).Caption = strName$ & " - " & clsAccount.Name
    Else
        ' ログインしていない
        mnuLogin(0).Enabled = True
        mnuLogin(1).Enabled = False
        mnuLogin(1).Caption = strName$
    End If

    Set clsAccount = Nothing

End Sub
'----------------------------------------------------------------------------

' LOG-IN and LOG-OUT
' ツールバーのボタン割り当て
Public Sub mnuLogin_Click(Index As Integer)

    Dim intResult       As Integer
    Dim intTime         As Integer
    Dim strCaption      As String
    Dim strMessage      As String
    Dim strOpENG        As String
    Dim strOpJPN        As String
    Dim strAccountName  As String
    Dim clsAccount      As CAccount

    intTime = 3000

    If Index = 0 Then

        ' LOG-IN
        m_hLogin% = GetNewLoginHandle%()
        If m_hLogin% <> -1 Then
            Set M_LoginForm = GetLoginFormInstance(m_hLogin)
            intResult% = LoginCheck%(m_hLogin)
        End If

    ElseIf Index = 1 Then
        '
        ' LOG-OUT OK?
        If fncGetActivSubWindow() > 1 Then
            '
            ' NG
            If g_typSystemParam.typOther.intBilingal = 0 Then
                strCaption = "LOG-OUT IMPOSSIBLE."

                strMessage = "It is not possible to log out. Please shut all windows."
            Else
                strCaption = "ログアウト不可"
                strMessage = "ログアウトできません。全Windowを閉じてください。"
            End If
            '
            ' エラーメッセージ表示
            Call frmMsgBox.ShowMessageBox(strCaption, strMessage, intTime)
            '
        Else
            '
            Set clsAccount = New CAccount
            '
            Call GetCurrentLoginAccount(clsAccount)     ' 現在アカウントの取得
            strAccountName$ = clsAccount.Name
            '
            Set clsAccount = Nothing
            '
            strOpENG$ = "Logout : " & strAccountName$
            strOpJPN$ = "ログアウト : " & strAccountName$
            intResult% = fncWriteOpLog("LOG OUT", "ログアウト", _
                strOpENG$, strOpJPN$, "0", _
                GetCurrentLoginUserName$, intNowBilingalFlag%)

            ' OK
            Set clsAccount = New CAccount
            clsAccount.Name = ""
            Call SetCurrentLoginAccount(clsAccount)
            Set clsAccount = Nothing

            ' ﾕｰｻﾞﾚﾍﾞﾙ設定
            ' 自動中にLogOutされ0になると装置が止まる為!!
'            Call fncSetUserLevel(0)
            Call fncSetUserLevel(1)

            If (Not DebugCheck()) Then
                Call SystemWindowLock(True)
            End If

        End If
        '
    End If

End Sub
'----------------------------------------------------------------------------

' System Menu
Private Sub mnuSystem_Click(Index As Integer)
    Select Case Index
    Case 0                  ' Account Edit 起動
        Call ExecuteSubWindow(eAccountEditor, True)
    Case 2                  ' Clock Setting 起動
        Call ExecuteSubWindow(eClockSetting, True)
    Case 6
        Call ExecuteSubWindow(eHostParaEditFunc, True)
    End Select
End Sub
'----------------------------------------------------------------------------

' Password Menu
Private Sub mnuPassword_Click(Index As Integer)
    Select Case Index
    Case 0              ' Password Edit 起動
        Call ExecuteSubWindow(ePasswordEditor, True)
    Case 1              ' Function Exec Level Edit 起動
        Call ExecuteSubWindow(eFuncLevelEditor, True)
    End Select
End Sub
'----------------------------------------------------------------------------

' Exit Monitor
Private Sub mnuExitMonitor_Click(Index As Integer)

    ' モニタ終了
    Call ExecuteSubWindow(eMonirorExit, True)

End Sub
'----------------------------------------------------------------------------

' Process Menu
Private Sub mnuProcess_Click(Index As Integer)

    Select Case Index
        Case 8
'            Call ExecuteSubWindow(eProcessGlassInformation, True)  ' Process Glass Information
        Case 9
'            Call ExecuteSubWindow(eRecipeTable, True)  ' Recipe Table
        Case 10
'            Call ExecuteSubWindow(eEraseGlassDataMonitor, True)  ' Erase Glass Data Monitor
        Case 11
            Call ExecuteSubWindow(eHostRealMesList, True)  ' HSMS Communication Monitor
        Case 12
            Call ExecuteSubWindow(eAlarms, True)        ' Alarms Function
    End Select

End Sub
'----------------------------------------------------------------------------

' その他 モニタ
Private Sub mnuEtcMonitor_Click(Index As Integer)

    Select Case Index
        Case 0              ' Alarms
            Call ExecuteSubWindow(eAlarms, True)

    End Select

End Sub
'----------------------------------------------------------------------------


' Mode Menu
Private Sub mnuMode_Click(Index As Integer)

    Select Case Index
    Case 0              ' Mode Change
        Call ExecuteSubWindow(eModeChange, True)
    Case 4              ' In-Line Mode
        Call ExecuteSubWindow(enumAccountNo.eInlineMode, True)
    End Select

End Sub
'----------------------------------------------------------------------------

' Recipe Menu
Private Sub mnuRecipe_Click(Index As Integer)

    Select Case Index
    Case 0              ' Recipe Editor
        Call ExecuteSubWindow(eRecipeEditor, True)
    End Select

End Sub
'----------------------------------------------------------------------------

' DB Utility Menu
Private Sub mnuDataBase_Click(Index As Integer)

    Select Case Index
        Case 0          ' DBユーティリティ起動
            Call ExecuteSubWindow(eHistoryUtility, True)
    End Select

End Sub
'----------------------------------------------------------------------------

' Host Menu
Private Sub mnuHost_Click(Index As Integer)

    Select Case Index
        Case 0          ' Real Message List
            Call ExecuteSubWindow(eHostRealMesList, True)
' Del. Begin. 2009/04/06 By T.Tometsuka.(@02) 今回仕様では不要
'        Case 2          ' Event List
'            Call ExecuteSubWindow(eHostEventEnable, True)
'        Case 4          ' Alarm Event Enalble
'            Call ExecuteSubWindow(eHostAlarmEnable, True)
' Del. End.
        Case 9          ' Terminal Viewer
            Call ExecuteSubWindow(eHostTerminalView, True)
        Case 11         ' Parameter Setting
            Call ExecuteSubWindow(eHostParaEditFunc, True)
    End Select

End Sub
'----------------------------------------------------------------------------

' Operation Keys
' ツールバーのボタン割り当て
Public Sub mnuKey_Click(Index As Integer)
    Select Case Index%
        Case 0
            Call OperationKeyPanelService%(vbKeyF1, 0)
        Case 1
            Call OperationKeyPanelService%(vbKeyF2, 2)
        Case 3
            Call OperationKeyPanelService%(vbKeyF3, 2)
        Case 4
            Call OperationKeyPanelService%(vbKeyF4, 2)

        Case 6
            Call OperationKeyPanelService%(vbKeyF8, 2)
        Case 7
            Call OperationKeyPanelService%(vbKeyF1, 2)
        Case 9
            Call OperationKeyPanelService%(vbKeyF2, 3)
        Case 10
            Call OperationKeyPanelService%(vbKeyF3, 3)
        Case 11
            Call OperationKeyPanelService%(vbKeyF4, 3)
        Case 12
            Call OperationKeyPanelService%(vbKeyF5, 2)
        Case 13
            Call OperationKeyPanelService%(vbKeyF6, 2)
        Case 14
            Call OperationKeyPanelService%(vbKeyF7, 2)
    End Select

End Sub
'----------------------------------------------------------------------------


' ログイン時に "Account" と "Password" 認証がすんだらEventが発生する
Private Sub M_LoginForm_AuthTerminate(enmResult As AccountAuthResultConst, _
                                        clsAccount As CAccount)
    Dim Iret                As Integer
    Dim intNo               As Integer
    Dim intSubFuncCode      As Integer
    Dim intSubPageCode      As Integer
    Dim intLoginFunctionNo  As Integer
    Dim blnMessFlag         As Boolean
    Dim blnResult           As Boolean
    Dim bFindResult         As Boolean
    Dim strMsg              As String
    Dim strOpLogENG         As String
    Dim strOpLogJPN         As String

    Call ReleaseLoginHandle(m_hLogin)   ' Handle 開放
    Set M_LoginForm = Nothing           ' フォームインスタンス開放

    Select Case enmResult

        Case AC_AUTH_OK                 ' LOG-IN 成功
            ' カレント アカウントの設定
            Call SetCurrentLoginAccount(clsAccount)

            If g_typSystemParam.typOther.intAccountEnable% = 1 Then

                With m_LoginFunction(m_hLogin%)
                    intNo% = .intFunctionNO%
                    intSubFuncCode% = .intFunctionCode%
                    intSubPageCode% = .intPageCode%
                    intLoginFunctionNo% = .intLoginFunctionNo%
                    blnMessFlag = .blnMesCode
                End With

                If intLoginFunctionNo% > 0 Then

                    ' 機能毎のログインユーザー名設定
                    Call SetFunctionLoginUserName(intNo%, clsAccount.Name)

                    ' 外部モジュールに認証完了を通知
                    Call subFunctionLoginAuthTerminated(intLoginFunctionNo%, True, intSubFuncCode%)
                    ' 現在Accountに権限が有るかを認証する
                    blnResult = CheckExecuteEnabled(intNo%)
                    If blnResult Then
                        ' 認証成功
                        Call subFunctionLoginAuthTerminated( _
                            intLoginFunctionNo%, True, intSubFuncCode%)
                    Else
                        If intNowBilingalFlag = 0 Then
                            strMsg$ = "There is no executed authority."
                        Else
                            strMsg$ = "実行権限が有りません。"
                        End If
                        Call subFunctionLoginAuthTerminated( _
                            intLoginFunctionNo%, False, intSubFuncCode%, strMsg$)
                    End If


                Else

                    ' 現在Accountに権限が有るかを認証する
                    blnResult = CheckExecuteEnabled(intNo%)

                    If blnResult Then
                        ' 既に認証が完了しているか取得(フォームが開いているか)
                        bFindResult = CheckSubWindow(intNo%, intSubFuncCode%, intSubPageCode%, blnMessFlag)
                        ' フォームを開く
                        strMsg$ = ActivateSubWindow(intNo%, intSubFuncCode%, intSubPageCode%, blnMessFlag, bFindResult)
                    Else
                        If blnMessFlag Then
                            If intNowBilingalFlag = 0 Then
                                strMsg$ = "There is no executed authority."
                            Else
                                strMsg$ = "実行権限が有りません。"
                            End If
                        End If
                    End If

                    ' エラーメッセージ
                    If LenB(strMsg$) > 0 Then
                        Call frmMsgBox.ShowMessageBox(, strMsg$, 5000)

                    Else
                        ' 機能毎のログインユーザー名設定
                        Call SetFunctionLoginUserName(intNo%, clsAccount.Name)
                    End If
                End If
            Else

                If (Not DebugCheck()) Then
                    'Debug Mode以外でもSuperUserは解除する
                    If clsAccount.Name = DEF_SV_ACCOUNT Then
                        Call SystemWindowLock(False)
                    End If
                End If

                If SYS_DEBUG_FLAG Or clsAccount.Name = DEF_SV_ACCOUNT Then
                    mnuMaintenance(1).Enabled = True
                    mnuMaintenance(1).Visible = True
                Else
                    mnuMaintenance(1).Enabled = False
                    mnuMaintenance(1).Visible = False
                End If

                strOpLogENG$ = "Login name : " & clsAccount.Name
                strOpLogJPN$ = "ログイン名 : " & clsAccount.Name
                Iret% = fncWriteOpLog("LOG IN", "ログイン", _
                        strOpLogENG$, strOpLogJPN$, "0", _
                        GetCurrentLoginUserName$, intNowBilingalFlag%)

            End If

        Case AC_AUTH_NG                 ' LOG-IN 失敗

            If g_typSystemParam.typOther.intAccountEnable% = 1 And _
               g_typSystemParam.typOther.intFunctionAccountEnable% = 1 Then
                With m_LoginFunction(m_hLogin%)
                    intNo% = .intFunctionNO%
                    intSubFuncCode% = .intFunctionCode%
                    intSubPageCode% = .intPageCode%
                    intLoginFunctionNo% = .intLoginFunctionNo%
                    blnMessFlag = .blnMesCode
                End With
                If intLoginFunctionNo% > 0 Then

                    ' 外部モジュールに認証失敗を通知
                    Call subFunctionLoginAuthTerminated(intLoginFunctionNo%, False, intSubFuncCode%)
                End If
            End If

        Case Else
            ' 予期せぬエラー
    End Select

End Sub
'----------------------------------------------------------------------------

' Function実行時認証時に、ユーティリティに認証完了を報告する
Private Sub subFunctionLoginAuthTerminated( _
    ByVal intLoginFunctionNo As Integer, _
    ByVal blnResultFlag As Boolean, _
    Optional ByVal intFunctionCode As Integer = 0, _
    Optional ByVal strErrorMessage As String = "")

    Dim intResult           As Integer
    Dim strFlag             As String
    Dim strCmd              As String

    Select Case blnResultFlag
    Case True
        strFlag$ = "1"
    Case Else
        strFlag$ = "0"
    End Select


    Select Case intLoginFunctionNo%
    ' >>> Recipe Delete >>>
'    Case enmRecipeFormStatus.eRecipeView, _
'         enmRecipeFormStatus.eRecipeSave, _
'         enmRecipeFormStatus.eRecipeFileLoad
    ' <<< Recipe Delete <<<


    Case eParameterSaveFunction.sftFncAuthSaveEq, _
         eParameterSaveFunction.sftFncAuthFileEq, _
         eParameterSaveFunction.sftFncAuthSaveSetValue, _
         eParameterSaveFunction.sftFncAuthFileSetValue, _
         eParameterSaveFunction.sftFncAhthSavePsiocs, _
         eParameterSaveFunction.sftFncAuthFilePsiocs
    End Select

End Sub
'----------------------------------------------------------------------------

' About Menu
' ツールバーのボタン割り当て
Public Sub mnuAbout_Click(Index As Integer)

    Dim strIconFile As String

    strIconFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_ICN_DIR$ & SYS_MAIN_ICON$

    Select Case Index
        Case 1
            Set mfrmInformation _
            = fncInformationFormShow(mfrmInformation, strIconFile$, intNowBilingalFlag%, Me)
        Case Else
    End Select

End Sub
'----------------------------------------------------------------------------

' Languege Menu
' ツールバーのボタン割り当て
Public Sub mnuLanguage_Click(Index As Integer)

    Call SetLanguage(Index)

End Sub
'----------------------------------------------------------------------------

' 言語切替え
Private Sub SetLanguage(ByVal intBilingal As Integer)

    Dim intLp       As Integer
    Dim intMax      As Integer
    Dim strOpLogENG As String
    Dim strOpLogJPN As String

    intNowBilingalFlag = intBilingal

    '--- すべてチェックをはずす
    intMax% = (mnuLanguage.Count - 1)
    For intLp = 0 To intMax%
        mnuLanguage(intLp).Checked = False
    Next intLp

    '--- Checkをつける
    If intNowBilingalFlag >= 0 And intNowBilingalFlag < mnuLanguage.Count Then
        mnuLanguage(intNowBilingalFlag).Checked = True
    End If

    'メニューの再描画
    Me.MenuSetting() = intNowBilingalFlag

    If g_typSystemParam.typOther.intBilingal% <> intNowBilingalFlag% Then
        If intNowBilingalFlag% = 0 Then
            '*** 英語モード
            strOpLogENG$ = "English mode change."
            strOpLogJPN$ = "英語語モード切り替え"
        Else
            '*** 日本語モード
            strOpLogENG$ = "Japanese mode change."
            strOpLogJPN$ = "日本語モード切り替え"
        End If
        '
        intLp% = fncWriteOpLog("LANGUAGE CHANGE", "言語切替", _
            strOpLogENG$, strOpLogJPN$, "0", _
            GetCurrentLoginUserName$, intNowBilingalFlag%)
    End If

    ' バイリンガルフラグ設定
    g_typSystemParam.typOther.intBilingal = intNowBilingalFlag

    ' 画面再描写要求
    ptySetRedraw = True

End Sub
'----------------------------------------------------------------------------

' Screen Menu
' ツールバーのボタン割り当て
Public Sub mnuScreen_Click(Index As Integer)
    Call SetScreen(Index)

End Sub
'----------------------------------------------------------------------------

' 画面切替え
Public Sub SetScreen(ByVal intScreenNo As Integer)
'@@@
'
'    Dim intLp           As Integer
'    Dim intMax          As Integer
'    Dim intOldScreen    As Integer
'    Dim blnChange       As Boolean
'
'    blnChange = False
'    intOldScreen = ptyScreenNo
'
'    '--- すべてチェックをはずす
'    intMax% = (mnuScreen.Count - 1)
'    For intLp = 0 To intMax%
'        mnuScreen(intLp).Checked = False
'    Next intLp
'
'    '--- Checkをつける
'    If intScreenNo% >= 0 _
'    And intScreenNo% < m_intScreenCount% Then
'        mnuScreen(intScreenNo%).Checked = True
'        ptyScreenNo = intScreenNo% + 1
'
'        If intOldScreen% <> (intScreenNo% + 1) Then
'            blnChange = True
'        End If
'    End If
'
'    If blnChange Then
'        Call DrawScreen(intScreenNo% + 1, picScreen)
'    End If
'
'    ' 画面データ再描写
'    ptySetRedraw = True
'
'@@@
End Sub
'----------------------------------------------------------------------------

' Debug Menu
Public Sub mnuDebug_Click(Index As Integer)

    Dim lngResult               As Long

    Select Case Index
        Case 0
'        Load frmS02F41
'        frmS02F41.Show
        Case 1
        lngResult = SystemWindowLock(True)
        Case 2
        lngResult = SystemWindowLock(False)
    End Select

End Sub
'----------------------------------------------------------------------------

'============================================================================
'       メニュー処理
'============================================================================

' 機能の有無判定
Public Function fncCheckSubWindow(ByVal intNo As Integer) As Boolean

    Dim blnRet As Boolean

    blnRet = False

    With g_typSystemParam.typFunction

        Select Case intNo%
        ' System Menu
        Case enumAccountNo.eHostParaEditFunc
            ' HOST Parameter Edit Function
            If .intHsmsSuport% <> 0 _
            Or .intSecsSuport% <> 0 Then
                blnRet = True
            End If

        Case enumAccountNo.eAccountEditor
            ' Account Editor
            If .intAccountSupport% <> 0 Then
                blnRet = True
            End If

        Case enumAccountNo.ePasswordEditor
            ' Password Editor
            If g_typSystemParam.typOther.intAccountEnable% = 0 Then
                blnRet = True
            End If

        Case enumAccountNo.eFuncLevelEditor
            ' Function Level Editor
            If g_typSystemParam.typOther.intAccountEnable% = 0 Then
                blnRet = True
            End If

        Case enumAccountNo.eClockSetting
            ' Clock Set
            blnRet = True

        Case enumAccountNo.eMonirorExit
            ' Monitor End Execute
            blnRet = True

        ' Process Menu
        Case enumAccountNo.eRecipeEditor
            ' Recipe Table
            blnRet = True

        Case enumAccountNo.eLotRestart
            ' Lot Restart
            blnRet = True

        Case enumAccountNo.eLotCancel
            ' Lot Cancel
            blnRet = True

        Case enumAccountNo.eDataMainte
            ' Data Mainte
            blnRet = True

        Case enumAccountNo.eTeachingParamater
            ' Teaching Paramater
            blnRet = True

        Case enumAccountNo.eTimeParamater
            ' Time Paramater
            blnRet = True

        Case enumAccountNo.eModeParamater
            ' Mode Paramater
            blnRet = True

        ' Equipment List Menu
        Case enumAccountNo.eAlarms
            ' Alarms Function
            blnRet = True

        ' Signal Tower
        Case enumAccountNo.eSignalTower
            ' Signal Tower
            blnRet = True
            
        ' Parameter Edit
        Case enumAccountNo.eParameter
            ' Parameter Edit
            blnRet = True

        ' BarcodeRead Menu
        Case enumAccountNo.eBarcodeRead
            ' Barcode Read Function
            blnRet = True

        ' Mode Menu
        Case enumAccountNo.eModeChange
            If .intSecsSuport% <> 0 _
            Or .intHsmsSuport% <> 0 Then
                blnRet = True
            End If

        Case enumAccountNo.eInlineMode
            blnRet = True

' Del. Begin. 2009/04/06 By T.Tometsuka.(@02) 今回仕様では不要
'        Case enumAccountNo.eHostEventEnable
'            ' HOST Event List Edit Function
'            If .intHsmsSuport% <> 0
'            Or .intSecsSuport% <> 0 Then
'                blnRet = True
'            End If
' Del. End.

        Case enumAccountNo.eHostRealMesList
            ' HOST Real Message List
            If .intHsmsSuport% <> 0 _
            Or .intSecsSuport% <> 0 Then
                blnRet = True
            End If

        Case enumAccountNo.eHostTerminalReq
            ' HOST Terminal Request
            If .intHsmsSuport% <> 0 _
            Or .intSecsSuport% <> 0 Then
                blnRet = True
            End If

        Case enumAccountNo.eHostTerminalView
            ' HOST Terminal Viewer
            If .intHsmsSuport% <> 0 _
            Or .intSecsSuport% <> 0 Then
                blnRet = True
            End If
        
        Case enumAccountNo.eHostDiagSend
            ' HOST Loopback Send
            If .intHsmsSuport% <> 0 _
            Or .intSecsSuport% <> 0 Then
                blnRet = True
            End If

' Del. Begin. 2009/04/06 By T.Tometsuka.(@02) 今回仕様では不要
'        Case enumAccountNo.eHostAlarmEnable
'            ' HOST Alarm Enable Setting Function
'            If .intHsmsSuport% <> 0
'            Or .intSecsSuport% <> 0 Then
'                blnRet = True
'            End If
' Del. End.

        Case enumAccountNo.eHostTerminalView
            If .intHsmsSuport% <> 0 _
            Or .intSecsSuport% <> 0 Then
                blnRet = True
            End If
            
' Del. Begin. 2009/04/06 By T.Tometsuka.(@02) 今回仕様では不要
'        Case enumAccountNo.eHostCEIDEnable
'            If .intHsmsSuport% <> 0
'            Or .intSecsSuport% <> 0 Then
'                blnRet = True
'            End If
' Del. End.

        ' Others
        Case enumAccountNo.eHistoryUtility
            ' History Utility Function
            If .intDBSuport% <> 0 Then
                blnRet = True
            End If

    End Select

    End With

    fncCheckSubWindow = blnRet

End Function

' Windowの実行
Public Sub ExecuteSubWindow( _
    ByVal intNo As Integer, ByVal P_MessFlag As Boolean, _
    Optional ByVal intSubFuncCode As Integer = 0, _
    Optional ByVal intSubPageCode As Integer = 0)

    Dim intResult           As Integer
    Dim blnResult           As Boolean
    Dim blnFindResult       As Boolean
    Dim strMsg              As String

    If (Not fncCheckSubWindow(intNo%)) Then Exit Sub

    strMsg$ = ""

    ' Account認証機能有効/無効判定
    If g_typSystemParam.typOther.intAccountEnable% = 1 Then

        ' 認証が必要なフォームが開いているか取得
        blnFindResult = CheckSubWindow(intNo%, intSubFuncCode%, intSubPageCode%, P_MessFlag)

        ' 既に認証が完了しているか判定(フォームが開いているか)
        If Not blnFindResult Then

            ' 選択したメニューにAccount機能が必要か判定
            intResult% = fncCheckAccountEnable%(intNo%)

            ' Account情報あり
            If intResult% = 1 Then

                ' 現在ログインフォームが表示されているかのチェック
                blnResult = fncGetFormLoaded("AccountInputForm")
                If blnResult Then
                        If intNowBilingalFlag = 0 Then
                        strMsg$ = "At present, It is during an authorizing."
                    Else
                        strMsg$ = "現在認証中です。"
                    End If
                Else

                    ' LOG-IN
                    m_hLogin% = GetNewLoginHandle%()
                    If m_hLogin% <> -1 Then
                        With m_LoginFunction(m_hLogin%)
                            .intFunctionNO% = intNo%
                            .intFunctionCode% = intSubFuncCode%
                            .intPageCode% = intSubPageCode%
                            .intLoginFunctionNo% = 0
                            .blnMesCode = P_MessFlag
                        End With
                        Set M_LoginForm = GetLoginFormInstance(m_hLogin)
                        intResult% = LoginCheck%(m_hLogin)
                    End If
                End If
            Else
                ' Account情報なし
                strMsg$ = ActivateSubWindow(intNo%, intSubFuncCode%, intSubPageCode%, P_MessFlag, blnFindResult)

            End If

        Else
            ' 認証済み(既にフォームが開かれている)
            strMsg$ = ActivateSubWindow(intNo%, intSubFuncCode%, intSubPageCode%, P_MessFlag, blnFindResult)

        End If
    Else

        ' 現在Accountに権限が有るかを認証する
        blnResult = CheckExecuteEnabled(intNo%)

        If blnResult Then
            ' 既に認証が完了しているか取得(フォームが開いているか)
            blnFindResult = CheckSubWindow(intNo%, intSubFuncCode%, intSubPageCode%, P_MessFlag)

            strMsg$ = ActivateSubWindow(intNo%, intSubFuncCode%, intSubPageCode%, P_MessFlag, blnFindResult)

        Else
            If P_MessFlag Then
                If intNowBilingalFlag = 0 Then
                    strMsg$ = "There is no executed authority."
                Else
                    strMsg$ = "実行権限が有りません。"
                End If
            End If
        End If

    End If

    ' エラーメッセージ
        If LenB(strMsg$) > 0 Then _
            Call frmMsgBox.ShowMessageBox(, strMsg$, 5000)

End Sub
'----------------------------------------------------------------------------

Public Sub ExecuteFunctionLevelAccount( _
    ByVal intNo As Integer, _
    ByVal intLoginFunctionNo As Integer, _
    ByVal P_MessFlag As Boolean, _
    Optional ByVal intSubFuncCode As Integer = 0, _
    Optional ByVal intSubPageCode As Integer = 0)

    Dim intResult           As Integer
    Dim blnResult           As Boolean
    Dim blnFindResult       As Boolean
    Dim strMsg              As String

    If (Not fncCheckSubWindow(intNo%)) Then Exit Sub

    strMsg$ = ""

    ' Account/FunctionAccount認証機能有効/無効判定
    If g_typSystemParam.typOther.intAccountEnable% = 1 And _
       g_typSystemParam.typOther.intFunctionAccountEnable% = 1 Then

        ' 選択したメニューにAccount機能が必要か判定
        intResult% = fncCheckAccountEnable%(intNo%)

        ' Account情報あり
        If intResult% = 1 Then

            ' 現在ログインフォームが表示されているかのチェック
            blnResult = fncGetFormLoaded("AccountInputForm")
            If blnResult Then
                If intNowBilingalFlag = 0 Then
                    strMsg$ = "At present，It is during an authorizing."
                Else
                    strMsg$ = "現在認証中です。"
                End If
                Call subFunctionLoginAuthTerminated( _
                    intLoginFunctionNo%, False, intSubFuncCode%, strMsg$)

            Else
                ' LOG-IN
                m_hLogin% = GetNewLoginHandle%()
                If m_hLogin% <> -1 Then
                    With m_LoginFunction(m_hLogin%)
                        .intFunctionNO% = intNo%
                        .intFunctionCode% = intSubFuncCode%
                        .intPageCode% = intSubPageCode%
                        .intLoginFunctionNo% = intLoginFunctionNo%
                        .blnMesCode = P_MessFlag
                    End With
                    Set M_LoginForm = GetLoginFormInstance(m_hLogin)
                    intResult% = LoginCheck%(m_hLogin)
                End If
            End If
        Else
            ' Account情報なし
            Call subFunctionLoginAuthTerminated(intLoginFunctionNo%, True, intSubFuncCode%)

        End If

    End If


End Sub

' 指定した機能番号のフォームの認証が必要か判定する
' 戻り値:True    認証不要(既にフォームが開いている,またはアカウントチェック不要)
'        False  認証必要(まだフォームが開いていない)
Private Function CheckSubWindow(intNo As Integer, _
                                intSubFuncCode As Integer, _
                                intSubPageCode As Integer, _
                                P_MessFlag As Boolean) As Boolean

    Dim intResult       As Integer
    Dim lngResult       As Integer
    Dim blnResult       As Boolean
    Dim blnFindResult   As Boolean
    Dim strCmd          As String
    Dim strMsg          As String

    Select Case intNo%

    ' SYSTEM Menu
    Case eAccountEditor             ' Account Edit 起動
        blnFindResult = fncGetFormLoaded("AccountEditForm")

    Case eClockSetting              ' Clock Setting 起動
        blnFindResult = fncGetFormLoaded("DateTimeForm")

    ' Password Menu
    Case ePasswordEditor            ' Password Edit 起動
        blnFindResult = fncGetFormLoaded("PasswordEditForm")

    Case eFuncLevelEditor           ' Function Exec Level Edit 起動
        blnFindResult = fncGetFormLoaded("FuncLevelEditForm")

    ' Exit Monitor
    Case eMonirorExit               ' モニタ終了
        blnFindResult = fncGetFormLoaded("ExitMonitorForm")

    ' その他 モニタ
    Case eAlarms                    ' Alarms
        blnFindResult = fncGetFormLoaded("AlarmsForm")
    
    Case eSignalTower               ' SignalTower
        blnFindResult = fncGetFormLoaded("SignalTowerForm")
    Case eParameter                 ' Parameter Editor
        blnFindResult = fncGetFormLoaded("ParamEditForm")
    
    Case eBarcodeRead               ' BarcodeRead
        blnFindResult = fncGetFormLoaded("BarcodeReadForm")

    ' Mode Menu
    Case eModeChange                ' Mode Change
        blnFindResult = fncGetFormLoaded("EquipmentModeChange")

    ' Recipe Menu
    Case eRecipeEditor              ' Recipe Editor
' >>> Recipe Delete >>>
'        If g_typSystemParam.typOther.intFunctionAccountEnable% = 1 Then
'            blnFindResult = True
'        Else
'            blnFindResult = fncCheckRecipeFormEnableFlag(eRecipeView)
'        End If
' <<< Recipe Delete <<<
        blnFindResult = fncGetFormLoaded("RecipeEditForm")
    ' Lot Restart
    Case eLotRestart                ' Lot Restart
        blnFindResult = fncGetFormLoaded("LotRestartForm")

    ' Lot Cancel
    Case eLotCancel                 ' Lot Cancel
        blnFindResult = fncGetFormLoaded("LotCancelForm")

    Case eDataMainte                ' Data Maintenance
        If intSubFuncCode = 0 Then
            ' Maintenance Form
            blnFindResult = fncGetFormLoaded("MaintenanceForm")
' Del. 2009/01/23 by M.Yasuda YYY>
'            ' ウエハメンテナンスフォームが開いている時はメンテナンスフォームを開かない
'            blnResult = fncGetFormLoaded("WaferMaintenanceForm")
' <YYY
            If (Not blnResult) Then

            Else
                blnFindResult = False
            End If

        ElseIf intSubFuncCode = 1 Then
            ' Data Erase
        ElseIf intSubFuncCode = 2 Then
            ' Maintenance Position Data
        ElseIf intSubFuncCode = 3 Then
            ' Maintenance Batch Data
        End If

    ' Teaching Paramater
    Case eTeachingParamater         ' Teaching Paramater
        blnFindResult = fncGetFormLoaded("TeachingParamaterForm")

    ' Time Paramater
    Case eTimeParamater             ' Time Paramater
        blnFindResult = fncGetFormLoaded("TimeParamaterForm")

    ' Mode Paramater
    Case eModeParamater             ' Mode Paramater
        blnFindResult = fncGetFormLoaded("ModeParamaterForm")

    ' DB Utility Menu
    Case eHistoryUtility            ' Data-Base Utility
        blnFindResult = False

    ' Host Menu
    Case eHostRealMesList           ' Real Message List
        blnFindResult = fncGetFormLoaded("HSMS Communication Monitor")

' Del. Begin. 2009/04/06 By T.Tometsuka.(@02) 今回仕様では不要
'    Case eHostEventEnable           ' Event List
'        blnFindResult = fncGetFormLoaded("HostEventReportView")
'
'    Case eHostAlarmEnable           ' Alarm Event Enalble
'        blnFindResult = fncGetFormLoaded("HostAlarmEnableSetting")
' Del. End.

    Case eHostTerminalView          ' Terminal Viewer
        blnFindResult = fncGetFormLoaded("TermViewForm")
    
' Del. Begin. 2009/04/06 By T.Tometsuka.(@02) 今回仕様では不要
'    Case eHostCEIDEnable            ' Event List
'        blnFindResult = fncGetFormLoaded("HostEventReportSetting")
' Del. End.
        
    Case eHostTerminalReq
        blnFindResult = fncGetFormLoaded("TermSendForm")
        
' Del. Begin. 2009/04/23 By T.Tometsuka.
'    Case eHostDiagRecv
'        blnFindResult = fncGetFormLoaded("DiagRecvForm")
' Del. End.

    Case eHostDiagSend
        blnFindResult = fncGetFormLoaded("DiagSendForm")

'    Case eHostCTRTerminalView           ' Terminal View(CTR)
'        blnFindResult = fncGetFormLoaded("TermRecvSingle_Coater")
'
'    Case eHostDEVTerminalView           ' Terminal View(DEV)
'        blnFindResult = fncGetFormLoaded("TermRecvSingle_Developer")

    Case eHostParaEditFunc          ' Parameter Setting
        blnFindResult = fncGetFormLoaded("HSMS Parameter Setting for Host Line")
'        blnFindResult = blnFindResult Or fncGetFormLoaded("HSMS Parameter Setting for EDA Line")

    Case Else
        blnFindResult = False

    End Select

    CheckSubWindow = blnFindResult

End Function

' フォームを開く
Private Function ActivateSubWindow(intNo As Integer, _
                                   intSubFuncCode As Integer, _
                                   intSubPageCode As Integer, _
                                   P_MessFlag As Boolean, _
                                   blnActiveFlag As Boolean) As String

    Dim intResult       As Integer
    Dim lngResult       As Integer
    Dim blnResult       As Boolean
    Dim blnFormStatus   As Boolean
    Dim blnFindResult   As Boolean
    Dim strCmd          As String
    Dim strMsg          As String
    Dim typMin      As POINTAPI
    Dim typMax      As POINTAPI
    Dim typRect     As RECT
    Dim enmState    As E_APPWINDOWPLACE
    Dim lngH        As Long
    Dim lngW        As Long
    ' ---

    strMsg$ = ""

    Select Case intNo%

    ' SYSTEM Menu
    Case eAccountEditor             ' Account Edit 起動
        If blnActiveFlag Then

        Else
            Load frmAccountEdit
            frmAccountEdit.Show , frmMonitorMain
        End If

    Case eClockSetting              ' Clock Setting 起動
        If blnActiveFlag Then
            frmDateTime.Show , frmMonitorMain
        Else
            Load frmDateTime
            frmDateTime.Show , frmMonitorMain
        End If

    ' Password Menu
    Case ePasswordEditor            ' Password Edit 起動
        If blnActiveFlag Then

        Else
            Load frmPasswordEdit
            frmPasswordEdit.Show , frmMonitorMain
        End If

    Case eFuncLevelEditor           ' Function Exec Level Edit 起動
        If blnActiveFlag Then

        Else
            Load frmFuncLevelEdit
            frmFuncLevelEdit.Show , frmMonitorMain
        End If

    ' Exit Monitor
    Case eMonirorExit               ' モニタ終了
        If blnActiveFlag Then

        Else
            Load frmExitMonitor
            frmExitMonitor.Show , frmMonitorMain
        End If

    ' Process
    ' Recipe Table
    Case eRecipeEditor
        If blnActiveFlag Then

        Else
            Load frmRecipeEdit
        End If
            frmRecipeEdit.Show , frmMonitorMain

    Case eEQInit                    ' EQ Init
        ' Init処理

    Case eLotRestart                ' Lot Restart
        If blnActiveFlag Then

        Else
'            Load frmLotRestart
'            frmLotRestart.Show , frmMonitorMain
        End If

    Case eLotCancel                 ' Lot Cancel
        If blnActiveFlag Then

        Else
'            Load frmLotCancel
'            frmLotCancel.Show , frmMonitorMain
        End If

    Case eDataMainte                ' Data Maintenance
        If intSubFuncCode = 0 Then
            ' メンテナンス実行中判定
'            If Not fncGetMainteActivate() Then
' Rep. 2009/01/23 by M.Yasuda YYY>
' コメントアウトを解除
                If blnActiveFlag Then
                    frmMaintenance.Show
                Else
                    Load frmMaintenance
                    frmMaintenance.Show
                End If
' <YYY
'            End If

        ElseIf intSubFuncCode = 1 Then
            ' Data Erase
        ElseIf intSubFuncCode = 2 Then
            ' Maintenance Position Data
        ElseIf intSubFuncCode = 3 Then
            ' Maintenance Batch Data
        End If

    Case eTeachingParamater         ' Teaching Paramater
        If blnActiveFlag Then
            frmTeachingParamater.Show , frmMonitorMain
        Else
            Load frmTeachingParamater
            frmTeachingParamater.Show , frmMonitorMain
        End If

    Case eTimeParamater             ' Time Paramater
        If blnActiveFlag Then
            frmTimeParamater.Show , frmMonitorMain
        Else
            Load frmTimeParamater
            frmTimeParamater.Show , frmMonitorMain
        End If
    Case eParameter                 ' SignalTower
        If Not blnActiveFlag Then
            Load frmParamEdit
        End If
            frmParamEdit.Show , frmMonitorMain

    Case eModeParamater             ' Mode Paramater
        If blnActiveFlag Then
            frmModeParamater.Show , frmMonitorMain
        Else
            Load frmModeParamater
            frmModeParamater.Show , frmMonitorMain
        End If

    ' その他 モニタ
    Case eAlarms                    ' Alarms
' Rep. Begin. 2009/04/22 By T.Tometsuka. 単独ｱﾗｰﾑ表示画面の廃止
'        If blnActiveFlag Then
'            frmAlarms.Show , frmMonitorMain
'        Else
'            Load frmAlarms
'            frmAlarms.Show , frmMonitorMain
'        End If
' Rep. Body.
        If blnActiveFlag Then
            frmAlarmList.Show , frmMonitorMain
        Else
            Load frmAlarmList
            frmAlarmList.Show , frmMonitorMain
        End If
' Rep. End.
    
    Case eSignalTower               ' SignalTower
        If Not blnActiveFlag Then
            Load frmSignalTower
        End If
            frmSignalTower.Show , frmMonitorMain

    Case eBarcodeRead               ' BarcodeRead
        If blnActiveFlag Then
            frmBarcodeRead.Show , frmMonitorMain
        Else
            Load frmBarcodeRead
            frmBarcodeRead.Show , frmMonitorMain
        End If
        ' ins. 2009/05/11 h.tokieda --->
        Call frmBarcodeRead.DisplayForm
        ' <--- ins. 2009/05/11 h.tokieda

    ' Mode Menu
    Case eModeChange                ' Mode Change
        If Not blnActiveFlag Then
            Load frmModeChange
        End If
            frmModeChange.Show , frmMonitorMain

    ' In-Line Mode
    Case eInlineMode
        If blnActiveFlag Then
        Else
            Load frmInlineMode
            frmInlineMode.Show , frmMonitorMain
        End If

    ' DB Utility Menu
    Case eHistoryUtility            ' Data-Base Utility

        Call SetAppNameActivate(UCase("Database Utility"), 0, blnFindResult)

        If Not blnFindResult Then
            '
            strCmd = SYS_MAIN_DIR$ & SYS_SUB_DIR$ _
                & SYS_EXE_DIR$ & SYS_DBUTILITY_NAME$
            lngResult = Shell(strCmd, vbNormalFocus)

        ' フォームが端に移動された時、中央に再表示を行う
        Else

        End If

    ' Host Menu
    Case eHostRealMesList           ' Real Message List
' Rep. Begin. 2009/04/08 By T.Tometsuka.(@02) HOST通信モニター画面変更
'        If blnActiveFlag Then
'            Call ShowHSMSMonitorForm
'        Else
'            Call LoadHSMSMonitorForm
'        End If
' Rep. Body.
        ' HOST通信画面は常駐型画面の為、通常時は表示・非表示のみの操作である
        Call g_frmHostMonitor.ShowDisplay(frmMonitorMain)
' Rep. End.

' Del. Begin. 2009/04/06 By T.Tometsuka.(@02) 今回仕様では不要
'    Case eHostAlarmEnable           ' Alarm Event Enalble
'        If Not blnActiveFlag Then
'            Load frmHostAlarmEnableList
'        End If
'        frmHostAlarmEnableList.Show , frmMonitorMain
' Del. End.
    
    Case eHostTerminalView          ' Terminal Viewer
        If blnActiveFlag Then
            frmHostMessage.Show , frmMonitorMain
        Else
            Load frmHostMessage
            Call frmHostMessage.subIniHostMegForm
        End If

    Case eHostParaEditFunc          ' Parameter Setting
        
' Rep. Begin. 2009/04/07 By T.Tometsuka.(@02) ﾓｼﾞｭｰﾙ置換
'        If blnActiveFlag Then
''            frmSECSSetting.Show , frmMonitorMain
'            frmHSMSSetting.Show , frmMonitorMain
'        Else
''            Load frmSECSSetting
''            frmSECSSetting.Show , frmMonitorMain
'            Load frmHSMSSetting
'            frmHSMSSetting.Show , frmMonitorMain
'        End If
' Rep. Body.
        If blnActiveFlag Then
            Call frmHostSetting.Show(, frmMonitorMain)
        Else
            Call Load(frmHostSetting)
            Call frmHostSetting.Show(, frmMonitorMain)
        End If
' Rep. End.

    ' ins. 2009/03/04 h.tokieda --->
' Del. Begin. 2009/04/06 By T.Tometsuka.(@02) 今回仕様では不要
'    Case eHostEventEnable           ' Event List
'        If Not blnActiveFlag Then
'            Load frmHostEventReportView
'        End If
'        frmHostEventReportView.Show
' Del. End.
    
' Del. Begin. 2009/04/06 By T.Tometsuka.(@02) 今回仕様では不要
'    Case eHostCEIDEnable            ' Event Enable
'        If Not blnActiveFlag Then
'            Load frmHostCEIDSetting
'        End If
'        frmHostCEIDSetting.Show
' Del. End.
        
    Case eHostTerminalReq           ' Terminal Request
' Rep. Begin. 2009/04/23 By T.Tometsuka.
''        If blnActiveFlag Then
''            ' フォームがすでに表示している場合はSHOWしない LEVEL認証
''            'TermSendForm.Show
''        Else
''            Load frmTermSendForm
''            frmTermSendForm.Show
''        End If
'        Call DispDlgTerm(E_TermSend.ets_TerminalSend)
' Rep. Body.
        If Not blnActiveFlag Then
            ' フォームがすでに表示している場合はSHOWしない LEVEL認証
'            Call frmTermSendForm.ShowTermDialog("TermSendForm", , , , , eButtonType.eBtnOkSend, frmMonitorMain)
'        Else
            Call Load(frmTermSendForm)
        End If
            Call frmTermSendForm.ShowTermDialog("TermSendForm", , , , , eButtonType.eBtnOkSend, frmMonitorMain)
' Rep. End.
    
' Del. Begin. 2009/04/23 By T.Tometsuka.
'    Case eHostDiagRecv           ' Terminal Request
'        Call DispDlgTerm(E_TermSend.ets_DiagRecv)
' Del. End.
    
    Case eHostDiagSend           ' Terminal Request
' Rep. Begin. 2009/04/23 By T.Tometsuka.
'        Call DispDlgTerm(E_TermSend.ets_DiagSend)
'    ' <--- ins. 2009/03/04
' Rep. Body.
        If Not blnActiveFlag Then
            Call Load(frmLoopback)
        End If
            Call frmLoopback.ShowLoopback("", "", frmMonitorMain)
' Rep. End.
    
    Case Else
        If P_MessFlag Then
            If intNowBilingalFlag = 0 Then
                strMsg$ = "Illigal Function Code."
            Else
                strMsg$ = "不正な機能番号です。"
            End If
        End If

    End Select

    If LenB(strMsg$) > 0 Then
        ActivateSubWindow$ = strMsg$
    Else
        ActivateSubWindow$ = ""
    End If

End Function

Private Sub subConnectErrorMessage( _
    ByVal strEngCaption As String, ByVal strJpnCaption As String)

    Dim strCaption As String
    Dim strMessage As String

    ' ユーティリティ起動エラー表示
    If intNowBilingalFlag% = 0 Then
        strCaption$ = strEngCaption$ & " error"
        strMessage$ = "It does not connect with the " & strEngCaption$ & "."
    Else
        strCaption$ = strJpnCaption$ & "異常"
        strMessage$ = strJpnCaption$ & "が接続されていません。"
    End If
    Call frmMsgBox.ShowMessageBox(UCase(strCaption$), strMessage$, 5000)

End Sub
'----------------------------------------------------------------------------

' Main Window 以外に アクティブな Windowが有るかを調べる
Private Function fncGetActivSubWindow() As Integer

    Dim nCount  As Integer
    Dim frm     As Form

    nCount% = 0
    For Each frm In Forms
        If frm.Visible Then

            ' メニューフォームは起動中に入れない
            ' Rep. 2007-06-18 by K.Outake OOO>
'            If frm.Tag <> CVar(eFRM_SYSTEMMENU) And frm.Tag <> CVar(eFRM_SYSTEMSUBMENU) Then
            If frm.Tag <> CVar(eFRM_SYSTEMMENU) And frm.Tag <> CVar(eFRM_SYSTEMSUBMENU) And frm.Tag <> CVar(eFRM_SYSTEMMENUTIME) Then
            ' <OOO
                nCount% = nCount% + 1
            End If
        End If
    Next

    fncGetActivSubWindow = nCount%

End Function
'----------------------------------------------------------------------------

' メニューの表示切替
Private Sub subChangeVisibleMenu(ByVal blnVisible As Boolean)

    ' メニューバーの表示設定
    mnuSystems.Visible = blnVisible
    mnuProcesss.Visible = blnVisible
    mnuEqLists.Visible = blnVisible
    mnuModes.Visible = blnVisible
    mnuRecipes.Visible = blnVisible
    mnuDataBases.Visible = blnVisible
    mnuHosts.Visible = blnVisible
    mnuKeys.Visible = blnVisible
    mnuScreens.Visible = blnVisible
    mnuDebugs.Visible = blnVisible

    mnuAbouts.Visible = blnVisible

    ' フォームの高さ設定

    If Not blnVisible Then
        Me.Height = m_Screen.sngHeight - SYS_MAINMENU_HEIGHT
    Else
        Me.Height = m_Screen.sngHeight
    End If

End Sub
'----------------------------------------------------------------------------

' グリッドスタイル設定
Private Sub subIniCassetteGridStyle( _
    ByVal gridCassette As VSFlexGrid)

    Dim intLp1          As Integer
    Dim intLp2          As Integer
    Dim intMax          As Integer
    Dim intRows         As Integer
    ' ins. 2009/03/17 by T.Yamashita ===>
    Dim intPortCount    As Integer
    ' <===

    intMax% = g_typSystemParam.typWaferMax.intMaxWafer%(0)
    intRows% = g_typSystemParam.typWaferMax.intMaxWafer%(1)
    ' Ins. 2009/03/17 by T.Yamashita ===>
    intPortCount% = g_typSystemParam.typWaferMax.intPortCount%
    ' <===
    
    If intRows% < intMax% Then
        ' 長い方の行に合わせる
        intRows% = intMax%
    End If
    With gridCassette
        .Editable = flexEDNone
        .ScrollBars = flexScrollBarVertical
        .ColAlignment(-1) = flexAlignCenterCenter
        .AllowUserResizing = flexResizeNone
        .ExtendLastCol = False
        .AllowSelection = False
        .SelectionMode = flexSelectionFree
        .BackColorSel = &HFFFFFF  'ｶｰｿﾙｾﾙを使用しない
        .ForeColorSel = &H0& 'DEFP_COLOR_BLACK&
        .FontSize = 9 'DEFP_GRID_FONT_SIZE%
        .FontBold = False
        .HighLight = flexHighlightAlways
        .FixedCols = 1
        .FixedRows = 1
        .AutoResize = False
        .Rows = 1
        .Rows& = intRows% + 3 ' ﾗﾍﾞﾙ行(1) + 空白行(1) + 合計行(1) + 1(.Rows)
        
        For intLp1% = 0 To intRows% + 2
            If intLp1% = 0 Then
                If intNowBilingalFlag% = 0 Then
                    .Cell(flexcpText, intLp1%, 0) = "    "
                    ' Rep. 2009/03/12 by T.Yamashita ===>
                    '.Cell(flexcpText, intLp1%, 1) = "Cassette-02"
                    '.Cell(flexcpText, intLp1%, 2) = "Cassette-01"
                    .Cell(flexcpText, intLp1%, 1) = "Cassette-01"
                    .Cell(flexcpText, intLp1%, 2) = "Cassette-02"
                    ' <===
                Else
                    .Cell(flexcpText, intLp1%, 0) = "    "
                    ' Rep. 2009/03/12 by T.Yamashita ===>
                    '.Cell(flexcpText, intLp1%, 1) = "カセット２"
                    '.Cell(flexcpText, intLp1%, 2) = "カセット１"
                    .Cell(flexcpText, intLp1%, 1) = "カセット１"
                    .Cell(flexcpText, intLp1%, 2) = "カセット２"
                    ' <===
                End If
            ElseIf intLp1% = intRows% + 2 Then
                ' 合計枚数
                If intNowBilingalFlag% = 0 Then
                    ' 英語
                    .Cell(flexcpText, intLp1%, 0) = "Total"
                Else
                    ' 日本語
                    .Cell(flexcpText, intLp1%, 0) = "枚数"
                End If
            ElseIf intLp1% <> intRows% + 1 Then
                ' ｽﾛｯﾄ番号表示
                .Cell(flexcpText, intLp1%, 0) = Format(intRows% + 1 - intLp1%, "00")
            End If
        Next intLp1%
        .AutoSize 0
        
        ' Ins. 2009/03/17 by T.Yamashita ===>
        If intPortCount% = 1 Then
            .ColWidth(2) = False
            .ColWidth(1) = .Width - .ColWidth(0)
        End If
        ' <===
                
    End With

End Sub
'-----------------------------------------------------------------------

' グリッドスタイル設定
Private Sub subIniGridStyle( _
    ByVal gridRecipe As VSFlexGrid)

    Dim intLp1          As Integer
    Dim intLp2          As Integer

    With gridRecipe

        .Editable = flexEDNone
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .ExtendLastCol = False
        .AllowSelection = False
        .SelectionMode = flexSelectionByRow
        .BackColorSel = DEFP_COLOR_LITEPINK&
        .ForeColorSel = DEFP_COLOR_BLACK&
        .FontSize = DEFP_GRID_FONT_SIZE%
        .FontBold = False
        .HighLight = flexHighlightAlways
        .FixedCols = 0
        .FixedRows = 1
        .AutoResize = False

        If intNowBilingalFlag% <> 0 Then
            ' 日本語
            .TextMatrix(0, 0) = "パラメータ"
            .TextMatrix(0, 1) = "データ"
            .TextMatrix(0, 2) = "単位"
        Else
            ' 英語
            .TextMatrix(0, 0) = "ParameterName"
            .TextMatrix(0, 1) = "Data"
            .TextMatrix(0, 2) = "Unit"
        End If

    End With
End Sub
'-----------------------------------------------------------------------

' レシピ表示
'Private Sub RecipeDisp(ByVal blnInitFlag As Boolean)
Public Sub RecipeDisp(ByVal blnInitFlag As Boolean)

    Dim intIp1      As Integer
    Dim intFileNo   As Integer
    Dim intCount    As Integer
    Dim lngAddr     As Long
    Dim lngValue    As Long
    Dim strValue    As String
    Dim blnValue    As Boolean
    Dim intMin      As Integer
    Dim intMax      As Integer
    Dim strLog      As String
    Dim strDesc     As String

    If Me.Option1(0) = True Then
        intFileNo% = 1
    ElseIf Me.Option1(1) = True Then
        intFileNo% = 2
    Else
        intFileNo% = 3
    End If
    If g_intWaferMode% = 2 Then
        ' 3種固定…
        intFileNo% = intFileNo% + 3
    End If
    
    intCount% = 0
    If blnInitFlag = True Then
        VSFlexGrid1.Rows = intCount% + 1
    End If
    
    intMin% = RecipeFileControl.RecipeLimitGet%(False, e_RcpLimitType.elt_RcpTextLine)
    intMax% = RecipeFileControl.RecipeLimitGet%(True, e_RcpLimitType.elt_RcpTextLine)
    For intIp1% = intMin% To intMax%
        If m_typRecipeListText(intFileNo%, intIp1%).strNo$ = "" Then
            Exit For
        End If
        If m_typRecipeListText(intFileNo%, intIp1%).strAt$ <> "@" Then
            With m_typRecipeListText(intFileNo%, intIp1%)
                intCount% = intCount% + 1
                If blnInitFlag = True Then
                    VSFlexGrid1.Rows = intCount% + 1

                    VSFlexGrid1.Cell(flexcpAlignment, intCount%, 0) = flexAlignLeftCenter
                    VSFlexGrid1.Cell(flexcpAlignment, intCount%, 1) = flexAlignRightCenter
                    VSFlexGrid1.Cell(flexcpAlignment, intCount%, 2) = flexAlignLeftCenter
                End If
                If lblPeelST2(0).BackColor <> vbWhite Then
                    lngAddr& = .intSetLAddr%
                    lngAddr& = lngAddr& And &HFFFF
                Else
                    lngAddr& = .intSetLAddr%
                    lngAddr& = (lngAddr& And &HFFFF) + 250
                End If
                Select Case .intSetUAddr%
                Case 1
                    lngValue& = fncGetMelsecData_Word(lngAddr&)
                    blnValue = True
                Case 2
                    lngValue& = fncGetMelsecData_DWord(lngAddr&)
                    blnValue = True
                Case Else
                    If blnInitFlag = True Then
                        VSFlexGrid1.Cell(flexcpAlignment, intCount%, 1) = flexAlignLeftCenter
                    End If
                    strValue$ = fncGetMelsecData_Str(lngAddr&, .intSetUAddr%)
                    blnValue = False
                End Select
                If blnValue = True Then
                    If .intDigit% = 0 Then
                        strValue$ = CStr(lngValue&)
                    Else
                        ' Rep. 2009/05/12 by Y.Tanabe ====
                        'strValue$ = Trim$(CStr(lngValue& \ (10 ^ .intDigit%))) & "." _
                        '    & Right$(String$(.intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ .intDigit%))), .intDigit%)
                        If lngValue& >= 0 Then
                            strValue$ = Trim$(CStr(lngValue& \ (10 ^ .intDigit%))) & "." _
                                & Right$(String$(.intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ .intDigit%))), .intDigit%)
                        Else
                            lngValue& = Abs(lngValue&)
                            strValue$ = "-" & Trim$(CStr(lngValue& \ (10 ^ .intDigit%))) & "." _
                                & Right$(String$(.intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ .intDigit%))), .intDigit%)
                        End If
                        ' ====
                    End If
                End If

                If blnInitFlag = True Then
                    If intNowBilingalFlag% = 0 Then
                        VSFlexGrid1.TextMatrix(intCount%, 0) = .strOtherTextE$
                    Else
                        VSFlexGrid1.TextMatrix(intCount%, 0) = .strOtherTextJ$
                    End If
                    VSFlexGrid1.TextMatrix(intCount%, 2) = .strUnit$
                End If
                VSFlexGrid1.TextMatrix(intCount%, 1) = strValue$
            End With
        End If
    Next intIp1%
    If blnInitFlag = True Then
        If VSFlexGrid1.Rows& > 1 Then
            VSFlexGrid1.Row& = 1
        End If
    End If

End Sub
'----------------------------------------------------------------------------

Private Sub subChangeScrollbar()

    Dim intLp1          As Integer
    Dim lngGridWidth    As Long
    Dim gridRecipe      As VSFlexGrid

    Set gridRecipe = VSFlexGrid1

    ' スクロールバー、スクロールボタン位置の初期化
    Call P_ScrollbarModule.subInitVScrollBarPos(gridRecipe, cmdScroll0, cmdScroll1, ListScroll, 0, -255)

    With gridRecipe
        lngGridWidth& = 0
        For intLp1% = 0 To .Cols - 1
            lngGridWidth& = lngGridWidth& + .ColWidth(intLp1%)
        Next intLp1%

        If .Rows - 1 >= .BottomRow And (.BottomRow - .TopRow + 2) < .Rows - 1 Then
            Call subChangeEnabledVScrollBar(True, cmdScroll0, cmdScroll1, ListScroll)
            Call subInitVScrollBarValue(ListScroll, 1, .Rows - 1, .Row, 1, .BottomRow - 1)
        Else
            Call subChangeEnabledVScrollBar(False, cmdScroll0, cmdScroll1, ListScroll)
        End If
    End With
End Sub
'------------------------------------------------------------------------------

Private Sub cmdScroll0_Click()
    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subChangeVScrollBarValue(0, ListScroll)
End Sub
'------------------------------------------------------------------------------

Private Sub cmdScroll1_Click()
    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subChangeVScrollBarValue(1, ListScroll)
End Sub
'------------------------------------------------------------------------------

'  縦スクロールバー変更
Private Sub ListScroll_Change()
    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subVScrollGrid(VSFlexGrid1, ListScroll)
    If VSFlexGrid1.TopRow > ListScroll.Value Then
        VSFlexGrid1.TopRow = ListScroll.Value
    End If
End Sub
'------------------------------------------------------------------------------

'　縦スクロールバー変更
Private Sub ListScroll_Scroll()
    If m_blnNoScroll Then Exit Sub
    Call ListScroll_Change
End Sub
'------------------------------------------------------------------------------

Private Sub VSFlexGrid1_SelChange()

    ' グリッドセル変更時のスクロールバー同期
    m_blnNoScroll = True
    Call P_ScrollbarModule.subGridScrollVScroll(VSFlexGrid1, ListScroll)
    m_blnNoScroll = False

End Sub
'-----------------------------------------------------------------------

' メッセージダイアログからのイベント受信
Private Sub frmMsgD_ResponseSet(ByVal intResNo As Integer)

    ' エラーリカバリ表示
    Select Case intResNo%
        ' Rep. 2009/04/13 by Y.Tanabe ====
        'Case eDialogRet.eRetYes
        Case eDialogRet.eRetOK
        ' ====
            ' エラーリカバリ表示応答設定
            Call fncSetErrorRecovery(1)
        ' Rep. 2009/04/13 by Y.Tanabe ====
        'Case eDialogRet.eRetNo
        Case eDialogRet.eRetCancel
        ' ====
            ' エラーリカバリ表示応答設定
            Call fncSetErrorRecovery(2)
    End Select
    ' メッセージダイアログを閉じる
    Call frmMsgD.HideMessageDialog

End Sub
'----------------------------------------------------------------------------

' エラーリカバリ表示(メッセージボックス)を表示する
Public Sub ShowErrorRecoveryDialog( _
    Optional ByVal strCaption As String = "", Optional ByVal strMessage As String = "")
    ' Rep. 2009/04/13 by Y.Tanabe ====
    'Call frmMsgD.ShowMessageDialog(strCaption$, strMessage$, eRetNo, eBtnYesNo)
    Call frmMsgD.ShowMessageDialog(strCaption$, strMessage$, eDialogRet.eRetCancel, eButtonType.eBtnOKCancel)
    ' ====
End Sub
'----------------------------------------------------------------------------

Private Sub VSFlexGrid2_EnterCell()
    VSFlexGrid2.BackColorSel = VSFlexGrid2.Cell(flexcpBackColor, VSFlexGrid2.Row&, VSFlexGrid2.Col&)
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubErrLog
' 機  能：ﾓｼﾞｭｰﾙ専用ｴﾗｰﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
' status：新規作成
' ---------------------------------------------------------------------------
Private Sub zsubErrLog(ByVal strModName As String, _
                       ByVal lngErrNum As Long, _
                       ByVal strErrSrc As String, _
                       ByVal strErrDesc As String)

    Dim strLog  As String
    
    If strModName$ = "" Then Exit Sub          ' 対象ﾃﾞｰﾀ無し
    
    If intNowBilingalFlag% = 0 Then
        strLog$ = strModName$ & ": Error Occured "
    Else
        strLog$ = strModName$ & ": 処理異常 "
    End If
    
    Call GS_LogError("frmMonitorMain." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLog
' 機  能：ﾓｼﾞｭｰﾙ専用ﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：String  : ﾛｸﾞ文字列(詳細)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
' status：新規作成
' ---------------------------------------------------------------------------
Private Sub zsubLog(ByVal strModName As String, _
           Optional ByVal strDesc As String = "", _
           Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' 対象ﾃﾞｰﾀ無し
    
    If blnErr Then
        If intNowBilingalFlag% = 0 Then
            strFail$ = ": ProcessFail "
        Else
            strFail$ = ": 処理失敗 "
        End If
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    Call GS_LogEvt("frmMonitorMain." & strLog$, blnErr)
    
End Sub

