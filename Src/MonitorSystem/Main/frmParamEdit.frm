VERSION 5.00
Object = "{D76D7130-4A96-11D3-BD95-D296DC2DD072}#1.0#0"; "Vsflex7D.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmParamEdit 
   BorderStyle     =   1  '³æ½u©T©w
   Caption         =   "Parameter Edit"
   ClientHeight    =   9135
   ClientLeft      =   150
   ClientTop       =   795
   ClientWidth     =   14835
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Courier New"
      Size            =   12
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
   ScaleHeight     =   9135
   ScaleWidth      =   14835
   StartUpPosition =   3  '¨t²Î¹w³]­È
   Tag             =   "ParamEditForm"
   Begin VB.PictureBox picSetvalue 
      Height          =   375
      Left            =   120
      ScaleHeight     =   315
      ScaleWidth      =   315
      TabIndex        =   14
      Top             =   600
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Timer timDataRefresh 
      Left            =   600
      Top             =   90
   End
   Begin Threed.SSPanel pnlGridFrame 
      Height          =   8175
      Left            =   0
      TabIndex        =   0
      Top             =   960
      Width           =   14835
      _Version        =   65536
      _ExtentX        =   26167
      _ExtentY        =   14420
      _StockProps     =   15
      BackColor       =   12648384
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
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
      Begin VB.CommandButton cmdTip0 
         Caption         =   "È"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Index           =   0
         Left            =   3015
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   28
         Top             =   660
         Width           =   555
      End
      Begin VB.CommandButton cmdTip1 
         Caption         =   "É"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Index           =   0
         Left            =   3015
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   27
         Top             =   3450
         Width           =   555
      End
      Begin VB.CommandButton cmdPage1 
         Caption         =   "É"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Index           =   0
         Left            =   3015
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   26
         Top             =   2895
         Width           =   555
      End
      Begin VB.CommandButton cmdPage0 
         Caption         =   "È"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Index           =   0
         Left            =   3015
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   25
         Top             =   1215
         Width           =   555
      End
      Begin Threed.SSPanel InchPanel 
         Height          =   495
         Index           =   1
         Left            =   1800
         TabIndex        =   19
         Top             =   120
         Width           =   1455
         _Version        =   65536
         _ExtentX        =   2566
         _ExtentY        =   873
         _StockProps     =   15
         Caption         =   "SSPanel2"
         BackColor       =   12632256
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   1
         BevelInner      =   2
      End
      Begin Threed.SSPanel InchPanel 
         Height          =   495
         Index           =   0
         Left            =   120
         TabIndex        =   18
         Top             =   120
         Width           =   1455
         _Version        =   65536
         _ExtentX        =   2566
         _ExtentY        =   873
         _StockProps     =   15
         Caption         =   "SSPanel1"
         BackColor       =   12632256
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         BevelInner      =   2
      End
      Begin VB.CommandButton cmdScroll1 
         Caption         =   "É"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Index           =   0
         Left            =   3015
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   5
         Top             =   2340
         Width           =   555
      End
      Begin VB.CommandButton cmdScroll0 
         Caption         =   "È"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Index           =   0
         Left            =   3015
         Style           =   1  '¹Ï¤ù¥~Æ[
         TabIndex        =   4
         Top             =   1785
         Width           =   555
      End
      Begin VB.VScrollBar ListScroll 
         Height          =   1095
         Index           =   0
         LargeChange     =   15
         Left            =   1710
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   1485
         Visible         =   0   'False
         Width           =   555
      End
      Begin Threed.SSPanel pnlTitle 
         Height          =   7815
         Left            =   3600
         TabIndex        =   1
         Top             =   120
         Width           =   11130
         _Version        =   65536
         _ExtentX        =   19632
         _ExtentY        =   13785
         _StockProps     =   15
         ForeColor       =   32768
         BackColor       =   12648384
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   2
         BorderWidth     =   1
         BevelInner      =   1
         RoundedCorners  =   0   'False
         FloodShowPct    =   -1  'True
         Font3D          =   2
         Alignment       =   6
         Begin VB.CommandButton cmdTip0 
            Caption         =   "È"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Index           =   1
            Left            =   10380
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   24
            Top             =   600
            Width           =   555
         End
         Begin VB.CommandButton cmdTip1 
            Caption         =   "É"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Index           =   1
            Left            =   10380
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   23
            Top             =   3375
            Width           =   555
         End
         Begin VB.CommandButton cmdPage1 
            Caption         =   "É"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Index           =   1
            Left            =   10380
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   22
            Top             =   2820
            Width           =   555
         End
         Begin VB.CommandButton cmdPage0 
            Caption         =   "È"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Index           =   1
            Left            =   10380
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   21
            Top             =   1155
            Width           =   555
         End
         Begin VB.ComboBox CmbParamTop 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   15.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Left            =   3900
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   17
            Top             =   120
            Width           =   3615
         End
         Begin VB.TextBox txtParamID 
            BackColor       =   &H00FFFFFF&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            IMEMode         =   2  'Ãö³¬
            Left            =   5880
            MaxLength       =   20
            TabIndex        =   9
            Top             =   120
            Visible         =   0   'False
            Width           =   4095
         End
         Begin VB.CommandButton cmdScroll1 
            Caption         =   "É"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Index           =   1
            Left            =   10380
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   12
            Top             =   2265
            Width           =   555
         End
         Begin VB.CommandButton cmdScroll0 
            Caption         =   "È"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Index           =   1
            Left            =   10380
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   11
            Top             =   1710
            Width           =   555
         End
         Begin VB.VScrollBar ListScroll 
            Height          =   975
            Index           =   1
            LargeChange     =   15
            Left            =   9495
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   1290
            Visible         =   0   'False
            Width           =   555
         End
         Begin VB.ComboBox CmbParamType 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   15.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            ItemData        =   "frmParamEdit.frx":0000
            Left            =   135
            List            =   "frmParamEdit.frx":000D
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   7
            Top             =   120
            Width           =   3735
         End
         Begin VSFlex7DAOCtl.VSFlexGrid gridParamOffLine 
            Height          =   7065
            Index           =   1
            Left            =   120
            TabIndex        =   10
            Top             =   600
            Width           =   10260
            _cx             =   18098
            _cy             =   12462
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
            Rows            =   51
            Cols            =   6
            FixedRows       =   1
            FixedCols       =   1
            RowHeightMin    =   0
            RowHeightMax    =   0
            ColWidthMin     =   0
            ColWidthMax     =   0
            ExtendLastCol   =   0   'False
            FormatString    =   $"frmParamEdit.frx":0043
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
               Index           =   1
               Left            =   0
               TabIndex        =   16
               Top             =   240
               Visible         =   0   'False
               Width           =   735
            End
         End
         Begin VB.Label lblDate 
            Alignment       =   1  '¾a¥k¹ï»ô
            Appearance      =   0  '¥­­±
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BackStyle       =   0  '³z©ú
            Caption         =   "Label1"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   240
            Left            =   10350
            TabIndex        =   20
            Top             =   120
            Width           =   570
         End
         Begin VB.Label lblParamID 
            BorderStyle     =   1  '³æ½u©T©w
            Caption         =   "ParameterID"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Left            =   3900
            TabIndex        =   8
            Top             =   120
            Width           =   1935
         End
      End
      Begin VSFlex7DAOCtl.VSFlexGrid gridParamOffLine 
         Height          =   7275
         Index           =   0
         Left            =   120
         TabIndex        =   3
         Top             =   660
         Width           =   2910
         _cx             =   5133
         _cy             =   12832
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
         Rows            =   101
         Cols            =   2
         FixedRows       =   1
         FixedCols       =   1
         RowHeightMin    =   0
         RowHeightMax    =   0
         ColWidthMin     =   0
         ColWidthMax     =   0
         ExtendLastCol   =   0   'False
         FormatString    =   $"frmParamEdit.frx":00F5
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
            Index           =   0
            Left            =   0
            TabIndex        =   15
            Top             =   240
            Visible         =   0   'False
            Width           =   735
         End
      End
   End
   Begin MSComctlLib.ImageList ilsMenu 
      Left            =   0
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  '¹ï»ôªí³æ¤W¤è
      Height          =   630
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   14835
      _ExtentX        =   26167
      _ExtentY        =   1111
      ButtonWidth     =   609
      ButtonHeight    =   953
      Appearance      =   1
      _Version        =   393216
      Begin VB.Timer timSetvalue 
         Interval        =   100
         Left            =   1080
         Top             =   60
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
Attribute VB_Name = "frmParamEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ƒEƒFƒn[”—£‘•’u
'
'           [ frmParamEdit ]
'
'           ƒpƒ‰ƒ[ƒ^‰æ–ÊƒtƒH[ƒ€
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'                           Rev 01          2009/02/10 By H.Tokieda •¡”Ú¼Ëß‘Î‰
'
' ===========================================================================
'
' +--------------------------------------------------------------------+
' |                                                                    |
' | ‚±‚Ìƒ\ƒtƒgƒEƒFƒA‚Ì’˜ìŒ ‚ÍAƒZƒtƒ@ƒeƒNƒmƒƒW[Š”®‰ïĞ‚É‚ ‚è‚Ü‚·B |
' | ƒZƒtƒ@ƒeƒNƒmƒƒW[Š”®‰ïĞ‚Ì‘–Ê‚É‚æ‚é‹–‘ø‚ğó‚¯‚é‚±‚Æ‚È‚­A       |
' | •¡ÊE“]ÚE“]—p‚·‚é‚±‚ÆA•¡»‚·‚é–A‹y‚Ñ”z•z‚·‚é–‚Í‹Ö~‚µ‚Ü‚·B |
' | ‚±‚Ìƒ\ƒtƒgƒEƒFƒA‚É“‹Ú‚³‚ê‚½‹@”\Eî•ñ‚Ìg—p‚É‚æ‚é‘æOÒ‚Ì         |
' | “Á‹–Œ EÀ—pVˆÄŒ EˆÓ Œ E’˜ìŒ ‚ÌNŠQ‚É‚Â‚¢‚ÄA                 |
' | •¾Ğ‚Í‚»‚ÌÓ”C‚ğ•‰‚¢‚Ü‚¹‚ñB                                       |
' | ‚±‚Ìƒ\ƒtƒgƒEƒFƒA‚É“‹Ú‚³‚ê‚½‹@”\E“à—e‚ÍA“Á‚É——R‚ğ’è‚ß‚é–‚â A  |
' | —\‚·‚é–‚È‚­«—ˆ•ÏX‚·‚éê‡‚ª‚ ‚è‚Ü‚·B                         |
' |                                                                    |
' +--------------------------------------------------------------------+
'
Option Explicit
'================================================================
'   ’è”éŒ¾
'================================================================
' ƒƒOFunction–¼
Private Const FUNCTION_NAME_E           As String = "ParameterEdit"                ' ‘€ìƒƒOƒtƒ@ƒ“ƒNƒVƒ‡ƒ“–¼ English
Private Const FUNCTION_NAME_J           As String = "ParameterEdit"     ''  "ƒpƒ‰ƒ[ƒ^•ÒW"                ' ‘€ìƒƒOƒtƒ@ƒ“ƒNƒVƒ‡ƒ“–¼ Japanese
'   Gridƒ^ƒCƒgƒ‹İ’è
Private Const GRID_TITLE0_E             As String = "No.|ParameterID"
Private Const GRID_TITLE0_J             As String = "No.|ParameterID"     ''   "”Ô†|ƒpƒ‰ƒ[ƒ^ID"

Private Const GRID_TITLE1_J              As String = "İ’è’lAD|NO|ƒeƒLƒXƒg|‹@”\|à–¾|”ÍˆÍ|^İ’è’l|MIN|MAX|S_AT|DIGI|HEXA|SHOW|ITEM|FILE|POS|^SETV"
Private Const GRID_TITLE1_E              As String = "SET_ADR|NO|TEXT|FUNCTION|CONTENTS|RANGE|^SET|MIN|MAX|S_AT|DIGI|HEXA|SHOW|ITEM|FILE|POS|^SETV"

Private Const DEFP_INTERVAL                 As Integer = 5000
Private Const DEFP_GRID_FONT_SIZE           As Integer = 9
'
Private Const DEFP_COLOR_LITEPINK           As Long = &HCCCCFF
Private Const DEFP_COLOR_BLACK              As Long = &H0&
'
Private Const FRM_TEXTLINEMAX% = 100                        ' ƒeƒLƒXƒgƒtƒ@ƒCƒ‹Å‘ås”
Private Const FRM_PARMLINEMAX% = 15
'
' ƒpƒXƒ[ƒhŠÖŒW‚Ìˆ—
Private Const DEFP_MY_PWFUNCNO              As Integer = 261    ' •ÒW
'
Private Const DEFP_DISP_DATETIME            As Boolean = False  ' Date/Time True:•\¦/Fasle:”ñ•\¦

Private Const GRID_VALINPUTLEN          As Integer = 7                          ' 7Œ… “ü—Í‰Â”\Œ…”
Private Const GRID_SETVALCOL            As Integer = 6                          ' İ’è’l
Private strOriginal                         As String 'billy 0215
'================================================================
'   enuméŒ¾
'================================================================
Private Enum enumTeachingGridCol    ' ¸ŞØ¯ÄŞ—ñ ˆÊ’ueNum
    etg_lngSetAdr = 0               ' İ’è’lPLCƒAƒhƒŒƒX
    etg_intNum                      ' NO
    etg_strName                     ' NameText
    etg_strFunction                 ' FunctionText
    etg_strOther                    ' OtherText
    etg_strUnit                     ' UnitText
    etg_strSetVal                   ' İ’è’l
    etg_strMinVal                   ' MIN’l
    etg_strMaxVal                   ' MAX’l
    etg_EditAtt                     ' SET’l•ÒW‘®«
    etg_intDigit                    ' ¬”“_ˆÈ‰ºŒ…”
    etg_HexFlag                     ' BCD/HEX‘®«
    etg_ShowAtt                     ' •\¦‘®«
    etg_intItemNo                   ' ItemNo
    etg_FileNo                      ' Ì§²Ù”Ô†
    etg_Pos                         ' Îß¼Ş¼®İ”Ô†
    etg_BackSetVal                  ' — İ’è’l
    etg_EndPos                      '
End Enum
'   Grid€–Ú’·İ’è
Private Const GRID_SETPC_LEN        As Integer = 8
Private Const GRID_NO_LEN           As Integer = 4
Private Const GRID_NAMETEXT_LEN     As Integer = 16
Private Const GRID_FUNCTIONTEXT_LEN As Integer = 15
Private Const GRID_OTHERTEXT_LEN    As Integer = 40
Private Const GRID_UNITTEXT_LEN     As Integer = 20

Private Const GRID_SET_LEN          As Integer = 8
Private Const GRID_MIN_LEN          As Integer = 8
Private Const GRID_MAX_LEN          As Integer = 8
Private Const GRID_SETATT_LEN       As Integer = 4
Private Const GRID_DIGIT_LEN        As Integer = 4
Private Const GRID_HEX_LEN          As Integer = 4
Private Const GRID_SHOWATT_LEN      As Integer = 4
Private Const GRID_ITEMNO_LEN       As Integer = 4
Private Const GRID_VALUE_LEN        As Integer = 10

Private Enum enumCommandNo                              ' ƒRƒ}ƒ“ƒhƒ{ƒ^ƒ“
    eSeparator1 = 1
    eExit
    eSeparator2
    eEdit
    eSave
    eCancel
    eSeparator3
    eSend
    eCopy
    ePaste
    eDel
    eSeparator4
    eCSV
    eLoad
    eSeparator5
    eRemove
End Enum

Private Enum enumGridCol
    eGridNo = 0
    eGridParamID
    eGridEquipment
End Enum

Private Enum enumDlgFuncNum ' Šm”FÀŞ²±Û¸Ş‚Ì‹@”\—ñ‹“’l
    edfn_Void = 0           ' –³Œø’l
    edfn_Save               ' Save‹@”\
    edfn_Delete             ' Delete‹@”\
End Enum

'================================================================
'   \‘¢‘ÌéŒ¾
'================================================================

'================================================================
'   •Ï”éŒ¾
'================================================================
Private m_hPassIn                   As Integer
Private m_intAuthState              As Integer          ' ”FØó‘Ôi0:‚Ü‚¾ 1:”FØ’† 2:”FØÏ‚İ)
Private WithEvents m_frmPassIn      As frmPasswordInput ' ƒpƒXƒ[ƒh“ü—ÍƒtƒH[ƒ€‚Ö‚ÌQÆ
Attribute m_frmPassIn.VB_VarHelpID = -1

Private m_blnNoScroll       As Boolean
Private m_blnEditMode       As Boolean                  ' Edit Mode :True = Edit Mode
Private blnFormActivateFlag As Boolean                  ' ƒtƒH[ƒ€—LŒøó‘Ô (True : ƒtƒH[ƒ€—LŒø False : ƒtƒH[ƒ€–³Œø)
Private m_lngCopyParam      As Long                     ' ºËß°—pÚ¼Ëß”Ô†(Œ^•ÏX)
Private m_lngCurParType     As Long                     ' Êß×Ò°Àí•Ê
Private m_lngCurParRowPos   As Long                     ' Êß×Ò°Às”Ô†
Private m_typParamData      As ParamDataType

Private WithEvents m_frmCSVSelect       As frmCSVSelect
Attribute m_frmCSVSelect.VB_VarHelpID = -1
Private m_intCSV_Flag                   As Integer

' KeyBoardŠÖŒW
Private m_lngKeyBoard_Row       As Long
Private m_lngKeyBoard_TopRow    As Long
Private m_clsEditItem           As New StringListClass
Private m_blnCopy               As Boolean
' Ins. 2015/10/08 by Y.Tanabe ***>
Private m_blnInput              As Boolean
' <***

Private WithEvents m_frmMsgDialog   As frmMsgDialog     ' Šm”FÀŞ²±Û¸Ş
Attribute m_frmMsgDialog.VB_VarHelpID = -1
Private m_enmFuncNum                As enumDlgFuncNum   ' Šm”FÀŞ²±Û¸Ş‚Ì‹@”\”Ô†
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FCmbParamTop_Click
' ‹@  ”\FCmbParamTop¸Ø¯¸²ÍŞİÄ(ŠY“–Êß×Ò°À‚Ì•\¦)
' ˆø  ”F–³‚µ
' ---------------------------------------------------------------------------
Private Sub CmbParamTop_Click()

    Dim intSel              As Integer
    Dim strLog              As String
    '
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "CmbParameterTop_Click"
    intSel% = CmbParamTop.ListIndex
    
'rep. 2014/07/14 K.Kimura C³ --->
'    m_typParamData = g_typParamData(gridParamOffLine(0).Row&)
    ' Rep. 2015/10/08 by Y.Tanabe ***>
    'If m_blnCopy = False Then
    If (Not m_blnCopy) And (Not m_blnInput) And (Not m_blnEditMode) Then
    ' <***
        m_typParamData = g_typParamData(gridParamOffLine(0).Row&)
    End If
'<--- rep. 2014/07/14 K.Kimura C³

    
    If CmbParamType.ListIndex% = 0 Then
        ' ƒeƒB[ƒ`ƒ“ƒOƒpƒ‰ƒ[ƒ^•\¦
        If intSel% <= g_typParamListIndex.typTeachingIndex.intFileMaxCount% Then
            '
            With gridParamOffLine(1)
                .ColHidden(enumTeachingGridCol.etg_lngSetAdr) = True
                .ColHidden(enumTeachingGridCol.etg_strName) = False
                .ColHidden(enumTeachingGridCol.etg_strFunction) = True
                .ColHidden(enumTeachingGridCol.etg_strMinVal) = True
                .ColHidden(enumTeachingGridCol.etg_strMaxVal) = True
                .ColHidden(enumTeachingGridCol.etg_EditAtt) = True
                .ColHidden(enumTeachingGridCol.etg_intDigit) = True
                .ColHidden(enumTeachingGridCol.etg_HexFlag) = True
                .ColHidden(enumTeachingGridCol.etg_ShowAtt) = True
                .ColHidden(enumTeachingGridCol.etg_intItemNo) = True
                .ColHidden(enumTeachingGridCol.etg_FileNo) = True
                .ColHidden(enumTeachingGridCol.etg_Pos) = True
                .ColHidden(enumTeachingGridCol.etg_BackSetVal) = True
            End With
            '
            Call TeachingDisp(gridParamOffLine(1), intSel%)
            
            Call frmParamEdit.ParameterDataRefresh
        
        End If
    ElseIf CmbParamType.ListIndex% = 1 Then
        ' ƒ‚[ƒhƒpƒ‰ƒ[ƒ^•\¦
        If intSel% <= g_typParamListIndex.typParameterIndex.intFileMaxCount% Then
            With gridParamOffLine(1)
                .ColHidden(enumTeachingGridCol.etg_lngSetAdr) = True
                .ColHidden(enumTeachingGridCol.etg_strName) = False
                .ColHidden(enumTeachingGridCol.etg_strFunction) = True
                .ColHidden(enumTeachingGridCol.etg_strMinVal) = True
                .ColHidden(enumTeachingGridCol.etg_strMaxVal) = True
                .ColHidden(enumTeachingGridCol.etg_EditAtt) = True
                .ColHidden(enumTeachingGridCol.etg_intDigit) = True
                .ColHidden(enumTeachingGridCol.etg_HexFlag) = True
                .ColHidden(enumTeachingGridCol.etg_ShowAtt) = True
                .ColHidden(enumTeachingGridCol.etg_intItemNo) = True
                .ColHidden(enumTeachingGridCol.etg_FileNo) = True
                .ColHidden(enumTeachingGridCol.etg_Pos) = True
                .ColHidden(enumTeachingGridCol.etg_BackSetVal) = True
            End With
            '
            Call ParameterDisp(gridParamOffLine(1), intSel%)
            
            Call frmParamEdit.ParameterDataRefresh

        End If
    Else
        ' ƒ^ƒCƒ}[•\¦
        If intSel% <= g_typParamListIndex.typTimerIndex.intFileMaxCount% Then
            With gridParamOffLine(1)
                .ColHidden(enumTeachingGridCol.etg_lngSetAdr) = True
                .ColHidden(enumTeachingGridCol.etg_strName) = True
                .ColHidden(enumTeachingGridCol.etg_strFunction) = True
                .ColHidden(enumTeachingGridCol.etg_strMinVal) = True
                .ColHidden(enumTeachingGridCol.etg_strMaxVal) = True
                .ColHidden(enumTeachingGridCol.etg_EditAtt) = True
                .ColHidden(enumTeachingGridCol.etg_intDigit) = True
                .ColHidden(enumTeachingGridCol.etg_HexFlag) = True
                .ColHidden(enumTeachingGridCol.etg_ShowAtt) = True
                .ColHidden(enumTeachingGridCol.etg_intItemNo) = True
                .ColHidden(enumTeachingGridCol.etg_FileNo) = True
                .ColHidden(enumTeachingGridCol.etg_Pos) = True
                .ColHidden(enumTeachingGridCol.etg_BackSetVal) = True
            End With
            '
            Call TimerDisp(gridParamOffLine(1), intSel%)
            
            Call frmParamEdit.ParameterDataRefresh
            
        End If
    End If
    '
    Call subChangeScrollbar(1)

ExitSub:
    On Error GoTo 0
Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitSub
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FCmbParamType_Click
' ‹@  ”\FCmbParamType¸Ø¯¸²ÍŞİÄ(Êß×Ò°ÀID‚ÌÃŞ°Àˆê®‚ğæ“¾‚·‚é)
' ˆø  ”F–³‚µ
' ---------------------------------------------------------------------------
Private Sub CmbParamType_Click()
    
    Dim intSel      As Integer
    Dim lngSetRows  As Long
    Dim strLog      As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "CmbParameterType_Click"
    intSel% = CmbParamType.ListIndex
    
    ' Ins. 2015/10/08 by Y.Tanabe ***>
    If m_blnInput Then
        Call subSetGridEditData(m_lngCurParType, CmbParamType.ListIndex)
    End If
    ' <***
    
    ' ƒRƒ“ƒ{ƒAƒCƒeƒ€ƒZƒbƒg
    Call fncGetTextFileData(intSel%)
    
    CmbParamTop.ListIndex = 0
    
ExitSub:

    On Error GoTo 0
Exit Sub
SetGridRows:
    gridParamOffLine(0).Rows& = lngSetRows&
Return
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitSub
End Sub

Private Sub Form_Activate()
    
    ' •Ï”éŒ¾
    '
    If Not blnFormActivateFlag Then
        '
        ' ƒtƒH[ƒ€‚ğˆê”Ôè‘O‚Éo‚·
        Call TopSetWindow(Me)

        blnFormActivateFlag = True                                          ' ƒtƒH[ƒ€ƒAƒNƒeƒBƒuƒtƒ‰ƒOOn

    End If

End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FForm_Load
' ‹@  ”\FForm“Ç²ÍŞİÄ(‰Šúİ’è)
' ˆø  ”F–³‚µ
' statusFì‹Æ’†
' ---------------------------------------------------------------------------
Private Sub Form_Load()

    Dim intCounter          As Integer
    Dim lngAns              As Long
    Dim lngParNum           As Long
    Dim lngHandle           As Long
    Dim lngListCount        As Long
    Dim strLog              As String
    Dim strModel            As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "Form_Load"
    
    Set m_frmCSVSelect = New frmCSVSelect
    Set m_frmMsgDialog = New frmMsgDialog

    'ó‘Ô‚ÌƒŠƒZƒbƒg
    m_blnEditMode = False
    m_blnCopy = False
    ' Ins. 2015/10/08 by Y.Tanabe ***>
    m_blnInput = False
    m_lngCurParType = -1
    ' <***

    ' Ì«°Ñ‚Ì‰Šú‰»
    lngAns& = zfunInitForm&
    '
    ' ƒRƒ“ƒ{ƒAƒCƒeƒ€ƒZƒbƒg
    ' ALL NAMEƒRƒ“ƒ{ƒ{ƒbƒNƒXæ“ª•\¦ˆ—
    Me.CmbParamTop.Clear
    Me.CmbParamTop.AddItem "ALL NAME"
    
    For intCounter% = 1 To g_typParamListIndex.typTeachingIndex.intFileMaxCount%
        If (Len(Trim$(g_typParamListIndex.typTeachingIndex.strFileNames$(intCounter%))) > 0) And (Trim$(g_typParamListIndex.typTeachingIndex.strAreaType$(intCounter%)) <> "") Then
            Me.CmbParamTop.AddItem Left$(Trim$(g_typParamListIndex.typTeachingIndex.strAreaType$(intCounter%)) & Space$(20), 20)
        End If
    Next intCounter%
    '
    Me.CmbParamTop.ListIndex% = 0
    ' Ins. 2015/09/07 by Y.Tanabe ***> ½¸Û°ÙÊŞ°‚ğ•\¦‚µ‚È‚¢‚æ‚¤‚É•ÏX
    lngHandle& = Me.CmbParamTop.hWnd
    lngListCount& = Me.CmbParamTop.ListCount
    If lngListCount& > 0 Then
        Call SetComboListDispRows(lngHandle&, lngListCount&)
    End If
    ' <***
    
    '
    Me.CmbParamType.Clear
    Me.CmbParamType.AddItem "TeachingParameter"
    Me.CmbParamType.AddItem "ModeParameter"
    Me.CmbParamType.AddItem "TimerParameter"
    Me.CmbParamType.ListIndex% = 0
    
    strModel$ = g_typSystemParam.typEquipment.strEquipmentModel$
    Select Case strModel$
        Case "8101"
            Me.InchPanel(0).Caption = "6 Inch"
            Me.InchPanel(1).Caption = "8 Inch"
        Case "12102"
            ' Ins. 2015/10/01 by Y.Tanabe ***>
            If g_typSystemParam.typRecipe.intRecipeTypeCount = 1 Then
                Me.InchPanel(0).Caption = "12 Inch"
                Me.InchPanel(1).Visible = False
                Me.InchPanel(0).Left = 550
                Me.InchPanel(0).Width = 2200
            Else
            ' <***
                Me.InchPanel(0).Caption = "8 Inch"
                Me.InchPanel(1).Caption = "12 Inch"
            ' Ins. 2015/10/01 by Y.Tanabe ***>
            End If
            ' <***
        Case Else
            Me.InchPanel(0).Caption = "6 Inch"
            Me.InchPanel(1).Caption = "8 Inch"
    End Select
        
    Me.InchPanel(0).BackColor = RGB(128, 255, 255)
    Me.InchPanel(1).BackColor = RGB(128, 255, 0)
    
    If g_intParamNo% = 0 Then
        g_intParamNo% = 1
    End If
    
    lngParNum& = g_intParamNo%
    gridParamOffLine(0).Row& = lngParNum&
    gridParamOffLine(0).TopRow& = lngParNum&
    m_typParamData = g_typParamData(lngParNum&)
    '
    ' ƒpƒ‰ƒ[ƒ^ID•\¦
    '
    Call ParameterIDDisp(gridParamOffLine(0))
    Call TeachingDisp(gridParamOffLine(1), 0)
    Call frmParamEdit.ParameterDataRefresh
    Call P_ScrollbarModule.subInitPos(gridParamOffLine(0), _
                                      cmdScroll0(0), cmdScroll1(0), _
                                      cmdPage0(0), cmdPage1(0), _
                                      cmdTip0(0), cmdTip1(0), _
                                      0, -10 _
                                     )
    Call subChangeScrollbar(0)
    Call P_ScrollbarModule.subInitPos(gridParamOffLine(1), _
                                      cmdScroll0(1), cmdScroll1(1), _
                                      cmdPage0(1), cmdPage1(1), _
                                      cmdTip0(1), cmdTip1(1), _
                                      0, -10 _
                                     )
    Call subChangeScrollbar(1)

    Call CenterMovetoForm(Me)

    timDataRefresh.Interval = DEFP_INTERVAL%
    timDataRefresh.Enabled = True

    ' ”FØ‚Ü‚¾
    m_intAuthState = AUTH_NONE

ExitSub:
    On Error GoTo 0
Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    Call Err.Clear
    Resume Next

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzfunInitForm
' ‹@  ”\FÌ«°ÑºİÄÛ°Ù‚ğ‰Šú‰»‚µ‚Ü‚·
' ˆø  ”F–³‚µ
' –ß‚è’lFLong : ¬Œ÷:0, ¸”s:n
' statusFì‹Æ’†
' ---------------------------------------------------------------------------
Private Function zfunInitForm() As Long
    
    Dim lngRet      As Long
    
    lngRet& = -1
    '
    Me.Caption$ = FUNCTION_NAME_E$
    Me.lblParamID.Caption = "ParameterID"
    Call zsubSetToolBar
    
    ' ƒO?ƒbƒhƒXƒ^ƒC?İ’è
    Call subIniGridStyle(0, gridParamOffLine(0))
    Call subIniGridStyle(1, gridParamOffLine(1))
    
    ' ƒc[?ƒo[‚Ìƒ{ƒ^??‚è?‚Ä
    If SYS_TOUCH_PANEL_ENABLED Then
        Call subChangeVisibleMenu(False)
    End If
    
    lngRet& = 0

End Function

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzsubSetToolBar
' ‹@  ”\FÂ°ÙÊŞ°‚ğ‰Šú‰»‚µ‚Ü‚·
' ˆø  ”F–³‚µ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub zsubSetToolBar()
    
    Dim lngArrayIndex()     As Long
    Dim strArrayTag()       As String

    ReDim lngArrayIndex&(15)
    ReDim strArrayTag$(15)

    lngArrayIndex&(0) = eTBR_Separator
    lngArrayIndex&(1) = eTBR_ExitSub
    lngArrayIndex&(2) = eTBR_Separator
    lngArrayIndex&(3) = eTBR_Edit
    lngArrayIndex&(4) = eTBR_Save
    lngArrayIndex&(5) = eTBR_Cancel
    lngArrayIndex&(6) = eTBR_Separator
    lngArrayIndex&(7) = eTBR_Send
    lngArrayIndex&(8) = eTBR_Copy
    lngArrayIndex&(9) = eTBR_Paste
    lngArrayIndex&(10) = eTBR_Del
    lngArrayIndex&(11) = eTBR_Separator
    lngArrayIndex&(12) = eTBR_CSV
    lngArrayIndex&(13) = eTBR_Load
    lngArrayIndex&(14) = eTBR_Separator
    lngArrayIndex&(15) = eTBR_Remove

    ' ƒc[ƒ‹ƒo[‰Šú‰»
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&, strArrayTag$)
    Call subEnableChange(0)
    
End Sub


' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubChangeVisibleMenu
' ‹@  ”\Fƒƒjƒ…[‚Ì•\¦Ø‘Ö
' ˆø  ”F–³‚µ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub subChangeVisibleMenu(ByVal blnVisible As Boolean)

    ' ƒƒjƒ…[ƒo[‚Ì•\¦İ’è
    mnuEdit.Visible = blnVisible
    mnuOutput.Visible = blnVisible
    mnuInput.Visible = blnVisible
    mnuCancel.Visible = blnVisible

    ' ƒtƒH[ƒ€‚Ì‚‚³İ’è
    If Not blnVisible Then
        Me.Height! = Me.Height! - 285
    Else
        Me.Height! = Me.Height! + 285
    End If

End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FForm_QueryUnload
' ‹@  ”\FFormI—¹‘O²ÍŞİÄ(I—¹ˆ—)
' ˆø  ”F–³‚µ
' ---------------------------------------------------------------------------
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

    timDataRefresh.Enabled = False
    Set m_frmCSVSelect = Nothing
    Set m_frmMsgDialog = Nothing

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FParameterIDDisp
' ‹@  ”\Fƒpƒ‰ƒ[ƒ^ID•\¦
' ˆø  ”FVSFlexGrid : ‘ÎÛ¸ŞØ¯ÄŞ
' ---------------------------------------------------------------------------
Private Sub ParameterIDDisp(ByRef gridRecipe As VSFlexGrid)

    Dim intIp1      As Integer
    Dim intMax      As Integer
    Dim lngBackClr  As Long
    Dim strLog      As String
    Dim strLogDesc  As String
    '
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "ParameterIDDisp"
    intMax% = DEFP_PARAM_MAX
    
    For intIp1% = 1 To intMax%
        ' ƒpƒ‰ƒ[ƒ^–¼‚ğ¸ŞØ¯ÄŞ‚É¾¯Ä
        gridRecipe.Cell(flexcpText&, intIp1%, 1) = g_typParamData(intIp1%).strParamID$
        If g_typParamData(intIp1%).intModeFrag% = 1 Then
            lngBackClr& = RGB(128, 255, 255)
        ElseIf g_typParamData(intIp1%).intModeFrag% = 2 Then
            lngBackClr& = RGB(128, 255, 0)
        Else
            lngBackClr& = gridRecipe.GridColor&
        End If
        If gridRecipe.Cell(flexcpBackColor&, intIp1%, 0) <> lngBackClr& Then
            ' ”wŒiF‚Ì•ÏX‚ª•K—v
            gridRecipe.Cell(flexcpBackColor&, intIp1%, 0) = lngBackClr&
        End If
    Next intIp1%
        
ExitSub:
    On Error GoTo 0
Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitSub
'
End Sub
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FfncGetTextFileData
' ‹@  ”\FINIÌ§²Ù‚©‚çƒeƒLƒXƒgƒf[ƒ^‚ğ“Ç‚İ‚Ş
' ˆø  ”F‚È‚µ
' @  @FInteger    : Œ‹‰Ê
' ---------------------------------------------------------------------------
Private Function fncGetTextFileData(intItem As Integer) As Integer
    '
    ' •Ï”éŒ¾
    Dim intCounter          As Integer

    ' ALL NAMEƒRƒ“ƒ{ƒ{ƒbƒNƒXæ“ª•\¦ˆ—
    Me.CmbParamTop.Clear
    Me.CmbParamTop.AddItem "ALL NAME"
    If intItem% = 0 Then
        ' ƒeƒB[ƒ`ƒ“ƒO
        For intCounter% = 1 To g_typParamListIndex.typTeachingIndex.intFileMaxCount%
            If (Len(Trim$(g_typParamListIndex.typTeachingIndex.strFileNames$(intCounter%))) > 0) And (Trim$(g_typParamListIndex.typTeachingIndex.strAreaType$(intCounter%)) <> "") Then
                Me.CmbParamTop.AddItem Left$(Trim$(g_typParamListIndex.typTeachingIndex.strAreaType$(intCounter%)) & Space$(20), 20)
            End If
        Next intCounter%
    ElseIf intItem% = 1 Then
        ' ƒpƒ‰ƒ[ƒ^
        For intCounter% = 1 To g_typParamListIndex.typParameterIndex.intFileMaxCount%
            If (Len(Trim$(g_typParamListIndex.typParameterIndex.strFileNames$(intCounter%))) > 0) And (Trim$(g_typParamListIndex.typParameterIndex.strAreaType$(intCounter%)) <> "") Then
                Me.CmbParamTop.AddItem Left$(Trim$(g_typParamListIndex.typParameterIndex.strAreaType$(intCounter%)) & Space$(20), 20)
            End If
        Next intCounter%
    Else
        ' ƒ^ƒCƒ}[
        
    End If

End Function
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FTeachingDisp
' ‹@  ”\FƒeƒB[ƒ`ƒ“ƒO•\¦
' ˆø  ”FVSFlexGrid : ‘ÎÛ¸ŞØ¯ÄŞ
' @  @FInteger    : Ì§²Ù”Ô†
' ---------------------------------------------------------------------------
Private Sub TeachingDisp(ByRef gridParameter As VSFlexGrid, ByVal intFileNo As Integer)

    Dim intIp1          As Integer
    Dim intCount        As Integer
    Dim intMin          As Integer
    Dim intMax          As Integer
    Dim intCount1       As Integer
    Dim lngCount        As Long
    Dim lngParamNum     As Long
    Dim strDate         As String
    Dim strTime         As String
    Dim strValue        As String
    Dim strLog          As String
    Dim strParamNo      As String
    Dim pLine           As New StringListClass
    
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "Teaching"

    intCount% = 0
    gridParameter.Rows = intCount% + 1
    '
    ' Å‘å,Å¬’l‚ğæ“¾
    Call pLine.Clear
    
    If intFileNo% = 0 Then
        intMin% = 1
        intMax% = g_typParamListIndex.typTeachingIndex.intFileMaxCount%
    Else
        intMin% = intFileNo%
        intMax% = intFileNo%
    End If
    '
    strParamNo$ = Right$(String$(3, "0") & CStr(gridParamOffLine(0).Row&), 3)
    lngParamNum& = CLng(strParamNo$)
    '
    For intCount1% = intMin% To intMax%
        For intIp1% = 1 To FRM_TEXTLINEMAX%
            If g_typParamListText.typTeachingText(intCount1%, intIp1%).strNo$ = "" Then
                Exit For
            End If
            If g_typParamListText.typTeachingText(intCount1%, intIp1%).strAt$ <> "@" Then
                With g_typParamListText.typTeachingText(intCount1%, intIp1%)
                    intCount% = intCount% + 1
                    ' ¸ŞØ¯ÄŞs‚Ì€”õ
                    gridParameter.Rows = intCount% + 1
                    ' s‚Ìİ’è
                    gridParameter.Cell(flexcpAlignment&, intCount%, enumTeachingGridCol.etg_intNum) = flexAlignRightCenter
                    gridParameter.Cell(flexcpAlignment&, intCount%, enumTeachingGridCol.etg_strName) = flexAlignLeftCenter
                    lngCount& = .intSetUAddr% - .intSetLAddr%
                    gridParameter.Cell(flexcpAlignment&, intCount%, enumTeachingGridCol.etg_strFunction) = flexAlignLeftCenter
                    gridParameter.Cell(flexcpAlignment&, intCount%, enumTeachingGridCol.etg_strOther) = flexAlignLeftCenter
                    ' ’l‚Ì¾¯Ä
                    gridParameter.TextMatrix(intCount%, enumTeachingGridCol.etg_intNum) = .strNo$
                        gridParameter.Cell(flexcpText&, intCount%, enumTeachingGridCol.etg_strName) = .strNameTextE$
                        gridParameter.Cell(flexcpText&, intCount%, enumTeachingGridCol.etg_strFunction) = .strFunctionTextE$
                        gridParameter.Cell(flexcpText&, intCount%, enumTeachingGridCol.etg_strOther) = .strOtherTextE$
                    
                    gridParameter.Cell(flexcpText&, intCount%, enumTeachingGridCol.etg_strUnit) = .strRange$
    
                    ' €–Ú’Ç‰Á
                    strValue$ = m_typParamData.strTeachingData(intCount1%, intIp1%)
                    gridParameter.Cell(flexcpText&, intCount%, enumTeachingGridCol.etg_strSetVal) = strValue$
                    gridParameter.Cell(flexcpText&, intCount%, enumTeachingGridCol.etg_FileNo) = intCount1%
                    gridParameter.Cell(flexcpText&, intCount%, enumTeachingGridCol.etg_Pos) = intIp1%
                    ' s‚Ì‚‚³’²®
                    gridParameter.RowHeight&(intCount%) = gridParameter.RowHeight&(intCount%) * 2
                End With
            End If
        Next intIp1%
    Next intCount1%
        
    ' æ“ªˆÊ’u‚Ì©“®‘I‘ğ
    gridParameter.Row& = 1

ExitSub:
    On Error GoTo 0
Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitSub
End Sub
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FParameterDisp
' ‹@  ”\Fƒpƒ‰ƒ[ƒ^•\¦
' ˆø  ”FVSFlexGrid : ‘ÎÛ¸ŞØ¯ÄŞ
' @  @FInteger    : Ì§²Ù”Ô†
' ---------------------------------------------------------------------------
Private Sub ParameterDisp(ByRef gridParameter As VSFlexGrid, _
                          ByVal intFileNo As Integer)

    Dim intIp1          As Integer
    Dim intCount        As Integer
    Dim intMin          As Integer
    Dim intMax          As Integer
    Dim intCount1       As Integer
    Dim lngCount        As Long
    Dim lngParamNum     As Long
    Dim strValue        As String
    Dim strLog          As String
    Dim strParamNo      As String
    Dim pLine           As New StringListClass
        
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "ParameterDisp"

    intCount% = 0
    gridParameter.Rows = intCount% + 1
    '
    ' Å‘å,Å¬’l‚ğæ“¾
    Call pLine.Clear
    
    If intFileNo% = 0 Then
        intMin% = 1
        intMax% = g_typParamListIndex.typParameterIndex.intFileMaxCount%
    Else
        intMin% = intFileNo%
        intMax% = intFileNo%
    End If

    '
    strParamNo$ = Right$(String$(3, "0") & CStr(gridParamOffLine(0).Row&), 3)
    lngParamNum& = CLng(strParamNo$)

    '
    For intCount1% = intMin% To intMax%
        For intIp1% = 1 To FRM_TEXTLINEMAX%

            If g_typParamListText.typParameterText(intCount1%, intIp1%).strNo$ = "" Then
                Exit For
            End If

            If g_typParamListText.typParameterText(intCount1%, intIp1%).strAt$ <> "@" Then

                With g_typParamListText.typParameterText(intCount1%, intIp1%)
                    intCount% = intCount% + 1
                    ' ¸ŞØ¯ÄŞs‚Ì?”õ
                    gridParameter.Rows = intCount% + 1
                    ' s‚Ìİ’è
                    gridParameter.Cell(flexcpAlignment&, intCount%, enumTeachingGridCol.etg_intNum) = flexAlignRightCenter
                    gridParameter.Cell(flexcpAlignment&, intCount%, enumTeachingGridCol.etg_strName) = flexAlignLeftCenter
                    lngCount& = .intSetUAddr% - .intSetLAddr%
                    gridParameter.Cell(flexcpAlignment&, intCount%, enumTeachingGridCol.etg_strFunction) = flexAlignLeftCenter
                    gridParameter.Cell(flexcpAlignment&, intCount%, enumTeachingGridCol.etg_strOther) = flexAlignLeftCenter
                    ' ’l‚Ì¾¯?
                    gridParameter.TextMatrix(intCount%, enumTeachingGridCol.etg_intNum) = .strNo$
                    gridParameter.Cell(flexcpText&, intCount%, enumTeachingGridCol.etg_strName) = .strNameTextE$
                    gridParameter.Cell(flexcpText&, intCount%, enumTeachingGridCol.etg_strOther) = .strOtherTextE$
                    
                    gridParameter.Cell(flexcpText&, intCount%, enumTeachingGridCol.etg_strUnit) = .strRange$
    
                    ' ?–Ú’Ç‰Á(İ’è’l‚Ì“Ço‚µ)
                    strValue$ = m_typParamData.strModeData(intCount1%, intIp1%)
                    gridParameter.Cell(flexcpText&, intCount%, enumTeachingGridCol.etg_strSetVal) = strValue$
                    gridParameter.Cell(flexcpText&, intCount%, enumTeachingGridCol.etg_FileNo) = intCount1%
                    gridParameter.Cell(flexcpText&, intCount%, enumTeachingGridCol.etg_Pos) = intIp1%
                    ' s‚Ì?‚³’²®
                    gridParameter.RowHeight&(intCount%) = gridParameter.RowHeight&(intCount%) * 2
                End With

            End If

        Next intIp1%
    Next intCount1%

    '
    ' æ“ªˆÊ’u‚Ì©“®‘I‘ğ
    gridParameter.Row& = 1
        
ExitSub:
    On Error GoTo 0
    Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitSub
End Sub
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FTimerDisp
' ‹@  ”\Fƒ^ƒCƒ}[•\¦
' ˆø  ”FVSFlexGrid : ‘ÎÛ¸ŞØ¯ÄŞ
' @  @FInteger    : Ì§²Ù”Ô†
' ---------------------------------------------------------------------------
Private Sub TimerDisp(ByRef gridParameter As VSFlexGrid, _
                      ByVal intFileNo As Integer)

    Dim intIp1      As Integer
    Dim intCount    As Integer
    Dim intMin      As Integer
    Dim intMax      As Integer
    Dim intCount1   As Integer
    Dim lngCount    As Long
    Dim lngParamNum As Long
    Dim strValue    As String
    Dim strLog      As String
    Dim strParamNo  As String
    Dim strDate     As String
    Dim strTime     As String
    Dim pLine       As New StringListClass
    
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "TimerDisp"

    intCount% = 0
    gridParameter.Rows = intCount% + 1
    '
    ' Å‘å,Å¬’l‚ğæ“¾
    Call pLine.Clear
    
    If intFileNo% = 0 Then
        intMin% = 1
        intMax% = g_typParamListIndex.typTimerIndex.intFileMaxCount%
    Else
        intMin% = intFileNo%
        intMax% = intFileNo%
    End If

    '
    strParamNo$ = Right$(String$(3, "0") & CStr(gridParamOffLine(0).Row&), 3)
    lngParamNum& = CLng(strParamNo$)

    '
    For intCount1% = intMin% To intMax%
        For intIp1% = 1 To FRM_TEXTLINEMAX%

            If g_typParamListText.typTimerText(intCount1%, intIp1%).strNo$ = "" Then
                Exit For
            End If

            If g_typParamListText.typTimerText(intCount1%, intIp1%).strAt$ <> "@" Then

                With g_typParamListText.typTimerText(intCount1%, intIp1%)
                    intCount% = intCount% + 1
                    ' ¸ŞØ¯ÄŞs‚Ì?”õ
                    gridParameter.Rows = intCount% + 1
                    ' s‚Ìİ’è
                    gridParameter.Cell(flexcpAlignment&, intCount%, enumTeachingGridCol.etg_intNum) = flexAlignRightCenter
                    gridParameter.Cell(flexcpAlignment&, intCount%, enumTeachingGridCol.etg_strName) = flexAlignLeftCenter
                    lngCount& = .intSetLAddr%
                    gridParameter.Cell(flexcpAlignment&, intCount%, enumTeachingGridCol.etg_strFunction) = flexAlignLeftCenter
                    gridParameter.Cell(flexcpAlignment&, intCount%, enumTeachingGridCol.etg_strOther) = flexAlignLeftCenter
                    ' ’l‚Ì¾¯?
                    gridParameter.TextMatrix(intCount%, enumTeachingGridCol.etg_intNum) = .strNo$
                    gridParameter.Cell(flexcpText&, intCount%, enumTeachingGridCol.etg_strOther) = .strOtherTextE$
                    gridParameter.Cell(flexcpText&, intCount%, enumTeachingGridCol.etg_strUnit) = .strRange$
    
                    ' ?–Ú’Ç‰Á(İ’è’l‚Ì“Ço‚µ)
                    strValue$ = m_typParamData.strTimerData(intCount1%, intIp1%)
                    gridParameter.Cell(flexcpText&, intCount%, enumTeachingGridCol.etg_strSetVal) = strValue$
                    gridParameter.Cell(flexcpText&, intCount%, enumTeachingGridCol.etg_FileNo) = intCount1%
                    gridParameter.Cell(flexcpText&, intCount%, enumTeachingGridCol.etg_Pos) = intIp1%
                    ' s‚Ì?‚³’²®
                    gridParameter.RowHeight&(intCount%) = gridParameter.RowHeight&(intCount%) * 2
                End With

            End If

        Next intIp1%
    Next intCount1%
    
    ' æ“ªˆÊ’u‚Ì©“®‘I‘ğ
    gridParameter.Row& = 1

ExitSub:
    On Error GoTo 0
    Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitSub
End Sub
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridParamOffLine_MouseMove
' ‹@  ”\F¸ŞØ¯ÄŞ Ï³½ˆÚ“®‚Ì²ÍŞİÄ
' ˆø  ”FInteger : ¸ŞØ¯ÄŞ²İÃŞ¯¸½
' @  @FInteger : ÎŞÀİ
' @  @FInteger : ¼ÌÄ
' @  @FSingle  : Ï³½X²ˆÊ’u
' @  @FSingle  : Ï³½Y²ˆÊ’u
' statusFV‹Kì¬
' ---------------------------------------------------------------------------
Private Sub gridParamOffLine_MouseMove(Index As Integer, Button As Integer, _
                                       Shift As Integer, X As Single, Y As Single)
    
    Dim lngRowPos       As Long
    Dim lngColPos       As Long
    Dim strCellText     As String
'
    Static lngOldRowPos As Long
    Static lngOldColPos As Long
    
    With gridParamOffLine(Index%)
        If Index% = 1 Then
            ' ƒ}ƒEƒX‚ÌˆÊ’u‚ğ•Û‘¶‚µ‚Ü‚·B
            lngRowPos& = .MouseRow&
            lngColPos& = .MouseCol&
            ' ƒc[ƒ‹ƒ`ƒbƒv‚ğ•\¦‚µ‚Ü‚·B
            If lngColPos& <> lngOldColPos& Or _
               lngRowPos& <> lngOldRowPos& Then
                lngOldRowPos& = lngRowPos&
                lngOldColPos& = lngColPos&
                If 0 < lngOldRowPos& And 0 < lngOldColPos& Then
                    strCellText$ = Trim$(.Cell(flexcpText, lngOldRowPos&, lngOldColPos&))
                    If .ColWidth(lngOldColPos&) < picSetvalue.TextWidth!(String$(Len(strCellText$), "#")) Then
                        ' —ñ‚Éû‚Ü‚Á‚Ä‚¢‚È‚¢‚¾‚¯Á¯Ìß•\¦
                        .ToolTipText$ = strCellText$
                    Else
                        .ToolTipText$ = ""
                    End If
                End If
            End If
        End If
    End With

End Sub

' ƒZƒbƒgƒoƒŠƒ…[ƒ^ƒCƒ}[
Private Sub timSetvalue_Timer()
    '
    '–¢g—pH
    '
End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FtlbMenu_ButtonClick
' ‹@  ”\FÂ°ÙÊŞ°¸Ø¯¸²ÍŞİÄ
' ˆø  ”FButton : ‘ÎÛÎŞÀİ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

    Dim intLevel    As Integer
    Dim pErr        As RecipeErrInfo

    Select Case Button.Index
        Case eEdit                                  ' Edit
            ' •ÒWˆ—
            Call subEditFunction
        Case eSave                                  ' Save
            ' ƒZ[ƒuˆ—
            Call zsubDispDialog(enumDlgFuncNum.edfn_Save)

        Case eCancel                                ' Cancel
            ' ƒLƒƒƒ“ƒZƒ‹ˆ—
            Call subCancelFunction

        Case eSend                                  ' Send
            ' ‘—Mˆ—
            Call subParamSendFunction(gridParamOffLine(0).Row&, pErr)
            If pErr.strErrMessage$ <> "" Then
                Call frmMsgBox.ShowMessageBox("Send Failure", pErr.strErrMessage$, 5000)
            End If

        Case eCopy                                  ' Copy
            ' ƒpƒ‰ƒ[ƒ^ƒRƒs[
            Call subParameterTableCopy

        Case ePaste                                 ' Paste
            ' ƒpƒ‰ƒ[ƒ^ƒy[ƒXƒg
            Call subParameterTablePaste

        Case eDel                                   ' Delete
            ' •Ï”“àƒNƒŠƒA
            Call zsubDispDialog(enumDlgFuncNum.edfn_Delete)

        Case eCSV                                   ' CSV
            ' ƒpƒ‰ƒ[ƒ^o—Í
            Call subParamTableCSV

        Case eLoad                                  ' Load
            ' ƒpƒ‰ƒ[ƒ^“Ç‚İ
            Call subParamTableLoad

        Case eRemove
            ' ƒn[ƒhƒEƒFƒAæ‚èŠO‚µ
            Call subParameterTableRemove

        Case eExit                                  ' Exit
            ' I—¹
            
            g_typWriteReq.intSetParameterReq% = 0           ''' for test
            Unload Me
    End Select

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubParameterTableRemove
' ‹@  ”\Fƒn[ƒhƒEƒFƒAæŠO‚µ‚Ìƒ_ƒCƒAƒƒO•\¦
' ˆø  ”F‚È‚µ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub subParameterTableRemove()
    '
    Call Shell("Rundll32.exe shell32.dll,Control_RunDLL hotplug.dll")
    '
    Call TopSetWindow(Me, HWND_BOTTOM&)
    blnFormActivateFlag = False
    '
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubSetPassword
' ‹@  ”\FƒpƒXƒ[ƒh“ü—Í
' ˆø  ”F–³‚µ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub subSetPassword()
    Dim intResult       As Integer
    Dim intLevel        As Integer

    If m_intAuthState = AUTH_NONE Then
        Me.Enabled = False

        ' PassIn‚ÌV‚µ‚¢ƒnƒ“ƒhƒ‹‚ğæ“¾‚·‚éB
        m_hPassIn = GetNewPassInHandle()
        ' PassInƒtƒH[ƒ€‚Ö‚ÌQÆ‚ğæ“¾‚·‚éB
        Set m_frmPassIn = GetPassInFormInstance(m_hPassIn)
        ' ”FØƒŒƒxƒ‹‚Ìæ“¾
        intLevel% = GetFunctionPasswordLevel(DEFP_MY_PWFUNCNO%)
        ' ƒpƒXƒ[ƒh“ü—Íƒ`ƒFƒbƒN‚ğs‚¤
        intResult% = password.PasswordCheck(m_hPassIn%, intLevel%)
        If intResult% = 0 Then
            m_intAuthState = AUTH_NOW    ' ”FØ’†‚É
        Else
            Me.Enabled = True
            Call password.ReleasePassInHandle(m_hPassIn%)
            Set m_frmPassIn = Nothing
            m_intAuthState = AUTH_FINISHED    '”FØÏ‚İ‚É
        End If
    End If

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubEditFunction
' ‹@  ”\F•ÒWˆ—
' ˆø  ”F–³‚µ
' statusF—vC³
' ---------------------------------------------------------------------------
Private Sub subEditFunction()
    Dim strMessage      As String
    Dim intLp           As Integer
    Dim intMax          As Integer
    
    '©“®’†‚Í•ÒW‚Å‚«‚È‚¢
    'ƒGƒ“ƒWƒjƒAˆÈ‰º‚Íƒƒ“ƒeƒiƒ“ƒXƒL[‚ªOFF‚Å‚µ‚©•ÒW‚Å‚«‚È‚¢
    'ƒ[ƒJAƒGƒ“ƒWƒjƒA‚Íƒƒ“ƒeƒiƒ“ƒXON‚Å‚à•ÒW‰Â”\
    If GetCurrentLoginUserNo() < 3 And fncGetEqMode = 2 Or fncGetEqMode% = 1 Then
            strMessage$ = "Under execution, it isn't possible to change."
        Call frmMsgBox.ShowMessageBox("Edit Failure", strMessage$, 5000)
        '
        Exit Sub
    End If

    With gridParamOffLine(0)
        txtParamID.Text = .TextMatrix(.Row&, 1)    ' RecipeID
    End With
    
    With gridParamOffLine(1)
        .Col = GRID_SETVALCOL
    End With
    
    m_blnEditMode = True
    Call m_clsEditItem.Clear
    Call subChangeEditMode(m_blnEditMode)
    Call subEnableChange(1)
    
End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubSaveFunction
' ‹@  ”\FƒZ[ƒuˆ—
' ˆø  ”F–³‚µ
' ---------------------------------------------------------------------------
Private Sub subSaveFunction()
    
    Dim intRet          As Integer
    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim lngParamNum     As Long
    Dim lngAns          As Long
    Dim strLog          As String
    Dim strMessage      As String
    Dim strParamNo      As String
    Dim pList           As New StringListClass
    Dim pLine           As New StringListClass
    Dim pErr            As RecipeErrInfo
    '
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "subSaveFunction"
    
    ' ƒZ[ƒuƒ`ƒFƒbƒNˆ—
    If fncSaveCheck() = False Then
        Exit Sub
    End If
    ' ƒpƒ‰ƒ[ƒ^ƒf[ƒ^ƒ`ƒFƒbƒN
'rep. 2014/07/14 K.Kimura C³ --->
'    If Not fncParameterDataCheck(CmbParamType.ListIndex%, m_typParamData, gridParamOffLine(0).Row&, CmbParamTop.ListCount%, pErr, GRID_VALINPUTLEN%) Then
'        gridParamOffLine(1).TopRow& = pErr.lngErrRowPos&
'        gridParamOffLine(1).Row& = pErr.lngErrRowPos&
        ' ƒGƒ‰[ƒƒbƒZ[ƒW•\¦
'        Call frmMsgBox.ShowMessageBox("Save Failure", pErr.strErrMessage$, 5000)
'        Exit Sub
'    End If
    For Lp1 = 0 To CmbParamType.ListCount - 1
        If Not fncParameterDataCheck(Lp1, m_typParamData, gridParamOffLine(0).Row&, CmbParamTop.ListCount%, pErr, GRID_VALINPUTLEN%) Then
            ' •s“KêŠ‚ÖˆÚ“®
            m_blnCopy = True
            CmbParamType.ListIndex = Lp1
            CmbParamTop.ListIndex = 0   ' ALL
            gridParamOffLine(1).TopRow& = pErr.lngErrRowPos&
            gridParamOffLine(1).Row& = pErr.lngErrRowPos&
            ' ƒGƒ‰[ƒƒbƒZ[ƒW•\¦
            Call frmMsgBox.ShowMessageBox("Save Failure", pErr.strErrMessage$, 5000)
            Exit Sub
        End If
    Next Lp1
'<--- rep. 2014/07/14 K.Kimura C³
    
    strParamNo$ = Right$(String$(3, "0") & CStr(gridParamOffLine(0).Row&), 3)
    lngParamNum& = CLng(strParamNo$)
    
        strMessage$ = "For input value abnormality, I cannot save it."
    Select Case CmbParamType.ListIndex%
        Case 0  ' ƒeƒB[ƒ`ƒ“ƒO
            For Lp2% = 1 To gridParamOffLine(1).Rows - 1
                If gridParamOffLine(1).TextMatrix$(Lp2%, etg_strSetVal) = String$(GRID_VALINPUTLEN%, "-") Then
                    Call frmMsgBox.ShowMessageBox("Save Failure", strMessage$, 0, Me)
                    Exit Sub
                End If
            Next Lp2%
        
        Case 1  ' ƒpƒ‰ƒ[ƒ^
            For Lp2% = 1 To gridParamOffLine(1).Rows - 1
                If gridParamOffLine(1).TextMatrix$(Lp2%, etg_strSetVal) = String$(GRID_VALINPUTLEN%, "-") Then
                    Call frmMsgBox.ShowMessageBox("Save Failure", strMessage$, 0, Me)
                    Exit Sub
                End If
            Next Lp2%
            
        Case 2  ' ƒ^ƒCƒ}[
            For Lp2% = 1 To gridParamOffLine(1).Rows - 1
                If gridParamOffLine(1).TextMatrix$(Lp2%, etg_strSetVal) = String$(GRID_VALINPUTLEN%, "-") Then
                    Call frmMsgBox.ShowMessageBox("Save Failure", strMessage$, 0, Me)
                    Exit Sub
                End If
            Next Lp2%
    End Select

    With gridParamOffLine(0)
        .TextMatrix(.Row&, 1) = txtParamID.Text    ' ParameterID
    End With
    m_typParamData.strParamID$ = txtParamID.Text
    
    If IsHostSupport() Then
    
        ' •ÏX‚³‚ê‚½±²ÃÑ‚ÌECIDûW‚ğs‚¤
        lngAns& = Get_ChangedEcidList(m_clsEditItem, pList, m_blnCopy)
        If lngAns& <> 0 Then
            Call zsubLog(strLog$, ".Get_ChangedEcidList: Ans:[" & lngAns& & "], Flag:[ & m_blnCopy & ]", True)
        
        Else
            ' ƒIƒyƒŒ[ƒ^‘€ìƒCƒxƒ“ƒg•ñ
            Call SetHostEvent_OperatorCmd(E_OperatorCmd.ParameterEdit)
        
            ' ‘•’u’è”•ÏX•ñ(•ÏX‚µ‚½ƒpƒ‰ƒ[ƒ^‚Ì”‚¾‚¯•ñ‚·‚é)
            Call g_clsEventCtrl.HostEvent_EqConstChange(pList)
        End If
    
    End If
    
    g_typParamData(lngParamNum&) = m_typParamData
    '
    Call ParameterIDDisp(gridParamOffLine(0))
    
    Call subChangeScrollbar(0)
    Call subChangeScrollbar(1)
    
    ' ƒpƒ‰ƒ[ƒ^ƒf[ƒ^‘
    ' Rep. 2015/10/08 by Y.Tanabe ***>
    'Call ParameterDataFileWrite(lngParamNum&, m_lngCurParType)
    Call ParameterDataFileWrite(lngParamNum&)
    ' <***
    strParamNo$ = Right$(String$(3, "0") & CStr(lngParamNum&), 3)
    
    If g_intParamNo% = strParamNo$ Then
        Call subParamSendFunction(gridParamOffLine(0).Row&, pErr)
        If pErr.strErrMessage$ <> "" Then
            Call frmMsgBox.ShowMessageBox("Send Failure", pErr.strErrMessage$, 5000)
        End If
    End If
    intRet% = fncWriteOpLog("Parameter Save", _
                          "Parameter Save", _
                          "Edit parameter No/parameter ID: " & strParamNo$ & "/" & txtParamID.Text$, _
                          "Edit parameter No/parameter ID: " & strParamNo$ & "/" & txtParamID.Text$, _
                          "0", GetCurrentLoginUserName$, intNowBilingalFlag%)


    Me.Enabled = True
    m_blnEditMode = False
    m_blnCopy = False
    ' Ins. 2015/10/08 by Y.Tanabe ***>
    m_blnInput = False
    m_lngCurParType = -1
    ' <***
    
    Call subChangeEditMode(m_blnEditMode)
    Call subEnableChange(0)
    Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubCancelFunction
' ‹@  ”\FƒLƒƒƒ“ƒZƒ‹ˆ—
' ˆø  ”F–³‚µ
' ---------------------------------------------------------------------------
Private Sub subCancelFunction()
    
    Dim intParTop       As Integer
    Dim lngRowPos       As Long
    Dim strLog          As String
    '
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "subCancelFunction"
    lngRowPos& = gridParamOffLine(0).Row&
    '
    intParTop% = Me.CmbParamType.ListIndex%
    m_typParamData = g_typParamData(lngRowPos&)
    If intParTop% = 0 Then
        Call TeachingDisp(gridParamOffLine(1), 0)
        Call frmParamEdit.ParameterDataRefresh
        Me.CmbParamTop.ListIndex% = 0
    
    ElseIf intParTop% = 1 Then
        Call ParameterDisp(gridParamOffLine(1), 0)
        Call frmParamEdit.ParameterDataRefresh
        Me.CmbParamTop.ListIndex% = 0
    
    Else
        Call TimerDisp(gridParamOffLine(1), 0)
        Call frmParamEdit.ParameterDataRefresh
    
    End If
    '
    Me.Enabled = True
    m_blnCopy = False
    m_blnEditMode = False
    ' Ins. 2015/10/08 by Y.Tanabe ***>
    m_blnInput = False
    m_lngCurParType = -1
    ' <***
    Call subChangeEditMode(m_blnEditMode)
    Call subEnableChange(0)
    Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    
End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubParameterTableCopy
' ‹@  ”\FParameter‚ÌCopy
' ˆø  ”F–³‚µ
' ---------------------------------------------------------------------------
Private Sub subParameterTableCopy()
    
    Dim lngParNum       As Long
    Dim strLog          As String
    Dim strParamNo      As String
    Dim strMessage      As String
    Dim intLp           As Integer
    Dim intMax          As Integer
    '
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "subParameterTableCopy"

    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    For intLp% = 1 To intMax%
        ' ’…H’†æ“¾
        If fncGetProStart(intLp%) = True Then
                strMessage$ = "Under processing, it isn't possible to copy."
            Call frmMsgBox.ShowMessageBox("Copy Failure", strMessage$, 5000)
            Exit Sub
        End If
    Next intLp%
    '
    strParamNo$ = Right$(String$(3, "0") & CStr(gridParamOffLine(0).Row&), 3)
    lngParNum& = CLng(strParamNo$)
    If Trim$(g_typParamData(lngParNum&).strParamID$) = "" Then
            strMessage$ = "A ParameterID isn't set."
        Call frmMsgBox.ShowMessageBox("Copy Failure", strMessage$, 5000)
        Exit Sub
    End If
    
    m_lngCopyParam& = lngParNum&
    m_blnCopy = True
    With gridParamOffLine(0)
        txtParamID.Text = .TextMatrix(.Row&, 1)    ' RecipeID
    End With
    Call subEnableChange(2)
    
    Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    
End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubParameterTablePaste
' ‹@  ”\FParameter‚ÌPaste
' ˆø  ”F–³‚µ
' ---------------------------------------------------------------------------
Private Sub subParameterTablePaste()
    
    Dim strMessage      As String
    Dim strLog          As String
    Dim intLp           As Integer
    Dim intMax          As Integer
    '
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "subParameterTablePaste"
    '
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    For intLp% = 1 To intMax%
        ' ’…H’†æ“¾
        If fncGetProStart(intLp%) = True Then
                strMessage$ = "Under processing, it isn't possible to paste."
            Call frmMsgBox.ShowMessageBox("Paste Failure", strMessage$, 5000)
            Exit Sub
        End If
    Next intLp%
    '
    m_typParamData = g_typParamData(m_lngCopyParam&)
    ' ƒpƒ‰ƒ[ƒ^•\¦
    Call TeachingDisp(gridParamOffLine(1), 0)
    ' •ÒWˆ—(Copy‚ğs‚¤‚ÆRecipeID/•i–¼‚ªd•¡‚·‚é‚Ì‚Å•ÒWˆ—‚ÉˆÚs‚·‚é)
    txtParamID.Text = m_typParamData.strParamID$ ' RecipeID
    m_blnEditMode = True
    Call subChangeEditMode(m_blnEditMode)
    Call subEnableChange(1)
    ' Ins. 2015/10/09 by Y.Tanabe ***>
    Call ParameterIDDisp(gridParamOffLine(0))
    CmbParamType.ListIndex = 0
    CmbParamTop.ListIndex = 0
    ' <***
    Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    
End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubParameterTableDelete
' ‹@  ”\FParameter‚Ìíœ
' ˆø  ”F–³‚µ
' ---------------------------------------------------------------------------
Private Sub subParameterTableDelete()

    Dim intLp           As Integer
    Dim lngRowPos       As Long     ' Ú¼Ëßs”Ô†(Œ^•ÏX)
    Dim lngParamNum     As Long
    Dim lngAns          As Long
    Dim strLog          As String
    Dim strParamNo      As String
    Dim strMessage      As String
    Dim pLine           As New StringListClass
    Dim pList           As New StringListClass
    '
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "subParameterTableDelete"
    lngRowPos& = Me.gridParamOffLine(0).Row&
    '
    strParamNo$ = Right$(String$(3, "0") & CStr(gridParamOffLine(0).Row&), 3)
    lngParamNum& = CLng(strParamNo$)
    '
    ' ƒŒƒVƒsƒf[ƒ^íœ
    Call ParameterDataFileDelete(lngParamNum&)
    m_typParamData = g_typParamData(lngParamNum&)
    gridParamOffLine(0).TextMatrix(lngRowPos&, 1) = ""
        
    Call ParameterIDDisp(gridParamOffLine(0))
    
    ' ƒŒƒVƒs•\¦
    Call TeachingDisp(gridParamOffLine(1), 0)
    CmbParamType.ListIndex = 0
    CmbParamTop.ListIndex = 0
    
    Exit Sub
    '
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    
End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubRecipeTableCSV
' ‹@  ”\FRecipe‚ÌCSVo—Í
' ˆø  ”F–³‚µ
' ---------------------------------------------------------------------------
Private Sub subParamTableCSV()
    Dim strMessage      As String

    ' RecipeID—LŒø
    If gridParamOffLine(0).TextMatrix(gridParamOffLine(0).Row&, 1) = "" Then
            strMessage$ = "There is not data."
        Call frmMsgBox.ShowMessageBox("CSV Output Failure", strMessage$, 5000)
        Exit Sub
    End If

        m_frmCSVSelect.Title$ = "CSV Output"
    
    m_intCSV_Flag% = 1
    Load m_frmCSVSelect
    Call TopSetWindow(m_frmCSVSelect)
    '
    Me.Enabled = False
    m_frmCSVSelect.Show , Me

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubRecipeTableLoad
' ‹@  ”\FRecipe‚ÌLoad
' ˆø  ”F–³‚µ
' ---------------------------------------------------------------------------
Private Sub subParamTableLoad()
    Dim strMessage      As String
    Dim intLp           As Integer
    Dim intMax          As Integer
    
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    For intLp% = 1 To intMax%
        ' ’…H’†æ“¾
        If fncGetProStart(intLp%) = True Then
                strMessage$ = "During beginning, it isn't possible to load."
            Call frmMsgBox.ShowMessageBox("CSV Input Failure", strMessage$, 5000)
            Exit Sub
        End If
    Next intLp%

        m_frmCSVSelect.Title$ = "CSV Input"
    
    m_intCSV_Flag% = 2
    Load m_frmCSVSelect
    Call TopSetWindow(m_frmCSVSelect)
    '
    Me.Enabled = False
    m_frmCSVSelect.Show , Me

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FfncSaveCheck
' ‹@  ”\FƒZ[ƒuƒ`ƒFƒbƒNˆ—
' ˆø  ”F–³‚µ
' –ß‚è’lFBoolean : ¬Œ÷:True, ¸”s:False
' ---------------------------------------------------------------------------
Private Function fncSaveCheck() As Boolean
    Dim intIp1          As Integer
    Dim intIp2          As Integer
    Dim intIp3          As Integer
    Dim intCnt          As Integer
    Dim intParaMax      As Integer
    Dim intParaLp       As Integer
    Dim strMessage      As String
    Dim blnRet          As Boolean
    Dim lngRcpLp        As Long     ' Ú¼Ëß”Ô†—pÙ°Ìß¶³İÀ
    Dim lngRcpMax       As Long     ' Ú¼Ëß”Ô†Å‘å’l
    Dim lngAns          As Long
    Dim lngRowPos       As Long     ' s”Ô†
    Dim lngRcpNum       As Long     ' Ú¼Ëß”Ô†
    Dim strLog          As String
    Dim strLogDesc      As String
    Dim strRecipeNo     As String
    '
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "fncSaveCheck"
    intParaMax% = DEFP_PARAM_MAX%
    blnRet = False
    '
    If Trim$(txtParamID.Text) = "" Then
        ' RecipeID–³‚µ
            strMessage$ = "Parameter ID isn't typed."
        
        Me.Enabled = True
        txtParamID.SetFocus
        ' ƒGƒ‰[ƒƒbƒZ[ƒW•\¦
        Call frmMsgBox.ShowMessageBox("Save Failure", strMessage$, 5000)
        strLogDesc$ = strMessage$
        GoTo ExitFunc
    End If
    '
    strRecipeNo$ = Right$(String$(3, "0") & CStr(gridParamOffLine(0).Row&), 3)
    lngRcpNum& = CLng(strRecipeNo$)
    For intParaLp% = 1 To intParaMax%
        If CInt(lngRcpNum&) <> intParaLp% Then ' ©g‚Ì”Ô†ˆÈŠO‚Æ”äŠr‚·‚é
            If UCase(Trim$(g_typParamData(intParaLp%).strParamID$)) = UCase(Trim$(txtParamID.Text)) Then
                ' ParameterIDd•¡
                    strMessage$ = "The ParameterID overlaps."
                Me.Enabled = True
                txtParamID.SetFocus
                ' ƒGƒ‰[ƒƒbƒZ[ƒW•\¦
                Call frmMsgBox.ShowMessageBox("Save Failure", strMessage$, 5000)
                strLogDesc$ = strMessage$
                GoTo ExitFunc
            End If
        End If
    Next intParaLp%
    blnRet = True
ExitFunc:
    If Not blnRet Then
        Call zsubLog(strLog$, strLogDesc$, True)
    End If
    On Error GoTo 0
    fncSaveCheck = blnRet
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    
End Function
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼Fm_frmCSVSelect_cmdExec
' ‹@  ”\FCSV“ü—Í/o—Í
' ˆø  ”F–³‚µ
' –ß‚è’lFBoolean : ¬Œ÷:True, ¸”s:False
' ---------------------------------------------------------------------------
Private Sub m_frmCSVSelect_cmdExec(ByVal intExec As Integer, ByVal strFile As String)
    
    Dim strParamNo      As String
    Dim intRet          As Integer
    Dim intLp           As Integer
    Dim strMessage      As String
    Dim lngParamNum     As Long
    Dim lngRowPos       As Long
    Dim strLog          As String
    Dim pErr            As RecipeErrInfo
    '
    strLog$ = "m_frmCSVSelect_cmdExec"
    Call Err.Clear
    '
    On Error GoTo m_frmCSVSelect_cmdExec_Err
    '
    If intExec% = 1 Then
    ' CSV“ü—Í/o—Í Às
        '
        lngRowPos& = gridParamOffLine(0).Row&
        If m_intCSV_Flag% = 1 Then
            ' CSVo—Í
            If Len(Trim$(Dir$(strFile$))) > 0 Then
                Kill strFile$
            End If
            ' ƒpƒ‰ƒ[ƒ^ƒf[ƒ^‘
            If ParameterDataCSVWrite(gridParamOffLine(0).Row&, strFile$) = False Then
                    strMessage$ = "The file writing malfunction"
                Call frmMsgBox.ShowMessageBox("File Failure", strMessage$, 5000)
                Me.Enabled = True
                Exit Sub
            End If
            strParamNo$ = Right$(String$(3, "0") & CStr(lngParamNum&), 3)
            intRet% = fncWriteOpLog("Parameter Output", _
                                  "ƒpƒ‰ƒ[ƒ^o—Í", _
                                  "A parameter was Output.(" & strFile$ & "/" & strParamNo$ & "/" & m_typParamData.strParamID$ & ")", _
                                  "A parameter was Output.(" & strFile$ & "/" & strParamNo$ & "/" & m_typParamData.strParamID$ & ")", _
                                  "0", GetCurrentLoginUserName$, intNowBilingalFlag%)




        Else
        
        
            ' CSV“ü—Í
            ' ƒpƒ‰ƒ[ƒ^ƒf[ƒ^“Ç
            If ParameterDataCSVRead(strFile$) = False Then
                    strMessage$ = "The file reading malfunction"
                Call frmMsgBox.ShowMessageBox("File Failure", strMessage$, 5000)
                Me.Enabled = True
                Exit Sub
            End If
            
            Call TeachingDisp(gridParamOffLine(1), CmbParamTop.ListIndex)
            Me.Enabled = True
            ' •ÒWˆ—(RecipeID/•i–¼‚ªd•¡‚·‚é‰Â”\«‚ª‚ ‚éˆ×A•ÒWˆ—‚ÉˆÚs‚·‚é)
            txtParamID.Text = m_typParamData.strParamID$ ' RecipeID
            m_blnEditMode = True
            Call subChangeEditMode(m_blnEditMode)
            Call subEnableChange(1)

            ' ƒZ[ƒuƒ`ƒFƒbƒNˆ—
            If fncSaveCheck() = False Then
                Exit Sub
            End If
            ' ƒpƒ‰ƒ[ƒ^ƒf[ƒ^ƒ`ƒFƒbƒN
'rep. 2014/07/14 K.Kimura C³ --->
'            If Not fncParameterDataCheck(CmbParamType.ListIndex%, m_typParamData, gridParamOffLine(0).Row&, CmbParamTop.ListCount%, pErr, GRID_VALINPUTLEN%) Then
'                CmbParamTop.ListIndex% = pErr.intTopIndex%
'                gridParamOffLine(1).Row& = pErr.lngErrRowPos&
'                gridParamOffLine(1).TopRow& = pErr.lngErrRowPos&
                ' ƒGƒ‰[ƒƒbƒZ[ƒW•\¦
'                Call frmMsgBox.ShowMessageBox("Save Failure", pErr.strErrMessage$, 5000)
'                Exit Sub
'            End If
            For intLp = 0 To CmbParamType.ListCount - 1
                If Not fncParameterDataCheck(intLp, m_typParamData, gridParamOffLine(0).Row&, CmbParamTop.ListCount%, pErr, GRID_VALINPUTLEN%) Then
                    ' •s“KêŠ‚ÖˆÚ“®
                    CmbParamType.ListIndex = intLp
                    CmbParamTop.ListIndex = 0       ' ALL
                    gridParamOffLine(1).Row& = pErr.lngErrRowPos&
                    gridParamOffLine(1).TopRow& = pErr.lngErrRowPos&
                    ' ƒGƒ‰[ƒƒbƒZ[ƒW•\¦
                    Call frmMsgBox.ShowMessageBox("Save Failure", pErr.strErrMessage$, 5000)
                    Exit Sub
                End If
            Next intLp
'<--- rep. 2014/07/14 K.Kimura C

            ' OK‚Å‚ ‚ê‚ÎAƒZ[ƒuˆ—
            With gridParamOffLine(0)
                .TextMatrix(lngRowPos&, 1) = m_typParamData.strParamID$
            End With
            g_typParamData(lngRowPos&) = m_typParamData
            strParamNo$ = Right$(String$(3, "0") & CStr(lngRowPos&), 3)
            intRet% = fncWriteOpLog("Parameter Input", _
                                  "ƒpƒ‰ƒ[ƒ^“ü—Í", _
                                  "A parameter was Input.(" & strFile$ & "/" & strParamNo$ & "/" & m_typParamData.strParamID$ & ")", _
                                  "A parameter was Input.(" & strFile$ & "/" & strParamNo$ & "/" & m_typParamData.strParamID$ & ")", _
                                  "0", GetCurrentLoginUserName$, intNowBilingalFlag%)
                                  
                                  
            ' ƒpƒ‰ƒ[ƒ^ƒf[ƒ^‘
            ' Rep. 2015/10/08 by Y.Tanabe ***>
            'Call ParameterDataFileWrite(lngParamNum&, 0)
            Call ParameterDataFileWrite(lngParamNum&)
            ' <***
            
            m_blnEditMode = False
            ' Ins. 2015/10/09 by Y.Tanabe **>
            m_blnInput = False
            m_lngCurParType = -1
            ' <***
            Call subChangeEditMode(m_blnEditMode)
            Call subEnableChange(0)
            ' Ins. 2015/10/09 by Y.Tanabe ***>
            Call ParameterIDDisp(gridParamOffLine(0))
            CmbParamType.ListIndex = 0
            CmbParamTop.ListIndex = 0
            ' <***
        End If
    End If
    '
m_frmCSVSelect_cmdExec_Exit:
    '
    Me.Enabled = True
    '
Exit Sub
'
m_frmCSVSelect_cmdExec_Err:
    '
    On Error Resume Next
    '
    Resume m_frmCSVSelect_cmdExec_Exit
    '
End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FParameterDataCSVRead
' ‹@  ”\Fƒpƒ‰ƒ[ƒ^ƒf[ƒ^“Ç
' ˆø  ”FString  : Ì§²Ù–¼
' –ß‚è’lFBoolean : Œ‹‰Ê : ¬Œ÷:True, ¸”s:False
' ---------------------------------------------------------------------------
Private Function ParameterDataCSVRead(ByVal strFileName As String) As Boolean

    Dim blnFileOpen         As Boolean
    Dim blnAns              As Boolean
    Dim blnRet              As Boolean
    Dim intIp2              As Integer
    Dim intIp3              As Integer
    Dim intFreeFile         As Integer              ' ƒtƒ@ƒCƒ‹”Ô†Ši”[—p
    Dim intPeriodLoc        As Integer              ' ¬”“_İ’èêŠ‹L‰¯—p
    Dim strTemp             As String
    Dim lngValue            As Long
    Dim lngBoundNum         As Long
    Dim strValue            As String               ' •\¦’lƒ[ƒN
    Dim strWriteData()      As String               ' ‘Data‹L‰¯—p
    Dim strLog              As String
    Dim strLogDesc          As String
    Dim typParamData        As ParamDataType
    Dim pOpal               As New OpalClass
    '
    Call Err.Clear
    '
    strLog$ = "ParameterDataCSVRead"
    blnRet = False

    blnFileOpen = False
    On Error GoTo ParameterDataCSVRead_Err

    ParameterDataCSVRead = True
    Call ParamDataInit(typParamData)
    ' ƒeƒLƒXƒgƒtƒ@ƒCƒ‹ƒI[ƒvƒ“
    If Len(Trim$(Dir$(strFileName$, 0))) > 0 Then
        intFreeFile% = FreeFile()
        Open strFileName$ For Input As #intFreeFile

        ' ƒ^ƒCƒgƒ‹“ü—Í
        If EOF(intFreeFile%) <> True Then
            Line Input #intFreeFile, strTemp$
            If strTemp$ = "ParameterData" Then
                ' ParameterID“Ç
                Line Input #intFreeFile, strTemp$
                strWriteData$ = Split(strTemp$, ",")
                typParamData.strParamID$ = strWriteData$(1)

                ' RecipeData“Ç
                Do While (EOF(intFreeFile%) <> True)
                    Line Input #intFreeFile, strTemp$
                    strWriteData$ = Split(strTemp$, ",")

                    If pOpal.CheckArray(strWriteData$) Then
                        lngBoundNum& = UBound(strWriteData$)
                    Else
                        ' ±Ú²NG
                        strLogDesc$ = "pOpal.CheckArray: LineData:[" & strTemp$ & "]"
                    End If
                    If DegitCheck(strWriteData$(0)) = 1 Then
                        intIp2% = pOpal.CIntDef(strWriteData$(0))
                        If intIp2% < 1 Or g_typParamListIndex.typTeachingIndex.intFileMaxCount% < intIp2% Then
                            ' intIp2:”ÍˆÍ´×°
                            strLogDesc$ = "pOpal.CIntDef Ip2:[" & intIp2% & "]"
                            GoTo ExitFunc
                        End If
                        blnAns = False
                        For intIp3% = 1 To FRM_TEXTLINEMAX%
                            With g_typParamListText.typTeachingText(intIp2%, intIp3%)
                                ' –¢g—pƒ‰ƒCƒ“/'@'”»’è
                                If Len(Trim$(.strNo$)) > 0 And .strAt$ <> "@" Then
                                    If strWriteData$(1) = .strNo$ Then
                                        If strWriteData$(2) = .strNameTextE Or strWriteData$(2) = .strNameTextJ Then
                                            If strWriteData$(3) = .strOtherTextE Or strWriteData$(3) = .strOtherTextE Then
                                                ' ‘ƒf[ƒ^ƒZƒbƒg
                                                strValue$ = Trim$(strWriteData$(5))
                                                If (.intSetUAddr% = 1) Or (.intSetUAddr% = 2) Then
                                                    intPeriodLoc% = InStr(strValue$, ".")                               ' ¬”“_ˆÊ’uæ“¾
                                                    If intPeriodLoc% <> 0 Then
                                                        strValue$ = Left$(strValue$, intPeriodLoc% - 1) & Mid$(strValue$, intPeriodLoc% + 1)
                                                    End If
                                                    If strValue$ = "" Then
                                                        strValue$ = "0"
                                                    End If
                                                    If DegitCheck(strValue$) = 1 Then
                                                        lngValue& = CLng(strValue$)
                                                    Else
                                                        lngValue& = 0
                                                    End If
                                                    If .intDigit% = 0 Then
                                                        strValue$ = CStr(lngValue&)
                                                    Else
                                                        strValue$ = Trim$(CStr(lngValue& \ (10 ^ .intDigit%))) & "." _
                                                            & Right$(String$(.intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ .intDigit%))), .intDigit%)
                                                    End If
                                                Else
                                                    strValue$ = Trim$(strValue$)
                                                    If Len(strValue$) > (.intSetUAddr% * 4) Then
                                                        strValue$ = Left$(strValue$, .intSetUAddr% * 4)
                                                    End If
                                                End If
                                                typParamData.strTeachingData(intIp2%, intIp3%) = strValue$
                                                blnAns = True
                                            End If
                                        End If
                                    End If
                                End If
                            End With
                            If blnAns = True Then Exit For
                        Next intIp3%

                        If Not blnAns Then      ' ƒf[ƒ^‚ª‚Ü‚¾Œ©‚Â‚©‚Á‚Ä‚È‚¢‚Ì‚İŒŸõ‚·‚é
                            If intIp2% < 1 Or g_typParamListIndex.typParameterIndex.intFileMaxCount% < intIp2% Then
                                ' intIp2:”ÍˆÍ´×°
                                strLogDesc$ = "pOpal.CIntDef Ip2:[" & intIp2% & "]"
                                GoTo ExitFunc
                            End If
                            
                            For intIp3% = 1 To FRM_TEXTLINEMAX%
                                With g_typParamListText.typParameterText(intIp2%, intIp3%)
                                    ' –¢g—pƒ‰ƒCƒ“/'@'”»’è
                                    If Len(Trim$(.strNo$)) > 0 And .strAt$ <> "@" Then
                                        If strWriteData$(1) = .strNo$ Then
                                            If strWriteData$(2) = .strNameTextE Or strWriteData$(2) = .strNameTextJ Then
                                                If strWriteData$(3) = .strOtherTextE Or strWriteData$(3) = .strOtherTextE Then
                                                    ' ‘ƒf[ƒ^ƒZƒbƒg
                                                    strValue$ = Trim$(strWriteData$(5))
                                                    If (.intSetUAddr% = 1) Or (.intSetUAddr% = 2) Then
                                                        intPeriodLoc% = InStr(strValue$, ".")                               ' ¬”“_ˆÊ’uæ“¾
                                                        If intPeriodLoc% <> 0 Then
                                                            strValue$ = Left$(strValue$, intPeriodLoc% - 1) & Mid$(strValue$, intPeriodLoc% + 1)
                                                        End If
                                                        If strValue$ = "" Then
                                                            strValue$ = "0"
                                                        End If
                                                        If DegitCheck(strValue$) = 1 Then
                                                            lngValue& = CLng(strValue$)
                                                        Else
                                                            lngValue& = 0
                                                        End If
                                                        If .intDigit% = 0 Then
                                                            strValue$ = CStr(lngValue&)
                                                        Else
                                                            strValue$ = Trim$(CStr(lngValue& \ (10 ^ .intDigit%))) & "." _
                                                                & Right$(String$(.intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ .intDigit%))), .intDigit%)
                                                        End If
                                                    Else
                                                        strValue$ = Trim$(strValue$)
                                                        If Len(strValue$) > (.intSetUAddr% * 4) Then
                                                            strValue$ = Left$(strValue$, .intSetUAddr% * 4)
                                                        End If
                                                    End If
                                                    typParamData.strModeData(intIp2%, intIp3%) = strValue$
                                                    blnAns = True
                                                    

                                                    If intIp2% = 1 And intIp3% = 8 Then
                                                        ' Ins. 2015/10/09 by Y.Tanabe ***>
                                                        If g_typSystemParam.typRecipe.intRecipeTypeCount > 1 Then
                                                        ' <***
                                                            If CInt(strValue$) = 0 Then
                                                                typParamData.intModeFrag% = 1
                                                            ElseIf CInt(strValue$) = 1 Then
                                                                typParamData.intModeFrag% = 2
                                                            Else
                                                                typParamData.intModeFrag% = 0
                                                            End If
                                                        ' Ins. 2015/10/09 by Y.Tanabe ***>
                                                        Else
                                                            typParamData.intModeFrag% = 1
                                                        End If
                                                        ' <***
                                                    End If

                                                End If
                                            End If
                                        End If
                                    End If
                                End With
                                If blnAns = True Then Exit For
                            Next intIp3%
                        End If

                        If Not blnAns Then      ' ƒf[ƒ^‚ª‚Ü‚¾Œ©‚Â‚©‚Á‚Ä‚È‚¢‚Ì‚İŒŸõ‚·‚é
                            If intIp2% < 1 Or g_typParamListIndex.typTimerIndex.intFileMaxCount% < intIp2% Then
                                ' intIp2:”ÍˆÍ´×°
                                strLogDesc$ = "pOpal.CIntDef Ip2:[" & intIp2% & "]"
                                GoTo ExitFunc
                            End If
                            
                            For intIp3% = 1 To FRM_TEXTLINEMAX%
                                With g_typParamListText.typTimerText(intIp2%, intIp3%)
                                    ' –¢g—pƒ‰ƒCƒ“/'@'”»’è
                                    If Len(Trim$(.strNo$)) > 0 And .strAt$ <> "@" Then
                                        If strWriteData$(1) = .strNo$ Then
                                            If strWriteData$(2) = .strOtherTextE Or strWriteData$(2) = .strOtherTextJ Then
                                                ' ‘ƒf[ƒ^ƒZƒbƒg
                                                strValue$ = Trim$(strWriteData$(4))
                                                If (.intSetLAddr% = 1) Or (.intSetLAddr% = 2) Then
                                                    intPeriodLoc% = InStr(strValue$, ".")                               ' ¬”“_ˆÊ’uæ“¾
                                                    If intPeriodLoc% <> 0 Then
                                                        strValue$ = Left$(strValue$, intPeriodLoc% - 1) & Mid$(strValue$, intPeriodLoc% + 1)
                                                    End If
                                                    If strValue$ = "" Then
                                                        strValue$ = "0"
                                                    End If
                                                    If DegitCheck(strValue$) = 1 Then
                                                        lngValue& = CLng(strValue$)
                                                    Else
                                                        lngValue& = 0
                                                    End If
                                                    If .intDigit% = 0 Then
                                                        strValue$ = CStr(lngValue&)
                                                    Else
                                                        strValue$ = Trim$(CStr(lngValue& \ (10 ^ .intDigit%))) & "." _
                                                            & Right$(String$(.intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ .intDigit%))), .intDigit%)
                                                    End If
                                                Else
                                                    strValue$ = Trim$(strValue$)
                                                    If Len(strValue$) > (CLng(.intSetLAddr%) * 4) Then
                                                        strValue$ = Left$(strValue$, CLng(.intSetLAddr%) * 4)
                                                    End If
                                                End If
                                                typParamData.strTimerData(intIp2%, intIp3%) = strValue$
                                                blnAns = True
                                            End If
                                        End If
                                    End If
                                End With
                                If blnAns = True Then Exit For
                            Next intIp3%
                        End If
                    End If
                Loop
                If strWriteData$(0) = "UpdateDay" Then
                    ' ÅIXV“ú“Ç
                    typParamData.strParamEntDate$ = strWriteData$(1)
                End If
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

    m_typParamData = typParamData

    blnRet = True

ExitFunc:
    If Not blnRet Then
        Call zsubLog(strLog$, strLogDesc$, True)
    End If
    On Error GoTo 0
    ParameterDataCSVRead = blnRet
Exit Function
ParameterDataCSVRead_Err:
    If blnFileOpen = True Then
        Close #intFreeFile
    End If
    ParameterDataCSVRead = False
GoTo ExitFunc
End Function
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FParameterDataCSVWrite
' ‹@  ”\Fƒpƒ‰ƒ[ƒ^ƒf[ƒ^‘
' ˆø  ”FInteger : Ú¼Ëß”Ô†
' @  @FString  : Ì§²Ù–¼
' –ß‚è’lFBoolean : Œ‹‰Ê , ¬Œ÷:True,¸”s:False
' ---------------------------------------------------------------------------
Public Function ParameterDataCSVWrite(ByVal intParamNo As Integer, _
                                      ByVal strFileName As String) As Boolean

    Dim blnRet              As Boolean
    Dim blnFileOpen         As Boolean
    Dim intIp1              As Integer
    Dim intIp2              As Integer
    Dim intIp3              As Integer
    Dim intFreeFile         As Integer              ' ƒtƒ@ƒC?”Ô?Ši”[—p
    Dim lngMax              As Long
    Dim strTemp             As String
    Dim strLog              As String
    Dim strLogDesc          As String
    Dim typParamData        As ParamDataType

    blnFileOpen = False
    On Error GoTo ParameterDataCSVWrite_Err

    blnRet = False
    strLog$ = "ParameterDataCSVWrite"
    '
    lngMax& = DEFP_PARAM_MAX

    If (intParamNo% < 1) Or (lngMax& < intParamNo%) Then
        strLogDesc$ = "Out of range, ParamNo:[" & intParamNo% & "]"
        ParameterDataCSVWrite = blnRet
        GoTo ExitFunc
    End If

    '
    intIp1% = intParamNo%
    typParamData = g_typParamData(intIp1%)

    ' ƒeƒLƒXƒgƒtƒ@ƒC?ƒI[ƒv?
    intFreeFile% = FreeFile()
    Open strFileName$ For Output As #intFreeFile
    blnFileOpen = True

    ' ƒ^ƒCƒg?o—Í
    If LOF(intFreeFile%) = 0 Then
        Print #intFreeFile, "ParameterData"
    End If

    ' ParameterID•Û‘¶
    Print #intFreeFile, "ParameterID" & "," & typParamData.strParamID$

    ' TeachingData•Û‘¶
    For intIp2% = 1 To g_typParamListIndex.typTeachingIndex.intFileMaxCount%
        For intIp3% = 1 To FRM_TEXTLINEMAX%

            With g_typParamListText.typTeachingText(intIp2%, intIp3%)

                If Len(Trim$(.strNo$)) > 0 And .strAt$ <> "@" Then
                    Print #intFreeFile, Format$(intIp2%, "00") & "," & .strNo$ & "," & .strNameTextE$ & "," & .strOtherTextE$ & "," & .strUnit$ & "," & g_typParamData(intParamNo).strTeachingData(intIp2%, intIp3%)
                End If

            End With

        Next intIp3%
    Next intIp2%

    '
    ' ParameterData•Û‘¶
    For intIp2% = 1 To g_typParamListIndex.typParameterIndex.intFileMaxCount%
        For intIp3% = 1 To FRM_TEXTLINEMAX%

            With g_typParamListText.typParameterText(intIp2%, intIp3%)

                If Len(Trim$(.strNo$)) > 0 And .strAt$ <> "@" Then
                    Print #intFreeFile, Format$(intIp2%, "00") & "," & .strNo$ & "," & .strNameTextE$ & "," & .strOtherTextE$ & "," & .strUnit$ & "," & g_typParamData(intParamNo).strModeData(intIp2%, intIp3%)
                End If

            End With

        Next intIp3%
    Next intIp2%

    ' TimerData•Û‘¶
    For intIp2% = 1 To g_typParamListIndex.typTimerIndex.intFileMaxCount%
        For intIp3% = 1 To FRM_TEXTLINEMAX%

            With g_typParamListText.typTimerText(intIp2%, intIp3%)

                If Len(Trim$(.strNo$)) > 0 And .strAt$ <> "@" Then
                    Print #intFreeFile, Format$(intIp2%, "00") & "," & .strNo$ & "," & .strOtherTextE$ & "," & .strUnit$ & "," & g_typParamData(intParamNo).strTimerData(intIp2%, intIp3%)
                End If

            End With

        Next intIp3%
    Next intIp2%

    '
    ' ÅIXV“ú•Û‘¶
    strTemp$ = typParamData.strParamEntDate$

    Print #intFreeFile, "UpdateDay" & "," & strTemp$
    Close #intFreeFile

    blnRet = True
    '
ExitFunc:
    On Error GoTo 0

    If Not blnRet Then
        Call zsubLog(strLog$, "ParmNum:[" & intParamNo% & "], FileName[" & strFileName$ & "]", True)
    End If

    ParameterDataCSVWrite = blnRet
    Exit Function

ParameterDataCSVWrite_Err:

    If blnFileOpen = True Then
        Close #intFreeFile
    End If

    ParameterDataCSVWrite = False
    GoTo ExitFunc
End Function
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubEnableChange
' ‹@  ”\FEnableChange(ˆ—“à—e‚É‚æ‚èƒRƒ“ƒgƒ[ƒ‹•\¦ó‘Ô‚ğ•ÏX‚·‚é)
' ˆø  ”FInteger : Ó°ÄŞ”Ô†
' ---------------------------------------------------------------------------
Private Sub subEnableChange(intMode As Integer)
    
    Dim blnResult               As Boolean
    Dim blnEnabled              As Boolean

    Select Case intMode%
    Case 0
        ' ’Êíó‘Ô
        blnEnabled = True
        gridParamOffLine(0).Enabled = True         ' RecipeID Gridg—p‰Â
        gridParamOffLine(1).Enabled = True         ' RecipeData Gridg—p‰Â
        
'del. 2014/07/14 K.Kimura íœ --->
'        If 1 < g_typSystemParam.typRecipe.intRecipeTypeCount% Then
'            CmbParamType.Enabled = True            ' RecipeType‘I‘ğºİÎŞg—p‰Â
'        End If
'<--- del. 2014/07/14 K.Kimura íœ
        Call zsubSetEnParamID(False)
        Call zsubSetEnParamTop(True)
        
        ' Œ»İAccount‚ÉŒ ŒÀ‚ª—L‚é‚©‚ğ”FØ‚·‚é
        blnResult = CheckExecuteEnabled(DEFP_MY_PWFUNCNO%)

        If blnResult Then
            Call subButtonEnable(tlbMenu, eExit, eEdit, eSend, eCopy, eDel, eCSV, eLoad, eRemove)
        Else
            Call subButtonEnable(tlbMenu, eExit, eCSV, eRemove)
        End If
        If gridParamOffLine(0).Visible And gridParamOffLine(0).Enabled Then gridParamOffLine(0).SetFocus

    Case 1
        ' •ÒWó‘Ô
        gridParamOffLine(0).Enabled = False        ' RecipeID Gridg—p•s‰Â
        gridParamOffLine(1).Enabled = True         ' RecipeData Gridg—p‰Â
        Call zsubSetEnParamID(True)
        Call zsubSetEnParamTop(False)
        
'del. 2014/07/14 K.Kimura íœ --->
'        If 1 < g_typSystemParam.typRecipe.intRecipeTypeCount% Then
'            CmbParamType.Enabled = False           ' RecipeType‘I‘ğºİÎŞg—p•s‰Â
'        End If
'<--- del. 2014/07/14 K.Kimura íœ
        Call subButtonEnable(tlbMenu, eSave, eCancel, eRemove)
        If txtParamID.Visible And txtParamID.Enabled Then txtParamID.SetFocus

    Case 2
        ' Copyó‘Ô
        gridParamOffLine(0).Enabled = True         ' RecipeID Gridg—p‰Â
        gridParamOffLine(1).Enabled = False        ' RecipeData Gridg—p•s‰Â
        lblParamID.Visible = True                  ' RecipeID“ü—Í‰Â
        txtParamID.Visible = True                  ' RecipeID“ü—Í‰Â
        txtParamID.Enabled = False                 ' RecipeID“ü—Í•s‰Â
        
        Call zsubSetEnParamTop(False)
        
'del. 2014/07/14 K.Kimura íœ --->
'        If 1 < g_typSystemParam.typRecipe.intRecipeTypeCount% Then
'            CmbParamType.Enabled = False           ' RecipeType‘I‘ğºİÎŞg—p•s‰Â
'        End If
'<--- del. 2014/07/14 K.Kimura íœ

        Call subButtonEnable(tlbMenu, eCancel, ePaste, eRemove)
        If txtParamID.Visible And txtParamID.Enabled Then txtParamID.SetFocus

    End Select
    ' ƒXƒNƒ[ƒ‹ƒo[‚àƒOƒŠƒbƒh‚É˜A“®‚³‚¹‚é
    If gridParamOffLine(0).Enabled = True Then
        Call P_ScrollbarModule.subChangeEnabled( _
                                gridParamOffLine(0).Rows, ListScroll(0).LargeChange, _
                                cmdScroll0(0), cmdScroll1(0), _
                                cmdPage0(0), cmdPage1(0), _
                                cmdTip0(0), cmdTip1(0) _
                                           )
    Else
        Call subScrollDisEnable(0)
    End If
    If gridParamOffLine(1).Enabled = True Then
        Call P_ScrollbarModule.subChangeEnabled( _
                                gridParamOffLine(1).Rows, ListScroll(1).LargeChange, _
                                cmdScroll0(1), cmdScroll1(1), _
                                cmdPage0(1), cmdPage1(1), _
                                cmdTip0(1), cmdTip1(1) _
                                           )
    Else
        Call subScrollDisEnable(1)
    End If    ' ƒtƒH[ƒ€‚ªƒ[ƒh‚³‚ê‚Ä‚¢‚é‚©’²‚×‚é
    If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard

End Sub
' ------------------------------------------------------------------------

Private Sub zsubSetEnParamID(ByVal blnEnabled As Boolean)
    
    lblParamID.Visible = blnEnabled
    txtParamID.Visible = blnEnabled
    txtParamID.Enabled = blnEnabled
    
End Sub


Private Sub zsubSetEnParamTop(ByVal blnEnabled As Boolean)
    
    ' Del. 2015/10/08 by Y.Tanabe ***>
    'CmbParamType.Enabled = blnEnabled
    ' <***
    CmbParamTop.Visible = blnEnabled
    CmbParamTop.Enabled = blnEnabled
    
End Sub


' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubChangeEditMode
' ‹@  ”\FEditModeØŠ·ˆ—
' ˆø  ”F–³‚µ
' ---------------------------------------------------------------------------
Private Sub subChangeEditMode(ByVal blnEdit As Boolean)
        
    gridParamOffLine(1).Editable = blnEdit

End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubIniGridStyle
' ‹@  ”\FƒOƒŠƒbƒhƒXƒ^ƒCƒ‹İ’è
' ˆø  ”FInteger    : ²İÃŞ¯¸½”Ô†
' @  @FVSFlexGrid : ‘ÎÛ¸ŞØ¯ÄŞ
' ---------------------------------------------------------------------------
Private Sub subIniGridStyle(ByVal intTab As Integer, _
                            ByVal gridRecipe As VSFlexGrid)

    Dim intLp1          As Integer
    Dim intLp2          As Integer

    Dim intEqNo         As Integer
    Dim intEqNoMin      As Integer
    Dim intEqNoMax      As Integer
    Dim intCount        As Integer
    Dim intMin          As Integer
    Dim intMax          As Integer
    Dim intLineNo       As Integer
    Dim intCountUp      As Integer
    Dim intNo()         As Integer
    Dim intEqCount      As Integer
    Dim strDummy()      As String
    Dim strLog          As String
    '    Dim strLogDesc      As String
    '
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "subIniGridStyle"
    picSetvalue.FontSize! = DEFP_GRID_FONT_SIZE%
    
    With gridRecipe

        .Editable = flexEDNone
        .ScrollBars = flexScrollBarNone 'ƒXƒN?[?ƒo[‚È‚µ
        .AllowUserResizing = flexResizeColumns
        .ExtendLastCol = False
        .AllowSelection = False
        .SelectionMode = flexSelectionByRow
        .BackColorSel = DEFP_COLOR_LITEPINK&
        .ForeColorSel = DEFP_COLOR_BLACK&
        .FontSize = DEFP_GRID_FONT_SIZE%
        .FontBold = False
        .HighLight = flexHighlightAlways
        .FixedCols = 1
        .FixedRows = 1
        .AutoResize = False

        '
        Select Case intTab

            Case 0
                .FormatString$ = GRID_TITLE0_E$                   ' ‰pŒêƒ^ƒCƒg?
                .ColWidth&(0) = picSetvalue.TextWidth!(String$(4 + 2, "O"))
                .ColWidth&(1) = picSetvalue.TextWidth!(String$(19 + 2, "O"))

                intMax% = DEFP_PARAM_MAX%
                .Rows& = intMax% + 1
                intLp1% = 1

                For intLp1% = 1 To intMax%
                    .Cell(flexcpAlignment&, intLp1%, 0) = flexAlignRightCenter&
                    .Cell(flexcpAlignment&, intLp1%, 1) = flexAlignLeftCenter&
                    .Cell(flexcpText&, intLp1%, 0) = Right$(String$(3, "0") & CStr(intLp1%), 3)
                    .RowHeight&(intLp1%) = .RowHeight&(intLp1%) * 2
                Next intLp1%

            Case 1
                .FormatString$ = GRID_TITLE1_E$                   ' ‰pŒêƒ^ƒCƒg?
                .Cols = enumTeachingGridCol.etg_EndPos
                .ColWidth&(enumTeachingGridCol.etg_lngSetAdr) = picSetvalue.TextWidth!(String$(GRID_SETPC_LEN% + 1, "#"))
                .ColWidth&(enumTeachingGridCol.etg_intNum) = picSetvalue.TextWidth!(String$(GRID_NO_LEN% + 1, "#"))
                .ColWidth&(enumTeachingGridCol.etg_strName) = picSetvalue.TextWidth!(String$(GRID_NAMETEXT_LEN% + 1, "#"))
                .ColWidth&(enumTeachingGridCol.etg_strFunction) = picSetvalue.TextWidth!(String$(GRID_FUNCTIONTEXT_LEN% + 1, "#"))
                .ColWidth&(enumTeachingGridCol.etg_strOther) = picSetvalue.TextWidth!(String$(GRID_OTHERTEXT_LEN% + 1, "#"))
                .ColWidth&(enumTeachingGridCol.etg_strUnit) = picSetvalue.TextWidth!(String$(GRID_UNITTEXT_LEN% + 1, "#"))
                .ColWidth&(enumTeachingGridCol.etg_strSetVal) = picSetvalue.TextWidth!(String$(GRID_SET_LEN% + 1, "#"))
                .ColWidth&(enumTeachingGridCol.etg_strMinVal) = picSetvalue.TextWidth!(String$(GRID_MIN_LEN% + 1, "#"))
                .ColWidth&(enumTeachingGridCol.etg_strMaxVal) = picSetvalue.TextWidth!(String$(GRID_MAX_LEN% + 1, "#"))
                .ColWidth&(enumTeachingGridCol.etg_EditAtt) = picSetvalue.TextWidth!(String$(GRID_SETATT_LEN% + 1, "#"))
                .ColWidth&(enumTeachingGridCol.etg_intDigit) = picSetvalue.TextWidth!(String$(GRID_DIGIT_LEN% + 1, "#"))
                .ColWidth&(enumTeachingGridCol.etg_HexFlag) = picSetvalue.TextWidth!(String$(GRID_HEX_LEN% + 1, "#"))
                .ColWidth&(enumTeachingGridCol.etg_ShowAtt) = picSetvalue.TextWidth!(String$(GRID_SHOWATT_LEN% + 1, "#"))
                .ColWidth&(enumTeachingGridCol.etg_intItemNo) = picSetvalue.TextWidth!(String$(GRID_ITEMNO_LEN% + 1, "#"))
                .ColWidth&(enumTeachingGridCol.etg_BackSetVal) = picSetvalue.TextWidth!(String$(GRID_VALUE_LEN% + 1, "#"))
                '
                ' ”ñ•\¦—ñİ’è
                Call subColumnHidden(0)
            
                ' ƒ^ƒCƒg?sİ’è
                .ColWidth&(enumTeachingGridCol.etg_intNum) = picSetvalue.TextWidth!(String$(5 + 1, "#"))
                .ColHidden(enumTeachingGridCol.etg_intNum) = False
                .ColWidth&(enumTeachingGridCol.etg_strName) = picSetvalue.TextWidth!(String$(19 + 1, "#"))
                .ColHidden(enumTeachingGridCol.etg_strName) = False
                .ColWidth&(enumTeachingGridCol.etg_strFunction) = picSetvalue.TextWidth!(String$(15 + 1, "#"))
                .ColHidden(enumTeachingGridCol.etg_strFunction) = True
                ' Rep. 2015/10/01 by Y.Tanabe ***> •¶?‚ªØ‚ê‚Ä‚¢‚é‚Ì‚ÅAL‚°‚é
                '.ColWidth&(enumTeachingGridCol.etg_strOther) = picSetvalue.TextWidth!(String$(36 + 1, "#"))
                .ColWidth&(enumTeachingGridCol.etg_strOther) = picSetvalue.TextWidth!(String$(42 + 1, "#"))
                ' <***
                .ColHidden(enumTeachingGridCol.etg_strOther) = False
                ' Rep. 2015/10/01 by Y.Tanabe ***>
                '.ColWidth&(enumTeachingGridCol.etg_strUnit) = picSetvalue.TextWidth!(String$(22 + 1, "#"))
                .ColWidth&(enumTeachingGridCol.etg_strUnit) = picSetvalue.TextWidth!(String$(16 + 1, "#"))
                ' <***
                .ColHidden(enumTeachingGridCol.etg_strUnit) = False
                .ColWidth&(enumTeachingGridCol.etg_strSetVal) = picSetvalue.TextWidth!(String$(10 + 1, "#"))
                .ColHidden(enumTeachingGridCol.etg_strSetVal) = False

            Case Else
        End Select

    End With
    
    On Error GoTo 0
    Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
End Sub
'-----------------------------------------------------------------------

' ”ñ•\¦ƒJƒ‰ƒ€§Œä(Šg’£•\¦ON/OFF)
'   0:Hidden 1:Appear
Private Sub subColumnHidden(intFlag As Integer)
    '
    With gridParamOffLine(1)
        '
        Select Case intFlag%
        Case 0
            '
            .ColHidden(enumTeachingGridCol.etg_lngSetAdr) = True
            .ColHidden(enumTeachingGridCol.etg_strMinVal) = True
            .ColHidden(enumTeachingGridCol.etg_strMaxVal) = True
            .ColHidden(enumTeachingGridCol.etg_EditAtt) = True
            .ColHidden(enumTeachingGridCol.etg_intDigit) = True
            .ColHidden(enumTeachingGridCol.etg_HexFlag) = True
            .ColHidden(enumTeachingGridCol.etg_ShowAtt) = True
            .ColHidden(enumTeachingGridCol.etg_intItemNo) = True
            .ColHidden(enumTeachingGridCol.etg_BackSetVal) = True
            '
        Case 1
            '
            .ColHidden(enumTeachingGridCol.etg_lngSetAdr) = False
            .ColHidden(enumTeachingGridCol.etg_strMinVal) = False
            .ColHidden(enumTeachingGridCol.etg_strMaxVal) = False
            .ColHidden(enumTeachingGridCol.etg_EditAtt) = False
            .ColHidden(enumTeachingGridCol.etg_intDigit) = False
            .ColHidden(enumTeachingGridCol.etg_HexFlag) = False
            .ColHidden(enumTeachingGridCol.etg_ShowAtt) = False
            .ColHidden(enumTeachingGridCol.etg_intItemNo) = False
            .ColHidden(enumTeachingGridCol.etg_BackSetVal) = False
            '
        End Select
        '
    End With
    '
End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FtxtParamID_Click
' ‹@  ”\FƒtƒH[ƒ€‚ªƒ[ƒh‚³‚ê‚Ä‚¢‚é‚©’²‚×‚é
' ˆø  ”F–³‚µ
' ---------------------------------------------------------------------------
Private Sub txtParamID_Click()
    '
    If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
    Call InPutKeyBoard(txtParamID, INPUTFLAG_TXT, txtParamID.MaxLength, , , True, Me)
End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FtxtParamID_GotFocus
' ‹@  ”\FÚ¼ËßID“ü—ÍÎŞ¯¸½‚ÌÌ«°¶½²ÍŞİÄ
' ˆø  ”F–³‚µ
' ---------------------------------------------------------------------------
Private Sub txtParamID_GotFocus()

    txtParamID.SelStart = 0
    txtParamID.SelLength = Len(txtParamID.Text)

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FtxtEdit_Change
' ‹@  ”\F•ÒWÎŞ¯¸½‚Ì•ÒW²ÍŞİÄ
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' ---------------------------------------------------------------------------
Private Sub txtEdit_Change(Index As Integer)
    If m_lngKeyBoard_Row& >= 1 Then
        With gridParamOffLine(Index%)
            .Row& = m_lngKeyBoard_Row&
            .TopRow& = m_lngKeyBoard_TopRow&
            If .TextMatrix$(.Row&, etg_strSetVal) <> txtEdit(Index%).Text Then
                strOriginal = .TextMatrix$(.Row&, etg_strSetVal)
'                Debug.Print txtEdit(Index%).Text
'                Debug.Print .TextMatrix$(.Row&, etg_strSetVal) ' original
                .TextMatrix$(.Row&, etg_strSetVal) = txtEdit(Index%).Text
                Call gridParamOffLine_AfterEdit(Index%, .Row&, etg_strSetVal)
            End If
        End With
    End If
End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridParamOffLine_BeforeEdit
' ‹@  ”\FƒGƒfƒBƒbƒg‘O‚Ìİ’è
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' @  @FLong    : s”Ô†
' @  @FLong    : —ñ”Ô†
' @  @FBoolean : ·¬İ¾ÙÌ×¸Ş
' ---------------------------------------------------------------------------
Private Sub gridParamOffLine_BeforeEdit(Index As Integer, ByVal Row As Long, ByVal Col As Long, Cancel As Boolean)

    ' •Ï”éŒ¾
    Dim intFileNo           As Integer
    Dim intPos              As Integer
    Dim intDigit            As Integer
    Dim intWordNum          As Integer

    With gridParamOffLine(Index%)
        Select Case Index%
        Case 0                                      ' RecipeID
        Case 1                                      ' RecipeData
            If CmbParamType.ListIndex% = 0 Then
                ' ƒeƒB[ƒ`ƒ“ƒO
                intFileNo% = CInt("0" & gridParamOffLine(Index%).TextMatrix$(.Row&, etg_FileNo))
                intPos% = CInt("0" & gridParamOffLine(Index%).TextMatrix$(.Row&, etg_Pos))
                With g_typParamListText.typTeachingText(intFileNo%, intPos%)
                    intDigit% = .intDigit%              ' ¬”“_ˆÈ‰º
                    intWordNum% = .intSetUAddr%         ' Word”
                End With
                If (intWordNum% = 1) Or (intWordNum% = 2) Then
                    ' “ü—ÍŒ…”İ’è
                    If intDigit% = 0 Then
                        .EditMaxLength& = GRID_VALINPUTLEN% - 1
                    Else
                        .EditMaxLength& = GRID_VALINPUTLEN%
                    End If
                Else
                    .EditMaxLength& = intWordNum% * 2
                End If
            ElseIf CmbParamType.ListIndex% = 1 Then
                ' ƒpƒ‰ƒ[ƒ^
                intFileNo% = CInt("0" & gridParamOffLine(Index%).TextMatrix$(.Row&, etg_FileNo))
                intPos% = CInt("0" & gridParamOffLine(Index%).TextMatrix$(.Row&, etg_Pos))
                With g_typParamListText.typParameterText(intFileNo%, intPos%)
                    intDigit% = .intDigit%              ' ¬”“_ˆÈ‰º
                    intWordNum% = .intSetUAddr%         ' Word”
                End With
                If (intWordNum% = 1) Or (intWordNum% = 2) Then
                    ' “ü—ÍŒ…”İ’è
                    If intDigit% = 0 Then
                        .EditMaxLength& = GRID_VALINPUTLEN% - 1
                    Else
                        .EditMaxLength& = GRID_VALINPUTLEN%
                    End If
                Else
                    .EditMaxLength& = intWordNum% * 2
                End If
            Else
                ' ƒ^ƒCƒ}[
                intFileNo% = CInt("0" & gridParamOffLine(Index%).TextMatrix$(.Row&, etg_FileNo))
                intPos% = CInt("0" & gridParamOffLine(Index%).TextMatrix$(.Row&, etg_Pos))
                With g_typParamListText.typTimerText(intFileNo%, intPos%)
                    intDigit% = .intDigit%              ' ¬”“_ˆÈ‰º
                End With
                If intDigit% = 0 Then
                    .EditMaxLength& = 4
                Else
                    .EditMaxLength& = 5
                End If
            End If
        Case Else
            '
        End Select
    End With

End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridParamOffLine_AfterEdit
' ‹@  ”\FƒGƒfƒBƒbƒgŒã‚Ìİ’è
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' @  @FLong    : s”Ô†
' @  @FLong    : —ñ”Ô†
' ---------------------------------------------------------------------------
Private Sub gridParamOffLine_AfterEdit(Index As Integer, ByVal Row As Long, ByVal Col As Long)

    ' •Ï”éŒ¾
    Dim intFileNo           As Integer
    Dim intmFileNo          As Integer
    Dim intPos              As Integer
    Dim intWordNum          As Integer          ' Word”ˆê‹L‰¯(Integer)
    Dim lngAns              As Long
    Dim strLog              As String
    Dim strPos              As String
    Dim strInputData        As String           ' “ü—Íƒf[ƒ^ˆê‹L‰¯
    Dim strDigit            As String           ' ¬”“_ˆÈ‰ºˆê‹L‰¯(Str)
    Dim strHex              As String           ' HEXƒ‚[ƒhˆê‹L‰¯(Str)
    Dim strMin              As String           ' MIN’lˆê‹L‰¯(Str)
    Dim strMax              As String           ' MAX’lˆê‹L‰¯(Str)
    Dim strSetData          As String           ' ƒ`ƒFƒbƒNŒã“ü—Íƒf[ƒ^
    Dim strErrMsg           As String
    Dim strData(2)          As String
    
    strLog$ = "gridParamOffLine_AfterEdit"

    With gridParamOffLine(Index%)
        If 0& >= .Row& Then
            .Row& = 1&
        End If

        Select Case Index%
        Case 0                                      ' RecipeID
        Case 1                                      ' RecipeData
            If CmbParamType.ListIndex% = 0 Then
                ' ƒeƒB[ƒ`ƒ“ƒO
                strInputData$ = .TextMatrix$(.Row&, etg_strSetVal)                          ' “ü—Íƒf[ƒ^ˆê‹L‰¯
                intFileNo% = CInt("0" & gridParamOffLine(Index%).TextMatrix$(.Row&, etg_FileNo))
                intPos% = CInt("0" & gridParamOffLine(Index%).TextMatrix$(.Row&, etg_Pos))
                With g_typParamListText.typTeachingText(intFileNo%, intPos%)
                    strDigit$ = CStr(.intDigit%)                                    ' ¬”“_ˆÈ‰º
                    strHex$ = "0"                                                   ' BCD/HEX
                    strMin$ = CStr(.lngMin&)                                        ' MIN’l
                    strMax$ = CStr(.lngMax&)                                        ' MAX’l
                    intWordNum% = .intSetUAddr%                                     ' Word”
                End With
                Dim boolOK As Boolean
                ' “ü—Íƒf[ƒ^ƒ`ƒFƒbƒN
'                .TextMatrix$(.Row&, etg_strSetVal)
                strSetData$ = fncCheckInputParamData$(strInputData$, strDigit$, strHex$, strMin$, strMax$, GRID_VALINPUTLEN%) 'billy 0215 marked
'                If boolOK = False Then
'                    Call frmMsgBox.ShowMessageBox("Edit Failure", "Check Your Number Length.", 0, Me)
'                End If
'                '------------billy 0215---------------
'                Dim tmp11 As Integer
'
'                If InStr(1, strInputData$, ".") <> 0 Then
'                    Dim tmp10() As String
'                    tmp10 = Split(strInputData$, ".")
'                    Select Case Len(tmp10(1))
'
'                        Case 0
'                            tmp11 = 0
'                        Case 1
'                            tmp11 = 1
'                        Case 2
'                            tmp11 = 2
'                        Case Else
'                            tmp11 = 3
'
'                    End Select
'
'                Else
'                    tmp11 = 4
'                End If
'
'                Select Case tmp11
'
'                    Case 0
'                        strSetData$ = strInputData$ & "00"
'                    Case 1
'                        strSetData$ = strInputData$ & "0"
'                    Case 2
'                        strSetData$ = strInputData$
'                    Case 3
'                        strSetData$ = strInputData$
'                    Case 4
'                        strSetData$ = strInputData$ & ".00"
'                End Select
'
''                'ok for me
'                strSetData$ = strInputData$
'
'
'                '------------billy 0215---------------
                ' “ü—Íƒf[ƒ^”»’è
                If strSetData$ = String$(GRID_VALINPUTLEN%, "-") Then
                    ' ƒf[ƒ^ˆÙí(Œ³‚É–ß‚·)
'add. 2014/07/14 K.Kimura C³ --->
                    strSetData$ = m_typParamData.strTeachingData(intFileNo%, intPos%)
'<--- add. 2014/07/14 K.Kimura C³
                    With g_typParamListText.typTeachingText(intFileNo%, intPos%)
                        If .intDigit% > 0 Then
                            strData(0) = Trim$(CStr(.lngMin& \ (10 ^ .intDigit%))) & "." & Right$(String$(.intDigit%, "0") _
                                         & Trim$(CStr(.lngMin& Mod (10 ^ .intDigit%))), .intDigit%)
                            strData(1) = Trim$(CStr(.lngMax& \ (10 ^ .intDigit%))) & "." & Right$(String$(.intDigit%, "0") _
                                         & Trim$(CStr(.lngMax& Mod (10 ^ .intDigit%))), .intDigit%)
                        Else
                            strData(0) = strMin$
                            strData(1) = strMax$
                        End If
                    
                            strErrMsg = "The error in the range " & Trim$(.strOtherTextE$) & vbCrLf _
                                        & "Input Value = " & strInputData$ & vbCrLf _
                                        & "Min = " & strData$(0) & " Max = " & strData$(1)
                    End With
                    Call frmMsgBox.ShowMessageBox("Edit Failure", strErrMsg, 0, Me)
                    
                    .TextMatrix$(.Row&, etg_strSetVal) = strSetData$
                    Exit Sub
                End If
    
                ' ƒf[ƒ^OK
                .TextMatrix$(.Row&, etg_strSetVal) = strSetData$
                m_typParamData.strTeachingData(intFileNo%, intPos%) = strSetData$
                ' Ins. 2015/10/08 by Y.Tanabe ***>
                m_blnInput = True
                m_lngCurParType = CmbParamType.ListIndex%
                ' <***
                
            ElseIf CmbParamType.ListIndex% = 1 Then
                ' ƒpƒ‰ƒ[ƒ^
                strInputData$ = .TextMatrix$(.Row&, etg_strSetVal)                          ' “ü—Íƒf[ƒ^ˆê‹L‰¯
                intFileNo% = CInt("0" & gridParamOffLine(Index%).TextMatrix$(.Row&, etg_FileNo))
                intPos% = CInt("0" & gridParamOffLine(Index%).TextMatrix$(.Row&, etg_Pos))
                With g_typParamListText.typParameterText(intFileNo%, intPos%)
                    strDigit$ = CStr(.intDigit%)                                    ' ¬”“_ˆÈ‰º
                    strHex$ = "0"                                                   ' BCD/HEX
                    strMin$ = CStr(.lngMin&)                                        ' MIN’l
                    strMax$ = CStr(.lngMax&)                                        ' MAX’l
                    intWordNum% = .intSetUAddr%                                     ' Word”
                End With
                
                ' “ü—Íƒf[ƒ^ƒ`ƒFƒbƒN
                strSetData$ = fncCheckInputParamData$(strInputData$, strDigit$, strHex$, strMin$, strMax$, GRID_VALINPUTLEN%) 'billy 0215 marked
                If boolOK = False Then
'                    Call frmMsgBox.ShowMessageBox("Edit Failure", "Check Your Number Length.", 0, Me)
                End If
'                '------------billy 0215---------------
'
'
'                If InStr(1, strInputData$, ".") <> 0 Then
'
'                    tmp10 = Split(strInputData$, ".")
'                    Select Case Len(tmp10(1))
'
'                        Case 0
'                            tmp11 = 0
'                        Case 1
'                            tmp11 = 1
'                        Case 2
'                            tmp11 = 2
'                        Case Else
'                            tmp11 = 3
'
'                    End Select
'
'                Else
'                    tmp11 = 4
'                End If
'
'                Select Case tmp11
'
'                    Case 0
'                        strSetData$ = strInputData$ & "00"
'                    Case 1
'                        strSetData$ = strInputData$ & "0"
'                    Case 2
'                        strSetData$ = strInputData$
'                    Case 3
'                        strSetData$ = strInputData$
'                    Case 4
'                        strSetData$ = strInputData$ & ".00"
'                End Select
'
''                'ok for me
'                strSetData$ = strInputData$
'
'
'                '------------billy 0215---------------
                ' “ü—Íƒf[ƒ^”»’è
                If strSetData$ = String$(GRID_VALINPUTLEN%, "-") Then
                    ' ƒf[ƒ^ˆÙí(Œ³‚É–ß‚·)
'add. 2014/07/14 K.Kimura C³ --->
                    strSetData$ = m_typParamData.strModeData(intFileNo%, intPos%)
'<--- add. 2014/07/14 K.Kimura C³
                    With g_typParamListText.typParameterText(intFileNo%, intPos%)
                        If .intDigit% > 0 Then
                            strData(0) = Trim$(CStr(.lngMin& \ (10 ^ .intDigit%))) & "." & Right$(String$(.intDigit%, "0") _
                                         & Trim$(CStr(.lngMin& Mod (10 ^ .intDigit%))), .intDigit%)
                            strData(1) = Trim$(CStr(.lngMax& \ (10 ^ .intDigit%))) & "." & Right$(String$(.intDigit%, "0") _
                                         & Trim$(CStr(.lngMax& Mod (10 ^ .intDigit%))), .intDigit%)
                        Else
                            strData(0) = strMin$
                            strData(1) = strMax$
                        End If
                    
                            strErrMsg = "The error in the range " & Trim$(.strOtherTextE$) & vbCrLf _
                                        & "Input Value = " & strInputData$ & vbCrLf _
                                        & "Min = " & strData$(0) & " Max = " & strData$(1)
                    End With
                    Call frmMsgBox.ShowMessageBox("Edit Failure", strErrMsg, 0, Me)
                    .TextMatrix$(.Row&, etg_strSetVal) = strSetData$
                    Exit Sub
                End If
                
                ' ƒf[ƒ^OK
                .TextMatrix$(.Row&, etg_strSetVal) = strSetData$
                m_typParamData.strModeData(intFileNo%, intPos%) = strSetData$
                
                ' Ins. 2015/10/08 by Y.Tanabe ***>
                m_blnInput = True
                m_lngCurParType = CmbParamType.ListIndex%
                ' <***
                                
                ' •ií•Û‘¶
                ' Rep. 2015/10/08 by Y.Tanabe ***>
                'If m_typParamData.strModeData(1, 8) = 0 Then
                '    m_typParamData.intModeFrag% = 1
                'ElseIf m_typParamData.strModeData(1, 8) = 1 Then
                '    m_typParamData.intModeFrag% = 2
                'Else
                '    m_typParamData.intModeFrag% = 0
                'End If
                
                If g_typSystemParam.typRecipe.intRecipeTypeCount > 1 Then
                    If m_typParamData.strModeData(1, 8) = "0" Then
                        m_typParamData.intModeFrag% = 1
                    ElseIf m_typParamData.strModeData(1, 8) = "1" Then
                        m_typParamData.intModeFrag% = 2
                    Else
                        m_typParamData.intModeFrag% = 0
                    End If
                Else
                    m_typParamData.intModeFrag% = 1
                End If
                ' <***
                
                GoSub MakeDataID
                
            Else
                ' ƒ^ƒCƒ}[
                strInputData$ = .TextMatrix$(.Row&, etg_strSetVal)                          ' “ü—Íƒf[ƒ^ˆê‹L‰¯
                intFileNo% = CInt("0" & gridParamOffLine(Index%).TextMatrix$(.Row&, etg_FileNo))
                intPos% = CInt("0" & gridParamOffLine(Index%).TextMatrix$(.Row&, etg_Pos))
                With g_typParamListText.typTimerText(intFileNo%, intPos%)
                    strDigit$ = CStr(.intDigit%)                                    ' ¬”“_ˆÈ‰º
                    strHex$ = "0"                                                   ' BCD/HEX
                    strMin$ = CStr(.lngMin&)                                        ' MIN’l
                    strMax$ = CStr(.lngMax&)                                        ' MAX’l
                End With
                
                ' “ü—Íƒf[ƒ^ƒ`ƒFƒbƒN
                strSetData$ = fncCheckInputParamData$(strInputData$, strDigit$, strHex$, strMin$, strMax$, GRID_VALINPUTLEN%) 'billy 0215 marked
                If boolOK = False Then
'                    Call frmMsgBox.ShowMessageBox("Edit Failure", "Check Your Number Length.", 0, Me)
                End If
'                '------------billy 0215---------------
'
'
'                If InStr(1, strInputData$, ".") <> 0 Then
'
'                    tmp10 = Split(strInputData$, ".")
'                    Select Case Len(tmp10(1))
'
'                        Case 0
'                            tmp11 = 0
'                        Case 1
'                            tmp11 = 1
'                        Case 2
'                            tmp11 = 2
'                        Case Else
'                            tmp11 = 3
'
'                    End Select
'
'                Else
'                    tmp11 = 4
'                End If
'
'                Select Case tmp11
'
'                    Case 0
'                        strSetData$ = strInputData$ & "00"
'                    Case 1
'                        strSetData$ = strInputData$ & "0"
'                    Case 2
'                        strSetData$ = strInputData$
'                    Case 3
'                        strSetData$ = strInputData$
'                    Case 4
'                        strSetData$ = strInputData$ & ".00"
'                End Select
'
''                'ok for me
'                strSetData$ = strInputData$
'
'
'                '------------billy 0215---------------
                ' “ü—Íƒf[ƒ^”»’è
                If strSetData$ = String$(GRID_VALINPUTLEN%, "-") Then
                    ' ƒf[ƒ^ˆÙí(Œ³‚É–ß‚·)
'add. 2014/07/14 K.Kimura C³ --->
                    strSetData$ = m_typParamData.strTimerData(intFileNo%, intPos%)
'<--- add. 2014/07/14 K.Kimura C³
                    With g_typParamListText.typTimerText(intFileNo%, intPos%)
                        If .intDigit% > 0 Then
                            strData(0) = Trim$(CStr(.lngMin& \ (10 ^ .intDigit%))) & "." & Right$(String$(.intDigit%, "0") _
                                         & Trim$(CStr(.lngMin& Mod (10 ^ .intDigit%))), .intDigit%)
                            strData(1) = Trim$(CStr(.lngMax& \ (10 ^ .intDigit%))) & "." & Right$(String$(.intDigit%, "0") _
                                         & Trim$(CStr(.lngMax& Mod (10 ^ .intDigit%))), .intDigit%)
                        Else
                            strData(0) = strMin$
                            strData(1) = strMax$
                        End If
                    
                            strErrMsg = "The error in the range " & Trim$(.strOtherTextE$) & vbCrLf _
                                        & "Input Value = " & strInputData$ & vbCrLf _
                                        & "Min = " & strData$(0) & " Max = " & strData$(1)
                    End With
                    Call frmMsgBox.ShowMessageBox("Edit Failure", strErrMsg, 0, Me)
                    .TextMatrix$(.Row&, etg_strSetVal) = strSetData$
                    Exit Sub
                End If
    
                ' ƒf[ƒ^OK
                .TextMatrix$(.Row&, etg_strSetVal) = strSetData$
                m_typParamData.strTimerData(intFileNo%, intPos%) = strSetData$
                
                ' Ins. 2015/10/08 by Y.Tanabe ***>
                m_blnInput = True
                m_lngCurParType = CmbParamType.ListIndex%
                ' <***
                
                GoSub MakeDataID
                
            End If
            '
        Case Else
            
        End Select
    End With

    Exit Sub
    '
MakeDataID:
    strPos$ = Format(CmbParamType.ListIndex%, "00") & "," & Format(intFileNo%, "00") & "," & Format(intPos%, "0000")
    If m_clsEditItem.SearchStrings&(strPos$) < 0 Then
        ' V‹K•ÒW±²ÃÑ‚ğ“o˜^
        Call m_clsEditItem.Add&(strPos$)
    End If
Return
End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridParamOffLine_EnterCell
' ‹@  ”\FƒZƒ‹ƒJ[ƒ\ƒ‹‚Ì•\¦(sƒJ[ƒ\ƒ‹‚Ì•\¦)
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' ---------------------------------------------------------------------------
Private Sub gridParamOffLine_EnterCell(Index As Integer)
    ' ƒJƒŒƒ“ƒgRow‚ª0‚Ì‚ÍƒJ[ƒ\ƒ‹‚ğ•\¦‚µ‚È‚¢
    If gridParamOffLine(Index%).Row& <= 0 Then
        Exit Sub
    End If

    Select Case Index%
    Case 0                                          ' RecipeID
    Case 1                                          ' RecipeData
        With gridParamOffLine(Index%)
            ' ƒ}ƒEƒXƒNƒŠƒbƒN‚É‚æ‚èƒZƒ‹‚ª‘I‘ğ‚³‚ê‚½‚ÌƒJƒŒƒ“ƒgƒZƒ‹”»’è
            If m_blnEditMode = True Then
                .Col& = GRID_SETVALCOL%
            End If
        End With
    Case Else
    End Select
End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridParamOffLine_DblClick
' ‹@  ”\FƒOƒŠƒbƒh€–Úƒ_ƒuƒ‹ƒNƒŠƒbƒN
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' ---------------------------------------------------------------------------
Private Sub gridParamOffLine_DblClick(Index As Integer)
    If m_blnEditMode = True Then
        Select Case Index%
        Case 0                                      ' RecipeID
        Case 1                                      ' RecipeData
            gridParamOffLine(Index%).Col = GRID_SETVALCOL
            Call gridParamOffLine_BeforeEdit(Index%, gridParamOffLine(Index%).Row&, GRID_SETVALCOL%, False)
            m_lngKeyBoard_Row& = gridParamOffLine(Index%).Row&
            m_lngKeyBoard_TopRow& = gridParamOffLine(Index%).TopRow&
            txtEdit(Index%).Text = gridParamOffLine(Index%).TextMatrix$(gridParamOffLine(Index%).Row&, GRID_SETVALCOL%)
            ' ƒtƒH[ƒ€‚ªƒ[ƒh‚³‚ê‚Ä‚¢‚é‚©’²‚×‚é
            If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
            Call InPutKeyBoard(txtEdit(Index%), INPUTFLAG_TXT, gridParamOffLine(Index%).EditMaxLength&, , , True, Me)
        Case Else
        End Select
    End If

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridParamOffLine_KeyDown
' ‹@  ”\FƒL[“ü—Íˆ—
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' @  @FInteger : ·°º°ÄŞ
' @  @FInteger : ¼ÌÄº°ÄŞ
' ---------------------------------------------------------------------------
Private Sub gridParamOffLine_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If m_blnEditMode = True Then
        Select Case Index%
        Case 0                                      ' RecipeID
        Case 1                                      ' RecipeData
            With gridParamOffLine(Index%)
                Select Case KeyCode%
                Case vbKeyLeft
                    .Col& = GRID_SETVALCOL%
                Case vbKeyRight
                    .Col& = GRID_SETVALCOL%
                Case Else
                End Select
            End With
        Case Else
        End Select
    End If
End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridParamOffLine_KeyPress
' ‹@  ”\FNo sound
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' @  @FInteger : ·°±½·°
' ---------------------------------------------------------------------------
Private Sub gridParamOffLine_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii% = vbKeyReturn Then
        KeyAscii% = 0
    End If
End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubChangeScrollbar
' ‹@  ”\F½¸Û°ÙÊŞ°‚Ì’l•ÏX
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' ---------------------------------------------------------------------------
Private Sub subChangeScrollbar(ByVal intTab As Integer)

    Dim intLp1          As Integer
    Dim lngGridWidth    As Long
    Dim lngRow          As Long
    Dim gridParam       As VSFlexGrid

    Set gridParam = gridParamOffLine(intTab%)

    ' ƒXƒNƒ[ƒ‹ƒo[AƒXƒNƒ[ƒ‹ƒ{ƒ^ƒ“ˆÊ’u‚Ì‰Šú‰»
    With gridParam
        If .Enabled = True Then
            Call P_ScrollbarModule.subChangeEnabled( _
                                    .Rows, ListScroll(intTab%).LargeChange, _
                                    cmdScroll0(intTab%), cmdScroll1(intTab%), _
                                    cmdPage0(intTab%), cmdPage1(intTab%), _
                                    cmdTip0(intTab%), cmdTip1(intTab%) _
                                               )
        Else
            Call subScrollDisEnable(intTab)
        End If
        Call P_ScrollbarModule.subInitVScrollBarValue(ListScroll(intTab%), 1, .Rows - 1, .Row, 1, .BottomRow - 1)
    End With
    
    Set gridParam = Nothing
    
End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FcmdScroll0_Click
' ‹@  ”\Fã½¸Û°Ù(½¸Û°Ù0)ÎŞÀİ‰Ÿ‰º²ÍŞİÄ
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' ---------------------------------------------------------------------------
Private Sub cmdScroll0_Click(Index As Integer)
    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subChangeVScrollBarValue(0, ListScroll(Index%))
End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FcmdScroll0_Click
' ‹@  ”\F‰º½¸Û°Ù(½¸Û°Ù1)ÎŞÀİ‰Ÿ‰º²ÍŞİÄ
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' ---------------------------------------------------------------------------
Private Sub cmdScroll1_Click(Index As Integer)
    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subChangeVScrollBarValue(1, ListScroll(Index%))
    If ListScroll(Index%).Value > gridParamOffLine(Index%).TopRow + (ListScroll(Index%).LargeChange - 1) Then
        gridParamOffLine(Index%).TopRow = gridParamOffLine(Index%).TopRow + 1
    End If
End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FcmdPage0_Click
' ‹@  ”\Fƒy[ƒWup(ƒy[ƒW0)ÎŞÀİ‰Ÿ‰º²ÍŞİÄ
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' ---------------------------------------------------------------------------
Private Sub cmdPage0_Click(Index As Integer)

    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subChangeVScrollBarValuePage(0, gridParamOffLine(Index%), ListScroll(Index%))

End Sub
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FcmdPage1_Click
' ‹@  ”\Fƒy[ƒWdown(ƒy[ƒW1)ÎŞÀİ‰Ÿ‰º²ÍŞİÄ
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' ---------------------------------------------------------------------------
Private Sub cmdPage1_Click(Index As Integer)

    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subChangeVScrollBarValuePage(1, gridParamOffLine(Index%), ListScroll(Index%))
    If gridParamOffLine(Index%).TopRow + ListScroll(Index%).LargeChange > gridParamOffLine(Index%).Rows Then
        gridParamOffLine(Index%).TopRow = gridParamOffLine(Index%).Rows - ListScroll(Index%).LargeChange
    Else
        gridParamOffLine(Index%).TopRow = gridParamOffLine(Index%).TopRow + ListScroll(Index%).LargeChange
    End If

End Sub
'----------------------------------------------------------------------------

'----------------------------------------------------------------------------
' ŠÖ”–¼FcmdTip0_Click
' ‹@  ”\Fæ“ªƒ{ƒ^ƒ“‰Ÿ‰º
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub cmdTip0_Click(Index As Integer)
    ListScroll(Index%).Value = 1
End Sub

'----------------------------------------------------------------------------
' ŠÖ”–¼FcmdTip1_Click
' ‹@  ”\FI’[ƒ{ƒ^ƒ“‰Ÿ‰º
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub cmdTip1_Click(Index As Integer)
    ListScroll(Index%).Value = gridParamOffLine(Index%).Rows - ListScroll(Index%).LargeChange
    gridParamOffLine(Index%).TopRow = gridParamOffLine(Index%).Rows - ListScroll(Index%).LargeChange
End Sub
' ---------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FListScroll_Change
' ‹@  ”\FcƒXƒNƒ[ƒ‹ƒo[•ÏX
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' ---------------------------------------------------------------------------
Private Sub ListScroll_Change(Index As Integer)
    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subVScrollGrid(gridParamOffLine(Index%), ListScroll(Index%))
    If gridParamOffLine(Index%).TopRow > ListScroll(Index%).Value Then
        gridParamOffLine(Index%).TopRow = ListScroll(Index%).Value
    End If
End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FListScroll_Scroll
' ‹@  ”\FcƒXƒNƒ[ƒ‹ƒo[•ÏX
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' ---------------------------------------------------------------------------
Private Sub ListScroll_Scroll(Index As Integer)
    If m_blnNoScroll Then Exit Sub
    Call ListScroll_Change(Index%)
End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridParamOffLine_SelChange
' ‹@  ”\FƒOƒŠƒbƒhƒZƒ‹•ÏX‚ÌƒXƒNƒ[ƒ‹ƒo[“¯Šú
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' ---------------------------------------------------------------------------
Private Sub gridParamOffLine_SelChange(Index As Integer)

    Dim lngRowPos   As Long
    Dim lngIndex    As Long
    Dim lngAns      As Long
    Dim lngRcpType  As Long ' Ú¼Ëßí•Ê”Ô†
    Dim lngTypePos  As Long ' Ú¼Ëßí•Ê”z—ñ”Ô†
    Dim lngRcpNum   As Long
    Dim lngParamTyp As Long
    Dim lngParamNum As Long
    Dim intParamNum As Integer
    Dim intParamId  As Integer
    Dim intFileNum  As Integer
    Dim intCmbPos   As Integer
    Dim intRowNo    As Integer
    Dim intRowTop   As Integer
    Dim strLog      As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "gridParamOffLine_SelChange"
    
    ' Ins 2015/10/08 by Y.Tanabe ***>
    m_blnInput = False
    m_lngCurParType = -1
    ' <***

    ' ƒOƒŠƒbƒhƒZƒ‹•ÏX‚ÌƒXƒNƒ[ƒ‹ƒo[“¯Šú
    m_blnNoScroll = True
    Call P_ScrollbarModule.subGridScrollVScroll(gridParamOffLine(Index%), ListScroll(Index%))
    m_blnNoScroll = False

    ' ParameterÄ•\¦
    If Index% = 0 Then
        ' ¾ÙˆÊ’u‚Ìæ“¾
        lngRowPos& = gridParamOffLine(Index%).Row&
        If lngRowPos& < 1 Or DEFP_PARAMETER_MAX& < lngRowPos& Then
            ' ‘I‘ğ‚³‚ê‚½ƒZƒ‹ˆÊ’u‚ª–³Œø‚ÈÎß¼Ş¼®İ‚¾‚Á‚½
            GoTo ExitSub
        End If
        '
        ' ¾ÙˆÊ’u‚ÌÊß×Ò°ÀÃŞ°À‚ğ¾¯Ä
        m_typParamData = g_typParamData(lngRowPos&)
        
        ' ƒpƒ‰ƒ[ƒ^•\¦
        intRowNo% = gridParamOffLine(1).Row
        intRowTop% = gridParamOffLine(1).TopRow
        Call CmbParamTop_Click
        gridParamOffLine(1).Row = intRowNo%
        gridParamOffLine(1).TopRow = intRowTop%
    End If

ExitSub:
    On Error GoTo 0
Exit Sub
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitSub
End Sub
'-----------------------------------------------------------------------


Private Function zfunDispTeaching(ByVal intFileNo As Integer, ByVal intParamNo As Integer) As Long
    
    Dim pLine         As New StringListClass
    Dim lngItemLp     As Long
    Dim lngItemCount  As Long
    Dim lngValue      As Long
    Dim intCount1     As Integer
    Dim intCount2     As Integer
    Dim strValue      As String
    Dim strName       As String
    Dim strFunction   As String
    Dim strOther      As String
    
    Dim lngFileLp   As Long
    Dim lngFileMax  As Long
    
    Call pLine.Clear
    
    pLine.Delimiter$ = Chr$(9)
    
    If 0 < intFileNo% Then
        ' ’P€–Ú
        lngItemCount = intFileNo + 1
        lngItemLp = intFileNo
    Else
        ' All‘I‘ğ
        lngItemCount = 9
        lngItemLp = 0
    End If
    
    lngItemLp = 1
    For intCount1% = 1 To g_typParamListIndex.typTeachingIndex.intFileMaxCount%
        For intCount2% = CInt(lngItemLp&) To FRM_TEXTLINEMAX%
            With g_typParamListText.typTeachingText(intCount1%, intCount2%)
        
                If 0 < Len(Trim$(.strNo$)) And .strAt$ <> "@" Then
                    
                    lngValue& = fncGetMelsecData_DWord(.intSetLAddr%)
                    If .intDigit% = 0 Then
                        strValue$ = CStr(lngValue&)
                    Else
                        strValue$ = Trim$(CStr(lngValue& \ (10 ^ .intDigit%))) & "." & Right$(String$(.intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ .intDigit%))), .intDigit%)
                    End If
                    
                        ' English
                        strName$ = .strNameTextE$
                        strFunction$ = .strFunctionTextE$
                        strOther$ = .strOtherTextE$
                    
                    Call pLine.Add&(Right$("0000" & CStr(.intSetLAddr%), 4))
                    Call pLine.Add&(.strNo$)
                    Call pLine.Add&(strName$)
                    Call pLine.Add&(strFunction$)
                    Call pLine.Add&(strOther$)
                    Call pLine.Add&(.strUnit$)
                    Call pLine.Add&(strValue$)
                    Call pLine.Add&(CStr(.lngMin&))
                    Call pLine.Add&(CStr(.lngMax&))
                    Call pLine.Add&(CStr(.intEdit%))
                    Call pLine.Add&(CStr(.intDigit%))
                    Call pLine.Add&("")
                    Call pLine.Add&(CStr(.intShow%))
                    Call pLine.Add&(CStr(.lngItemNo&))
                    Call pLine.Add&("")
                    
                    gridParamOffLine(1).AddItem pLine.CommaText$
                    
    
                    ' ƒOƒŠƒbƒh‚Ì‚‚³‚ğ‚Q”{‚É‚·‚é
                    gridParamOffLine(1).RowHeight&(gridParamOffLine(1).Rows& - 1) = gridParamOffLine(1).RowHeight&(gridParamOffLine(1).Rows& - 1) * 2
    
                    ' Set•ÏX•s‰Â‘®«”»’è
                    If .intEdit% = 1 Then
                        '
                        gridParamOffLine(1).Cell(flexcpFontBold, gridParamOffLine(1).Rows& - 1, GRID_SETVALCOL%) = False                  ' Set’l•ÏX•s‰Â(ƒtƒHƒ“ƒg•W€)
                        ' 1sF‚ğ•t‚¯‚é
                        gridParamOffLine(1).Cell(flexcpForeColor, gridParamOffLine(1).Rows& - 1, 0, gridParamOffLine(1).Rows& - 1, GRID_SETVALCOL%) = &HFF    ' Set’l•ÏX•s‰Â(•¶šF•ÏX)
    
                    End If
                    '
                    ' 1sF‚ğ•ÏX‚·‚éAManual‚Ì‚İ•ÏX‰Â”\€–Ú‚Ì•\¦F‚Ì•ÏX
                    If .intEdit% = 0 Then
    
                        gridParamOffLine(1).Cell(flexcpFontBold, gridParamOffLine(1).Rows& - 1, GRID_SETVALCOL%) = True                       ' Set’l•ÏX‰Â(ƒtƒHƒ“ƒg•W€)
                        gridParamOffLine(1).Cell(flexcpForeColor, gridParamOffLine(1).Rows& - 1, 0, gridParamOffLine(1).Rows& - 1, GRID_SETVALCOL%) = vbCyan       ' Set’l•ÏX‰Â(•¶šF•ÏX)
                    End If
                    ' •\¦‘®«”»’è
                    If .intShow% = 1 Then
                        '
                        gridParamOffLine(1).RowHidden(gridParamOffLine(1).Rows& - 1) = True                          ' ’Êí•\¦‚µ‚È‚¢
                        '
                    End If
                        '
                End If
        
            End With
        Next intCount2%
    Next intCount1%
    
    Call pLine.Add&("")
    
    If 0 < intFileNo% Then
        ' ’P€–Ú•\¦
        
    Else
        ' ‘S•\¦
        
    End If
    
    
End Function

' ---------------------------------------------------------------------------
' ŠÖ”–¼FfncConvRcpType2RcpIndex
' ‹@  ”\FÚ¼Ëßí•Ê”Ô†‚ğÚ¼Ëß”z—ñ”Ô†‚É•ÏŠ·‚·‚é
' ˆø  ”FInteger : Ú¼Ëß‚Ìí•Ê”Ô†
' @  @FInteger : Ú¼Ëß\‘¢‘Ì‚Ì”z—ñ”Ô†
' –ß‚è’lF³í:0, ´×°:n
' ---------------------------------------------------------------------------
Private Function fncConvRcpType2RcpIndex(ByVal intRcpType As Integer, _
                                         ByVal intListIndex As Integer) As Integer

    Dim intRet  As Integer
    Dim intMax  As Integer
    Dim intLp1  As Integer
    Dim intPos  As Integer
    
    intRet% = 0
    
    intPos% = 0
    intMax% = m_typRecipeListIndex.intFileMaxCount%
    For intLp1% = 1 To intMax%
        If m_typRecipeListIndex.intTypeNo%(intLp1%) = intRcpType% Then
            intPos = intPos + 1
            If intPos = intListIndex% Then
                intRet% = intLp1%
                Exit For
            End If
        End If
    Next intLp1%
    
    fncConvRcpType2RcpIndex% = intRet%

End Function

' ƒŒƒVƒs”Ô†¨ƒŒƒVƒsí•Ê”Ô†•ÏŠ·
' ---------------------------------------------------------------------------
' ŠÖ”–¼FRecipeNumGetByRowPos
' ‹@  ”\FÚ¼Ëß”z—ñ”Ô†‚ğÚ¼Ëßí•Ê”Ô†‚É•ÏŠ·‚·‚é
' ˆø  ”FLong : Ú¼Ëß‚Ìí•Ê”Ô†
' @  @FLong : Ú¼Ëß\‘¢‘Ì‚Ì”z—ñ”Ô†
' –ß‚è’lF³í:0, ´×°:n
' ---------------------------------------------------------------------------
Private Function RecipeNumGetByRowPos(ByVal lngRowPos As Long, _
                                      ByRef lngRcpNum As Long) As Long
    
    Dim lngRet  As Long
    Dim lngAdj  As Long
    Dim strLog  As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "RecipeNumGetByRowPos: "
    lngRet& = -1
    
    lngAdj& = 0
    If 0 < Me.CmbParamType.ListIndex Then
        ' Ú¼ËßÀ²Ìß‚ªALLˆÈŠO
        If 1 < m_lngCurParType& Then
            lngAdj& = (m_lngCurParType& - 1) * DEFP_RECIPE_MAX%
        End If
    End If
    ' ‘S•\¦‚Ì‚Ís”Ô†=Ú¼Ëß”Ô†
    lngRcpNum& = lngAdj& + lngRowPos&
    
    lngRet& = 0
    
ExitFunc:
    On Error GoTo 0
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], Ans:[ & lngans& & ], Row:[ & lngRow& & ]", True)
    End If
    RecipeNumGetByRowPos& = lngRet&
Exit Function
'
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

' ---------------------------------------------------------------------------
' ŠÖ”–¼FfncConvRowPos2RcpIndex
' ‹@  ”\FƒŒƒVƒsí•Ê‘I‘ğƒRƒ“ƒ{‚ÌXV
' ˆø  ”FInteger : ‘I‘ğ‚³‚ê‚éCmbParamTop‚Ì²İÃŞ¯¸½”Ô†
' –ß‚è’lF³í:0, ´×°:n
' ---------------------------------------------------------------------------
Private Function subUpdateCmbParamTop(Optional ByVal intIndex As Integer = -1) As Long
    
    Dim intLp1  As Integer
    Dim lngRet  As Long
    Dim intPos  As Integer
    Dim intNum  As Integer
    Dim strLog  As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "subUpdateCmbParamTop"
    
    lngRet = -1
    
    'ƒŒƒVƒs‘I‘ğƒvƒ‹ƒ_ƒEƒ“ƒƒjƒ…[ì¬
    CmbParamTop.Clear
    For intLp1% = 1 To m_typRecipeListIndex.intFileMaxCount%
        If Len(Trim$(m_typRecipeListIndex.strFileNames$(intLp1%))) > 0 Then
            If m_typRecipeListIndex.intTypeNo%(intLp1%) = m_lngCurParType& Then
                ' ƒŒƒVƒsƒ^ƒCƒv‚ªˆê’v‚·‚é‚à‚Ì‚¾‚¯‚ğ•\¦
                Me.CmbParamTop.AddItem Left$(Trim$(m_typRecipeListIndex.strAreaType$(intLp1%)) & Space$(20), 20)
            End If
        End If
    Next intLp1%
    
    ' æ“ª€–Úİ’è
    intPos% = CmbParamTop.ListIndex%
    If -1 < intIndex% Or intPos% < 0 Then
        ' •\¦ˆÊ’u‚Ìw’è‚ª‚ ‚Á‚½‚©,Ø½Ä²İÃŞ¯¸½‚ª–¢‘I‘ğ‚¾‚Á‚½
        intNum% = Me.CmbParamTop.ListCount%
        If intNum% <= intIndex% Or intPos% < 0 Then
            ' ”ÍˆÍŠO‚É‚È‚Á‚½ê‡‚ÍListIndex:0‚ğ¾¯Ä
            intIndex% = 0
        End If
        If 0 < intNum% And intIndex% < intNum% Then
            ' •\¦ˆÊ’uƒZƒbƒg(intIndex% ‚ª ListIndex“à‚Ì—LŒø”ÍˆÍ‚É‚ ‚Á‚½)
            Me.CmbParamTop.ListIndex% = intIndex%
        End If
    End If
    
    lngRet& = 0
    
ExitFunc:
    On Error GoTo 0
    subUpdateCmbParamTop = lngRet&
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzsubErrLog
' ‹@  ”\FÓ¼Ş­°Ùê—p´×°Û¸Ş×¯Êß°ŠÖ”
' ˆø  ”FString  : Û¸Ş•¶š—ñ(Ó¼Ş­°Ù–¼)
' @  @FBoolean : ´×°—pÌ×¸Ş
' ---------------------------------------------------------------------------
Private Sub zsubErrLog(ByVal strModName As String, _
                       ByVal lngErrNum As Long, _
                       ByVal strErrSrc As String, _
                       ByVal strErrDesc As String)

    Dim strLog  As String
    
    If strModName$ = "" Then Exit Sub          ' ‘ÎÛÃŞ°À–³‚µ
    
    strLog$ = strModName$ & ": Error Occured "
    
    Call GS_LogError("frmParamEdit." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzsubLog
' ‹@  ”\FÓ¼Ş­°Ùê—pÛ¸Ş×¯Êß°ŠÖ”
' ˆø  ”FString  : Û¸Ş•¶š—ñ(Ó¼Ş­°Ù–¼)
' @  @FString  : Û¸Ş•¶š—ñ(Ú×)
' @  @FBoolean : ´×°—pÌ×¸Ş
' ---------------------------------------------------------------------------
Private Sub zsubLog(ByVal strModName As String, _
                    Optional ByVal strDesc As String = "", _
                    Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' ‘ÎÛÃŞ°À–³‚µ
    
    If blnErr Then
        strFail$ = ": ProcessFail "
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    Call GS_LogEvt("frmParamEdit." & strLog$, blnErr)
    
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzsubDispDialog
' ‹@  ”\FŠm”FÀŞ²±Û¸Ş‚ğ•\¦‚·‚é
' ˆø  ”FenumDlgFuncNum  : Šm”FÀŞ²±Û¸Ş‹@”\”Ô†
' ---------------------------------------------------------------------------
Private Sub zsubDispDialog(ByVal enmFuncNum As enumDlgFuncNum)
    
    Dim Lp1         As Integer
    Dim intMax      As Integer
    Dim strCaption  As String
    Dim strMsg      As String
    
    ' Šm”Fƒ_ƒCƒA?ƒO•\¦‘O‚Éƒ`ƒFƒbƒN‚ğs‚¤
    Select Case enmFuncNum
    
        Case enumDlgFuncNum.edfn_Delete
        
            ' RecipeID‚ª—LŒø‚©‚Ç‚¤‚©”»’è‚ğs‚¤
            If gridParamOffLine(0).TextMatrix(gridParamOffLine(0).Row&, 1) = "" Then
                strMsg$ = "There is not data."
                Call frmMsgBox.ShowMessageBox("Delete Failure", strMsg$, 5000)
                Exit Sub
            End If
            
            ' ?H?‚©‚Ç‚¤‚©”»’è‚ğs‚¤
            intMax% = g_typSystemParam.typWaferMax.intPortCount%

            For Lp1% = 1 To intMax%

                If fncGetProStart(Lp1%) = True Then
                    strMsg$ = "Under processing, it isn't possible to delete."
                    Call frmMsgBox.ShowMessageBox("Delete Failure", strMsg$, 5000)
                    Exit Sub
                End If

            Next Lp1%
            
        Case enumDlgFuncNum.edfn_Save
            intMax% = g_typSystemParam.typWaferMax.intPortCount%

'            For Lp1% = 1 To intMax%
            For Lp1% = 1 To (intMax% - 2) ' 20231214 allen modify

                If fncGetProStart(Lp1%) = True Then
                    strMsg$ = "Under processing, it isn't possible to change."
                    Call frmMsgBox.ShowMessageBox("Save Failure", strMsg$, 5000)
                    Exit Sub
                End If
            
            Next Lp1%
            
    End Select
    
    Select Case enmFuncNum
    
        Case enumDlgFuncNum.edfn_Delete

            strCaption$ = "Confirmation of the parameter delete"
            strMsg$ = "Selected recipe will be deleted." & vbCrLf & "Do you continue parameter DELETE operation?"

        Case enumDlgFuncNum.edfn_Save

            strCaption$ = "Confirmation of the parameter save"
            strMsg$ = "Selected parameter will be changed." & vbCrLf & "Do you continue parameter SAVE operation?"
            
        Case Else
            m_enmFuncNum = enumDlgFuncNum.edfn_Void
    
    End Select
    
    m_enmFuncNum = enmFuncNum
    
    Me.Enabled = False
    Call m_frmMsgDialog.ShowMessageDialog(strCaption$, strMsg$, eDialogRet.eRetCancel, eButtonType.eBtnOKCancel, Me)
        
End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼Fm_frmMsgDialog_ResponseSet
' ‹@  ”\FŠm”FÀŞ²±Û¸Ş‰“šˆ—‚ğs‚¤
' ˆø  ”FInteger  : ‰“šŒ‹‰Ê”Ô† (eDialogRetŒ^)
' ---------------------------------------------------------------------------
Private Sub m_frmMsgDialog_ResponseSet(ByVal intResNo As Integer)
    
    If intResNo = eDialogRet.eRetOK Then
        ' Dialog‚ÅOK‚ª‘I‘ğ‚³‚ê‚½
        Select Case m_enmFuncNum
            Case enumDlgFuncNum.edfn_Delete
                ' •Ï”“àƒNƒŠƒA
                Call subParameterTableDelete
                
            Case enumDlgFuncNum.edfn_Save
                ' ƒZ[ƒuˆ—
                Call subSaveFunction
                
        End Select
        
    End If
    
    ' ’l‚ÌØ¾¯Ä
    m_enmFuncNum = enumDlgFuncNum.edfn_Void
    ' ƒƒbƒZ[ƒWƒ_ƒCƒAƒƒO‚ğ•Â‚¶‚é
    Call m_frmMsgDialog.HideMessageDialog
    
    Me.Enabled = True
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ŠÖ”–¼FParameterDataRefresh
' ‹@  ”\Fƒpƒ‰ƒ[ƒ^ƒf[ƒ^XV
' ˆø  ”F‚È‚µ
' ì@¬F2009/11/25 K.Okutani(YPE)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ParameterDataRefresh()

    Dim strDate     As String
    Dim strTime     As String

    If m_blnCopy = True Then
        Exit Sub
    End If
    
    ' Ins. 2015/10/08 by Y.Tanabe ***>
    If m_blnInput Or m_blnEditMode Then
        Exit Sub
    End If
    ' <***

    m_typParamData = g_typParamData(gridParamOffLine(0).Row&)

    Me.lblDate.Caption = ""
    If m_typParamData.strParamEntDate <> "" Then
            strDate$ = CDate(Format$(Left$(m_typParamData.strParamEntDate, 8), "@@@@/@@/@@"))
            strTime$ = Format$(Right$(m_typParamData.strParamEntDate, 6), "@@:@@:@@")
        If IsDate(strDate$) Then
                Me.lblDate.Caption = "Last Update: " & Format$(strDate$, "mm/dd/yyyy") & Space$(1) _
                                    & Format$(strTime$, "hh:nn:ss AM/PM")
        End If
    End If

End Sub

Private Sub subScrollDisEnable(ByVal intNo As Integer)

    cmdTip0(intNo).Enabled = False
    cmdTip1(intNo).Enabled = False
    cmdPage0(intNo).Enabled = False
    cmdPage1(intNo).Enabled = False
    cmdScroll0(intNo).Enabled = False
    cmdScroll1(intNo).Enabled = False

End Sub

' Ins. 2015/10/08 by Y.Tanabe ***>
Private Sub subSetGridEditData(ByVal lngBeforeParamType As Long, ByVal lngSelectParamType As Long)

    ' Grid‚©‚çˆê•Ï”‚ÖƒRƒs[
    Call subCopyGridData(lngBeforeParamType, True)
    
    ' Del. 2015/11/17 by Y.Tanabe ***>
    '' ˆê•Ï”‚©‚çGrid‚ÖƒRƒs[
    'Call subCopyGridData(lngSelectParamType, False)
    ' <***

End Sub

Private Sub subCopyGridData(ByVal lngParamType As Long, ByVal blnFromGrid As Boolean)

    Dim Lp1             As Integer
    Dim Lp2             As Integer
    Dim intFileMax      As Integer
    Dim intLineMax      As Integer
    Dim strData         As String
    
    If Not m_blnEditMode Then
        Exit Sub
    End If

    Select Case m_lngCurParType
    Case 0 ' Ã¨°Áİ¸ŞÃŞ°À
        intFileMax% = g_typParamListIndex.typTeachingIndex.intFileMaxCount%
        For Lp1% = 1 To intFileMax%
        
            For Lp2% = 1 To FRM_TEXTLINEMAX%
                If g_typParamListText.typTeachingText(Lp1%, Lp2%).strNo$ = "" Then
                    Exit For
                End If
                If g_typParamListText.typTeachingText(Lp1%, Lp2%).strAt$ <> "@" Then
                    If blnFromGrid Then
                        strData$ = gridParamOffLine(1).Cell(flexcpText&, Lp1%, enumTeachingGridCol.etg_strSetVal)
                        m_typParamData.strTeachingData(Lp1%, Lp2%) = strData$
                    Else
                        strData$ = m_typParamData.strTeachingData(Lp1%, Lp2%)
                        gridParamOffLine(1).Cell(flexcpText&, Lp1%, enumTeachingGridCol.etg_strSetVal) = strData$
                    End If
                End If
            Next Lp2%
            
        Next Lp1%
    
    Case 1 ' Ó°ÄŞÃŞ°À
        intFileMax% = g_typParamListIndex.typParameterIndex.intFileMaxCount%
        For Lp1% = 1 To intFileMax%
        
            For Lp2% = 1 To FRM_TEXTLINEMAX%
                If g_typParamListText.typParameterText(Lp1%, Lp2%).strNo$ = "" Then
                    Exit For
                End If
                If g_typParamListText.typParameterText(Lp1%, Lp2%).strAt$ <> "@" Then
                    If blnFromGrid Then
                        strData$ = gridParamOffLine(1).Cell(flexcpText&, Lp1%, enumTeachingGridCol.etg_strSetVal)
                        m_typParamData.strModeData(Lp1%, Lp2%) = strData$
                    Else
                        strData$ = m_typParamData.strModeData(Lp1%, Lp2%)
                        gridParamOffLine(1).Cell(flexcpText&, Lp1%, enumTeachingGridCol.etg_strSetVal) = strData$
                    End If
                End If
            Next Lp2%
            
        Next Lp1%
    
    Case 2 ' À²Ï°ÃŞ°À
        intFileMax% = g_typParamListIndex.typTimerIndex.intFileMaxCount%
        For Lp1% = 1 To intFileMax%
        
            For Lp2% = 1 To FRM_TEXTLINEMAX%
                If g_typParamListText.typTimerText(Lp1%, Lp2%).strNo$ = "" Then
                    Exit For
                End If
                If g_typParamListText.typTimerText(Lp1%, Lp2%).strAt$ <> "@" Then
                    If blnFromGrid Then
                        strData$ = gridParamOffLine(1).Cell(flexcpText&, Lp1%, enumTeachingGridCol.etg_strSetVal)
                        m_typParamData.strTimerData(Lp1%, Lp2%) = strData$
                    Else
                        strData$ = m_typParamData.strTimerData(Lp1%, Lp2%)
                        gridParamOffLine(1).Cell(flexcpText&, Lp1%, enumTeachingGridCol.etg_strSetVal) = strData$
                    End If
                End If
            Next Lp2%
            
        Next Lp1%
        
    End Select

End Sub
' <***
