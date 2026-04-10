VERSION 5.00
Object = "{D76D7128-4A96-11D3-BD95-D296DC2DD072}#1.0#0"; "vsflex7.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmOperationlog 
   BorderStyle     =   1  '≥ÊΩu©T©w
   Caption         =   "OPERATION LOG"
   ClientHeight    =   10455
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   14775
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Courier New"
      Size            =   15.75
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   Picture         =   "frmOperationlog.frx":0000
   ScaleHeight     =   10455
   ScaleWidth      =   14775
   Begin MSComCtl2.MonthView mthView 
      Height          =   3960
      Left            =   4530
      TabIndex        =   22
      Top             =   2400
      Visible         =   0   'False
      Width           =   4875
      _ExtentX        =   8599
      _ExtentY        =   6985
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   255
      BorderStyle     =   1
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      StartOfWeek     =   112394241
      TitleBackColor  =   16777215
      CurrentDate     =   38805
   End
   Begin VB.CommandButton cmdHScroll 
      Caption         =   "?"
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
      Left            =   8880
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   32
      Top             =   9900
      Width           =   555
   End
   Begin VB.CommandButton cmdHScroll 
      Caption         =   "?"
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
      Left            =   60
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   31
      Top             =   9900
      Width           =   555
   End
   Begin VB.HScrollBar barHSlide 
      Height          =   555
      Left            =   360
      TabIndex        =   33
      TabStop         =   0   'False
      Top             =   9900
      Width           =   8775
   End
   Begin Threed.SSPanel Dummy 
      Height          =   555
      Left            =   14160
      TabIndex        =   30
      Top             =   9900
      Width           =   555
      _Version        =   65536
      _ExtentX        =   979
      _ExtentY        =   979
      _StockProps     =   15
      ForeColor       =   -2147483640
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   13.5
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   2
      BorderWidth     =   1
      BevelInner      =   1
   End
   Begin VB.CommandButton cmdScroll 
      Caption         =   "Å»"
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
      Left            =   14160
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   29
      Top             =   3600
      Width           =   555
   End
   Begin VB.CommandButton cmdScroll 
      Caption         =   "Å…"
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
      Left            =   14160
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   28
      Top             =   9360
      Width           =   555
   End
   Begin VB.Frame fraSearchCondition 
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   14.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2940
      Left            =   60
      TabIndex        =   2
      Top             =   915
      Width           =   14685
      Begin VB.PictureBox picFontSize 
         BeginProperty Font 
            Name            =   "Courier"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   13500
         ScaleHeight     =   375
         ScaleWidth      =   735
         TabIndex        =   34
         Top             =   960
         Visible         =   0   'False
         Width           =   795
      End
      Begin VB.TextBox txtSearchItem 
         Height          =   435
         Index           =   4
         Left            =   3870
         MaxLength       =   51
         TabIndex        =   26
         Text            =   "12345678901234567890123456789012345678901234567890"
         Top             =   2430
         Width           =   8460
      End
      Begin VB.TextBox txtSearchItem 
         Height          =   435
         Index           =   3
         Left            =   3870
         MaxLength       =   51
         TabIndex        =   25
         Text            =   "12345678901234567890123456789012345678901234567890"
         Top             =   1950
         Width           =   8460
      End
      Begin VB.TextBox txtSearchItem 
         Height          =   435
         Index           =   2
         Left            =   3870
         MaxLength       =   51
         TabIndex        =   24
         Text            =   "12345678901234567890123456789012345678901234567890"
         Top             =   1470
         Width           =   8460
      End
      Begin VB.ComboBox cmbHour 
         Height          =   465
         Index           =   0
         Left            =   7380
         Style           =   2  '≥ÊØ¬§U©‘¶°
         TabIndex        =   13
         Top             =   270
         Width           =   885
      End
      Begin VB.ComboBox cmbHour 
         Height          =   465
         Index           =   1
         Left            =   7380
         Style           =   2  '≥ÊØ¬§U©‘¶°
         TabIndex        =   12
         Top             =   870
         Width           =   885
      End
      Begin Threed.SSCommand cmdSearch 
         Height          =   375
         Left            =   13350
         TabIndex        =   3
         Top             =   2175
         Width           =   1215
         _Version        =   65536
         _ExtentX        =   2143
         _ExtentY        =   661
         _StockProps     =   78
         Caption         =   "SEARCH(&S)"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   4
      End
      Begin Threed.SSCommand cmdCSV 
         Height          =   375
         Left            =   13350
         TabIndex        =   10
         Top             =   1800
         Width           =   1215
         _Version        =   65536
         _ExtentX        =   2143
         _ExtentY        =   661
         _StockProps     =   78
         Caption         =   "CSV(&C)"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   4
      End
      Begin Threed.SSCommand cmdCMD 
         Height          =   585
         Index           =   0
         Left            =   6150
         TabIndex        =   14
         Top             =   210
         Width           =   1155
         _Version        =   65536
         _ExtentX        =   2037
         _ExtentY        =   1032
         _StockProps     =   78
         ForeColor       =   -2147483640
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "frmOperationlog.frx":0C42
      End
      Begin Threed.SSCommand cmdCMD 
         Height          =   585
         Index           =   2
         Left            =   6150
         TabIndex        =   15
         Top             =   780
         Width           =   1155
         _Version        =   65536
         _ExtentX        =   2037
         _ExtentY        =   1032
         _StockProps     =   78
         ForeColor       =   -2147483640
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "frmOperationlog.frx":1894
      End
      Begin Threed.SSCommand cmdCMD 
         Height          =   585
         Index           =   1
         Left            =   8340
         TabIndex        =   16
         Top             =   210
         Width           =   1035
         _Version        =   65536
         _ExtentX        =   1826
         _ExtentY        =   1032
         _StockProps     =   78
         Caption         =   "Cls"
         ForeColor       =   -2147483640
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSCommand cmdCMD 
         Height          =   585
         Index           =   3
         Left            =   8340
         TabIndex        =   17
         Top             =   780
         Width           =   1035
         _Version        =   65536
         _ExtentX        =   1826
         _ExtentY        =   1032
         _StockProps     =   78
         Caption         =   "Cls"
         ForeColor       =   -2147483640
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label lblOpTitle 
         Alignment       =   2  '∏m§§πÔªÙ
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '≥ÊΩu©T©w
         Caption         =   "Operation Log"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   20.25
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   9960
         TabIndex        =   27
         Top             =   300
         Width           =   4575
      End
      Begin VB.Label lblSearchCondition 
         Alignment       =   1  'æa•kπÔªÙ
         AutoSize        =   -1  'True
         Caption         =   " Search Condition "
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   14.25
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   10860
         TabIndex        =   23
         Top             =   0
         Width           =   2970
      End
      Begin VB.Label lblDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "yyyy-mm-dd"
         Height          =   345
         Index           =   0
         Left            =   3990
         TabIndex        =   20
         Top             =   300
         Width           =   1950
      End
      Begin VB.Label lblDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "yyyy-mm-dd"
         Height          =   345
         Index           =   1
         Left            =   4020
         TabIndex        =   18
         Top             =   930
         Width           =   2010
      End
      Begin VB.Label lblSearchItem 
         Alignment       =   1  'æa•kπÔªÙ
         BackColor       =   &H0080FF80&
         BorderStyle     =   1  '≥ÊΩu©T©w
         Caption         =   "Alarm Text :"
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
         Index           =   4
         Left            =   120
         TabIndex        =   9
         Top             =   2430
         Width           =   3735
      End
      Begin VB.Label lblSearchItem 
         Alignment       =   1  'æa•kπÔªÙ
         BackColor       =   &H0080FF80&
         BorderStyle     =   1  '≥ÊΩu©T©w
         Caption         =   "Alarm Text :"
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
         Index           =   3
         Left            =   120
         TabIndex        =   8
         Top             =   1950
         Width           =   3735
      End
      Begin VB.Label lblSearchItem 
         Alignment       =   1  'æa•kπÔªÙ
         BackColor       =   &H0080FF80&
         BorderStyle     =   1  '≥ÊΩu©T©w
         Caption         =   "Alarm Text :"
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
         Left            =   120
         TabIndex        =   7
         Top             =   1470
         Width           =   3735
      End
      Begin VB.Label lblSearchItem 
         Alignment       =   1  'æa•kπÔªÙ
         BackColor       =   &H0080FF80&
         BorderStyle     =   1  '≥ÊΩu©T©w
         Caption         =   "Search End   Time :"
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
         Left            =   120
         TabIndex        =   5
         Top             =   870
         Width           =   3735
      End
      Begin VB.Label lblSearchItem 
         Alignment       =   1  'æa•kπÔªÙ
         BackColor       =   &H0080FF80&
         BorderStyle     =   1  '≥ÊΩu©T©w
         Caption         =   "Search Start Time :"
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
         Left            =   120
         TabIndex        =   4
         Top             =   270
         Width           =   3735
      End
      Begin VB.Label lblPanel 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '≥ÊΩu©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Index           =   2
         Left            =   3870
         TabIndex        =   19
         Top             =   870
         Width           =   2175
      End
      Begin VB.Label lblPanel 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '≥ÊΩu©T©w
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Index           =   0
         Left            =   3870
         TabIndex        =   21
         Top             =   270
         Width           =   2175
      End
   End
   Begin VB.VScrollBar barSlide 
      Height          =   6050
      Left            =   14190
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   3855
      Width           =   555
   End
   Begin Threed.SSCommand cmdExit 
      Height          =   375
      Left            =   13470
      TabIndex        =   0
      Top             =   9960
      Width           =   1215
      _Version        =   65536
      _ExtentX        =   2143
      _ExtentY        =   661
      _StockProps     =   78
      Caption         =   "EXIT(&X)"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Font3D          =   4
   End
   Begin VSFlex7Ctl.VSFlexGrid vfgListView 
      Height          =   6045
      Left            =   75
      TabIndex        =   6
      Top             =   3855
      Width           =   14115
      _cx             =   24897
      _cy             =   10663
      _ConvInfo       =   1
      Appearance      =   1
      BorderStyle     =   1
      Enabled         =   -1  'True
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MousePointer    =   0
      BackColor       =   4194304
      ForeColor       =   8454143
      BackColorFixed  =   12632256
      ForeColorFixed  =   0
      BackColorSel    =   16744576
      ForeColorSel    =   -2147483634
      BackColorBkg    =   12648447
      BackColorAlternate=   8388608
      GridColor       =   -2147483633
      GridColorFixed  =   0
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
      Rows            =   1
      Cols            =   4
      FixedRows       =   1
      FixedCols       =   0
      RowHeightMin    =   0
      RowHeightMax    =   0
      ColWidthMin     =   0
      ColWidthMax     =   0
      ExtendLastCol   =   0   'False
      FormatString    =   ""
      ScrollTrack     =   -1  'True
      ScrollBars      =   3
      ScrollTips      =   -1  'True
      MergeCells      =   0
      MergeCompare    =   0
      AutoResize      =   -1  'True
      AutoSizeMode    =   0
      AutoSearch      =   0
      AutoSearchDelay =   2
      MultiTotals     =   0   'False
      SubtotalPosition=   1
      OutlineBar      =   0
      OutlineCol      =   0
      Ellipsis        =   0
      ExplorerBar     =   1
      PicturesOver    =   0   'False
      FillStyle       =   0
      RightToLeft     =   0   'False
      PictureType     =   0
      TabBehavior     =   0
      OwnerDraw       =   0
      Editable        =   0
      ShowComboButton =   0
      WordWrap        =   0   'False
      TextStyle       =   0
      TextStyleFixed  =   0
      OleDragMode     =   0
      OleDropMode     =   0
      DataMode        =   0
      VirtualData     =   -1  'True
      DataMember      =   ""
      ComboSearch     =   3
      AutoSizeMouse   =   -1  'True
      FrozenRows      =   0
      FrozenCols      =   0
      AllowUserFreezing=   0
      BackColorFrozen =   0
      ForeColorFrozen =   0
      WallPaperAlignment=   9
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  'πÔªÙ™Ì≥Ê§W§Ë
      Height          =   630
      Left            =   0
      TabIndex        =   11
      Top             =   0
      Width           =   14775
      _ExtentX        =   26061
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
Attribute VB_Name = "frmOperationlog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'       frmOperationlog     frmOperationlog.frm
'
'           Operation Logï\é¶Form
'
' =============================================================================
Option Explicit
' =============================================================================
'   ç\ë¢ëÃêÈåæ
' =============================================================================

' =============================================================================
'   íËêîêÈåæ
' =============================================================================
Private Const MDEF_SAERCH_ANY_FLAG      As Boolean = True
' =============================================================================
'   ïœêîêÈåæ
' =============================================================================
Private m_lngDispLineMax                As Long
'
Private m_intReadDirCount               As Integer
Private m_lngReadDetailCount            As Long
Private m_lngGridWidth                  As Long
'
Private m_strReadDir()                  As String
Private m_strDetail()                   As String
'
Private WithEvents m_frmCSVSelect       As frmCSVSelect
Attribute m_frmCSVSelect.VB_VarHelpID = -1
Private m_intCFlag                      As Integer  ' ÉJÉåÉìÉ_Ç™ï\é¶Ç≥ÇÍÇƒÇ¢ÇÈÇ©ÇÃÉtÉâÉO
                                                    ' 0.ÉJÉåÉìÉ_Ç™ï¬Ç∂ÇƒÇ¢ÇÈèÛë‘
                                                    ' 1.Start TimeÇÃÉJÉåÉìÉ_Ç™äJÇ¢ÇƒÇ¢ÇÈèÛë‘
                                                    ' 2.End   TimeÇÃÉJÉåÉìÉ_Ç™äJÇ¢ÇƒÇ¢ÇÈèÛë‘
'------------------------------------------------------------------------------

' èâä˙âªèàóù
Private Sub Form_Load()
    Dim blnRet      As Boolean
    Dim intLp1      As Integer
    Dim intMin      As Integer
    Dim intMax      As Integer
    Dim strDate     As String
    Dim strBefDate  As String
    '
    Set m_frmCSVSelect = New frmCSVSelect
    ' ÉcÅ[?ÉoÅ[ÇÃÉ{É^??ÇË?Çƒ
    Dim lngArrayIndex()     As Long
    Dim strArrayTag()       As String
    '
    ReDim lngArrayIndex&(4)
    ReDim strArrayTag$(4)
    '
    lngArrayIndex&(0) = eTBR_Separator
    lngArrayIndex&(1) = eTBR_ExitSub
    lngArrayIndex&(2) = eTBR_Separator
    lngArrayIndex&(3) = eTBR_CSV
    lngArrayIndex&(4) = eTBR_Search
    '
    ' ÉcÅ[?ÉoÅ[?ä˙âª
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&, strArrayTag$)

    ' ïsóvÉR?Ég?Å[?ÇÃîÒï\é¶
    If SYS_TOUCH_PANEL_ENABLED Then
        Call subChangeVisibleMenu(False)
    End If

    '
    Call subClearCalender(0)
    Call subSetCombo
    '
    Me.Top = 0
    Me.Left = 0
    '
    Call subSearchClear
    '
    vfgListView.ColWidth(0) = (picFontSize.TextWidth("W") * 19)
    vfgListView.ColWidth(1) = (picFontSize.TextWidth("W") * 15)
    vfgListView.ColWidth(2) = (picFontSize.TextWidth("W") * 25)
    vfgListView.ColWidth(3) = (picFontSize.TextWidth("W") * 50)
    '
    vfgListView.SelectionMode = flexSelectionByRow
    vfgListView.AllowSelection = False
    '
    intMin% = 2
    intMax% = lblSearchItem.UBound

    '
    For intLp1% = intMin% To intMax%
        txtSearchItem(intLp1%).Text = vbNullString$
    Next intLp1%

    '

    ' âpåÍ
    Me.Caption = UCase$("Operation Log")
    lblOpTitle.Caption = UCase$("Operation Log")
    '
    lblSearchCondition.Caption = " Search Condition "
    cmdSearch.Caption = "SEARCH(&S)"
    cmdExit.Caption = "EXIT(&X)"
    '
    lblSearchItem(0).Caption = "Search Start Time :"
    lblSearchItem(1).Caption = "Search End   Time :"
    lblSearchItem(2).Caption = "Account Text :"
    lblSearchItem(3).Caption = "Function Text :"
    lblSearchItem(4).Caption = "Operation Text :"
    '
    vfgListView.TextMatrix(0, 0) = "Generating Time"
    vfgListView.TextMatrix(0, 1) = "Account"
    vfgListView.TextMatrix(0, 2) = "Function"
    vfgListView.TextMatrix(0, 3) = "Operation"
    '
    cmdCMD(0).Caption = vbNullString$
    cmdCMD(1).Caption = vbNullString$
    cmdCMD(2).Caption = vbNullString$
    cmdCMD(3).Caption = vbNullString$

    ' É{É^?Ç…BMPÇì«Ç›?Ç‹Ç∑
    cmdCMD(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Calender).strFileName)
    cmdCMD(2).Picture = LoadPicture(ToolBerBmpData(eTBR_Calender).strFileName)
    cmdCMD(1).Picture = LoadPicture(ToolBerBmpData(eTBR_Clear).strFileName)
    cmdCMD(3).Picture = LoadPicture(ToolBerBmpData(eTBR_Clear).strFileName)
    cmdCMD(0).ToolTipText = ToolBerBmpData(eTBR_Calender).strText$
    cmdCMD(2).ToolTipText = ToolBerBmpData(eTBR_Calender).strText$
    cmdCMD(1).ToolTipText = ToolBerBmpData(eTBR_Clear).strText$
    cmdCMD(3).ToolTipText = ToolBerBmpData(eTBR_Clear).strText$
    '
    m_lngGridWidth& = 0

    For intLp1% = 0 To vfgListView.Cols - 1
        m_lngGridWidth& = m_lngGridWidth& + vfgListView.ColWidth(intLp1%)
    Next intLp1%

    '
    Call subFormSizeInit
    ' ÉXÉN?Å[?ÉoÅ[ÇÃï\é¶à íu?ä˙âª
    Call subInitVScrollBarPos(vfgListView, cmdScroll(0), cmdScroll(1), barSlide, -255, -255)
    Call subInitHScrollBarPos(vfgListView, cmdHScroll(0), cmdHScroll(1), barHSlide, -255, -3)
    '
    Call subInitDummyPanelPos(cmdScroll(1), cmdHScroll(1), Dummy)
    '
    txtSearchItem(2).MaxLength = 16
    txtSearchItem(3).MaxLength = 32
    txtSearchItem(4).MaxLength = 48

    For intLp1% = 2 To 4
        txtSearchItem(intLp1%).Text = vbNullString$
        txtSearchItem(intLp1%).Width = (txtSearchItem(intLp1%).MaxLength * 125)
        txtSearchItem(intLp1%).Width = ((txtSearchItem(intLp1%).MaxLength + 1) * Me.TextWidth("#"))
    Next intLp1%

    '20181101 akliu πw≥]∑Ì§— 00-23
    lblDate(0).Caption = Format(Now, "yyyy-mm-dd")
    lblDate(1).Caption = Format(Now, "yyyy-mm-dd")
    cmbHour(0).ListIndex = 0
    cmbHour(1).ListIndex = 23
End Sub
'------------------------------------------------------------------------------

' ëÂÇ´Ç≥í≤êÆ
Private Sub subFormSizeInit()
    '
    Me.Height = DEF_FORMSIZE_HEIGHT%
    Me.Width = DEF_FORMSIZE_WIDTH%
    '
    fraSearchCondition.Width = Me.Width - 200
    lblOpTitle.Left = fraSearchCondition.Width - lblOpTitle.Width - 150
    '
    vfgListView.Width = Me.Width - barSlide.Width
    vfgListView.Height = Me.Height - (fraSearchCondition.Top + fraSearchCondition.Height) - 800
    '
    barSlide.Height = vfgListView.Height
    barHSlide.Width = vfgListView.Width
    '
End Sub
'------------------------------------------------------------------------------

Private Sub Form_Unload(Cancel As Integer)
    '
    ' ÉtÉHÅ[ÉÄÇ™ÉçÅ[ÉhÇ≥ÇÍÇƒÇ¢ÇÈÇ©í≤Ç◊ÇÈ
    If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
    '
    Erase m_strDetail$()
    '
    m_intReadDirCount% = 0
    m_lngReadDetailCount& = 0&
    '
    Set m_frmCSVSelect = Nothing
    '
End Sub
'------------------------------------------------------------------------------

Private Sub Form_KeyPress(KeyAscii As Integer)
    '
    If KeyAscii = vbKeyEscape Then
        Call cmdExit_Click
    End If
    '
End Sub
'------------------------------------------------------------------------------

Private Sub cmdExit_Click()
    '
    Unload Me
    '
End Sub
'------------------------------------------------------------------------------

Private Sub cmdSearch_Click()
    Dim blnRet          As Boolean
    Dim strDate         As String
    Dim strBefDate      As String
    Dim strFolder       As String
    Dim strStDate       As String
    Dim strEndDate      As String
    Dim strStTime       As String
    Dim strEndTime      As String
    Dim strAccount      As String
    Dim strFunction     As String
    Dim strOperation    As String
    Static s_blnFlag    As Boolean
    ' RedrawíÜ
    If s_blnFlag Then Exit Sub
    '
    s_blnFlag = True
    frmDBUtility.Enabled = False
    '
    Load frmDbUtilityTitle
    '
    Call CenterMovetoForm(frmDbUtilityTitle)
    Call TopSetWindow(frmDbUtilityTitle)
    '
    strFolder$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_DATABASE_DIR$ & SYS_OPERATION_LOG_DIR$
    '
    strStDate$ = lblDate(0).Caption
    strStTime$ = cmbHour(0).Text
    strEndDate$ = lblDate(1).Caption
    strEndTime$ = cmbHour(1).Text
    strAccount$ = Trim$(txtSearchItem(2).Text)
    strFunction$ = Trim$(txtSearchItem(3).Text)
    strOperation$ = Trim$(txtSearchItem(4).Text)
    '
    If Trim$(strStDate$) = "" Then
        strDate$ = Format$(Now, "yyyy-mm-dd")
        blnRet = getBeforeDate(strDate$, g_typDBUtility.typOperationLogSetting.intLogLimit%, strBefDate$)
        strStTime$ = "00"
        strEndTime$ = "23"
        strStDate$ = strBefDate$
        strEndDate$ = strDate$
    End If
    '
    m_intReadDirCount% _
        = fncSearchFolderListAll( _
        strFolder$, m_strReadDir$(), strStDate$, strEndDate$)
    '
    Call _
        subRefreshOpDataFile( _
        strStDate$, strEndDate$, strStTime$, strEndTime$, _
        strAccount$, strFunction$, strOperation$)
    '
    s_blnFlag = False
    frmDBUtility.Enabled = True
    '
    Unload frmDbUtilityTitle
    '
End Sub
'------------------------------------------------------------------------------

Private Sub cmdCSV_Click()
    '
    Load m_frmCSVSelect
    '
    Call TopSetWindow(m_frmCSVSelect)
    '
    Me.Enabled = False
    '
    m_frmCSVSelect.Show
    '
End Sub
'------------------------------------------------------------------------------

Private Sub subSearchClear()
    '
    Erase m_strReadDir$()
    '
    ReDim m_strReadDir(0 To 0) As String
    m_intReadDirCount% = 0
    '
    Call subDetailClear
    '
End Sub
'------------------------------------------------------------------------------

Private Sub subDetailClear()
    '
    vfgListView.Rows = 1&
    '
    Call subChangeEnabledVScrollBar(False, cmdScroll(0), cmdScroll(1), barSlide)
    Call subChangeEnabledHScrollBar(False, cmdHScroll(0), cmdHScroll(1), barHSlide)
    '
    m_lngReadDetailCount& = 0&
    '
    Erase m_strDetail$()
    '
End Sub
'------------------------------------------------------------------------------

Private Sub subDetailRefresh()
    Dim lngLp1  As Long
    Dim lngMin  As Long
    Dim lngMax  As Long
    Dim lngCnt  As Long
    '
    lngMin& = 1&
    lngMax& = m_lngReadDetailCount&
    '
    vfgListView.Rows = 1&
    If lngMax& > 0& Then
        lngCnt& = 0
        For lngLp1& = lngMax& To lngMin& Step -1&
            vfgListView.AddItem m_strDetail$(lngLp1&)
            lngCnt& = lngCnt& + 1
            If lngCnt& >= g_typDBUtility.typOperationLogSetting.lngDispMax& Then
                Exit For
            End If
        Next lngLp1&
    End If
    '
End Sub
'------------------------------------------------------------------------------

' FileâÊñ ÇÃRefresh
Private Sub subRefreshOpDataFile( _
                                ByVal strStDate As String, ByVal strEndDate As String, _
                                ByVal strStTime As String, ByVal strEndTime As String, _
                                ByVal strAccount As String, ByVal strFunction As String, _
                                ByVal strOperation As String)
    Dim blnFile     As Boolean
    Dim blnSearch   As Boolean
    Dim blnRefresh  As Boolean
    Dim intLp1      As Integer
    Dim intLp2      As Integer
    Dim intMin      As Integer
    Dim intMax      As Integer
    Dim intList     As Integer
    Dim intFileNum  As Integer
    Dim lngCount    As Long
    Dim strWork     As String
    Dim strWorkA    As String
    Dim strWorkB    As String
    Dim strFile     As String
    Dim strFolder   As String
    Dim strWorks()  As String
    '
    On Error GoTo L_subRefreshOpDataFile_Err
    '
    blnFile = False
    blnRefresh = False
    '
    Call subDetailClear
    '
    lngCount& = 0&
    If (IsDate(strStDate$)) And (IsDate(strEndDate$)) _
    And (fncCheckTimeString(strStTime$)) And (fncCheckTimeString(strEndTime$)) Then
        For intLp1% = 1 To m_intReadDirCount%
            strFolder$ = m_strReadDir$(intLp1%)
            strFile$ = Right$(strFolder$, 11)
            strFolder$ = strFolder$ & "\"
            '
            intMin% = 0
            intMax% = 23
            strWorkA$ = "@" & Format$(strStDate$, "yyyy_mm_dd")
            strWorkB$ = "@" & Format$(strEndDate$, "yyyy_mm_dd")
            '
            If strFile$ = strWorkA$ Then
                intMin% = CInt(strStTime$)
            End If
            '
            If strFile$ = strWorkB$ Then
                intMax% = strEndTime$
            End If
            '
            For intLp2% = intMin% To intMax%
                strWork$ = strFile$ & "_" & Format$(intLp2%, "00") & ".LOG"
                If Dir$(strFolder$ & strWork$) = strWork$ Then
                    blnRefresh = True
                    intFileNum% = FreeFile
                    blnFile = True
                    Open (strFolder$ & strWork$) For Input As #intFileNum%
                    '
                    Do
                        If EOF(intFileNum%) Then Exit Do
                        '
                        DoEvents
                        '
                        lngCount& = lngCount& + 1&
                        ReDim Preserve m_strDetail(1 To lngCount&)
                        '
                        Line Input #intFileNum%, strWork$
                        '
                        Call ConvertCSVtoIndex(strWork$, strWorks$())
                        If UBound(strWorks$()) = 5 Then
                            blnSearch = True
                            If Len(strAccount$) > 0 Then
                                strWorkA$ = Trim$(Mid$(strWorks$(1), 22))
                                If (Trim$(strWorkA$) <> Trim$(strAccount$) And (Not MDEF_SAERCH_ANY_FLAG)) _
                                 Or (InStr(strWorkA$, strAccount$) <= 0 And MDEF_SAERCH_ANY_FLAG) Then
                                    blnSearch = False
                                End If
                            End If
                            '
                            If Len(strFunction$) > 0 Then
                                strWorkA$ = Trim$(strWorks$(2))
                                If (Trim$(strWorkA$) <> Trim$(strFunction$) And (Not MDEF_SAERCH_ANY_FLAG)) _
                                 Or (InStr(strWorkA$, strFunction$) <= 0 And MDEF_SAERCH_ANY_FLAG) Then
                                    blnSearch = False
                                End If
                            End If
                            '
                            If g_typDBUtility.typSystemParam.blnEnglishFlag% = 0 Then
                                ' âpåÍ
                                strWorkA$ = LengthLeft$((strWorks$(4) & Space$(50)), 50)
                            Else
                                ' ì˙ñ{åÍ
                                strWorkA$ = LengthLeft$((strWorks$(3) & Space$(50)), 50)
                            End If
                            '
                            If Len(strOperation$) > 0 Then
                                If InStr(strWorkA$, strOperation$) <= 0 Then
                                    blnSearch = False
                                End If
                            End If
                            '
                            If blnSearch Then
                                m_strDetail$(lngCount&) _
                                    = Left$(strWorks$(1), 19) & Chr$(9) _
                                    & Mid$(strWorks$(1), 22) & Chr$(9) _
                                    & strWorks$(2) & Chr$(9) _
                                    & strWorkA$
                            Else
                                lngCount& = lngCount& - 1&
                            End If
                        Else
                            m_strDetail$(lngCount&) = "Format illegal data"
                        End If
                    Loop
                    '
                    Close #intFileNum%
                    blnFile = False
                End If
            Next intLp2%
        Next intLp1%
    End If
    '
    If (Not blnRefresh) Then
        vfgListView.Rows = 1&
    Else
        ' ÉGÉâÅ[ëŒçÙÇÃÇΩÇﬂèàóùèÍèäÇïœçX
        m_lngReadDetailCount& = lngCount&
        Call subDetailRefresh
        If lngCount& > g_typDBUtility.typOperationLogSetting.lngDispMax& Then
            lngCount& = g_typDBUtility.typOperationLogSetting.lngDispMax&
        End If
        If lngCount& > 0 Then
            If barHSlide.Width <= m_lngGridWidth Then
                Call subChangeEnabledHScrollBar(True, cmdHScroll(0), cmdHScroll(1), barHSlide)
                Call subInitHScrollBarValue( _
                barHSlide, 0, vfgListView.Cols - 1, _
                0, vfgListView.Cols - 1, vfgListView.Cols - 1)
            End If
        End If
        '
        If lngCount& > vfgListView.BottomRow Then
            Call subChangeEnabledVScrollBar(True, cmdScroll(0), cmdScroll(1), barSlide)
            Call subInitHScrollBarValue( _
                        barHSlide, 0, vfgListView.Cols - 1, _
                        0, vfgListView.Cols - 1, vfgListView.Cols - 1)
            barSlide.Min = 1&
            barSlide.Max = lngCount&
            '
            barSlide.Value = 1&
            barSlide.SmallChange = 1&
            barSlide.LargeChange = vfgListView.BottomRow - 1
        End If
    End If
'
L_subRefreshOpDataFile_Exit:
    '
    If blnFile Then
        Close #intFileNum%
    End If
    '
Exit Sub
'
L_subRefreshOpDataFile_Err:
    '
    On Error Resume Next
    '
    vfgListView.Rows = 1&
    '
    Call subErrorLogOut(Err.Number, "frmOperationlog(subRefreshOpDataFile)")
    '
    GoSub L_subRefreshOpDataFile_Exit
    '
End Sub
'------------------------------------------------------------------------------

Private Sub txtSearchItem_Click(Index As Integer)

    ' ÉtÉHÅ[ÉÄÇ™ÉçÅ[ÉhÇ≥ÇÍÇƒÇ¢ÇÈÇ©í≤Ç◊ÇÈ
    If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
    Call InPutKeyBoard(txtSearchItem(Index%), INPUTFLAG_TXT, txtSearchItem(Index%).MaxLength, , , True)

End Sub
'------------------------------------------------------------------------------

Private Sub txtSearchItem_KeyPress(Index As Integer, KeyAscii As Integer)
    Dim intMin  As Integer
    Dim intMax  As Integer
    '
    On Error Resume Next
    '
    intMin% = txtSearchItem.LBound
    intMax% = txtSearchItem.UBound
    If KeyAscii% = vbKeyReturn Then
        If Index% >= intMax% Then
            If cmdSearch.Visible = True Then
                cmdSearch.SetFocus
            End If
        Else
            txtSearchItem(Index% + 1).SetFocus
        End If
    End If
    '
End Sub
'------------------------------------------------------------------------------

' CSVèoóÕ
Private Sub m_frmCSVSelect_cmdExec(ByVal intExec As Integer, ByVal strFile As String)
    Dim blnFile     As Boolean
    Dim intFileNum  As Integer
    Dim lngLp1      As Long
    Dim lngCnt      As Long
    Dim strWork     As String
    Dim strWorks()  As String
    '
    On Error GoTo m_frmCSVSelect_cmdExec_Err
    '
    blnFile = False
    If intExec% = 1 Then
        ' CSVèoóÕ é¿çs
        If Len(Trim$(Dir$(strFile$))) > 0 Then
            Kill strFile$
        End If
        '
        intFileNum% = FreeFile
        Open strFile$ For Output Access Write As #intFileNum%
        blnFile = True
        '
        strWork$ = "LOG DATE,ACCOUNT ID,FUNCTION,OPERATION TEXT"
        Print #intFileNum%, strWork$
        '
        lngCnt& = 0
        For lngLp1& = m_lngReadDetailCount& To 1& Step -1&
            strWork$ = Trim(m_strDetail$(lngLp1&) & Space$(100))
            strWorks = Split(strWork$, Chr$(9))
            strWork = strWorks(0) & "," & strWorks(1) & "," & strWorks(2) & "," & strWorks(3)
            Print #intFileNum%, strWork$
            lngCnt& = lngCnt& + 1
            If lngCnt& >= g_typDBUtility.typOperationLogSetting.lngDispMax& Then
                Exit For
            End If
        Next lngLp1&
    End If
'
m_frmCSVSelect_cmdExec_Exit:
    '
    If blnFile Then
        Close #intFileNum%
    End If
    '
    Me.Enabled = True
    '
Exit Sub
'
m_frmCSVSelect_cmdExec_Err:
    '
    On Error Resume Next
    '
    Call subErrorLogOut(Err.Number, "frmOperationlog(m_frmCSVSelect_cmdExec)")
    '
    Resume m_frmCSVSelect_cmdExec_Exit
    '
End Sub
'------------------------------------------------------------------------------

' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
    '
    Select Case Button.Tag
        Case eTBR_ExitSub   ' èIóπ (Exit)
            cmdExit_Click
        Case eTBR_CSV       ' ÇbÇrÇu (CSV)
            cmdCSV_Click
        Case eTBR_Search    ' åüçı (Search)
            cmdSearch_Click
    End Select
    '
End Sub
'------------------------------------------------------------------------------

' ÉÅÉjÉÖÅ[ÇÃï\é¶êÿë÷
Private Sub subChangeVisibleMenu(ByVal blnVisible As Boolean)
    ' ÉÅÉjÉÖÅ[ÉoÅ[ÇÃï\é¶ê›íË
    cmdExit.Visible = blnVisible
    cmdCSV.Visible = blnVisible
    cmdSearch.Visible = blnVisible
    ' ÉtÉHÅ[ÉÄÇÃçÇÇ≥ê›íË
    If Not blnVisible Then
        Me.Height = DEF_FORMSIZE_HEIGHT%
    Else
        Me.Height = DEF_FORMSIZE_HEIGHT% + 480
    End If
    '
End Sub
'------------------------------------------------------------------------------

Private Sub cmbHour_Click(Index As Integer)
    '
    If cmbHour(Index%).Text <> vbNullString$ Then
        If lblDate(Index%).Caption = vbNullString$ Then
            lblDate(Index%).Caption = Format$(Now(), "yyyy-MM-dd")
        End If
    End If
    '
End Sub
'------------------------------------------------------------------------------

Private Sub cmdCMD_Click(Index As Integer)
    '
    Select Case Index%
        Case 0, 2 ' ì˙ïtÉJÉåÉìÉ_ï\é¶
            mthView.Value = Format$(Now, "YYYY-MM-DD")
            '
            If Index% = 0 Then
                mthView.Top = 2160
                mthView.Left = 5850
                If m_intCFlag% = 0 Then
                    mthView.Visible = True
                    m_intCFlag% = 1
                Else
                    mthView.Visible = False
                    m_intCFlag% = 0
                End If
            ElseIf Index% = 2 Then
                mthView.Top = 2880
                mthView.Left = 5850
                If m_intCFlag% = 0 Then
                    mthView.Visible = True
                    m_intCFlag% = 2
                Else
                    mthView.Visible = False
                    m_intCFlag% = 0
                End If
            End If
        Case 1, 3 ' Cls
            If Index% = 1 Then
                Call subClearCalender(1)
            ElseIf Index% = 3 Then
                Call subClearCalender(2)
            End If
    End Select
    '
End Sub
'------------------------------------------------------------------------------

Private Sub subClearCalender(Target As Integer)
    '
    Select Case Target%
        Case 0 ' ëSÇƒ∏ÿ±
            lblDate(0).Caption = vbNullString$
            lblDate(1).Caption = vbNullString$
            cmbHour(0).ListIndex = -1
            cmbHour(1).ListIndex = -1
        Case 1 ' äJénì˙éûÇÃÇ›∏ÿ±
            lblDate(0).Caption = vbNullString$
            cmbHour(0).ListIndex = -1
        Case 2 ' èIóπì˙éûÇÃÇ›∏ÿ±
            lblDate(1).Caption = vbNullString$
            cmbHour(1).ListIndex = -1
    End Select
    '
End Sub
'------------------------------------------------------------------------------

Private Sub subSetCombo()
    Dim intLp   As Integer
    '
    For intLp% = 0 To 23
        cmbHour(0).AddItem Format$(intLp%, "00")
        cmbHour(1).AddItem Format$(intLp%, "00")
    Next intLp%
    '
End Sub
'------------------------------------------------------------------------------

Private Sub mthView_DateClick(ByVal DateClicked As Date)
    '
    If m_intCFlag% = 1 Then
        lblDate(0).Caption = Format$(DateClicked, "yyyy-mm-dd")
        If cmbHour(0).Text = vbNullString$ Then
            cmbHour(0).ListIndex = 0
        End If
        cmbHour(0).SetFocus
    ElseIf m_intCFlag% = 2 Then
        lblDate(1).Caption = Format$(DateClicked, "yyyy-mm-dd")
        If cmbHour(1).Text = vbNullString$ Then
            cmbHour(1).ListIndex = 23
        End If
        cmbHour(1).SetFocus
    End If
    '
    mthView.Visible = False
    m_intCFlag% = 0
    '
End Sub
'------------------------------------------------------------------------------

Private Sub cmdScroll_Click(Index As Integer)
    '
    Call subChangeVScrollBarValue(Index%, barSlide)
    '
End Sub
'------------------------------------------------------------------------------

Private Sub cmdHScroll_Click(Index As Integer)
    '
    Call subChangeHScrollBarValue(Index%, barHSlide)
    '
End Sub
'------------------------------------------------------------------------------

Private Sub barHSlide_Change()
    '
    Call subHScrollGrid(vfgListView, barHSlide)
    '
End Sub
'------------------------------------------------------------------------------

'Å@ècÉXÉNÉçÅ[ÉãÉoÅ[ïœçX
Private Sub barSlide_Change()
    '
    Call subVScrollGrid(vfgListView, barSlide)
    '
End Sub
'------------------------------------------------------------------------------

'Å@ècÉXÉNÉçÅ[ÉãÉoÅ[ïœçX
Private Sub barSlide_Scroll()
    '
    Call subVScrollGrid(vfgListView, barSlide)
    '
End Sub
'------------------------------------------------------------------------------

' ÉOÉäÉbÉhÉJÅ[É\Éãà⁄ìÆéûÇÃèàóù
Private Sub vfgListView_SelChange()
    '
    Call subGridScrollVScroll(vfgListView, barSlide)
    Call subGridScrollHScroll(vfgListView, barHSlide)
    '
End Sub
'------------------------------------------------------------------------------
