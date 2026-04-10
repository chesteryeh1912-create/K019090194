VERSION 5.00
Object = "{D76D7128-4A96-11D3-BD95-D296DC2DD072}#1.0#0"; "VSFLEX7.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmLotHis 
   BorderStyle     =   1  '≥ÊΩu©T©w
   Caption         =   "LOT HISTORY"
   ClientHeight    =   9360
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   14760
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
   ScaleHeight     =   9360
   ScaleWidth      =   14760
   Tag             =   "LOT HISTORY"
   Begin MSComCtl2.MonthView mthView 
      Height          =   4710
      Left            =   3780
      TabIndex        =   19
      Top             =   2340
      Visible         =   0   'False
      Width           =   5505
      _ExtentX        =   9710
      _ExtentY        =   8308
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   16777215
      BorderStyle     =   1
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      StartOfWeek     =   73531393
      TitleBackColor  =   16777215
      CurrentDate     =   38718
   End
   Begin Threed.SSPanel Dummy 
      Height          =   555
      Left            =   14160
      TabIndex        =   28
      Top             =   8760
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
      Left            =   240
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   27
      Top             =   8760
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
      Index           =   1
      Left            =   8580
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   26
      Top             =   8820
      Width           =   555
   End
   Begin VB.HScrollBar barHSlide 
      Height          =   555
      Left            =   0
      TabIndex        =   25
      TabStop         =   0   'False
      Top             =   8820
      Width           =   8775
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
      TabIndex        =   24
      Top             =   2460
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
      TabIndex        =   23
      Top             =   8220
      Width           =   555
   End
   Begin VB.VScrollBar barSlide 
      Height          =   6330
      Left            =   14160
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   2460
      Width           =   555
   End
   Begin VSFlex7Ctl.VSFlexGrid vfgListView 
      Height          =   6330
      Left            =   30
      TabIndex        =   1
      Top             =   2520
      Width           =   14145
      _cx             =   24950
      _cy             =   11165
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
      AllowSelection  =   0   'False
      AllowBigSelection=   -1  'True
      AllowUserResizing=   0
      SelectionMode   =   1
      GridLines       =   1
      GridLinesFixed  =   2
      GridLineWidth   =   1
      Rows            =   1
      Cols            =   1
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
   Begin Threed.SSCommand cmdCSV 
      Height          =   375
      Left            =   13320
      TabIndex        =   7
      Top             =   2025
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
      Height          =   1605
      Left            =   60
      TabIndex        =   4
      Top             =   915
      Width           =   14670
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
         Left            =   12240
         ScaleHeight     =   375
         ScaleWidth      =   735
         TabIndex        =   31
         Top             =   840
         Visible         =   0   'False
         Width           =   795
      End
      Begin VB.ComboBox cmbSearchItem 
         Height          =   465
         ItemData        =   "frmLotHis.frx":0000
         Left            =   9015
         List            =   "frmLotHis.frx":0002
         Style           =   2  '≥ÊØ¬§U©‘¶°
         TabIndex        =   30
         Top             =   1050
         Width           =   2115
      End
      Begin VB.TextBox txtSearchItem 
         Height          =   435
         Index           =   0
         Left            =   11145
         MaxLength       =   51
         TabIndex        =   21
         Text            =   "12345678901234567890123456789012345678901234567890"
         Top             =   1080
         Visible         =   0   'False
         Width           =   2070
      End
      Begin VB.ComboBox cmbHour 
         Height          =   465
         Index           =   0
         ItemData        =   "frmLotHis.frx":0004
         Left            =   7380
         List            =   "frmLotHis.frx":0006
         Style           =   2  '≥ÊØ¬§U©‘¶°
         TabIndex        =   16
         Top             =   270
         Width           =   885
      End
      Begin VB.ComboBox cmbHour 
         Height          =   465
         Index           =   1
         Left            =   7380
         Style           =   2  '≥ÊØ¬§U©‘¶°
         TabIndex        =   15
         Top             =   870
         Width           =   885
      End
      Begin Threed.SSCommand cmdSearch 
         Height          =   375
         Left            =   13200
         TabIndex        =   0
         Top             =   840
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
      Begin Threed.SSCommand cmdCMD 
         Height          =   585
         Index           =   0
         Left            =   6150
         TabIndex        =   13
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
         Picture         =   "frmLotHis.frx":0008
      End
      Begin Threed.SSCommand cmdCMD 
         Height          =   585
         Index           =   2
         Left            =   6150
         TabIndex        =   14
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
         Picture         =   "frmLotHis.frx":0C5A
      End
      Begin Threed.SSCommand cmdCMD 
         Height          =   585
         Index           =   1
         Left            =   8340
         TabIndex        =   17
         Top             =   210
         Width           =   1035
         _Version        =   65536
         _ExtentX        =   1826
         _ExtentY        =   1032
         _StockProps     =   78
         Caption         =   "Cls"
         ForeColor       =   -2147483640
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSCommand cmdCMD 
         Height          =   585
         Index           =   3
         Left            =   8340
         TabIndex        =   18
         Top             =   780
         Width           =   1035
         _Version        =   65536
         _ExtentX        =   1826
         _ExtentY        =   1032
         _StockProps     =   78
         Caption         =   "Cls"
         ForeColor       =   -2147483640
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label lblOpTitle 
         Alignment       =   2  '∏m§§πÔªÙ
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '≥ÊΩu©T©w
         Caption         =   "Lot History"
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
         TabIndex        =   22
         Top             =   330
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
         TabIndex        =   20
         Top             =   0
         Width           =   2970
      End
      Begin VB.Label lblDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "yyyy-mm-dd"
         Height          =   345
         Index           =   1
         Left            =   3700
         TabIndex        =   11
         Top             =   930
         Width           =   1950
      End
      Begin VB.Label lblDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "yyyy-mm-dd"
         Height          =   345
         Index           =   0
         Left            =   3700
         TabIndex        =   9
         Top             =   330
         Width           =   2070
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
         Left            =   3650
         TabIndex        =   12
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
         Left            =   3650
         TabIndex        =   10
         Top             =   270
         Width           =   2175
      End
      Begin VB.Label lblSearchItem 
         Alignment       =   1  'æa•kπÔªÙ
         BackColor       =   &H0080FF80&
         BorderStyle     =   1  '≥ÊΩu©T©w
         Caption         =   "Search Start Date/Time :"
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
         TabIndex        =   6
         Top             =   270
         Width           =   3500
      End
      Begin VB.Label lblSearchItem 
         Alignment       =   1  'æa•kπÔªÙ
         BackColor       =   &H0080FF80&
         BorderStyle     =   1  '≥ÊΩu©T©w
         Caption         =   "Search End   Date/Time :"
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
         Width           =   3500
      End
   End
   Begin Threed.SSCommand cmdExit 
      Height          =   375
      Left            =   13320
      TabIndex        =   2
      Top             =   8880
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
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
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  'πÔªÙ™Ì≥Ê§W§Ë
      Height          =   630
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   14760
      _ExtentX        =   26035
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
   Begin Threed.SSPanel SSPanel1 
      Height          =   555
      Left            =   0
      TabIndex        =   29
      Top             =   0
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
End
Attribute VB_Name = "frmLotHis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'       frmLotHis     frmLotHistory.frm
'
'           LotHistoryï\é¶Form
'
' =============================================================================
Option Explicit

' =============================================================================
'   ç\ë¢ëÃêÈåæ
' =============================================================================
Public Enum eSaerchPoint
    eRecNo = 0&
    eStartTime
    eEndTime
End Enum

Private Enum enumCommandNo                          ' ÉRÉ}ÉìÉhÉ{É^Éì
    eSeparator1 = 1&
    eExitSub
    eSeparator
    eCSV
    eSearch
End Enum
' =============================================================================
'   íËêîêÈåæ
' =============================================================================
Private Const DEFP_EQUIPMENT_ALL        As String = "All"
' =============================================================================
'   ïœêîêÈåæ
' =============================================================================
Private m_blnSearchPSPE                 As Boolean
Private m_strCurrentFile                As String

Private m_lngDispLineMax                As Long

Private m_intReadDirCount               As Integer
Private m_lngReadDetailCount            As Long

Private m_strReadDir()                  As String
Private m_lngDetail()                   As Long
Private m_strDetail()                   As String
Private m_strDetailFile()               As String
Private m_intPointUNIT                  As Integer
Private m_intUnitRow                    As Integer
Private m_lngGridWidth                  As Long
Private WithEvents m_frmCSVSelect       As frmCSVSelect
Attribute m_frmCSVSelect.VB_VarHelpID = -1
Private m_frmProcessData                As Form
Private m_intCFlag                      As Integer  ' ÉJÉåÉìÉ_Ç™ï\é¶Ç≥ÇÍÇƒÇ¢ÇÈÇ©ÇÃÉtÉâÉO
                                                    ' 0.ÉJÉåÉìÉ_Ç™ï¬Ç∂ÇƒÇ¢ÇÈèÛë‘
                                                    ' 1.Start TimeÇÃÉJÉåÉìÉ_Ç™äJÇ¢ÇƒÇ¢ÇÈèÛë‘
                                                    ' 2.End   TimeÇÃÉJÉåÉìÉ_Ç™äJÇ¢ÇƒÇ¢ÇÈèÛë‘
'------------------------------------------------------------------------------

' èâä˙âªèàóù
Private Sub Form_Load()
    Dim blnRet          As Boolean
    Dim intVal          As Integer
    Dim intLp1          As Integer
    Dim intLp2          As Integer
    Dim intTop          As Integer
    Dim intAdd          As Integer
    Dim intMin          As Integer
    Dim intMax          As Integer
    Dim intMax2         As Integer
    Dim intCount        As Integer
    Dim intPoint        As Integer
    Dim intPoint2       As Integer
    Dim lngArrayIndex() As Long
    Dim strCode         As String
    Dim strDate         As String
    Dim strBefDate      As String
    Dim strArrayTag()   As String
    '
    Set m_frmCSVSelect = New frmCSVSelect
    '
    ReDim lngArrayIndex&(4)
    ReDim strArrayTag$(4)
    '
    lngArrayIndex&(0) = eTBR_Separator
    lngArrayIndex&(1) = eTBR_ExitSub
    lngArrayIndex&(2) = eTBR_Separator
    lngArrayIndex&(3) = eTBR_CSV
    lngArrayIndex&(4) = eTBR_Search
    ' ÉcÅ[?ÉoÅ[?ä˙âª
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&, strArrayTag$)
    '
    Me.Top = 0
    Me.Left = 0
    '
    m_blnSearchPSPE = False
    '
    Call subSearchClear
    Call subEnableChange(True)
    '
    intTop% = 915
    intAdd% = 615
    
    intCount% = g_typDBUtility.typLotHistoryParam.intLogItemCount%

    For intLp1% = 1 To intCount%
        strCode$ = Trim$(g_typDBUtility.typLotHistoryParam.strLogItemCode(intLp1%))

        If strCode$ = "EDDTTM" Then
            m_blnSearchPSPE = True
            Exit For
        End If

    Next intLp1%

    '

    ' âpåÍ
    Me.Caption = UCase$("Process History")
    lblOpTitle.Caption = UCase$("Process History")
    lblSearchCondition.Caption = " Search Condition "
    cmdSearch.Caption = "SEARCH(&S)"
    cmdCMD(1).Caption = vbNullString$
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
    vfgListView.SelectionMode = flexSelectionByRow
    vfgListView.AllowSelection = False
    '
    intPoint% = 0
    vfgListView.Cols = 0



    ' âpåÍ
    If (Not m_blnSearchPSPE) Then
        vfgListView.Cols = vfgListView.Cols + 1
        vfgListView.TextMatrix(0, 0) = "Log Date"
        vfgListView.ColWidth(0) = 1800
    End If

    '
    lblSearchItem(0).Caption = "Search Start Time :"
    lblSearchItem(1).Caption = "Search   End Time :"


    ' ïsóvÉR?Ég?Å[?ÇÃîÒï\é¶
    If SYS_TOUCH_PANEL_ENABLED Then
        Call subChangeVisibleMenu(False)
    End If

    '
    Call subClearCalender(0)
    Call subSetCombo
    '
    intPoint% = 1
    intPoint2% = 1

    If intCount% > 0 Then
        vfgListView.Top = vfgListView.Top + (intAdd% * (intCount% - 2))
        barSlide.Top = barSlide.Top + (intAdd% * (intCount% - 2))
        '
        cmdSearch.Top = cmdSearch.Top + (intAdd% * (intCount% - 2))
        cmdCSV.Top = cmdCSV.Top + (intAdd% * (intCount% - 2))
        cmdExit.Top = cmdExit.Top + (intAdd% * (intCount% - 2))

        ' ?ÉRÅ[Éhî‘?í«â¡
        If m_blnSearchPSPE Then
            vfgListView.Cols = vfgListView.Cols + 1
            vfgListView.ColWidth(vfgListView.Cols - 1) = picFontSize.TextWidth("W") * 6
            vfgListView.TextMatrix(0, vfgListView.Cols - 1) = "No."
        End If

        '
        For intLp1% = 1 To intCount%

            With g_typDBUtility.typLotHistoryParam
                strCode$ = Trim$(.strLogItemCode$(intLp1%))

                '
                If strCode$ = "UNIT" Then
                    If .blnLogItemSearch(intLp1%) Then
                        intVal% = lblSearchItem.UBound + intPoint%
                        Load lblSearchItem(intVal%)
                        Load txtSearchItem(intPoint%)
                        '
                        lblSearchItem(intVal%).Caption = .strLogItemTtl$(intLp1%)
                        txtSearchItem(intPoint%).Text = vbNullString$
                        cmbSearchItem.Width = ((.intLogItemLen%(intLp1%) + 1) * Me.TextWidth("W")) + 500
                        cmbSearchItem.ToolTipText = g_typDBUtility.typLotHistoryParam.strLogItemTtl(intLp1%)
                        cmbSearchItem.Left = 3450
                        lblSearchItem(intVal%).Top = intTop% + (intAdd% * (intVal%))
                        cmbSearchItem.Top = intTop% + (intAdd% * (intVal%))
                        cmbSearchItem.Left = 3650
                        lblSearchItem(intVal%).Visible = True
                        txtSearchItem(intPoint%).Visible = False
                        cmbSearchItem.Visible = True
                        m_intPointUNIT% = intPoint%
                        m_intUnitRow% = intLp1%
                        intPoint% = intPoint% + 1
                    End If

                    '
                    Call subSetComboEquipmentName
                End If

                '
                If strCode$ <> "STDTTM" And strCode$ <> "EDDTTM" And strCode$ <> "UNIT" Then
                    If .blnLogItemSearch(intLp1%) Then
                        intVal% = intLp1% - 1
                        Load lblSearchItem(intVal%)
                        Load txtSearchItem(intPoint%)
                        '
                        lblSearchItem(intVal%).Caption = .strLogItemTtl$(intLp1%)
                        txtSearchItem(intPoint%).Text = vbNullString$
                        txtSearchItem(intPoint%).MaxLength = .intLogItemLen%(intLp1%)
                        txtSearchItem(intPoint%).Width = ((.intLogItemLen%(intLp1%) + 1) * Me.TextWidth("W"))
                        txtSearchItem(intPoint%).ToolTipText = .strLogItemTtl$(intLp1%)

                        If intLp1% <= 4 Then
                            txtSearchItem(intPoint%).Left = 3450
                            lblSearchItem(intVal%).Top = intTop% + (intAdd% * (intPoint%))
                            txtSearchItem(intPoint%).Top = intTop% + (intAdd% * (intPoint%))
                            txtSearchItem(intPoint%).Left = 3650
                        Else
                            ' Rep. 2014/03/27 by Y.Tanabe ***> âEí[Ç™êÿÇÍÇΩÇÃÇ≈?ÇèCê≥
                            'lblSearchItem(intVal%).Left = 7300
                            lblSearchItem(intVal%).Left = 7750
                            lblSearchItem(intVal%).Width = 3000
                            ' <***
                            lblSearchItem(intVal%).Top = intTop% + (intAdd% * (intPoint2%))
                            txtSearchItem(intPoint%).Top = intTop% + (intAdd% * (intPoint2%))
                            txtSearchItem(intPoint%).Left = lblSearchItem(intVal%).Left + lblSearchItem(intVal%).Width + 20
                            intPoint2% = intPoint2% + 1
                        End If

                        lblSearchItem(intVal%).Visible = True
                        txtSearchItem(intPoint%).Visible = True
                        intPoint% = intPoint% + 1
                    End If
                End If

                '
                vfgListView.Cols = vfgListView.Cols + 1

                If strCode$ = "STDTTM" Or strCode$ = "EDDTTM" Then
                    If Not m_blnSearchPSPE Then
                        vfgListView.ColWidth((intLp1% - 1)) = picFontSize.TextWidth("W") * 19
                    Else
                        vfgListView.ColWidth(intLp1%) = picFontSize.TextWidth("W") * 19
                    End If

                Else

                    If Not m_blnSearchPSPE Then
                        vfgListView.ColWidth((intLp1% - 1)) = picFontSize.TextWidth("W") * .intLogItemLen%(intLp1%)
                    Else
                        vfgListView.ColWidth(intLp1%) = picFontSize.TextWidth("W") * .intLogItemLen%(intLp1%)
                    End If
                End If

                ' ?ÉRÅ[Éhî‘?í«â¡
                If Not m_blnSearchPSPE Then
                    vfgListView.TextMatrix(0, (intLp1% - 1)) = .strLogItemTtl$(intLp1%)
                Else
                    vfgListView.TextMatrix(0, (intLp1%)) = .strLogItemTtl$(intLp1%)
                End If

            End With

        Next intLp1%

    End If

    '
    m_lngGridWidth& = 0

    For intLp1% = 0 To vfgListView.Cols - 1
        m_lngGridWidth& = m_lngGridWidth& + vfgListView.ColWidth(intLp1%)
    Next intLp1%

    If lblSearchItem(3).Top < lblSearchItem(lblSearchItem.UBound).Top Then
        fraSearchCondition.Height = lblSearchItem(lblSearchItem.UBound).Top + lblSearchItem(lblSearchItem.UBound).Height + 300
    Else
        fraSearchCondition.Height = lblSearchItem(3).Top + lblSearchItem(3).Height + 300
    End If

    vfgListView.Top = fraSearchCondition.Top + fraSearchCondition.Height
    '
    Call subFormSizeInit
    ' ÉXÉN?Å[?ÉoÅ[ÇÃ?ä˙âª
    Call subInitVScrollBarPos(vfgListView, cmdScroll(0), cmdScroll(1), barSlide, -255, -255)
    Call subInitHScrollBarPos(vfgListView, cmdHScroll(0), cmdHScroll(1), barHSlide, -255, -3)
    Call subInitDummyPanelPos(cmdScroll(1), cmdHScroll(1), Dummy)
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
    vfgListView.Width = Me.Width - barSlide.Width
    vfgListView.Height = Me.Height - (fraSearchCondition.Top + fraSearchCondition.Height) - 800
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
    Erase m_strDetailFile$()
    Erase m_lngDetail&()
    '
    m_strCurrentFile$ = vbNullString$
    m_intReadDirCount% = 0
    m_lngReadDetailCount& = 0&
    '
    Set m_frmCSVSelect = Nothing
    '
End Sub
'------------------------------------------------------------------------------

Private Sub Form_KeyPress(KeyAscii As Integer)
    '
    If KeyAscii% = vbKeyEscape Then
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

Private Sub cmbSearchItem_Click()
    Dim strEqName   As String
    '
    strEqName$ = Me.cmbSearchItem.Text
    If strEqName$ = DEFP_EQUIPMENT_ALL$ Then
        strEqName$ = vbNullString$
    End If
    '
    txtSearchItem(m_intPointUNIT%).Text = Trim$(strEqName$)
    '
End Sub
'------------------------------------------------------------------------------

Private Sub cmdSearch_Click()
    Dim blnRet          As Boolean
    Dim intLp1          As Integer
    Dim intCount        As Integer
    Dim intPoint        As Integer
    Dim strWork         As String
    Dim strDate         As String
    Dim strBefDate      As String
    Dim strFolder       As String
    Dim strStDate       As String
    Dim strEndDate      As String
    Dim strStTime       As String
    Dim strEndTime      As String
    Dim strSearch()     As String
    Static s_blnFlag    As Boolean
    ' RedrawíÜ
    If s_blnFlag Then Exit Sub
    '
    s_blnFlag = True
    frmDBUtility.Enabled = False
    m_strCurrentFile$ = vbNullString$
    '
    Load frmDbUtilityTitle
    '
    Call CenterMovetoForm(frmDbUtilityTitle)
    Call TopSetWindow(frmDbUtilityTitle)
    '
    intCount% = g_typDBUtility.typLotHistoryParam.intLogItemCount%
    ReDim strSearch(1 To intCount%) As String
    '
    strFolder$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_DATABASE_DIR$ & SYS_LOT_LOG_DIR$
    '
    strStDate$ = lblDate(0).Caption
    strStTime$ = cmbHour(0).Text
    strEndDate$ = lblDate(1).Caption
    strEndTime$ = cmbHour(1).Text
    '
    If Trim$(strStDate$) = vbNullString$ Then
        strDate$ = Format$(Now, "yyyy-mm-dd")
        blnRet = getBeforeDate(strDate$, g_typDBUtility.typLotHistoryParam.intLogLimit%, strBefDate$)
        strStTime$ = "00"
        strEndTime$ = "23"
        strStDate$ = strBefDate$
        strEndDate$ = strDate$
    End If
    '
    intPoint% = 1
    For intLp1% = 1 To intCount%
        strWork$ = Trim$(g_typDBUtility.typLotHistoryParam.strLogItemCode$(intLp1%))
        If strWork$ <> "STDTTM" And strWork$ <> "EDDTTM" Then
            If g_typDBUtility.typLotHistoryParam.blnLogItemSearch(intLp1%) Then
                strSearch$(intLp1%) = Trim$(txtSearchItem(intPoint%).Text)
                intPoint% = intPoint% + 1
            End If
        End If
    Next intLp1%
    '
    m_intReadDirCount% _
        = fncSearchFolderListAll( _
        strFolder$, m_strReadDir$(), strStDate$, strEndDate$)
    Call _
        subRefreshLotDataFile( _
        strStDate$, strEndDate$, strStTime$, strEndTime$, _
        strSearch$())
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
    Call TopSetWindow(m_frmCSVSelect)
    '
    Me.Enabled = False
    m_frmCSVSelect.Show
    '
End Sub
'------------------------------------------------------------------------------

Private Sub subSearchClear()
    '
    Erase m_strReadDir$()
    ReDim m_strReadDir(0 To 0) As String
    '
    m_intReadDirCount% = 0
    m_strCurrentFile$ = vbNullString$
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
    Erase m_strDetailFile$()
    Erase m_lngDetail&()
    '
End Sub
'------------------------------------------------------------------------------

Private Sub subDetailRefresh()
    Dim intLp1  As Integer
    Dim lngLp1  As Long
    Dim lngLp2  As Long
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
            vfgListView.Cell(flexcpForeColor, (vfgListView.Rows - 1), 3, (vfgListView.Rows - 1), 3) = m_lngDetail&(lngLp1&)
            '
            intLp1% = intLp1% + 1
            vfgListView.RowHeight(intLp1%) = vfgListView.CellHeight * 2
            '
            lngCnt& = lngCnt& + 1
            For lngLp2& = 0 To vfgListView.Cols - 1
                vfgListView.Cell(flexcpAlignment, intLp1%, lngLp2&) = flexAlignLeftCenter
            Next lngLp2&
            If lngCnt& >= g_typDBUtility.typLotHistoryParam.lngDispMax& Then
                Exit For
            End If
        Next lngLp1&
        '
        vfgListView.Row = 1
    End If
    '
End Sub
'------------------------------------------------------------------------------

' FileâÊñ ÇÃRefresh
Private Sub subRefreshLotDataFile( _
                                    ByVal strStDate As String, ByVal strEndDate As String, _
                                    ByVal strStTime As String, ByVal strEndTime As String, _
                                    ByRef strSearch() As String)
    Dim blnFile     As Boolean
    Dim blnSearch   As Boolean
    Dim blnRefresh  As Boolean
    Dim blnDate     As Boolean
    Dim intLp1      As Integer
    Dim intLp2      As Integer
    Dim intLp3      As Integer
    Dim intLen      As Integer
    Dim intMin      As Integer
    Dim intMax      As Integer
    Dim intMax2     As Integer
    Dim intList     As Integer
    Dim intCount    As Integer
    Dim intPoint    As Integer
    Dim intFileNum  As Integer
    Dim lngCount    As Long
    Dim strWork     As String
    Dim strWorkA    As String
    Dim strWorkB    As String
    Dim strFile     As String
    Dim strFind     As String
    Dim strFolder   As String
    Dim strWorks()  As String
    '
    On Error GoTo L_subRefreshLotDataFile_Err
    '
    blnFile = False
    blnRefresh = False
    '
    Call subDetailClear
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
            If strFile$ = strWorkA$ Then
                intMin% = CInt(strStTime$)
            End If
            '
            If strFile$ = strWorkB$ Then
                intMax% = strEndTime$
            End If
            '
            For intLp2% = intMin% To intMax%
                intLen% = 24

                intCount% = g_typDBUtility.typLotHistoryParam.intLogItemCount%
                If m_blnSearchPSPE Then
                    strWork$ _
                        = "@" & Right$(strFile$, 10) _
                                & "_" & Format$(intLp2%, "00") & "_??_??"
                Else
                    strWork$ _
                        = strFile$ & "_" & Format$(intLp2%, "00") & "_??_??"
                End If
                If intCount% > 0 Then
                    blnDate = True
                    For intLp3% = 1 To intCount%
                        strWorkB$ = Trim$(g_typDBUtility.typLotHistoryParam.strLogItemCode$(intLp3%))
                        If (strWorkB$ = "STDTTM") And blnDate Then
                            strWork$ = strWork$ & "_????_??_??_??_??_??"
                        ElseIf (strWorkB$ = "EDDTTM") And blnDate Then
                            strWork$ = strWork$ & "_????_??_??_??_??_??"
                        ElseIf strWorkB$ = "LOTID" Then ' 20210610 allen modify
                            strWork$ = strWork$ & "_*"
                        Else
                            'strWork$ = strWork$ & "_*" ' 20210610 allen modify mark
                        End If
                        intLen% = intLen% + g_typDBUtility.typLotHistoryParam.intLogItemLen%(intLp3%) + 1
                    Next intLp3%
                    '
                    strWork$ = strWork$ ' & ".LOG"  ' 20210610 allen modify mark
                Else
                    strWork$ = strWork$ '& ".LOG"   ' 20210610 allen modify mark
                End If
                
                strFind$ = Dir$(strFolder$ & strWork$)
                Do
                    If Len(Trim$(strFind$)) <= 0 Then Exit Do
                    '
                    intLen% = 20    ' 20210610 allen modify
                    If Len(Trim$(strFind$)) <> intLen% Then ' 20210610 allen modify
                        blnRefresh = True
                        lngCount& = lngCount& + 1&
                        '
                        ReDim Preserve m_strDetail(1 To lngCount&)
                        ReDim Preserve m_strDetailFile$(1 To lngCount&)
                        ReDim Preserve m_lngDetail(1 To lngCount&)
                        '
                        blnSearch = True
                        intPoint% = 22
                        If m_blnSearchPSPE Then
                            m_strDetail$(lngCount&) = ""
                            ' ÉåÉRÅ[Éhî‘çÜí«â¡
                            m_strDetail$(lngCount&) = Format$(lngCount&, "000000") & Chr$(9)
                        Else
                            m_strDetail$(lngCount&) _
                                = fncConvertDate$(strFind$, 2)
                        End If
                        '
                        For intLp3% = 1 To intCount%
                            strWorkB$ = Trim$(g_typDBUtility.typLotHistoryParam.strLogItemCode$(intLp3%))
                            If intLp3% > 1 Then
                                m_strDetail$(lngCount&) = m_strDetail$(lngCount&) & Chr$(9)
                            End If
                            '
                            If strWorkB$ = "STDTTM" Or strWorkB$ = "EDDTTM" Then
                                strWorkA$ _
                                        = Mid$(strFind$, intPoint%, g_typDBUtility.typLotHistoryParam.intLogItemLen%(intLp3%))
                            
                                m_strDetail$(lngCount&) _
                                    = m_strDetail$(lngCount&) & fncConvertDate$(strWorkA$, 1)
                            Else
                                strWorkA$ _
                                    = Trim$(Mid$(strFind$, intPoint%, g_typDBUtility.typLotHistoryParam.intLogItemLen%(intLp3%)))
                            
                                m_strDetail$(lngCount&) _
                                    = m_strDetail$(lngCount&) & strWorkA$
                            End If
                            '
                            If Len(strSearch$(intLp3%)) > 0 _
                            And strWorkB$ <> "STDTTM" And strWorkB$ <> "EDDTTM" Then
                                If Not (UCase$(strWorkA$) Like UCase(strSearch$(intLp3%)) & "*") Then
                                    blnSearch = False
                                    Exit For
                                End If
                            End If
                            intPoint% = intPoint% + g_typDBUtility.typLotHistoryParam.intLogItemLen%(intLp3%) + 1
                        Next intLp3%
                        '
                        If blnSearch Then
                            m_strDetailFile$(lngCount&) = strFolder$ & strFind$
                        Else
                            m_strDetail$(lngCount&) = vbNullString$
                            lngCount& = lngCount& - 1&
                        End If
                    End If
                    '
                    strFind$ = Dir$
                Loop
            Next intLp2%
        Next intLp1%
    End If
    '
    If (Not blnRefresh) Then
        vfgListView.Rows = 1&
    Else
        ' ÉGÉâÅ[ëŒçÙÇÃÇΩÇﬂèàóùèÍèäÇïœçX
        m_lngReadDetailCount& = lngCount&
        '
        Call subDetailRefresh
        If lngCount& > g_typDBUtility.typLotHistoryParam.lngDispMax& Then
            lngCount& = g_typDBUtility.typLotHistoryParam.lngDispMax&
        End If
        If lngCount& > 0 Then
            If (barHSlide.Width + 350) <= m_lngGridWidth Then
                Call subChangeEnabledHScrollBar(True, cmdHScroll(0), cmdHScroll(1), barHSlide)
                Call subInitHScrollBarValue( _
                barHSlide, 0, vfgListView.Cols - 1, _
                0, vfgListView.Cols - 1, vfgListView.Cols - 1)
            End If
        End If
        '
        If lngCount& > vfgListView.BottomRow Then
            Call subChangeEnabledVScrollBar(True, cmdScroll(0), cmdScroll(1), barSlide)
            barSlide.Min = 1&
            barSlide.Max = lngCount&
            barSlide.Value = 1&
            barSlide.SmallChange = 1&
            barSlide.LargeChange = vfgListView.BottomRow - 1
        End If
    End If
    '
L_subRefreshLotDataFile_Exit:
    '
    If blnFile Then
        Close #intFileNum%
    End If
    '
Exit Sub
'
L_subRefreshLotDataFile_Err:
    '
    On Error Resume Next
    '
    vfgListView.Rows = 1&
    '
    Call subErrorLogOut(Err.Number, "frmLotHis(subRefreshLotDataFile)")
    '
    Resume L_subRefreshLotDataFile_Exit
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

Private Sub vfgListView_DblClick()
    Dim intPoint    As Integer
    '
    m_strCurrentFile$ = vbNullString$
    intPoint% = 0
    With vfgListView
        If .MouseCol >= 0 And .MouseCol < .Cols And _
            .MouseRow >= 0 And .MouseRow < .Rows Then
            If vfgListView.Row > 0 Then
                intPoint% = CInt("0" & Trim$(.Cell(flexcpText, .Row, 0)))
            End If
            '
            If intPoint% > 0 Then
                frmLotHistoryDetail.ptyDetailFile$ = m_strDetailFile$(intPoint%)
                frmLotHistoryDetail.Show
                frmLotHistoryDetail.ZOrder 0
                '
                m_strCurrentFile$ = Trim$(m_strDetailFile$(intPoint%))
            End If
        End If
    End With
    '
End Sub
'------------------------------------------------------------------------------

Private Sub vfgListView_KeyPress(KeyAscii As Integer)
    '
    If KeyAscii = vbKeyReturn Then
        Call vfgListView_DblClick
    End If
    '
End Sub
'------------------------------------------------------------------------------

Private Sub subEnableChange(ByVal blnEnable As Boolean)
    '
    ' åüçıÉ{É^ÉìÇÃèàóù
    If blnEnable Then
        ' É{É^Éìèàóù
        Call subButtonSpotEnable(tlbMenu, eSearch)
    Else
        ' É{É^Éìèàóù
        Call subButtonSpotDisable(tlbMenu, eSearch)
    End If
    '
    If Not SYS_TOUCH_PANEL_ENABLED Then
        cmdSearch.Visible = blnEnable
    End If
    '
    fraSearchCondition.Enabled = blnEnable
    vfgListView.Visible = blnEnable
    '
    Call subChangeVisibleVScrollBar(blnEnable, cmdScroll(0), cmdScroll(1), barSlide)
    Call subChangeVisibleHScrollBar(blnEnable, cmdHScroll(0), cmdHScroll(1), barHSlide)
    '
    Dummy.Visible = blnEnable
    If blnEnable Then

        ' âpåÍ
        cmdExit.Caption = "EXIT(&X)"

    Else

        ' âpåÍ
        cmdExit.Caption = "RETURN(&R)"

    End If
    '
End Sub
'------------------------------------------------------------------------------

' ì˙ïtïœä∑
Private Function fncConvertDate(ByVal strDate As String, intPoint As Integer) As String
    Dim strRet  As String
    Dim blnNoDate   As Boolean
    '
    blnNoDate = False
    ' Year
    If 0 < Len(Trim$(Mid$(strDate$, intPoint%, 4))) Then
        strRet$ = Mid$(strDate$, intPoint%, 4)
        blnNoDate = True
    End If
    ' Month
    If blnNoDate Then
        If 0 < Len(Trim$(Mid$(strDate$, (intPoint% + 5), 2))) Then
'            strRet$ = strRet$ & "-" & Mid$(strDate$, (intPoint% + 5), 2) '20240801 allen fix
            strRet$ = strRet$ & "/" & Mid$(strDate$, (intPoint% + 5), 2)
        Else
            blnNoDate = False
        End If
    End If
    ' Date
    If blnNoDate Then
        If 0 < Len(Trim$(Mid$(strDate$, (intPoint% + 8), 2))) Then
'            strRet$ = strRet$ & "-" & Mid$(strDate$, (intPoint% + 8), 2) ' 20240801 allen fix
            strRet$ = strRet$ & "/" & Mid$(strDate$, (intPoint% + 8), 2)
        Else
            blnNoDate = False
        End If
    End If
    ' Hour
    If blnNoDate Then
        If 0 < Len(Trim$(Mid$(strDate$, (intPoint% + 11), 2))) Then
            strRet$ = strRet$ & " " & Mid$(strDate$, (intPoint% + 11), 2)
        Else
            blnNoDate = False
        End If
    End If
    ' Minute
    If blnNoDate Then
        If 0 < Len(Trim$(Mid$(strDate$, (intPoint% + 14), 2))) Then
            strRet$ = strRet$ & ":" & Mid$(strDate$, (intPoint% + 14), 2)
        Else
            blnNoDate = False
        End If
    End If
    ' Second
    If blnNoDate Then
        If 0 < Len(Trim$(Mid$(strDate$, (intPoint% + 17), 2))) Then
            strRet$ = strRet$ & ":" & Mid$(strDate$, (intPoint% + 17), 2)
        End If
    End If
    '
    fncConvertDate = strRet$
    '
End Function
'------------------------------------------------------------------------------

' CSVèoóÕ
Private Sub m_frmCSVSelect_cmdExec(ByVal intExec As Integer, ByVal strFile As String)
    Dim blnFile     As Boolean
    Dim blnIsFirst  As Boolean
    Dim intFileNum  As Integer
    Dim intCount    As Integer
    Dim intLp1      As Integer
    Dim strBuff()   As String
    Dim strDat()    As String
    Dim strWork1    As String
    Dim strWork2    As String
    Dim lngLp       As Long
    Dim lngCnt      As Long
    '
    On Error GoTo m_frmCSVSelect_cmdExec_Err
    '
    blnFile = False
    blnIsFirst = True
    If intExec% = 1 Then
    ' CSVèoóÕ é¿çs
        If Len(Trim$(Dir$(strFile$))) > 0 Then
            Kill strFile$
        End If
        '
        intFileNum% = FreeFile
        Open strFile$ For Output Access Write As #intFileNum%
        blnFile = True

        strWork1$ = vbNullString$
        lngCnt& = 0
        For lngLp& = m_lngReadDetailCount& To 1& Step -1&
            
            If Len(Trim$(m_strDetailFile$(lngLp&))) > 0 Then
                intCount% = ReadTextToString(m_strDetailFile$(lngLp&), strBuff$())
                
                strWork2$ = vbNullString$
                For intLp1% = 1 To intCount%
                    strDat$() = Split(strBuff$(intLp1%), ",")
                    If blnIsFirst Then
                        strWork1$ = strWork1$ & strDat$(0) & ","
                    End If
                    strWork2$ = strWork2$ & strDat$(1) & ","

                    Erase strDat$
                Next intLp1%

                ' ItemñºèÃÇèëÇ´èoÇµ
                If blnIsFirst Then
                    ' ç≈å„ÇÃÉJÉìÉ}ÇçÌèú
                    If Right$(strWork1$, 1) = "," Then strWork1$ = Left$(strWork1$, Len(strWork1$) - 1)
                    Print #intFileNum%, strWork1$
                    blnIsFirst = False
                End If
                
                ' ç≈å„ÇÃÉJÉìÉ}ÇçÌèú
                If Right$(strWork2$, 1) = "," Then strWork2$ = Left$(strWork2$, Len(strWork2$) - 1)
                Print #intFileNum%, strWork2$
                
                Erase strBuff$
                lngCnt& = lngCnt& + 1
                If lngCnt& >= g_typDBUtility.typLotHistoryParam.lngDispMax& Then
                    Exit For
                End If
            End If
        Next lngLp&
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
    Call subErrorLogOut(Err.Number, "frmLotHis(m_frmCSVSelect_cmdExec)")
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
            Call cmdExit_Click
        Case eTBR_CSV       ' ÇbÇrÇu (CSV)
            Call cmdCSV_Click
        Case eTBR_Search    ' åüçı (Search)
            Call cmdSearch_Click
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
    cmbSearchItem.Visible = blnVisible
    ' ÉtÉHÅ[ÉÄÇÃçÇÇ≥ê›íË
    If Not blnVisible Then
        Me.Height = DEF_FORMSIZE_HEIGHT%
    Else
        Me.Height = DEF_FORMSIZE_HEIGHT% + 480
    End If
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

Private Sub cmdCMD_Click(Index As Integer)
    '
    Select Case Index%
        Case 0, 2 ' ì˙ïtÉJÉåÉìÉ_ï\é¶
            mthView.Value = Format$(Now, "YYYY-MM-DD")
            '
            If Index% = 0 Then
                mthView.Top = 2250
                mthView.Left = 4380
                If m_intCFlag% = 0 Then
                    mthView.Visible = True
                    m_intCFlag% = 1
                Else
                    mthView.Visible = False
                    m_intCFlag% = 0
                End If
            ElseIf Index% = 2 Then
                mthView.Top = 2970
                mthView.Left = 4380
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

Private Sub cmbHour_Click(Index As Integer)
    '
    If cmbHour(Index).Text <> vbNullString$ Then
        If lblDate(Index).Caption = vbNullString$ Then
            lblDate(Index).Caption = Format$(Now(), "yyyy-MM-dd")
        End If
    End If
    '
End Sub
'------------------------------------------------------------------------------

Private Sub cmdScroll_Click(Index As Integer)
    '
    Select Case Index
    Case 0, 1
        ' í èÌâÊñ ècÉXÉNÉçÅ[Éã
        Call subChangeVScrollBarValue(Index, barSlide)
    End Select
    '
End Sub
'------------------------------------------------------------------------------

Private Sub cmdHScroll_Click(Index As Integer)
    '
    Call subChangeHScrollBarValue(Index, barHSlide)
    '
End Sub
'------------------------------------------------------------------------------

Private Sub barHSlide_Change()
    '
    Call subHScrollGrid(vfgListView, barHSlide)
    '
End Sub
'------------------------------------------------------------------------------

Private Sub barHSlide_Scroll()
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

' Equipment ÉRÉìÉ{ÇÃÉZÉbÉg
Private Sub subSetComboEquipmentName()
    Dim intLp1      As Integer
    Dim intCount    As Integer
    '
    intCount% = 0
    Me.cmbSearchItem.AddItem DEFP_EQUIPMENT_ALL$, intCount%
    '
    intCount% = g_typDBUtility.typUnitNameParam.intUnitCount%
    For intLp1% = 1 To intCount%
        Me.cmbSearchItem.AddItem g_typDBUtility.typUnitNameParam.strUnitName$(intLp1%), intLp1%
    Next intLp1%
    '
    Me.cmbSearchItem.ListIndex = 0
    '
End Sub
'----------------------------------------------------------------------------
