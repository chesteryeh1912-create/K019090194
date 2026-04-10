VERSION 5.00
Object = "{D76D7128-4A96-11D3-BD95-D296DC2DD072}#1.0#0"; "vsflex7.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmAlarmHis 
   BorderStyle     =   1  '≥ÊΩu©T©w
   Caption         =   "ALARM HISTORY"
   ClientHeight    =   9885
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
   ScaleHeight     =   9885
   ScaleWidth      =   14760
   Begin MSComCtl2.MonthView mthView 
      Height          =   4710
      Left            =   3780
      TabIndex        =   16
      Top             =   2340
      Visible         =   0   'False
      Width           =   5295
      _ExtentX        =   9340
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
      StartOfWeek     =   127991809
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
      Left            =   8820
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   27
      Top             =   9240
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
      Left            =   0
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   26
      Top             =   9240
      Width           =   555
   End
   Begin VB.HScrollBar barHSlide 
      Height          =   555
      Left            =   300
      TabIndex        =   28
      TabStop         =   0   'False
      Top             =   9240
      Width           =   8775
   End
   Begin Threed.SSPanel Dummy 
      Height          =   555
      Left            =   14160
      TabIndex        =   25
      Top             =   9240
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
      TabIndex        =   24
      Top             =   8700
      Width           =   555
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
      TabIndex        =   23
      Top             =   2940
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
      Height          =   2610
      Left            =   60
      TabIndex        =   11
      Top             =   915
      Width           =   14640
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
         Left            =   13560
         ScaleHeight     =   375
         ScaleWidth      =   735
         TabIndex        =   33
         Top             =   1560
         Visible         =   0   'False
         Width           =   795
      End
      Begin VB.ComboBox cmbSearchItem 
         Height          =   465
         Left            =   3870
         Style           =   2  '≥ÊØ¬§U©‘¶°
         TabIndex        =   31
         Top             =   1440
         Width           =   2775
      End
      Begin VB.TextBox txtSearchItem 
         Height          =   435
         Index           =   3
         Left            =   6780
         MaxLength       =   51
         TabIndex        =   32
         Text            =   "12345678901234567890123456789012345678901234567890"
         Top             =   1440
         Width           =   2280
      End
      Begin VB.TextBox txtSearchItem 
         Height          =   480
         Index           =   2
         Left            =   3870
         MaxLength       =   51
         TabIndex        =   29
         Text            =   "12345678901234567890123456789012345678901234567890"
         Top             =   1980
         Width           =   10020
      End
      Begin VB.ComboBox cmbHour 
         Height          =   465
         Index           =   1
         Left            =   7380
         Style           =   2  '≥ÊØ¬§U©‘¶°
         TabIndex        =   4
         Top             =   870
         Width           =   885
      End
      Begin VB.ComboBox cmbHour 
         Height          =   465
         Index           =   0
         Left            =   7380
         Style           =   2  '≥ÊØ¬§U©‘¶°
         TabIndex        =   1
         Top             =   270
         Width           =   885
      End
      Begin Threed.SSCommand cmdSearch 
         Height          =   375
         Left            =   13350
         TabIndex        =   7
         Top             =   1230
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
         TabIndex        =   6
         Top             =   840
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
         TabIndex        =   0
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
         Picture         =   "frmAlarmHis.frx":0000
      End
      Begin Threed.SSCommand cmdCMD 
         Height          =   585
         Index           =   2
         Left            =   6150
         TabIndex        =   3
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
         Picture         =   "frmAlarmHis.frx":0C52
      End
      Begin Threed.SSCommand cmdCMD 
         Height          =   585
         Index           =   1
         Left            =   8340
         TabIndex        =   2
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
         TabIndex        =   5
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
         TabIndex        =   30
         Top             =   1440
         Width           =   3735
      End
      Begin VB.Label lblOpTitle 
         Alignment       =   2  '∏m§§πÔªÙ
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '≥ÊΩu©T©w
         Caption         =   "Alarm History"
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
         TabIndex        =   21
         Top             =   0
         Width           =   2970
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
         TabIndex        =   13
         Top             =   270
         Width           =   3735
      End
      Begin VB.Label lblDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "yyyy-mm-dd"
         Height          =   345
         Index           =   1
         Left            =   3990
         TabIndex        =   20
         Top             =   900
         Width           =   2010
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
      Begin VB.Label lblDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "yyyy-mm-dd"
         Height          =   345
         Index           =   0
         Left            =   3990
         TabIndex        =   18
         Top             =   300
         Width           =   1950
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
         TabIndex        =   17
         Top             =   270
         Width           =   2175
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
         TabIndex        =   14
         Top             =   1980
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
         TabIndex        =   12
         Top             =   870
         Width           =   3735
      End
   End
   Begin VB.VScrollBar barSlide 
      Height          =   6335
      Left            =   14160
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   2940
      Width           =   555
   End
   Begin VSFlex7Ctl.VSFlexGrid vfgListView 
      Height          =   5670
      Left            =   60
      TabIndex        =   8
      Top             =   3585
      Width           =   14085
      _cx             =   24844
      _cy             =   10001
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
      Cols            =   6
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
      ScrollTips      =   0   'False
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
   Begin Threed.SSCommand cmdExit 
      Height          =   375
      Left            =   13470
      TabIndex        =   9
      Top             =   9360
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
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  'πÔªÙ™Ì≥Ê§W§Ë
      Height          =   630
      Left            =   0
      TabIndex        =   15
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
End
Attribute VB_Name = "frmAlarmHis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'       frmAlarmHis     frmAlarmHistory.frm
'
'           AlarmHistoryï\é¶Form
'
' =============================================================================
Option Explicit
' =============================================================================
'   ç\ë¢ëÃêÈåæ
' =============================================================================

' =============================================================================
'   íË?êÈåæ
' =============================================================================
Private Const DEFP_TYPE = 2                         ' ?çı2(1:UnitName 2:AlarmID)

Private Const DEFP_EQUIPMENT_ALL        As String = "All"
' =============================================================================
'   ïœ?êÈåæ
' =============================================================================
Private m_lngDispLineMax                As Long

Private m_intReadDirCount               As Integer
Private m_lngReadDetailCount            As Long

Private m_strReadDir()                  As String
Private m_lngDetail()                   As Long
Private m_strDetail()                   As String
Private m_lngGridWidth                  As Long

Private WithEvents m_frmCSVSelect       As frmCSVSelect
Attribute m_frmCSVSelect.VB_VarHelpID = -1
Private m_intCFlag                      As Integer  ' ÉJ??É_Ç™ï\é¶Ç≥ÇÍÇƒÇ¢ÇÈÇ©ÇÃÉt?ÉO
                                                    ' 0.ÉJ??É_Ç™ï¬Ç∂ÇƒÇ¢ÇÈèÛë‘
                                                    ' 1.Start TimeÇÃÉJ??É_Ç™äJÇ¢ÇƒÇ¢ÇÈèÛë‘
                                                    ' 2.End   TimeÇÃÉJ??É_Ç™äJÇ¢ÇƒÇ¢ÇÈèÛë‘
'------------------------------------------------------------------------------

'Å@ècÉXÉN?Å[?ÉoÅ[ïœçX
Private Sub barSlide_Change()
    '
    Call subVScrollGrid(vfgListView, barSlide)
    '
End Sub
'------------------------------------------------------------------------------

'Å@ècÉXÉN?Å[?ÉoÅ[ïœçX
Private Sub barSlide_Scroll()
    '
    Call subVScrollGrid(vfgListView, barSlide)
    '
End Sub

' ÉO?ÉbÉhÉJÅ[É\?à⁄ìÆ?ÇÃ??
Private Sub vfgListView_SelChange()
    '
    Call subGridScrollVScroll(vfgListView, barSlide)
    Call subGridScrollHScroll(vfgListView, barHSlide)
    '
End Sub
'------------------------------------------------------------------------------

Private Sub cmbHour_Click(Index As Integer)
    '
    If cmbHour(Index).Text <> vbNullString$ Then
        If lblDate(Index).Caption = "" Then
            lblDate(Index).Caption = Format$(Now(), "yyyy-MM-dd")
        End If
    End If
    '
End Sub
'------------------------------------------------------------------------------

Private Sub cmdCMD_Click(Index As Integer)
    '
    Select Case Index%
        Case 0, 2 ' ì˙ïtÉJ??É_ï\é¶
            mthView.Value = Format$(Now, "YYYY-MM-DD")
            '
            If Index% = 0 Then
                mthView.Top = 2370
                mthView.Left = 4320
                If m_intCFlag% = 0 Then
                    mthView.Visible = True
                    m_intCFlag% = 1
                Else
                    mthView.Visible = False
                    m_intCFlag% = 0
                End If
            ElseIf Index% = 2 Then
                mthView.Top = 3090
                mthView.Left = 4320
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
        Case 0 ' ëSÇƒ∏ÿ?
            lblDate(0).Caption = vbNullString$
            lblDate(1).Caption = vbNullString$
            cmbHour(0).ListIndex = -1
            cmbHour(1).ListIndex = -1
        Case 1 ' äJénì˙?ÇÃÇ›∏ÿ?
            lblDate(0).Caption = vbNullString$
            cmbHour(0).ListIndex = -1
        Case 2 ' èIóπì˙?ÇÃÇ›∏ÿ?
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

' Equipment ÉR?É{ÇÃÉZÉbÉg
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

Private Sub cmbSearchItem_Click()
    Dim strEqName   As String
    '
    If DEFP_TYPE = 1 Then
        strEqName$ = Me.cmbSearchItem.Text
        If strEqName$ = DEFP_EQUIPMENT_ALL$ Then
            strEqName$ = ""
        End If
        '
        txtSearchItem(3).Text = Trim$(strEqName$)
    ElseIf DEFP_TYPE = 2 Then
    End If
    '
End Sub
'----------------------------------------------------------------------------

Private Sub mthView_DateClick(ByVal DateClicked As Date)
    '
    If m_intCFlag% = 1 Then
        lblDate(0).Caption = Format$(DateClicked, "yyyy-mm-dd")
        If cmbHour(0).Text = vbNullString$ Then
            cmbHour(0).ListIndex = 0
        End If
        '
        cmbHour(0).SetFocus
    ElseIf m_intCFlag% = 2 Then
        lblDate(1).Caption = Format$(DateClicked, "yyyy-mm-dd")
        If cmbHour(1).Text = vbNullString$ Then
            cmbHour(1).ListIndex = 23
        End If
        '
        cmbHour(1).SetFocus
    End If
    mthView.Visible = False
    m_intCFlag% = 0
    '
End Sub
'------------------------------------------------------------------------------

' ?ä˙âª??
Private Sub Form_Load()
    Dim blnRet          As Boolean
    Dim intLp1          As Integer
    Dim intMin          As Integer
    Dim intMax          As Integer
    Dim lngArrayIndex() As Long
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
    Call subSearchClear
    '
    vfgListView.ColWidth(0) = picFontSize.TextWidth("W") * 7
    vfgListView.ColWidth(1) = picFontSize.TextWidth("W") * 0
    vfgListView.ColWidth(2) = picFontSize.TextWidth("W") * 19
    vfgListView.ColWidth(3) = picFontSize.TextWidth("W") * 19
    vfgListView.ColWidth(4) = picFontSize.TextWidth("W") * 50
    vfgListView.ColWidth(5) = picFontSize.TextWidth("W") * 19
    vfgListView.SelectionMode = flexSelectionByRow
    vfgListView.AllowSelection = False
    '
    intMin% = 2
    intMax% = lblSearchItem.UBound

    For intLp1% = intMin% To intMax%
        txtSearchItem(intLp1%).Text = vbNullString$
    Next intLp1%

    '
    If DEFP_TYPE = 1 Then
        cmbSearchItem.Visible = True
        txtSearchItem(3).Visible = False
    ElseIf DEFP_TYPE = 2 Then
        txtSearchItem(3).Top = cmbSearchItem.Top
        txtSearchItem(3).Left = cmbSearchItem.Left
        txtSearchItem(3).MaxLength = 6
        cmbSearchItem.Visible = False
        txtSearchItem(3).Visible = True
    End If

    cmbSearchItem.Width = Me.TextWidth("W") * 12 + 500
    Call subSetComboEquipmentName

    '
    ' âpåÍ
    Me.Caption = UCase("Alarm History")
    lblOpTitle.Caption = UCase$("Alarm History")
    lblSearchCondition.Caption = " Search Condition "
    cmdSearch.Caption = "SEARCH(&S)"
    cmdCSV.Caption = "CSV(&C)"
    cmdExit.Caption = "EXIT(&X)"
    '
    lblSearchItem(0).Caption = "Search Start Time :"
    lblSearchItem(1).Caption = "Search End   Time :"
    lblSearchItem(2).Caption = "Alarm Text :"

    If DEFP_TYPE = 1 Then
        lblSearchItem(3).Caption = "Unit Name :"
    ElseIf DEFP_TYPE = 2 Then
        lblSearchItem(3).Caption = "Alarm ID :"
    End If

    '
    vfgListView.TextMatrix(0, 0) = "Alm ID."
    vfgListView.TextMatrix(0, 1) = "Unit Name"
    vfgListView.TextMatrix(0, 2) = "Generating Time"
    vfgListView.TextMatrix(0, 3) = "Release Time"
    vfgListView.TextMatrix(0, 4) = "Alarm Text"
    vfgListView.TextMatrix(0, 5) = "Account"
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
    Call subInitDummyPanelPos(cmdScroll(1), cmdHScroll(1), Dummy)
    '
    txtSearchItem(2).MaxLength = 50
    txtSearchItem(2).Text = vbNullString$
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
    ' ÉtÉHÅ[?Ç™?Å[ÉhÇ≥ÇÍÇƒÇ¢ÇÈÇ©í≤Ç◊ÇÈ
    If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
    '
    Erase m_strDetail$()
    Erase m_lngDetail&()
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

Private Sub cmdSearch_Click()
    Dim blnRet          As Boolean
    Dim strDate         As String
    Dim strBefDate      As String
    Dim strFolder       As String
    Dim strStDate       As String
    Dim strEndDate      As String
    Dim strStTime       As String
    Dim strEndTime      As String
    Dim strAlarm        As String
    Dim strUnit         As String
    Static s_blnFlag    As Boolean
    '
    ' Redraw?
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
    strFolder$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_DATABASE_DIR$ & SYS_ALARM_LOG_DIR$
    '
    strStDate$ = lblDate(0).Caption
    strStTime$ = cmbHour(0).Text
    strEndDate$ = lblDate(1).Caption
    strEndTime$ = cmbHour(1).Text
    strAlarm$ = Trim$(txtSearchItem(2).Text)
    strUnit$ = Trim$(txtSearchItem(3).Text)
    '
    If Trim$(strStDate$) = "" Then
        strDate$ = Format$(Now, "yyyy-mm-dd")
        blnRet = getBeforeDate(strDate$, g_typDBUtility.typAlarmHistorySetting.intLogLimit%, strBefDate$)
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
        subRefreshAlarmDataFile( _
        strStDate$, strEndDate$, strStTime$, strEndTime$, strAlarm$, strUnit$)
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
    ReDim m_strReadDir(0 To 0) As String
    '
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
    m_lngReadDetailCount& = 0&
    '
    Erase m_strDetail$()
    Erase m_lngDetail&()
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
            vfgListView.Cell(flexcpForeColor, (vfgListView.Rows - 1), 4, (vfgListView.Rows - 1), 4) = m_lngDetail&(lngLp1&)
            lngCnt& = lngCnt& + 1
            If lngCnt& >= g_typDBUtility.typAlarmHistorySetting.lngDispMax& Then
                Exit For
            End If
        Next lngLp1&
    End If
    '
End Sub
'------------------------------------------------------------------------------

' FileâÊñ ÇÃRefresh
Private Sub subRefreshAlarmDataFile( _
            ByVal strStDate As String, ByVal strEndDate As String, _
            ByVal strStTime As String, ByVal strEndTime As String, _
            ByVal strText As String, ByVal strUnit As String)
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
    On Error GoTo L_subRefreshAlarmDataFile_Err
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
                strWork$ = strFile$ & "_" & Format$(intLp2%, "00") & ".LOG"
                If Dir$(strFolder$ & strWork$) = strWork$ Then
                    blnRefresh = True
                    intFileNum% = FreeFile
                    blnFile = True
                    Open (strFolder$ & strWork$) For Input As #intFileNum%
                    Do
                        If EOF(intFileNum%) Then Exit Do
                        '
                        DoEvents
                        '
                        lngCount& = lngCount& + 1&
                        '
                        ReDim Preserve m_strDetail(1 To lngCount&)
                        ReDim Preserve m_lngDetail(1 To lngCount&)
                        '
                        Line Input #intFileNum%, strWork$
                        '
                        Call ConvertCSVtoIndex(strWork$, strWorks$())
                        If UBound(strWorks$()) = 6 Then
                            blnSearch = True
                            If Len(strText$) > 0 Then
                                If InStr(strWorks$(3), strText$) <= 0 Then
                                    blnSearch = False
                                End If
                            End If
                            '
                            If blnSearch Then
                                If Len(strUnit$) > 0 Then
                                    If DEFP_TYPE = 1 Then
                                        If Trim$(strWorks$(1)) <> Trim$(strUnit$) Then
                                            blnSearch = False
                                        End If
                                    ElseIf DEFP_TYPE = 2 Then
                                        If (DegitCheck(strWorks$(4)) = 0) Or (DegitCheck(strUnit$) = 0) Then
                                            blnSearch = False
                                        Else
                                            If CLng(Trim$(strWorks$(4))) <> CLng(Trim$(strUnit$)) Then
                                                blnSearch = False
                                            End If
                                        End If
                                    End If
                                End If
                            End If
                            '
                            If blnSearch Then
                                strWorks$(3) = Left$((strWorks$(3) & Space$(51)), 51)
                                m_strDetail$(lngCount&) _
                                    = strWorks$(4) & Chr$(9) _
                                    & strWorks$(1) & Chr$(9) _
                                    & Left$(strWorks$(2), 19) & Chr$(9) _
                                    & Right$(strWorks$(2), 19) & Chr$(9) _
                                    & strWorks$(3) & Chr$(9) & strWorks$(5)
                                Select Case Trim$(strWorks$(6))
                                Case "0"
                                    m_lngDetail&(lngCount&) = RGB(0, 255, 0)        ' óŒ
                                Case "1"
                                    m_lngDetail&(lngCount&) = RGB(255, 0, 0)        ' ê‘
                                Case "2"
                                    m_lngDetail&(lngCount&) = RGB(255, 255, 0)      ' â©
                                Case "3"
                                    m_lngDetail&(lngCount&) = RGB(255, 0, 255)      ' És?ÉN
                                Case Else
                                    m_lngDetail&(lngCount&) = RGB(255, 255, 255)    ' ?
                                End Select
                            Else
                                lngCount& = lngCount& - 1&
                            End If
                        Else
                            If Len(Trim$(strUnit$)) <= 0 And Len(Trim$(strText$)) <= 0 Then
                                m_strDetail$(lngCount&) = Chr$(9) & "Format illegal data."
                                m_lngDetail&(lngCount&) = RGB(255, 0, 0)
                            Else
                                lngCount& = lngCount& - 1
                            End If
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
        m_lngReadDetailCount& = lngCount&
        '
        Call subDetailRefresh
        If lngCount& > g_typDBUtility.typAlarmHistorySetting.lngDispMax& Then
            lngCount& = g_typDBUtility.typAlarmHistorySetting.lngDispMax&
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
            barSlide.Value = 1&
            barSlide.SmallChange = 1&
            barSlide.LargeChange = vfgListView.BottomRow - 1
        End If
    End If
    '
L_subRefreshAlarmDataFile_Exit:
    '
    If blnFile Then
        Close #intFileNum%
    End If
    '
Exit Sub

L_subRefreshAlarmDataFile_Err:
    '
    On Error Resume Next
    '
    vfgListView.Rows = 1&
    '
    Call subErrorLogOut(Err.Number&, "frmAlarmHis(subRefreshAlarmDataFile)")
    '
    Resume L_subRefreshAlarmDataFile_Exit
    '
End Sub
'------------------------------------------------------------------------------

Private Sub txtSearchItem_Click(Index As Integer)

    ' ÉtÉHÅ[?Ç™?Å[ÉhÇ≥ÇÍÇƒÇ¢ÇÈÇ©í≤Ç◊ÇÈ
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
        strWork$ = "ALM NO,UNIT NAME,START DATE,END DATE,ALARM TEXT"
        '
        Print #intFileNum%, strWork$
        '
        lngCnt& = 0
        For lngLp1& = m_lngReadDetailCount& To 1& Step -1&
            strWork$ = m_strDetail$(lngLp1&)
            strWorks = Split(strWork$, Chr$(9))
            strWork = strWorks(0) & "," & strWorks(2) & "," & strWorks(3) & "," & strWorks(4)
            Print #intFileNum%, strWork$
            lngCnt& = lngCnt& + 1
            If lngCnt& >= g_typDBUtility.typAlarmHistorySetting.lngDispMax& Then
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
    Call subErrorLogOut(Err.Number, "frmAlarmHis(m_frmCSVSelect_cmdExec)")
    '
    Resume m_frmCSVSelect_cmdExec_Exit
    '
End Sub
'------------------------------------------------------------------------------

' ÉcÅ[?ÉoÅ[ÇÃÉ{É^??ÇË?Çƒ
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
    '
    Select Case Button.Tag
        Case eTBR_ExitSub   ' èIóπ (Exit)
            Call cmdExit_Click
        Case eTBR_CSV       ' ÇbÇrÇu (CSV)
            Call cmdCSV_Click
        Case eTBR_Search    ' ?çı (Search)
            Call cmdSearch_Click
    End Select
    '
End Sub
'------------------------------------------------------------------------------

' ?Éj?Å[ÇÃï\é¶êÿë÷
Private Sub subChangeVisibleMenu(ByVal blnVisible As Boolean)
    ' ?Éj?Å[ÉoÅ[ÇÃï\é¶ê›íË
    cmdExit.Visible = blnVisible
    cmdCSV.Visible = blnVisible
    cmdSearch.Visible = blnVisible
    ' ÉtÉHÅ[?ÇÃ?Ç≥ê›íË
    If Not blnVisible Then
        Me.Height = DEF_FORMSIZE_HEIGHT%
    Else
        Me.Height = DEF_FORMSIZE_HEIGHT% + 480
    End If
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


