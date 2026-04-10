VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmHostHis 
   Caption         =   "HOST COMMUNICATION MONITOR"
   ClientHeight    =   9780
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   14730
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Courier New"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmHostHis.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   9780
   ScaleWidth      =   14730
   Tag             =   "HOST Communication Monitor"
   Begin MSComCtl2.MonthView mthView 
      Height          =   4710
      Left            =   5160
      TabIndex        =   25
      Top             =   2400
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
      CurrentDate     =   38805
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
      Height          =   2010
      Left            =   60
      TabIndex        =   9
      Top             =   900
      Width           =   14640
      Begin MSComctlLib.ProgressBar pgProgress 
         Height          =   225
         Left            =   9960
         TabIndex        =   26
         Top             =   1560
         Width           =   4575
         _ExtentX        =   8070
         _ExtentY        =   397
         _Version        =   393216
         Appearance      =   1
      End
      Begin VB.CheckBox chkStrmFilter 
         Caption         =   "Other Event Display"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6180
         TabIndex        =   24
         Top             =   1530
         Width           =   3195
      End
      Begin VB.ComboBox cmbHour 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Index           =   0
         Left            =   7380
         Style           =   2  '≥ÊØ¬§U©‘¶°
         TabIndex        =   12
         Top             =   270
         Width           =   885
      End
      Begin VB.ComboBox cmbHour 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Index           =   1
         Left            =   7380
         Style           =   2  '≥ÊØ¬§U©‘¶°
         TabIndex        =   11
         Top             =   870
         Width           =   885
      End
      Begin VB.TextBox txtSearchItem 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   3900
         MaxLength       =   6
         TabIndex        =   10
         Text            =   "s*f*"
         Top             =   1440
         Width           =   2130
      End
      Begin Threed.SSCommand cmdDate 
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
         Picture         =   "frmHostHis.frx":08CA
      End
      Begin Threed.SSCommand cmdDate 
         Height          =   585
         Index           =   1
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
         Picture         =   "frmHostHis.frx":151C
      End
      Begin Threed.SSCommand cmdCls 
         Height          =   585
         Index           =   0
         Left            =   8340
         TabIndex        =   15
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
      Begin Threed.SSCommand cmdCls 
         Height          =   585
         Index           =   1
         Left            =   8340
         TabIndex        =   16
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
      Begin Threed.SSCommand cmdSearch 
         Height          =   495
         Left            =   10200
         TabIndex        =   27
         Top             =   960
         Width           =   1185
         _Version        =   65536
         _ExtentX        =   2090
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "SEARCH(&S)"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   4
      End
      Begin Threed.SSCommand CMDExit 
         Cancel          =   -1  'True
         Height          =   495
         Left            =   12960
         TabIndex        =   28
         Top             =   960
         Width           =   1185
         _Version        =   65536
         _ExtentX        =   2090
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "E&XIT"
         ForeColor       =   -2147483640
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   4
      End
      Begin Threed.SSCommand cmdCSV 
         Height          =   495
         Left            =   11580
         TabIndex        =   29
         Top             =   960
         Width           =   1185
         _Version        =   65536
         _ExtentX        =   2090
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "CSV(&C)"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   9
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   4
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
         TabIndex        =   23
         Top             =   870
         Width           =   3735
      End
      Begin VB.Label lblSearchItem 
         Alignment       =   1  'æa•kπÔªÙ
         BackColor       =   &H0080FF80&
         BorderStyle     =   1  '≥ÊΩu©T©w
         Caption         =   "Stream Function Filter :"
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
         TabIndex        =   22
         Top             =   1440
         Width           =   3735
      End
      Begin VB.Label lblPanel 
         Alignment       =   2  '∏m§§πÔªÙ
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '≥ÊΩu©T©w
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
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
      Begin VB.Label lblPanel 
         Alignment       =   2  '∏m§§πÔªÙ
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '≥ÊΩu©T©w
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Index           =   1
         Left            =   3870
         TabIndex        =   20
         Top             =   870
         Width           =   2175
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
         TabIndex        =   19
         Top             =   270
         Width           =   3735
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
         TabIndex        =   18
         Top             =   0
         Width           =   2970
      End
      Begin VB.Label lblOpTitle 
         Alignment       =   2  '∏m§§πÔªÙ
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '≥ÊΩu©T©w
         Caption         =   "SECS History"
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
         TabIndex        =   17
         Top             =   330
         Width           =   4575
      End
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
      Index           =   3
      Left            =   13980
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   5
      Top             =   7230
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
      Index           =   2
      Left            =   13980
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   4
      Top             =   3090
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
      Left            =   4560
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   2
      Top             =   7260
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
      Left            =   4560
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   1
      Top             =   3090
      Width           =   555
   End
   Begin VB.VScrollBar ListScroll 
      Height          =   4110
      Index           =   1
      Left            =   13980
      TabIndex        =   6
      Top             =   3375
      Width           =   555
   End
   Begin VB.VScrollBar ListScroll 
      Height          =   4140
      Index           =   0
      Left            =   4560
      TabIndex        =   3
      Top             =   3390
      Width           =   555
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  'πÔªÙ™Ì≥Ê§W§Ë
      Height          =   630
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   14730
      _ExtentX        =   25982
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
   Begin VB.ListBox lstMsgIndex 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   6300
      ItemData        =   "frmHostHis.frx":216E
      Left            =   150
      List            =   "frmHostHis.frx":2170
      TabIndex        =   7
      Top             =   3090
      Width           =   4995
   End
   Begin VB.TextBox txtMsgDetail 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   6525
      Left            =   5250
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   8
      Top             =   3090
      Width           =   9315
   End
   Begin VB.Shape shpMain 
      BackStyle       =   1  '§£≥z©˙
      BorderColor     =   &H000080FF&
      BorderStyle     =   6  '§∫πÍΩu
      BorderWidth     =   5
      FillColor       =   &H0080C0FF&
      FillStyle       =   0  'πÍ§ﬂ
      Height          =   6825
      Left            =   0
      Top             =   2940
      Width           =   14730
   End
End
Attribute VB_Name = "frmHostHis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ”ºﬁ≠∞ŸñºèÃÅFHOSTí êMóöóâÊñ 
' Ãß≤Ÿê≥éÆñºÅFfrmHostHis.frm
' Ãß≤ŸÇÃê‡ñæÅFHOSTí êMóöóÇÃì‡óeÇåüçıï\é¶Ç∑ÇÈÉÇÉjÉ^Å[âÊñ 
'
'                       FirstRev.   2009/03/31 By T.Tometsuka. ä˘ë∂ÇÃHSMSCommnicationHistory.frmÇâ¸ë¢
'                       Rev 00      2009/04/10 By T.Tometsuka. ÿÿ∞Ω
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

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'   íËêîêÈåæ (ã@î\ê›íË)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Const MDEF_SEARCH_NEWTOP        As Boolean = True   ' êVÇµÇ¢ï®Ç©ÇÁåüçıÃ◊∏ﬁ False:å√Ç™êÊ  True:êVÇ™êÊ
Private Const MDEF_VIEW_ADDMODE         As Boolean = True   ' åüçıåãâ í«â¡Ã◊∏ﬁ False:ëOÇ…ë}ì¸  True:å„Ç÷í«â¡
Private Const MDEF_CONFIG_FILE          As String = SYS_MAIN_DIR & SYS_SUB_DIR & SYS_INI_DIR & "MonitorSystem\" & "LIST3\" & "SEMI\" & "SessionDefine" & DEF_SEMILIB_TDF_FILEEXT
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'   íËêîêÈåæ (ä¬ã´í≤êÆ)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Const MDEF_LIST_FONT_HIGHT      As Long = 15        ' ÿΩƒ√∑ΩƒÇÃçÇÇ≥(Ç®ÇÊÇªÇÃÀﬂ∏æŸêîÅAå©Çƒî˜í≤êÆÇµÇƒ)
Private Const MDEF_DETAIL_FONT_HIGHT    As Long = 15        ' è⁄ç◊√∑ΩƒÇÃçÇÇ≥(Ç®ÇÊÇªÇÃÀﬂ∏æŸêîÅAå©Çƒî˜í≤êÆÇµÇƒ)
Private Const MDEF_ORIGINAL_HEIGHT      As Single = 9360    ' äÓñ{ª≤ΩﬁÇÃçÇÇ≥
Private Const MDEF_ORIGINAL_WIDTH       As Single = 14955   ' äÓñ{ª≤ΩﬁÇÃïù
Private Const MDEF_SPLITTER_COUNT       As Integer = 80     ' √∑ΩƒèëÇ´èoÇµéûÇÃãÊêÿÇËï∂éöêî
Private Const MDEF_SPLITTER_STRING      As String = "-"     ' √∑ΩƒèëÇ´èoÇµéûÇÃãÊêÿÇËï∂éö
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'   ïœêîêÈåæ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private WithEvents m_frmCSVSelect           As frmCSVSelect
Attribute m_frmCSVSelect.VB_VarHelpID = -1
Private m_blnCritical                       As Boolean
Private m_blnNoScroll                       As Boolean
Private mintDateIndex                       As Integer
Private mstrLogPath                         As String
Private mtypConfig                          As modSemiLibraryStdHis.T_SEMI_SessionConfigType
Private mclsOpal                            As New OpalClass
Private mclsDispList                        As New StringListClass
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubClearCalender
' ã@  î\ÅFì˙éûèåèÇÃèâä˙âª
' à¯  êîÅFInteger : ëŒè€≤›√ﬁØ∏Ω (-1:ëSÇƒ 0Å`:ëŒè€)
' ñﬂÇËílÅFÇ»Çµ
' ---------------------------------------------------------------------------
Private Sub zsubClearCalender(ByVal Target As Integer)

    Select Case Target
    
        Case -1 ' ëSÇƒ∏ÿ±
            lblPanel(0).Caption = vbNullString$
            lblPanel(1).Caption = vbNullString$
            cmbHour(0).ListIndex = -1
            cmbHour(1).ListIndex = -1
            If mthView.Visible Then
                mthView.Visible = False
            End If
            
        Case 0, 1 ' äJén/èIóπÇÃÇ¢Ç∏ÇÍÇ©ÇÃì˙éûÇÃÇ›∏ÿ±
            lblPanel(Target).Caption = vbNullString$
            cmbHour(Target).ListIndex = -1
            If mintDateIndex = Target And mthView.Visible Then
                mintDateIndex = -1
                mthView.Visible = False
            End If
            
    End Select

End Sub

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubSetCombo
' ã@  î\ÅFéûçè∫›ŒﬁÇÃèâä˙âª
' à¯  êîÅFÇ»Çµ
' ñﬂÇËílÅFÇ»Çµ
' ---------------------------------------------------------------------------
Private Sub zsubSetCombo()
    Dim intLp   As Integer

    For intLp% = 0 To 23
        Call cmbHour(0).AddItem(Format(intLp%, "00"))
        Call cmbHour(1).AddItem(Format(intLp%, "00"))
    Next intLp%

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFShowDisplay
' ã@  î\ÅFäOïîêßå‰ÇÃï\é¶äJén
' à¯  êîÅFForm : µ∞≈∞âÊñ 
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ShowDisplay(ByRef frmOwner As Form)

    If (frmOwner Is Nothing) Then
        Call Me.Show
    Else
        Call Me.Show(, frmOwner)
    End If
    
    Call CenterMovetoForm(Me)
    Call TopSetWindow(Me)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFchkStrmFilter_Click
' ã@  î\ÅFÃ®Ÿ¿∞¡™Ø∏ëÄçÏ
' à¯  êîÅFÇ»Çµ
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub chkStrmFilter_Click()

    mintDateIndex% = -1
    mthView.Visible = False
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFcmbHour_Click
' ã@  î\ÅFéûçè∫›ŒﬁëÄçÏ
' à¯  êîÅFä˘íËíl
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub cmbHour_Click(Index As Integer)
    Dim intH    As Integer
    
    ' ì˙ïtèåèãÛîíÇ©Ç¬éûçèèåèÇæÇØëIëÇµÇΩèÍçáÅAèåèÇÇ®ä©ÇﬂÇ≈ñ{ì˙Ç…ê›íË
    intH% = mclsOpal.CIntDef(cmbHour(Index%).Text, -1)
    If 0 <= intH% And intH% <= 23 Then
        If lblPanel(Index%).Caption = vbNullString$ Then
            lblPanel(Index%).Caption = Format(Now(), "yyyy-mm-dd")
            mintDateIndex% = -1
            mthView.Visible = False
        End If
    End If
        
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFcmdCls_Click
' ã@  î\ÅFì˙éûè¡ãéŒﬁ¿›
' à¯  êîÅFä˘íËíl
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub cmdCls_Click(Index As Integer)

    Call zsubClearCalender(Index%)
    
End Sub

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

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFcmdDate_Click
' ã@  î\ÅF∂⁄›¿ﬁ∞Œﬁ¿›èàóù
' à¯  êîÅFä˘íËíl
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub cmdDate_Click(Index As Integer)

    If 0 <= Index% And Index% <= 1 Then
            
        mthView.Value = Format(Now(), "YYYY-MM-DD")
        
        If Not mthView.Visible Or mintDateIndex <> Index Then
            mintDateIndex = Index%
            mthView.Top = fraSearchCondition.Top + lblPanel(mintDateIndex).Top + (lblPanel(mintDateIndex).Height / 2) + (Screen.TwipsPerPixelY * 4)
            mthView.Visible = True
        Else
            mintDateIndex = -1
            mthView.Visible = False
        End If
                
    End If

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFCMDExit_Click
' ã@  î\ÅFEXITÉ{É^Éìèàóù
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub cmdExit_Click()
    
    Call Unload(Me)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFcmdScroll_Click
' ã@  î\ÅFΩ∏€∞Ÿ ﬁ∞ëÄçÏ
' à¯  êîÅFä˘íËíl
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub cmdScroll_Click(Index As Integer)

    mintDateIndex% = -1
    mthView.Visible = False
    
    Select Case Index%

        Case 0, 1
            ' í èÌâÊñ ècÉXÉNÉçÅ[Éã
            Call subChangeVScrollBarValue(Index%, ListScroll(0))
            lstMsgIndex.SetFocus
            
        Case 2, 3
            ' è⁄ç◊âÊñ ècÉXÉNÉçÅ[Éã
            Call subChangeVScrollBarValue(Index% - 2, ListScroll(1))
    
    End Select

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFcmdSearch_Click
' ã@  î\ÅFåüçıŒﬁ¿›
' à¯  êîÅFÇ»Çµ
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub cmdSearch_Click()
    Dim intTxtLineCount As Integer
    Dim intTxtRows      As Integer
    Dim blnAns          As Boolean
    Dim blnF            As Boolean
    Dim blnAfterSet     As Boolean
    Dim dtmS            As Date
    Dim dtmE            As Date
    Dim strHS           As String
    Dim strHE           As String
    Dim strF            As String
    
    frmDBUtility.Enabled = False
    
    mintDateIndex% = -1
    mthView.Visible = False
    
    pgProgress.Min = 0
    pgProgress.Value = 0
    pgProgress.Max = 1
    
    ' fix_op åüçıÇµÇƒÇ»Ç¢éûÇ…ÉvÉçÉOÉåÉXÇâBÇ∑Ç…ÇÕà»â∫ÇóLå¯Ç…
    '        (çáÇÌÇπÇƒñ{ÉÇÉWÉÖÅ[ÉãÇÃëºÇÃ fix_op Ç‡å©Çƒ)
    If False Then
        pgProgress.Visible = True
    End If
    
    lstMsgIndex.Enabled = False
    txtMsgDetail.Enabled = False
    
    Call mclsDispList.Clear
    Call lstMsgIndex.Clear
    txtMsgDetail.Text = vbNullString$
    
    Call subChangeEnabledVScrollBar(False, cmdScroll(0), cmdScroll(1), ListScroll(0))
    Call subChangeEnabledVScrollBar(False, cmdScroll(2), cmdScroll(3), ListScroll(1))
    
    strHS = Format(mclsOpal.CIntDef(cmbHour(0).Text), "00") & ":00:00"
    strHE = Format(mclsOpal.CIntDef(cmbHour(1).Text, 23), "00") & ":59:59"
    
    ' äJénì˙éû
    If lblPanel(0).Caption <> vbNullString$ Then
        dtmS = mclsOpal.CDateDef(lblPanel(0).Caption & " " & strHS)
    Else
        dtmS = CDate(0)
    End If
    
    ' èIóπì˙éû
    If lblPanel(1).Caption <> vbNullString$ Then
        dtmE = mclsOpal.CDateDef(lblPanel(1).Caption & " " & strHE)
    Else
        dtmE = CDate(0)
    End If
    
    ' Ã®Ÿ¿∞
    strF = txtSearchItem.Text
    
    ' êßå‰“Øæ∞ºﬁÃ◊∏ﬁ
    blnF = (chkStrmFilter.Value <> 0)
    
    ' åüçıŸ∞ÃﬂãNìÆ
    m_blnCritical = True
    blnAns = zfunSearchListup(dtmS, dtmE, strF, blnF)
    
    lstMsgIndex.Enabled = True
    txtMsgDetail.Enabled = True
    
    ' ÿΩƒï\é¶ñ êœÇ©ÇÁÇÃçsêîÇÃåvéZ
    intTxtLineCount% = (lstMsgIndex.Height - 2 * Screen.TwipsPerPixelY) \ (MDEF_LIST_FONT_HIGHT * Screen.TwipsPerPixelY)
    
    ' ì‡ïÔÿΩƒª≤ΩﬁÇ©ÇÁÇÃçsêîÇÃéÊìæ
    intTxtRows% = lstMsgIndex.ListCount

    ' ëIëâÊñ ÉXÉNÉçÅ[ÉãÉoÅ[ÇÃEnabledêÿë÷
    If intTxtRows% < intTxtLineCount% Then
        ' ÉXÉNÉçÅ[ÉãÉoÅ[ñ≥å¯ (ï\é¶ÇÃí«â¡íÜÇæÇØÇ…ñ≥å¯âªÇ≥ÇÍÇÈéñÇÕñwÇ«ñ≥Ç¢Ç∆évÇ§Ç™)
        Call P_ScrollbarModule.subChangeEnabledVScrollBar(False, cmdScroll(0), cmdScroll(1), ListScroll(0))
    Else
        ' ÉXÉNÉçÅ[ÉãÉoÅ[óLå¯
        Call P_ScrollbarModule.subInitVScrollBarValue(ListScroll(0), 1, lstMsgIndex.ListCount, ListScroll(0).Value, 1, intTxtLineCount)
        Call P_ScrollbarModule.subChangeEnabledVScrollBar(True, cmdScroll(0), cmdScroll(1), ListScroll(0))
    End If

    blnAfterSet = False
    If 0 < lstMsgIndex.ListCount Then
        lstMsgIndex.ListIndex = 0
        blnAfterSet = True
    End If

ExitFunc:
    pgProgress.Min = 0
    pgProgress.Value = 0
    pgProgress.Max = 1
    
    ' fix_op åüçıÇµÇƒÇ»Ç¢éûÇ…ÉvÉçÉOÉåÉXÇâBÇ∑Ç…ÇÕà»â∫ÇóLå¯Ç…
    '        (çáÇÌÇπÇƒñ{ÉÇÉWÉÖÅ[ÉãÇÃëºÇÃ fix_op Ç‡å©Çƒ)
    If False Then
        pgProgress.Visible = False
    End If
    
    frmDBUtility.Enabled = True
    If blnAfterSet Then
        Call lstMsgIndex.SetFocus
    End If
End Sub

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzfunSearchListup
' ã@  î\ÅFåüçıÇ∆ï\é¶
' à¯  êîÅFDate    : ì˙ïtäJénèåè(éûçèâ¡ñ°)
'         Date    : ì˙ïtèIóπèåè(éûçèâ¡ñ°)
'         String  : Ã®Ÿ¿∞èåè
'         Boolean : êßå‰“Øæ∞ºﬁèåè
' ñﬂÇËílÅFBoolean : åãâ 
' ---------------------------------------------------------------------------
Private Function zfunSearchListup(ByVal dtmValueS As Date, _
                                  ByVal dtmValueE As Date, _
                                  ByVal strFilter As String, _
                                  ByVal blnCtrlMsg As Boolean) As Boolean
    Dim blnRet          As Boolean
    Dim blnAns          As Boolean
    Dim blnCtrlType     As Boolean
    Dim intCondHourS    As Integer
    Dim intCondHourE    As Integer
    Dim intTargetH      As Integer
    Dim lngFile         As Long
    Dim lngRecord       As Long
    Dim lngTotal        As Long
    Dim lngTargetYMD    As Long
    Dim lngCondYMDS     As Long
    Dim lngCondYMDE     As Long
    Dim dtmTarget       As Date
    Dim strTargetYMD    As String
    Dim strTargetH      As String
    Dim strTargetSF     As String
    Dim strTargetSFA    As String
    Dim strPath         As String
    Dim strFile         As String
    Dim pFileList       As New StringListClass
    Dim pFileBody       As New StringListClass
    Dim pLine           As New StringListClass
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    blnRet = False

    ' åüçıèåèîNåéì˙
    If dtmValueS <> CDate(0) Then
        lngCondYMDS& = mclsOpal.CLngDef(Format(dtmValueS, "YYYYMMDD"))
        intCondHourS% = mclsOpal.CIntDef(Format(dtmValueS, "HH"))
    Else
        lngCondYMDS& = 0&         ' ñ≥èåèéûÇÕÅuÇ¢Ç¬Ç©ÇÁÇ≈Ç‡Åv
        intCondHourS% = 0
    End If
    If dtmValueE <> CDate(0) Then
        lngCondYMDE& = mclsOpal.CLngDef(Format(dtmValueE, "YYYYMMDD"))
        intCondHourE% = mclsOpal.CIntDef(Format(dtmValueE, "HH"))
    Else
        lngCondYMDE& = 99999999  ' ñ≥èåèéûÇÕÅuÇ¢Ç¬Ç‹Ç≈Ç‡Åv
        intCondHourE% = 23
    End If
    
    ' €∏ﬁÇÃÃŸ ﬂΩÃß≤ŸëSóÒãì
    blnAns = mclsOpal.GetTreeFileList(mstrLogPath, DEF_SEMILIB_HIST_FILE_PREFIX$, pFileList)
    If Not blnAns Then
        Call pFileList.Clear
    End If
    
    ' Ãﬂ€∏ﬁ⁄ΩÇÃç≈ëÂílÇÕëSêîÇ™äÓèÄ
    lngTotal& = pFileList.Count
    If lngTotal <= 32767 Then
        pgProgress.Max = lngTotal&
    Else
        pgProgress.Max = 32767
    End If
    
    ' ëŒè€LOTåüçı
    If Not MDEF_SEARCH_NEWTOP Then
        lngFile& = 0&
    Else
        lngFile& = (pFileList.Count - 1)
    End If
    Do While (MDEF_SEARCH_NEWTOP And (0 <= lngFile&)) Or _
             (Not MDEF_SEARCH_NEWTOP And (lngFile& < pFileList.Count))
        
        If lngFile& <= 32767 Then
            If Not MDEF_SEARCH_NEWTOP Then
                pgProgress.Value = lngFile&
            Else
                pgProgress.Value = pgProgress.Max - lngFile
            End If
        Else
            pgProgress.Value = 32767
        End If
        
        DoEvents

        ' ëŒè€Ãß≤ŸÇ ﬂΩÇ∆Ã´Ÿ¿ﬁÇ÷ï™ó£
        If Not mclsOpal.ExtractFilePath(pFileList.Strings(lngFile&), strPath$, strFile$) Then
            ' ï™ó£Ç≈Ç´Ç»Ç¢Ãß≤Ÿñº
            GoTo FileNext
        End If
        
        ' ëŒè€Ãß≤ŸÇÃîNåéì˙Ã´Ÿ¿ﬁñºïîï™Ç∆éûçèïîï™ÇÃíäèo
        strTargetYMD$ = UCase(Mid(strPath$, Len(mstrLogPath$) + 2))
        strTargetH$ = Mid(strFile$, 5, 6)
        
        ' ì˙ïtÅEéûçèÃ´∞œØƒämîF
        If (Not (strTargetYMD$ Like "####\##\##")) Or (Not (strTargetH$ Like "######")) Then
            ' €∏ﬁÃ´∞œØƒÇ…äÓÇ√Ç≠Ã´Ÿ¿ﬁÇ≈ÇÕÇ»Ç¢
            GoTo FileNext
        End If
        
        ' ì˙ïtÅEéûçèÇîªíËâ¬î\Ç»ílÇ÷ïœä∑
        strTargetYMD$ = Mid(strTargetYMD, 1, 4) & Mid(strTargetYMD, 6, 2) & Mid(strTargetYMD, 9, 2)
        lngTargetYMD& = mclsOpal.CLngDef(strTargetYMD$, -1)
        intTargetH% = mclsOpal.CIntDef(Mid(strTargetH$, 1, 2), -1)
        
        ' ì˙ïtèåèîªíË
        If lngTargetYMD& < lngCondYMDS& Or lngCondYMDE& < lngTargetYMD& Then
            ' ì˙ïtîÕàÕäO
            GoTo FileNext
        End If
        
        ' ì˙ïtèåèÇÃäJénÇ∆àÍívÇµÇƒÇ¢ÇÈèÍçáÇÕéûçèèåèÇâ¡ñ°
        If lngTargetYMD& = lngCondYMDS& And intTargetH% < intCondHourS% Then
            ' éûçèÇ™(äJénì˙ÇÃ)äJénéûçèÇÊÇËëÅÇ¢
            GoTo FileNext
        End If
        
        ' ì˙ïtèåèÇÃèIóπÇ∆àÍívÇµÇƒÇ¢ÇÈèÍçáÇÕéûçèèåèÇâ¡ñ°
        If lngTargetYMD& = lngCondYMDE& And intCondHourE% < intTargetH% Then
            ' éûçèÇ™(èIóπì˙ÇÃ)èIóπéûçèÇÊÇËíxÇ¢
            GoTo FileNext
        End If

        ' éûçèñàÃß≤ŸéÊìæ
        blnAns = pFileBody.LoadFromFile(pFileList.Strings(lngFile&))
        If Not blnAns Then
            ' ì«ÇﬂÇ»Ç¢Ãß≤Ÿ
            GoTo FileNext
        End If
        
        If Not MDEF_SEARCH_NEWTOP Then
            lngRecord& = 0
        Else
            lngRecord& = (pFileBody.Count - 1)
        End If
        Do While (MDEF_SEARCH_NEWTOP And (0 < lngRecord&)) Or _
                 (Not MDEF_SEARCH_NEWTOP And (lngRecord& < pFileBody.Count))
                        
            ' ï™â
            pLine.CommaText = pFileBody.Strings(lngRecord&)
            
            ' ¿≤Ãﬂï èàóù
'            strTargetSF$ = UCase(Mid(pLine.Strings(0), 19, 6)) '20240801 allen fix
            strTargetSF$ = UCase(Mid(pLine.Strings(0), 21, 6))
            If (strTargetSF$ Like UCase("s*f*")) Then
                ' SFå^ÇÃèÍçáÅAÃ®Ÿ¿∞èåèîªíËé¿é{
                blnCtrlType = False
                If strFilter$ <> vbNullString$ Then
                    strTargetSFA$ = Mid(strTargetSF$, 1, 1) & Trim(CStr(mclsOpal.CIntDef(Mid(strTargetSF$, 2, 2)))) & _
                                   Mid(strTargetSF$, 4, 1) & Trim(CStr(mclsOpal.CIntDef(Mid(strTargetSF$, 5, 2))))
                    If (Not (strTargetSF$ Like UCase(strFilter$))) And (Not (strTargetSFA$ Like UCase(strFilter$))) Then
                        ' Ã®Ÿ¿∞Ç…àÍívÇπÇ∏
                        GoTo RecordNext
                    End If
                End If
            Else
                ' êßå‰å^ÇÃèÍçáÅA∫›ƒ€∞Ÿ“Øæ∞ºﬁèåèîªíËé¿é{
                blnCtrlType = True
                If Not blnCtrlMsg Then
                    ' ∫›ƒ€∞Ÿ“Øæ∞ºﬁñ≥å¯èÛë‘
                    GoTo RecordNext
                End If
            End If
        
            ' Å¶Ç±Ç±Ç‹Ç≈óàÇΩÇÁ⁄∫∞ƒﬁçÃópèåèÇ™ê¨óßÇµÇƒÇ¢ÇÈ
            
            ' √ﬁ∞¿Ã´∞œØƒí≤êÆ
'            strTargetYMD$ = Mid(pLine.Strings(0), 1, 17) '20240801 allen fix
            strTargetYMD$ = Mid(pLine.Strings(0), 1, 19)
            pLine.Strings(0) = pLine.Strings(0)
            If Not blnCtrlType Then
                If pLine.Count <= 1 Then
                    Call pLine.Add(strTargetYMD$ & " " & pLine.Strings(0))
                Else
                    pLine.Strings(1) = strTargetYMD$ & " " & pLine.Strings(1)
                End If
            Else
                If pLine.Count <= 1 Then
                    Call pLine.Add(strTargetYMD$ & " " & pLine.Strings(0))
                Else
                    pLine.Strings(1) = strTargetYMD$ & " " & pLine.Strings(0)
                End If
            End If
            
            ' ï\é¶ópÿΩƒÇ÷í«â¡
            Call Me.UpdateList(pLine.CommaText)
            
RecordNext:
            If Not MDEF_SEARCH_NEWTOP Then
                lngRecord& = lngRecord& + 1&
            Else
                lngRecord& = lngRecord& - 1&
            End If
            
            If Not m_blnCritical Then
                Exit Do
            End If
        Loop
    
FileNext:
        If Not MDEF_SEARCH_NEWTOP Then
            lngFile& = lngFile& + 1&
        Else
            lngFile& = lngFile& - 1&
        End If
        If Not m_blnCritical Then
            Exit Do
        End If
    Loop
    
    blnRet = True
    
ExitFunc:
    On Error GoTo 0
    zfunSearchListup = blnRet
Exit Function

ErrFunc:
    blnRet = False
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFForm_Click
' ã@  î\ÅFÃ´∞—∏ÿØ∏
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_Click()

    mintDateIndex = -1
    mthView.Visible = False
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFForm_Load
' ã@  î\ÅFÃ´∞—€∞ƒﬁ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_Load()
    Dim lngAns              As Long
    Dim lngArrayTBIndex()   As Long
    Dim strArrayTBTag()     As String

    Set m_frmCSVSelect = New frmCSVSelect
    '
    ReDim lngArrayTBIndex(4)
    ReDim strArrayTBTag(4)

    lngArrayTBIndex(0) = CLng(eToolFunction.eTBR_Separator)
    lngArrayTBIndex(1) = CLng(eToolFunction.eTBR_ExitSub)
    lngArrayTBIndex(2) = CLng(eToolFunction.eTBR_Separator)
    lngArrayTBIndex(3) = CLng(eToolFunction.eTBR_Text)
    lngArrayTBIndex(4) = CLng(eToolFunction.eTBR_Search)

    ' ÉcÅ[?ÉoÅ[?ä˙âª
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayTBIndex&, strArrayTBTag$)

    Call zsubClearCalender(-1)
    Call zsubSetCombo

    Call lstMsgIndex.Clear
    txtMsgDetail.Text = vbNullString$
    

    ' âpåÍ
    Me.Caption = UCase("HOST History")
    lblOpTitle.Caption = UCase$("HOST History")
    lblSearchCondition.Caption = " Search Condition "
    cmdSearch.Caption = "SEARCH(&S)"
    cmdExit.Caption = "EXIT(&X)"
    lblSearchItem(0).Caption = "Search Start Time :"
    lblSearchItem(1).Caption = "Search End   Time :"
    lblSearchItem(2).Caption = "Stream Funtion Filter :"
    '
    cmdDate(0).Caption = vbNullString$
    cmdDate(1).Caption = vbNullString$
    cmdCls(0).Caption = vbNullString$
    cmdCls(1).Caption = vbNullString$
    
    ' É{É^?Ç…BMPÇì«Ç›?Ç‹Ç∑
    cmdDate(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Calender).strFileName)
    cmdDate(1).Picture = LoadPicture(ToolBerBmpData(eTBR_Calender).strFileName)
    cmdCls(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Clear).strFileName)
    cmdCls(1).Picture = LoadPicture(ToolBerBmpData(eTBR_Clear).strFileName)
    cmdDate(0).ToolTipText = ToolBerBmpData(eTBR_Calender).strText$
    cmdDate(1).ToolTipText = ToolBerBmpData(eTBR_Calender).strText$
    cmdCls(0).ToolTipText = ToolBerBmpData(eTBR_Clear).strText$
    cmdCls(1).ToolTipText = ToolBerBmpData(eTBR_Clear).strText$
    
    ' ÉXÉN?Å[?ÉoÅ[ÇÃ?ä˙âª
    Call subChangeEnabledVScrollBar(False, cmdScroll(0), cmdScroll(1), ListScroll(0))
    Call subChangeEnabledVScrollBar(False, cmdScroll(2), cmdScroll(3), ListScroll(1))
    
    If SYS_TOUCH_PANEL_ENABLED Then
        Call zsubChangeVisibleMenu(False)
    End If

    ' ?ÉOê›íËÇéÊìæ
    lngAns& = modSemiLibraryStdHis.SEMILIB_SessionConfigLoad(MDEF_CONFIG_FILE$, mtypConfig)

    If lngAns& <> 0& Then
        ' éÊìæÉG?Å[?ÇÕä˘íËílÇ≈ìÆçÏÇ≥ÇπÇÈ(íAÇµÅA?çıëŒè€ÉfÅ[É^ÇÃï€ë∂à íuÇÕì¡íËÇ≈Ç´Ç»Ç¢ÇÃÇ≈?çı?â ÇÕèoÇ»Ç¢)
        cmdSearch.Enabled = False
    Else
        mstrLogPath$ = mtypConfig.strHistoryRoot
    End If
    
    pgProgress.Min = 0
    pgProgress.Value = 0
    pgProgress.Max = 1
    pgProgress.Visible = True
    '
    Me.Top = 0
    Me.Left = 0
    
    ' fix_op ?çıÇµÇƒÇ»Ç¢?Ç…Év?ÉO?ÉXÇâBÇ∑Ç…ÇÕà»â∫ÇóLå¯Ç…
    '        (?ÇÌÇπÇƒñ{?ÉW?Å[?ÇÃëºÇÃ fix_op Ç‡å©Çƒ)
    If False Then
        pgProgress.Visible = False
    End If

    '20181101 akliu πw≥]∑Ì§— 00-23
    lblPanel(0).Caption = Format(Now, "yyyy-mm-dd")
    lblPanel(1).Caption = Format(Now, "yyyy-mm-dd")
    cmbHour(0).ListIndex = 0
    cmbHour(1).ListIndex = 23
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFForm_Resize
' ã@  î\ÅFÃ´∞—ÇÃÿª≤Ωﬁ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_Resize()
    Dim intTxtRows          As Integer ' çsêî
    Dim intTxtLineCount     As Integer ' LineCount
    Dim blnFormPosSet       As Boolean
    
    Err.Clear: On Local Error Resume Next

    ' ëSëÃç≈è¨ª≤ΩﬁÇÃãKêß
    If Me.Width < MDEF_ORIGINAL_WIDTH! Then
         Me.Width = MDEF_ORIGINAL_WIDTH!
    End If

    If Me.Height < MDEF_ORIGINAL_HEIGHT! Then
        Me.Height = MDEF_ORIGINAL_HEIGHT!
    End If

    ' ì‡ë§Õﬁ∞ΩÇÃçXêV
    shpMain.Top = fraSearchCondition.Top + fraSearchCondition.Height + (Screen.TwipsPerPixelY * 4)
    shpMain.Width = Me.ScaleWidth
    shpMain.Height = Me.ScaleHeight - shpMain.Top

    ' ç∂ë§ÿΩƒÇÃà íuåàÇﬂ
    lstMsgIndex.Top = shpMain.Top + (Screen.TwipsPerPixelY * 12)
    lstMsgIndex.Height = shpMain.Height - (Screen.TwipsPerPixelY * 24)
    
    ' âEë§è⁄ç◊√∑ΩƒÇÃà íuåàÇﬂ
    txtMsgDetail.Top = lstMsgIndex.Top
    txtMsgDetail.Height = lstMsgIndex.Height
    txtMsgDetail.Width = shpMain.Width - (txtMsgDetail.Left + (Screen.TwipsPerPixelX * 12))

    ' ÉXÉNÉçÅ[ÉãÉoÅ[ÇÃÉäÉTÉCÉY
    Call subInitVScrollBarPos(lstMsgIndex, cmdScroll(0), cmdScroll(1), ListScroll(0), 0, -ListScroll(0).Width)
    Call subInitVScrollBarPos(txtMsgDetail, cmdScroll(2), cmdScroll(3), ListScroll(1), 0, -ListScroll(1).Width)

    ' ÿΩƒï\é¶ñ êœÇ©ÇÁÇÃçsêîÇÃåvéZ
    intTxtLineCount% = (lstMsgIndex.Height - 2 * Screen.TwipsPerPixelY) \ (MDEF_LIST_FONT_HIGHT * Screen.TwipsPerPixelY)
    
    ' ì‡ïÔÿΩƒª≤ΩﬁÇ©ÇÁÇÃçsêîÇÃéÊìæ
    intTxtRows% = lstMsgIndex.ListCount

    ' ëIëâÊñ ÉXÉNÉçÅ[ÉãÉoÅ[ÇÃEnabledêÿë÷
    If intTxtRows% < intTxtLineCount% Then
        ' ÉXÉNÉçÅ[ÉãÉoÅ[ñ≥å¯
        Call P_ScrollbarModule.subChangeEnabledVScrollBar(False, cmdScroll(0), cmdScroll(1), ListScroll(0))
    Else
        ' ÉXÉNÉçÅ[ÉãÉoÅ[óLå¯
        Call P_ScrollbarModule.subInitVScrollBarValue(ListScroll(0), 1, lstMsgIndex.ListCount, ListScroll(0).Value, 1, intTxtLineCount%)
        Call P_ScrollbarModule.subChangeEnabledVScrollBar(True, cmdScroll(0), cmdScroll(1), ListScroll(0))
    End If

    ' √∑Ωƒï\é¶ñ êœÇ©ÇÁÇÃçsêîÇÃåvéZ
    intTxtLineCount% = (txtMsgDetail.Height - 2 * Screen.TwipsPerPixelY) \ (MDEF_DETAIL_FONT_HIGHT& * Screen.TwipsPerPixelY)
    
    ' ì‡ïÔ√∑Ωƒª≤ΩﬁÇ©ÇÁÇÃçsêîÇÃéÊìæ
    intTxtRows% = SendMessage(txtMsgDetail.hWnd, EM_GETLINECOUNT, 0, 0)

    ' è⁄ç◊âÊñ ÉXÉNÉçÅ[ÉãÉoÅ[ÇÃEnabledêÿë÷
    If intTxtRows% < intTxtLineCount% Then
        ' ÉXÉNÉçÅ[ÉãÉoÅ[ñ≥å¯
        Call subChangeEnabledVScrollBar(False, cmdScroll(2), cmdScroll(3), ListScroll(1))
    Else
        ' ÉXÉNÉçÅ[ÉãÉoÅ[óLå¯
        Call P_ScrollbarModule.subInitVScrollBarValue(ListScroll(1), 1, intTxtRows - intTxtLineCount%, 1, intTxtLineCount%)
        Call subChangeEnabledVScrollBar(True, cmdScroll(2), cmdScroll(3), ListScroll(1))
    End If

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFForm_KeyDown
' ã@  î\ÅFÃ´∞—ÇÃ∑∞ì¸óÕ
' à¯  êîÅFä˘íËíl
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    
    If Shift = 0 Then
        Select Case KeyCode%
            Case vbKeyEscape
                If mthView.Visible Then
                    KeyCode = 0
                    mintDateIndex% = -1
                    mthView.Visible = False
                    Exit Sub
                End If
                
                ' fix_op [ESC]ÉLÅ[Ç≈ï¬Ç∂ÇÈèàóùÇÇ‚ÇﬂÇÈÇ…ÇÕà»â∫ÇóLå¯Ç…
                If m_blnCritical Then
                    ' ESCâüÇ≥ÇÍë„ë÷èàóù
                    m_blnCritical = False
                    Exit Sub
                Else
                    Call cmdExit_Click
                End If
        End Select
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFForm_Unload
' ã@  î\ÅFÃ´∞—±›€∞ƒﬁèàóù
' à¯  êîÅFä˘íËíl
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_Unload(Cancel As Integer)

    ' ÉtÉHÅ[ÉÄÇ™ÉçÅ[ÉhÇ≥ÇÍÇƒÇ¢ÇÈÇ©í≤Ç◊ÇÈ
    If IsLoadForm(dlgKeyBoard) = True Then
        Call Unload(dlgKeyBoard)
    End If
    
    Set m_frmCSVSelect = Nothing

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFfraSearchCondition_Click
' ã@  î\ÅFèåèÃ⁄∞—∏ÿØ∏
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub fraSearchCondition_Click()

    mintDateIndex% = -1
    mthView.Visible = False
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFlblOpTitle_Click
' ã@  î\ÅF¿≤ƒŸ◊ÕﬁŸ∏ÿØ∏
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub lblOpTitle_Click()

    mintDateIndex% = -1
    mthView.Visible = False

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFlblOpTitle_DblClick
' ã@  î\ÅF¿≤ƒŸ◊ÕﬁŸòAë≈
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub lblOpTitle_DblClick()

    ' fix_op óöóåüçıå≈óLÇÃ ﬁ∞ºﬁÆ›ï\é¶ÇèoÇ∑Ç…ÇÕà»â∫ÇóLå¯Ç…
    If False Then
        Call MsgBox("SECS History Search Tool. " & vbCrLf & _
                    "Version - 1.00", " ")
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFlblPanel_Click
' ã@  î\ÅFì˙ïtèåè ﬂ»Ÿ∏ÿØ∏
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub lblPanel_Click(Index As Integer)

    mintDateIndex% = -1
    mthView.Visible = False
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFlblPanel_DblClick
' ã@  î\ÅFì˙ït◊ÕﬁŸÇÃòAë≈èàóù
' à¯  êîÅFä˘íËíl
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub lblPanel_DblClick(Index As Integer)

    Call cmdDate_Click(Index%)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFlblSearchCondition_Click
' ã@  î\ÅFåüçıèåè◊ÕﬁŸ∏ÿØ∏
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub lblSearchCondition_Click()

    mintDateIndex% = -1
    mthView.Visible = False

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFlblSearchItem_Click
' ã@  î\ÅFΩƒÿ∞—Ãß›∏ºÆ›èåè◊ÕﬁŸ∏ÿØ∏
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub lblSearchItem_Click(Index As Integer)

    mintDateIndex% = -1
    mthView.Visible = False

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFListScroll_Change
' ã@  î\ÅFΩ∏€∞ŸçXêV
' à¯  êîÅFä˘íËíl
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub ListScroll_Change(Index As Integer)
    Dim intLp               As Integer
    Static intOldValue(1)   As Integer
    
    mintDateIndex% = -1
    mthView.Visible = False
    
    Select Case Index%
        
        Case 0
            If Not m_blnNoScroll Then
            ' âÊñ ÇÃÉXÉNÉçÅ[Éã
            With ListScroll(0)
                If .Value = .Max Then
                    ' ç≈â∫íiÇÃéû
                    Call SendMessage(lstMsgIndex.hWnd, WM_VSCROLL&, SB_BOTTOM&, 0)
                ElseIf .Value = .Min Then
                    ' ç≈è„íiÇÃéû
                    Call SendMessage(lstMsgIndex.hWnd, WM_VSCROLL&, SB_TOP&, 0)
                Else
                    ' íÜä‘çsÇÃéû
                    If intOldValue(0) < .Value Then
                        ' â∫ÉXÉNÉçÅ[ÉãÉ{É^ÉìÇÃéû
                        Call SendMessage(lstMsgIndex.hWnd, WM_VSCROLL&, SB_LINEDOWN&, 1)
                    ElseIf intOldValue(0) > .Value Then
                        ' è„ÉXÉNÉçÅ[ÉãÉ{É^ÉìÇÃéû
                        Call SendMessage(lstMsgIndex.hWnd, WM_VSCROLL&, SB_LINEUP&, 1)
                    End If
                End If
            End With
            End If
            ' ëIëèÛë‘Ç…ÉZÉbÉg
            If 0 <= ListScroll(0).Value Then
                If ListScroll(0).Value < lstMsgIndex.ListCount Then
                    lstMsgIndex.ListIndex = ListScroll(0).Value
                Else
                    lstMsgIndex.ListIndex = (lstMsgIndex.ListCount - 1)
                End If
            Else
                lstMsgIndex.ListIndex = 0
            End If
                
            Call lstMsgIndex_Click
    
        Case 1
            ' è⁄ç◊âÊñ ÇÃÉXÉNÉçÅ[Éã
            Call subChangeTextBoxScroll(txtMsgDetail, ListScroll(Index%).Value, intOldValue(1))
    
    End Select
    
    intOldValue(Index) = ListScroll(Index%).Value

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFListScroll_Scroll
' ã@  î\ÅFΩ∏€∞Ÿà⁄ìÆ
' à¯  êîÅFä˘íËíl
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub ListScroll_Scroll(Index As Integer)

    Call ListScroll_Change(Index%)

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFlstMsgIndex_Click
' ã@  î\ÅF“Øæ∞ºﬁÿΩƒëIë
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub lstMsgIndex_Click()
    Dim intPos  As Integer
    Dim lngLine As Long
    Dim pLine   As New StringListClass

    mintDateIndex% = -1
    mthView.Visible = False
    
    pLine.Delimiter = "|"
    
    intPos% = lstMsgIndex.ListIndex
    If 0 <= intPos% Then
        pLine.CommaText = mclsDispList.Strings(intPos)
        pLine.Delimiter = vbCrLf
        txtMsgDetail.Text = pLine.CommaText
    Else
        txtMsgDetail.Text = vbNullString$
    End If
    
    lngLine& = (txtMsgDetail.Height - 2 * Screen.TwipsPerPixelY) \ (MDEF_DETAIL_FONT_HIGHT& * Screen.TwipsPerPixelY)

    If SendMessage(txtMsgDetail.hWnd, EM_GETLINECOUNT, 0, 0) < lngLine Then
        
        Call subChangeEnabledVScrollBar(False, cmdScroll(2), cmdScroll(3), ListScroll(1))
    Else
        Call subInitTextBoxScroll(ListScroll(1), txtMsgDetail, lngLine&, , lngLine&)
        Call subChangeEnabledVScrollBar(True, cmdScroll(2), cmdScroll(3), ListScroll(1))
    End If
    
    If ListScroll(0).Enabled Then
        If ListScroll(0).Min <= intPos% And intPos% <= ListScroll(0).Max Then
            m_blnNoScroll = True
            ListScroll(0).Value% = intPos%
            m_blnNoScroll = False
        End If
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFm_frmCSVSelect_cmdExec
' ã@  î\ÅFCSV(√∑Ωƒ)Ãß≤Ÿï€ë∂èàóù
' à¯  êîÅFInteger : ã@î\î‘çÜ
'         String  : ï€ë∂Ãß≤Ÿñº
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub m_frmCSVSelect_cmdExec(ByVal intExec As Integer, ByVal strFile As String)
    Dim lngMax  As Long
    Dim lngLp   As Long
    Dim pLine   As New StringListClass
    Dim pFile   As New StringListClass
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    If strFile$ = vbNullString$ Then
        ' ∑¨›æŸÇ≥ÇÍÇΩ?
        GoTo ExitFunc
    End If
    
    If intExec% = 1 Then
        ' TextèëÇ´èoÇµ
        If 0 < mclsDispList.Count& Then
            ' èâä˙âª
            Call pFile.Clear
            pFile.Delimiter$ = vbCrLf$
            lngMax& = mclsDispList.Count&
            lngLp& = 0
            Do While lngLp& < lngMax&
                ' ◊≤›éÛÇØópÇÃ√ﬁÿ–¿ÇïœçX(Å® "|")
                pLine.Delimiter$ = "|"
                pLine.CommaText$ = mclsDispList.Strings$(lngLp&)
                If 1 < pLine.Count& Then
                    ' S/Fç\ë¢ï∂éöóÒóLÇË
                    pLine.Delimiter$ = vbCrLf$ ' ◊≤›éÛÇØópÇÃ√ﬁÿ–¿ÇçƒïœçX("|" Å® vbCrLf)
                End If
                
                ' ï€ë∂ópÿΩƒÇ…í«â¡ (√ﬁ∞¿,ΩÃﬂÿØ¿çs)
                Call pFile.Add&(pLine.CommaText$)
                Call pFile.Add(vbCrLf$ & String$(MDEF_SPLITTER_COUNT%, MDEF_SPLITTER_STRING$) & vbCrLf$)
                
                lngLp& = lngLp& + 1&
            Loop
            
            If (UCase(Trim(strFile$)) Like UCase("*.CSV")) Then
                strFile$ = Left$(strFile$, Len(strFile$) - 3) & "TXT"
            Else
                strFile$ = strFile$ & ".TXT"
            End If
            
            ' √ﬁ∞¿èÄîıäÆóπ,Ãß≤Ÿï€ë∂
            Call pFile.SaveToFile(strFile$)
        End If
    End If
    
ExitFunc:
    On Error GoTo 0
    Me.Enabled = True
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFmthView_DateClick
' ã@  î\ÅF∂⁄›¿ﬁ∞ì˙ïtëIë
' à¯  êîÅFä˘íËíl
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub mthView_DateClick(ByVal DateClicked As Date)
    
    If mintDateIndex% < 0 Or 1 < mintDateIndex% Then
        mintDateIndex% = -1
        mthView.Visible = False
        Exit Sub
    End If
    
    lblPanel(mintDateIndex%).Caption = Format$(DateClicked, "yyyy-mm-dd")
    If cmbHour(mintDateIndex).Text = vbNullString$ Then
        If mintDateIndex = 0 Then
            cmbHour(mintDateIndex%).ListIndex = 0
        Else
            cmbHour(mintDateIndex%).ListIndex = 23
        End If
    End If
    '
    If mintDateIndex% = 0 Then
        mintDateIndex% = -1
        mthView.Visible = False
    Else
        mintDateIndex% = -1
        mthView.Visible = False
    End If

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFpgProgress_Click
' ã@  î\ÅFÃﬂ€∏ﬁ⁄Ω ﬁ∞∏ÿØ∏
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub pgProgress_Click()

    mintDateIndex% = -1
    mthView.Visible = False

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFtlbMenu_ButtonClick
' ã@  î\ÅF¬∞Ÿ ﬁ∞Œﬁ¿›èàóù
' à¯  êîÅFä˘íËíl
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

    mintDateIndex% = -1
    mthView.Visible = False
    
    Select Case Button.Tag
        Case eToolFunction.eTBR_ExitSub
            Call cmdExit_Click
        Case eToolFunction.eTBR_Text
            Call cmdCSV_Click
        Case eToolFunction.eTBR_Search
            Call cmdSearch_Click
    End Select

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFForm_QueryUnload
' ã@  î\ÅFÃ´∞—±›€∞ƒﬁíºëOèàóù
' à¯  êîÅFä˘íËíl
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    
    Call mclsDispList.Clear
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFUpdateList
' ã@  î\ÅFäOïîÇ©ÇÁÇÃçsí«â¡çXêV
' à¯  êîÅFString : çs√ﬁ∞¿
' ñﬂÇËílÅFÇ»Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub UpdateList(ByVal strDispLine As String)
    Dim strList         As String
    Dim strDetail       As String
    Dim pList           As New StringListClass
    Dim pDetail         As New StringListClass
    
    ' îªíË
    If Trim(strDispLine$) = vbNullString$ Then
        Exit Sub
    End If
    
    ' ï™â  Refer to SemiControl.SessionCtrl_NotifyMsgMon(Monitor:SemiControl.frm) h.tokieda
    pList.Delimiter$ = ","
    pList.CommaText$ = Trim(strDispLine$)
    
    strList = pList.Strings(0)
    Call pList.Delete(0)
    
    pDetail.Delimiter$ = DEF_SEMILIB_HIST_FILE_DELIMIT$
    strDetail$ = pList.CommaText

    ' í«â¡
    If Not MDEF_VIEW_ADDMODE Then
        Call mclsDispList.Insert(0, strDetail$)
        Call lstMsgIndex.AddItem(strList, 0)
    Else
        Call mclsDispList.Add(strDetail$)
        Call lstMsgIndex.AddItem(strList$)
    End If

End Sub

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubChangeVisibleMenu
' ã@  î\ÅF“∆≠∞ï\é¶ëÄçÏ
' à¯  êîÅFBoolean : ï\é¶íl
' ñﬂÇËílÅFÇ»Çµ
' ---------------------------------------------------------------------------
Private Sub zsubChangeVisibleMenu(ByVal blnVisible As Boolean)

    ' ÉÅÉjÉÖÅ[ÉoÅ[ÇÃï\é¶ê›íË
    cmdExit.Visible = blnVisible
    cmdCSV.Visible = blnVisible
    cmdSearch.Visible = blnVisible
    
    ' ÉtÉHÅ[ÉÄÉTÉCÉYÇÃèCê≥
    Me.Width = Me.Width - Me.ScaleWidth + shpMain.Left + shpMain.Width
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFtxtMsgDetail_Click
' ã@  î\ÅF“Øæ∞ºﬁè⁄ç◊√∑Ωƒ∏ÿØ∏
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub txtMsgDetail_Click()

    mintDateIndex% = -1
    mthView.Visible = False

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFtxtSearchItem_Click
' ã@  î\ÅFΩƒÿ∞—Ãß›∏ºÆ›èåè√∑Ωƒ∏ÿØ∏
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub txtSearchItem_Click()

    mintDateIndex% = -1
    mthView.Visible = False
    
    ' KBDÉtÉHÅ[ÉÄÇ™ÉçÅ[ÉhÇ≥ÇÍÇƒÇ¢ÇÈÇ©í≤Ç◊ÇƒèoÇ∑
    If IsLoadForm(dlgKeyBoard) = True Then
        Call Unload(dlgKeyBoard)
    End If
    
    Call InPutKeyBoard(txtSearchItem, INPUTFLAG_TXT, txtSearchItem.MaxLength, , , True)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFtxtSearchItem_DblClick
' ã@  î\ÅFΩƒÿ∞—Ãß›∏ºÆ›Ã®Ÿ¿∞√∑ΩƒòAë≈
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub txtSearchItem_DblClick()
    '
End Sub
