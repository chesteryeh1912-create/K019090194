VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmHostEventReportView 
   BorderStyle     =   3  '¬˘Ωu©T©wπÔ∏‹§Ë∂Ù
   Caption         =   "HOST EVENT REPORT SEND (S6F11) LIST VIEWER"
   ClientHeight    =   9765
   ClientLeft      =   885
   ClientTop       =   2115
   ClientWidth     =   14385
   ControlBox      =   0   'False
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
   Icon            =   "frmHostEvent.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   40.688
   ScaleMode       =   4  '¶r§∏
   ScaleWidth      =   119.875
   Tag             =   "HostEventReportView"
   Begin VB.VScrollBar ListScroll 
      Height          =   8160
      Index           =   0
      Left            =   12030
      TabIndex        =   4
      Top             =   1320
      Visible         =   0   'False
      Width           =   555
   End
   Begin VB.PictureBox picList 
      Height          =   3615
      Index           =   2
      Left            =   8025
      ScaleHeight     =   3555
      ScaleWidth      =   555
      TabIndex        =   34
      Top             =   5865
      Width           =   615
      Begin VB.CommandButton cmdTip0 
         Caption         =   "Å»"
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
         Index           =   2
         Left            =   0
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   40
         Top             =   0
         Width           =   555
      End
      Begin VB.CommandButton cmdTip1 
         Caption         =   "Å…"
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
         Index           =   2
         Left            =   0
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   39
         Top             =   3030
         Width           =   555
      End
      Begin VB.CommandButton cmdPage1 
         Caption         =   "Å…"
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
         Index           =   2
         Left            =   0
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   38
         Top             =   2475
         Width           =   555
      End
      Begin VB.CommandButton cmdPage0 
         Caption         =   "Å»"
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
         Index           =   2
         Left            =   0
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   37
         Top             =   555
         Width           =   555
      End
      Begin VB.CommandButton cmdScroll1 
         Caption         =   "Å…"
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
         Index           =   2
         Left            =   0
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   36
         Top             =   1920
         Visible         =   0   'False
         Width           =   555
      End
      Begin VB.CommandButton cmdScroll0 
         Caption         =   "Å»"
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
         Index           =   2
         Left            =   0
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   35
         Top             =   1110
         Visible         =   0   'False
         Width           =   555
      End
   End
   Begin VB.PictureBox picList 
      Height          =   8175
      Index           =   0
      Left            =   13740
      ScaleHeight     =   8115
      ScaleWidth      =   570
      TabIndex        =   27
      Top             =   1320
      Width           =   630
      Begin VB.CommandButton cmdScroll0 
         Caption         =   "Å»"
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
         Left            =   0
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   33
         Top             =   1125
         Width           =   555
      End
      Begin VB.CommandButton cmdScroll1 
         Caption         =   "Å…"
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
         Left            =   0
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   32
         Top             =   1680
         Width           =   555
      End
      Begin VB.CommandButton cmdPage0 
         Caption         =   "Å»"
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
         Left            =   0
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   31
         Top             =   555
         Width           =   555
      End
      Begin VB.CommandButton cmdPage1 
         Caption         =   "Å…"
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
         Left            =   0
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   30
         Top             =   2235
         Width           =   555
      End
      Begin VB.CommandButton cmdTip1 
         Caption         =   "Å…"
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
         Left            =   0
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   29
         Top             =   2790
         Width           =   555
      End
      Begin VB.CommandButton cmdTip0 
         Caption         =   "Å»"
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
         Left            =   0
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   28
         Top             =   0
         Width           =   555
      End
   End
   Begin VB.PictureBox picList 
      Height          =   4035
      Index           =   1
      Left            =   8040
      ScaleHeight     =   3975
      ScaleWidth      =   555
      TabIndex        =   20
      Top             =   1335
      Width           =   615
      Begin VB.CommandButton cmdTip1 
         Caption         =   "Å…"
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
         Left            =   0
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   26
         Top             =   3435
         Width           =   555
      End
      Begin VB.CommandButton cmdPage1 
         Caption         =   "Å…"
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
         Left            =   0
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   25
         Top             =   2880
         Width           =   555
      End
      Begin VB.CommandButton cmdScroll1 
         Caption         =   "Å…"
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
         Left            =   0
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   24
         Top             =   2325
         Visible         =   0   'False
         Width           =   555
      End
      Begin VB.CommandButton cmdScroll0 
         Caption         =   "Å»"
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
         Left            =   0
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   23
         Top             =   1125
         Visible         =   0   'False
         Width           =   555
      End
      Begin VB.CommandButton cmdPage0 
         Caption         =   "Å»"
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
         Left            =   0
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   22
         Top             =   555
         Width           =   555
      End
      Begin VB.CommandButton cmdTip0 
         Caption         =   "Å»"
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
         Left            =   0
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   21
         Top             =   0
         Width           =   555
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
      Index           =   5
      Left            =   6435
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   15
      Top             =   6645
      Visible         =   0   'False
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
      Index           =   4
      Left            =   6435
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   14
      Top             =   6075
      Visible         =   0   'False
      Width           =   555
   End
   Begin VB.VScrollBar ListScroll 
      Height          =   2655
      Index           =   2
      Left            =   5700
      TabIndex        =   13
      Top             =   6030
      Visible         =   0   'False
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
      Left            =   12870
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   12
      Top             =   2685
      Visible         =   0   'False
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
      Left            =   12870
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   11
      Top             =   3240
      Visible         =   0   'False
      Width           =   555
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  'πÔªÙ™Ì≥Ê§W§Ë
      Height          =   630
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   14385
      _ExtentX        =   25374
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
   Begin VB.ListBox ReportIdList 
      BackColor       =   &H00008000&
      BeginProperty Font 
         Name            =   "Consolas"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   3360
      Left            =   0
      TabIndex        =   7
      Top             =   5850
      Width           =   8670
   End
   Begin VB.PictureBox DispPicture 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Consolas"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   8190
      Left            =   8760
      ScaleHeight     =   33.875
      ScaleMode       =   4  '¶r§∏
      ScaleWidth      =   41.625
      TabIndex        =   5
      Top             =   1320
      Width           =   5055
   End
   Begin Threed.SSPanel SpeedBar 
      Height          =   495
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   14385
      _Version        =   65536
      _ExtentX        =   25374
      _ExtentY        =   873
      _StockProps     =   15
      ForeColor       =   -2147483640
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   2
      BorderWidth     =   5
      Alignment       =   4
      Autosize        =   1
      Begin Threed.SSCommand CMDExit 
         Cancel          =   -1  'True
         Height          =   495
         Left            =   0
         TabIndex        =   2
         Top             =   0
         Width           =   1455
         _Version        =   65536
         _ExtentX        =   2566
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "E&XIT"
         ForeColor       =   -2147483640
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   14.25
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
      End
      Begin Threed.SSCommand DefaultCMD 
         Height          =   495
         Left            =   1440
         TabIndex        =   8
         Top             =   0
         Width           =   1455
         _Version        =   65536
         _ExtentX        =   2566
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "&DEFAULT"
         ForeColor       =   -2147483640
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   14.25
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
      End
      Begin Threed.SSCommand DeleteCMD 
         Height          =   495
         Left            =   2880
         TabIndex        =   9
         Top             =   0
         Width           =   1395
         _Version        =   65536
         _ExtentX        =   2461
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "D&ELETE"
         ForeColor       =   -2147483640
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   14.25
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
      End
   End
   Begin VB.VScrollBar ListScroll 
      Height          =   3390
      Index           =   1
      Left            =   5775
      TabIndex        =   16
      Top             =   1470
      Visible         =   0   'False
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
      Left            =   6510
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   17
      Top             =   1530
      Visible         =   0   'False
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
      Index           =   3
      Left            =   6510
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   18
      Top             =   2100
      Visible         =   0   'False
      Width           =   555
   End
   Begin VB.ListBox CEIDList 
      BackColor       =   &H00FF0000&
      BeginProperty Font 
         Name            =   "Consolas"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   4020
      Left            =   0
      TabIndex        =   19
      Top             =   1320
      Width           =   8685
   End
   Begin VB.Label ReportIdTitle 
      BorderStyle     =   1  '≥ÊΩu©T©w
      Caption         =   "Report-ID <RPTID>"
      Height          =   315
      Left            =   0
      TabIndex        =   6
      Top             =   5505
      Width           =   8700
   End
   Begin VB.Label ListLabel 
      BorderStyle     =   1  '≥ÊΩu©T©w
      Caption         =   "List Structure"
      Height          =   315
      Left            =   8760
      TabIndex        =   3
      Top             =   960
      Width           =   5595
   End
   Begin VB.Label CEIDTitle 
      BorderStyle     =   1  '≥ÊΩu©T©w
      Caption         =   "Event Name                                 DATAID     CEID"
      BeginProperty Font 
         Name            =   "Consolas"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   0
      TabIndex        =   0
      Top             =   960
      Width           =   8700
   End
   Begin VB.Menu EditMenu 
      Caption         =   "&MENU"
      Begin VB.Menu DefaultItem 
         Caption         =   "Default"
         Shortcut        =   ^D
      End
      Begin VB.Menu DeleteItem 
         Caption         =   "Delete"
         Shortcut        =   ^E
      End
      Begin VB.Menu SenItem 
         Caption         =   "-"
      End
      Begin VB.Menu ExitItem 
         Caption         =   "E&XIT"
         Shortcut        =   ^Q
      End
   End
End
Attribute VB_Name = "frmHostEventReportView"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ÉEÉFÉnÅ[îçó£ëïíu
'
'           [ Host Event Report View Form ]
'
'
'============================================================================

Option Explicit
' S6F11ÇÃç\ë¢Çï\é¶Ç∑ÇÈ
'
' <<<<< Const >>>>>
Private Const DEFP_MY_PWFUNCNO1         As Integer = 641
'
Private Const FUNC_LOGIN                As Integer = 0
Private Const FUNC_EXEC                 As Integer = 1
Private Const FUNC_EDIT                 As Integer = 2
'
Private Const RPTID_MAX                 As Long = 9&

' ÉçÉOÉÅÉbÉZÅ[ÉW
Private Const DEF_OPLOG_FUNCTION_NAME_ENG   As String = "Host event list operation."
Private Const DEF_OPLOG_FUNCTION_NAME_JPN   As String = "Host event list operation."  ''  "ÉzÉXÉgÉCÉxÉìÉgÉäÉXÉgëÄçÏ"

Private Enum AuthStateConst
    AUTH_NONE = 0                           'ñ¢îFèÿ
    AUTH_NOW = 1                            'îFèÿíÜ
    AUTH_FINISHED = 2                       'îFèÿçœÇ›
    AUTH_STATUS_EXEC = 0
    AUTH_STATUS_EDIT = 1
End Enum

Private Enum eToolButton
    eTB_Separator1 = 1
    eTB_ExitSub
End Enum

Private WithEvents m_frmPassIn      As frmPasswordInput
Attribute m_frmPassIn.VB_VarHelpID = -1

Private m_hPassIn                   As Integer
Private m_intPassMode               As Integer  'FUNC_EXEC:ãNìÆéû FUNC_EDIT:ï“èWéû
Private m_intAuthState(0 To 1)      As Integer  'îFèÿèÛë‘Åi0:Ç‹Çæ 1:îFèÿíÜ 2:îFèÿçœÇ›)
'
Private CeidSelectNo            As Integer
Private ReportIdSelectNo        As Integer
'
Private sTitle()                As String
Private sCeid()                 As String
Private sDataid()               As String
Private sRptIDList()            As String
Private DisplayFlag             As Integer
Private DisplayTopPos           As Integer
Private DisplayMaxLine          As Integer
' Ins. 2015/11/04 Y.Tanabe ***>
Private m_blnNoScroll           As Boolean
'<***
' ----------------------------------------------------------------------

'îFèÿÉXÉeÉCÉ^ÉXÇÃê›íË
Private Property Let AuthState(ByVal Index As Integer, ByVal State As AuthStateConst)

    m_intAuthState(Index) = State

End Property
' ----------------------------------------------------------------------

'îFèÿÉXÉeÉCÉ^ÉXÇÃéÊìæ
Private Property Get AuthState(ByVal Index As Integer) As AuthStateConst

    AuthState = m_intAuthState%(Index)

End Property
' ----------------------------------------------------------------------

Private Property Let PassMode(ByVal intMode As Integer)

    m_intPassMode = intMode%

End Property
' ----------------------------------------------------------------------

Private Property Get PassMode() As Integer

    PassMode = m_intPassMode

End Property
' ----------------------------------------------------------------------

Private Sub OpenPasswordForm()
    
    Dim intResult       As Integer
    Dim intLevel        As Integer
    '
    If AuthState(AUTH_STATUS_EXEC) = AUTH_NONE Then

        Me.Enabled = False
        ' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
        Call subToolBarEnableChange(False)

        'PassInÇÃêVÇµÇ¢ÉnÉìÉhÉãÇéÊìæÇ∑ÇÈÅB
        m_hPassIn = GetNewPassInHandle()

        'PassInÉtÉHÅ[ÉÄÇ÷ÇÃéQè∆ÇéÊìæÇ∑ÇÈÅB
        Set m_frmPassIn = GetPassInFormInstance(m_hPassIn)

        'îFèÿÉåÉxÉãÇÃéÊìæ
        intLevel% = GetFunctionPasswordLevel(DEFP_MY_PWFUNCNO1)

        'ÉpÉXÉèÅ[Éhì¸óÕÉ`ÉFÉbÉNÇçsÇ§
        intResult% = password.PasswordCheck%(m_hPassIn%, intLevel%, , , , Me)
        If intResult% = 0 Then
            If m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NONE Then
                m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NOW
            End If
        Else
            Call m_frmPassIn_AuthTerminate(PASS_AUTH_NG)
        End If
    End If

End Sub
'----------------------------------------------------------------------------

Private Sub Form_Activate()

    If PassMode = FUNC_EXEC Then
        If AuthState(AUTH_STATUS_EXEC) = AUTH_NONE Then
            '
        End If
    End If

End Sub
'----------------------------------------------------------------------------

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)

    If KeyCode = vbKeyEscape Then
        '
        Call CMDExit_Click
        '
    End If

End Sub
'----------------------------------------------------------------------------

Private Sub m_frmPassIn_AuthTerminate(intResult As PasswordAuthResultConst)

    'ÉnÉìÉhÉãÇÃäJï˙
    Call password.ReleasePassInHandle(m_hPassIn)
    Set m_frmPassIn = Nothing

    'ì¸óÕÇÃãñâ¬
    Me.Enabled = True
    ' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
    Call subToolBarEnableChange(True)

    If PassMode = FUNC_LOGIN Then
    ElseIf PassMode = FUNC_EXEC Then
        Select Case intResult
            Case PASS_AUTH_NG
                AuthState(AUTH_STATUS_EXEC) = AUTH_NONE
            Case PASS_AUTH_OK, PASS_AUTH_SUPERUSER
                AuthState(AUTH_STATUS_EXEC) = AUTH_FINISHED
        End Select
    End If

End Sub
'----------------------------------------------------------------------------

Private Sub CeidList_Click()

    If -1 < CEIDList.ListIndex Then
        ListScroll(1).Value = CEIDList.ListIndex
    End If

    CeidSelectNo% = CEIDList.ListIndex + 1
    If CeidSelectNo% <= 0 Then Exit Sub

    ReportIdList.ListIndex = -1
    If CeidSelectNo% > 0 Then
        ListScroll(0).Value = 1
        Call DrawEventList
        ' Ins. 2015/11/13 Y.Tanabe ***>
        Call subChangeScrollbar(0)
        '<***
    End If

End Sub
'----------------------------------------------------------------------------

Private Sub CeidList_KeyPress(KeyAscii As Integer)

    If KeyAscii% = &HD Then
        Call CeidList_Click
    End If

End Sub
'----------------------------------------------------------------------------

Private Sub CMDExit_Click()

    Unload Me

End Sub
'----------------------------------------------------------------------------

Private Sub DefaultItem_Click()

    ' É{É^Éìñ¢égóp
    
End Sub
'----------------------------------------------------------------------------

Private Sub DeleteItem_Click()

    ' É{É^Éìñ¢égóp

End Sub
'----------------------------------------------------------------------------

Private Sub DispPicture_Paint()

    CeidSelectNo% = CEIDList.ListIndex + 1
    If CeidSelectNo% > 0 Then
        Call DrawEventList
    End If

End Sub
'----------------------------------------------------------------------------

Private Sub ExitItem_Click()

    Call CMDExit_Click

End Sub
'----------------------------------------------------------------------------

Private Sub Form_Load()

    Dim lngArrayIndex()     As Long
    Dim strArrayTag()       As String

    ' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
    ReDim lngArrayIndex&(1)
    ReDim strArrayTag$(1)

    lngArrayIndex&(0) = eTBR_Separator
    lngArrayIndex&(1) = eTBR_ExitSub

    ' ÉcÅ[ÉãÉoÅ[èâä˙âª
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&, strArrayTag$)

    Call subInitForm

    ' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
    If SYS_TOUCH_PANEL_ENABLED Then _
        Call subChangeVisibleMenu(False)
    '
    PassMode = FUNC_EXEC
    AuthState(AUTH_STATUS_EXEC) = AUTH_NONE
    '
    
    ' Ins. 2015/11/13 by Y.Tanabe ***>
    Call P_ScrollbarModule.subInitPosFrame(picList(0), _
                                      cmdScroll0(0), cmdScroll1(0), _
                                      cmdPage0(0), cmdPage1(0), _
                                      cmdTip0(0), cmdTip1(0), _
                                      0, -107 _
                                     )
    Call subChangeScrollbar(0)
    Call P_ScrollbarModule.subInitPosFrame(picList(1), _
                                      cmdScroll0(1), cmdScroll1(1), _
                                      cmdPage0(1), cmdPage1(1), _
                                      cmdTip0(1), cmdTip1(1), _
                                      0, -60 _
                                     )
    Call subChangeScrollbar(1)
    Call P_ScrollbarModule.subInitPosFrame(picList(2), _
                                      cmdScroll0(2), cmdScroll1(2), _
                                      cmdPage0(2), cmdPage1(2), _
                                      cmdTip0(2), cmdTip1(2), _
                                      0, -60 _
                                     )
    Call subChangeScrollbar(2)
    ' <***
    Call CenterMovetoForm(Me)
    Call TopSetWindow(Me)
    '
End Sub
'----------------------------------------------------------------------------

Private Sub DrawEventList()

    Dim Ip1             As Integer
    Dim Ip2             As Integer
    Dim intMax1         As Integer
    Dim intMax2         As Integer
    Dim ICount          As Integer
    Dim Rptid           As Long
    Dim Msg             As String
    Dim sRptIDList      As String

    DispPicture.Cls
    ListLabel.Caption$ = "List Structure"
    '
    If CeidSelectNo% <= 0 Then Exit Sub
    '
    ListLabel.Caption$ = "List Structure <CEID:" & Trim$(sCeid$(CeidSelectNo%)) & ">"
    Call CEIDDisplayMaxCount
    '
    DispPicture.CurrentX = 1
    ICount% = ICount% + 1
    Msg$ = "<DATAID>:" & Trim$(sDataid$(CeidSelectNo%))
    GoSub LDrawEventList_Display
    '
    DispPicture.CurrentX = 1
    ICount% = ICount% + 1
    Msg$ = "  <CEID>:" & Trim$(sCeid$(CeidSelectNo%))
    GoSub LDrawEventList_Display
    '
    intMax1% = g_clsEventCtrl.ListCEID.UnitByIndex(CeidSelectNo% - 1).RptidCount&
    
    For Ip1% = 1 To intMax1%
        If g_clsEventCtrl.ListCEID.UnitByIndex(CeidSelectNo% - 1).RptidName(Ip1% - 1) = "" Then
            Exit Sub
        Else
            Rptid& = CLng(g_clsEventCtrl.ListCEID.UnitByIndex(CeidSelectNo% - 1).RptidName(Ip1% - 1))
        End If
        '
        ICount% = ICount% + 1
        DispPicture.CurrentX = 13
        Msg$ = "<RPTID" & Format$(Ip1%, "00") & ">:" & CStr(Rptid&)
        GoSub LDrawEventList_Display
        '
        intMax2% = g_clsEventCtrl.ListRPTID.UnitByRptid(Rptid&).VidCount&
        
        For Ip2% = 1 To intMax2%
            If g_clsEventCtrl.ListRPTID.UnitByRptid(Rptid&).VidName(Ip2% - 1) <> "" Then
                ICount% = ICount% + 1
                DispPicture.CurrentX = 26
                Msg$ = "<VID" & Format$(Ip2%, "00") & ">:" & Right$("0000" & CStr(g_clsEventCtrl.ListRPTID.UnitByRptid(Rptid&).VidName(Ip2% - 1)), 4)
                GoSub LDrawEventList_Display
            Else
                Exit For
            End If
        Next Ip2%
    Next Ip1%
    '
    Exit Sub
    '
LDrawEventList_Display:

     If ICount% >= DisplayTopPos% And ICount% <= DisplayMaxLine% Then
        DispPicture.Print Msg$
    End If
    If ICount% >= DisplayMaxLine% Then
        Exit Sub
    End If

Return

End Sub
'----------------------------------------------------------------------------

Private Sub ListScrollChange(Index As Integer)

    DisplayFlag% = 1
    If Index = 0 Then
        If CeidSelectNo% > 0 Then
            Call DrawEventList
        Else
            Call DrawReportIdList
        End If
        '
        DisplayFlag% = 0
        DisplayTopPos% = ListScroll(Index).Value
    End If

End Sub
'----------------------------------------------------------------------------

Private Sub ListScroll_Change(Index As Integer)

    Select Case Index
        Case 0
            If DisplayFlag% = 1 Then Exit Sub
            Call ListScrollChange(Index)
        Case 1
            'CEIDList.ListIndex = ListScroll(1).Value
            'Call P_ScrollbarModule.subVScrollGrid(gridParamOffLine(Index%), ListScroll(Index%))
            If CEIDList.TopIndex > ListScroll(Index%).Value Then
                CEIDList.TopIndex = ListScroll(Index%).Value
            End If
        Case 2
            'ReportIdList.ListIndex = ListScroll(2).Value
            If ReportIdList.TopIndex > ListScroll(Index%).Value Then
                ReportIdList.TopIndex = ListScroll(Index%).Value
            End If

    End Select
    
End Sub
'----------------------------------------------------------------------------

Private Sub ListScroll_Scroll(Index As Integer)

    Select Case Index
        Case 0
            If DisplayFlag% = 1 Then Exit Sub
            Call ListScrollChange(Index)
        Case 1
            CEIDList.ListIndex = ListScroll(1).Value
        Case 2
            ReportIdList.ListIndex = ListScroll(2).Value
    End Select

End Sub
'----------------------------------------------------------------------------

Private Sub CEIDDisplayMaxCount()

    Dim ICount      As Integer
    Dim Ip1         As Long
    Dim Ip2         As Long
    Dim lngMax1     As Long
    Dim lngMax2     As Long
    Dim Rptid       As Long
    '
    If CeidSelectNo% <= 0 Then Exit Sub
    '
    lngMax1& = g_clsEventCtrl.ListCEID.UnitByIndex(CeidSelectNo% - 1).RptidCount&
    '
    ICount% = ICount% + 1
    '
    ICount% = ICount% + 1
    '
    For Ip1& = 1& To lngMax1&
        If g_clsEventCtrl.ListCEID.UnitByIndex(CeidSelectNo% - 1).RptidName(Ip1& - 1) = "" Then
            Exit For
        Else
            Rptid& = CLng(g_clsEventCtrl.ListCEID.UnitByIndex(CeidSelectNo% - 1).RptidName(Ip1& - 1))
        End If
        '
        ICount% = ICount% + 1
        '
        lngMax2& = g_clsEventCtrl.ListRPTID.UnitByRptid(Rptid&).VidCount&
        
        For Ip2& = 0& To lngMax2& - 1&
            If g_clsEventCtrl.ListRPTID.UnitByRptid(Rptid&).VidName(Ip2&) <> "" Then
                ICount% = ICount% + 1
            Else
                Exit For
            End If
        Next Ip2&
    Next Ip1&
    '
LCEIDDisplayMaxCount_CountEnd:

    If ICount% >= DispPicture.Height Then
        ' Del. 2015/11/13 by Y.Tanabe ***>
        'cmdScroll(0&).Enabled = True
        'cmdScroll(1&).Enabled = True
        ' <***
        With ListScroll(0)
            .Enabled = True
            .Min = 1
            .Max = ICount% - DispPicture.Height - 1
            .SmallChange = 1
            .LargeChange = DispPicture.Height + (cmdScroll(0&).Height / 2)
            DisplayTopPos% = .Value
        End With
    Else
        ' Del. 2015/11/13 by Y.Tanabe ***>
        'cmdScroll(0&).Enabled = False
        'cmdScroll(1&).Enabled = False
        ' <***
        ListScroll(0).Enabled = False
    End If
    '
    DisplayMaxLine% = ICount%
    '
End Sub
'----------------------------------------------------------------------------

Private Sub SetReportIdList()

    Dim L1                  As Long
    Dim ReportIdCountMax    As Long
    '
    ' ÉGÉâÅ[Ç≈óéÇøÇ»Ç¢ÇÊÇ§Ç…Ç∑ÇÈ
    On Error Resume Next

    ReportIdCountMax& = g_clsEventCtrl.ListRPTID.UnitCount&
    '
    ReDim sRptIDList$(1& To ReportIdCountMax&)
    '
    ReportIdList.Clear
    '
    If ReportIdCountMax& > 0 Then
        ReportIdList.Enabled = True
        
        If ReportIdCountMax& >= RPTID_MAX& Then
            ListScroll(2).Enabled = True
            ' Del. 2015/11/13 by Y.Tanabe ***>
            'cmdScroll(4).Enabled = True
            'cmdScroll(5).Enabled = True
            ' <***
        Else
            ListScroll(2).Enabled = False
            ' Del. 2015/11/13 by Y.Tanabe ***>
            'cmdScroll(4).Enabled = False
            'cmdScroll(5).Enabled = False
            ' <***
        End If
        
        For L1& = 1 To ReportIdCountMax&
            sRptIDList$(L1&) = g_clsEventCtrl.ListRPTID.UnitByIndex(L1& - 1&).strRptid$
            ReportIdList.AddItem g_clsEventCtrl.ListRPTID.UnitByIndex(L1& - 1&).strRptid$
        Next L1&
        
        With ListScroll(2)
            .Min = 0
            .Max = ReportIdList.ListCount - 1
            .LargeChange = 9
            .SmallChange = 1
        End With

    Else
        ReportIdList.Enabled = False
        ListScroll(2).Enabled = False
        ' Del. 2015/11/13 by Y.Tanabe ***>
        'cmdScroll(4).Enabled = False
        'cmdScroll(5).Enabled = False
        ' <***
    End If
    '
End Sub
'----------------------------------------------------------------------------

Private Sub ReportIdList_Click()

    ReportIdSelectNo% = ReportIdList.ListIndex + 1
    If ReportIdSelectNo% <= 0 Then Exit Sub

    CEIDList.ListIndex = -1
    If ReportIdSelectNo% > 0 Then
        ListScroll(0).Value = 1
        Call DrawReportIdList
        ' Ins. 2015/11/13 Y.Tanabe ***>
        Call subChangeScrollbar(0)
        '<***
    End If

    If -1 < ReportIdList.ListIndex Then
        ListScroll(2).Max = ReportIdList.ListCount - 1
        ListScroll(2).Value = ReportIdList.ListIndex
    End If

End Sub
'----------------------------------------------------------------------------

Private Sub DrawReportIdList()
    
    Dim ICount      As Integer
    Dim Ip1         As Long
    Dim lngMax      As Long
    Dim Msg         As String
    Dim Rptid       As String
    Dim Vid         As String
    '
    DispPicture.Cls
    ListLabel.Caption$ = "List Structure"
    '
    If ReportIdSelectNo% <= 0 Then Exit Sub
    '
    Rptid$ = sRptIDList$(ReportIdSelectNo%)
    '
    ListLabel.Caption$ = "List Structure <RPTID:" & Trim$(Rptid$) & ">"
    Call RPTIDDisplayMaxCount
    '
    DispPicture.CurrentX = 1
    ICount% = ICount% + 1
    Msg$ = "<RPTID>:" & Trim$(Rptid$)
    GoSub LDrawReportIdList_Display
    
    If g_clsEventCtrl.ListRPTID.UnitCount& = 0& Then
        Exit Sub
    End If
    '
    If g_clsEventCtrl.ListRPTID.UnitByRptid(CLng(Rptid$)).VidCount& = 0 Then
        ICount% = ICount% + 1
        DispPicture.CurrentX = 13
        Msg$ = "Error"
        GoSub LDrawReportIdList_Display
        Exit Sub
    End If
    '
    lngMax& = g_clsEventCtrl.ListRPTID.UnitByRptid(CLng(Rptid$)).VidCount&
    For Ip1& = 1& To lngMax&
        If g_clsEventCtrl.ListRPTID.UnitByRptid(CLng(Rptid$)).VidName(Ip1& - 1) <> "" Then
            ICount% = ICount% + 1
            DispPicture.CurrentX = 13
            Vid$ = Right$("0000" & g_clsEventCtrl.ListRPTID.UnitByRptid(CLng(Rptid$)).VidName(Ip1& - 1), 4)
            Msg$ = "<VID" & Format$(Ip1&, "00") & ">:" & Vid$
            GoSub LDrawReportIdList_Display
        Else
            Exit For
        End If
    Next Ip1&
    '
    Exit Sub
    '
LDrawReportIdList_Display:

    If ICount% >= DisplayTopPos% And ICount <= DisplayMaxLine% Then
        DispPicture.Print Msg$
    End If
    If ICount% >= DisplayMaxLine% Then
        Exit Sub
    End If

Return

End Sub
'----------------------------------------------------------------------------

Private Sub RPTIDDisplayMaxCount()
    
    Dim ICount      As Integer
    Dim Ip1         As Long
    Dim lngMax      As Long
    Dim Rptid       As Long
    '
    If ReportIdSelectNo% <= 0 Then Exit Sub
    '
    ICount% = ICount% + 1
    '
    Rptid& = CLng(sRptIDList$(ReportIdSelectNo%))
    
    If g_clsEventCtrl.ListRPTID.UnitCount& = 0& Then
        Exit Sub
    End If
    
    If g_clsEventCtrl.ListRPTID.UnitByRptid(Rptid&).VidCount& = 0 Then
        ICount% = ICount% + 1
        GoTo LRPTIDDisplayMaxCount_CountEnd
    End If
    '
    lngMax& = g_clsEventCtrl.ListRPTID.UnitByRptid(Rptid&).VidCount&
    For Ip1& = 1& To lngMax&
        If g_clsEventCtrl.ListRPTID.UnitByRptid(Rptid&).VidName(Ip1& - 1) <> "" Then
            ICount% = ICount% + 1
        Else
            Exit For
        End If
    Next Ip1&
    '
LRPTIDDisplayMaxCount_CountEnd:

    If ICount% >= DispPicture.Height Then
        ' Del. 2015/11/13 by Y.Tanabe ***>
        'cmdScroll(0&).Enabled = True
        'cmdScroll(1&).Enabled = True
        ' <***
        With ListScroll(0)
            .Enabled = True
            .Min = 1
            .Max = ICount% - DispPicture.Height - 1
            .SmallChange = 1
            .LargeChange = DispPicture.Height
             DisplayTopPos% = .Value
        End With
    Else
        ' Del. 2015/11/13 by Y.Tanabe ***>
        'cmdScroll(0&).Enabled = False
        'cmdScroll(1&).Enabled = False
        ' <***
        ListScroll(0).Enabled = False
    End If
    '
    DisplayMaxLine% = ICount%
    '
End Sub
'----------------------------------------------------------------------------

Private Sub ReportIdList_KeyPress(KeyAscii As Integer)

    If KeyAscii% = &HD Then
        Call ReportIdList_Click
    End If

End Sub
'----------------------------------------------------------------------------

' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

    Select Case Button.Tag
        Case eTBR_ExitSub                   ' èIóπ(Exit)
            Call ExitItem_Click
    End Select

End Sub
'----------------------------------------------------------------------------

' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
Private Sub subToolBarEnableChange(ByVal blnEnabled As Boolean)

    With tlbMenu
        .Buttons(eToolButton.eTB_ExitSub).Enabled = blnEnabled    ' èIóπ(Exit)
    End With

End Sub
'----------------------------------------------------------------------------

' ÉÅÉjÉÖÅ[ÇÃï\é¶êÿë÷
Private Sub subChangeVisibleMenu(ByVal blnVisible As Boolean)

    ' ÉÅÉjÉÖÅ[ÉoÅ[ÇÃï\é¶ê›íË
    EditMenu.Visible = blnVisible

    ' ÉtÉHÅ[ÉÄÇÃçÇÇ≥ê›íË
    If Not blnVisible Then
        Me.Height = Me.Height - 255
    Else
        Me.Height = Me.Height + 270
    End If
End Sub
'----------------------------------------------------------------------------

' ÉRÉ}ÉìÉhÉ{É^ÉìÇ…ÇÊÇÈÉXÉNÉçÅ[ÉãÉoÅ[ÇÃílïœçX
Private Sub subChangeScrollValue(Index As Integer)

    Select Case Index
        Case 0, 2, 4         ' ècÉXÉNÉçÅ[ÉãÉoÅ[Up
            With ListScroll((Index%) / 2)
                If .Value <= .SmallChange Then
                    .Value = .Min
                Else
                    .Value = .Value - .SmallChange
                End If
            End With
        Case 1, 3, 5         ' ècÉXÉNÉçÅ[ÉãÉoÅ[Down
            With ListScroll((Index - 1) / 2)
                If .Max - .SmallChange < .Value Then
                    .Value = .Max
                Else
                    .Value = .Value + .SmallChange
                End If
            End With
    End Select

End Sub
'----------------------------------------------------------------------------

' Del. 2015/11/13 by Y.Tanabe ***>
'' ÉXÉNÉçÅ[ÉãÉ{É^ÉìÉNÉäÉbÉNéû
'Private Sub cmdScroll_Click(Index As Integer)
'
'    Call subChangeScrollValue(Index)
'
'End Sub
''----------------------------------------------------------------------------
' <***

' ÉtÉHÅ[ÉÄÇÃèâä˙âª
Private Sub subInitForm()

    Dim Ip1             As Long
    Dim lngCEIDMax      As Long
    Dim lngDataIDMax    As Long
    Dim S1              As String

    SpeedBar.Visible = False

    Call GetCEIDData(sTitle$(), sDataid$(), sCeid$())
    
    lngCEIDMax& = g_clsEventCtrl.ListCEID.UnitCount&

    CEIDList.Clear
    
    For Ip1& = 1& To lngCEIDMax&
        S1$ = sTitle$(Ip1&) & sDataid$(Ip1&) & Space(4) & sCeid$(Ip1&)
        CEIDList.AddItem S1$
    Next Ip1&
    '
    Call SetReportIdList

    ' ÉXÉNÉçÅ[ÉãÉoÅ[ÇÃèâä˙âª
    ' Ins. 2015/11/13 by Y.Tanabe ***>
    DisplayMaxLine% = 0
    With ListScroll(0)
        .LargeChange = 35
        .SmallChange = 1
    End With
    ' <***
    With ListScroll(1)
        ' Rep. 2015/11/13 by Y.Tanabe ***>
        '.LargeChange = 11
        '.SmallChange = 1
        .LargeChange = 14
        .SmallChange = 1
        ' <***
        
        .Min = 0
        .Max = CEIDList.ListCount - 1
    End With
    '
    With ListScroll(2)
        .LargeChange = 9
        .SmallChange = 1
        .Min = 0
        .Max = ReportIdList.ListCount - 1
    End With
    '
    ' Del. 2015/11/13 by Y.Tanabe ***>
    'cmdScroll(0&).Enabled = False
    'cmdScroll(1&).Enabled = False
    ' <***
    ListScroll(0).Enabled = False

    DisplayTopPos% = 1
    DisplayFlag% = 0
    '
    CeidSelectNo% = 0
    ReportIdSelectNo% = 0
    '
    ' Del. 2015/11/13 by Y.Tanabe ***>
    '' ÉXÉNÉçÅ[ÉãÉ{É^ÉìÇÃÉAÉCÉRÉìèâä˙âª
    'Call subInitVScrollButtonIcon(cmdScroll(0&), cmdScroll(1&))
    'Call subInitVScrollButtonIcon(cmdScroll(2), cmdScroll(3))
    'Call subInitVScrollButtonIcon(cmdScroll(4), cmdScroll(5))
    ' <***
    
End Sub
'----------------------------------------------------------------------------

Private Sub GetCEIDData(lpTitle$(), lpDATAID$(), lpCEID$())
    '
    Dim L1          As Long
    Dim lngCEIDMax  As Long
    '
    lngCEIDMax& = g_clsEventCtrl.ListCEID.UnitCount&

    ReDim sTitle$(1& To lngCEIDMax&)
    ReDim sCeid$(1& To lngCEIDMax&)
    ReDim sDataid(1& To lngCEIDMax&)
    '
    For L1& = 1& To lngCEIDMax&
        lpTitle$(L1&) = Left$(g_clsEventCtrl.ListDATAID.UnitByIndex(L1& - 1&).TitleName$ & Space(37), 37)
        lpDATAID$(L1&) = g_clsEventCtrl.ListDATAID.UnitByIndex(L1& - 1&).IDString$
        lpCEID$(L1&) = Right$(Space(3) & g_clsEventCtrl.ListCEID.UnitByIndex(L1& - 1&).strCEID$, 3)
    Next L1&
End Sub

' Ins. 2015/11/04 Y.Tanabe ***>
' ---------------------------------------------------------------------------
' ä÷êîñºÅFsubChangeScrollbar
' ã@  î\ÅFΩ∏€∞Ÿ ﬁ∞ÇÃílïœçX
' à¯  êîÅFInteger : ≤›√ﬁØ∏Ωî‘çÜ
' ---------------------------------------------------------------------------
Private Sub subChangeScrollbar(ByVal intTab As Integer)

    Dim intLp1          As Integer
    Dim lngGridWidth    As Long
    Dim lngRow          As Long
    Dim ListCEID        As ListBox
    Select Case intTab
        Case 0
            
            Call P_ScrollbarModule.subChangeEnabled2( _
                                            DisplayMaxLine%, ListScroll(intTab%).LargeChange, _
                                            cmdScroll0(intTab%), cmdScroll1(intTab%), _
                                            cmdPage0(intTab%), cmdPage1(intTab%), _
                                            cmdTip0(intTab%), cmdTip1(intTab%) _
                                                       )
            Call subChangeScrollValue(intTab)
        Case 1
            Set ListCEID = CEIDList
            ' ÉXÉNÉçÅ[ÉãÉoÅ[ÅAÉXÉNÉçÅ[ÉãÉ{É^Éìà íuÇÃèâä˙âª
            With ListCEID
                If .Enabled = True Then
                    Call P_ScrollbarModule.subChangeEnabled2( _
                                            .ListCount, ListScroll(intTab%).LargeChange, _
                                            cmdScroll0(intTab%), cmdScroll1(intTab%), _
                                            cmdPage0(intTab%), cmdPage1(intTab%), _
                                            cmdTip0(intTab%), cmdTip1(intTab%) _
                                                       )
                Else
                    Call subScrollDisEnable(intTab)
                End If
                Call P_ScrollbarModule.subInitVScrollBarValue(ListScroll(intTab%), 0, .ListCount - 1, .ListIndex)
            End With

            Set ListCEID = Nothing
        Case 2
            Set ListCEID = ReportIdList
            ' ÉXÉNÉçÅ[ÉãÉoÅ[ÅAÉXÉNÉçÅ[ÉãÉ{É^Éìà íuÇÃèâä˙âª
            With ListCEID
                If .Enabled = True Then
                    Call P_ScrollbarModule.subChangeEnabled2( _
                                            .ListCount, ListScroll(intTab%).LargeChange, _
                                            cmdScroll0(intTab%), cmdScroll1(intTab%), _
                                            cmdPage0(intTab%), cmdPage1(intTab%), _
                                            cmdTip0(intTab%), cmdTip1(intTab%) _
                                                       )
                Else
                    Call subScrollDisEnable(intTab)
                End If
                Call P_ScrollbarModule.subInitVScrollBarValue(ListScroll(intTab%), 0, .ListCount - 1, .ListIndex)
            End With

            Set ListCEID = Nothing
    End Select
End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ä÷êîñºÅFcmdScroll0_Click
' ã@  î\ÅFè„Ω∏€∞Ÿ(Ω∏€∞Ÿ0)Œﬁ¿›âüâ∫éû≤Õﬁ›ƒ
' à¯  êîÅFInteger : ≤›√ﬁØ∏Ωî‘çÜ
' ---------------------------------------------------------------------------
Private Sub cmdScroll0_Click(Index As Integer)
    If m_blnNoScroll Then Exit Sub
    Select Case Index
        Case 0
            Call subChangeScrollValueUp(Index, 0)
        Case 1
            Call P_ScrollbarModule.subChangeVScrollBarValue(0, ListScroll(Index%))
        Case 2
            Call P_ScrollbarModule.subChangeVScrollBarValue(0, ListScroll(Index%))
        Case Else
    End Select
End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ä÷êîñºÅFcmdScroll0_Click
' ã@  î\ÅFâ∫Ω∏€∞Ÿ(Ω∏€∞Ÿ1)Œﬁ¿›âüâ∫éû≤Õﬁ›ƒ
' à¯  êîÅFInteger : ≤›√ﬁØ∏Ωî‘çÜ
' ---------------------------------------------------------------------------
Private Sub cmdScroll1_Click(Index As Integer)
    Select Case Index
        Case 0
            Call subChangeScrollValueDown(Index, 0)
        Case 1
            If m_blnNoScroll Then Exit Sub
            Call P_ScrollbarModule.subChangeVScrollBarValue(1, ListScroll(Index%))
            If ListScroll(Index%).Value > CEIDList.TopIndex + (ListScroll(Index%).LargeChange - 1) Then
                CEIDList.TopIndex = CEIDList.TopIndex + 1
            End If
        Case 2
            Call P_ScrollbarModule.subChangeVScrollBarValue(1, ListScroll(Index%))
            If ListScroll(Index%).Value > ReportIdList.TopIndex + (ListScroll(Index%).LargeChange - 1) Then
                ReportIdList.TopIndex = ReportIdList.TopIndex + 1
            End If
        Case Else
    End Select
   
End Sub
'------------------------------------------------------------------------------
'
' ---------------------------------------------------------------------------
' ä÷êîñºÅFcmdPage0_Click
' ã@  î\ÅFÉyÅ[ÉWup(ÉyÅ[ÉW0)Œﬁ¿›âüâ∫éû≤Õﬁ›ƒ
' à¯  êîÅFInteger : ≤›√ﬁØ∏Ωî‘çÜ
' ---------------------------------------------------------------------------
Private Sub cmdPage0_Click(Index As Integer)
    If m_blnNoScroll Then Exit Sub
    Select Case Index
        Case 0
            Call subChangeScrollValueUp(Index, 1)
        
        Case 1
            Call P_ScrollbarModule.subChangeVScrollBarListBoxValuePage(0, CEIDList, ListScroll(Index%))
        
        Case 2
            Call P_ScrollbarModule.subChangeVScrollBarListBoxValuePage(0, ReportIdList, ListScroll(Index%))
        
        Case Else
    End Select
    
End Sub
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ä÷êîñºÅFcmdPage1_Click
' ã@  î\ÅFÉyÅ[ÉWdown(ÉyÅ[ÉW1)Œﬁ¿›âüâ∫éû≤Õﬁ›ƒ
' à¯  êîÅFInteger : ≤›√ﬁØ∏Ωî‘çÜ
' ---------------------------------------------------------------------------
Private Sub cmdPage1_Click(Index As Integer)
    If m_blnNoScroll Then Exit Sub
    Select Case Index
        Case 0
            Call subChangeScrollValueDown(Index, 1)
        
        Case 1
            Call P_ScrollbarModule.subChangeVScrollBarListBoxValuePage(1, CEIDList, ListScroll(Index%))
            If CEIDList.TopIndex + ListScroll(Index%).LargeChange > CEIDList.ListCount - 1 Then
                CEIDList.TopIndex = CEIDList.ListCount - ListScroll(Index%).LargeChange
            Else
                CEIDList.TopIndex = CEIDList.TopIndex + ListScroll(Index%).LargeChange
            End If
            
        Case 2
            Call P_ScrollbarModule.subChangeVScrollBarListBoxValuePage(1, ReportIdList, ListScroll(Index%))
            If ReportIdList.TopIndex + ListScroll(Index%).LargeChange > ReportIdList.ListCount - 1 Then
                ReportIdList.TopIndex = ReportIdList.ListCount - ListScroll(Index%).LargeChange
            Else
                ReportIdList.TopIndex = ReportIdList.TopIndex + ListScroll(Index%).LargeChange
            End If
            
        Case Else
    End Select

End Sub
'----------------------------------------------------------------------------

'----------------------------------------------------------------------------
' ä÷êîñºÅFcmdTip0_Click
' ã@  î\ÅFêÊì™É{É^Éìâüâ∫éû
' à¯  êîÅFInteger : ≤›√ﬁØ∏Ωî‘çÜ
' statusÅF¡™Ø∏çœ
' ---------------------------------------------------------------------------
Private Sub cmdTip0_Click(Index As Integer)
    
    Select Case Index
    Case 0
        Call subChangeScrollValueUp(Index, 2)
    Case 1
        ListScroll(Index%).Value = 0
    Case 2
        ListScroll(Index%).Value = 0
    End Select

End Sub

'----------------------------------------------------------------------------
' ä÷êîñºÅFcmdTip1_Click
' ã@  î\ÅFèIí[É{É^Éìâüâ∫éû
' à¯  êîÅFInteger : ≤›√ﬁØ∏Ωî‘çÜ
' statusÅF¡™Ø∏çœ
' ---------------------------------------------------------------------------
Private Sub cmdTip1_Click(Index As Integer)
    Select Case Index
        Case 0
            Call subChangeScrollValueDown(Index, 2)
        Case 1
            ListScroll(Index%).Value = CEIDList.ListCount - ListScroll(Index%).LargeChange
            CEIDList.TopIndex = CEIDList.ListCount - (ListScroll(Index%).LargeChange - 1)
        Case 2
            ListScroll(Index%).Value = ReportIdList.ListCount - ListScroll(Index%).LargeChange
            ReportIdList.TopIndex = ReportIdList.ListCount - (ListScroll(Index%).LargeChange - 1)
        Case Else
    End Select
End Sub
' ---------------------------------------------------------------------------

Private Sub subScrollDisEnable(ByVal intNo As Integer)

    cmdTip0(intNo).Enabled = False
    cmdTip1(intNo).Enabled = False
    cmdPage0(intNo).Enabled = False
    cmdPage1(intNo).Enabled = False
    cmdScroll0(intNo).Enabled = False
    cmdScroll1(intNo).Enabled = False

End Sub

'----------------------------------------------------------------------------
' ä÷êîñºÅFsubChangeScrollValueUp
' ã@  î\ÅFè„Ω∏€∞Ÿèàóù
' à¯  êîÅFInteger : ≤›√ﬁØ∏Ωî‘çÜ
' Å@Å@Å@ÅFInteger : Œﬁ¿›î‘çÜ
' ---------------------------------------------------------------------------
Private Sub subChangeScrollValueUp(Index As Integer, intBtn As Integer)
    ' ècÉXÉNÉçÅ[ÉãÉoÅ[Up
    Select Case intBtn
        Case 0 'Scroll
            With ListScroll(Index)
                If .Value <= .SmallChange Then
                    .Value = .Min
                Else
                    .Value = .Value - .SmallChange
                End If
            End With
            
        Case 1 'Page
            With ListScroll(Index)
                If .Value <= .LargeChange Then
                    .Value = .Min
                Else
                    .Value = .Value - .LargeChange
                End If
            End With
            
        Case 2 'Tip
            ListScroll(Index%).Value = ListScroll(Index%).Min
            
    End Select

End Sub

'----------------------------------------------------------------------------
' ä÷êîñºÅFsubChangeScrollValueDown
' ã@  î\ÅFâ∫Ω∏€∞Ÿèàóù
' à¯  êîÅFInteger : ≤›√ﬁØ∏Ωî‘çÜ
' Å@Å@Å@ÅFInteger : Œﬁ¿›î‘çÜ
' ---------------------------------------------------------------------------
Private Sub subChangeScrollValueDown(Index As Integer, intBtn As Integer)
    ' ècÉXÉNÉçÅ[ÉãÉoÅ[Down
    If DisplayMaxLine% - ListScroll(Index).LargeChange <= 0 Then
        Exit Sub
    End If
    Select Case intBtn
        Case 0 'Scroll
            With ListScroll(Index)
                If DisplayMaxLine% - .LargeChange > .Value Then
                    .Value = .Value + .SmallChange
                End If
            End With
            
        Case 1 'Page
            With ListScroll(Index)
                If (DisplayMaxLine% - .LargeChange) - .LargeChange < .Value Then
                    .Value = DisplayMaxLine% - .LargeChange
                Else
                    .Value = .Value + .LargeChange
                End If
            End With
            
        Case 2 'Tip
            With ListScroll(Index)
                .Value = DisplayMaxLine% - .LargeChange
            End With
            
    End Select
    
End Sub
'----------------------------------------------------------------------------
' <***
