VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmStepMonitor 
   AutoRedraw      =   -1  'True
   BorderStyle     =   3  'Âù½u©T©w¹ï¸Ü¤è¶ô
   Caption         =   "StepMonitor"
   ClientHeight    =   7980
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5265
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7980
   ScaleWidth      =   5265
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  '¨t²Î¹w³]­È
   Tag             =   "StepMonitorForm"
   Begin VB.Frame frmMsg 
      Caption         =   "Message"
      Height          =   735
      Left            =   240
      TabIndex        =   16
      Top             =   6195
      Width           =   4815
      Begin VB.Label lblMsg 
         BackStyle       =   0  '³z©ú
         Caption         =   "Label1"
         Height          =   495
         Left            =   120
         TabIndex        =   17
         Top             =   240
         Width           =   4695
      End
   End
   Begin VB.Timer timTimer 
      Left            =   0
      Top             =   0
   End
   Begin Threed.SSCommand Command_EXIT 
      Height          =   915
      Left            =   240
      TabIndex        =   0
      Tag             =   "StepMonitorForm"
      Top             =   6990
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1614
      _StockProps     =   78
      Caption         =   "Exit Sub"
      ForeColor       =   -2147483640
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Font3D          =   2
      AutoSize        =   1
   End
   Begin Threed.SSCommand Command_CAPT 
      Height          =   915
      Left            =   3720
      TabIndex        =   15
      Tag             =   "StepMonitorForm"
      Top             =   7005
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1614
      _StockProps     =   78
      Caption         =   "Capture"
      ForeColor       =   -2147483640
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Font3D          =   2
      AutoSize        =   1
   End
   Begin VB.Label lblUnitName 
      Caption         =   "Alignment2"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   16
      Left            =   360
      TabIndex        =   37
      Top             =   840
      Width           =   3135
   End
   Begin VB.Label lblStepNo 
      Alignment       =   1  '¾a¥k¹ï»ô
      Appearance      =   0  '¥­­±
      BackColor       =   &H80000001&
      BorderStyle     =   1  '³æ½u©T©w
      Caption         =   "000"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   255
      Index           =   16
      Left            =   3840
      TabIndex        =   36
      Top             =   855
      Width           =   1215
   End
   Begin VB.Label lblStepNo 
      Alignment       =   1  '¾a¥k¹ï»ô
      Appearance      =   0  '¥­­±
      BackColor       =   &H80000001&
      BorderStyle     =   1  '³æ½u©T©w
      Caption         =   "000"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   255
      Index           =   15
      Left            =   3840
      TabIndex        =   35
      Top             =   5880
      Width           =   1215
   End
   Begin VB.Label lblUnitName 
      Caption         =   "Inspection Unit"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   15
      Left            =   360
      TabIndex        =   34
      Top             =   5865
      Width           =   3135
   End
   Begin VB.Label lblStepNo 
      Alignment       =   1  '¾a¥k¹ï»ô
      Appearance      =   0  '¥­­±
      BackColor       =   &H80000001&
      BorderStyle     =   1  '³æ½u©T©w
      Caption         =   "000"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   255
      Index           =   13
      Left            =   3840
      TabIndex        =   33
      Top             =   5160
      Width           =   1215
   End
   Begin VB.Label lblStepNo 
      Alignment       =   1  '¾a¥k¹ï»ô
      Appearance      =   0  '¥­­±
      BackColor       =   &H80000001&
      BorderStyle     =   1  '³æ½u©T©w
      Caption         =   "000"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   255
      Index           =   14
      Left            =   3840
      TabIndex        =   32
      Top             =   5520
      Width           =   1215
   End
   Begin VB.Label lblUnitName 
      Caption         =   "Glass Unload Port 1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   13
      Left            =   360
      TabIndex        =   31
      Top             =   5160
      Width           =   3135
   End
   Begin VB.Label lblUnitName 
      Caption         =   "Glass Unload Port 2"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   14
      Left            =   360
      TabIndex        =   30
      Top             =   5520
      Width           =   3135
   End
   Begin VB.Label lblUnitName 
      Caption         =   "Frame Loader2"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   12
      Left            =   360
      TabIndex        =   29
      Top             =   4800
      Width           =   3135
   End
   Begin VB.Label lblUnitName 
      Caption         =   "Frame Loader1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   11
      Left            =   360
      TabIndex        =   28
      Top             =   4440
      Width           =   3135
   End
   Begin VB.Label lblUnitName 
      Caption         =   "Load Port 2"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   10
      Left            =   360
      TabIndex        =   27
      Top             =   4080
      Width           =   3135
   End
   Begin VB.Label lblUnitName 
      Caption         =   "Load Port 1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   9
      Left            =   360
      TabIndex        =   26
      Top             =   3720
      Width           =   3135
   End
   Begin VB.Label lblStepNo 
      Alignment       =   1  '¾a¥k¹ï»ô
      Appearance      =   0  '¥­­±
      BackColor       =   &H80000001&
      BorderStyle     =   1  '³æ½u©T©w
      Caption         =   "000"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   255
      Index           =   12
      Left            =   3840
      TabIndex        =   25
      Top             =   4800
      Width           =   1215
   End
   Begin VB.Label lblStepNo 
      Alignment       =   1  '¾a¥k¹ï»ô
      Appearance      =   0  '¥­­±
      BackColor       =   &H80000001&
      BorderStyle     =   1  '³æ½u©T©w
      Caption         =   "000"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   255
      Index           =   11
      Left            =   3840
      TabIndex        =   24
      Top             =   4440
      Width           =   1215
   End
   Begin VB.Label lblStepNo 
      Alignment       =   1  '¾a¥k¹ï»ô
      Appearance      =   0  '¥­­±
      BackColor       =   &H80000001&
      BorderStyle     =   1  '³æ½u©T©w
      Caption         =   "000"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   255
      Index           =   10
      Left            =   3840
      TabIndex        =   23
      Top             =   4080
      Width           =   1215
   End
   Begin VB.Label lblStepNo 
      Alignment       =   1  '¾a¥k¹ï»ô
      Appearance      =   0  '¥­­±
      BackColor       =   &H80000001&
      BorderStyle     =   1  '³æ½u©T©w
      Caption         =   "000"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   255
      Index           =   9
      Left            =   3840
      TabIndex        =   22
      Top             =   3720
      Width           =   1215
   End
   Begin VB.Label lblStepNo 
      Alignment       =   1  '¾a¥k¹ï»ô
      Appearance      =   0  '¥­­±
      BackColor       =   &H80000001&
      BorderStyle     =   1  '³æ½u©T©w
      Caption         =   "000"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   255
      Index           =   8
      Left            =   3840
      TabIndex        =   21
      Top             =   3360
      Width           =   1215
   End
   Begin VB.Label lblUnitName 
      Caption         =   "Glass Storage Robot"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   8
      Left            =   360
      TabIndex        =   20
      Top             =   3360
      Width           =   3135
   End
   Begin VB.Label lblStepNo 
      Alignment       =   1  '¾a¥k¹ï»ô
      Appearance      =   0  '¥­­±
      BackColor       =   &H80000001&
      BorderStyle     =   1  '³æ½u©T©w
      Caption         =   "000"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   255
      Index           =   7
      Left            =   3840
      TabIndex        =   19
      Top             =   3000
      Width           =   1215
   End
   Begin VB.Label lblUnitName 
      Caption         =   "Glass Unloader Preparation"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   7
      Left            =   360
      TabIndex        =   18
      Top             =   3000
      Width           =   3135
   End
   Begin VB.Label lblUnitName 
      Caption         =   "Transfer Robot"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   6
      Left            =   360
      TabIndex        =   14
      Top             =   2640
      Width           =   3135
   End
   Begin VB.Label lblStepNo 
      Alignment       =   1  '¾a¥k¹ï»ô
      Appearance      =   0  '¥­­±
      BackColor       =   &H80000001&
      BorderStyle     =   1  '³æ½u©T©w
      Caption         =   "000"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   255
      Index           =   1
      Left            =   3840
      TabIndex        =   13
      Top             =   495
      Width           =   1215
   End
   Begin VB.Label lblUnitName 
      Caption         =   "Peeling Unit"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   5
      Left            =   360
      TabIndex        =   12
      Top             =   2280
      Width           =   3135
   End
   Begin VB.Label lblStepNo 
      Alignment       =   1  '¾a¥k¹ï»ô
      Appearance      =   0  '¥­­±
      BackColor       =   &H80000001&
      BorderStyle     =   1  '³æ½u©T©w
      Caption         =   "000"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   255
      Index           =   6
      Left            =   3840
      TabIndex        =   11
      Top             =   2640
      Width           =   1215
   End
   Begin VB.Label lblUnitName 
      Caption         =   "Turn Table"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   4
      Left            =   360
      TabIndex        =   10
      Top             =   1920
      Width           =   3135
   End
   Begin VB.Label lblStepNo 
      Alignment       =   1  '¾a¥k¹ï»ô
      Appearance      =   0  '¥­­±
      BackColor       =   &H80000001&
      BorderStyle     =   1  '³æ½u©T©w
      Caption         =   "000"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   255
      Index           =   3
      Left            =   3840
      TabIndex        =   9
      Top             =   1560
      Width           =   1215
   End
   Begin VB.Label lblStepNo 
      Alignment       =   1  '¾a¥k¹ï»ô
      Appearance      =   0  '¥­­±
      BackColor       =   &H80000001&
      BorderStyle     =   1  '³æ½u©T©w
      Caption         =   "000"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   255
      Index           =   5
      Left            =   3840
      TabIndex        =   7
      Top             =   2280
      Width           =   1215
   End
   Begin VB.Label lblUnitName 
      Caption         =   "Laser"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   2
      Left            =   360
      TabIndex        =   6
      Top             =   1200
      Width           =   3135
   End
   Begin VB.Label lblStepNo 
      Alignment       =   1  '¾a¥k¹ï»ô
      Appearance      =   0  '¥­­±
      BackColor       =   &H80000001&
      BorderStyle     =   1  '³æ½u©T©w
      Caption         =   "000"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   255
      Index           =   4
      Left            =   3840
      TabIndex        =   5
      Top             =   1920
      Width           =   1215
   End
   Begin VB.Label lblUnitName 
      Caption         =   "Alignment1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   1
      Left            =   360
      TabIndex        =   4
      Top             =   480
      Width           =   3135
   End
   Begin VB.Label lblStepNo 
      Alignment       =   1  '¾a¥k¹ï»ô
      Appearance      =   0  '¥­­±
      BackColor       =   &H80000001&
      BorderStyle     =   1  '³æ½u©T©w
      Caption         =   "000"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   255
      Index           =   2
      Left            =   3840
      TabIndex        =   3
      Top             =   1200
      Width           =   1215
   End
   Begin VB.Label lblStepNo 
      Alignment       =   1  '¾a¥k¹ï»ô
      Appearance      =   0  '¥­­±
      BackColor       =   &H80000001&
      BorderStyle     =   1  '³æ½u©T©w
      Caption         =   "000"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   255
      Index           =   0
      Left            =   3840
      TabIndex        =   2
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label lblUnitName 
      Caption         =   "Preparation"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   0
      Left            =   360
      TabIndex        =   1
      Top             =   120
      Width           =   3135
   End
   Begin VB.Label lblUnitName 
      Caption         =   "Glass Demount"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   3
      Left            =   360
      TabIndex        =   8
      Top             =   1560
      Width           =   3135
   End
End
Attribute VB_Name = "frmStepMonitor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ƒEƒFƒn[”—£‘•’u
'
'           [ frmStepMonitor ]
'           PLC‚ÌSTEPÃŞ°À‚ğÒ²İÓÆÀ‚É•\¦‚·‚é
'
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2009/09/19 K.Okutani
'
'
'============================================================================

Option Explicit

Private Const DEF_FONT_BOLD         As Integer = True
Private Const DEF_FONT_NAME         As String = "Courier New"    '''''  "‚l‚r ƒSƒVƒbƒN"
Private Const DEF_FONT_SIZE         As Integer = 12

Private Const FORM_CAPTION_E        As String = "StepMonitor"
Private Const FORM_CAPTION_J        As String = "StepMonitor"    '''  "ƒXƒeƒbƒvƒ‚ƒjƒ^"

Private Const CMD_EXIT_E            As String = "Exit Sub"
Private Const CMD_EXIT_J            As String = "Exit Sub"

Private Const CMD_CAPT_E            As String = "Capture"
Private Const CMD_CAPT_J            As String = "Capture"
Private Const DEF_CAPT_DIR          As String = "Capture\"
Private Const DEF_CAPT_LIMIT        As Integer = 3          'captureÌ§²Ù‚Ì—LŒø“ú”

Private Sub Command_CAPT_Click()
    
    Dim strFilename       As String
    Dim strDir            As String
    
    strDir$ = SYS_MAIN_DIR & SYS_SUB_DIR & DEF_CAPT_DIR
    
    Call CaptureFileIni
    
    '·¬ÌßÁ¬ÎŞÀİ‚ğ–³Œø‰»‚·‚é
    Command_CAPT.Enabled = False
    
    strFilename$ = "Capt" & Format(Now(), "yyyymmddhhnnss") & ".bmp"
    
    keybd_event &H2C, 0, 0, 0                       'PrintScreen·°‚ğ‰Ÿ‚·
    DoEvents
    'File‚Ì•Û‘¶Às
    SavePicture Clipboard.GetData, strDir$ & strFilename$

        lblMSG.Caption = "Save as " & strDir$ & strFilename$

End Sub

Private Sub Command_EXIT_Click()

    '©•ª‚ğƒAƒ“ƒ[ƒh‚µ‚Ü‚·B
    Unload Me

End Sub
'----------------------------------------------------------------------------

Private Sub Form_Load()
    
    Command_EXIT.FontName = DEF_FONT_NAME$
    Command_EXIT.FontSize = DEF_FONT_SIZE%
    Command_EXIT.FontBold = DEF_FONT_BOLD%
    
    Command_CAPT.FontName = DEF_FONT_NAME$
    Command_CAPT.FontSize = DEF_FONT_SIZE%
    Command_CAPT.FontBold = DEF_FONT_BOLD%
    
    ' ƒtƒH[ƒ€‰Šú‰»
    Call subInitForm

    ' ƒtƒH[ƒ€ˆÊ’uİ’è
    Me.Left = 0
    Me.Top = m_Screen.sngHeight - Me.Height - frmSystemMenu.Height

    ' ƒtƒH[ƒ€Å‘O–Ê•\¦
    Call TopSetWindow(Me)
    
    timTimer.Enabled = True
    timTimer.Interval = 50
    
End Sub
'----------------------------------------------------------------------------

Private Sub subInitForm()
'    ' BMPƒ[ƒh
    Command_EXIT.Picture = LoadPicture(ToolBerBmpData(eTBR_ExitSub).strFilename)
    Command_CAPT.Picture = LoadPicture(ToolBerBmpData(eTBR_Capture).strFilename)
    
        Me.Caption = FORM_CAPTION_E
        Command_EXIT.Caption = CMD_EXIT_E
        Command_CAPT.Caption = CMD_CAPT_E
        ' Rep. 2015/10/01 by Y.Tanabe ***> ƒRƒƒ“ƒgC³
        'lblMsg.Caption = "Save this window when press [Capture]"
        lblMSG.Caption = "Press [Capture] to save this window."
        ' <***
    
    
    Command_EXIT.ToolTipText = Command_EXIT.Caption
    Command_CAPT.ToolTipText = Command_CAPT.Caption
    
End Sub
'----------------------------------------------------------------------------

Private Sub subGetStepData()
    Dim lngPlcAddr         As Long
    Dim lngValue           As Long
    Dim intCount           As Integer
    
    lngPlcAddr& = 1780&
        
    For intCount% = 0 To lblStepNo.UBound
        lngValue& = fncGetMelsecData_Word(lngPlcAddr&)
        lblStepNo(intCount%).Caption = CStr(lngValue&)
        lngPlcAddr& = lngPlcAddr& + 1
    Next
        
End Sub
'----------------------------------------------------------------------------

Private Sub timTimer_Timer()
    
    Call subGetStepData

End Sub
'----------------------------------------------------------------------------

Private Sub CaptureFileIni()
    
    Dim strDir              As String
    Dim strTempFilePath     As String
    Dim cFso                As FileSystemObject
    Dim cFolder             As Folder
    Dim cFile               As File
    Dim dtLimit             As Date                     '•Û‘¶ŠúŒÀ“ú
    Dim dtCreate            As Date                     'File‚Ì¶¬“ú
    
    strDir$ = SYS_MAIN_DIR & SYS_SUB_DIR & DEF_CAPT_DIR
    dtLimit = DateTime.DateAdd("d", -DEF_CAPT_LIMIT, Now())
    
    Set cFso = New FileSystemObject

    'Capture file‚ğ•Û‘¶‚·‚édir‚ÌŠm”F
    If Not cFso.FolderExists(strDir$) Then
        Call cFso.CreateFolder(strDir$)
    End If
    
    Set cFolder = cFso.GetFolder(strDir$)
    
    'Capture folder“à‚ÌŒÃ‚¢Ì§²Ù‚Ìíœ
    For Each cFile In cFolder.Files
        Set cFile = cFso.GetFile(cFile.Path)
        strTempFilePath$ = cFile.Name
        'dtCreate = cFile.DateCreated
        dtCreate = cFile.DateLastModified
        
        'File‚ªŠúŒÀØ‚ê‚©”»’è
        If dtCreate <= dtLimit Then
            Call cFso.DeleteFile(strDir$ & strTempFilePath$, True)
        End If
    
    Next
    
    Set cFso = Nothing
    Set cFolder = Nothing
    Set cFile = Nothing
    
End Sub
