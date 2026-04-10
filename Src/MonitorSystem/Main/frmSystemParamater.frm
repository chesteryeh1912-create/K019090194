VERSION 5.00
Object = "{D76D7130-4A96-11D3-BD95-D296DC2DD072}#1.0#0"; "Vsflex7D.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmSystemParamater 
   BorderStyle     =   1  '³æ½u©T©w
   Caption         =   "System Parameter Edit"
   ClientHeight    =   8925
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11355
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
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8925
   ScaleWidth      =   11355
   StartUpPosition =   3  '¨t²Î¹w³]­È
   Tag             =   "SysParaForm"
   Begin VB.PictureBox picSetvalue 
      Height          =   375
      Left            =   120
      ScaleHeight     =   315
      ScaleWidth      =   315
      TabIndex        =   8
      Top             =   720
      Visible         =   0   'False
      Width           =   375
   End
   Begin Threed.SSPanel pnlGridFrame 
      Height          =   8055
      Left            =   0
      TabIndex        =   0
      Top             =   900
      Width           =   11355
      _Version        =   65536
      _ExtentX        =   20029
      _ExtentY        =   14208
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
      Begin VB.ComboBox CmbRecipeType 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   7050
         Style           =   2  '³æ¯Â¤U©Ô¦¡
         TabIndex        =   10
         Top             =   240
         Visible         =   0   'False
         Width           =   2895
      End
      Begin Threed.SSPanel pnlTitle 
         Height          =   7815
         Left            =   120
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
            Left            =   10380
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   15
            Top             =   3375
            Width           =   555
         End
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
            Left            =   10380
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   14
            Top             =   600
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
            Left            =   10380
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   13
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
            Left            =   10380
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   12
            Top             =   1155
            Width           =   555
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
            Left            =   10380
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   6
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
            Left            =   10380
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   5
            Top             =   1710
            Width           =   555
         End
         Begin VB.VScrollBar ListScroll 
            Height          =   975
            LargeChange     =   15
            Left            =   9540
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   1080
            Visible         =   0   'False
            Width           =   555
         End
         Begin VB.ComboBox CmbContentTop 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   15.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   480
            ItemData        =   "frmSystemParamater.frx":0000
            Left            =   135
            List            =   "frmSystemParamater.frx":0002
            Style           =   2  '³æ¯Â¤U©Ô¦¡
            TabIndex        =   3
            Top             =   105
            Width           =   3375
         End
         Begin VSFlex7DAOCtl.VSFlexGrid gridSysparaOffLine 
            Height          =   7065
            Left            =   120
            TabIndex        =   4
            Top             =   600
            Width           =   10265
            _cx             =   18106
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
            BackColorSel    =   13421823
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
            Cols            =   4
            FixedRows       =   1
            FixedCols       =   1
            RowHeightMin    =   0
            RowHeightMax    =   0
            ColWidthMin     =   0
            ColWidthMax     =   0
            ExtendLastCol   =   0   'False
            FormatString    =   $"frmSystemParamater.frx":0004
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
               TabIndex        =   9
               Top             =   0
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
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   270
            Left            =   10140
            TabIndex        =   11
            Top             =   240
            Width           =   720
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
      Width           =   11355
      _ExtentX        =   20029
      _ExtentY        =   1111
      ButtonWidth     =   609
      ButtonHeight    =   953
      Appearance      =   1
      _Version        =   393216
   End
End
Attribute VB_Name = "frmSystemParamater"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ƒEƒFƒn[”—£‘•’u
'
'           [ frmSystemParameter ]
'
'           SystemParameter‰æ–ÊƒtƒH[ƒ€
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2010/03/23 By H.Tokieda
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
' Gridƒ^ƒCƒgƒ‹İ’è
Private Const GRID_TITLE1_E             As String = "No.|ParameterName|Range|Data|FileNo|Pos"
Private Const GRID_TITLE1_J             As String = "No.|ParameterName|Range|Data|FileNo|Pos"     ''  "”Ô†|ƒpƒ‰ƒ[ƒ^|”ÍˆÍ|ƒf[ƒ^|FileNo|Pos"

Private Const GRID_TITLE2_E             As String = "No.|ProductName"
Private Const GRID_TITLE2_J             As String = "No.|ProductName"    '''  "”Ô†|•i–¼"

Private Const DEF_ALL_NAME_E            As String = "ALL NAME"
Private Const DEF_ALL_NAME_J            As String = "ALL NAME"    ''  "‘Sƒl[ƒ€"

Private Const DEF_CSV_FILE_TAG          As String = "SysParaData"

Private Const DEF_CSV_DATE_E            As String = "UpdateDay"
Private Const DEF_CSV_DATE_J            As String = "UpdateDay"     ''  "XV“ú"

Private Const DEF_CSV_NAME_E            As String = "SystemParameterID"
Private Const DEF_CSV_NAME_J            As String = "SystemParameterID"     ''''  "ƒVƒXƒeƒ€ƒpƒ‰ƒ[ƒ^ID"

Private Const DEFP_INTERVAL             As Integer = 5000   ' À²Ï°²İÀ°ÊŞÙ
Private Const DEFP_GRID_FONT_SIZE       As Integer = 9      ' ¸ŞØ¯ÄŞÌ«İÄ»²½Ş

' ƒpƒXƒ[ƒhŠÖŒW‚Ìˆ—
Private Const DEFP_MY_PWFUNCNO          As Integer = 811    ' •ÒW
Private Const DEFP_MY_ACCFUNCNO         As Integer = 811
Private blnFormActivateFlag             As Boolean          ' Ì«°Ñ—LŒøÌ×¸Ş (True : ƒtƒH[ƒ€—LŒø False : ƒtƒH[ƒ€–³Œø)

Private Const GRID_VALINPUTLEN          As Integer = 7      ' 7Œ… “ü—Í‰Â”\Œ…”
Private Const GRID_SETVALCOL            As Integer = 3      ' İ’è’l

'================================================================
'   enuméŒ¾
'================================================================
Private Enum enumCommandNo  ' ƒRƒ}ƒ“ƒhƒ{ƒ^ƒ“
    eSeparator1 = 1 ' ¾ÊßÚ°À
    eExit           ' •Â‚¶‚é
    eSeparator2     ' ¾ÊßÚ°À
    eEdit           ' •ÒW
    eSave           ' •Û‘¶
    eCancel         ' ·¬İ¾Ù
    eSeparator3     ' ¾ÊßÚ°À
    eSend           ' PLC‘—M
    eSeparator4     ' ¾ÊßÚ°À
    eCSV            ' CSV‘o
    eLoad           ' CSV“Ç
    eSeparator5     ' ¾ÊßÚ°À
    eRemove         ' ÒÓØæŠO‚µ
End Enum

Private Enum enumDlgFuncNum ' Šm”FÀŞ²±Û¸Ş‚Ì‹@”\—ñ‹“’l
    edfn_Void = 0   ' –³Œø’l
    edfn_Save       ' Save‹@”\
End Enum

'================================================================
'   \‘¢‘ÌéŒ¾
'================================================================

'================================================================
'   •Ï”éŒ¾
'================================================================
Private m_blnNoScroll               As Boolean              ' ”ñ½¸Û°ÙÌ×¸Ş
Private m_blnEditMode               As Boolean              ' Edit Mode :True = Edit Mode
Private m_lngCurWaferType           As Long                 ' ƒEƒFƒní•Ê(8',12',18')

Private m_typSysParaData            As SysParaDataType       ' Ì«°Ñ•\¦’†¼½Êß×ÃŞ°À

Private WithEvents m_frmCSVSelect   As frmCSVSelect         ' CSVÌ§²ÙÀŞ²±Û¸Ş
Attribute m_frmCSVSelect.VB_VarHelpID = -1
Private WithEvents m_frmMsgDialog   As frmMsgDialog         ' Šm”FÀŞ²±Û¸Ş(“¯g—p•s‰Â)
Attribute m_frmMsgDialog.VB_VarHelpID = -1
Private m_enmFuncNum                As enumDlgFuncNum       ' Šm”FÀŞ²±Û¸Ş‚Ì‹@”\”Ô†
Private m_intCSV_Flag               As Integer              ' CSV “Ç,‘oÌ×¸Ş

' KeyBoardŠÖŒW
Private m_lngKeyBoard_Row           As Long
Private m_lngKeyBoard_TopRow        As Long
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FCmbContentTop_Click
' ‹@  ”\FCmbContentTop¸Ø¯¸²ÍŞİÄ
' ˆø  ”F–³‚µ
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub CmbContentTop_Click()

    Dim strLog              As String
    Dim intContentTop       As Integer

    Call Err.Clear
    On Error GoTo ErrExit

    strLog$ = "CmbContentTop_Click"
    ' ¼½Êß×•\¦
    intContentTop% = CmbContentTop.ListIndex%
    If intContentTop% < 0 Then
        intContentTop% = 0
    End If
    Call SysParaDisp(gridSysparaOffLine, intContentTop%)
    Call SysparaDateRefresh
    ' ½¸Û°ÙÊŞ°•\¦XV
    Call subChangeScrollbar

ExitSub:
    On Error GoTo 0
    Exit Sub

ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitSub

End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FCmbRecipeType_Click
' ‹@  ”\FCmbRecipeType¸Ø¯¸²ÍŞİÄ
' ˆø  ”F–³‚µ
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub CmbRecipeType_Click()

    Dim intPos      As Integer
    Dim strLog      As String

    Call Err.Clear
    On Error GoTo ErrExit

    strLog$ = "CmbRecipeType_Click"
    ' Ú¼Ëßí•Ê”Ô†‚©‚ç³ªÊÓ°ÄŞ”Ô†‚ğæ“¾‚·‚é
    intPos% = CmbRecipeType.ListIndex + 1
    m_lngCurWaferType& = CLng(intPos%)
    ' ‘—MÎŞÀİ‚Ìg—p‰ÂØ‘Ö
    Call subChangeSendMode
    ' •ÛÃŞ°ÀXV!!
    m_typSysParaData = g_typSysParaData(intPos%)
    ' •\¦‚ğXV
    Call subUpdateCmbContentTop

ExitSub:
    On Error GoTo 0
    Exit Sub

ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitSub

End Sub

Private Sub Form_Activate()

    If Not blnFormActivateFlag Then
        ' ƒtƒH[ƒ€‚ğˆê”Ôè‘O‚Éo‚·
        Call TopSetWindow(Me)
        ' ƒtƒH[ƒ€ƒAƒNƒeƒBƒuƒtƒ‰ƒOOn
        blnFormActivateFlag = True
    End If

End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FForm_Load
' ‹@  ”\FForm“Ç²ÍŞİÄ(‰Šúİ’è)
' ˆø  ”F–³‚µ
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub Form_Load()

    Dim intLp1              As Integer
    Dim intMax              As Integer
    Dim intWaferMode        As Integer
    Dim lngArrayIndex()     As Long
    Dim strArrayTag()       As String
    Dim strLog              As String
    Dim strTypeName         As String

    Call Err.Clear
    On Error GoTo ErrExit

    strLog$ = "Form_Load"
    Set m_frmCSVSelect = New frmCSVSelect
    Set m_frmMsgDialog = New frmMsgDialog
    'ó‘Ô‚ÌƒŠƒZƒbƒg
    m_blnEditMode = False
    ReDim lngArrayIndex&(12)
    ReDim strArrayTag$(12)
    lngArrayIndex&(0) = eTBR_Separator
    lngArrayIndex&(1) = eTBR_ExitSub
    lngArrayIndex&(2) = eTBR_Separator
    lngArrayIndex&(3) = eTBR_Edit
    lngArrayIndex&(4) = eTBR_Save
    lngArrayIndex&(5) = eTBR_Cancel
    lngArrayIndex&(6) = eTBR_Separator
    lngArrayIndex&(7) = eTBR_Send
    lngArrayIndex&(8) = eTBR_Separator
    lngArrayIndex&(9) = eTBR_CSV
    lngArrayIndex&(10) = eTBR_Load
    lngArrayIndex&(11) = eTBR_Separator
    lngArrayIndex&(12) = eTBR_Remove
    ' ƒc[ƒ‹ƒo[‰Šú‰»
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&, strArrayTag$)
    Call subEnableChange(0)
    ' ƒOƒŠƒbƒhƒXƒ^ƒCƒ‹İ’è
    Call subIniGridStyle(gridSysparaOffLine)
    ' Œ»İƒ‚[ƒh‚©‚çƒEƒFƒnƒ^ƒCƒv‚ğæ“¾
    m_lngCurWaferType& = CLng(g_intWaferMode%)
    If m_lngCurWaferType = 0 Then
        ' ‹­§“I‚É8ƒCƒ“ƒ`(‚±‚±‚Í’Ê‚ç‚È‚¢‚ª¥¥¥¥¥)
        m_lngCurWaferType = 1
    End If
    m_typSysParaData = g_typSysParaData(m_lngCurWaferType&)
    'ƒVƒXƒpƒ‰‘I‘ğƒvƒ‹ƒ_ƒEƒ“ƒƒjƒ…[ì¬
    CmbRecipeType.Clear
    ' •¡”Ú¼Ëßí•Ê‘I‘ğ”»’è
    intMax% = g_typSystemParam.typRecipe.intRecipeTypeCount%
    For intLp1% = 1 To intMax%
        ' ¼½ÃÑÊß×Ò°À‚ÌID‚ÍÚ¼Ëßí•Ê–¼‚ğ‚»‚Ì‚Ü‚Üg—p‚·‚é
        strTypeName$ = m_typRecipeListIndex.strTypeName$(intLp1%)
        If strTypeName$ = "" Then
            strTypeName$ = "Type-" & Format(intLp1%, "00")
        End If
        Call CmbRecipeType.AddItem(strTypeName$)
    Next intLp1%
    ' Ins. 2015/10/01 by Y.Tanabe ***>
    If intMax% = 1 Then
        CmbRecipeType.ListIndex% = 0
    Else
    ' <***
        If g_intWaferMode% > 0 Then
            CmbRecipeType.ListIndex% = g_intWaferMode% - 1
        Else
            CmbRecipeType.ListIndex% = 0
        End If
    ' Ins. 2015/10/01 by Y.Tanabe ***>
    End If
    ' <***
    Call P_ScrollbarModule.subInitPos(gridSysparaOffLine, _
                                      cmdScroll0, cmdScroll1, _
                                      cmdPage0, cmdPage1, _
                                      cmdTip0, cmdTip1, _
                                      0, -10 _
                                     )
    Call subChangeScrollbar
    Call CenterMovetoForm(Me)

ExitSub:
    On Error GoTo 0
    Exit Sub

ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitSub

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FForm_QueryUnload
' ‹@  ”\FFormI—¹‘O²ÍŞİÄ(I—¹ˆ—)
' ˆø  ”F–³‚µ
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub Form_QueryUnload(Cancel As Integer, _
                             UnloadMode As Integer)

    Set m_frmMsgDialog = Nothing
    Set m_frmCSVSelect = Nothing

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FSysParaDisp
' ‹@  ”\F¼½Êß×ºİÃİÂ•\¦
' ˆø  ”FVSFlexGrid : ‘ÎÛ¸ŞØ¯ÄŞ
' @  @FInteger    : Content”Ô†
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub SysParaDisp(ByRef gridSysPara As VSFlexGrid, _
                        ByVal intContentNo As Integer)

    Dim intCount    As Integer  ' ¶³İÀ
    Dim strLog      As String   ' Û¸Ş•¶š—ñ
    Dim intPosLp    As Integer  ' Ù°Ìß¶³İÀ  (ContentÎß¼Ş¼®İ)
    Dim intPosMin   As Integer  ' Ù°ÌßÅ¬’l(ContentÎß¼Ş¼®İ)
    Dim intPosMax   As Integer  ' Ù°ÌßÅ‘å’l(ContentÎß¼Ş¼®İ)
    Dim intFileLp   As Integer  ' Ù°Ìß¶³İÀ  (Ì§²Ù Îß¼Ş¼®İ)
    Dim intFileMin  As Integer  ' Ù°ÌßÅ¬’l(Ì§²Ù Îß¼Ş¼®İ)
    Dim intFileMax  As Integer  ' Ù°ÌßÅ‘å’l(Ì§²Ù Îß¼Ş¼®İ)
    Dim intFileNum  As Integer
    Dim intAns      As Integer
    Dim strFilter   As String   ' Ì¨ÙÀ•¶š—ñ
    Dim strNameText As String   ' ´Ø±–¼•¶š—ñ

    Call Err.Clear
    On Error GoTo ErrExit

    strLog$ = "SysParaDisp"
    ' ‰Šú‰»
    intCount% = 0
    gridSysPara.Rows = intCount% + 1
    ' Å‘å,Å¬’l‚ğæ“¾
    intPosMin% = SysParaFileControl.SysParaLimitGet%(False, e_SysParaLimitType.elt_SysParaTextLine)
    intPosMax% = SysParaFileControl.SysParaLimitGet%(True, e_SysParaLimitType.elt_SysParaTextLine)
    ' ALL NAME •\¦—p
    If intContentNo% = 0 Then
        ' ‘SÌ§²Ù
        intFileMin% = 1
        intFileMax% = m_typSysParaListIndex.intFileMaxCount%
    Else
        ' w’èÌ§²Ù‚Ì‚İ
        intAns% = zfunGetSysParaFileNum%(intFileNum%)
        If intAns% <> 0 Then
            strLog$ = strLog$ & "/zfunGetSysParaFileNum  Ans: " & intAns%
            GoTo ErrExit
        End If
        intFileMin% = intFileNum%
        intFileMax% = intFileNum%
    End If
    For intFileLp% = intFileMin% To intFileMax%
        For intPosLp% = intPosMin% To intPosMax%
            With m_typSysParaListText(intFileLp%, intPosLp%)
                If .strNo$ = "" Then
                    ' ˆÈ‰ºƒf[ƒ^‚È‚µ(ŸÌ§²Ù‚Ö)
                    Exit For
                End If
                strNameText$ = Trim(.strNameTextE$)
                ' ´Ø±–¼‚Æ±²ÃÑ–¼‚Ìˆê’v‚·‚é‚à‚Ì‚Ì‚İ•\¦‚·‚é
                If intContentNo% = 0 Then
                    If strFilter$ <> strNameText$ Then
                        ' ‘SÌ§²Ù(Áª¯¸‚ğ–³Œø‚É‚·‚é)
                        strFilter$ = strNameText$
                    End If
                ElseIf strFilter$ = "" Then
                    ' w’èContent‚Ì‚İ
                    strFilter$ = Trim(m_typSysParaListIndex.strAreaType(intContentNo%))
                End If
                If strFilter$ = strNameText$ Then
                    ' •\¦‘ÎÛ‚É‡’v
                    If .strAt$ <> "@" Then ' @‚Í”ñ•\¦
                        intCount% = intCount% + 1
                        gridSysPara.Rows& = intCount% + 1
                        gridSysPara.Cell(CellPropertySettings.flexcpAlignment, intCount%, 0) = AlignmentSettings.flexAlignRightCenter
                        gridSysPara.Cell(CellPropertySettings.flexcpAlignment, intCount%, 1) = AlignmentSettings.flexAlignLeftCenter
                        gridSysPara.Cell(CellPropertySettings.flexcpAlignment, intCount%, 2) = AlignmentSettings.flexAlignLeftCenter
                        gridSysPara.Cell(CellPropertySettings.flexcpAlignment, intCount%, 3) = AlignmentSettings.flexAlignCenterCenter
                        gridSysPara.TextMatrix$(intCount%, 0) = .strNo$
                            gridSysPara.TextMatrix$(intCount%, 1) = .strOtherTextE$
                        gridSysPara.TextMatrix$(intCount%, 2) = .strRange$
                        gridSysPara.TextMatrix$(intCount%, 3) = m_typSysParaData.strSysparaData$(intFileLp%, intPosLp%)
                        gridSysPara.TextMatrix$(intCount%, 4) = CStr(intFileLp%)
                        gridSysPara.TextMatrix$(intCount%, 5) = CStr(intPosLp%)
                        gridSysPara.RowHeight&(intCount%) = gridSysPara.RowHeight&(intCount%) * 2
                    End If
                End If
            End With
        Next intPosLp%
    Next intFileLp%
    gridSysPara.Col& = GRID_SETVALCOL%
    If 1 < gridSysPara.Rows& Then
        gridSysPara.Row& = 1
        gridSysPara.TopRow& = gridSysPara.Row&
    End If

ExitSub:
    On Error GoTo 0
    Exit Sub

ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitSub

End Sub
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FtlbMenu_ButtonClick
' ‹@  ”\FÂ°ÙÊŞ°¸Ø¯¸²ÍŞİÄ
' ˆø  ”FButton : ‘ÎÛÎŞÀİ
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

    Dim blnOther    As Boolean

    If (Button.Index = enumCommandNo.eCancel) Or (Button.Index = enumCommandNo.eCSV) Or _
       (Button.Index = enumCommandNo.eRemove) Or (Button.Index = enumCommandNo.eExit) Then
        blnOther = True
    Else
        blnOther = False
    End If
    If CheckExecutable(DEFP_MY_ACCFUNCNO%, blnOther) <> True Then
        Exit Sub
    End If
    Select Case Button.Index
    Case enumCommandNo.eEdit                    ' Edit
        ' •ÒWˆ—
        Call subEditFunction
    Case enumCommandNo.eSave                    ' Save
        ' ƒZ[ƒuˆ—‚ÌŠm”FÀŞ²±Û¸Ş‚ğ•\¦‚·‚é
        Call zsubDispDialog(enumDlgFuncNum.edfn_Save)
    Case enumCommandNo.eCancel                  ' Cancel
        ' ƒLƒƒƒ“ƒZƒ‹ˆ—
        Call subCancelFunction
    Case enumCommandNo.eSend                    ' Send
        ' ‘—Mˆ—
        Call subSendFunction
    Case enumCommandNo.eCSV                     ' CSV
        ' ƒŒƒVƒso—Í
        Call subRecipeTableCSV
    Case enumCommandNo.eLoad                    ' Load
        ' ƒŒƒVƒs“Ç‚İ
        Call subRecipeTableLoad
        
    Case enumCommandNo.eExit                    ' Exit
    
     g_typWriteReq.intSetSysParaReq% = 0            ''' for test
    
        Unload Me
        
    Case enumCommandNo.eRemove                  ' Remove
        Call subRecipeTableRemove
    End Select

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubEditFunction
' ‹@  ”\F•ÒWˆ—
' ˆø  ”F–³‚µ
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub subEditFunction()

    Dim strMessage      As String
    Dim intLp           As Integer
    Dim intMax          As Integer

    ' ’…H’†æ“¾
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    For intLp% = 1 To intMax%
        If fncGetProStart(intLp%) = True Then
                strMessage$ = "Under processing, it isn't possible to change."
            Call frmMsgBox.ShowMessageBox("Edit Failure", strMessage$, 5000)
            Exit Sub
        End If
    Next intLp%
    gridSysparaOffLine.Col = GRID_SETVALCOL
    m_blnEditMode = True
    Call subChangeEditMode(m_blnEditMode)
    Call subEnableChange(1)

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubSaveFunction
' ‹@  ”\FƒZ[ƒuˆ—
' ˆø  ”F–³‚µ
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub subSaveFunction()

    Dim lngAns      As Long
    Dim strLog      As String
    Dim pErrInfo    As SysparaErrInfo

    Call Err.Clear
    On Error GoTo ErrExit

    strLog$ = "subSaveFunction"
    Me.Enabled = True
    ' ƒVƒXƒpƒ‰ƒf[ƒ^ƒ`ƒFƒbƒN
    If Not fncSysParaDataCheck(m_lngCurWaferType&, m_typSysParaData, pErrInfo) Then
'add. 2015/03/05 K.Kimura ’Ç‰Á --->
        ' •s“KêŠ‚ÖˆÚ“®
        CmbContentTop.ListIndex = 0 ' ALL
        gridSysparaOffLine.TopRow& = pErrInfo.lngErrRowPos&
        gridSysparaOffLine.Row& = pErrInfo.lngErrRowPos&
'<--- add. 2015/03/05 K.Kimura ’Ç‰Á
        ' ƒGƒ‰[ƒƒbƒZ[ƒW•\¦
        Call frmMsgBox.ShowMessageBox("Save Failure", pErrInfo.strErrMessage$, 5000)
        Exit Sub
    End If
    ' ¼½ÃÑÊß×Ò°À‚ÌID‚Í‘I‘ğ‚³‚ê‚½ºİÎŞ‚Ì’l‚ÉŒÅ’è‚³‚ê‚é
    m_typSysParaData.strSysparaID$ = m_typRecipeListIndex.strTypeName$(m_lngCurWaferType&)
    g_typSysParaData(m_lngCurWaferType) = m_typSysParaData
    m_blnEditMode = False
    Call SysParaDataFileWrite(m_lngCurWaferType)
    ' PLC‚Ö‘—M‚·‚é
    If m_lngCurWaferType = CLng(g_intWaferMode%) Then
        Call subSendFunction
    End If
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
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub subCancelFunction()

    Dim strLog          As String

    Call Err.Clear
    On Error GoTo ErrExit

    strLog$ = "subCancelFunction"
    ' ¶ÚİÄÃŞ°À‚ğæ‚è’¼‚·
    m_typSysParaData = g_typSysParaData(m_lngCurWaferType&)
    ' ƒVƒXƒpƒ‰•\¦
    Call CmbContentTop_Click
    Me.Enabled = True
    m_blnEditMode = False
    Call subChangeEditMode(m_blnEditMode)
    Call subEnableChange(0)
    Exit Sub

ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubSendFunction
' ‹@  ”\F‘—Mˆ—
' ˆø  ”F–³‚µ
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub subSendFunction()

    Dim strMessage      As String
    Dim intRet          As Integer
    Dim intLp           As Integer
    Dim intMax          As Integer
    Dim strLog          As String

    Call Err.Clear
    On Error GoTo ErrExit

    strLog$ = "subSendFunction"
    If m_lngCurWaferType <> CLng(g_intWaferMode%) Then
        ' ¼½Êß×‰æ–Ê‚ğ•\¦‚µ‚½‚Ü‚Ü,Ó°ÄŞ•ÏX‚³‚ê‚½ê‡
            strMessage$ = "Not match wafer mode, it isn't possible to write at present."
        Call frmMsgBox.ShowMessageBox("Send Failure", strMessage$, 5000)
        Call zsubLog(strLog$, strMessage$)
        ' ÎŞÀİ‚ğg—p•s‰Â‚É‚·‚é
        Call subChangeSendMode
        Exit Sub
    End If
    ' ƒf[ƒ^‘‚«‚İ‹–‰Âæ“¾
    If (g_blnDataLink = False) Or (fncGetDataEntOK() = False) Or _
       Not ((g_typWriteReq.intSetSysParaReq% = 0) Or (g_typWriteReq.intSetSysParaReq% = 9999)) Then
            strMessage$ = "It isn't possible to write at present."
        Call frmMsgBox.ShowMessageBox("Send Failure", strMessage$, 5000)
        Call zsubLog(strLog$, strMessage$)
        Exit Sub
    End If
    ' ’…H’†æ“¾
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    For intLp% = 1 To intMax%
        If fncGetProStart(intLp%) = True Then
                strMessage$ = "Under processing, it isn't possible to transmit."
            Call frmMsgBox.ShowMessageBox("Send Failure", strMessage$, 5000)
            Call zsubLog(strLog$, strMessage$)
            Exit Sub
        End If
    Next intLp%
    ' PLCƒGƒŠƒA‚ÉƒŒƒVƒsƒf[ƒ^ƒZƒbƒg
    Call SysParaFileControl.SetSysParaData(m_lngCurWaferType)
    intRet% = fncWriteOpLog("System parameter send operation", _
                            "System parameter send operation", _
                            "A system parameter send to PLC.(" & g_typSysParaData(m_lngCurWaferType&).strSysparaID$ & ")", _
                            "A system parameter send to PLC.(" & g_typSysParaData(m_lngCurWaferType&).strSysparaID$ & ")", _
                            "0", GetCurrentLoginUserName$, intNowBilingalFlag%)
                            
                            
    g_typWriteReq.intSetSysParaReq% = 1
    Call frmMsgBox.ShowMessageBox("Data send complete", _
                                  "System parameter data have been sent to PLC", _
                                  5000)

ExitSub:
    On Error GoTo 0
    Exit Sub

ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitSub

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubRecipeTableCSV
' ‹@  ”\FRecipe‚ÌCSVo—Í
' ˆø  ”F–³‚µ
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub subRecipeTableCSV()

    m_frmCSVSelect.Title$ = "CSV Output"
    m_intCSV_Flag% = 1
    Load m_frmCSVSelect
    Call TopSetWindow(m_frmCSVSelect)
    Me.Enabled = False
    m_frmCSVSelect.Show , Me

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubRecipeTableLoad
' ‹@  ”\FRecipe‚ÌLoad
' ˆø  ”F–³‚µ
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub subRecipeTableLoad()

    Dim strMessage      As String
    Dim intLp           As Integer
    Dim intMax          As Integer

    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    For intLp% = 1 To intMax%
        ' ’…H’†æ“¾
        If fncGetProStart(intLp%) = True Then
                strMessage$ = "Under processing, it isn't possible to load."
            Call frmMsgBox.ShowMessageBox("CSV Input Failure", strMessage$, 5000)
            Exit Sub
        End If
    Next intLp%
        m_frmCSVSelect.Title$ = "CSV Input"
    m_intCSV_Flag% = 2
    Load m_frmCSVSelect
    Call TopSetWindow(m_frmCSVSelect)
    Me.Enabled = False
    m_frmCSVSelect.Show , Me

End Sub
'-----------------------------------------------------------------------

Private Sub subRecipeTableRemove()

    Call Shell("Rundll32.exe shell32.dll,Control_RunDLL hotplug.dll")
    Call TopSetWindow(Me, HWND_BOTTOM&)
    blnFormActivateFlag = False

End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼Fm_frmCSVSelect_cmdExec
' ‹@  ”\FCSV“ü—Í/o—Í
' ˆø  ”F–³‚µ
' –ß‚è’lFBoolean : ¬Œ÷:True, ¸”s:False
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub m_frmCSVSelect_cmdExec(ByVal intExec As Integer, _
                                   ByVal strFile As String)
    Dim strSysparaNo    As String
    Dim intRet          As Integer
    Dim intContentTop   As Integer
    Dim strMessage      As String
    Dim strLog          As String
    Dim pErrInfo        As SysparaErrInfo

    Call Err.Clear
    On Error GoTo m_frmCSVSelect_cmdExec_Err

    strLog$ = "m_frmCSVSelect_cmdExec"
    If intExec% = 1 Then
        ' CSV“ü—Í/o—Í Às
        If m_intCSV_Flag% = 1 Then
            ' CSVo—Í
            If Len(Trim$(Dir$(strFile$))) > 0 Then
                Kill strFile$
            End If
            ' ƒŒƒVƒsƒf[ƒ^‘
            If Not SysParaDataCSVWrite(m_lngCurWaferType&, strFile$) Then
                    strMessage$ = "The file writing malfunction"
                Call frmMsgBox.ShowMessageBox("File Failure", strMessage$, 5000)
                Me.Enabled = True
                Exit Sub
            End If
            strSysparaNo$ = Right$(String$(3, "0") & CStr(m_lngCurWaferType&), 3)
            intRet% = fncWriteOpLog("System Parameter Output", _
                                    "System Parameter Output", _
                                    "A system parameter was Output.(" & strFile$ & "/" & strSysparaNo$ & "/" & m_typSysParaData.strSysparaID$ & ")", _
                                    "A system parameter was Output.(" & strFile$ & "/" & strSysparaNo$ & "/" & m_typSysParaData.strSysparaID$ & ")", _
                                    "0", GetCurrentLoginUserName$, intNowBilingalFlag%)
        
        Else
            ' CSV“ü—Í
            ' ƒVƒXƒpƒ‰“Ç
            If Not SysParaDataCSVRead(strFile$) Then
                    strMessage$ = "The file reading malfunction"
                Call frmMsgBox.ShowMessageBox("File Failure", strMessage$, 5000)
                Me.Enabled = True
                Exit Sub
            End If
            ' ƒVƒXƒpƒ‰•\¦
            m_blnEditMode = True
            Call CmbContentTop_Click
            Me.Enabled = True
            Call subChangeEditMode(m_blnEditMode)
            Call subEnableChange(1)
            ' ƒVƒXƒpƒ‰ƒf[ƒ^ƒ`ƒFƒbƒN
            If Not fncSysParaDataCheck(m_lngCurWaferType&, m_typSysParaData, pErrInfo) Then
'add. 2015/03/05 K.Kimura ’Ç‰Á --->
                ' •s“KêŠ‚ÖˆÚ“®
                CmbContentTop.ListIndex = 0 ' ALL
                gridSysparaOffLine.TopRow& = pErrInfo.lngErrRowPos&
                gridSysparaOffLine.Row& = pErrInfo.lngErrRowPos&
                ' ƒGƒ‰[ƒƒbƒZ[ƒW•\¦
                Call frmMsgBox.ShowMessageBox("Save Failure", pErrInfo.strErrMessage$, 5000)
'<--- add. 2015/03/05 K.Kimura ’Ç‰Á
                Exit Sub
            End If
            g_typSysParaData(m_lngCurWaferType) = m_typSysParaData
            m_blnEditMode = False
            ' ƒVƒXƒpƒ‰‘
            Call SysParaDataFileWrite(m_lngCurWaferType)
            ' PLC‚Ö‘—M‚·‚é
            If m_lngCurWaferType = CLng(g_intWaferMode%) Then
                Call subSendFunction
            End If
            Call subChangeEditMode(m_blnEditMode)
            Call subEnableChange(0)
        End If
    End If

m_frmCSVSelect_cmdExec_Exit:
    Me.Enabled = True
    Exit Sub

m_frmCSVSelect_cmdExec_Err:
    On Error Resume Next
    Resume m_frmCSVSelect_cmdExec_Exit

End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FSysParaDataCSVRead
' ‹@  ”\FƒŒƒVƒsƒf[ƒ^“Ç
' ˆø  ”FString  : Ì§²Ù–¼
' –ß‚è’lFBoolean : Œ‹‰Ê : ¬Œ÷:True, ¸”s:False
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Function SysParaDataCSVRead(ByVal strFilename As String) As Boolean

    Dim intFileNum      As Integer
    Dim intPosNum       As Integer
    Dim typSysParaData  As SysParaDataType
    Dim intPeriodLoc    As Integer              ' ¬”“_İ’èêŠ‹L‰¯—p
    Dim lngValue        As Long
    Dim strValue        As String               ' •\¦’lƒ[ƒN
    Dim blnAns          As Boolean
    Dim intMax          As Integer
    Dim intMin          As Integer
    Dim lngLinePos      As Long
    Dim blnRet          As Boolean
    Dim strLog          As String
    Dim strLogDesc      As String
    Dim pOpal           As New OpalClass
    Dim pFile           As New StringListClass
    Dim pLine           As New StringListClass

    Call Err.Clear
    On Error GoTo SysParaDataCSVRead_Err

    strLog$ = "SysParaDataCSVRead"
    blnRet = False
    Call SysParaDataInit(typSysParaData)
    intMin% = SysParaFileControl.SysParaLimitGet(False, e_SysParaLimitType.elt_SysParaTextLine)
    intMax% = SysParaFileControl.SysParaLimitGet(True, e_SysParaLimitType.elt_SysParaTextLine)
    ' ƒeƒLƒXƒgƒtƒ@ƒCƒ‹ƒI[ƒvƒ“
    blnAns = pFile.LoadFromFile(strFilename$)
    If Not blnAns Then
        ' Ì§²Ùµ°Ìßİ´×°
        strLogDesc$ = "pFile.LoadFromFile Error:[" & strFilename$ & "]"
        GoTo ExitFunc
    End If
    ' sÃŞ°Àæ“¾
    lngLinePos = 0
    Do While lngLinePos& < pFile.Count&
        pLine.CommaText$ = pFile.Strings$(lngLinePos&)
        If lngLinePos& <> 0 Then
            If pLine.Count = 6 Then ' ±²ÃÑÃŞ°Às
'add. 2015/03/05 K.Kimura ’Ç‰Á --->
                ' ¼½Êß×Ì§²Ù”Ô† ”ÍˆÍÁª¯¸
                intFileNum% = pOpal.CIntDef(pLine.Strings(0))
                If intFileNum% < 1 Then
                    ' –³Œø‚Èƒf[ƒ^
                    strLogDesc$ = "illegal line data detect(6item) :[" & pLine.CommaText & "]"
                    ' intFileNum:”ÍˆÍ´×°
                    strLogDesc$ = strLogDesc$ & "pOpal.CIntDef FileNum:[" & intFileNum% & "]"
                    GoTo ExitFunc
                End If
                ' ¼½Êß×s”Ô† ”ÍˆÍÁª¯¸
                intPosNum% = pOpal.CIntDef(pLine.Strings(1))
                If intPosNum% < intMin% Or intMax% < intPosNum% Then
                    ' –³Œø‚Èƒf[ƒ^
                    strLogDesc$ = "illegal line data detect(6item) :[" & pLine.CommaText & "]"
                    ' intPosNum:”ÍˆÍ´×°
                    strLogDesc$ = strLogDesc$ & "pOpal.CIntDef PosNum:[" & intPosNum% & "]"
                    GoTo ExitFunc
                End If
'<--- add. 2015/03/05 K.Kimura ’Ç‰Á
                ' ¼½Êß×”ÍˆÍ“àÃŞ°ÀOK
                With m_typSysParaListText(intFileNum%, intPosNum%)
                    ' –¢g—pƒ‰ƒCƒ“/'@'”»’è
                    If Len(Trim$(.strNo$)) > 0 And .strAt$ <> "@" Then
                        ' ‘ƒf[ƒ^ƒZƒbƒg
                        strValue$ = pLine.Strings(5)
                        If (.intSetUAddr% = 1) Or (.intSetUAddr% = 2) Then
                            intPeriodLoc% = InStr(strValue$, ".")   ' ¬”“_ˆÊ’uæ“¾
                            If intPeriodLoc% <> 0 Then
                                strValue$ = Left$(strValue$, intPeriodLoc% - 1) & Mid$(strValue$, intPeriodLoc% + 1)
                            End If
                            If strValue$ = "" Then
                                strValue$ = "0"
                            End If
                            ' ƒ}ƒCƒiƒX‚àƒ`ƒFƒbƒN‚·‚é
                            If DegitCheck2(strValue$) = 1 Then
                                lngValue& = CLng(strValue$)
                            Else
                                lngValue& = 0
                            End If
                            If .intDigit% = 0 Then
                                strValue$ = CStr(lngValue&)
                            Else
                                If lngValue& >= 0 Then
                                    strValue$ = Trim$(CStr(lngValue& \ (10 ^ .intDigit%))) & "." _
                                        & Right$(String$(.intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ .intDigit%))), .intDigit%)
                                Else
                                    lngValue& = Abs(lngValue&)
                                    strValue$ = "-" & Trim$(CStr(lngValue& \ (10 ^ .intDigit%))) & "." _
                                        & Right$(String$(.intDigit%, "0") & Trim$(CStr(lngValue& Mod (10 ^ .intDigit%))), .intDigit%)
                                End If
                            End If
                        Else
                            strValue$ = Trim$(strValue$)
                            If Len(strValue$) > (.intSetUAddr% * 4) Then
                                strValue$ = Left$(strValue$, .intSetUAddr% * 4)
                            End If
                        End If
                        ' ÃŞ°À•Û‘¶
                        typSysParaData.strSysparaData$(intFileNum%, intPosNum%) = strValue$
                    End If
                End With
            ElseIf pLine.Count = 2 Then ' (ÅI)±²ÃÑÃŞ°Às
                If pLine.Strings$(0) = DEF_CSV_NAME_E Or pLine.Strings$(0) = DEF_CSV_NAME_J Then
                    ' ¼½ÃÑÊß×Ò°À‚ÌID‚Í‘I‘ğ‚³‚ê‚½ºİÎŞ‚Ì’l‚ÉŒÅ’è‚³‚ê‚é
                    typSysParaData.strSysparaID$ = m_typRecipeListIndex.strTypeName$(m_lngCurWaferType&)
                ElseIf pLine.Strings$(0) = DEF_CSV_DATE_E Or pLine.Strings$(0) = DEF_CSV_DATE_J Then
                    ' ÅIXV“ú“Ç
                    typSysParaData.strSysparaEntDate$ = pLine.Strings(1)
                Else
                    ' –³Œø‚Èƒf[ƒ^
                    strLogDesc$ = "illegal line data detect(2item) :[" & pLine.CommaText & "]"
                    GoTo ExitFunc
                End If
            Else
                ' –³Œø‚Èƒf[ƒ^
                strLogDesc$ = "illegal line data detect :[" & pLine.CommaText & "]"
                GoTo ExitFunc
            End If
        Else
            ' æ“ªs(lngLinePos& = 0)
            If pLine.Strings$(0) <> DEF_CSV_FILE_TAG Then
                ' Ì§²ÙÀ¸ŞˆÙí,ˆÈ~ˆ—’†~
                strLogDesc$ = "illegal file format(tag) :[" & pLine.Strings$(0) & "]"
                GoTo ExitFunc
            End If
        End If
        ' Ÿs‚Ö
        lngLinePos& = lngLinePos& + 1
    Loop
    ' ³íI—¹‚Ìˆ—
    m_typSysParaData = typSysParaData ' Ü°¸ÃŞ°À‚ğ(Ì«°Ñ•Û‚Ì)¶ÚİÄÃŞ°À‚Éã‘‚«‚·‚é
    blnRet = True
        
ExitFunc:
    On Error GoTo 0
    If Not blnRet Then
        Call zsubLog(strLog$, strLogDesc$, True)
    End If
    SysParaDataCSVRead = blnRet
    Exit Function

SysParaDataCSVRead_Err:
    blnRet = False
    GoTo ExitFunc

End Function
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FSysParaDataCSVWrite
' ‹@  ”\FƒVƒXƒpƒ‰ƒf[ƒ^‘
' ˆø  ”FInteger : Ú¼Ëß”Ô†
' @  @FString  : Ì§²Ù–¼
' –ß‚è’lFBoolean : Œ‹‰Ê , ¬Œ÷:True,¸”s:False
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Public Function SysParaDataCSVWrite(ByVal intRecipeNo As Integer, _
                                    ByVal strFilename As String) As Boolean

    Dim intIp1              As Integer
    Dim intIp2              As Integer
    Dim intIp3              As Integer
    Dim typSysParaData      As SysParaDataType
    Dim intFreeFile         As Integer              ' ƒtƒ@ƒC?”Ô?Ši”[—p
    Dim blnFileOpen         As Boolean
    Dim strTemp             As String
    Dim intMax              As Integer
    Dim intMin              As Integer
    Dim blnRet              As Boolean
    Dim lngMax              As Long
    Dim strLog              As String
    Dim strLogDesc          As String

    On Error GoTo SysParaDataCSVWrite_Err

    blnFileOpen = False
    blnRet = False
    strLog$ = "SysParaDataCSVWrite"
    lngMax& = fncGetMaxSysParaCount&

    If (intRecipeNo% < 1) Or (lngMax& < intRecipeNo%) Then
        strLogDesc$ = "Out of range, SysPara No:[" & intRecipeNo% & "]"
        SysParaDataCSVWrite = blnRet
        GoTo ExitFunc
    End If

    intMin% = SysParaFileControl.SysParaLimitGet(False, e_SysParaLimitType.elt_SysParaTextLine)
    intMax% = SysParaFileControl.SysParaLimitGet(True, e_SysParaLimitType.elt_SysParaTextLine)
    intIp1% = intRecipeNo%
    typSysParaData = g_typSysParaData(intIp1%)
    ' ƒeƒLƒXƒgƒtƒ@ƒC?ƒI[ƒv?
    intFreeFile% = FreeFile()
    Open strFilename$ For Output As #intFreeFile
    blnFileOpen = True

    ' ƒ^ƒCƒg?o—Í
    If LOF(intFreeFile%) = 0 Then
        Print #intFreeFile, DEF_CSV_FILE_TAG
    End If

    ' SysParaID(ŒÅ’è)•Û‘¶
    Print #intFreeFile, DEF_CSV_NAME_E & "," & typSysParaData.strSysparaID$

    ' SysParaData•Û‘¶
    For intIp2% = 1 To m_typSysParaListIndex.intFileMaxCount%
        For intIp3% = intMin% To intMax%

            With m_typSysParaListText(intIp2%, intIp3%)

                If Len(Trim$(.strNo$)) > 0 And .strAt$ <> "@" Then
                    Print #intFreeFile, Format$(intIp2%, "00") & "," & .strNo$ & "," & .strNameTextE$ & "," & .strOtherTextE$ & "," & .strUnit$ & "," & typSysParaData.strSysparaData$(intIp2%, intIp3%)
                End If

            End With

        Next intIp3%
    Next intIp2%

    ' ÅIXV“ú•Û‘¶
    strTemp$ = typSysParaData.strSysparaEntDate$
    Print #intFreeFile, DEF_CSV_DATE_E & "," & strTemp$
    Close #intFreeFile
    blnRet = True

ExitFunc:
    On Error GoTo 0

    If Not blnRet Then
        Call zsubLog(strLog$, "SysPara Num:[" & intRecipeNo% & "], FileName[" & strFilename$ & "]", True)
    End If

    SysParaDataCSVWrite = blnRet
    Exit Function

SysParaDataCSVWrite_Err:

    If blnFileOpen = True Then
        Close #intFreeFile
    End If

    SysParaDataCSVWrite = False
    GoTo ExitFunc

End Function
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubEnableChange
' ‹@  ”\FEnableChange(ˆ—“à—e‚É‚æ‚èƒRƒ“ƒgƒ[ƒ‹•\¦ó‘Ô‚ğ•ÏX‚·‚é)
' ˆø  ”FInteger : Ó°ÄŞ”Ô†
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub subEnableChange(intMode As Integer)

    Dim blnResult   As Boolean

    Select Case intMode%
    Case 0
        ' ’Êíó‘Ô
        gridSysparaOffLine.Enabled = True       ' SysPara DataGridg—p‰Â
        If 1 < g_typSystemParam.typRecipe.intRecipeTypeCount% Then
            CmbRecipeType.Enabled = True        ' SysPara RecipeType‘I‘ğºİÎŞg—p‰Â
        End If
        ' Œ»İAccount‚É•ÒWŒ ŒÀ‚ª—L‚é‚©‚ğ”FØ‚·‚é
        blnResult = CheckExecuteEnabled(DEFP_MY_PWFUNCNO%)
        If blnResult Then
            Call subButtonEnable(tlbMenu, enumCommandNo.eExit, enumCommandNo.eEdit, enumCommandNo.eSend, enumCommandNo.eCSV, enumCommandNo.eLoad, enumCommandNo.eRemove)
            ' ‘—MÎŞÀİ‚Ìg—p‰ÂØ‘Ö
            Call subChangeSendMode
        Else
            Call subButtonEnable(tlbMenu, enumCommandNo.eExit, enumCommandNo.eCSV, enumCommandNo.eRemove)
        End If
    Case 1
        ' •ÒWó‘Ô
        gridSysparaOffLine.Enabled = True         ' SysParaData Gridg—p‰Â
        If 1 < g_typSystemParam.typRecipe.intRecipeTypeCount% Then
            CmbRecipeType.Enabled = False           ' SysParaType‘I‘ğºİÎŞg—p•s‰Â
        End If
        Call subButtonEnable(tlbMenu, enumCommandNo.eSave, enumCommandNo.eCancel)
    End Select
    ' ƒXƒNƒ[ƒ‹ƒo[‚àƒOƒŠƒbƒh‚É˜A“®‚³‚¹‚é
    Call P_ScrollbarModule.subChangeEnabled( _
                                gridSysparaOffLine.Rows, ListScroll.LargeChange, _
                                cmdScroll0, cmdScroll1, _
                                cmdPage0, cmdPage1, _
                                cmdTip0, cmdTip1 _
                                           )
    ' ƒtƒH[ƒ€‚ªƒ[ƒh‚³‚ê‚Ä‚¢‚é‚©’²‚×‚é
    If basKeySetting.IsLoadForm(dlgKeyBoard) Then Unload dlgKeyBoard

End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubChangeSendMode
' ‹@  ”\FSendModeØŠ·ˆ—
' ˆø  ”F–³‚µ
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub subChangeSendMode()

    Dim blnEnable   As Boolean

    ' ‘—MÎŞÀİ‚Ìg—p‰ÂØ‘Ö
    blnEnable = False
    If m_lngCurWaferType& = CLng(g_intWaferMode%) Then
        ' g—p‰Â
        blnEnable = True
    End If
    If blnEnable Then
        ' g—p‰Â
        Call P_ToolbarModule.subButtonSpotEnable(tlbMenu, enumCommandNo.eSend)
    Else
        ' g—p•s‰Â
        Call P_ToolbarModule.subButtonSpotDisable(tlbMenu, enumCommandNo.eSend)
    End If

End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubChangeEditMode
' ‹@  ”\FEditModeØŠ·ˆ—
' ˆø  ”F–³‚µ
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub subChangeEditMode(ByVal blnEdit As Boolean)

    gridSysparaOffLine.Editable = blnEdit

End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubIniGridStyle
' ‹@  ”\FƒOƒŠƒbƒhƒXƒ^ƒCƒ‹İ’è
' ˆø  ”FVSFlexGrid : ‘ÎÛ¸ŞØ¯ÄŞ
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub subIniGridStyle(ByVal gridSysPara As VSFlexGrid)

    Dim strLog          As String
    '
    Call Err.Clear
    On Error GoTo ErrExit
    '
    strLog$ = "subIniGridStyle"
    
    With gridSysPara
        .Editable = flexEDNone
        .ScrollBars = flexScrollBarNone 'ƒXƒNƒ[ƒ‹ƒo[‚È‚µ
        .AllowUserResizing = flexResizeColumns
        .ExtendLastCol = False
        .AllowSelection = False
        .SelectionMode = flexSelectionByRow
'        .BackColorSel = DEFP_COLOR_LITEPINK&
'        .ForeColorSel = DEFP_COLOR_BLACK&
        .FontSize = DEFP_GRID_FONT_SIZE%
        .FontBold = False
        .HighLight = flexHighlightAlways
        .FixedCols = 1
        .FixedRows = 1
        .AutoResize = False
            .FormatString$ = GRID_TITLE1_E$                   ' ‰pŒêƒ^ƒCƒgƒ‹
        .ColWidth&(0) = picSetvalue.TextWidth!(String$(4 + 1, "#"))
        .ColHidden(0) = False
        .ColWidth&(1) = picSetvalue.TextWidth!(String$(30 + 1, "#"))
        .ColHidden(1) = False
        .ColWidth&(2) = picSetvalue.TextWidth!(String$(20 + 1, "#"))
        .ColHidden(2) = False
        .ColWidth&(3) = picSetvalue.TextWidth!(String$(10 + 1, "#"))
        .ColHidden(3) = False
        .ColWidth&(4) = picSetvalue.TextWidth!(String$(4 + 1, "#"))
        .ColHidden(4) = True
        .ColWidth&(5) = picSetvalue.TextWidth!(String$(4 + 1, "#"))
        .ColHidden(5) = True
    End With

ExitSub:
    On Error GoTo 0
    Exit Sub

ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitSub

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FtxtEdit_Change
' ‹@  ”\F•ÒWÎŞ¯¸½‚Ì•ÒW²ÍŞİÄ
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub txtEdit_Change(Index As Integer)

    If m_lngKeyBoard_Row& >= 1 Then
        With gridSysparaOffLine
            .Row& = m_lngKeyBoard_Row&
            .TopRow& = m_lngKeyBoard_TopRow&
            If .TextMatrix$(.Row&, .Col&) <> txtEdit(Index%).Text Then
                .TextMatrix$(.Row&, .Col&) = txtEdit(Index%).Text
                Call gridSysparaOffLine_AfterEdit(.Row&, .Col&)
            End If
        End With
    End If

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridSysparaOffLine_BeforeEdit
' ‹@  ”\FƒGƒfƒBƒbƒg‘O‚Ìİ’è
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' @  @FLong    : s”Ô†
' @  @FLong    : —ñ”Ô†
' @  @FBoolean : ·¬İ¾ÙÌ×¸Ş
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub gridSysparaOffLine_BeforeEdit(ByVal Row As Long, _
                                          ByVal Col As Long, _
                                          Cancel As Boolean)

    Dim intFileNo           As Integer
    Dim intPos              As Integer
    Dim intDigit            As Integer
    Dim intWordNum          As Integer

    With gridSysparaOffLine
        intFileNo% = CInt("0" & gridSysparaOffLine.TextMatrix$(.Row&, 4))
        intPos% = CInt("0" & gridSysparaOffLine.TextMatrix$(.Row&, 5))
        With m_typSysParaListText(intFileNo%, intPos%)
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
    End With

End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridSysparaOffLine_AfterEdit
' ‹@  ”\FƒGƒfƒBƒbƒgŒã‚Ìİ’è
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' @  @FLong    : s”Ô†
' @  @FLong    : —ñ”Ô†
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub gridSysparaOffLine_AfterEdit(ByVal Row As Long, _
                                         ByVal Col As Long)

    Dim intFileNo       As Integer
    Dim strLog          As String
    Dim intPos          As Integer
    Dim strInputData    As String           ' “ü—Íƒf[ƒ^ˆê‹L‰¯
    Dim strDigit        As String           ' ¬”“_ˆÈ‰ºˆê‹L‰¯(Str)
    Dim strHex          As String           ' HEXƒ‚[ƒhˆê‹L‰¯(Str)
    Dim intWordNum      As Integer          ' Word”ˆê‹L‰¯(Integer)
    Dim strMin          As String           ' MIN’lˆê‹L‰¯(Str)
    Dim strMax          As String           ' MAX’lˆê‹L‰¯(Str)
    Dim strSetData      As String           ' ƒ`ƒFƒbƒNŒã“ü—Íƒf[ƒ^
    Dim strErrMsg       As String
    Dim strData(2)      As String

    strLog$ = "gridSysparaOffLine_AfterEdit"
    With gridSysparaOffLine
        If 0& >= .Row& Then
            .Row& = 1&
        End If
        strInputData$ = .TextMatrix$(.Row&, .Col&)                          ' “ü—Íƒf[ƒ^ˆê‹L‰¯
        intFileNo% = CInt("0" & gridSysparaOffLine.TextMatrix$(.Row&, 4))
        intPos% = CInt("0" & gridSysparaOffLine.TextMatrix$(.Row&, 5))
        With m_typSysParaListText(intFileNo%, intPos%)
            strDigit$ = CStr(.intDigit%)    ' ¬”“_ˆÈ‰º
            strHex$ = "0"                   ' BCD/HEX
            strMin$ = CStr(.lngMin&)        ' MIN’l
            strMax$ = CStr(.lngMax&)        ' MAX’l
            intWordNum% = .intSetUAddr%     ' Word”
        End With
        ' “ü—Íƒf[ƒ^ƒ`ƒFƒbƒN(Ú¼Ëß‚Æ“¯‚¶‘®‚Ìˆ×,Ú¼Ëß”Å‚ğ’¼Úg—p‚·‚é)
        strSetData$ = fncCheckInputRcpData$(strInputData$, _
                                            strDigit$, _
                                            strHex$, _
                                            intWordNum%, _
                                            strMin$, _
                                            strMax$, _
                                            GRID_VALINPUTLEN)
        ' “ü—Íƒf[ƒ^”»’è
        If strSetData$ = String$(GRID_VALINPUTLEN%, "-") Then
            ' ƒf[ƒ^ˆÙí(Œ³‚É–ß‚·)
             strSetData$ = m_typSysParaData.strSysparaData$(intFileNo%, intPos%)
'add. 2015/03/05 K.Kimura C³ --->
            With m_typSysParaListText(intFileNo%, intPos%)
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
'<--- add. 2015/03/05 K.Kimura C³
            .TextMatrix$(.Row&, .Col&) = strSetData$
            Exit Sub
        End If
        ' ƒf[ƒ^OK
        .TextMatrix$(.Row&, .Col&) = strSetData$
        m_typSysParaData.strSysparaData$(intFileNo%, intPos%) = strSetData$
    End With

End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridSysparaOffLine_EnterCell
' ‹@  ”\FƒZƒ‹ƒJ[ƒ\ƒ‹‚Ì•\¦(sƒJ[ƒ\ƒ‹‚Ì•\¦)
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub gridSysparaOffLine_EnterCell()

    ' ƒJƒŒƒ“ƒgRow‚ª0‚Ì‚ÍƒJ[ƒ\ƒ‹‚ğ•\¦‚µ‚È‚¢
    If gridSysparaOffLine.Row& <= 0 Then
        Exit Sub
    End If
    With gridSysparaOffLine
        ' ƒ}ƒEƒXƒNƒŠƒbƒN‚É‚æ‚èƒZƒ‹‚ª‘I‘ğ‚³‚ê‚½‚ÌƒJƒŒƒ“ƒgƒZƒ‹”»’è
        If m_blnEditMode = True Then
            .Col& = GRID_SETVALCOL%
        End If
    End With

End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridSysparaOffLine_DblClick
' ‹@  ”\FƒOƒŠƒbƒh€–Úƒ_ƒuƒ‹ƒNƒŠƒbƒN
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub gridSysparaOffLine_DblClick()

    If m_blnEditMode = True Then
        gridSysparaOffLine.Col = GRID_SETVALCOL
        Call gridSysparaOffLine_BeforeEdit(gridSysparaOffLine.Row&, GRID_SETVALCOL%, False)
        m_lngKeyBoard_Row& = gridSysparaOffLine.Row&
        m_lngKeyBoard_TopRow& = gridSysparaOffLine.TopRow&
        Me.txtEdit(1).Text = gridSysparaOffLine.TextMatrix$(gridSysparaOffLine.Row&, GRID_SETVALCOL%)
        ' ƒtƒH[ƒ€‚ªƒ[ƒh‚³‚ê‚Ä‚¢‚é‚©’²‚×‚é
        If basKeySetting.IsLoadForm(dlgKeyBoard) Then Unload dlgKeyBoard
        Call basKeySetting.InPutKeyBoard(txtEdit(1), INPUTFLAG_TXT, gridSysparaOffLine.EditMaxLength&, , , True, Me)
    End If

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridSysparaOffLine_KeyDown
' ‹@  ”\FƒL[“ü—Íˆ—
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' @  @FInteger : ·°º°ÄŞ
' @  @FInteger : ¼ÌÄº°ÄŞ
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub gridSysparaOffLine_KeyDown(KeyCode As Integer, _
                                       Shift As Integer)

    If m_blnEditMode = True Then
        With gridSysparaOffLine
            Select Case KeyCode%
            Case vbKeyLeft
                .Col& = GRID_SETVALCOL%
            Case vbKeyRight
                .Col& = GRID_SETVALCOL%
            Case Else
            End Select
        End With
    End If

End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridSysparaOffLine_KeyPress
' ‹@  ”\FNo sound
' ˆø  ”FInteger : ²İÃŞ¯¸½”Ô†
' @  @FInteger : ·°±½·°
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub gridSysparaOffLine_KeyPress(KeyAscii As Integer)

    If KeyAscii% = vbKeyReturn Then
        KeyAscii% = 0
    End If
    
End Sub
' ------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubChangeScrollbar
' ‹@  ”\F½¸Û°ÙÊŞ°‚Ì’l•ÏX
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub subChangeScrollbar()

    Dim gridSysPara     As VSFlexGrid

    Set gridSysPara = gridSysparaOffLine
    ' ƒXƒNƒ[ƒ‹ƒo[AƒXƒNƒ[ƒ‹ƒ{ƒ^ƒ“ˆÊ’u‚Ì‰Šú‰»
    With gridSysPara
        Call P_ScrollbarModule.subChangeEnabled( _
                                    .Rows, ListScroll.LargeChange, _
                                    cmdScroll0, cmdScroll1, _
                                    cmdPage0, cmdPage1, _
                                    cmdTip0, cmdTip1 _
                                               )
        Call P_ScrollbarModule.subInitVScrollBarValue(ListScroll, 1, .Rows - 1, .Row, 1, .BottomRow - 1)
    End With
    Set gridSysPara = Nothing

End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FcmdScroll0_Click
' ‹@  ”\Fã½¸Û°Ù(½¸Û°Ù0)ÎŞÀİ‰Ÿ‰º²ÍŞİÄ
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub cmdScroll0_Click()

    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subChangeVScrollBarValue(0, ListScroll)
    
End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FcmdScroll0_Click
' ‹@  ”\F‰º½¸Û°Ù(½¸Û°Ù1)ÎŞÀİ‰Ÿ‰º²ÍŞİÄ
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub cmdScroll1_Click()

    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subChangeVScrollBarValue(1, ListScroll)
    If ListScroll.Value > gridSysparaOffLine.TopRow + (ListScroll.LargeChange - 1) Then
        gridSysparaOffLine.TopRow = gridSysparaOffLine.TopRow + 1
    End If

End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FcmdPage0_Click
' ‹@  ”\Fƒy[ƒWup(ƒy[ƒW0)ÎŞÀİ‰Ÿ‰º²ÍŞİÄ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub cmdPage0_Click()

    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subChangeVScrollBarValuePage(0, gridSysparaOffLine, ListScroll)

End Sub
' ---------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FcmdPage1_Click
' ‹@  ”\Fƒy[ƒWdown(ƒy[ƒW1)ÎŞÀİ‰Ÿ‰º²ÍŞİÄ
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub cmdPage1_Click()

    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subChangeVScrollBarValuePage(1, gridSysparaOffLine, ListScroll)
    If gridSysparaOffLine.TopRow + ListScroll.LargeChange > gridSysparaOffLine.Rows Then
        gridSysparaOffLine.TopRow = gridSysparaOffLine.Rows - ListScroll.LargeChange
    Else
        gridSysparaOffLine.TopRow = gridSysparaOffLine.TopRow + ListScroll.LargeChange
    End If

End Sub
' ---------------------------------------------------------------------------

'----------------------------------------------------------------------------
' ŠÖ”–¼FcmdTip0_Click
' ‹@  ”\Fæ“ªƒ{ƒ^ƒ“‰Ÿ‰º
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub cmdTip0_Click()

    ListScroll.Value = 1

End Sub
' ---------------------------------------------------------------------------

'----------------------------------------------------------------------------
' ŠÖ”–¼FcmdTip1_Click
' ‹@  ”\FI’[ƒ{ƒ^ƒ“‰Ÿ‰º
' statusFÁª¯¸Ï
' ---------------------------------------------------------------------------
Private Sub cmdTip1_Click()

    ListScroll.Value = gridSysparaOffLine.Rows - ListScroll.LargeChange
    gridSysparaOffLine.TopRow = gridSysparaOffLine.Rows - ListScroll.LargeChange

End Sub
' ---------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FListScroll_Change
' ‹@  ”\FcƒXƒNƒ[ƒ‹ƒo[•ÏX
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub ListScroll_Change()

    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subVScrollGrid(gridSysparaOffLine, ListScroll)
    If gridSysparaOffLine.TopRow > ListScroll.Value Then
        gridSysparaOffLine.TopRow = ListScroll.Value
    End If

End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FListScroll_Scroll
' ‹@  ”\FcƒXƒNƒ[ƒ‹ƒo[•ÏX
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub ListScroll_Scroll()

    If m_blnNoScroll Then Exit Sub
    Call ListScroll_Change

End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FgridSysparaOffLine_SelChange
' ‹@  ”\FƒOƒŠƒbƒhƒZƒ‹•ÏX‚ÌƒXƒNƒ[ƒ‹ƒo[“¯Šú
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub gridSysparaOffLine_SelChange()

    Dim strLog      As String

    Call Err.Clear
    On Error GoTo ErrExit

    strLog$ = "gridSysparaOffLine_SelChange"
    ' ƒOƒŠƒbƒhƒZƒ‹•ÏX‚ÌƒXƒNƒ[ƒ‹ƒo[“¯Šú
    m_blnNoScroll = True
    Call P_ScrollbarModule.subGridScrollVScroll(gridSysparaOffLine, ListScroll)
    m_blnNoScroll = False

ExitSub:
    On Error GoTo 0
    Exit Sub

ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitSub

End Sub
'-----------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzfunGetSysParaFileNum
' ‹@  ”\FÚ¼Ëß”z—ñ”Ô†‚ğÚ¼Ëßí•Ê”Ô†‚É•ÏŠ·‚·‚é
' ˆø  ”FInteger : Ú¼Ëß‚Ìí•Ê”Ô†
' @  @FInteger : Ú¼Ëß\‘¢‘Ì‚Ì”z—ñ”Ô†
' –ß‚è’lF³í:0, ´×°:n
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Function zfunGetSysParaFileNum(ByRef intFileNum As Integer) As Integer

    Dim strLog      As String
    Dim intIndex    As Integer
    Dim intRet      As Integer
    Dim intMin      As Integer
    Dim intMax      As Integer

    intRet = -1
    strLog$ = "zfunGetSysParaFileNum"
    intMin% = SysParaFileControl.SysParaLimitGet(False, elt_SysParaArea)
    intMax% = m_typSysParaListIndex.intFileMaxCount%
    ' ºİÎŞÎŞ¯¸½‚Ì‘I‘ğ’lÁª¯¸
    intIndex% = Me.CmbContentTop.ListIndex%
    If intIndex% < 0 Then
        ' ºİÎŞ–¢‘I‘ğ(‚ ‚è‚¦‚È‚¢ƒnƒY)
        GoTo ExitFunc
    End If
    intIndex% = intIndex%
    If intIndex% < intMin% Or Me.CmbContentTop.ListCount% < intIndex% Then
        ' ”ÍˆÍ´×°
        GoTo ExitFunc
    End If
    intFileNum% = m_typSysParaListIndex.intTypeNo(intIndex%)
    intRet% = 0

ExitFunc:
    On Error GoTo 0
    If intRet% <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & intRet% & "], Index:[" & intIndex% & "]", True)
    End If
    zfunGetSysParaFileNum% = intRet%

End Function
'

' ---------------------------------------------------------------------------
' ŠÖ”–¼FsubUpdateCmbContentTop
' ‹@  ”\FƒŒƒVƒsí•Ê‘I‘ğƒRƒ“ƒ{‚ÌXV
' ˆø  ”FInteger : ‘I‘ğ‚³‚ê‚éCmbContentTop‚Ì²İÃŞ¯¸½”Ô†
' –ß‚è’lF³í:0, ´×°:n
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Function subUpdateCmbContentTop(Optional ByVal intIndex As Integer = -1) As Long

    Dim intLp1      As Integer
    Dim lngRet      As Long
    Dim intMax      As Integer
    Dim intPrvPos   As Integer
    Dim strALL      As String
    Dim strLog      As String

    Call Err.Clear
    On Error GoTo ErrExit

    strLog$ = "subUpdateCmbContentTop"
    lngRet = -1
    ' —LŒø‚Èˆø”‚ª–³‚¢
    If intIndex% < 0 Then
        ' Œ»İ’l‚ğ•Û
        intPrvPos% = CmbContentTop.ListIndex%
        If intPrvPos% < 0 Then
            ' Œ»İ’l‚ª–³Œø‚Èê‡(‘½•ª‚±‚±‚É‚Í—ˆ‚È‚¢ƒnƒY)
            intPrvPos% = 0
        End If
        ' Œ»İ’l‚ÅÄ•\¦
        intIndex% = intPrvPos%
    End If
    'ƒŒƒVƒs‘I‘ğƒvƒ‹ƒ_ƒEƒ“ƒƒjƒ…[ì¬
    CmbContentTop.Clear
        strALL$ = DEF_ALL_NAME_E$
    CmbContentTop.AddItem strALL$
    intMax = UBound(m_typSysParaListIndex.strAreaType)
    For intLp1% = 1 To intMax
        CmbContentTop.AddItem Left$(Trim$(m_typSysParaListIndex.strAreaType$(intLp1%)) & Space$(15), 15)
    Next intLp1%
    ' ²İÃŞ¯¸½”Ô†‚ğÄ¾¯Ä
    If intIndex < 0 Or intMax% < intIndex% Then
        ' ”ÍˆÍŠO‚Ìê‡‚Íæ“ªs‚É¾¯Ä
        intIndex% = 0
    End If
    ' •\¦ˆÊ’uƒZƒbƒg(intIndex% ‚ª ListIndex“à‚Ì—LŒø”ÍˆÍ‚É‚ ‚Á‚½)
    CmbContentTop.ListIndex% = intIndex%
    lngRet& = 0
    
ExitFunc:
    On Error GoTo 0
    subUpdateCmbContentTop = lngRet&
    Exit Function

ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzsubDispDialog
' ‹@  ”\FŠm”FÀŞ²±Û¸Ş‚ğ•\¦‚·‚é
' ˆø  ”FenumDlgFuncNum  : Šm”FÀŞ²±Û¸Ş‹@”\”Ô†
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub zsubDispDialog(ByVal enmFuncNum As enumDlgFuncNum)

    Dim strCaption  As String
    Dim strMsg      As String
    Dim Lp1         As Integer
    Dim intMax      As Integer
    
    ' Šm”Fƒ_ƒCƒAƒƒO•\¦‘O‚Éƒ`ƒFƒbƒN‚ğs‚¢AƒƒbƒZ[ƒW‚ğ•\¦‚·‚é
    Select Case enmFuncNum
        Case enumDlgFuncNum.edfn_Save
            intMax% = g_typSystemParam.typWaferMax.intPortCount%
            For Lp1% = 1 To intMax%
                ' ’…H’†æ“¾
                If fncGetProStart(Lp1%) = True Then
                        strMsg$ = "Under processing, it isn't possible to change."
                    Call frmMsgBox.ShowMessageBox("Save Failure", strMsg$, 5000)
                    Exit Sub
                End If
            Next Lp1%
                strCaption$ = "Confirmation of the recipe save"
                strMsg$ = "Selected recipe will be changed." & vbCrLf & "Do you continue recipe SAVE operation?"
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
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub m_frmMsgDialog_ResponseSet(ByVal intResNo As Integer)

    If intResNo = eDialogRet.eRetOK Then
        ' Dialog‚ÅOK‚ª‘I‘ğ‚³‚ê‚½
        Select Case m_enmFuncNum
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

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzsubErrLog
' ‹@  ”\FÓ¼Ş­°Ùê—p´×°Û¸Ş×¯Êß°ŠÖ”
' ˆø  ”FString  : Û¸Ş•¶š—ñ(Ó¼Ş­°Ù–¼)
' @  @FBoolean : ´×°—pÌ×¸Ş
' statusF¼½Êß×‘Î‰
' ---------------------------------------------------------------------------
Private Sub zsubErrLog(ByVal strModName As String, _
                       ByVal lngErrNum As Long, _
                       ByVal strErrSrc As String, _
                       ByVal strErrDesc As String)

    Dim strLog  As String

    If strModName$ = "" Then Exit Sub          ' ‘ÎÛÃŞ°À–³‚µ
    strLog$ = strModName$ & ": Error Occured "
    Call GS_LogError("frmSystemParamater." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)

End Sub

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzsubLog
' ‹@  ”\FÓ¼Ş­°Ùê—pÛ¸Ş×¯Êß°ŠÖ”
' ˆø  ”FString  : Û¸Ş•¶š—ñ(Ó¼Ş­°Ù–¼)
' @  @FString  : Û¸Ş•¶š—ñ(Ú×)
' @  @FBoolean : ´×°—pÌ×¸Ş
' statusF¼½Êß×‘Î‰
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
    Call GS_LogEvt("frmSystemParamater." & strLog$, blnErr)

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ŠÖ”–¼FSysparaDateRefresh
' ‹@  ”\FƒVƒXƒpƒ‰XV“úXV
' ˆø  ”F‚È‚µ
' statusF¼½Êß×‘Î‰
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SysparaDateRefresh()

    Dim strDate     As String   ' “ú•t•¶š—ñ
    Dim strTime     As String   ' •¶š—ñ
    Dim strValue    As String   ' •\¦•¶š—ñ

    If m_blnEditMode Then
        Exit Sub
    End If
    m_typSysParaData = g_typSysParaData(m_lngCurWaferType)
    strValue$ = "Last Update: "
    If m_typSysParaData.strSysparaEntDate <> "" Then
        strDate$ = CDate(Format$(Left$(m_typSysParaData.strSysparaEntDate$, 8), "@@@@/@@/@@"))
        strTime$ = Format$(Right$(m_typSysParaData.strSysparaEntDate$, 6), "@@:@@:@@")
        If IsDate(strDate$) Then
                strValue$ = strValue$ & Format$(strDate$, "mm/dd/yyyy") & Space$(1) _
                                    & Format$(strTime$, "hh:nn:ss AM/PM")
        End If
    End If
    lblDate.Caption$ = strValue$

End Sub
