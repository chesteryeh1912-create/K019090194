VERSION 5.00
Object = "{D76D7130-4A96-11D3-BD95-D296DC2DD072}#1.0#0"; "Vsflex7D.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmAlarmList 
   BackColor       =   &H80000005&
   BorderStyle     =   3  '¬˘Ωu©T©wπÔ∏‹§Ë∂Ù
   Caption         =   "ALARM"
   ClientHeight    =   8355
   ClientLeft      =   1650
   ClientTop       =   2145
   ClientWidth     =   12540
   ControlBox      =   0   'False
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   8355
   ScaleWidth      =   12540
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
      Left            =   9945
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   15
      Top             =   1785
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
      Left            =   9945
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   14
      Top             =   1230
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
      Left            =   9945
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   13
      Top             =   675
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
      Left            =   9945
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   12
      Top             =   2340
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
      Left            =   9945
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   11
      Top             =   120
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
      Left            =   9945
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   10
      Top             =   2895
      Width           =   555
   End
   Begin VB.VScrollBar ListScroll 
      Height          =   975
      LargeChange     =   5
      Left            =   9240
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   705
      Visible         =   0   'False
      Width           =   555
   End
   Begin VB.Timer timAlarmTimer 
      Left            =   0
      Top             =   0
   End
   Begin Threed.SSCommand Command_EXIT 
      Height          =   915
      Left            =   120
      TabIndex        =   0
      Top             =   7200
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1614
      _StockProps     =   78
      Caption         =   "EXIT"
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
   Begin VSFlex7DAOCtl.VSFlexGrid fgrdGrid7 
      Height          =   3495
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   9825
      _cx             =   17330
      _cy             =   6165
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
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      BackColorFixed  =   -2147483633
      ForeColorFixed  =   -2147483630
      BackColorSel    =   -2147483635
      ForeColorSel    =   -2147483634
      BackColorBkg    =   -2147483636
      BackColorAlternate=   -2147483643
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
      Cols            =   10
      FixedRows       =   1
      FixedCols       =   1
      RowHeightMin    =   0
      RowHeightMax    =   0
      ColWidthMin     =   0
      ColWidthMax     =   0
      ExtendLastCol   =   0   'False
      FormatString    =   ""
      ScrollTrack     =   0   'False
      ScrollBars      =   0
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
   Begin Threed.SSPanel pnlAlarmHelp 
      Height          =   2895
      Left            =   120
      TabIndex        =   3
      Top             =   4080
      Width           =   9855
      _Version        =   65536
      _ExtentX        =   17383
      _ExtentY        =   5106
      _StockProps     =   15
      BackColor       =   -2147483633
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelInner      =   1
      Begin VB.Label lblHELP 
         Caption         =   "Label1"
         Height          =   2700
         Left            =   360
         TabIndex        =   4
         Top             =   120
         Width           =   9135
      End
   End
   Begin Threed.SSCommand Command_RETRY 
      Height          =   915
      Left            =   6705
      TabIndex        =   6
      Top             =   7200
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1614
      _StockProps     =   78
      Caption         =   "RE-TRY"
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
   Begin Threed.SSCommand Command_FORCE 
      Height          =   915
      Left            =   9585
      TabIndex        =   7
      Top             =   7200
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1614
      _StockProps     =   78
      Caption         =   "FORCE"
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
   Begin Threed.SSCommand Command_CONTINUE 
      Height          =   915
      Left            =   8145
      TabIndex        =   8
      Top             =   7200
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1614
      _StockProps     =   78
      Caption         =   "CONTINUE"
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
   Begin Threed.SSCommand Command_STOP 
      Height          =   915
      Left            =   11025
      TabIndex        =   9
      Top             =   7200
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1614
      _StockProps     =   78
      Caption         =   "STOP"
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
   Begin VB.Label lblComment 
      BackStyle       =   0  '≥z©˙
      Caption         =   "Conditions"
      Height          =   255
      Left            =   240
      TabIndex        =   5
      Top             =   3720
      Width           =   1575
   End
End
Attribute VB_Name = "frmAlarmList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ÉEÉFÉnÅ[îçó£ëïíu
'
'           [ frmAlarmList ]
'
'
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2009/01/21
'
'============================================================================
Option Explicit

'============================================================================
' íËêîíËã`
'============================================================================
Private Const OCCUR_TIME_DISPLAY_NEED   As Integer = 1  ' ÉAÉâÅ[ÉÄî≠ê∂éûì˙éûï\é¶ïKóv 0:ïsïKóv 1:ïKóv

Private Const DEF_FONT_BOLD             As Boolean = True
Private Const DEF_FONT_NAME             As String = "Courier New"      '''' "ÇlÇr ÉSÉVÉbÉN"
Private Const DEF_FONT_SIZE             As Integer = 12

Private Const DEF_PICBKCOL_NORMAL       As Long = &HFFC0C0

Private Const FORM_CAPTION_E            As String = "ALARM LIST"
Private Const FORM_CAPTION_J            As String = "ALARM LIST"     '''"ÉAÉâÅ[ÉÄ ÉäÉXÉg"

Private Const LABEL_CAPTION_E           As String = "Conditions"
Private Const LABEL_CAPTION_J           As String = "Conditions"     ''' "ïúãåï˚ñ@"

Private Const CMD_EXIT_E                As String = "Exit Sub"
Private Const CMD_EXIT_J                As String = "Exit Sub"

Private Const CMD_REFRASH_E             As String = "Refresh"
Private Const CMD_REFRASH_J             As String = "Refresh"

Private Const GRID_TITLE_J              As String = "ALARM ID|ÉAÉâÅ[ÉÄì‡óe                                       |î≠ê∂éûçè              |DISPLAY|LOG|COLOR|SECS|ERROR|ATTR|BZ|CSTOP|BATH|LDSTOP|ITEMNO|EQNO|SET FILE NAME             "
Private Const GRID_TITLE_E              As String = "ALARM ID|ALARM TEXT                                         |OCCUR DATE_TIME       |DISPLAY|LOG|COLOR|SECS|ERROR|ATTR|BZ|CSTOP|BATH|LDSTOP|ITEMNO|EQNO|SET FILE NAME             "

Private Const DEF_ALRAM_DISP_ROW        As Long = 5

Private Const CMD_RETRY_E           As String = "Retry"
Private Const CMD_RETRY_J           As String = "Retry"
Private Const CMD_CONTINUE_E        As String = "Continue"
Private Const CMD_CONTINUE_J        As String = "Continue"
Private Const CMD_FORCE_E           As String = "FORCE"
Private Const CMD_FORCE_J           As String = "Force"
Private Const CMD_STOP_E            As String = "Stop"
Private Const CMD_STOP_J            As String = "Stop"
Private Const MDEF_STOPBTN_ON_TIME  As Long = 2000  ' msec
' 20200218 allen for alarm extend
' Ins. 2015/11/05 by Y.Tanabe ***>
Private Const DEFP_MY_ACCFUNCNO2    As Integer = 211    ' ÉäÉJÉoÉäÅ[É{É^ÉìëÄçÏâ¬î\
' <***

'============================================================================
' óÒãìå^êÈåæ
'============================================================================
Private Enum eAlarmGridCol
    eColAlmID = 0
    eColAlmTX
    eColDTTM
    eColDisp
    eColLog
    eColColor
    eColSECS
    eColErr
    eColAttr
    eColBZ
    eColStop
    eColBath
    eColLDStop
    eColItemNo
    eColEqNo
    eColFName
    eColEnd
End Enum

'============================================================================
' ïœêîíËã`
'============================================================================
Private m_blnIsFormLoad         As Boolean              ' ÉtÉHÅ[ÉÄÇÃèâä˙ê›íËäÆóπÉtÉâÉO

Private m_blnNoScroll           As Boolean

Private m_lngCursorPoint        As Long                 ' åªç›ÇÃëIëÉJÅ[É\Éã
Private m_lngOldCursor          As Long                 ' åªç›ÇÃëIëÉJÅ[É\Éã(ëOâÒíl)
'
Private m_frmOwner              As Form                 ' êeÉtÉHÅ[ÉÄ
Private m_blnStopButtonON       As Boolean              ' StopÉ{É^ÉìâüÇµÇÃèÛë‘
Private m_clsStopBtnWdt         As New TimeScaleClass   ' í‚é~Œﬁ¿›âüÇµéûä‘åvë™óp
Private m_clsRecoverMask        As New StringListClass  ' ÿ∂ ﬁÿâ¬î€Ã◊∏ﬁÇÃÿΩƒ
'----------------------------------------------------------------------------

' êeÉtÉHÅ[ÉÄÇãLâØ
Public Property Set MyOwner(ByRef frmOwner As Form)
    Set m_frmOwner = frmOwner
End Property
'----------------------------------------------------------------------------

Private Sub Command_EXIT_Click()
    
    timAlarmTimer.Enabled = False
    
    'é©ï™ÇÉAÉìÉçÅ[ÉhÇµÇ‹Ç∑ÅB
    Unload Me

End Sub
'----------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFCommand_RETRY_Click
' ã@  î\ÅFçƒééçsŒﬁ¿›âüÇµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Command_RETRY_Click()

    Dim intRet                  As Integer          ' ñﬂÇËíl
' 20200218 allen for alarm extend no add
    ' Ins. 2015/11/05 by Y.Tanabe ***>
    ' å†å¿îªíË
    If CheckExecutable(DEFP_MY_ACCFUNCNO2%) <> True Then
        Exit Sub
    End If
    ' <***
    
    g_typWriteReq.blnErrRetryReq = True
    intRet% = fncWriteOpLog("Alarm recovery", _
                          "Alarm recovery", _
                          "The retry execution(AlarmID=" & CStr(g_AlarmStatus.intAlramID%) & ")", _
                          "The retry execution(AlarmID=" & CStr(g_AlarmStatus.intAlramID%) & ")", _
                          "0", GetCurrentLoginUserName$, intNowBilingalFlag%)


    ' ÉIÉyÉåÅ[É^ëÄçÏÉCÉxÉìÉgïÒçê
    Call SetHostEvent_OperatorCmd(E_OperatorCmd.Recovery_OP)
                    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFCommand_CONTINUE_Click
' ã@  î\ÅFë±çsŒﬁ¿›âüÇµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Command_CONTINUE_Click()

    Dim intRet                  As Integer          ' ñﬂÇËíl
' 20200218 allen for alarm extend no add
    ' Ins. 2015/11/05 by Y.Tanabe ***>
    ' å†å¿îªíË
    If CheckExecutable(DEFP_MY_ACCFUNCNO2%) <> True Then
        Exit Sub
    End If
    ' <***
    
    g_typWriteReq.blnErrContinueReq = True

    intRet% = fncWriteOpLog("Alarm recovery", _
                          "Alarm recovery", _
                          "The continue execution(AlarmID=" & CStr(g_AlarmStatus.intAlramID%) & ")", _
                          "The continue execution(AlarmID=" & CStr(g_AlarmStatus.intAlramID%) & ")", _
                          "0", GetCurrentLoginUserName$, intNowBilingalFlag%)
                          

    ' ÉIÉyÉåÅ[É^ëÄçÏÉCÉxÉìÉgïÒçê
    Call SetHostEvent_OperatorCmd(E_OperatorCmd.Recovery_OP)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFCommand_FORCE_Click
' ã@  î\ÅFã≠êßë±çsŒﬁ¿›âüÇµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Command_FORCE_Click()

    Dim intRet                  As Integer          ' ñﬂÇËíl
' 20200218 allen for alarm extend no add
    ' Ins. 2015/11/05 by Y.Tanabe ***>
    ' å†å¿îªíË
    If CheckExecutable(DEFP_MY_ACCFUNCNO2%) <> True Then
        Exit Sub
    End If
    ' <***

    g_typWriteReq.blnErrForceReq = True

    intRet% = fncWriteOpLog("Alarm recovery", _
                          "Alarm recovery", _
                          "The force continue execution(AlarmID=" & CStr(g_AlarmStatus.intAlramID%) & ")", _
                          "The force continue execution(AlarmID=" & CStr(g_AlarmStatus.intAlramID%) & ")", _
                          "0", GetCurrentLoginUserName$, intNowBilingalFlag%)
                          
                          
                          
                          

    ' ÉIÉyÉåÅ[É^ëÄçÏÉCÉxÉìÉgïÒçê
    Call SetHostEvent_OperatorCmd(E_OperatorCmd.Recovery_OP)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFCommand_STOP_MouseDown
' ã@  î\ÅFí‚é~Œﬁ¿›œ≥ΩâüÇµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Command_STOP_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
' 20200218 allen for alarm extend no add
    ' Ins. 2015/11/05 by Y.Tanabe ***>
    ' å†å¿îªíË
    If CheckExecutable(DEFP_MY_ACCFUNCNO2%) <> True Then
        Exit Sub
    End If
    ' <***
    
    ' âüÇ≥ÇÍénÇﬂåvéûäJén
    Call m_clsStopBtnWdt.Reset
    m_blnStopButtonON = True

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ä÷êîñºÅFCommand_STOP_MouseUp
' ã@  î\ÅFí‚é~Œﬁ¿›œ≥Ωï˙Çµ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Command_STOP_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)

    m_blnStopButtonON = False

End Sub

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubAlarmRecoverMaskMake
' ã@  î\ÅFî≠ê∂íÜÇÃ±◊∞—Ç≤Ç∆Ç…ÿ∂ ﬁÿ∞œΩ∏èÓïÒÇÿΩƒÇ÷ê∂ê¨Ç∑ÇÈ
' à¯  êîÅFÇ»Çµ
' ñﬂÇËílÅFÇ»Çµ
' ---------------------------------------------------------------------------
Private Sub zsubAlarmRecoverMaskMake()

    Dim intCt           As Integer
    Dim pLine           As New StringListClass
    
    
    ' ÿ∂ ﬁÿ∞œΩ∏Çèâä˙âª
    Call m_clsRecoverMask.Clear
    
    ' î≠ê∂íÜÇÃ±◊∞—îªíË
    intCt = 1
    Do While (intCt <= g_typAlarmStatus.intOnCount)

        With g_typAlarmStatus.typData(intCt).typArmList
           
            Call pLine.Clear
            Call pLine.Add(Trim(CStr(.lngAlmID)))   ' ALID
            Call pLine.Add(Trim(CStr(.Retry)))      ' ÉäÉgÉâÉC
            Call pLine.Add(Trim(CStr(.Continue)))   ' ë±çs
            Call pLine.Add(Trim(CStr(.Force)))      ' ã≠êßë±çs
            Call pLine.Add(Trim(CStr(.Stop)))       ' ÉXÉgÉbÉv

            ' œΩ∏ÿΩƒÇ÷êœÇÒÇ≈Ç®Ç≠
            Call m_clsRecoverMask.Add(pLine.CommaText)
            
        End With
    
        intCt = intCt + 1
    Loop
        
End Sub

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubAlarmRecoverMaskDisp
' ã@  î\ÅFÿ∂ ﬁÿ∞œΩ∏èÓïÒÿΩƒÇ…è]Ç¡Çƒÿ∂ ﬁÿ∞Œﬁ¿›ÇÃï\é¶Çêßå‰Ç∑ÇÈ
' à¯  êîÅFLong : ëIëíÜÇÃ±◊∞—ÿΩƒÇÃçsÇÃ≤›√ﬁØ∏Ω
' ñﬂÇËílÅFÇ»Çµ
' ---------------------------------------------------------------------------
Private Sub zsubAlarmRecoverMaskDisp(ByVal lngIndex As Long)

    Dim pOpal   As New OpalClass
    Dim pLine   As New StringListClass
    
    ' àÍíUÅAëSÇƒOFF
    Me.Command_RETRY.Enabled = False
    Me.Command_CONTINUE.Enabled = False
    Me.Command_FORCE.Enabled = False
    Me.Command_STOP.Enabled = False

    If lngIndex < 1 Or m_clsRecoverMask.Count < lngIndex Then
        ' îÕàÕäOÅH(í èÌãNÇ´Ç‹ÇπÇÒ)
        Exit Sub
    End If
    
    pLine.CommaText = m_clsRecoverMask.Strings((lngIndex - 1))
    If pLine.Count < 5 Then
        ' œΩ∏ÿΩƒÇ™âÛÇÍÇƒÇ¢ÇÈÅH(í èÌãNÇ´Ç‹ÇπÇÒ)
        Exit Sub
    End If
    
    ' ëŒè€IDÇãLâØÇµÇƒÇ®Ç≠(égÇ§ÇÃÇÕPLCÇ÷èëÇ≠éûÇæÇ™ÅAíNÇ‡è¡ãéÇµÇ»Ç¢ÇÃÇ≈ç≈å„Ç…ëIëÇµÇΩALIDÇ™ï€éùÇÁÇÍÇƒÇ¢ÇÈ)
    g_typWriteReq.lngErrRecoverALID = pOpal.CLngDef(pLine.Strings(0))
    
    ' Ã◊∏ﬁÇ…è]Ç¡ÇƒON/OFFÇ∑ÇÈÇ≈Ç•
    Me.Command_RETRY.Enabled = (pOpal.CIntDef(pLine.Strings(1)) <> 0)
    Me.Command_CONTINUE.Enabled = (pOpal.CIntDef(pLine.Strings(2)) <> 0)
    Me.Command_FORCE.Enabled = (pOpal.CIntDef(pLine.Strings(3)) <> 0)
    Me.Command_STOP.Enabled = (pOpal.CIntDef(pLine.Strings(4)) <> 0)
        
End Sub

' ëIëèÍèäïœçXéûÇÃÉwÉãÉvï\é¶çXêV
Private Sub fgrdGrid7_AfterSelChange(ByVal OldRowSel As Long, ByVal OldColSel As Long, ByVal NewRowSel As Long, ByVal NewColSel As Long)
    
    If m_blnIsFormLoad Then
        If 0 < NewRowSel Then
            m_lngCursorPoint& = NewRowSel
        End If
        
        If m_lngOldCursor& <> m_lngCursorPoint& Then
            ' ÉAÉâÅ[ÉÄÉwÉãÉvÇÃï\é¶
            Call subAlarmHelpDisplay
            m_lngOldCursor& = m_lngCursorPoint&
        End If
    
    End If
    
    If 0 < NewRowSel Then
        Call zsubAlarmRecoverMaskDisp(m_lngCursorPoint)
    End If
    
End Sub
'----------------------------------------------------------------------------

' ÉGÉfÉBÉbÉgâÒî
Private Sub fgrdGrid7_BeforeEdit(ByVal Row As Long, ByVal Col As Long, Cancel As Boolean)
    Cancel = True
End Sub
'----------------------------------------------------------------------------

Private Sub fgrdGrid7_SelChange()
    ' ÉOÉäÉbÉhÉZÉãïœçXéûÇÃÉXÉNÉçÅ[ÉãÉoÅ[ìØä˙
    m_blnNoScroll = True
    Call P_ScrollbarModule.subGridScrollVScroll(fgrdGrid7, ListScroll)
    m_blnNoScroll = False
End Sub
'----------------------------------------------------------------------------

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)

    If KeyCode = vbKeyEscape Then
        Call Command_EXIT_Click
    End If
End Sub
'----------------------------------------------------------------------------

' ÉtÉHÅ[ÉÄÉçÅ[Éh
Private Sub Form_Load()

    Dim intCounter      As Integer

    m_blnStopButtonON = False
    m_clsStopBtnWdt.Limit = MDEF_STOPBTN_ON_TIME

    ' Gridèâä˙âª
    With fgrdGrid7

        .FixedCols = 0                                          ' å≈íËóÒ'0'
        .Cols = eAlarmGridCol.eColEnd                           ' óÒêîê›íË
        .Rows = 1                                               ' çsêî'1'

        .AllowSelection = False                                 ' ï°êîëIëïsâ¬
        .BackColor = &H400000
        .BackColorBkg = &H400000                                ' ÉZÉãà»äOÇÃîwåiêF
        .ForeColor = &HFFFFFF
        .GridLines = flexGridNone                               ' ÉOÉäÉbÉhï\é¶Ç»Çµ
        .Editable = True                                        ' ÉGÉfÉBÉbÉgâ¬
        .ExtendLastCol = True                                   ' ç≈å„ÇÃóÒÇÉIÉuÉWÉFÉNÉgïùÇ…çáÇÌÇπÇÈ
        .ExplorerBar = flexExSortShow                           ' ÉwÉbÉ_Å[Ç≈É\Å[Égâ¬
        
            .FormatString = GRID_TITLE_E                        ' É^ÉCÉgÉãê›íË(English)

        For intCounter% = CInt(eAlarmGridCol.eColDisp) To CInt(eAlarmGridCol.eColEnd - 1)
            .ColHidden(intCounter%) = True
        Next intCounter%
        
        If SYS_TOUCH_PANEL_ENABLED Then
            .RowHeight(0) = .RowHeight(0) * 2
        End If

    End With

    Command_EXIT.FontName = DEF_FONT_NAME$
    Command_EXIT.FontSize = DEF_FONT_SIZE%
    Command_EXIT.FontBold = DEF_FONT_BOLD

    lblHELP.FontName = DEF_FONT_NAME$
    lblHELP.FontSize = DEF_FONT_SIZE%
    lblHELP.FontBold = DEF_FONT_BOLD
    
    lblComment.FontName = DEF_FONT_NAME$
    lblComment.FontSize = DEF_FONT_SIZE%
    lblComment.FontBold = DEF_FONT_BOLD
    
        lblComment.Caption = LABEL_CAPTION_E
    
    ' ÉtÉHÅ[ÉÄèâä˙âª
    Call subInitForm

    ' É^ÉCÉ}Å[ÇÃãNìÆ
    timAlarmTimer.Interval = 1000
    timAlarmTimer.Enabled = True

    Call zsubAlarmRecoverMaskMake
    
    ' ÉAÉâÅ[ÉÄï\é¶
    Call subAlarmDisplay
    ' 20200218 allen for alarm extend no add
    ' ïùÇçáÇÌÇπÇƒÇ®Ç≠
    ' Rep. 2015/10/05 by Y.Tanabe ***>
    'pnlAlarmHelp.Width = fgrdGrid7(0).Width + cmdScroll0(0).Width - 280
    pnlAlarmHelp.Width = fgrdGrid7.Width + cmdScroll0.Width - 10
    ' <***
    lblHELP.Width = pnlAlarmHelp.Width - 750
    Me.Width = pnlAlarmHelp.Width + 360
    
    m_lngCursorPoint& = 1&
    fgrdGrid7.Row = 1
    ' èâä˙ï\é¶éûÇÃÿ∂ ﬁÿ∞Œﬁ¿›óLå¯/ñ≥å¯ï\é¶
    Call zsubAlarmRecoverMaskDisp(m_lngCursorPoint)
    
    ' ÉXÉNÉçÅ[ÉãÉoÅ[
    Call subChangeScrollbar
    
    ' ÉAÉâÅ[ÉÄÉwÉãÉvÇÃï\é¶
    Call subAlarmHelpDisplay

    
    ' ÉtÉHÅ[ÉÄà íuê›íË
    Call CenterMovetoForm(Me)

    ' ÉtÉHÅ[ÉÄç≈ëOñ ï\é¶
    Call TopSetWindow(Me)
    
    m_blnIsFormLoad = True

End Sub
'----------------------------------------------------------------------------

' ÉtÉHÅ[ÉÄèâä˙âª
Private Sub subInitForm()
    Me.BackColor = DEF_PICBKCOL_NORMAL&
    
    ' BMP?Å[Éh
    Command_EXIT.Picture = LoadPicture(ToolBerBmpData(eTBR_ExitSub).strFileName)

    Me.Caption = FORM_CAPTION_E
    Command_EXIT.Caption = CMD_EXIT_E
    Command_EXIT.ToolTipText = Command_EXIT.Caption
    
    Command_RETRY.Picture = LoadPicture(ToolBerBmpData(eTBR_Retry).strFileName)
    Command_CONTINUE.Picture = LoadPicture(ToolBerBmpData(eTBR_Continue).strFileName)
    Command_FORCE.Picture = LoadPicture(ToolBerBmpData(eTBR_Execute).strFileName)
    Command_STOP.Picture = LoadPicture(ToolBerBmpData(eTBR_Cancel).strFileName)
    
    Command_RETRY.ToolTipText = Command_RETRY.Caption
    Command_CONTINUE.ToolTipText = Command_CONTINUE.Caption
    Command_FORCE.ToolTipText = Command_FORCE.Caption
    Command_STOP.ToolTipText = Command_STOP.Caption
    
        Command_RETRY.Caption = CMD_RETRY_E
        Command_CONTINUE.Caption = CMD_CONTINUE_E
        Command_FORCE.Caption = CMD_FORCE_E
        Command_STOP.Caption = CMD_STOP_E
    
End Sub
'----------------------------------------------------------------------------
' 20200218 allen for alarm extend no add
Private Sub subChangeScrollbar()
    ' Rep. 2015/10/05 by Y.Tanabe ***>
    '' ÉXÉNÉçÅ[ÉãÉoÅ[ÅAÉXÉNÉçÅ[ÉãÉ{É^Éìà íuÇÃèâä˙âª
    'Call P_ScrollbarModule.subInitVScrollBarPos(fgrdGrid7(0), cmdScroll0(0), cmdScroll1(0), ListScroll(0), 0, -280)
    'With fgrdGrid7(0)
    '    If (.Rows - 1) > DEF_ALRAM_DISP_ROW& Then
    '        Call subChangeEnabledVScrollBar(True, cmdScroll0(0), cmdScroll1(0), ListScroll(0))
    '        Call subInitVScrollBarValue(ListScroll(0), 1, .Rows - 1, .Row, 1, .BottomRow - 1)
    '    Else
    '        Call subChangeEnabledVScrollBar(False, cmdScroll0(0), cmdScroll1(0), ListScroll(0))
    '    End If
    'End With
    
    Dim gridAlarm       As VSFlexGrid

    Set gridAlarm = fgrdGrid7
    ' ÉXÉNÉçÅ[ÉãÉoÅ[ÅAÉXÉNÉçÅ[ÉãÉ{É^Éìà íuÇÃèâä˙âª
    Call P_ScrollbarModule.subInitPos( _
                            gridAlarm, _
                            cmdScroll0, cmdScroll1, _
                            cmdPage0, cmdPage1, _
                            cmdTip0, cmdTip1, _
                            0, _
                            -10 _
                                     )
    With gridAlarm
        Call P_ScrollbarModule.subChangeEnabled( _
                                    .Rows - 1, ListScroll.LargeChange, _
                                    cmdScroll0, cmdScroll1, _
                                    cmdPage0, cmdPage1, _
                                    cmdTip0, cmdTip1 _
                                               )
        Call P_ScrollbarModule.subInitVScrollBarValue(ListScroll, 1, .Rows - 1, .Row, 1, .BottomRow - 1)
    End With
    Set gridAlarm = Nothing
    ' <***
    
End Sub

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
' 20200218 allen for alarm extend no add
' Ins. 2015/10/05 by Y.Tanabe ***>
' ---------------------------------------------------------------------------
' ä÷êîñºÅFcmdPage0_Click
' ã@  î\ÅFÉyÅ[ÉWup(ÉyÅ[ÉW0)Œﬁ¿›âüâ∫éû≤Õﬁ›ƒ
' statusÅF¡™Ø∏çœ
' ---------------------------------------------------------------------------
Private Sub cmdPage0_Click()

    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subChangeVScrollBarValuePage(0, fgrdGrid7, ListScroll)

End Sub
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ä÷êîñºÅFcmdPage1_Click
' ã@  î\ÅFÉyÅ[ÉWDown(ÉyÅ[ÉW1)Œﬁ¿›âüâ∫éû≤Õﬁ›ƒ
' statusÅF¡™Ø∏çœ
' ---------------------------------------------------------------------------
Private Sub cmdPage1_Click()
    
    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subChangeVScrollBarValuePage(0, fgrdGrid7, ListScroll)
    If fgrdGrid7.TopRow + ListScroll.LargeChange > fgrdGrid7.Rows Then
        fgrdGrid7.TopRow = fgrdGrid7.Rows - ListScroll.LargeChange
    Else
        fgrdGrid7.TopRow = fgrdGrid7.TopRow + ListScroll.LargeChange
    End If

End Sub
'----------------------------------------------------------------------------

'----------------------------------------------------------------------------
' ä÷êîñºÅFcmdTip0_Click
' ã@  î\ÅFêÊì™É{É^Éìâüâ∫éû
' statusÅF¡™Ø∏çœ
' ---------------------------------------------------------------------------
Private Sub cmdTip0_Click()
    
    ListScroll.Value = 1

End Sub
' ---------------------------------------------------------------------------

'----------------------------------------------------------------------------
' ä÷êîñºÅFcmdTip1_Click
' ã@  î\ÅFèIí[É{É^Éìâüâ∫éû
' statusÅF¡™Ø∏çœ
' ---------------------------------------------------------------------------
Private Sub cmdTip1_Click()
    
    ListScroll.Value = fgrdGrid7.Rows - ListScroll.LargeChange
    fgrdGrid7.TopRow = fgrdGrid7.Rows - ListScroll.LargeChange

End Sub
' ---------------------------------------------------------------------------

'  ècÉXÉNÉçÅ[ÉãÉoÅ[ïœçX
Private Sub ListScroll_Change()
    If m_blnNoScroll Then Exit Sub
    Call P_ScrollbarModule.subVScrollGrid(fgrdGrid7, ListScroll)
    If fgrdGrid7.TopRow > ListScroll.Value Then
        fgrdGrid7.TopRow = ListScroll.Value
    End If
End Sub
'------------------------------------------------------------------------------

'Å@ècÉXÉNÉçÅ[ÉãÉoÅ[ïœçX
Private Sub ListScroll_Scroll()
    If m_blnNoScroll Then Exit Sub
    Call ListScroll_Change
End Sub
'------------------------------------------------------------------------------

' ÉAÉâÅ[ÉÄï\é¶
Private Sub subAlarmDisplay()

    Dim intLp1          As Integer
    Dim intLp2          As Integer
    Dim lngFCo          As Long                 ' êFàÍ?ãLâØ
    Dim lngFCoG         As Long                 ' Green
    Dim lngFCoR         As Long                 ' Red
    Dim lngFCoY         As Long                 ' Yellow
    Dim lngFCoP         As Long                 ' Pink
    Dim strDelimit      As String               ' ÉO?ÉbÉhÉf?É~É^óp
    Dim strOccurDate    As String               ' î≠ê∂??àÍ?ãLâØ
    Dim strAlmText      As String               ' ÉA?Å[?ÉeÉLÉXÉgàÍ?ãLâØ
    Dim strUnitName     As String               ' ?íuñº
    Dim intEqNo         As Integer

    ' <<<<< Display data set >>>>>
    GoSub LAlarmFormDisplay_Data_Set
    
    lblHELP.Caption = ""
    
    Exit Sub

    ' <<<<< Display data set >>>>>
LAlarmFormDisplay_Data_Set:
    
    ' Éf?É~É^ê›íË
    strDelimit$ = Chr$(9)

    ' êFê›íË
    lngFCoG& = RGB(0, 255, 0)
    lngFCoR& = RGB(255, 0, 0)
    lngFCoY& = RGB(255, 255, 0)
    lngFCoP& = RGB(255, 0, 255)

    ' ÉA?Å[?ï\é¶ÉO?ÉbÉh?ä˙âª
    fgrdGrid7.Rows = 1
    ' 20200218 allen for alarm extend no add
    ' Del. 2015/10/05 by Y.Tanabe ***>
    'fgrdGrid7.ScrollBars = flexScrollBarNone
    ' <***
    fgrdGrid7.Rows = 2

    intEqNo% = 1
    
    ' Real Alarm Display
    If 0 < g_typAlarmStatus.intOnCount% Then
        fgrdGrid7.Rows = g_typAlarmStatus.intOnCount% + 1

        For intLp1% = 1 To g_typAlarmStatus.intOnCount%

            With g_typAlarmStatus.typData(intLp1%)

                Select Case .typArmList.DisplayColor%

                    Case 0
                        lngFCo& = lngFCoG&

                    Case 1
                        lngFCo& = lngFCoR&

                    Case 2
                        lngFCo& = lngFCoY&

                    Case 3
                        lngFCo& = lngFCoP&

                    Case Else
                        lngFCo& = RGB(0, 0, 0)
                End Select

                strOccurDate$ = .strDispOnTime$
                strAlmText$ = .typArmList.AlarmTextE$
                fgrdGrid7.Cell(flexcpText, intLp1%, 0, intLp1%, eAlarmGridCol.eColEnd - 1) = .typArmList.AlarmNo & strDelimit & NullConvert$(strAlmText, LenB(strAlmText)) & strDelimit & strOccurDate & strDelimit & .typArmList.WindowDisplay & strDelimit & .typArmList.AlarmHistory & strDelimit & .typArmList.DisplayColor & strDelimit & .typArmList.SECSCode & strDelimit & .typArmList.ErrorCode & strDelimit & .typArmList.AlarmAttribute & strDelimit & Right$("00" & Trim$(CStr(.typArmList.BZOnOff)), 2) & strDelimit & Right$("00" & Trim$(CStr(.typArmList.CStopOnOff)), 2) & strDelimit & Right$("00" & Trim$(CStr(.typArmList.BathInpStop)), 2) & strDelimit & Right$("00" & Trim$(CStr(.typArmList.LoaderStop)), 2) & strDelimit & Right$("0000" & Trim$(CStr(.typArmList.ItemNo)), 4) & strDelimit & Right$("00" & Trim$(CStr(.typArmList.EqNo%)), 2) & strDelimit$ & Trim$(.typArmList.FileName)

            End With
    
            ' êFê›íË
            fgrdGrid7.Cell(flexcpForeColor, intLp1%, eAlarmGridCol.eColAlmTX, intLp1%, eAlarmGridCol.eColAlmTX) = lngFCo&

            If SYS_TOUCH_PANEL_ENABLED Then
                fgrdGrid7.RowHeight(intLp1%) = fgrdGrid7.RowHeight(intLp1%) * 2
            End If

        Next intLp1%
        
        ' âÊñ ï\é¶îÒï\é¶ÇÃêÿÇËë÷Ç¶
        For intLp1% = 1 To g_typAlarmStatus.intOnCount%

            With g_typAlarmStatus.typData(intLp1%)

                If .typArmList.WindowDisplay% = 0 Then
                    ' ï\é¶ÇµÇ»Ç¢
                    fgrdGrid7.RowHidden(intLp1%) = True
                Else
                    ' ï\é¶Ç∑ÇÈ
                    fgrdGrid7.RowHidden(intLp1%) = False
                End If

            End With

        Next intLp1%
        
    End If
    
    ' ÉfÉBÉtÉH?Égï\é¶ê›íË
    For intLp2% = CInt(eAlarmGridCol.eColDisp) To eAlarmGridCol.eColEnd - 1
        fgrdGrid7.ColHidden(intLp2%) = True                          ' ÉZ?îÒï\é¶
    Next intLp2%

    fgrdGrid7.ColHidden(eAlarmGridCol.eColAlmTX) = False             ' AlarmTextï\é¶
    ' 20200218 allen for alarm extend no add
    ' Del. 2015/10/05 by Y.Tanabe ***>
    'fgrdGrid7.ScrollBars = flexScrollBarVertical                     ' ÉXÉN?Å[?ÉoÅ[ï\é¶(?íº)
    ' <***

    ' <ï\é¶è?îªíË>

    ' î≠ê∂ì˙?ï\é¶îªíË
    If OCCUR_TIME_DISPLAY_NEED = 0 Then
        fgrdGrid7.ColHidden(eAlarmGridCol.eColDTTM) = True           ' OccurDateTimeîÒï\é¶
    Else
        fgrdGrid7.ColHidden(eAlarmGridCol.eColDTTM) = False          ' OccurDateTimeï\é¶
    End If

    ' Grid?ê›íË
    fgrdGrid7.Width = 3500  ' allen 20191111 modify '70                                             ' Grid??ä˙âª

    For intLp2% = 0 To eAlarmGridCol.eColEnd - 1

        If fgrdGrid7.ColHidden(intLp2%) = False Then
            fgrdGrid7.Width = fgrdGrid7.Width + fgrdGrid7.ColWidth(intLp2%)
        End If

    Next intLp2%

    Return

End Sub
'----------------------------------------------------------------------------

' ÉwÉãÉvÇÃï\é¶
Private Sub subAlarmHelpDisplay()
    Dim intEqNo             As Integer
    Dim strAlmID            As String
    Dim strHelpE            As String
    Dim strHelpJ            As String
    Dim lngALID             As Long
    
    ' åªç›ÇÃÉwÉãÉvï\é¶Çè¡Ç∑
    lblHELP.Caption = ""
    
    With fgrdGrid7
        strAlmID$ = .TextMatrix(m_lngCursorPoint&, eAlarmGridCol.eColAlmID)
        intEqNo% = CInt("0" & .TextMatrix(m_lngCursorPoint&, eAlarmGridCol.eColEqNo))
        
        If DegitCheck(strAlmID$) = 1 Then
        ' 20200218 allen for alarm extend no add
            ' HelpTextéÊìæ
            ' Rep. 2016/01/08 by Y.Tanabe ***>
            'If 0 <> GetAlarmHelpTextfromAlarmID(intEqNo%, strAlmID$, strHelpE$, strHelpJ$) Then
            lngALID& = CLng(strAlmID$)
            If 0 <> GetAlarmHelpTextfromAlarmID(lngALID&, strHelpE$, strHelpJ$) Then
            ' <***
                    lblHELP.Caption = strHelpE$

            End If
        End If
    End With
End Sub
'----------------------------------------------------------------------------

Private Sub Form_Unload(Cancel As Integer)
    m_blnIsFormLoad = False
    
    If TypeName(m_frmOwner) <> "Nothing" Then
        ' êeÉtÉHÅ[ÉÄÇ…òAóçÇ∑ÇÈ
        m_frmOwner.IsOpenList = False
        Set m_frmOwner = Nothing
    End If
End Sub
'----------------------------------------------------------------------------

' ÉAÉâÅ[ÉÄÉ^ÉCÉ}Å[
Private Sub timAlarmTimer_Timer()
    
    timAlarmTimer.Enabled = False
    
    Dim intRet  As Integer
    
    ' STOPí∑âüÇµîªíË
    If m_blnStopButtonON = True Then
        If m_clsStopBtnWdt.Status Then
            m_blnStopButtonON = False
            g_typWriteReq.blnErrStopReq = True

            intRet% = fncWriteOpLog("Alarm recovery", _
                                  "Alarm recovery", _
                                  "The stop execution(AlarmID=" & CStr(g_AlarmStatus.intAlramID%) & ")", _
                                  "The stop execution(AlarmID=" & CStr(g_AlarmStatus.intAlramID%) & ")", _
                                  "0", GetCurrentLoginUserName$, intNowBilingalFlag%)
                                  
                                  
                                  
            ' ÉIÉyÉåÅ[É^ëÄçÏÉCÉxÉìÉgïÒçê
            Call SetHostEvent_OperatorCmd(E_OperatorCmd.Recovery_OP)
        End If
    End If
    
    If fncIsChangeAlarmCheck Then
        ' ±◊∞—ïœâªÇ…ÇÊÇËSTOPí∑âüÇµîjâÛ
        m_blnStopButtonON = False
        Call m_clsStopBtnWdt.Reset  ' îOÇÃÇΩÇﬂ
        
        ' Œﬁ¿›œΩ∏√ﬁ∞¿ê∂ê¨
        Call zsubAlarmRecoverMaskMake
        
        ' ÉAÉâÅ[ÉÄï\é¶
        Call subAlarmDisplay
        
        Call subChangeScrollbar
        
        m_lngCursorPoint& = 1&
        fgrdGrid7.Row = 1
        ' ÿ∂ ﬁÿ∞Œﬁ¿›óLå¯/ñ≥å¯ï\é¶
        Call zsubAlarmRecoverMaskDisp(m_lngCursorPoint)
        ' ÉAÉâÅ[ÉÄÉwÉãÉvÇÃï\é¶
        Call subAlarmHelpDisplay
        
    End If

    timAlarmTimer.Enabled = True
    
End Sub
'----------------------------------------------------------------------------

' ÉAÉâÅ[ÉÄÇ…ïœâªÇ™Ç†ÇÈÇ©É`ÉFÉbÉNÇ∑ÇÈ
Private Function fncIsChangeAlarmCheck() As Boolean
    Dim blnRet              As Boolean
    Dim lngLp1              As Long
    Dim strAlarmId          As String
    
    blnRet = False
    
    With fgrdGrid7
        If 0 < g_typAlarmStatus.intOnCount% Then
            ' êVÇµÇ≠AlarmÇ™èoÇΩéû
            If Trim$(.TextMatrix(1, 0)) = "" Then
                blnRet = True
            ElseIf g_typAlarmStatus.intOnCount% <> .Rows - 1 Then
                blnRet = True
            End If
        Else
            ' AlarmÇ™è¡Ç¶ÇΩéû
            If Trim$(.TextMatrix(1, 0)) <> "" Then
                blnRet = True
            End If
        End If
        
        If Not blnRet Then
            For lngLp1& = 1 To .Rows - 1
                strAlarmId$ = .TextMatrix(lngLp1&, 0)
                If DegitCheck(strAlarmId$) = 1 Then
                    ' åªç›ï\é¶ÇµÇƒÇ¢ÇÈAlarmÇ™Ç†ÇÈÇ©Ç«Ç§Ç©
                    If Not GetAlarmStatusfromAlarmID(strAlarmId$) Then
                        ' ïœâªÇ†ÇË
                        blnRet = True
                        Exit For
                    End If
                End If
            Next lngLp1&
        End If
    End With
    
    fncIsChangeAlarmCheck = blnRet
End Function
'----------------------------------------------------------------------------

' ÉAÉâÅ[ÉÄIDÇ©ÇÁÉAÉâÅ[ÉÄî≠ê∂íÜÇ©Çï‘Ç∑
Private Function GetAlarmStatusfromAlarmID(ByVal strAlmID As String) As Boolean
    Dim blnRet          As Boolean
    Dim intLp1          As Integer

    blnRet = False

    With g_typAlarmStatus
        For intLp1% = 1 To .intOnCount%
            With .typData(intLp1%).typArmList
                If strAlmID$ = .AlarmNo$ Then
                    blnRet = True
                    Exit For
                End If
            End With
        Next intLp1%
    End With
    
    GetAlarmStatusfromAlarmID = blnRet

End Function
'----------------------------------------------------------------------------
