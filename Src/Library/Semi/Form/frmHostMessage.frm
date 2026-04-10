VERSION 5.00
Object = "{D76D7130-4A96-11D3-BD95-D296DC2DD072}#1.0#0"; "VSFLEX7D.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmHostMessage 
   BorderStyle     =   1  '≥ÊΩu©T©w
   Caption         =   "HOST MESSAGE"
   ClientHeight    =   4200
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7080
   ControlBox      =   0   'False
   Icon            =   "frmHostMessage.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   4200
   ScaleWidth      =   7080
   StartUpPosition =   3  '®t≤Œπw≥]≠»
   Tag             =   "TermViewForm"
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  'πÔªÙ™Ì≥Ê§W§Ë
      Height          =   630
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   7080
      _ExtentX        =   12488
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
   Begin VB.Frame famHostMsg 
      Caption         =   "Host Recv Message"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   9
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3255
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   6135
      Begin VB.CommandButton cmdScroll 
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
         Index           =   3
         Left            =   4200
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   7
         Top             =   2640
         Width           =   555
      End
      Begin VB.CommandButton cmdScroll 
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
         Index           =   2
         Left            =   240
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   6
         Top             =   2640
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
         Left            =   5400
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   3
         Top             =   2640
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
         Left            =   5400
         Style           =   1  'πœ§˘•~∆[
         TabIndex        =   4
         Top             =   0
         Width           =   555
      End
      Begin VB.CommandButton cmdScroll 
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
         Left            =   4800
         TabIndex        =   8
         Top             =   2640
         Width           =   555
      End
      Begin VB.HScrollBar ListHScroll 
         Height          =   555
         Left            =   540
         TabIndex        =   9
         Top             =   2640
         Width           =   3855
      End
      Begin VB.VScrollBar ListScroll 
         Height          =   2640
         Left            =   5400
         TabIndex        =   5
         Top             =   285
         Width           =   555
      End
      Begin VSFlex7DAOCtl.VSFlexGrid grdHSMS 
         Height          =   2115
         Left            =   360
         TabIndex        =   10
         Top             =   360
         Width           =   4815
         _cx             =   8493
         _cy             =   3731
         _ConvInfo       =   1
         Appearance      =   1
         BorderStyle     =   1
         Enabled         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Consolas"
            Size            =   9.75
            Charset         =   0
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
         SelectionMode   =   0
         GridLines       =   1
         GridLinesFixed  =   2
         GridLineWidth   =   1
         Rows            =   50
         Cols            =   11
         FixedRows       =   1
         FixedCols       =   1
         RowHeightMin    =   0
         RowHeightMax    =   0
         ColWidthMin     =   0
         ColWidthMax     =   0
         ExtendLastCol   =   0   'False
         FormatString    =   $"frmHostMessage.frx":08CA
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
   Begin Threed.SSCommand OkCmd 
      Cancel          =   -1  'True
      Height          =   495
      Left            =   480
      TabIndex        =   1
      Top             =   3600
      Width           =   1215
      _Version        =   65536
      _ExtentX        =   2143
      _ExtentY        =   873
      _StockProps     =   78
      Caption         =   "&OK"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   11.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Font3D          =   2
   End
End
Attribute VB_Name = "frmHostMessage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           frmHostMessage
'
'           HSMS Message éÛêMämîFâÊñ ÉtÉHÅ[ÉÄ
'
'
'                               First Revision  M.Yasuda  2005/05/30
'
' =============================================================================
Option Explicit
' =============================================================================
' íËêîíËã`
' =============================================================================
Private Const MDEF_COL                  As Integer = 2
Private Const MDEF_DATETIME_FORMAT      As String = "yyyy/mm/dd hh:nn:ss"
Private Const MDEF_MAX_ROWS             As Long = 50

' =============================================================================
' ïœêîíËã`
' =============================================================================
Private m_clsHostMsg                    As New StringListClass
Private m_intFormActiveType             As Integer                  ' Active From 0:Menu 1:Host
' ----------------------------------------------------------------------

' ï\é¶ÇÃèâä˙âª
Public Sub subIniHostMegForm(Optional ByVal intFlag As Integer = 0)
    
    m_intFormActiveType = intFlag
    
    ' ï\é¶Ç∑ÇÈÉfÅ[É^ÇéÊìæ
    Call subGetHostMessage(m_clsHostMsg)
    
    ' ÉfÅ[É^ÇÃï\é¶
    Call subShowMessageData

    ' ÉtÉHÅ[ÉÄÇíÜâõÇ…ï\é¶
    Call CenterMovetoForm(Me)
    ' ÉtÉHÅ[ÉÄÇç≈ëPñ Ç…ï\é¶
    Call TopSetWindow(Me)
End Sub
' -----------------------------------------------------------------------------

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)
    
    If KeyCode = vbKeyEscape Then
        '
        Call OkCmd_Click
        '
    End If

End Sub
'----------------------------------------------------------------------------

' èâä˙âªèàóù
Private Sub Form_Load()

    ' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
    Dim lngArrayIndex()     As Long
    Dim strArrayTag()       As String

    ReDim lngArrayIndex&(1)
    ReDim strArrayTag$(1)

    lngArrayIndex&(0) = eTBR_Separator
    lngArrayIndex&(1) = eTBR_ExitSub

    ' ÉcÅ[ÉãÉoÅ[èâä˙âª
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&, strArrayTag$)
    
    ' ÉOÉäÉbÉhÇÃê›íË
    Call subSetGridStyle

    ' âÊñ èâä˙âª
    Call subInitForm


    ' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
    If SYS_TOUCH_PANEL_ENABLED Then
        Call subChangeVisibleMenu(False)
    Else
        tlbMenu.Visible = False
    End If

End Sub
' -----------------------------------------------------------------------------

' ÉOÉäÉbÉhÇÃê›íË
Private Sub subSetGridStyle()
    With grdHSMS
        .AllowSelection = False
        .SelectionMode = flexSelectionByRow
        .HighLight = flexHighlightAlways
        .ExtendLastCol = True
        
        ' â°ÉXÉNÉçÅ[ÉãÉoÅ[í«â¡ÇÃà◊
        .FixedCols = 0
        .FixedRows = 0
        
        .Cols = MDEF_COL%
        .Rows = DEF_HOST_MSG_COUNT%
        
        .RowHeight(-1) = 300
        .ColWidth(0) = (14 * 9) * 18    '16
        
        .ColWidth(1) = (14 * 9) * 80
        
        .Height = (.RowHeight(0) * 10) + 68
        
        'ï\é¶ïùÇå∏è≠Ç≥ÇπÇÈ
        .Width = .ColWidth(1) + 55
        
        ' ç∂äÒÇπï\é¶
        .Cell(flexcpAlignment, 0, 0, _
            DEF_HOST_MSG_COUNT% - 1, MDEF_COL% - 1) = flexAlignLeftCenter
        
    End With
End Sub
' -----------------------------------------------------------------------------

' Host MessageÇï\é¶Ç∑ÇÈ
Private Sub subShowMessageData()
    Dim intLp1              As Integer
    Dim intCount            As Integer
    Dim pLine               As New StringListClass
    
    ' MessageÇï\é¶ÇµÇ‹Ç∑ÅB
    intCount% = m_clsHostMsg.Count& - 1
    For intLp1% = 0 To DEF_HOST_MSG_COUNT% - 1
        If intCount% < intLp1% Then Exit For
        
        pLine.CommaText$ = m_clsHostMsg.Strings$(intLp1%)
        If pLine.Count& <> 2 Then
            '  log
            Call zsubLog("subShowMessageData", "ItemCountNG: Line:[" & intLp1% & "]", True)
        End If
        grdHSMS.TextMatrix(intLp1%, 0) = _
            Format(pLine.Strings(0), MDEF_DATETIME_FORMAT$)
        grdHSMS.TextMatrix(intLp1%, 1) = _
            Left$(pLine.Strings(1), DEF_HOST_MSG_MAX_LEN%)
    Next intLp1%
    
End Sub
' -----------------------------------------------------------------------------

' èIóπèàóù
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
'    Erase m_typHostMsg
    Call m_clsHostMsg.Clear
End Sub
' -----------------------------------------------------------------------------

' OKÉ{É^Éì
Private Sub OkCmd_Click()
    
    ' HostÇ÷S06F11ÇÃÉCÉxÉìÉgÇí ímÇµÇ‹Ç∑ÅB
    If m_intFormActiveType = 1 Then
        Call g_clsEventCtrl.HostEvent_MessageRecognition
    End If
    Unload Me

End Sub
' -----------------------------------------------------------------------------

'
' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

    Select Case Button.Tag
        Case eTBR_ExitSub                   ' èIóπ(Exit)
            OkCmd_Click
    End Select

End Sub

' ÉÅÉjÉÖÅ[ÇÃï\é¶êÿë÷
Private Sub subChangeVisibleMenu(ByVal blnVisible As Boolean)

    ' ÉÅÉjÉÖÅ[ÉoÅ[ÇÃï\é¶ê›íË
    OkCmd.Visible = blnVisible

    ' ÉtÉHÅ[ÉÄÇÃçÇÇ≥ê›íË
    If Not blnVisible Then
        famHostMsg.Top = famHostMsg.Top + 900
        OkCmd.Top = OkCmd.Top + 900
        Me.Height = Me.Height + 300
    Else
        famHostMsg.Top = famHostMsg.Top - 900
        OkCmd.Top = OkCmd.Top - 900
        Me.Height = Me.Height - 300
    End If

End Sub
'----------------------------------------------------------------------------

' ÉRÉìÉgÉçÅ[Éãèâä˙âª
Private Sub subInitForm()

    Dim intLapHeight        As Integer
    Dim intLapWidth         As Integer
    Dim intToolbarHeight    As Integer

    Dim L1                  As Integer
    Dim intMax              As Integer
    Dim AlarmFile           As AlarmListFileType

    Dim m_intGridScrollCount _
                            As Integer

    ' ÉRÉìÉgÉçÅ[Éãà íuÇÃèâä˙âª
    intLapHeight = 18 * m_Screen.sngTwipsPerPixelY
    intLapWidth = 20 * m_Screen.sngTwipsPerPixelX
    
    famHostMsg.Top = 0
    famHostMsg.Left = 8 * m_Screen.sngTwipsPerPixelY
    
    ' ÉTÉCÉYí≤êÆ
    With famHostMsg
        .Width = grdHSMS.Width + 400
        .Height = grdHSMS.Height + 500
    End With
    
    With Me
        .Width = grdHSMS.Width + 700
        .Height = grdHSMS.Height + 1800
    End With
    
    With grdHSMS
        cmdScroll(0).Top = .Top

        ListScroll.Top = cmdScroll(0).Top + cmdScroll(0).Height - intLapHeight + 15

        cmdScroll(1).Top = .Top + .Height - cmdScroll(1).Height - intLapWidth

        ListScroll.Height = grdHSMS.Top + grdHSMS.Height - (cmdScroll(0).Height * 2 + intLapHeight) + 118

        cmdScroll(0).Left = .Left + .Width - intLapWidth
        cmdScroll(1).Left = cmdScroll(0).Left
        ListScroll.Left = cmdScroll(0).Left
        
        cmdScroll(2).Top = .Top + .Height - intLapWidth
        cmdScroll(2).Left = .Left
        cmdScroll(3).Top = cmdScroll(2).Top
        cmdScroll(3).Left = .Left + .Width - intLapWidth - cmdScroll(3).Width
        cmdScroll(4).Top = cmdScroll(2).Top
        cmdScroll(4).Left = .Left + .Width - intLapWidth
        cmdScroll(4).Enabled = False

        ' ÉXÉNÉçÅ[ÉãÉ{É^ÉìÇÃÉAÉCÉRÉìèâä˙âª
        Call P_ScrollbarModule.subInitVScrollButtonIcon( _
                                cmdScroll(0), cmdScroll(1))
        Call P_ScrollbarModule.subInitHScrollButtonIcon( _
                                cmdScroll(2), cmdScroll(3))
        
        With ListHScroll
            .Top = cmdScroll(2).Top
            .Left = cmdScroll(2).Left + cmdScroll(2).Width - intLapHeight + 15
            .Width = grdHSMS.Left + grdHSMS.Width - (cmdScroll(2).Width * 2 + intLapHeight) + 225 '15Pix
            .Height = cmdScroll(2).Height
        End With
    
        famHostMsg.Width = cmdScroll(0).Left + cmdScroll(0).Width + 16 * m_Screen.sngTwipsPerPixelY
        famHostMsg.Height = cmdScroll(2).Top + cmdScroll(2).Height + 16 * m_Screen.sngTwipsPerPixelY
        
        With OkCmd
            .Top = famHostMsg.Top + famHostMsg.Height + 300
            .Left = (Me.Width / 2) - (.Width / 2)
        End With
    
        Me.Width = famHostMsg.Left + famHostMsg.Width + 16 * m_Screen.sngTwipsPerPixelX
        Me.Height = OkCmd.Top + OkCmd.Height + (32) * m_Screen.sngTwipsPerPixelY
        
    End With

    ' ÇªÇÃëºÉvÉçÉpÉeÉBÇÃèâä˙âª
    ' ÉXÉNÉçÅ[ÉãÉoÅ[
    With ListScroll
        .Max = grdHSMS.Rows - 1
        .Min = 0
        m_intGridScrollCount% = fncGetGridScrollCount(grdHSMS.Height, grdHSMS.RowHeight(0))
        .LargeChange = m_intGridScrollCount%
        .SmallChange = 1
    End With
    
    With ListHScroll
        .Max = 1
        .Min = 0
        .LargeChange = 1
        .SmallChange = 1
    End With
        
End Sub
'----------------------------------------------------------------------------

' ÉXÉNÉçÅ[ÉãÉ{É^ÉìÉNÉäÉbÉNéû
Private Sub cmdScroll_Click(Index As Integer)
    
    Select Case Index
    Case 0, 1
        Call subChangeVScrollBarValue(Index, ListScroll)
    Case 2, 3
        Call subChangeHScrollBarValue(Index - 2, ListHScroll)
    End Select

End Sub
'----------------------------------------------------------------------------

Private Sub grdHsms_SelChange()

    ListHScroll = grdHSMS.ColSel
    ListScroll = grdHSMS.RowSel

End Sub
'----------------------------------------------------------------------------

Private Sub ListScroll_Change()

    Call subVScrollGrid(grdHSMS, ListScroll)

End Sub
'----------------------------------------------------------------------------

Private Sub ListScroll_Scroll()

    Call subVScrollGrid(grdHSMS, ListScroll)

End Sub
'----------------------------------------------------------------------------

Private Sub ListHScroll_Change()
    
    Call subHScrollGrid(grdHSMS, ListHScroll)

End Sub
'----------------------------------------------------------------------------

Private Sub ListHScroll_Scroll()
    
    Call subHScrollGrid(grdHSMS, ListHScroll)

End Sub
'----------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubErrLog
' ã@  î\ÅF”ºﬁ≠∞ŸêÍóp¥◊∞€∏ﬁ◊Ø ﬂ∞ä÷êî
' à¯  êîÅFString  : €∏ﬁï∂éöóÒ(”ºﬁ≠∞Ÿñº)
' Å@  Å@ÅFBoolean : ¥◊∞ópÃ◊∏ﬁ
' statusÅFêVãKçÏê¨
' ---------------------------------------------------------------------------
Private Sub zsubErrLog(ByVal strModName As String, _
                       ByVal lngErrNum As Long, _
                       ByVal strErrSrc As String, _
                       ByVal strErrDesc As String)

    Dim strLog  As String
    
    If strModName$ = "" Then Exit Sub          ' ëŒè€√ﬁ∞¿ñ≥Çµ
    
        strLog$ = strModName$ & ": Error Occured "
    
    Call GS_LogError("frmHostMessage." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
End Sub

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubLogEx
' ã@  î\ÅF”ºﬁ≠∞ŸêÍóp€∏ﬁ◊Ø ﬂ∞ä÷êî
' à¯  êîÅFString           : €∏ﬁï∂éöóÒ(”ºﬁ≠∞Ÿñº)
' Å@  Å@ÅFStringListClass  : €∏ﬁï∂éöóÒÿΩƒ(è⁄ç◊)
' Å@  Å@ÅFBoolean          : ¥◊∞ópÃ◊∏ﬁ
' statusÅFêVãKçÏê¨
' ---------------------------------------------------------------------------
Private Sub zsubLogEx(ByVal strModName As String, _
                      ByRef pList As StringListClass, _
             Optional ByVal strDesc As String = "", _
             Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' ëŒè€√ﬁ∞¿ñ≥Çµ
    If pList Is Nothing Then Exit Sub         ' ëŒè€ÿΩƒñ≥Çµ
    
    If strModName$ = "" Then Exit Sub         ' ëŒè€√ﬁ∞¿ñ≥Çµ
    
    If blnErr Then
            strFail$ = ": ProcessFail "
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    strLog$ = "frmHostMessage." & strLog$
    Call pList.Insert&(0, strLog$)
    
    Call GS_LogEvtEx(pList, blnErr)
    
End Sub

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubLog
' ã@  î\ÅF”ºﬁ≠∞ŸêÍóp€∏ﬁ◊Ø ﬂ∞ä÷êî
' à¯  êîÅFString  : €∏ﬁï∂éöóÒ(”ºﬁ≠∞Ÿñº)
' Å@  Å@ÅFString  : €∏ﬁï∂éöóÒ(è⁄ç◊)
' Å@  Å@ÅFBoolean : ¥◊∞ópÃ◊∏ﬁ
' statusÅFêVãKçÏê¨
' ---------------------------------------------------------------------------
Private Sub zsubLog(ByVal strModName As String, _
           Optional ByVal strDesc As String = "", _
           Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' ëŒè€√ﬁ∞¿ñ≥Çµ
    
    If blnErr Then
            strFail$ = ": ProcessFail "
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    Call GS_LogEvt("frmHostMessage." & strLog$, blnErr)
    
End Sub
