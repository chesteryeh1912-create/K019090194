VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.MDIForm frmDBUtility 
   AutoShowChildren=   0   'False
   BackColor       =   &H00C0FFC0&
   Caption         =   "DATABASE UTILITY"
   ClientHeight    =   10650
   ClientLeft      =   165
   ClientTop       =   -360
   ClientWidth     =   14985
   Icon            =   "frmDBUtility.frx":0000
   LinkTopic       =   "MDIForm1"
   Begin VB.Timer timMainTimer 
      Enabled         =   0   'False
      Interval        =   100
      Left            =   0
      Top             =   840
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  'πÔªÙ™Ì≥Ê§W§Ë
      Height          =   615
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   14985
      _ExtentX        =   26432
      _ExtentY        =   1085
      ButtonWidth     =   609
      ButtonHeight    =   926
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
   Begin VB.Menu mnuMenu 
      Caption         =   "MENU(&M)"
      Begin VB.Menu mnuExit 
         Caption         =   "EXIT"
         Shortcut        =   ^Q
      End
   End
   Begin VB.Menu mnuHistory 
      Caption         =   "HISTORY(&H)"
      Begin VB.Menu mnuProHistory 
         Caption         =   "Process Log"
         Shortcut        =   ^P
      End
      Begin VB.Menu mnuAlarmHistory 
         Caption         =   "Alarm History"
         Shortcut        =   ^A
      End
   End
   Begin VB.Menu mnuLogs 
      Caption         =   "LOGS(&L)"
      Begin VB.Menu mnuOpLog 
         Caption         =   "Operation log"
         Shortcut        =   ^O
      End
      Begin VB.Menu mnuHostLog 
         Caption         =   "Host log"
         Index           =   0
         Shortcut        =   ^H
      End
      Begin VB.Menu mnuHostLog 
         Caption         =   "Host log"
         Enabled         =   0   'False
         Index           =   1
         Visible         =   0   'False
         WindowList      =   -1  'True
         Begin VB.Menu mnuHostLog_sub 
            Caption         =   "Host Port1 Log"
            Index           =   1
            Shortcut        =   ^M
         End
         Begin VB.Menu mnuHostLog_sub 
            Caption         =   "Host Port2 Log"
            Index           =   2
            Shortcut        =   ^E
         End
      End
   End
   Begin VB.Menu mnuConfig 
      Caption         =   "CONFIGURATION(&C)"
   End
   Begin VB.Menu mnuAbout 
      Caption         =   "ABOUT(&A)"
      Begin VB.Menu mnuLanguage 
         Caption         =   "Language"
         Index           =   0
         Visible         =   0   'False
         Begin VB.Menu mnuLanguageSel 
            Caption         =   "English"
            Index           =   0
            Shortcut        =   ^{F4}
         End
         Begin VB.Menu mnuLanguageSel 
            Caption         =   "Japanese"
            Index           =   1
            Shortcut        =   ^{F5}
         End
      End
      Begin VB.Menu mnuAboutUtility 
         Caption         =   "About Database utility"
         Shortcut        =   ^{F6}
      End
   End
End
Attribute VB_Name = "frmDBUtility"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'       frmDBUtility    frmDBUtility.frm
'
'           óöóï\é¶ Main Form
'
' =============================================================================
Option Explicit

' íËêîêÈåæ
' MDIÃ´∞—ÇÃ∫›ƒ€∞ŸŒﬁØ∏Ωê›íËãyÇ—Ã´∞—ª≤ΩﬁïœçXïsâ¬
Const WS_THICKFRAME = &H40000
Const WS_MINIMIZEBOX = &H20000
Const WS_MAXIMIZEBOX = &H10000
Const GWL_STYLE = (-16)
'
Private m_frmHostlog()              As frmHostHis
'
Private blnTopSetWinFlag            As Boolean
'
Private WithEvents mfrmInformation  As frmInformationForm
Attribute mfrmInformation.VB_VarHelpID = -1
' -------------------------------------------------------------

' ÉtÉHÅ[ÉÄÉAÉNÉeÉBÉu
Private Sub MDIForm_Activate()
    '
    If blnTopSetWinFlag Then
        Call TopSetWindow(Me)
        blnTopSetWinFlag = False
    End If
    '
    If g_typDBUtility.typSystemParam.blnMaxWindow Then
        Call SetWindowMaximize(Me.hWnd)
    End If
    '
End Sub
' -------------------------------------------------------------

' DBUtilityÉtÉHÅ[ÉÄÉçÅ[Éh
Private Sub MDIForm_Load()
    ' ïœêîêÈåæ
    Dim intRet              As Integer
    Dim intLp1              As Integer
    Dim intHostPortCount    As Integer
    Dim intMenuIndexMax     As Integer
    Dim lngRet              As Long
    Dim lngResult           As Long
    Dim strIniFileName      As String
    
    ' *** DataBase Textâª
    lngRet& = InitializeTxtDBUtility(SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_DBUTILITYINI_DIR$ & SYS_DBUTILITYINI$)
    '
    If lngRet& <> 0 Then
        Call subErrorLogOut(lngRet&, "InitializeTxtDBUtility(MDIForm_Load)")
    End If
    '
    ' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
    Dim lngArrayIndex()     As Long
    Dim strArrayTag()       As String
    '
    intHostPortCount% = g_typDBUtility.typHostLogParam.intHostPortCount%
    
    If g_typDBUtility.typHostLogParam.intSecsSuport% <> 0 Then
'rep. 2013/12/06 K.Kimura OHTÉçÉOí«â¡ --->
'        intMenuIndexMax% = 13
        If g_typDBUtility.typOHTLogParam.intOHTSuport% <> 0 Then
            intMenuIndexMax% = 15
        Else
            intMenuIndexMax% = 13
        End If
'<--- rep. 2013/12/06 K.Kimura OHTÉçÉOí«â¡
    ElseIf g_typDBUtility.typHostLogParam.intHsmsSuport% <> 0 Then
'        intMenuIndexMax% = 12 + intHostPortCount%
'rep. 2013/12/06 K.Kimura OHTÉçÉOí«â¡ --->
        If g_typDBUtility.typOHTLogParam.intOHTSuport% <> 0 Then
            intMenuIndexMax% = 14 + intHostPortCount%
        Else
            intMenuIndexMax% = 12 + intHostPortCount%
        End If
'<--- rep. 2013/12/06 K.Kimura OHTÉçÉOí«â¡
    Else
'rep. 2013/12/06 K.Kimura OHTÉçÉOí«â¡ --->
'        intMenuIndexMax% = 11
        If g_typDBUtility.typOHTLogParam.intOHTSuport% <> 0 Then
            intMenuIndexMax% = 13
        Else
            intMenuIndexMax% = 11
        End If
'<--- rep. 2013/12/06 K.Kimura OHTÉçÉOí«â¡
    End If
    ReDim lngArrayIndex&(intMenuIndexMax%)
    ReDim strArrayTag$(intMenuIndexMax%)
    '
    lngArrayIndex&(0) = eTBR_Separator
    lngArrayIndex&(1) = eTBR_ExitSub
    lngArrayIndex&(2) = eTBR_Separator
    lngArrayIndex&(3) = eToolFunction.eTBR_ProHistory
    lngArrayIndex&(4) = eTBR_AlarmHistory
    lngArrayIndex&(5) = eTBR_Separator
    lngArrayIndex&(6) = eTBR_OperationLog
    lngArrayIndex&(7) = eTBR_Separator
    ' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
    If g_typDBUtility.typHostLogParam.intSecsSuport% <> 0 Then
        If intHostPortCount% > 0 Then
            lngArrayIndex&(8) = eTBR_SECSHostLog
            lngArrayIndex&(UBound(lngArrayIndex&) - 4) = eTBR_Separator
        End If
    Else
        If intHostPortCount% > 0 Then
            For intLp1% = 1 To intHostPortCount%
                lngArrayIndex&(7 + intLp1%) = eTBR_HSMSHostPort1Log + intLp1% - 1
            Next intLp1%
'add. 2013/12/06 K.Kimura OHTÉçÉOí«â¡ --->
            If g_typDBUtility.typOHTLogParam.intOHTSuport% <> 0 Then
                lngArrayIndex&(UBound(lngArrayIndex&) - 6) = eTBR_Separator
                lngArrayIndex&(UBound(lngArrayIndex&) - 5) = eTBR_OHTLog
            End If
'<--- add. 2013/12/06 K.Kimura OHTÉçÉOí«â¡
            lngArrayIndex&(UBound(lngArrayIndex&) - 4) = eTBR_Separator
        End If
    End If
    lngArrayIndex&(UBound(lngArrayIndex&) - 3) = eTBR_AboutDataBase
    lngArrayIndex&(UBound(lngArrayIndex&) - 2) = eTBR_Separator
    lngArrayIndex&(UBound(lngArrayIndex&) - 1) = eTBR_DataBaseUtility
    lngArrayIndex&(UBound(lngArrayIndex&)) = eTBR_Remove
    '
    ' ÉcÅ[ÉãÉoÅ[èâä˙âª
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&, strArrayTag$)
    ' Config MenuîÒï\é¶
    mnuConfig.Visible = False
    mnuConfig.Enabled = False
    ' ï\é¶åæåÍêÿä∑
    Call subChangeLanguage
    ' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
    If intHostPortCount% > 1 Then
        ReDim m_frmHostlog(intHostPortCount%)
        '
        For intLp1% = 1 To intHostPortCount%
            Set m_frmHostlog(intLp1%) = New frmHostHis
        Next intLp1%
    Else
        ReDim m_frmHostlog(1)
        Set m_frmHostlog(1) = New frmHostHis
    End If
    '
    If SYS_TOUCH_PANEL_ENABLED Then
        Call subChangeVisibleMenu(False)
    End If
    '
    blnTopSetWinFlag = True
    '
    Me.Top = SYS_MAINMENU_HEIGHT
    Me.Top = 10
    '
    timMainTimer.Enabled = True
    '
    lngResult& = GetWindowLong(Me.hWnd, GWL_STYLE)
    lngResult& = lngResult& And Not (WS_MINIMIZEBOX)
    lngResult& = lngResult& And Not (WS_MAXIMIZEBOX)
    lngResult& = lngResult& And Not (WS_THICKFRAME)
    lngResult& = SetWindowLong(Me.hWnd, GWL_STYLE, lngResult& And Not WS_SYSMENU)
    '
End Sub
' -------------------------------------------------------------

' ï\é¶åæåÍêÿä∑
Private Sub subChangeLanguage()
    '

    Me.Caption = UCase$("Database Utility")
    mnuMenu.Caption = "MENU(&M)"
    mnuExit.Caption = "EXIT"
    mnuHistory.Caption = "HISTORY(&H)"
    mnuProHistory.Caption = "Process Log"
    mnuAlarmHistory.Caption = "Alarm History"
    mnuLogs.Caption = "LOGS(&L)"
    mnuOpLog.Caption = "Operation Log"
    mnuAbout.Caption = "ABOUT(&A)"
    mnuLanguage(0).Caption = "Language"
    mnuLanguageSel(0).Caption = "English"
    mnuLanguageSel(1).Caption = "Japanese"
    mnuAboutUtility.Caption = "About Database Utility"
    mnuLanguageSel(0).Checked = True
    mnuLanguageSel(1).Checked = False
    mnuHostLog(0).Caption = "HSMS Log"
    mnuHostLog(1).Caption = "HSMS Log"
        
End Sub
' -------------------------------------------------------------

' ÉfÅ[É^ÉxÅ[ÉXÉÜÅ[ÉeÉBÉäÉeÉBèIóπämîF
Private Sub MDIForm_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Dim intRet          As Integer
    Dim strCaption      As String
    '
    If UnloadMode% = 1 Or (Forms.Count = 1) Then
        Cancel = False
        ' è⁄ç◊ÉtÉHÅ[ÉÄ èIóπèàóù
        Call informationFormUnload
    Else
        ' Enghish/JapaneseîªíË

        strCaption$ = "Exit this utility."

        '
        intRet% = fncMessageWindow(501, strCaption, "", "", "")              ' èIóπÉGÉâÅ[
        '
        Cancel = True
    End If
    '
End Sub
' -------------------------------------------------------------

' åæåÍêÿä∑
Private Sub mnuLanguageSel_Click(Index As Integer)
    '
    Select Case Index%
    Case 0
        g_typDBUtility.typSystemParam.blnEnglishFlag = 0
    Case 1
        g_typDBUtility.typSystemParam.blnEnglishFlag = 1
    End Select
    ' ÉÅÉjÉÖÅ[ï\é¶çXêV
    Call subChangeLanguage
    '
End Sub
' -------------------------------------------------------------

' ÉCÉìÉtÉHÉÅÅ[ÉVÉáÉìÉtÉHÅ[ÉÄÉçÅ[Éh
Private Sub mnuAboutUtility_Click()
    Dim strIconFile         As String
    strIconFile$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_ICONDIR$ & SYS_ICON_FILENAME$
    ' ÉAÉCÉRÉìÉtÉ@ÉCÉãÇÃÉ`ÉFÉbÉN
    If Dir$(strIconFile$) <> SYS_ICON_FILENAME$ Then
        strIconFile$ = vbNullString$
    End If
    '
    Set mfrmInformation = fncInformationFormShow( _
                mfrmInformation, strIconFile$, g_typDBUtility.typSystemParam.blnEnglishFlag, Me)
                
    Call TopSetWindow(mfrmInformation)

End Sub
' -------------------------------------------------------------

' DBUtilityÇÃèIóπ
Private Sub mnuExit_Click()
    Dim intCounter          As Integer
    Dim intFormCount        As Integer
    '
    If Forms.Count = 1 Then
        Unload frmDBUtility
    End If
    '
End Sub
' -------------------------------------------------------------

' èIóπèàóù
Public Sub m_subExitClick()
    '
    Call mnuExit_Click
    '
End Sub
' ----------------------------------------------------------

Private Sub MenuEnabled(ByVal fSw As Boolean)
    ' *** DataBase Textâª
    If fSw Then
        mnuMenu.Enabled = True
        mnuHistory.Enabled = True
        mnuLogs.Enabled = True
        mnuAbout.Enabled = True
        ' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
        Call subToolBarEnableChange(True)
    Else
        mnuMenu.Enabled = False
        mnuHistory.Enabled = False
        mnuLogs.Enabled = False
        mnuAbout.Enabled = False
        ' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
        Call subToolBarEnableChange(False)
    End If
    '
End Sub
' -------------------------------------------------------------

' è⁄ç◊ÉtÉHÅ[ÉÄ èIóπÉCÉxÉìÉg
Private Sub mfrmInformation_InfoExitEvent()
    '
    Call informationFormUnload
    '
End Sub
' -------------------------------------------------------------

' è⁄ç◊ÉtÉHÅ[ÉÄ èIóπèàóù
Private Sub informationFormUnload()
    '
    Set mfrmInformation = InformationFormHide(mfrmInformation)
    '
End Sub
' -------------------------------------------------------------

' É^ÉCÉ}Å[èàóù
Private Sub timMainTimer_Timer()
    Dim fRecoverOn  As Boolean
    Dim intRet      As Integer
    Dim lngLp       As Long
    
    ' *** DataBase Textâª
    timMainTimer.Enabled = False
    '
    DoEvents
    ' ÉIÅ[ÉvÉìÉtÉHÅ[ÉÄäƒéã
    If Forms.Count > 1 Then
        mnuExit.Enabled = False
        ' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
        tlbMenu.Buttons(2).Enabled = False
    Else
        ' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
        tlbMenu.Buttons(2).Enabled = True
    End If
    '
    timMainTimer.Enabled = True
    '
    DoEvents
    Static blnFast      As Boolean
    ' èââÒÇÃÇ›ÉtÉHÅ[ÉJÉXÇÇ†ÇƒÇÈ
    If Not blnFast Then
        Call TopSetWindow(Me)
        blnFast = True
    End If
    '
End Sub
'------------------------------------------------------------------------------

' Pro History âÊñ åƒèo
Private Sub mnuProHistory_Click()

    ' debug_op Å´Ç±Ç±ÇÕä∑ëïÇÃïKóvÇ™ó\ëzÇ≥ÇÍÇÈ 09/04/06
    Load frmLotHis

    frmLotHis.Show
    frmLotHis.ZOrder 0
    
End Sub
'------------------------------------------------------------------------------

' Alarm History âÊñ åƒèo
Private Sub mnuAlarmHistory_Click()
    '
    Load frmAlarmHis
    '
    frmAlarmHis.Show
    frmAlarmHis.ZOrder 0
    '
End Sub
'------------------------------------------------------------------------------

' Host Log âÊñ åƒèo
Private Sub mnuHostLog_Click(Index As Integer)
    '
    If g_typDBUtility.typHostLogParam.intHostPortCount% = 1 Then
        Call mnuHostLog_sub_Click(1)
    End If
    '
End Sub
'------------------------------------------------------------------------------

Private Sub mnuHostLog_sub_Click(Index As Integer)
    '
    m_frmHostlog(Index).Show
    m_frmHostlog(Index).ZOrder 0
    '
End Sub
'------------------------------------------------------------------------------

' Operation Log âÊñ åƒèo
Private Sub mnuOpLog_Click()
    '
    Load frmOperationlog
    '
    frmOperationlog.Show
    frmOperationlog.ZOrder 0
    '
End Sub
'------------------------------------------------------------------------------

Private Sub mnuRemoveUtility_Click()
    '
    Dim lngHandol As Long
    '
    Call TopSetWindow(Me, HWND_NOTOPMOST&)
    '
    Call Shell("Rundll32.exe shell32.dll,Control_RunDLL hotplug.dll")
    '
    lngHandol& = Shell("Rundll32.exe shell32.dll,Control_RunDLL hotplug.dll")
    '
    Call SetWindowPos(lngHandol, HWND_TOPMOST&, 0, 0, 0, 0, SWP_SHOWWINDOW&)
    blnTopSetWinFlag = True
    '
End Sub

'add. 2013/12/06 K.Kimura OHTÉçÉOí«â¡ --->
' OHT Log âÊñ åƒèo
Private Sub mnuOHTUtility_Click()

    Load frmOHTLog

    frmOHTLog.Show
    frmOHTLog.ZOrder 0

End Sub
'<--- add. 2013/12/06 K.Kimura OHTÉçÉOí«â¡

' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
    '
    Select Case Button.Tag
        Case eTBR_ExitSub                   ' èIóπ(Exit)
            Call mnuExit_Click
        Case eTBR_ProHistory                ' Process Log
            Call mnuProHistory_Click
        Case eTBR_ProHistory                ' Pro History
            Call mnuProHistory_Click
        Case eTBR_AlarmHistory              ' Alarm History
            Call mnuAlarmHistory_Click
        Case eTBR_OperationLog              ' Operation Log
            Call mnuOpLog_Click
        Case eTBR_HSMSHostPort1Log          ' Host Log1
            Call mnuHostLog_sub_Click(1)
        Case eTBR_HSMSHostPort2Log          ' Host Log2
            Call mnuHostLog_sub_Click(2)
        Case eTBR_SECSHostLog           ' SECS Log
            Call mnuHostLog_sub_Click(1)
        Case eTBR_AboutDataBase             ' About Utility
            Call mnuAboutUtility_Click
        Case eTBR_DataBaseUtility           ' Config
            '
        Case eTBR_Remove
            Call mnuRemoveUtility_Click
'add. 2013/12/06 K.Kimura OHTÉçÉOí«â¡ --->
        Case eTBR_OHTLog                    ' OHT Log
            Call mnuOHTUtility_Click
'<--- add. 2013/12/06 K.Kimura OHTÉçÉOí«â¡
    End Select
    '
End Sub
' -------------------------------------------------------------

' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
Private Sub subToolBarEnableChange(ByVal blnEnabled As Boolean)
    '
    With tlbMenu
        .Buttons(subConvTagToIndex(eTBR_ExitSub)).Enabled = blnEnabled          ' èIóπ(Exit)
        .Buttons(subConvTagToIndex(eTBR_LotHistory)).Enabled = blnEnabled       ' Lot History
        .Buttons(subConvTagToIndex(eTBR_ProHistory)).Enabled = blnEnabled       ' Pro History
        .Buttons(subConvTagToIndex(eTBR_AlarmHistory)).Enabled = blnEnabled     ' Alarm History
        .Buttons(subConvTagToIndex(eTBR_OperationLog)).Enabled = blnEnabled     ' Operation Log
        If subConvTagToIndex(eTBR_HSMSHostPort1Log) <> -1 Then                  ' Host Log
            .Buttons(subConvTagToIndex(eTBR_HSMSHostPort1Log)).Enabled = blnEnabled
        End If
        '
        If subConvTagToIndex(eTBR_HSMSHostPort2Log) <> -1 Then                  ' Host Log
            .Buttons(subConvTagToIndex(eTBR_HSMSHostPort2Log)).Enabled = blnEnabled
        End If
'add. 2013/12/06 K.Kimura OHTÉçÉOí«â¡ --->
        .Buttons(subConvTagToIndex(eTBR_OHTLog)).Enabled = blnEnabled           ' OHT Log
'<--- add. 2013/12/06 K.Kimura OHTÉçÉOí«â¡
        .Buttons(subConvTagToIndex(eTBR_AboutDataBase)).Enabled = blnEnabled    ' About
        .Buttons(subConvTagToIndex(eTBR_DataBaseUtility)).Enabled = blnEnabled  ' Config
    End With
    '
End Sub
' -------------------------------------------------------------

' ÉÅÉjÉÖÅ[ÇÃï\é¶êÿë÷
Private Sub subChangeVisibleMenu(ByVal blnVisible As Boolean)
    ' ÉÅÉjÉÖÅ[ÉoÅ[ÇÃï\é¶ê›íË
    mnuMenu.Visible = blnVisible
    mnuHistory.Visible = blnVisible
    mnuLogs.Visible = blnVisible
    mnuAbout.Visible = blnVisible
    tlbMenu.Buttons(subConvTagToIndex(eTBR_DataBaseUtility)).Visible = False
    ' ÉtÉHÅ[ÉÄÇÃçÇÇ≥ê›íË
    If Not blnVisible Then
        Me.Height = Me.Height - 285
    Else
        Me.Height = Me.Height + 285
    End If
    '
End Sub
' -------------------------------------------------------------

' É^ÉOÇ©ÇÁÉ{É^ÉìÉCÉìÉfÉbÉNÉXÇ÷ÇÃïœä∑
Private Function subConvTagToIndex(ByVal intTag As Integer) As Integer
    Dim intLp       As Integer
    Dim intValue    As Integer
    '
    intValue% = -1
    For intLp% = 1 To Me.tlbMenu.Buttons.Count
        If tlbMenu.Buttons(intLp%).Tag = intTag% Then
            intValue% = intLp%
            Exit For
        End If
    Next intLp%
    '
    subConvTagToIndex% = intValue%
    '
End Function
' -------------------------------------------------------------
