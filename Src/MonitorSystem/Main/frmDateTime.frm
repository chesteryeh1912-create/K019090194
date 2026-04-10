VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmDateTime 
   Appearance      =   0  '¥­­±
   BackColor       =   &H80000005&
   BorderStyle     =   3  'Âù½u©T©w¹ï¸Ü¤è¶ô
   Caption         =   "CLOCK SET"
   ClientHeight    =   3585
   ClientLeft      =   3705
   ClientTop       =   1980
   ClientWidth     =   4305
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "MS PGothic"
      Size            =   12
      Charset         =   128
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¦Û­q½Õ¦â½L
   ScaleHeight     =   3585
   ScaleWidth      =   4305
   ShowInTaskbar   =   0   'False
   Tag             =   "DateTimeForm"
   Visible         =   0   'False
   Begin Threed.SSPanel TextInputPanel 
      Height          =   2685
      Left            =   0
      TabIndex        =   0
      Top             =   840
      Width           =   4275
      _Version        =   65536
      _ExtentX        =   7541
      _ExtentY        =   4736
      _StockProps     =   15
      ForeColor       =   0
      BackColor       =   -2147483633
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   7.5
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   2
      BorderWidth     =   2
      BevelInner      =   1
      Begin Threed.SSCommand CancelButton 
         Height          =   675
         Left            =   2220
         TabIndex        =   3
         Top             =   4230
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1191
         _StockProps     =   78
         ForeColor       =   0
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
      Begin Threed.SSPanel MesPanel 
         Height          =   375
         Left            =   120
         TabIndex        =   7
         Top             =   120
         Width           =   4035
         _Version        =   65536
         _ExtentX        =   7117
         _ExtentY        =   661
         _StockProps     =   15
         ForeColor       =   0
         BackColor       =   -2147483633
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   12.74
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   2
         BorderWidth     =   0
         BevelOuter      =   1
         Font3D          =   2
      End
      Begin Threed.SSPanel TextOutputPanel 
         Height          =   555
         Index           =   0
         Left            =   120
         TabIndex        =   5
         Top             =   540
         Width           =   4035
         _Version        =   65536
         _ExtentX        =   7117
         _ExtentY        =   979
         _StockProps     =   15
         ForeColor       =   0
         BackColor       =   -2147483633
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   6.75
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   2
         BorderWidth     =   2
         BevelInner      =   1
         Begin Threed.SSPanel TextOutputPanel 
            Height          =   435
            Index           =   1
            Left            =   60
            TabIndex        =   6
            Top             =   60
            Width           =   1335
            _Version        =   65536
            _ExtentX        =   2355
            _ExtentY        =   767
            _StockProps     =   15
            ForeColor       =   0
            BackColor       =   -2147483633
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS PGothic"
               Size            =   12
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BorderWidth     =   1
            BevelOuter      =   1
            BevelInner      =   2
            Font3D          =   1
         End
         Begin VB.Label OutputTimeText 
            Appearance      =   0  '¥­­±
            BackColor       =   &H80000005&
            BackStyle       =   0  '³z©ú
            Caption         =   "  :  :  "
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   2820
            TabIndex        =   9
            Top             =   180
            Width           =   975
         End
         Begin VB.Label OutputDateText 
            Appearance      =   0  '¥­­±
            BackColor       =   &H80000005&
            BackStyle       =   0  '³z©ú
            Caption         =   "    /  /  "
            ForeColor       =   &H80000008&
            Height          =   255
            Left            =   1500
            TabIndex        =   8
            Top             =   180
            Width           =   1245
         End
      End
      Begin Threed.SSCommand EnterButton 
         Height          =   675
         Left            =   840
         TabIndex        =   4
         Top             =   4230
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1191
         _StockProps     =   78
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Enabled         =   0   'False
         Font3D          =   2
         AutoSize        =   1
      End
      Begin VB.Timer DTSetTimer 
         Left            =   360
         Top             =   4440
      End
      Begin Threed.SSPanel TextOutputPanel 
         Height          =   1455
         Index           =   2
         Left            =   120
         TabIndex        =   11
         Top             =   1110
         Width           =   4035
         _Version        =   65536
         _ExtentX        =   7117
         _ExtentY        =   2566
         _StockProps     =   15
         ForeColor       =   0
         BackColor       =   -2147483633
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   6.75
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   2
         BorderWidth     =   2
         BevelInner      =   1
         Begin VB.CommandButton cmdCMD 
            Caption         =   "«"
            Height          =   555
            Index           =   2
            Left            =   3120
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   14
            Top             =   750
            Width           =   735
         End
         Begin VB.CommandButton cmdCMD 
            Caption         =   "ª"
            Height          =   555
            Index           =   1
            Left            =   2400
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   13
            Top             =   750
            Width           =   735
         End
         Begin VB.CommandButton cmdCMD 
            Caption         =   "«"
            Height          =   555
            Index           =   0
            Left            =   2400
            Style           =   1  '¹Ï¤ù¥~Æ[
            TabIndex        =   12
            Top             =   120
            Width           =   735
         End
         Begin MSComCtl2.DTPicker dtpDate 
            Height          =   465
            Left            =   120
            TabIndex        =   1
            Top             =   225
            Width           =   2235
            _ExtentX        =   3942
            _ExtentY        =   820
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   18
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CalendarTitleBackColor=   -2147483639
            Format          =   59441153
            CurrentDate     =   38804
         End
         Begin MSComCtl2.DTPicker dtpTime 
            Height          =   465
            Left            =   120
            TabIndex        =   2
            Top             =   840
            Width           =   2235
            _ExtentX        =   3942
            _ExtentY        =   820
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   18
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            CustomFormat    =   "HH:mm:ss"
            Format          =   59441155
            UpDown          =   -1  'True
            CurrentDate     =   38804
         End
      End
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  '¹ï»ôªí³æ¤W¤è
      Height          =   630
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   4305
      _ExtentX        =   7594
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
   Begin VB.Menu mnuMenuBar 
      Caption         =   "ÒÆ­°"
      Index           =   0
      Begin VB.Menu mnuMenuItem 
         Caption         =   $"frmDateTime.frx":0000
         Index           =   0
         Shortcut        =   ^P
      End
      Begin VB.Menu mnuMenuItem 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu mnuMenuItem 
         Caption         =   "I—¹"
         Index           =   2
         Shortcut        =   ^X
      End
   End
End
Attribute VB_Name = "frmDateTime"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ƒEƒFƒn[”—£‘•’u
'
'           [ frmDateTime ]
'
'
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit
'
' ‘€ì—š—ğƒtƒ@ƒ“ƒNƒVƒ‡ƒ“–¼
Const m_FUNCTION_NAME_ENG           As String = "SYSTEM CLOCK"     ' Operation log Ì§İ¸¼®İ–¼
Const m_FUNCTION_NAME_JPN           As String = "SYSTEM CLOCK"   '  = "“ú•t/ İ’è"        ' Operation log Ì§İ¸¼®İ–
'
Private Const DTTM_INTERVAL         As Integer = 1000                  ' 1Sec

Private Const MNU_MENU              As Integer = 0
Private Const MNU_PASSIN            As Integer = 0
Private Const MNU_EXIT              As Integer = 2
'
Private Enum enumCommandNo                          ' ƒRƒ}ƒ“ƒhƒ{ƒ^ƒ“
    eSeparator1 = 1&
    eExitSub
    eSeparator2
    eEdit
    eSeparator3
    eEditSave
    eHostTimeReq
End Enum

' *** Password”FØ—p
Private Const DEFP_MY_PWFUNCNO      As Integer = 41             ' “ú•t/ •ÒW‚Ì‹@”\”Ô†
' Ins. 2015/10/01 by Y.Tanabe ***>
Private Const DEFP_MY_ACCFUNCNO2    As Integer = 42             ' ƒAƒ‰[ƒ€ƒŠƒZƒbƒg‰Â”\
' <***

Private WithEvents m_frmPassIn      As frmPasswordInput
Attribute m_frmPassIn.VB_VarHelpID = -1
                                                ' ƒpƒXƒ[ƒh“ü—ÍƒtƒH[ƒ€‚Ö‚ÌQÆ
Private JorEFlag                    As Integer  ' “ú–{Œê‚©‰pŒê‚©H
Private MesFlag                     As Integer  ' ‚Ç‚ÌÒ¯¾°¼Ş‚ğ•\¦‚·‚é‚Ì‚©H

Private m_hPassIn                   As Integer
Private m_intAuthState              As Integer      ' ”FØó‘Ôi0:‚Ü‚¾ 1:”FØ’† 2:”FØÏ‚İ)

Private m_intCFlag                  As Integer  ' ƒJƒŒƒ“ƒ_‚ª•\¦‚³‚ê‚Ä‚¢‚é‚©‚Ìƒtƒ‰ƒO

Private Sub SetDate()

    Dim C1          As Integer
    Dim C2          As Integer
    Dim L1          As Integer
    Dim Iret        As Integer
    Dim Ret1        As Integer
    Dim Ret2        As Integer
    Dim intWeek     As Integer
    Dim intDate(1 To 3) As Integer
    Dim intTime(1 To 3) As Integer
    Dim S1          As String
    Dim Da          As String
    Dim Ti          As String
    Dim strOpeENG   As String
    Dim strOpeJPN   As String
    Dim strDate     As String
    Dim strTime     As String
    Dim strMsg      As String
    '
    On Error GoTo Err_Exit

    MesFlag% = 0

    ' ”N
    S1$ = dtpDate.Year
    If DegitCheck%(S1$) <> 1 Then GoSub Err_Exit
    intDate(1) = CInt(S1$)

    ' Œ
    S1$ = dtpDate.Month
    If DegitCheck%(S1$) <> 1 Then GoSub Err_Exit
    intDate(2) = CInt(S1$)

    ' “ú
    S1$ = dtpDate.Day
    If DegitCheck%(S1$) <> 1 Then GoSub Err_Exit
    intDate(3) = CInt(S1$)
    ' 
    S1$ = dtpTime.Hour
    If DegitCheck%(S1$) <> 1 Then GoSub Err_Exit
    intTime(1) = CInt(S1$)
    ' •ª
    S1$ = dtpTime.Minute
    If DegitCheck%(S1$) <> 1 Then GoSub Err_Exit
    intTime(2) = CInt(S1$)
    ' •b
    S1$ = dtpTime.Second
    If DegitCheck%(S1$) <> 1 Then GoSub Err_Exit
    intTime(3) = CInt(S1$)

    Call GetNowLocalDate(strDate$, strTime$, intWeek%)

    Date = DateSerial(intDate(1), intDate(2), intDate(3))

    strOpeENG$ = "Date Setting : " & strDate$
    strOpeJPN$ = "Date Setting : " & strDate$     ''' "“ú•tİ’è : " & strDate$
    
    
    Iret% = fncWriteOpLog(m_FUNCTION_NAME_ENG$, m_FUNCTION_NAME_JPN$, _
                strOpeENG$, strOpeJPN$, "0", _
                GetCurrentLoginUserName$, intNowBilingalFlag%)

    Time = TimeSerial(intTime(1), intTime(2), intTime(3))

    strOpeENG$ = "Time Setting : " & strTime$
    strOpeJPN$ = "Time Setting : " & strTime$       '''   "ŠÔİ’è : " & strTime$
    
    Iret% = fncWriteOpLog(m_FUNCTION_NAME_ENG$, m_FUNCTION_NAME_JPN$, _
                strOpeENG$, strOpeJPN$, "0", _
                GetCurrentLoginUserName$, intNowBilingalFlag%)

    ' Update‚ğMainLoop‚É’Ê’m
    g_typSystemEvent.blnClockUpdate = True

Exit Sub

Err_Exit:
    MesFlag% = 1
    Call Message

End Sub

Private Sub CancelButton_Click()
    '
    Call FormESC
    '
End Sub

Private Sub CancelButton_KeyPress(KeyAscii As Integer)
    '
    If KeyAscii% = vbKeyReturn Then
        Call FormESC
    End If
    '
End Sub

Private Sub cmdCMD_Click(Index As Integer)

    Select Case Index%
        Case 0 ' “ú•tƒJƒŒƒ“ƒ_•\¦
            If m_intCFlag% = 0 Then
                If dtpDate.Enabled = True Then
                    dtpDate.SetFocus
                End If
                Call keybd_event(CByte(vbKeyMenu), 0, 0, 0)  ' AltƒL[‰Ÿ‚·
                Call keybd_event(CByte(vbKeyDown), 0, 0, 0)  ' « ƒL[‰Ÿ‚·
                Call keybd_event(CByte(vbKeyDown), 0, 2, 0)  ' « ƒL[•ú‚·
                Call keybd_event(CByte(vbKeyMenu), 0, 2, 0)  ' AltƒL[•ú‚·
                m_intCFlag% = 1
            Else
                m_intCFlag% = 0
            End If
        Case 1
            If dtpTime.Enabled = True Then
                dtpTime.SetFocus
            End If
            sendKeyCode (vbKeyUp)   ' ªƒL[‰Ÿ‚µ‚Ä•ú‚·
        Case 2
            If dtpTime.Enabled = True Then
                dtpTime.SetFocus
            End If
            sendKeyCode (vbKeyDown) ' «ƒL[‰Ÿ‚µ‚Ä•ú‚·
    End Select

End Sub

Private Sub cmdCMD_GotFocus(Index As Integer)
    m_intCFlag% = 0
End Sub

Private Sub dtpDate_CloseUp()
    m_intCFlag% = 1
End Sub

Private Sub DTSetTimer_Timer()
    '
    Dim S1      As String
    Dim S2      As String
    Dim intWeek As Integer
    '
    'Œ»İ‚Ì“ú‚ğ•\¦
    Call GetNowLocalDate(S1$, S2$, intWeek%)
    OutputDateText.Caption = S1$
    OutputTimeText.Caption = S2$
    '
End Sub

Private Sub EnterButton_Click()

    'Œv‚Ìİ’è
    Call SetDate
    
    ' ƒIƒyƒŒ[ƒ^‘€ìƒCƒxƒ“ƒg•ñ
    Call SetHostEvent_OperatorCmd(E_OperatorCmd.SystemClockChg)

End Sub

Private Sub EnterButton_KeyPress(KeyAscii As Integer)
    '
    If KeyAscii = vbKeyReturn Then
        Call EnterButton_Click
    End If
    '
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)

    If KeyCode = vbKeyEscape Then
        Unload Me
    End If

End Sub

Private Sub Form_Load()
    '
    Dim S1      As String
    Dim S2      As String
    Dim intWeek As Integer

    ' ƒc[?ƒo[‚Ìƒ{ƒ^??‚è?‚Ä
    Dim lngArrayIndex()     As Long
    Dim strArrayTag()       As String
    
    If g_typSystemParam.typFunction.intHsmsSuport% <> 0 Or g_typSystemParam.typFunction.intSecsSuport% <> 0 Then
        ReDim lngArrayIndex&(6)
        ReDim strArrayTag$(6)
    Else
        ReDim lngArrayIndex&(5)
        ReDim strArrayTag$(5)
    End If

    lngArrayIndex&(0) = eTBR_Separator
    lngArrayIndex&(1) = eTBR_ExitSub   ' Exit
    lngArrayIndex&(2) = eTBR_Separator
    lngArrayIndex&(3) = eTBR_Edit      ' Edit
    lngArrayIndex&(4) = eTBR_Separator
    lngArrayIndex&(5) = eTBR_EditSave  ' EditSave

    If g_typSystemParam.typFunction.intHsmsSuport% <> 0 Or g_typSystemParam.typFunction.intSecsSuport% <> 0 Then
        lngArrayIndex&(6) = eTBR_HostTimeReq    ' Host Time Req
    End If
    
    ' ƒc[?ƒo[?Šú‰»
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&, strArrayTag$)

    JorEFlag% = 1
    Me.Caption = m_FUNCTION_NAME_ENG$
    TextOutputPanel(1).Caption = "Date&&Time"
    EnterButton.Caption = "Save(&S)"
    CancelButton.Caption = "Exit(&X)"
    mnuMenuBar(MNU_MENU).Caption = "Menu(&M)"
    mnuMenuItem(MNU_PASSIN).Caption = "Input Password"
    mnuMenuItem(MNU_EXIT).Caption = "Exit"
    MesFlag% = 0
    Call Message
    DTSetTimer.Enabled = True
    DTSetTimer.Interval = DTTM_INTERVAL

    '?Šú’l•\¦
    Call GetNowLocalDate(S1$, S2$, intWeek%)

    ' •ÒW•s‰Â
    Call subEditSaveMenuEnable(False)

    ' ?ŠÔ‚Ì?Šúİ’è
    dtpDate.Value = Mid$(S1$, 1, 4) & "/" & Mid$(S1$, 6, 2) & "/" & Mid$(S1$, 9, 2)
    dtpTime.Value = Mid$(S2$, 1, 2) & ":" & Mid$(S2$, 4, 2) & ":00"

    '
    EnterButton.TabStop = False
    CancelButton.TabStop = False
    ' ===

    ' ?ƒj?[İ’è
    mnuMenuItem(0).Enabled = True

    cmdCMD(0).Caption = ""
    cmdCMD(1).Caption = ""
    cmdCMD(2).Caption = ""
    cmdCMD(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Calender).strFilename)
    cmdCMD(1).Picture = LoadPicture(ToolBerBmpData(eTBR_Up).strFilename)
    cmdCMD(2).Picture = LoadPicture(ToolBerBmpData(eTBR_Down).strFilename)
    cmdCMD(0).ToolTipText = ToolBerBmpData(eTBR_Calender).strText
    cmdCMD(1).ToolTipText = ToolBerBmpData(eTBR_Up).strText
    cmdCMD(2).ToolTipText = ToolBerBmpData(eTBR_Down).strText

    ' ƒc[?ƒo[‚Ìƒ{ƒ^??‚è?‚Ä
    If SYS_TOUCH_PANEL_ENABLED Then Call subChangeVisibleMenu(False)
    Call CenterMovetoForm(Me)

    ' ”FØ‚Ü‚¾
    m_intAuthState = AUTH_NONE

End Sub

Private Sub FormESC()
    '
    Unload Me
    '
End Sub

Private Sub Message()
    '
    'ƒƒbƒZ[ƒW‚Í‰½‚ğ•\¦H
    Select Case MesFlag%
        Case 0
            If JorEFlag% = 0 Then
                MesPanel.Caption = "’l‚ğ“ü—Í‚µ‚Ä‚­‚¾‚³‚¢"
            Else
                MesPanel.Caption = "Please Input Parameter"
            End If
        Case 1
            If JorEFlag% = 0 Then
                MesPanel.Caption = "“ü—Íƒ~ƒX‚ª‚ ‚è‚Ü‚·"
            Else
                MesPanel.Caption = "Input NG"
            End If
    End Select
    '
End Sub

Private Sub mnuMenuItem_Click(Index As Integer)

    Dim intResult       As Integer
    Dim intLevel        As Integer

    Select Case Index
        Case 0
            ' Ins. 2015/10/01 by Y.Tanabe ***>
            ' “ú•t•ÒWŒ ŒÀ‚Ì”»’è
            If CheckExecutable(DEFP_MY_ACCFUNCNO2%) <> True Then
                Exit Sub
            End If
            ' <***
        
            If m_intAuthState = AUTH_NONE Then
                Me.Enabled = False

                ' PassIn‚ÌV‚µ‚¢ƒnƒ“ƒhƒ‹‚ğæ“¾‚·‚éB
                m_hPassIn = GetNewPassInHandle()
                ' PassInƒtƒH[ƒ€‚Ö‚ÌQÆ‚ğæ“¾‚·‚éB
                Set m_frmPassIn = GetPassInFormInstance(m_hPassIn)
                ' ”FØƒŒƒxƒ‹‚Ìæ“¾
                intLevel% = GetFunctionPasswordLevel(DEFP_MY_PWFUNCNO%)
                ' ƒpƒXƒ[ƒh“ü—Íƒ`ƒFƒbƒN‚ğs‚¤
                intResult% = Password.PasswordCheck(m_hPassIn%, intLevel%, , , , Me)

                If intResult% = 0 Then
                    m_intAuthState = AUTH_NOW    ' ”FØ’†‚É
                Else
                    Call PasswordOK
                    Me.Enabled = True

                    Call Password.ReleasePassInHandle(m_hPassIn%)
                    Set m_frmPassIn = Nothing
                    m_intAuthState = AUTH_FINISHED    '”FØÏ‚İ‚É
                End If
            End If
        Case 2
            Call FormESC
    End Select

End Sub

Private Sub m_frmPassIn_AuthTerminate(intResult As PasswordAuthResultConst)

    Dim S1 As String
    Dim S2 As String

    ' ƒnƒ“ƒhƒ‹‚ÌŠJ•ú
    Call Password.ReleasePassInHandle(m_hPassIn)
    Set m_frmPassIn = Nothing

    Select Case intResult
        Case PASS_AUTH_NG
            ' ”FØ¸”s
            m_intAuthState = AUTH_NONE

        Case PASS_AUTH_OK, PASS_AUTH_SUPERUSER
            ' ”FØ¬Œ÷
            Call PasswordOK

    End Select

    Me.Enabled = True

    Me.SetFocus

End Sub

Private Sub PasswordOK()

    Dim intLp1      As Integer

    m_intAuthState = AUTH_FINISHED
    EnterButton.Enabled = True
    mnuMenuItem(0).Enabled = False

    ' •ÒW‰Â”\
    Call subEditSaveMenuEnable(True)

End Sub

'
' ƒc[ƒ‹ƒo[‚Ìƒ{ƒ^ƒ“Š„‚è“–‚Ä
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

    Select Case Button.Tag
        Case eTBR_ExitSub                   ' I—¹(Exit)
            Call mnuMenuItem_Click(2)
        Case eTBR_Edit                      ' •ÒW(Edit)¨ƒpƒXƒ[ƒh“ü—Í
            Call mnuMenuItem_Click(0)
        Case eTBR_EditSave                  ' ƒZ[ƒu
            Call EnterButton_Click
        Case eTBR_HostTimeReq               ' Host TimeReq
            Call subHostTimeReq
    End Select

End Sub

' ƒzƒXƒg‚É‚ ‚í‚¹‚ğ—v‹‚·‚é
Private Sub subHostTimeReq()

    Dim lngRet      As Long

    If g_typSystemParam.typFunction.intHsmsSuport% <> 0 Or _
       g_typSystemParam.typFunction.intSecsSuport% <> 0 Then
        lngRet& = g_clsSemiControl.CreateStdSequence&(E_SemiCtrlEVTID.escd_TimeDemandFromEq)
        If lngRet& < 0 Then
            ' log
        End If
    End If
    
End Sub

' ƒƒjƒ…[‚Ì•\¦Ø‘Ö
Private Sub subChangeVisibleMenu(ByVal blnVisible As Boolean)

    ' ƒƒjƒ…[ƒo[‚Ì•\¦İ’è
    mnuMenuBar(0).Visible = blnVisible

    ' ƒtƒH[ƒ€‚Ì‚‚³İ’è
    If Not blnVisible Then
        Me.Height = Me.Height - 285
    Else
        Me.Height = Me.Height + 285
    End If

End Sub

' ƒGƒfƒBƒbƒgƒZ[ƒuƒƒjƒ…[•\¦/”ñ•\¦
Private Sub subEditSaveMenuEnable(blnEnable As Boolean)

    Select Case blnEnable
        Case True
            mnuMenuItem(0).Visible = True
            dtpDate.Enabled = True
            dtpTime.Enabled = True
            cmdCMD(0).Enabled = True
            cmdCMD(1).Enabled = True
            cmdCMD(2).Enabled = True

            ' ƒpƒXƒ[ƒhƒ{ƒ^ƒ“‚ğg—p‰Â”\‚É‚µ‚Ä‚¨‚­
            If g_typSystemParam.typFunction.intHsmsSuport% <> 0 Or _
               g_typSystemParam.typFunction.intSecsSuport% <> 0 Then
                If g_clsSemiControl.Status_HostLine = E_HostLineStatus.ehls_OnLine Then
                    Call subButtonEnable(tlbMenu, eExitSub, eEdit, eEditSave, eHostTimeReq)
                Else
                    Call subButtonEnable(tlbMenu, eExitSub, eEdit, eEditSave)
                End If
            Else
                    ' ƒIƒ“ƒ‰ƒCƒ“‚Ìİ’è‚ª–³Œø‚È‚Æ‚«
                    Call subButtonEnable(tlbMenu, eExitSub, eEdit, eEditSave)
            End If
            ' ƒpƒXƒ[ƒhƒ{ƒ^ƒ“‚ğg—p•s‰Â‚É‚µ‚Ä‚¨‚­
            Call subButtonSpotDisable(tlbMenu, eEdit)

        Case False
            mnuMenuItem(0).Visible = False
            dtpDate.Enabled = False
            dtpTime.Enabled = False
            cmdCMD(0).Enabled = False
            cmdCMD(1).Enabled = False
            cmdCMD(2).Enabled = False

            ' ƒpƒXƒ[ƒhƒ{ƒ^ƒ“‚ğg—p‰Â”\‚É‚µ‚Ä‚¨‚­
            Call subButtonEnable(tlbMenu, eExitSub, eEdit, eEditSave)
            ' ƒpƒXƒ[ƒhƒ{ƒ^ƒ“‚ğg—p•s‰Â‚É‚µ‚Ä‚¨‚­
            If g_typSystemParam.typFunction.intHsmsSuport% <> 0 Or _
               g_typSystemParam.typFunction.intSecsSuport% <> 0 Then
                Call subButtonSpotDisable(tlbMenu, eEditSave, eHostTimeReq)
            Else
                Call subButtonSpotDisable(tlbMenu, eEditSave)
            End If
    End Select
End Sub
