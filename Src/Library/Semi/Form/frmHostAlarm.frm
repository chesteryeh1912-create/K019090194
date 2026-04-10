VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.Form frmHostAlarmEnableList 
   Appearance      =   0  '•≠≠±
   BorderStyle     =   1  '≥ÊΩu©T©w
   Caption         =   "HOST ALARM REPORT SEND <S5F1> ENABLE/DISABLE SETTING"
   ClientHeight    =   7980
   ClientLeft      =   765
   ClientTop       =   1890
   ClientWidth     =   10650
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "MS PGothic"
      Size            =   13.5
      Charset         =   128
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H80000008&
   Icon            =   "frmHostAlarm.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   522.915
   ScaleMode       =   0  '®œ•Œ™Ã¶€≠q
   ScaleWidth      =   703.879
   Tag             =   "HostAlarmEnableSetting"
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
      Left            =   10080
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   7
      Top             =   7320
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
      Left            =   10080
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   8
      Top             =   840
      Width           =   555
   End
   Begin VB.VScrollBar ListScroll 
      Height          =   6480
      Left            =   10080
      TabIndex        =   9
      Top             =   1125
      Width           =   555
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  'πÔªÙ™Ì≥Ê§W§Ë
      Height          =   630
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   10650
      _ExtentX        =   18785
      _ExtentY        =   1111
      ButtonWidth     =   609
      ButtonHeight    =   953
      Appearance      =   1
      _Version        =   393216
      Begin VB.PictureBox picMSG 
         BorderStyle     =   0  '®S¶≥ÆÿΩu
         Height          =   495
         Left            =   5520
         ScaleHeight     =   495
         ScaleWidth      =   5055
         TabIndex        =   10
         Top             =   240
         Width           =   5055
         Begin VB.Label lblMSG 
            Caption         =   "EDIT(Mouse Double Click... Change Enable/Disable)"
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   0
            TabIndex        =   11
            Top             =   120
            Width           =   4815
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
   End
   Begin Threed.SSPanel SpeedBar 
      Height          =   465
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6615
      _Version        =   65536
      _ExtentX        =   11668
      _ExtentY        =   820
      _StockProps     =   15
      Caption         =   "EDIT (Mouse DubleClick... Change Enable/Disable)  "
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Times New Roman"
         Size            =   14.25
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
         Height          =   465
         Left            =   0
         TabIndex        =   2
         Top             =   0
         Width           =   1245
         _Version        =   65536
         _ExtentX        =   2196
         _ExtentY        =   820
         _StockProps     =   78
         Caption         =   "E&XIT"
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
      Begin Threed.SSCommand CMDEdit 
         Height          =   465
         Left            =   1230
         TabIndex        =   3
         Top             =   0
         Width           =   1245
         _Version        =   65536
         _ExtentX        =   2196
         _ExtentY        =   820
         _StockProps     =   78
         Caption         =   "&EDIT"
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
      Begin Threed.SSCommand CMDSave 
         Height          =   465
         Left            =   2460
         TabIndex        =   4
         Top             =   0
         Width           =   1245
         _Version        =   65536
         _ExtentX        =   2196
         _ExtentY        =   820
         _StockProps     =   78
         Caption         =   "&SAVE"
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
   Begin VB.ListBox ListEnableDisable 
      Appearance      =   0  '•≠≠±
      BackColor       =   &H00800000&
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
      Height          =   6300
      Left            =   0
      TabIndex        =   1
      Top             =   1138
      Width           =   10605
   End
   Begin VB.Label Label1 
      Appearance      =   0  '•≠≠±
      BackColor       =   &H00808000&
      Caption         =   "ALID| ALARM TEXT                                      | ENABLED"
      BeginProperty Font 
         Name            =   "Consolas"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   30
      TabIndex        =   5
      Top             =   856
      Width           =   10605
   End
   Begin VB.Label Label2 
      Appearance      =   0  '•≠≠±
      BackColor       =   &H00808000&
      BorderStyle     =   1  '≥ÊΩu©T©w
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   13.5
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   0
      TabIndex        =   12
      Top             =   839
      Width           =   10605
   End
   Begin VB.Menu Menu 
      Caption         =   "&MENU"
      Begin VB.Menu MenuItem 
         Caption         =   "&Edit"
         Index           =   0
         Shortcut        =   ^E
      End
      Begin VB.Menu MenuItem 
         Caption         =   "&Save"
         Index           =   1
         Shortcut        =   ^S
      End
      Begin VB.Menu MenuItem 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu MenuItem 
         Caption         =   "E&XIT"
         Index           =   3
         Shortcut        =   ^Q
      End
   End
End
Attribute VB_Name = "frmHostAlarmEnableList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ÉEÉFÉnÅ[îçó£ëïíu
'
'           [ Host Alarm Enable List Form ]
'
'
'============================================================================
'----------------------------------------------------------------------------

Option Explicit
'
' <<<<< Const >>>>>
Private Const DEFP_MY_PWFUNCNO1             As Integer = 621
'
Private Const FUNC_LOGIN                    As Integer = 0
Private Const FUNC_EXEC                     As Integer = 1
Private Const FUNC_EDIT                     As Integer = 2

' ÉçÉOÉÅÉbÉZÅ[ÉW
Private Const DEF_OPLOG_FUNCTION_NAME_ENG   As String = "Host alarm enable list operation."
Private Const DEF_OPLOG_FUNCTION_NAME_JPN   As String = "Host alarm enable list operation."     ''' "ÉzÉXÉgÉAÉâÅ[ÉÄÉCÉlÅ[ÉuÉãÉäÉXÉgëÄçÏ"

Private Const ENABLE_MSG                    As String = "O ENABLE "            ''' "Åõ ENABLE "
Private Const DISABLE_MSG                   As String = "X DISABLE"            ''' "Å~ DISABLE"
'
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
    eTB_Separator2
    eTB_Edit
    eTB_EditSave
End Enum

Private WithEvents m_frmPassIn      As frmPasswordInput
Attribute m_frmPassIn.VB_VarHelpID = -1

Private m_hPassIn                   As Integer
Private m_intPassMode               As Integer  'FUNC_EXEC:ãNìÆéû FUNC_EDIT:ï“èWéû
Private m_intAuthState(0 To 1)      As Integer  'îFèÿèÛë‘Åi0:Ç‹Çæ 1:îFèÿíÜ 2:îFèÿçœÇ›)
Private m_intEditMode               As Boolean
Private nEnableFlag()               As Integer
Private nTitle()                    As String
'----------------------------------------------------------------------------
                        
'îFèÿÉXÉeÉCÉ^ÉXÇÃê›íË
Private Property Let AuthState(ByVal Index As Integer, ByVal State As AuthStateConst)

    m_intAuthState(Index) = State

End Property
'----------------------------------------------------------------------------

'îFèÿÉXÉeÉCÉ^ÉXÇÃéÊìæ
Private Property Get AuthState(ByVal Index As Integer) As AuthStateConst

    AuthState = m_intAuthState%(Index)

End Property
'----------------------------------------------------------------------------

Private Property Let PassMode(ByVal intMode As Integer)

    m_intPassMode = intMode%

End Property
'----------------------------------------------------------------------------

Private Property Get PassMode() As Integer

    PassMode = m_intPassMode

End Property
'----------------------------------------------------------------------------

'ï“èWèÛë‘Çê›íËÇµÇ‹Ç∑ True:ï“èWÉÇÅ[Éh False:â{óóÉÇÅ[Éh
Private Property Let EditMode(ByVal Mode As Boolean)

    m_intEditMode = Mode
    
    Select Case m_intEditMode
        Case True                           'EditMode
            MenuItem(0).Enabled = False
            CMDEdit.Enabled = False
            MenuItem(1).Enabled = True
            CMDSave.Enabled = True
            ' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
            tlbMenu.Buttons(4).Enabled = False
            tlbMenu.Buttons(5).Enabled = True
        Case False                          'Not EditMode
            MenuItem(0).Enabled = True
            CMDEdit.Enabled = True
            MenuItem(1).Enabled = False
            CMDSave.Enabled = False
            ' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
            tlbMenu.Buttons(4).Enabled = True
            tlbMenu.Buttons(5).Enabled = False
    End Select
    
End Property
'----------------------------------------------------------------------------

Private Property Get EditMode() As Boolean

    EditMode = m_intEditMode
    
End Property
'----------------------------------------------------------------------------

Private Sub m_frmPassIn_AuthTerminate(intResult As PasswordAuthResultConst)

    'ÉnÉìÉhÉãÇÃäJï˙
    Call Password.ReleasePassInHandle(m_hPassIn)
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
                EditMode = False
            Case PASS_AUTH_OK, PASS_AUTH_SUPERUSER
                AuthState(AUTH_STATUS_EXEC) = AUTH_FINISHED
                'ëIëâ¬î\Ç…Ç∑ÇÈ
                EditMode = True
        End Select
        
        Me.SetFocus
    End If
    
End Sub
'----------------------------------------------------------------------------

Private Sub CMDEdit_Click()

    Dim intResult       As Integer
    Dim intLevel        As Integer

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
        intResult% = Password.PasswordCheck%(m_hPassIn%, intLevel%, , , , Me)
        If intResult% = 0 Then
            If m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NONE Then
                m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NOW
            End If
        Else
            Call m_frmPassIn_AuthTerminate(PASS_AUTH_NG)
        End If
    Else
        Call subChangeEditButtonEnabled(False)
    End If
    
End Sub
'----------------------------------------------------------------------------

Private Sub CMDExit_Click()
    
    Unload Me

End Sub
'----------------------------------------------------------------------------

Private Sub CMDSave_Click()
    
    Dim blnChg              As Boolean
    Dim L1                  As Integer
    Dim L2                  As Integer
    Dim Result              As Integer
    Dim intMax              As Integer
    Dim lngAlmTextCount     As Long
    Dim lngCount            As Long
    Dim AlarmFile           As AlarmListFileType
    '
    blnChg = False

    lngCount& = 0
    intMax% = SYS_EQ_ALARM_FILE_MAX%
    For L1% = 1 To intMax%
        lngAlmTextCount& = GetAlarmTextCount&(L1%)
        For L2% = 1 To lngAlmTextCount&
            If GetAlarmDatafromAlarmNo(L1%, L2%, AlarmFile) <> 0 Then
                lngCount& = lngCount& + 1
                If g_clsAlarmCtrl.AlarmEnable(AlarmFile.lngAlmID&) Then
                    If Not nEnableFlag%(lngCount&) Then    ' ïœçXÇ™Ç†Ç¡ÇΩ
                        g_clsAlarmCtrl.AlarmEnable(AlarmFile.lngAlmID&) = False
                        blnChg = True
                    End If
                Else
                    If nEnableFlag%(lngCount&) Then    ' ïœçXÇ™Ç†Ç¡ÇΩ
                        g_clsAlarmCtrl.AlarmEnable(AlarmFile.lngAlmID&) = True
                        blnChg = True
                    End If
                End If
            End If
        Next L2%
    Next L1%

    Call fncWriteOpLog(DEF_OPLOG_FUNCTION_NAME_ENG$, _
                            vbNullString$, _
                            "Host alarm report send(S5F1) configuration saved.", _
                            "Host alarm report send(S5F1) configuration saved.", _
                            0, _
                            GetCurrentLoginUserName$, intNowBilingalFlag%)

    
End Sub
'----------------------------------------------------------------------------

Private Sub Form_Activate()
    
    If PassMode = FUNC_EXEC Then
        If AuthState(AUTH_STATUS_EXEC) = AUTH_NONE Then
            Call TopSetWindow(Me)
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

Private Sub Form_Load()

    ' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
    Dim lngArrayIndex()     As Long
    Dim strArrayTag()       As String

    ReDim lngArrayIndex&(4)
    ReDim strArrayTag$(4)

    lngArrayIndex&(0) = eTBR_Separator
    lngArrayIndex&(1) = eTBR_ExitSub
    lngArrayIndex&(2) = eTBR_Separator
    lngArrayIndex&(3) = eTBR_Edit
    lngArrayIndex&(4) = eTBR_EditSave

    ' ÉcÅ[ÉãÉoÅ[èâä˙âª
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&, strArrayTag$)
    

    ' âÊñ èâä˙âª
    Call subInitForm

    If SYS_TOUCH_PANEL_ENABLED Then
        Call subChangeVisibleMenu(False)
        tlbMenu.Buttons(5).Enabled = False
    Else
        tlbMenu.Visible = False
        MenuItem(1).Enabled = False
    End If
    
    ' ÉtÉHÅ[ÉÄêÊì™
    Call TopSetWindow(Me)
    Call CenterMovetoForm(Me)
    '
    ' îFèÿïœêîèâä˙âª
    EditMode = False
    PassMode = FUNC_EXEC
    AuthState(AUTH_STATUS_EXEC) = AUTH_NONE
    
End Sub
'----------------------------------------------------------------------------

Private Sub ListEnableDisable_DblClick()
    '
    Dim Index       As Integer
    '
    If Not EditMode Then Exit Sub
    '
    Index% = Me.ListEnableDisable.ListIndex + 1
    If Index% > 0 And Index% <= UBound(nEnableFlag%()) Then
        If LenB(Trim$(nTitle$(Index%))) > 0 Then
            If nEnableFlag%(Index%) Then
                nEnableFlag%(Index%) = False
                nTitle$(Index%) = Left$(nTitle$(Index%), Len(nTitle$(Index%)) - Len(ENABLE_MSG$)) & DISABLE_MSG$
            Else
                nEnableFlag%(Index%) = True
                nTitle$(Index%) = Left$(nTitle$(Index%), Len(nTitle$(Index%)) - Len(DISABLE_MSG$)) & ENABLE_MSG$
            End If
            Me.ListEnableDisable.List(Index% - 1) = nTitle$(Index%)
            Call subChangeEditButtonEnabled(False)
        End If
    End If
    '
End Sub
'----------------------------------------------------------------------------

Private Sub ListEnableDisable_KeyPress(KeyAscii As Integer)
    '
    If ListEnableDisable.ListIndex >= 0 Then
        If KeyAscii% = &HD Then
            ' ÿ¿∞›∑∞éû
            Call ListEnableDisable_DblClick
        ElseIf KeyAscii% = &H20 Then
            ' Space∑∞éû
            Call ListEnableDisable_DblClick
        End If
    End If
    '
End Sub
'----------------------------------------------------------------------------

Private Sub MenuItem_Click(Index As Integer)
    
    Select Case Index%
        Case 0
            Call CMDEdit_Click
        Case 1
            Call CMDSave_Click
        Case 2
            ' Sparetor
        Case 3
            Call CMDExit_Click
    End Select
    
End Sub
'----------------------------------------------------------------------------

' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

    Select Case Button.Tag
        Case eTBR_ExitSub                   ' èIóπ(Exit)
            Call MenuItem_Click(3)
        Case eTBR_Edit                      ' ï“èW(Edit)
            Call MenuItem_Click(0)
        Case eTBR_EditSave                  ' ï€ë∂(EditSave)
            Call MenuItem_Click(1)
    End Select

End Sub
'----------------------------------------------------------------------------

' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
Private Sub subToolBarEnableChange(ByVal blnEnabled As Boolean)

    With tlbMenu
        .Buttons(2).Enabled = blnEnabled    ' èIóπ(Exit)
        .Buttons(4).Enabled = blnEnabled    ' ï“èW(Edit)
        .Buttons(5).Enabled = blnEnabled    ' ï€ë∂(EditSave)
    End With

End Sub
'----------------------------------------------------------------------------

' ÉÅÉjÉÖÅ[ÇÃï\é¶êÿë÷
Private Sub subChangeVisibleMenu(ByVal blnVisible As Boolean)

    ' ÉÅÉjÉÖÅ[ÉoÅ[ÇÃï\é¶ê›íË
    Menu.Visible = blnVisible

    ' ÉtÉHÅ[ÉÄÇÃçÇÇ≥ê›íË
    If Not blnVisible Then
        Me.Height = Me.Height - 285
    Else
        Me.Height = Me.Height + 285
    End If
End Sub
'----------------------------------------------------------------------------

' ÉRÉìÉgÉçÅ[Éãèâä˙âª
Private Sub subInitForm()

    Dim intLapHeight        As Integer
    Dim intLapWidth         As Integer
    Dim intToolbarHeight    As Integer
    Dim L1                  As Integer
    Dim L2                  As Integer
    Dim intMax              As Integer
    Dim intEnableMax        As Integer
    Dim lngAlmRecNo         As Long
    Dim lngAlmTextCount     As Long
    Dim lngCount            As Long
    Dim AlarmFile           As AlarmListFileType

    ' ÉRÉìÉgÉçÅ[Éãà íuÇÃèâä˙âª
    intLapHeight = 17
    intLapWidth = 18
    intToolbarHeight = 57
    
    Label1.Top = intToolbarHeight
    Label1.Left = 0
    ListEnableDisable.Top = Label1.Top + Label1.Height + 1

    Label1.Left = 2.5
    Label1.Top = intToolbarHeight + 1
    Label1.Height = Label1.Height - 2
    Label2.Top = intToolbarHeight
    Label2.Left = 0
    cmdScroll(0&).Top = Label2.Top
    
    ListScroll.Top = cmdScroll(0&).Top + cmdScroll(0&).Height - intLapHeight
    cmdScroll(1&).Top = ListEnableDisable.Top + ListEnableDisable.Height - cmdScroll(1&).Height
    ListScroll.Height = ListEnableDisable.Top + ListEnableDisable.Height - cmdScroll(0&).Top - (cmdScroll(0&).Height - intLapHeight) * 2

    cmdScroll(0&).Left = ListEnableDisable.Left + ListEnableDisable.Width - intLapWidth
    cmdScroll(1&).Left = ListEnableDisable.Left + ListEnableDisable.Width - intLapWidth
    ListScroll.Left = ListEnableDisable.Left + ListEnableDisable.Width - intLapWidth
    
    With cmdScroll(1&)
        
        Me.Width = (.Left + .Width + 12) * m_Screen.sngTwipsPerPixelX
        Me.Height = (.Top + .Height + 60) * m_Screen.sngTwipsPerPixelY
        
    End With

    ' ÉXÉNÉçÅ[ÉãÉ{É^ÉìÇÃÉAÉCÉRÉìèâä˙âª
    Call subInitVScrollButtonIcon( _
                            cmdScroll(0&), cmdScroll(1&))

    ' ÇªÇÃëºÉvÉçÉpÉeÉBÇÃèâä˙âª
    ' ÉLÉÉÉvÉVÉáÉì
    ' 20200218 allen for alarm extend
    ' Rep. 2015/11/20 by Y.Tanabe ***>
    'intMax% = g_typSystemParam.typEq.intEqCount%
    'ReDim nEnableFlag(1 To GetAlarmTextCount&(intMax%)) As Integer
    'ReDim nTitle(1 To GetAlarmTextCount&(intMax%)) As String
    intEnableMax% = 0
    intMax% = SYS_EQ_ALARM_FILE_MAX%
    For L1% = 1 To intMax%
        intEnableMax% = intEnableMax% + GetAlarmTextCount&(L1%)
    Next L1%
    ReDim nEnableFlag(1 To intEnableMax%) As Integer
    ReDim nTitle(1 To intEnableMax%) As String
    ' <***
    '
        Me.Caption$ = "HOST ALARM REPORT SEND <S5F1> ENABLE/DISABLE SETTING"
        CMDSave.Caption$ = "&SAVE"
        cmdExit.Caption$ = "E&XIT"
        CMDEdit.Caption$ = "&EDIT"
                              '12345678901234567890123456789012345678901234567890
        Label1.Caption$ = " ALID| ALARM TEXT                                       | ENABLED"


    ' SaveÉ{É^Éì
    CMDSave.Enabled = False

    ' ÉäÉXÉgÉ{ÉbÉNÉX
    ' 20200218 allen for alarm extend
    ' Rep. 2015/11/20 by Y.Tanabe ***>
    'intMax% = UBound(nEnableFlag%())
    'For L1% = 1 To intMax%
    '    If fncGetAlarmList(L1%, AlarmFile) Then
    '        nTitle$(L1%) = " " & Format$(AlarmFile.lngAlmID&, "0000") & "|" & AlarmFile.AlarmTextE$ & "|"
    '        If GetAlarmDatafromAlarmNo(1, L1%, AlarmFile) <> 0 Then
    '            If g_clsAlarmCtrl.AlarmEnable(AlarmFile.lngAlmID&) Then
    '                nTitle$(L1%) = nTitle$(L1%) & ENABLE_MSG$
    '                nEnableFlag%(L1%) = True
    '            Else
    '                nTitle$(L1%) = nTitle$(L1%) & DISABLE_MSG$
    '                nEnableFlag%(L1%) = False
    '            End If
    '        End If
    '    Else
    '        nEnableFlag%(L1%) = True
    '        nTitle$(L1%) = Space$(50)
    '    End If
    '    ListEnableDisable.AddItem nTitle$(L1%)
    'Next L1%

    ListEnableDisable.Clear
    lngCount = 0
    intMax% = SYS_EQ_ALARM_FILE_MAX%
    For L1% = 1 To intMax%
        lngAlmTextCount& = GetAlarmTextCount&(L1%)
        For L2% = 1 To lngAlmTextCount&
            lngCount = lngCount + 1
            If GetAlarmDatafromAlarmNo(L1%, L2%, AlarmFile) <> 0 Then
                nTitle$(lngCount) = " " & Format$(AlarmFile.lngAlmID&, "0000") & "|" & AlarmFile.AlarmTextE$ & "|"
                
                
                
                If g_clsAlarmCtrl.AlarmEnable(AlarmFile.lngAlmID&) Then
                    nTitle$(lngCount) = nTitle$(lngCount) & ENABLE_MSG$
                    nEnableFlag%(lngCount) = True
                Else
                    nTitle$(lngCount) = nTitle$(lngCount) & DISABLE_MSG$
                    nEnableFlag%(lngCount) = False
                End If
                
                ListEnableDisable.AddItem nTitle$(lngCount)
                
                
                
            End If
        Next L2%
    Next L1%
    ' <***

    ' ÉXÉNÉçÅ[ÉãÉoÅ[
    With ListScroll
        .Max = ListEnableDisable.ListCount - 1
        .Min = 0
        .LargeChange = 25
        .SmallChange = 1
    End With

End Sub
'----------------------------------------------------------------------------

' ÉXÉNÉçÅ[ÉãÉ{É^ÉìÉNÉäÉbÉNéû
Private Sub cmdScroll_Click(Index As Integer)

    Call subChangeScrollValue(Index)

End Sub
'----------------------------------------------------------------------------

' ÉRÉ}ÉìÉhÉ{É^ÉìÇ…ÇÊÇÈÉXÉNÉçÅ[ÉãÉoÅ[ÇÃílïœçX
 Private Sub subChangeScrollValue(Index As Integer)

    Select Case Index%
        Case 0         ' ècÉXÉNÉçÅ[ÉãÉoÅ[Up
            With ListScroll
                If .Value <= .SmallChange Then
                    .Value = .Min
                Else
                    .Value = .Value - .SmallChange
                End If
            End With
        Case 1         ' ècÉXÉNÉçÅ[ÉãÉoÅ[Down
            With ListScroll
                If .Max - .SmallChange < .Value Then
                    .Value = .Max
                Else
                    .Value = .Value + .SmallChange
                End If
            End With
    End Select

End Sub
'----------------------------------------------------------------------------

Private Sub ListEnableDisable_Click()

    If ListEnableDisable.ListIndex <> -1 Then
        ListScroll.Value = ListEnableDisable.ListIndex
    End If

End Sub
'----------------------------------------------------------------------------

Private Sub ListEnableDisable_Scroll()
    If ListEnableDisable.ListIndex <> -1 Then
        ListScroll.Value = ListEnableDisable.ListIndex
    End If
End Sub
'----------------------------------------------------------------------------

Private Sub ListScroll_Change()

    ListEnableDisable.ListIndex = ListScroll.Value

End Sub
'----------------------------------------------------------------------------

Private Sub ListScroll_Scroll()

    ListEnableDisable.ListIndex = ListScroll.Value

End Sub
'----------------------------------------------------------------------------

' Edit / EditSave É{É^Éì ÇÃ Enabeled êÿë÷
Private Sub subChangeEditButtonEnabled(ByVal blnEnabled As Boolean)

    tlbMenu.Buttons(eTB_Edit).Enabled = blnEnabled
    tlbMenu.Buttons(eTB_EditSave).Enabled = Not blnEnabled

End Sub
'----------------------------------------------------------------------------

