VERSION 5.00
Object = "{D76D7130-4A96-11D3-BD95-D296DC2DD072}#1.0#0"; "Vsflex7D.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmPasswordEdit 
   BorderStyle     =   1  '≥ÊΩu©T©w
   Caption         =   "PASSWORD EDIT"
   ClientHeight    =   6375
   ClientLeft      =   3195
   ClientTop       =   3540
   ClientWidth     =   6495
   ClipControls    =   0   'False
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
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   6375
   ScaleWidth      =   6495
   ShowInTaskbar   =   0   'False
   Tag             =   "PasswordEditForm"
   Visible         =   0   'False
   Begin VSFlex7DAOCtl.VSFlexGrid fgrdPassword7 
      Height          =   4875
      Left            =   120
      TabIndex        =   6
      Top             =   900
      Width           =   6255
      _cx             =   11033
      _cy             =   8599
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
      SelectionMode   =   0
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
      ScrollBars      =   2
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
         Height          =   375
         IMEMode         =   2  '√ˆ≥¨
         Left            =   0
         TabIndex        =   7
         Top             =   0
         Visible         =   0   'False
         Width           =   735
      End
   End
   Begin Threed.SSPanel pnlStatus 
      Align           =   2  'πÔªÙ™Ì≥Ê§U§Ë
      Height          =   495
      Left            =   0
      TabIndex        =   0
      Top             =   5880
      Width           =   6495
      _Version        =   65536
      _ExtentX        =   11456
      _ExtentY        =   873
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   2
      BorderWidth     =   2
      BevelInner      =   1
      Outline         =   -1  'True
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  'πÔªÙ™Ì≥Ê§W§Ë
      Height          =   630
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   6495
      _ExtentX        =   11456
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
   Begin Threed.SSPanel pnlFuncKeys 
      Height          =   615
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   6255
      _Version        =   65536
      _ExtentX        =   11033
      _ExtentY        =   1085
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   2
      Outline         =   -1  'True
      Font3D          =   1
      Begin Threed.SSCommand cm3Exec 
         Height          =   495
         Index           =   1
         Left            =   1200
         TabIndex        =   3
         Top             =   60
         Width           =   1155
         _Version        =   65536
         _ExtentX        =   2037
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "SAVE"
         Font3D          =   2
      End
      Begin Threed.SSCommand cm3Exec 
         Height          =   495
         Index           =   0
         Left            =   60
         TabIndex        =   4
         Top             =   60
         Width           =   1155
         _Version        =   65536
         _ExtentX        =   2037
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "EXIT"
         Font3D          =   2
      End
      Begin Threed.SSCommand cm3Exec 
         Height          =   495
         Index           =   2
         Left            =   2340
         TabIndex        =   5
         Top             =   60
         Width           =   1155
         _Version        =   65536
         _ExtentX        =   2037
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "UNDO"
         Font3D          =   2
      End
   End
   Begin VB.Menu mnuMenuBar 
      Caption         =   "MENU(&M)"
      Index           =   0
      Begin VB.Menu mnuEdit 
         Caption         =   "Save"
         Index           =   0
         Shortcut        =   ^S
      End
      Begin VB.Menu mnuEdit 
         Caption         =   "Undo"
         Index           =   1
         Shortcut        =   ^U
      End
      Begin VB.Menu mnuEdit 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu mnuEdit 
         Caption         =   "Exit"
         Index           =   3
         Shortcut        =   ^X
      End
   End
End
Attribute VB_Name = "frmPasswordEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ÉEÉFÉnÅ[îçó£ëïíu
'
'           [ frmPasswordEdit ]
'
'           ÉTÉuÉÅÉjÉÖÅ[ÉtÉHÅ[ÉÄ
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit
'
'=======================================================================
'       Const
'=======================================================================
Private Const DEFP_GRIDTAITOL_JP        As String = "|ÉpÉXÉèÅ[ÉhñºèÃ|ÉpÉXÉèÅ[Éh;No."

Private Const DEFP_PASSNAME_COL         As Integer = 1
Private Const DEFP_PASSWORD_COL         As Integer = 2

Private Const BTN_EXIT                  As Integer = 0
Private Const BTN_SAVE                  As Integer = 1
Private Const BTN_UNDO                  As Integer = 2
Private Const MNU_EDIT_SAVE             As Integer = 0
Private Const MNU_EDIT_UNDO             As Integer = 1
Private Const MNU_EDIT_EXIT             As Integer = 3

' *** PasswordîFèÿóp
Private Const DEFP_MY_PWFUNCNO1         As Integer = 21
'
Private WithEvents m_frmPassIn  As frmPasswordInput
Attribute m_frmPassIn.VB_VarHelpID = -1

Private Enum enumCommandNo                          ' ÉRÉ}ÉìÉhÉ{É^Éì
    eSeparator1 = 1&
    eExitSub
    eSeparator2
    eEditSave
    eCancl
End Enum

'=======================================================================
'       ïœêîêÈåæ
'=======================================================================
Private intProcessFlag          As Integer
Private intTextWidth            As Integer              ' 1Charïù
Private intTextHeight           As Integer              ' 1CharçÇÇ≥

Private disabledTextBox         As Boolean
Private m_fUpdatable            As Boolean
Private m_fSuperPasswordEdit    As Boolean

Private m_fTerminate            As Integer

'SPÇëŒè€äOÇ…
Private m_PassInfoAry(1 To DEF_PASSWORD_MAX% + 1) As PasswordDataType
Private TempPassInfo(1 To DEF_PASSWORD_MAX% + 1) As PasswordDataType


Private m_hPassIn               As Integer
Private m_fEditMode             As Boolean  'ï“èWÉÇÅ[ÉhÉtÉâÉO True:ï“èWÉÇÅ[Éh False:ViewÉÇÅ[Éh
Private m_intPassMode           As Integer  'FUNC_EXEC:ãNìÆéû FUNC_EDIT:ï“èWéû
Private m_intAuthState(0 To 1)  As Integer  'îFèÿèÛë‘Åi0:Ç‹Çæ 1:îFèÿíÜ 2:îFèÿçœÇ›)

'
' èâä˙âªèàóù
Private Sub subInitializeForm()

    Dim intLp               As Integer
    Dim sngBaseWidth        As Single
    Dim sngBaseHeight       As Single
    Dim strTitle            As String

    'å≈íËóÃàÊÇÃÉ^ÉCÉg?ê›íË

    'âpåÍ
    Me.Caption = "PASSWORD SETTING"

    strTitle = ""
    strTitle = strTitle & "|^" & "Password Name"
    strTitle = strTitle & "|^" & "Password"
    strTitle = strTitle & ";" & "Level"

    For intLp = 1 To DEF_PASSWORD_MAX
        strTitle = strTitle & "|" & Format$(intLp, "00")
    Next intLp

    cm3Exec(BTN_SAVE).Caption = "Save(&S)"
    cm3Exec(BTN_UNDO).Caption = "Undo(&U)"
    cm3Exec(BTN_EXIT).Caption = "Exit(&X)"
    mnuMenuBar(0).Caption = "MENU(&M)"
    mnuEdit(MNU_EDIT_SAVE).Caption = "Save"
    mnuEdit(MNU_EDIT_UNDO).Caption = "Undo"
    mnuEdit(MNU_EDIT_EXIT).Caption = "Exit"

    With fgrdPassword7

        'çs?ÅE??ÇÃê›íË

        .Rows = DEF_PASSWORD_MAX% + 1

        .Cols = 3
        .FixedCols = 1
        .FormatString = strTitle
        .AllowSelection = False                                 ' îÕàÕëIëïsâ¬î\
        'ç≈èIÉJ??ÇÃägí£Åi?ä‘ñhé~Åj
        .ExtendLastCol = True

        '1ï∂??ÇΩÇËÇÃ?Ç≥Ç∆?Ç?ÇﬂÇÈ
        sngBaseWidth = .ClientWidth \ CSng(6 + DEF_PWNAME_CHARNUM + 1 + DEF_PASSWORD_CHARNUM + 1)

        sngBaseHeight = .ClientHeight \ CSng(DEF_PASSWORD_MAX + 1)

        'çsä‘ÅE??ÇÃê›íË
        .RowHeight(-1) = sngBaseHeight
        .ColWidth(0) = sngBaseWidth * 6!
        .ColWidth(1) = sngBaseWidth * CSng(DEF_PWNAME_CHARNUM% + 1)
        .ColWidth(2) = sngBaseWidth * CSng(DEF_PASSWORD_CHARNUM% + 1)

        'ÉA?ÉC??ÉgÇÃê›íË
        .Col = 0

        For intLp = 0 To .Rows - 1
            .Row = intLp
            .CellAlignment = flexAlignCenterCenter
        Next intLp

        .Select 1, 1

    End With

End Sub


'çXêVÉtÉâÉOÇÃê›íËÅEéÊìæ
Private Property Let Updatable(ByVal fUpdate As Boolean)
    If fUpdate Then
        'ÉZÅ[ÉuÉ{É^ÉìÅEÉAÉìÉhÉDÉ{É^ÉìÇóLå¯Ç…
        cm3Exec(BTN_SAVE).Enabled = True
        cm3Exec(BTN_UNDO).Enabled = True
        mnuEdit(MNU_EDIT_SAVE).Enabled = True
        mnuEdit(MNU_EDIT_UNDO).Enabled = True

        Call subButtonSpotEnable(tlbMenu, eEditSave, eCancl)

    Else
        'ÉZÅ[ÉuÉ{É^ÉìÅEÉAÉìÉhÉDÉ{É^ÉìÇñ≥å¯Ç…
        cm3Exec(BTN_SAVE).Enabled = False
        cm3Exec(BTN_UNDO).Enabled = False
        mnuEdit(MNU_EDIT_SAVE).Enabled = False
        mnuEdit(MNU_EDIT_UNDO).Enabled = False

        ' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
        Call subButtonSpotDisable(tlbMenu, eEditSave, eCancl)

    End If
    m_fUpdatable = fUpdate
End Property
Private Property Get Updatable() As Boolean
    Updatable = m_fUpdatable
End Property

'èIóπÉtÉâÉO
Private Property Let Terminate(ByVal fTerminate As Boolean)
    m_fTerminate = fTerminate
End Property
Public Property Get Terminate() As Boolean
    Terminate = m_fTerminate
End Property

'ÉXÅ[ÉpÅ[ÉpÉXÉèÅ[Éhï“èWâ¬î€ÉtÉâÉO
Private Property Let SuperPasswordEditEnabled(ByVal fSPWEdit As Boolean)
    m_fSuperPasswordEdit = fSPWEdit
End Property
Private Property Get SuperPasswordEditEnabled() As Boolean
    SuperPasswordEditEnabled = m_fSuperPasswordEdit
End Property


Private Sub cm3Exec_Click(Index As Integer)

    Dim intRowNo            As Integer
    Dim strOpeENG           As String
    Dim strOpeJPN           As String
    Dim S1                  As String
    Dim Iret                As Integer

    Select Case Index
        Case BTN_EXIT
            Terminate = True
            Unload Me
        Case BTN_SAVE
            Call LoadPasswordInformation(TempPassInfo())
            'ÉZÅ[Éuèàóù
            Call SavePasswordInformation(m_PassInfoAry())

            'çXêVÉtÉâÉOÉäÉZÉbÉg
            Updatable = False
            For intRowNo% = 1 To UBound(TempPassInfo)
                '
                If TempPassInfo(intRowNo%).strPassword$ <> m_PassInfoAry(intRowNo%).strPassword$ Then
                    S1$ = Right$("00" & Trim$(Str$(intRowNo%)), 2)
                    strOpeENG$ = "The password of Level-" & S1$ & " " & "was changed."
'                    strOpeJPN$ = "ÉåÉxÉã " & S1$ & " ÇÃÉpÉXÉèÅ[ÉhÇïœçXÅB"
                    strOpeJPN$ = "The password of Level-" & S1$ & " " & "was changed."
                    
                    
                    
                    Iret% = fncWriteOpLog( _
                        "Password Edit", "Password Edit", _
                        strOpeENG$, strOpeJPN$, "0", _
                        GetCurrentLoginUserName$, intNowBilingalFlag%)
                End If
                '
            Next intRowNo%
        Case BTN_UNDO
            'çƒìxì«Ç›íºÇµÇƒï\é¶ÇÉäÉZÉbÉg
            Call LoadPasswordInformation(m_PassInfoAry())
            For intRowNo% = 1 To DEF_PASSWORD_MAX% + 1
                Call SetPasswordInformation(m_PassInfoAry(intRowNo%))
            Next intRowNo%
            'çXêVÉtÉâÉOÉäÉZÉbÉg
            Updatable = False
    End Select

End Sub

Private Sub Form_Activate()
    Dim intLevel        As Integer
    Dim intResult       As Integer

    If m_intPassMode = DEF_FUNC_EXEC Then
        Select Case m_intAuthState(AUTH_STATUS_EXEC)
            Case AUTH_NONE

                Terminate = False
                Updatable = False
                Me.Enabled = False

                'PassInÉtÉHÅ[ÉÄÇÃÉnÉìÉhÉãÇéÊìæ
                m_hPassIn% = GetNewPassInHandle
                Set m_frmPassIn = GetPassInFormInstance(m_hPassIn%)
                'îFèÿÉåÉxÉãÇÃéÊìæ
                intLevel% = GetFunctionPasswordLevel(DEFP_MY_PWFUNCNO1)
                'ÉpÉXÉèÅ[Éhì¸óÕÉ`ÉFÉbÉNÇçsÇ§
                intResult% = Password.PasswordCheck(m_hPassIn, intLevel%, , , , Me)
                If intResult% = 0 Then
                    'îFèÿÉtÉHÅ[ÉÄï\é¶íÜ
                    If m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NONE Then    ' îFèÿíÜÇ…
                        m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NOW
                        Exit Sub
                    End If
                Else
                    Call m_frmPassIn_AuthTerminate(PASS_AUTH_NG)
                End If
                m_intPassMode = 0

            Case AUTH_NOW
                m_frmPassIn.Show
            Case Else
        End Select
    End If

End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)

End Sub

'
' ÉpÉXÉèÅ[Éhï“èWÉXÉ^Å[Ég
Private Sub Form_Load()
    Dim nResult         As Integer
    Dim strDirectory    As String

    ' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
    Dim lngArrayIndex()     As Long
    Dim strArrayTag()       As String

    ReDim lngArrayIndex&(4)
    ReDim strArrayTag$(4)

    lngArrayIndex&(0) = eTBR_Separator
    lngArrayIndex&(1) = eTBR_ExitSub
    lngArrayIndex&(2) = eTBR_Separator
    lngArrayIndex&(3) = eTBR_EditSave
    lngArrayIndex&(4) = eTBR_Cancel

    ' ÉcÅ[ÉãÉoÅ[èâä˙âª
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&, strArrayTag$)

    strDirectory$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_DATABASE_DIR$
    Call InitPasswordTable(strDirectory$)

    Select Case DEF_AUTH_WAY%
        Case 0
        'mdbîFèÿ
            nResult% = ConnectPasswordDataBase%(strDirectory$)
        Case 1
        'CSVîFèÿ
    End Select

    Call subInitializeForm
    ' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
    If SYS_TOUCH_PANEL_ENABLED Then _
        Call subChangeVisibleMenu(False)

    intProcessFlag% = 0

    Terminate = False
    Updatable = False

    m_intPassMode = DEF_FUNC_EXEC
    m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NONE
    m_intAuthState(AUTH_STATUS_EDIT) = AUTH_NONE

    Call CenterMovetoForm(Me)       'ÉZÉìÉ^ÉäÉìÉO

End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

    Terminate = True

End Sub

'
' ÉpÉXÉèÅ[Éhï“èWèIóπèàóù
Private Sub Form_Unload(Cancel As Integer)
    Dim nResult         As Integer
    Dim strDirectory    As String
    '

    strDirectory$ = SYS_MAIN_DIR & SYS_SUB_DIR$ & SYS_DATABASE_DIR$

    Select Case DEF_AUTH_WAY%
        Case 0
            'mdbîFèÿ
            nResult% = DisconnectPasswordDataBase%(strDirectory$)
        Case 1
            'CSVîFèÿ
    End Select

    intProcessFlag% = 0

End Sub

Private Sub m_frmPassIn_AuthTerminate(intResult As PasswordAuthResultConst)

    Dim intRowNo        As Integer

   'PassInÉtÉHÅ[ÉÄä÷òAäJï˙
    Call ReleasePassInHandle(m_hPassIn%)
    Set m_frmPassIn = Nothing

    Me.Enabled = True

    If m_intPassMode = DEF_FUNC_EXEC Then
        Select Case intResult
            Case PASS_AUTH_NG      'îFèÿé∏îs
                m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NONE
                Unload Me
                Exit Sub
            Case PASS_AUTH_OK, PASS_AUTH_SUPERUSER  'ÉmÅ[É}ÉãÅ^ÉXÅ[ÉpÅ[ÉÜÅ[ÉUÅ[
                m_intAuthState(AUTH_STATUS_EXEC) = AUTH_FINISHED

                'ÉfÅ[É^ì«Ç›çûÇ›
                Call LoadPasswordInformation(m_PassInfoAry())
                'âÊñ ï\é¶
                For intRowNo% = 1 To DEF_PASSWORD_MAX% + 1
                    Call SetPasswordInformation(m_PassInfoAry(intRowNo%))
                Next intRowNo%

                If intResult = PASS_AUTH_SUPERUSER Then
                    SuperPasswordEditEnabled = True
                Else
                    SuperPasswordEditEnabled = False
                End If
                'ì¸óÕãñâ¬
                fgrdPassword7.SetFocus
        End Select
    ElseIf m_intPassMode = DEF_FUNC_EDIT Then
        '
    End If

    m_intPassMode = 0

End Sub

'ÉpÉXÉèÅ[ÉhèÓïÒÇDBÇ©ÇÁÉèÅ[ÉNÇ÷àÍäáÇ≈ì«Ç›çûÇﬁ
Private Function LoadPasswordInformation(uPassInfo() As PasswordDataType) As Integer

    On Error GoTo Err_LoadPasswordInformation

    Dim intRowNo    As Integer
    Dim intLevel    As Integer
    Dim intResult   As Integer
    Dim intRet      As Integer


    intRet% = 0

    For intRowNo% = 1 To DEF_PASSWORD_MAX%
        'ÉãÅ[ÉvÉJÉEÉìÉ^ÇÉåÉxÉãÇ÷ïœä∑
        intLevel% = RowNo2Level%(intRowNo%)
        intResult% = ReadPasswordField(intLevel%, uPassInfo(intRowNo%))
        If intResult% <> 0 Then
            intRet% = intResult%
            Exit For
        End If
    Next intRowNo%

Err_Ret:
    LoadPasswordInformation% = intRet%
    Exit Function

Err_LoadPasswordInformation:
    intRet% = Err.Number
    Call subLocalLogPrintAlwaysER("frmPasswordEdit LoadPasswordInformation ERR NO = " & CStr(intRet%) & " " & Error(intRet%), True)
    Resume Err_Ret

End Function

'ÉpÉXÉèÅ[ÉhèÓïÒÇDBÇ©ÇÁÉèÅ[ÉNÇ÷àÍäáÇ≈ì«Ç›çûÇﬁ
Private Function SavePasswordInformation(uPassInfo() As PasswordDataType) As Integer

    On Error GoTo Err_SavePasswordInformation

    Dim intRowNo    As Integer
    Dim intLevel    As Integer
    Dim intResult   As Integer
    Dim intRet      As Integer


    intRet% = 0

    For intRowNo% = 1 To DEF_PASSWORD_MAX%

        'ÉãÅ[ÉvÉJÉEÉìÉ^ÇÉåÉxÉãÇ÷ïœä∑
        intResult% = UpdatePasswordField(uPassInfo(intRowNo%))
        If intResult% <> 0 Then
            intRet% = intResult%
            Exit For
        End If
    Next intRowNo%

Err_Ret:
    SavePasswordInformation% = intRet%
    Exit Function

Err_SavePasswordInformation:
    intRet% = Err.Number
    Call subLocalLogPrintAlwaysER("frmPasswordEdit SavePasswordInformation ERR NO = " & CStr(intRet%) & " " & Error(intRet%), True)
    Resume Err_Ret

End Function


'ÉpÉXÉèÅ[ÉhèÓïÒÇâÊñ Ç÷ÉZÉbÉgÇ∑ÇÈ
Private Function SetPasswordInformation(uPassInfo As PasswordDataType) As Integer

    Dim intRowNo        As Integer
    Dim intLevel        As Integer
    Dim intRet          As Integer

    intRowNo% = Level2RowNo%(uPassInfo.intLevelNumber%)
    If intRowNo% <> -1 Then
        With fgrdPassword7
        .TextMatrix(intRowNo%, DEFP_PASSNAME_COL) = uPassInfo.strLevelName
        If RowNo2Level%(intRowNo%) = -1 Then
            .TextMatrix(intRowNo%, DEFP_PASSWORD_COL) = ""
        Else
            .TextMatrix(intRowNo%, DEFP_PASSWORD_COL) = uPassInfo.strPassword
        End If
        End With
    Else
        intRet% = -1
    End If

End Function


'çsî‘çÜÇÃê≥ìñê´É`ÉFÉbÉN ê≥ìñÇ»ÇÁTrue
Private Function IsRowNo(ByVal intRowNo As Integer) As Boolean

    Dim fRet        As Boolean

    If intRowNo% >= 1 And intRowNo% <= (DEF_PASSWORD_MAX% + 1) Then
        fRet = True
    Else
        fRet = False
    End If

    IsRowNo = fRet

End Function


'ÉåÉxÉãÇçsî‘çÜÇ÷ïœä∑
'é∏îs:-1 ê¨å˜:1-(DEF_PASSWORD_MAX%+1)
Private Function Level2RowNo(ByVal intLevel As Integer) As Integer

    Dim intRet      As Integer

    If IsLevelNo(intLevel%) Then
        If intLevel% = -1 Then
            intRet% = DEF_PASSWORD_MAX% + 1
        ElseIf intLevel% >= 1 And intLevel% <= DEF_PASSWORD_MAX% Then
            intRet% = intLevel%
        End If
    Else
        intRet% = -1
    End If

    Level2RowNo% = intRet%

End Function

'çsî‘çÜÇÉåÉxÉãÇ÷ïœä∑
'é∏îs:0 ê¨å˜:-1,1-DEF_PASSWORD_MAX%
Private Function RowNo2Level(ByVal intRowNo As Integer) As Integer

    Dim intRet      As Integer

    If IsRowNo(intRowNo%) Then
        If intRowNo% >= 1 And intRowNo% <= DEF_PASSWORD_MAX% Then
            intRet% = intRowNo%
        Else
            intRet% = -1
        End If
    Else
        intRet% = 0
    End If

    RowNo2Level = intRet%

End Function

'ÉèÅ[ÉNÇçXêVÇµÇ‹Ç∑ÅB
Private Function UpdateWork(ByVal intCol As Integer, ByVal intRow As Integer, ByVal strValue As String) As Integer

    Dim intRet      As Integer
    Dim intWeek     As Integer
    Dim strDate     As String
    Dim strTime     As String

    If IsRowNo(intRow%) Then
        With m_PassInfoAry(intRow%)

        Call GetNowLocalDate(strDate$, strTime$, intWeek%)

        Select Case intCol%
            Case DEFP_PASSNAME_COL      'ÉpÉXÉèÅ[ÉhñºèÃ
                If .strLevelName <> strValue$ Then
                    .strLevelName$ = strValue$
                    .strLastEditting$ = strDate$ & " " & strTime$
                    Updatable = True
                End If
                intRet% = 0
            Case DEFP_PASSWORD_COL      'ÉpÉXÉèÅ[Éh
                If .strPassword$ <> strValue$ Then
                    .strPassword$ = strValue$
                    .strLastEditting = strDate$ & " " & strTime$
                    Updatable = True
                End If
                intRet% = 0
            Case Else
                intRet% = -1
        End Select

        End With
    Else
        intRet% = -1
    End If

    UpdateWork% = intRet%
    Exit Function

End Function

'==============================================================================
'ã@Å@î\:FlexGridÉRÉìÉgÉçÅ[ÉãÇï“èWèÛë‘Ç…êÿÇËë÷Ç¶ÅAÉeÉLÉXÉgÉ{ÉbÉNÉXÇï\é¶ÇµÇ‹Ç∑ÅB
'       ÉLÉÉÉâÉNÉ^ÉRÅ[ÉhÇ™ì¸óÕÇ≥ÇÍÇΩèÍçáÇÕÅAê›íËÇ≥ÇÍÇƒÇ¢ÇΩï∂éöóÒÇì¸óÕÇ≥ÇÍÇΩ
'       ï∂éöÇ…íuÇ´ä∑Ç¶Ç‹Ç∑°
'à¯Å@êî:
'   FlexGrid        :ï“èWÇ≥ÇÍÇÈFlexGrid(éÛÇØ)
'   Edt             :ï“èWÇ…égópÇ∑ÇÈÉeÉLÉXÉgÉ{ÉbÉNÉX(éÛÇØ)
'   KeyAscii        :ÉLÅ[ì¸óÕÇ…ëŒâûÇ∑ÇÈASCIIÉRÅ[Éh
'ñﬂÇËíl:Ç»Çµ
'==============================================================================
Private Sub FlexGridEdit(FlexGrid As VSFlexGrid, Edt As TextBox, KeyAscii As Integer)

    'FlexGridÇÃï“èWã@î\ÇégópÇ∑ÇÈÇ∆Ç´ÇÕÉeÉLÉXÉgÉ{ÉbÉNÉXÇÃï“èWÇÉLÉÉÉìÉZÉãÇµÇ‹Ç∑ÅB
    If disabledTextBox Then Exit Sub

    'ÉLÅ[ì¸óÕÇ≥ÇÍÇΩÉLÉÉÉâÉNÉ^ÉRÅ[ÉhÇ≈èàóùÇÃêUÇËï™ÇØÇçsÇ¢Ç‹Ç∑ÅB
    Select Case KeyAscii
        'ÉGÉXÉPÅ[ÉvÉLÅ[
        Case vbKeyEscape
            Call cm3Exec_Click(BTN_EXIT)
            Exit Sub
        'ÉXÉyÅ[ÉXÇÃèÍçáÇÕÅAåªç›ÇÃÉeÉLÉXÉgÇï“èWÇµÇ‹Ç∑ÅB
        Case 0 To 32
            Edt.Text = FlexGrid.Text
            Edt.SelStart = Len(Edt.Text)
        'ÉXÉyÅ[ÉXà»äOÇÃÉLÉÉÉâÉNÉ^ÇÃèÍçáÇÕÅAåªç›ÇÃÉeÉLÉXÉgÇì¸óÕ
        'Ç≥ÇÍÇΩÉLÉÉÉâÉNÉ^Ç≈íuÇ´ä∑Ç¶Ç‹Ç∑ÅB
        Case Else
            Edt.Text = Chr(KeyAscii)
            Edt.SelStart = 1
    End Select

    With FlexGrid
        'ÉJÉâÉÄñàÇ…ç≈ëÂåÖêîÇê›íË
        Select Case .Col
            Case DEFP_PASSNAME_COL
                If RowNo2Level(.Row) = -1 Then
                    'ÉXÅ[ÉpÅ[ÉÜÅ[ÉUÅ[Ç≈Ç»Ç¢Ç∆ÉXÅ[ÉpÅ[ÉÜÅ[ÉUÇÃñºèÃÇÕï“èWÇ≈Ç´Ç»Ç¢
                    If Not SuperPasswordEditEnabled Then
                        Exit Sub
                    End If
                End If
                Edt.PasswordChar = ""
                Edt.MaxLength = DEF_PWNAME_CHARNUM%

            Case DEFP_PASSWORD_COL
                If RowNo2Level(.Row) = -1 Then
                    'ÉXÅ[ÉpÅ[ÉÜÅ[ÉUÅ[Ç≈Ç»Ç¢Ç∆ÉXÅ[ÉpÅ[ÉÜÅ[ÉUÇÃÉpÉXÉèÅ[ÉhÇÕï“èWÇ≈Ç´Ç»Ç¢
                    If SuperPasswordEditEnabled Then
                        Edt.Text = ""
                        Edt.PasswordChar = "*"
                    Else
                        Exit Sub
                    End If
                Else
                    Edt.PasswordChar = ""
                End If
                Edt.MaxLength = DEF_PASSWORD_CHARNUM%

        End Select

        'ì¸óÕÇ™çsÇÌÇÍÇΩÉZÉãÇÃè„Ç…ÉeÉLÉXÉgÉ{ÉbÉNÉXÇï\é¶ÇµÇ‹Ç∑ÅB
        Call Edt.Move(.CellLeft, .CellTop, .CellWidth, .CellHeight)
        Edt.Visible = True

    End With
    'ÉeÉLÉXÉgÉ{ÉbÉNÉXÇ÷ÉtÉHÅ[ÉJÉXÇà⁄ÇµÇ‹Ç∑ÅB
    Edt.SetFocus

End Sub

'ÉTÉìÉvÉãÇÊÇËà¯óp(^^;
'==============================================================================
'ã@Å@î\:ï“èWíÜÇÃÉeÉLÉXÉgÉ{ÉbÉNÉXëŒÇ∑ÇÈÉLÅ[ì¸óÕÇ…ÇÊÇ¡Çƒï“èWÇíÜífÇ∑ÇÈÇ©Ç«Ç§Ç©
'       êßå‰ÇµÇ‹Ç∑ÅB
'à¯Å@êî:
'   FlexGrid        :ï“èWÇ≥ÇÍÇÈFlexGrid(éÛÇØ)
'   Edt             :ï“èWÇ…égópÇ∑ÇÈÉeÉLÉXÉgÉ{ÉbÉNÉX(éÛÇØ)
'   KeyCode         :ÉLÅ[ì¸óÕÇ…ëŒâûÇ∑ÇÈÉLÅ[ÉRÅ[Éh
'   Shift           :ÉLÅ[ì¸óÕéûÇÃShiftÅACtrlÅAAltÉLÅ[ÇÃèÛë‘
'ñﬂÇËíl:Ç»Çµ
'==============================================================================
Private Sub EditKeyCode(FlexGrid As VSFlexGrid, Edt As TextBox, KeyCode As Integer, Shift As Integer)

    Select Case KeyCode
        '[Esc]ÉLÅ[Ç™âüÇ≥ÇÍÇΩèÍçáÅAï“èWíÜÇÃï∂éöóÒÇÇ∑Ç◊Çƒñ≥å¯Ç∆ÇµÅAï“èWäJénëOÇÃèÛ
        'ë‘Ç…ÉZÉãÇñﬂÇµÇ‹Ç∑°
        Case vbKeyEscape
            'ÉeÉLÉXÉgÉ{ÉbÉNÉXÇîÒï\é¶Ç…ÇµÅAFlexGridÉRÉìÉgÉçÅ[Éã
            'Ç÷ÉtÉHÅ[ÉJÉXÇà⁄ÇµÇ‹Ç∑ÅB
            Edt.Visible = False
            FlexGrid.SetFocus
        '[Enter]ÉLÅ[Ç™âüÇ≥ÇÍÇΩèÍçáÇÕÅAï“èWíÜÇÃï∂éöóÒÇämíËÇµÅAÉZÉãÇ…ÇªÇÃì‡óeÇîΩ
        'âfÇ≥ÇπÇ‹Ç∑°
        Case vbKeyReturn
            'FlexGridÉRÉìÉgÉçÅ[ÉãÇ÷ÉtÉHÅ[ÉJÉXÇà⁄ÇµÇ‹Ç∑ÅB
            FlexGrid.SetFocus
        '[Up]ÅA[Down]ÉLÅ[Ç™âüÇ≥ÇÍÇΩèÍçáÇÕÅAï“èWíÜÇÃï∂éöóÒÇämíËÇµÇƒÉZÉãÇÃì‡óeÇçX
        'êVÇµ§ìØéûÇ…ÉAÉNÉeÉBÉuÉZÉãÇÃè„â∫à⁄ìÆÇ‡çsÇ¢Ç‹Ç∑°
        Case vbKeyUp
            'FlexGridÉRÉìÉgÉçÅ[ÉãÇ÷ÉtÉHÅ[ÉJÉXÇà⁄ÇµÅA
            'àÍÇ¬è„ÇÃçsÇ…ÉAÉNÉeÉBÉuÉZÉãÇà⁄ìÆÇµÇ‹Ç∑ÅB
            FlexGrid.SetFocus
            If FlexGrid.Row > FlexGrid.FixedRows Then
                FlexGrid.Row = FlexGrid.Row - 1
            End If
        Case vbKeyDown
            'FlexGridÉRÉìÉgÉçÅ[ÉãÇ÷ÉtÉHÅ[ÉJÉXÇà⁄ÇµÅA
            'àÍÇ¬â∫ÇÃçsÇ…ÉAÉNÉeÉBÉuÉZÉãÇà⁄ìÆÇµÇ‹Ç∑ÅB
            FlexGrid.SetFocus
            If FlexGrid.Row < FlexGrid.Rows - 1 Then
                FlexGrid.Row = FlexGrid.Row + 1
            End If
    End Select

End Sub

Private Sub mnuEdit_Click(Index As Integer)

    Select Case Index
        Case MNU_EDIT_SAVE
            Call cm3Exec_Click(BTN_SAVE)
        Case MNU_EDIT_UNDO
            Call cm3Exec_Click(BTN_UNDO)
        Case MNU_EDIT_EXIT
            Call cm3Exec_Click(BTN_EXIT)
    End Select

End Sub

'ÉTÉìÉvÉãÇÊÇËà¯óp(^^;
'ÉeÉLÉXÉgÉ{ÉbÉNÉXÇÃï“èWíÜÇ…ÉÜÅ[ÉUÅ[Ç™âüÇµÇΩÉLÅ[Ç…ÇÊÇ¡Çƒï“èWÇíÜífÇ∑ÇÈÇ©Ç«
'Ç§Ç©îªífÇµÇ‹Ç∑ÅB
Private Sub txtEdit_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode fgrdPassword7, txtEdit, KeyCode, Shift
End Sub

'ÉTÉìÉvÉãÇÊÇËà¯óp(^^;
'ÉeÉLÉXÉgÉ{ÉbÉNÉXÇ÷ÇÃï°êîçsì¸óÕÇñ≥å¯Ç…ÇµÇƒÇ¢Ç‹Ç∑ÅB
Private Sub txtEdit_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then KeyAscii = 0
End Sub

'ÉTÉìÉvÉãÇÊÇËà¯óp(^^;
'ÉZÉãÇï“èWèÛë‘Ç÷êÿÇËë÷Ç¶ÇÈÇΩÇﬂÅA[Space]ÉLÅ[Ç™âüÇ≥ÇÍÇΩÇ∆Ç´Ç∆ìØólÇÃèàóùÇ
'çsÇ¢Ç‹Ç∑°
Private Sub fgrdPassword7_DblClick()
    FlexGridEdit fgrdPassword7, txtEdit, vbKeySpace

    ' èâä˙√∑Ωƒï\é¶éûÇÃÇ∏ÇÍÇèCê≥
    txtEdit.SelStart = 0
    txtEdit.SelStart = Len(txtEdit.Text)
End Sub

'ÉTÉìÉvÉãÇÊÇËà¯óp(^^;
'ÉeÉLÉXÉgÉ{ÉbÉNÉXÇ™ï\é¶Ç≥ÇÍÇƒÇ¢ÇÈèÍçáÇ…ÅAÉeÉLÉXÉgÉ{ÉbÉNÉXÇ©ÇÁÇªÇÃï“èWì‡óe
'ÇéÊìæÇµ§åªç›ÇÃÉZÉãÇ…ÉRÉsÅ[ÇµÇ‹Ç∑°
Private Sub fgrdPassword7_GotFocus()

    'ÉeÉLÉXÉgÉ{ÉbÉNÉXÇ™ï\é¶Ç≥ÇÍÇƒÇ¢ÇÍÇŒÅAÇªÇÃì‡óeÇ
    'ÉZÉãÇ…ÉRÉsÅ[ÇµÅAÉeÉLÉXÉgÉ{ÉbÉNÉXÇîÒï\é¶Ç…ÇµÇ‹Ç∑ÅB
    If Not txtEdit.Visible Then Exit Sub
    With fgrdPassword7
        If RowNo2Level%(.Row) = -1 Then
            .Text = ""
        Else
            .Text = txtEdit.Text
        End If
        Call UpdateWork(.Col, .Row, txtEdit.Text)
    End With
    txtEdit.Visible = False

End Sub

'VsFlexGridÉRÉìÉgÉçÅ[ÉãÇ÷ANSI ÉRÅ[ÉhÇ‹ÇΩÇÕÉVÉtÉg JIS ÉRÅ[ÉhÇ…ëŒâûÇ∑ÇÈï∂éö
'Ç™ì¸óÕÇ≥ÇÍÇΩÇ∆Ç´Ç…§VsFlexGridÉRÉìÉgÉçÅ[ÉãÇï“èWèÛë‘Ç÷êÿÇËë÷Ç¶Ç‹Ç∑°
Private Sub fgrdPassword7_KeyPress(KeyAscii As Integer)
    
    Call FlexGridEdit(fgrdPassword7, txtEdit, KeyAscii)

    txtEdit.SelStart = 0
    txtEdit.SelStart = Len(txtEdit.Text)

End Sub

'ÉeÉLÉXÉgÉ{ÉbÉNÉXÇ™ï\é¶Ç≥ÇÍÇƒÇ¢ÇÈÇ∆Ç´Ç…ÉAÉNÉeÉBÉuÉZÉãÇà⁄ìÆÇ≥ÇπÇÊÇ§Ç∆ÇµÇΩ
'èÍçá§ÉeÉLÉXÉgÉ{ÉbÉNÉXÇ©ÇÁÇªÇÃï“èWì‡óeÇéÊìæÇµ§ÉZÉãÇ÷ÉRÉsÅ[ÇµÇ‹Ç∑°
'Ç±ÇÍÇÕ§LeaveCellÉCÉxÉìÉgÇ™ÉAÉNÉeÉBÉuÉZÉãÇ™à⁄ìÆÇ∑ÇÈíºëOÇ…î≠ê∂ÇµÇƒÇ¢ÇÈÇÃÇ≈§
'Ç±ÇÃéûì_Ç≈ÇÕÉAÉNÉeÉBÉuÉZÉãÇ™Ç‹Çæà⁄ìÆÇµÇƒÇ¢Ç»Ç¢Ç©ÇÁÇ≈Ç∑°
Private Sub fgrdPassword7_LeaveCell()

    'ÉeÉLÉXÉgÉ{ÉbÉNÉXÇ™ï\é¶Ç≥ÇÍÇƒÇ¢ÇÍÇŒÅAÇªÇÃì‡óeÇ
    'ÉZÉãÇ…ÉRÉsÅ[ÇµÅAÉeÉLÉXÉgÉ{ÉbÉNÉXÇîÒï\é¶Ç…ÇµÇ‹Ç∑ÅB
    If Not txtEdit.Visible Then Exit Sub
    With fgrdPassword7
        .Text = txtEdit.Text
        Call UpdateWork(.Col, .Row, txtEdit.Text)
    End With
    txtEdit.Visible = False

End Sub

'ÉXÉNÉçÅ[ÉãéûÇÕÉeÉLÉXÉgÉ{ÉbÉNÉXÇîÒï\é¶Ç…ÇµÇ‹Ç∑ÅB
Private Sub fgrdPassword7_Scroll()

    'ÉXÉNÉçÅ[ÉãéûÇÕÉeÉLÉXÉgÉ{ÉbÉNÉXÇîÒï\é¶Ç…ÇµÇ‹Ç∑ÅB
    If txtEdit.Visible Then
         txtEdit.Visible = False
    End If

End Sub

' ÉcÅ[ÉãÉoÅ[ÇÃÉ{É^ÉìäÑÇËìñÇƒ
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

    Select Case Button.Tag
        Case eTBR_ExitSub                   ' èIóπ(Exit)
            Call mnuEdit_Click(3)
        Case eTBR_EditSave                  ' ï€ë∂(Save)
            Call mnuEdit_Click(0)
        Case eTBR_Cancel                     ' íÜé~(Undo)
            Call mnuEdit_Click(1)
    End Select

End Sub

' ÉÅÉjÉÖÅ[ÇÃï\é¶êÿë÷
Private Sub subChangeVisibleMenu(ByVal blnVisible As Boolean)

    ' ÉÅÉjÉÖÅ[ÉoÅ[ÇÃï\é¶ê›íË
    mnuMenuBar(0).Visible = blnVisible

    ' ÉtÉHÅ[ÉÄÇÃçÇÇ≥ê›íË
    If Not blnVisible Then
        Me.Height = Me.Height - 285

    Else
        Me.Height = Me.Height + 285
    End If

End Sub

