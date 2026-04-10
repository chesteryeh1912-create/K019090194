VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmPasswordInput 
   BorderStyle     =   3  'Âù½u©T©w¹ï¸Ü¤è¶ô
   Caption         =   "LEVEL PASSWORD"
   ClientHeight    =   2865
   ClientLeft      =   2475
   ClientTop       =   2325
   ClientWidth     =   4275
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¦Û­q½Õ¦â½L
   ScaleHeight     =   2865
   ScaleWidth      =   4275
   ShowInTaskbar   =   0   'False
   Begin Threed.SSPanel pnlPwInBase 
      Height          =   2715
      Left            =   60
      TabIndex        =   3
      Top             =   60
      Width           =   4155
      _Version        =   65536
      _ExtentX        =   7329
      _ExtentY        =   4789
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   18
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   3
      Begin Threed.SSCommand cm3Exec 
         Cancel          =   -1  'True
         Height          =   915
         Index           =   0
         Left            =   2640
         TabIndex        =   2
         Top             =   1620
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "Cancel"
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
      End
      Begin Threed.SSPanel pnlPwInStatus 
         Height          =   435
         Left            =   120
         TabIndex        =   7
         Top             =   1140
         Width           =   3855
         _Version        =   65536
         _ExtentX        =   6800
         _ExtentY        =   767
         _StockProps     =   15
         Caption         =   "Password Input Status..."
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
         BevelOuter      =   1
      End
      Begin Threed.SSPanel pnlPwInInputArea 
         Height          =   435
         Left            =   1500
         TabIndex        =   6
         Top             =   660
         Width           =   2475
         _Version        =   65536
         _ExtentX        =   4366
         _ExtentY        =   767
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
         BevelOuter      =   1
         Font3D          =   2
         Begin VB.TextBox txtPwInInput 
            BackColor       =   &H0080FF80&
            BorderStyle     =   0  '¨S¦³®Ø½u
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            IMEMode         =   3  '¼È¤î
            Left            =   0
            PasswordChar    =   "*"
            TabIndex        =   0
            Top             =   0
            Width           =   495
         End
      End
      Begin Threed.SSPanel pnlPwInLevel 
         Height          =   435
         Left            =   120
         TabIndex        =   5
         Top             =   660
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   767
         _StockProps     =   15
         Caption         =   "Level-00"
         ForeColor       =   16711680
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
         BevelOuter      =   1
         Font3D          =   2
      End
      Begin Threed.SSPanel pnlPwInTitle 
         Height          =   495
         Left            =   120
         TabIndex        =   4
         Top             =   120
         Width           =   3850
         _Version        =   65536
         _ExtentX        =   6791
         _ExtentY        =   873
         _StockProps     =   15
         Caption         =   "Prease Input Password"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   14.25
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   3
         Font3D          =   2
      End
      Begin Threed.SSCommand cm3Exec 
         Default         =   -1  'True
         Height          =   915
         Index           =   1
         Left            =   120
         TabIndex        =   1
         Top             =   1620
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "OK"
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
      End
   End
End
Attribute VB_Name = "frmPasswordInput"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ƒEƒFƒn[”—£‘•’u
'
'           [ frmPasswordInput ]
'
'
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit

Private Const BTN_CANCEL    As Integer = 0
Private Const BTN_OK        As Integer = 1

Private m_fAuthSuccess      As Boolean  ' ”FØ¬Œ÷ƒtƒ‰ƒO
Private m_fUpperAuth        As Boolean  ' ãˆÊŒ ŒÀ—L–³ƒtƒ‰ƒO
Private m_fSuperUser        As Boolean  ' ƒX[ƒp[ƒ†[ƒU[ƒtƒ‰ƒO
Private m_intLevel          As Integer  ' ƒpƒXƒ[ƒhƒŒƒxƒ‹
Private m_intAuthRetry      As Integer  ' ”FØƒŠƒgƒ‰ƒCãŒÀ‰ñ”
Private m_fWaitCancel       As Integer
Private m_fAuthTerminate    As Integer
Private intRetryCount       As Integer  ' ƒŠƒgƒ‰ƒCƒJƒEƒ“ƒg
Private fExit               As Integer
Private m_OwnerForm         As Form

Private m_strPassword       As String   ' ƒpƒXƒ[ƒh•¶Žš—ñ

Public Event AuthTerminate(intResult As PasswordAuthResultConst)
Public Event AuthSuccess(fSuperUser As Boolean)
Public Event AuthFail()

'=====================================================================
'ƒtƒH[ƒ€‚ð‰Šú‰»‚·‚é
'=====================================================================
Private Sub InitializeForm()

    Dim intResult       As Integer
    Dim curTPP_X        As Currency
    Dim curTPP_Y        As Currency
    Dim uPassInfo       As PasswordDataType

    curTPP_X = m_Screen.sngTwipsPerPixelX
    curTPP_Y = m_Screen.sngTwipsPerPixelY


    '‰pŒê
    pnlPwInTitle.Caption = "Please Input Password"

    intResult% = ReadPasswordField(m_intLevel%, uPassInfo)
    If intResult% = 0 Then
        pnlPwInLevel.Caption = uPassInfo.strLevelName
    End If

    txtPwInInput.MaxLength = DEF_PASSWORD_CHARNUM%
    txtPwInInput.Text = m_strPassword
    txtPwInInput.Move 2@ * curTPP_X@, 2@ * curTPP_Y, _
    pnlPwInInputArea.Width - (4@ * curTPP_X), pnlPwInInputArea.Height - (4@ * curTPP_Y)
    pnlPwInStatus.Caption = "Please Input Password"
    cm3Exec(BTN_CANCEL).Caption = "Cancel"
    cm3Exec(BTN_OK).Caption = "OK"
    
    cm3Exec(BTN_CANCEL).Picture = LoadPicture(ToolBerBmpData(eTBR_Cancel).strFilename)
    cm3Exec(BTN_CANCEL).ToolTipText = cm3Exec(BTN_CANCEL).Caption
    cm3Exec(BTN_OK).Picture = LoadPicture(ToolBerBmpData(eTBR_Execute).strFilename)
    cm3Exec(BTN_OK).ToolTipText = cm3Exec(BTN_OK).Caption

End Sub


'=====================================================================
'“ü—ÍƒŒƒxƒ‹EƒpƒXƒ[ƒh‚Ìƒ`ƒFƒbƒN
'=====================================================================
Private Function CheckPassword(ByVal intLevel As Integer, ByVal strPassword As String, intResult As Integer, fSVFlag As Boolean) As Integer

    On Error GoTo Err_CheckPassword

    Dim intLp       As Integer
    Dim intLv       As Integer
    Dim intlResult  As Integer
    Dim intRet      As Integer
    Dim uPassData   As PasswordDataType

    intRet% = -1
    '
    'ƒ`ƒFƒbƒN‚·‚é‡”Ô‚ðãˆÊ^‰ºˆÊ‚ð“ü‚ê‘Ö‚¦‚é
    For intLp% = DEF_PASSWORD_MAX% + 1 To 1 Step -1
        If intLp% = DEF_PASSWORD_MAX% + 1 Then
            intLv% = -1
        Else
            intLv% = intLp%
        End If
        'ƒpƒXƒ[ƒh‚Ì“Ç‚Ýo‚µ
        intlResult% = ReadPasswordField(intLv%, uPassData)
        If intlResult% = 0 Then
            'ƒpƒXƒ[ƒhˆê’vƒ`ƒFƒbƒN
            If uPassData.strPassword = strPassword$ Then
                fSVFlag = False
                Select Case IIf(uPassData.intLevelNumber = -1, DEF_PASSWORD_MAX + 1, uPassData.intLevelNumber)
                    Case DEF_PASSWORD_MAX + 1
                        intResult% = 1: fSVFlag = True
                    Case Is = IIf(intLevel% = -1, DEF_PASSWORD_MAX + 1, intLevel%)
                        intResult% = 0
                    Case Is > IIf(intLevel% = -1, DEF_PASSWORD_MAX + 1, intLevel%)
                        intResult% = 1
                    Case Is < IIf(intLevel% = -1, DEF_PASSWORD_MAX + 1, intLevel%)
                        intResult% = -1
                End Select
                intRet% = 0
                Exit For
            End If
        Else
            intRet% = intlResult%
            Exit For
        End If
    Next intLp%

Err_Ret:
    CheckPassword% = intRet%
    Exit Function

Err_CheckPassword:
    intRet% = Err.Number
    Resume Err_Ret

End Function


'=====================================================================
'”FØˆ—ƒƒCƒ“•”
'=====================================================================
Private Function AuthMain() As Boolean

    Dim intResult       As Integer
    Dim intResult2      As Integer
    Dim fSVFlag         As Boolean

    intResult2% = CheckPassword(PasswordLevel, PasswordString, intResult%, fSVFlag)
    If intResult2% = 0 Then
        If fSVFlag Then
            SuperUser = True
            AuthSuccess = True
            AuthMain = True
        Else
            SuperUser = False
            Select Case intResult
                Case 0                              '“™ƒŒƒxƒ‹
                    AuthSuccess = True
                Case 1                              'ãˆÊƒŒƒxƒ‹
                    'ãˆÊ”FŽ¯ƒtƒ‰ƒOƒ`ƒFƒbƒN
                    If UpperAuth Then
                        'ãˆÊOK
                        AuthSuccess = True
                    Else
                        AuthSuccess = False
                    End If
                Case -1                             '‰ºˆÊƒŒƒxƒ‹
                    AuthSuccess = False
            End Select
            AuthMain = AuthSuccess
        End If
    Else
        AuthMain = False
    End If

End Function

'=====================================================================
'ƒpƒXƒ[ƒh”FØƒtƒH[ƒ€‚ð•\Ž¦‚µ”FØ‚µ‚Ü‚·B
'‘O‚à‚Á‚ÄPasswordLevel/UpperAuth/AuthRetryƒvƒŠƒpƒeƒB‚ðÝ’è‚µ‚Ä‚¨‚­•K—v‚ª‚ ‚è‚Ü‚·B
'=====================================================================
Public Sub AuthRequest()

    Static fIn          As Boolean
    Dim intResult       As Integer

    If Not fIn Then
        fIn = True
    Else
        Exit Sub
    End If

    'ƒpƒXƒiƒV‘Î‰ž
    If PasswordLevel = 0 Then
        '–³ðŒ’Ê‰ß
        AuthSuccess = True
        SuperUser = False
        AuthTerminate = True
        RaiseEvent AuthTerminate(IIf(AuthSuccess, IIf(SuperUser, 3, 2), 1))
        RaiseEvent AuthSuccess(SuperUser)
        Exit Sub
    End If

    'ƒpƒXƒ[ƒh‚c‚a‰Šú‰»
    Call InitPasswordTable(SYS_MAIN_DIR & SYS_SUB_DIR$ & SYS_DATABASE_DIR$)

    If DEF_AUTH_WAY% = 0 Then

        'ƒpƒXƒ[ƒh‚c‚aƒI[ƒvƒ“
        intResult% = ConnectPasswordDataBase%(SYS_MAIN_DIR & SYS_SUB_DIR$ & SYS_DATABASE_DIR$)
    End If

    If intResult% = 0 Then
        'ƒtƒH[ƒ€‚ð‰Šú‰»
        PasswordString = ""
        Call InitializeForm

        intRetryCount% = 0
        AuthTerminate = False
        AuthSuccess = False     '”FØ¬Œ÷ƒtƒ‰ƒOƒŠƒZƒbƒg

        cm3Exec(BTN_OK).Enabled = True

        'ƒZƒ“ƒ^ƒŠƒ“ƒO
        Call CenterMovetoForm(Me)       'ƒZƒ“ƒ^ƒŠƒ“ƒO
        If m_OwnerForm Is Nothing Then
            Me.Show
        Else
            Me.Show , m_OwnerForm
        End If
    End If

    fIn = False

End Sub

'=====================================================================
'ƒpƒXƒ[ƒh”FØ‚ð’†’f‚³‚¹‚Ü‚·B
'=====================================================================
Public Sub AuthAbort(fUseEvents As Boolean)

    Call ExitPasswordInput
    AuthTerminate = True
    If fUseEvents Then
        RaiseEvent AuthTerminate(PASS_AUTH_ABORT)
        RaiseEvent AuthFail
    End If
End Sub


Private Sub ExitPasswordInput()

    Me.Hide

    If DEF_AUTH_WAY = 0 Then
        Call DisconnectPasswordDataBase%(SYS_MAIN_DIR & SYS_SUB_DIR$ & SYS_DATABASE_DIR$)

    End If

End Sub


'=====================================================================
'ƒŠƒgƒ‰ƒCƒJƒEƒ“ƒg‚ðƒCƒ“ƒNƒŠƒƒ“ƒg‚µ‚Ü‚·B
'True   :ƒŠƒgƒ‰ƒCOK
'False  :ƒŠƒgƒ‰ƒCƒJƒEƒ“ƒgƒI[ƒo[
'=====================================================================
Private Function IncRetryCount() As Boolean
    If AuthRetry < 0 Then
        IncRetryCount = True
    Else
        RetryCount = RetryCount + 1
        If RetryCount > AuthRetry Then
            IncRetryCount = False
        Else
            IncRetryCount = True
        End If
    End If
End Function

Private Property Let RetryCount(ByVal intCount As Integer)

    If intCount >= 0 Then
        intRetryCount = intCount
    Else
        'ƒGƒ‰[
    End If

End Property
Private Property Get RetryCount() As Integer
    RetryCount = intRetryCount
End Property


'=====================================================================
'”FØ‚ÌƒŠƒgƒ‰ƒC‰ñ”‚ðŽw’è‚µ‚Ü‚·B
'n=0    :ƒŠƒgƒ‰ƒC‚µ‚È‚¢
'n>0    :n‰ñ‚Ü‚ÅƒŠƒgƒ‰ƒC‚·‚é
'n<0    :–³ŒÀ‚ÉƒŠƒgƒ‰ƒC‚·‚é
'=====================================================================
Public Property Let AuthRetry(ByVal intRetryCount As Integer)

    If intRetryCount >= 0 Or intRetryCount = -1 Then
        m_intAuthRetry = intRetryCount
    Else
        'ƒGƒ‰[
    End If

End Property
Public Property Get AuthRetry() As Integer
    AuthRetry = m_intAuthRetry
End Property

'=====================================================================
'ƒX[ƒp[ƒ†[ƒU[ƒtƒ‰ƒO
'=====================================================================
Private Property Let SuperUser(ByVal fSuperUser As Boolean)
    m_fSuperUser = fSuperUser
End Property
Public Property Get SuperUser() As Boolean
    SuperUser = m_fSuperUser
End Property

'=====================================================================
'”FØ¬Œ÷ƒtƒ‰ƒO
'=====================================================================
Public Property Let AuthSuccess(ByVal fAuthSuccess As Boolean)
    m_fAuthSuccess = fAuthSuccess
End Property
Public Property Get AuthSuccess() As Boolean
    AuthSuccess = m_fAuthSuccess
End Property

'=====================================================================
'ãˆÊ”FØƒtƒ‰ƒO
'True   :ãˆÊƒŒƒxƒ‹ƒpƒXƒ[ƒh‚ð”FØ‚·‚é
'False  :ãˆÊƒŒƒxƒ‹ƒpƒXƒ[ƒh‚ð”Û”F‚·‚é
'=====================================================================
Friend Property Let UpperAuth(ByVal fUpperAuth As Boolean)
    m_fUpperAuth = fUpperAuth
End Property
Public Property Get UpperAuth() As Boolean
    UpperAuth = m_fUpperAuth
End Property


'=====================================================================
'ƒpƒXƒ[ƒhƒŒƒxƒ‹‚ðÝ’è^Žæ“¾‚µ‚Ü‚·B
'Ý’èŽž
'   intLevel    0:ƒpƒXƒ[ƒh•s—v
'               1-9:Level-1 - Level-9
'               -1:½°Êß°Õ°»Þ°
'=====================================================================
Friend Property Let PasswordLevel(ByVal intLevel As Integer)
    'ðŒŒŸ¸
    If (intLevel >= 0 And intLevel <= 9) Or intLevel = -1 Then
        m_intLevel = intLevel
    Else
        'ƒGƒ‰[ •K—v‚È‚çƒGƒ‰[”­¶‚·‚é
    End If

End Property
Friend Property Get PasswordLevel() As Integer
    PasswordLevel = m_intLevel
End Property

'=====================================================================
'ƒpƒXƒ[ƒh•¶Žš—ñ‚ð‚ðÝ’è^Žæ“¾‚µ‚Ü‚·B
'=====================================================================
Private Property Let PasswordString(ByVal strPass As String)
    m_strPassword = strPass
End Property
Friend Property Get PasswordString() As String
    PasswordString = m_strPassword
End Property

'=====================================================================
'ƒLƒƒƒ“ƒZƒ‹‘Ò‚¿—L–³ƒtƒ‰ƒO‚ðÝ’è^Žæ“¾‚µ‚Ü‚·B
'=====================================================================
Public Property Let WaitCancel(ByVal fWaitCancel As Boolean)
    m_fWaitCancel = fWaitCancel
End Property
Public Property Get WaitCancel() As Boolean
    WaitCancel = m_fWaitCancel
End Property

'=====================================================================
'”FØI—¹ƒtƒ‰ƒO‚ÌÝ’èEŽæ“¾‚ð‚µ‚Ü‚·B
'=====================================================================
Private Property Let AuthTerminate(ByVal fAuthTerminate As Boolean)
    m_fAuthTerminate = fAuthTerminate
End Property
Public Property Get AuthTerminate() As Boolean
    AuthTerminate = m_fAuthTerminate
End Property

'=====================================================================
'OwnerForm‚ÌÝ’èEŽæ“¾‚ð‚µ‚Ü‚·B
'=====================================================================
Public Property Let OwnerForm(ByVal frmOwnerForm As Form)

    Set m_OwnerForm = frmOwnerForm

End Property
Public Property Get OwnerForm() As Form

    Set OwnerForm = m_OwnerForm

End Property
' ------------------------------------------------------------------------

Private Sub cm3Exec_Click(Index As Integer)

    Static fIn      As Boolean

    If Not fIn Then
        fIn = True
    Else
        Exit Sub
    End If

    Select Case Index

        Case BTN_CANCEL
            'ƒL??ƒZ?
            Call ExitPasswordInput
            AuthTerminate = True
            RaiseEvent AuthTerminate(PASS_AUTH_NG)
            RaiseEvent AuthFail

        Case BTN_OK
            'OK

            PasswordString = NullPatchString(txtPwInInput)

            If AuthMain() Then
                '”FØ¬Œ÷
                Call ExitPasswordInput
                AuthTerminate = True
                RaiseEvent AuthTerminate(IIf(SuperUser, PASS_AUTH_SUPERUSER, PASS_AUTH_OK))
                RaiseEvent AuthSuccess(SuperUser)
            Else

                If IncRetryCount() Then
                    pnlPwInStatus.ForeColor = vbRed
                    pnlPwInStatus.Caption = "an Incorrect Password"
                    txtPwInInput.SetFocus
                    txtPwInInput.Text = ""
                Else

                    If WaitCancel Then
                        pnlPwInStatus.ForeColor = vbRed
                        pnlPwInStatus.Caption = "Refused Authorize"
                        cm3Exec(BTN_OK).Enabled = False
                    Else
                        Call ExitPasswordInput
                        AuthTerminate = True
                        RaiseEvent AuthTerminate(PASS_AUTH_NG)
                        RaiseEvent AuthFail
                    End If

                End If
            End If

    End Select

    fIn = False

End Sub

Private Sub Form_Load()

    PasswordLevel = -1
    PasswordString = ""
    UpperAuth = True       'ãˆÊŒ ŒÀƒtƒ‰ƒOƒŠƒZƒbƒg
    SuperUser = False       'ƒX[ƒp[ƒ†[ƒU[ƒtƒ‰ƒOƒŠƒZƒbƒg
    AuthRetry = 0           'ƒŠƒgƒ‰ƒC‰ñ”F‚O

    Call InitializeForm

End Sub

' ƒNƒŠƒbƒN‚µ‚½Žž‚ÉƒL[ƒ{[ƒh‚ð•\Ž¦‚³‚¹‚é
Private Sub txtPwInInput_Click()

    ' ƒŒƒxƒ‹ƒpƒXƒ[ƒh“ü—ÍƒTƒCƒY
    ' ƒtƒH[ƒ€‚ªƒ[ƒh‚³‚ê‚Ä‚¢‚é‚©’²‚×‚é
    If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
    ' ƒL[ƒ{[ƒh“ü—Í
    Call InPutKeyBoard(txtPwInInput, INPUTFLAG_TXT, DEF_PASSWORD_CHARNUM%, , , True, Me)

End Sub
' -----------------------------------------------------------------------------------------------
