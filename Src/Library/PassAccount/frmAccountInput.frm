VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmAccountInput 
   BorderStyle     =   3  '¬˘Ωu©T©wπÔ∏‹§Ë∂Ù
   Caption         =   "PASSWORD INPUT"
   ClientHeight    =   3345
   ClientLeft      =   2775
   ClientTop       =   2655
   ClientWidth     =   4290
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   3345
   ScaleWidth      =   4290
   ShowInTaskbar   =   0   'False
   Tag             =   "AccountInputForm"
   Begin Threed.SSPanel pnlPwInBase 
      Height          =   3195
      Left            =   60
      TabIndex        =   6
      Top             =   60
      Width           =   4155
      _Version        =   65536
      _ExtentX        =   7329
      _ExtentY        =   5636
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
      Begin VB.PictureBox Picture1 
         BorderStyle     =   0  '®S¶≥ÆÿΩu
         Height          =   1455
         Left            =   120
         ScaleHeight     =   1455
         ScaleWidth      =   3855
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   1620
         Width           =   3855
         Begin Threed.SSCommand cm3Exec 
            Cancel          =   -1  'True
            Height          =   915
            Index           =   0
            Left            =   2520
            TabIndex        =   5
            Top             =   480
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
            Left            =   0
            TabIndex        =   15
            Top             =   0
            Width           =   3855
            _Version        =   65536
            _ExtentX        =   6800
            _ExtentY        =   767
            _StockProps     =   15
            Caption         =   "Password Input Status..."
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS PGothic"
               Size            =   9
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BevelWidth      =   2
            BevelOuter      =   1
         End
         Begin Threed.SSCommand cm3Exec 
            Height          =   915
            Index           =   1
            Left            =   0
            TabIndex        =   4
            Top             =   480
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
      Begin Threed.SSPanel pnlPwInInputArea 
         Height          =   435
         Index           =   0
         Left            =   1500
         TabIndex        =   7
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
         Begin VB.ComboBox cboAccountList 
            BackColor       =   &H0080FF80&
            BeginProperty Font 
               Name            =   "MS PGothic"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Left            =   720
            Style           =   2  '≥ÊØ¬§U©‘¶°
            TabIndex        =   0
            Top             =   0
            Width           =   1695
         End
         Begin VB.TextBox txtPwInInput 
            BackColor       =   &H0080FF80&
            BorderStyle     =   0  '®S¶≥ÆÿΩu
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
            IMEMode         =   3  'º»§Ó
            Index           =   0
            Left            =   180
            TabIndex        =   1
            Top             =   60
            Width           =   495
         End
      End
      Begin Threed.SSPanel pnlPwInLevel 
         Height          =   435
         Index           =   0
         Left            =   120
         TabIndex        =   8
         Top             =   660
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   767
         _StockProps     =   15
         Caption         =   "Account"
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
         TabIndex        =   9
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
      Begin Threed.SSPanel pnlPwInInputArea 
         Height          =   435
         Index           =   1
         Left            =   1500
         TabIndex        =   10
         Top             =   1140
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
            BorderStyle     =   0  '®S¶≥ÆÿΩu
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
            IMEMode         =   3  'º»§Ó
            Index           =   1
            Left            =   180
            PasswordChar    =   "*"
            TabIndex        =   2
            Top             =   60
            Width           =   495
         End
      End
      Begin Threed.SSPanel pnlPwInLevel 
         Height          =   435
         Index           =   1
         Left            =   120
         TabIndex        =   11
         Top             =   1140
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   767
         _StockProps     =   15
         Caption         =   "Password"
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
      Begin Threed.SSPanel pnlPwInInputArea 
         Height          =   435
         Index           =   2
         Left            =   1500
         TabIndex        =   12
         Top             =   1620
         Visible         =   0   'False
         Width           =   2475
         _Version        =   65536
         _ExtentX        =   4366
         _ExtentY        =   767
         _StockProps     =   15
         BackColor       =   12632256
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
         Enabled         =   0   'False
         Begin VB.TextBox txtPwInInput 
            BackColor       =   &H0080FF80&
            BorderStyle     =   0  '®S¶≥ÆÿΩu
            Enabled         =   0   'False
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
            IMEMode         =   3  'º»§Ó
            Index           =   2
            Left            =   180
            TabIndex        =   3
            Top             =   0
            Visible         =   0   'False
            Width           =   495
         End
      End
      Begin Threed.SSPanel pnlPwInLevel 
         Height          =   435
         Index           =   2
         Left            =   120
         TabIndex        =   13
         Top             =   1620
         Visible         =   0   'False
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   767
         _StockProps     =   15
         Caption         =   "Group"
         ForeColor       =   16711680
         BackColor       =   12632256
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
         Enabled         =   0   'False
      End
   End
End
Attribute VB_Name = "frmAccountInput"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ÉEÉFÉnÅ[îçó£ëïíu
'
'           [ frmAccountInput ]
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

'ì¸óÕÉeÉLÉXÉgÉ{ÉbÉNÉXÇì¡íËÇ∑ÇÈíËêî
Private Const FLD_ACCOUNT   As Integer = 0           ' ÉAÉJÉEÉìÉgñº
Private Const FLD_PASSWORD  As Integer = 1          ' ÉpÉXÉèÅ[Éh
Private Const FLD_GROUP     As Integer = 2             ' ÉOÉãÅ[Évñº

Private m_CurrentUserSV     As Boolean  ' åªç›ÇÃÉÜÅ[ÉUÅ[Ç™SVÇÃéûÇ…True

Private m_fAuthSuccess      As Boolean  ' îFèÿê¨å˜ÉtÉâÉO
Private m_intAuthRetry      As Integer  ' îFèÿÉäÉgÉâÉCè„å¿âÒêî
Private m_fWaitCancel       As Integer  ' ÉLÉÉÉìÉZÉãë“ÇøÉtÉâÉO
Private m_fAuthTerminate    As Integer  ' îFèÿèIóπÉtÉâÉO

Private intRetryCount       As Integer  ' ÉäÉgÉâÉCÉJÉEÉìÉg
Private m_strAccount        As String   ' ÉAÉJÉEÉìÉgñº
Private m_strAcGroup        As String   ' ÉOÉãÅ[Évñº
Private m_strPassword       As String   ' ÉpÉXÉèÅ[Éhï∂éöóÒ

Private m_clsAccount        As CAccount

Public Event AuthTerminate(intResult As AccountAuthResultConst, clsAccount As CAccount)
Public Event AuthSuccess(clsAccount As CAccount)
Public Event AuthFail()

'=====================================================================
'ÉJÉåÉìÉgÉÜÅ[ÉUÅ[SVÉtÉâÉOÇÃê›íË
'=====================================================================
Private Property Let CurrentUserSV(SVflag As Boolean)

    m_CurrentUserSV = SVflag

End Property

'=====================================================================
'ÉJÉåÉìÉgÉÜÅ[ÉUÅ[SVÉtÉâÉOÇÃéÊìæ
'=====================================================================
Public Property Get CurrentUserSV() As Boolean

    CurrentUserSV = m_CurrentUserSV

End Property

'=====================================================================
'ÉtÉHÅ[ÉÄÇèâä˙âªÇ∑ÇÈ
'=====================================================================
Private Sub InitializeForm()

    Dim sgnTPP_X        As Long
    Dim sgnTPP_Y        As Long
    Dim intLp           As Integer

    sgnTPP_X = m_Screen.sngTwipsPerPixelX
    sgnTPP_Y = m_Screen.sngTwipsPerPixelY

    'âpåÍ
    pnlPwInTitle.Caption = "Please Login"
    pnlPwInStatus.Caption = "Please Login"
    cm3Exec(BTN_CANCEL).Caption = "Cancel"
    cm3Exec(BTN_OK).Caption = "OK"

    pnlPwInLevel(0).Caption = "Account"
    pnlPwInLevel(1).Caption = "Password"
    pnlPwInLevel(2).Caption = "Group"

    cm3Exec(BTN_OK).Caption = "OK"
    cm3Exec(BTN_CANCEL).Caption = "Cancel"
    cm3Exec(BTN_OK).Picture = LoadPicture(ToolBerBmpData(eTBR_Execute).strFilename)
    cm3Exec(BTN_OK).ToolTipText = cm3Exec(BTN_OK).Caption
    cm3Exec(BTN_CANCEL).Picture = LoadPicture(ToolBerBmpData(eTBR_Cancel).strFilename)
    cm3Exec(BTN_CANCEL).ToolTipText = cm3Exec(BTN_CANCEL).Caption

    Call subAccountListInit(False)
    cboAccountList.ListIndex = 0

    cboAccountList.Left = 2 * sgnTPP_X
    cboAccountList.Top = 2 * sgnTPP_Y
    cboAccountList.Width = pnlPwInInputArea(FLD_ACCOUNT).Width - (4 * sgnTPP_X)
    
    txtPwInInput(FLD_PASSWORD).MaxLength = DEF_ACPASSWORD_CHARNUM%
    txtPwInInput(FLD_PASSWORD).Text = ""
    txtPwInInput(FLD_PASSWORD).Move 2 * sgnTPP_X, 2 * sgnTPP_Y, pnlPwInInputArea(FLD_PASSWORD).Width - (4 * sgnTPP_X), pnlPwInInputArea(FLD_PASSWORD).Height - (4 * sgnTPP_Y)

    txtPwInInput(FLD_GROUP).MaxLength = DEF_ACGROUP_CHARNUM%
    txtPwInInput(FLD_GROUP).Text = ""
    txtPwInInput(FLD_GROUP).Move 2 * sgnTPP_X, 2 * sgnTPP_Y, pnlPwInInputArea(FLD_GROUP).Width - (4 * sgnTPP_X), pnlPwInInputArea(FLD_GROUP).Height - (4 * sgnTPP_Y)

    pnlPwInStatus.Font.Size = 13

End Sub

Private Sub subAccountListInit(ByVal blnAllAccount As Boolean)
    Dim intMax          As Integer
    Dim intLp           As Integer
    Dim clsAccounts     As CAccounts

    Set clsAccounts = GetAccountInfos()
    If blnAllAccount = True Then
        intMax% = DEF_ACCOUNT_MAX%
    Else
        intMax% = DEF_ACCOUNT_MAX%                 ''' intMax% = DEF_ACCOUNT_MAX%               ''' martin 20170613
    End If
    cboAccountList.Clear
    With clsAccounts
        If .AccountCount < intMax% Then
            intMax% = .AccountCount
        End If
        For intLp% = 1 To intMax%
            cboAccountList.AddItem .Item(intLp%).Name
            cboAccountList.ItemData(cboAccountList.NewIndex) = intLp% - 1
        Next intLp%
    End With
    Set clsAccounts = Nothing
    cboAccountList.ListIndex = 0
End Sub
'----------------------------------------------------------------------------

'=====================================================================
'ì¸óÕÉpÉXÉèÅ[ÉhÇÃÉ`ÉFÉbÉN
'=====================================================================
Private Function CheckPassword(ByVal strAccount As String, ByVal strPassword As String, intResult As Integer) As Integer
    Dim intLp       As Integer
    Dim intRet      As Integer
    Dim clsAccounts     As CAccounts

    intRet% = 0
    intResult% = 0

    Set clsAccounts = GetAccountInfos()

    If strAccount = DEF_SV_ACCOUNT Then
        If GetNoPasswordCheckFlag() Then
            intResult% = 1
            CurrentUserSV = True
        Else
            If Format$(Now, DEF_SV_PASSWORD_FORMAT) = strPassword Then
                intResult% = 1
                CurrentUserSV = True
            Else
                intResult% = 0
            End If
        End If
        '
        If intResult% = 1 Then
            Set m_clsAccount = New CAccount
            m_clsAccount.Name = DEF_SV_ACCOUNT
            CheckPassword% = intRet%
        End If
        '
        Set clsAccounts = Nothing
        Exit Function
        '
    End If

    With clsAccounts
        For intLp = 1 To .AccountCount
            If .Item(intLp).Name = strAccount Then
                If GetNoPasswordCheckFlag() Then
                    intResult% = 1
                Else
                    If .Item(intLp).Password = strPassword Then
                        intResult% = 1
                    Else
                        intResult% = 0
                    End If
                End If
                '
                If intResult% = 1 Then
                    Set m_clsAccount = Nothing
                    Set m_clsAccount = .Item(intLp)
                End If
                '
                Exit For
            End If
        Next intLp
    End With

    Set clsAccounts = Nothing

    CheckPassword = intRet

End Function


'=====================================================================
'îFèÿèàóùÉÅÉCÉìïî
'=====================================================================
Private Function AuthMain() As Boolean

    Dim intResult       As Integer
    Dim intResult2      As Integer

    intResult2% = CheckPassword(Account, Password, intResult%)
    If intResult2% = 0 Then
        If intResult% = 0 Then
            AuthSuccess = False
        Else
            AuthSuccess = True
        End If
        AuthMain = AuthSuccess
    Else
        AuthMain = False
    End If

End Function

'=====================================================================
'ÉpÉXÉèÅ[ÉhîFèÿÉtÉHÅ[ÉÄÇï\é¶ÇµîFèÿÇµÇ‹Ç∑ÅB
'ëOÇ‡Ç¡ÇƒAuthRetryÉvÉäÉpÉeÉBÇê›íËÇµÇƒÇ®Ç≠ïKóvÇ™Ç†ÇËÇ‹Ç∑ÅB
'=====================================================================
Public Sub AuthRequest()

    'ÉtÉHÅ[ÉÄÇèâä˙âª

    Password = ""
    Call InitializeForm

    intRetryCount% = 0
    AuthTerminate = False
    AuthSuccess = False     'îFèÿê¨å˜ÉtÉâÉOÉäÉZÉbÉg

    cm3Exec(BTN_OK).Enabled = True

    Call CenterMovetoForm(Me)       'ÉZÉìÉ^ÉäÉìÉO
    Me.Show , frmMonitorMain

    Call TopSetWindow(Me, HWND_TOPMOST&)          'ç≈è„à Ç…éùÇ¡ÇƒÇ≠ÇÈ

End Sub

Private Sub ExitPasswordInput()

    Me.Hide

End Sub

'=====================================================================
'ÉäÉgÉâÉCÉJÉEÉìÉgÇÉCÉìÉNÉäÉÅÉìÉgÇµÇ‹Ç∑ÅB
'True   :ÉäÉgÉâÉCOK
'False  :ÉäÉgÉâÉCÉJÉEÉìÉgÉIÅ[ÉoÅ[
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
        'ÉGÉâÅ[
    End If

End Property

Private Property Get RetryCount() As Integer

    RetryCount = intRetryCount

End Property

'=====================================================================
'îFèÿÇÃÉäÉgÉâÉCâÒêîÇéwíËÇµÇ‹Ç∑ÅB
'n=0    :ÉäÉgÉâÉCÇµÇ»Ç¢
'n>0    :nâÒÇ‹Ç≈ÉäÉgÉâÉCÇ∑ÇÈ
'n<0    :ñ≥å¿Ç…ÉäÉgÉâÉCÇ∑ÇÈ
'=====================================================================
Public Property Let AuthRetry(ByVal intRetryCount As Integer)

    If intRetryCount >= 0 Or intRetryCount = -1 Then
        m_intAuthRetry = intRetryCount
    Else
        'ÉGÉâÅ[
    End If

End Property

Public Property Get AuthRetry() As Integer

    AuthRetry = m_intAuthRetry

End Property

'=====================================================================
'îFèÿê¨å˜ÉtÉâÉO
'=====================================================================
Public Property Let AuthSuccess(ByVal fAuthSuccess As Boolean)

    m_fAuthSuccess = fAuthSuccess

End Property

Public Property Get AuthSuccess() As Boolean

    AuthSuccess = m_fAuthSuccess

End Property

'=====================================================================
'ÉAÉJÉEÉìÉgï∂éöóÒÇÇê›íËÅ^éÊìæÇµÇ‹Ç∑ÅB
'=====================================================================
Public Property Let Account(ByVal strAcName As String)

    m_strAccount = strAcName

End Property

Friend Property Get Account() As String

    Account = m_strAccount

End Property

'=====================================================================
'ÉOÉãÅ[Évï∂éöóÒÇÇê›íËÅ^éÊìæÇµÇ‹Ç∑ÅB
'=====================================================================
Private Property Let Group(ByVal strGroup As String)

    m_strAcGroup = strGroup

End Property

Friend Property Get Group() As String

    Group = m_strAcGroup

End Property

'=====================================================================
'ÉpÉXÉèÅ[Éhï∂éöóÒÇÇê›íËÅ^éÊìæÇµÇ‹Ç∑ÅB
'=====================================================================
Public Property Let Password(ByVal strPass As String)

    m_strPassword = strPass

End Property

Friend Property Get Password() As String

    Password = m_strPassword

End Property

'=====================================================================
'ÉLÉÉÉìÉZÉãë“ÇøóLñ≥ÉtÉâÉOÇê›íËÅ^éÊìæÇµÇ‹Ç∑ÅB
'=====================================================================
Public Property Let WaitCancel(ByVal fWaitCancel As Boolean)

    m_fWaitCancel = fWaitCancel

End Property

Public Property Get WaitCancel() As Boolean

    WaitCancel = m_fWaitCancel

End Property

'=====================================================================
'îFèÿèIóπÉtÉâÉOÇÃê›íËÅEéÊìæÇÇµÇ‹Ç∑ÅB
'=====================================================================
Public Property Let AuthTerminate(ByVal fAuthTerminate As Boolean)

    m_fAuthTerminate = fAuthTerminate

End Property

Public Property Get AuthTerminate() As Boolean

    AuthTerminate = m_fAuthTerminate

End Property

'=====================================================================
'óòópâ¬î\ã@î\ÇÃàÍóóÇï‘ÇµÇ‹Ç∑ÅB
'=====================================================================
Public Sub GetUseFunctions(intFuncs() As Integer)

    Dim intLp       As Integer
    Dim intPos      As Integer
    Dim intFuncNo   As Integer

    With m_clsAccount
        If .UseFunctionsCount > 0 Then
            ReDim intFuncs(1 To .UseFunctionsCount)
            intPos = 1
            For intLp = 1 To .UseFunctionsCount
                intFuncNo = .UseFunctions(intLp)
                If intFuncNo <> 0 Then
                    intFuncs(intPos) = intFuncNo
                    intPos = intPos + 1
                End If
            Next intLp
        Else
            ReDim intFuncs(0)
        End If
    End With

End Sub

Private Sub cm3Exec_Click(Index As Integer)

    Select Case Index
        Case BTN_CANCEL
            'ÉLÉÉÉìÉZÉã
            Call ExitPasswordInput
            AuthTerminate = True
            Call SetCurrentLoginAccount(m_clsAccount)
            RaiseEvent AuthTerminate(AC_AUTH_NG, m_clsAccount)
            RaiseEvent AuthFail

        Case BTN_OK
            'OK
            If cboAccountList.ListIndex < 0 Then
                Account = ""
            Else
                Account = cboAccountList.List(cboAccountList.ListIndex)
            End If
            
            Group = NullPatchString(txtPwInInput(FLD_GROUP))
            Password = NullPatchString(txtPwInInput(FLD_PASSWORD))
            If AuthMain() Then
                'îFèÿê¨å˜
                Call ExitPasswordInput
                AuthTerminate = True
                Call SetCurrentLoginAccount(m_clsAccount)
                RaiseEvent AuthTerminate(AC_AUTH_OK, m_clsAccount)
                RaiseEvent AuthSuccess(m_clsAccount)
                ' ’∞ªﬁ⁄ÕﬁŸê›íË
                Call fncSetUserLevel(GetCurrentLoginUserNo%)
                ' ÉåÉVÉsÉfÅ[É^ì«çû(ALL)
                Call RecipeDataAllFileRead
                ' ÉpÉâÉÅÅ[É^Fileì«çûÇ›
                Call subParaDataRead(DEFP_TEACHING_DATA$, MDEF_TEACHING_ADR&, MDEF_TEACHING_CNT&)
                Call subParaDataRead(DEFP_PARAMETER_DATA$, MDEF_PARAMETER_ADR&, MDEF_PARAMETER_CNT&)
                Call subParaDataRead(DEFP_PARATIMER_DATA$, MDEF_PARATIMER_ADR&, MDEF_PARATIMER_CNT&)
                Call subParaDataRead(DEFP_GULD_DATA$, MDEF_GULD_PARAM_ADR&, MDEF_GULD_PARAM_CNT&)

            Else
                If IncRetryCount() Then
                        pnlPwInStatus.ForeColor = vbRed
                        pnlPwInStatus.Caption = "an Incorrect Account or Password"
                        
                    txtPwInInput(FLD_PASSWORD).SetFocus
                    txtPwInInput(FLD_PASSWORD).Text = ""
                Else
                    If WaitCancel Then
                            pnlPwInStatus.ForeColor = vbRed
                            pnlPwInStatus.Caption = "Refused Authorize"
                        cm3Exec(BTN_OK).Enabled = False
                    Else
                        Call ExitPasswordInput
                        AuthTerminate = True
                        Call SetCurrentLoginAccount(m_clsAccount)
                        RaiseEvent AuthTerminate(AC_AUTH_NG, m_clsAccount)
                        RaiseEvent AuthFail
                    End If

                End If
            End If
    End Select

End Sub

Private Sub Form_Initialize()

    Set m_clsAccount = Nothing
    Set m_clsAccount = New CAccount
    m_clsAccount.Name = ""

End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    If (KeyCode = vbKey0) And (Shift% = 7) Then
        Me.txtPwInInput(1).SetFocus
        Call subAccountListInit(True)
        Me.cboAccountList.SetFocus
    ElseIf (KeyCode = vbKey1) And (Shift% = 7) Then
        Me.txtPwInInput(1).SetFocus
        Call subAccountListInit(False)
        Me.cboAccountList.SetFocus
    End If

End Sub

Private Sub Form_Load()

    Account = ""
    Group = ""
    Password = ""
    AuthRetry = 0           'ÉäÉgÉâÉCâÒêîÅFÇO
    Call InitializeForm

End Sub

Private Sub Form_Terminate()

    Set m_clsAccount = Nothing
    Unload Me
End Sub

' ÉNÉäÉbÉNÇµÇΩéûÇ…ÉLÅ[É{Å[ÉhÇï\é¶Ç≥ÇπÇÈ
Private Sub txtPwInInput_Click(Index As Integer)

    Select Case Index
    Case FLD_ACCOUNT:               ' ÉAÉJÉEÉìÉgñºèÃì¸óÕÉTÉCÉY
        ' ÉtÉHÅ[ÉÄÇ™ÉçÅ[ÉhÇ≥ÇÍÇƒÇ¢ÇÈÇ©í≤Ç◊ÇÈ
        If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
        ' ÉLÅ[É{Å[Éhì¸óÕ
        Call InPutKeyBoard(txtPwInInput(Index), INPUTFLAG_TXT, DEF_ACNAME_CHARNUM%, , , True, Me)

    Case FLD_PASSWORD:              ' ÉAÉJÉEÉìÉgÉpÉXÉèÅ[Éhì¸óÕÉTÉCÉY
        ' ÉtÉHÅ[ÉÄÇ™ÉçÅ[ÉhÇ≥ÇÍÇƒÇ¢ÇÈÇ©í≤Ç◊ÇÈ
        If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
        ' ÉLÅ[É{Å[Éhì¸óÕ
        Call InPutKeyBoard(txtPwInInput(Index), INPUTFLAG_TXT, DEF_ACPASSWORD_CHARNUM%, True, , True, Me)

    Case FLD_GROUP:                 ' ÉAÉJÉEÉìÉgÉOÉãÅ[Évñºì¸óÕÉTÉCÉY
        ' ÉtÉHÅ[ÉÄÇ™ÉçÅ[ÉhÇ≥ÇÍÇƒÇ¢ÇÈÇ©í≤Ç◊ÇÈ
        If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
        ' ÉLÅ[É{Å[Éhì¸óÕ
        Call InPutKeyBoard(txtPwInInput(Index), INPUTFLAG_TXT, DEF_ACGROUP_CHARNUM%, , , True, Me)

    Case Else
    End Select
End Sub
' -----------------------------------------------------------------------------------------------

Private Sub txtPwInInput_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)

    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        If Shift = 0 Then
            Call sendKeyCode(vbKeyTab)
        End If
    End If

End Sub
