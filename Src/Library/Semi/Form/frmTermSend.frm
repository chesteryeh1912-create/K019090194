VERSION 5.00
Begin VB.Form frmTermSendForm 
   BorderStyle     =   3  '¬˘Ωu©T©wπÔ∏‹§Ë∂Ù
   Caption         =   "TERMINAL MESSAGE SEND"
   ClientHeight    =   1965
   ClientLeft      =   690
   ClientTop       =   1785
   ClientWidth     =   11385
   ControlBox      =   0   'False
   Icon            =   "frmTermSend.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   1965
   ScaleWidth      =   11385
   Tag             =   "TermSendForm"
   Begin VB.CommandButton cmdExec 
      Caption         =   "EXIT"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   915
      Index           =   0
      Left            =   5820
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   3
      Top             =   960
      Width           =   1335
   End
   Begin VB.CommandButton cmdExec 
      Caption         =   "SEND"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   915
      Index           =   1
      Left            =   4260
      Style           =   1  'πœ§˘•~∆[
      TabIndex        =   2
      Top             =   960
      Width           =   1335
   End
   Begin VB.TextBox InputText 
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   180
      MaxLength       =   81
      TabIndex        =   1
      Top             =   480
      Width           =   10995
   End
   Begin VB.Timer LineCheckTimer 
      Interval        =   1000
      Left            =   180
      Top             =   1020
   End
   Begin VB.Label MsgLabel 
      BackStyle       =   0  '≥z©˙
      Caption         =   "Please Input Text (Max Length : 80)"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   180
      Width           =   10755
   End
End
Attribute VB_Name = "frmTermSendForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'----------------------------------------------------------------------------
'----------------------------------------------------------------------------
Option Explicit

Private Const DEFP_MY_PWFUNCNO1     As Integer = 671

Private Const FUNC_LOGIN            As Integer = 0
Private Const FUNC_EXEC             As Integer = 1
Private Const FUNC_EDIT             As Integer = 2

Private Enum AuthStateConst
    AUTH_NONE = 0                           'ñ¢îFèÿ
    AUTH_NOW = 1                            'îFèÿíÜ
    AUTH_FINISHED = 2                       'îFèÿçœÇ›
    AUTH_STATUS_EXEC = 0
    AUTH_STATUS_EDIT = 1
End Enum

Private WithEvents m_frmPassIn      As frmPasswordInput
Attribute m_frmPassIn.VB_VarHelpID = -1
'============================================================================
' ÉCÉxÉìÉgíËã`
'============================================================================
Private m_hPassIn                   As Integer
Private m_intAuthState(0 To 1)      As Integer  'îFèÿèÛë‘Åi0:Ç‹Çæ 1:îFèÿíÜ 2:îFèÿçœÇ›)

Private NowEnableMode               As Integer
Private blnTopSetWinFlag            As Boolean

Private m_strCaption                As String   ' ∑¨ÃﬂºÆ›
Private m_strMessage                As String   ' “Øæ∞ºﬁ
Private m_intMaxLen                 As Integer  ' ì¸óÕï∂éöêî
'

'îFèÿÉXÉeÉCÉ^ÉXÇÃê›íË
Private Property Let AuthState(ByVal Index As Integer, ByVal State As AuthStateConst)

    m_intAuthState(Index) = State

End Property
'----------------------------------------------------------------------------

'îFèÿÉXÉeÉCÉ^ÉXÇÃéÊìæ
Private Property Get AuthState(ByVal Index As Integer) As AuthStateConst

    AuthState = m_intAuthState%(Index)

End Property

Private Sub cmdExec_Click(Index As Integer)
    Dim Iret As Integer
    Dim pList   As New StringListClass
    Dim lngRet  As Long
    Dim strLine As String
    
    Select Case Index
        Case 0
            Unload Me
        
        Case 1
            strLine = Trim(InputText.Text$)
            If Len(strLine) <> 0 Then
                Call pList.Clear
                Call pList.Add("1") ' fix_op TIDÇÕédólè„ÅAå≈íËílÇ∆ÇµÇƒÇ¢ÇÈ
                Call pList.Add&(strLine$)
                lngRet& = g_clsTerminalCtrl.CreateTerminalRequest(pList)
                If lngRet& < 0 Then
                    ' ≤Õﬁ›ƒê∂ê¨ïsâ¬
                Else
                    InputText.Text = ""
                End If
            End If
    End Select
    
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)
    
    If KeyCode = vbKeyEscape Then
        '
        Call cmdExec_Click(0)
        '
    End If

End Sub
'----------------------------------------------------------------------------

Private Sub Form_Unload(Cancel As Integer)

    NowEnableMode% = 0
    
End Sub
'----------------------------------------------------------------------------

Private Sub InputText_DblClick()

    If IsLoadForm(dlgKeyBoard) Then
        Call Unload(dlgKeyBoard)
    End If
    
    Call InPutKeyBoard(InputText, EnumSetting.INPUTFLAG_TXT, 80, , , True, Me)

End Sub
'----------------------------------------------------------------------------

' îFèÿÉ`ÉFÉbÉN
Private Sub m_frmPassIn_AuthTerminate(intResult As PasswordAuthResultConst)

    'ÉnÉìÉhÉãÇÃäJï˙
    Call Password.ReleasePassInHandle(m_hPassIn)
    Set m_frmPassIn = Nothing
    
    'ì¸óÕÇÃãñâ¬
    Me.Enabled = True

    Select Case intResult
        Case PASS_AUTH_NG
            AuthState(AUTH_STATUS_EXEC) = AUTH_NONE
            Unload Me
        Case PASS_AUTH_OK, PASS_AUTH_SUPERUSER
            AuthState(AUTH_STATUS_EXEC) = AUTH_FINISHED
            Me.SetFocus
    End Select
    
End Sub
'----------------------------------------------------------------------------

'ÉLÉÉÉvÉVÉáÉìï∂éöóÒÇéwíËÇµÇ‹Ç∑ÅB
Public Property Let CaptionString(ByVal strCaption As String)

    If Me.Caption = strCaption$ Then Exit Property

    m_strCaption$ = strCaption$

    Me.Caption = UCase$(m_strCaption$)

End Property
'----------------------------------------------------------------------------

Public Property Get CaptionString() As String

    CaptionString = m_strCaption$

End Property
'----------------------------------------------------------------------------

'ÉÅÉbÉZÅ[ÉWï∂éöóÒÇê›íËÇµÇ‹Ç∑ÅB
Public Property Let MessageString(ByVal strMessage As String)

    If MsgLabel.Caption = strMessage$ Then Exit Property

    m_strMessage$ = strMessage$
    MsgLabel.Caption = m_strMessage$
    MsgLabel.Refresh

End Property
'----------------------------------------------------------------------------

Public Property Get MessageString() As String

    MessageString = m_strMessage$

End Property
'----------------------------------------------------------------------------

'ÉÅÉbÉZÅ[ÉWÉ{ÉbÉNÉXÇï\é¶Ç∑ÇÈ

Public Sub ShowTermDialog(ByVal strTagText As String, _
    Optional ByVal strCaption As String = "", Optional ByVal strMessage As String = "", Optional ByVal intMaxLen As Integer = 0, _
    Optional ByVal intFocusNo As Integer = 0, Optional ByVal eBtnType As eButtonType = eBtnOKCancel, _
    Optional oForm As Form = Nothing)
    
    If Len(strCaption$) > 0 Then CaptionString = strCaption$
    If Len(strMessage$) > 0 Then MessageString = strMessage$
    
    Me.Tag = strTagText$
    
    Call subInitializeButton(eBtnType)
    Call CenterMovetoForm(Me)
    If oForm Is Nothing Then
        Me.Show , frmMonitorMain
    Else
        Me.Show , oForm
    End If
    '
End Sub
'----------------------------------------------------------------------------

' É{É^Éìï\é¶ÇÃèâä˙âª
Private Sub subInitializeButton(ByVal eButton As eButtonType)
    Dim strText     As String
    
    Select Case eButton
    
        Case eButtonType.eBtnOKOnly
            cmdExec(1).Visible = False
            cmdExec(1).Enabled = False
            InputText.Locked = True         ' ëóêMÉ{É^ÉìÇ™ñ≥Ç¢éûÇÕï“èWÇ≥ÇπÇ»Ç¢
            cmdExec(0).Left! = Me.Width! / 2 - cmdExec(0).Width! / 2 ' æ›¿ÿ›∏ﬁ
        Case eButtonType.eBtnOkSend
            ' É{É^ÉìÇ…BMPÇë„ì¸
            cmdExec(1).Picture = LoadPicture(ToolBerBmpData(eTBR_Execute).strFilename)
            cmdExec(1).ToolTipText = ToolBerBmpData(eTBR_Send).strText$
            cmdExec(1).Caption = ToolBerBmpData(eTBR_Send).strKey$
    End Select
    
    ' É{É^ÉìÇ…BMPÇë„ì¸(ExitŒﬁ¿›ÇÕã§í )
    cmdExec(0).Picture = LoadPicture(ToolBerBmpData(eTBR_ExitSub).strFilename)
    cmdExec(0).ToolTipText = ToolBerBmpData(eTBR_ExitSub).strText$
    cmdExec(0).Caption = ToolBerBmpData(eTBR_ExitSub).strKey$
        
End Sub
'----------------------------------------------------------------------------

Private Sub Form_Load()
    
    Dim L1 As Integer
    
    On Error Resume Next
    
    Call CenterMovetoForm(Me)
    Call TopSetWindow(Me)
    
    AuthState(AUTH_STATUS_EXEC) = AUTH_NONE
    
End Sub
'----------------------------------------------------------------------------


Private Sub Form_Activate()
    
    Dim intResult       As Integer
    Dim intLevel        As Integer

    If AuthState(AUTH_STATUS_EXEC) = AUTH_NONE Then
        Me.Enabled = False
        'PassInÇÃêVÇµÇ¢ÉnÉìÉhÉãÇéÊìæÇ∑ÇÈÅB
        m_hPassIn = GetNewPassInHandle()
        'PassInÉtÉHÅ[ÉÄÇ÷ÇÃéQè∆ÇéÊìæÇ∑ÇÈÅB
        Set m_frmPassIn = GetPassInFormInstance(m_hPassIn)
        'îFèÿÉåÉxÉãÇÃéÊìæ
        intLevel% = GetFunctionPasswordLevel(DEFP_MY_PWFUNCNO1)
        'ÉpÉXÉèÅ[Éhì¸óÕÉ`ÉFÉbÉNÇçsÇ§
        intResult% = Password.PasswordCheck(m_hPassIn%, intLevel%)
        If intResult% = 0 Then
            If m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NONE Then
                m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NOW
            End If
        Else
            Call m_frmPassIn_AuthTerminate(PASS_AUTH_NG)
        End If
    End If
    
End Sub
'----------------------------------------------------------------------------

Private Sub InputText_KeyPress(KeyAscii As Integer)
    
    If KeyAscii% = &HD Then
        On Local Error Resume Next
        cmdExec(1).SetFocus
    Else
        If Len(InputText.Text) >= InputText.MaxLength - 1 Then
            KeyAscii% = 0
        End If
    End If

End Sub
'----------------------------------------------------------------------------

Private Sub LineCheckTimer_Timer()
    If g_clsSemiControl.Status_HostLine <> E_HostLineStatus.ehls_OnLine Then
        ' ÉIÉtÉâÉCÉìíÜÇ»ÇÃÇ≈Ç±ÇÃã@î\ÇÃégópã÷é~
        If NowEnableMode = 0 Then
            InputText.Enabled = False
            cmdExec(1).Enabled = False
            MsgLabel.ForeColor = RGB(255, 0, 0)
            MsgLabel.Caption = "Can Not Use This Function Now."
           
            
            
            
            
            
            NowEnableMode = 1
            
            
            
        End If
    Else
        ' égópâ¬î\
        If NowEnableMode <> 0 Then
            InputText.Enabled = True
            cmdExec(1).Enabled = True
            MsgLabel.ForeColor = RGB(0, 0, 0)
            MsgLabel.Caption = "Please Input Text (Max Length : 80)"
            NowEnableMode = 0
        End If
    End If
End Sub
'----------------------------------------------------------------------------
