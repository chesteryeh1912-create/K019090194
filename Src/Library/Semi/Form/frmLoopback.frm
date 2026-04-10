VERSION 5.00
Begin VB.Form frmLoopback 
   BorderStyle     =   3  '固定ﾀﾞｲｱﾛｸﾞ
   Caption         =   "LOOPBACK DIAGNOSTIC"
   ClientHeight    =   4740
   ClientLeft      =   690
   ClientTop       =   1785
   ClientWidth     =   11535
   ControlBox      =   0   'False
   Icon            =   "frmLoopback.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  'ﾕｰｻﾞｰ定義
   ScaleHeight     =   4740
   ScaleWidth      =   11535
   Tag             =   "TermSendForm"
   Begin VB.CommandButton cmdExec 
      Caption         =   "EXIT"
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   915
      Index           =   0
      Left            =   6030
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   3
      Top             =   3480
      Width           =   1335
   End
   Begin VB.CommandButton cmdExec 
      Caption         =   "SEND"
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   915
      Index           =   1
      Left            =   4470
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   2
      Top             =   3480
      Width           =   1335
   End
   Begin VB.TextBox InputText 
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   300
      MaxLength       =   128
      MultiLine       =   -1  'True
      TabIndex        =   1
      Top             =   2610
      Width           =   10920
   End
   Begin VB.Timer LineCheckTimer 
      Interval        =   1000
      Left            =   330
      Top             =   3720
   End
   Begin VB.Label lblSendText 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  '実線
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   300
      TabIndex        =   7
      Top             =   1530
      Width           =   10875
   End
   Begin VB.Label lblRecvText 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  '実線
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   300
      TabIndex        =   6
      Top             =   480
      Width           =   10875
   End
   Begin VB.Label lblSendMsg 
      BackStyle       =   0  '透明
      Caption         =   "Loop Back Text (HOST <- EQ)"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   330
      TabIndex        =   5
      Top             =   1260
      Width           =   10935
   End
   Begin VB.Label lblRecvMsg 
      BackStyle       =   0  '透明
      Caption         =   "Loop Back Text (HOST -> EQ)"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   330
      TabIndex        =   4
      Top             =   210
      Width           =   10935
   End
   Begin VB.Label MsgLabel 
      BackStyle       =   0  '透明
      Caption         =   "Please Input Loop Back Text (HOST <- EQ  Max Length : 128)"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   300
      TabIndex        =   0
      Top             =   2340
      Width           =   10935
   End
End
Attribute VB_Name = "frmLoopback"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ループバック診断操作画面
' ﾌｧｲﾙ正式名：frmLoopback.frm
' ﾌｧｲﾙの説明：ループバック診断内容の操作と表示機能を提供する画面
'
'                       FirstRev.   2009/04/23 By T.Tometsuka. 設計
'                       Rev 00      2009/04/23 By T.Tometsuka. ﾘﾘｰｽ
'
' ===========================================================================
'
' +--------------------------------------------------------------------+
' |                                                                    |
' | このソフトウェアの著作権は、セファテクノロジー株式会社にあります。 |
' | セファテクノロジー株式会社の書面による許諾を受けることなく、       |
' | 複写・転載・転用すること、複製する事、及び配布する事は禁止します。 |
' | このソフトウェアに搭載された機能・情報の使用による第三者の         |
' | 特許権・実用新案権・意匠権・著作権の侵害について、                 |
' | 弊社はその責任を負いません。                                       |
' | このソフトウェアに搭載された機能・内容は、特に理由を定める事や 、  |
' | 予告する事なく将来変更する場合があります。                         |
' |                                                                    |
' +--------------------------------------------------------------------+
'
Option Explicit

Private Const DEFP_MY_PWFUNCNO1     As Integer = 672

Private Const FUNC_LOGIN            As Integer = 0
Private Const FUNC_EXEC             As Integer = 1
Private Const FUNC_EDIT             As Integer = 2

Private Enum AuthStateConst
    AUTH_NONE = 0                           '未認証
    AUTH_NOW = 1                            '認証中
    AUTH_FINISHED = 2                       '認証済み
    AUTH_STATUS_EXEC = 0
    AUTH_STATUS_EDIT = 1
End Enum

Private WithEvents m_frmPassIn      As frmPasswordInput
Attribute m_frmPassIn.VB_VarHelpID = -1

Private m_hPassIn                   As Integer
Private m_intAuthState(0 To 1)      As Integer  '認証状態（0:まだ 1:認証中 2:認証済み)

Private NowEnableMode               As Integer
Private blnTopSetWinFlag            As Boolean

Private m_strCaption                As String   ' ｷｬﾌﾟｼｮﾝ
Private m_strMessage                As String   ' ﾒｯｾｰｼﾞ
Private m_intMaxLen                 As Integer  ' 入力文字数

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：AuthState
' 引   数：Long : ｲﾝﾃﾞｯｸｽ
' 出   力：AuthStateConst : 認証ステイタス
' ===========================================================================
Private Property Get AuthState(ByVal Index As Integer) As AuthStateConst

    AuthState = m_intAuthState%(Index)

End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：AuthState
' 引   数：Long : ｲﾝﾃﾞｯｸｽ
' 入   力：AuthStateConst : 認証ステイタス
' ===========================================================================
Private Property Let AuthState(ByVal Index As Integer, ByVal State As AuthStateConst)

    m_intAuthState(Index) = State

End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：cmdExec_Click
' 機  能：ﾎﾞﾀﾝ操作
' 引  数：既定値
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub cmdExec_Click(Index As Integer)
    
    Dim lngRet  As Long
    Dim strLine As String
    Dim pList   As New StringListClass
    
    
    Select Case Index
        Case 0
            Unload Me
        
        Case 1
            strLine = Trim(InputText.Text)
            If Len(strLine) <> 0 Then
                Me.lblRecvText.Caption = ""
                Me.lblSendText.Caption = ""
                Call pList.Clear
                Call pList.Add(strLine)
                lngRet = g_clsSemiControl.CreateStdSequence(E_SemiCtrlEVTID.escd_LoopBackFromEq, pList)
                If lngRet& < 0 Then
                    ' ｲﾍﾞﾝﾄ生成不可
                Else
                    InputText.Text = ""
                End If
            End If
            
    End Select
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Form_KeyDown
' 機  能：ﾌｫｰﾑでのｷｰ押しｲﾍﾞﾝﾄ
' 引  数：既定値
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)
    
    If KeyCode = vbKeyEscape Then
        Call cmdExec_Click(0)
    End If

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Form_Unload
' 機  能：ﾌｫｰﾑｱﾝﾛｰﾄﾞ処理
' 引  数：既定値
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_Unload(Cancel As Integer)

    NowEnableMode = 0
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：InputText_Click
' 機  能：ﾃｷｽﾄｸﾘｯｸ処理
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub InputText_Click()

    ' フォームがロードされているか調べる
    If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
    Call InPutKeyBoard(InputText, EnumSetting.INPUTFLAG_TXT, 128, , , True, Me)

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：m_frmPassIn_AuthTerminate
' 機  能：認証チェック
' 引  数：PasswordAuthResultConst : 結果値
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub m_frmPassIn_AuthTerminate(intResult As PasswordAuthResultConst)

    'ハンドルの開放
    Call Password.ReleasePassInHandle(m_hPassIn)
    Set m_frmPassIn = Nothing
    
    '入力の許可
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

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ShowLoopback
' 機  能：ﾙｰﾌﾟﾊﾞｯｸ画面を出す
' 引  数：String : 受信ﾃｷｽﾄ (送信側としての利用時はﾇﾙとしておく事)
'         String : 送信ﾃｷｽﾄ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ShowLoopback(Optional ByVal strText As String = " ", _
                        Optional ByVal strSend As String = " ", _
                        Optional frmOwner As Form = Nothing)
    
    Call Err.Clear
    On Error Resume Next
    
    If strText <> "" Then
        
        If 80 < Len(strText) Then
            Me.lblRecvText.Caption = Left(strText, 80) & vbCrLf & Mid(strText, 81, Len(strText) - 80)
        Else
            Me.lblRecvText.Caption = strText
        End If
    
    End If
    
    If strSend <> "" Then
        If 80 < Len(strSend) Then
            Me.lblSendText.Caption = Left(strSend, 80) & vbCrLf & Mid(strSend, 81, Len(strSend) - 80)
        Else
            Me.lblSendText.Caption = strSend
        End If
    End If
    
    ' 送信ﾎﾞﾀﾝ
    cmdExec(1).Picture = LoadPicture(ToolBerBmpData(eTBR_Execute).strFileName)
    cmdExec(1).ToolTipText = ToolBerBmpData(eTBR_Send).strText$
    cmdExec(1).Caption = ToolBerBmpData(eTBR_Send).strKey$
    
    ' やんぴﾎﾞﾀﾝ
    cmdExec(0).Picture = LoadPicture(ToolBerBmpData(eTBR_ExitSub).strFileName)
    cmdExec(0).ToolTipText = ToolBerBmpData(eTBR_ExitSub).strText$
    cmdExec(0).Caption = ToolBerBmpData(eTBR_ExitSub).strKey$
    
    Call CenterMovetoForm(Me)
    
    If Not (frmOwner Is Nothing) Then
        Call Me.Show(, frmOwner)
    Else
        Call Me.Show
    End If

    ' フォーム最前面表示
    Call TopSetWindow(Me)
    
    cmdExec(0).SetFocus

    On Error GoTo 0
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Form_Load
' 機  能：ﾌｫｰﾑﾛｰﾄﾞｲﾍﾞﾝﾄ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_Load()
    
    AuthState(AUTH_STATUS_EXEC) = AUTH_NONE
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Form_Activate
' 機  能：ﾌｫｰﾑ活性化ｲﾍﾞﾝﾄ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_Activate()
    
    Dim intResult       As Integer
    Dim intLevel        As Integer

    If AuthState(AUTH_STATUS_EXEC) = AUTH_NONE Then
        Me.Enabled = False
        'PassInの新しいハンドルを取得する。
        m_hPassIn = GetNewPassInHandle()
        'PassInフォームへの参照を取得する。
        Set m_frmPassIn = GetPassInFormInstance(m_hPassIn)
        '認証レベルの取得
        intLevel% = GetFunctionPasswordLevel(DEFP_MY_PWFUNCNO1)
        'パスワード入力チェックを行う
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

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：InputText_KeyPress
' 機  能：ﾃｷｽﾄのｷｰ入力ｲﾍﾞﾝﾄ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub InputText_KeyPress(KeyAscii As Integer)
    
    If KeyAscii% = &HD Then
        KeyAscii% = 0
    Else
        If Len(InputText.Text) >= InputText.MaxLength Then
            KeyAscii% = 0
        End If
    End If

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LineCheckTimer_Timer
' 機  能：たいまぁ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub LineCheckTimer_Timer()

    If g_clsSemiControl.Status_HostLine <> E_HostLineStatus.ehls_OnLine Then
        If NowEnableMode = 0 Then
            InputText.Enabled = False
            cmdExec(1).Enabled = False
            MsgLabel.ForeColor = RGB(255, 0, 0)
            MsgLabel.Caption = "Can Not Use This Function Now."
            NowEnableMode = 1
        End If
    Else
        If NowEnableMode <> 0 Then
            InputText.Enabled = True
            cmdExec(1).Enabled = True
            MsgLabel.ForeColor = RGB(0, 0, 0)
            MsgLabel.Caption = "Please Input Loop Back Text (HOST <- EQ  Max Length : 128)"
            NowEnableMode = 0
        End If
    End If

End Sub

