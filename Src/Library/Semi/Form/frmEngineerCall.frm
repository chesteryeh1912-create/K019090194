VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmEngineerCall 
   BorderStyle     =   1  '固定(実線)
   Caption         =   "Engineer Call"
   ClientHeight    =   5880
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9900
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "ＭＳ ゴシック"
      Size            =   9
      Charset         =   128
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmEngineerCall.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5880
   ScaleWidth      =   9900
   StartUpPosition =   3  'Windows の既定値
   Tag             =   "EngineerCallForm"
   Begin VB.Timer LineCheckTimer 
      Interval        =   1000
      Left            =   0
      Top             =   1320
   End
   Begin VB.Frame fraName 
      Caption         =   "Process Operator Call"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   15.75
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2175
      Index           =   1
      Left            =   120
      TabIndex        =   5
      Top             =   3600
      Width           =   9615
      Begin VB.TextBox txtAlarmText 
         BackColor       =   &H0080C0FF&
         BeginProperty Font 
            Name            =   "ＭＳ ゴシック"
            Size            =   15.75
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         IMEMode         =   2  'ｵﾌ
         Index           =   1
         Left            =   120
         MaxLength       =   50
         TabIndex        =   8
         Text            =   "12345678901234567890123456789012345678901234567890"
         Top             =   480
         Width           =   9315
      End
      Begin VB.CommandButton cmdSave 
         BackColor       =   &H0080C0FF&
         Caption         =   "Save"
         BeginProperty Font 
            Name            =   "ＭＳ ゴシック"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   915
         Index           =   1
         Left            =   600
         Picture         =   "frmEngineerCall.frx":08CA
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   7
         Top             =   1080
         Width           =   1335
      End
      Begin VB.CommandButton cmdBTN 
         BackColor       =   &H0080C0FF&
         Caption         =   "Send"
         BeginProperty Font 
            Name            =   "ＭＳ ゴシック"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   915
         Index           =   1
         Left            =   7560
         Picture         =   "frmEngineerCall.frx":110C
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   6
         Top             =   1080
         Width           =   1335
      End
   End
   Begin VB.Frame fraName 
      Caption         =   "Equipment Operator Call"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   15.75
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2175
      Index           =   0
      Left            =   120
      TabIndex        =   1
      Top             =   1320
      Width           =   9615
      Begin VB.CommandButton cmdBTN 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Send"
         BeginProperty Font 
            Name            =   "ＭＳ ゴシック"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   915
         Index           =   0
         Left            =   7560
         Picture         =   "frmEngineerCall.frx":194E
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   4
         Top             =   1080
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Save"
         BeginProperty Font 
            Name            =   "ＭＳ ゴシック"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   915
         Index           =   0
         Left            =   600
         Picture         =   "frmEngineerCall.frx":2190
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   3
         Top             =   1080
         Width           =   1335
      End
      Begin VB.TextBox txtAlarmText 
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "ＭＳ ゴシック"
            Size            =   15.75
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         IMEMode         =   2  'ｵﾌ
         Index           =   0
         Left            =   120
         MaxLength       =   50
         TabIndex        =   2
         Text            =   "12345678901234567890123456789012345678901234567890"
         Top             =   480
         Width           =   9315
      End
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  '上揃え
      Height          =   630
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9900
      _ExtentX        =   17463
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
   Begin VB.Label MsgLabel 
      BackStyle       =   0  '透明
      Caption         =   "Please Send Operator Call. (Max Length : 50)"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   9
      Top             =   960
      Width           =   6735
   End
End
Attribute VB_Name = "frmEngineerCall"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ウェハー剥離装置
'
'           [ Engineer Call Form ]
'
'
'============================================================================
'----------------------------------------------------------------------------
Option Explicit

Private Const MDEF_EDIT_MODE_COLOR          As Long = &H80FFFF
Private Const MDEF_NORMAL_MODE_COLOR        As Long = &H80FF80
Private Const DEFP_MY_PWFUNCNO1             As Integer = 691    ' Operator Call機能の起動

Private Enum enumCommandNo                          ' コマンドボタン
    eSeparator1 = 1&
    eExitSub
    eSeparator2
    eEdit
    eCancel
End Enum

Private WithEvents m_frmPassIn              As frmPasswordInput ' パスワード入力フォームへの参照
Attribute m_frmPassIn.VB_VarHelpID = -1
Private m_intAuthState(0 To 2)              As Integer          ' 認証状態（0:まだ 1:認証中 2:認証済み)
Private m_hPassIn                           As Integer
Private nPasswordFlag                       As Integer
Private intLevel                            As Integer
Private intResult                           As Integer
Private NowEnableMode                       As Integer
' --------------------------------------------------------------------------------------

' ボタン押下時にメッセージを送信する
Private Sub cmdBTN_Click(Index As Integer)

    ' オペレータコールアラームを送信する
    Call subEngCallMsgSend(CLng(Index%))

End Sub
' -----------------------------------------------------------------

' ボタン押下時に編集データを保存する
Private Sub CMDSave_Click(Index As Integer)

    Dim intRet      As Integer

    ' テキストの内容を保存する
    intRet% = fncPutEngineerCallData(CLng(Index%), txtAlarmText(Index%).Text)

    If intRet <> 0 Then
        ' 保存エラーの場合はボタンの色絵を変更する
        CMDSave(Index%).BackColor = vbRed
    End If

End Sub
' -----------------------------------------------------------------

Private Sub Form_Activate()

    ' Password Input
    If m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NONE Then
        Me.Enabled = False

        'PassInの新しいハンドルを取得する。
        m_hPassIn = GetNewPassInHandle()
        'PassInフォームへの参照を取得する。
        Set m_frmPassIn = GetPassInFormInstance(m_hPassIn)
        '認証レベルの取得
        intLevel% = GetFunctionPasswordLevel(DEFP_MY_PWFUNCNO1)
        'パスワード入力チェックを行う
        intResult% = Password.PasswordCheck%(m_hPassIn%, intLevel%, , , , Me)
        If intResult% = 0 Then
            If m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NONE Then    ' 認証中に
                m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NOW
            End If
        Else
            Call m_frmPassIn_AuthTerminate(PASS_AUTH_NG)
        End If
    End If

End Sub
' -----------------------------------------------------------------

' 認証完了処理
Private Sub m_frmPassIn_AuthTerminate(intResult As PasswordAuthResultConst)

    Set m_frmPassIn = Nothing

    Select Case intResult
        Case PASS_AUTH_NG
            ' 認証失敗
            m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NONE
            Call subExitForm
            Exit Sub
        Case PASS_AUTH_OK, PASS_AUTH_SUPERUSER
            ' 認証完了フラグセット
            m_intAuthState(AUTH_STATUS_EXEC) = AUTH_FINISHED
            nPasswordFlag% = 1
            Me.Enabled = True
            Me.SetFocus
    End Select

End Sub
' ------------------------------------------------------------------

' フォームを終了する
Private Sub subExitForm()

    Unload Me

End Sub
' ------------------------------------------------------------------

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = vbKeyEscape Then
        ' ESCキーを押すとフォームを閉じる

        ' 終了処理
       Unload Me

    End If

End Sub
' -----------------------------------------------------------------

Private Sub Form_Load()

    ' ツールバーのボタン割り当て
    Dim intLp1              As Integer
    Dim lngArrayIndex()     As Long
    Dim strArrayTag()       As String

    ReDim lngArrayIndex&(4)
    ReDim strArrayTag$(4)

    lngArrayIndex&(0) = eTBR_Separator
    lngArrayIndex&(1) = eTBR_ExitSub
    lngArrayIndex&(2) = eTBR_Separator
    lngArrayIndex&(3) = eTBR_Edit
    lngArrayIndex&(4) = eTBR_Cancel

    ' ツールバー初期化
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&(), strArrayTag$())

    ' ボタン処理
    Call subButtonEnable(tlbMenu, eExitSub, eEdit)

    ' テキストの内容を取得する
    Call subGetEnginnerCallData

    ' テキストボックスの初期化
    For intLp1% = eEquipmentCall& To eProcessCall&
        With txtAlarmText(intLp1%)
            ' 初期化
            .Text = vbNullString$
            .MaxLength = C_MSG_TEXTLEN&
            .Text = ptyEngCallText(intLp1%)
            .BackColor = cmdBTN(intLp1%).BackColor
            .Enabled = False
        End With
        CMDSave(intLp1%).Enabled = False
    Next intLp1%

    Call SendButtonEnableChange
    Call CenterMovetoForm(Me)       ' Formを画面中央に表示

End Sub
' ------------------------------------------------------------------

Private Sub LineCheckTimer_Timer()
    '
    Call SendButtonEnableChange
    '
End Sub
' ------------------------------------------------------------------

Private Sub SendButtonEnableChange()

    Dim enmOpe              As E_SessionOperateStatus
    Dim enmLine             As E_HostLineStatus
    '
    If Not (g_clsSemiControl.SessionCtrl Is Nothing) Then

        enmOpe = g_clsSemiControl.SessionCtrl.Status_Operate
        enmLine = g_clsSemiControl.Status_HostLine

        If E_SessionOperateStatus.esm_Start = enmOpe Then
            If enmLine <> E_HostLineStatus.ehls_OnLine Then
    
                ' オフライン中なのでこの機能の使用禁止
                cmdBTN(0).Enabled = False
                cmdBTN(1).Enabled = False
                MsgLabel.ForeColor = RGB&(255, 0, 0)
                MsgLabel.Caption$ = "Can Not Use This Operator Call Send Now."
            Else
                ' 使用可能
                If NowEnableMode% = 2 Then
                    cmdBTN(0).Enabled = False
                    cmdBTN(1).Enabled = False
                Else
                    cmdBTN(0).Enabled = True
                    cmdBTN(1).Enabled = True
                    MsgLabel.ForeColor = RGB&(0, 0, 0)
                    MsgLabel.Caption$ = "Please Send Operator Call. (Max Length : 80)"
                End If
            End If
        Else
            ' オフライン中なのでこの機能の使用禁止
            cmdBTN(0).Enabled = False
            cmdBTN(1).Enabled = False
            MsgLabel.ForeColor = RGB&(255, 0, 0)
            MsgLabel.Caption$ = "Can Not Use This Operator Call Send Now."
        End If
    End If
    '

End Sub

' メニュー
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

    Dim intLp1      As Integer

    Select Case Button.Tag

        Case eTBR_Edit
            ' 編集開始
            For intLp1% = eEquipmentCall& To eProcessCall&
                With txtAlarmText(intLp1%)
                    .Enabled = True
                    .BackColor = MDEF_EDIT_MODE_COLOR&
                End With

                CMDSave(intLp1%).Enabled = True

                cmdBTN(intLp1%).Enabled = False
                ' ボタン処理
                Call subButtonEnable(tlbMenu, eExitSub, eCancel)
            Next intLp1%

            NowEnableMode% = 2
            Call SendButtonEnableChange

        Case eTBR_Cancel
            ' 編集終了
            For intLp1% = eEquipmentCall& To eProcessCall&
                With txtAlarmText(intLp1%)
                    .Enabled = False
                    .BackColor = cmdBTN(intLp1%).BackColor
                    .Text = ptyEngCallText(intLp1%)
                End With
                CMDSave(intLp1%).Enabled = False
                cmdBTN(intLp1%).Enabled = True

                ' ボタン処理
                Call subButtonEnable(tlbMenu, eExitSub, eEdit)
            Next intLp1%

            NowEnableMode% = 1
            Call SendButtonEnableChange

        Case eTBR_ExitSub

            ' 終了処理
            Unload Me

    End Select

End Sub
' ------------------------------------------------------------------

Private Sub Form_Unload(Cancel As Integer)

    NowEnableMode% = 0

End Sub
' ------------------------------------------------------------------

Private Sub txtAlarmText_Click(Index As Integer)

    ' フォームがロードされているか調べる
    If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
    Call InPutKeyBoard(txtAlarmText(Index), INPUTFLAG_TXT, txtAlarmText(Index).MaxLength&, , , True, Me)

End Sub
