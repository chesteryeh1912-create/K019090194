VERSION 5.00
Begin VB.Form frmCarrierIDRecovery 
   BackColor       =   &H008080FF&
   BorderStyle     =   1  '????
   Caption         =   "CARRIER ID RECOVERY"
   ClientHeight    =   2445
   ClientLeft      =   2760
   ClientTop       =   2475
   ClientWidth     =   10095
   ControlBox      =   0   'False
   Icon            =   "frmCarrierIdRecovery.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '?????
   ScaleHeight     =   2445
   ScaleWidth      =   10095
   Tag             =   "CarrierIDRecovery"
   Begin VB.Timer timIDRecovery 
      Enabled         =   0   'False
      Left            =   1995
      Top             =   -60
   End
   Begin VB.Frame fraPortName 
      BackColor       =   &H008080FF&
      Caption         =   "PORT-1"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   14.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1575
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   9795
      Begin VB.TextBox txtRecoveryCarrierID 
         Alignment       =   2  '????
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   14.25
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Index           =   0
         Left            =   3120
         MaxLength       =   16
         TabIndex        =   6
         Text            =   "0123456789ABCDEF"
         Top             =   930
         Width           =   3570
      End
      Begin VB.CommandButton cmdCarrierIDRecoveryRetry 
         Caption         =   "RETRY"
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
         Left            =   9720
         Style           =   1  '????
         TabIndex        =   5
         Top             =   480
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton cmdCarrierIDRecoveryCancel 
         Caption         =   "CANCEL"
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
         Left            =   8295
         Style           =   1  '????
         TabIndex        =   4
         Top             =   480
         Width           =   1335
      End
      Begin VB.CommandButton cmdCarrierIDRecoveryOK 
         Caption         =   "OK"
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
         Left            =   6840
         Style           =   1  '????
         TabIndex        =   3
         Top             =   480
         Width           =   1335
      End
      Begin VB.Label lblRecoveryTitle 
         BackColor       =   &H00FFC0C0&
         BorderStyle     =   1  '????
         Caption         =   "Label1"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   14.25
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Index           =   0
         Left            =   240
         TabIndex        =   2
         Top             =   930
         Width           =   2955
      End
      Begin VB.Label lblMessage 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  '????
         Caption         =   "Label1"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   14.25
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   420
         Index           =   0
         Left            =   240
         TabIndex        =   1
         Top             =   495
         Width           =   6450
      End
   End
End
Attribute VB_Name = "frmCarrierIDRecovery"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'
'           [ Lot-ID Unmatching Recovery Form ]
'
'
'
'
'============================================================================
Option Explicit

' コマンドボタン処理
Private Sub cmdCarrierIDRecoveryCancel_Click(Index As Integer)
    Dim intPortNo           As Integer
    Dim intModeNo           As Integer

    ' コントロール配列番号をポート番号に変換
    intPortNo% = Index% + 1
    ptyCarrierIDRecoveryMode(intPortNo%) = LID_ERROR_CANCEL%
    Call SetCarrierIDRecoveryDispData(intPortNo%, False, "")
    
    ' オペレータ操作イベント報告
    Call SetHostEvent_OperatorCmd(E_OperatorCmd.Recovery_OP)
           
End Sub
'----------------------------------------------------------------------------

' コマンドボタン処理
Private Sub cmdCarrierIDRecoveryOK_Click(Index As Integer)
    Dim intPortNo           As Integer
    Dim strChgCarrierID     As String
        
    ' コントロール配列番号をポート番号に変換
    intPortNo% = Index% + 1
    strChgCarrierID$ = Trim$(txtRecoveryCarrierID(Index%).Text)
    
    If Len(strChgCarrierID$) > 0 Then
        ptyCarrierIDRecoveryMode(intPortNo%) = LID_ERROR_OK%
        Call SetCarrierIDRecoveryDispData(intPortNo%, False, strChgCarrierID$)
        Call Set_PortCarrierID(Index% + 1, strChgCarrierID$)
    End If
    
    ' オペレータ操作イベント報告
    Call SetHostEvent_OperatorCmd(E_OperatorCmd.Recovery_OP)
    
End Sub
'----------------------------------------------------------------------------

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    
    Call OperationKeyPanelService(KeyCode%, Shift%)

End Sub
'----------------------------------------------------------------------------

Private Sub Form_Load()
    
    ' フォームの初期化
    Call subInitForm
    
    Call subDispControl
    timIDRecovery.Interval = 2000
    timIDRecovery.Enabled = True
        
    Me.Enabled = True

    Call CenterMovetoForm(Me)
    Call TopSetWindow(Me)

End Sub
'----------------------------------------------------------------------------

Private Sub timIDRecovery_Timer()
    
    Call subDispControl

End Sub
'----------------------------------------------------------------------------

Private Sub txtCarrierIDRecovery_Change(Index As Integer)

    Dim intSelPoint         As Integer
    Dim intMax              As Integer
    Dim strData             As String
    Static sblnTxtChange(0 To DEF_IDREAD_COUNT_MAX% - 1)  As Boolean

    If sblnTxtChange(Index%) Then Exit Sub
    
    Err.Clear: On Local Error Resume Next

    sblnTxtChange(Index%) = True
    
    strData$ = txtRecoveryCarrierID(Index%).Text
    intSelPoint% = txtRecoveryCarrierID(Index%).SelStart
    
    txtRecoveryCarrierID(Index%).Text = Left$(strData$, intMax%)
    If intMax% >= intSelPoint% Then
        txtRecoveryCarrierID(Index%).SelStart = intSelPoint%
    Else
        txtRecoveryCarrierID(Index%).SelStart = intMax%
    End If
        
    sblnTxtChange(Index%) = False

End Sub
'----------------------------------------------------------------------------

' 表示を制御する
Public Sub subDispControl()

    Dim blnEnabled                  As Boolean
    Dim intPortNo                   As Integer
    Dim intPos                      As Integer
    Dim strChgCarrierID             As String

    For intPortNo% = 1 To g_typSystemParam.typWaferMax.intPortCount%
        
        ' 動作なしポートはDisableにしておく
        blnEnabled = False
        Call GetCarrierIDRecoveryDispData(intPortNo%, blnEnabled, strChgCarrierID$)
        
        fraPortName(intPortNo% - 1).Enabled = blnEnabled
        lblMessage(intPortNo% - 1).Enabled = blnEnabled
        lblRecoveryTitle(intPortNo% - 1).Enabled = blnEnabled
        cmdCarrierIDRecoveryOK(intPortNo% - 1).Enabled = blnEnabled
        cmdCarrierIDRecoveryCancel(intPortNo% - 1).Enabled = blnEnabled
        txtRecoveryCarrierID(intPortNo% - 1).Enabled = blnEnabled
        
    Next intPortNo%
    
End Sub
'----------------------------------------------------------------------------

' フォームの初期化
Private Sub subInitForm()

    Dim intCount        As Integer
    Dim intLoopCount    As Integer
    Dim intPrevCount    As Integer
    Dim intPortID       As Integer
    Dim intHeight       As Integer
    Dim intPosKind      As Integer
    Dim strTSID         As String
    Dim strChangeCarrierID  As String
    
    ' ?期化 (ポート?分)
    intCount% = g_typSystemParam.typWaferMax.intPortCount% - 1

    For intLoopCount% = 0 To intCount%
    
        ' ?期化
        intPrevCount% = intLoopCount% - 1
        
        ptyCarrierIDRecoveryMode(intLoopCount% + 1) = LID_ERROR_WAIT%
        intPosKind% = g_typSystemParam.typLoadPort(intLoopCount% + 1).intPosKind%
        
        ' Index0 のコ?ト?ー?以外を追加
        If 0 < intLoopCount% Then
            ' フ?ー?追加
            Load fraPortName(intLoopCount%)
            Call subAdjCtrlPos(fraPortName(intLoopCount%), fraPortName(intPrevCount%))
            fraPortName(intLoopCount%).Caption = Get_PortName(intPosKind%)
            
            ' タイト??ベ?追加 (ChangeID)
            Load lblRecoveryTitle(intLoopCount%)
            Call subAdjCtrlPos(lblRecoveryTitle(intLoopCount%), _
               lblRecoveryTitle(0), fraPortName(intLoopCount%))
            ' データ?ベ?追加
            Load lblMessage(intLoopCount%)
            Call subAdjCtrlPos(lblMessage(intLoopCount%), _
               lblMessage(0), fraPortName(intLoopCount%))
            lblMessage(intLoopCount%).ZOrder
            '
            ' IDテキストボックス追加 (Recovery Change)
            Load txtRecoveryCarrierID(intLoopCount%)
            Call subAdjCtrlPos(txtRecoveryCarrierID(intLoopCount%), _
               txtRecoveryCarrierID(0), fraPortName(intLoopCount%))
            txtRecoveryCarrierID(intLoopCount%).ZOrder
            '
            ' コマ?ドボタ?追加 (OK)
            Load cmdCarrierIDRecoveryOK(intLoopCount%)
            Call subAdjCtrlPos(cmdCarrierIDRecoveryOK(intLoopCount%), _
               cmdCarrierIDRecoveryOK(0), fraPortName(intLoopCount%))
            ' コマ?ドボタ?追加 (Cancel)
            Load cmdCarrierIDRecoveryCancel(intLoopCount%)
        Else
            ' フ?ー?の設定
            fraPortName(intLoopCount%).Caption = Get_PortName(intPosKind%)
            
            fraPortName(intLoopCount%).Top = 0
            '
            ' アイコ?とチップの追加 (コ?ト?ー?追加Load?に反映されるので?回のみ)
            ' コマ?ドボタ? (OK)
            cmdCarrierIDRecoveryOK(intLoopCount%).Picture = LoadPicture(ToolBerBmpData(eTBR_Ok).strFilename)
            cmdCarrierIDRecoveryOK(intLoopCount%).ToolTipText = ToolBerBmpData(eTBR_Ok).strText
            ' コマ?ドボタ? (Cancel)
            cmdCarrierIDRecoveryCancel(intLoopCount%).Picture = LoadPicture(ToolBerBmpData(eTBR_Cancel).strFilename)
            cmdCarrierIDRecoveryCancel(intLoopCount%).ToolTipText = ToolBerBmpData(eTBR_Cancel).strText
        End If

        '
        txtRecoveryCarrierID(intLoopCount%).Text = strChangeCarrierID$
        ' Ins. GEM300対? ===> Infineon向け８文?
        txtRecoveryCarrierID(intLoopCount%).MaxLength = 8
        ' <===
        
        '
        Me.Caption = DEF_OPLOG_LIDREC_NAME_ENG$
        '
        lblMessage(intLoopCount%).Caption = "Carrier ID Read NG"
        lblRecoveryTitle(intLoopCount%).Caption = "Change Carrier ID"
        cmdCarrierIDRecoveryOK(intLoopCount%).Caption = "OK"
        cmdCarrierIDRecoveryCancel(intLoopCount%).Caption = "CANCEL"
        
    Next intLoopCount%
    
    Me.Height = fraPortName(0).Height * (intCount + 1) + 450

End Sub
'----------------------------------------------------------------------------

' コントロール位置の修正モジュール (縦方向に並べるバージョン)
' 引数  ：ctrSetControl ：位置を修正させるコントロール
'       ：ctrRefControl ：位置修正時に参照するコントロール
'       ：ctrBaseControl：コンテナ変更時の移動先ベースコントロール
Private Sub subAdjCtrlPos(ByVal ctrSetControl As Control, _
                          ByVal ctrRefControl As Control, _
                 Optional ByVal ctrBaseControl As Control = Nothing)

    With ctrSetControl
        
        If ctrBaseControl Is Nothing Then
            ' コンテナを変更しない時
            .Top = ctrRefControl.Top + ctrRefControl.Height
        Else
            ' コンテナを変更する時
            Set .Container = ctrBaseControl
            .Top = ctrRefControl.Top
        End If
        .Left = ctrRefControl.Left
        .Visible = True
        
    End With

End Sub
' -----------------------------------------------------------------------

Public Sub subTextClear(ByVal intPortNo As Integer)

    lblMessage(intPortNo - 1).Caption = ""
    txtRecoveryCarrierID(intPortNo - 1).Text = ""

End Sub
' -----------------------------------------------------------------------

Private Sub txtRecoveryCarrierID_Click(Index As Integer)
    ' フォームがロードされているか調べる
    If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
    Call InPutKeyBoard(txtRecoveryCarrierID(Index), INPUTFLAG_TXT, txtRecoveryCarrierID(Index%).MaxLength&, , , True, Me)

End Sub
