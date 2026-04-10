VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmInputCarrierID 
   BorderStyle     =   3  '????????
   Caption         =   "INPUT CARRIER ID"
   ClientHeight    =   2655
   ClientLeft      =   4770
   ClientTop       =   3840
   ClientWidth     =   6915
   ControlBox      =   0   'False
   Icon            =   "frmInputCarrierID.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  '?????
   ScaleHeight     =   2655
   ScaleWidth      =   6915
   Tag             =   "InputCarrierIDForm"
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  '??????
      Height          =   630
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   6915
      _ExtentX        =   12197
      _ExtentY        =   1111
      ButtonWidth     =   609
      ButtonHeight    =   953
      Appearance      =   1
      _Version        =   393216
      Begin VB.Timer timDisp 
         Left            =   4800
         Top             =   120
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
   Begin VB.Frame fraCarrierID 
      Caption         =   "Port-1"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   14.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1455
      Index           =   0
      Left            =   120
      TabIndex        =   1
      Top             =   840
      Width           =   6510
      Begin VB.CommandButton cmdLoadIn 
         Caption         =   "EXECUTE"
         DownPicture     =   "frmInputCarrierID.frx":08CA
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Index           =   0
         Left            =   105
         Picture         =   "frmInputCarrierID.frx":110C
         Style           =   1  '????
         TabIndex        =   6
         Top             =   300
         Width           =   1215
      End
      Begin VB.TextBox txtCarrierID 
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
         Index           =   0
         Left            =   3315
         MaxLength       =   16
         TabIndex        =   5
         Text            =   "1234567890123456"
         Top             =   840
         Width           =   3015
      End
      Begin Threed.SSCommand cmdLoadExit 
         Height          =   915
         Index           =   0
         Left            =   7725
         TabIndex        =   3
         Top             =   375
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "EXIT"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "frmInputCarrierID.frx":194E
      End
      Begin VB.Label lblCarrierIDName 
         Alignment       =   2  '????
         BorderStyle     =   1  '????
         Caption         =   "CarrierID"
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
         Index           =   0
         Left            =   1755
         TabIndex        =   4
         Top             =   840
         Width           =   1590
      End
      Begin VB.Label LblInformation 
         Alignment       =   2  '????
         Caption         =   "Please Input CarrierID for New Lot"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   12
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   0
         Left            =   1680
         TabIndex        =   2
         Top             =   360
         Width           =   4800
      End
   End
End
Attribute VB_Name = "frmInputCarrierID"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'
'           [ CarrierID Input Form]
'
'
'
'============================================================================
Option Explicit

Private Const DEFP_MY_PWFUNCNO1 As Integer = 161    ' ダミーロードイン実行の機能番号

Private Enum enumCommandNo                          ' コマンドボタン
    eSeparator1 = 1&
    eExitSub
    eSeparator2
    eOK
End Enum

Private m_NowCurrentPort        As Integer          ' 選択中 モード
Private m_blnError(0 To DEF_IDREAD_COUNT_MAX%)      As Boolean
Private m_blnEnabled(0 To DEF_IDREAD_COUNT_MAX%)    As Boolean
Private m_Opal                                      As OpalClass
' -----------------------------------------------------------------------

Private Sub cmdLoadIn_Click(Index As Integer)

    Dim blnIdAuto(1 To DEF_IDREAD_COUNT_MAX%)   As Boolean
    Dim intRet          As Integer
    Dim intLevel        As Integer
    Dim intResult       As Integer
    Dim Lp1             As Integer
    Dim intCount        As Integer
    Dim blnHide         As Boolean
    Dim strCarrierID    As String
    Dim strError        As String
    Dim strRet          As String
    Dim pOpal           As OpalClass
    
    Set m_Opal = New OpalClass
    
    ' 押されたポート番号を保存
    m_NowCurrentPort = Index%
    
    ' 入力が無い場合は受け付けない
    If m_blnError(Index%) Or Len(Trim$(txtCarrierID(Index%).Text$)) = 0 Then
    
    Else
        strCarrierID$ = txtCarrierID(Index%).Text
        
        ' 入力した文字列が有効かどうか判定する
        If m_Opal.CheckFileNameSingleString(strCarrierID$) = 0 Then
                
            ' 入力したキャリアIDが使用されていないかどうか判定する
            If Not IsUsed_CarrierID(Index% + 1, strCarrierID$) Then
            
                Call Set_PortCarrierID(Index% + 1, strCarrierID$)
                
                If IsOnlineRemoteState() Then
                    ' Wating For Hostへ移行する
                    Call Set_CarrierIDStatus(Index% + 1, E_CarrierIDStatus.WaitingForHost)
                Else
                    ' ID Verification OKへ移行する
                    Call Set_CarrierIDStatus(Index% + 1, E_CarrierIDStatus.ID_VerificationOK)
                End If
                
                Call timDisp_Timer
                
                ' 入力待ちのポートがなければ画面を消す
                blnHide = True
                intCount% = g_typSystemParam.typWaferMax.intPortCount%
                For Lp1 = 0 To intCount% - 1
                
                    If Index% <> Lp1 Then
                        If m_blnEnabled(Lp1%) Then
                            blnHide = False
                        End If
                    End If
                    
                Next Lp1%
                
                ' 画面を消去する
                If blnHide Then
                    Unload Me
                End If
                                
            ' 既に使用中の文字列
            Else

                    strRet$ = "Input ID Now using other Lot."
                LblInformation(Index%).Caption = strRet$
                
            End If
        
        ' 入力文字異常
        Else

                strRet$ = "Input ID Character error."
            LblInformation(Index%).Caption = strRet$
        End If
        
    End If
    
    Set m_Opal = Nothing

End Sub
' -----------------------------------------------------------------------

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    
    Call OperationKeyPanelService(KeyCode%, Shift%)
    
    If KeyCode = vbKeyEscape Then
        Unload Me
    End If
    
End Sub
' -----------------------------------------------------------------------

Private Sub Form_Load()
    
    ' ツールバーのボタン割り当て
    Dim lngTBArrayIndex()     As Long
    Dim strTBArrayTag()       As String
    
    ' ツールバーのボタン割り当て
    ReDim lngTBArrayIndex&(1)
    ReDim strTBArrayTag$(1)

    lngTBArrayIndex&(0) = eTBR_Separator
    lngTBArrayIndex&(1) = eTBR_ExitSub
    
    ' ツールバー初期化
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngTBArrayIndex&, strTBArrayTag$)

    ' フォームの初期化
    Call subInitForm
    
    Set m_Opal = New OpalClass
    
    ' ツールバーのボタン割り当て
    If SYS_TOUCH_PANEL_ENABLED Then
        Call subChangeVisibleMenu(False)
    End If

    ' 画面表示チェック
    Call timDisp_Timer
    timDisp.Interval = 2000
    timDisp.Enabled = True
        
    ' Formのｾﾝﾀｰ移動
    Call CenterMovetoForm(Me)
    ' TopSet
    Call TopSetWindow(Me)
    
End Sub
' -----------------------------------------------------------------------

' フォームの初期化
Private Sub subInitForm()

    Dim intCount        As Integer
    Dim Lp1             As Integer
    Dim intPrevCount    As Integer
    Dim intPosKind      As Integer
    Dim strTSID         As String
    
    ' 初期化
    intCount% = g_typSystemParam.typWaferMax.intPortCount% - 1

    For Lp1% = 1 To intCount%
        
        intPrevCount% = Lp1% - 1
        
        ' フレーム追加
        Load fraCarrierID(Lp1%)
        Call subAdjCtrlPos(fraCarrierID(Lp1%), fraCarrierID(Lp1% - 1))
        
        ' コマンドボタン追加
        Load cmdLoadIn(Lp1%)
        Call subAdjCtrlPos(cmdLoadIn(Lp1%), cmdLoadIn(0), fraCarrierID(Lp1%))
        ' コマンドボタン追加
        Load cmdLoadExit(Lp1%)
        Call subAdjCtrlPos(cmdLoadExit(Lp1%), cmdLoadExit(0), fraCarrierID(Lp1%))
        
        ' タイトルラベル追加
        Load LblInformation(Lp1%)
        Call subAdjCtrlPos(LblInformation(Lp1%), LblInformation(0), fraCarrierID(Lp1%))
        ' IDラベル追加
        Load lblCarrierIDName(Lp1%)
        Call subAdjCtrlPos(lblCarrierIDName(Lp1%), lblCarrierIDName(0), fraCarrierID(Lp1%))
        
        ' IDテキストボックス追加
        Load txtCarrierID(Lp1%)
        Call subAdjCtrlPos(txtCarrierID(Lp1%), txtCarrierID(0), fraCarrierID(Lp1%))
        
        ' Ins. GEM300対応 ===> Infineon向け文字 ８文字
        txtCarrierID(intPrevCount%).MaxLength = 8
        ' <===

    Next Lp1%
    
    ' フォームサイズをフレーム分 + タイトルバー分に調整
    If SYS_TOUCH_PANEL_ENABLED Then
        Me.Height = fraCarrierID(0).Height * (intCount + 1) + 1320
    Else
        Me.Height = fraCarrierID(0).Height * (intCount + 1) + 1770
    End If
    
    intCount% = g_typSystemParam.typWaferMax.intPortCount%
    For Lp1% = 1 To intCount%
        intPosKind% = g_typSystemParam.typLoadPort(Lp1%).intPosKind%
        fraCarrierID(Lp1% - 1).Caption = Get_PortName(intPosKind%)
        txtCarrierID(Lp1% - 1).Text = ""
        Call ItemEnable(Lp1%, False)
    Next Lp1%
    
End Sub
' -----------------------------------------------------------------------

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

Private Sub Form_Unload(Cancel As Integer)

    Set m_Opal = Nothing

End Sub

Private Sub timDisp_Timer()

    Dim intLp1              As Integer
    Dim lngLdRfidUse        As Long
    Dim lngLdMoveInComplete As Long
    Dim blnEnabled          As Boolean
    Dim strRet              As String
    Dim strCarrierID        As String
    
    For intLp1% = 1 To g_typSystemParam.typWaferMax.intPortCount%
        
        If (Get_RFIDState(intLp1%) = E_RFIDState.Unuse) And Get_PortCarrierOn(intLp1%) And (IsCarrierIDNoState(intLp1%)) Then
            blnEnabled = True   ' 使用可能
        Else
            blnEnabled = False  ' 使用不可
        End If
        
        If blnEnabled <> m_blnEnabled(intLp1% - 1) Then
                
            Call ItemEnable(intLp1%, blnEnabled)
            
            ' RFID Use
            If Get_RFIDState(intLp1%) = E_RFIDState.Use Then

                strRet$ = "ID Auto Read Mode Now"
                LblInformation(intLp1% - 1).Caption = strRet$
                
            ElseIf Get_PortCarrierOff(intLp1%) Then

                strRet$ = "Carrier Nothing Now"
                LblInformation(intLp1% - 1).Caption = strRet$
                                
            ElseIf Get_PortCarrierOn(intLp1%) And blnEnabled Then

                strRet$ = "Please Input CarrierID for New Lot"
                LblInformation(intLp1% - 1).Caption = strRet$
                
            End If

        End If
        
        If Not blnEnabled Then
            strCarrierID$ = Get_PortCarrierID(intLp1%)

            If txtCarrierID(intLp1% - 1).Tag <> strCarrierID$ Then
                txtCarrierID(intLp1% - 1).Text = strCarrierID$
                txtCarrierID(intLp1% - 1).Tag = strCarrierID$
            End If
        End If
        
    Next intLp1%
        
End Sub
' -----------------------------------------------------------------------

Private Sub ItemEnable(ByVal intIndex As Integer, ByVal blnEnabled As Boolean)

    m_blnEnabled(intIndex% - 1) = blnEnabled
    
    fraCarrierID(intIndex% - 1).Enabled = blnEnabled
    cmdLoadIn(intIndex% - 1).Enabled = blnEnabled
    cmdLoadExit(intIndex% - 1).Enabled = blnEnabled
    txtCarrierID(intIndex% - 1).Enabled = blnEnabled
    lblCarrierIDName(intIndex% - 1).Enabled = blnEnabled
    LblInformation(intIndex% - 1).Enabled = blnEnabled
            
End Sub

Private Sub txtCarrierID_Change(Index As Integer)
    Dim strRet      As String
    
        strRet$ = "Please Input CarrierID for New Lot"
    LblInformation(Index%).Caption = strRet$
        
End Sub

Private Sub txtCarrierID_Click(Index As Integer)
    
    ' フォームがロードされているか調べる
    If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
    Call InPutKeyBoard(txtCarrierID(Index), INPUTFLAG_TXT, txtCarrierID(Index%).MaxLength&, , , True, Me)

End Sub
' --------------------------------------------------------------

Public Property Let ptySetErrorDisplay(ByVal Index As Integer, ByVal strError As String)

    LblInformation(Index% - 1).ForeColor = RGB(255, 0, 0)
    LblInformation(Index% - 1).Caption = strError$
    txtCarrierID(Index% - 1).Enabled = False
        cmdLoadIn(Index% - 1).Caption = "OK"
    m_blnError(Index% - 1) = True

End Property
' -----------------------------------------------------------------------

' メニューの表示切替
Private Sub subChangeVisibleMenu(ByVal blnVisible As Boolean)

    Dim intLp1          As Integer
    
    ' コマンドボタンの表示設定
    tlbMenu.Visible = Not blnVisible
    
    For intLp1% = 1 To g_typSystemParam.typWaferMax.intPortCount%
    
        ' ＯＫ(OK)
        cmdLoadIn(intLp1% - 1).Picture = LoadPicture(ToolBerBmpData(eTBR_Execute).strFilename)
        cmdLoadIn(intLp1% - 1).ToolTipText = ToolBerBmpData(eTBR_Execute).strText
        ' キャンセル(Cancel)
        cmdLoadExit(intLp1% - 1).Picture = LoadPicture(ToolBerBmpData(eTBR_ExitSub).strFilename)
        cmdLoadExit(intLp1% - 1).ToolTipText = ToolBerBmpData(eTBR_ExitSub).strText
    
        If blnVisible Then
            LblInformation(intLp1% - 1).Top = LblInformation(intLp1% - 1).Top - 840
            lblCarrierIDName(intLp1% - 1).Top = lblCarrierIDName(intLp1% - 1).Top - 840
            txtCarrierID(intLp1% - 1).Top = txtCarrierID(intLp1% - 1).Top - 840
            cmdLoadIn(intLp1% - 1).Top = cmdLoadIn(intLp1% - 1).Top - 840
            cmdLoadExit(intLp1% - 1).Top = cmdLoadExit(intLp1% - 1).Top - 840
            fraCarrierID(intLp1% - 1).Top = fraCarrierID(intLp1% - 1).Top - 840
        End If
    
    Next intLp1%
    
    If blnVisible Then
        Me.Height = Me.Height - 1620
    End If

End Sub
' -----------------------------------------------------------------------

' ツールバーのボタン割り当て
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

    Select Case Button.Tag
        Case eTBR_ExitSub                   ' キャンセル(Cancel)
            ' フォームを閉じる
            Unload Me
        Case eTBR_Ok                        ' ＯＫ(OK)
    End Select

End Sub
' -----------------------------------------------------------------------

' キャリアIDが使用中かどうか判定する
Private Function IsUsed_CarrierID(ByVal intIndex As Integer, ByVal strCarreirID As String) As Boolean
    Dim intPortMax      As Integer
    Dim Lp1             As Integer
    Dim blnRet          As Boolean

    blnRet = False
    
    intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
    
    For Lp1% = 1 To intPortMax%
        
        ' キャリアIDが使用中かどうか判定する
        If intIndex <> Lp1% Then
            If strCarreirID <> "" And strCarreirID = Get_PortCarrierID(Lp1%) Then
                ' 既にID使用中
                blnRet = True
                Exit For
            End If
        End If
    
    Next Lp1%
    
    IsUsed_CarrierID = blnRet

End Function

' 入力待ち状態のポートがあるかどうか判定する
Public Function IsFormInputWait() As Boolean
    Dim blnRet      As Boolean
    Dim Lp1         As Integer
    Dim intMax      As Integer
    
    blnRet = False
    intMax = g_typSystemParam.typWaferMax.intPortCount%
    For Lp1 = 0 To intMax - 1
    
        If m_blnEnabled(Lp1%) Then
            ' ID入力待ちのポートがある
            blnRet = True
            Exit For
        End If
        
    Next Lp1%
    
    IsFormInputWait = blnRet

End Function
