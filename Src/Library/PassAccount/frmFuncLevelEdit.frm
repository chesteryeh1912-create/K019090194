VERSION 5.00
Object = "{D76D7130-4A96-11D3-BD95-D296DC2DD072}#1.0#0"; "Vsflex7D.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmFuncLevelEdit 
   BorderStyle     =   1  '固定(実線)
   Caption         =   "FUNCTION PASSWORD LEVEL EDIT"
   ClientHeight    =   6660
   ClientLeft      =   1680
   ClientTop       =   2205
   ClientWidth     =   12255
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "ＭＳ Ｐゴシック"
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
   PaletteMode     =   2  'ﾕｰｻﾞｰ定義
   ScaleHeight     =   6660
   ScaleWidth      =   12255
   ShowInTaskbar   =   0   'False
   Tag             =   "FuncLevelEditForm"
   Visible         =   0   'False
   Begin Threed.SSPanel pnlStatus 
      Align           =   2  '下揃え
      Height          =   495
      Left            =   0
      TabIndex        =   0
      Top             =   6165
      Width           =   12255
      _Version        =   65536
      _ExtentX        =   21616
      _ExtentY        =   873
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "ＭＳ Ｐゴシック"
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
   Begin VB.CommandButton cmdScroll 
      Caption         =   "∨"
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   20.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Index           =   1
      Left            =   11560
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   9
      Top             =   5520
      Width           =   555
   End
   Begin VB.CommandButton cmdScroll 
      Caption         =   "∧"
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   20.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Index           =   0
      Left            =   11560
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   8
      Top             =   900
      Width           =   555
   End
   Begin VB.VScrollBar ListScroll 
      Height          =   4585
      Left            =   11560
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   1200
      Width           =   555
   End
   Begin VB.ComboBox cboPasswordList 
      BackColor       =   &H0080FF80&
      Height          =   360
      Left            =   0
      Style           =   2  'ﾄﾞﾛｯﾌﾟﾀﾞｳﾝ ﾘｽﾄ
      TabIndex        =   1
      Top             =   0
      Visible         =   0   'False
      Width           =   615
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  '上揃え
      Height          =   630
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   12255
      _ExtentX        =   21616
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
      Width           =   11685
      _Version        =   65536
      _ExtentX        =   20611
      _ExtentY        =   1085
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "ＭＳ Ｐゴシック"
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
   Begin VSFlex7DAOCtl.VSFlexGrid fgrdFuncLevel7 
      Height          =   5175
      Left            =   120
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   900
      Width           =   11715
      _cx             =   20664
      _cy             =   9128
      _ConvInfo       =   1
      Appearance      =   1
      BorderStyle     =   1
      Enabled         =   -1  'True
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "ＭＳ Ｐゴシック"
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
      HighLight       =   0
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
      ShowComboButton =   1
      WordWrap        =   0   'False
      TextStyle       =   0
      TextStyleFixed  =   0
      OleDragMode     =   0
      OleDropMode     =   0
      DataMode        =   0
      VirtualData     =   0   'False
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
         IMEMode         =   2  'ｵﾌ
         Left            =   0
         TabIndex        =   11
         Top             =   0
         Visible         =   0   'False
         Width           =   735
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
Attribute VB_Name = "frmFuncLevelEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ウェハー剥離装置
'
'           [ frmFuncLevelEdit ]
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
'=======================================================================
'       Const
'=======================================================================
Private Const DEFP_FUNCNO_COL               As Integer = 1
Private Const DEFP_FUNCNAME_COL             As Integer = 2
Private Const DEFP_FUNCLEVEL_COL            As Integer = 3
Private Const DEFP_FUNCLEVEL_NO_COL         As Integer = 4
Private Const DEFP_FUNCSAVE_LINENO_COL      As Integer = 5
Private Const DEFP_FUNCLIST_ROWS            As Integer = 11
Private Const DEFP_FUNCLIST_COLS            As Integer = 5

Private Const BTN_EXIT                      As Integer = 0
Private Const BTN_SAVE                      As Integer = 1
Private Const BTN_UNDO                      As Integer = 2
Private Const MNU_EDIT_SAVE                 As Integer = 0
Private Const MNU_EDIT_UNDO                 As Integer = 1
Private Const MNU_EDIT_EXIT                 As Integer = 3

' *** Password認証用
Private Const DEFP_MY_PWFUNCNO1             As Integer = 31

Private Type FuncLevelType
    intFuncNo       As Integer
    strFuncNameJ    As String
    strFuncNameE    As String
    intLevel        As Integer
    fEnabled        As Boolean
End Type
'
'=======================================================================
'       変数宣言
'=======================================================================
Private WithEvents m_frmPassIn  As frmPasswordInput
Attribute m_frmPassIn.VB_VarHelpID = -1

Private intProcessFlag          As Integer
Private intTextWidth            As Integer              ' 1Char幅
Private intTextHeight           As Integer              ' 1Char高さ

Private disabledTextBox         As Boolean
Private m_fUpdatable            As Boolean
Private m_fTerminate            As Integer

Private m_FuncLevelInfoAry()    As FuncLevelType
Private m_PasswordInfoAry(0 To DEF_PASSWORD_MAX% + 1) _
                                As PasswordDataType
Private TempFuncLevelInfo()     As FuncLevelType

Private m_FrxFixTop             As Long
Private m_FrxFixLeft            As Long
                                            ' パスワード入力フォームへの参照
Private m_hPassIn               As Integer
Private m_fEditMode             As Boolean  ' 編集モードフラグ True:編集モード False:Viewモード
Private m_intPassMode           As Integer  ' FUNC_EXEC:起動時 FUNC_EDIT:編集時
Private m_intAuthState(0 To 1)  As Integer  '認証状態（0:まだ 1:認証中 2:認証済み)

'
' 初期化処理
Private Sub subInitializeForm()
    Dim intLp               As Integer
    Dim strTitle            As String
    Dim sngBaseWidth        As Single
    Dim sngBaseHeight       As Single

    '固定領域のタイトル設定

    If intNowBilingalFlag% = 0 Then
        '英語
        Me.Caption = "FUNCTION SETTING"
        strTitle = ""
        strTitle = strTitle & "|^" & "FuncNo."
        strTitle = strTitle & "|^" & "Function Name"
        strTitle = strTitle & "|^" & "Password Level"
        strTitle = strTitle & "|^" & "Password Level No"
        strTitle = strTitle & "|^" & "Save Line No"
        strTitle = strTitle & ";" & "No."
        For intLp = 1 To DEF_FUNCLIST_MAX
            strTitle = strTitle & "|" & Format$(intLp, "00")
        Next intLp

        cm3Exec(BTN_SAVE).Caption = "SAVE(&S)"
        cm3Exec(BTN_UNDO).Caption = "UNDO(&U)"
        cm3Exec(BTN_EXIT).Caption = "EXIT(&X)"
        mnuMenuBar(0).Caption = "MENU(&M)"
        mnuEdit(MNU_EDIT_SAVE).Caption = "Save"
        mnuEdit(MNU_EDIT_UNDO).Caption = "Undo"
        mnuEdit(MNU_EDIT_EXIT).Caption = "Exit"
    Else
        '日本語
        Me.Caption = "ファンクション対応パスワードレベルの編集"
        strTitle = ""
        strTitle = strTitle & "|^" & "FuncNo."
        strTitle = strTitle & "|^" & "ファンクション名称"
        strTitle = strTitle & "|^" & "パスワードレベル"
        strTitle = strTitle & "|^" & "パスワードレベル番号"
        strTitle = strTitle & "|^" & "保存行番号"
        strTitle = strTitle & ";" & "番号"
        For intLp = 1 To DEF_FUNCLIST_MAX%
            strTitle = strTitle & "|" & Format$(intLp, "00")
        Next intLp

        cm3Exec(BTN_SAVE).Caption = "保存(&S)"
        cm3Exec(BTN_UNDO).Caption = "戻す(&U)"
        cm3Exec(BTN_EXIT).Caption = "終了(&X)"
        mnuMenuBar(0).Caption = "メニュー(&M)"
        mnuEdit(MNU_EDIT_SAVE).Caption = "保存"
        mnuEdit(MNU_EDIT_UNDO).Caption = "戻す"
        mnuEdit(MNU_EDIT_EXIT).Caption = "終了"
    End If
    '
    With fgrdFuncLevel7
        '行数・桁数の設定
        .Rows = DEF_FUNCLIST_MAX%
        .Cols = DEFP_FUNCLIST_COLS% + 1
        .FixedCols = 1
        .FormatString = strTitle
        .AllowSelection = False                                 ' 範囲選択不可能
        '最終カラムの拡張（隙間防止）
        .ExtendLastCol = True
        m_FrxFixTop = .Top + .Cell(flexcpTop, 0, 0)
        m_FrxFixLeft = .Left + .Cell(flexcpLeft, 0, 0)


        '1文字あたりの高さと幅を求める
        sngBaseWidth = .ClientWidth \ CSng(6 + DEF_FUNCNO_CHARNUM% + DEF_FUNCNAME_CHARNUM + 1 + DEF_PWNAME_CHARNUM + 1)
        sngBaseHeight = .ClientHeight \ CSng(DEFP_FUNCLIST_ROWS%)

        '行間・桁幅の設定
        .RowHeight(-1) = sngBaseHeight
        .ColWidth(0) = sngBaseWidth * 6!
        .ColWidth(DEFP_FUNCNO_COL) = sngBaseWidth * CSng(DEF_FUNCNO_CHARNUM% + 1)
        .ColWidth(DEFP_FUNCNAME_COL) = sngBaseWidth * CSng(DEF_FUNCNAME_CHARNUM% + 1)
        .ColWidth(DEFP_FUNCLEVEL_COL) = sngBaseWidth * CSng(DEF_PWNAME_CHARNUM% + 1)
        .ColHidden(DEFP_FUNCLEVEL_NO_COL) = True
        .ColHidden(DEFP_FUNCSAVE_LINENO_COL) = True

        'アライメントの設定
        .Col = 0
        For intLp = 0 To .Rows - 1
            .Row = intLp
            .CellAlignment = flexAlignCenterCenter
        Next intLp
        .Select 1, 1

    End With

    ' スクロールバーの初期化
    Call P_ScrollbarModule.subInitVScrollBarPos(fgrdFuncLevel7, cmdScroll(0), cmdScroll(1), ListScroll, 0, -285)
    Call P_ScrollbarModule.subInitVScrollBarValue(ListScroll, 1, fgrdFuncLevel7.Rows - 1, 1, 1, 10)

End Sub

'パスワード編集画面表示リクエストメソッド
Private Sub EditPasswordRequest(Optional fShow As Boolean = False)

    Terminate = False
    Updatable = False

    Call subInitializeForm

    intProcessFlag% = 0

    Me.Show , frmMonitorMain

    'センタリング
    Call CenterMovetoForm(Me)       'センタリング
    Me.Enabled = False
    ' ツールバーのボタン割り当て
    Call subToolBarEnableChange(False)

    'パスワード入力チェックを行う
    Call Password.PasswordCheck(m_hPassIn, GetFunctionPasswordLevel(1), , , , Me)

End Sub


'更新フラグの設定・取得
Private Property Let Updatable(ByVal fUpdate As Boolean)

    If fUpdate Then
        'セーブボタン・アンドゥボタンを有効に
        cm3Exec(BTN_SAVE).Enabled = True
        cm3Exec(BTN_UNDO).Enabled = True
        mnuEdit(MNU_EDIT_SAVE).Enabled = True
        mnuEdit(MNU_EDIT_UNDO).Enabled = True
        ' ツールバーのボタン割り当て
        tlbMenu.Buttons(4).Enabled = True
        tlbMenu.Buttons(5).Enabled = True
    Else
        'セーブボタン・アンドゥボタンを無効に
        cm3Exec(BTN_SAVE).Enabled = False
        cm3Exec(BTN_UNDO).Enabled = False
        mnuEdit(MNU_EDIT_SAVE).Enabled = False
        mnuEdit(MNU_EDIT_UNDO).Enabled = False
        ' ツールバーのボタン割り当て
        tlbMenu.Buttons(4).Enabled = False
        tlbMenu.Buttons(5).Enabled = False
    End If
    m_fUpdatable = fUpdate

End Property

Private Property Get Updatable() As Boolean

    Updatable = m_fUpdatable

End Property

'終了フラグ
Private Property Let Terminate(ByVal fTerminate As Boolean)

    m_fTerminate = fTerminate

End Property

Public Property Get Terminate() As Boolean

    Terminate = m_fTerminate

End Property

Private Sub cboPasswordList_KeyDown(KeyCode As Integer, Shift As Integer)

    Call EditKeyCode(KeyCode, Shift)

End Sub

Private Sub cm3Exec_Click(Index As Integer)
    Dim intRowNo        As Integer
    Dim intSaveLine     As Integer
    Dim intResult       As Integer
    Dim strOpeENG       As String
    Dim strOpeJPN       As String

    Select Case Index
        Case BTN_EXIT
            Terminate = True
            Unload Me
        Case BTN_SAVE
            Call LoadFuncLevelInformation(TempFuncLevelInfo())
            'セーブ処理
            Call SaveFuncLevelInformation(m_FuncLevelInfoAry())

            '更新フラグリセット
            Updatable = False
            For intRowNo% = 1 To UBound(TempFuncLevelInfo)
                If TempFuncLevelInfo(intRowNo%).fEnabled Then
                    If TempFuncLevelInfo(intRowNo%).intLevel% <> m_FuncLevelInfoAry(intRowNo%).intLevel% Then
                        '
                        strOpeENG$ = "[" & TempFuncLevelInfo(intRowNo%).strFuncNameE$ & "] "
                        '
                        strOpeJPN$ = "[" & TempFuncLevelInfo(intRowNo%).strFuncNameJ$ & "] "
                        '
                        intResult% = fncWriteOpLog( _
                            "Password Level Edit", "パスワードレベルの編集", _
                            strOpeENG$, strOpeJPN$, "0", _
                            GetCurrentLoginUserName$, intNowBilingalFlag%)
                        '
                    End If
                End If
            Next intRowNo%
        Case BTN_UNDO
            '再度読み直して表示をリセット
            Call LoadFuncLevelInformation(m_FuncLevelInfoAry())
            intRowNo% = 1
            For intSaveLine% = 1 To DEF_FUNCLIST_MAX%
                intResult = SetFuncLevelInformation(intSaveLine%, intRowNo%, m_FuncLevelInfoAry(intSaveLine%))
                If intResult = 0 Then
                    intRowNo% = intRowNo% + 1
                End If
            Next intSaveLine%
            '更新フラグリセット
            Updatable = False
    End Select

End Sub

Private Sub fgrdFuncLevel7_DblClick()

    Call FlexGridEdit(vbKeySpace)

End Sub

Private Sub fgrdFuncLevel7_GotFocus()
    Dim intIndex        As Integer

    'テキストボックスが表示されていれば、その内容を
    'セルにコピーし、テキストボックスを非表示にします。
    If Not cboPasswordList.Visible Then
        Exit Sub
    End If
    With fgrdFuncLevel7
        If Len(Trim$(cboPasswordList.Text)) <= 0 Then
            .Text = ""
            .Cell(flexcpText, , DEFP_FUNCLEVEL_NO_COL%) = 0
        Else
            intIndex% = cboPasswordList.ListIndex
            If intIndex% <> -1 Then
                .Text = cboPasswordList.List(intIndex%)
                .Cell(flexcpText, , DEFP_FUNCLEVEL_NO_COL%) = cboPasswordList.ItemData(intIndex%)
            End If
        End If
        If .Col = DEFP_FUNCLEVEL_COL Then
            Call UpdateWork(.Col, CInt("0" & .TextMatrix(.Row, DEFP_FUNCSAVE_LINENO_COL)), .Cell(flexcpText, , DEFP_FUNCLEVEL_NO_COL))
        End If
    End With
    cboPasswordList.Visible = False

End Sub

Private Sub fgrdFuncLevel7_KeyPress(KeyAscii As Integer)

    Call FlexGridEdit(KeyAscii)

End Sub

Private Sub fgrdFuncLevel7_LeaveCell()

    Dim intIndex        As Integer

    With fgrdFuncLevel7
        'コンボボックスが表示されてる？
        If cboPasswordList.Visible Then
            intIndex% = cboPasswordList.ListIndex
            If intIndex% <> -1 Then

                If Len(Trim$(.TextMatrix(.Row, DEFP_FUNCNAME_COL))) > 0 Then
                    .Text = cboPasswordList.List(intIndex%)
                    .Cell(flexcpText, .Row, DEFP_FUNCLEVEL_NO_COL) = cboPasswordList.ItemData(intIndex%)
                    Call UpdateWork(.Col, CInt(.TextMatrix(.Row, DEFP_FUNCSAVE_LINENO_COL)), Str$(cboPasswordList.ItemData(intIndex%)))
                End If

            End If
            cboPasswordList.Visible = False
        End If
    End With

End Sub

Private Sub fgrdFuncLevel7_Scroll()

    If cboPasswordList.Visible Then
        fgrdFuncLevel7.SetFocus
        cboPasswordList.Visible = False
    End If

    ListScroll.Value = fgrdFuncLevel7.RowSel

End Sub

Private Sub fgrdFuncLevel7_SelChange()

    ListScroll.Value = fgrdFuncLevel7.RowSel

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
                ' ツールバーのボタン割り当て
                Call subToolBarEnableChange(False)

                'PassInフォームのハンドルを取得
                m_hPassIn% = GetNewPassInHandle
                Set m_frmPassIn = GetPassInFormInstance(m_hPassIn%)
                '認証レベルの取得
                intLevel% = GetFunctionPasswordLevel(DEFP_MY_PWFUNCNO1)
                'パスワード入力チェックを行う
                intResult% = Password.PasswordCheck(m_hPassIn, intLevel%, , , , Me)

                If intResult% = 0 Then
                    If m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NONE Then    ' 認証中に
                        m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NOW
                        Exit Sub
                    End If
                Else
                    Call m_frmPassIn_AuthTerminate(PASS_AUTH_NG)
                End If
                m_intPassMode = 0
            Case AUTH_NOW                       '認証フォーム表示中
                m_frmPassIn.SetFocus
            Case Else
        End Select
    End If

End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)

End Sub

'
' パスワード編集スタート
Private Sub Form_Load()
    Dim nResult         As Integer
    Dim strDirectory    As String
    '
    ' ツールバーのボタン割り当て
    Dim lngArrayIndex()     As Long
    Dim strArrayTag()       As String

    ReDim lngArrayIndex&(4)
    ReDim strArrayTag$(4)

    lngArrayIndex&(0) = eTBR_Separator
    lngArrayIndex&(1) = eTBR_ExitSub
    lngArrayIndex&(2) = eTBR_Separator
    lngArrayIndex&(3) = eTBR_EditSave
    lngArrayIndex&(4) = eTBR_Cancel

    ' ツールバー初期化
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&, strArrayTag$)

    strDirectory$ = SYS_MAIN_DIR & SYS_SUB_DIR$ & SYS_DATABASE_DIR$
    Call InitPasswordTable(strDirectory$)

    Select Case DEF_AUTH_WAY%
        Case 0
            'mdb認証
            nResult% = ConnectPasswordDataBase%(strDirectory$)
        Case 1
            'CSV認証
    End Select

    Call subInitializeForm

    ' ツールバーのボタン割り当て
    If SYS_TOUCH_PANEL_ENABLED Then _
        Call subChangeVisibleMenu(False)

    intProcessFlag% = 0

    Terminate = False
    Updatable = False

    m_intPassMode = DEF_FUNC_EXEC
    m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NONE
    m_intAuthState(AUTH_STATUS_EDIT) = AUTH_NONE

    Call CenterMovetoForm(Me)       'センタリング
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

    Terminate = True

End Sub


'
' パスワード編集終了処理
Private Sub Form_Unload(Cancel As Integer)
    Dim strDirectory        As String
    Dim nResult             As Integer
    '
    strDirectory$ = SYS_MAIN_DIR & SYS_SUB_DIR$ & SYS_DATABASE_DIR$

    Select Case DEF_AUTH_WAY%
        Case 0
            'mdb認証
            nResult% = DisconnectPasswordDataBase%(strDirectory$)
        Case 1
            ' CCSV認証

    End Select

    intProcessFlag% = 0

End Sub

Private Sub m_frmPassIn_AuthTerminate(intResult As PasswordAuthResultConst)

    Dim intRowNo        As Integer
    Dim intSaveLine     As Integer

   'PassInフォーム関連開放
    Call ReleasePassInHandle(m_hPassIn%)
    Set m_frmPassIn = Nothing

    Me.Enabled = True
    ' ツールバーのボタン割り当て
    Call subToolBarEnableChange(True)
    Updatable = False

    If m_intPassMode = DEF_FUNC_EXEC Then
        Select Case intResult
            Case PASS_AUTH_NG
                m_intAuthState(AUTH_STATUS_EXEC) = AUTH_NONE
                Unload Me
                Exit Sub
            Case PASS_AUTH_OK, PASS_AUTH_SUPERUSER
                'データ読み込み
                Call LoadPasswordInformation(m_PasswordInfoAry())
                Call LoadFuncLevelInformation(m_FuncLevelInfoAry())
                With m_PasswordInfoAry(0)
                    .intLevelNumber = 0
                    .strLastEditting = Now
                    .strLevelName = "No Password"
                    .strPassword = ""
                End With

                '画面表示
                Call SetPasswordList(m_PasswordInfoAry())
                intRowNo% = 1
                For intSaveLine% = 1 To DEF_FUNCLIST_MAX%
                    intResult = SetFuncLevelInformation(intSaveLine%, intRowNo%, m_FuncLevelInfoAry(intSaveLine%))
                    If intResult = 0 Then
                        intRowNo% = intRowNo% + 1
                    End If
                Next intSaveLine%

                '入力許可
                fgrdFuncLevel7.SetFocus
                m_intAuthState(AUTH_STATUS_EXEC) = AUTH_FINISHED
        End Select
    ElseIf m_intPassMode = DEF_FUNC_EDIT Then

    End If

    m_intPassMode = 0

End Sub

'パスワードリストコンボボックスにリスト設定
Private Sub SetPasswordList(uPassList() As PasswordDataType)

    Dim intLp       As Integer

    With cboPasswordList
        .Clear
        .AddItem "No Password"
        .ItemData(.NewIndex) = 0
        For intLp% = 1 To DEF_PASSWORD_MAX%
            .AddItem uPassList(intLp%).strLevelName
            .ItemData(.NewIndex) = uPassList(intLp%).intLevelNumber
        Next intLp%
    End With

End Sub

'パスワード情報をDBからワークへ一括で読み込む
Private Function LoadFuncLevelInformation(uFuncLevelInfo() As FuncLevelType) As Integer
    Dim intRowNo    As Integer
    Dim clsFuncLists    As CFunctions

    ReDim uFuncLevelInfo(1 To DEF_FUNCLIST_MAX)

    Set clsFuncLists = GetFuncListInfos()

    For intRowNo% = 1 To clsFuncLists.FunctionCount
        With clsFuncLists(intRowNo%)
            uFuncLevelInfo(intRowNo%).intFuncNo = .No
            .Language = "jp":   uFuncLevelInfo(intRowNo%).strFuncNameJ = .Name
            .Language = "us":   uFuncLevelInfo(intRowNo%).strFuncNameE = .Name
            uFuncLevelInfo(intRowNo%).intLevel = GetFunctionPasswordLevel(.No)
            uFuncLevelInfo(intRowNo%).fEnabled = (.No > 0 And .No <> 999)
        End With
    Next intRowNo%

    LoadFuncLevelInformation% = 0
    Exit Function

End Function

'ファンクション対応パスワードレベル情報をワークからDBへ一括で書き込む
Private Function SaveFuncLevelInformation(uFuncLevelInfo() As FuncLevelType) As Integer

    On Error GoTo Err_SaveFuncLevelInformation

    Dim intRowNo    As Integer
    Dim intResult   As Integer
    Dim intRet      As Integer

    intRet% = 0
    For intRowNo% = 1 To DEF_FUNCLIST_MAX%
        With uFuncLevelInfo(intRowNo%)
            If .fEnabled Then
                intResult% = PutFunctionPasswordLevel(.intFuncNo, .intLevel)
            End If
        End With
    Next intRowNo%

Err_Ret:
    SaveFuncLevelInformation% = intRet%
    Exit Function

Err_SaveFuncLevelInformation:
    intRet% = Err.Number
    Call subLocalLogPrintAlwaysER("frmFuncLevelEdit SaveFuncLevelInformation ERR NO = " & CStr(intRet%) & " " & Error(intRet%), True)
    Resume Err_Ret

End Function

'パスワード情報を画面へセットする
Private Function SetFuncLevelInformation(intSaveLineNo%, intRowNo As Integer, uFuncLevelInfo As FuncLevelType)

    Dim intLevelRowNo   As Integer
    'Dim intLevel        As Integer
    Dim intRet          As Integer

    If intRowNo% > 0 Then
        With fgrdFuncLevel7
            If uFuncLevelInfo.fEnabled Then
                .TextMatrix(intRowNo%, DEFP_FUNCNO_COL) = uFuncLevelInfo.intFuncNo

                If intNowBilingalFlag% = 0 Then         '英語
                    .TextMatrix(intRowNo%, DEFP_FUNCNAME_COL) = uFuncLevelInfo.strFuncNameE
                Else
                    .TextMatrix(intRowNo%, DEFP_FUNCNAME_COL) = uFuncLevelInfo.strFuncNameJ
                End If
                intLevelRowNo% = Level2RowNo(uFuncLevelInfo.intLevel)
                If intLevelRowNo% >= 0 Then
                    .TextMatrix(intRowNo%, DEFP_FUNCLEVEL_COL) = m_PasswordInfoAry(intLevelRowNo%).strLevelName
                    .TextMatrix(intRowNo%, DEFP_FUNCLEVEL_NO_COL) = uFuncLevelInfo.intLevel
                    .TextMatrix(intRowNo%, DEFP_FUNCSAVE_LINENO_COL) = intSaveLineNo%
                Else
                    .TextMatrix(intRowNo%, DEFP_FUNCLEVEL_COL) = ""
                    .TextMatrix(intRowNo%, DEFP_FUNCLEVEL_NO_COL) = ""
                    .TextMatrix(intRowNo%, DEFP_FUNCSAVE_LINENO_COL) = ""
                End If
                intRet% = 0
            Else
                .TextMatrix(intRowNo%, DEFP_FUNCNO_COL) = ""
                .TextMatrix(intRowNo%, DEFP_FUNCNAME_COL) = ""
                .TextMatrix(intRowNo%, DEFP_FUNCLEVEL_COL) = ""
                .TextMatrix(intRowNo%, DEFP_FUNCLEVEL_NO_COL) = ""
                .TextMatrix(intRowNo%, DEFP_FUNCSAVE_LINENO_COL) = ""
                intRet% = 1
            End If
        End With
    Else
        intRet% = -1
    End If

    SetFuncLevelInformation = intRet%

End Function

'パスワード情報をDBからワークへ一括で読み込む
Private Function LoadPasswordInformation(uPassInfo() As PasswordDataType) As Integer

    On Error GoTo Err_LoadPasswordInformation

    Dim intRowNo    As Integer
    Dim intLevel    As Integer
    Dim intResult   As Integer
    Dim intRet      As Integer

    intRet% = 0
    For intRowNo% = 1 To DEF_PASSWORD_MAX% + 1
        'ループカウンタをレベルへ変換

        intLevel% = RowNo2Level%(intRowNo%)
        intResult% = ReadPasswordField(intLevel%, uPassInfo(intRowNo%))
        If intResult% <> 0 Then
            intRet% = intResult%
            Exit For
        End If
    Next intRowNo%

Err_Ret:
    LoadPasswordInformation% = intRet%
    Call subLocalLogPrintAlwaysER("frmFunctionLevelEdit LoadPasswordInformation ERR NO = " & CStr(intRet%) & " " & Error(intRet%), True)
    Exit Function

Err_LoadPasswordInformation:
    intRet% = Err.Number
    Resume Err_Ret

End Function

'行番号の正当性チェック 正当ならTrue
Private Function IsRowNo(ByVal intRowNo As Integer) As Boolean

    Dim fRet        As Boolean

    If intRowNo% >= 1 And intRowNo% <= (DEF_FUNCLIST_MAX% + 1) Then
        fRet = True
    Else
        fRet = False
    End If

    IsRowNo = fRet

End Function


'レベルを行番号へ変換
'失敗:-1 成功:1-(DEF_PASSWORD_MAX%+1)
Private Function Level2RowNo(ByVal intLevel As Integer) As Integer

    Dim intRet      As Integer

    If IsLevelNo(intLevel%) Then
        If intLevel% = -1 Then
            intRet% = DEF_PASSWORD_MAX% + 1
        ElseIf intLevel% >= 1 And intLevel% <= DEF_PASSWORD_MAX% Then
            intRet% = intLevel%
        End If
    Else
        If intLevel% = 0 Then
            intRet% = 0
        Else
            intRet% = -1
        End If
    End If

    Level2RowNo% = intRet%

End Function

'行番号をレベルへ変換
'失敗:0 成功:-1,1-DEF_PASSWORD_MAX%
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

'ワークを更新します。
Private Function UpdateWork(ByVal intCol As Integer, ByVal intRow As Integer, ByVal strValue As String) As Integer

    Dim intRet      As Integer

    If IsRowNo(intRow%) Then
        With m_FuncLevelInfoAry(intRow%)

        Select Case intCol%
            Case DEFP_FUNCLEVEL_COL      'フンクションパスワードレベル
                If .intLevel <> CInt("0" & Trim$(strValue$)) Then
                    .intLevel = CInt("0" & Trim$(strValue$))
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
'機　能:FlexGridコントロールを編集状態に切り替え、テキストボックスを表示します。
'       キャラクタコードが入力された場合は、設定されていた文字列を入力された
'       文字に置き換えます｡
'引　数:
'   FlexGrid        :編集されるFlexGrid(受け)
'   Edt             :編集に使用するテキストボックス(受け)
'   KeyAscii        :キー入力に対応するASCIIコード
'戻り値:なし
'==============================================================================
Private Sub FlexGridEdit(KeyAscii As Integer)
    Dim intLp       As Integer
    Dim lngLeft     As Long
    Dim lngTop      As Long
    Dim strTemp     As String

    'FlexGridの編集機能を使用するときはテキストボックスの編集をキャンセルします。
    If disabledTextBox Then
        Exit Sub
    End If
    'キー入力されたキャラクタコードで処理の振り分けを行います。
    Select Case KeyAscii
        'エスケープキー
        Case vbKeyEscape
            Call cm3Exec_Click(BTN_EXIT)
            Exit Sub
        'スペースの場合は、現在のテキストを編集します。
        Case 0 To 32
            If fgrdFuncLevel7.Col = DEFP_FUNCLEVEL_COL Then

                'ファンクションが有るところだけで入力可能に
                If Len(Trim$(fgrdFuncLevel7.TextMatrix(fgrdFuncLevel7.Row, DEFP_FUNCNAME_COL))) > 0 Then

                    strTemp$ = fgrdFuncLevel7.Text
                    cboPasswordList.ListIndex = -1
                    For intLp% = 0 To cboPasswordList.ListCount - 1
                        If cboPasswordList.List(intLp%) = strTemp$ Then
                            cboPasswordList.ListIndex = intLp%
                            Exit For
                        End If
                    Next intLp%
                Else
                    Exit Sub
                End If
            Else
                Exit Sub
            End If
        Case Else
            Exit Sub
    End Select

    With fgrdFuncLevel7
        lngLeft = m_FrxFixLeft + .CellLeft + 30
        lngTop = (.CellHeight - cboPasswordList.Height) \ 2
        lngTop = lngTop + m_FrxFixTop + .CellTop + 30
        '入力が行われたセルの上にテキストボックスを表示します。
        cboPasswordList.Move lngLeft, lngTop, .CellWidth - 75
    End With

    cboPasswordList.Visible = True
    'テキストボックスへフォーカスを移します。
    cboPasswordList.SetFocus

End Sub

'==============================================================================
'機　能:編集中のテキストボックス対するキー入力によって編集を中断するかどうか
'       制御します。
'引　数:
'   FlexGrid        :編集されるFlexGrid(受け)
'   Edt             :編集に使用するテキストボックス(受け)
'   KeyCode         :キー入力に対応するキーコード
'   Shift           :キー入力時のShift、Ctrl、Altキーの状態
'戻り値:なし
'==============================================================================
Private Sub EditKeyCode(KeyCode As Integer, Shift As Integer)

    Select Case KeyCode
        '[Esc]キーが押された場合、編集中の文字列をすべて無効とし、編集開始前の状
        '態にセルを戻します｡
        Case vbKeyEscape
            'テキストボックスを非表示にし、FlexGridコントロール
            'へフォーカスを移します。
            cboPasswordList.Visible = False
            fgrdFuncLevel7.SetFocus

        '[Enter]キーが押された場合は、編集中の文字列を確定し、セルにその内容を反
        '映させます｡
        Case vbKeyReturn
            'FlexGridコントロールへフォーカスを移します。
            fgrdFuncLevel7.SetFocus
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

'
' ツールバーのボタン割り当て
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

    Select Case Button.Tag
        Case eTBR_ExitSub                   ' 終了(Exit)
            mnuEdit_Click 3
        Case eTBR_EditSave                  ' 保存(Save)
            mnuEdit_Click 0
        Case eTBR_Cancel                     ' 中止(Undo)
            mnuEdit_Click 1
    End Select

End Sub

'
' ツールバーのボタン割り当て
Private Sub subToolBarEnableChange(ByVal blnEnabled As Boolean)

    With tlbMenu
        .Buttons(2).Enabled = blnEnabled    ' 終了(Exit)
        .Buttons(4).Enabled = blnEnabled    ' 保存(Save)
        .Buttons(5).Enabled = blnEnabled    ' 中止(Undo)
    End With

End Sub

' メニューの表示切替
Private Sub subChangeVisibleMenu(ByVal blnVisible As Boolean)

    ' メニューバーの表示設定
    mnuMenuBar(0).Visible = blnVisible

    ' フォームの高さ設定
    If Not blnVisible Then
        Me.Height = Me.Height - 285
    Else
        Me.Height = Me.Height + 285
    End If

End Sub

' スクロールボタンクリック時(押下、タイマ初期化、タイマ、開放時のイベントの代替)
Private Sub cmdScroll_Click(Index As Integer)

    Call subChangeVScrollBarValue(Index, ListScroll)

End Sub

' スクロールバー有効チェック
' 引数  ：objListBox：チェック先のリストボックス名
' 　　  ：intCount  ：スクロールバーを無効にする閾値
Private Sub subInitScrollBar( _
                        ByVal objListBox As ListBox, _
                        ByVal intCount As Integer)

    ListScroll.Max = objListBox.ListCount - 1

    If intCount < ListScroll.Max Then
        ListScroll.SmallChange = intCount
        ListScroll.LargeChange = intCount * 2
        ListScroll.Enabled = True
        cmdScroll(0).Enabled = True
        cmdScroll(1).Enabled = True
    Else
        ListScroll.Enabled = False
        cmdScroll(0).Enabled = False
        cmdScroll(1).Enabled = False
    End If

End Sub

Private Sub ListEnableDisable_Click()
    '
End Sub

Private Sub ListEnableDisable_Scroll()
    '
End Sub

Private Sub ListScroll_Change()

    Call subVScrollGrid(fgrdFuncLevel7, ListScroll)

End Sub

Private Sub ListScroll_Scroll()

    Call subVScrollGrid(fgrdFuncLevel7, ListScroll)

End Sub


