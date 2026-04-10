VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmBarcodeRead 
   BorderStyle     =   3  '固定ﾀﾞｲｱﾛｸﾞ
   Caption         =   "QR code Read"
   ClientHeight    =   5880
   ClientLeft      =   2595
   ClientTop       =   2565
   ClientWidth     =   11895
   ControlBox      =   0   'False
   ForeColor       =   &H80000008&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  'ﾕｰｻﾞｰ定義
   ScaleHeight     =   5880
   ScaleWidth      =   11895
   Tag             =   "BarcodeReadForm"
   Visible         =   0   'False
   Begin VB.Frame frmAll 
      BorderStyle     =   0  'なし
      Height          =   4995
      Left            =   0
      TabIndex        =   1
      Top             =   900
      Width           =   11895
      Begin VB.Frame frmCas 
         Caption         =   "Casette1"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3135
         Index           =   0
         Left            =   120
         TabIndex        =   4
         Top             =   0
         Width           =   5775
         Begin VB.ComboBox cmbProNum 
            BeginProperty Font 
               Name            =   "ＭＳ Ｐゴシック"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   0
            ItemData        =   "frmBarcodeRead.frx":0000
            Left            =   1440
            List            =   "frmBarcodeRead.frx":0002
            Style           =   2  'ﾄﾞﾛｯﾌﾟﾀﾞｳﾝ ﾘｽﾄ
            TabIndex        =   20
            Top             =   2520
            Width           =   4215
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "ＭＳ Ｐゴシック"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   0
            Left            =   1440
            Style           =   2  'ﾄﾞﾛｯﾌﾟﾀﾞｳﾝ ﾘｽﾄ
            TabIndex        =   10
            Top             =   1320
            Width           =   4215
         End
         Begin VB.TextBox txtLot 
            BeginProperty Font 
               Name            =   "ＭＳ Ｐゴシック"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   450
            Index           =   0
            Left            =   1440
            MaxLength       =   16
            TabIndex        =   11
            Top             =   1920
            Width           =   4215
         End
         Begin Threed.SSCommand ClearPortButton 
            Height          =   915
            Index           =   0
            Left            =   4320
            TabIndex        =   17
            Top             =   240
            Width           =   1335
            _Version        =   65536
            _ExtentX        =   2355
            _ExtentY        =   1614
            _StockProps     =   78
            Caption         =   "Clear P1"
            ForeColor       =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "ＭＳ Ｐゴシック"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Font3D          =   2
            Outline         =   0   'False
         End
         Begin Threed.SSCommand CopyPortButton 
            Height          =   915
            Index           =   0
            Left            =   2880
            TabIndex        =   19
            Top             =   240
            Width           =   1335
            _Version        =   65536
            _ExtentX        =   2355
            _ExtentY        =   1614
            _StockProps     =   78
            Caption         =   "Copy P1"
            ForeColor       =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "ＭＳ Ｐゴシック"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Font3D          =   2
            Outline         =   0   'False
         End
         Begin VB.Label lblProNum 
            Caption         =   "Wafer"
            BeginProperty Font 
               Name            =   "ＭＳ Ｐゴシック"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   0
            Left            =   120
            TabIndex        =   21
            Top             =   2520
            Width           =   1335
         End
         Begin VB.Label lblLot 
            Caption         =   "Lot ID"
            BeginProperty Font 
               Name            =   "ＭＳ Ｐゴシック"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   0
            Left            =   120
            TabIndex        =   7
            Top             =   1920
            Width           =   1335
         End
         Begin VB.Label lblRecipeID 
            Caption         =   "Recipe"
            BeginProperty Font 
               Name            =   "ＭＳ Ｐゴシック"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   0
            Left            =   120
            TabIndex        =   6
            Top             =   1320
            Width           =   1335
         End
      End
      Begin VB.Frame frmCas 
         Caption         =   "Casette2"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   15.75
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3135
         Index           =   1
         Left            =   6000
         TabIndex        =   5
         Top             =   0
         Width           =   5775
         Begin VB.ComboBox cmbProNum 
            BeginProperty Font 
               Name            =   "ＭＳ Ｐゴシック"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   1
            Left            =   1440
            Style           =   2  'ﾄﾞﾛｯﾌﾟﾀﾞｳﾝ ﾘｽﾄ
            TabIndex        =   22
            Top             =   2520
            Width           =   4215
         End
         Begin VB.ComboBox cmbRcpNum 
            BeginProperty Font 
               Name            =   "ＭＳ Ｐゴシック"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Index           =   1
            Left            =   1440
            Style           =   2  'ﾄﾞﾛｯﾌﾟﾀﾞｳﾝ ﾘｽﾄ
            TabIndex        =   12
            Top             =   1320
            Width           =   4215
         End
         Begin VB.TextBox txtLot 
            BeginProperty Font 
               Name            =   "ＭＳ Ｐゴシック"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   450
            Index           =   1
            Left            =   1440
            MaxLength       =   16
            TabIndex        =   13
            Top             =   1920
            Width           =   4215
         End
         Begin Threed.SSCommand ClearPortButton 
            Height          =   915
            Index           =   1
            Left            =   4320
            TabIndex        =   18
            Top             =   240
            Width           =   1335
            _Version        =   65536
            _ExtentX        =   2355
            _ExtentY        =   1614
            _StockProps     =   78
            Caption         =   "Clear P2"
            ForeColor       =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "ＭＳ Ｐゴシック"
               Size            =   12
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Font3D          =   2
            Outline         =   0   'False
         End
         Begin VB.Label lblProNum 
            Caption         =   "Wafer"
            BeginProperty Font 
               Name            =   "ＭＳ Ｐゴシック"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   1
            Left            =   120
            TabIndex        =   23
            Top             =   2520
            Width           =   1335
         End
         Begin VB.Label lblLot 
            Caption         =   "Lot ID"
            BeginProperty Font 
               Name            =   "ＭＳ Ｐゴシック"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   1
            Left            =   120
            TabIndex        =   9
            Top             =   1920
            Width           =   1335
         End
         Begin VB.Label lblRecipeID 
            Caption         =   "Recipe"
            BeginProperty Font 
               Name            =   "ＭＳ Ｐゴシック"
               Size            =   15.75
               Charset         =   128
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Index           =   1
            Left            =   120
            TabIndex        =   8
            Top             =   1320
            Width           =   1335
         End
      End
      Begin VB.Frame frmMsg 
         Height          =   735
         Left            =   120
         TabIndex        =   2
         Top             =   3120
         Width           =   11655
         Begin VB.Label lblError 
            BeginProperty Font 
               Name            =   "ＭＳ Ｐゴシック"
               Size            =   15.75
               Charset         =   128
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   375
            Left            =   120
            TabIndex        =   3
            Top             =   240
            Width           =   11415
         End
      End
      Begin Threed.SSCommand CancelButton 
         Height          =   915
         Index           =   0
         Left            =   4320
         TabIndex        =   15
         Top             =   3960
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "CANCEL"
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Enabled         =   0   'False
         Font3D          =   2
         Outline         =   0   'False
      End
      Begin Threed.SSCommand OKButton 
         Height          =   915
         Index           =   0
         Left            =   2760
         TabIndex        =   14
         Top             =   3960
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "OK"
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Enabled         =   0   'False
         Font3D          =   2
         Outline         =   0   'False
      End
      Begin Threed.SSCommand ExitButton 
         Height          =   915
         Left            =   360
         TabIndex        =   16
         Top             =   3960
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "Exit"
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
         Outline         =   0   'False
      End
      Begin Threed.SSCommand CancelButton 
         Height          =   915
         Index           =   1
         Left            =   10200
         TabIndex        =   24
         Top             =   3960
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "CANCEL"
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Enabled         =   0   'False
         Font3D          =   2
         Outline         =   0   'False
      End
      Begin Threed.SSCommand OKButton 
         Height          =   915
         Index           =   1
         Left            =   8640
         TabIndex        =   25
         Top             =   3960
         Width           =   1335
         _Version        =   65536
         _ExtentX        =   2355
         _ExtentY        =   1614
         _StockProps     =   78
         Caption         =   "OK"
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Enabled         =   0   'False
         Font3D          =   2
         Outline         =   0   'False
      End
   End
   Begin VB.Timer timMain 
      Left            =   0
      Top             =   0
   End
   Begin Threed.SSPanel MessagePanel 
      Height          =   900
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   11655
      _Version        =   65536
      _ExtentX        =   20558
      _ExtentY        =   1587
      _StockProps     =   15
      Caption         =   "Give the QR code of the work slip in Read"
      ForeColor       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "ＭＳ ゴシック"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   2
      BorderWidth     =   2
      BevelInner      =   1
      Font3D          =   4
   End
End
Attribute VB_Name = "frmBarcodeRead"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ウェハー剥離装置
'
'           [ frmBarcodeRead ]
'
'
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit

' *** Password認証用
Private Const DEFP_MY_PWFUNCNO  As Integer = 101        ' モニタ終了の機能番号

Private WithEvents m_frmPassIn  As frmPasswordInput
Attribute m_frmPassIn.VB_VarHelpID = -1
                                                        ' パスワード入力フォームへの参照
Private m_hPassIn               As Integer
Private m_intAuthState          As Integer              ' 認証状態（0:まだ 1:認証中 2:認証済み)

Private Const DEFP_SLOT_MIN  As Integer = 1             ' Slot Min枚数
Private Const DEFP_SLOT_MAX  As Integer = 13            ' Slot Max枚数
Private Const DEFP_SLOT_MAX2  As Integer = 12           ' Slot Max枚数(25枚の時Port2)
Private Const DEFP_LOT_MAX  As Integer = 25             ' Lot Max枚数

' Ins. 2009/01/27 by M.Yasuda YYY>
Private Const DEFP_FOCUS_COLOR  As Long = &HFFFFC0      ' 現在フォーカスのある場所表示色

Private m_lngNonFocusColor      As Long                 ' 通常表示色
' <YYY

Private m_clsRcpList            As New StringListClass  ' 現在ﾓｰﾄﾞﾚｼﾋﾟﾘｽﾄ
Private m_intMode               As Integer              ' 現在ﾓｰﾄﾞ番号
Private m_intCasNum             As Integer              ' ｶｾｯﾄ番号
Private m_clsOpal               As New OpalClass        ' 汎用
Private m_clsSelectedRcp        As New StringListClass  ' 選択ﾚｼﾋﾟ内容

Private Sub cmbRcpNum_Click(Index As Integer)
    
    Dim pLine   As New StringListClass
    
    Call pLine.Clear
    
    pLine.CommaText$ = m_clsRcpList.Strings$(cmbRcpNum(Index%).ListIndex%)
    m_clsSelectedRcp.Strings$(Index%) = pLine.Strings$(0)   ' 選択ﾚｼﾋﾟ番号
    
End Sub
'----------------------------------------------------------------------------

' rep. 2009/05/11 h.tokieda --->
'Private Sub Form_Activate()
'
'    ' 変数宣言
'    Dim intLevel        As Integer
'    Dim intResult       As Integer
'
'    If m_intAuthState = AUTH_NONE Then
'
'        Me.Enabled = False
'        ' PassInの新しいハンドルを取得する。
'        m_hPassIn = GetNewPassInHandle()
'        ' PassInフォームへの参照を取得する。
'        Set m_frmPassIn = GetPassInFormInstance(m_hPassIn)
'        ' 認証レベルの取得
'        intLevel% = GetFunctionPasswordLevel(DEFP_MY_PWFUNCNO%)
'        ' パスワード入力チェックを行う
'        intResult% = Password.PasswordCheck(m_hPassIn%, intLevel%, , , , Me)
'
'        If intResult% = 0 Then
'            If m_intAuthState = AUTH_NONE Then      ' 認証中に
'                m_intAuthState = AUTH_NOW
'            End If
'        Else
'            Call m_frmPassIn_AuthTerminate(PASS_AUTH_NG)
'        End If
'    End If
'    Call zsubInitRcpCombo
'    timMain.Interval = 500
'    timMain.Enabled = True
'End Sub
'----------------------------------------------------------------------------

Public Sub DisplayForm()

    ' 変数宣言
    Dim intLevel        As Integer
    Dim intResult       As Integer

    If m_intAuthState = AUTH_NONE Then

        Me.Enabled = False
        ' PassInの新しいハンドルを取得する。
        m_hPassIn = GetNewPassInHandle()
        ' PassInフォームへの参照を取得する。
        Set m_frmPassIn = GetPassInFormInstance(m_hPassIn)
        ' 認証レベルの取得
        intLevel% = GetFunctionPasswordLevel(DEFP_MY_PWFUNCNO%)
        ' パスワード入力チェックを行う
        intResult% = Password.PasswordCheck(m_hPassIn%, intLevel%, , , , Me)

        If intResult% = 0 Then
            If m_intAuthState = AUTH_NONE Then      ' 認証中に
                m_intAuthState = AUTH_NOW
            End If
        Else
            Call m_frmPassIn_AuthTerminate(PASS_AUTH_NG)
        End If
    End If
    Call zsubInitRcpCombo
    timMain.Interval = 500
    timMain.Enabled = True

End Sub
'----------------------------------------------------------------------------
' <--- rep. 2009/05/11 h.tokieda

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)

End Sub
'----------------------------------------------------------------------------

' フォームロード
Private Sub Form_Load()

    ' 変数宣言
    Dim intLp       As Integer
    Dim intLp2      As Integer
    Dim lngAns      As Long
    Dim lngMax      As Long
    Dim lngLp       As Long
    Dim pLine       As New StringListClass
    Dim strNotSel   As String
    Dim intMax      As Integer
    Dim intPortCount As Integer
    
    intPortCount% = g_typSystemParam.typWaferMax.intPortCount%
    For intLp% = 1 To intPortCount%
        cmbProNum(intLp% - 1).Clear
        If intLp% = 1 Or intLp% = 2 Then
            ' 基底は0:Port1
            intMax% = g_typSystemParam.typWaferMax.intMaxWafer%(intLp% - 1)
        End If
        If False Then
            ' 降順(25,24,23...)
            For intLp2% = intMax% To DEFP_SLOT_MIN% Step -1
                cmbProNum(intLp% - 1).AddItem Format(intLp2%, "00")
            Next intLp2%
        Else
            ' 昇順(1,2,3...)
            For intLp2% = DEFP_SLOT_MIN% To intMax%
                cmbProNum(intLp% - 1).AddItem Format(intLp2%, "00")
            Next intLp2%
        End If
        cmbProNum(intLp% - 1).ListIndex = -1
        '
        Call m_clsSelectedRcp.Add&("0") ' 選択ﾚｼﾋﾟ番号の初期値をｾｯﾄ
    Next intLp%

    If intNowBilingalFlag = 0 Then
        Me.Caption = "Lot Start"
        OKButton(0).Caption = "OK"
        CancelButton(0).Caption = "Cancel"
        OKButton(1).Caption = "OK"
        CancelButton(1).Caption = "Cancel"
        ExitButton.Caption = "Exit Sub"
        ClearPortButton(0).Caption = "Clear"
        ClearPortButton(1).Caption = "Clear"
        CopyPortButton(0).Caption = "Copy"
        ' rep. 2009/04/28 k.okutani --->
        'MessagePanel.Caption = "Select recipe, input LotNo." & vbCrLf & "and Wafer numbers."
        MessagePanel.Caption = "Select recipe, input LotID" & vbCrLf & "and Wafer numbers."
        '<--- 2009/04/28 k.okutani
        frmCas(0).Caption = "Casette1"
        frmCas(1).Caption = "Casette2"
        lblRecipeID(0).Caption = "Recipe"
        lblRecipeID(1).Caption = "Recipe"
        lblProNum(0).Caption = "Wafer"
        lblProNum(1).Caption = "Wafer"
        lblLot(0).Caption = "Lot ID"
        lblLot(1).Caption = "Lot ID"
    Else
        Me.Caption = "ロット スタート"
        OKButton(0).Caption = "OK"
        CancelButton(0).Caption = "Cancel"
        OKButton(1).Caption = "OK"
        CancelButton(1).Caption = "Cancel"
        ExitButton.Caption = "Exit Sub"
        ClearPortButton(0).Caption = "Clear"
        ClearPortButton(1).Caption = "Clear"
        CopyPortButton(0).Caption = "Copy"

        MessagePanel.Caption = "処理情報を入力して下さい下さい"
        frmCas(0).Caption = "カセット1"
        frmCas(1).Caption = "カセット2"
        lblRecipeID(0).Caption = "レシピ"
        lblRecipeID(1).Caption = "レシピ"
        lblProNum(0).Caption = "処理枚数"
        lblProNum(1).Caption = "処理枚数"
        lblLot(0).Caption = "ロットＩＤ"
        lblLot(1).Caption = "ロットＩＤ"
    End If

    OKButton(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Return).strFileName)
    OKButton(1).Picture = LoadPicture(ToolBerBmpData(eTBR_Return).strFileName)
    OKButton(0).ToolTipText = ToolBerBmpData(eTBR_Ok).strText
    OKButton(1).ToolTipText = ToolBerBmpData(eTBR_Ok).strText
    CancelButton(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Cancel).strFileName)
    CancelButton(0).ToolTipText = ToolBerBmpData(eTBR_Cancel).strText
    CancelButton(1).Picture = LoadPicture(ToolBerBmpData(eTBR_Cancel).strFileName)
    CancelButton(1).ToolTipText = ToolBerBmpData(eTBR_Cancel).strText
    ExitButton.Picture = LoadPicture(ToolBerBmpData(eTBR_ExitSub).strFileName)
    ExitButton.ToolTipText = ToolBerBmpData(eTBR_ExitSub).strText
    ClearPortButton(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Clear).strFileName)
    ClearPortButton(0).ToolTipText = ToolBerBmpData(eTBR_Clear).strText
    ClearPortButton(1).Picture = LoadPicture(ToolBerBmpData(eTBR_Clear).strFileName)
    ClearPortButton(1).ToolTipText = ToolBerBmpData(eTBR_Clear).strText
    CopyPortButton(0).Picture = LoadPicture(ToolBerBmpData(eTBR_Copy).strFileName)
    CopyPortButton(0).ToolTipText = ToolBerBmpData(eTBR_Copy).strText

    ' MassagePanel
    MessagePanel.ForeColor = MessagePanel.BackColor

    ' Button
    OKButton(0).Enabled = False
    CancelButton(0).Enabled = False
    OKButton(1).Enabled = False
    CancelButton(1).Enabled = False
    
    ' ins. 2009/04/23 h.tokieda --->
    If intPortCount% = 2 Then
        If fncGet2CasMode Then
            ' Mode2動作の時は、1ｶｾｯﾄ表示にする
            intPortCount% = 1
        End If
    End If
    ' <--- ins. 2009/04/23 h.tokieda
    If intPortCount% = 1 Then
        frmCas(1).Visible = False
        CopyPortButton(0).Visible = False
        Me.Width = Me.Width - frmCas(0).Width
        MessagePanel.Width = frmCas(0).Width
        frmMsg.Width = frmCas(0).Width
        lblError.Width = frmCas(0).Width - 150
        ExitButton.Left = frmCas(0).Left
        CancelButton(0).Left = frmCas(0).Left + frmCas(0).Width - CancelButton(0).Width
        OKButton(0).Left = CancelButton(0).Left - OKButton(0).Width - 30
    End If
    '
    Call CenterMovetoForm(Me)
    ' Slot情報を見える様にする為!!
    Me.Left = Me.Left + 1000

    ' 認証まだ
    m_intAuthState = AUTH_NONE
'    timMain.Interval = 500
'    timMain.Enabled = True

End Sub
'----------------------------------------------------------------------------

Private Sub zsubInitRcpCombo()
        
    Dim lngAns      As Long
    Dim lngLp       As Long
    Dim intRcpNum   As Integer
    Dim intIndex    As Integer
    Dim intLp       As Integer
    Dim intMax      As Integer
    Dim strNotSel   As String
    Dim pLine       As New StringListClass
    
    intMax% = g_typSystemParam.typWaferMax.intPortCount%

    ' ﾚｼﾋﾟｺﾝﾎﾞのｱｲﾃﾑｾｯﾄ
    Call m_clsRcpList.Clear
    lngAns& = fncGetRcpIdList&(g_intWaferMode%, m_clsRcpList)
    If lngAns& <> 0 Then
        ' log
'            Call zsubLog(strLog$, , True)
    End If
    '
    ' 未選択行を追加
    If intNowBilingalFlag% = 0 Then
        strNotSel$ = "0,Not selected recipe,"
    Else
        strNotSel$ = "0,レシピ未選択,"
    End If
    Call m_clsRcpList.Insert(0, strNotSel$)
    
    For intLp% = 1 To intMax%
        cmbRcpNum(intLp% - 1).Clear
        lngLp& = 0
        Do While lngLp& < m_clsRcpList.Count&
            Call pLine.Clear
            pLine.CommaText$ = m_clsRcpList.Strings$(lngLp&)
            cmbRcpNum(intLp% - 1).AddItem Left(pLine.Strings$(1) & Space(25), 21)
            lngLp& = lngLp& + 1
        Loop
        intRcpNum% = m_clsOpal.CIntDef%(m_clsSelectedRcp.Strings$(intLp% - 1))
        If intRcpNum% = 0 Then
            intIndex% = 0
        Else
            lngAns& = zfunGetCmbNum(intRcpNum%, intIndex%)
            If lngAns& <> 0 Then
                ' 該当ﾚｼﾋﾟが削除された?
                intIndex% = 0
            End If
        End If
        cmbRcpNum(intLp% - 1).ListIndex% = intIndex%
    Next intLp%
    
    m_intMode% = g_intWaferMode%
        

End Sub

Private Function zfunGetRcpIdList(ByVal intMode As Integer, _
                                  ByRef pList As StringListClass) As Long
    
    Dim lngRet      As Long
    Dim lngLp       As Long
    Dim lngMax      As Long
    Dim lngAns      As Long
    Dim lngType     As Long
    Dim strNotSelect As String
    Dim strRcpID    As String
    Dim strLog      As String
    Dim strDesc     As String
    Dim pLine       As New StringListClass
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "zfunGetRcpIdList"
    lngRet& = -1
    
    If pList Is Nothing Then
        GoTo ExitFunc
    End If
    
    lngMax& = RecipeFileControl.fncGetMaxRecipeCount&
    lngLp& = 1
    If intNowBilingalFlag% = 0 Then
        strNotSelect$ = "Not selected recipe"
    Else
        strNotSelect$ = "レシピ未選択"
    End If
    Call pList.Clear
    Call pList.Add&("0," & strNotSelect$)    ' 先頭行用に空白値を予めｾｯﾄしておく
    Do Until lngMax& < lngLp&
        Call RecipeFileControl.RecipeTypeGetByRcpNum&(lngLp&, lngType&)
        If lngType& = intMode% Then
            ' ﾓｰﾄﾞが一致した
            strRcpID$ = g_typRecipeData(lngLp&).strRecipeID$
            If Trim$(strRcpID$) <> "" Then
                ' ﾚｼﾋﾟIDがあり未使用ﾚｼﾋﾟではない
                Call pLine.Clear
                Call pLine.Add&(CStr(lngLp&))
                Call pLine.Add&(strRcpID$)
                Call pLine.Add&(g_typRecipeData(lngLp&).strRecipeEntDate$)
                Call pList.Add&(pLine.CommaText$)
            End If
        End If
        lngLp& = lngLp& + 1
    Loop
    
    lngRet& = 0
    
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], Mode:[" & intMode% & "]", True)
    End If
    On Error GoTo 0
    zfunGetRcpIdList& = lngRet&
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

' ﾚｼﾋﾟ選択ｺﾝﾎﾞのﾘｽﾄｲﾝﾃﾞｯｸｽを元に,ﾚｼﾋﾟ番号とﾚｼﾋﾟ編集日を取得する
Private Function zfunGetRcpNum(ByVal intIndex As Integer, _
                               ByRef intRcpNum As Integer, _
                               ByRef strRcpEnt As String) As Long
    
    Dim lngRet      As Long
    Dim lngMax      As Long
    Dim lngLp       As Long
    Dim intAns      As Integer
    Dim strLog      As String
    Dim strDesc     As String
    Dim pOpal       As New OpalClass
    Dim pLine       As New StringListClass
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    lngRet& = -1
    strLog$ = "zfunGetRcpNum"
    
    intRcpNum% = 0
    strRcpEnt$ = ""
    
    If intIndex% < 0 Or m_clsRcpList.Count& <= intIndex% Then
        ' 引数ｲﾝﾃﾞｯｸｽ範囲ｴﾗｰ
        GoTo ExitFunc
    End If
    
    Call pLine.Clear
    pLine.CommaText$ = m_clsRcpList.Strings$(intIndex%)
    intAns% = pOpal.CIntDef%(pLine.Strings$(0))
    
    If intAns% < 1 Then
        ' ﾚｼﾋﾟ番号ｴﾗｰ(ここには来ないﾊｽﾞ)
        GoTo ExitFunc
    End If
    
    intRcpNum% = intAns%            ' ﾚｼﾋﾟID
    strRcpEnt$ = pLine.Strings$(2)  ' ﾚｼﾋﾟ登録日
    lngRet& = 0

ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], ID:[" & intIndex% & "]", True)
    End If
    On Error GoTo 0
    zfunGetRcpNum& = lngRet&
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

' ﾚｼﾋﾟ番号を元に,ﾚｼﾋﾟ選択ｺﾝﾎﾞのﾘｽﾄｲﾝﾃﾞｯｸｽ番号を取得する
Private Function zfunGetCmbNum(ByVal intRcpNum As Integer, _
                               ByRef intIndex As Integer) As Long
    
    Dim lngRet      As Long
    Dim lngMax      As Long
    Dim lngLp       As Long
    Dim strLog      As String
    Dim pOpal       As New OpalClass
    Dim pLine       As New StringListClass
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    lngRet& = -1
    strLog$ = "zfunGetCmbNum"
    intIndex% = 0
    
    lngMax& = m_clsRcpList.Count&
    lngLp& = 0
    Do While lngLp& < lngMax&
        pLine.CommaText$ = m_clsRcpList.Strings$(lngLp&)
        If pLine.Strings$(0) = CStr(intRcpNum%) Then
            intIndex% = CInt(lngLp&)
            lngRet& = 0
        End If
        lngLp& = lngLp& + 1
    Loop
    
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], RcpNo:[" & intRcpNum% & "]", True)
    End If
    On Error GoTo 0
    zfunGetCmbNum& = lngRet&
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

Private Sub m_frmPassIn_AuthTerminate(intResult As PasswordAuthResultConst)

    'ハンドルの開放
    Call Password.ReleasePassInHandle(m_hPassIn)
    Set m_frmPassIn = Nothing

    Me.Enabled = True

    Select Case intResult
        Case PASS_AUTH_NG
            m_intAuthState = AUTH_NONE
            '終了する
            Unload Me
            Exit Sub
        Case PASS_AUTH_OK
            m_intAuthState = AUTH_FINISHED

            'ボタンの有効化
'            OKButton.Enabled = True
'            OKButton.SetFocus
            MessagePanel.ForeColor = RGB(0, 0, 0)

        Case PASS_AUTH_SUPERUSER
            m_intAuthState = AUTH_FINISHED

            'ボタンの有効化
'            OKButton.Enabled = True
'            OKButton.SetFocus
            MessagePanel.ForeColor = RGB(0, 0, 0)

    End Select

End Sub
'----------------------------------------------------------------------------

Private Sub timMain_Timer()

    Dim intLp   As Integer
    Dim intMax  As Integer
    Dim blnFlag As Boolean
    
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    For intLp% = 1 To intMax%
        
        blnFlag = False

        ' MIC取得/自動起動中取得/着工中取得
        ' rep. 2009/05/01 h.tokieda --->
        If (fncGetMIC(intLp%) = True) And (fncGetAutoStartup() = True) And (fncGetProStart(intLp%) = False) Then
            ' MIC ON/着工中OFF
'            OKButton(intLp% - 1).Enabled = True
'            CancelButton(intLp% - 1).Enabled = True
            If Not fncGetOnLineStat(True) Then
                ' ｵﾝﾗｲﾝﾘﾓｰﾄの時は表示しない(ﾘﾓｰﾄ以外は表示)
                blnFlag = True
            End If
'        Else
'            ' MIC OFF
'            OKButton(intLp% - 1).Enabled = False
'            CancelButton(intLp% - 1).Enabled = False
'            blnFlag = False
        End If
        '
        OKButton(intLp% - 1).Enabled = blnFlag
        CancelButton(intLp% - 1).Enabled = blnFlag
        ' <--- rep. 2009/05/01 h.tokieda --->

    Next intLp%

End Sub
'----------------------------------------------------------------------------

Private Sub OKButton_Click(Index As Integer)
    
    ' 変数宣言
    Dim intLp1      As Integer
    Dim blnRet      As Boolean
    Dim intRet      As Integer
    Dim strMessage  As String
    Dim intMax      As Integer
    Dim intCasNum   As Integer
    Dim intWaferNum As Integer
    Dim strData     As String
    Dim intCmbIndex As Integer
    Dim lngRcpType  As Long
    Dim lngAns      As Long
    Dim strLotID    As String
    Dim intBatNum   As Integer
    Dim intRcpNum   As Integer
    Dim intProcNum  As Integer
    Dim pList       As New StringListClass
    Dim strLog      As String
    
    strLog$ = "OKButton_Click"
    lblError.Caption = ""
    
    ' データ書き込み許可取得
    If (g_blnDataLink = False) Or (fncGetDataEntOK() = False) Then
        If intNowBilingalFlag% = 0 Then
            strMessage$ = "It isn't possible to write at present."
        Else
            strMessage$ = "現在、書込出来ません。"
        End If
        GoSub SetSvid
        ' エラーメッセージ表示
        Call frmMsgBox.ShowMessageBox("Start Failure", strMessage$, 5000)
        Exit Sub
    End If
    
    ' セーブチェック処理
    lngAns& = zfunGetRcpNum&(cmbRcpNum(Index%).ListIndex%, intRcpNum%, strData$)
    If lngAns& <> 0 Then
        Call zsubLog(strLog$, "zfunGetRcpNum-NG:Ans:[" & lngAns& & "], RcpID:[" & cmbRcpNum(Index%).Text$ & "]", True)
    End If
    '
    strLotID$ = Trim$(txtLot(Index%).Text$)
    intProcNum% = m_clsOpal.CIntDef%(cmbProNum(Index%).Text$)
    If fncSaveCheck(Index% + 1, intRcpNum%, strLotID$, intProcNum%, strMessage$) = False Then
        If strMessage$ <> "" Then
            ' ｴﾗｰﾒｯｾｰｼﾞ表示
            GoSub SetSvid
            lblError.Caption$ = strMessage$
        End If
        Exit Sub
    End If
    
    ' Del. 2009/05/19 by T.Yamashita ===>
    'frmAll.Enabled = False
    ' <===
    If 0 < intRcpNum% Then
        lngAns& = SetCasData&(Index% + 1, intRcpNum%, strLotID$, intProcNum%, intBatNum%)
        If lngAns& <> 0 Then
            ' Error Log
            Call zsubLog(strLog$, "SetCasData - Ans:[" & lngAns& & "], CasNo:[" & Index% + 1 & _
                                          "], RcpNo:[" & intRcpNum% & "], LotID:[" & strLotID$ & "]", True)
        End If
    End If
'
    lngAns& = SetBatNum&(intBatNum%, Index% + 1)
    If lngAns& = 0 Then
        lngAns& = fncSetLotStartStatus(Index% + 1, E_LotSequenceAxn.elsa_InputLotInfo, 1)
        If lngAns& <> 0 Then
            Call zsubLog(strLog$, "fncSetLotStartStatusNG(InputLotInfo):Ans:[" & lngAns& & "]", True)
        End If
    Else
        ' PLC書込エラー
        If intNowBilingalFlag% = 0 Then
            ' rep. 2009/04/28 k.okutani --->
            'lblError.Caption = "Write doesn't form in PLC."
            lblError.Caption = "Please press [OK] again."
            '<--- 2009/04/28 k.okutani
        Else
            strMessage$ = "PLCに書込出来ません。"
        End If
        GoSub SetSvid
        lblError.Caption$ = strMessage$
        ' Del. 2009/05/19 by T.Yamashita ===>
        'frmAll.Enabled = True
        ' <===
        ' Error Log
        Call zsubLog(strLog$, "SetBatNum - Ans:[" & lngAns& & "], BatNo:[" & g_intBatNo% & _
                                                              "], CasNo:[" & Index% + 1 & "]", True)
    End If
    
    Exit Sub

SetSvid:
    ' SVID:0007 (PP Error)
    Call UpdateSVIDStatus(E_SvidList.evid_0007, Trim(strMessage$))
Return
End Sub
'----------------------------------------------------------------------------

Private Sub CancelButton_Click(Index As Integer)

    Dim intRet      As Integer
    Dim lngAns      As Long

    ' キャンセル
    ' 着工キャンセル要求
    lngAns& = fncSetLotStartStatus(Index% + 1, E_LotSequenceAxn.elsa_InputLotInfo, -1)
    If lngAns& <> 0 Then
        Call zsubLog("CancelButton_Click", "fncSetLotStartStatusNG(InputLotInfo):Ans:[" & lngAns& & "]", True)
    End If
    Call ExitButton_Click

End Sub
'----------------------------------------------------------------------------

Private Sub ExitButton_Click()

    ' 終了
    timMain.Enabled = False
'    Unload Me
    Call Me.subWindowUnlock(True)
    ' Rep. 2009/05/19 by T.Yamashita ===>
    frmAll.Enabled = True
    Call Me.Hide

End Sub
'----------------------------------------------------------------------------

Private Sub ClearPortButton_Click(Index As Integer)

    cmbRcpNum(Index%).ListIndex% = 0
    txtLot(Index%).Text = ""
    cmbProNum(Index%).ListIndex% = -1
    cmbRcpNum(Index%).SetFocus

End Sub
'----------------------------------------------------------------------------

Private Sub CopyPortButton_Click(Index As Integer)

    If Index% = 0 Then
        cmbRcpNum(Index% + 1).ListIndex% = cmbRcpNum(Index%).ListIndex%
        txtLot(Index% + 1).Text = txtLot(Index%).Text
        cmbRcpNum(Index%).SetFocus
    End If

End Sub
'----------------------------------------------------------------------------

Private Sub txtLot_LostFocus(Index As Integer)
    ' フォーカス表示を戻す
    txtLot(Index%).BackColor = m_lngNonFocusColor&
End Sub

Private Sub cmbRcpNum_DropDown(Index As Integer)
    ' フォーカス表示
    If cmbRcpNum(Index%).BackColor = DEFP_FOCUS_COLOR& Then
        Exit Sub    ' 既に色が変更されているので何もしない
    End If
    m_lngNonFocusColor& = cmbRcpNum(Index%).BackColor
    cmbRcpNum(Index%).BackColor = DEFP_FOCUS_COLOR&
End Sub

Private Sub cmbRcpNum_GotFocus(Index As Integer)
    ' フォーカス表示
    If cmbRcpNum(Index%).BackColor = DEFP_FOCUS_COLOR& Then
        Exit Sub    ' 既に色が変更されているので何もしない
    End If
    m_lngNonFocusColor& = cmbRcpNum(Index%).BackColor
    cmbRcpNum(Index%).BackColor = DEFP_FOCUS_COLOR&
End Sub

Private Sub cmbRcpNum_LostFocus(Index As Integer)
    ' フォーカス表示を戻す
    cmbRcpNum(Index%).BackColor = m_lngNonFocusColor&
End Sub

Private Sub cmbProNum_DropDown(Index As Integer)
    ' フォーカス表示
    If cmbProNum(Index%).BackColor = DEFP_FOCUS_COLOR& Then
        Exit Sub    ' 既に色が変更されているので何もしない
    End If
    m_lngNonFocusColor& = cmbProNum(Index%).BackColor
    cmbProNum(Index%).BackColor = DEFP_FOCUS_COLOR&

End Sub

Private Sub cmbProNum_GotFocus(Index As Integer)
    ' フォーカス表示
    If cmbProNum(Index%).BackColor = DEFP_FOCUS_COLOR& Then
        Exit Sub    ' 既に色が変更されているので何もしない
    End If
    m_lngNonFocusColor& = cmbProNum(Index%).BackColor
    cmbProNum(Index%).BackColor = DEFP_FOCUS_COLOR&

End Sub

Private Sub cmbProNum_LostFocus(Index As Integer)
    ' フォーカス表示を戻す
    cmbProNum(Index%).BackColor = m_lngNonFocusColor&

End Sub

Private Sub txtLot_DblClick(Index As Integer)

    ' フォームがロードされているか調べる
    If IsLoadForm(dlgKeyBoard) = True Then Unload dlgKeyBoard
    Call InPutKeyBoard(txtLot(Index%), INPUTFLAG_TXT, txtLot(Index%).MaxLength&, , , True, Me)

End Sub
'----------------------------------------------------------------------------

Private Sub txtLot_GotFocus(Index As Integer)

    txtLot(Index%).SelStart = 0
    txtLot(Index%).SelLength = Len(txtLot(Index%).Text)
' Ins. 2009/01/27 by M.Yasuda YYY>
    ' フォーカス表示
    m_lngNonFocusColor& = txtLot(Index%).BackColor
    txtLot(Index%).BackColor = DEFP_FOCUS_COLOR&
' <YYY

End Sub
'----------------------------------------------------------------------------

Private Sub txtLot_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)

'    If KeyCode = vbKeyReturn Then
'        txtNum(Index%).SetFocus
'    End If

End Sub

' フォームクローズ
Public Sub subWindowClose()

    Call ExitButton_Click

End Sub
'----------------------------------------------------------------------------

' フォームアンロック
Public Sub subWindowUnlock(ByVal blnLock As Boolean)
    
    ' Del. 2009/05/19 by T.Yamashita ===>
    'frmAll.Enabled = blnLock
    ' <===

End Sub
'----------------------------------------------------------------------------

' 新規ﾛｯﾄｾｯﾄ(ﾛｯﾄIDのｸﾘｱ)
Public Sub subClearLotInfo(ByVal intCasNum As Integer)

    Dim intMax  As Integer
    
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    If intCasNum < 1 Or intMax% < intCasNum% Then
        ' ｶｾｯﾄ番号異常
        Exit Sub
    End If
    
    txtLot(intCasNum% - 1).Text$ = ""
    
    If g_intWaferMode% <> m_intMode% Then
        Call zsubInitRcpCombo
    End If

End Sub
'----------------------------------------------------------------------------

' エラーメッセージ表示
Public Sub subSetErrMsg(ByRef strErrMsg As String)

    lblError.Caption = strErrMsg$

End Sub
'----------------------------------------------------------------------------

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：PortNum
' 出   力：ﾎﾟｰﾄ番号
' ===========================================================================
Public Property Get PortNum() As Integer

    PortNum% = m_intCasNum%
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：PortNum
' 入   力：ﾎﾟｰﾄ番号
' ===========================================================================
Public Property Let PortNum(ByVal intPortNum As Integer)

    Dim intMax  As Integer
    
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    If intPortNum% < 1 Or intMax% < intPortNum% Then
        ' ﾎﾟｰﾄ範囲ｴﾗｰ
        Exit Property
    End If
    
    m_intCasNum% = intPortNum%
    
End Property

' ---------------------------------------------------------------------------
' 関数名：zsubErrLog
' 機  能：ﾓｼﾞｭｰﾙ専用ｴﾗｰﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
' ---------------------------------------------------------------------------
Private Sub zsubErrLog(ByVal strModName As String, _
                       ByVal lngErrNum As Long, _
                       ByVal strErrSrc As String, _
                       ByVal strErrDesc As String)

    Dim strLog  As String
    
    If strModName$ = "" Then Exit Sub          ' 対象ﾃﾞｰﾀ無し
    
    If intNowBilingalFlag% = 0 Then
        strLog$ = strModName$ & ": Error Occured "
    Else
        strLog$ = strModName$ & ": 処理異常 "
    End If
    
    Call GS_LogError("frmBarcodeRead." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLog
' 機  能：ﾓｼﾞｭｰﾙ専用ﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：String  : ﾛｸﾞ文字列(詳細)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
' ---------------------------------------------------------------------------
Private Sub zsubLog(ByVal strModName As String, _
           Optional ByVal strDesc As String = "", _
           Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' 対象ﾃﾞｰﾀ無し
    
    If blnErr Then
        If intNowBilingalFlag% = 0 Then
            strFail$ = ": ProcessFail "
        Else
            strFail$ = ": 処理失敗 "
        End If
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    Call GS_LogEvt("frmBarcodeRead." & strLog$, blnErr)
    
End Sub

