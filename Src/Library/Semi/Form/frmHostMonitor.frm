VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmHostMonitor 
   Caption         =   "HOST COMMUNICATION MONITOR"
   ClientHeight    =   9405
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13665
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Courier New"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmHostMonitor.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  'ﾕｰｻﾞｰ定義
   ScaleHeight     =   9405
   ScaleWidth      =   13665
   StartUpPosition =   1  'ｵｰﾅｰ ﾌｫｰﾑの中央
   Tag             =   "HSMS Communication Monitor"
   Begin VB.CommandButton cmdScroll 
      Caption         =   "∨"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   20.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Index           =   3
      Left            =   12930
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   8
      Top             =   8640
      Width           =   555
   End
   Begin VB.CommandButton cmdScroll 
      Caption         =   "∧"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   20.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Index           =   2
      Left            =   12930
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   7
      Top             =   2520
      Width           =   555
   End
   Begin VB.CommandButton cmdScroll 
      Caption         =   "∨"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   20.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Index           =   1
      Left            =   4590
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   5
      Top             =   8640
      Width           =   555
   End
   Begin VB.CommandButton cmdScroll 
      Caption         =   "∧"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   20.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Index           =   0
      Left            =   4590
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   4
      Top             =   2520
      Width           =   555
   End
   Begin VB.VScrollBar ListScroll 
      Height          =   6180
      Index           =   1
      Left            =   12930
      TabIndex        =   9
      Top             =   2805
      Width           =   555
   End
   Begin VB.VScrollBar ListScroll 
      Height          =   6060
      Index           =   0
      Left            =   4590
      TabIndex        =   6
      Top             =   2820
      Width           =   555
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  '上揃え
      Height          =   630
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   13665
      _ExtentX        =   24104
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
   Begin VB.Frame fraSelectLine 
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   45
      TabIndex        =   1
      Top             =   795
      Width           =   13575
      Begin Threed.SSCommand CMDExit 
         Cancel          =   -1  'True
         Height          =   495
         Left            =   80
         TabIndex        =   2
         Top             =   180
         Width           =   1455
         _Version        =   65536
         _ExtentX        =   2566
         _ExtentY        =   873
         _StockProps     =   78
         Caption         =   "E&XIT"
         ForeColor       =   -2147483640
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "ＭＳ ゴシック"
            Size            =   14.25
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Font3D          =   2
      End
   End
   Begin VB.ListBox lstMsgIndex 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   6690
      ItemData        =   "frmHostMonitor.frx":08CA
      Left            =   180
      List            =   "frmHostMonitor.frx":08CC
      TabIndex        =   10
      Top             =   2520
      Width           =   5000
   End
   Begin VB.TextBox txtMsgDetail 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   5280
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   11
      Top             =   2520
      Width           =   7650
   End
   Begin VB.Label lblTitle 
      Alignment       =   2  '中央揃え
      BackStyle       =   0  '透明
      Caption         =   "HOST Communication Monitor"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   0
      TabIndex        =   0
      Top             =   1920
      Width           =   13665
   End
   Begin VB.Shape shpMain 
      BackStyle       =   1  '不透明
      BorderColor     =   &H000080FF&
      BorderStyle     =   6  '実線 (ふちどり)
      BorderWidth     =   5
      FillColor       =   &H0080C0FF&
      FillStyle       =   0  '塗りつぶし
      Height          =   7845
      Left            =   0
      Top             =   1560
      Width           =   13665
   End
End
Attribute VB_Name = "frmHostMonitor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：HOST通信モニター画面
' ﾌｧｲﾙ正式名：frmHostMonitor.frm
' ﾌｧｲﾙの説明：HOST通信の内容を表示するモニター画面
'
'                       FirstRev.   2009/03/31 By T.Tometsuka. 既存のHSMSCommnicationHistory.frmを改造
'                       Rev 00      2009/04/08 By T.Tometsuka. ﾘﾘｰｽ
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


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'   定数宣言 (機能設定)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Const MDEF_HM_VIEW_OLDTOP           As Boolean = False  ' 古い物が先頭ﾌﾗｸﾞ False:新が先頭  True:古が先頭
Private Const MDEF_HM_MEMORY_LISTMAX        As Long = 500       ' 履歴行数 (ｵﾝﾒﾓﾘであるため、1000行くらいまでにしておけ)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'   定数宣言 (環境調整)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Const MDEF_HM_LIST_FONT_HIGHT       As Long = 15        ' ﾘｽﾄﾃｷｽﾄの高さ(およそのﾋﾟｸｾﾙ数、見て微調整して)
Private Const MDEF_HM_DETAIL_FONT_HIGHT     As Long = 15        ' 詳細ﾃｷｽﾄの高さ(およそのﾋﾟｸｾﾙ数、見て微調整して)
Private Const MDEF_HM_ORIGINAL_HEIGHT       As Single = 10000   ' 基本ｻｲｽﾞの高さ
Private Const MDEF_HM_ORIGINAL_WIDTH        As Single = 12500   ' 基本ｻｲｽﾞの幅
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'   変数宣言
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mclsDispList                        As New StringListClass
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ShowDisplay
' 機  能：外部制御の表示開始
' 引  数：Form : ｵｰﾅｰ画面
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ShowDisplay(ByRef frmOwner As Form)

    If (frmOwner Is Nothing) Then
        Call Me.Show
    Else
        Call Me.Show(, frmOwner)
    End If
    
    Call CenterMovetoForm(Me)
    Call TopSetWindow(Me)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CMDExit_Click
' 機  能：EXITボタン処理
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub CMDExit_Click()
    
    Call Me.Hide
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：cmdScroll_Click
' 機  能：ｽｸﾛｰﾙﾊﾞｰ操作
' 引  数：既定値
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub cmdScroll_Click(Index As Integer)

    Select Case Index

        Case 0, 1
            ' 通常画面縦スクロール
            Call subChangeVScrollBarValue(Index, ListScroll(0))
            lstMsgIndex.SetFocus
            
        Case 2, 3
            ' 詳細画面縦スクロール
            Call subChangeVScrollBarValue(Index - 2, ListScroll(1))
    
    End Select

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Form_Load
' 機  能：ﾌｫｰﾑﾛｰﾄﾞ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_Load()

    Dim lngArrayTBIndex()   As Long
    Dim strArrayTBTag()     As String

    
    ReDim lngArrayTBIndex(1)
    ReDim strArrayTBTag(1)

    lngArrayTBIndex(0) = CLng(eToolFunction.eTBR_Separator)
    lngArrayTBIndex(1) = CLng(eToolFunction.eTBR_ExitSub)

    ' ツールバー初期化
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayTBIndex&, strArrayTBTag$)

    Call lstMsgIndex.Clear
    txtMsgDetail.Text = ""
    
    ' スクロールバーの初期化
    Call subChangeEnabledVScrollBar(False, cmdScroll(0), cmdScroll(1), ListScroll(0))
    Call subChangeEnabledVScrollBar(False, cmdScroll(2), cmdScroll(3), ListScroll(1))
    
    If SYS_TOUCH_PANEL_ENABLED Then
        Call zsubChangeVisibleMenu(False)
    End If

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Form_Resize
' 機  能：ﾌｫｰﾑのﾘｻｲｽﾞ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_Resize()

    Dim intTxtRows          As Integer ' 行数
    Dim intTxtLineCount     As Integer ' LineCount
    Dim blnFormPosSet       As Boolean
    
    Err.Clear: On Local Error Resume Next

    ' 全体最小ｻｲｽﾞの規制
    If Me.Width < MDEF_HM_ORIGINAL_WIDTH Then
         Me.Width = MDEF_HM_ORIGINAL_WIDTH
    End If

    If Me.Height < MDEF_HM_ORIGINAL_HEIGHT Then
        Me.Height = MDEF_HM_ORIGINAL_HEIGHT
    End If

    fraSelectLine.Visible = False
    
    ' 内側ﾍﾞｰｽの更新
    shpMain.Top = fraSelectLine.Top + (Screen.TwipsPerPixelY * 4)
    shpMain.Width = Me.ScaleWidth
    shpMain.Height = Me.ScaleHeight - (tlbMenu.Height) + (Screen.TwipsPerPixelY * 2)

    ' ﾀｲﾄﾙ行の更新
    lblTitle.Top = shpMain.Top + (Screen.TwipsPerPixelY * 2)
    lblTitle.Left = 0
    lblTitle.Width = Me.ScaleWidth

    ' 左側ﾘｽﾄの位置決め
    lstMsgIndex.Top = lblTitle.Top + lblTitle.Height
    lstMsgIndex.Height = shpMain.Height - (lblTitle.Top \ 2) - (Screen.TwipsPerPixelY * 12)
    
    ' 右側詳細ﾃｷｽﾄの位置決め
    txtMsgDetail.Top = lblTitle.Top + lblTitle.Height
    txtMsgDetail.Height = lstMsgIndex.Height
    txtMsgDetail.Width = shpMain.Width - (txtMsgDetail.Left + (Screen.TwipsPerPixelX * 12)) - ListScroll(1).Width

    ' スクロールバーのリサイズ
    Call subInitVScrollBarPos(lstMsgIndex, cmdScroll(0), cmdScroll(1), ListScroll(0), 0, -ListScroll(0).Width)
    Call subInitVScrollBarPos(txtMsgDetail, cmdScroll(2), cmdScroll(3), ListScroll(1), 0, -45)
    
    ' ﾘｽﾄ表示面積からの行数の計算
    intTxtLineCount = (lstMsgIndex.Height - 2 * Screen.TwipsPerPixelY) \ (MDEF_HM_LIST_FONT_HIGHT * Screen.TwipsPerPixelY)
    
    ' 内包ﾘｽﾄｻｲｽﾞからの行数の取得
    intTxtRows = lstMsgIndex.ListCount

    ' 選択画面スクロールバーのEnabled切替
    If intTxtRows < intTxtLineCount Then
        ' スクロールバー無効
        Call P_ScrollbarModule.subChangeEnabledVScrollBar(False, cmdScroll(0), cmdScroll(1), ListScroll(0))
    Else
        ' スクロールバー有効
        Call P_ScrollbarModule.subInitVScrollBarValue(ListScroll(0), 1, lstMsgIndex.ListCount, ListScroll(0).Value, 1, intTxtLineCount)
        Call P_ScrollbarModule.subChangeEnabledVScrollBar(True, cmdScroll(0), cmdScroll(1), ListScroll(0))
    End If


    ' ﾃｷｽﾄ表示面積からの行数の計算
    intTxtLineCount = (txtMsgDetail.Height - 2 * Screen.TwipsPerPixelY) \ (MDEF_HM_DETAIL_FONT_HIGHT * Screen.TwipsPerPixelY)
    
    ' 内包ﾃｷｽﾄｻｲｽﾞからの行数の取得
    intTxtRows = SendMessage(txtMsgDetail.hWnd, EM_GETLINECOUNT, 0, 0)

    ' 詳細画面スクロールバーのEnabled切替
    If intTxtRows < intTxtLineCount Then
        ' スクロールバー無効
        Call subChangeEnabledVScrollBar(False, cmdScroll(2), cmdScroll(3), ListScroll(1))
    Else
        ' スクロールバー有効
        Call P_ScrollbarModule.subInitVScrollBarValue(ListScroll(1), 1, intTxtRows - intTxtLineCount, 1, intTxtLineCount)
        Call subChangeEnabledVScrollBar(True, cmdScroll(2), cmdScroll(3), ListScroll(1))
    End If

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Form_KeyDown
' 機  能：ﾌｫｰﾑのｷｰ入力
' 引  数：既定値
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    
    If Shift = 0 Then
        Select Case KeyCode
            Case vbKeyEscape
                Call CMDExit_Click
        End Select
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ListScroll_Change
' 機  能：ｽｸﾛｰﾙ更新
' 引  数：既定値
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub ListScroll_Change(Index As Integer)

    Dim intLp               As Integer
    Static intOldValue(1)   As Integer
    
    
    Select Case Index
        
        Case 0
            
            ' 画面のスクロール
            With ListScroll(0)
                If .Value = .Max Then
                    ' 最下段の時
                    Call SendMessage(lstMsgIndex.hWnd, WM_VSCROLL, SB_BOTTOM, 0)
                ElseIf .Value = .Min Then
                    ' 最上段の時
                    Call SendMessage(lstMsgIndex.hWnd, WM_VSCROLL, SB_TOP, 0)
                Else
                    ' 中間行の時
                    If intOldValue(0) < .Value Then
                        ' 下スクロールボタンの時
                        Call SendMessage(lstMsgIndex.hWnd, WM_VSCROLL, SB_LINEDOWN, 1)
                    ElseIf intOldValue(0) > .Value Then
                        ' 上スクロールボタンの時
                        Call SendMessage(lstMsgIndex.hWnd, WM_VSCROLL, SB_LINEUP, 1)
                    End If
                End If
            End With
            
            ' 選択状態にセット
            If 0 <= ListScroll(0).Value Then
                If ListScroll(0).Value < lstMsgIndex.ListCount Then
                    lstMsgIndex.ListIndex = ListScroll(0).Value
                Else
                    lstMsgIndex.ListIndex = (lstMsgIndex.ListCount - 1)
                End If
            Else
                lstMsgIndex.ListIndex = 0
            End If
                
            Call lstMsgIndex_Click
    
        Case 1
            ' 詳細画面のスクロール
            Call subChangeTextBoxScroll(txtMsgDetail, ListScroll(Index).Value, intOldValue(1))
    
    End Select
    
    intOldValue(Index) = ListScroll(Index).Value

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ListScroll_Scroll
' 機  能：ｽｸﾛｰﾙ移動
' 引  数：既定値
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub ListScroll_Scroll(Index As Integer)

    Call ListScroll_Change(Index)

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：lstMsgIndex_Click
' 機  能：ﾒｯｾｰｼﾞﾘｽﾄ選択
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub lstMsgIndex_Click()

    Dim lngLine As Long
    Dim intPos  As Integer
    Dim pLine   As New StringListClass


    pLine.Delimiter = "|"
    
    intPos = lstMsgIndex.ListIndex
    If 0 <= intPos Then
        pLine.CommaText = mclsDispList.Strings(intPos)
        pLine.Delimiter = vbCrLf
        txtMsgDetail.Text = pLine.CommaText
    Else
        txtMsgDetail.Text = ""
    End If
    
    lngLine = (txtMsgDetail.Height - 2 * Screen.TwipsPerPixelY) \ (MDEF_HM_DETAIL_FONT_HIGHT * Screen.TwipsPerPixelY)

    If SendMessage(txtMsgDetail.hWnd, EM_GETLINECOUNT, 0, 0) < lngLine Then
        Call subChangeEnabledVScrollBar(False, cmdScroll(2), cmdScroll(3), ListScroll(1))
    Else
        Call subInitTextBoxScroll(ListScroll(1), txtMsgDetail, lngLine, , lngLine)
        Call subChangeEnabledVScrollBar(True, cmdScroll(2), cmdScroll(3), ListScroll(1))
    End If

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：tlbMenu_ButtonClick
' 機  能：ﾂｰﾙﾊﾞｰﾎﾞﾀﾝ処理
' 引  数：既定値
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

    Select Case Button.Tag
        Case eTBR_ExitSub
            Call CMDExit_Click
    
    End Select

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Form_QueryUnload
' 機  能：ﾌｫｰﾑｱﾝﾛｰﾄﾞ直前処理
' 引  数：既定値
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    
    Call mclsDispList.Clear
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：UpdateList
' 機  能：外部からの行追加更新
' 引  数：String : 行ﾃﾞｰﾀ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub UpdateList(ByVal strDispLine As String)

    Dim lngPos          As Long
    Dim intTxtLineCount As Integer
    Dim intTxtRows      As Integer
    Dim strList         As String
    Dim strDetail       As String
    Dim pList           As New StringListClass
    Dim pDetail         As New StringListClass
    
    
    ' 判定
    If Trim(strDispLine) = "" Then
        Exit Sub
    End If
    
    
    ' 分解
    pList.Delimiter = ","
    pList.CommaText = Trim(strDispLine)
    
    strList = pList.Strings(0)
    Call pList.Delete(0)
    
    pDetail.Delimiter = "|"
    strDetail = pList.CommaText
    

    ' 履歴数を判定して超過分を抹消
    Do While (MDEF_HM_MEMORY_LISTMAX <= mclsDispList.Count)
    
        If Not MDEF_HM_VIEW_OLDTOP Then
            ' 後方から削除
            lngPos = (mclsDispList.Count - 1)
            Call mclsDispList.Delete(mclsDispList.Count - 1)
            
            Do While (lngPos < lstMsgIndex.ListCount)
                Call lstMsgIndex.RemoveItem(lstMsgIndex.ListCount - 1)
            Loop
        Else
            ' 前方から削除
            lngPos = 0
            Call mclsDispList.Delete(lngPos)
            Call lstMsgIndex.RemoveItem(lngPos)
        End If
    Loop
        
        
    ' 追加
    If Not MDEF_HM_VIEW_OLDTOP Then
        Call mclsDispList.Insert(0, strDetail)
        Call lstMsgIndex.AddItem(strList, 0)
    Else
        Call mclsDispList.Add(strDetail)
        Call lstMsgIndex.AddItem(strList)
    End If

        
    ' ﾘｽﾄ表示面積からの行数の計算
    intTxtLineCount = (lstMsgIndex.Height - 2 * Screen.TwipsPerPixelY) \ (MDEF_HM_LIST_FONT_HIGHT * Screen.TwipsPerPixelY)
    
    ' 内包ﾘｽﾄｻｲｽﾞからの行数の取得
    intTxtRows = lstMsgIndex.ListCount

    ' 選択画面スクロールバーのEnabled切替
    If intTxtRows < intTxtLineCount Then
        ' スクロールバー無効 (表示の追加中だけに無効化される事は殆ど無いと思うが)
        Call P_ScrollbarModule.subChangeEnabledVScrollBar(False, cmdScroll(0), cmdScroll(1), ListScroll(0))
    Else
        ' スクロールバー有効
        Call P_ScrollbarModule.subInitVScrollBarValue(ListScroll(0), 1, lstMsgIndex.ListCount, ListScroll(0).Value, 1, intTxtLineCount)
        Call P_ScrollbarModule.subChangeEnabledVScrollBar(True, cmdScroll(0), cmdScroll(1), ListScroll(0))
    End If

End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubChangeVisibleMenu
' 機  能：ﾒﾆｭｰ表示操作
' 引  数：Boolean : 表示値
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubChangeVisibleMenu(ByVal blnVisible As Boolean)

    ' メニューバーの表示設定
    cmdExit.Visible = blnVisible
    
    ' フォームサイズの修正
    Me.Width = Me.Width - Me.ScaleWidth + shpMain.Left + shpMain.Width
    
End Sub

