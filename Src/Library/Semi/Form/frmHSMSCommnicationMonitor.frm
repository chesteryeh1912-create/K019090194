VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmHSMSCommunicationMonitor 
   Caption         =   "HOST COMMUNICATION MONITOR"
   ClientHeight    =   9405
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12390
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
   Icon            =   "frmHSMSCommnicationMonitor.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   2  'ﾕｰｻﾞｰ定義
   ScaleHeight     =   9405
   ScaleWidth      =   12390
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
      Left            =   11640
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   13
      Top             =   8760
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
      Left            =   11640
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   12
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
      Left            =   3300
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   10
      Top             =   8760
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
      Left            =   3300
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   9
      Top             =   2520
      Width           =   555
   End
   Begin VB.VScrollBar ListScroll 
      Height          =   6060
      Index           =   1
      Left            =   11640
      TabIndex        =   14
      Top             =   2805
      Width           =   555
   End
   Begin VB.VScrollBar ListScroll 
      Height          =   6150
      Index           =   0
      Left            =   3300
      TabIndex        =   11
      Top             =   2820
      Width           =   555
   End
   Begin MSComctlLib.ListView lvwMsgSelect 
      Height          =   6855
      Left            =   120
      TabIndex        =   0
      Top             =   2520
      Width           =   3675
      _ExtentX        =   6482
      _ExtentY        =   12091
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   0   'False
      HideSelection   =   -1  'True
      HideColumnHeaders=   -1  'True
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   16777215
      BackColor       =   0
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   0
   End
   Begin RichTextLib.RichTextBox rtxtMsgView 
      Height          =   6855
      Left            =   3960
      TabIndex        =   1
      Top             =   2520
      Width           =   8295
      _ExtentX        =   14631
      _ExtentY        =   12091
      _Version        =   393217
      BackColor       =   0
      BorderStyle     =   0
      Enabled         =   -1  'True
      HideSelection   =   0   'False
      ReadOnly        =   -1  'True
      TextRTF         =   $"frmHSMSCommnicationMonitor.frx":08CA
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  '上揃え
      Height          =   630
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   12390
      _ExtentX        =   21855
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
      TabIndex        =   4
      Top             =   795
      Width           =   12315
      Begin VB.Timer tmrReflesh 
         Left            =   10560
         Top             =   240
      End
      Begin VB.OptionButton optHostLine 
         Caption         =   "Host Line Setting"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Index           =   0
         Left            =   2160
         TabIndex        =   6
         Top             =   240
         Width           =   4455
      End
      Begin VB.OptionButton optHostLine 
         Caption         =   "EDA Line Setting"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Index           =   1
         Left            =   6840
         TabIndex        =   5
         Top             =   240
         Width           =   4335
      End
      Begin Threed.SSCommand CMDExit 
         Cancel          =   -1  'True
         Height          =   495
         Left            =   80
         TabIndex        =   7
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
   Begin VB.Label lblEQName 
      Alignment       =   2  '中央揃え
      BackStyle       =   0  '透明
      BorderStyle     =   1  '実線
      Caption         =   "Label2"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   9600
      TabIndex        =   3
      Top             =   1920
      Width           =   2295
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
      TabIndex        =   2
      Top             =   1920
      Width           =   12255
   End
   Begin VB.Shape shpMain 
      BackStyle       =   1  '不透明
      BorderColor     =   &H000080FF&
      BorderStyle     =   6  '実線 (ふちどり)
      BorderWidth     =   5
      FillColor       =   &H0080C0FF&
      FillStyle       =   0  '塗りつぶし
      Height          =   7935
      Left            =   0
      Top             =   1560
      Width           =   12375
   End
End
Attribute VB_Name = "frmHSMSCommunicationMonitor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           frmHSMSCommunicationHistory       HSMSCommnicationHistory.frm
'           (MES,QC兼用)
'
'                               First Revision  Y.Hirami   2003/10/14
'                               Second Revision Y.Hirami   2004/06/22 *Replace SDI*
'
' =============================================================================
Option Explicit
'
'==============================================================================
'   定数宣言
'==============================================================================
Private Const MDEF_RTXT_RMARGIN As Integer = 98     ' Library生成が1行98文字の為
Private Const MDEF_RTXT_ROWS    As Integer = 30     ' 表示行数
'
'======================================================================
'   enum
'======================================================================
Private Enum enumToolbar                                ' Command Button
    eSeparator1 = 1&
    eExit
End Enum
'
'======================================================================
'   Private
'======================================================================
Private mstrEqName      As String
Private mintMyIndex     As Integer
Private mblnLoading     As Boolean
Private mblnNoScroll    As Boolean
'
Private mintFirstWidth  As Integer
Private mintFirstHeight As Integer
Private mstrTitleBuf()  As String
Private mstrDataBuf()   As String
Private mintMsgStartPos As Integer
Private mintRefreshFlag As Integer

Private m_intFormTopReal                As Integer      ' Form Top Real値
Private m_intFormLeftReal               As Integer      ' Form Left Real値
'----------------------------------------------------------------------------

Private Sub CMDExit_Click()
    Unload Me
End Sub
'----------------------------------------------------------------------------

Private Sub cmdScroll_Click(Index As Integer)

    Select Case Index

    Case 0, 1
        ' 通常画面縦スクロール
        Call subChangeVScrollBarValue(Index, ListScroll(0))
        lvwMsgSelect.SetFocus
    Case 2, 3
        ' 詳細画面縦スクロール
        Call subChangeVScrollBarValue(Index - 2, ListScroll(1))
    End Select

End Sub
'----------------------------------------------------------------------------

Private Sub Form_Load()
    '
    Dim lngArrayIndex()     As Long
    Dim strTitle            As String
    Dim strArrayTag()       As String
    '
    ' ツールバーのボタン割り当て
    Dim lngArrayTBIndex()     As Long
    Dim strArrayTBTag()       As String

    ReDim lngArrayTBIndex&(1)
    ReDim strArrayTBTag$(1)

    lngArrayTBIndex&(0) = eTBR_Separator
    lngArrayTBIndex&(1) = eTBR_ExitSub

    ' ツールバー初期化
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayTBIndex&, strArrayTBTag$)
    '
    ReDim lngArrayIndex&(1)
    ReDim strArrayTag$(1)
    '
    mblnLoading = True
    '
    
    lblEQName = "- " & mstrEqName$ & " -"
    
    '
    mintFirstWidth = Me.Width
    mintFirstHeight = Me.Height
    '
    lvwMsgSelect.ColumnHeaders.Add
    lvwMsgSelect.ColumnHeaders(1).Width = lvwMsgSelect.Width - 300
    ' List Clear
    lvwMsgSelect.ListItems.Clear
    
    ' スクロールバーの初期化
    Call subChangeEnabledVScrollBar(False, cmdScroll(0), cmdScroll(1), ListScroll(0))
    Call subChangeEnabledVScrollBar(False, cmdScroll(2), cmdScroll(3), ListScroll(1))
    
    optHostLine(0).Caption = "EAP PORT1 Log"
    optHostLine(1).Caption = "EAP PORT2 Log"
    optHostLine(0).Value = True
    '
    mintRefreshFlag = 100
    '
    tmrReflesh.Interval = 1000
    tmrReflesh.Enabled = True
    
    Call CenterMovetoForm(Me)
    Call TopSetWindow(Me)

    ' ツールバーのボタン割り当て
    If SYS_TOUCH_PANEL_ENABLED Then
        Call subChangeVisibleMenu(False)
    End If

End Sub
'-----------------------------------------------------------------------

Private Sub Form_Resize()
    '
    Dim intRtxtRows         As Integer ' rtxtMsgViewの行数
    Dim intRtxtLineCount    As Integer ' rtxtMsgViewのLineCount
    Dim blnFormPosSet       As Boolean
    
    Err.Clear: On Local Error Resume Next
    '
    If Me.Width < mintFirstWidth Then
        If m_intFormLeftReal <> Me.Left Then blnFormPosSet = True
        Call subMinimumSizeFixationWidth(Me, mintFirstWidth, Me.Width, blnFormPosSet)
         Me.Width = mintFirstWidth
    End If
    '
    blnFormPosSet = False
        
    If Me.Height < mintFirstHeight Then
        If m_intFormTopReal <> Me.Top Then blnFormPosSet = True
            
        Call subMinimumSizeFixation(Me, mintFirstHeight, Me.Height, blnFormPosSet)
        Me.Height = mintFirstHeight
    End If
    '
    fraSelectLine.Visible = False
    shpMain.Top = fraSelectLine.Top + 60
    shpMain.Width = Me.ScaleWidth
    shpMain.Height = Me.ScaleHeight - (tlbMenu.Height) + 30
    '
    lblTitle.Top = shpMain.Top + 30
    lblTitle.Left = 0
    lblTitle.Width = Me.ScaleWidth
    '
    rtxtMsgView.Width = shpMain.Width - (lvwMsgSelect.Left + lvwMsgSelect.Width) _
        - (rtxtMsgView.Left - (lvwMsgSelect.Left + lvwMsgSelect.Width)) - lvwMsgSelect.Left
    lblEQName.Left = shpMain.Width - lblEQName.Width - (shpMain.Width - rtxtMsgView.Left - rtxtMsgView.Width)
    '
    rtxtMsgView.Top = lblTitle.Top + lblTitle.Height
    rtxtMsgView.Height = shpMain.Height - (lblTitle.Top \ 2) - 180
    lvwMsgSelect.Top = rtxtMsgView.Top
    lvwMsgSelect.Height = shpMain.Height - (lblTitle.Top \ 2) - 180
    lvwMsgSelect.Width = 3795

    ' スクロールバーのリサイズ
    Call subInitVScrollBarPos(lvwMsgSelect, cmdScroll(0), cmdScroll(1), ListScroll(0), 0, -ListScroll(0).Width)
    Call subInitVScrollBarPos(rtxtMsgView, cmdScroll(2), cmdScroll(3), ListScroll(1), 0, -ListScroll(1).Width)

    ' 選択画面スクロールバーのEnabled切替
    If lvwMsgSelect.ListItems.Count < (lvwMsgSelect.Height - 2 * m_Screen.sngTwipsPerPixelY) \ (17 * m_Screen.sngTwipsPerPixelY) Then
        ' スクロールバー無効
        Call P_ScrollbarModule.subChangeEnabledVScrollBar(False, cmdScroll(0), cmdScroll(1), ListScroll(0))
    Else
        ' スクロールバー有効
        Call P_ScrollbarModule.subInitVScrollBarValue(ListScroll(0), 1, lvwMsgSelect.ListItems.Count, ListScroll(0).Value, 1, (lvwMsgSelect.Height - 2 * m_Screen.sngTwipsPerPixelY) \ (15 * m_Screen.sngTwipsPerPixelY))
        Call P_ScrollbarModule.subChangeEnabledVScrollBar(True, cmdScroll(0), cmdScroll(1), ListScroll(0))
    End If

    ' 詳細画面スクロールバーのEnabled切替
    intRtxtRows = SendMessage(rtxtMsgView.hWnd, EM_GETLINECOUNT, 0, 0)

    intRtxtLineCount = (rtxtMsgView.Height - 2 * m_Screen.sngTwipsPerPixelY) \ (15 * m_Screen.sngTwipsPerPixelY)
    
    If intRtxtRows < intRtxtLineCount Then
        ' スクロールバー無効
        Call subChangeEnabledVScrollBar(False, cmdScroll(2), cmdScroll(3), ListScroll(1))
    Else
        ' スクロールバー有効
        Call P_ScrollbarModule.subInitVScrollBarValue(ListScroll(1), 1, SendMessage(rtxtMsgView.hWnd, EM_GETLINECOUNT, 0, 0) - (rtxtMsgView.Height - 2 * m_Screen.sngTwipsPerPixelY) \ (17 * m_Screen.sngTwipsPerPixelY), ListScroll(1).Value, 1, (rtxtMsgView.Height - 2 * m_Screen.sngTwipsPerPixelY) \ (15 * m_Screen.sngTwipsPerPixelY))
        Call subChangeEnabledVScrollBar(True, cmdScroll(2), cmdScroll(3), ListScroll(1))
    End If
    '
End Sub
'-----------------------------------------------------------------------

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If Shift = 0 Then
        Select Case KeyCode
            Case vbKeyEscape
                Unload Me
        End Select
    End If
End Sub
'-----------------------------------------------------------------------

Public Property Let DisplayEquipmentName(ByRef strValue As String)
    mstrEqName$ = Trim$(strValue$)
End Property
'-----------------------------------------------------------------------

Public Property Get DisplayEquipmentName() As String
    DisplayEquipmentName = mstrEqName$
End Property
'-----------------------------------------------------------------------

Public Property Let HSMSEqIndex(ByVal Index As Integer)
    mintMyIndex% = Index
    optHostLine(Index - 1).Value = True

End Property
'-----------------------------------------------------------------------

Public Property Get HSMSEqIndex() As Integer
    HSMSEqIndex = mintMyIndex%
End Property
'-----------------------------------------------------------------------

Public Property Let LoadState(ByRef blnValue As Boolean)
    mblnLoading = blnValue
End Property
'-----------------------------------------------------------------------

Public Property Get LoadState() As Boolean
    LoadState = mblnLoading
End Property
'-----------------------------------------------------------------------

Private Sub ListScroll_Change(Index As Integer)

    Dim intLp               As Integer
    
    Static intOldValue(1)   As Integer
    
    If Not mblnNoScroll Then
    Select Case Index
    Case 0
        ' 画面のスクロール
        With ListScroll(0)
            If .Value = .Max Then
                ' 最下段の時
                Call P_ScrollbarModule.subChangeListViewScroll(frmHSMSCommunicationMonitor, lvwMsgSelect, WM_VSCROLL&, SB_BOTTOM)
            ElseIf .Value = .Min Then
                ' 最上段の時
                Call P_ScrollbarModule.subChangeListViewScroll(frmHSMSCommunicationMonitor, lvwMsgSelect, WM_VSCROLL&, SB_TOP)
            Else
                ' 中間行の時
                If intOldValue(0) < .Value Then
                    ' 下スクロールボタンの時
                    Call P_ScrollbarModule.subChangeListViewLineScroll(frmHSMSCommunicationMonitor, lvwMsgSelect, WM_VSCROLL&, SB_LINEDOWN&, 1)
                ElseIf intOldValue(0) > .Value Then
                    ' 上スクロールボタンの時
                    Call P_ScrollbarModule.subChangeListViewLineScroll(frmHSMSCommunicationMonitor, lvwMsgSelect, WM_VSCROLL&, SB_LINEUP&, 1)
                End If
            End If
        End With
        ' 選択状態にセット
        With lvwMsgSelect
            Set .SelectedItem = .ListItems(ListScroll(0).Value)
            .ListItems(ListScroll(0).Value).Selected = True
            Call lvwMsgSelect_ItemClick(.SelectedItem)
        End With

    Case 1
        ' 詳細画面のスクロール
        Call subChangeTextBoxScroll(rtxtMsgView, ListScroll(Index).Value, intOldValue(1))
    End Select
    End If
    
    intOldValue(Index) = ListScroll(Index).Value

End Sub
'----------------------------------------------------------------------------

Private Sub ListScroll_Scroll(Index As Integer)

    Call ListScroll_Change(Index)

End Sub
'----------------------------------------------------------------------------

' ツールバー処理
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)

    Select Case Button.Tag
        Case eTBR_ExitSub
            Call CMDExit_Click
    End Select

End Sub
'------------------------------------------------------------------------------

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Dim frmObj          As Form
    Dim intCount        As Integer
    '
    intCount = 0
    For Each frmObj In Forms
        If TypeOf frmObj Is frmHSMSCommunicationMonitor Then
            intCount = intCount + 1
        End If
    Next frmObj
    '
    mblnLoading = False
    '
    If intCount <= 1 Then
        ' Form Not Active通知
        'Call subSetFunctionActiveFlag(efcMonHSMSCommunication&, efaNotActive)
    End If
    '
End Sub
'------------------------------------------------------------------------------


Private Sub tmrReflesh_Timer()
    
    Err.Clear: On Local Error Resume Next
    
    m_intFormTopReal = Me.Top
    m_intFormLeftReal = Me.Left
    '
    If mintRefreshFlag% <> 0 Then
        Call subSetMsgList
        mintRefreshFlag% = 0
    End If
    '
End Sub
'------------------------------------------------------------------------------

Private Sub subSetMsgList()
    Dim intLoop As Integer
    Dim intI1   As Integer
    Dim intMax  As Integer
    
    Dim intCount As Integer
    '
    ' List Clear
    lvwMsgSelect.ListItems.Clear
    Call P_ScrollbarModule.subChangeEnabledVScrollBar(False, cmdScroll(0), cmdScroll(1), ListScroll(0))
    '
    intI1% = mintMsgStartPos%
    If intI1% > 0 Then
        intMax% = UBound(mstrTitleBuf())
        For intLoop% = 1 To intMax%
            If Len(Trim$(mstrTitleBuf(intI1%))) > 0 Then
                '
                lvwMsgSelect.ListItems.Add intLoop, , mstrTitleBuf$(intI1%)
                lvwMsgSelect.ListItems(intLoop).Tag = CStr(intI1%)
                '
                If InStr(mstrTitleBuf(intI1%), "SEND") <> 0 Then
                    lvwMsgSelect.ListItems(intLoop).ForeColor = QBColor(11)
                ElseIf InStr(mstrTitleBuf(intI1%), "RECV") <> 0 Then
                    lvwMsgSelect.ListItems(intLoop).ForeColor = QBColor(13)
                Else
                    lvwMsgSelect.ListItems(intLoop).ForeColor = QBColor(12)
                End If
            Else
                ' スクロールバーの初期化とEnabledの切替(Item.TagとスクロールバーのValueを同期)
                With lvwMsgSelect
                    If 0 < .ListItems.Count Then
                        
                        intCount = (.Height - 2 * m_Screen.sngTwipsPerPixelY) \ .ListItems(.ListItems.Count).Height     ' 表示行数
                        
                        If intCount < .ListItems.Count Then
                            Call P_ScrollbarModule.subInitVScrollBarValue(ListScroll(0), 1, .ListItems.Count, 1, 1, intCount)
                            Call P_ScrollbarModule.subChangeEnabledVScrollBar(True, cmdScroll(0), cmdScroll(1), ListScroll(0))
                        End If
                    End If
                End With
                
                Exit For
            End If
            '
            intI1% = intI1% - 1
            If intI1% <= 0 Then
                intI1% = UBound(mstrTitleBuf())
            End If
            '
        Next intLoop%
        If 0 < lvwMsgSelect.ListItems.Count Then
            
            intCount = (lvwMsgSelect.Height - 2 * m_Screen.sngTwipsPerPixelY) \ lvwMsgSelect.ListItems(lvwMsgSelect.ListItems.Count).Height     ' 表示行数
            
            If intCount < lvwMsgSelect.ListItems.Count Then
                ' 初期化時はスクロールしない
                mblnNoScroll = True
                Call P_ScrollbarModule.subInitVScrollBarValue(ListScroll(0), 1, lvwMsgSelect.ListItems.Count, 1, 1, intCount)
                mblnNoScroll = False
                Call P_ScrollbarModule.subChangeEnabledVScrollBar(True, cmdScroll(0), cmdScroll(1), ListScroll(0))
            End If
        End If
    End If
    '
End Sub
'------------------------------------------------------------------------------

Private Sub lvwMsgSelect_ItemClick(ByVal Item As MSComctlLib.ListItem)

    Dim intPos          As Integer
    Dim intLVLineCount  As Integer

    intPos% = Item.Tag
    rtxtMsgView.RightMargin = Me.TextWidth(String$(MDEF_RTXT_RMARGIN%, "W"))
    rtxtMsgView.Text = mstrDataBuf$(intPos%)
    rtxtMsgView.SelStart = 0
    rtxtMsgView.SelLength = Len(rtxtMsgView.Text)
    rtxtMsgView.SelColor = RGB(255, 255, 255)
    rtxtMsgView.SelLength = 0

    ' 詳細画面の行数(EM_GETLINECOUNT)によってスクロールバーを表示させる
    
    If SendMessage(rtxtMsgView.hWnd, EM_GETLINECOUNT, 0, 0) <= (lvwMsgSelect.Height - 2 * m_Screen.sngTwipsPerPixelY) \ (15 * m_Screen.sngTwipsPerPixelY) Then
        
        Call subChangeEnabledVScrollBar(False, cmdScroll(2), cmdScroll(3), ListScroll(1))
    Else

        Call subInitTextBoxScroll(ListScroll(1), rtxtMsgView, MDEF_RTXT_ROWS, 1, _
                            (lvwMsgSelect.Height - 2 * m_Screen.sngTwipsPerPixelY) \ (15 * m_Screen.sngTwipsPerPixelY))
        Call subChangeEnabledVScrollBar(True, cmdScroll(2), cmdScroll(3), ListScroll(1))
    End If
    '
    ' HSMS画面のスクロールバーのValue値の同期(行スクロールなし)
    If ListScroll(0).Min <= Item.Index And Item.Index <= ListScroll(0).Max Then
        mblnNoScroll = True
        ListScroll(0).Value = Item.Index
        mblnNoScroll = False
    End If
    
End Sub
'------------------------------------------------------------------------------

Private Sub optHostLine_Click(Index As Integer)

    Select Case True
    Case optHostLine(0).Value
        mintMyIndex = 1
        mstrEqName$ = "EAP PORT1"
    Case optHostLine(1).Value
        mintMyIndex = 2
        mstrEqName$ = "EAP PORT2"
    End Select

    lblEQName = "- " & mstrEqName$ & " -"
    
    ' List Clear
    lvwMsgSelect.ListItems.Clear
    rtxtMsgView.Text = ""

    mintRefreshFlag% = 100
    
    Call tmrReflesh_Timer

End Sub
'----------------------------------------------------------------------------

' メニューの表示切替
Private Sub subChangeVisibleMenu(ByVal blnVisible As Boolean)

    ' メニューバーの表示設定
    CMDExit.Visible = blnVisible
    
    ' フォームサイズの修正
    Me.Width = Me.Width - Me.ScaleWidth + shpMain.Left + shpMain.Width
    
End Sub
'----------------------------------------------------------------------------



