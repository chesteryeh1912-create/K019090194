VERSION 5.00
Object = "{D76D7130-4A96-11D3-BD95-D296DC2DD072}#1.0#0"; "Vsflex7D.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmObjectView 
   BorderStyle     =   3  '固定ﾀﾞｲｱﾛｸﾞ
   Caption         =   "OBJECT VIEWER"
   ClientHeight    =   5655
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10365
   ControlBox      =   0   'False
   Icon            =   "frmObjectView.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5655
   ScaleWidth      =   10365
   StartUpPosition =   2  '画面の中央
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
      Left            =   5895
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   4
      Top             =   1170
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
      Left            =   5895
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   3
      Top             =   3210
      Width           =   555
   End
   Begin VB.VScrollBar VScrollBar 
      Height          =   2655
      LargeChange     =   7
      Left            =   5310
      SmallChange     =   7
      TabIndex        =   2
      Top             =   1755
      Visible         =   0   'False
      Width           =   555
   End
   Begin VSFlex7DAOCtl.VSFlexGrid fgrdGrid 
      Height          =   4335
      Index           =   0
      Left            =   1800
      TabIndex        =   1
      Top             =   1170
      Width           =   3495
      _cx             =   6165
      _cy             =   7646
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
      BackColor       =   -2147483645
      ForeColor       =   -2147483640
      BackColorFixed  =   -2147483633
      ForeColorFixed  =   -2147483630
      BackColorSel    =   -2147483635
      ForeColorSel    =   -2147483634
      BackColorBkg    =   -2147483636
      BackColorAlternate=   -2147483645
      GridColor       =   -2147483633
      GridColorFixed  =   -2147483632
      TreeColor       =   -2147483632
      FloodColor      =   192
      SheetBorder     =   -2147483642
      FocusRect       =   1
      HighLight       =   1
      AllowSelection  =   -1  'True
      AllowBigSelection=   -1  'True
      AllowUserResizing=   0
      SelectionMode   =   0
      GridLines       =   1
      GridLinesFixed  =   2
      GridLineWidth   =   1
      Rows            =   50
      Cols            =   3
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
      VirtualData     =   -1  'True
      ComboSearch     =   3
      AutoSizeMouse   =   -1  'True
      FrozenRows      =   0
      FrozenCols      =   0
      AllowUserFreezing=   0
      BackColorFrozen =   0
      ForeColorFrozen =   0
      WallPaperAlignment=   9
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  '上揃え
      Height          =   615
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10365
      _ExtentX        =   18283
      _ExtentY        =   1085
      ButtonWidth     =   609
      ButtonHeight    =   926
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
   Begin VB.Timer timTimer 
      Left            =   0
      Top             =   600
   End
End
Attribute VB_Name = "frmObjectView"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ウェハー剥離装置
'
'           [ Object Viewer Code Module ]
'
'           オブジェクト表示処理
'
'----------------------------------------------------------------------------
'
'                                                           GEM300対応
'
'============================================================================
Option Explicit

Private Const BATHNAME_COL_POS              As Integer = 0
Private Const BATCHID_COL_POS               As Integer = 1
Private Const GRID_COLMAX                   As Integer = 6
Private Const GRID_ROW_INIT                 As Integer = 1
Private Const GRID_RECORDMAX                As Integer = 99
Private Const NO_TITLE                      As String = "No."
Private Const PJID_TITLE                    As String = "ProcessJobID"
Private Const CJID_TITLE                    As String = "ControlJobID"
Private Const LP_TITLE                      As String = "LP Carrier ID"
Private Const PJ_STATE_TITLE                As String = "PJ State"
Private Const CJ_STATE_TITLE                As String = "CJ State"
Private Const COL_WIDTH_SIZE                As Integer = 2200
Private Const SCAN_INTERVAL                 As Integer = 3000       ' 3秒
Private Const GRID_LINEVIEW_MAX             As Integer = 3

Private intBatchNumber()                    As Integer
' -----------------------------------------------------------------------

Private Sub Form_Load()
    
    ' ツールバーのボタン割り当て
    Dim lngArrayIndex()     As Long
    Dim strArrayTag()       As String

    ReDim lngArrayIndex&(1)
    ReDim strArrayTag$(1)

    lngArrayIndex&(0) = eTBR_Separator
    lngArrayIndex&(1) = eTBR_ExitSub

    ' ツールバー初期化
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&, strArrayTag$)

    ' Grid初期化
    Call subGridInitialize
    With fgrdGrid(0&)
        .Width = .Width + 400
        .Left = 100
        .Top = tlbMenu.Height + 500

        .AllowSelection = False     ' 複数選択不可
    End With
    
    Call P_ScrollbarModule.subInitVScrollButtonIcon(cmdScroll(0), cmdScroll(1))
    
    Me.Width = fgrdGrid(0&).Left * 2 + fgrdGrid(0&).Width
    Me.Height = tlbMenu.Height + fgrdGrid(0&).Top + fgrdGrid(0&).Height

    Call timTimer_Timer

    Call TopSetWindow(Me)

    timTimer.Interval = SCAN_INTERVAL%

End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)

    Call OperationKeyPanelService(KeyCode%, Shift%)

    If KeyCode = vbKeyEscape Then
        Unload Me
    End If

End Sub

Private Sub subGridInitialize()

    Dim intLp           As Integer

    With fgrdGrid(0&)
        .Width = 0

        .Cols = GRID_COLMAX                                     ' 列数設定
        .Rows& = GRID_ROW_INIT                                   ' 行数設定(初期化)

        ' Title設定
        .TextMatrix$(0, 0) = NO_TITLE$
        .TextMatrix$(0, 1) = PJID_TITLE$
        .TextMatrix$(0, 2) = CJID_TITLE$
        .TextMatrix$(0, 3) = LP_TITLE$
        .TextMatrix$(0, 4) = PJ_STATE_TITLE$
        .TextMatrix$(0, 5) = CJ_STATE_TITLE$
        .FixedCols = 0                                          ' 固定列'1'
        .FixedAlignment(0) = flexAlignLeftCenter
        .FixedAlignment(1) = flexAlignLeftCenter
        .FixedAlignment(2) = flexAlignLeftCenter
        .FixedAlignment(3) = flexAlignLeftCenter
        .FixedAlignment(4) = flexAlignLeftCenter
        .FixedAlignment(5) = flexAlignLeftCenter
        
        .ColAlignment(0) = flexAlignRightCenter
        .ColAlignment(1) = flexAlignLeftCenter
        .ColAlignment(2) = flexAlignLeftCenter
        .ColAlignment(3) = flexAlignLeftCenter
        .ColAlignment(4) = flexAlignLeftCenter
        .ColAlignment(5) = flexAlignLeftCenter
        '
        .ColWidth&(0) = 500
        .ColWidth&(1) = 2400
        .ColWidth&(2) = 2400
        .ColWidth&(3) = 1800
        .ColWidth&(4) = 2200
        .ColWidth&(5) = 2200
        For intLp% = 0 To .Cols - 1
            .Width = .Width + .ColWidth&(intLp%)
        Next intLp%

        .FontBold = True
        .Height = .Height + 10
        .BackColor = &HFF0000
        .BackColorSel = &HFF0000
        .BackColorBkg = &HC0FFFF                                ' セル以外の背景色
        .ForeColor = vbWhite
        .ForeColorSel = vbWhite
        .Editable = False                                       ' エディット不可

    End With
End Sub

Private Sub subObjectDataDraw()

    Dim intLp1                  As Integer
    Dim intRowCount             As Integer
    Dim intCount                As Integer
    Dim typObjectViewData       As HostObjectViewType

    Call GetObjectViewData(typObjectViewData)
    
    intCount% = typObjectViewData.intCount%

    fgrdGrid(0&).Rows& = intCount% + 1
    For intLp1% = 1 To intCount%

        Call subDataRedraw(intLp1%, typObjectViewData.typObJView(intLp1%))
        
    Next intLp1%

    intRowCount% = intCount%
    
    ' FormSize調整
    With Me
        VScrollBar.Visible = True
        cmdScroll(0).Visible = True
        cmdScroll(1).Visible = True
        
        .Width = fgrdGrid(0).Left + fgrdGrid(0).Width + VScrollBar.Width + fgrdGrid(0).Left - 250
        VScrollBar.Left = fgrdGrid(0).Left + fgrdGrid(0).Width - 360
        VScrollBar.Min = 1
        VScrollBar.Max = intRowCount%
        VScrollBar.Top = fgrdGrid(0).Top + (cmdScroll(0).Height / 2) + 15
        VScrollBar.Height = fgrdGrid(0).Height - cmdScroll(0).Height - 45
        
        cmdScroll(0).Top = fgrdGrid(0).Top
        cmdScroll(0).Left = VScrollBar.Left
        cmdScroll(1).Top = fgrdGrid(0).Top + fgrdGrid(0).Height - cmdScroll(1).Height
        cmdScroll(1).Left = VScrollBar.Left
            
        If intRowCount% > ((fgrdGrid(0).Height / fgrdGrid(0).RowHeight(0)) \ 2) Then
            cmdScroll(0).Enabled = True
            cmdScroll(1).Enabled = True
        Else
            VScrollBar.Enabled = False
            cmdScroll(0).Enabled = False
            cmdScroll(1).Enabled = False
        End If
    End With

End Sub

Private Sub subDataRedraw(intRow As Integer, typObJViewItem As HostObjectViewItemType)

    Dim strOn       As String

    fgrdGrid(0&).TextMatrix$(intRow, 0) = intRow%
    fgrdGrid(0&).TextMatrix$(intRow, 1) = typObJViewItem.strProcJobID$
    fgrdGrid(0&).TextMatrix$(intRow, 2) = typObJViewItem.strCtrlJobID$
    fgrdGrid(0&).TextMatrix$(intRow, 3) = typObJViewItem.strLPCarrierID$
    fgrdGrid(0&).TextMatrix$(intRow, 4) = typObJViewItem.strPJState$
    fgrdGrid(0&).TextMatrix$(intRow, 5) = typObJViewItem.strCJState$

    ' 行高さを調整する
    fgrdGrid(0&).RowHeight&(intRow) = fgrdGrid(0&).RowHeight&(0) * 2

End Sub

Private Sub timTimer_Timer()
    
    timTimer.Enabled = False
    
    ' オブジェクトデータを検索し、表示する
    Call GetAllProcJobData
    Call subObjectDataDraw
    
    timTimer.Enabled = True

End Sub

Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Tag
        Case eTBR_ExitSub
            Call ModeItem_Click(1)
    End Select
End Sub

' メニュー処理
Private Sub ModeItem_Click(intIndex As Integer)
    '
    Select Case intIndex%
        Case 1
            Unload Me
    End Select
    '
End Sub

Private Sub cmdScroll_Click(Index As Integer)

    Call subChangeVScrollBarValue(Index, VScrollBar)
    
End Sub

Private Sub VScrollBar_Change()

    Call subVScrollGrid(fgrdGrid(0), VScrollBar)

End Sub

Private Sub VScrollBar_Scroll()

    Call subVScrollGrid(fgrdGrid(0), VScrollBar)
    
End Sub
