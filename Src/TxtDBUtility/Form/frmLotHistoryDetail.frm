VERSION 5.00
Object = "{D76D7128-4A96-11D3-BD95-D296DC2DD072}#1.0#0"; "vsflex7.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmLotHistoryDetail 
   BorderStyle     =   1  '³æ½u©T©w
   Caption         =   "LOT HISTORY DETAIL"
   ClientHeight    =   9360
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   14760
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Courier"
      Size            =   15
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9360
   ScaleWidth      =   14760
   Begin Threed.SSPanel Dummy 
      Height          =   555
      Left            =   14220
      TabIndex        =   10
      Top             =   8760
      Width           =   555
      _Version        =   65536
      _ExtentX        =   979
      _ExtentY        =   979
      _StockProps     =   15
      ForeColor       =   -2147483640
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   13.5
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   2
      BorderWidth     =   1
      BevelInner      =   1
   End
   Begin VB.CommandButton cmdHScroll 
      Caption         =   "?"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   20.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Index           =   0
      Left            =   240
      Style           =   1  '¹Ï¤ù¥~Æ[
      TabIndex        =   9
      Top             =   8760
      Width           =   555
   End
   Begin VB.CommandButton cmdHScroll 
      Caption         =   "?"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   20.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Index           =   1
      Left            =   8640
      Style           =   1  '¹Ï¤ù¥~Æ[
      TabIndex        =   8
      Top             =   8760
      Width           =   555
   End
   Begin VB.HScrollBar barHSlide 
      Height          =   555
      Left            =   60
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   8760
      Width           =   8775
   End
   Begin VB.CommandButton cmdScroll 
      Caption         =   "È"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   20.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Index           =   0
      Left            =   14220
      Style           =   1  '¹Ï¤ù¥~Æ[
      TabIndex        =   6
      Top             =   1980
      Width           =   555
   End
   Begin VB.CommandButton cmdScroll 
      Caption         =   "É"
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   20.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Index           =   1
      Left            =   14220
      Style           =   1  '¹Ï¤ù¥~Æ[
      TabIndex        =   5
      Top             =   8160
      Width           =   555
   End
   Begin VB.VScrollBar barSlide 
      Height          =   6330
      Left            =   14220
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   2040
      Width           =   555
   End
   Begin VSFlex7Ctl.VSFlexGrid vfgListView 
      Height          =   6810
      Left            =   45
      TabIndex        =   0
      Top             =   1800
      Width           =   14145
      _cx             =   24950
      _cy             =   12012
      _ConvInfo       =   1
      Appearance      =   1
      BorderStyle     =   1
      Enabled         =   -1  'True
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   12
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MousePointer    =   0
      BackColor       =   12648384
      ForeColor       =   0
      BackColorFixed  =   12632256
      ForeColorFixed  =   0
      BackColorSel    =   32768
      ForeColorSel    =   -2147483634
      BackColorBkg    =   12648447
      BackColorAlternate=   16777215
      GridColor       =   -2147483633
      GridColorFixed  =   0
      TreeColor       =   -2147483632
      FloodColor      =   192
      SheetBorder     =   -2147483642
      FocusRect       =   1
      HighLight       =   1
      AllowSelection  =   0   'False
      AllowBigSelection=   -1  'True
      AllowUserResizing=   0
      SelectionMode   =   3
      GridLines       =   1
      GridLinesFixed  =   2
      GridLineWidth   =   1
      Rows            =   1
      Cols            =   3
      FixedRows       =   1
      FixedCols       =   0
      RowHeightMin    =   0
      RowHeightMax    =   0
      ColWidthMin     =   0
      ColWidthMax     =   0
      ExtendLastCol   =   0   'False
      FormatString    =   ""
      ScrollTrack     =   -1  'True
      ScrollBars      =   3
      ScrollTips      =   -1  'True
      MergeCells      =   0
      MergeCompare    =   0
      AutoResize      =   -1  'True
      AutoSizeMode    =   0
      AutoSearch      =   0
      AutoSearchDelay =   2
      MultiTotals     =   0   'False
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
      ShowComboButton =   0
      WordWrap        =   0   'False
      TextStyle       =   0
      TextStyleFixed  =   0
      OleDragMode     =   0
      OleDropMode     =   0
      DataMode        =   0
      VirtualData     =   -1  'True
      DataMember      =   ""
      ComboSearch     =   3
      AutoSizeMouse   =   -1  'True
      FrozenRows      =   0
      FrozenCols      =   0
      AllowUserFreezing=   0
      BackColorFrozen =   0
      ForeColorFrozen =   0
      WallPaperAlignment=   9
   End
   Begin VB.Frame fraSearchCondition 
      BeginProperty Font 
         Name            =   "MS PGothic"
         Size            =   14.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   870
      Left            =   60
      TabIndex        =   2
      Top             =   840
      Width           =   14670
      Begin VB.Label lblOpTitle 
         Alignment       =   2  '¸m¤¤¹ï»ô
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  '³æ½u©T©w
         Caption         =   "Lot History Detail"
         BeginProperty Font 
            Name            =   "MS PGothic"
            Size            =   20.25
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   9360
         TabIndex        =   4
         Top             =   300
         Width           =   5115
      End
   End
   Begin MSComctlLib.Toolbar tlbMenu 
      Align           =   1  '¹ï»ôªí³æ¤W¤è
      Height          =   630
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   14760
      _ExtentX        =   26035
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
   Begin Threed.SSPanel SSPanel1 
      Height          =   555
      Left            =   0
      TabIndex        =   11
      Top             =   0
      Width           =   555
      _Version        =   65536
      _ExtentX        =   979
      _ExtentY        =   979
      _StockProps     =   15
      ForeColor       =   -2147483640
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   13.5
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   2
      BorderWidth     =   1
      BevelInner      =   1
   End
End
Attribute VB_Name = "frmLotHistoryDetail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'       LotHistoryDetail     frmLotHistoryDetail.frm
'
'           LotHistoryÚ×•\¦Form
'
' =============================================================================
Option Explicit

' =============================================================================
'   \‘¢‘ÌéŒ¾
' =============================================================================
' =============================================================================
'   ’è”éŒ¾
' =============================================================================
' =============================================================================
'   •Ï”éŒ¾
' =============================================================================
Private m_strDetailFile         As String
Private m_strTitle              As String
Private m_lngGridWidth          As Long
'------------------------------------------------------------------------------

' Ú×•\¦‚·‚éƒtƒ@ƒCƒ‹‚ÌêŠ
Public Property Let ptyDetailFile(strDetailFile As String)
    '
    m_strDetailFile$ = strDetailFile$
    '
End Property
'------------------------------------------------------------------------------

Private Sub Form_Load()
    Dim intLp1              As Integer
    Dim lngArrayIndex()     As Long
    Dim strArrayTag()       As String
    '
    ReDim lngArrayIndex&(1)
    ReDim strArrayTag$(1)
    '
    lngArrayIndex&(0) = eTBR_Separator
    lngArrayIndex&(1) = eTBR_ExitSub
    ' ƒc[ƒ‹ƒo[‰Šú‰»
    Call subToolbarSet(Me.ilsMenu, Me.tlbMenu, lngArrayIndex&, strArrayTag$)
    '
    Me.Top = 0
    Me.Left = 0
    '
    vfgListView.ColWidth(0) = 5000
    vfgListView.ColWidth(1) = 8500
    vfgListView.ColWidth(2) = 0
    '
    vfgListView.SelectionMode = flexSelectionByRow
    vfgListView.AllowSelection = False
    '
    If g_typDBUtility.typSystemParam.blnEnglishFlag% = 0 Then
        ' ‰pŒê
        Me.Caption = UCase$("Process HISTORY DETAIL")
        lblOpTitle.Caption = UCase$("Process HISTORY DETAIL")
        '
        vfgListView.TextMatrix(0, 0) = "Data Item"
        vfgListView.TextMatrix(0, 1) = "Value"
        vfgListView.TextMatrix(0, 2) = "Unit"
    Else
        ' “ú–{Œê
        Me.Caption = "ƒvƒƒZƒX—š—ğÚ×"
        lblOpTitle.Caption = "ƒvƒƒZƒX—š—ğÚ×"
        '
        vfgListView.TextMatrix(0, 0) = "Data Item"
        vfgListView.TextMatrix(0, 1) = "Value"
        vfgListView.TextMatrix(0, 2) = "Unit"
    End If
    '
    
    m_lngGridWidth& = 0
    For intLp1% = 0 To vfgListView.Cols - 1
        m_lngGridWidth& = m_lngGridWidth + vfgListView.ColWidth(intLp1%)
    Next intLp1%
    '
    Call subFormSizeInit
    ' ƒXƒNƒ[ƒ‹ƒo[‚Ì•\¦ˆÊ’u‰Šú‰»
    Call subInitVScrollBarPos(vfgListView, cmdScroll(0), cmdScroll(1), barSlide, -255, -255)
    Call subInitHScrollBarPos(vfgListView, cmdHScroll(0), cmdHScroll(1), barHSlide, -255)
    '
    Call subInitDummyPanelPos(cmdScroll(1), cmdHScroll(1), Dummy)
    '
    Call subDetailClear
    ' ProcessData•\¦
    Call subDrawProcessData
    '
End Sub
'------------------------------------------------------------------------------

' ‘å‚«‚³’²®
Private Sub subFormSizeInit()
    '
    Me.Height = DEF_FORMSIZE_HEIGHT%
    Me.Width = DEF_FORMSIZE_WIDTH%
    '
    fraSearchCondition.Width = Me.Width - 200
    lblOpTitle.Left = fraSearchCondition.Width - lblOpTitle.Width - 150
    '
    vfgListView.Width = Me.Width - barSlide.Width
    vfgListView.Height = Me.Height - (fraSearchCondition.Top + fraSearchCondition.Height) - 800
    '
    barSlide.Height = vfgListView.Height
    barHSlide.Width = vfgListView.Width
    '
End Sub
'------------------------------------------------------------------------------

' ƒc[ƒ‹ƒo[‚Ìƒ{ƒ^ƒ“Š„‚è“–‚Ä
Private Sub tlbMenu_ButtonClick(ByVal Button As MSComctlLib.Button)
    '
    Select Case Button.Tag
        Case eTBR_ExitSub   ' I—¹ (Exit)
            Unload Me
    End Select
    '
End Sub
'------------------------------------------------------------------------------

Private Sub subDrawProcessData()
    Dim intLp1          As Integer
    Dim intCount        As Integer
    Dim intLp           As Integer
    Dim intStat         As Integer
    Dim strDatail       As String
    Dim strBuff()       As String
    Dim strItem         As String
    Dim strStat         As String
    Dim pOpal           As New OpalClass
    Dim pLine           As New StringListClass
    '
    intCount% = ReadTextToString(m_strDetailFile$, strBuff$())
    If intCount% > 0 Then
        For intLp1% = 1 To intCount%
            pLine.Delimiter$ = ","
            pLine.CommaText = strBuff$(intLp1%)
            ' WaferEndData‚Ì‚İ•\¦‚ÉID(’l)‚Æ•¶š—ñ‚ğ¾¯Ä‚Å•\¦‚·‚é
            strItem$ = pLine.Strings$(0)
            If strItem$ = "Wafer End Data" Or strItem$ = "ƒEƒFƒnƒGƒ“ƒhƒf[ƒ^" Then
                intStat% = pOpal.CIntDef%(pLine.Strings(1))
                If intStat% = 1 Then
                    ' ³íŠ®—¹
                    Call zsubGetWaferStatusStr(intStat%, 0, strStat$)
                ElseIf 1 < intStat% Then
                    ' ˆÙí—L‚è
                End If
                
                ' •ÏXŒã,à–¾•¶š‚ğ•\¦‚·‚éê‡‚Í‚±‚±‚ğ—LŒø‚É‚·‚é
                pLine.Strings$(1) = pLine.Strings(1) ' & " : " & strStat$
                
            ElseIf strItem$ = "Peel Edge Detect" Or strItem$ = "ƒs[ƒ‹ƒGƒbƒWŒŸo" Then
                intStat% = pOpal.CIntDef%(pLine.Strings(1))
                If 0 < intStat% Then
                    ' —L‚è
                    strStat$ = "Use"
                Else
                    ' –³‚µ
                    strStat$ = "UnUse"
                End If
                pLine.Strings$(1) = CStr(intStat%) & " : " & strStat$
            End If
            '
            pLine.Delimiter = vbTab
            vfgListView.AddItem pLine.CommaText
        Next intLp1%
        '
        vfgListView.Cell(flexcpAlignment, 1, 1, vfgListView.Rows - 1, 1) = flexAlignLeftCenter
    End If
    '
    If intCount% > 0 Then
        If barHSlide.Width <= m_lngGridWidth Then
            Call subChangeEnabledHScrollBar(True, cmdHScroll(0), cmdHScroll(1), barHSlide)
            Call subInitHScrollBarValue( _
            barHSlide, 0, vfgListView.Cols - 1, _
            0, vfgListView.Cols - 1, vfgListView.Cols - 1)
        End If
    End If
    '
    If intCount% > vfgListView.BottomRow Then
        Call subChangeEnabledVScrollBar(True, cmdScroll(0), cmdScroll(1), barSlide)
        Call subInitHScrollBarValue( _
                    barHSlide, 0, vfgListView.Cols - 1, _
                    0, vfgListView.Cols - 1, vfgListView.Cols - 1)
        barSlide.Min = 1&
        barSlide.Max = intCount%
        barSlide.Value = 1&
        barSlide.SmallChange = 1&
        barSlide.LargeChange = vfgListView.BottomRow - 1
    End If
    '
End Sub
'------------------------------------------------------------------------------

Private Sub subDetailClear()
    '
    vfgListView.Rows = 1&
    '
    Call subChangeEnabledVScrollBar(False, cmdScroll(0), cmdScroll(1), barSlide)
    Call subChangeEnabledHScrollBar(False, cmdHScroll(0), cmdHScroll(1), barHSlide)
    '
End Sub
'------------------------------------------------------------------------------

'@cƒXƒNƒ[ƒ‹ƒo[•ÏX
Private Sub barSlide_Change()
    '
    Call subVScrollGrid(vfgListView, barSlide)
    '
End Sub
'------------------------------------------------------------------------------

'@cƒXƒNƒ[ƒ‹ƒo[•ÏX
Private Sub barSlide_Scroll()
    '
    Call subVScrollGrid(vfgListView, barSlide)
    '
End Sub

Private Sub cmdScroll_Click(Index As Integer)
    '
    Call subChangeVScrollBarValue(Index%, barSlide)
    '
End Sub
'------------------------------------------------------------------------------

Private Sub cmdHScroll_Click(Index As Integer)
    '
    Call subChangeHScrollBarValue(Index%, barHSlide)
    '
End Sub
'------------------------------------------------------------------------------

Private Sub barHSlide_Change()
    '
    Call subHScrollGrid(vfgListView, barHSlide)
    '
End Sub
'------------------------------------------------------------------------------

' ƒOƒŠƒbƒhƒJ[ƒ\ƒ‹ˆÚ“®‚Ìˆ—
Private Sub vfgListView_SelChange()
    '
    Call subGridScrollVScroll(vfgListView, barSlide)
    Call subGridScrollHScroll(vfgListView, barHSlide)
    '
End Sub
'------------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' ŠÖ”–¼FzfunGetWaferStatusStr
' ‹@  ”\FÚ°»Ş°Ì§²Ù–¼‚ğÊŞ¯ÁÃŞ°À‚É•Û‘¶‚·‚é
' ˆø  ”FLong    : ÊŞ¯Á”Ô†
' @  @FInteger : æ“¾Œ‹‰Ê
' @  @FString  : Œ‹‰Ê•¶š—ñ
' ---------------------------------------------------------------------------
Private Sub zsubGetWaferStatusStr(ByVal strEndData As String, _
                                  ByVal intPos As Integer, _
                                  ByRef strResult As String)
    Dim blnAns  As Boolean
    Dim intAns  As Integer
    Dim strRet  As String
    Dim pOpal   As New OpalClass
    
    strRet$ = vbNullString$
    
    If g_typDBUtility.typSystemParam.blnEnglishFlag% = 0 Then
        
        ' ‰pŒê•¶š—ñ
        If intPos% = 0 Then
            strRet$ = "Process Complete"
        ElseIf intPos% = 3 Then
            strRet$ = "Wafer algn"
        ElseIf intPos% = 2 Then
            strRet$ = "QrCode read"
        ElseIf intPos% = 1 Then
            strRet$ = "Glass peel"
        End If
        If strEndData$ = 0 Then
            If intPos% <> 0 Then
                strRet$ = strRet$ & " no processed"
            End If
        ElseIf strEndData$ = 1 Then
            strRet$ = strRet$ & " completed"
        ElseIf strEndData$ = 2 Then
            If intPos = 1 Then
                ' Peel‚Í½·¯Ìß
                strRet$ = strRet$ & " skipped"
            Else
                ' PeelˆÈŠO‚Í·¬İ¾Ù
                strRet$ = strRet$ & " canceled"
            End If
        ElseIf strEndData$ = 3 Then
            strRet$ = strRet$ & " forced"
        End If
    Else
        ' “ú–{Œê•¶š—ñ
        If intPos% = 0 Then
            strRet$ = "³íŠ®—¹"
        ElseIf intPos% = 1 Then
            strRet$ = "•ÎcˆÙí"
        ElseIf intPos% = 2 Then
            strRet$ = "‚p‚qˆÙí"
        ElseIf intPos% = 3 Then
            strRet$ = "ƒs[ƒ‹ˆÙí"
        End If
    End If
    
    If strRet$ <> vbNullString$ Then
        If strResult$ = "" Then
            strResult$ = strRet$
        Else
            strResult$ = strResult$ & ", " & strRet$
        End If
    End If
    
End Sub
