VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmStartUp 
   BackColor       =   &H80000005&
   BorderStyle     =   3  '¬˘Ωu©T©wπÔ∏‹§Ë∂Ù
   ClientHeight    =   2100
   ClientLeft      =   1560
   ClientTop       =   660
   ClientWidth     =   4005
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "MS PGothic"
      Size            =   13.5
      Charset         =   128
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H80000008&
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   PaletteMode     =   2  '¶€≠qΩ’¶‚ΩL
   ScaleHeight     =   2100
   ScaleWidth      =   4005
   Begin VB.PictureBox StartUpPicture 
      BackColor       =   &H80000005&
      BorderStyle     =   0  '®S¶≥ÆÿΩu
      Height          =   1095
      Left            =   720
      ScaleHeight     =   73
      ScaleMode       =   3  'π≥Ø¿
      ScaleWidth      =   185
      TabIndex        =   0
      Top             =   180
      Width           =   2775
      Begin Threed.SSPanel StartPanel 
         Height          =   375
         Left            =   105
         TabIndex        =   1
         Top             =   135
         Visible         =   0   'False
         Width           =   3975
         _Version        =   65536
         _ExtentX        =   7011
         _ExtentY        =   661
         _StockProps     =   15
         BackColor       =   -2147483633
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS PGothic"
            Size            =   13.49
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   2
         BorderWidth     =   2
         BevelOuter      =   0
         BevelInner      =   1
         FloodType       =   1
         FloodColor      =   65535
      End
      Begin VB.Label LblStartUp 
         BackStyle       =   0  '≥z©˙
         Height          =   300
         Left            =   150
         TabIndex        =   2
         Top             =   645
         Width           =   2550
      End
   End
   Begin VB.Timer StartUpTimer 
      Left            =   0
      Top             =   0
   End
End
Attribute VB_Name = "frmStartUp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ÉEÉFÉnÅ[îçó£ëïíu
'
'           [ frmStartUp ]
'
'           Monitor System start-up ÉtÉHÅ[ÉÄ
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit
'
Private Const STARTUP_PRODUCE_MESSAGE   As String = "Produced by Scientech Corporation"         ''''  "Produced by Yushin with SEFA Technology, Inc."
'
Private Const STARTUP_TIMER_INTERVAL    As Integer = 100    ' Timer interval
'
Private Const STARTUP_FORM_BASE_HEIGHT  As Long = 100       ' First form size, Height
Private Const STARTUP_FORM_BASE_WIDTH   As Long = 100       ' First form size, Width
'
Private Const STARTUP_RESIZE_COUNT      As Integer = 15     ' Form zoom counter max
Private Const STARTUP_SHIFT_COUNT       As Integer = 4      ' âAÇèoÇ∑ÇΩÇﬂÇ…Ç∏ÇÁÇ∑
'
Private Const STARTUP_FONT_BIG          As Integer = 24
Private Const STARTUP_FONT_SML          As Integer = 18
'
Private StartUpControlStep              As Integer          ' èàóùΩ√ØÃﬂ
Private StartUpWaitTime                 As Long             ' ë“Çøóp
'
Private mStartUpComplete                As Boolean          ' True : ãNìÆäÆóπ
'
Private MaxSizeHeight                   As Long             ' Form max size Height
Private MaxSizeWidth                    As Long             ' Form max size Width
Private ResizeStepHeight                As Long             ' Form resize step Height
Private ResizeStepWidth                 As Long             ' Form resize step Width

Private strStartUpMessage               As String           ' ï\é¶ÉÅÉbÉZÅ[ÉW

Private Sub Form_Load()
    
    Dim Iret As Integer
    
    ' <<<<< Initalize form and  picture size or position set >>>>>
    Me.Height = STARTUP_FORM_BASE_HEIGHT
    Me.Width = STARTUP_FORM_BASE_WIDTH
    StartUpPicture.BackColor = RGB(0, 0, 0)
    Call StartUpPictureSizeSet(StartUpPicture)          ' FormÇ∆PictureÇìØÇ∂ëÂÇ´Ç≥Ç…Ç∑ÇÈ
    Call CenterMovetoForm(Me)                           ' FormÇâÊñ ÇÃíÜêSÇ…Ç∑ÇÈ
    '
    ' <<<<< Form data set >>>>>
    MaxSizeHeight& = (m_Screen.sngHeight \ 4) * 1
    MaxSizeWidth& = (m_Screen.sngWidth \ 4) * 3

    ResizeStepHeight& = MaxSizeHeight& \ STARTUP_RESIZE_COUNT%
    ResizeStepWidth& = MaxSizeWidth& \ STARTUP_RESIZE_COUNT%
    '
    ' <<<<< Timer set >>>>>
    StartUpTimer.Interval = STARTUP_TIMER_INTERVAL%     ' Interval timer count set
    StartUpTimer.Enabled = True                         ' Timer on
    '
    StartUpControlStep% = 0                             ' èàóùΩ√ØÃﬂèâä˙âª
    '
    Screen.MousePointer = 11
    '
    mStartUpComplete = False

End Sub

Private Sub Form_Unload(Cancel As Integer)

    Screen.MousePointer = 0

End Sub

Private Sub StartUpFormZoom(Icode As Integer)
    '
    '  FormÇèôÅXÇ…ëÂÇ´Ç≠Ç∑ÇÈ
    '
    Static ZoomCount As Integer
    '
    Me.Visible = False
    '
    If ZoomCount% < STARTUP_RESIZE_COUNT% Then
        Me.Height = Me.Height + ResizeStepHeight&
        Me.Width = Me.Width + ResizeStepWidth&
        Icode% = 0
    Else
        Me.Height = MaxSizeHeight&
        Me.Width = MaxSizeWidth&

        Icode% = 1
    End If
    '
    Call StartUpPictureSizeSet(StartUpPicture)          ' FormÇ∆PictureÇìØÇ∂ëÂÇ´Ç≥Ç…Ç∑ÇÈ
    Call CenterMovetoForm(Me)                           ' FormÇâÊñ ÇÃíÜêSÇ…Ç∑ÇÈ
    '
    ZoomCount% = ZoomCount% + 1
    '
    Me.Visible = True

End Sub

Private Sub StartUpPictureSizeSet(You As Control)
    '
    You.Top = 0
    You.Left = 0
    You.Height = Me.Height
    You.Width = Me.Width
    '
End Sub

Private Sub StartUpTitleDisplay(You As Control, Imode As Integer)
    '
    ' Start-up form  Title display
    '
    Dim Ix1 As Integer
    Dim Iy1 As Integer
    Dim Msg As String

        You.FontName = "Courier New"     '''  "Times New Roman"

    ' Monitor Name at First line
    If Imode% = 1 Then
        Msg$ = "[ " & Trim$(g_typSystemParam.typMonitor.strMonitorName$) & " ]  " & "Ver. " & App.Major & "." & App.Minor & "." & g_strSoftRevDate
        You.FontSize = STARTUP_FONT_BIG%
        You.FontBold = True
        You.FontItalic = False
        Ix1% = You.TextWidth(Msg$)
        Ix1% = (You.ScaleWidth - Ix1%) \ 2
        Iy1% = You.ScaleHeight \ 5
        You.ForeColor = RGB(0, 0, 0)
        You.CurrentX = Ix1%
        You.CurrentY = Iy1%
        You.Print Msg$;
        '
        You.ForeColor = RGB(255, 255, 0)
        You.CurrentX = Ix1% - STARTUP_SHIFT_COUNT%
        You.CurrentY = Iy1% - STARTUP_SHIFT_COUNT%
        You.Print Msg$;
        '
    ElseIf Imode% = 2 Then
        ' Produced Name at Secund line
        Msg$ = STARTUP_PRODUCE_MESSAGE$
        You.FontSize = STARTUP_FONT_SML%
        You.FontBold = True
        You.FontItalic = False
        Ix1% = You.TextWidth(Msg$)
        Ix1% = (You.ScaleWidth - Ix1%) \ 2
        Iy1% = You.ScaleHeight \ 5
        You.ForeColor = RGB(0, 0, 0)
        You.CurrentX = Ix1%
        You.CurrentY = Iy1% * 3
        You.Print Msg$;
        '
        You.ForeColor = RGB(255, 255, 0)
        You.CurrentX = Ix1% - STARTUP_SHIFT_COUNT%
        You.CurrentY = Iy1% * 3 - STARTUP_SHIFT_COUNT%
        You.Print Msg$;
        '
    End If

End Sub

Private Sub StartUpPicture_Paint()
    '
    If StartUpControlStep% >= 2 Then
        Call StartUpTitleDisplay(StartUpPicture, 1)
        Call StartUpTitleDisplay(StartUpPicture, 2)
    End If
    '
End Sub

Private Sub StartUpTimer_Timer()
    '
    ' Start-up timer process
    '
    Dim Icode   As Integer
    Dim intRet  As Integer
    '
    ' <<<<< System parameter init. block >>>>>
    Select Case StartUpControlStep%
    Case 0
        ' Start-up form zooming
        Call StartUpFormZoom(Icode%)
        If Icode% <> 0 Then
            ' Zoom complete of Form
            StartUpControlStep% = StartUpControlStep% + 1
        End If
    Case 1
        ' Back color set
        StartUpPicture.BackColor = RGB(128, 128, 128)
        ' Title display
        Call StartUpTitleDisplay(StartUpPicture, StartUpControlStep%)
        StartPanel.Visible = False
        StartUpWaitTime& = GetNowTimer&()
        StartUpControlStep% = StartUpControlStep% + 1
    Case 2
        If CheckWaitTimer%(StartUpWaitTime&, 5) > 0 Then
            ' Title display
            Call StartUpTitleDisplay(StartUpPicture, StartUpControlStep%)
            StartUpControlStep% = StartUpControlStep% + 1
            StartUpWaitTime& = GetNowTimer&()
        End If
    Case 3
        If CheckWaitTimer%(StartUpWaitTime&, 50) > 0 Then
            mStartUpComplete = True
            LblStartUp.Caption = strStartUpMessage$
        End If
    End Select

End Sub

Public Property Get StartUpComplete() As Boolean

    StartUpComplete = mStartUpComplete

End Property

Public Property Let StartUpMessage(strMes As String)

    strStartUpMessage$ = strMes$

End Property
