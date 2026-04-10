VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmSystemMenu 
   BorderStyle     =   1  'ｳ貎uｩTｩw
   ClientHeight    =   975
   ClientLeft      =   120
   ClientTop       =   -165
   ClientWidth     =   15390
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Times New Roman"
      Size            =   9.75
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
   MinButton       =   0   'False
   ScaleHeight     =   975
   ScaleWidth      =   15390
   ShowInTaskbar   =   0   'False
   Begin Threed.SSPanel pnlLoginUserTitle 
      Height          =   255
      Left            =   11900
      TabIndex        =   13
      Top             =   60
      Width           =   3315
      _Version        =   65536
      _ExtentX        =   5847
      _ExtentY        =   450
      _StockProps     =   15
      Caption         =   "Login Account"
      ForeColor       =   16777215
      BackColor       =   4194304
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelOuter      =   1
   End
   Begin Threed.SSPanel pnlLoginUser 
      Height          =   495
      Left            =   11900
      TabIndex        =   12
      Top             =   300
      Width           =   3315
      _Version        =   65536
      _ExtentX        =   5847
      _ExtentY        =   873
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   3
      BevelOuter      =   1
   End
   Begin Threed.SSCommand cmdCommand 
      Height          =   885
      Index           =   11
      Left            =   12150
      TabIndex        =   10
      Tag             =   "Utility System Function"
      Top             =   45
      Width           =   1095
      _Version        =   65536
      _ExtentX        =   1940
      _ExtentY        =   1561
      _StockProps     =   78
      Caption         =   "Command"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   3
      Outline         =   0   'False
      Picture         =   "frmSystemMenu.frx":0000
   End
   Begin Threed.SSCommand cmdCommand 
      Height          =   885
      Index           =   9
      Left            =   9950
      TabIndex        =   7
      Tag             =   "Utility System Function"
      Top             =   45
      Width           =   1100
      _Version        =   65536
      _ExtentX        =   1940
      _ExtentY        =   1561
      _StockProps     =   78
      Caption         =   "Command"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   3
      Outline         =   0   'False
      Picture         =   "frmSystemMenu.frx":0452
   End
   Begin Threed.SSCommand cmdCommand 
      Height          =   885
      Index           =   8
      Left            =   8850
      TabIndex        =   6
      Tag             =   "Utility System Function"
      Top             =   45
      Width           =   1100
      _Version        =   65536
      _ExtentX        =   1940
      _ExtentY        =   1561
      _StockProps     =   78
      Caption         =   "Command"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   3
      Outline         =   0   'False
      Picture         =   "frmSystemMenu.frx":076C
   End
   Begin Threed.SSCommand cmdCommand 
      Height          =   885
      Index           =   7
      Left            =   7750
      TabIndex        =   5
      Tag             =   "Utility System Function"
      Top             =   45
      Width           =   1100
      _Version        =   65536
      _ExtentX        =   1940
      _ExtentY        =   1561
      _StockProps     =   78
      Caption         =   "Command"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   3
      Outline         =   0   'False
      Picture         =   "frmSystemMenu.frx":1046
   End
   Begin Threed.SSCommand cmdCommand 
      Height          =   885
      Index           =   6
      Left            =   6660
      TabIndex        =   9
      Tag             =   "Utility System Function"
      Top             =   45
      Width           =   1095
      _Version        =   65536
      _ExtentX        =   1940
      _ExtentY        =   1561
      _StockProps     =   78
      Caption         =   "Command"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   3
      Outline         =   0   'False
      Picture         =   "frmSystemMenu.frx":1498
   End
   Begin Threed.SSCommand cmdCommand 
      Height          =   885
      Index           =   5
      Left            =   5550
      TabIndex        =   8
      Tag             =   "Utility System Function"
      Top             =   45
      Width           =   1100
      _Version        =   65536
      _ExtentX        =   1940
      _ExtentY        =   1561
      _StockProps     =   78
      Caption         =   "Command"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   3
      Outline         =   0   'False
      Picture         =   "frmSystemMenu.frx":17B2
   End
   Begin Threed.SSCommand cmdCommand 
      Height          =   885
      Index           =   4
      Left            =   4450
      TabIndex        =   4
      Tag             =   "Utility System Function"
      Top             =   45
      Width           =   1100
      _Version        =   65536
      _ExtentX        =   1940
      _ExtentY        =   1561
      _StockProps     =   78
      Caption         =   "Command"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   3
      Outline         =   0   'False
      Picture         =   "frmSystemMenu.frx":190C
   End
   Begin Threed.SSCommand cmdCommand 
      Height          =   885
      Index           =   3
      Left            =   3350
      TabIndex        =   3
      Tag             =   "Stock Material Govern Function"
      Top             =   45
      Width           =   1100
      _Version        =   65536
      _ExtentX        =   1940
      _ExtentY        =   1561
      _StockProps     =   78
      Caption         =   "Command"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   3
      Outline         =   0   'False
      Picture         =   "frmSystemMenu.frx":21E6
   End
   Begin Threed.SSCommand cmdCommand 
      Height          =   885
      Index           =   2
      Left            =   2250
      TabIndex        =   2
      Tag             =   "Fab Status Function"
      Top             =   45
      Width           =   1100
      _Version        =   65536
      _ExtentX        =   1940
      _ExtentY        =   1561
      _StockProps     =   78
      Caption         =   "Command"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   3
      Outline         =   0   'False
      Picture         =   "frmSystemMenu.frx":2500
   End
   Begin Threed.SSCommand cmdCommand 
      Height          =   885
      Index           =   1
      Left            =   1150
      TabIndex        =   1
      Tag             =   "Process Data Function"
      Top             =   45
      Width           =   1100
      _Version        =   65536
      _ExtentX        =   1940
      _ExtentY        =   1561
      _StockProps     =   78
      Caption         =   "Command"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   3
      Outline         =   0   'False
      Picture         =   "frmSystemMenu.frx":2952
   End
   Begin VB.Timer timSysMainTimer 
      Left            =   0
      Top             =   0
   End
   Begin Threed.SSCommand cmdCommand 
      Height          =   885
      Index           =   0
      Left            =   50
      TabIndex        =   0
      Tag             =   "Local Lot Function "
      Top             =   45
      Width           =   1335
      _Version        =   65536
      _ExtentX        =   2355
      _ExtentY        =   1561
      _StockProps     =   78
      Caption         =   "Command"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   3
      Outline         =   0   'False
      Picture         =   "frmSystemMenu.frx":2C6C
   End
   Begin Threed.SSCommand cmdCommand 
      Height          =   885
      Index           =   10
      Left            =   11055
      TabIndex        =   11
      Tag             =   "Utility System Function"
      Top             =   45
      Width           =   1100
      _Version        =   65536
      _ExtentX        =   1940
      _ExtentY        =   1561
      _StockProps     =   78
      Caption         =   "Command"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS PGothic"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   3
      Outline         =   0   'False
      Picture         =   "frmSystemMenu.frx":3546
   End
End
Attribute VB_Name = "frmSystemMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'============================================================================
'
'       ウェハー剥離装置
'
'           [ frmSystemMenu ]
'
'           メニューフォーム
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit

'============================================================================
' 定数定義
'============================================================================
Private Const DEFP_ENABLE_COUNT             As Integer = 3
' メニュー項目数
Private Const SYS_MENU_COUNT                As Integer = 11         ' メニュー項目数
Private Const MDEF_MENU_FONTSIZE As Integer = 9                     ' ボタンのフォントサイズ
Private Const MDEF_MENU_FONTNAME As String = "Courier New"    ''''  "ＭＳ Ｐゴシック"      ' ボタンのフォント名

'============================================================================
' 変数定義
'============================================================================
Private typMainStruct                       As AppBarData_Type

' コマンドボタン        ' frmMonitorSystem 内の enumSystemMenuCommandNo へも反映すること
Private Enum enumCommandNo
    eEXITMENU = 0&      '"SYSTEMEXIT"   ->"Exit"
    ePROCESSMENU        '"PROCESS"      ->"Job"
    eEQLISTMENU         '"EQLIST"       ->"System"
    eRECIPEMENU         '"RECIPE"       ->"Recipe"
    eDATABASEMENU       '"DATABASE"     ->"Datalog"
    eSYSTEMMENU         '"SYSTEM"       ->"Setup"
    eALARMMENU          '"ALARM"        ->"Alarms"
    eHOSTMENU           '"HOST"         ->"Host"
    eABOUTMENU          '"ABOUT"        ->"About"
    eSYSPARAMENU        '"SYSPARA"      ->"SysPara"
End Enum

'============================================================================
' メインフォームタイマー定義
'============================================================================
Private Const DEFP_MAINTIMER_INTERVAL   As Integer = 10
'-----------------------------------------------------------------------

Private Sub Form_Activate()
    Call SHAppBarMessage(ABM_ACTIVATE, typMainStruct)

    Me.Top = m_Screen.sngHeight - Me.Height

    Me.Left = 0
End Sub
'----------------------------------------------------------------------------

' フォームロード
Private Sub Form_Load()

    Dim lngWindowStyle As Long
    Dim intRet          As Integer

    ' Login Accountを表示しない
    pnlLoginUserTitle.Visible = False
    pnlLoginUser.Visible = False

    ' フォーム初期化
    Call subInitForm
    CountToolFunction = SYS_MENU_COUNT

    ' タイマーセット
    timSysMainTimer.Interval = DEFP_MAINTIMER_INTERVAL%
    timSysMainTimer.Enabled = True

    ' 隠し味"WS_EX_TOOLWINDOW"を追加
    'コントロールIDを取得
    lngWindowStyle& = GetWindowLong(Me.hWnd, GWL_STYLE)
    lngWindowStyle& = lngWindowStyle& Or WS_EX_TOOLWINDOW
    Call SetWindowLong(Me.hWnd, GWL_STYLE, lngWindowStyle&)

    Me.Height = SYS_MAINMENU_HEIGHT

    Me.Width = m_Screen.sngWidth

    typMainStruct.lngcbSize& = Len(typMainStruct)
    typMainStruct.lnghWnd& = Me.hWnd
    typMainStruct.lnguCallbackMessage& = &H400 + 20
    typMainStruct.rect_Area.Top = (m_Screen.sngHeight \ m_Screen.sngTwipsPerPixelY) - SYS_MAINMENU_HEIGHT_PIXCEL
    typMainStruct.rect_Area.Left = 0
    typMainStruct.lnguEdge = 3 'ABE_BOTTOM(下辺)

    ' ここで失敗してもどうしようもない・・・
    ' Line PC起動しないわけにはいかなし・・・
    If (SHAppBarMessage(ABM_NEW, typMainStruct)) Then
        ' フォームのサイズをシステムに調整してもらってサイズを登録する
        typMainStruct.rect_Area.Bottom = m_Screen.sngHeight \ m_Screen.sngTwipsPerPixelY
        typMainStruct.rect_Area.Right = m_Screen.sngWidth \ m_Screen.sngTwipsPerPixelX

        If (SHAppBarMessage(ABM_QUERYPOS, typMainStruct)) Then
            If (SHAppBarMessage(ABM_SETPOS, typMainStruct)) Then
            End If
        End If
    End If

    ' フォーム表示
    Call TopSetWindow(Me, HWND_TOPMOST&)

End Sub
'----------------------------------------------------------------------------

' フォームアンロード
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

    ' 失敗しても終了処理なのでどうしようもない・・・
    Call SHAppBarMessage(ABM_REMOVE, typMainStruct)

End Sub
'----------------------------------------------------------------------------

' フォーム初期化
Private Sub subInitForm()

    Dim intLp1                  As Integer
    Dim strFolderPath           As String
    Dim lngWork                 As Long
    Dim lngWork2                As Long
    Dim blnCommand              As Boolean

    ' ビットマップへのパス
    strFolderPath$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_BMP_DIR$

    With Me
        .Tag = eFRM_SYSTEMMENU

        ' タグ
        .cmdCommand(eEXITMENU).Tag = eTBR_ExitMain          '"SYSTEMEXIT"
        .cmdCommand(ePROCESSMENU).Tag = eTBR_PROCESSMENU    '"PROCESS"
        .cmdCommand(eEQLISTMENU).Tag = eTBR_EQLISTMENU      '"EQLIST"
        .cmdCommand(eRECIPEMENU).Tag = eTBR_RECIPEMENU      '"RECIPE"
        .cmdCommand(eDATABASEMENU).Tag = eTBR_DATABASEMENU  '"DATABASE"
        .cmdCommand(eSYSTEMMENU).Tag = eTBR_SYSTEMMENU      '"SYSTEM"
        .cmdCommand(eALARMMENU).Tag = eTBR_Alarms           '"ALARMS"
        .cmdCommand(eHOSTMENU).Tag = eTBR_HOSTMENU          '"HOST MENU"
        .cmdCommand(eABOUTMENU).Tag = eTBR_ABOUTMENU        '"ABOUT"
        .cmdCommand(eSYSPARAMENU).Tag = eTBR_SYSPARAMENU    '"SYSPARA"      ->"SysPara"

        For intLp1% = 0 To (SYS_MENU_COUNT% - 1)
            If IsNumeric(.cmdCommand(intLp1%).Tag) = False Then Exit For

            lngWork& = CLng(.cmdCommand(intLp1%).Tag)
            ' Font Name
            .cmdCommand(intLp1%).Font.Name = MDEF_MENU_FONTNAME$
            ' Font Size
            .cmdCommand(intLp1%).Font.Size = MDEF_MENU_FONTSIZE%
            ' コマンドボタンキャプション
            .cmdCommand(intLp1%).Caption = ToolBerBmpData(lngWork&).strKey$
            ' Tooptip
            .cmdCommand(intLp1%).ToolTipText = ToolBerBmpData(lngWork&).strText$
            ' 画像
            .cmdCommand(intLp1%).Picture = LoadPicture(ToolBerBmpData(lngWork&).strFileName)
        Next intLp1%

        ' 不要なメニューを非表示にする
        lngWork& = .cmdCommand(0).Left
        lngWork2& = .cmdCommand(0).Width
        For intLp1% = 0 To SYS_MENU_COUNT%
            blnCommand = True
            Select Case intLp1%
            ' 表示
            Case eEXITMENU, ePROCESSMENU, eEQLISTMENU, eRECIPEMENU, eSYSTEMMENU, eALARMMENU, eABOUTMENU, eSYSPARAMENU
            
            Case eHOSTMENU
                If g_typSystemParam.typFunction.intHsmsSuport% = 0 _
                And g_typSystemParam.typFunction.intSecsSuport = 0 Then
                    ' 非表示
                    .cmdCommand(intLp1%).Visible = False
                    blnCommand = False
                End If

            Case eDATABASEMENU
                If g_typSystemParam.typFunction.intDBSuport% = 0 Then
                    ' 非表示
                    .cmdCommand(intLp1%).Visible = False
                    blnCommand = False
                End If
            
            ' 非表示
            Case Else
                .cmdCommand(intLp1%).Visible = False
                blnCommand = False
            End Select
            ' メニューを左寄せにする
            If blnCommand = True Then
                .cmdCommand(intLp1%).Left = lngWork&
                .cmdCommand(intLp1%).Width = lngWork2&
                lngWork& = lngWork& + .cmdCommand(intLp1%).Width
            End If
        Next intLp1%
        
        ' ﾛｸﾞｲﾝﾕｰｻﾞによって表示/非表示を切り替えるため,
        ' 表示位置の調整のみ行ったら,非表示にしておく
        .cmdCommand(eSYSPARAMENU).Visible = False
        
    End With

End Sub
'----------------------------------------------------------------------------


' コマンドボタン処理
Private Sub cmdcommand_Click(Index As Integer)

    Dim lngRet          As Long
    Dim intResult       As Integer
    Dim strCmd          As String

    If TypeName(frmSysSubMenu) <> "Nothing" Then
        ' サブメニューが表示されていれば消去
        Unload frmSysSubMenu
        ' 前回表示したものと同じ場合
        If SelectToolFunction = cmdCommand(Index%).Tag Then
            SelectToolFunction = -1
            ' フォームを消去するのみとする
            Exit Sub
        End If
    End If

    ' 押された番号を記憶
    SelectToolFunction = cmdCommand(Index%).Tag

    '画面表示
    Call subUserCommandExec(CLng(Index%))

End Sub
'----------------------------------------------------------------------------

' メインタイマー
Private Sub timSysMainTimer_Timer()

    ' VBはOSからの要求に答える事ができないのでここで強制的に値をセットする

    Me.Top = m_Screen.sngHeight - Me.Height

    Me.Left = 0

End Sub
'----------------------------------------------------------------------------
' 20200218 allen for alarm extend no add
' アラーム発生時にボタンの表示を変える
Public Sub AlarmListButtonDisp(ByVal intAlramID As Integer, ByVal intAlramCount As Integer)

    Const strFileName2 As String = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_BMP_DIR$ & "ALARMS2.BMP"

    If (intAlramID% <> 0) Or (intAlramCount% <> 0) Then
        ' 画像
        frmSystemMenu.cmdCommand(eALARMMENU).Picture = LoadPicture(strFileName2$)
        ' Ins 2016/03/21 by Y.Tanabe ***>
        frmMonitorMain.cmdAlarmReset.BackColor = vbRed 'frmMonitorMain.pnlAlarmReset.BackColor = vbRed  ' allen 20191226 modify
        ' <***
        Call ScreenSaverOFF
        
    Else
        ' 画像
        frmSystemMenu.cmdCommand(eALARMMENU).Picture = LoadPicture(ToolBerBmpData(eTBR_Alarms).strFileName)
        ' Ins 2016/03/21 by Y.Tanabe ***>
        ' 20200218 allen for alarm extend no add
        frmMonitorMain.cmdAlarmReset.BackColor = &H8000000F 'frmMonitorMain.pnlAlarmReset.BackColor = &H8000000F    ' allen 20191226 modify
        ' <***
    End If
    
End Sub
'----------------------------------------------------------------------------

