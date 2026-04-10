VERSION 5.00
Begin VB.Form frmInfoTestForm 
   Caption         =   "Form1"
   ClientHeight    =   2535
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4515
   Icon            =   "InfoTest.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   2535
   ScaleWidth      =   4515
   StartUpPosition =   3  'Windows の既定値
   Begin VB.Frame Frame1 
      Caption         =   "Frame1"
      Height          =   1125
      Left            =   2910
      TabIndex        =   3
      Top             =   750
      Width           =   1470
      Begin VB.OptionButton Option1 
         Caption         =   "英語"
         Height          =   300
         Index           =   1
         Left            =   135
         TabIndex        =   5
         Top             =   705
         Width           =   1155
      End
      Begin VB.OptionButton Option1 
         Caption         =   "日本語"
         Height          =   300
         Index           =   0
         Left            =   135
         TabIndex        =   4
         Top             =   300
         Value           =   -1  'True
         Width           =   1155
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Enable"
      Height          =   660
      Index           =   2
      Left            =   480
      TabIndex        =   2
      Top             =   1710
      Width           =   2205
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Debug Timer"
      Height          =   660
      Index           =   1
      Left            =   480
      TabIndex        =   1
      Top             =   915
      Width           =   2205
   End
   Begin VB.Timer Timer1 
      Left            =   15
      Top             =   0
   End
   Begin VB.CommandButton Command1 
      Caption         =   "About"
      Height          =   660
      Index           =   0
      Left            =   480
      TabIndex        =   0
      Top             =   135
      Width           =   2205
   End
End
Attribute VB_Name = "frmInfoTestForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents mfrmInformation As frmInformationForm
Attribute mfrmInformation.VB_VarHelpID = -1
'
Private Const MDEF_FUNCTION_NAME$ = "INFODEBUG"

' 開始処理
Private Sub Form_Load()
    '
    Command1(0).Enabled = True
    '
    Me.Timer1.Enabled = False
    Me.Timer1.Interval = 300&
    Command1(1).Enabled = True
    Command1(1).Caption = "Timer Off"
    '
    Command1(2).Enabled = False
    Command1(2).Caption = "Disable"
    '
    ' --- Ins. 2006-04-04 K.Nishino ---
    ' ツールバー初期化
    Call InitToolBarData
    ' ---
    
End Sub

' 終了処理
Private Sub Form_Unload(Cancel As Integer)
    ' 詳細フォーム 終了処理
    Call informationFormUnload
    '
End Sub

Private Sub Command1_Click(index As Integer)
    '
    Dim strIconFile As String
    '
    If index% = 0 Then
        ' フォーム呼び出し(単発)
        strIconFile$ = getIconFileName$()
        If Option1(0).Value = True Then
            Set mfrmInformation = fncInformationFormShow( _
                mfrmInformation, strIconFile$, 1)
        Else
            Set mfrmInformation = fncInformationFormShow( _
                mfrmInformation, strIconFile$, 0)
        End If
    ElseIf index% = 1 Then
        ' フォーム呼び出し(連続)
        If Me.Timer1.Enabled = False Then
            Command1(1).Caption = "Timer On "
            Me.Timer1.Enabled = True
        Else
            Command1(1).Caption = "Timer Off"
            Me.Timer1.Enabled = False
        End If
    ElseIf index% = 2 Then
        ' Enable Disable
        Unload Me
    End If
    '
End Sub

Private Sub Timer1_Timer()
    '
    Static sblnOnOff    As Boolean
    Dim strIconFile     As String
    '
    If sblnOnOff = False Then
        sblnOnOff = True
        strIconFile$ = getIconFileName$()
        If Option1(0).Value = True Then
            Set mfrmInformation = fncInformationFormShow( _
                mfrmInformation, strIconFile$, 1)
        Else
            Set mfrmInformation = fncInformationFormShow( _
                mfrmInformation, strIconFile$, 0)
        End If
    Else
        sblnOnOff = False
        Set mfrmInformation = InformationFormHide(mfrmInformation)
    End If
    '
End Sub

' OK Keyの処理
Private Sub mfrmInformation_InfoOkKeyEvent(ByVal intKeyCode As Integer, ByVal intShift As Integer)
    '
    Dim blnRet          As Boolean
    Static sintCounter  As Integer
    Static slngTime     As Long
    '
    If intKeyCode% = Asc("1") Then
        If sintCounter% = 0 Then
            slngTime& = GetNowTimer&()
        End If
        '
        If slngTime& <> 0& Then
            If CheckWaitTimer%(slngTime&, 50) <> 0 Then
                sintCounter% = 0
                slngTime& = 0&
            Else
                sintCounter% = sintCounter% + 1
            End If
        End If
        '
        If sintCounter% = 5 Then
            sintCounter% = 0
            If Command1(2).Enabled = True Then
                Command1(2).Enabled = False
                Command1(2).Caption = "Disable"
            Else
                Command1(2).Enabled = True
                Command1(2).Caption = "Enable"
            End If
        End If
    End If
    '
End Sub

' 詳細フォーム 終了イベント
Private Sub mfrmInformation_InfoExitEvent()
    '
    Call informationFormUnload
    '
End Sub

' 詳細フォーム 終了処理
Private Sub informationFormUnload()
    '
    Set mfrmInformation = InformationFormHide(mfrmInformation)
    '
End Sub

' 適当に アイコンファイル名を 取得する。
Private Function getIconFileName() As String
    '
    Dim intI1       As Integer
    Dim intValue    As Integer
    Dim strRet      As String
    Dim strData     As String
    Dim strIconDir  As String
    Dim strIcon()   As String
    Randomize
    '
    strRet$ = ""
    strIconDir$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_ICN_DIR$
    intI1% = 0
    strData$ = Dir$(strIconDir$ & "*.ico")
    '
    If strData$ Like "*.ico" = True Or strData$ Like "*.ICO" = True Then
        intI1% = intI1% + 1
        ReDim Preserve strIcon(1 To intI1%) As String
        strIcon$(intI1%) = strData$
        Do
            strData$ = Dir$
            If strData$ Like "*.ico" = True Or strData$ Like "*.ICO" = True Then
                intI1% = intI1% + 1
                ReDim Preserve strIcon(1 To intI1%) As String
                strIcon$(intI1%) = strData$
            Else
                Exit Do
            End If
        Loop
    End If
    '
    If intI1% > 0 Then
        intValue% = Int(intI1% * Rnd) + 1
        strRet$ = strIconDir$ & strIcon$(intValue%)
    End If
    '
    getIconFileName$ = strRet$
    '
End Function
