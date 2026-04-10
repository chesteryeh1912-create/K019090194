VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form frmMessage 
   BorderStyle     =   1  '固定(実線)
   Caption         =   "MESSAGE"
   ClientHeight    =   1635
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   5850
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   PaletteMode     =   1  'Z ｵｰﾀﾞｰ
   ScaleHeight     =   1635
   ScaleWidth      =   5850
   ShowInTaskbar   =   0   'False
   Begin Threed.SSPanel pnlMes1 
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5535
      _Version        =   65536
      _ExtentX        =   9763
      _ExtentY        =   661
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   0
      Font3D          =   1
   End
   Begin Threed.SSPanel pnlMes2 
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   5535
      _Version        =   65536
      _ExtentX        =   9763
      _ExtentY        =   661
      _StockProps     =   15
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
      BevelWidth      =   0
      Font3D          =   1
   End
   Begin Threed.SSPanel pnlMes3 
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   1080
      Width           =   5535
      _Version        =   65536
      _ExtentX        =   9763
      _ExtentY        =   661
      _StockProps     =   15
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   12
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelWidth      =   0
      Font3D          =   1
   End
End
Attribute VB_Name = "frmMessage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private blnTopSetWinFlag As Boolean
'------------------------------------------------------------------------------

' Message Form 表示
Public Sub subShowMessage(strCaption As String, strBtn1Caption As String, strMes1 As String, strColor1 As String, strMes2 As String, strColor2 As String, strMes3 As String, strColor3 As String)
    Dim intCounter          As Integer
    Dim intColor(2)         As Integer
    Dim lngColor(2)         As Long
    Dim strColor(2)         As String
    ' 色定義
    lngColor&(0) = &H0           ' 黒
    lngColor&(1) = &HFF&         ' 赤
    lngColor&(2) = &HFF0000      ' 青
    '
    strColor$(0) = strColor1$
    strColor$(1) = strColor2$
    strColor$(2) = strColor3$
    ' 色設定
    For intCounter% = 0 To 2
        Select Case strColor$(intCounter%)
        Case "BLACK"
            intColor%(intCounter%) = 0
        Case "RED"
            intColor%(intCounter%) = 1
        Case "BLUE"
            intColor%(intCounter%) = 2
        Case Else
            intColor%(intCounter%) = 0
        End Select
    Next intCounter%
    ' フォームキャプション設定
    Me.Caption = UCase$(strCaption$)
    ' メッセージのセット
    pnlMes1.Caption = strMes1$
    pnlMes1.ForeColor = lngColor&(intColor%(0))
    pnlMes2.Caption = strMes2$
    pnlMes2.ForeColor = lngColor&(intColor%(1))
    pnlMes3.Caption = strMes3$
    pnlMes3.ForeColor = lngColor&(intColor%(2))
    ' フォームの表示
    Show 0, frmDBUtility
    '
    DoEvents
    '
End Sub
'------------------------------------------------------------------------------

' フォームアクティブ
Private Sub Form_Activate()
    '
    If blnTopSetWinFlag Then
        Call TopSetWindow(Me)
        '
        blnTopSetWinFlag = False
    End If
    '
End Sub
'------------------------------------------------------------------------------

' Esc key ckeck
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    '
    If KeyCode% = vbKeyEscape Then
        ' フォーム消去
        Unload Me
        '
        Set frmMessage = Nothing
    End If
    '
End Sub
'------------------------------------------------------------------------------

' フォームロード
Private Sub Form_Load()
    '
    Me.Top = (frmDBUtility.Height - Me.Height) \ 2 + frmDBUtility.Top
    Me.Left = (frmDBUtility.Width - Me.Width) \ 2 + frmDBUtility.Left
    '
    blnTopSetWinFlag = True
    '
End Sub
'------------------------------------------------------------------------------
