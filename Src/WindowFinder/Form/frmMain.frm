VERSION 5.00
Begin VB.Form frmMain 
   BorderStyle     =   1  '固定(実線)
   Caption         =   "WindowFinder"
   ClientHeight    =   915
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5430
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   915
   ScaleWidth      =   5430
   StartUpPosition =   3  'Windows の既定値
   Begin VB.TextBox txtMode 
      Height          =   240
      Left            =   4500
      MaxLength       =   1
      TabIndex        =   5
      Text            =   "0"
      Top             =   600
      Width           =   315
   End
   Begin VB.TextBox txtCycle 
      Height          =   240
      Left            =   3000
      MaxLength       =   5
      TabIndex        =   3
      Text            =   "2000"
      Top             =   600
      Width           =   645
   End
   Begin VB.Timer timCycle 
      Enabled         =   0   'False
      Interval        =   2000
      Left            =   4950
      Top             =   30
   End
   Begin VB.CheckBox chkEnable 
      Caption         =   "Search operated."
      Height          =   195
      Left            =   60
      TabIndex        =   2
      Top             =   630
      Width           =   1755
   End
   Begin VB.TextBox txtCaption 
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   60
      TabIndex        =   1
      Text            =   "(Search target window caption)"
      Top             =   270
      Width           =   5325
   End
   Begin VB.Label lblMsg 
      AutoSize        =   -1  'True
      Caption         =   "Mode"
      Height          =   180
      Index           =   2
      Left            =   4020
      TabIndex        =   6
      Top             =   630
      Width           =   405
   End
   Begin VB.Label lblMsg 
      AutoSize        =   -1  'True
      Caption         =   "Cycle (ms)"
      Height          =   180
      Index           =   1
      Left            =   2100
      TabIndex        =   4
      Top             =   630
      Width           =   840
   End
   Begin VB.Label lblMsg 
      AutoSize        =   -1  'True
      Caption         =   "Search Caption"
      Height          =   180
      Index           =   0
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   1170
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：常駐型Window探索機能
' ﾌｧｲﾙ正式名：frmMain.frm
' ﾌｧｲﾙの説明：ｼｽﾃﾑに常駐して指定Windowを探して前面へ押し出す機能を提供
'
'                       FirstRev.   2009/04/10 By T.Tometsuka. 設計
'                       Rev 00      2009/04/10 By T.TOmetsuka. ﾘﾘｰｽ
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
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Const MDEF_CONFIG_FILE  As String = "WindowFinder.ini"
Private Const MDEF_SEC          As String = "SETTING"
Private Const MDEF_ENT_TARGET   As String = "Target"
Private Const MDEF_ENT_CYCLE    As String = "Cycle"
Private Const MDEF_ENT_MODE     As String = "Mode"
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mlngPrvhWnd As Long             ' 前回のﾊﾝﾄﾞﾙ番号
Private mintMode    As Integer          ' 0:停止
                                        ' 1:自身は非表示で対象を復元
                                        ' 2:自身は表示で対象を復元
                                        ' 3:自身は非表示で対象を前面押出
                                        ' 4:自身は表示で対象を前面押出
Private mclsIni     As New IniFileCtrl
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' API宣言 (内部宣言)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Declare Function SetForegroundWindow Lib "user32" ( _
    ByVal hWnd As Long _
) As Long

Private Declare Function IsIconic Lib "user32" ( _
    ByVal hWnd As Long _
) As Long

Private Declare Function OpenIcon Lib "user32" ( _
    ByVal hWnd As Long _
) As Long

Private Declare Function ShowWindow Lib "user32" ( _
    ByVal dwWnd As Long, _
    ByVal dwCmdShow As Long _
) As Long

' ZOder移行API定義
Private Declare Function SetWindowPos Lib "user32" ( _
    ByVal hWnd As Long, _
    ByVal hWndInsertAfter As Long, _
    ByVal X As Long, _
    ByVal Y As Long, _
    ByVal cx As Long, _
    ByVal cy As Long, _
    ByVal wFlags As Long _
) As Long
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：chkEnable_Click
' 機  能：ﾁｪｯｸｸﾘｯｸ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub chkEnable_Click()
    Dim strVal  As String
    Dim pOpal   As New OpalClass
    
    If chkEnable.Value = 0 Then
        txtCaption.Enabled = True
        txtCycle.Enabled = True
        txtMode.Enabled = True
        timCycle.Enabled = False
        Exit Sub
    End If
    
    strVal$ = Trim(txtMode.Text)
    Select Case pOpal.CIntDef(strVal$)
    
        Case 1
            mintMode% = 1
            strVal$ = Trim(txtCycle.Text)
            If pOpal.CLngDef&(strVal$) < 1& Then
                strVal$ = "2000"   ' 既定値 2秒
            ElseIf 65535 < pOpal.CLngDef(strVal) Then
                strVal$ = "65535"  ' 最大値は65秒 (VBﾀｲﾏｰの仕様制限)
            End If
            timCycle.Interval = pOpal.CLngDef(strVal$)
            timCycle.Enabled = True
            txtCaption.Enabled = False
            txtCycle.Enabled = False
            txtMode.Enabled = False
            Call Me.Hide
            
        Case 2
            mintMode% = 2
            strVal$ = Trim(txtCycle.Text)
            If pOpal.CLngDef&(strVal$) < 1& Then
                strVal$ = "2000"   ' 既定値 2秒
            ElseIf 65535 < pOpal.CLngDef(strVal) Then
                strVal$ = "65535"  ' 最大値は65秒 (VBﾀｲﾏｰの仕様制限)
            End If
            timCycle.Interval = pOpal.CLngDef(strVal$)
            timCycle.Enabled = True
            txtCaption.Enabled = False
            txtCycle.Enabled = False
            txtMode.Enabled = False
            Call Me.Show
            
        Case 3
            mintMode% = 3
            strVal$ = Trim(txtCycle.Text)
            If pOpal.CLngDef&(strVal$) < 1& Then
                strVal$ = "2000"   ' 既定値 2秒
            ElseIf 65535 < pOpal.CLngDef&(strVal$) Then
                strVal$ = "65535"  ' 最大値は65秒 (VBﾀｲﾏｰの仕様制限)
            End If
            timCycle.Interval = pOpal.CLngDef&(strVal$)
            timCycle.Enabled = True
            txtCaption.Enabled = False
            txtCycle.Enabled = False
            txtMode.Enabled = False
            Call Me.Hide
            
        Case 4
            mintMode% = 4
            strVal$ = Trim(txtCycle.Text)
            If pOpal.CLngDef&(strVal$) < 1& Then
                strVal$ = "2000"   ' 既定値 2秒
            ElseIf 65535 < pOpal.CLngDef&(strVal$) Then
                strVal$ = "65535"  ' 最大値は65秒 (VBﾀｲﾏｰの仕様制限)
            End If
            timCycle.Interval = pOpal.CLngDef(strVal$)
            timCycle.Enabled = True
            txtCaption.Enabled = False
            txtCycle.Enabled = False
            txtMode.Enabled = False
            Call Me.Show
    
        Case Else
            mintMode% = 0
            Call Me.Show
            timCycle.Enabled = False
            txtCaption.Enabled = True
            txtCycle.Enabled = True
            txtMode.Enabled = True
            chkEnable.Value = 0
            
    End Select
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Form_Load
' 機  能：ﾌｫｰﾑﾛｰﾄﾞ
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_Load()
    Dim strPath     As String
    Dim strValue    As String
    Dim enmAns      As E_IniCtrlResult
    Dim pOpal       As New OpalClass
    
    chkEnable.Value = 0
    timCycle.Enabled = False
    txtCaption.Text = vbNullString$
    
    strPath$ = App.Path
    enmAns = mclsIni.LoadFromFile(strPath$ & "\" & MDEF_CONFIG_FILE$)
    If enmAns <> E_IniCtrlResult.icrSuccess Then
        ' 設定読めず (起動するけど動きません)
        Exit Sub
    End If
    
    ' ｻｲｸﾙ
    enmAns = mclsIni.GetEntry(MDEF_SEC, MDEF_ENT_CYCLE$, strValue$)
    If enmAns <> E_IniCtrlResult.icrSuccess Then
        strValue$ = "2000"   ' 既定値 2秒
    End If
    If pOpal.CLngDef&(strValue$) < 1& Then
        strValue$ = "2000"   ' 既定値 2秒
    ElseIf 65535 < pOpal.CLngDef&(strValue$) Then
        strValue$ = "65535"  ' 最大値は65秒 (VBﾀｲﾏｰの仕様制限)
    End If
    txtCycle.Text = strValue$
    
    ' 対象
    enmAns = mclsIni.GetEntry(MDEF_SEC$, MDEF_ENT_TARGET$, strValue$)
    If enmAns <> E_IniCtrlResult.icrSuccess Then
        strValue$ = vbNullString$
    End If
    txtCaption.Text = strValue$
    
    ' ﾓｰﾄﾞ ( 0:停止  1:自身は非表示で対象を復元  2:自身は表示で対象を復元  3:自身は非表示で対象を前面押出  4:自身は表示で対象を前面押出 )
    enmAns = mclsIni.GetEntry(MDEF_SEC$, MDEF_ENT_MODE$, strValue$)
    If enmAns <> E_IniCtrlResult.icrSuccess Then
        strValue$ = "0"
    End If
    txtMode.Text = strValue$
    
    If 1 <= pOpal.CIntDef%(strValue$) And pOpal.CIntDef%(strValue$) <= 4 Then
        chkEnable.Value = 1
    Else
        chkEnable.Value = 0
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：timCycle_Timer
' 機  能：検索ｻｲｸﾙ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub timCycle_Timer()
    Dim lngAns  As Long
    Dim lngLp   As Long
    Dim lngHndl As Long
    Dim pOpal   As New OpalClass
    Dim pList   As New StringListClass
    Dim pLine   As New StringListClass
    
    timCycle.Enabled = False
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngAns& = GF_WindowListGet(pList)
    If lngAns& <> 0& Then
        ' 列挙失敗
        GoTo ExitFunc
    End If
    
    ' 得られたﾘｽﾄから検索
    lngLp& = 0&
    Do While (lngLp& < pList.Count&)
    
        ' 分解
        pLine.CommaText = pOpal.RemoveControlCodeString(pList.Strings$(lngLp&))
        
        ' ﾊﾝﾄﾞﾙ変換
        lngHndl& = pOpal.CLngDef(pLine.Strings$(0&))
        Call pLine.Delete(0&)
        
        ' ﾀｲﾄﾙ一致
        If txtCaption.Text = pLine.CommaText Then
            
            ' 一致処理
            Select Case mintMode%
                Case 1: Call zfunSetFormZOrder(lngHndl&, 2)
                Case 2: Call zfunSetFormZOrder(lngHndl&, 2)
                Case 3: Call zfunSetFormZOrder(lngHndl&, 3)
                Case 4: Call zfunSetFormZOrder(lngHndl&, 3)
            End Select
            
            Exit Do
        End If
        
        lngLp& = lngLp& + 1&
    Loop
    
ExitFunc:
    On Error GoTo 0
    timCycle.Enabled = True
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：zsubSetWindow
' 機　能：指定ﾊﾝﾄﾞﾙを持つｳｨﾝﾄﾞｳを前景化する
' 引　数：Long    : ｳｨﾝﾄﾞｳﾊﾝﾄﾞﾙ
'         Boolean : 前面押し出しﾌﾗｸﾞ
' 備　考：ｱｲｺﾝ化されているｳｨﾝﾄﾞｳは復元され、HideｳｨﾝﾄﾞｳはShowされる
'         前面ｵﾌﾟｼｮﾝ付きなら前面に出してActivateする(固定はしない)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub zsubSetWindow(ByVal lnghWnd As Long, ByVal blnTop As Boolean)
    Dim blnRet  As Boolean
    
    Call Err.Clear
    On Error Resume Next
    
    blnRet = (IsIconic(lnghWnd&) <> 0)
    If blnRet Then
        Call OpenIcon(lnghWnd&)
    Else
        Call ShowWindow(lnghWnd&, 5)
    End If
    
    If blnTop Then
        Call SetForegroundWindow(lnghWnd&)
    End If
    
    On Error GoTo 0
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：zfunSetFormZOrder
' 機　能：譲渡されたﾌｫｰﾑ型のZOder表示順を指定した場所へ移す
' 引　数：Form    : 対象ﾌｫｰﾑ
'         Integer : 位置ｺｰﾄﾞ 0:標準  1:最背面  2:前面  3:最前面
' 戻り値：なし
' 備  考：位置ｺｰﾄﾞの規定値は 0 である
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function zfunSetFormZOrder(ByRef hWnd As Long, Optional ByVal intPos As Integer = 0) As Boolean
    Dim lngRet  As Long
    Dim lngHndl As Long
    
    Select Case intPos%
    
        Case 1      ' HWND_BOTTOM
            lngHndl& = 1&
            
        Case 2      ' HWND_TOP
            lngHndl& = 0&
            
        Case 3      ' HWND_TOPMOST
            lngHndl& = -1&
            
        Case Else   ' HWND_NOTOPMOST
            lngHndl& = -2&
            
    End Select
    
    If intPos% = 3 Then
        If mlngPrvhWnd& = hWnd& Then
            ' TopMostを解除する
            lngRet& = SetWindowPos(-2, lngHndl&, 0, 0, 0, 0, &H1 + &H2)
        End If
    End If
    
    lngRet& = SetWindowPos(hWnd&, lngHndl&, 0, 0, 0, 0, &H1 + &H2)
    
    mlngPrvhWnd& = hWnd&
    
    zfunSetFormZOrder = (lngRet& <> 0&)

End Function
