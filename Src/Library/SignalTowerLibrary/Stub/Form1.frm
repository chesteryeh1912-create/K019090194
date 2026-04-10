VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmTest 
   BorderStyle     =   1  '固定(実線)
   Caption         =   "シグナルタワー制御マップ検証"
   ClientHeight    =   3135
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5370
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   3135
   ScaleWidth      =   5370
   StartUpPosition =   3  'Windows の既定値
   Begin VB.CommandButton cmdSample 
      Caption         =   "参考関数"
      Height          =   375
      Left            =   3570
      TabIndex        =   23
      Top             =   2640
      Width           =   1245
   End
   Begin VB.Frame fraB 
      BorderStyle     =   0  'なし
      Height          =   405
      Left            =   2400
      TabIndex        =   19
      Top             =   2100
      Width           =   2865
      Begin VB.OptionButton optB 
         Caption         =   "OFF"
         Height          =   225
         Index           =   0
         Left            =   90
         TabIndex        =   22
         Top             =   90
         Width           =   855
      End
      Begin VB.OptionButton optB 
         Caption         =   "ON"
         Height          =   225
         Index           =   1
         Left            =   1050
         TabIndex        =   21
         Top             =   90
         Width           =   855
      End
      Begin VB.OptionButton optB 
         Caption         =   "BLINK"
         Height          =   225
         Index           =   2
         Left            =   1980
         TabIndex        =   20
         Top             =   90
         Width           =   855
      End
   End
   Begin VB.Frame fraG 
      BackColor       =   &H0000FF00&
      BorderStyle     =   0  'なし
      Height          =   405
      Left            =   2400
      TabIndex        =   15
      Top             =   1650
      Width           =   2865
      Begin VB.OptionButton optG 
         BackColor       =   &H0000FF00&
         Caption         =   "BLINK"
         Height          =   225
         Index           =   2
         Left            =   1980
         TabIndex        =   18
         Top             =   90
         Width           =   855
      End
      Begin VB.OptionButton optG 
         BackColor       =   &H0000FF00&
         Caption         =   "ON"
         Height          =   225
         Index           =   1
         Left            =   1050
         TabIndex        =   17
         Top             =   90
         Width           =   855
      End
      Begin VB.OptionButton optG 
         BackColor       =   &H0000FF00&
         Caption         =   "OFF"
         Height          =   225
         Index           =   0
         Left            =   90
         TabIndex        =   16
         Top             =   90
         Width           =   855
      End
   End
   Begin VB.Frame fraY 
      BackColor       =   &H0000FFFF&
      BorderStyle     =   0  'なし
      Height          =   405
      Left            =   2400
      TabIndex        =   11
      Top             =   1200
      Width           =   2865
      Begin VB.OptionButton optY 
         BackColor       =   &H0000FFFF&
         Caption         =   "OFF"
         Height          =   225
         Index           =   0
         Left            =   90
         TabIndex        =   14
         Top             =   90
         Width           =   855
      End
      Begin VB.OptionButton optY 
         BackColor       =   &H0000FFFF&
         Caption         =   "ON"
         Height          =   225
         Index           =   1
         Left            =   1050
         TabIndex        =   13
         Top             =   90
         Width           =   855
      End
      Begin VB.OptionButton optY 
         BackColor       =   &H0000FFFF&
         Caption         =   "BLINK"
         Height          =   225
         Index           =   2
         Left            =   1980
         TabIndex        =   12
         Top             =   90
         Width           =   855
      End
   End
   Begin VB.Frame fraR 
      BackColor       =   &H000000FF&
      BorderStyle     =   0  'なし
      Height          =   405
      Left            =   2400
      TabIndex        =   7
      Top             =   750
      Width           =   2865
      Begin VB.OptionButton optR 
         BackColor       =   &H000000FF&
         Caption         =   "BLINK"
         Height          =   225
         Index           =   2
         Left            =   1980
         TabIndex        =   10
         Top             =   90
         Width           =   855
      End
      Begin VB.OptionButton optR 
         BackColor       =   &H000000FF&
         Caption         =   "ON"
         Height          =   225
         Index           =   1
         Left            =   1050
         TabIndex        =   9
         Top             =   90
         Width           =   855
      End
      Begin VB.OptionButton optR 
         BackColor       =   &H000000FF&
         Caption         =   "OFF"
         Height          =   225
         Index           =   0
         Left            =   90
         TabIndex        =   8
         Top             =   90
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "変更"
      Height          =   405
      Left            =   870
      TabIndex        =   6
      Top             =   2640
      Width           =   675
   End
   Begin VB.ListBox lstMap 
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1860
      ItemData        =   "Form1.frx":0000
      Left            =   120
      List            =   "Form1.frx":0007
      TabIndex        =   5
      Top             =   690
      Width           =   2175
   End
   Begin VB.CommandButton cmdDel 
      Caption         =   "削除"
      Height          =   405
      Left            =   1620
      TabIndex        =   4
      Top             =   2640
      Width           =   675
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "追加"
      Height          =   405
      Left            =   120
      TabIndex        =   3
      Top             =   2640
      Width           =   675
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "セーブ"
      Height          =   405
      Left            =   2370
      TabIndex        =   2
      Top             =   150
      Width           =   1065
   End
   Begin VB.CommandButton cmdLoad 
      Caption         =   "ロード"
      Height          =   405
      Left            =   1230
      TabIndex        =   1
      Top             =   150
      Width           =   1065
   End
   Begin VB.CommandButton cmdInit 
      Caption         =   "初期化"
      Height          =   405
      Left            =   90
      TabIndex        =   0
      Top             =   150
      Width           =   1065
   End
   Begin MSComDlg.CommonDialog dlgOpen 
      Left            =   4530
      Top             =   90
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      CancelError     =   -1  'True
      Filter          =   "DATファイル (*.dat)|*.dat|全てのファイル|*.*"
   End
End
Attribute VB_Name = "frmTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ｼｸﾞﾅﾙﾀﾜｰ制御ﾏｯﾌﾟﾃﾞｰﾀの操作検証画面
' ﾌｧｲﾙ正式名：frmTest.frm
' ﾌｧｲﾙの説明：ｼｸﾞﾅﾙﾀﾜｰ制御ﾏｯﾌﾟﾃﾞｰﾀの操作を検証する機能を提供する画面
'
'                       FirstRev.   2009/02/18 By T.Tometsuka. 設計
'                       Rev 00      2009/02/18 By T.Tometsuka. ﾘﾘｰｽ
'
'
' 本ﾓｼﾞｭｰﾙは検証用の画面です。
' 実機では使用しません。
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
' 内部処理用
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mstrFileName    As String
Private mclsSigMap      As New SignalTowerMap

' ---------------------------------------------------------------------------
' 関数名：zsubListSel
' 機  能：選択行の表示展開
' 引  数：Long : ｲﾝﾃﾞｯｸｽ (-1:全選択解除)
' ---------------------------------------------------------------------------
Private Sub zsubListSel(ByVal lngIndex As Long)

    Dim lngLp   As Long
    Dim lngVal  As Long
    
    
    If lngIndex < 0 Then
        lngLp = 0
        Do While (lngLp < 3)
            optR(lngLp).Value = False
            optY(lngLp).Value = False
            optG(lngLp).Value = False
            optB(lngLp).Value = False
            lngLp = lngLp + 1
        Loop
    Else
    
        Select Case mclsSigMap.StatusValue(lngIndex, 0)
            Case E_SignalStatusValue.essv_Void:     optR(0).Value = True
            Case E_SignalStatusValue.essv_On:       optR(1).Value = True
            Case E_SignalStatusValue.essv_Blink:    optR(2).Value = True
        End Select
        
        Select Case mclsSigMap.StatusValue(lngIndex, 1)
            Case E_SignalStatusValue.essv_Void:     optY(0).Value = True
            Case E_SignalStatusValue.essv_On:       optY(1).Value = True
            Case E_SignalStatusValue.essv_Blink:    optY(2).Value = True
        End Select
        
        Select Case mclsSigMap.StatusValue(lngIndex, 2)
            Case E_SignalStatusValue.essv_Void:     optG(0).Value = True
            Case E_SignalStatusValue.essv_On:       optG(1).Value = True
            Case E_SignalStatusValue.essv_Blink:    optG(2).Value = True
        End Select
        
        Select Case mclsSigMap.StatusValue(lngIndex, 3)
            Case E_SignalStatusValue.essv_Void:     optB(0).Value = True
            Case E_SignalStatusValue.essv_On:       optB(1).Value = True
            Case E_SignalStatusValue.essv_Blink:    optB(2).Value = True
        End Select
    End If
    
            
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubListSet
' 機  能：ﾘｽﾄ表示の構築
' ---------------------------------------------------------------------------
Private Sub zsubListSet()

    Dim lngLp   As Long
    Dim strLine As String
    Dim pLine   As New StringListClass
    
    
    Call zsubListSel(-1)
    
    Call lstMap.Clear
    
    lngLp = 0
    Do While (lngLp < mclsSigMap.StatusCount)
        strLine = mclsSigMap.ListSrc(lngLp)
        pLine.CommaText = strLine
        strLine = Format(CLng(pLine.Strings(0)), "0000") & " : " & pLine.Strings(1)
        Call lstMap.AddItem(strLine)
        lngLp = lngLp + 1
    Loop
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：cmdAdd_Click
' 機  能：追加ﾎﾞﾀﾝ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub cmdAdd_Click()

    Dim lngAns      As Long
    Dim lngAdd      As Long
    Dim lngLp       As Long
    Dim strLine     As String
    Dim strName     As String
    Dim pOpal       As New OpalClass
    Dim pLine       As New StringListClass
    Dim enmVal()    As E_SignalStatusValue
    
    
    strLine = InputBox("アドレスと名前と値を 'adrs,name,nnnn' 形式で入力してください。", _
                       "追加リストの入力", _
                       "0000,DummyList,0000")
                       
    If Trim(strLine) = "" Then
        Exit Sub
    End If
    
    pLine.CommaText = strLine
    If pLine.Count < 3 Then
        Call MsgBox("入力が正しくありません。", (vbExclamation + vbOKOnly), "確認")
        Exit Sub
    End If
    
    lngAdd = pOpal.CLngDef(pLine.Strings(0), -1)
    If lngAdd < 0 Then
        Call MsgBox("アドレスが正しくありません。", (vbExclamation + vbOKOnly), "確認")
        Exit Sub
    End If
    
    strName = Trim(pLine.Strings(1))
    If strName = "" Then
        Call MsgBox("名前が正しくありません。", (vbExclamation + vbOKOnly), "確認")
        Exit Sub
    End If
    
    If Len(Trim(pLine.Strings(2))) <> mclsSigMap.StatusUnit Then
        Call MsgBox("値の個数が正しくありません。", (vbExclamation + vbOKOnly), "確認")
        Exit Sub
    End If
    
    ReDim enmVal(0 To (mclsSigMap.StatusUnit - 1))
    
    For lngLp = 1 To CLng(mclsSigMap.StatusUnit)
        Select Case Mid(pLine.Strings(2), lngLp, 1)
            Case "1":   enmVal(lngLp - 1) = E_SignalStatusValue.essv_On
            Case "2":   enmVal(lngLp - 1) = E_SignalStatusValue.essv_Blink
            Case Else:  enmVal(lngLp - 1) = E_SignalStatusValue.essv_Void
        End Select
    Next lngLp
    
    lngAns = mclsSigMap.ListAdd(lngAdd, strName, 4, enmVal)
    If lngAns <> 0 Then
        Erase enmVal
        Call MsgBox("追加エラー [" & Trim(CStr(lngAns)) & "]", (vbExclamation + vbOKOnly), "確認")
        Exit Sub
    End If
    
    Erase enmVal
    
    Call zsubListSet
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：cmdDel_Click
' 機  能：削除ﾎﾞﾀﾝ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub cmdDel_Click()

    Dim lngLp   As Long
    Dim lngAns  As Long
    
    
    lngLp = lstMap.ListIndex
    If lngLp < 0 Then
        Call MsgBox("リストを選択してください。", (vbExclamation + vbOKOnly), "確認")
        Exit Sub
    End If
    
    lngAns = mclsSigMap.ListDel(lngLp)
    If lngAns <> 0 Then
        Call MsgBox("削除エラー [" & Trim(CStr(lngAns)) & "]", (vbExclamation + vbOKOnly), "確認")
        Exit Sub
    End If
    
    Call zsubListSet
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：cmdEdit_Click
' 機  能：編集ﾎﾞﾀﾝ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub cmdEdit_Click()

    Dim lngIndex    As Long
    Dim lngLp       As Long
    Dim strVal      As String
    Dim strLine     As String
    
    
    lngIndex = lstMap.ListIndex
    If lngIndex < 0 Then
        Call MsgBox("リストを選択してください。", (vbExclamation + vbOKOnly), "確認")
        Exit Sub
    End If
    
    lngLp = 0
    Do While (lngLp < mclsSigMap.StatusUnit)
        strVal = strVal & Trim(CStr(mclsSigMap.StatusValue(lngIndex, lngLp)))
        lngLp = lngLp + 1
    Loop
    
    strLine = InputBox("選択中のリストの変更値を 'nnnn' 形式で入力してください。", _
                       "変更値の入力", _
                       strVal)
    
    If Trim(strLine) = "" Then
        Exit Sub
    End If
    
    If Len(strLine) <> mclsSigMap.StatusUnit Then
        Call MsgBox("値の個数が正しくありません。", (vbExclamation + vbOKOnly), "確認")
        Exit Sub
    End If
    
    lngLp = 0
    Do While (lngLp < mclsSigMap.StatusUnit)
        Select Case Mid(strLine, (lngLp + 1), 1)
            Case "1":   mclsSigMap.StatusValue(lngIndex, lngLp) = E_SignalStatusValue.essv_On
            Case "2":   mclsSigMap.StatusValue(lngIndex, lngLp) = E_SignalStatusValue.essv_Blink
            Case Else:  mclsSigMap.StatusValue(lngIndex, lngLp) = E_SignalStatusValue.essv_Void
        End Select
        lngLp = lngLp + 1
    Loop
    
    Call zsubListSet
    
    lstMap.ListIndex = lngIndex
        
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：cmdInit_Click
' 機  能：初期化ﾎﾞﾀﾝ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub cmdInit_Click()

    Dim enmAns  As VbMsgBoxResult
    
    
    enmAns = MsgBox("リストを初期化しますか？", (vbQuestion + vbYesNo + vbDefaultButton2), "確認")
    If enmAns = VbMsgBoxResult.vbYes Then
        Call mclsSigMap.ListClear
        Call zsubListSet
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：cmdLoad_Click
' 機  能：ﾛｰﾄﾞﾎﾞﾀﾝ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub cmdLoad_Click()

    Dim lngErr  As Long
    Dim lngAns  As Long
    Dim strFile As String
    
    
    Call Err.Clear
    On Error Resume Next
    
    Call dlgOpen.ShowOpen
    lngErr = Err.Number
    
    On Error GoTo 0
    
    If lngErr <> 0 Then
        Exit Sub
    End If
    
    Call mclsSigMap.ListClear
    
    strFile = dlgOpen.FileName
    lngAns = mclsSigMap.FileLoad(strFile)
    If lngAns <> 0 Then
        Call MsgBox("ロードエラー [" & Trim(CStr(lngAns)) & "]", (vbCritical + vbOKOnly), "確認")
        Exit Sub
    End If
    
    Call zsubListSet
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：cmdSample_Click
' 機  能：参考関数
' 備  考：（参考用の記述です)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub cmdSample_Click()
    Call MsgBox("参考用" & vbCrLf & "詳細は cmdSample_Click関数を見よ")
    
    
#If False Then

    mclsSigMap がマップインスタンス


    ① PLCへの書き込みを行う場合の手順
    
        書込値 = ""
        
        For 桁 = 0 To (mclsSigMap.StatusUnit - 1)
        
            書込値 = 書込値 & Trim(CStr(mclsSigMap.StatusValue(リスト番号, 桁)))
            
        Next 桁
        
        書込アドレス = mclsSigMap.IndexToAdd(リスト番号)
        
        
    ② PLCから取得したデータをマップの既存のリストの設定へ逆展開する場合の手順
       この方法は､PLC上の設定をファイルへ保存する､バックアップ的な要素で使う場合に有効
       
        読取値 = PLC上のデータを4桁文字化したもの
       
        For 桁 = 0 To (mclsSigMap.StatusUnit - 1)
            
            Select Case Mid(読取値, (桁 + 1), 1)
                Case "1":   mclsSigMap.StatusValue(リスト番号, 桁) = E_SignalStatusValue.essv_On
                Case "2":   mclsSigMap.StatusValue(リスト番号, 桁) = E_SignalStatusValue.essv_Blink
                Case Else:  mclsSigMap.StatusValue(リスト番号, 桁) = E_SignalStatusValue.essv_Void
            End Select
       
        Next 桁
       
       
#End If
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：cmdSave_Click
' 機  能：ｾｰﾌﾞﾎﾞﾀﾝ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub cmdSave_Click()

    Dim lngErr  As Long
    Dim lngAns  As Long
    Dim strFile As String
    
    
    Call Err.Clear
    On Error Resume Next
    
    Call dlgOpen.ShowSave
    lngErr = Err.Number
    
    On Error GoTo 0
    
    If lngErr <> 0 Then
        Exit Sub
    End If
    
    strFile = dlgOpen.FileName
    lngAns = mclsSigMap.FileSave(strFile)
    If lngAns <> 0 Then
        Call MsgBox("セーブエラー [" & Trim(CStr(lngAns)) & "]", (vbCritical + vbOKOnly), "確認")
        Exit Sub
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Form_Load
' 機  能：ﾌｫｰﾑﾛｰﾄﾞ時ｲﾍﾞﾝﾄ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_Load()

    With dlgOpen
        .Flags = (cdlOFNNoChangeDir Or _
                  cdlOFNHelpButton Or _
                  cdlOFNLongNames)
        .InitDir = App.Path
    End With
    
    mstrFileName = ""
    
    Call mclsSigMap.ListClear
    
    Call lstMap.Clear
    
    Call zsubListSel(-1)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：lstMap_Click
' 機  能：ﾘｽﾄ選択
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub lstMap_Click()

    Dim lngIndex    As Long
    
    
    lngIndex = lstMap.ListIndex
    Call zsubListSel(lngIndex)
    
End Sub

