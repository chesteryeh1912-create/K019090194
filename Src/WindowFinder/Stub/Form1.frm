VERSION 5.00
Begin VB.Form frmMain 
   BorderStyle     =   1  '固定(実線)
   Caption         =   "Windowキャプション列挙くん"
   ClientHeight    =   2775
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9090
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2775
   ScaleWidth      =   9090
   StartUpPosition =   3  'Windows の既定値
   Begin VB.ListBox lstResult 
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2040
      ItemData        =   "Form1.frx":0000
      Left            =   120
      List            =   "Form1.frx":0002
      TabIndex        =   1
      Top             =   510
      Width           =   8775
   End
   Begin VB.CommandButton cmdExec 
      Caption         =   "列挙っ！"
      Height          =   315
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1095
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "（列挙して下のリストから選択ダブルクリックでテストできます）"
      Height          =   180
      Left            =   1530
      TabIndex        =   2
      Top             =   180
      Width           =   4665
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：Window列挙ﾂｰﾙ
' ﾌｧｲﾙ正式名：frmMain.frm
' ﾌｧｲﾙの説明：動作中の全てのWindowのﾊﾝﾄﾞﾙとｷｬﾌﾟｼｮﾝを列挙表示する簡易ﾂｰﾙ
'
'                       FirstRev.   2009/04/10 By T.Tometsuka. 設計 (過去のﾓｼﾞｭｰﾙから移植)
'                       Rev 00      2009/04/10 By T.Tometsuka. ﾘﾘｰｽ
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
'  列挙ﾎﾞﾀﾝ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub cmdExec_Click()

    Dim lngAns  As Long
    Dim lngHndl As Long
    Dim pOpal   As New OpalClass
    Dim pResult As New StringListClass
    Dim pLine   As New StringListClass
    
    
    Call lstResult.Clear
    
    lngAns = GF_WindowListGet(pResult)
    If lngAns <> 0 Then
        Call MsgBox("Listup Error. [" & Trim(CStr(lngAns)) & "]", (vbCritical + vbOKOnly), "Confirm")
        Exit Sub
    End If
    
    Do While (0 < pResult.Count)
        pLine.CommaText = pOpal.RemoveControlCodeString(pResult.Strings(0))
        Call pResult.Delete(0)
        lngHndl = pOpal.CLngDef(pLine.Strings(0))
        Call pLine.Delete(0)
        Call lstResult.AddItem(pLine.CommaText)
        lstResult.ItemData(lstResult.NewIndex) = lngHndl
    Loop
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  ﾌｫｰﾑﾛｰﾄﾞ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Form_Load()

    Call lstResult.Clear
    
End Sub


Private Sub lstResult_DblClick()

    Dim lngHndl As Long
    Dim strLine As String
    Dim enmAns  As VbMsgBoxResult
    Dim pOpal   As New OpalClass
    
    
    If lstResult.ListIndex < 0 Then
        Exit Sub
    End If
    
    strLine = lstResult.List(lstResult.ListIndex)
    lngHndl = lstResult.ItemData(lstResult.ListIndex)
    
    enmAns = MsgBox("以下のキャプションを持つフォームを表示できるかテストします。" & vbCrLf & _
                    "よろしいですか？" & vbCrLf & _
                    "'" & strLine & "'", (vbQuestion + vbYesNo + vbDefaultButton2), "検証")
    If enmAns <> VbMsgBoxResult.vbYes Then
        Exit Sub
    End If
    
    Call pOpal.SetForeGround(lngHndl)
    
End Sub

