Attribute VB_Name = "RasSub"
'============================================================================
'
'       ウェハー剥離装置
'
'           [ RasSub ]
'
'           PibocRasモジュール
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2010/09/02
'
'============================================================================
' VBPに下記を追加
'   Reference=*\G{D275D931-63CB-11D5-BD56-0040264194E1}#1.0#0#C:\Program Files\Meidensha\PibocRas\PibocRas.exe#PibocRas 1.0 タイプ ライブラリ
'============================================================================
Option Explicit

'============================================================================
' 変数宣言
'============================================================================
Private m_erasobj        As Eras

' RAS初期化処理
Public Function fncRasInit() As Boolean
    Dim blnRet      As Boolean

    On Error GoTo ExitFunc

    blnRet = False
    Set m_erasobj = New Eras
    blnRet = True

ExitFunc:
    On Error GoTo 0
    fncRasInit = blnRet
End Function
'----------------------------------------------------------------------------

' RASｽﾃｰﾀｽ読込み処理
Public Function fncRasStatusRead() As Integer
    Dim sbits       As Integer

    On Error GoTo ExitFunc

    sbits% = 0
    sbits% = m_erasobj.RasStatus

ExitFunc:
    On Error GoTo 0
    fncRasStatusRead = sbits%
End Function
'----------------------------------------------------------------------------

' RAS終了処理
Public Function fncRasEnd() As Boolean
    Dim blnRet      As Boolean

    On Error GoTo ExitFunc

    blnRet = False
    Set m_erasobj = Nothing
    blnRet = True

ExitFunc:
    On Error GoTo 0
    fncRasEnd = blnRet
End Function
'----------------------------------------------------------------------------

