VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SessionStackUnit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ｾｯｼｮﾝｲﾍﾞﾝﾄ単体ｸﾗｽ
' ﾌｧｲﾙ正式名：SessionStackUnit.cls
' ﾌｧｲﾙの説明：ｾｯｼｮﾝDLLのｲﾍﾞﾝﾄｽﾀｯｸを単体管理する為のﾃﾞｰﾀﾕﾆｯﾄとして利用するﾐﾆｸﾗｽ
'
'                       FirstRev.   2009/02/13 By T.Tometsuka. 設計
'                       Rev 00      2009/02/13 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/02/14 By T.Tometsuka. ﾒﾝﾊﾞ変更
'                       Rev 02      2009/02/27 By T.Tometsuka. ﾕﾆｯﾄの参照手順調整
'
' 本ｸﾗｽはDLLｲﾍﾞﾝﾄｽﾀｯｸﾌｫﾙﾀﾞでｺﾚｸｼｮﾝ管理する為に用意したﾒﾝﾊﾞに過ぎない
' 従ってﾌﾟﾛﾊﾟﾃｨ以外の機能は持たない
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
' ﾌﾟﾛﾊﾟﾃｨ変数 (直接ｱｸｾｽ用)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public prConfirm        As Boolean      ' DLLｲﾍﾞﾝﾄ取得確認ﾌﾗｸﾞ
Public prComplete       As Boolean      ' DLLｲﾍﾞﾝﾄ処理完了ﾌﾗｸﾞ
Public prEventCode      As Long         ' DLLｲﾍﾞﾝﾄｺｰﾄﾞ
Public prMbcID          As String       ' DLLｲﾍﾞﾝﾄMBC識別ID

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    prConfirm = False   ' DLLｲﾍﾞﾝﾄ取得確認ﾌﾗｸﾞ
    prComplete = False  ' DLLｲﾍﾞﾝﾄ処理完了ﾌﾗｸﾞ
    prEventCode = 0     ' DLLｲﾍﾞﾝﾄｺｰﾄﾞ
    prMbcID = ""        ' DLLｲﾍﾞﾝﾄMBC識別ID

End Sub

