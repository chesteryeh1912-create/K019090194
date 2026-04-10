VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "MessageSequenceStep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ﾒｯｾｰｼﾞｼｰｹﾝｽｽﾃｯﾌﾟｸﾗｽ
' ﾌｧｲﾙ正式名：MessageSequenceStep.cls
' ﾌｧｲﾙの説明：ﾒｯｾｰｼﾞｼｰｹﾝｽのｽﾃｯﾌﾟ単体の管理をする為のﾃﾞｰﾀﾕﾆｯﾄとして利用するﾐﾆｸﾗｽ
'
'                       FirstRev.   2009/02/16 By T.Tometsuka. 設計
'                       Rev 00      2009/02/17 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/02/27 By T.Tometsuka. ｺﾝｽﾄﾗｸﾀの記述修正
'
' 本ｸﾗｽはｼｰｹﾝｽﾘｽﾄでｺﾚｸｼｮﾝ管理する為に用意したﾒﾝﾊﾞに過ぎない
' 従ってﾒﾝﾊﾞ入出力の基本ﾌﾟﾛﾊﾟﾃｨ以外の機能は持たない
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
Public prMbcID      As String                   '  ｽﾃｯﾌﾟの識別用MBC値
Public prParam      As String                   '  ｽﾃｯﾌﾟの汎用ﾃﾞｰﾀ
Public prSFUnit     As New StreamFunctionUnit   '  ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾕﾆｯﾄ

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    prMbcID = ""            ' ｽﾃｯﾌﾟの識別用MBC値
    prParam = ""            ' ｽﾃｯﾌﾟの汎用ﾃﾞｰﾀ
    Call prSFUnit.Clear     ' ｽﾃｯﾌﾟのｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ
    
End Sub

