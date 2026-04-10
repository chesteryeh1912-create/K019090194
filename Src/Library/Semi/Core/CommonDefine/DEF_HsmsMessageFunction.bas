Attribute VB_Name = "modDefHsmsMessageFunction"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
'  ﾓｼﾞｭｰﾙ名称：HSMS型ﾒｯｾｰｼﾞﾋﾞﾙﾄﾞﾓｼﾞｭｰﾙ用 関数ﾌﾟﾛﾄﾀｲﾌﾟﾍｯﾀﾞ
'  ﾌｧｲﾙ正式名：DEF_HsmsMessageFunction.bas
'  ﾌｧｲﾙの説明：HsmsMessageﾓｼﾞｭｰﾙ用の関数ﾌﾟﾛﾄﾀｲﾌﾟ定義をまとめたﾍｯﾀﾞ
'                       FirstRev. 2005/11/25
'                       Rev 00    2006/04/30
'                       Rev 01    2006/05/13 DLL Ver1.11 対応版
'                       Rev 02    2006/12/09 DLL Ver1.20 対応
'                       Rev 03    2007/08/13 DLL Ver1.30 対応
'
'   ※ このﾓｼﾞｭｰﾙは、設計者の許可なく変更しないでください。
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

' ---------------------------------------------------------------------------
'  DLL初期化関数
Public Declare Function HmiMessageLibraryStart Lib "SCTHsmsMsgLib" () _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  DLL終了関数
Public Declare Function HmiMessageLibraryEnd Lib "SCTHsmsMsgLib" () _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾃﾞﾊﾞｯｸﾞﾓｰﾄﾞ設定状態の取得
Public Declare Function HmiGetDebugMode Lib "SCTHsmsMsgLib" ( _
    ByRef lpdwMode As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾃﾞﾊﾞｯｸﾞﾓｰﾄﾞ状態の設定
Public Declare Function HmiSetDebugMode Lib "SCTHsmsMsgLib" ( _
    ByVal dwMode As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  DF文字列のﾘｽﾄﾈｽﾃｨﾝｸﾞﾚﾍﾞﾙﾘﾐｯﾄ値の取得
Public Declare Function HmiGetDfNestLevelLimit Lib "SCTHsmsMsgLib" ( _
    ByRef lpdwLimit As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  DF文字列のﾘｽﾄﾈｽﾃｨﾝｸﾞﾚﾍﾞﾙﾘﾐｯﾄ値の設定
Public Declare Function HmiSetDfNestLevelLimit Lib "SCTHsmsMsgLib" ( _
    ByVal dwLimit As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  DF文字列によるﾒｯｾｰｼﾞ型定義
Public Declare Function HmiCreateMessageByDF Lib "SCTHsmsMsgLib" ( _
    ByVal lpszDfStr As String, _
    ByRef lpdwMsgId As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞ型消去
Public Declare Function HmiDeleteMessage Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞ型のｱｲﾃﾑﾃﾞｰﾀ初期化
Public Declare Function HmiClearMessage Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞ型をﾋﾞﾙﾄﾞしてHSMSﾒｯｾｰｼﾞのMBCを生成
Public Declare Function HmiBuildMessage Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long, _
    ByVal lpszMbcIdBuffer As String, _
    ByVal dwMbcIdBufferLength As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  HSMSﾒｯｾｰｼﾞのMBCを解析してﾒｯｾｰｼﾞ型へ格納する(ﾒｯｾｰｼﾞ型識別番号が0の場合、新規に作成して返す)
Public Declare Function HmiAnalyzeMessage Lib "SCTHsmsMsgLib" ( _
    ByRef lpdwMsgId As Long, _
    ByVal lpszMbcIdBuffer As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  変換に用いたMBC領域の開放を行う
Public Declare Function HmiCloseMbc Lib "SCTHsmsMsgLib" ( _
    ByVal lpszMbcIdBuffer As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞ型のﾍｯﾀﾞ構造体を取得
Public Declare Function HmiGetMessageHead Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long, _
    ByRef lpstructHead As T_HCI_MSGHEADTYPE) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞ型のﾍｯﾀﾞ構造体を設定
Public Declare Function HmiSetMessageHead Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long, _
    ByRef lpstructHead As T_HCI_MSGHEADTYPE) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞ型のｱｲﾃﾑ数(ﾘｽﾄｱｲﾃﾑも含む)を取得
Public Declare Function HmiGetMessageItemCount Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long, _
    ByRef lpdwCount As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞ型の指定ｱｲﾃﾑのﾀｲﾌﾟを取得
Public Declare Function HmiGetMessageItemType Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long, _
    ByVal dwItemNo As Long, _
    ByRef lpdwItemType As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞ型の指定ｱｲﾃﾑの種類に応じた配列数を取得
Public Declare Function HmiGetMessageItemArrayCount Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long, _
    ByVal dwItemNo As Long, _
    ByRef lpdwArrayCount As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞ型の指定した文字型ｱｲﾃﾑのﾃﾞｰﾀを取得
Public Declare Function HmiGetMessageItemString Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long, _
    ByVal dwItemNo As Long, _
    ByVal lpszStringBuffer As String, _
    ByVal dwStringBufferSize As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞ型の指定した数値型ｱｲﾃﾑのﾃﾞｰﾀを取得
Public Declare Function HmiGetMessageItemValue Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long, _
    ByVal dwItemNo As Long, _
    ByVal dwArrayNo As Long, _
    ByRef lpdwValueLo As Long, _
    ByRef lpdwValueHi As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞ型の指定した浮動小数点型ｱｲﾃﾑのﾃﾞｰﾀを取得
Public Declare Function HmiGetMessageItemFloat4 Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long, _
    ByVal dwItemNo As Long, _
    ByVal dwArrayNo As Long, _
    ByRef lpfltFloatBuffer As Double) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞ型の指定した浮動小数点型ｱｲﾃﾑのﾃﾞｰﾀを取得
Public Declare Function HmiGetMessageItemFloat8 Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long, _
    ByVal dwItemNo As Long, _
    ByVal dwArrayNo As Long, _
    ByRef lpfltFloatBuffer As Double) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞ型の指定した文字型ｱｲﾃﾑへﾃﾞｰﾀを設定
Public Declare Function HmiSetMessageItemString Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long, _
    ByVal dwItemNo As Long, _
    ByVal lpszStringBuffer As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞ型の指定した数値型ｱｲﾃﾑへﾃﾞｰﾀを設定
Public Declare Function HmiSetMessageItemValue Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long, _
    ByVal dwItemNo As Long, _
    ByVal dwArrayNo As Long, _
    ByVal dwValueLo As Long, _
    ByVal dwValueHi As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞ型の指定した浮動小数点型ｱｲﾃﾑへﾃﾞｰﾀを設定
Public Declare Function HmiSetMessageItemFloat4 Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long, _
    ByVal dwItemNo As Long, _
    ByVal dwArrayNo As Long, _
    ByVal fltFloatBuffer As Double) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞ型の指定した浮動小数点型ｱｲﾃﾑへﾃﾞｰﾀを設定
Public Declare Function HmiSetMessageItemFloat8 Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long, _
    ByVal dwItemNo As Long, _
    ByVal dwArrayNo As Long, _
    ByVal fltFloatBuffer As Double) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞ型の指定したｱｲﾃﾑのﾊﾞｲﾄﾃﾞｰﾀを取得
Public Declare Function HmiGetMessageItemDynamicByte Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long, _
    ByVal dwItemNo As Long, _
    ByVal dwArrayNo As Long, _
    ByVal dwBytePos As Long, _
    ByRef lpbyteBuffer As Byte) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞ型の指定したｱｲﾃﾑのﾊﾞｲﾄﾃﾞｰﾀを設定
Public Declare Function HmiSetMessageItemDynamicByte Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long, _
    ByVal dwItemNo As Long, _
    ByVal dwArrayNo As Long, _
    ByVal dwBytePos As Long, _
    ByVal byteBuffer As Byte) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾃｷｽﾄｽﾄﾗｸﾁｬ分解に必要なﾊﾟﾗﾒｰﾀを変更する
Public Declare Function HmiStructSetParam Lib "SCTHsmsMsgLib" ( _
    ByVal dwParamNum As Long, _
    ByVal lpszParamValue As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾃｷｽﾄｽﾄﾗｸﾁｬ分解に必要なﾊﾟﾗﾒｰﾀの現在値を取得する
Public Declare Function HmiStructGetParam Lib "SCTHsmsMsgLib" ( _
    ByVal dwParamNum As Long, _
    ByVal lpszParamValue As String, _
    ByVal dwParamValueLength As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞﾕﾆｯﾄを指定してﾃｷｽﾄｽﾄﾗｸﾁｬﾘｽﾄを生成
Public Declare Function HmiStructTextMake Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｽﾄﾗｸﾁｬﾃｷｽﾄをﾌｧｲﾙへ保存
Public Declare Function HmiStructTextSave Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long, _
    ByVal lpszFileName As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｽﾄﾗｸﾁｬﾃｷｽﾄの行数を取得
Public Declare Function HmiStructTextCount Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long, _
    ByVal lpdwCount As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾃｷｽﾄｽﾄﾗｸﾁｬﾘｽﾄのﾘｰﾄﾞ行を先頭へ移動
Public Declare Function HmiStructTextSeekTop Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾃｷｽﾄｽﾄﾗｸﾁｬﾘｽﾄを1行ﾘｰﾄﾞ
Public Declare Function HmiStructTextReadLine Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long, _
    ByVal lpszLineData As String, _
    ByVal dwLineDataLength As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾃｷｽﾄｽﾄﾗｸﾁｬﾘｽﾄを現在のﾘｰﾄﾞ行からﾌﾞﾛｯｸﾘｰﾄﾞ
Public Declare Function HmiStructTextReadBlock Lib "SCTHsmsMsgLib" ( _
    ByVal dwMsgId As Long, _
    ByVal lpszBlockBuffer As String, _
    ByVal dwBlockBufferLength As Long, _
    ByRef lpdwReadLength As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
