Attribute VB_Name = "modDefHsmsSessionFunction"
Option Explicit
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
'  ﾓｼﾞｭｰﾙ名称：HSMS型ｾｯｼｮﾝ管理ﾓｼﾞｭｰﾙ用 関数ﾌﾟﾛﾄﾀｲﾌﾟｺｰﾄﾞﾓｼﾞｭｰﾙ
'  ﾌｧｲﾙ正式名：DEF_HsmsSessionFunction.bas
'  ﾌｧｲﾙの説明：HsmsSessionﾓｼﾞｭｰﾙ用の関数ﾌﾟﾛﾄﾀｲﾌﾟ定義をまとめたｺｰﾄﾞﾓｼﾞｭｰﾙ
'                       FirstRev. 2005/11/25
'                       Rev 00    2005/00/00
'                       Rev 01    2005/11/30 共有ﾒﾓﾘｰ管理手順 修正
'                       Rev 02    2005/12/27 ｲﾍﾞﾝﾄｽﾀｯｸ管理手順 修正
'                       Rev 03    2006/05/13 DLL Ver1.11 対応版
'                       Rev 04    2006/08/08 ｵﾌﾟｼｮﾝ設定追加、ﾀｲﾏｰ強制制御追加
'                       Rev 05    2006/08/10 IPｱﾄﾞﾚｽﾁｪｯｸ機能を追加
'                       Rev 06    2006/12/09 DLL Ver1.20 対応
'                       Rev 07    2007/08/13 DLL Ver1.30 対応
'                       Rev 08    2008/02/27 DLL Ver1.30 対応 同一ｼｽﾃﾑﾊﾞｲﾄの連続送受信許可設定追加
'                       Rev 09    2008/03/05 DLL Ver1.30 対応 受信ﾒｯｾｰｼﾞﾍｯﾀﾞ不正、ﾚﾝｸﾞｽ不正による切断ｵﾌﾟｼｮﾝ追加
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
Public Declare Function HciSessionLibraryStart Lib "SCTHsmsSinLib" ( _
    ByRef lpdwHandle As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  DLL終了関数
Public Declare Function HciSessionLibraryEnd Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  各種ｽﾀｯｸｻｲｽﾞの設定値を取得する
Public Declare Function HcislGetStackMaxSize Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwStackType As Long, _
    ByRef lpdwSize As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｽﾀｯｸｻｲｽﾞの上限を設定する
Public Declare Function HcislSetStackMaxSize Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwStackType As Long, _
    ByVal dwSize As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｺﾈｸｼｮﾝｽﾃｰﾀｽの取得
Public Declare Function HcislGetConnectStatus Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwStatus As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｾﾚｸﾄｽﾃｰﾀｽの取得
Public Declare Function HcislGetSelectStatus Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwStatus As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｾｯｼｮﾝｽﾃｰﾀｽの取得
Public Declare Function HcislGetSessionStatus Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwStatus As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｾｯｼｮﾝ設定済/未済 取得
Public Declare Function HcislGetSessionReady Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwBoolRet As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾃﾞﾊﾞｯｸﾞﾓｰﾄﾞ値を取得
Public Declare Function HcislGetDebugMode Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwBoolRet As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾃﾞﾊﾞｯｸﾞﾓｰﾄﾞ値を設定
Public Declare Function HcislSetDebugMode Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwBoolVal As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾛｸﾞ設定内容を取得
Public Declare Function HcislGetLogSetting Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwLogType As Long, _
    ByVal lpszFileFullPathBuff As String, _
    ByVal dwFileFullPathLength As Long, _
    ByRef lpdwAllowCapacityByte As Long, _
    ByRef lpdwAllowHistoryCount As Long, _
    ByRef lpdwRecycleSetting As Long, _
    ByRef lpdwRecycleHour As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾛｸﾞ動作を設定
Public Declare Function HcislSetLogSetting Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwLogType As Long, _
    ByVal lpszFileFullPath As String, _
    ByVal dwAllowCapacityByte As Long, _
    ByVal dwAllowHistoryCount As Long, _
    ByVal dwRecycleSetting As Long, _
    ByVal dwRecycleHour As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  各ﾀｲﾏｰの設定値を取得
Public Declare Function HcislGetTimerSetting Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwTimerTcp As Long, _
    ByRef lpdwTimerT3 As Long, _
    ByRef lpdwTimerT5 As Long, _
    ByRef lpdwTimerT6 As Long, _
    ByRef lpdwTimerT7 As Long, _
    ByRef lpdwTimerT8 As Long, _
    ByRef lpdwTimerSend As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  各ﾀｲﾏｰのﾘﾐｯﾄを設定
Public Declare Function HcislSetTimerSetting Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwTimerTcp As Long, _
    ByVal dwTimerT3 As Long, _
    ByVal dwTimerT5 As Long, _
    ByVal dwTimerT6 As Long, _
    ByVal dwTimerT7 As Long, _
    ByVal dwTimerT8 As Long, _
    ByVal dwTimerSend As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾄﾗﾝｻﾞｸｼｮﾝ系の許容値を取得する
Public Declare Function HcislGetTransactionLimit Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwOpenTransactionCount As Long, _
    ByRef lpdwRecvByteMaxH As Long, _
    ByRef lpdwRecvByteMaxL As Long, _
    ByRef lpdwSendByteMaxH As Long, _
    ByRef lpdwSendByteMaxL As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾄﾗﾝｻﾞｸｼｮﾝ系の許容値を設定する
Public Declare Function HcislSetTransactionLimit Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwOpenTransactionCount As Long, _
    ByVal dwRecvByteMaxH As Long, _
    ByVal dwRecvByteMaxL As Long, _
    ByVal dwSendByteMaxH As Long, _
    ByVal dwSendByteMaxL As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾛｰｶﾙｴﾝﾃｨﾃｨのIPｱﾄﾞﾚｽとﾎﾟｰﾄ番号の設定値を取得する
Public Declare Function HcislGetLocalEntity Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszIpAddressBuff As String, _
    ByVal dwIpAddressLength As Long, _
    ByRef lpdwPortNum As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾛｰｶﾙｴﾝﾃｨﾃｨのIPｱﾄﾞﾚｽとﾎﾟｰﾄ番号を設定する
Public Declare Function HcislSetLocalEntity Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszIpAddress As String, _
    ByVal dwPortNum As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾘﾓｰﾄｴﾝﾃｨﾃｨのIPｱﾄﾞﾚｽとﾎﾟｰﾄ番号の設定値を取得する
Public Declare Function HcislGetRemoteEntity Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszIpAddressBuff As String, _
    ByVal dwIpAddressLength As Long, _
    ByRef lpdwPortNum As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾘﾓｰﾄｴﾝﾃｨﾃｨのIPｱﾄﾞﾚｽとﾎﾟｰﾄ番号を設定する
Public Declare Function HcislSetRemoteEntity Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszIpAddress As String, _
    ByVal dwPortNum As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｾｯｼｮﾝIDを取得する
Public Declare Function HcislGetSessionID Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwSessionID As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｾｯｼｮﾝIDを設定する
Public Declare Function HcislSetSessionID Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwSessionID As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｴﾝﾃｨﾃｨﾀｲﾌﾟ値を取得する
Public Declare Function HcislGetEntityType Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwEntityType As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｴﾝﾃｨﾃｨﾀｲﾌﾟ値を設定する
Public Declare Function HcislSetEntityType Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwEntityType As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｾｯｼｮﾝの基本設定内容を取得する
Public Declare Function HcislGetSessionConfig Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwConnectionMode As Long, _
    ByRef lpdwOperationType As Long, _
    ByRef lpdwConnectSequenceType As Long, _
    ByRef lpdwSelectSequenceType As Long, _
    ByRef lpdwSelectRefuseType As Long, _
    ByRef lpdwRejectEnable As Long, _
    ByRef lpdwLinkResponseEnable As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｾｯｼｮﾝの基本設定を行う
Public Declare Function HcislSetSessionConfig Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwConnectionMode As Long, _
    ByVal dwOperationType As Long, _
    ByVal dwConnectSequenceType As Long, _
    ByVal dwSelectSequenceType As Long, _
    ByVal dwSelectRefuseType As Long, _
    ByVal dwRejectEnable As Long, _
    ByVal dwLinkResponseEnable As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  次回送信時に適用されるｼｽﾃﾑﾊﾞｲﾄ値を取得
Public Declare Function HcislGetNextSystemByte Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwSystemByte As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  次回送信時に適用されるｼｽﾃﾑﾊﾞｲﾄ値を設定
Public Declare Function HcislSetNextSystemByte Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwSystemByte As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  内部ﾃﾞﾊﾞｯｸﾞﾛｸﾞの容量取得
Public Declare Function HcislGetInternalLogSize Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwLogSize As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  内部ﾃﾞﾊﾞｯｸﾞﾛｸﾞの容量設定
Public Declare Function HcislSetInternalLogSize Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwLogSize As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｼﾞｪﾈﾗﾙﾓｰﾄﾞ時の許可ｾｯｼｮﾝ数を取得
Public Declare Function HcislGetPermitSessionCount Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwCount As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｼﾞｪﾈﾗﾙﾓｰﾄﾞ時の許可ｾｯｼｮﾝﾘｽﾄを初期化
Public Declare Function HcislExecPermitSessionClear Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｼﾞｪﾈﾗﾙﾓｰﾄﾞ時の許可ｾｯｼｮﾝﾘｽﾄからｾｯｼｮﾝIDにて検索
Public Declare Function HcislExecPermitSessionSearch Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwTargetSessionID As Long, _
    ByRef lpdwFindIndex As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｼﾞｪﾈﾗﾙﾓｰﾄﾞ時の許可ｾｯｼｮﾝﾘｽﾄから指定ｲﾝﾃﾞｯｸｽのｾｯｼｮﾝを削除
Public Declare Function HcislExecPermitSessionDel Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwTargetIndex As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｼﾞｪﾈﾗﾙﾓｰﾄﾞ時の許可ｾｯｼｮﾝﾘｽﾄへ新たにｾｯｼｮﾝを追加する
Public Declare Function HcislExecPermitSessionAdd Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszIpAddress As String, _
    ByVal dwPortNum As Long, _
    ByVal dwSessionID As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｼﾞｪﾈﾗﾙﾓｰﾄﾞ時の許可ｾｯｼｮﾝﾘｽﾄから指定ｲﾝﾃﾞｯｸｽのｾｯｼｮﾝを取得
Public Declare Function HcislExecPermitSessionGet Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwTargetIndex As Long, _
    ByVal lpszIpAddressBuff As String, _
    ByVal dwIpAddressLength As Long, _
    ByRef lpdwPortNum As Long, _
    ByRef lpdwSessionID As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｾｯｼｮﾝｴﾝﾃｨﾃｨの初期化
Public Declare Function HcislExecSessionInitiate Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｾｯｼｮﾝｴﾝﾃｨﾃｨの終了
Public Declare Function HcislExecSessionTerminate Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  接続開始
Public Declare Function HcislExecConnect Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  切断開始
Public Declare Function HcislExecDisconnect Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  手動によるｾﾚｸﾄ要求
Public Declare Function HcislExecSelectReq Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszMbcId As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  手動によるｾﾚｸﾄ応答
Public Declare Function HcislExecSelectRsp Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszMbcId As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  手動によるｾﾚｸﾄ解除要求
Public Declare Function HcislExecDeselectReq Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszMbcId As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  手動によるｾﾚｸﾄ解除応答
Public Declare Function HcislExecDeselectRsp Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszMbcId As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  手動によるﾘﾝｸﾁｪｯｸ要求
Public Declare Function HcislExecLinkReq Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszMbcId As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  手動によるﾘﾝｸﾁｪｯｸ応答
Public Declare Function HcislExecLinkRsp Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszMbcId As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  手動によるｾﾊﾟﾚｰﾄ手続き実行
Public Declare Function HcislExecSeparate Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszMbcId As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  手動によるﾘｼﾞｪｸﾄ通知
Public Declare Function HcislExecReject Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszMbcId As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  SECSﾒｯｾｰｼﾞの送信
Public Declare Function HcislExecSecsSend Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszMbcId As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  Secsﾒｯｾｰｼﾞのｽﾄﾘｰﾑ9ｼﾘｰｽﾞを送信
Public Declare Function HcislExecSecsS9Send Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwFunctionNo As Long, _
    ByVal lpszMbcId As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｵﾌﾟｼｮﾝﾊﾟﾗﾒｰﾀ設定実施
Public Declare Function HcislExecSetOptionParam Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwParamNum As Long, _
    ByVal dwParamValue As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｵﾌﾟｼｮﾝﾊﾟﾗﾒｰﾀ設定取得
Public Declare Function HcislExecGetOptionParam Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwParamNum As Long, _
    ByRef lpdwParamValue As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾌﾟﾛﾄｺﾙﾀｲﾏｰT3,T5,T6,T7の無効化(T3,T6の時はlpszMbcId必須)
Public Declare Function HcislExecProtcolTimerOff Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwTimerType As Long, _
    ByVal lpszMbcId As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  指定ﾛｰｶﾙIPｱﾄﾞﾚｽが有効かﾁｪｯｸ
Public Declare Function HcislCheckValidateLocalIP Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszIpAddress As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  有効なﾛｰｶﾙIPｱﾄﾞﾚｽの列挙
Public Declare Function HcislGetValidateLocalIP Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwCsvLength As Long, _
    ByVal lpszCsvIpList As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  現在処理中のﾄﾗﾝｻﾞｸｼｮﾝ数を取得
Public Declare Function HcislGetOpenTransactionCount Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwSendRecvBit As Long, _
    ByRef lpdwCount As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｲﾍﾞﾝﾄ数を取得する
Public Declare Function HcislGetEventCount Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwCount As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｲﾍﾞﾝﾄﾃﾞｰﾀを取得する
Public Declare Function HcislGetEventData Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwEventNo As Long, _
    ByRef lpdwEventCode As Long, _
    ByVal lpszMbcId As String, _
    ByVal dwMbcLength As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｲﾍﾞﾝﾄ種類から表示文字列を生成する
Public Declare Function HcislGetEventString Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwLanguageCode As Long, _
    ByVal dwEventCode As Long, _
    ByVal lpszEventStringBuff As String, _
    ByVal dwEventStringLength As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｲﾍﾞﾝﾄﾃﾞｰﾀを削除する
Public Declare Function HcislDelEventData Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwEventNo As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾛｸﾞﾌｧｲﾙに任意の文字列を埋め込む
Public Declare Function HcislSessionLogWrite Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwTimeFlag As Long, _
    ByVal lpszLogString As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞﾌﾞﾛｯｸﾒﾓﾘｰからﾍｯﾀﾞ情報を取得する
Public Declare Function HcislGetMbcHeadData Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszMbcId As String, _
    ByRef lpstructHead As T_HCI_MSGHEADTYPE) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞﾌﾞﾛｯｸﾒﾓﾘｰの全体ｻｲｽﾞを取得する
Public Declare Function HcislGetMbcBinarySize Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszMbcId As String, _
    ByRef lpdwSize As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞﾌﾞﾛｯｸﾒﾓﾘｰのﾃﾞｰﾀを取得する
Public Declare Function HcislGetMbcBinaryBlock Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszMbcId As String, _
    ByVal dwByteOffset As Long, _
    ByVal dwByteSize As Long, _
    ByRef lpucBuffer As Byte) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  受信許可ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ定義ﾘｽﾄを初期化
Public Declare Function HcislRcvPermitSFList_Clear Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  受信許可ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ定義ﾘｽﾄにｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを追加
Public Declare Function HcislRcvPermitSFList_Add Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwStreamNo As Long, _
    ByVal dwFunctionNo As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  受信許可ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ定義ﾘｽﾄからｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを削除
Public Declare Function HcislRcvPermitSFList_Del Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwStreamNo As Long, _
    ByVal dwFunctionNo As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  受信許可ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ定義ﾘｽﾄの数を取得
Public Declare Function HcislRcvPermitSFList_Count Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwCount As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  受信許可ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ定義ﾘｽﾄにｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝが定義されているか検査する
Public Declare Function HcislRcvPermitSFList_Exist Lib "SCTHsmsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwStreamNo As Long, _
    ByVal dwFunctionNo As Long, _
    ByRef lpdwListIndex As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------

