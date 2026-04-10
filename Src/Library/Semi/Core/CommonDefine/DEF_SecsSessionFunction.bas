Attribute VB_Name = "modDefSecsSessionFunction"
Option Explicit
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
'  ﾓｼﾞｭｰﾙ名称：SECS型ｾｯｼｮﾝ管理ﾓｼﾞｭｰﾙ用 関数ﾌﾟﾛﾄﾀｲﾌﾟｺｰﾄﾞﾓｼﾞｭｰﾙ
'  ﾌｧｲﾙ正式名：DEF_SecsSessionFunction.bas
'  ﾌｧｲﾙの説明：SecsSessionﾓｼﾞｭｰﾙ用の関数ﾌﾟﾛﾄﾀｲﾌﾟ定義をまとめたｺｰﾄﾞﾓｼﾞｭｰﾙ
'                       FirstRev. 2007/06/08
'                       Rev 00    2007/06/08
'                       Rev 01    2007/08/13 DLL Ver1.30 対応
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
Public Declare Function SciSessionLibraryStart Lib "SCTSecsSinLib" ( _
    ByRef lpdwHandle As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  DLL終了関数
Public Declare Function SciSessionLibraryEnd Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  各種ｽﾀｯｸｻｲｽﾞの設定値を取得する
Public Declare Function ScislGetStackMaxSize Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwStackType As Long, _
    ByRef lpdwSize As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｽﾀｯｸｻｲｽﾞの上限を設定する
Public Declare Function ScislSetStackMaxSize Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwStackType As Long, _
    ByVal dwSize As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｺﾈｸｼｮﾝｽﾃｰﾀｽの取得
Public Declare Function ScislGetConnectStatus Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwStatus As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｾｯｼｮﾝｽﾃｰﾀｽの取得
Public Declare Function ScislGetSessionStatus Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwStatus As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  送受信ｽﾃｰﾀｽの取得
Public Declare Function ScislGetTransferStatus Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwStatus As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｾｯｼｮﾝ設定済/未済 取得
Public Declare Function ScislGetSessionReady Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwBoolRet As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾃﾞﾊﾞｯｸﾞﾓｰﾄﾞ値を取得
Public Declare Function ScislGetDebugMode Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwBoolRet As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾃﾞﾊﾞｯｸﾞﾓｰﾄﾞ値を設定
Public Declare Function ScislSetDebugMode Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwBoolVal As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾛｸﾞ設定内容を取得
Public Declare Function ScislGetLogSetting Lib "SCTSecsSinLib" ( _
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
Public Declare Function ScislSetLogSetting Lib "SCTSecsSinLib" ( _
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
Public Declare Function ScislGetTimerSetting Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwTimerT1 As Long, _
    ByRef lpdwTimerT2 As Long, _
    ByRef lpdwTimerT3 As Long, _
    ByRef lpdwTimerT4 As Long, _
    ByRef lpdwRetryCount As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  各ﾀｲﾏｰのﾘﾐｯﾄを設定
Public Declare Function ScislSetTimerSetting Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwTimerT1 As Long, _
    ByVal dwTimerT2 As Long, _
    ByVal dwTimerT3 As Long, _
    ByVal dwTimerT4 As Long, _
    ByVal dwRetryCount As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾄﾗﾝｻﾞｸｼｮﾝ系の許容値を取得する
Public Declare Function ScislGetTransactionLimit Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwOpenTransactionCount As Long, _
    ByRef lpdwRecvByteMax As Long, _
    ByRef lpdwSendByteMax As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾄﾗﾝｻﾞｸｼｮﾝ系の許容値を設定する
Public Declare Function ScislSetTransactionLimit Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwOpenTransactionCount As Long, _
    ByVal dwRecvByteMax As Long, _
    ByVal dwSendByteMax As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  端末のｼﾘｱﾙﾎﾟｰﾄの設定値を取得する
Public Declare Function ScislGetSessionPort Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwPortNum As Long, _
    ByRef lpdwBps As Long, _
    ByRef lpdwChrBit As Long, _
    ByRef lpdwPrtBit As Long, _
    ByRef lpdwStopBit As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  端末のｼﾘｱﾙﾎﾟｰﾄを設定する
Public Declare Function ScislSetSessionPort Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwPortNum As Long, _
    ByVal dwBps As Long, _
    ByVal dwChrBit As Long, _
    ByVal dwPrtBit As Long, _
    ByVal dwStopBit As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｾｯｼｮﾝの基本設定内容を取得する
Public Declare Function ScislGetSessionConfig Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwDeviceID As Long, _
    ByRef lpdwConnectionMode As Long, _
    ByRef lpdwEntityType As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｾｯｼｮﾝの基本設定を行う
Public Declare Function ScislSetSessionConfig Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwDeviceID As Long, _
    ByVal dwConnectionMode As Long, _
    ByVal dwEntityType As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  次回送信時に適用されるｼｽﾃﾑﾊﾞｲﾄ値を取得
Public Declare Function ScislGetNextSystemByte Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwSystemByte As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  次回送信時に適用されるｼｽﾃﾑﾊﾞｲﾄ値を設定
Public Declare Function ScislSetNextSystemByte Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwSystemByte As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  内部ﾃﾞﾊﾞｯｸﾞﾛｸﾞの容量取得
Public Declare Function ScislGetInternalLogSize Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwLogSize As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  内部ﾃﾞﾊﾞｯｸﾞﾛｸﾞの容量設定
Public Declare Function ScislSetInternalLogSize Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwLogSize As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｾｯｼｮﾝｴﾝﾃｨﾃｨの初期化
Public Declare Function ScislExecSessionInitiate Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｾｯｼｮﾝｴﾝﾃｨﾃｨの終了
Public Declare Function ScislExecSessionTerminate Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  接続開始
Public Declare Function ScislExecConnect Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  切断開始
Public Declare Function ScislExecDisconnect Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  SECSﾒｯｾｰｼﾞの送信
Public Declare Function ScislExecSecsSend Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszMbcId As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  Secsﾒｯｾｰｼﾞのｽﾄﾘｰﾑ9ｼﾘｰｽﾞを送信
Public Declare Function ScislExecSecsS9Send Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwFunctionNo As Long, _
    ByVal lpszMbcId As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｵﾌﾟｼｮﾝﾊﾟﾗﾒｰﾀ設定実施
Public Declare Function ScislExecSetOptionParam Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwParamNum As Long, _
    ByVal dwParamValue As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｵﾌﾟｼｮﾝﾊﾟﾗﾒｰﾀ設定取得
Public Declare Function ScislExecGetOptionParam Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwParamNum As Long, _
    ByRef lpdwParamValue As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾌﾟﾛﾄｺﾙﾀｲﾏｰT3,T4の無効化(lpszMbcId必須)
Public Declare Function ScislExecProtcolTimerOff Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwTimerType As Long, _
    ByVal lpszMbcId As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  現在処理中のﾄﾗﾝｻﾞｸｼｮﾝ数を取得
Public Declare Function ScislGetOpenTransactionCount Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwSendRecvBit As Long, _
    ByRef lpdwCount As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｲﾍﾞﾝﾄ数を取得する
Public Declare Function ScislGetEventCount Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwCount As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｲﾍﾞﾝﾄﾃﾞｰﾀを取得する
Public Declare Function ScislGetEventData Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwEventNo As Long, _
    ByRef lpdwEventCode As Long, _
    ByVal lpszMbcId As String, _
    ByVal dwMbcLength As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｲﾍﾞﾝﾄ種類から表示文字列を生成する
Public Declare Function ScislGetEventString Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwLanguageCode As Long, _
    ByVal dwEventCode As Long, _
    ByVal lpszEventStringBuff As String, _
    ByVal dwEventStringLength As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ｲﾍﾞﾝﾄﾃﾞｰﾀを削除する
Public Declare Function ScislDelEventData Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwEventNo As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾛｸﾞﾌｧｲﾙに任意の文字列を埋め込む
Public Declare Function ScislSessionLogWrite Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwTimeFlag As Long, _
    ByVal lpszLogString As String) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞﾌﾞﾛｯｸﾒﾓﾘｰからﾍｯﾀﾞ情報を取得する
Public Declare Function ScislGetMbcHeadData Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszMbcId As String, _
    ByRef lpstructHead As T_SCI_MSGHEADTYPE) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞﾌﾞﾛｯｸﾒﾓﾘｰの全体ｻｲｽﾞを取得する
Public Declare Function ScislGetMbcBinarySize Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszMbcId As String, _
    ByRef lpdwSize As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  ﾒｯｾｰｼﾞﾌﾞﾛｯｸﾒﾓﾘｰのﾃﾞｰﾀを取得する
Public Declare Function ScislGetMbcBinaryBlock Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal lpszMbcId As String, _
    ByVal dwByteOffset As Long, _
    ByVal dwByteSize As Long, _
    ByRef lpucBuffer As Byte) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  受信許可ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ定義ﾘｽﾄを初期化
Public Declare Function ScislRcvPermitSFList_Clear Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  受信許可ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ定義ﾘｽﾄにｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを追加
Public Declare Function ScislRcvPermitSFList_Add Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwStreamNo As Long, _
    ByVal dwFunctionNo As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  受信許可ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ定義ﾘｽﾄからｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝを削除
Public Declare Function ScislRcvPermitSFList_Del Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwStreamNo As Long, _
    ByVal dwFunctionNo As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  受信許可ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ定義ﾘｽﾄの数を取得
Public Declare Function ScislRcvPermitSFList_Count Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByRef lpdwCount As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  受信許可ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ定義ﾘｽﾄにｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝが定義されているか検査する
Public Declare Function ScislRcvPermitSFList_Exist Lib "SCTSecsSinLib" ( _
    ByVal dwHandle As Long, _
    ByVal dwStreamNo As Long, _
    ByVal dwFunctionNo As Long, _
    ByRef lpdwListIndex As Long) _
As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------

