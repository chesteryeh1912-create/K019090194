Attribute VB_Name = "modDefHsmsSessionDefine"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
'  ﾓｼﾞｭｰﾙ名称：HSMS型ｾｯｼｮﾝ管理ﾓｼﾞｭｰﾙ用 定義ｺｰﾄﾞﾓｼﾞｭｰﾙ
'  ﾌｧｲﾙ正式名：DEF_HsmsSessionDefine.bas
'  ﾌｧｲﾙの説明：HsmsSessionﾓｼﾞｭｰﾙ用の定義をまとめたｺｰﾄﾞﾓｼﾞｭｰﾙ
'                       FirstRev. 2005/10/14
'                       Rev 00    2005/11/18 1stﾘﾘｰｽ HsmsSession.DLL Ver 1.00対応
'                       Rev 01    2005/11/25 他の関連ﾓｼﾞｭｰﾙと整合済み
'                       Rev 02    2006/04/30 2ndﾘﾘｰｽ HsmsSession.DLL Ver 1.10対応
'                       Rev 03    2006/05/13 DLL Ver1.11 対応版
'                       Rev 04    2006/08/09 ｵﾌﾟｼｮﾝ設定追加、ﾀｲﾏｰ強制制御追加
'                       Rev 05    2006/11/28 ｽﾄﾘｰﾑ9ｼﾘｰｽﾞの自動送出ｵﾌﾟｼｮﾝ追加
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

'  #####                    ##### '
'  ##### 外部提供用ﾌﾟﾛﾄﾀｲﾌﾟ ##### '
'  #####                    ##### '



' ---------------------------------------------------------------------------
'  定数
' ---------------------------------------------------------------------------

'  端末ﾀｲﾌﾟ
Public Const DEF_HCI_ENTITYTYPE_EQUIPMENT       As Long = 0             ' 装置端末
Public Const DEF_HCI_ENTITYTYPE_HOST            As Long = 1             ' ﾎｽﾄ端末


'  接続ﾓｰﾄﾞ
Public Const DEF_HCI_CONNECTIONMODE_ACTIVE      As Long = 0             ' ｱｸﾃｨﾌﾞﾓｰﾄﾞｴﾝﾃｨﾃｨ
Public Const DEF_HCI_CONNECTIONMODE_PASSIVE     As Long = 1             ' ﾊﾟｯｼﾌﾞﾓｰﾄﾞｴﾝﾃｨﾃｨ


'  運用ﾀｲﾌﾟ
Public Const DEF_HCI_OPERATIONTYPE_SINGLE       As Long = 0             ' ｼﾝｸﾞﾙｾｯｼｮﾝﾀｲﾌﾟ
Public Const DEF_HCI_OPERATIONTYPE_GENERAL      As Long = 1             ' ｼﾞｪﾈﾗﾙｾｯｼｮﾝﾀｲﾌﾟ


'  ﾘｼﾞｪｸﾄ有無
Public Const DEF_HCI_REJECTOPTION_DISABLE       As Long = 0             ' ﾘｼﾞｪｸﾄ手続きなし(ｾﾚｸﾄ拒否でﾘｼﾞｪｸﾄさせる場合、設定できない)
Public Const DEF_HCI_REJECTOPTION_ENABLE        As Long = 1             ' ﾘｼﾞｪｸﾄ手続きあり


'  ｾﾚｸﾄ拒否ﾀｲﾌﾟ
Public Const DEF_HCI_SELECTREFUSE_REFUSE        As Long = 0             ' 拒否応答
Public Const DEF_HCI_SELECTREFUSE_NORESPONSE    As Long = 1             ' 無応答
Public Const DEF_HCI_SELECTREFUSE_REJECT        As Long = 2             ' ﾘｼﾞｪｸﾄ処理(ﾘｼﾞｪｸﾄなしの場合、設定できない)


'  ﾘﾝｸﾁｪｯｸ自動応答有無
Public Const DEF_HCI_LINKRSPOPTION_ENABLE       As Long = 0             ' ﾘﾝｸﾁｪｯｸ自動応答
Public Const DEF_HCI_LINKRSPOPTION_DISABLE      As Long = 1             ' ﾘﾝｸﾁｪｯｸ手動応答


'  ｺﾈｸｼｮﾝ確立手順ﾀｲﾌﾟ(必要ﾋﾞｯﾄをORして使う)
Public Const DEF_HCI_CONNECTSEQTYPE_REPEATOFF   As Long = &H0           ' ｱｸﾃｨﾌﾞ時 再接続は手動、ﾊﾟｯｼﾌﾞ時 無視
Public Const DEF_HCI_CONNECTSEQTYPE_REPEATON    As Long = &H1           ' ｱｸﾃｨﾌﾞ時 再接続はT5間隔で自動、ﾊﾟｯｼﾌﾞ時 無視
Public Const DEF_HCI_CONNECTSEQTYPE_ACKMANU     As Long = &H0           ' ﾊﾟｯｼﾌﾞ時 ｺﾈｸｼｮﾝ確立応答を手動、ｱｸﾃｨﾌﾞ時 無視
Public Const DEF_HCI_CONNECTSEQTYPE_ACKAUTO     As Long = &H2           ' ﾊﾟｯｼﾌﾞ時 ｺﾈｸｼｮﾝ確立応答を自動、ｱｸﾃｨﾌﾞ時 無視


'  ｾﾚｸﾄ確立手順ﾀｲﾌﾟ(必要ﾋﾞｯﾄをORして使う)
Public Const DEF_HCI_SELECTSEQTYPE_ACKMANU      As Long = &H0           ' ｾﾚｸﾄ応答は手動
Public Const DEF_HCI_SELECTSEQTYPE_ACKAUTO      As Long = &H1           ' ｾﾚｸﾄ応答は自動


'  HSMSｺﾝﾄﾛｰﾙｺｰﾄﾞ
Public Const DEF_HCI_CTRLCODE_SELECTREQ         As Long = &H1           ' ｾﾚｸﾄ要求
Public Const DEF_HCI_CTRLCODE_SELECTRSP         As Long = &H2           '  〃 応答
Public Const DEF_HCI_CTRLCODE_DESELECTREQ       As Long = &H3           ' ｾﾚｸﾄ解除要求
Public Const DEF_HCI_CTRLCODE_DESELECTRSP       As Long = &H4           '    〃   応答
Public Const DEF_HCI_CTRLCODE_LINKTESTREQ       As Long = &H5           ' ﾘﾝｸﾁｪｯｸ要求
Public Const DEF_HCI_CTRLCODE_LINKTESTRSP       As Long = &H6           '   〃   応答
Public Const DEF_HCI_CTRLCODE_REJECTREQ         As Long = &H7           ' ﾘｼﾞｪｸﾄ要求
Public Const DEF_HCI_CTRLCODE_RESERVE_1         As Long = &H8           ' 未使用
Public Const DEF_HCI_CTRLCODE_SEPARATEREQ       As Long = &H9           ' ｾﾊﾟﾚｰﾄ要求
Public Const DEF_HCI_CTRLCODE_RESERVE_2         As Long = &HA           ' 未使用


'  ﾛｸﾞ再利用設定
Public Const DEF_HCI_LOGCONTINUE_DISABLE        As Long = 0             ' ﾛｸﾞ再利用なし(ｸﾗｽ初期化後、最初の書き込みで生成する)
Public Const DEF_HCI_LOGCONTINUE_ENABLE         As Long = 1             ' ﾛｸﾞ再利用あり(ﾌｧｲﾙ容量満杯まで続ける)
Public Const DEF_HCI_LOGCONTINUE_HOUR           As Long = 2             ' ﾛｸﾞ再利用あり(指定時間間隔で履歴ﾌｧｲﾙへ落とし、次のを作る)


'  ｵﾌﾟｼｮﾝ設定ﾊﾟﾗﾒｰﾀ番号
Public Const DEF_HCI_OPT_SECONDARY_SEND         As Long = 0             ' いきなり2次ﾒｯｾｰｼﾞ送信のﾁｪｯｸ無効化ｵﾌﾟｼｮﾝ設定のﾊﾟﾗﾒｰﾀ番号(SEMI規格外)
Public Const DEF_HCI_OPT_SECONDARY_RECV         As Long = 1             ' いきなり2次ﾒｯｾｰｼﾞ受信のﾁｪｯｸ無効化ｵﾌﾟｼｮﾝ設定のﾊﾟﾗﾒｰﾀ番号(SEMI規格外)
Public Const DEF_HCI_OPT_SYSTEMBYTE_MAX         As Long = 2             ' ｼｽﾃﾑﾊﾞｲﾄの上限値設定ｵﾌﾟｼｮﾝ(SEMI規格外)
Public Const DEF_HCI_OPT_S9F3F5_CHECK_DISABLE   As Long = 3             ' 未定義ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝの検出無効化ｵﾌﾟｼｮﾝ設定のﾊﾟﾗﾒｰﾀ番号
Public Const DEF_HCI_OPT_STREAM9_DISABLE_BIT    As Long = 4             ' ｽﾄﾘｰﾑ9ｼﾘｰｽﾞの自動送出禁止ﾋﾞｯﾄ(ﾋﾞｯﾄﾏｽｸにて下位側から順に 1,3,5,7,9,11を示すﾋﾞｯﾄﾊﾟﾗﾒｰﾀの番号)
Public Const DEF_HCI_OPT_SYSBYTE_CONTSEND       As Long = 5             ' 同一ｼｽﾃﾑﾊﾞｲﾄの連続送信許可設定
Public Const DEF_HCI_OPT_SYSBYTE_CONTRECV       As Long = 6             ' 同一ｼｽﾃﾑﾊﾞｲﾄの連続受信許可設定
Public Const DEF_HCI_OPT_RV_NGLEN_CONTINUOUS    As Long = 7             ' 受信ﾃﾞｰﾀが許容長以外(ﾚﾝｸﾞｽ10以下、最大長以上)の場合でも接続を維持(ｲﾍﾞﾝﾄのみ発生)
Public Const DEF_HCI_OPT_RV_NGHEAD_CONTINUOUS   As Long = 8             ' 受信ﾒｯｾｰｼﾞﾍｯﾀﾞが不正な場合でも接続を維持(ｲﾍﾞﾝﾄのみ発生)


'  強制ﾀｲﾏｰ制御用 種別ｺｰﾄﾞ
Public Const DEF_HCI_TIMER_TYPE_T3              As Long = 0             ' T3ﾀｲﾏｰ
Public Const DEF_HCI_TIMER_TYPE_T5              As Long = 1             ' T5ﾀｲﾏｰ
Public Const DEF_HCI_TIMER_TYPE_T6              As Long = 2             ' T6ﾀｲﾏｰ
Public Const DEF_HCI_TIMER_TYPE_T7              As Long = 3             ' T7ﾀｲﾏｰ


'  結果ｺｰﾄﾞ
Public Const DEF_HCI_RESULT_SUCCESS                 As Long = &H0           ' 正常
Public Const DEF_HCI_RESULT_ILLEGAL_CALL            As Long = &H1           ' 機能利用ﾀｲﾐﾝｸﾞ不正
Public Const DEF_HCI_RESULT_ENTITYTYPE_NG           As Long = &H2           ' 端末ﾀｲﾌﾟ不正
Public Const DEF_HCI_RESULT_CONNECTMODE_NG          As Long = &H3           ' 接続ﾓｰﾄﾞ不正
Public Const DEF_HCI_RESULT_OPERATIONTYPE_NG        As Long = &H4           ' 運用ﾓｰﾄﾞ不正
Public Const DEF_HCI_RESULT_REJECTOPTION_NG         As Long = &H5           ' ﾘｼﾞｪｸﾄ有無不正
Public Const DEF_HCI_RESULT_SELECTREFUSE_NG         As Long = &H6           ' ｾﾚｸﾄ拒否ﾀｲﾌﾟ不正
Public Const DEF_HCI_RESULT_LINKRSPOPTION_NG        As Long = &H7           ' ﾘﾝｸﾁｪｯｸ応答ﾀｲﾌﾟ不正
Public Const DEF_HCI_RESULT_CONNECTSEQTYPE_NG       As Long = &H8           ' 接続確立手順ﾀｲﾌﾟ不正
Public Const DEF_HCI_RESULT_SELECTSEQTYPE_NG        As Long = &H9           ' ｾﾚｸﾄ確立手順ﾀｲﾌﾟ不正
Public Const DEF_HCI_RESULT_LOCAL_IP_SET_NG         As Long = &HA           ' ﾛｰｶﾙTcpIp設定不正
Public Const DEF_HCI_RESULT_REMOTE_IP_SET_NG        As Long = &HB           ' ﾘﾓｰﾄTcpIp設定不正
Public Const DEF_HCI_RESULT_TIMER_OVER_RANGE        As Long = &HC           ' 各種ﾀｲﾏｰ設定値不正
Public Const DEF_HCI_RESULT_TRANSACTIONLIMIT        As Long = &HD           ' ﾄﾗﾝｻﾞｸｼｮﾝﾘﾐｯﾄ(設定が不正 或いは ﾘﾐｯﾄを超えようとした)
Public Const DEF_HCI_RESULT_SESSION_ID_NG           As Long = &HE           ' ｾｯｼｮﾝID不正(設定が不正 或いは 一致しない、ﾘｽﾄが無い等)
Public Const DEF_HCI_RESULT_NOT_CONNECTED           As Long = &HF           ' 未接続状態ではできない処理を要求した
Public Const DEF_HCI_RESULT_STACK_ENOUGH            As Long = &H10          ' 各種記憶ｽﾀｯｸ満杯
Public Const DEF_HCI_RESULT_ILLEGAL_SID             As Long = &H11          ' 不正SID指定
Public Const DEF_HCI_RESULT_MEMORY_ENOUGH           As Long = &H12          ' ﾒﾓﾘｰ確保ｴﾗｰ
Public Const DEF_HCI_RESULT_SFLIST_ILLEGAL_SNO      As Long = &H13          ' 許可ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾘｽﾄに登録しようとしたｽﾄﾘｰﾑ番号の誤り
Public Const DEF_HCI_RESULT_SFLIST_ILLEGAL_FNO      As Long = &H14          ' 許可ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾘｽﾄに登録しようとしたﾌｧﾝｸｼｮﾝ番号の誤り
Public Const DEF_HCI_RESULT_SFLIST_ALREADY_EXIST    As Long = &H15          ' 許可ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾘｽﾄに登録しようとしたｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝは既に存在
Public Const DEF_HCI_RESULT_SFLIST_SNO_NOT_EXIST    As Long = &H16          ' 許可ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾘｽﾄに指定ｽﾄﾘｰﾑは存在しない
Public Const DEF_HCI_RESULT_SFLIST_FNO_NOT_EXIST    As Long = &H17          ' 許可ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾘｽﾄに指定ﾌｧﾝｸｼｮﾝは存在しない
Public Const DEF_HCI_RESULT_OTHER                   As Long = &H10000000    ' その他ｴﾗｰ (他のｺｰﾄﾞとORされる事あり)
Public Const DEF_HCI_RESULT_PARAM_ERR               As Long = &H20000000    ' 引数ｴﾗｰ (下位の値に不正な引数の番号がｾｯﾄされる 例:&H20000001 なら1番目の引数NG)

' ---------------------------------------------------------------------------



' ---------------------------------------------------------------------------
'  列挙値
' ---------------------------------------------------------------------------

'  ｺﾈｸｼｮﾝ状態ｺｰﾄﾞ
Public Enum E_HCI_CONNECT_STATUS
    eHci_CS_DisConnect = 0          ' 未接続
    eHci_CS_WaitEstablish           ' 確立待ち
    eHci_CS_Connected               ' 接続完了
End Enum


'  ｾﾚｸﾄ状態ｺｰﾄﾞ
Public Enum E_HCI_SELECT_STATUS
    eHci_SS_NotSelect = 0           ' 非ｾﾚｸﾄ状態
    eHci_SS_Selected                ' ｾﾚｸﾄ状態
End Enum


'  ｾｯｼｮﾝ状態
Public Enum E_HCI_SESSION_STATUS
    eHci_ST_NotConnect = 0          ' 未接続状態(接続待ちを含む)
    eHci_ST_Connected               ' 接続済み(但し、非ｾﾚｸﾄ状態)
    eHci_ST_Selected                ' ｾﾚｸﾄ状態(接続済み、ｾﾚｸﾄ状態、送受信なき待機状態)
    eHci_ST_Send                    ' ﾒｯｾｰｼﾞｽﾄﾘｰﾑの送信駆動中(送信が完結してない状態)
    eHci_ST_Recv                    ' ﾒｯｾｰｼﾞｽﾄﾘｰﾑの受信駆動中(受信が完結してない状態)
End Enum


'  ｲﾍﾞﾝﾄ通知ｺｰﾄﾞ
Public Enum E_HCI_EBC_STATUS
    eHci_EBC_Void = 0               ' 無効(生成直後など)
    eHci_EBC_ConnectTimeout         ' 接続ﾀｲﾑｱｳﾄ
    eHci_EBC_Connect                ' 接続
    eHci_EBC_Disconnect             ' 切断
    eHci_EBC_Selected               ' ｾﾚｸﾄ完了
    eHci_EBC_Deselected             ' ｾﾚｸﾄ解除完了
    eHci_EBC_RecvT3over             ' 応答ﾒｯｾｰｼﾞをT3以内に受信できなかった
    eHci_EBC_SendT3over             ' T3以内に応答ﾒｯｾｰｼﾞを返信しなかった
    eHci_EBC_T5over                 ' T5 超過
    eHci_EBC_RecvT6over             ' 応答ﾒｯｾｰｼﾞをT6以内に受信できなかった
    eHci_EBC_SendT6over             ' T6以内に応答ﾒｯｾｰｼﾞを返信しなかった
    eHci_EBC_T7over                 ' T7 超過
    eHci_EBC_T8over                 ' T8 超過
    eHci_EBC_SendLimitTimeOver      ' 送信完結監視ﾀｲﾏｰ 超過
    eHci_EBC_InternalError          ' その他ｴﾗｰ
    eHci_EBC_WorkMemoryEnough       ' ﾒﾓﾘｰ不足
    
    eHci_EBC_RCV_HeadNg             ' 不正ﾍｯﾀﾞ受信
    eHci_EBC_RCV_TooLong            ' 受信ﾊﾞｲﾄ数ﾘﾐｯﾄ超過
    eHci_EBC_RCV_SessionNg          ' ｾｯｼｮﾝ不一致ﾒｯｾｰｼﾞを受信
    eHci_EBC_RCV_SysByteNg          ' ﾒｯｾｰｼﾞのｼｽﾃﾑﾊﾞｲﾄが他の待機中の受信ﾒｯｾｰｼﾞと重複
    eHci_EBC_RCV_ReplyFirst         ' いきなり二次ﾒｯｾｰｼﾞを受けた
    eHci_EBC_RCV_UnrecognizedStream    ' 未定義ｽﾄﾘｰﾑを受けた(s9f3相当)
    eHci_EBC_RCV_UnrecognizedFunction  ' 未定義ﾌｧﾝｸｼｮﾝを受けた(s9f5相当)
    eHci_EBC_RCV_ReserveSType       ' 未定義制御ﾒｯｾｰｼﾞを受信、ｴﾗｰではなくSEMI2004の時点で定義されてないものを受けた
    eHci_EBC_RCV_SelectReq          ' ｾﾚｸﾄ要求を受けた
    eHci_EBC_RCV_SelectAck          ' ｾﾚｸﾄ応答を受けた
    eHci_EBC_RCV_SelectNak          ' ｾﾚｸﾄ拒否を受けた
    eHci_EBC_RCV_DeselectReq        ' 非ｾﾚｸﾄ要求を受けた
    eHci_EBC_RCV_DeselectAck        ' 非ｾﾚｸﾄ応答を受けた
    eHci_EBC_RCV_DeselectNak        ' 非ｾﾚｸﾄ拒否を受けた
    eHci_EBC_RCV_Separate           ' ｾﾊﾟﾚｰﾄ通知を受けた
    eHci_EBC_RCV_LinkReq            ' ﾘﾝｸﾁｪｯｸ要求を受けた
    eHci_EBC_RCV_LinkRsp            ' ﾘﾝｸﾁｪｯｸ応答を受けた
    eHci_EBC_RCV_Reject             ' ﾘｼﾞｪｸﾄ通知を受けた
    eHci_EBC_RCV_MSG_Normal         ' ﾒｯｾｰｼﾞを正常に受信した

    eHci_EBC_SND_HeadNg             ' 不正ﾍｯﾀﾞを送信しようとした(ﾚﾝｸﾞｽとﾎﾞﾃﾞｨが一致しない等)
    eHci_EBC_SND_TooLong            ' 送信ﾊﾞｲﾄ数ﾘﾐｯﾄ超過
    eHci_EBC_SND_SessionNg          ' ｾｯｼｮﾝ不一致ﾒｯｾｰｼﾞを送信
    eHci_EBC_SND_SysByteNg          ' ﾒｯｾｰｼﾞのｼｽﾃﾑﾊﾞｲﾄが他の待機中の送信ﾒｯｾｰｼﾞと重複
    eHci_EBC_SND_ReplyFirst         ' いきなり二次ﾒｯｾｰｼﾞを送った
    eHci_EBC_SND_ReserveSType       ' 未定義制御ﾒｯｾｰｼﾞを送信、ｴﾗｰではなくSEMI2004の時点で定義されてないものを送った
    eHci_EBC_SND_SelectReq          ' ｾﾚｸﾄ要求を送った
    eHci_EBC_SND_SelectAck          ' ｾﾚｸﾄ応答を送った
    eHci_EBC_SND_SelectNak          ' ｾﾚｸﾄ拒否を送った
    eHci_EBC_SND_DeselectReq        ' 非ｾﾚｸﾄ要求を送った
    eHci_EBC_SND_DeselectAck        ' 非ｾﾚｸﾄ応答を送った
    eHci_EBC_SND_DeselectNak        ' 非ｾﾚｸﾄ拒否を送った
    eHci_EBC_SND_Separate           ' ｾﾊﾟﾚｰﾄ通知を送った
    eHci_EBC_SND_LinkReq            ' ﾘﾝｸﾁｪｯｸ要求を送った
    eHci_EBC_SND_LinkRsp            ' ﾘﾝｸﾁｪｯｸ応答を送った
    eHci_EBC_SND_Reject             ' ﾘｼﾞｪｸﾄ通知を送った
    eHci_EBC_SND_MSG_Normal         ' ﾒｯｾｰｼﾞを正常に送信した
End Enum

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：pfunCnvHsmsConnectStatusCode
' 機  能：HSMSｾｯｼｮﾝDLLから取得した接続ｽﾃｰﾀｽｺｰﾄﾞ値を列挙定数へ変換する
' 引  数：Long : HSMSｾｯｼｮﾝDLLからの取得値
' 戻り値：E_HCI_CONNECT_STATUS : 接続ｽﾃｰﾀｽ列挙値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function pfunCnvHsmsConnectStatusCode(lngCode As Long) As E_HCI_CONNECT_STATUS

    Dim enmRet  As E_HCI_CONNECT_STATUS
    
    
    ' 状態ｺｰﾄﾞにより戻値を振り分けて返す
    Select Case lngCode
        Case 1:     enmRet = E_HCI_CONNECT_STATUS.eHci_CS_WaitEstablish
        Case 2:     enmRet = E_HCI_CONNECT_STATUS.eHci_CS_Connected
        Case Else:  enmRet = E_HCI_CONNECT_STATUS.eHci_CS_DisConnect
    End Select
    
    pfunCnvHsmsConnectStatusCode = enmRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：pfunCnvHsmsEbcCode
' 機  能：ｲﾍﾞﾝﾄ列挙値をHSMSｾｯｼｮﾝDLLのｲﾍﾞﾝﾄｺｰﾄﾞへ変換する
' 引  数：E_HCI_EBC_STATUS : ｲﾍﾞﾝﾄ列挙値
' 戻り値：Long : HSMSｾｯｼｮﾝDLLのｲﾍﾞﾝﾄｺｰﾄﾞ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function pfunCnvHsmsEbcCode(enmCode As E_HCI_EBC_STATUS) As Long

    Dim lngRet  As Long
    
    
    Select Case enmCode
        Case E_HCI_EBC_STATUS.eHci_EBC_ConnectTimeout:      lngRet = 1  ' 接続ﾀｲﾑｱｳﾄ
        Case E_HCI_EBC_STATUS.eHci_EBC_Connect:             lngRet = 2  ' 接続
        Case E_HCI_EBC_STATUS.eHci_EBC_Disconnect:          lngRet = 3  ' 切断
        Case E_HCI_EBC_STATUS.eHci_EBC_Selected:            lngRet = 4  ' ｾﾚｸﾄ完了
        Case E_HCI_EBC_STATUS.eHci_EBC_Deselected:          lngRet = 5  ' ｾﾚｸﾄ解除完了
        Case E_HCI_EBC_STATUS.eHci_EBC_RecvT3over:          lngRet = 6  ' 応答ﾒｯｾｰｼﾞをT3以内に受信できなかった
        Case E_HCI_EBC_STATUS.eHci_EBC_SendT3over:          lngRet = 7  ' T3以内に応答ﾒｯｾｰｼﾞを返信しなかった
        Case E_HCI_EBC_STATUS.eHci_EBC_T5over:              lngRet = 8  ' T5 超過
        Case E_HCI_EBC_STATUS.eHci_EBC_RecvT6over:          lngRet = 9  ' 応答ﾒｯｾｰｼﾞをT6以内に受信できなかった
        Case E_HCI_EBC_STATUS.eHci_EBC_SendT6over:          lngRet = 10 ' T6以内に応答ﾒｯｾｰｼﾞを返信しなかった
        Case E_HCI_EBC_STATUS.eHci_EBC_T7over:              lngRet = 11 ' T7 超過
        Case E_HCI_EBC_STATUS.eHci_EBC_T8over:              lngRet = 12 ' T8 超過
        Case E_HCI_EBC_STATUS.eHci_EBC_SendLimitTimeOver:   lngRet = 13 ' 送信完結監視ﾀｲﾏｰ 超過
        Case E_HCI_EBC_STATUS.eHci_EBC_InternalError:       lngRet = 14 ' その他ｴﾗｰ
        Case E_HCI_EBC_STATUS.eHci_EBC_WorkMemoryEnough:    lngRet = 15 ' ﾒﾓﾘｰ不足
        
        Case E_HCI_EBC_STATUS.eHci_EBC_RCV_HeadNg:          lngRet = 16 ' 不正ﾍｯﾀﾞ受信
        Case E_HCI_EBC_STATUS.eHci_EBC_RCV_TooLong:         lngRet = 17 ' 受信ﾊﾞｲﾄ数ﾘﾐｯﾄ超過
        Case E_HCI_EBC_STATUS.eHci_EBC_RCV_SessionNg:       lngRet = 18 ' ｾｯｼｮﾝ不一致ﾒｯｾｰｼﾞを受信
        Case E_HCI_EBC_STATUS.eHci_EBC_RCV_SysByteNg:       lngRet = 19 ' ﾒｯｾｰｼﾞのｼｽﾃﾑﾊﾞｲﾄが他の待機中の受信ﾒｯｾｰｼﾞと重複
        Case E_HCI_EBC_STATUS.eHci_EBC_RCV_ReplyFirst:      lngRet = 20 ' いきなり二次ﾒｯｾｰｼﾞを受けた
        Case E_HCI_EBC_STATUS.eHci_EBC_RCV_UnrecognizedStream:      lngRet = 21 ' 未定義ｽﾄﾘｰﾑを受けた(s9f3相当)
        Case E_HCI_EBC_STATUS.eHci_EBC_RCV_UnrecognizedFunction:    lngRet = 22 ' 未定義ﾌｧﾝｸｼｮﾝを受けた(s9f5相当)
        Case E_HCI_EBC_STATUS.eHci_EBC_RCV_ReserveSType:    lngRet = 23 ' 未定義制御ﾒｯｾｰｼﾞを受信、ｴﾗｰではなくSEMI2004で定義されてないものを受けた
        Case E_HCI_EBC_STATUS.eHci_EBC_RCV_SelectReq:       lngRet = 24 ' ｾﾚｸﾄ要求を受けた
        Case E_HCI_EBC_STATUS.eHci_EBC_RCV_SelectAck:       lngRet = 25 ' ｾﾚｸﾄ応答を受けた
        Case E_HCI_EBC_STATUS.eHci_EBC_RCV_SelectNak:       lngRet = 26 ' ｾﾚｸﾄ拒否を受けた
        Case E_HCI_EBC_STATUS.eHci_EBC_RCV_DeselectReq:     lngRet = 27 ' 非ｾﾚｸﾄ要求を受けた
        Case E_HCI_EBC_STATUS.eHci_EBC_RCV_DeselectAck:     lngRet = 28 ' 非ｾﾚｸﾄ応答を受けた
        Case E_HCI_EBC_STATUS.eHci_EBC_RCV_DeselectNak:     lngRet = 29 ' 非ｾﾚｸﾄ拒否を受けた
        Case E_HCI_EBC_STATUS.eHci_EBC_RCV_Separate:        lngRet = 30 ' ｾﾊﾟﾚｰﾄ通知を受けた
        Case E_HCI_EBC_STATUS.eHci_EBC_RCV_LinkReq:         lngRet = 31 ' ﾘﾝｸﾁｪｯｸ要求を受けた
        Case E_HCI_EBC_STATUS.eHci_EBC_RCV_LinkRsp:         lngRet = 32 ' ﾘﾝｸﾁｪｯｸ応答を受けた
        Case E_HCI_EBC_STATUS.eHci_EBC_RCV_Reject:          lngRet = 33 ' ﾘｼﾞｪｸﾄ通知を受けた
        Case E_HCI_EBC_STATUS.eHci_EBC_RCV_MSG_Normal:      lngRet = 34 ' ﾒｯｾｰｼﾞを正常に受信した
        
        Case E_HCI_EBC_STATUS.eHci_EBC_SND_HeadNg:          lngRet = 35 ' 不正ﾍｯﾀﾞを送信しようとした(ﾚﾝｸﾞｽとﾎﾞﾃﾞｨが一致しない等)
        Case E_HCI_EBC_STATUS.eHci_EBC_SND_TooLong:         lngRet = 36 ' 送信ﾊﾞｲﾄ数ﾘﾐｯﾄ超過
        Case E_HCI_EBC_STATUS.eHci_EBC_SND_SessionNg:       lngRet = 37 ' ｾｯｼｮﾝ不一致ﾒｯｾｰｼﾞを送信
        Case E_HCI_EBC_STATUS.eHci_EBC_SND_SysByteNg:       lngRet = 38 ' ﾒｯｾｰｼﾞのｼｽﾃﾑﾊﾞｲﾄが他の待機中の送信ﾒｯｾｰｼﾞと重複
        Case E_HCI_EBC_STATUS.eHci_EBC_SND_ReplyFirst:      lngRet = 39 ' いきなり二次ﾒｯｾｰｼﾞを送った
        Case E_HCI_EBC_STATUS.eHci_EBC_SND_ReserveSType:    lngRet = 40 ' 未定義制御ﾒｯｾｰｼﾞを送信、ｴﾗｰではなくSEMI2004で定義されてないものを送った
        Case E_HCI_EBC_STATUS.eHci_EBC_SND_SelectReq:       lngRet = 41 ' ｾﾚｸﾄ要求を送った
        Case E_HCI_EBC_STATUS.eHci_EBC_SND_SelectAck:       lngRet = 42 ' ｾﾚｸﾄ応答を送った
        Case E_HCI_EBC_STATUS.eHci_EBC_SND_SelectNak:       lngRet = 43 ' ｾﾚｸﾄ拒否を送った
        Case E_HCI_EBC_STATUS.eHci_EBC_SND_DeselectReq:     lngRet = 44 ' 非ｾﾚｸﾄ要求を送った
        Case E_HCI_EBC_STATUS.eHci_EBC_SND_DeselectAck:     lngRet = 45 ' 非ｾﾚｸﾄ応答を送った
        Case E_HCI_EBC_STATUS.eHci_EBC_SND_DeselectNak:     lngRet = 46 ' 非ｾﾚｸﾄ拒否を送った
        Case E_HCI_EBC_STATUS.eHci_EBC_SND_Separate:        lngRet = 47 ' ｾﾊﾟﾚｰﾄ通知を送った
        Case E_HCI_EBC_STATUS.eHci_EBC_SND_LinkReq:         lngRet = 48 ' ﾘﾝｸﾁｪｯｸ要求を送った
        Case E_HCI_EBC_STATUS.eHci_EBC_SND_LinkRsp:         lngRet = 49 ' ﾘﾝｸﾁｪｯｸ応答を送った
        Case E_HCI_EBC_STATUS.eHci_EBC_SND_Reject:          lngRet = 50 ' ﾘｼﾞｪｸﾄ通知を送った
        Case E_HCI_EBC_STATUS.eHci_EBC_SND_MSG_Normal:      lngRet = 51 ' ﾒｯｾｰｼﾞを正常に送信した
        Case Else:                                          lngRet = 0  ' その他の無効なｲﾍﾞﾝﾄ
    End Select
    
    pfunCnvHsmsEbcCode = lngRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：pfunCnvHsmsEventCode
' 機  能：HSMSｾｯｼｮﾝDLLから取得したｲﾍﾞﾝﾄｺｰﾄﾞをｲﾍﾞﾝﾄ列挙値へ変換する
' 引  数：Long : HSMSｾｯｼｮﾝDLLからの取得ｲﾍﾞﾝﾄｺｰﾄﾞ
' 戻り値：E_HCI_EBC_STATUS : ｲﾍﾞﾝﾄ列挙値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function pfunCnvHsmsEventCode(lngValue As Long) As E_HCI_EBC_STATUS

    Dim eRet As E_HCI_EBC_STATUS
    
    
    Select Case lngValue
    
        Case 1:     eRet = E_HCI_EBC_STATUS.eHci_EBC_ConnectTimeout         ' 接続ﾀｲﾑｱｳﾄ
        Case 2:     eRet = E_HCI_EBC_STATUS.eHci_EBC_Connect                ' 接続
        Case 3:     eRet = E_HCI_EBC_STATUS.eHci_EBC_Disconnect             ' 切断
        Case 4:     eRet = E_HCI_EBC_STATUS.eHci_EBC_Selected               ' ｾﾚｸﾄ完了
        Case 5:     eRet = E_HCI_EBC_STATUS.eHci_EBC_Deselected             ' ｾﾚｸﾄ解除完了
        Case 6:     eRet = E_HCI_EBC_STATUS.eHci_EBC_RecvT3over             ' 応答ﾒｯｾｰｼﾞをT3以内に受信できなかった
        Case 7:     eRet = E_HCI_EBC_STATUS.eHci_EBC_SendT3over             ' T3以内に応答ﾒｯｾｰｼﾞを返信しなかった
        Case 8:     eRet = E_HCI_EBC_STATUS.eHci_EBC_T5over                 ' T5 超過
        Case 9:     eRet = E_HCI_EBC_STATUS.eHci_EBC_RecvT6over             ' 応答ﾒｯｾｰｼﾞをT6以内に受信できなかった
        Case 10:    eRet = E_HCI_EBC_STATUS.eHci_EBC_SendT6over             ' T6以内に応答ﾒｯｾｰｼﾞを返信しなかった
        Case 11:    eRet = E_HCI_EBC_STATUS.eHci_EBC_T7over                 ' T7 超過
        Case 12:    eRet = E_HCI_EBC_STATUS.eHci_EBC_T8over                 ' T8 超過
        Case 13:    eRet = E_HCI_EBC_STATUS.eHci_EBC_SendLimitTimeOver      ' 送信完結監視ﾀｲﾏｰ 超過
        Case 14:    eRet = E_HCI_EBC_STATUS.eHci_EBC_InternalError          ' その他ｴﾗｰ
        Case 15:    eRet = E_HCI_EBC_STATUS.eHci_EBC_WorkMemoryEnough       ' ﾒﾓﾘｰ不足
        
        Case 16:    eRet = E_HCI_EBC_STATUS.eHci_EBC_RCV_HeadNg             ' 不正ﾍｯﾀﾞ受信
        Case 17:    eRet = E_HCI_EBC_STATUS.eHci_EBC_RCV_TooLong            ' 受信ﾊﾞｲﾄ数ﾘﾐｯﾄ超過
        Case 18:    eRet = E_HCI_EBC_STATUS.eHci_EBC_RCV_SessionNg          ' ｾｯｼｮﾝ不一致ﾒｯｾｰｼﾞを受信
        Case 19:    eRet = E_HCI_EBC_STATUS.eHci_EBC_RCV_SysByteNg          ' ﾒｯｾｰｼﾞのｼｽﾃﾑﾊﾞｲﾄが他の待機中の受信ﾒｯｾｰｼﾞと重複
        Case 20:    eRet = E_HCI_EBC_STATUS.eHci_EBC_RCV_ReplyFirst         ' いきなり二次ﾒｯｾｰｼﾞを受けた
        Case 21:    eRet = E_HCI_EBC_STATUS.eHci_EBC_RCV_UnrecognizedStream     ' 未定義ｽﾄﾘｰﾑを受けた(s9f3相当)
        Case 22:    eRet = E_HCI_EBC_STATUS.eHci_EBC_RCV_UnrecognizedFunction   ' 未定義ﾌｧﾝｸｼｮﾝを受けた(s9f5相当)
        Case 23:    eRet = E_HCI_EBC_STATUS.eHci_EBC_RCV_ReserveSType       ' 未定義制御ﾒｯｾｰｼﾞを受信、ｴﾗｰではなくSEMI2004で定義されてないものを受けた
        Case 24:    eRet = E_HCI_EBC_STATUS.eHci_EBC_RCV_SelectReq          ' ｾﾚｸﾄ要求を受けた
        Case 25:    eRet = E_HCI_EBC_STATUS.eHci_EBC_RCV_SelectAck          ' ｾﾚｸﾄ応答を受けた
        Case 26:    eRet = E_HCI_EBC_STATUS.eHci_EBC_RCV_SelectNak          ' ｾﾚｸﾄ拒否を受けた
        Case 27:    eRet = E_HCI_EBC_STATUS.eHci_EBC_RCV_DeselectReq        ' 非ｾﾚｸﾄ要求を受けた
        Case 28:    eRet = E_HCI_EBC_STATUS.eHci_EBC_RCV_DeselectAck        ' 非ｾﾚｸﾄ応答を受けた
        Case 29:    eRet = E_HCI_EBC_STATUS.eHci_EBC_RCV_DeselectNak        ' 非ｾﾚｸﾄ拒否を受けた
        Case 30:    eRet = E_HCI_EBC_STATUS.eHci_EBC_RCV_Separate           ' ｾﾊﾟﾚｰﾄ通知を受けた
        Case 31:    eRet = E_HCI_EBC_STATUS.eHci_EBC_RCV_LinkReq            ' ﾘﾝｸﾁｪｯｸ要求を受けた
        Case 32:    eRet = E_HCI_EBC_STATUS.eHci_EBC_RCV_LinkRsp            ' ﾘﾝｸﾁｪｯｸ応答を受けた
        Case 33:    eRet = E_HCI_EBC_STATUS.eHci_EBC_RCV_Reject             ' ﾘｼﾞｪｸﾄ通知を受けた
        Case 34:    eRet = E_HCI_EBC_STATUS.eHci_EBC_RCV_MSG_Normal         ' ﾒｯｾｰｼﾞを正常に受信した
        
        Case 35:    eRet = E_HCI_EBC_STATUS.eHci_EBC_SND_HeadNg             ' 不正ﾍｯﾀﾞを送信しようとした(ﾚﾝｸﾞｽとﾎﾞﾃﾞｨが一致しない等)
        Case 36:    eRet = E_HCI_EBC_STATUS.eHci_EBC_SND_TooLong            ' 送信ﾊﾞｲﾄ数ﾘﾐｯﾄ超過
        Case 37:    eRet = E_HCI_EBC_STATUS.eHci_EBC_SND_SessionNg          ' ｾｯｼｮﾝ不一致ﾒｯｾｰｼﾞを送信
        Case 38:    eRet = E_HCI_EBC_STATUS.eHci_EBC_SND_SysByteNg          ' ﾒｯｾｰｼﾞのｼｽﾃﾑﾊﾞｲﾄが他の待機中の送信ﾒｯｾｰｼﾞと重複
        Case 39:    eRet = E_HCI_EBC_STATUS.eHci_EBC_SND_ReplyFirst         ' いきなり二次ﾒｯｾｰｼﾞを送った
        Case 40:    eRet = E_HCI_EBC_STATUS.eHci_EBC_SND_ReserveSType       ' 未定義制御ﾒｯｾｰｼﾞを送信、ｴﾗｰではなくSEMI2004で定義されてないものを送った
        Case 41:    eRet = E_HCI_EBC_STATUS.eHci_EBC_SND_SelectReq          ' ｾﾚｸﾄ要求を送った
        Case 42:    eRet = E_HCI_EBC_STATUS.eHci_EBC_SND_SelectAck          ' ｾﾚｸﾄ応答を送った
        Case 43:    eRet = E_HCI_EBC_STATUS.eHci_EBC_SND_SelectNak          ' ｾﾚｸﾄ拒否を送った
        Case 44:    eRet = E_HCI_EBC_STATUS.eHci_EBC_SND_DeselectReq        ' 非ｾﾚｸﾄ要求を送った
        Case 45:    eRet = E_HCI_EBC_STATUS.eHci_EBC_SND_DeselectAck        ' 非ｾﾚｸﾄ応答を送った
        Case 46:    eRet = E_HCI_EBC_STATUS.eHci_EBC_SND_DeselectNak        ' 非ｾﾚｸﾄ拒否を送った
        Case 47:    eRet = E_HCI_EBC_STATUS.eHci_EBC_SND_Separate           ' ｾﾊﾟﾚｰﾄ通知を送った
        Case 48:    eRet = E_HCI_EBC_STATUS.eHci_EBC_SND_LinkReq            ' ﾘﾝｸﾁｪｯｸ要求を送った
        Case 49:    eRet = E_HCI_EBC_STATUS.eHci_EBC_SND_LinkRsp            ' ﾘﾝｸﾁｪｯｸ応答を送った
        Case 50:    eRet = E_HCI_EBC_STATUS.eHci_EBC_SND_Reject             ' ﾘｼﾞｪｸﾄ通知を送った
        Case 51:    eRet = E_HCI_EBC_STATUS.eHci_EBC_SND_MSG_Normal         ' ﾒｯｾｰｼﾞを正常に送信した
        
        Case Else:  eRet = E_HCI_EBC_STATUS.eHci_EBC_Void                   ' その他の無効なｲﾍﾞﾝﾄ
        
    End Select

    pfunCnvHsmsEventCode = eRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：pfunCnvHsmsSelectStatusCode
' 機  能：HSMSｾｯｼｮﾝDLLから取得したｾﾚｸﾄｽﾃｰﾀｽｺｰﾄﾞ値を列挙定数へ変換する
' 引  数：Long : HSMSｾｯｼｮﾝDLLからの取得値
' 戻り値：E_HCI_SELECT_STATUS : 接続ｽﾃｰﾀｽ列挙値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function pfunCnvHsmsSelectStatusCode(lngCode As Long) As E_HCI_SELECT_STATUS

    Dim enmRet  As E_HCI_SELECT_STATUS
    
    
    ' 状態ｺｰﾄﾞにより戻値を振り分けて返す
    Select Case lngCode
        Case 1:     enmRet = E_HCI_SELECT_STATUS.eHci_SS_Selected
        Case Else:  enmRet = E_HCI_SELECT_STATUS.eHci_SS_NotSelect
    End Select
    
    pfunCnvHsmsSelectStatusCode = enmRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：pfunCnvHsmsSessionStatusCode
' 機  能：HSMSｾｯｼｮﾝDLLから取得したｾｯｼｮﾝｽﾃｰﾀｽｺｰﾄﾞ値を列挙定数へ変換する
' 引  数：Long : HSMSｾｯｼｮﾝDLLからの取得値
' 戻り値：E_HCI_SESSION_STATUS : 接続ｽﾃｰﾀｽ列挙値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function pfunCnvHsmsSessionStatusCode(lngCode As Long) As E_HCI_SESSION_STATUS

    Dim enmRet  As E_HCI_SESSION_STATUS
    
    
    ' 状態ｺｰﾄﾞにより戻値を振り分けて返す
    Select Case lngCode
        Case 1:     enmRet = E_HCI_SESSION_STATUS.eHci_ST_Connected
        Case 2:     enmRet = E_HCI_SESSION_STATUS.eHci_ST_Selected
        Case 3:     enmRet = E_HCI_SESSION_STATUS.eHci_ST_Send
        Case 4:     enmRet = E_HCI_SESSION_STATUS.eHci_ST_Recv
        Case Else:  enmRet = E_HCI_SESSION_STATUS.eHci_ST_NotConnect
    End Select
    
    pfunCnvHsmsSessionStatusCode = enmRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：pfunCnvHsmsSessionResult
' 機  能：SCTHsmsSinLibDLL関数からの戻値をﾒｯｾｰｼﾞに変換する
' 引  数：Long   : 関数の戻値
'         Long   : 言語ｺｰﾄﾞ(ｵﾌﾟｼｮﾅﾙ)
' 戻り値：String : ﾒｯｾｰｼﾞ
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function pfunCnvHsmsSessionResult(lngResultCode As Long, Optional lngLanguage As Long = 0) As String

    Dim strRet  As String
    

    
    Select Case lngResultCode
        Case DEF_HCI_RESULT_SUCCESS:                strRet = "Success"
        Case DEF_HCI_RESULT_ILLEGAL_CALL:           strRet = "Illegal function call"
        Case DEF_HCI_RESULT_ENTITYTYPE_NG:          strRet = "Entity type NG"
        Case DEF_HCI_RESULT_CONNECTMODE_NG:         strRet = "Connection type NG"
        Case DEF_HCI_RESULT_OPERATIONTYPE_NG:       strRet = "Operation type NG"
        Case DEF_HCI_RESULT_REJECTOPTION_NG:        strRet = "Reject option NG"
        Case DEF_HCI_RESULT_SELECTREFUSE_NG:        strRet = "Select refuse type NG"
        Case DEF_HCI_RESULT_LINKRSPOPTION_NG:       strRet = "Linkcheck response type NG"
        Case DEF_HCI_RESULT_CONNECTSEQTYPE_NG:      strRet = "Connect sequence NG"
        Case DEF_HCI_RESULT_SELECTSEQTYPE_NG:       strRet = "Select sequence NG"
        Case DEF_HCI_RESULT_LOCAL_IP_SET_NG:        strRet = "Local TcpIp param NG"
        Case DEF_HCI_RESULT_REMOTE_IP_SET_NG:       strRet = "Remote TcpIp param NG"
        Case DEF_HCI_RESULT_TIMER_OVER_RANGE:       strRet = "Timer limit range NG"
        Case DEF_HCI_RESULT_TRANSACTIONLIMIT:       strRet = "Transaction limit occur"
        Case DEF_HCI_RESULT_SESSION_ID_NG:          strRet = "Session ID NG"
        Case DEF_HCI_RESULT_NOT_CONNECTED:          strRet = "Function execute fail on disconnect"
        Case DEF_HCI_RESULT_STACK_ENOUGH:           strRet = "Stack enough"
        Case DEF_HCI_RESULT_ILLEGAL_SID:            strRet = "Illegal MBCID"
        Case DEF_HCI_RESULT_MEMORY_ENOUGH:          strRet = "Memory allocate fail"
        Case DEF_HCI_RESULT_SFLIST_ILLEGAL_SNO:     strRet = "Regist stream number illegal"
        Case DEF_HCI_RESULT_SFLIST_ILLEGAL_FNO:     strRet = "Regist function number illegal"
        Case DEF_HCI_RESULT_SFLIST_ALREADY_EXIST:   strRet = "Stream function duplicate regist"
        Case DEF_HCI_RESULT_SFLIST_SNO_NOT_EXIST:   strRet = "Unregisted stream number"
        Case DEF_HCI_RESULT_SFLIST_FNO_NOT_EXIST:   strRet = "Unregisted function number"
        Case DEF_HCI_RESULT_OTHER To (DEF_HCI_RESULT_PARAM_ERR - 1)
            strRet = "Conbination error (CODE:" & Trim(CStr(lngResultCode And &HEFFFFFFF)) & ")"
        Case DEF_HCI_RESULT_PARAM_ERR To &H7FFFFFFF
            strRet = "Parameter error (CODE:" & Trim(CStr(lngResultCode And &HCFFFFFFF)) & ")"
        Case Else
            strRet = "Others error (CODE:" & Trim(CStr(lngResultCode)) & ")"
    End Select

    
    pfunCnvHsmsSessionResult = strRet
    
End Function
