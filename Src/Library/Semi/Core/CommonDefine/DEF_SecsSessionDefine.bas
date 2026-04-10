Attribute VB_Name = "modDefSecsSessionDefine"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
'  ﾓｼﾞｭｰﾙ名称：SECS型ｾｯｼｮﾝ管理ﾓｼﾞｭｰﾙ用 定義ｺｰﾄﾞﾓｼﾞｭｰﾙ
'  ﾌｧｲﾙ正式名：DEF_SecsSessionDefine.bas
'  ﾌｧｲﾙの説明：SecsSessionﾓｼﾞｭｰﾙ用の定義をまとめたｺｰﾄﾞﾓｼﾞｭｰﾙ
'                       FirstRev. 2007/06/08
'                       Rev 00    2007/06/08
'                       Rev 01    2007/08/13 DLL Ver1.30 対応
'                       Rev 02    2008/12/04 DLL Ver1.30 対応 ﾌﾞﾛｯｸ番号ｵﾌﾟｼｮﾝ追加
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
Public Const DEF_SCI_ENTITYTYPE_EQUIPMENT           As Long = 0             ' 装置端末
Public Const DEF_SCI_ENTITYTYPE_HOST                As Long = 1             ' ﾎｽﾄ端末

' COMｷｬﾗｸﾀ長
Public Const DEF_SCI_COM_CHARACTOR_BIT_7            As Long = 7
Public Const DEF_SCI_COM_CHARACTOR_BIT_8            As Long = 8             ' 既定値

' COMﾊﾟﾘﾃｨﾀｲﾌﾟ
Public Const DEF_SCI_COM_PARITY_BIT_NON             As Long = 0             ' 既定値
Public Const DEF_SCI_COM_PARITY_BIT_ODD             As Long = 1
Public Const DEF_SCI_COM_PARITY_BIT_EVEN            As Long = 2

' COMｽﾄｯﾌﾟﾋﾞｯﾄ
Public Const DEF_SCI_COM_STOP_BIT_1                 As Long = 0             ' 既定値
Public Const DEF_SCI_COM_STOP_BIT_2                 As Long = 2

'  端末ﾓｰﾄﾞ
Public Const DEF_SCI_CONNECTIONMODE_MASTER          As Long = 0             ' ﾏｽﾀ端末
Public Const DEF_SCI_CONNECTIONMODE_SLAVE           As Long = 1             ' ｽﾚｰﾌﾞ端末


'  ﾛｸﾞ再利用設定
Public Const DEF_SCI_LOGCONTINUE_DISABLE            As Long = 0             ' ﾛｸﾞ再利用なし(ｸﾗｽ初期化後、最初の書き込みで生成する)
Public Const DEF_SCI_LOGCONTINUE_ENABLE             As Long = 1             ' ﾛｸﾞ再利用あり(ﾌｧｲﾙ容量満杯まで続ける)
Public Const DEF_SCI_LOGCONTINUE_HOUR               As Long = 2             ' ﾛｸﾞ再利用あり(指定時間間隔で履歴ﾌｧｲﾙへ落とし、次のを作る)


'  ｵﾌﾟｼｮﾝ設定ﾊﾟﾗﾒｰﾀ番号
Public Const DEF_SCI_OPT_SECONDARY_SEND             As Long = 0             ' いきなり2次ﾒｯｾｰｼﾞ送信のﾁｪｯｸ無効化ｵﾌﾟｼｮﾝ設定のﾊﾟﾗﾒｰﾀ番号(SEMI規格外)
Public Const DEF_SCI_OPT_SECONDARY_RECV             As Long = 1             ' いきなり2次ﾒｯｾｰｼﾞ受信のﾁｪｯｸ無効化ｵﾌﾟｼｮﾝ設定のﾊﾟﾗﾒｰﾀ番号(SEMI規格外)
Public Const DEF_SCI_OPT_SYSTEMBYTE_MAX             As Long = 2             ' ｼｽﾃﾑﾊﾞｲﾄの上限値設定ｵﾌﾟｼｮﾝ(SEMI規格外)
Public Const DEF_SCI_OPT_S9F3F5_CHECK_DISABLE       As Long = 3             ' 未定義ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝの検出無効化ｵﾌﾟｼｮﾝ設定のﾊﾟﾗﾒｰﾀ番号
Public Const DEF_SCI_OPT_STREAM9_DISABLE_BIT        As Long = 4             ' ｽﾄﾘｰﾑ9ｼﾘｰｽﾞの自動送出禁止ﾋﾞｯﾄ(ﾋﾞｯﾄﾏｽｸにて下位側から順に 1,3,5,7,9,11を示すﾋﾞｯﾄﾊﾟﾗﾒｰﾀの番号)
Public Const DEF_SCI_OPT_MULTISEND_INTERRECVOFF     As Long = 5             ' ﾏﾙﾁﾌﾞﾛｯｸ送信中の受信要求拒否設定(ﾃﾞﾌｫﾙﾄでは受信許可、SEMI規定なし)
Public Const DEF_SCI_OPT_MULTIRECV_INTERSENDOFF     As Long = 6             ' ﾏﾙﾁﾌﾞﾛｯｸ受信中の送信要求禁止設定(ﾃﾞﾌｫﾙﾄでは送信許可、SEMI規定なし)
Public Const DEF_SCI_OPT_T4TIMEOUT_S9DISABLE        As Long = 7             ' T4ﾀｲﾑｱｳﾄ時はS9送出要因としない設定(ﾃﾞﾌｫﾙﾄではT4もS9扱い、SEMI規定なし)
Public Const DEF_SCI_OPT_DUPLICATEBLOCK_NOCHECK     As Long = 8             ' ﾏﾙﾁﾌﾞﾛｯｸ受信時、重複ﾌﾞﾛｯｸの検査を行わない設定(SEMI 1980あたりの仕様の対応)
Public Const DEF_SCI_OPT_SYSBYTE_CONTSEND           As Long = 9             ' 同一ｼｽﾃﾑﾊﾞｲﾄの連続送信許可設定 (ﾃﾞﾌｫﾙﾄでは連続送信禁止、SEMI規格では禁止が標準)
Public Const DEF_SCI_OPT_SYSBYTE_CONTRECV           As Long = 10            ' 同一ｼｽﾃﾑﾊﾞｲﾄの連続受信許可設定 (ﾃﾞﾌｫﾙﾄでは連続受信禁止、SEMI規格では禁止が標準)
Public Const DEF_SCI_OPT_COMPETITION_BREAK          As Long = 11            ' 送信競合回数の上限を再試行回数で制限 (ﾃﾞﾌｫﾙﾄでは制限しない、SEMI規格に無い機能)
Public Const DEF_SCI_OPT_SINGLE_BLOCKNO             As Long = 12            ' ｼﾝｸﾞﾙのﾌﾞﾛｯｸ番号を指定値に設定 (ﾃﾞﾌｫﾙﾄはSEMI規格の0、指定は値で0～32767、但し2以上は推奨しない)
Public Const DEF_SCI_OPT_MULTI_BLOCKNO              As Long = 13            ' ﾏﾙﾁのﾌﾞﾛｯｸ番号の起点を指定値に設定 (ﾃﾞﾌｫﾙﾄはSEMI規格の1、指定は値で0～32767、但し2以上は推奨しない)


'  強制ﾀｲﾏｰ制御用 種別ｺｰﾄﾞ
Public Const DEF_SCI_TIMER_TYPE_T3                  As Long = 0             ' T3ﾀｲﾏｰ
Public Const DEF_SCI_TIMER_TYPE_T4                  As Long = 1             ' T4ﾀｲﾏｰ


'  結果ｺｰﾄﾞ
Public Const DEF_SCI_RESULT_SUCCESS                 As Long = &H0           ' 正常
Public Const DEF_SCI_RESULT_ILLEGAL_CALL            As Long = &H1           ' 機能利用ﾀｲﾐﾝｸﾞ不正
Public Const DEF_SCI_RESULT_ENTITYTYPE_NG           As Long = &H2           ' 端末ﾀｲﾌﾟ不正
Public Const DEF_SCI_RESULT_CONNECTMODE_NG          As Long = &H3           ' 端末ﾓｰﾄﾞ不正
Public Const DEF_SCI_RESULT_COM_PORT_NG             As Long = &H4           ' COMﾎﾟｰﾄ設定不正(COM番号、BPS等)
Public Const DEF_SCI_RESULT_TIMER_OVER_RANGE        As Long = &H5           ' 各種ﾀｲﾏｰ設定値不正
Public Const DEF_SCI_RESULT_STACKLIMIT              As Long = &H6           ' 各ｽﾀｯｸﾘﾐｯﾄ不正(設定が不正 或いは ﾘﾐｯﾄを超えようとした)
Public Const DEF_SCI_RESULT_DEVICE_ID_NG            As Long = &H7           ' ﾃﾞﾊﾞｲｽID不正(設定が不正 或いは 一致しない、ﾘｽﾄが無い等)
Public Const DEF_SCI_RESULT_NOT_CONNECTED           As Long = &H8           ' ｼﾘｱﾙ閉状態ではできない処理を要求した
Public Const DEF_SCI_RESULT_STACK_ENOUGH            As Long = &H9           ' 各種記憶ｽﾀｯｸ満杯
Public Const DEF_SCI_RESULT_ILLEGAL_SID             As Long = &HA           ' 不正SID指定
Public Const DEF_SCI_RESULT_MEMORY_ENOUGH           As Long = &HB           ' ﾒﾓﾘｰ確保ｴﾗｰ
Public Const DEF_SCI_RESULT_SFLIST_ILLEGAL_SNO      As Long = &HC           ' 許可ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾘｽﾄに登録しようとしたｽﾄﾘｰﾑ番号の誤り
Public Const DEF_SCI_RESULT_SFLIST_ILLEGAL_FNO      As Long = &HD           ' 許可ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾘｽﾄに登録しようとしたﾌｧﾝｸｼｮﾝ番号の誤り
Public Const DEF_SCI_RESULT_SFLIST_ALREADY_EXIST    As Long = &HE           ' 許可ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾘｽﾄに登録しようとしたｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝは既に存在
Public Const DEF_SCI_RESULT_SFLIST_SNO_NOT_EXIST    As Long = &HF           ' 許可ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾘｽﾄに指定ｽﾄﾘｰﾑは存在しない
Public Const DEF_SCI_RESULT_SFLIST_FNO_NOT_EXIST    As Long = &H10          ' 許可ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾘｽﾄに指定ﾌｧﾝｸｼｮﾝは存在しない
Public Const DEF_SCI_RESULT_OTHER                   As Long = &H10000000    ' その他ｴﾗｰ (他のｺｰﾄﾞとORされる事あり)
Public Const DEF_SCI_RESULT_PARAM_ERR               As Long = &H20000000    ' 引数ｴﾗｰ (下位の値に不正な引数の番号がｾｯﾄされる 例:0x20000001 なら1番目の引数NG)

' ---------------------------------------------------------------------------



' ---------------------------------------------------------------------------
'  列挙値
' ---------------------------------------------------------------------------

'  状態ｺｰﾄﾞ
Public Enum E_SCI_CONNECT_STATUS
    eSci_CS_Close = 0               ' 切断
    eSci_CS_Open                    ' SECS用に占有済み
End Enum


'  ｾｯｼｮﾝ状態
Public Enum E_SCI_SESSION_STATUS
    eSci_ST_Close = 0               ' 非SECS状態、受信しないし 送信もしない、ｹｰﾌﾞﾙ刺さってないのと同じ
    eSci_ST_Open                    ' 待機中
    eSci_ST_Send                    ' ﾒｯｾｰｼﾞｽﾄﾘｰﾑの送信駆動中(送信が完結してない状態)
    eSci_ST_Recv                    ' ﾒｯｾｰｼﾞｽﾄﾘｰﾑの受信駆動中(受信が完結してない状態)
End Enum


'  ｲﾍﾞﾝﾄ通知ｺｰﾄﾞ
Public Enum E_SCI_EBC_STATUS
    eSci_EBC_Void = 0               ' 無効(生成直後など)
    eSci_EBC_Opened                 ' 回線開いた
    eSci_EBC_Closed                 ' 回線閉じた
    eSci_EBC_RetryOver              ' 再試行超過(T2超過処理を内包)
    eSci_EBC_RecvT1over             ' 受信中にT1超過を検出
    eSci_EBC_RecvT2over             ' 受信中にT2超過を検出
    eSci_EBC_RecvT3over             ' 応答ﾒｯｾｰｼﾞをT3以内に受信できなかった
    eSci_EBC_SendT3over             ' T3以内に応答ﾒｯｾｰｼﾞを返信しなかった
    eSci_EBC_RecvT4over             ' ﾏﾙﾁﾌﾞﾛｯｸの次ﾌﾞﾛｯｸをT4以内に受信できなかった
    eSci_EBC_SendT4over             ' ﾏﾙﾁﾌﾞﾛｯｸの次ﾌﾞﾛｯｸをT4以内に送信できなかった
    eSci_EBC_SendRetryOver          ' 送信再試行回数超過
    eSci_EBC_InternalError          ' その他ｴﾗｰ
    eSci_EBC_WorkMemoryEnough       ' ﾒﾓﾘｰ不足
    
    eSci_EBC_RCV_HeadNg             ' 不正ﾍｯﾀﾞ受信
    eSci_EBC_RCV_LengthNG           ' 不正ﾚﾝｸﾞｽ
    eSci_EBC_RCV_TooLong            ' 受信ﾊﾞｲﾄ数ﾘﾐｯﾄ超過
    eSci_EBC_RCV_CheckSumNG         ' 不正ﾁｪｯｸｻﾑ
    eSci_EBC_RCV_DeviceNg           ' ﾃﾞﾊﾞｲｽID不一致ﾒｯｾｰｼﾞを受信
    eSci_EBC_RCV_ControlBitNg       ' R,W,E ﾋﾞｯﾄの状態が不正
    eSci_EBC_RCV_BlockNoErr         ' 矛盾したﾌﾞﾛｯｸ番号
    eSci_EBC_RCV_StreamFunctionNg   ' 矛盾したｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ番号(ﾏﾙﾁ中で変化など)
    eSci_EBC_RCV_DuplicateBlock     ' 重複ﾌﾞﾛｯｸ
    eSci_EBC_RCV_SysByteNg          ' ﾒｯｾｰｼﾞのｼｽﾃﾑﾊﾞｲﾄが他の待機中の受信ﾒｯｾｰｼﾞと重複
    eSci_EBC_RCV_ReplyFirst         ' いきなり二次ﾒｯｾｰｼﾞを受けた
    eSci_EBC_RCV_UnrecognizedStream    ' 未定義ｽﾄﾘｰﾑを受けた(s9f3相当)
    eSci_EBC_RCV_UnrecognizedFunction  ' 未定義ﾌｧﾝｸｼｮﾝを受けた(s9f5相当)
    eSci_EBC_RCV_MSG_Normal         ' ﾒｯｾｰｼﾞを正常に受信した

    eSci_EBC_SND_HeadNg             ' 不正ﾍｯﾀﾞを送信しようとした(ﾚﾝｸﾞｽとﾎﾞﾃﾞｨが一致しない等)
    eSci_EBC_SND_TooLong            ' 送信ﾊﾞｲﾄ数ﾘﾐｯﾄ超過
    eSci_EBC_SND_DeviceNg           ' ﾃﾞﾊﾞｲｽID不一致ﾒｯｾｰｼﾞを送信
    eSci_EBC_SND_SysByteNg          ' ﾒｯｾｰｼﾞのｼｽﾃﾑﾊﾞｲﾄが他の待機中の送信ﾒｯｾｰｼﾞと重複
    eSci_EBC_SND_ReplyFirst         ' いきなり二次ﾒｯｾｰｼﾞを送った
    eSci_EBC_SND_MSG_Normal         ' ﾒｯｾｰｼﾞを正常に送信した
End Enum

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：pfunCnvSecsSerialStatusCode
' 機  能：SECSｾｯｼｮﾝDLLから取得したｼﾘｱﾙｽﾃｰﾀｽｺｰﾄﾞ値を列挙定数へ変換する
' 引  数：Long : SECSｾｯｼｮﾝDLLからの取得値
' 戻り値：E_SCI_CONNECT_STATUS : ｼﾘｱﾙｽﾃｰﾀｽ列挙値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function pfunCnvSecsConnectStatusCode(lngCode As Long) As E_SCI_CONNECT_STATUS

    Dim enmRet  As E_SCI_CONNECT_STATUS
    
    
    ' 状態ｺｰﾄﾞにより戻値を振り分けて返す
    Select Case lngCode
        Case 1:     enmRet = E_SCI_CONNECT_STATUS.eSci_CS_Open
        Case Else:  enmRet = E_SCI_CONNECT_STATUS.eSci_CS_Close
    End Select
    
    pfunCnvSecsConnectStatusCode = enmRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：pfunCnvSecsEbcCode
' 機  能：ｲﾍﾞﾝﾄ列挙値をSECSｾｯｼｮﾝDLLのｲﾍﾞﾝﾄｺｰﾄﾞへ変換する
' 引  数：E_SCI_EBC_STATUS : ｲﾍﾞﾝﾄ列挙値
' 戻り値：Long : SECSｾｯｼｮﾝDLLのｲﾍﾞﾝﾄｺｰﾄﾞ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function pfunCnvSecsEbcCode(enmCode As E_SCI_EBC_STATUS) As Long

    Dim lngRet  As Long
    
    
    Select Case enmCode
    
        Case E_SCI_EBC_STATUS.eSci_EBC_Opened:                      lngRet = 1  ' 回線開いた
        Case E_SCI_EBC_STATUS.eSci_EBC_Closed:                      lngRet = 2  ' 回線閉じた
        Case E_SCI_EBC_STATUS.eSci_EBC_RetryOver:                   lngRet = 3  ' 再試行超過(T2超過処理を内包)
        Case E_SCI_EBC_STATUS.eSci_EBC_RecvT1over:                  lngRet = 4  ' 受信中にT1超過を検出
        Case E_SCI_EBC_STATUS.eSci_EBC_RecvT2over:                  lngRet = 5  ' 受信中にT2超過を検出
        Case E_SCI_EBC_STATUS.eSci_EBC_RecvT3over:                  lngRet = 6  ' 応答ﾒｯｾｰｼﾞをT3以内に受信できなかった
        Case E_SCI_EBC_STATUS.eSci_EBC_SendT3over:                  lngRet = 7  ' T3以内に応答ﾒｯｾｰｼﾞを返信しなかった
        Case E_SCI_EBC_STATUS.eSci_EBC_RecvT4over:                  lngRet = 8  ' ﾏﾙﾁﾌﾞﾛｯｸの次ﾌﾞﾛｯｸをT4以内に受信できなかった
        Case E_SCI_EBC_STATUS.eSci_EBC_SendT4over:                  lngRet = 9  ' ﾏﾙﾁﾌﾞﾛｯｸの次ﾌﾞﾛｯｸをT4以内に送信できなかった
        Case E_SCI_EBC_STATUS.eSci_EBC_SendRetryOver:               lngRet = 10 ' 送信再試行回数超過
        Case E_SCI_EBC_STATUS.eSci_EBC_InternalError:               lngRet = 11 ' その他ｴﾗｰ
        Case E_SCI_EBC_STATUS.eSci_EBC_WorkMemoryEnough:            lngRet = 12 ' ﾒﾓﾘｰ不足
    
        Case E_SCI_EBC_STATUS.eSci_EBC_RCV_HeadNg:                  lngRet = 13 ' 不正ﾍｯﾀﾞ受信
        Case E_SCI_EBC_STATUS.eSci_EBC_RCV_LengthNG:                lngRet = 14 ' 不正ﾚﾝｸﾞｽ
        Case E_SCI_EBC_STATUS.eSci_EBC_RCV_TooLong:                 lngRet = 15 ' 受信ﾊﾞｲﾄ数ﾘﾐｯﾄ超過
        Case E_SCI_EBC_STATUS.eSci_EBC_RCV_CheckSumNG:              lngRet = 16 ' 不正ﾁｪｯｸｻﾑ
        Case E_SCI_EBC_STATUS.eSci_EBC_RCV_DeviceNg:                lngRet = 17 ' ﾃﾞﾊﾞｲｽID不一致ﾒｯｾｰｼﾞを受信
        Case E_SCI_EBC_STATUS.eSci_EBC_RCV_ControlBitNg:            lngRet = 18 ' R,W,E ﾋﾞｯﾄの状態が不正
        Case E_SCI_EBC_STATUS.eSci_EBC_RCV_BlockNoErr:              lngRet = 19 ' 矛盾したﾌﾞﾛｯｸ番号
        Case E_SCI_EBC_STATUS.eSci_EBC_RCV_StreamFunctionNg:        lngRet = 20 ' 矛盾したｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ番号(ﾏﾙﾁ中で変化など)
        Case E_SCI_EBC_STATUS.eSci_EBC_RCV_DuplicateBlock:          lngRet = 21 ' 重複ﾌﾞﾛｯｸ
        Case E_SCI_EBC_STATUS.eSci_EBC_RCV_SysByteNg:               lngRet = 22 ' ﾒｯｾｰｼﾞのｼｽﾃﾑﾊﾞｲﾄが他の待機中の受信ﾒｯｾｰｼﾞと重複
        Case E_SCI_EBC_STATUS.eSci_EBC_RCV_ReplyFirst:              lngRet = 23 ' いきなり二次ﾒｯｾｰｼﾞを受けた
        Case E_SCI_EBC_STATUS.eSci_EBC_RCV_UnrecognizedStream:      lngRet = 24 ' 未定義ｽﾄﾘｰﾑを受けた(s9f3相当)
        Case E_SCI_EBC_STATUS.eSci_EBC_RCV_UnrecognizedFunction:    lngRet = 25 ' 未定義ﾌｧﾝｸｼｮﾝを受けた(s9f5相当)
        Case E_SCI_EBC_STATUS.eSci_EBC_RCV_MSG_Normal:              lngRet = 26 ' ﾒｯｾｰｼﾞを正常に受信した

        Case E_SCI_EBC_STATUS.eSci_EBC_SND_HeadNg:                  lngRet = 27 ' 不正ﾍｯﾀﾞを送信しようとした(ﾚﾝｸﾞｽとﾎﾞﾃﾞｨが一致しない等)
        Case E_SCI_EBC_STATUS.eSci_EBC_SND_TooLong:                 lngRet = 28 ' 送信ﾊﾞｲﾄ数ﾘﾐｯﾄ超過
        Case E_SCI_EBC_STATUS.eSci_EBC_SND_DeviceNg:                lngRet = 29 ' ﾃﾞﾊﾞｲｽID不一致ﾒｯｾｰｼﾞを送信
        Case E_SCI_EBC_STATUS.eSci_EBC_SND_SysByteNg:               lngRet = 30 ' ﾒｯｾｰｼﾞのｼｽﾃﾑﾊﾞｲﾄが他の待機中の送信ﾒｯｾｰｼﾞと重複
        Case E_SCI_EBC_STATUS.eSci_EBC_SND_ReplyFirst:              lngRet = 31 ' いきなり二次ﾒｯｾｰｼﾞを送った
        Case E_SCI_EBC_STATUS.eSci_EBC_SND_MSG_Normal:              lngRet = 32 ' ﾒｯｾｰｼﾞを正常に送信した

        Case Else:                                                  lngRet = 0  ' その他の無効なｲﾍﾞﾝﾄ

    End Select
    
    pfunCnvSecsEbcCode = lngRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：pfunCnvSecsEventCode
' 機  能：SECSｾｯｼｮﾝDLLから取得したｲﾍﾞﾝﾄｺｰﾄﾞをｲﾍﾞﾝﾄ列挙値へ変換する
' 引  数：Long : SECSｾｯｼｮﾝDLLからの取得ｲﾍﾞﾝﾄｺｰﾄﾞ
' 戻り値：E_SCI_EBC_STATUS : ｲﾍﾞﾝﾄ列挙値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function pfunCnvSecsEventCode(lngValue As Long) As E_SCI_EBC_STATUS

    Dim eRet As E_SCI_EBC_STATUS
    
    
    Select Case lngValue
    
        Case 1:     eRet = E_SCI_EBC_STATUS.eSci_EBC_Opened                     ' 回線開いた
        Case 2:     eRet = E_SCI_EBC_STATUS.eSci_EBC_Closed                     ' 回線閉じた
        Case 3:     eRet = E_SCI_EBC_STATUS.eSci_EBC_RetryOver                  ' 再試行超過(T2超過処理を内包)
        Case 4:     eRet = E_SCI_EBC_STATUS.eSci_EBC_RecvT1over                 ' 受信中にT1超過を検出
        Case 5:     eRet = E_SCI_EBC_STATUS.eSci_EBC_RecvT2over                 ' 受信中にT2超過を検出
        Case 6:     eRet = E_SCI_EBC_STATUS.eSci_EBC_RecvT3over                 ' 応答ﾒｯｾｰｼﾞをT3以内に受信できなかった
        Case 7:     eRet = E_SCI_EBC_STATUS.eSci_EBC_SendT3over                 ' T3以内に応答ﾒｯｾｰｼﾞを返信しなかった
        Case 8:     eRet = E_SCI_EBC_STATUS.eSci_EBC_RecvT4over                 ' ﾏﾙﾁﾌﾞﾛｯｸの次ﾌﾞﾛｯｸをT4以内に受信できなかった
        Case 9:     eRet = E_SCI_EBC_STATUS.eSci_EBC_SendT4over                 ' ﾏﾙﾁﾌﾞﾛｯｸの次ﾌﾞﾛｯｸをT4以内に送信できなかった
        Case 10:    eRet = E_SCI_EBC_STATUS.eSci_EBC_SendRetryOver              ' 送信再試行回数超過
        Case 11:    eRet = E_SCI_EBC_STATUS.eSci_EBC_InternalError              ' その他ｴﾗｰ
        Case 12:    eRet = E_SCI_EBC_STATUS.eSci_EBC_WorkMemoryEnough           ' ﾒﾓﾘｰ不足
    
        Case 13:    eRet = E_SCI_EBC_STATUS.eSci_EBC_RCV_HeadNg                 ' 不正ﾍｯﾀﾞ受信
        Case 14:    eRet = E_SCI_EBC_STATUS.eSci_EBC_RCV_LengthNG               ' 不正ﾚﾝｸﾞｽ
        Case 15:    eRet = E_SCI_EBC_STATUS.eSci_EBC_RCV_TooLong                ' 受信ﾊﾞｲﾄ数ﾘﾐｯﾄ超過
        Case 16:    eRet = E_SCI_EBC_STATUS.eSci_EBC_RCV_CheckSumNG             ' 不正ﾁｪｯｸｻﾑ
        Case 17:    eRet = E_SCI_EBC_STATUS.eSci_EBC_RCV_DeviceNg               ' ﾃﾞﾊﾞｲｽID不一致ﾒｯｾｰｼﾞを受信
        Case 18:    eRet = E_SCI_EBC_STATUS.eSci_EBC_RCV_ControlBitNg           ' R,W,E ﾋﾞｯﾄの状態が不正
        Case 19:    eRet = E_SCI_EBC_STATUS.eSci_EBC_RCV_BlockNoErr             ' 矛盾したﾌﾞﾛｯｸ番号
        Case 20:    eRet = E_SCI_EBC_STATUS.eSci_EBC_RCV_StreamFunctionNg       ' 矛盾したｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝ番号(ﾏﾙﾁ中で変化など)
        Case 21:    eRet = E_SCI_EBC_STATUS.eSci_EBC_RCV_DuplicateBlock         ' 重複ﾌﾞﾛｯｸ
        Case 22:    eRet = E_SCI_EBC_STATUS.eSci_EBC_RCV_SysByteNg              ' ﾒｯｾｰｼﾞのｼｽﾃﾑﾊﾞｲﾄが他の待機中の受信ﾒｯｾｰｼﾞと重複
        Case 23:    eRet = E_SCI_EBC_STATUS.eSci_EBC_RCV_ReplyFirst             ' いきなり二次ﾒｯｾｰｼﾞを受けた
        Case 24:    eRet = E_SCI_EBC_STATUS.eSci_EBC_RCV_UnrecognizedStream     ' 未定義ｽﾄﾘｰﾑを受けた(s9f3相当)
        Case 25:    eRet = E_SCI_EBC_STATUS.eSci_EBC_RCV_UnrecognizedFunction   ' 未定義ﾌｧﾝｸｼｮﾝを受けた(s9f5相当)
        Case 26:    eRet = E_SCI_EBC_STATUS.eSci_EBC_RCV_MSG_Normal             ' ﾒｯｾｰｼﾞを正常に受信した

        Case 27:    eRet = E_SCI_EBC_STATUS.eSci_EBC_SND_HeadNg                 ' 不正ﾍｯﾀﾞを送信しようとした(ﾚﾝｸﾞｽとﾎﾞﾃﾞｨが一致しない等)
        Case 28:    eRet = E_SCI_EBC_STATUS.eSci_EBC_SND_TooLong                ' 送信ﾊﾞｲﾄ数ﾘﾐｯﾄ超過
        Case 29:    eRet = E_SCI_EBC_STATUS.eSci_EBC_SND_DeviceNg               ' ﾃﾞﾊﾞｲｽID不一致ﾒｯｾｰｼﾞを送信
        Case 30:    eRet = E_SCI_EBC_STATUS.eSci_EBC_SND_SysByteNg              ' ﾒｯｾｰｼﾞのｼｽﾃﾑﾊﾞｲﾄが他の待機中の送信ﾒｯｾｰｼﾞと重複
        Case 31:    eRet = E_SCI_EBC_STATUS.eSci_EBC_SND_ReplyFirst             ' いきなり二次ﾒｯｾｰｼﾞを送った
        Case 32:    eRet = E_SCI_EBC_STATUS.eSci_EBC_SND_MSG_Normal             ' ﾒｯｾｰｼﾞを正常に送信した

        Case Else:  eRet = E_SCI_EBC_STATUS.eSci_EBC_Void                       ' その他の無効なｲﾍﾞﾝﾄ

    End Select

    pfunCnvSecsEventCode = eRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：pfunCnvSecsSessionStatusCode
' 機  能：SECSｾｯｼｮﾝDLLから取得したｾｯｼｮﾝｽﾃｰﾀｽｺｰﾄﾞ値を列挙定数へ変換する
' 引  数：Long : SECSｾｯｼｮﾝDLLからの取得値
' 戻り値：E_SCI_SESSION_STATUS : ｾｯｼｮﾝｽﾃｰﾀｽ列挙値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function pfunCnvSecsSessionStatusCode(lngCode As Long) As E_SCI_SESSION_STATUS

    Dim enmRet  As E_SCI_SESSION_STATUS
    
    
    ' 状態ｺｰﾄﾞにより戻値を振り分けて返す
    Select Case lngCode
        Case 1:     enmRet = E_SCI_SESSION_STATUS.eSci_ST_Open
        Case 2:     enmRet = E_SCI_SESSION_STATUS.eSci_ST_Send
        Case 3:     enmRet = E_SCI_SESSION_STATUS.eSci_ST_Recv
        Case Else:  enmRet = E_SCI_SESSION_STATUS.eSci_ST_Close
    End Select
    
    pfunCnvSecsSessionStatusCode = enmRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：pfunCnvSecsSessionResult
' 機  能：SCTSecsSinLibDLL関数からの戻値をﾒｯｾｰｼﾞに変換する
' 引  数：Long   : 関数の戻値
'         Long   : 言語ｺｰﾄﾞ(ｵﾌﾟｼｮﾅﾙ)
' 戻り値：String : ﾒｯｾｰｼﾞ
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function pfunCnvSecsSessionResult(lngResultCode As Long, Optional lngLanguage As Long = 0) As String

    Dim strRet  As String
    
    
    Select Case lngResultCode
        Case DEF_SCI_RESULT_SUCCESS:                strRet = "Success"
        Case DEF_SCI_RESULT_ILLEGAL_CALL:           strRet = "Illegal function call"
        Case DEF_SCI_RESULT_ENTITYTYPE_NG:          strRet = "Entity type NG"
        Case DEF_SCI_RESULT_CONNECTMODE_NG:         strRet = "Connection type NG"
        Case DEF_SCI_RESULT_COM_PORT_NG:            strRet = "Serial port param NG"
        Case DEF_SCI_RESULT_TIMER_OVER_RANGE:       strRet = "Timer limit range NG"
        Case DEF_SCI_RESULT_STACKLIMIT:             strRet = "Stack limit illegal"
        Case DEF_SCI_RESULT_DEVICE_ID_NG:           strRet = "Device ID illegal"
        Case DEF_SCI_RESULT_NOT_CONNECTED:          strRet = "Function execute fail on disconnect"
        Case DEF_SCI_RESULT_STACK_ENOUGH:           strRet = "Stack enough"
        Case DEF_SCI_RESULT_ILLEGAL_SID:            strRet = "Illegal MBCID"
        Case DEF_SCI_RESULT_MEMORY_ENOUGH:          strRet = "Memory allocate fail"
        Case DEF_SCI_RESULT_SFLIST_ILLEGAL_SNO:     strRet = "Regist stream number illegal"
        Case DEF_SCI_RESULT_SFLIST_ILLEGAL_FNO:     strRet = "Regist function number illegal"
        Case DEF_SCI_RESULT_SFLIST_ALREADY_EXIST:   strRet = "Stream function duplicate regist"
        Case DEF_SCI_RESULT_SFLIST_SNO_NOT_EXIST:   strRet = "Unregisted stream number"
        Case DEF_SCI_RESULT_SFLIST_FNO_NOT_EXIST:   strRet = "Unregisted function number"
        Case DEF_SCI_RESULT_OTHER To (DEF_SCI_RESULT_PARAM_ERR - 1)
            strRet = "Conbination error (CODE:" & Trim(CStr(lngResultCode And &HEFFFFFFF)) & ")"
        Case DEF_SCI_RESULT_PARAM_ERR To &H7FFFFFFF
            strRet = "Parameter error (CODE:" & Trim(CStr(lngResultCode And &HCFFFFFFF)) & ")"
        Case Else
            strRet = "Others error (CODE:" & Trim(CStr(lngResultCode)) & ")"
        End Select
    
    pfunCnvSecsSessionResult = strRet
    
End Function
