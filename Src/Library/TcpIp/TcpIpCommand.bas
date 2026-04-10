Attribute VB_Name = "TcpIpCommandModule"
'================================================================
'
'           TCP/IP通信 コマンド一覧 モジュール
'
'                           First Revision  2000/05/03
'                                  Code-By  K.Hirose
'                           2nd   Revision  2000/10/20
'
'================================================================
Option Explicit

'================================================================
'       コマンド定義
'================================================================
Public Const CMD_COMMAND_LEN% = 8

' 転送識別子定義
Public Const TRS_BRD$ = "=="                    ' ブロードキャスト

' 共通 コマンド
Public Const TCP_COMMON_MONANSER$ = "MANS"      ' モニタアンサー
Public Const TCP_COMMON_SHUTDOWN$ = "SHDN"      ' モニタプログラム終了
Public Const TCP_COMMON_ACLOGOUT$ = "LOUT"      ' Account Log-Out
Public Const TCP_COMMON_APPLIEXE$ = "EXEC"      ' 外部アプリ起動
Public Const TCP_COMMON_APPLIEND$ = "EXIT"      ' 外部アプリ終了
Public Const TCP_COMMON_PWOFFEND$ = "PWDW"      ' 停電信号
Public Const TCP_COMMON_BILINMOD$ = "BMOD"      ' カレント言語モードリクエスト 例:"PAMOBMOD"
Public Const TCP_COMMON_BILINANS$ = "BANS"      ' カレント言語モードアンサー   例:"MOPABANS,0"
Public Const TCP_COMMON_BILINGAL$ = "BLIN"      ' 日本語/英語 切替え 例:"MO==BLIN,0"英語切換ブロードキャスト
                                                ' "0" <--- 英語
                                                ' "1" <--- 日本語
Public Const TCP_COMMON_SYNCTIME$ = "SYTM"      ' 時刻合わせ

' --- Ins. 2005-12-05 K.Nishino ---
Public Const TCP_COMMON_PWUPDATE$ = "PWUP"      ' パスワード情報更新
' ---
'================================================================

' Scheduler1
'----------------------------------------------------------------

' BackupPC
Public Const TCP_BACKUP_COMMAND1$ = "FILE"      ' バックアップPCコマンド
'----------------------------------------------------------------

' Parameter Utility
Public Const TCP_PARAMT_COMMANSW$ = "CANS"      ' コマンドアンサー
Public Const TCP_PARAMT_ISACTIVE$ = "ISAC"      ' アクティブ確認
Public Const TCP_PARAMT_COMMEXEC$ = "CMDE"      ' コマンド実行リクエスト
Public Const TCP_PARAMT_WRITEREQ$ = "WREQ"      ' 設定値書込みリクエスト
Public Const TCP_PARAMT_RFRHDATA$ = "DCHG"      ' 設定値変更通知
Public Const TCP_PARAMT_COMMRSET$ = "RSET"      ' パラメータ処理リセット
Public Const TCP_PARAMT_FRMSTATS$ = "PFRM"      ' パラメータユーティリティフォーム状態通知
Public Const TCP_PARAMT_FRMENABL$ = "PENA"      ' パラメータユーティリティフォーム表示要求
Public Const TCP_PARAMT_ACUNTREQ$ = "ACRQ"      ' 編集項目イネーブル要求リクエスト(FunctionAccountEnable有効時)
Public Const TCP_PARAMT_ACUNTANS$ = "ACAN"      ' 編集項目イネーブル要求アンサー
'----------------------------------------------------------------

' Recipe Utility
Public Const TCP_RECIPE_EQMODERQ$ = "EMOD"      ' 現在の装置モードリクエスト
                                                '   0:Maintenance Mode
                                                '   1:StandBy Mode
                                                '   2:Run Mode
Public Const TCP_RECIPE_RECPUSED$ = "RUSE"      ' 現在使用中レシピリクエスト
Public Const TCP_RECIPE_RCPCHANG$ = "RCHG"      ' レシピ更新完了通知(RcpUty->Mon)
                                                '   RCHG,0:更新 1:削除
                                                '   8:モニタ側再読み込み 9:モニタ側データ更新のみ,PPID
Public Const TCP_RECIPE_RCPENCHG$ = "RENC"      ' レシピ削除要求通知(Mon->RcpUty)
                                                '   RENC,0:有効 1:削除,PPID
Public Const TCP_RECIPE_RCPLDPRO$ = "RPRO"      ' レシピ書き込み要求通知(Mon->RcpUty)
Public Const TCP_RECIPE_RCPLDANS$ = "RANS"      ' レシピ書き込み要求アンサー(RcpUty->Mon)
Public Const TCP_RECIPE_SUBRCPCH$ = "SRCH"      ' サブレシピプログラム変更通知
Public Const TCP_RECIPE_QDRCHANG$ = "QCHG"      ' STEP-QDRプログラム変更通知
Public Const TCP_RECIPE_QDRLOTIN$ = "QCON"      ' STEP-QDR Bathロット搬入通知
Public Const TCP_RECIPE_DRPSDREQ$ = "FSDR"      ' Dry Program(FRD)プログラム報告要求
Public Const TCP_RECIPE_DRPCHANG$ = "FCHG"      ' Dry Program(FRD)プログラム変更通知
Public Const TCP_RECIPE_FRMSTATS$ = "RFRM"      ' レシピユーティリティフォーム状態通知
Public Const TCP_RECIPE_FRMENABL$ = "RENA"      ' レシピユーティリティフォーム表示要求
Public Const TCP_RECIPE_ACUNTREQ$ = "ACRQ"      ' 保存コマンド時認証要求リクエスト(FunctionAccountEnable有効時)
Public Const TCP_RECIPE_ACUNTANS$ = "ACAN"      ' 保存コマンド時認証要求アンサー

' Screen Saver
Public Const TCP_SCRSAV_INITTED$ = "INIT"       ' Screen Saver 初期化完了報告
Public Const TCP_SCRSAV_SREFRESH$ = "RFRH"      ' Screen Saver Refresh

' Graph Monitor
Public Const TCP_GRAPH_INITTED$ = "INIT"        ' Graph Monitor 初期化
                                                ' 方向：GMon -> Monitor
                                                ' このｺﾏﾝﾄﾞをGMon -> Monitorへ送る事で、Monitorより
                                                ' ﾌｫｰﾏｯﾄ設定ｺﾏﾝﾄﾞとLOTID設定ｺﾏﾝﾄﾞが降りてくる。
                                                '
Public Const TCP_GRAPH_ACTIVATE$ = "ACTV"       ' Graph Active 要求
Public Const TCP_GRAPH_SET_FORMAT$ = "SFRM"     ' ﾌｫｰﾏｯﾄ設定ｺﾏﾝﾄﾞ
                                                ' 方向：GMon -> Monitor
Public Const TCP_GRAPH_REQUEST_FORMAT$ = "RFRM" ' ﾌｫｰﾏｯﾄ要求ｺﾏﾝﾄﾞ
                                                ' 方向：GMon -> Monitor
Public Const TCP_GRAPH_ANSWAR_FORMAT$ = "AFRM"  ' ﾌｫｰﾏｯﾄ要求ｺﾏﾝﾄﾞ返答
                                                ' 方向：Monitor -> GMon

Public Const TCP_GRAPH_REPORT_LOTIN$ = "LOTI"   ' LOT-ID設定ｺﾏﾝﾄﾞ
                                                ' 方向：Monitor -> GMon
Public Const TCP_GRAPH_REPORT_LOTOUT$ = "LOTO"  ' LOT-ID設定ｺﾏﾝﾄﾞ
                                                ' 方向：Monitor -> GMon
Public Const TCP_GRAPH_REQUEST_LOTINFO$ = "RLOT" ' LOT-ID要求ｺﾏﾝﾄﾞ
                                                ' 方向：GMon -> Monitor
Public Const TCP_GRAPH_ANSWAR_LOTIN$ = "ALOT"   ' LOT-ID要求ｺﾏﾝﾄﾞ返答
                                                ' 方向：Monitor -> GMon

Public Const TCP_GRAPH_SET_REX$ = "SREX"        ' Rexﾃﾞｰﾀ設定ｺﾏﾝﾄﾞ
                                                ' 方向：Monitor -> GMon
'----------------------------------------------------------------

' Pipeline Monitor
Public Const TCP_PIPE_ISACTIVE$ = "ISAC"        ' アクティブ確認
Public Const TCP_PIPE_COMMEXEC$ = "CMDE"        ' コマンド実行リクエスト
Public Const TCP_PIPE_COMMRSET$ = "RSET"        ' パラメータ処理リセット
Public Const TCP_PIPE_COMMANSW$ = "CANS"        ' コマンドアンサー
Public Const TCP_PIPE_FRMSTATS$ = "RFRM"        ' パイプラインフォーム状態通知
'----------------------------------------------------------------

' Scheduler2
Public Const TCP_SCH2_DATASEND$ = "ISAC"        ' スケジュールデータ送信
' --- Ins. 2005-12-17 K.Nishino --- ENDPRIDICT
Public Const TCP_SCH2_PREDTREQ$ = "SPRR"        ' 処理終了予測時間送信
Public Const TCP_SCH2_PREDTACK$ = "SPRA"        ' 処理終了予測時間送信
' ---
'----------------------------------------------------------------

' DTC021 Controller
Public Const TCP_DT021_MESSAGE$ = "MESS"        ' DT021メッセージ送信
'----------------------------------------------------------------

' BL601 Controller
'
'   モニターからのコマンドに対する応答(共通)
'
Public Const TCP_BARCTRL_COMMAND_ANS        As String = "CANS"      'ANS


'   アプリケーションアクティブ確認
'   モニター -> バーコード
'
'   要求 : MOBLISACxx                   (xx = トランザクションＩＤ)
'   応答 : BLMOCANSxx*-93I'm Ready      (xx = トランザクションＩＤ)
'
Public Const TCP_BARCTRL_REQ_ACTIVE         As String = "ISAC"      'REQ

'
'   バーコード読み取り開始要求
'   モニター -> バーコード
'
'   要求 : MOBLRDRQ,xx,yy               (xx = バーコード号機Ｎｏ, yy = トランザクションＩＤ)
'   応答 : BLMORDAS,xx,yy,zz            (xx = バーコード号機Ｎｏ, yy = トランザクションＩＤ,
'                                        zz=リターン値 <ACK:了解 BSY:Busy NAK:エラー>)
'
Public Const TCP_BARCTRL_REQ_BARREAD        As String = "RDRQ"      'REQ
Public Const TCP_BARCTRL_ANS_BARREAD        As String = "RDAS"      'ANS

'
'   バーコード読み取り結果送信
'   バーコード -> モニター
'
'   要求 : BLMODTSD,xx,yy,ddd...        (xx = バーコード号機Ｎｏ, yy = トランザクションＩＤ,
'                                        ddd... = 読み取りデータ)
'   応答 : MOBLDTAS,xx,yy,zzz           (xx = バーコード号機Ｎｏ, yy = トランザクションＩＤ,
'                                        zzz= リターン値 <ACK:了解 NAK:エラー>)
'
Public Const TCP_BARCTRL_REQ_SENDBARDATA    As String = "DTSD"      'REQ
Public Const TCP_BARCTRL_ANS_SENDBARDATA    As String = "DTAS"      'ANS

'
'   バーコードリーダーリセット（読み込み命令クリア)
'   モニター -> バーコード
'
'   要求 : MOBLRRST,xx                  (xx = バーコード号機Ｎｏ)
'   応答 : BLMOARST,xx,zz               (xx = バーコード号機Ｎｏ,
'                                       zzz = リターン値 <ACK:了解 NAK:エラー>
'
Public Const TCP_BARCTRL_REQ_BARRESET       As String = "RRST"      'REQ
Public Const TCP_BARCTRL_ANS_BARRESET       As String = "ARST"      'ANS
'----------------------------------------------------------------

' RFID Controller
'----------------------------------------------------------------
'
'   外部アプリ終了リクエスト
'   モニター -> RFID
'
'   要求 : MORFEXIT
'
Public Const TCP_RFIDCTRL_REQ_EXIT          As String = "EXIT"

'
'   アプリケーションアクティブ確認
'   モニター -> RFID
'
'   要求 : MORFISAC,xx                      (xx = バーコード号機Ｎｏ)
'   応答 : RFMOCANS,xx                      (xx = リターン値 <0:English 1:Japanese>
'
Public Const TCP_RFIDCTRL_REQ_ISACTIVE      As String = "ISAC"
Public Const TCP_RFIDCTRL_ANS_ISACTIVE      As String = "CANS"

'
'   NOTEPAD読み取り
'   モニター -> RFID
'
'   要求 : MORFRRDR,xx,yy,zz,ww             (xx = トランザクションID, yy = Ch No
'                                            zz = DataSeg, ww = Data Length)
'   応答 : RFMOARDR,xx,yy,zzz               (xx = トランザクションID, yy = ChNo
'                                            zzz = リターン値)
'
Public Const TCP_RFIDCTRL_REQ_NOTEREAD      As String = "RRDR"
Public Const TCP_RFIDCTRL_ANS_NOTEREAD      As String = "ARDR"

'
'   NOTEPAD読み取り結果
'   RFID -> モニター
'
'   要求 : RFMORRDA,xx,yy,zz,dd             (xx = トランザクションID, yy = Ch No
'                                            zz = SSACK, dd = Data )
'   応答 : MORFARDA,xx,yy,zzz               (xx = トランザクションID, yy = ChNo
'                                            zzz = リターン値)
'
Public Const TCP_RFIDCTRL_REQ_NOTERANS      As String = "RRDA"
Public Const TCP_RFIDCTRL_ANS_NOTERANS      As String = "ARDA"

'
'   NOTEPAD書き込み
'   モニター -> RFID
'
'   要求 : MORFRWDR,xx,yy,zz,ww,dd...       (xx = トランザクションID, yy = Ch No
'                                            zz = DataSeg, ww = Data Length, dd = Data)
'   応答 : RFMOAWDR,xx,yy,zzz               (xx = トランザクションID, yy = ChNo
'                                            zzz = リターン値)
'
Public Const TCP_RFIDCTRL_REQ_NOTEWRITE     As String = "RWDR"
Public Const TCP_RFIDCTRL_ANS_NOTEWRITE     As String = "AWDR"

'
'   NOTEPAD書き込み結果
'   RFID -> モニター
'
'   要求 : RFMORWDA,xx,yy,zz,nn,ss          (xx = トランザクションID, yy = Ch No
'                                            zz = SSACK, nn = ｽﾃｰﾀｽ個数, ss =ｽﾃｰﾀｽ )
'   応答 : MORFAWDA,xx,yy,zzz               (xx = トランザクションID, yy = ChNo
'                                            zzz = リターン値)
'
Public Const TCP_RFIDCTRL_REQ_NOTEWANS      As String = "RWDA"
Public Const TCP_RFIDCTRL_ANS_NOTEWANS      As String = "AWDA"

'
'   MID読み取り
'   モニター -> RFID
'
'   要求 : MORFRRMR,xx,yy                   (xx = トランザクションID, yy = Ch No)
'   応答 : RFMOARMR,xx,yy,zzz               (xx = トランザクションID, yy = ChNo
'                                            zzz = リターン値)
'
Public Const TCP_RFIDCTRL_REQ_MIDREAD       As String = "RRMR"
Public Const TCP_RFIDCTRL_ANS_MIDREAD       As String = "ARMR"

'
'   MID読み取り結果
'   RFID -> モニター
'
'   要求 : RFMORRMA,xx,yy,zz,dd,nn,ss       (xx = トランザクションID, yy = Ch No
'                                            zz = SSACK, dd = Data, nn = ｽﾃｰﾀｽ個数, ss =ｽﾃｰﾀｽ )
'   応答 : MORFARMA,xx,yy,zzz               (xx = トランザクションID, yy = ChNo
'                                            zzz = リターン値)
'
Public Const TCP_RFIDCTRL_REQ_MIDRANS       As String = "RRMA"
Public Const TCP_RFIDCTRL_ANS_MIDRANS       As String = "ARMA"

'
'   MID書き込み
'   モニター -> RFID
'
'   要求 : MORFRWMR,xx,yy,dd...             (xx = トランザクションID, yy = Ch No, dd = Data)
'   応答 : RFMOAWMR,xx,yy,zzz               (xx = トランザクションID, yy = ChNo
'                                            zzz = リターン値)
'
Public Const TCP_RFIDCTRL_REQ_MIDWRITE  As String = "RWMR"
Public Const TCP_RFIDCTRL_ANS_MIDWRITE  As String = "AWMR"

'
'   MID書き込み結果
'   RFID -> モニター
'
'   要求 : RFMORWMA,xx,yy,zz,nn,ss          (xx = トランザクションID, yy = Ch No
'                                            zz = SSACK, nn = ｽﾃｰﾀｽ個数, ss =ｽﾃｰﾀｽ )
'   応答 : MORFAWMA,xx,yy,zzz               (xx = トランザクションID, yy = ChNo
'                                            zzz = リターン値)
'
Public Const TCP_RFIDCTRL_REQ_MIDWANS   As String = "RWMA"
Public Const TCP_RFIDCTRL_ANS_MIDWANS   As String = "AWMA"

' Smart TAG
'----------------------------------------------------------------
'
'   外部アプリ終了リクエスト
'   モニター -> SmartTag
'
'   要求 : MORFEXIT
'
Public Const TCP_SMTTAGCTRL_REQ_EXIT      As String = "EXIT"

'
'   アプリケーションアクティブ確認
'   モニター -> SmartTag
'
'   要求 : MORFISAC,xx                      (xx = バーコード号機Ｎｏ)
'   応答 : RFMOCANS,xx                      (xx = リターン値 <0:English 1:Japanese>
'
Public Const TCP_SMTTAGCTRL_REQ_ISACTIVE  As String = "ISAC"
Public Const TCP_SMTTAGCTRL_ANS_ISACTIVE  As String = "CANS"

'
'   NOTEPAD読み取り
'   モニター -> SmartTag
'
'   要求 : MORFRRDR,xx,yy,zz,ww             (xx = トランザクションID, yy = Ch No
'                                            zz = DataSeg, ww = Data Length)
'   応答 : RFMOARDR,xx,yy,zzz               (xx = トランザクションID, yy = ChNo
'                                            zzz = リターン値)
'
Public Const TCP_SMTTAGCTRL_REQ_NOTEREAD  As String = "RRDR"
Public Const TCP_SMTTAGCTRL_ANS_NOTEREAD  As String = "ARDR"

'
'   NOTEPAD読み取り結果
'   SmartTag -> モニター
'
'   要求 : RFMORRDA,xx,yy,zz,dd             (xx = トランザクションID, yy = Ch No
'                                            zz = SSACK, dd = Data )
'   応答 : MORFARDA,xx,yy,zzz               (xx = トランザクションID, yy = ChNo
'                                            zzz = リターン値)
'
Public Const TCP_SMTTAGCTRL_REQ_NOTERANS  As String = "RRDA"
Public Const TCP_SMTTAGCTRL_ANS_NOTERANS  As String = "ARDA"

'
'   NOTEPAD書き込み
'   モニター -> SmartTag
'
'   要求 : MORFRWDR,xx,yy,zz,ww,dd...       (xx = トランザクションID, yy = Ch No
'                                            zz = DataSeg, ww = Data Length, dd = Data)
'   応答 : RFMOAWDR,xx,yy,zzz               (xx = トランザクションID, yy = ChNo
'                                            zzz = リターン値)
'
Public Const TCP_SMTTAGCTRL_REQ_NOTEWRITE As String = "RWDR"
Public Const TCP_SMTTAGCTRL_ANS_NOTEWRITE As String = "AWDR"

'
'   NOTEPAD書き込み結果
'   SmartTag -> モニター
'
'   要求 : RFMORWDA,xx,yy,zz,nn,ss          (xx = トランザクションID, yy = Ch No
'                                            zz = SSACK, nn = ｽﾃｰﾀｽ個数, ss =ｽﾃｰﾀｽ )
'   応答 : MORFAWDA,xx,yy,zzz               (xx = トランザクションID, yy = ChNo
'                                            zzz = リターン値)
'
Public Const TCP_SMTTAGCTRL_REQ_NOTEWANS  As String = "RWDA"
Public Const TCP_SMTTAGCTRL_ANS_NOTEWANS  As String = "AWDA"

'
'   MID読み取り
'   モニター -> SmartTag
'
'   要求 : MORFRRMR,xx,yy                   (xx = トランザクションID, yy = Ch No)
'   応答 : RFMOARMR,xx,yy,zzz               (xx = トランザクションID, yy = ChNo
'                                            zzz = リターン値)
'
Public Const TCP_SMTTAGCTRL_REQ_MIDREAD   As String = "RRMR"
Public Const TCP_SMTTAGCTRL_ANS_MIDREAD   As String = "ARMR"

'
'   MID読み取り結果
'   SmartTag -> モニター
'
'   要求 : RFMORRMA,xx,yy,zz,dd,nn,ss       (xx = トランザクションID, yy = Ch No
'                                            zz = SSACK, dd = Data, nn = ｽﾃｰﾀｽ個数, ss =ｽﾃｰﾀｽ )
'   応答 : MORFARMA,xx,yy,zzz               (xx = トランザクションID, yy = ChNo
'                                            zzz = リターン値)
'
Public Const TCP_SMTTAGCTRL_REQ_MIDRANS   As String = "RRMA"
Public Const TCP_SMTTAGCTRL_ANS_MIDRANS   As String = "ARMA"

'
'   MID書き込み
'   モニター -> SmartTag
'
'   要求 : MORFRWMR,xx,yy,dd...             (xx = トランザクションID, yy = Ch No, dd = Data)
'   応答 : RFMOAWMR,xx,yy,zzz               (xx = トランザクションID, yy = ChNo
'                                            zzz = リターン値)
'
Public Const TCP_SMTTAGCTRL_REQ_MIDWRITE  As String = "RWMR"
Public Const TCP_SMTTAGCTRL_ANS_MIDWRITE  As String = "AWMR"

'
'   MID書き込み結果
'   SmartTag -> モニター
'
'   要求 : RFMORWMA,xx,yy,zz,nn,ss          (xx = トランザクションID, yy = Ch No
'                                            zz = SSACK, nn = ｽﾃｰﾀｽ個数, ss =ｽﾃｰﾀｽ )
'   応答 : MORFAWMA,xx,yy,zzz               (xx = トランザクションID, yy = ChNo
'                                            zzz = リターン値)
'
Public Const TCP_SMTTAGCTRL_REQ_MIDWANS   As String = "RWMA"
Public Const TCP_SMTTAGCTRL_ANS_MIDWANS   As String = "AWMA"
Public Const TCP_STAG_COMMAND_ANS       As String = "CANS"      'ANS

'   アプリケーションアクティブ確認
'   モニター -> SmartTag
'
'   要求 : MOTAISACxx                   (xx = トランザクションＩＤ)
'   応答 : TAMOCANSxx*-93I'm Ready      (xx = トランザクションＩＤ)
Public Const TCP_STAG_REQ_ACTIVE        As String = "ISAC"      'REQ

'--------------------------------------
'
'   NOTEPAD Read
'
'--------------------------------------

'   NOTEPAD 読込みリクエスト(S18F5)
'   モニター -> SMART-Tag
'
'   要求 : MOTARRDR,xx,yy,zz,ww         (xx = トランザクションID),(yy = Ch),(zz = Data Seg),(ww = Data Length)
'   応答 : TAMOARDR,xx,yy,zzz           (xx = トランザクションID),(yy = Ch),(zzz= リターン値 <ACK>=了解 <NAK>エラー)
Public Const TCP_STAG_REQ_RDR           As String = "RRDR"      'REQ
Public Const TCP_STAG_ANS_RDR           As String = "ARDR"      'ANS

'   NOTEPAD 読込み結果送信(S18F6)
'   SMART-Tag -> モニター
'
'   要求 : TAMORRDA,xx,yy,zz,w..        (xx = トランザクションID),(yy = Ch),(zz = SSACK),(w..= 読み取りデータ)
'   応答 : MOTAARDA,xx,yy,zz,ww         (xx = トランザクションID),(yy = Ch),(zzz= リターン値 <ACK>=了解 <NAK>エラー)
Public Const TCP_STAG_REQ_RDA           As String = "RRDA"      'REQ
Public Const TCP_STAG_ANS_RDA           As String = "ARDA"      'ANS

'--------------------------------------
'
'   NOTEPAD Write
'
'--------------------------------------

'   NOTEPAD 書込みリクエスト(S18F7)
'   モニター -> SMART-Tag
'
'   要求 : MOTARWDR,xx,yy,zz,ww,dd..    (xx = トランザクションID),(yy = Ch),(zz = Data Seg),(ww = Data Length),(dd..=Data)
'   応答 : TAMOAWDR,xx,yy,zzz           (xx = トランザクションID),(yy = Ch),(zzz= リターン値 <ACK>=了解 <NAK>エラー)
Public Const TCP_STAG_REQ_WDR           As String = "RWDR"      'REQ
Public Const TCP_STAG_ANS_WDR           As String = "AWDR"      'ANS

'   NOTEPAD 書込み結果送信(S18F8)
'   SMART-Tag -> モニター
'
'   要求 : TAMORWDA,xx,yy,zz,w..        (xx = トランザクションID),(yy = Ch),(zz = SSACK),(w..= 読み取りデータ)
'   応答 : MOTAAWDA,xx,yy,zz,ww         (xx = トランザクションID),(yy = Ch),(zzz= リターン値 <ACK>=了解 <NAK>エラー)
'
Public Const TCP_STAG_REQ_WDA           As String = "RWDA"      'REQ
Public Const TCP_STAG_ANS_WDA           As String = "AWDA"      'ANS

'--------------------------------------
'
'   MID Read
'
'--------------------------------------

'   MID 読込みリクエスト(S18F5)
'   モニター -> SMART-Tag
'
'   要求 : MOTARRDR,xx,yy,zz,ww         (xx = トランザクションID),(yy = Ch),(zz = Data Seg),(ww = Data Length)
'   応答 : TAMOARDR,xx,yy,zzz           (xx = トランザクションID),(yy = Ch),(zzz= リターン値 <ACK>=了解 <NAK>エラー)
Public Const TCP_STAG_REQ_RMR           As String = "RRMR"      'REQ
Public Const TCP_STAG_ANS_RMR           As String = "ARMR"      'ANS

'   MID 読込み結果送信(S18F6)
'   SMART-Tag -> モニター
'
'   要求 : TAMORRDA,xx,yy,zz,w..        (xx = トランザクションID),(yy = Ch),(zz = SSACK),(w..= 読み取りデータ)
'   応答 : MOTAARDA,xx,yy,zz,ww         (xx = トランザクションID),(yy = Ch),(zzz= リターン値 <ACK>=了解 <NAK>エラー)
Public Const TCP_STAG_REQ_RMA           As String = "RRMA"      'REQ
Public Const TCP_STAG_ANS_RMA           As String = "ARMA"      'ANS

'--------------------------------------
'
'   MID Write
'
'--------------------------------------

'   MID 書込みリクエスト(S18F7)
'   モニター -> SMART-Tag
'
'   要求 : MOTARWDR,xx,yy,zz,ww,dd..    (xx = トランザクションID),(yy = Ch),(zz = Data Seg),(ww = Data Length),(dd..=Data)
'   応答 : TAMOAWDR,xx,yy,zzz           (xx = トランザクションID),(yy = Ch),(zzz= リターン値 <ACK>=了解 <NAK>エラー)
Public Const TCP_STAG_REQ_WMR           As String = "RWMR"      'REQ
Public Const TCP_STAG_ANS_WMR           As String = "AWMR"      'ANS

'   MID 書込み結果送信(S18F8)
'   SMART-Tag -> モニター
'
'   要求 : TAMORWDA,xx,yy,zz,w..        (xx = トランザクションID),(yy = Ch),(zz = SSACK),(w..= 読み取りデータ)
'   応答 : MOTAAWDA,xx,yy,zz,ww         (xx = トランザクションID),(yy = Ch),(zzz= リターン値 <ACK>=了解 <NAK>エラー)
'
Public Const TCP_STAG_REQ_WMA           As String = "RWMA"      'REQ
Public Const TCP_STAG_ANS_WMA           As String = "AWMA"      'ANS

' Smif 300FL
'----------------------------------------------------------------
'   アプリケーションアクティブ確認
'   モニター -> SMIF300FL
'
'   要求 : MOBLISACxx                   (xx = トランザクションＩＤ)
'   応答 : BLMOCANSxx*-93I'm Ready      (xx = トランザクションＩＤ)
'
Public Const TCP_SMIF_REQ_ACTIVE        As String = "ISAC"      'REQ

Public Const TCP_SMIF_COMMAND_ANS       As String = "CANS"      'ANS
'
'   ウエハーマッピング画面表示要求
'   モニター -> FrontLoad
'
'   要求:
'   応答:
'
'
Public Const TCP_SMIF_REQ_SHOW_WAFERMAP     As String = "RSWM"   'REQ
Public Const TCP_SMIF_ANS_SHOW_WAFERMAP     As String = "ASWM"   'ANS
'
'   メンテナンス用マニュアル操作画面表示要求
'   モニター -> FrontLoad
'
'   要求:
'   応答:
'
Public Const TCP_SMIF_REQ_EXEC_MAINTEMODE   As String = "RSMT"   'REQ
Public Const TCP_SMIF_ANS_EXEC_MAINTEMODE   As String = "ASMT"   'ANS

'
'   オープナーユーティリティアラーム報告
'   モニター -> SmartSelop
'   ユーティリティから報告のみ(ANS)
'
'   要求:
'   応答:ASAS,00(予備),Message
'
Public Const TCP_SMIF_REQ_ALARM_SEND   As String = "RSAS"   'REQ
Public Const TCP_SMIF_ANS_ALARM_SEND   As String = "ASAS"   'ANS

'   オープナーユーティリティイベント報告
'   モニター -> SmartSelop
'   ユーティリティから報告のみ(ANS)
'
'   要求:
'   応答:ASES,00(Step),Message               ' Step 00: 待機中
'                                           '      01: 開始報告
'                                           '      02: 正常終了報告
'                                           '      03:
'                                           '      04: 異常終了報告
'                                           '        :
'                                           '      15: 動作拒否報告
'
Public Const TCP_SMIF_REQ_EVENTS_SEND   As String = "RSES"   'REQ
Public Const TCP_SMIF_ANS_EVENTS_SEND   As String = "ASES"   'ANS

'
'   オープナーユーティリティステータス報告
'   モニター -> SmartSelop
'
'   要求:
'   応答:
'
'
Public Const TCP_SMIF_REQ_STATUS_SEND   As String = "RSSS"   'REQ
Public Const TCP_SMIF_ANS_STATUS_SEND   As String = "ASSS"   'ANS
'

' --- Ins. 2006-03-16 K.Nishino ---
'   アプリケーションアクティブ確認
'   モニター -> KeyBoard
'
'   要求 : MOBLISACxx                   (xx = トランザクションＩＤ)
'   応答 : BLMOCANSxx*-93I'm Ready      (xx = トランザクションＩＤ)
'
Public Const TCP_KEYB_REQ_ACTIVE        As String = "KARQ"      'REQ
Public Const TCP_KEYB_ANS_ACTIVE        As String = "KAAS"      'ANS
'
Public Const TCP_KEYB_COMMEXEC_REQ      As String = "CMRQ"          ' コマンド実行リクエスト
Public Const TCP_KEYB_COMMEXEC_ANS      As String = "CMAS"          ' コマンド実行ANS

'   キーボードテンキー画面表示要求
'   モニター -> FrontLoad
Public Const TCP_KEYB_REQ_SHOW_TENKB    As String = "RSKT"      'REQ SHOW
Public Const TCP_KEYB_REQ_HIDE_TENKB    As String = "RHKT"      'REQ HIDE
'   キーボードKB画面表示要求
'   モニター -> FrontLoad
Public Const TCP_KEYB_REQ_SHOW_KEYKB    As String = "RSKB"      'REQ SHOW
Public Const TCP_KEYB_REQ_HIDE_KEYKB    As String = "RHKB"      'REQ HIDE
'----------------------------------------------------------------
' ---

' --- Ins. 2006-07-07 K.nishino ---
' DBユーティリティフォーム初期位置指定
Public Const TCP_DBUT_REQ_SHOW_INIT     As String = "DBRI"      'REQ INIT SHOW
Public Const TCP_DBUT_ANS_SHOW_INIT     As String = "DBAI"      'ANS INIT SHOW

Public Const TCP_DBUT_REQ_ACTIVE        As String = "DBRQ"      'REQ
Public Const TCP_DBUT_ANS_ACTIVE        As String = "DBAS"      'ANS
'----------------------------------------------------------------
' ---

