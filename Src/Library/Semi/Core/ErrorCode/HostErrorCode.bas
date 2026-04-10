Attribute VB_Name = "HostErrorCode"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：HostErrorCodeﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：HostErrorCode.bas
' ﾌｧｲﾙの説明：ｴﾗｰｺｰﾄﾞに関するﾓｼﾞｭｰﾙ
'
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
' 関数名：Get_HostErrCodeToText
' 機  能：エラー識別コードからメッセージテキスト(50文字)を取得する
' 引  数：なし
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function Get_HostErrCodeToText(ByVal ErrCode As Integer) As String
    Dim strWork         As String
    
    '                    12345678901234567890123456789012345678901234567890
    Select Case ErrCode%
    Case 0:  strWork$ = "No Error."                                         '  0:エラー無し
    Case 1:  strWork$ = "Object uncertain in object specifier."             '  1;オブジェクト指定子中のオブジェクト不明
    Case 2:  strWork$ = "Target object type uncertain."                     '  2:ターゲットオブジェクトタイプ不明
    Case 3:  strWork$ = "Object instance uncertain."                        '  3:オブジェクトインスタンス不明
    Case 4:  strWork$ = "Attribute Name uncertain."                         '  4:属性名称不明
    Case 5:  strWork$ = "Read Only attribute, Access refusal."              '  5:リードオンリー属性 , アクセス拒否
    Case 6:  strWork$ = "Object type uncertain."                            '  6:オブジェクトタイプ不明
    Case 7:  strWork$ = "An invalid attribute value."                       '  7:無効属性値
    Case 8:  strWork$ = "Syntax error."                                     '  8:シンタックスエラー
    Case 9:  strWork$ = "Vertification error."                              '  9:検証エラー
    Case 10: strWork$ = "Validity error."                                   ' 10:妥当性エラー
    Case 11: strWork$ = "Object specifier busy."                            ' 11:オブジェクト指定子が使用中
    Case 12: strWork$ = "The parameter is not correctly specified."         ' 12:パラメータが正しく指定されていない
    Case 13: strWork$ = "Insufficient parameters specified."                ' 13:指定すべきパラメータが全て指定されていない
    Case 14: strWork$ = "The required option is not supported."             ' 14:要求されたオプションはサポートされていない
    Case 15: strWork$ = "Busy."                                             ' 15:使用中
'    Case 16: strWork$ = "Processing is not prepared."                       ' 16:処理の準備ができていない
    Case 16: strWork$ = "Not available for processing."                       ' 16:処理の準備ができていない
    Case 17: strWork$ = "Present state,invalid command."                    ' 17:現行の状態に無効なコマンド
    Case 18: strWork$ = "No changed matterial."                             ' 18:変更された材料なし
    Case 19: strWork$ = "Material was processed partially."                 ' 19:材料は部分的に処理された
    Case 20: strWork$ = "All material was processed."                       ' 20:材料はすべて処理された
    Case 21: strWork$ = "Error relevant to specification of a recipe."      ' 21:レシピの指定に関連するエラー
    Case 22: strWork$ = "Faild, under processing."                          ' 22:処理中に失敗
    Case 23: strWork$ = "Faild, not under processing."                      ' 23:処理中でない時に失敗
    Case 24: strWork$ = "Failure by the shortage of material."              ' 24:材料不足による失敗
    Case 25: strWork$ = "Abort of a job."                                   ' 25:ジョブの中断
    Case 26: strWork$ = "Stop of a job."                                    ' 26:ジョブの停止
    Case 27: strWork$ = "Cancellation of a job."                            ' 27:ジョブの取消し
    Case 28: strWork$ = "The selected recipe cannot be changed."            ' 28:選択されたレシピは変更できない
    Case 29: strWork$ = "Undefined event."                                  ' 29:未定義イベント
    Case 30: strWork$ = "Duplication of recordID."                          ' 30:レポートIDの重複
    Case 31: strWork$ = "Undefined data report."                            ' 31:未定義データレポート
    Case 32: strWork$ = "The data report is not linked."                    ' 32:データレポートがリンクされていない
    Case 33: strWork$ = "Undefined trace report."                           ' 33:未定義トレースレポート
    Case 34: strWork$ = "Duplication of traceID."                           ' 34:トレースIDの重複
    Case 35: strWork$ = "There are too many data reports."                  ' 35:データレポートが多過ぎる
    Case 36: strWork$ = "A sample term is range outside."                   ' 36:サンプル期間が範囲外
    Case 37: strWork$ = "Group size is too large."                          ' 37:グループサイズが大き過ぎる
    Case 38: strWork$ = "Recovery action is invalied now."                  ' 38:回復アクションは現在無効
    Case 39: strWork$ = "Demand recovery is not performed."                 ' 39:要求した回復の実行を妨げる別の回復が現在実行中
    Case 40: strWork$ = "There is no active recovery action."               ' 40:アクティブな回復アクションなし
    Case 41: strWork$ = "Failure of exception recovery."                    ' 41:例外回復の失敗
    Case 42: strWork$ = "Abort of exception recovery."                      ' 42:例外回復の中断
    Case 43: strWork$ = "Invalidity factor."                                ' 43:無効表要素
    Case 44: strWork$ = "Undefined factor."                                 ' 44:未定義表要素
    Case 45: strWork$ = "A set up beforehand cannot be deleted."            ' 45:前もって設定済のものは削除できない
    Case 46: strWork$ = "Invalidity token."                                 ' 46:無効トークン
    Case 47: strWork$ = "Invalidity parameter."                             ' 47:無効パラメータ
    Case 48: strWork$ = "Load port dose not exist."                         ' 48:ロードポートは存在しない
    Case 49: strWork$ = "Load port already in use."                         ' 49:ロードポートは既に使用されている
    Case 50: strWork$ = "Unknown carrier."                                  ' 50:キャリア不明
    Case 64: strWork$ = "Peeling tape empty."                               ' 64:ｭ^ｭｸｭ箝nｨD｡Atapeｪﾅ
    Case Else: strWork$ = "Reserve"                                         ' 51以上:保留
    End Select

    Get_HostErrCodeToText = Trim$(strWork$)
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetErrCode
' 機  能：エラーコードをSringListへ格納する
' 引  数：Integer         : ｴﾗｰｺｰﾄﾞ
' 　　　：StringListClass : ｴﾗｰｺｰﾄﾞﾘｽﾄ
' 戻り値：Long : 結果 成功時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetErrCode(ByVal intErrCode As Integer, ByRef pErrCode As StringListClass)
    Dim strErrCode      As String

    strErrCode$ = CStr(intErrCode%)
    If pErrCode.SearchStrings(strErrCode$) < 0 Then
        Call pErrCode.Add(strErrCode$)
    End If

End Sub
