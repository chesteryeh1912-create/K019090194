Attribute VB_Name = "modDefHsmsMessageDefine"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
'  ﾓｼﾞｭｰﾙ名称：HSMS型ﾒｯｾｰｼﾞﾓｼﾞｭｰﾙ用 定義ﾍｯﾀﾞ
'  ﾌｧｲﾙ正式名：DEF_HsmsMessageDefine.bas
'  ﾌｧｲﾙの説明：HsmsMessageﾓｼﾞｭｰﾙ用の定義をまとめたﾍｯﾀﾞ
'                       FirstRev. 2006/04/25 前面改修
'                       Rev 00    2006/04/30 2ndﾘﾘｰｽ HsmsMessageDLL Ver 1.10 対応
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

'  #####                    ##### '
'  ##### 外部提供用ﾌﾟﾛﾄﾀｲﾌﾟ ##### '
'  #####                    ##### '



' ---------------------------------------------------------------------------
'  定数
' ---------------------------------------------------------------------------

' ｽﾄﾗｸﾁｬﾃｷｽﾄ分解ﾊﾟﾗﾒｰﾀ種別指定の番号
Public Const DEF_HMI_PARAM_MSG_MODE             As Long = 0    ' ﾒｯｾｰｼﾞの処理ﾓｰﾄﾞ
Public Const DEF_HMI_PARAM_MSG_LINEDELIMITER    As Long = 1    ' ﾘｽﾄ行のﾃﾞﾘﾐﾀ文字
Public Const DEF_HMI_PARAM_MSGITEM_HEAD         As Long = 2    ' ﾍｯﾀﾞのみの場合のﾘｽﾄ化文字列
Public Const DEF_HMI_PARAM_MSGITEM_LIST         As Long = 3    ' ﾘｽﾄｱｲﾃﾑのﾘｽﾄ化文字列
Public Const DEF_HMI_PARAM_MSGITEM_BINARY       As Long = 4    ' 2進ｱｲﾃﾑのﾘｽﾄ化文字列
Public Const DEF_HMI_PARAM_MSGITEM_BOOL         As Long = 5    ' 真理値ｱｲﾃﾑのﾘｽﾄ化文字列
Public Const DEF_HMI_PARAM_MSGITEM_ASCII        As Long = 6    ' ｱｽｷｰｱｲﾃﾑのﾘｽﾄ化文字列
Public Const DEF_HMI_PARAM_MSGITEM_JIS          As Long = 7    ' JIS-8ｱｲﾃﾑのﾘｽﾄ化文字列
Public Const DEF_HMI_PARAM_MSGITEM_CHAR         As Long = 8    ' 2ﾊﾞｲﾄｷｬﾗｱｲﾃﾑのﾘｽﾄ化文字列
Public Const DEF_HMI_PARAM_MSGITEM_SINT1        As Long = 9    ' 1ﾊﾞｲﾄ整数(符号付き)ｱｲﾃﾑのﾘｽﾄ化文字列
Public Const DEF_HMI_PARAM_MSGITEM_SINT2        As Long = 10   ' 2ﾊﾞｲﾄ整数(符号付き)ｱｲﾃﾑのﾘｽﾄ化文字列
Public Const DEF_HMI_PARAM_MSGITEM_SINT4        As Long = 11   ' 4ﾊﾞｲﾄ整数(符号付き)ｱｲﾃﾑのﾘｽﾄ化文字列
Public Const DEF_HMI_PARAM_MSGITEM_SINT8        As Long = 12   ' 8ﾊﾞｲﾄ整数(符号付き)ｱｲﾃﾑのﾘｽﾄ化文字列
Public Const DEF_HMI_PARAM_MSGITEM_FLOAT4       As Long = 13   ' 4ﾊﾞｲﾄ浮動小数点ｱｲﾃﾑのﾘｽﾄ化文字列
Public Const DEF_HMI_PARAM_MSGITEM_FLOAT8       As Long = 14   ' 8ﾊﾞｲﾄ浮動小数点ｱｲﾃﾑのﾘｽﾄ化文字列
Public Const DEF_HMI_PARAM_MSGITEM_USINT1       As Long = 15   ' 1ﾊﾞｲﾄ整数(符号無し)ｱｲﾃﾑのﾘｽﾄ化文字列
Public Const DEF_HMI_PARAM_MSGITEM_USINT2       As Long = 16   ' 2ﾊﾞｲﾄ整数(符号無し)ｱｲﾃﾑのﾘｽﾄ化文字列
Public Const DEF_HMI_PARAM_MSGITEM_USINT4       As Long = 17   ' 4ﾊﾞｲﾄ整数(符号無し)ｱｲﾃﾑのﾘｽﾄ化文字列
Public Const DEF_HMI_PARAM_MSGITEM_USINT8       As Long = 18   ' 8ﾊﾞｲﾄ整数(符号無し)ｱｲﾃﾑのﾘｽﾄ化文字列


'  結果ｺｰﾄﾞ
Public Const DEF_HMI_RESULT_SUCCESS             As Long = &H0           ' 正常
Public Const DEF_HMI_RESULT_ILLEGAL_CALL        As Long = &H1           ' 機能利用ﾀｲﾐﾝｸﾞ不正
Public Const DEF_HMI_RESULT_NESTLEVELOVER       As Long = &H2           ' DF文字のﾈｽﾃｨﾝｸﾞﾚﾍﾞﾙが深すぎる
Public Const DEF_HMI_RESULT_BRACKETSORDERNG     As Long = &H3           ' DF文字の括弧の位置が不正
Public Const DEF_HMI_RESULT_BRACKETSCOUNTNG     As Long = &H4           ' DF文字の括弧が対になってない
Public Const DEF_HMI_RESULT_ILLEGALSTRINGBLOCK  As Long = &H5           ' DF文字の不正な語句区間あり
Public Const DEF_HMI_RESULT_STRINGSPACEEXIST    As Long = &H6           ' DF文字の空白が存在
Public Const DEF_HMI_RESULT_NESTLOOPCOUNTNG     As Long = &H7           ' DF文字のﾙｰﾌﾟ回数が不正
Public Const DEF_HMI_RESULT_ITEMTYPE_NG         As Long = &H8           ' ｱｲﾃﾑ形式不正
Public Const DEF_HMI_RESULT_ITEMLENGTH_NG       As Long = &H9           ' ｱｲﾃﾑ長不正
Public Const DEF_HMI_RESULT_ITEMVALUE_NG        As Long = &HA           ' ｱｲﾃﾑ値不正
Public Const DEF_HMI_RESULT_ITEMARRAYARRAY_NG   As Long = &HB           ' ｱｲﾃﾑ配列指定ｴﾗｰ
Public Const DEF_HMI_RESULT_ITEMMEMORY_ENOUGH   As Long = &HC           ' ｱｲﾃﾑ用ﾒﾓﾘｰ不足
Public Const DEF_HMI_RESULT_MSGNOTEXIST         As Long = &HD           ' 指定ﾒｯｾｰｼﾞﾕﾆｯﾄは存在せず
Public Const DEF_HMI_RESULT_BINARYBUFF_ENOUGH   As Long = &HE           ' ﾊﾞｲﾅﾘﾊﾞｯﾌｧ不足
Public Const DEF_HMI_RESULT_MSGHEADNG           As Long = &HF           ' ﾒｯｾｰｼﾞﾍｯﾀﾞ不正
Public Const DEF_HMI_RESULT_ILLEGAL_MSGLENGTH   As Long = &H10          ' ﾒｯｾｰｼﾞﾃﾞｰﾀｻｲｽﾞ不正
Public Const DEF_HMI_RESULT_MSGSTRUCTMEMERR     As Long = &H11          ' ﾒｯｾｰｼﾞｽﾄﾗｸﾁｬ制御ﾒﾓﾘｰ不正(内部の例外)
Public Const DEF_HMI_RESULT_MSGSTRUCTNESTERR    As Long = &H12          ' ﾒｯｾｰｼﾞｽﾄﾗｸﾁｬのﾈｽﾄ構造不正(内部の例外)
Public Const DEF_HMI_RESULT_MSGSTRUCTNOMAKE     As Long = &H13          ' 対象ﾒｯｾｰｼﾞｽﾄﾗｸﾁｬは生成されてない
Public Const DEF_HMI_RESULT_MSGSTRUCTSAVEERR    As Long = &H14          ' 対象ﾒｯｾｰｼﾞｽﾄﾗｸﾁｬの保存失敗
Public Const DEF_HMI_RESULT_OTHER               As Long = &H10000000    ' その他ｴﾗｰ (他のｺｰﾄﾞとORされる事あり)
Public Const DEF_HMI_RESULT_PARAM_ERR           As Long = &H20000000    ' 引数ｴﾗｰ (下位の値に不正な引数の番号がｾｯﾄされる 例:0x20000001 なら1番目の引数NG)

' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
'  列挙値
' ---------------------------------------------------------------------------

'  ｱｲﾃﾑ属性を示す列挙型
Public Enum EN_HMI_SEMIITEM_TYPE
    eHmi_Item_Void = 0          '  型定義されていないｱｲﾃﾑ
    eHmi_Item_List              '  ﾘｽﾄ(要素の長さ)
    eHmi_Item_Binary            '  2進
    eHmi_Item_Bool              '  真理値
    eHmi_Item_Ascii             '  ｱｽｷｰ
    eHmi_Item_Jis               '  JIS-8
    eHmi_Item_Char              '  2ﾊﾞｲﾄｷｬﾗ
    eHmi_Item_SInt8             '  8ﾊﾞｲﾄ整数(符号付き)
    eHmi_Item_SInt1             '  1ﾊﾞｲﾄ整数(符号付き)
    eHmi_Item_SInt2             '  2ﾊﾞｲﾄ整数(符号付き)
    eHmi_Item_SInt4             '  4ﾊﾞｲﾄ整数(符号付き)
    eHmi_Item_Float8            '  8ﾊﾞｲﾄ浮動小数点
    eHmi_Item_Float4            '  4ﾊﾞｲﾄ浮動小数点
    eHmi_Item_USInt8            '  8ﾊﾞｲﾄ整数(符号無し)
    eHmi_Item_USInt1            '  1ﾊﾞｲﾄ整数(符号無し)
    eHmi_Item_USInt2            '  2ﾊﾞｲﾄ整数(符号無し)
    eHmi_Item_USInt4            '  4ﾊﾞｲﾄ整数(符号無し)
End Enum

' ---------------------------------------------------------------------------
' 関数名：pfunCnvHsmsItemCodeToType
' 機  能：DLLから取得したｱｲﾃﾑﾀｲﾌﾟｺｰﾄﾞをｱｲﾃﾑﾀｲﾌﾟ列挙値へ変換する
' 引  数：Long : ｱｲﾃﾑﾀｲﾌﾟｺｰﾄﾞ
' 戻り値：EN_HMI_SEMIITEM_TYPE : ｱｲﾃﾑﾀｲﾌﾟ列挙値
' ---------------------------------------------------------------------------
Public Function pfunCnvHsmsItemCodeToType(lngCode As Long) As EN_HMI_SEMIITEM_TYPE

    Dim enmRet  As EN_HMI_SEMIITEM_TYPE
    
    
    Select Case lngCode
        Case 1:     enmRet = EN_HMI_SEMIITEM_TYPE.eHmi_Item_List              '  ﾘｽﾄ(要素の長さ)
        Case 2:     enmRet = EN_HMI_SEMIITEM_TYPE.eHmi_Item_Binary            '  2進
        Case 3:     enmRet = EN_HMI_SEMIITEM_TYPE.eHmi_Item_Bool              '  真理値
        Case 4:     enmRet = EN_HMI_SEMIITEM_TYPE.eHmi_Item_Ascii             '  ｱｽｷｰ
        Case 5:     enmRet = EN_HMI_SEMIITEM_TYPE.eHmi_Item_Jis               '  JIS-8
        Case 6:     enmRet = EN_HMI_SEMIITEM_TYPE.eHmi_Item_Char              '  2ﾊﾞｲﾄｷｬﾗ
        Case 7:     enmRet = EN_HMI_SEMIITEM_TYPE.eHmi_Item_SInt8             '  8ﾊﾞｲﾄ整数(符号付き)
        Case 8:     enmRet = EN_HMI_SEMIITEM_TYPE.eHmi_Item_SInt1             '  1ﾊﾞｲﾄ整数(符号付き)
        Case 9:     enmRet = EN_HMI_SEMIITEM_TYPE.eHmi_Item_SInt2             '  2ﾊﾞｲﾄ整数(符号付き)
        Case 10:    enmRet = EN_HMI_SEMIITEM_TYPE.eHmi_Item_SInt4             '  4ﾊﾞｲﾄ整数(符号付き)
        Case 11:    enmRet = EN_HMI_SEMIITEM_TYPE.eHmi_Item_Float8            '  8ﾊﾞｲﾄ浮動小数点
        Case 12:    enmRet = EN_HMI_SEMIITEM_TYPE.eHmi_Item_Float4            '  4ﾊﾞｲﾄ浮動小数点
        Case 13:    enmRet = EN_HMI_SEMIITEM_TYPE.eHmi_Item_USInt8            '  8ﾊﾞｲﾄ整数(符号無し)
        Case 14:    enmRet = EN_HMI_SEMIITEM_TYPE.eHmi_Item_USInt1            '  1ﾊﾞｲﾄ整数(符号無し)
        Case 15:    enmRet = EN_HMI_SEMIITEM_TYPE.eHmi_Item_USInt2            '  2ﾊﾞｲﾄ整数(符号無し)
        Case 16:    enmRet = EN_HMI_SEMIITEM_TYPE.eHmi_Item_USInt4            '  4ﾊﾞｲﾄ整数(符号無し)
        Case Else:  enmRet = EN_HMI_SEMIITEM_TYPE.eHmi_Item_Void              '  型定義されていないｱｲﾃﾑ
    End Select
    
    pfunCnvHsmsItemCodeToType = enmRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：pfunCnvHsmsMessageResult
' 機  能：SCTHsmsMsgLibDLL関数からの戻値をﾒｯｾｰｼﾞに変換する
' 引  数：Long   : 関数の戻値
'         Long   : 言語ｺｰﾄﾞ(ｵﾌﾟｼｮﾅﾙ)
' 戻り値：String : ﾒｯｾｰｼﾞ
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function pfunCnvHsmsMessageResult(lngResultCode As Long, Optional lngLanguage As Long = 0) As String

    Dim strRet  As String

    Select Case lngResultCode
        Case DEF_HMI_RESULT_SUCCESS:            strRet = "Success"
        Case DEF_HMI_RESULT_ILLEGAL_CALL:       strRet = "Illegal function call"
        Case DEF_HMI_RESULT_NESTLEVELOVER:      strRet = "DF string nest level over"
        Case DEF_HMI_RESULT_BRACKETSORDERNG:    strRet = "DF string bracket order NG"
        Case DEF_HMI_RESULT_BRACKETSCOUNTNG:    strRet = "DF string bracket count NG"
        Case DEF_HMI_RESULT_ILLEGALSTRINGBLOCK: strRet = "DF string illegal block exist"
        Case DEF_HMI_RESULT_STRINGSPACEEXIST:   strRet = "DF string space exist"
        Case DEF_HMI_RESULT_NESTLOOPCOUNTNG:    strRet = "DF string nest loop count NG"
        Case DEF_HMI_RESULT_ITEMTYPE_NG:        strRet = "Item type NG"
        Case DEF_HMI_RESULT_ITEMLENGTH_NG:      strRet = "Item length NG"
        Case DEF_HMI_RESULT_ITEMVALUE_NG:       strRet = "Item value NG"
        Case DEF_HMI_RESULT_ITEMARRAYARRAY_NG:  strRet = "Item array NG"
        Case DEF_HMI_RESULT_ITEMMEMORY_ENOUGH:  strRet = "Item memory enough"
        Case DEF_HMI_RESULT_MSGNOTEXIST:        strRet = "MbcID not exist"
        Case DEF_HMI_RESULT_BINARYBUFF_ENOUGH:  strRet = "Binary buffer enough"
        Case DEF_HMI_RESULT_MSGHEADNG:          strRet = "Message head NG"
        Case DEF_HMI_RESULT_ILLEGAL_MSGLENGTH:  strRet = "Message length illegal"
        Case DEF_HMI_RESULT_MSGSTRUCTMEMERR:    strRet = "Message text analyze internal error 1"
        Case DEF_HMI_RESULT_MSGSTRUCTNESTERR:   strRet = "Message text analyze internal error 2"
        Case DEF_HMI_RESULT_MSGSTRUCTNOMAKE:    strRet = "Un analyzed message text"
        Case DEF_HMI_RESULT_MSGSTRUCTSAVEERR:   strRet = "Message text file save fail"
        Case DEF_HMI_RESULT_OTHER To (DEF_HMI_RESULT_PARAM_ERR - 1)
            strRet = "Conbination error (CODE:" & Trim(CStr(lngResultCode And &HEFFFFFFF)) & ")"
        Case DEF_HMI_RESULT_PARAM_ERR To &H7FFFFFFF
            strRet = "Parameter error (CODE:" & Trim(CStr(lngResultCode And &HCFFFFFFF)) & ")"
        Case Else
            strRet = "Others error (CODE:" & Trim(CStr(lngResultCode)) & ")"
    End Select
    
    pfunCnvHsmsMessageResult = strRet
    
End Function

