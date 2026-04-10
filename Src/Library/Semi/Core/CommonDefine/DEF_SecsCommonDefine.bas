Attribute VB_Name = "modDefSecsCommonDefine"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
'  ﾓｼﾞｭｰﾙ名称：SECS 共通定義ﾍｯﾀﾞ
'  ﾌｧｲﾙ正式名：SecsCommonDefine.bas
'  ﾌｧｲﾙの説明：SECSﾗｲﾌﾞﾗﾘで共通して使用する定義ﾌｧｲﾙ
'                       FirstRev. 2007/06/08
'                       Rev 00    2007/06/08
'                       Rev 01    2007/08/13 DLL Ver1.30 対応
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
'  構造体
' ---------------------------------------------------------------------------

'  SECSﾒｯｾｰｼﾞﾌﾞﾛｯｸ型 ﾒｯｾｰｼﾞﾍｯﾀﾞ
Public Type T_SCI_MSGHEADTYPE
    usDeviceId          As Integer      '  ﾃﾞﾊﾞｲｽID
    ucStream            As Byte         '  ｽﾄﾘｰﾑ番号
    ucFunction          As Byte         '  ﾌｧﾝｸｼｮﾝ番号
    usBlockData         As Integer      '  ﾌﾞﾛｯｸ管理ﾃﾞｰﾀ
                                        '    本構造体の用途により値の意味が異なる
                                        '      ・ｼﾝｸﾞﾙの場合は意味を持たない
                                        '      ・ﾏﾙﾁで構成されるﾒｯｾｰｼﾞを一つの合体として扱う用途の場合はﾌﾞﾛｯｸ数を意味する
                                        '      ・ﾏﾙﾁのうちの個々のﾌﾞﾛｯｸ詳細の用途とする場合はそのﾌﾞﾛｯｸのﾌﾞﾛｯｸ番号を意味する
                                        '        (但し、個々で使う用途は通常の利用方法では必要ない)
                                        '
    ulSystemByte        As Long         '  ｼｽﾃﾑﾊﾞｲﾄ
End Type
' ---------------------------------------------------------------------------





' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：HmiCnvHeadHsmsToSecs
' 機  能：HSMSﾀｲﾌﾟのﾒｯｾｰｼﾞﾍｯﾀﾞをSECSﾀｲﾌﾟへ変換する
' 引  数：T_HCI_MSGHEADTYPE : HSMSﾀｲﾌﾟﾍｯﾀﾞ
'         T_SCI_MSGHEADTYPE : SECSﾀｲﾌﾟﾍｯﾀﾞ
' 戻り値：Long : DEF_HsmsMessageDefine.bas定義の結果ｺｰﾄﾞ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function HmiCnvHeadHsmsToSecs(typHsms As T_HCI_MSGHEADTYPE, typSecs As T_SCI_MSGHEADTYPE) As Long

    Dim intVal  As Integer
    
    
    intVal = CInt("&H" & Right("00" & Trim(Hex(typHsms.ucPType)), 2) & Right("00" & Trim(Hex(typHsms.ucSType)), 2))
    
    With typSecs
        .usDeviceId = typHsms.usSessionId
        .ucStream = typHsms.ucByte2
        .ucFunction = typHsms.ucByte3
        .usBlockData = intVal
        .ulSystemByte = typHsms.ulSystemByte
    End With
    
    HmiCnvHsmsToSecsHead = DEF_HMI_RESULT_SUCCESS
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：HmiCnvHeadSecsToHsms
' 機  能：SECSﾀｲﾌﾟのﾒｯｾｰｼﾞﾍｯﾀﾞをHSMSﾀｲﾌﾟへ変換する
' 引  数：T_SCI_MSGHEADTYPE : SECSﾀｲﾌﾟﾍｯﾀﾞ
'         T_HCI_MSGHEADTYPE : HSMSﾀｲﾌﾟﾍｯﾀﾞ
' 戻り値：Long : DEF_HsmsMessageDefine.bas定義の結果ｺｰﾄﾞ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function HmiCnvHeadSecsToHsms(typSecs As T_SCI_MSGHEADTYPE, typHsms As T_HCI_MSGHEADTYPE) As Long

    With typHsms
        .ulLength = 0
        .usSessionId = typSecs.usDeviceId
        .ucByte2 = typSecs.ucStream
        .ucByte3 = typSecs.ucFunction
        .ucPType = 0
        .ucSType = 0
        .ulSystemByte = typSecs.ulSystemByte
    End With
    
    HmiCnvHeadSecsToHsms = DEF_HMI_RESULT_SUCCESS
    
End Function


