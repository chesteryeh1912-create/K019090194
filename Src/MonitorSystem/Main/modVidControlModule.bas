Attribute VB_Name = "modVidControlModule"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：Vid報告制御モジュール
' ﾌｧｲﾙ正式名：modVidControlModule.mod
' ﾌｧｲﾙの説明：Vidの報告処理を制御する機能を提供するﾓｼﾞｭｰﾙ
'
'                       FirstRev.   2009/04/21 By H.Tokieda.   設計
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
' 外部提供 変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 外部提供 列挙定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private m_blnOnece      As Boolean          ' 初回起動用
Private m_clsOpal       As New OpalClass    ' 汎用Opal

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RecvEcidReadCommand
' 機  能：PLCからEcid値を取得する
' 引  数：E_EcidAreaType : ｴﾘｱ種別eNum
'       ：Long　         : ｸﾞﾙｰﾌﾟ番号
'       ：Long　         : ﾃﾞﾊﾞｲｽ番号
'       ：Long　         : 取得Ecid値
' 戻り値：Long           : 結果 : 正常時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RecvEcidReadCommand(ByVal enmArea As E_EcidAreaType, _
                                    ByVal lngGroup As Long, _
                                    ByVal lngDevNo As Long, _
                                    ByRef lngValue As Long) As Long
    
    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim strLog  As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "RecvEcidReadCommand"
    lngRet& = -1
    If g_intParamNo% < 1 Then
        ' ﾊﾟﾗﾒｰﾀ番号無効(or未選択)
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    Select Case enmArea
        
        Case E_EcidAreaType.eeat_PlcTimer   ' 0
            lngValue& = 0
            lngAns& = zfunGetTimerItemValue&(lngGroup&, lngDevNo&, lngValue&)
            If lngAns& <> 0 Then
                Call zsubLog(strLog$, "zfunGetTimerItemValue-NG,Ans:[" & lngAns& & "], Grp:[" & lngGroup& & "], DevNo:[" & lngDevNo& & "], Val:[" & lngValue& & "]", True)
                lngRet& = -3
                GoTo ExitFunc
            End If
        
        Case E_EcidAreaType.eeat_PlcParam   ' 1
            lngValue& = 0
            lngAns& = zfunGetParamItemValue&(lngGroup&, lngDevNo&, lngValue&)
            If lngAns& <> 0 Then
                Call zsubLog(strLog$, "zfunGetParamItemValue-NG,Ans:[" & lngAns& & "], Grp:[" & lngGroup& & "], DevNo:[" & lngDevNo& & "], Val:[" & lngValue& & "]", True)
                lngRet& = -4
                GoTo ExitFunc
            End If
        
        Case Else
            ' ｴﾘｱ種別不正
            lngRet& = -6
            GoTo ExitFunc
        
    End Select
        
    lngRet& = 0
    
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], Area:[" & enmArea & "], Grp:[" & lngGroup& & "], DevNo:[" & lngDevNo& & "], Val:[" & lngValue& & "]", True)
    End If
    On Error GoTo 0
    RecvEcidReadCommand& = lngRet&
Exit Function

ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RecvEcidWriteCommand
' 機  能：EcidからPLCへ値を設定する
' 引  数：E_EcidAreaType : ｴﾘｱ種別eNum
'       ：Long　         : ｸﾞﾙｰﾌﾟ番号
'       ：Long　         : ﾃﾞﾊﾞｲｽ番号
'       ：Long　         : 取得Ecid値
' 戻り値：Long           : 結果 : 正常時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RecvEcidWriteCommand(ByVal enmArea As E_EcidAreaType, _
                                     ByVal lngGroup As Long, _
                                     ByVal lngDevNo As Long, _
                                     ByVal lngValue As Long) As Long
    
    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim strLog  As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "RecvEcidWriteCommand"
    lngRet& = -1
    If g_intParamNo < 1 Then
        ' ﾊﾟﾗﾒｰﾀ番号無効(or未選択)
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    ' 0:EqManual, 1:EqAuto
    If 0 < fncGetEqMode% Then
        ' EqAutoは書込不可
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    Select Case enmArea
        
        Case E_EcidAreaType.eeat_PlcTimer   ' 0
            lngAns& = zfunSetTimerItemValue&(lngGroup&, lngDevNo&, lngValue&, g_intParamNo%)
            If lngAns& <> 0 Then
                Call zsubLog(strLog$, "zfunGetTimerItemValue-NG,Ans:[" & lngAns& & "], Grp:[" & lngGroup& & "], DevNo:[" & lngDevNo& & "], Val:[" & lngValue& & "]", True)
                lngRet& = -4
                GoTo ExitFunc
            End If
        
        Case E_EcidAreaType.eeat_PlcParam   ' 1
            lngAns& = zfunSetParamItemValue&(lngGroup&, lngDevNo&, lngValue&, g_intParamNo%)
            If lngAns& <> 0 Then
                Call zsubLog(strLog$, "zfunGetParamItemValue-NG,Ans:[" & lngAns& & "], Grp:[" & lngGroup& & "], DevNo:[" & lngDevNo& & "], Val:[" & lngValue& & "]", True)
                lngRet& = -5
                GoTo ExitFunc
            End If
                
        Case Else
            ' ｴﾘｱ種別不正
            lngRet& = -6
            GoTo ExitFunc
        
    End Select
        
    lngRet& = 0
    
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], Area:[" & enmArea & "], Grp:[" & lngGroup& & "], DevNo:[" & lngDevNo& & "], Val:[" & lngValue& & "]", True)
    End If
    On Error GoTo 0
    RecvEcidWriteCommand& = lngRet&
Exit Function

ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunGetTimerItemValue
' 機  能：ﾀｲﾏｱｲﾃﾑのｾｯﾄ値を取得する
' 引  数：Long : ｶｾｯﾄ番号
'       ：Long : ｸﾞﾙｰﾌﾟ番号
'       ：Long : ﾃﾞﾊﾞｲｽ番号
' 戻り値：Long : 結果 : 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Private Function zfunGetTimerItemValue(ByVal lngGrNum As Long, _
                                       ByVal lngDevNum As Long, _
                                       ByRef lngValue As Long) As Long
    
    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim pLText  As TimerTextType
    Dim pLIndex As TimerIndexType
    Dim strLog  As String
    Dim strWork As String
    Dim strVal  As String
    Dim intPos  As Integer
    Dim lngWork As Long
    Dim lngMin  As Long
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "zfunGetTimerItemValue"
    lngRet& = -1
    
    pLIndex = g_typParamListIndex.typTimerIndex
    If lngGrNum& < 0 Or pLIndex.intFileMaxCount% < lngGrNum& + 1 Then
        ' ｸﾞﾙｰﾌﾟ番号無効(ﾀｲﾏ用範囲外)
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    If lngDevNum& < 1 Or FRM_TEXTLINEMAX% < lngDevNum& Then
        ' ﾃﾞﾊﾞｲｽ番号無効
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    ' ﾚﾝｼﾞﾘﾐｯﾄ取得
    pLText = g_typParamListText.typTimerText(lngGrNum& + 1, lngDevNum&)
    lngMin& = pLText.lngMin&
    intPos% = pLText.intDigit%
    
    ' ﾃﾞｰﾀ取得,ﾚﾝｼﾞ外で値ｾｯﾄｴﾗｰ
    strWork$ = ""
    strVal$ = g_typParamData(g_intParamNo%).strTimerData$(lngGrNum& + 1, lngDevNum&)
    If 0 < intPos% Then
        ' 小数点を外す
        If intPos% + 1 < Len(strVal$) Then ' 小数点桁数 + "." + 整数部(最小1文字)
            strWork$ = Replace$(strVal$, ".", "")
        End If
    Else
        ' 整数のみ
        strWork$ = strVal$
    End If
    
    ' 値ｾｯﾄ確認
    lngWork& = m_clsOpal.CLngDef&(strWork$, lngMin& - 1)
    If lngWork& < lngMin& Then
        ' 値ｾｯﾄｴﾗｰ(ここには来ないﾊｽﾞ)
        lngRet& = -4
        GoTo ExitFunc
    End If
    
    ' 正常値
    lngValue& = lngWork&
    lngRet& = 0
    
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], GrNo:[" & lngGrNum& & "], DevNo:[" & lngDevNum& & "], Value:[" & strWork$ & "]", True)
    End If
    On Error GoTo 0
    zfunGetTimerItemValue& = lngRet&
Exit Function

ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunGetParamItemValue
' 機  能：ﾊﾟﾗﾒｰﾀｱｲﾃﾑのｾｯﾄ値を取得する
' 引  数：Long : ｶｾｯﾄ番号
'       ：Long : ｸﾞﾙｰﾌﾟ番号
'       ：Long : ﾃﾞﾊﾞｲｽ番号
' 戻り値：Long : 結果 : 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Private Function zfunGetParamItemValue(ByVal lngGrNum As Long, _
                                       ByVal lngDevNum As Long, _
                                       ByRef lngValue As Long) As Long
    
    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim pLText  As ParameterTextType
    Dim pLIndex As ParameterIndexType
    Dim strLog  As String
    Dim strWork As String
    Dim strVal  As String
    Dim intPos  As Integer
    Dim lngWork As Long
    Dim lngMin  As Long
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "zfunGetParamItemValue"
    lngRet& = -1
    
    pLIndex = g_typParamListIndex.typParameterIndex
    If lngGrNum& < 0 Or pLIndex.intFileMaxCount% < lngGrNum& + 1 Then
        ' ｸﾞﾙｰﾌﾟ番号無効(ﾊﾟﾗﾒｰﾀ用範囲外)
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    If lngDevNum& < 1 Or FRM_TEXTLINEMAX% < lngDevNum& Then
        ' ﾃﾞﾊﾞｲｽ番号無効
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    ' ﾚﾝｼﾞﾘﾐｯﾄ取得
    pLText = g_typParamListText.typParameterText(lngGrNum& + 1, lngDevNum&)
    lngMin& = pLText.lngMin&
    intPos% = pLText.intDigit%
    
    ' ﾃﾞｰﾀ取得,ﾚﾝｼﾞ外で値ｾｯﾄｴﾗｰ
    strWork$ = ""
    strVal$ = g_typParamData(g_intParamNo%).strModeData$(lngGrNum& + 1, lngDevNum&)
    If 0 < intPos% Then
        ' 小数点を外す
        If intPos% + 1 < Len(strVal$) Then ' 小数点桁数 + "." + 整数部(最小1文字)
            strWork$ = Replace$(strVal$, ".", "")
        End If
    Else
        ' 整数のみ
        strWork$ = strVal$
    End If
    
    ' 値ｾｯﾄ確認
    lngWork& = m_clsOpal.CLngDef&(strWork$, lngMin& - 1)
    If lngWork& < lngMin& Then
        ' 値ｾｯﾄｴﾗｰ(ここには来ないﾊｽﾞ)
        lngRet& = -4
        GoTo ExitFunc
    End If
    
    ' 正常値
    lngValue& = lngWork&
    lngRet& = 0
    
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], GrNo:[" & lngGrNum& & "], DevNo:[" & lngDevNum& & "], Value:[" & strWork$ & "]", True)
    End If
    On Error GoTo 0
    zfunGetParamItemValue& = lngRet&
Exit Function

ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunSetTimerItemValue
' 機  能：ﾀｲﾏｱｲﾃﾑのｾｯﾄ値を設定する
' 引  数：Long : ｶｾｯﾄ番号
'       ：Long : ｸﾞﾙｰﾌﾟ番号
'       ：Long : ﾃﾞﾊﾞｲｽ番号
'       ：Long : ﾊﾟﾗﾒｰﾀ番号
' 戻り値：Long : 結果 : 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Private Function zfunSetTimerItemValue(ByVal lngGrNum As Long, _
                                       ByVal lngDevNum As Long, _
                                       ByVal lngValue As Long, _
                                       ByVal intParamNum As Integer) As Long
    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim lngLen  As Long
    Dim lngWork As Long
    Dim lngMin  As Long
    Dim strLog  As String
    Dim strWork As String
    Dim strVal  As String
    Dim strPNum As String
    Dim intAns  As Integer
    Dim intPos  As Integer
    Dim blnAns  As Boolean
    Dim pData   As ParamDataType
    Dim pErr    As RecipeErrInfo
    Dim pLText  As TimerTextType
    Dim pLIndex As TimerIndexType
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "zfunSetTimerItemValue"
    lngRet& = -1
    
    pLIndex = g_typParamListIndex.typTimerIndex
    If lngGrNum& < 0 Or pLIndex.intFileMaxCount% < lngGrNum& + 1 Then
        ' ｸﾞﾙｰﾌﾟ番号無効(ﾀｲﾏ用範囲外)
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    If lngDevNum& < 1 Or FRM_TEXTLINEMAX% < lngDevNum& Then
        ' ﾃﾞﾊﾞｲｽ番号無効
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    ' ﾚﾝｼﾞﾘﾐｯﾄ取得
    pLText = g_typParamListText.typTimerText(lngGrNum& + 1, lngDevNum&)
    lngMin& = pLText.lngMin&
    intPos% = pLText.intDigit%
    lngLen& = m_clsOpal.ByteLen&(CStr(lngValue&))
    
    ' ﾃﾞｰﾀ取得
    pData = g_typParamData(intParamNum%) ' ﾎｽﾄからﾊﾟﾗﾒｰﾀ番号が指定される?
    
    ' 構造体に受信ﾃﾞｰﾀをｾｯﾄ
    strVal$ = ""
    If 0 < intPos% Then
        ' 小数点を外す
        If intPos% + 1 <= lngLen& Then  ' 小数点桁数 + "." + 整数部(最小1文字)
            ' 整数部と小数部に分ける
            strVal$ = Left$(CStr(lngValue&), lngLen& - intPos%) & "." & Right$(CStr(lngValue&), intPos%)
        Else
            ' 整数部にｾﾞﾛを補う
            strVal$ = "0." & CStr(lngValue&)
        End If
    Else
        ' 整数のみ
        strVal$ = CStr(lngValue&)
    End If
    pData.strTimerData$(lngGrNum& + 1, lngDevNum&) = strVal$
    
    ' Onﾒﾓﾘ更新
    g_typParamData(intParamNum%) = pData
    ' ﾌｧｲﾙ書込
    ' Rep. 2015/10/08 by Y.Tanabe ***>
    'Call ParameterDataFileWrite(g_intParamNo%, 0)
    Call ParameterDataFileWrite(g_intParamNo%)
    ' <***
    strPNum$ = Right$(String$(3, "0") & CStr(intParamNum%), 3)
                                                        
    ' PLC書込
    Call subParamSendFunction(intParamNum%, pErr, False)
    
    lngRet& = 0
    
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], GrNo:[" & lngGrNum& & "], DevNo:[" & lngDevNum& & "], Value:[" & strWork$ & "]", True)
    End If
    On Error GoTo 0
    zfunSetTimerItemValue& = lngRet&
Exit Function

ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunSetParamItemValue
' 機  能：ﾊﾟﾗﾒｰﾀｱｲﾃﾑのｾｯﾄ値を設定する
' 引  数：Long : ｶｾｯﾄ番号
'       ：Long : ｸﾞﾙｰﾌﾟ番号
'       ：Long : ﾃﾞﾊﾞｲｽ番号
'       ：Long : ﾊﾟﾗﾒｰﾀ番号
' 戻り値：Long : 結果 : 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Private Function zfunSetParamItemValue(ByVal lngGrNum As Long, _
                                       ByVal lngDevNum As Long, _
                                       ByVal lngValue As Long, _
                                       ByVal intParamNum As Integer) As Long
    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim lngLen  As Long
    Dim lngWork As Long
    Dim lngMin  As Long
    Dim strLog  As String
    Dim strWork As String
    Dim strVal  As String
    Dim strPNum As String
    Dim intAns  As Integer
    Dim intPos  As Integer
    Dim blnAns  As Boolean
    Dim pData   As ParamDataType
    Dim pErr    As RecipeErrInfo
    Dim pLText  As ParameterTextType
    Dim pLIndex As ParameterIndexType
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "zfunSetParamItemValue"
    lngRet& = -1
    
    pLIndex = g_typParamListIndex.typParameterIndex
    If lngGrNum& < 0 Or pLIndex.intFileMaxCount% < lngGrNum& + 1 Then
        ' ｸﾞﾙｰﾌﾟ番号無効(ﾊﾟﾗﾒｰﾀ用範囲外)
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    If lngDevNum& < 1 Or FRM_TEXTLINEMAX% < lngDevNum& Then
        ' ﾃﾞﾊﾞｲｽ番号無効
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    ' ﾚﾝｼﾞﾘﾐｯﾄ取得
    pLText = g_typParamListText.typParameterText(lngGrNum& + 1, lngDevNum&)
    lngMin& = pLText.lngMin&
    intPos% = pLText.intDigit%
    lngLen& = m_clsOpal.ByteLen&(CStr(lngValue&))
    
    ' ﾃﾞｰﾀ取得
    pData = g_typParamData(intParamNum%) ' ﾎｽﾄからﾊﾟﾗﾒｰﾀ番号が指定される?
    
    ' 構造体に受信ﾃﾞｰﾀをｾｯﾄ
    strVal$ = ""
    If 0 < intPos% Then
        ' 小数点を外す
        If intPos% + 1 <= lngLen& Then  ' 小数点桁数 + "." + 整数部(最小1文字)
            ' 整数部と小数部に分ける
            strVal$ = Left$(CStr(lngValue&), lngLen& - intPos%) & "." & Right$(CStr(lngValue&), intPos%)
        Else
            ' 整数部にｾﾞﾛを補う
            strVal$ = "0." & CStr(lngValue&)
        End If
    Else
        ' 整数のみ
        strVal$ = CStr(lngValue&)
    End If
    pData.strModeData$(lngGrNum& + 1, lngDevNum&) = strVal$
        
    ' Onﾒﾓﾘ更新
    g_typParamData(intParamNum%) = pData
    ' ﾌｧｲﾙ書込
    ' Rep. 2015/10/08 by Y.Tanabe ***>
    'Call ParameterDataFileWrite(intParamNum%, 0)
    Call ParameterDataFileWrite(intParamNum%)
    ' <***
    strPNum$ = Right$(String$(3, "0") & CStr(intParamNum%), 3)
    
    ' PLC書込
    Call subParamSendFunction(intParamNum%, pErr, False)
    
    lngRet& = 0
    
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "], GrNo:[" & lngGrNum& & "], DevNo:[" & lngDevNum& & "], Value:[" & strWork$ & "]", True)
    End If
    On Error GoTo 0
    zfunSetParamItemValue& = lngRet&
Exit Function

ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：subCheckSvid
' 機  能：Svidをﾁｪｯｸする
' 引  数：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub subCheckSvid()

    Dim lngAns      As Long
    Dim strLog      As String
    Dim intLp       As Integer
    Dim intMax      As Integer
    Dim intExist    As Integer
    Dim blnForce    As Boolean
        
    Call Err.Clear
    On Error GoTo ErrExit
    
    If Not IsHostSupport() Then
        ' ﾎｽﾄ未使用時は何もしない
        GoTo ExitSub
    End If
    
    strLog$ = "subCheckSvid"
    
    If Not m_blnOnece Then
        ' 初回のみ強制ｾｯﾄ
        blnForce = True
    End If
    
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    intLp% = 1
    Do While intLp% <= intMax%
        ' ｶｾｯﾄ自動着工完了要求処理
        If Not fncCasProcessEnd(intLp%) Then
            ' log
            Call zsubLog(strLog$, "fncCasProcessEnd-NG, Lp:[" & intLp% & "]", True)
        End If
        
        intLp% = intLp% + 1
    Loop
                
    If blnForce Then
        ' 初回ﾌﾗｸﾞ完了をｾｯﾄ
        m_blnOnece = blnForce
    End If
    
ExitSub:
    On Error GoTo 0
Exit Sub

ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitSub
End Sub

' ---------------------------------------------------------------------------
' 関数名：fncSendWaferEnd
' 機  能：WaferUnsetteled,WaferEndData,WaferEnd情報の送信
' 引  数：Boolean            : WaferUnsetteledﾌﾗｸﾞ
'       ：E_RecoveryProcType : ﾘｶﾊﾞﾘ管理種別
' 戻り値：Long : 結果: 正常時:0, 失敗時:n
' ---------------------------------------------------------------------------
Public Function fncSendWaferEnd(ByVal blnUnSettled As Boolean, _
                                ByVal intBatNum As Integer, _
                                ByVal intCasNum As Integer, _
                                ByVal intSltNum As Integer, _
                                ByVal intWorkType As Integer) As Long

    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim strLog      As String
    Dim strData     As String
    Dim strPRJobID  As String
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    strLog$ = "fncSendWaferEnd"
    lngRet& = -1
    
    If IsHostSupport() Then
        ' ウェハー未処理報告
        If blnUnSettled Then
            Call g_clsEventCtrl.HostEvent_WaferUnsettled(intCasNum%, intBatNum%, intSltNum%)
        End If
        ' allen 20201016 fix last carrierSlot ' 20230309 allen
        If GlassBat = intBatNum Then
        g_typBatData(intBatNum%).strGlassULDCarrierID$ = g_typBatData(intBatNum%).typWafer(intSltNum%).strGlassUnloadCarrierID
'            g_typBatData(intBatNum%).strGlassULDCarrierID$ = g_typBatData(intBatNum%).strGlassUnloadCarrierID
        End If

        ' ***>
        ' Rep. 2016/03/23 by Y.Tanabe ***>
        '' ウェハー処理完了データ報告
        'Call g_clsEventCtrl.HostEvent_WaferProcessCompleteData(intCasNum%, intBatNum%, intSltNum%)
        '
        '' ウェハー処理完了報告
        'Call g_clsEventCtrl.HostEvent_WaferProcessComplete(intCasNum%, intBatNum%, intSltNum%)
        
        strPRJobID$ = g_typBatData(intBatNum%).typWafer(intSltNum%).strPRJobID$
        
        ' ウェハー処理完了データ報告
        Call g_clsEventCtrl.HostEvent_WaferProcessCompleteData(intCasNum%, intBatNum%, intSltNum%, strPRJobID$)
        
        ' ウェハー処理完了報告
        Call g_clsEventCtrl.HostEvent_WaferProcessComplete(intCasNum%, intBatNum%, intSltNum%, strPRJobID$)
        ' <***
    
    End If
    
    lngRet& = 0
    
ExitFunc:
    If lngRet& <> 0 Then
        Call zsubLog(strLog$, "Ret:[" & lngRet& & "]", True)
    End If
    On Error GoTo 0
    fncSendWaferEnd& = lngRet&
Exit Function
    
End Function
' ---------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' 関数名：zsubErrLog
' 機  能：ﾓｼﾞｭｰﾙ専用ｴﾗｰﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
' status：新規作成
' ---------------------------------------------------------------------------
Private Sub zsubErrLog(ByVal strModName As String, _
                       ByVal lngErrNum As Long, _
                       ByVal strErrSrc As String, _
                       ByVal strErrDesc As String)

    Dim strLog  As String
    
    If strModName$ = "" Then Exit Sub          ' 対象ﾃﾞｰﾀ無し
    
        strLog$ = strModName$ & ": Error Occured "
    
    Call GS_LogError("modVidControlModule." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLog
' 機  能：ﾓｼﾞｭｰﾙ専用ﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：String  : ﾛｸﾞ文字列(詳細)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
' status：新規作成
' ---------------------------------------------------------------------------
Private Sub zsubLog(ByVal strModName As String, _
                    Optional ByVal strDesc As String = "", _
                    Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' 対象ﾃﾞｰﾀ無し
    
    If blnErr Then
        strFail$ = ": ProcessFail "
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    Call GS_LogEvt("modVidControlModule." & strLog$, blnErr)
    
End Sub

