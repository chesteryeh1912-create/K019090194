Attribute VB_Name = "modCarrierCommandControl"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：キャリアアクション制御モジュール
' ﾌｧｲﾙ正式名：modCarrierCommandControl.bas
' ﾌｧｲﾙの説明：ホストから受信したキャリア指示コマンドを制御する機能を提供するﾓｼﾞｭｰﾙ
'
'
' ===========================================================================
'
'                                                   GEM300対応
'
'============================================================================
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
'<--- ins. 2018/12/21 J.Hsieh --->
Public g_beCancelCst(1 To 2) As Boolean

' PeerGroup社製 DiDaCTｼﾐｭﾚｰﾀに合わせる
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RecvCarrierActionCommandA(S03F17)
' 機  能：ﾎｽﾄからキャリア実行指示を処理する
' 引  数：StringListClass : ｱｲﾃﾑﾘｽﾄ
' 戻り値：Long : 結果 成功時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RecvCarrierActionCommandA(ByVal strCarrierAction As String, _
                                          ByRef pList As StringListClass, _
                                          ByRef pErrCode As StringListClass) As Long
    Dim Lp1                 As Integer
    Dim intPortNum          As Integer
    Dim intPTN              As Integer
    Dim intMax              As Integer
    Dim intNum              As Integer
    Dim lngAns              As Long
    Dim strLog              As String
    Dim strCarrierID        As String
    Dim strErrLogNum        As String
    Dim pOpal               As OpalClass
    
    Call Err.Clear
    On Error GoTo ErrExit
    Set pOpal = New OpalClass
    
    strLog$ = "RecvCarrierActionCommandA"
    
    Call pErrCode.Clear
    
    strErrLogNum$ = "ErrNum:"
    
    ' On-Line Remote の場合のみ実行可能
    If Not fncGetOnLineStat(True) Then
        ' ｵﾝﾗｲﾝﾘﾓｰﾄでなかったら,(ｵﾝﾗｲﾝﾘﾓｰﾄ移行ｺﾏﾝﾄﾞ以外)現在実行できない
        Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
        lngAns = 2                          ' 現在実行できない
        strErrLogNum$ = strErrLogNum$ & "-1,"
        GoSub ErrExit
    End If
        
    ' <CARRIERACTION>
    Select Case UCase(strCarrierAction$)
    Case UCase("ProceedWithCarrier"), UCase("CancelCarrierAtPort"), UCase("CancelCarrier")
        ' コマンド文字正常

    Case Else
        Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
        lngAns = 1                          ' 無効コマンド
        strErrLogNum$ = strErrLogNum$ & "-3,"
    End Select
        
    intPTN% = pOpal.CIntDef(pList.Strings(1))
    intPortNum% = 0
    If intPTN% > 0 Then
        intMax% = g_typSystemParam.typWaferMax.intPortCount%
        For Lp1% = 1 To intMax%
            intNum% = g_typSystemParam.typLoadPort(Lp1%).intHostPortID%
            If intPTN% = intNum% Then
                intPortNum% = g_typSystemParam.typLoadPort(Lp1%).intPortNum%
                Exit For
            End If
        Next Lp1%
    Else
        strCarrierID = pList.Strings(0)    'steven 20170808 [new]
        intPortNum% = GetPortNumber(strCarrierID$)    'steven 20170808 [new]
    End If
    
    ' Ins. 2015/12/08 by Y.Tanabe ***>
    If Not Get_PortCarrierOn(intPortNum%) Then
        Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
        lngAns = 2                          ' 現在実行できない
        strErrLogNum$ = strErrLogNum$ & "-4,"
    End If
    ' <***
    
    If lngAns = 0 Then
        Select Case UCase(strCarrierAction$)
        ' Carrier IDOK
        Case UCase("ProceedWithCarrier")
            lngAns& = S3F17_ProceedWithCarierA(intPortNum%, pList, pErrCode)
            
        ' キャリアキャンセル要求
        Case UCase("CancelCarrierAtPort")
            lngAns& = S3F17_CancelCarrierAtPortA(intPortNum%, pList, pErrCode)
            
        ' キャリアキャンセル要求
        Case UCase("CancelCarrier")
            lngAns& = S3F17_CancelCarrierA(intPortNum%, pList, pErrCode)
            
        End Select
    End If

ExitFunc:
    If lngAns <> 0 Then
        ' Error Log
        Call zsubLogEx(strLog$, pList, "Ret:[" & lngAns & "] : " & strErrLogNum$, True)
    End If
    Set pOpal = Nothing
    On Error GoTo 0
    RecvCarrierActionCommandA& = lngAns
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RecvCarrierActionCommandB(S03F17) ProceedWithCarrier専用(ホストベース SlotMap承認用)
' 機  能：ﾎｽﾄからキャリア実行指示を処理する
' 引  数：StringListClass : ｱｲﾃﾑﾘｽﾄ
' 戻り値：Long : 結果 成功時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RecvCarrierActionCommandB(ByVal strCarrierAction As String, _
                                          ByVal pCmd As StringListClass, _
                                          ByVal pList As StringListClass, _
                                          ByVal pSlotMap As StringListClass, _
                                          ByVal pLotID As StringListClass, _
                                          ByVal pWaferID As StringListClass, _
                                          ByRef pErrCode As StringListClass) As Long
    Dim Lp1                 As Integer
    Dim intPortNum          As Integer
    Dim intPTN              As Integer
    Dim intMax              As Integer
    Dim intNum              As Integer
    Dim intBatchNum         As Integer
    Dim lngAns              As Long
    Dim lngCapacity         As Long
    Dim lngSubstCount       As Long
    Dim lngCount            As Long
    Dim Lp2                 As Long
    Dim lngSlotMap          As Long
    Dim lngCSlotMap         As Long
    Dim strLog              As String
    Dim strCarrierID        As String
    Dim strErrLogNum        As String
    Dim strLotID            As String
    Dim strWaferID          As String
    Dim strGlassID          As String
    Dim strLocationID       As String
    Dim pOpal               As OpalClass
    Dim pData               As StringListClass
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "RecvCarrierActionCommandB"
    
    Set pOpal = New OpalClass
    
    Set pData = New StringListClass
    lngCount = pCmd.Count
    For Lp2 = 0 To lngCount - 1
        Call pData.Add(pCmd.Strings(Lp2))
    Next Lp2
    lngCount = pList.Count
    For Lp2 = 0 To lngCount - 1
        Call pData.Add(pList.Strings(Lp2))
    Next Lp2
    For Lp2 = 0 To 24
        Call pData.Add("'" & pSlotMap.Strings(Lp2) & "','" & pLotID.Strings(Lp2) & "','" & pWaferID.Strings(Lp2) & "'")
    Next Lp2
    
    Call pErrCode.Clear
    strErrLogNum$ = "ErrNum:"
    
    ' On-Line Remote の場合のみ実行可能
    If Not fncGetOnLineStat(True) Then
        ' ｵﾝﾗｲﾝﾘﾓｰﾄでなかったら,(ｵﾝﾗｲﾝﾘﾓｰﾄ移行ｺﾏﾝﾄﾞ以外)現在実行できない
        Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
        lngAns = 2                          ' 現在実行できない
        strErrLogNum$ = strErrLogNum$ & "-1,"
        GoSub ErrExit
    End If
        
    ' <CARRIERACTION>
    If UCase(strCarrierAction$) <> UCase("ProceedWithCarrier") Then
        Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
        lngAns = 1                          ' 無効コマンド
        strErrLogNum$ = strErrLogNum$ & "-2,"
        GoSub ErrExit
    End If
    
    ' <CATTRID[0]>  "Capacity"
    If UCase(pCmd.Strings(0)) <> UCase("Capacity") Then
        Call SetErrCode(4, pErrCode)        ' 4:属性名称不明
        lngAns = 3                          ' 無効なデータまたは無効な引数
        strErrLogNum$ = strErrLogNum$ & "11,"
    End If
    
    ' <CATTRID[1]>  "Usage"
    If UCase(pCmd.Strings(1)) <> UCase("Usage") Then
        Call SetErrCode(4, pErrCode)        ' 4:属性名称不明
        lngAns = 3                          ' 無効なデータまたは無効な引数
        strErrLogNum$ = strErrLogNum$ & "12,"
    End If
    
    ' <CATTRID[2]>  "SubstrateCount"
    If UCase(pCmd.Strings(2)) <> UCase("SubstrateCount") Then
        Call SetErrCode(4, pErrCode)        ' 4:属性名称不明
        lngAns = 3                          ' 無効なデータまたは無効な引数
        strErrLogNum$ = strErrLogNum$ & "13,"
    End If
    
    ' <CATTRID[3]>  "SlotMap"
    If UCase(pCmd.Strings(3)) <> UCase("SlotMap") Then
        Call SetErrCode(4, pErrCode)        ' 4:属性名称不明
        lngAns = 3                          ' 無効なデータまたは無効な引数
        strErrLogNum$ = strErrLogNum$ & "14,"
    End If
    
    ' <CATTRID[4]>  "ContentMap"
    If UCase(pCmd.Strings(4)) <> UCase("ContentMap") Then
        Call SetErrCode(5, pErrCode)        ' 4:属性名称不明
        lngAns = 3                          ' 無効なデータまたは無効な引数
        strErrLogNum$ = strErrLogNum$ & "14,"
    End If
    
    ' <CARRIERID>
    strCarrierID$ = pList.Strings(0)
    If strCarrierID$ = "" Then
        ' CarrierIDが異常である
        Call SetErrCode(12, pErrCode)   ' 12:パラメータが正しく指定されていない
        lngAns = 3                      ' 無効なデータまたは無効な引数
        strErrLogNum$ = strErrLogNum$ & "-3,"
    End If
        
    ' <PTN>
    intPTN% = pOpal.CIntDef(pList.Strings(1))
    intPortNum% = 0
    If intPTN% > 0 Then
        intMax% = g_typSystemParam.typWaferMax.intPortCount%
        For Lp1% = 1 To intMax%
            intNum% = g_typSystemParam.typLoadPort(Lp1%).intHostPortID%
            If intPTN% = intNum% Then
                intPortNum% = g_typSystemParam.typLoadPort(Lp1%).intPortNum%
                Exit For
            End If
        Next Lp1%
    End If
    
    If Not IsExists_PortNum(intPortNum%) Then
        Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
        lngAns = 3                          ' 無効なデータまたは無効な引数
        strErrLogNum$ = strErrLogNum$ & "4,"
        GoSub ErrExit
    Else
        ' Ins. 2015/12/08 by Y.Tanabe ***>
        If Not Get_PortCarrierOn(intPortNum%) Then
            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
            lngAns = 2                          ' 現在実行できない
            strErrLogNum$ = strErrLogNum$ & "-5,"
        End If
        ' <***
    
        ' キャリアIDが不一致
        If strCarrierID$ <> Get_PortCarrierID(intPortNum%) Then
            Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
            lngAns = 3                          ' 無効なデータまたは無効な引数
            strErrLogNum$ = strErrLogNum$ & "-6,"
        End If
    End If
    
    ' <CATTRDATA1>  収納可能な基板数の最大
    lngCapacity& = CLng("0" & pList.Strings(2))
    If lngCapacity& <> 25 Then
        Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
        lngAns = 3                          ' 無効なデータまたは無効な引数
        strErrLogNum$ = strErrLogNum$ & "21,"
    End If
    
    ' <CATTRDATA2>  "PRODUCT" 固定
    If pList.Strings(3) <> "PRODUCT" Then
        Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
        lngAns = 3                          ' 無効なデータまたは無効な引数
        strErrLogNum$ = strErrLogNum$ & "22,"
    End If
    
    ' <CATTRDATA3>  キャリア内の基板数
    lngSubstCount& = CLng(pList.Strings(4))
    If lngSubstCount& < 0 Or 25 < lngSubstCount& Then
        Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
        lngAns = 3                          ' 無効なデータまたは無効な引数
        strErrLogNum$ = strErrLogNum$ & "23,"
    End If
    
    ' キャリア内の基板数と不一致
    If lngSubstCount& <> GetCarrierWorkCount(intPortNum%) Then
        Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
        lngAns = 3                          ' 無効なデータまたは無効な引数
        strErrLogNum$ = strErrLogNum$ & "24,"
    End If
    
    ' マッピング後のスロット情報と一致しているか判定する
    For Lp2 = 0 To 24
        If pSlotMap.Strings(Lp2) = "" Then
            Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
            lngAns = 3                          ' 無効なデータまたは無効な引数
            strErrLogNum$ = strErrLogNum$ & "31,"
        Else
            lngSlotMap& = CLng(pSlotMap.Strings(Lp2))
            ' 基板なし、基板あり
            If lngSlotMap& = E_SlotMap.eEmpty Or lngSlotMap& = E_SlotMap.CorrectlyOccupied Then
                lngCSlotMap& = Get_CarrierSlotMap(intPortNum%, Lp2 + 1)
                If lngCSlotMap& <> lngSlotMap& Then
                    Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
                    lngAns = 3                          ' 無効なデータまたは無効な引数
                    strErrLogNum$ = strErrLogNum$ & "32,"
                End If
            End If
        End If
    Next Lp2
    
    ' <LOTID>, <WAFERID>, <GLASSID> のデータはチェックはしないで、
    ' ホストから受信したデータをそのまま使用することにする
    
    ' ここまでは受信データOK
    If lngAns = 0 Then
        ' SlotMap情報確認
        ' 指定ポートがSlotMap情報確認待ち状態かどうか判定する
        If Get_SlotMapState(intPortNum%) = E_SlotMapState.WaitingForHost Then
    
            ' 「SlotMap Verification OK」に移行する
            Call Set_SlotMapState(intPortNum%, E_SlotMapState.SlotMap_VerificationOK)
            
            ' LPキャリアの場合は、バッチデータに基板情報を格納する
            If g_typSystemParam.typLoadPort(intPortNum%).intPortKind = CInt(E_PortKind.LoadPort) Then
                Call CreateWaferObject_ForRemote(intPortNum%, pLotID, pWaferID)
            End If
              
        Else
            ' SlotMap情報確認待ち状態でない
            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
            lngAns = 2                          ' 現在実行できない
            strErrLogNum$ = strErrLogNum$ & "-51,"
        End If
        
    End If
    
ExitFunc:
    If lngAns <> 0 Then
        ' Error Log
        Call zsubLogEx(strLog$, pData, "Ret:[" & lngAns & "] : " & strErrLogNum$, True)
    End If
    Set pOpal = Nothing
    
    On Error GoTo 0
    RecvCarrierActionCommandB& = lngAns
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

' PeerGroup社製 DiDaCTｼﾐｭﾚｰﾀに合わせる
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：S3F17_ProceedWithCarierA  [ｷｬﾘｱID読取後に受信]
' 機  能：ProceedWithCarrier実行指示を処理する
' 引  数：String : ポート番号
'       ：StringListClass : ｱｲﾃﾑﾘｽﾄ
' 　　　：StringListClass : ｴﾗｰｺｰﾄﾞﾘｽﾄ
' 戻り値：Long : 結果 成功時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Function S3F17_ProceedWithCarierA(ByVal intPortNum As Integer, _
                                         ByRef pList As StringListClass, _
                                         ByRef pErrCode As StringListClass) As Long
    
    Dim lngAns              As Long
    Dim lngListCount        As Long
    Dim lngVerifyID         As Long
    Dim strVERIFYID         As String
    Dim strCarrierData      As String
    Dim strLog              As String
    Dim strCarrierID        As String
    Dim strReadID           As String
    Dim strErrLogNum        As String
    Dim strCarrier          As String
    Dim pOpal               As OpalClass

    strLog$ = "S3F17_ProceedWithCarierA"
    strErrLogNum$ = "ErrNum:"
    
    Set pOpal = New OpalClass
    
    ' <CARRIERID> CarrierIDが異常である
    strCarrierID$ = pList.Strings(0)
    If strCarrierID$ = "" Then
        Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
        lngAns = 3                          ' 無効なデータまたは無効な引数
        strErrLogNum$ = strErrLogNum$ & "-21,"
    End If
    
    If Not IsExists_PortNum(intPortNum%) Then
        Call SetErrCode(48, pErrCode)       ' 48:ロードポートは存在しない
        lngAns = 3                          ' 無効なデータまたは無効な引数
        strErrLogNum$ = strErrLogNum$ & "-22,"
    
    Else
        ' <CARRIERID>
        If strCarrier$ <> "" Then
            strCarrierID$ = Get_PortCarrierID(intPortNum%)
            
            ' キャリアIDが不一致
            If strCarrier$ <> Trim$(strCarrierID$) Then
                Call SetErrCode(50, pErrCode)       ' 50:キャリア不明
                lngAns = 3                          ' 無効なデータまたは無効な引数
                strErrLogNum$ = strErrLogNum$ & "-23,"
            End If
            
            ' 別のポートで同じキャリアIDが使用中
            If IsUsedSameCarrierID(intPortNum%, strCarrierID$) Then
                Call SetErrCode(50, pErrCode)       ' 50:キャリア不明
                lngAns = 3                          ' 無効なデータまたは無効な引数
                strErrLogNum$ = strErrLogNum$ & "-24,"
            End If
        End If
    End If
                
    If lngAns& = 0 Then
        'steven 20170807 top
        If Get_PortCarrierIDReadErr(intPortNum%) Then
            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
            lngAns = 2                          ' 現在実行できない
            strErrLogNum$ = strErrLogNum$ & "-26,"
        ElseIf Get_CarrierIDStatus(intPortNum%) = E_CarrierIDStatus.NoState Then
            ' キャリアオブジェクトを生成する
            Call Create_CarrierObject(intPortNum%, E_CarrierIDStatus.ID_VerificationOK, strCarrierID$)
    
        ' 指定ポートがキャリアID確認待ち状態かどうか判定する
        ElseIf Get_CarrierIDStatus(intPortNum%) = E_CarrierIDStatus.WaitingForHost Then
            Call Set_PortCarrierID(intPortNum%, strCarrierID$)
            Call Set_CarrierIDStatus(intPortNum%, E_CarrierIDStatus.ID_VerificationOK)
                   
        ' キャリアID確認待ち状態でない
        Else
            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
            lngAns = 2                          ' 現在実行できない
            strErrLogNum$ = strErrLogNum$ & "-25,"
        End If
        'steven 20170807 down
'''        If Get_CarrierIDStatus(intPortNum%) = E_CarrierIDStatus.NoState Then
'''            ' キャリアオブジェクトを生成する
'''            Call Create_CarrierObject(intPortNum%, E_CarrierIDStatus.ID_VerificationOK, strCarrierID$)
'''
'''        ' 指定ポートがキャリアID確認待ち状態かどうか判定する
'''        ElseIf Get_CarrierIDStatus(intPortNum%) = E_CarrierIDStatus.WaitingForHost Then
'''            Call Set_PortCarrierID(intPortNum%, strCarrierID$)
'''            Call Set_CarrierIDStatus(intPortNum%, E_CarrierIDStatus.ID_VerificationOK)
'''
'''        ' キャリアID確認待ち状態でない
'''        Else
'''            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
'''            lngAns = 2                          ' 現在実行できない
'''            strErrLogNum$ = strErrLogNum$ & "-25,"
'''        End If
                        
    End If
    
ExitFunc:
    If lngAns <> 0 Then
        ' Error Log
        Call zsubLogEx(strLog$, pList, "Ret:[" & lngAns & "] : " & strErrLogNum$, True)
    End If
    Set pOpal = Nothing
    On Error GoTo 0
    S3F17_ProceedWithCarierA& = lngAns
Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：S3F17_CancelCarrierAtPortA
' 機  能：キャリアキャリアキャンセル実行指示を処理する
' 引  数：StringListClass : ｱｲﾃﾑﾘｽﾄ
' 　　　：StringListClass : ｴﾗｰｺｰﾄﾞﾘｽﾄ
' 戻り値：Long : 結果 成功時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Function S3F17_CancelCarrierAtPortA(ByVal intPortNum As Integer, _
                                            ByRef pList As StringListClass, _
                                            ByRef pErrCode As StringListClass) As Long
    Dim lngAns              As Long
    Dim lngListCount        As Long
    Dim intIndex            As Integer
    Dim intLDPortNum        As Integer
    Dim intULDPortNum       As Integer
    Dim Lp1                 As Integer
    Dim intPortMax          As Integer
    Dim intGroupNum         As Integer
    Dim strLog              As String
    Dim strCarrierID        As String
    Dim strReadCarrierID    As String
    Dim strErrLogNum        As String
    Dim strCarrierSpec      As String

    strLog$ = "S3F17_CancelCarrierAtPortA"
    strErrLogNum$ = "ErrNum:"
    
    If Not IsExists_PortNum(intPortNum%) Then
        Call SetErrCode(48, pErrCode)       ' 48:ロードポートは存在しない
        lngAns = 3                          ' 無効なデータまたは無効な引数
        strErrLogNum$ = strErrLogNum$ & "-21,"
    
    Else
        ' <CARRIERID>
        strCarrierID$ = pList.Strings(0)
        
        ' キャリアIDが指定されている場合はダメ
        If strCarrierID$ <> "" Then
            Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
            lngAns = 3                          ' 無効なデータまたは無効な引数
            strErrLogNum$ = strErrLogNum$ & "-22,"
        End If
    End If
               
    If lngAns& = 0 Then
        ' 現在キャンセル可能ではない
        If Not IsPossible_CancelCarrier(intPortNum%) Then
            Call SetErrCode(16, pErrCode)           ' 16:処理の準備ができていない
            lngAns = 2                              ' 現在実行できない
            strErrLogNum$ = strErrLogNum$ & "-23,"
            
        ' キャンセル可能
        Else
            If Get_CarrierIDStatus(intPortNum%) = E_CarrierIDStatus.NoState Then
                ' キャンセル指示
                Call SetCsttirtIDSeq_CancelStep(intPortNum%)
                
            ElseIf Get_CarrierIDStatus(intPortNum%) <= E_CarrierIDStatus.WaitingForHost Then
                Call Set_CarrierIDStatus(intPortNum%, E_CarrierIDStatus.ID_VerificationFailed)
            
            ' Slot Map Verification Failedへ状態を移行する
            ElseIf Get_SlotMapState(intPortNum%) <= E_SlotMapState.WaitingForHost Then
                Call Set_SlotMapState(intPortNum%, E_SlotMapState.SlotMap_VerificationFailed)
            
            ElseIf Get_SlotMapState(intPortNum%) = E_SlotMapState.SlotMap_VerificationOK Then
                ' キャンセル指示
                Call SetMappingSeq_CancelStep(intPortNum%)
            
            Else
                Call SetErrCode(17, pErrCode)           ' 17:現行の状態に無効なコマンド
                lngAns = 2                              ' 現在実行できない
                strErrLogNum$ = strErrLogNum$ & "-24,"
            End If
        
        End If
        
    End If
            
ExitFunc:
    If lngAns <> 0 Then
        ' Error Log
        Call zsubLogEx(strLog$, pList, "Ret:[" & lngAns & "] : " & strErrLogNum$, True)
    End If
    On Error GoTo 0
    S3F17_CancelCarrierAtPortA& = lngAns
Exit Function

ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：S3F17_CancelCarrierA
' 機  能：キャリアキャリアキャンセル実行指示を処理する
' 引  数：StringListClass : ｱｲﾃﾑﾘｽﾄ
' 　　　：StringListClass : ｴﾗｰｺｰﾄﾞﾘｽﾄ
' 戻り値：Long : 結果 成功時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Function S3F17_CancelCarrierA(ByVal intPortNum As Integer, _
                                      ByRef pList As StringListClass, _
                                      ByRef pErrCode As StringListClass) As Long

    Dim blnRet              As Boolean
    Dim lngAns              As Long
    Dim lngListCount        As Long
    Dim intIndex            As Integer
    Dim intLDPortNum        As Integer
    Dim intULDPortNum       As Integer
    Dim Lp1                 As Integer
    Dim intPortMax          As Integer
    Dim intGroupNum         As Integer
    Dim strLog              As String
    Dim strCarrierID        As String
    Dim strCarrier          As String
    Dim strReadCarrierID    As String
    Dim strErrLogNum        As String
    
    strLog$ = "S3F17_CancelCarrierA"
    strErrLogNum$ = "ErrNum:"
    
    If Not IsExists_PortNum(intPortNum%) Then
        ' ポート番号が指定されていない場合はキャリアIDからポート番号を取得する
        If intPortNum% = 0 Then
            
            ' <CARRIERID>
            strCarrierID$ = pList.Strings(0)
            If strCarrierID$ = "" Then
                ' キャリアIDが指定されていない
                Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
                lngAns = 3                          ' 無効なデータまたは無効な引数
                strErrLogNum$ = strErrLogNum$ & "-31,"
            
            Else
                intPortNum% = GetPortNumber(strCarrierID$)
                If Not IsExists_PortNum(intPortNum%) Then
                    ' ポート番号が異常
                    Call SetErrCode(48, pErrCode)       ' 48:ロードポートは存在しない
                    lngAns = 3                          ' 無効なデータまたは無効な引数
                    strErrLogNum$ = strErrLogNum$ & "-32,"
                End If
            End If
            
        Else
            Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
            lngAns = 3                          ' 無効なデータまたは無効な引数
            strErrLogNum$ = strErrLogNum$ & "-33,"
        
        End If

    Else
        ' <CARRIERID>
        strCarrierID$ = pList.Strings(0)
        If strCarrierID$ <> "" Then
            strCarrier$ = Trim$(Get_PortCarrierID(intPortNum%))
            strCarrier$ = Replace(strCarrier$, " ", "") ' 20211020 allen modify
            strCarrier$ = frmMonitorMain.lblCID(intPortNum% - 1)
            ' キャリアIDが不一致
            If strCarrier$ <> "" And strCarrier$ <> strCarrierID$ Then
                Call SetErrCode(50, pErrCode)       ' 50:キャリア不明
                lngAns = 3                          ' 無効なデータまたは無効な引数
                strErrLogNum$ = strErrLogNum$ & "-34,"
            End If
        End If
    End If
               
    If lngAns& = 0 Then
        ' 現在キャンセル可能ではない
        If Not IsPossible_CancelCarrier(intPortNum%) Then
            Call SetErrCode(16, pErrCode)           ' 16:処理の準備ができていない
            lngAns = 2                              ' 現在実行できない
            strErrLogNum$ = strErrLogNum$ & "-35,"
            
        ' キャンセル可能
        Else
            If Get_CarrierIDStatus(intPortNum%) = E_CarrierIDStatus.NoState Then
                ' キャリアオブジェクトを生成する
                Call Create_CarrierObject(intPortNum%, E_CarrierIDStatus.ID_VerificationFailed, strCarrierID$)
        
            ElseIf Get_CarrierIDStatus(intPortNum%) <= E_CarrierIDStatus.WaitingForHost Then
                ' ID Verification Failedへ状態を移行する
                Call Set_CarrierIDStatus(intPortNum%, E_CarrierIDStatus.ID_VerificationFailed)
                        
            ElseIf Get_SlotMapState(intPortNum%) <= E_SlotMapState.WaitingForHost Then
                ' Slot Map Verification Failedへ状態を移行する
                Call Set_SlotMapState(intPortNum%, E_SlotMapState.SlotMap_VerificationFailed)
            
            ElseIf Get_SlotMapState(intPortNum%) = E_SlotMapState.SlotMap_VerificationOK Then
                ' キャンセル指示
                Call SetMappingSeq_CancelStep(intPortNum%)

            Else
                Call SetErrCode(17, pErrCode)           ' 17:現行の状態に無効なコマンド
                lngAns = 2                              ' 現在実行できない
                strErrLogNum$ = strErrLogNum$ & "-36,"
            End If
        
        End If
        
    End If
            
ExitFunc:
    If lngAns <> 0 Then
        ' Error Log
        Call zsubLogEx(strLog$, pList, "Ret:[" & lngAns & "] : " & strErrLogNum$, True)

'<--- 2018/12/21 J.Hsieh
    Else
         g_beCancelCst(intPortNum) = True
' --->
    
    End If
    On Error GoTo 0
    S3F17_CancelCarrierA& = lngAns
Exit Function

ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RecvChangeAccessCommand(S03F27)
' 機  能：ﾎｽﾄからキャリア実行指示を処理する
' 引  数：StringListClass : ｱｲﾃﾑﾘｽﾄ
'       ：StringListClass : ｴﾗｰﾎﾟｰﾄ番号
' 　　　：StringListClass : ｴﾗｰｺｰﾄﾞﾘｽﾄ
' 戻り値：Long : 結果 成功時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RecvChangeAccessCommand(ByRef pList As StringListClass, _
                                        ByRef pErrPortNo As StringListClass, _
                                        ByRef pErrCode As StringListClass) As Long
    Dim blnRet                  As Boolean
    Dim blnChanged              As Boolean
    Dim intAccessMode           As Integer
    Dim intPortNum              As Integer
    Dim intNum                  As Integer
    Dim Lp1                     As Long
    Dim Lp2                     As Long
    Dim lngListCount            As Long
    Dim lngAns                  As Long
    Dim lngPortCount            As Long
    Dim lngMax                  As Long
    Dim strLog                  As String
    Dim strErrLogNum            As String
    Dim pOpal                   As OpalClass
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "RecvChangeAccessCommand"
    strErrLogNum$ = "ErrNum:"
    
    Call pErrPortNo.Clear
    Call pErrCode.Clear
    
    Set pOpal = New OpalClass
    
    ' <PTN> ポートID
    lngListCount& = CLng(pList.Strings(1))

    If lngListCount& = 0 Then
        ' 全ポートのポート?を取得する
        lngPortCount& = CLng(g_typSystemParam.typWaferMax.intPortCount)
    Else
        ' 指示されたポート?を取得する
        lngPortCount& = lngListCount&
    End If
    
    ' On-Line Remote の場?のみ実行可能
    If Not fncGetOnLineStat(True) Then
        ' ｵﾝﾗｲﾝﾘﾓｰ???????(ｵﾝﾗｲﾝﾘﾓｰ??sｺﾏﾝﾄ??O)現在実行できない
        lngAns = 2                          ' 現在実行できない
        strErrLogNum$ = strErrLogNum$ & "-1:Not Remote,"
     
    ElseIf g_typSystemParam.typFunction.intOHTSupport% = 0 Then
        lngAns = 2                          ' 現在実行できない
        strErrLogNum$ = strErrLogNum$ & "-2:OHT Not Support,"
    
    End If
    
    If lngAns <> 0 Then

        For Lp1& = 0 To lngPortCount& - 1

            ' ポート番?を取得する
            If lngListCount& = 0 Then
                intPortNum% = CInt(Lp1& + 1)
            Else
                intPortNum% = CInt(pList.Strings(Lp1& + 2))
            End If
            
            Call pErrPortNo.Add(Str(intPortNum%))
            Call pErrCode.Add("17")             ' 17:現行の状態に無効なコマ?ド
            strErrLogNum$ = strErrLogNum$ & "-17:" & CStr(Lp1& + 1) & ","
        
        Next Lp1&
    
        GoSub ErrExit
    End If
    
    ' <ACCESSMODE>アクセス?ード
    intAccessMode% = pOpal.CIntDef(pList.Strings(0), -1)

    Select Case intAccessMode%

            ' アクセス?ードマニ?ア?
        Case 0
    
            blnRet = False

            For Lp1& = 0 To lngPortCount& - 1

                ' ポート番?を取得する
                If lngListCount& = 0 Then
                    intPortNum% = CInt(Lp1& + 1)
                Else
                    intPortNum% = CInt(pList.Strings(Lp1& + 2))
                End If
            
                lngMax& = CLng(g_typSystemParam.typWaferMax.intPortCount%)

                For Lp2& = 1 To lngMax&

                    If intPortNum% = g_typSystemParam.typLoadPort(Lp2&).intHostPortID% Then
                        intNum% = g_typSystemParam.typLoadPort(Lp2&).intPortNum%
                        Exit For
                    End If

                Next Lp2&
            
                ' List?が正しいかどうか判定する
                If IsExists_PortNum(intNum%) Then

                    ' ポート予約済み or OHT通信?
                    If Get_PortReserveState(intNum%) = E_PortReserveState.Reserved Or Get_OHTArrive(intNum%) Then
                        ' 変更不可
                        lngAns = 6          ' いずれかのポートは実行可能
                    Else
                        ' アクセス?ードをManualに変更する
                        'steven 20170816 top
'                        blnChanged = SetAccessModeChange(intNum%, False)
                        blnChanged = True
                        g_blnChangeMode(intNum%) = False
                        g_blnSetAscMode(intNum%) = True
                        'steven 20170816 down
                        If blnChanged Then
                            lngAns = 6          ' いずれかのポートは実行可能
                        Else
                            Call pErrPortNo.Add(CStr(intPortNum%))
                            Call pErrCode.Add("15")       ' 15:使用?
                            lngAns = 3                          ' 無効なデータまたは無効な引?
                        End If

                        blnRet = blnRet Or blnChanged
                                        
                    End If
                
                Else
                    Call pErrPortNo.Add(Str(intPortNum%))
                    Call pErrCode.Add("12")       ' 12:パ??ータが正しく指定されていない
                    lngAns = 3                          ' 無効なデータまたは無効な引?
                    strErrLogNum$ = strErrLogNum$ & "-11:" & CStr(Lp1& + 1) & ","
                End If
        
            Next Lp1&
        
            If blnRet Then
                If pErrPortNo.Count = 0 Then
                    ' エ?ーなしで実行済み
                    lngAns& = 0
                End If

                ' いずれかポートも実行可能できなければNGとする
            Else
                lngAns = 2                          ' 現在実行できない
                strErrLogNum$ = strErrLogNum$ & "-12,"
            End If
    
            ' アクセス?ードオート
        Case 1

            For Lp1& = 0 To lngPortCount& - 1

                ' ポート番?を取得する
                If lngListCount& = 0 Then
                    intPortNum% = CInt(Lp1& + 1)
                Else
                    intPortNum% = CInt(pList.Strings(Lp1& + 2))
                End If
            
                lngMax& = CLng(g_typSystemParam.typWaferMax.intPortCount%)

                For Lp2& = 1 To lngMax&

                    If intPortNum% = g_typSystemParam.typLoadPort(Lp2&).intHostPortID% Then
                        intNum% = g_typSystemParam.typLoadPort(Lp2&).intPortNum%
                        Exit For
                    End If

                Next Lp2&
            
                If IsExists_PortNum(intNum%) Then
                    If Get_PortReserveState(intNum%) = E_PortReserveState.Reserved Then
                        ' 変更不可
                        lngAns = 6          ' いずれかのポートは実行可能
                    Else
                        ' アクセス?ードをAutoに変更する
                        'steven 20170816 top
'                        blnChanged = SetAccessModeChange(intNum%, True)
                        blnChanged = True
                        g_blnChangeMode(intNum%) = True
                        g_blnSetAscMode(intNum%) = True
                        'steven 20170816 down

                        If blnChanged Then
                            lngAns = 6          ' いずれかのポートは実行可能
                        Else
                            Call pErrPortNo.Add(CStr(intPortNum%))
                            Call pErrCode.Add("15")       ' 15:使用?
                        End If

                        blnRet = blnRet Or blnChanged
                    
                    End If
                
                Else
                    Call pErrPortNo.Add(Str(intPortNum%))
                    Call pErrCode.Add("12")       ' 12:パ??ータが正しく指定されていない
                    lngAns = 3                          ' 無効なデータまたは無効な引?
                    strErrLogNum$ = strErrLogNum$ & "-13:" & CStr(Lp1& + 1) & ","
                End If
        
            Next Lp1&
        
            If blnRet Then
                If pErrPortNo.Count = 0 Then
                    ' エ?ーなしで実行済み
                    lngAns& = 0
                End If

                ' いずれかのポートも実行可能できなければNGとする
            Else
                lngAns = 2                          ' 現在実行できない
                strErrLogNum$ = strErrLogNum$ & "-14,"
            End If
                    
            ' アクセス?ード異常
        Case Else
           
            For Lp1& = 0 To lngPortCount& - 1

                ' ポート番?を取得する
                If lngListCount& = 0 Then
                    intPortNum% = CInt(Lp1& + 1)
                Else
                    intPortNum% = CInt(pList.Strings(Lp1& + 2))
                End If
            
                Call pErrPortNo.Add(Str(intPortNum%))
                Call pErrCode.Add("12")       ' 12:パ??ータが正しく指定されていない
                lngAns = 1                          ' 無効コマ?ド
                strErrLogNum$ = strErrLogNum$ & "-15:" & CStr(Lp1& + 1) & ","
        
            Next Lp1&
        
    End Select
    
ExitFunc:

    If lngAns <> 0 Then
        ' Error Log
        Call zsubLogEx(strLog$, pList, "Ret:[" & lngAns & "] : " & strErrLogNum$, True)
    End If

    Set pOpal = Nothing
    On Error GoTo 0
    RecvChangeAccessCommand& = lngAns
    Exit Function
ErrExit:
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitFunc
End Function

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
    
    Call GS_LogError("modCarrierCommandControl." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLogEx
' 機  能：ﾓｼﾞｭｰﾙ専用ﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String           : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：StringListClass  : ﾛｸﾞ文字列ﾘｽﾄ(詳細)
' 　  　：Boolean          : ｴﾗｰ用ﾌﾗｸﾞ
' status：新規作成
' ---------------------------------------------------------------------------
Private Sub zsubLogEx(ByVal strModName As String, _
                      ByRef pList As StringListClass, _
                      Optional ByVal strDesc As String = "", _
                      Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' 対象ﾃﾞｰﾀ無し
    If pList Is Nothing Then Exit Sub         ' 対象ﾘｽ???
    
    If strModName$ = "" Then Exit Sub         ' 対象ﾃﾞｰﾀ無し
    
    If blnErr Then
        strFail$ = ": ProcessFail "
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    strLog$ = "modCarrierCommandControl." & strLog$
    Call pList.Insert&(0, strLog$)
    
    Call GS_LogEvtEx(pList, blnErr)
    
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
    
    Call GS_LogEvt("modCarrierCommandControl." & strLog$, blnErr)
    
End Sub

