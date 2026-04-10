Attribute VB_Name = "modObjectCommandControl"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：オブジェクト制御モジュール
' ﾌｧｲﾙ正式名：modObjectCommandControl.bas
' ﾌｧｲﾙの説明：オブジェクト生成コマンドを制御する機能を提供するﾓｼﾞｭｰﾙ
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

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 外部提供 列挙定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Enum E_CJCmd     ' ｺﾝﾄﾛｰﾙｼﾞｮﾌﾞｺﾏﾝﾄﾞを示す列挙体 S16F27
    CJStart = 1     ' 1:ControlJob開始
    CJPause         ' 2:Control Jobの一時停止
    CJResume        ' 3:停止ControlJobの Executing状態への移行を要求
    CJCancel        ' 4:待ち行列からControlJobの削除を要求
    CJDeselect      ' 5:ControlJobの非選択を要求
    CJStop          ' 6:ControlJobの停止要求。材料のﾘｽｸなしでｼﾞｮﾌﾞを止めるために使う。
    CJAbort         ' 7:ControlJobの中断要求。故障中の装置上のｼﾞｮﾌﾞを止めるために使われる。
    CJHQQ           ' 8:特定のControlJobを次にSelectされたｺﾝﾄﾛｰﾙｼﾞｮﾌﾞとしての設定要求。
End Enum

Public Enum E_ProcessOrderMgmt
    Arrival = 1
    Optimize
    List            ' Infineon仕様では"3:List"を使用する
End Enum

Public Enum E_Action
    SaveJobs = 0
    RemoveJobs
End Enum

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' PRCMDNAME 関連定数 S16F5
Private Const MDEF_RPCMDNAME_ABORT      As String = "ABORT"     ' Infineonでは仕様から除外する
Private Const MDEF_RPCMDNAME_STOP       As String = "STOP"      ' Infineonでは仕様から除外する
Private Const MDEF_RPCMDNAME_CANCEL     As String = "CANCEL"    ' Infineonでは仕様から除外する
Private Const MDEF_RPCMDNAME_PAUSE      As String = "PAUSE"     ' Infineonでは仕様から除外する
Private Const MDEF_RPCMDNAME_RESUME     As String = "RESUME"    ' Infineonでは仕様から除外する
Private Const MDEF_RPCMDNAME_START      As String = "START"     ' Infineonでは仕様から除外する

    
' PeerGroup社製 DiDaCTｼﾐｭﾚｰﾀに合わせる
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RecvProcessJobMultiCreate(S16F15)
' 機  能：プロセスジョブを生成する
' 引  数：StringListClass : ｱｲﾃﾑﾘｽﾄ
' 戻り値：Long : 結果 成功時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'Public Function RecvProcessJobMultiCreate(ByVal lngRPJobCount As Long, _
'                                          ByVal pPRJOBID As StringListClass, _
'                                          ByVal pMF As StringListClass, _
'                                          ByVal pCarrierID As StringListClass, _
'                                          ByVal pSubstCountList As StringListClass, _
'                                          ByVal pSlotList As StringListClass, _
'                                          ByRef pSlotID() As StringListClass, _
'                                          ByVal pPRRecipeMethod As StringListClass, _
'                                          ByVal pRcpSpec As StringListClass, _
'                                          ByVal pPRProcessStart As StringListClass, _
'                                          ByRef pErrCode As StringListClass) As Boolean

Public Function RecvProcessJobMultiCreate(ByVal lngRPJobCount As Long, _
                                          ByVal pPRJOBID As StringListClass, _
                                          ByVal pMF As StringListClass, _
                                          ByVal pCarrierID As StringListClass, _
                                          ByVal pSubstCountList As StringListClass, _
                                          ByVal pSlotList As StringListClass, _
                                          ByRef pSlotID() As StringListClass, _
                                          ByVal pPRRecipeMethod As StringListClass, _
                                          ByVal pRcpSpec As StringListClass, _
                                          ByVal pPRProcessStart As StringListClass, _
                                          ByRef pErrCode As StringListClass, _
                                          ByVal pTPPID As StringListClass, _
                                          ByVal pTPPIDVALUE As StringListClass) As Boolean
    ' pTPPID, pTPPIDVALUE allen 20210811

    Dim blnPRProcessStart       As Boolean
    Dim intMF                   As Integer
    Dim intPRRecipeMethod       As Integer
    Dim intRecipeNum            As Integer
    Dim intBatchNum             As Integer
    Dim intPortNum              As Integer
    Dim intSlotNum              As Integer
    Dim lngAns                  As Long
    Dim Lp1                     As Long
    Dim Lp2                     As Long
    Dim Lp3                     As Long
    Dim lngWaferMax             As Long
    Dim lngListCount2           As Long
    Dim lngCount                As Long
    Dim lngSlotList             As Long
    Dim lngWorkCount            As Long
    Dim lngSlotNum              As Long
    Dim strLog                  As String
    Dim strPRJobID              As String
    Dim strCarrierID            As String
    Dim strSlotID               As String
    Dim strPPID                 As String
    Dim strErrLogNum            As String
    Dim blnCarrierIDOK          As Boolean
    Dim blnSlotIDOK             As Boolean
    Dim blnLinked               As Boolean
    Dim pWaferList              As StringListClass
    Dim pGlassList              As StringListClass
    Dim pPPIDList               As StringListClass

    Call Err.Clear
    On Error GoTo ErrExit

    strLog$ = "RecvProcessJobMultiCreate"
    Set pWaferList = New StringListClass
    Set pGlassList = New StringListClass
    Set pPPIDList = New StringListClass

    Call pErrCode.Clear
    strErrLogNum$ = "ErrNum:"
    
    ' On-Line Remote の場?のみ実行可能
    If Not fncGetOnLineStat(True) Then
        ' ｵﾝﾗｲﾝﾘﾓｰ???????(ｵﾝﾗｲﾝﾘﾓｰ??sｺﾏﾝﾄ??O)現在実行できない
        Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマ?ド
        lngAns = 1                          ' エ?ー
        strErrLogNum$ = strErrLogNum$ & "-1:No Remote,"
    End If
    
    'steven 20170810 top
    If Not fncGetAutoStartup Then
        Call SetErrCode(16, pErrCode)
        lngAns = 1
        strErrLogNum = strErrLogNum & "-5:Not AutoStartUp,"
    End If
    
    If fncGetTapeEmpty Then
        Call SetErrCode(64, pErrCode)
        lngAns = 1
        strErrLogNum = strErrLogNum & "-6:Tape is empty,"
    End If

    'steven 20170810 down
    
    ' プ?セスジ?ブIDが正常で?るかどうか判定する
    For Lp1& = 0 To lngRPJobCount - 1
        strPRJobID$ = pPRJOBID.Strings(Lp1&)

        If strPRJobID$ = "" Then
            Call SetErrCode(1, pErrCode)        ' 1;オブジェクト指定子?のオブジェクト不明
            lngAns = 1                          ' エ?ー
            strErrLogNum$ = strErrLogNum$ & "-2:Process Job ID NG,"
        Else
        
            ' プ?セスジ?ブIDが使用?かどうか判定する
            If IsUsed_PRJobID(strPRJobID$) Then
                Call SetErrCode(11, pErrCode)       ' 11:オブジェクト指定子が使用?
                lngAns = 1                          ' エ?ー
                strErrLogNum$ = strErrLogNum$ & "-3:Process Job ID Used,"
            End If
        End If

    Next Lp1&
        
    ' MFが13(キ??ア単位)かどうか判定する
    For Lp1& = 0 To lngRPJobCount - 1
        intMF = CInt(pMF.Strings(Lp1&))

        If intMF% <> 13 Then
            Call SetErrCode(14, pErrCode)       ' 14:要?されたオプシ??はサポートされていない
            lngAns = 1                          ' エ?ー
            strErrLogNum$ = strErrLogNum$ & "-4:MF <> 13,"
        End If

    Next Lp1&
        
    ' キ??アIDがLPキ??アと一致しているか判定する
    blnCarrierIDOK = True

    For Lp1& = 0 To lngRPJobCount - 1
        strCarrierID$ = pCarrierID.Strings(Lp1&)

        If strCarrierID$ = "" Then
            blnCarrierIDOK = False
            Call SetErrCode(12, pErrCode)       ' 12:パ??ータが正しく指定されていない
            lngAns = 1                          ' エ?ー
            strErrLogNum$ = strErrLogNum$ & "-11:LP Carreir ID NG,"
        Else
            ' キ??アIDが有効かどうか判定する
            intPortNum% = Check_CarrierID(strCarrierID$, intBatchNum%)

            If intPortNum% = 0 Then
                blnCarrierIDOK = False
                Call SetErrCode(12, pErrCode)       ' 12:パ??ータが正しく指定されていない
                lngAns = 1                          ' エ?ー
                strErrLogNum$ = strErrLogNum$ & "-12:LP Carrier ID Mathcing NG,"
            End If
        End If

    Next Lp1&
    
    ' 指定されたス?ット番?が1～25の範囲内で?るか判定する
    lngWaferMax& = CLng(DEF_HOST_WORK_MAX%)
    blnSlotIDOK = True
    lngCount = pSlotList.Count

    For Lp1 = 0 To lngCount - 1

        ' 指定されたス?ット番?が1～25の範囲内で?るか判定する
        If pSlotList.Strings(Lp1&) = "" Then
            ' 指定したス?ットが正しくない
            blnSlotIDOK = False
            Call SetErrCode(12, pErrCode)       ' 12:パ??ータが正しく指定されていない
            lngAns = 1                          ' エ?ー
            strErrLogNum$ = strErrLogNum$ & "-21:Slot NG SlotNo = Null,"
        
        Else
            lngSlotNum = CLng(pSlotList.Strings(Lp1&))

            ' 指定されたス?ット番?が範囲外
            If lngSlotNum = 0 Or lngWaferMax& < lngSlotNum Then
                blnSlotIDOK = False
                Call SetErrCode(12, pErrCode)       ' 12:パ??ータが正しく指定されていない
                lngAns = 1                          ' エ?ー
                strErrLogNum$ = strErrLogNum$ & "-22:SlotID NG SlotNo=" & CStr(lngSlotNum) & ","
            End If
        End If
        
    Next Lp1
    
    ' SlotIDに同じ番?が指定されていないか判定する
    lngCount = pSlotList.Count

    If lngCount > 1 Then

        For Lp1& = 0 To lngCount - 1
            strSlotID$ = pSlotList.Strings(Lp1&)

            For Lp2& = Lp1& + 1 To lngCount - 1

                If strSlotID$ = pSlotList.Strings(Lp2&) Then
                    blnSlotIDOK = False
                    Call SetErrCode(12, pErrCode)       ' 12:パ??ータが正しく指定されていない
                    lngAns = 1                          ' エ?ー
                    strErrLogNum$ = strErrLogNum$ & "-23:SlotID NG SlotNo=" & strSlotID$ & ","
                    Exit For
                End If

            Next Lp2&
        Next Lp1&

    End If
    
    If blnCarrierIDOK And blnSlotIDOK Then

        ' 指定されたｽﾛｯﾄに基板が?るか判定する
        For Lp1& = 0 To lngRPJobCount - 1
            lngWorkCount = pSubstCountList.Strings(Lp1&)

            For Lp2& = 0 To lngWorkCount - 1
                ' 指定されたｽﾛｯﾄ番?に基板がなかった
                intSlotNum = CInt(pSlotID(Lp1&).Strings(Lp2&))

                If GetSlotProcStatus(intPortNum%, intSlotNum) = 0 Then
                    Call SetErrCode(12, pErrCode)       ' 12:パ??ータが正しく指定されていない
                    lngAns = 1                          ' エ?ー
                    strErrLogNum$ = strErrLogNum$ & "-24:SlotID Maching NG SlotNo=" & CStr(intSlotNum) & ","
                End If

            Next Lp2&
        Next Lp1&

    End If
    
    If blnCarrierIDOK And blnSlotIDOK Then

        ' 指定されたｽﾛｯﾄがﾌﾟﾛｾｽｼﾞｮﾌﾞにﾘﾝ??????????????
        For Lp1& = 0 To lngRPJobCount - 1
            strCarrierID$ = pCarrierID.Strings(Lp1&)
            intPortNum% = Check_CarrierID(strCarrierID$, intBatchNum%)
            lngWorkCount = pSubstCountList.Strings(Lp1&)
            
            For Lp2& = 0 To lngWorkCount - 1
                intSlotNum = CInt(pSlotID(Lp1&).Strings(Lp2&))
                blnLinked = IsPJQueued(intPortNum%, intSlotNum)

                If blnLinked Then
                    ' ﾌﾟﾛｾｽｼﾞｮﾌﾞにﾘﾝ??????
                    Call SetErrCode(12, pErrCode)       ' 12:パ??ータが正しく指定されていない
                    lngAns = 1                          ' エ?ー
                    strErrLogNum$ = strErrLogNum$ & "-25:SlotID Maching NG SlotNo=" & CStr(intSlotNum) & ","
                End If

            Next Lp2&
        Next Lp1&
        
    End If
    
    ' RPRECIPEMETHODが正常かどうか判定する
    For Lp1& = 0 To lngRPJobCount - 1
        ' <RPRECIPEMETHOD>
        intPRRecipeMethod% = CInt("0" & pPRRecipeMethod.Strings(Lp1&))
        
        ' PRRECIPEMENTHODが1(Standard)ではない
        If intPRRecipeMethod% <> 1 Then
            Call SetErrCode(12, pErrCode)       ' 12:パ??ータが正しく指定されていない
            lngAns = 1                          ' エ?ー
            strErrLogNum$ = strErrLogNum$ & "-31:PRRECIPEMENTHOD <> 1,"
        End If
    
    Next Lp1&
        
    ' 指定された?シピが?置内に存在するかどうか判定する
    For Lp1& = 0 To lngRPJobCount - 1
        strPPID$ = pRcpSpec.Strings(Lp1)
        intRecipeNum% = zfunCheckPPID%(strPPID$)

        If intRecipeNum% = 0 Then
            ' PPIDが見つからない
            Call SetErrCode(21, pErrCode)       ' 21:?シピの指定に関連するエ?ー
            lngAns = 1                          ' エ?ー
            strErrLogNum$ = strErrLogNum$ & "-41: PPID NG PPID='" & strPPID$ & "',"
        Else
            pPPIDList.Add (strPPID$)
        End If

    Next Lp1&
        
    ' PRPROCESSSTARTが自動スタート(True)かどうか判定する
    For Lp1& = 0 To lngRPJobCount - 1
        ' <PRPROCESSSTART>
        blnPRProcessStart = CBool(pPRProcessStart.Strings(Lp1&))
        
        ' PRPROCESSSTARTが1(AutoStart)ではない
        If blnPRProcessStart <> True Then
            Call SetErrCode(12, pErrCode)       ' 12:パ??ータが正しく指定されていない
            lngAns = 1                          ' エ?ー
            strErrLogNum$ = strErrLogNum$ & "-51:PRPROCESSSTART <> True,"
        End If
        
    Next Lp1&
    
' 20230323 allen add
    Dim Sp() As String
    Dim Sp1() As String
    Sp() = (Split(pTPPID.CommaText, ","))
    Sp1() = (Split(pTPPIDVALUE.CommaText, ","))

    For Lp1& = 0 To lngRPJobCount - 1 ' 20230323 allen add

        '    Sp(Lp1&) = (Split(pTPPID.CommaText))
        ' allen 20210811 ***>
        If Sp(Lp1&) <> "" Then

            '    If pTPPID.CommaText <> "" Then ' 20230323 allen add
            'If pTPPID.Strings(Lp1%) <> "" Then ' 20230323 allen add
            Select Case Sp(Lp1&)

                    '        Select Case pTPPID.CommaText ' 20230323 allen add
                    '    Select Case pTPPID.Strings(Lp1%) ' 20230323 allen add
                Case "Laser Current Value"
        
                Case Else
                    Call SetErrCode(12, pErrCode)       ' 12:パ??ータが正しく指定されていない
                    lngAns = 1                          ' エ?ー
                    strErrLogNum$ = strErrLogNum$ & "-54:pTPPID Can Not Tuning,"
            
            End Select
    
            If Sp1(Lp1&) < 0 Or Sp1(Lp1&) > 60 Then
                '        If pTPPIDVALUE.CommaText < 0 Or pTPPIDVALUE.CommaText > 60 Then ' 20230323 allen add
                '        If pTPPIDVALUE.Strings(Lp1%) < 0 Or pTPPIDVALUE.Strings(Lp1%) > 60 Then ' 20230323 allen add
    
                Call SetErrCode(12, pErrCode)       ' 12:パ??ータが正しく指定されていない
                lngAns = 1                          ' エ?ー
                strErrLogNum$ = strErrLogNum$ & "-55:pTPPIDVALUE Over Range,"
            End If
            
            Else
            ' no tuning
        End If

    Next Lp1& ' 20230323 allen add

    ' ***>
        
    If lngAns = 0 Then

        ' プ?セスジ?ブ生成可能なスペースが?るかどうか判定する
        If lngRPJobCount > GetPRJobSpace() Then
            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマ?ド
            lngAns = 1                          ' エ?ー
            strErrLogNum$ = strErrLogNum$ & "-52:Process Job Create NG PRJob No Space,"
        
            ' 生成可能なスペースが?る
        Else

            ' プ?セスジ?ブ生成条?ではない
            If Not Check_CreatePRJob(intPortNum%) Then
                Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマ?ド
                lngAns = 1                          ' エ?ー
                strErrLogNum$ = strErrLogNum$ & "-53:Process Job Create NG Timing,"
            End If
        End If
    End If
    
    ' エ?ーなし
    If lngAns = 0 Then

        ' プ?セスジ?ブの生成??
        Call Create_PRJob_Remote(lngRPJobCount, intPortNum%, pCarrierID, pPRJOBID, pSubstCountList, pSlotList, pSlotID(), pPPIDList, pTPPID, pTPPIDVALUE) ' allen 20210811 ' pTPPID, pTPPIDVALUE
    End If

ExitFunc:

    If lngAns <> 0 Then
        ' Error Log
        Call zsubLogEx(strLog$, pPRJOBID, "Ret:[" & lngAns & "] : " & strErrLogNum$, True)
    End If

    Set pWaferList = Nothing
    Set pGlassList = Nothing
    Set pPPIDList = Nothing
    On Error GoTo 0
    RecvProcessJobMultiCreate = (lngAns = 0)
    Exit Function
ErrExit:
    Call SetErrCode(8, pErrCode)       '  8:シ?タックスエ?ー
    lngAns = 1                          ' エ?ー
    strErrLogNum$ = strErrLogNum$ & "-99,"
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitFunc
End Function

' PeerGroup社製 DiDaCTｼﾐｭﾚｰﾀに合わせる
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RecvCreateObjectRequest(S14F09)
' 機  能：オブジェクト生成要求
' 引  数：StringListClass : ｱｲﾃﾑﾘｽﾄ
' 戻り値：Long : 結果 成功時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RecvCreateObjectRequest(ByVal strObjType As String, _
                                         ByRef pITEM As StringListClass, _
                                         ByRef pList As StringListClass, _
                                         ByRef pCarrierID As StringListClass, _
                                         ByVal lngPRJobCount As Long, _
                                         ByRef pPRJOBID As StringListClass, _
                                         ByRef pErrCode As StringListClass) As Long
    
    Dim intPortNum              As Integer
    Dim intBatchNum             As Integer
    Dim intGrpNum               As Integer
    Dim intProcessOrderMgmt     As Integer
    Dim lngAns                  As Long
    Dim Lp1                     As Long
    Dim Lp2                     As Long
    Dim strLog                  As String
    Dim strItem                 As String
    Dim strCJID                 As String
    Dim strPJID                 As String
    Dim strLPCarrierID          As String
    Dim strUPCarrierID          As String
    Dim strGUPCarrierID         As String
    Dim strErrLogNum            As String
    Dim blnStartMethod          As Boolean
    Dim blnRet                  As Boolean
    Dim pOpal                   As OpalClass
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "RecvCreateObjectRequest"
    strErrLogNum$ = "ErrNum:"
    
    Set pOpal = New OpalClass
    
    ' On-Line Remote判定
    If Not fncGetOnLineStat(True) Then
        ' ｵﾝﾗｲﾝﾘﾓｰﾄでなかったら,(ｵﾝﾗｲﾝﾘﾓｰﾄ移行ｺﾏﾝﾄﾞ以外)現在実行できない
        Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
        lngAns = 1                          ' エラー
        strErrLogNum$ = strErrLogNum$ & "-1:No Remote,"
    End If
    
    ' OBJTYPE
    If UCase(strObjType$) <> UCase("ControlJob") Then
        Call SetErrCode(6, pErrCode)        ' 6:オブジェクトタイプ不明
        lngAns = 1                          ' エラー
        strErrLogNum$ = strErrLogNum$ & "-11:OBJTYPE <> 'CONTROL JOB',"
    End If
    
    ' ATTRID[0]が"ObjID"ではない
    strItem$ = UCase(pITEM.Strings(0))
    If strItem$ <> UCase("ObjID") Then
        Call SetErrCode(4, pErrCode)        ' 4:属性名称不明
        lngAns = 1                          ' エラー
        strErrLogNum$ = strErrLogNum$ & "-12:ATTRID[0] <> 'ObjID',"
    End If
    
    ' ATTRID[1]が"CarrierInputSpec"ではない
    strItem$ = UCase(pITEM.Strings(1))
    If strItem$ <> UCase("CarrierInputSpec") Then
        Call SetErrCode(4, pErrCode)        ' 4:属性名称不明
        lngAns = 1                          ' エラー
        strErrLogNum$ = strErrLogNum$ & "-13:ATTRID[1] <> 'CarrierInputSpec',"
    End If
    
    ' ATTRID[2]が"MtrlOutSpec"ではない
    strItem$ = UCase(pITEM.Strings(2))
    If strItem$ <> UCase("MtrlOutSpec") Then
        Call SetErrCode(4, pErrCode)        ' 4:属性名称不明
        lngAns = 1                          ' エラー
        strErrLogNum$ = strErrLogNum$ & "-14:ATTRID[2] <> 'MtrlOutSpec',"
    End If
    
    ' ATTRID[3]が"ProcessingCtrlSpec"ではない
    strItem$ = UCase(pITEM.Strings(3))
    If strItem$ <> UCase("ProcessingCtrlSpec") Then
        Call SetErrCode(4, pErrCode)        ' 4:属性名称不明
        lngAns = 1                          ' エラー
        strErrLogNum$ = strErrLogNum$ & "-15:ATTRID[3] <> 'ProcessingCtrlSpec',"
    End If
    
    ' ATTRID[4]が"ProcessingCtrlSpec"ではない
    strItem$ = UCase(pITEM.Strings(4))
    If strItem$ <> UCase("ProcessOrderMgmt") Then
        Call SetErrCode(4, pErrCode)        ' 4:属性名称不明
        lngAns = 1                          ' エラー
        strErrLogNum$ = strErrLogNum$ & "-16:ATTRID[4] <> 'ProcessOrderMgmt',"
    End If
    
    ' ATTRID[5]が"StartMethod"ではない
    strItem$ = UCase(pITEM.Strings(5))
    If strItem$ <> UCase("StartMethod") Then
        Call SetErrCode(4, pErrCode)        ' 4:属性名称不明
        lngAns = 1                          ' エラー
        strErrLogNum$ = strErrLogNum$ & "-17:ATTRID[5] <> 'StartMethod',"
    End If
    
    ' Control Job ID 異常
    strCJID$ = pList.Strings(0)
    If strCJID$ = "" Then
        Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
        lngAns = 1                          ' エラー
        strErrLogNum$ = strErrLogNum$ & "-21:Control Job ID NG,"
    Else
        ' Control Job IDが使用中かどうか判定する
        If IsUsed_CtrlJobID(strCJID$) Then
            Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-22:Control Job ID Used,"
        End If
    End If
    
    ' LP Carrier ID が正しいかどうか判定する
    strLPCarrierID$ = pCarrierID.Strings(0)
    If strLPCarrierID$ = "" Then
        Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
        lngAns = 1                          ' エラー
        strErrLogNum$ = strErrLogNum$ & "-31:LP Carrier ID NG,"
    End If
    
    ' UPはないので、NULLにする
    strUPCarrierID = ""
    
    ' GUP Carrier ID が正しいかどうか判定する
    strGUPCarrierID$ = pCarrierID.Strings(2)
    If strGUPCarrierID$ <> "" And strGUPCarrierID$ = strLPCarrierID$ Then
        Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
        lngAns = 1                          ' エラー
        strErrLogNum$ = strErrLogNum$ & "-33:LP Carrier ID = GUP Carrier ID,"
    End If
        
    intPortNum% = Check_CarrierID(strLPCarrierID$, intBatchNum%)
    If intBatchNum% = 0 Then
        Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
        lngAns = 1                          ' エラー
        strErrLogNum$ = strErrLogNum$ & "-35:LP No Carrier Batch No.0,"
    End If
    
    ' プロセスジョブIDが正しいかどうか判定する
    If lngPRJobCount < 1 Or 25 < lngPRJobCount Then
        Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
        lngAns = 1                          ' エラー
        strErrLogNum$ = strErrLogNum$ & "-41:PRJob Count NG,"
    Else
        For Lp1 = 0 To lngPRJobCount - 1
            strPJID$ = pPRJOBID.Strings(Lp1)
            If strPJID$ = "" Then
                Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
                lngAns = 1                          ' エラー
                strErrLogNum$ = strErrLogNum$ & "-42:PRJob ID NG,"
            
            Else
                ' プロセスジョブIDが使用可能かどうか判定する
                If Not IsUsed_PRJobID(strPJID$) Then
                    Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
                    lngAns = 1                          ' エラー
                    strErrLogNum$ = strErrLogNum$ & "-43:PRJob ID Used,"
                End If
            End If
        Next Lp1
        
        ' 同じジョブIDが指定されていないか判定する
        For Lp1 = 0 To lngPRJobCount - 1
            strPJID$ = pPRJOBID.Strings(Lp1)
            For Lp2 = Lp1 + 1 To lngPRJobCount - 1
                If strPJID$ = pPRJOBID.Strings(Lp2) Then
                    Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
                    lngAns = 1                          ' エラー
                    strErrLogNum$ = strErrLogNum$ & "-44:PRJob ID Samed,"
                End If
            Next Lp2
        Next Lp1
    End If
        
    ' ATTRDATA5 3:LIST  ' Infineon仕様
    intProcessOrderMgmt% = pOpal.CIntDef(pList.Strings(1), -1)
    If intProcessOrderMgmt% <> E_ProcessOrderMgmt.List Then
        Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
        lngAns = 1                          ' エラー
        strErrLogNum$ = strErrLogNum$ & "-51:ATTRDATA5 <> '3:LIST',"
    End If
    
    ' ATTRDATA6 (TRUE:Auto Start or FALSE:User Start)ではない
    blnRet = pOpal.IsBoolean(pList.Strings(2))
    If blnRet Then
        blnStartMethod = CBool(pList.Strings(2))
    Else
        Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
        lngAns = 1                          ' エラー
        strErrLogNum$ = strErrLogNum$ & "-52:ATTRDATA6 <> 'TRUE or FALSE',"
    End If
    
    ' CJCreate条件判定を行う
    If intBatchNum% > 0 Then
        If Not IsPossible_CreateNewObject(intPortNum%) Then
            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-71:CJ Create NG Timing,"
        End If
    End If
    
    If lngAns& = 0 Then
        ' バッチデータを書き込む
        lngAns& = RecvHostCmd_ExecData(intPortNum%, intBatchNum%, strCJID$, CInt(lngPRJobCount), pPRJOBID)
        
        If lngAns& = 0 Then
            ' オブジェクト生成処理を行う
            intGrpNum% = g_typSystemParam.typLoadPort(intPortNum%).intPortGroup%
            Call Create_CtrlJob_Remote(intGrpNum%, intPortNum, intBatchNum%, strCJID$, _
                                       CInt(lngPRJobCount), pPRJOBID, _
                                       strLPCarrierID$, strUPCarrierID, strGUPCarrierID, blnStartMethod)
        Else
            Call SetErrCode(9, pErrCode)        ' 9:検証エラー
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-72:CJ Create NG,"
        End If
        
    End If
                
ExitFunc:
    If lngAns <> 0 Then
        ' Error Log
        Call zsubLogEx(strLog$, pList, "Ret:[" & lngAns & "] : " & strErrLogNum$, True)
    End If
    Set pOpal = Nothing
    On Error GoTo 0
    RecvCreateObjectRequest& = lngAns&
Exit Function
ErrExit:
    Call SetErrCode(8, pErrCode)       '  8:シンタックスエラー
    lngAns = 1                          ' エラー
    strErrLogNum$ = strErrLogNum$ & "-99,"
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc
End Function

'steven 20170727 top [s16f5]
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RecvProcessJobCommandRequest(S16F5)
' 機  能：プロセスジョブを生成する
' 引  数：StringListClass : ｱｲﾃﾑﾘｽﾄ


' 戻り値：Long : 結果 成功時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RecvProcessJobCommandRequest(ByRef pList As StringListClass, _
                                             ByRef pErrCode As StringListClass) As Boolean
    
    Dim blnCmdItem              As Boolean
    Dim intBatchNum             As Integer
    Dim intGroupNum             As Integer
    Dim lngAns                  As Long
    Dim Lp1                     As Long
    Dim lngListCount            As Long
    Dim strLog                  As String
    Dim strDataID               As String
    Dim strPRJobID              As String
    Dim strPRJobCmd             As String
    Dim strErrLogNum            As String
    Dim ePJState                As E_PJ_State
    Dim eCJState                As E_CJ_State
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "RecvProcessJobCommandRequest"
    
    Call pErrCode.Clear
    strErrLogNum$ = "ErrNum:"
    
    ' On-Line Remote の場?のみ実行可能
    If Not fncGetOnLineStat(True) Then
        ' ｵﾝﾗｲﾝﾘﾓｰ???????(ｵﾝﾗｲﾝﾘﾓｰ??sｺﾏﾝﾄ??O)現在実行できない
        Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマ?ド
        lngAns = 1                          ' エ?ー
        strErrLogNum$ = strErrLogNum$ & "-1: No Remote,"
    End If
    
    ' Process Job ID判定
    strPRJobID$ = pList.Strings(1)
    
    If strPRJobID$ = "" Then
        ' パ??ータ異常
        Call SetErrCode(12, pErrCode)       ' 12:パ??ータが正しく指定されていない
        lngAns = 1                          ' エ?ー
        strErrLogNum$ = strErrLogNum$ & "-3:PRJOBID NG,"
    End If
    
    ' Process Job Command判定
    strPRJobCmd$ = pList.Strings(2)

    Select Case strPRJobCmd$

        Case MDEF_RPCMDNAME_CANCEL$, MDEF_RPCMDNAME_STOP
            blnCmdItem = True   ' コマ?ド名は正常
        
        Case Else
            blnCmdItem = False  ' コマ?ド名は異常
            ' パ??ータ異常
            Call SetErrCode(12, pErrCode)       ' 12:パ??ータが正しく指定されていない
            lngAns = 1                          ' エ?ー
            strErrLogNum$ = strErrLogNum$ & "-4:PRCMDNAME NG,"
    End Select
    
    ' コマ?ド受付判定
    If blnCmdItem Then
        intBatchNum% = Get_PJStatus(strPRJobID$, ePJState)

        If intBatchNum% = 0 Then
            ' 指定したPJIDが使われていない
            Call SetErrCode(12, pErrCode)       ' 12:パ??ータが正しく指定されていない
            lngAns = 1                          ' エ?ー
            strErrLogNum$ = strErrLogNum$ & "-5:Process Job ID Nothing,"
                
        Else

            eCJState = Get_CJStatus(intBatchNum%)
            If strPRJobCmd$ = MDEF_RPCMDNAME_CANCEL$ Then

                ' PJ Create受信後でCJ Create受信前で?るか判定する
                If ePJState = E_PJ_State.Queued And eCJState = E_CJ_State.NoState Then
                    ' PJ No Stateへ移行する
                    Call Set_PJStatus(strPRJobID$, E_PJ_State.NoState)
                    ' キ??アはそのままで、プ?セスジ?ブだけ削?する
                    '                Call Clear_ProcessData(intBatchNum%)
                
                    ' キ??セ?不可
                Else
                    Call SetErrCode(27, pErrCode)       ' 27:ジ?ブの取消し
                    lngAns = 1                          ' エ?ー
                    strErrLogNum$ = strErrLogNum$ & "-21:CANCEL NG [ PJ <> Queued ][ CJ <> NoState ],"
                End If

            ElseIf strPRJobCmd$ = MDEF_RPCMDNAME_STOP Then
                ' PJ Create受信後でCJ Create受信前で?るか判定する
                If ePJState = E_PJ_State.Queued And eCJState = E_CJ_State.NoState Then
                    ' PJ No Stateへ移行する
                    Call Set_PJStatus(strPRJobID$, E_PJ_State.NoState)
                    ' キ??アはそのままで、プ?セスジ?ブだけ削?する
                    '                Call Clear_ProcessData(intBatchNum%)
                
                    ' キ??セ?不可
                Else
                    Call SetErrCode(26, pErrCode)       ' 27:ジ?ブの取消し
                    lngAns = 1                          ' エ?ー
                    strErrLogNum$ = strErrLogNum$ & "-22:STOP NG [ PJ <> Queued ][ CJ <> NoState ],"
                End If
            End If
            
        End If
    End If
    
ExitFunc:

    If lngAns <> 0 Then
        ' Error Log
        Call zsubLogEx(strLog$, pList, "Ret:[" & lngAns & "] : " & strErrLogNum$, True)
    End If

    On Error GoTo 0
    RecvProcessJobCommandRequest = (lngAns = 0)
    Exit Function
ErrExit:
    Call SetErrCode(8, pErrCode)       '  8:シ?タックスエ?ー
    lngAns = 1                          ' エ?ー
    strErrLogNum$ = strErrLogNum$ & "-99,"
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
    GoTo ExitFunc
End Function
'steven 20170727 down


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RecvControlJobCommandRequest(S16F27)
' 機  能：オブジェクト生成要求
' 引  数：StringListClass : ｱｲﾃﾑﾘｽﾄ
' 戻り値：Long : 結果 成功時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RecvControlJobCommandRequest(ByRef pITEM As StringListClass, _
                                             ByRef pList As StringListClass, _
                                             ByRef pErrCode As StringListClass) As Long
                                        
    Dim intCtrlJobCmd           As Integer
    Dim intBatchNum             As Integer
    Dim intGroupNum             As Integer
    Dim intCpVal                As Integer
    Dim intCJIndex              As Integer
    Dim lngAns                  As Long
    Dim strLog                  As String
    Dim strItem                 As String
    Dim strCtrlJobID            As String
    Dim strErrLogNum            As String
    Dim blnRet                  As Boolean
    Dim eCJState                As E_CJ_State
    Dim ePJState                As E_PJ_State
    Dim pOpal                   As OpalClass
    
    Call Err.Clear
    On Error GoTo ErrExit
    Set pOpal = New OpalClass
    
    strLog$ = "RecvControlJobCommandRequest"
    strErrLogNum$ = "ErrNum:"
       
    ' On-Line Remote判定
    If Not fncGetOnLineStat(True) Then
        ' ｵﾝﾗｲﾝﾘﾓｰﾄでなかったら,(ｵﾝﾗｲﾝﾘﾓｰﾄ移行ｺﾏﾝﾄﾞ以外)現在実行できない
        Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
        lngAns = 1                          ' エラー
        strErrLogNum$ = strErrLogNum$ & "-1:No Remote"
        GoSub ExitFunc
    End If
    
    ' Control Job ID 判定
    strCtrlJobID$ = pList.Strings(0)
    If strCtrlJobID$ = "" Then
        Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
        lngAns = 1                          ' エラー
        strErrLogNum$ = strErrLogNum$ & "-2:Control Job ID NG"
        GoSub ExitFunc
    Else
        blnRet = IsUsed_CtrlJobID(strCtrlJobID$)
        If Not blnRet Then
            Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-3:Control Job ID Nothing"
            GoSub ExitFunc
        End If
    End If
    
    ' <CTRLJOBCMD>を取得する
    intCtrlJobCmd% = pOpal.CIntDef(pList.Strings(1), -1)
    
    ' <CPVAL>の値を取得する
    If pITEM.Count > 0 Then
        strItem$ = pITEM.Strings(0)
        If pList.Count = 3 Then
            intCpVal = pOpal.CIntDef(pList.Strings(2), -1)
        End If
    Else
        strItem$ = ""
    End If
    
    ' 受信したコマンドが対応しているかどうか判定する
    Select Case intCtrlJobCmd%
    ' CJStart
    Case E_CJCmd.CJStart, E_CJCmd.CJPause, E_CJCmd.CJResume
        ' 処理なし
    
    ' CJStop, CJAbort, CJCancel
    Case E_CJCmd.CJStop, E_CJCmd.CJAbort, E_CJCmd.CJCancel
        If UCase(strItem$) <> UCase("Action") Then
            Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-11:CPNAME <> 'Action'"
            GoSub ExitFunc
        End If
        
        ' Infineon仕様では"1:REMOVEJOBS"のみ使用する。"0:SAVEJOBS"は使用しない
        If intCpVal% <> CInt(E_Action.RemoveJobs) Then
            Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-12:CTLJOBCMD NG"
            GoSub ExitFunc
        End If
    
    ' CJCancel, CJDeselect, CJHQQ
    Case E_CJCmd.CJCancel, E_CJCmd.CJDeselect, E_CJCmd.CJHQQ
        
        Call SetErrCode(14, pErrCode)       ' 14:要求されたオプションはサポートされていない
        lngAns = 1                          ' エラー
        strErrLogNum$ = strErrLogNum$ & "-13:CTLJOBCMD Not Supported"
        GoSub ExitFunc
    
    ' 受信コマンド異常
    Case Else
        Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
        lngAns = 1                          ' エラー
        strErrLogNum$ = strErrLogNum$ & "-14:CTLJOBCMD NG"
        GoSub ExitFunc
    End Select
        
    ' 受信コマンドの処理
    Select Case intCtrlJobCmd%
    ' CJStartコマンド受信
    Case E_CJCmd.CJStart
        ' CJ Start待ちのジョブが存在するか判定する
        If IsCJState_WaitingForStart(strCtrlJobID$, intCJIndex%) Then
            ' CJ Executingへ移行する
            Call Set_CtrlJobState(intCJIndex%, E_CJ_State.Executing)
        
        Else
            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-21:CJ START NG"
            GoSub ExitFunc
        End If
    
    ' CJAbortコマンド受信
    Case E_CJCmd.CJAbort
        ' Ins. 2014/11/06 by Y.Tanabe ***>
        ' 自動起動中
        If Not fncGetAutoStartup() Then
            Call SetErrCode(25, pErrCode)       ' 25:ジョブの中断
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-31:CJ ABORT NG"
            GoSub ExitFunc
        End If
        ' <***
    
        ' 基板動作指示変更中かどうか判定する
        If IsChanging_WaferOutChgReq() Then
            Call SetErrCode(25, pErrCode)       ' 25:ジョブの中断
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-32:CJ ABORT NG"
            GoSub ExitFunc
        End If
    
        ' ｺﾝﾄﾛｰﾙｼﾞｮﾌﾞが存在するか判定する
        blnRet = Get_CJState(strCtrlJobID$, eCJState, intCJIndex%)
        If Not blnRet Then
            Call SetErrCode(25, pErrCode)       ' 25:ジョブの中断
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-33:CJ ABORT NG [No CtrlJobID]"
            GoSub ExitFunc
        End If
        
        ' Ins. 2015/11/25 by Y.Tanabe**>
        If eCJState = E_CJ_State.Queued Then
            ' Cancelできるﾌﾟﾛｾｽｼﾞｮﾌﾞがあるか判定する
            blnRet = Set_CJLinkRPJobCancel(intCJIndex%)
            If Not blnRet Then
                Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
                lngAns = 1                          ' エラー
                strErrLogNum$ = strErrLogNum$ & "-34:CJ ABORT NG [CANCEL NG]"
                GoSub ExitFunc
            End If
            
            ' Ins. 2015/12/03 by Y.Tanabe ===>
            ' CJ Completeの条件をCJ Abortへ設定する
            Call Set_CJCompleteCondition(intCJIndex%, E_CJCompleteState.Recv_CJAbort)
            ' <===
        Else
        ' <***
            ' 中断できるﾌﾟﾛｾｽｼﾞｮﾌﾞがあるか判定する
            blnRet = Set_CJLinkRPJobAbort(intCJIndex%)
            If Not blnRet Then
                Call SetErrCode(25, pErrCode)       ' 25:ジョブの中断
                lngAns = 1                          ' エラー
                strErrLogNum$ = strErrLogNum$ & "-35:CJ ABORT NG [No PRJobID]"
                GoSub ExitFunc
            End If
            
            ' CJ Completeの条件をCJ Abortへ設定する
            Call Set_CJCompleteCondition(intCJIndex%, E_CJCompleteState.Recv_CJAbort)
            
            ' PJ Abortingかどうか判定する
            If IsAborting_CJLinkRPJob(intCJIndex%) Then
                ' 基板取り出し指示変更要求を設定する
                Call Set_WaferOutChgReq(intCJIndex%)
            End If
        ' Ins. 2015/11/25 by Y.Tanabe**>
        End If
        ' <***
    
    ' CJStopコマンド受信
    Case E_CJCmd.CJStop
        ' Ins. 2014/11/06 by Y.Tanabe ***>
        ' 自動起動中
        If Not fncGetAutoStartup() Then
            Call SetErrCode(26, pErrCode)       ' 26:ジョブの停止
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-41:CJ STOP NG"
            GoSub ExitFunc
        End If
        ' <***
        
        ' 基板動作指示変更中かどうか判定する
        If IsChanging_WaferOutChgReq() Then
            Call SetErrCode(26, pErrCode)       ' 26:ジョブの停止
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-42:CJ STOP NG"
            GoSub ExitFunc
        End If
        
        ' ｺﾝﾄﾛｰﾙｼﾞｮﾌﾞが存在するか判定する
        blnRet = Get_CJState(strCtrlJobID$, eCJState, intCJIndex%)
        If Not blnRet Then
            Call SetErrCode(26, pErrCode)       ' 26:ジョブの停止
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-43:CJ STOP NG [No CtrlJobID]"
            GoSub ExitFunc
        End If
        
        ' Ins. 2015/11/25 by Y.Tanabe**>
        If eCJState = E_CJ_State.Queued Then
            ' Cancelできるﾌﾟﾛｾｽｼﾞｮﾌﾞがあるか判定する
            blnRet = Set_CJLinkRPJobCancel(intCJIndex%)
            If Not blnRet Then
                Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
                lngAns = 1                          ' エラー
                strErrLogNum$ = strErrLogNum$ & "-44:CJ STOP NG [CANCEL NG]"
                GoSub ExitFunc
            End If
            
            ' Ins. 2015/12/03 by Y.Tanabe ===>
            ' CJ Completeの条件をCJ Stopへ設定する
            Call Set_CJCompleteCondition(intCJIndex%, E_CJCompleteState.Recv_CJStop)
            ' <===
        Else
        ' <***
            ' 停止できるﾌﾟﾛｾｽｼﾞｮﾌﾞがあるか判定する
            blnRet = Set_CJLinkRPJobStop(intCJIndex%)
            If Not blnRet Then
                Call SetErrCode(26, pErrCode)       ' 26:ジョブの停止
                lngAns = 1                          ' エラー
                strErrLogNum$ = strErrLogNum$ & "-45:CJ STOP NG [No PRJobID]"
                GoSub ExitFunc
            End If
            
            ' CJ Completeの条件をCJ Stopへ設定する
            Call Set_CJCompleteCondition(intCJIndex%, E_CJCompleteState.Recv_CJStop)
            
            ' PJ Stoppingかどうか判定する
            If IsStopping_CJLinkRPJob(intCJIndex%) Then
                ' 基板取り出し指示変更要求を設定する
                Call Set_WaferOutChgReq(intCJIndex%)
            End If
        ' Ins. 2015/12/01 by Y.Tanabe ***>
        End If
        ' <***
        
    ' Ins. 2015/10/01 by Y.Tanabe ***>
    ' CJPauseコマンド受信
    Case E_CJCmd.CJPause    ' コントロールジョブを一時停止する
        ' 自動起動中
        If Not fncGetAutoStartup() Then
            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-51:CJ PAUSE NG"
            GoSub ExitFunc
        End If
        
        ' 基板動作指示変更中かどうか判定する
        If IsChanging_WaferOutChgReq() Then
            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンドし
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-52:CJ PAUSE NG"
            GoSub ExitFunc
        End If
        
        ' ｺﾝﾄﾛｰﾙｼﾞｮﾌﾞが存在するか判定する
        blnRet = Get_CJState(strCtrlJobID$, eCJState, intCJIndex%)
        If Not blnRet Then
            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-53:CJ PAUSE NG [No CtrlJobID]"
            GoSub ExitFunc
        End If
        
        ' EXECUTING状態かどうか判定する
        If eCJState <> E_CJ_State.Executing Then
            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-54:CJ PAUSE NG [Not Executing]"
            GoSub ExitFunc
        End If
        
        blnRet = Set_CJLinkRPJobPause(intCJIndex%)
        If Not blnRet Then
            Call SetErrCode(26, pErrCode)       ' 26:ジョブの停止
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-55:CJ PAUSE NG [No PRJobID]"
            GoSub ExitFunc
        End If
        
        ' CJ Pauseへ移行
        Call Set_CtrlJobState(intCJIndex%, E_CJ_State.Paused)
        
        ' 基板取り出し指示変更要求を設定する
        Call Set_WaferOutChgReq(intCJIndex%)
        
    ' CJResumeコマンド受信
    Case E_CJCmd.CJResume   ' 停止中のコントロールジョブを再開する
        ' 自動起動中
        If Not fncGetAutoStartup() Then
            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-61:CJ RESUME NG"
            GoSub ExitFunc
        End If
        
        ' 基板動作指示変更中かどうか判定する
        If IsChanging_WaferOutChgReq() Then
            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンドし
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-62:CJ RESUME NG"
            GoSub ExitFunc
        End If
        
        ' ｺﾝﾄﾛｰﾙｼﾞｮﾌﾞが存在するか判定する
        blnRet = Get_CJState(strCtrlJobID$, eCJState, intCJIndex%)
        If Not blnRet Then
            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-63:CJ RESUME NG [No CtrlJobID]"
            GoSub ExitFunc
        End If
        
        ' EXECUTING状態かどうか判定する
        If eCJState <> E_CJ_State.Paused Then
            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-64:CJ RESUME NG [Not Paused]"
            GoSub ExitFunc
        End If
        
        blnRet = Set_CJLinkRPJobResume(intCJIndex%)
        If Not blnRet Then
            Call SetErrCode(26, pErrCode)       ' 26:ジョブの停止
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-65:CJ RESUME NG [No PRJobID]"
            GoSub ExitFunc
        End If
        
        ' CJ Executingへ移行
        Call Set_CtrlJobState(intCJIndex%, E_CJ_State.Executing)
        
        ' 基板取り出し指示変更要求を設定する
        Call Set_WaferOutChgReq(intCJIndex%)
            
    ' CJCancelコマンド受信
    Case E_CJCmd.CJCancel   ' 指定のジョブをキューから外す
        ' ｺﾝﾄﾛｰﾙｼﾞｮﾌﾞが存在するか判定する
        blnRet = Get_CJState(strCtrlJobID$, eCJState, intCJIndex%)
        If Not blnRet Then
            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-71:CJ CANCEL NG [No CtrlJobID]"
            GoSub ExitFunc
        End If
        
        If eCJState <> E_CJ_State.Queued Then
            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-72:CJ CANCEL [Not CJ Queued]"
            GoSub ExitFunc
        End If
        
        ' Cancelできるﾌﾟﾛｾｽｼﾞｮﾌﾞがあるか判定する
        blnRet = Set_CJLinkRPJobCancel(intCJIndex%)
        If Not blnRet Then
            Call SetErrCode(17, pErrCode)       ' 17:現行の状態に無効なコマンド
            lngAns = 1                          ' エラー
            strErrLogNum$ = strErrLogNum$ & "-73:CJ CANCEL NG [No PRJobID]"
            GoSub ExitFunc
        End If
        
        ' Ins. 2015/12/03 by Y.Tanabe ===>
        ' CJ Completeの条件をCJ Stopへ設定する
        Call Set_CJCompleteCondition(intCJIndex%, E_CJCompleteState.Recv_CJStop)
        ' <===
    ' <***
                 
    End Select
    
ExitFunc:
    If lngAns <> 0 Then
        ' Error Log
        Call zsubLogEx(strLog$, pList, "Ret:[" & lngAns & "] : " & strErrLogNum$, True)
    End If

    Set pOpal = Nothing
    On Error GoTo 0
    RecvControlJobCommandRequest = lngAns&
Exit Function
ErrExit:
    Call SetErrCode(8, pErrCode)       '  8:シンタックスエラー
    lngAns = 1                          ' エラー
    strErrLogNum$ = strErrLogNum$ & "-99,"
    Call zsubErrLog(strLog$, Err.Number&, Err.Source$, Err.Description$)
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RecvGetAttrRequest(S14F1)
' 機  能：属性取得要求
' 引  数：StringListClass : ｱｲﾃﾑﾘｽﾄ
' 戻り値：Long : 結果 成功時:0, 失敗時:n
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RecvGetAttrRequest(ByRef pITEM As StringListClass, _
                                   ByRef pList As StringListClass, _
                                   ByRef pObjID As StringListClass, _
                                   ByRef pCJState As StringListClass, _
                                   ByRef pErrCode As StringListClass) As Long
    Dim blnRet          As Boolean
    Dim Lp1             As Long
    Dim lngCount        As Long
    Dim lngObjCount     As Long
    Dim eCJState        As E_CJ_State
    Dim lngAns          As Long
    Dim strObjSpec      As String
    Dim strObjType      As String
    Dim strAttrID       As String
    Dim strObjID        As String
    Dim strErrLogNum    As String
    Dim strLog          As String
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    strLog$ = "RecvGetAttrRequest"
    
    Call pErrCode.Clear
    
    strErrLogNum$ = "ErrNum:"
    
    ' <OBJSPEC>は何でもよい
    strObjSpec$ = pList.Strings(0)
                                   
    ' <OBJTYPE>
    strObjType$ = UCase(pITEM.Strings(0))
    If strObjType$ <> UCase("ControlJob") Then
        Call SetErrCode(6, pErrCode)       ' 6:オブジェクトタイプ不明
        lngAns = 1                          ' 1:エラー
        strErrLogNum$ = strErrLogNum$ & "-1,"
    End If
    
    ' <ATTRID>
    strAttrID$ = pITEM.Strings(1)
    If strAttrID$ <> "State" Then
        Call SetErrCode(4, pErrCode)       ' 4:属性名称不明
        lngAns = 1                          ' 1:エラー
        strErrLogNum$ = strErrLogNum$ & "-2,"
    End If
    
    
    If lngAns = 0 Then
        ' <OBJID>
        lngCount& = pList.Strings(1)
        ' L,0の場合
        If lngCount& = 0 Then
            lngObjCount& = Get_NowCJData(pObjID, pCJState)
                
        ' L,nの場合
        Else
            For Lp1& = 0 To lngCount& - 1
                strObjID$ = pList.Strings(2 + Lp1&)
                If strObjID$ = "" Then
                    Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
                    lngAns = 1                          ' 1:エラー
                    strErrLogNum$ = strErrLogNum$ & "-3,"
            
                Else
                    blnRet = Get_CJState(strObjID$, eCJState)
                    If blnRet Then
                        Call pObjID.Add(strObjID$)
                        Call pCJState.Add(CStr(eCJState))
                    Else
                        Call SetErrCode(12, pErrCode)       ' 12:パラメータが正しく指定されていない
                        lngAns = 1                          ' 1:エラー
                        strErrLogNum$ = strErrLogNum$ & "-4,"
                    End If
                End If
            Next Lp1&
        End If
    End If

ExitFunc:
    If lngAns <> 0 Then
        Call zsubLogEx(strLog$, pList, "Ret:[" & lngAns & "] : " & strErrLogNum$, True)
    End If
    On Error GoTo 0
    RecvGetAttrRequest = lngAns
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
    Call GS_LogError("modObjectCommandControl." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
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
    If pList Is Nothing Then Exit Sub         ' 対象ﾘｽﾄ無し
    
    If strModName$ = "" Then Exit Sub         ' 対象ﾃﾞｰﾀ無し
    
    If blnErr Then
            strFail$ = ": ProcessFail "
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    strLog$ = "modObjectCommandControl." & strLog$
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
    
    Call GS_LogEvt("modObjectCommandControl." & strLog$, blnErr)
    
End Sub
