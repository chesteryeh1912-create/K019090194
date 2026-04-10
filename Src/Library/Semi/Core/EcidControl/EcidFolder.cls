VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "EcidFolder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：装置定数ID群管理ｸﾗｽ
' ﾌｧｲﾙ正式名：EcidFolder.cls
' ﾌｧｲﾙの説明：装置の固有定数(ECID)のﾃﾞｰﾀを群管理する機能を提供するｸﾗｽ
'
'                       FirstRev.   2009/03/04 By T.Tometsuka. 設計
'                       Rev 00      2009/03/06 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/03/09 By T.Tometsuka. 既定値のﾌｧｲﾙ名を変更
'                       Rev 02      2009/03/17 By T.Tometsuka. 動作ﾛｸﾞ機能追加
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
' ﾌﾟﾛﾊﾟﾃｨ変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public EcvFileName  As String
Private FmobjList   As New Collection


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Const MDEF_DEFINE_REMARK    As String = ";"
Private Const MDEF_DEFINE_LIST      As String = "EcidDefine.ldf"
Private Const MDEF_PCTEXT_FILE      As String = "PcEcvText.txt"
Private Const MDEF_PCDATA_FILE      As String = "PcEcvData.dat"
Private Const MDEF_INI_SEC_TIMER    As String = "TIMERPARA"
Private Const MDEF_INI_SEC_PARAM    As String = "EQPARAMETER"
Private Const MDEF_CACHE_ID_TIMER   As String = "TIMER"
Private Const MDEF_CACHE_ID_PARAM   As String = "PARAM"
Private Const MDEF_CACHE_ID_PC      As String = "PC"


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mstrPathName    As String
Private mclsTextList    As New StringListClass
Private mobjTextFile    As New Collection

' ---------------------------------------------------------------------------
' 関数名：zsubLogEvt
' 機  能：ﾛｸﾞ記録をSEMIｺﾝﾄﾛｰﾙｸﾗｽへﾘﾀﾞｲﾚｸﾄする
' 引  数：String  : ﾛｸﾞ文字
'         Boolean : ﾏｰｸﾌﾗｸﾞｵﾌﾟｼｮﾝ
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubLogEvt(ByVal strMsg As String, Optional ByVal blnMark As Boolean = False)

    If Not (g_clsSemiControl Is Nothing) Then
        Call g_clsSemiControl.LogPrint(strMsg, blnMark)
    Else
        Call GS_LogEvt(strMsg, blnMark)
    End If
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLogEvtEx
' 機  能：ﾛｸﾞ記録をSEMIｺﾝﾄﾛｰﾙｸﾗｽへﾘﾀﾞｲﾚｸﾄする
' 引  数：StringListClass : ﾛｸﾞ文字
'         Boolean : ﾏｰｸﾌﾗｸﾞｵﾌﾟｼｮﾝ
' 戻り値：なし
' ---------------------------------------------------------------------------
Private Sub zsubLogEvtEx(ByRef pList As StringListClass, Optional ByVal blnMark As Boolean = False)

    If Not (g_clsSemiControl Is Nothing) Then
        Call g_clsSemiControl.LogPrintEx(pList, blnMark)
    Else
        Call GS_LogEvtEx(pList, blnMark)
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecInitialize
' 機  能：ECIDﾌｫﾙﾀﾞ機能を初期化する
' 引  数：Boolean : ｵﾌﾟｼｮﾝ、初期化時にECV値を読み込むﾌﾗｸﾞ (PLCへのｱｸｾｽも発生する)
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecInitialize(Optional ByVal blnValueRead As Boolean = False) As Long

    Dim lngRet          As Long
    Dim lngAns          As Long
    Dim intExType       As Integer
    Dim intTimeFormat   As Integer
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    If 0 < FmobjList.Count Then
        ' 重複初期化
        lngRet = -2
        GoTo ExitFunc
    End If
    
    ' ECIDのﾘｽﾄﾌｧｲﾙを読み込む
    lngAns = zfunEcidListLoad
    If lngAns <> 0 Then
        ' ECIDﾘｽﾄﾌｧｲﾙのﾛｰﾄﾞｴﾗｰ
        Call zsubLogEvt("EcidControl.ExecInitialize: ECID list file load error[" & Trim(CStr(lngAns)) & "]", True)
        lngRet = lngAns
        GoTo ExitFunc
    End If
    
    ' ECIDが指す各ﾃｷｽﾄﾌｧｲﾙをｷｬｯｼｭへ読み込む
    lngAns = zfunTextFileLoad
    If lngAns <> 0 Then
        ' ﾃｷｽﾄﾌｧｲﾙのﾛｰﾄﾞｴﾗｰ
        Call zsubLogEvt("EcidControl.ExecInitialize: text file load error[" & Trim(CStr(lngAns)) & "]", True)
        lngRet = lngAns
        GoTo ExitFunc
    End If
        
    ' ECIDが示すﾘｽﾄのうち、PC系の物についてﾃﾞｰﾀﾌｧｲﾙの存在をﾁｪｯｸ(無ければ生成)
    lngAns = zfunEcidPcDataCheck
    If lngAns <> 0 Then
        ' ﾌｧｲﾙ確認・生成ｴﾗｰ
        Call zsubLogEvt("EcidControl.ExecInitialize: PC type data check error[" & Trim(CStr(lngAns)) & "]", True)
        lngRet = lngAns
        GoTo ExitFunc
    End If
    
    ' 初期化ﾘｰﾄﾞｵﾌﾟｼｮﾝ付きなら、実効値をPLCやﾌｧｲﾙから読み出す
    If blnValueRead Then
        lngAns = Me.ReadAll
    End If
    
    intExType% = g_typSystemParam.typFunction.intExTimeFormat
    intTimeFormat% = CInt(UnitByName(CStr(E_EcidList.TimeFormat)).lngValue)
    Call SetTimeFormatPattern(intTimeFormat%, intExType%)
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    ExecInitialize = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
    Call Me.ExecTerminate
GoTo ExitFunc

End Function
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecTerminate
' 機  能：ECIDﾌｫﾙﾀﾞ機能を終了する
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ExecTerminate()

    Call mclsTextList.Clear
    
    Do While (0 < mobjTextFile.Count)
        Call mobjTextFile.Remove(1)
    Loop
    
    Call Me.ReleaseByIndex(-1)

End Sub


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ReadAll
' 機  能：全ﾕﾆｯﾄの値を読み出す
' 引  数：なし
' 戻り値：Long : 0:正常 n:失敗したｲﾝﾃﾞｯｸｽ+1 0未満:内部ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ReadAll() As Long

    Dim lngRet  As Long
    Dim lngLp   As Long
    Dim blnAns  As Boolean
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    lngLp = 0
    Do While (lngLp < Me.UnitCount)
        blnAns = Me.ReadByIndex(lngLp)
        If Not blnAns Then
            With Me.UnitByIndex(lngLp)
                .lngValue = .lngValueDef
            End With
        End If
        lngLp = lngLp + 1
    Loop
        
    lngRet = 0
        
ExitFunc:
    On Error GoTo 0
    ReadAll = lngRet
Exit Function

ErrFunc:
    lngRet = -1
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ReadByIndex
' 機  能：ｲﾝﾃﾞｯｸｽ指定でﾕﾆｯﾄへ値を読み込む
' 引  数：Long : ｲﾝﾃﾞｯｸｽ
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ReadByIndex(ByVal lngIndex As Long) As Boolean

    Dim blnRet  As Boolean
    Dim lngAns  As Long
    Dim lngWork As Long
    Dim strFile As String
    Dim pWork   As EcidUnit
    Dim pOpal   As New OpalClass
    Dim pFile   As New StringListClass
    Dim pLine   As New StringListClass
    
    blnRet = False
    
    Set pWork = Me.UnitByIndex(lngIndex)
    If (pWork Is Nothing) Then
        ' ｲﾝﾃﾞｯｸｽ範囲外
        GoTo ExitFunc
    End If
    
    If pWork.lngDeviceNo = 0 Then
        ' 未初期化のﾕﾆｯﾄ
        GoTo ExitFunc
    End If
    
    If pWork.enmArea <> E_EcidAreaType.eeat_PcFile Then
        ' PLC記憶系
        lngAns = RecvEcidReadCommand(pWork.enmArea, pWork.lngGroup, pWork.lngDeviceNo, lngWork)
        If lngAns <> 0 Then
            ' 取得ｴﾗｰ
            GoTo ExitFunc
        End If
        pWork.lngValue = lngWork
        
    Else
        ' ﾌｧｲﾙ記憶系
        strFile = mstrPathName & EcvFileName
        If Not pFile.LoadFromFile(strFile) Then
            ' 取得ｴﾗｰ
            GoTo ExitFunc
        End If
            
        pLine.CommaText = pFile.Strings((pWork.lngDeviceNo - 1))
        If pLine.Count < 1 Then
            ' 不正なﾚｺｰﾄﾞ
            GoTo ExitFunc
        End If
        
        ' 値は常に最終ﾌｨｰﾙﾄﾞとしておく (これにより中間ﾌｨｰﾙﾄﾞはｺﾒﾝﾄとする事が可能)
        pWork.lngValue = pOpal.CLngDef(pLine.Strings(pLine.Count - 1))
        
    End If
    
    blnRet = True
    
ExitFunc:
    Set pWork = Nothing
    ReadByIndex = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ReadByName
' 機  能：名前指定でﾕﾆｯﾄへ値を読み込む
' 引  数：String : 名前
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ReadByName(ByVal strECID As String) As Boolean

    Dim blnRet  As Boolean
    Dim lngLp   As Long
    Dim lngAns  As Long
    Dim strWork As String
    Dim pWork   As EcidUnit
    
    
    blnRet = False
    
    strWork = UCase(Trim(strECID))
    
    lngAns = -1
    lngLp = 0
    For Each pWork In FmobjList
        If UCase(Trim(pWork.strECID)) = strWork Then
            lngAns = lngLp
            Exit For
        End If
        lngLp = lngLp + 1
    Next pWork
    Set pWork = Nothing
    
    If lngAns < 0 Then
        GoTo ExitFunc
    End If

    blnRet = ReadByIndex(lngAns)
    
ExitFunc:
    ReadByName = blnRet
End Function


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ReleaseByIndex
' 機  能：ｲﾝﾃﾞｯｸｽ指定のﾕﾆｯﾄ開放処理
' 引  数：Long : ｲﾝﾃﾞｯｸｽ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ReleaseByIndex(ByVal lngIndex As Long)

    If lngIndex < 0 Then
        ' 全消去
        Do While 0 < FmobjList.Count
            Call FmobjList.Remove(1)
        Loop
    
    Else
        ' 単一消去
        If Not (FmobjList.Item((lngIndex + 1)) Is Nothing) Then
            Call FmobjList.Remove((lngIndex + 1))
        End If
    End If
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ReleaseByName
' 機  能：名前指定のﾕﾆｯﾄ開放処理
' 引  数：String : 名前
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ReleaseByName(ByVal strECID As String)

    If UCase(Trim(strECID)) = "" Then
        ' 全消去
        Do While 0 < FmobjList.Count
            Call FmobjList.Remove(1)
        Loop
        
    Else
        ' 単一消去
        If Not (FmobjList.Item(UCase(Trim(strECID))) Is Nothing) Then
            Call FmobjList.Remove(UCase(Trim(strECID)))
        End If
    End If
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitByIndex
' 出   力：ﾕﾆｯﾄ本体へのｲﾝﾃﾞｯｸｽ参照
' ===========================================================================
Public Property Get UnitByIndex(ByVal lngIndex As Long) As EcidUnit

    Call Err.Clear
    On Error Resume Next
    
    Set UnitByIndex = FmobjList.Item((lngIndex + 1))
    
    If Err.Number <> 0 Then
        Set UnitByIndex = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitByName
' 出   力：ﾕﾆｯﾄ本体への参照
' ===========================================================================
Public Property Get UnitByName(ByVal strECID As String) As EcidUnit

    Call Err.Clear
    On Error Resume Next
    
    Set UnitByName = FmobjList.Item(UCase(Trim(strECID)))
    
    If Err.Number <> 0 Then
        Set UnitByName = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitCount
' 出   力：ﾕﾆｯﾄのﾘｽﾄ数
' ===========================================================================
Public Property Get UnitCount() As Long

    UnitCount = FmobjList.Count
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：WriteByIndex
' 機  能：ｲﾝﾃﾞｯｸｽ指定でﾕﾆｯﾄの値を書き込む
' 引  数：Long : ｲﾝﾃﾞｯｸｽ
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function WriteByIndex(ByVal lngIndex As Long) As Boolean

    Dim blnRet          As Boolean
    Dim intExType       As Integer
    Dim intTimeFormat   As Integer
    Dim lngAns          As Long
    Dim strFile         As String
    Dim pWork           As EcidUnit
    Dim pOpal           As New OpalClass
    Dim pFile           As New StringListClass
    Dim pLine           As New StringListClass
    
    
    blnRet = False
    
    Set pWork = Me.UnitByIndex(lngIndex)
    If (pWork Is Nothing) Then
        ' ｲﾝﾃﾞｯｸｽ範囲外
        GoTo ExitFunc
    End If
    
    If pWork.lngDeviceNo = 0 Then
        ' 未初期化のﾕﾆｯﾄ
        GoTo ExitFunc
    End If
    
    If pWork.enmArea <> E_EcidAreaType.eeat_PcFile Then
        ' PLC記憶系
        
        lngAns = RecvEcidWriteCommand(pWork.enmArea, pWork.lngGroup, pWork.lngDeviceNo, pWork.lngValue)
        If lngAns <> 0 Then
            ' 書き込みｴﾗｰ
            GoTo ExitFunc
        End If
                
    Else
        ' ﾌｧｲﾙ記憶系
        strFile = mstrPathName & EcvFileName
        If Not pFile.LoadFromFile(strFile) Then
            ' 取得ｴﾗｰ
            GoTo ExitFunc
        End If
            
        If pWork.lngDeviceNo <= pFile.Count Then
            ' 既存のﾚｺｰﾄﾞ
            
            pLine.CommaText = pFile.Strings((pWork.lngDeviceNo - 1))
            If pLine.Count < 1 Then
                ' 不正なﾚｺｰﾄﾞ
                GoTo ExitFunc
            End If
            
            ' 値は常に最終ﾌｨｰﾙﾄﾞとしておく (これにより中間ﾌｨｰﾙﾄﾞはｺﾒﾝﾄとする事が可能)
            ' Rep. 2015/10/15 by Y.Tanabe ***> ECV F20対応
            'pLine.Strings(pLine.Count - 1) = Trim(CStr(pWork.lngValue))
            If pWork.enmType = E_ItemMode.eim_F20_Ascii And pWork.strFormat$ = "" Then
                pLine.Strings(pLine.Count - 1) = Trim(pWork.strValue$)
            Else
                pLine.Strings(pLine.Count - 1) = Trim(CStr(pWork.lngValue))
            End If
            ' <***
            pFile.Strings((pWork.lngDeviceNo - 1)) = pLine.CommaText
        Else
            ' 追加されたﾚｺｰﾄﾞ
            Call pLine.Clear
            Call pLine.Add(Format(pWork.lngDeviceNo, "0000"))   ' ﾘｽﾄ番号
            Call pLine.Add(pWork.strECID)                       ' ECID
            ' Rep. 2015/10/15 by Y.Tanabe ***> ECV F20対応
            'Call pLine.Add(Trim(CStr(pWork.lngValue)))          ' 値
            If pWork.enmType = E_ItemMode.eim_F20_Ascii And pWork.strFormat$ = "" Then
                Call pLine.Add(Trim(pWork.strValue$))           ' 値(文字)
            Else
                Call pLine.Add(Trim(CStr(pWork.lngValue)))      ' 値
            End If
            ' <***
            Call pFile.Add(pLine.CommaText)
        End If
        
        If Not pFile.SaveToFile(strFile) Then
            ' 書込ｴﾗｰ
            GoTo ExitFunc
        End If
        
        If CLng(pWork.strECID) = E_EcidList.CommTimeout Then
            g_clsSemiControl.LineStateSetEstablishWdt = Me.UnitByName(CStr(E_EcidList.CommTimeout)).lngValue
        End If
        
        ' ﾀｲﾑﾌｫｰﾏｯﾄを変更する
        If CLng(pWork.strECID) = E_EcidList.TimeFormat Then
            intExType% = g_typSystemParam.typFunction.intExTimeFormat
            intTimeFormat% = CInt(Me.UnitByName(CStr(E_EcidList.TimeFormat)).lngValue)
            Call SetTimeFormatPattern(intTimeFormat%, intExType%)
            g_clsSemiControl.LineStateSetTimeFormat = CLng(intTimeFormat%)
        End If
        
        If CLng(pWork.strECID) = E_EcidList.LocalRemoteState Then
            g_clsSemiControl.LineStateSetBootModeRemote = (Me.UnitByName(CStr(E_EcidList.LocalRemoteState)).lngValue = 1)
        End If
        
        If CLng(pWork.strECID) = E_EcidList.InitControlState Then
            g_clsSemiControl.LineStateSetBootOnLine = Me.UnitByName(CStr(E_EcidList.InitControlState)).lngValue
        End If
        
        If CLng(pWork.strECID) = E_EcidList.CommErrorState Then
            g_clsSemiControl.LineStateSetErrOperate = Me.UnitByName(CStr(E_EcidList.CommErrorState)).lngValue
        End If
    End If
    
    blnRet = True
    
ExitFunc:
    Set pWork = Nothing
    WriteByIndex = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：WriteByName
' 機  能：名前指定でﾕﾆｯﾄの値を書き込む
' 引  数：String : 名前
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function WriteByName(ByVal strECID As String) As Boolean

    Dim blnRet  As Boolean
    Dim lngLp   As Long
    Dim lngAns  As Long
    Dim strWork As String
    Dim pWork   As EcidUnit
    
    
    blnRet = False
    
    strWork = UCase(Trim(strECID))
    
    lngAns = -1
    lngLp = 0
    For Each pWork In FmobjList
        If UCase(Trim(pWork.strECID)) = strWork Then
            lngAns = lngLp
            Exit For
        End If
        lngLp = lngLp + 1
    Next pWork
    Set pWork = Nothing
    
    If lngAns < 0 Then
        GoTo ExitFunc
    End If

    blnRet = WriteByIndex(lngAns)
    
ExitFunc:
    WriteByName = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：WriteAll
' 機  能：全ﾕﾆｯﾄの値を書き出す
' 引  数：なし
' 戻り値：Long : 0:正常 n:失敗したｲﾝﾃﾞｯｸｽ+1 0未満:内部ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function WriteAll() As Long

    Dim lngRet  As Long
    Dim lngLp   As Long
    Dim blnAns  As Boolean
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    lngLp = 0
    Do While (lngLp < Me.UnitCount)
        blnAns = Me.WriteByIndex(lngLp)
        If Not blnAns Then
            lngRet = lngLp + 1
        End If
        lngLp = lngLp + 1
    Loop
        
    lngRet = 0
        
ExitFunc:
    On Error GoTo 0
    WriteAll = lngRet
Exit Function

ErrFunc:
    lngRet = -1
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunEcidListLoad
' 機  能：ECIDﾘｽﾄﾌｧｲﾙを読み込み、ECIDﾕﾆｯﾄをｼﾘｰｽﾞで初期化する
' 引  数：なし
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunEcidListLoad() As Long

    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim lngLp       As Long
    Dim lngPos      As Long
    Dim lngVal      As Long
    Dim lngGroup    As Long
    Dim lngDevNo    As Long
    Dim lngDefVal   As Long
    Dim lngMin      As Long
    Dim lngMax      As Long
    Dim strFile     As String
    Dim strPath     As String
    Dim strECID     As String
    Dim strFormat   As String
    Dim strUnits    As String
    Dim strECNAME   As String
    Dim enmArea     As E_EcidAreaType
    Dim enmType     As E_ItemMode
    Dim pOpal       As New OpalClass
    Dim pFile       As New StringListClass
    Dim pLine       As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet = -1
    
    strPath = SYS_MAIN_DIR & SYS_SUB_DIR & SYS_LIST3_DIR & SYS_LIST3_DIR_SUB_SEMI
    strFile = MDEF_DEFINE_LIST
    
    If Not pFile.LoadFromFile(strPath & strFile, True) Then
        ' ﾌｧｲﾙのﾛｰﾄﾞそのものに失敗
        lngRet = -2
        GoTo ExitFunc
    End If
    
    ' 左右の空白を除去
    Call pFile.SetTrim
    
    ' 改行のみの行全体とｺﾒﾝﾄ行全体とｺﾒﾝﾄ文字以右を除去
    lngLp = 0
    Do While (lngLp < pFile.Count)
        lngPos = InStr(1, pFile.Strings(lngLp), MDEF_DEFINE_REMARK, vbTextCompare)
        If 0 < lngPos Then
            pFile.Strings(lngLp) = Trim(Left(pFile.Strings(lngLp), (lngPos - 1)))
        End If
        If pFile.Strings(lngLp) = "" Then
            Call pFile.Delete(lngLp)
        Else
            lngLp = lngLp + 1
        End If
    Loop
    
    If pFile.Count < 1 Then
        ' ECIDﾘｽﾄﾌｧｲﾙの行数がない場合、定義なしと見なす
        lngRet = 0
        GoTo ExitFunc
    End If
    
    ' ECIDﾘｽﾄﾌｧｲﾙに従ってECIDﾕﾆｯﾄを確保する
    lngLp = 0
    Do While (lngLp < pFile.Count)
    
        ' 行分解
        pLine.CommaText = pFile.Strings(lngLp)
        '      ↑ = "捨て番,ECID,ｴﾘｱ種,ｸﾞﾙｰﾌﾟ番,ﾘｽﾄ番,ﾀｲﾌﾟ,ﾌｫｰﾏｯﾄ,既定値"
        
        ' 全空白除去
        Call pLine.SetTrim(True)
        
        ' ﾌｨｰﾙﾄﾞ数の判定
        ' fix_op ｴﾗｰ化せず読み飛ばすなら、以下の条件をFalse化する事。
        If True Then
            If pLine.Count < 12 Then
                lngRet = -3     ' ECIDﾘｽﾄﾌｧｲﾙのﾚｺｰﾄﾞの定義ﾌｨｰﾙﾄﾞ不足
                GoTo ExitFunc
            End If
        End If
        
        ' ﾌｨｰﾙﾄﾞ値のﾁｪｯｸ
        If 12 <= pLine.Count Then
            
            strECID = pLine.Strings(1)  ' 名前のﾁｪｯｸはﾕﾆｯﾄ追加関数にて実施するのでここではしない
            
            Select Case pOpal.CLngDef(pLine.Strings(2))
                Case 0:     enmArea = E_EcidAreaType.eeat_PlcTimer
                Case 1:     enmArea = E_EcidAreaType.eeat_PlcParam
                Case 2:     enmArea = E_EcidAreaType.eeat_PcFile
                Case Else
                    lngRet = -4     ' ECIDﾘｽﾄﾌｧｲﾙのﾚｺｰﾄﾞのｴﾘｱ定義ﾌｨｰﾙﾄﾞ値の不正
                    GoTo ExitFunc
            End Select
            
            lngGroup = pOpal.CLngDef(pLine.Strings(3), -1)
            If enmArea <> E_EcidAreaType.eeat_PcFile And lngGroup < 0 Then
                lngRet = -5     ' ECIDﾘｽﾄﾌｧｲﾙのﾚｺｰﾄﾞのｸﾞﾙｰﾌﾟ定義ﾌｨｰﾙﾄﾞ値の不正
                GoTo ExitFunc
            End If
            
            lngDevNo = pOpal.CLngDef(pLine.Strings(4))
            If lngDevNo < 1 Then
                lngRet = -6     ' ECIDﾘｽﾄﾌｧｲﾙのﾚｺｰﾄﾞのﾃｷｽﾄ番号定義ﾌｨｰﾙﾄﾞ値の不正
                GoTo ExitFunc
            End If
            
            enmType = zfunTypeStrToItemMode(pLine.Strings(5))
            If enmType = E_ItemMode.eim_Void Then
                lngRet = -7     ' ECIDﾘｽﾄﾌｧｲﾙのﾚｺｰﾄﾞのﾃﾞｰﾀﾀｲﾌﾟ定義ﾌｨｰﾙﾄﾞ値の不正
                GoTo ExitFunc
            End If
            
            ' fix_op ﾌｫｰﾏｯﾄﾊﾟﾀｰﾝ文字に対して何らかの検証が必要ならここで実施
            '        返すｴﾗｰは -8 を予約している
            strFormat = pLine.Strings(6)
            
            ' Ins. 2015/10/15 by Y.Tanabe ***> ECV F20対応
            If enmType = E_ItemMode.eim_F20_Ascii And strFormat$ = "" Then
                ' 処理なし
            Else
            ' <***
                If Not pOpal.IsLong(pLine.Strings(7)) Then
                    lngRet = -10    ' ECIDﾘｽﾄﾌｧｲﾙのﾚｺｰﾄﾞの既定値定義ﾌｨｰﾙﾄﾞ値の不正
                    GoTo ExitFunc
                End If
                lngDefVal = pOpal.CLngDef(pLine.Strings(7))
            ' Ins. 2015/10/15 by Y.Tanabe ***> ECV F20対応
            End If
            ' <***
            
            lngMin& = pOpal.CLngDef(pLine.Strings(8))
            lngMax& = pOpal.CLngDef(pLine.Strings(9))
            If lngMin& > lngMax& Then
                lngRet = -13     ' ECIDﾘｽﾄﾌｧｲﾙのﾚｺｰﾄﾞのﾃｷｽﾄ番号定義ﾌｨｰﾙﾄﾞ値の不正
                GoTo ExitFunc
            End If
            
            strUnits$ = pLine.Strings(10)
            strECNAME$ = pLine.Strings(11)
            
            ' 実際にﾕﾆｯﾄを追加
            lngAns = zfunUnitAdd(strECID)
            If lngAns < 0 Then
                lngRet = -11    ' ECID追加物理ｴﾗｰ (名前が無いとか重複してるとかﾒﾓﾘが足らんなど)
                GoTo ExitFunc
            End If
            
            If (Me.UnitByName(strECID) Is Nothing) Then
                lngRet = -12    ' 追加成功だがｱﾀｯﾁできない不明なｴﾗｰ？
                GoTo ExitFunc
            End If
            
            With Me.UnitByName(strECID)
                .enmArea = enmArea
                .lngGroup = lngGroup
                .lngDeviceNo = lngDevNo
                .enmType = enmType
                .strFormat = strFormat
                .lngValueDef = lngDefVal
                
                ' 以下はここでやらない
                '  .strECID     : zfunUnitAddによるﾕﾆｯﾄの追加時に既にｾｯﾄしている
                '  .strECNAME   : この後 zfunEcidTextLoadで取得
                '  .strUnit     :   〃
                '  .lngValueMin :   〃
                '  .lngValueMax :   〃
                '  .lngValue    : 最後に ReadAllで物理的に取得
                
                .strECID$ = strECID$
                .strUnit$ = strUnits$
                .lngValueMin& = lngMin&
                .lngValueMax& = lngMax&
                .strECNAME$ = strECNAME$
            End With
            
        End If
        
        lngLp = lngLp + 1
    Loop
    
    lngRet = 0

ExitFunc:
    On Error GoTo 0
    zfunEcidListLoad = lngRet
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunEcidPcDataCheck
' 機  能：ECIDﾘｽﾄのPC系用ﾃﾞｰﾀﾌｧｲﾙのﾁｪｯｸを行う
' 引  数：なし
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunEcidPcDataCheck() As Long

    Dim lngRet  As Long
    Dim lngLp   As Long
    Dim blnFlag As Boolean
    Dim strFile As String
    Dim pUnit   As EcidUnit
    Dim pFile   As New StringListClass
    Dim pLine   As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo 0
    
    lngRet = -1
    
    blnFlag = False
    
    ' ﾌｧｲﾙ検索
    strFile = mstrPathName & EcvFileName
    If Not pFile.LoadFromFile(strFile) Then
        ' ﾌｧｲﾙ未生成 (今から作るので初期化しておく)
        Call pFile.Clear
    End If
    
    lngLp = 0
    Do While (lngLp < Me.UnitCount)
    
        Set pUnit = Me.UnitByIndex(lngLp)
        If (pUnit Is Nothing) Then
            ' ECIDﾕﾆｯﾄ参照不可 (通常、起きません)
            lngRet = -2
            GoTo ExitFunc
        End If
        
        With pUnit
            If .enmArea = E_EcidAreaType.eeat_PcFile Then
                If .lngDeviceNo <= pFile.Count Then
                    ' 既存ﾚｺｰﾄﾞ
                    pLine.CommaText = pFile.Strings((.lngDeviceNo - 1))
                    
                    If 0 < pLine.Count Then
                        ' 既存かつ正常と考えられる場合は、なにもしない
                    Else
                        ' ﾚｺｰﾄﾞ破損 (新規ﾚｺｰﾄﾞ同様に処理する)
                        blnFlag = True
                        Call pLine.Clear
                        Call pLine.Add(Format(.lngDeviceNo, "0000"))    ' ﾘｽﾄ番号 (中間ﾌｨｰﾙﾄﾞ)
                        Call pLine.Add(.strECID)                        ' ECID    (   〃     )
                        Call pLine.Add(Trim(CStr(.lngValue)))           ' 値 (最終ﾌｨｰﾙﾄﾞ)
                        pFile.Strings((.lngDeviceNo - 1)) = pLine.CommaText
                    End If
                Else
                    ' 完全新規ﾚｺｰﾄﾞ
                    blnFlag = True
                    Call pLine.Clear
                    Call pLine.Add(Format(.lngDeviceNo, "0000"))    ' ﾘｽﾄ番号 (中間ﾌｨｰﾙﾄﾞ)
                    Call pLine.Add(.strECID)                        ' ECID    (   〃     )
                    Call pLine.Add(Trim(CStr(.lngValue)))           ' 値 (最終ﾌｨｰﾙﾄﾞ)
                    Call pFile.Add(pLine.CommaText)
                End If
            End If
        End With
        
        Set pUnit = Nothing
        
        lngLp = lngLp + 1
    Loop
    
    ' ﾌｧｲﾙ書き込み
    If blnFlag Then
        If Not pFile.SaveToFile(strFile) Then
            ' 失敗
            lngRet = -3
            GoTo ExitFunc
        End If
    End If
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    Set pUnit = Nothing
    zfunEcidPcDataCheck = lngRet
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunEcidTextStruct
' 機  能：各ECIDとｷｬｯｼｭ内の指定ﾃｷｽﾄをﾘﾝｸさせ、ECIDﾕﾆｯﾄを完成させる
' 引  数：なし
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunEcidTextStruct() As Long

    Dim lngRet  As Long
    Dim lngLp   As Long
    Dim lngCt   As Long
    Dim lngPos  As Long
    Dim lngNum  As Long
    Dim strName As String
    Dim pUnit   As EcidUnit
    Dim pFile   As StringListClass
    Dim pOpal   As New OpalClass
    Dim pLine   As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet = -1
    
    ' 全てのECIDﾘｽﾄについて
    lngLp = 0
    Do While (lngLp < Me.UnitCount)
        
        ' ECIDﾘｽﾄから単一のECIDを参照
        Set pUnit = Me.UnitByIndex(lngLp)
        
        ' ｴﾘｱ判定
        lngPos = -1
        If pUnit.enmArea = E_EcidAreaType.eeat_PcFile Then
            ' PC系
            
            ' ｷｬｯｼｭ参照
            strName = MDEF_CACHE_ID_PC & "_" & "00"
            Set pFile = mobjTextFile.Item(strName)
            If (pFile Is Nothing) Then
                lngRet = -1     ' ｷｬｯｼｭ参照不可？
                GoTo ExitFunc
            End If
            
            ' ECIDが示すﾘｽﾄ番号と一致するﾘｽﾄをｷｬｯｼｭの中から抽出
            lngCt = 0
            Do While (lngCt < pFile.Count)
                pLine.CommaText = pFile.Strings(lngCt)      ' "0001, ,Communication Time Out,xxxxxSec,0,0,00030,65535,0,"
                Call pLine.SetTrim
                If (pLine.Strings(0) Like "####") Then
                    lngNum = pOpal.CLngDef(pLine.Strings(0))
                    If pUnit.lngDeviceNo = lngNum Then
                        lngPos = lngCt
                        With pUnit
                        
                            ' .enmArea     : すでに設定済み
                            ' .lngGroup    :   〃
                            ' .lngDeviceNo :   〃
                            ' .enmType     :   〃
                            ' .strFormat   :   〃
                            ' .lngValueDef :   〃
                            ' .lngValue    : 最後に ReadAllで物理的に取得
                            ' 以上はここで操作しない事
                            
                            .strECNAME = pLine.Strings(2)
                            .strUnit = pLine.Strings(3)
                            .lngValueMin = pOpal.CLngDef(pLine.Strings(6))
                            .lngValueMax = pOpal.CLngDef(pLine.Strings(7))
                        End With
                
                        ' fix_op 異なるECIDが同一のﾊﾟﾗﾒｰﾀを示す設定を有効にする場合は、以下の条件をFalseにする事
                        If True Then
                            Call pFile.Delete(lngCt)
                        End If
                        
                        Exit Do
                    End If
                Else
                    ' "####" というﾚｺｰﾄﾞ番号になっていない
                End If
                lngCt = lngCt + 1
            Loop
            
            Set pFile = Nothing
            
            If lngPos < 0 Then
                lngRet = -2     ' ｷｬｯｼｭから抽出できなかったｴﾗｰ
                GoTo ExitFunc
            End If
        
        
        ElseIf pUnit.enmArea = E_EcidAreaType.eeat_PlcTimer Then
            ' PLCﾀｲﾏｰ
            
            ' ｷｬｯｼｭ参照
            strName = MDEF_CACHE_ID_TIMER & "_" & Format(pUnit.lngGroup, "00")
            Set pFile = mobjTextFile.Item(strName)
            If (pFile Is Nothing) Then
                lngRet = -3     ' ｷｬｯｼｭ参照不可？
                GoTo ExitFunc
            End If
            
            ' ECIDが示すﾘｽﾄ番号と一致するﾘｽﾄをｷｬｯｼｭの中から抽出
            lngCt = 0
            Do While (lngCt < pFile.Count)
                pLine.CommaText = pFile.Strings(lngCt)      ' "T01,,ﾏｯﾋﾟﾝｸﾞｾﾝｻｰ前進後 開始待ち時間,XXX.X 秒,0,0,0000,0999,1,1400"
                Call pLine.SetTrim
                If (pLine.Strings(0) Like "T##") Then
                    lngNum = pOpal.CLngDef(Mid(pLine.Strings(0), 2))
                    If pUnit.lngDeviceNo = lngNum Then
                        lngPos = lngCt
                        With pUnit
                        
                            ' .enmArea     : すでに設定済み
                            ' .lngGroup    :   〃
                            ' .lngDeviceNo :   〃
                            ' .enmType     :   〃
                            ' .strFormat   :   〃
                            ' .lngValueDef :   〃
                            ' .lngValue    : 最後に ReadAllで物理的に取得
                            ' 以上はここで操作しない事
                            
                            .strECNAME = pLine.Strings(2)
                            .strUnit = pLine.Strings(3)
                            .lngValueMin = pOpal.CLngDef(pLine.Strings(6))
                            .lngValueMax = pOpal.CLngDef(pLine.Strings(7))
                        End With
                
                        ' fix_op 異なるECIDが同一のﾊﾟﾗﾒｰﾀを示す設定を有効にする場合は、以下の条件をFalseにする事
                        If True Then
                            Call pFile.Delete(lngCt)
                        End If
                        
                        Exit Do
                    End If
                Else
                    ' "T##"の書式になっていないﾃｷｽﾄﾚｺｰﾄﾞ (読み飛ばす)
                End If
                lngCt = lngCt + 1
            Loop
            
            Set pFile = Nothing
            
            If lngPos < 0 Then
                lngRet = -4     ' ｷｬｯｼｭから抽出できなかったｴﾗｰ
                GoTo ExitFunc
            End If
        
        
        ElseIf pUnit.enmArea = E_EcidAreaType.eeat_PlcParam Then
            ' PLCﾊﾟﾗﾒｰﾀ
            
            ' ｷｬｯｼｭ参照
            strName = MDEF_CACHE_ID_PARAM & "_" & Format(pUnit.lngGroup, "00")
            Set pFile = mobjTextFile.Item(strName)
            If (pFile Is Nothing) Then
                lngRet = -5     ' ｷｬｯｼｭ参照不可？
                GoTo ExitFunc
            End If
            
            ' ECIDが示すﾘｽﾄ番号と一致するﾘｽﾄをｷｬｯｼｭの中から抽出
            lngCt = 0
            Do While (lngCt < pFile.Count)
                pLine.CommaText = pFile.Strings(lngCt)      ' "0001, ,その他,品種切替(6"/8"),,0,0,00000000,00000001,0,1390,1390"
                Call pLine.SetTrim
                If (pLine.Strings(0) Like "####") Then
                    lngNum = pOpal.CLngDef(Mid(pLine.Strings(0), 2))
                    If pUnit.lngDeviceNo = lngNum Then
                        lngPos = lngCt
                        With pUnit
                        
                            ' .enmArea     : すでに設定済み
                            ' .lngGroup    :   〃
                            ' .lngDeviceNo :   〃
                            ' .enmType     :   〃
                            ' .strFormat   :   〃
                            ' .lngValueDef :   〃
                            ' .lngValue    : 最後に ReadAllで物理的に取得
                            ' 以上はここで操作しない事
                            
                            .strECNAME = pLine.Strings(3)
                            .strUnit = pLine.Strings(4)
                            .lngValueMin = pOpal.CLngDef(pLine.Strings(7))
                            .lngValueMax = pOpal.CLngDef(pLine.Strings(8))
                        End With
                
                        ' fix_op 異なるECIDが同一のﾊﾟﾗﾒｰﾀを示す設定を有効にする場合は、以下の条件をFalseにする事
                        If True Then
                            Call pFile.Delete(lngCt)
                        End If
                        
                        Exit Do
                    End If
                Else
                    ' "####"の書式になっていないﾃｷｽﾄﾚｺｰﾄﾞ (読み飛ばす)
                End If
                lngCt = lngCt + 1
            Loop
            
            Set pFile = Nothing
            
            If lngPos < 0 Then
                lngRet = -6     ' ｷｬｯｼｭから抽出できなかったｴﾗｰ
                GoTo ExitFunc
            End If
        
            
        Else
            lngRet = -7     ' ｴﾘｱ不明？ (通常、ここには来ません)
            GoTo ExitFunc
        End If
        
        Set pUnit = Nothing
        
        lngLp = lngLp + 1
    Loop
    
    lngRet = 0
            
ExitFunc:
    On Error GoTo 0
    Set pUnit = Nothing
    Set pFile = Nothing
    zfunEcidTextStruct = lngRet
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunTextFileLoad
' 機  能：各ECIDの指定ﾃｷｽﾄﾌｧｲﾙを読み込み、ｷｬｯｼｭに格納する
' 引  数：なし
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunTextFileLoad() As Long

    Dim lngRet  As Long
    Dim lngLp   As Long
    Dim lngCt   As Long
    Dim lngPos  As Long
    Dim lngFNo  As Long
    Dim lngUNo  As Long
    Dim strName As String
    Dim strFile As String
    Dim pUnit   As EcidUnit
    Dim pFile   As StringListClass
    Dim pOpal   As New OpalClass
    Dim pIni    As New IniFileCtrl
    Dim pTimer  As New StringListClass
    Dim pParam  As New StringListClass
    Dim pLine   As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet = -1
    
    
    ' MonitorText.iniﾌｧｲﾙの読み込み
    strFile = SYS_MAIN_DIR & SYS_SUB_DIR & SYS_LIST1_DIR & SYS_TEXT_INI
    Call pIni.LoadFromFile(strFile)
    
    
    ' ﾀｲﾏｰﾃｷｽﾄﾌｧｲﾙのｴﾝﾄﾘを抽出
    Call pIni.GetEntryList(MDEF_INI_SEC_TIMER, pTimer)
    Call pTimer.SetTrim(True)
    Call pTimer.SetUCase
    lngLp = 0
    Do While (lngLp < pTimer.Count)
        If Not (pTimer.Strings(lngLp) Like "TEXT##") Then
            ' 正しくないｴﾝﾄﾘは削除
            Call pTimer.Delete(lngLp)
        Else
            If pIni.GetEntry(MDEF_INI_SEC_TIMER, pTimer.Strings(lngLp), strName) <> E_IniCtrlResult.icrSuccess Then
                ' 正しくないｴﾝﾄﾘは削除
                Call pTimer.Delete(lngLp)
            Else
                If Trim(strName) = "" Then
                    ' 不要なｴﾝﾄﾘは削除
                    Call pTimer.Delete(lngLp)
                Else
                    pLine.CommaText = strName
                    pTimer.Strings(lngLp) = pTimer.Strings(lngLp) & "," & UCase(Trim(pLine.Strings(2)))
                    lngLp = lngLp + 1
                End If
            End If
        End If
    Loop
    
    
    ' ﾊﾟﾗﾒｰﾀﾃｷｽﾄﾌｧｲﾙのｴﾝﾄﾘを抽出
    Call pIni.GetEntryList(MDEF_INI_SEC_PARAM, pParam)
    Call pParam.SetTrim(True)
    Call pParam.SetUCase
    lngLp = 0
    Do While (lngLp < pParam.Count)
        If Not (pParam.Strings(lngLp) Like "TEXT##") Then
            ' 正しくないｴﾝﾄﾘは削除
            Call pParam.Delete(lngLp)
        Else
            If pIni.GetEntry(MDEF_INI_SEC_PARAM, pParam.Strings(lngLp), strName) <> E_IniCtrlResult.icrSuccess Then
                ' 正しくないｴﾝﾄﾘは削除
                Call pParam.Delete(lngLp)
            Else
                If Trim(strName) = "" Then
                    ' 不要なｴﾝﾄﾘは削除
                    Call pParam.Delete(lngLp)
                Else
                    pLine.CommaText = strName
                    pParam.Strings(lngLp) = pParam.Strings(lngLp) & "," & UCase(Trim(pLine.Strings(2)))
                    lngLp = lngLp + 1
                End If
            End If
        End If
    Loop
    
    
    ' 必要なﾃｷｽﾄﾌｧｲﾙの一覧を生成
    lngLp = 0
    Do While (lngLp < Me.UnitCount)
    
        Set pUnit = Me.UnitByIndex(lngLp)
        If (pUnit Is Nothing) Then
            lngRet = -2
            GoTo ExitFunc
        End If
            
        If pUnit.enmArea = E_EcidAreaType.eeat_PcFile Then
            ' PC系
            strName = MDEF_CACHE_ID_PC & "_" & "00"
            If mclsTextList.SearchStringsEx(strName, , , , , True, 1) < 0 Then
                ' PC系が初ならﾘｽﾄへ追加
                Call mclsTextList.Add(strName & "," & SYS_MAIN_DIR & SYS_SUB_DIR & SYS_LIST3_DIR & SYS_LIST3_DIR_SUB_SEMI & MDEF_PCTEXT_FILE)
            End If
            
        ElseIf pUnit.enmArea = E_EcidAreaType.eeat_PlcTimer Then
            ' PLCﾀｲﾏｰ
            lngUNo = -1
            lngPos = 0
            Do While (lngPos < pTimer.Count)
                pLine.CommaText = pTimer.Strings(lngPos)
                lngFNo = pOpal.CLngDef(Mid(pLine.Strings(0), Len("TEXT") + 1, Len("##")))
                strName = MDEF_CACHE_ID_TIMER & "_" & Format(lngFNo, "00")
                If pUnit.lngGroup = lngFNo Then
                    lngUNo = lngPos
                    If mclsTextList.SearchStringsEx(strName, , , , , True, 1) < 0 Then
                        ' 当該ﾀｲﾏｰﾃｷｽﾄが初なら追加
                        Call mclsTextList.Add(strName & "," & SYS_MAIN_DIR & SYS_SUB_DIR & SYS_TIM_TEXT_DIR & pLine.Strings(1))
                    End If
                    Exit Do
                End If
                lngPos = lngPos + 1
            Loop
            If lngUNo < 0 Then
                ' ECID定義のﾀｲﾏｰﾃｷｽﾄ番号に該当するﾃｷｽﾄ設定がMonitorText.Iniに無い
                lngRet = -3
                GoTo ExitFunc
            End If
            
        ElseIf pUnit.enmArea = E_EcidAreaType.eeat_PlcParam Then
            ' PLCﾊﾟﾗﾒｰﾀ
            lngUNo = -1
            lngPos = 0
            Do While (lngPos < pParam.Count)
                pLine.CommaText = pParam.Strings(lngPos)
                lngFNo = pOpal.CLngDef(Mid(pLine.Strings(0), Len("TEXT") + 1, Len("##")))
                strName = MDEF_CACHE_ID_PARAM & "_" & Format(lngFNo, "00")
                If pUnit.lngGroup = lngFNo Then
                    lngUNo = lngPos
                    If mclsTextList.SearchStringsEx(strName, , , , , True, 1) < 0 Then
                        ' 当該ﾊﾟﾗﾒｰﾀﾃｷｽﾄが初なら追加
                        Call mclsTextList.Add(strName & "," & SYS_MAIN_DIR & SYS_SUB_DIR & SYS_PAR_TEXT_DIR & pLine.Strings(1))
                    End If
                    Exit Do
                End If
                lngPos = lngPos + 1
            Loop
            If lngUNo < 0 Then
                ' ECID定義のﾊﾟﾗﾒｰﾀﾃｷｽﾄ番号に該当するﾃｷｽﾄ設定がMonitorText.Iniに無い
                lngRet = -4
                GoTo ExitFunc
            End If
        
        Else
            ' 不明なｴﾘｱ種別 (通常、起きません)
            lngRet = -5
            GoTo ExitFunc
        End If
        
        Set pUnit = Nothing
        
        lngLp = lngLp + 1
    Loop
    
    
    ' 各ﾃｷｽﾄをｷｬｯｼｭに読み込む
    lngLp = 0
    Do While (lngLp < mclsTextList.Count)
    
        ' ﾃｷｽﾄ毎の準備
        Set pFile = New StringListClass
        
        ' 1ﾃｷｽﾄをﾛｰﾄﾞ
        pLine.CommaText = mclsTextList.Strings(lngLp)
        strName = UCase(Trim(pLine.Strings(0)))
        strFile = pLine.Strings(1)
        Call pFile.LoadFromFile(strFile)
        
        ' 左右の空白を除去
        Call pFile.SetTrim
    
        ' 改行のみの行全体とｺﾒﾝﾄ行全体とｺﾒﾝﾄ文字以右を除去
        lngCt = 0
        Do While (lngCt < pFile.Count)
            lngPos = InStr(1, pFile.Strings(lngCt), MDEF_DEFINE_REMARK, vbTextCompare)
            If 0 < lngPos Then
                pFile.Strings(lngCt) = Trim(Left(pFile.Strings(lngCt), (lngPos - 1)))
            End If
            If pFile.Strings(lngCt) = "" Then
                Call pFile.Delete(lngCt)
            Else
                lngCt = lngCt + 1
            End If
        Loop
        
        ' ﾃｷｽﾄｷｬｯｼｭへ格納
        Call mobjTextFile.Add(pFile, strName)
        
        Set pFile = Nothing
        
        lngLp = lngLp + 1
    Loop
    
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    Set pUnit = Nothing
    Set pFile = Nothing
    zfunTextFileLoad = lngRet
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunUnitAdd
' 機  能：Ecidﾕﾆｯﾄを単純追加する
' 引  数：String : 名前
' 戻り値：Long : 0～:追加されたｲﾝﾃﾞｯｸｽ番号 0未満:追加失敗
' ---------------------------------------------------------------------------
Private Function zfunUnitAdd(ByVal strECID As String) As Long

    Dim lngRet  As Long
    Dim strWork As String
    Dim pWork   As New EcidUnit
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet = -1
    
    strWork = Trim(strECID)
    If strWork = "" Then
        lngRet = -1     ' 名前不正
        GoTo ExitFunc
    End If
    
    If Not (Me.UnitByName(strWork) Is Nothing) Then
        lngRet = -2     ' ECID重複
        GoTo ExitFunc
    End If
    
    pWork.strECID = strWork
    
    Call FmobjList.Add(pWork, strWork)
    
    lngRet = (FmobjList.Count - 1)
    
ExitFunc:
    On Error GoTo 0
    zfunUnitAdd = lngRet
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunTypeStrToItemMode
' 機  能：文字指定でｱｲﾃﾑﾀｲﾌﾟを得る
' 引  数：String : ｱｲﾃﾑﾀｲﾌﾟ名
' 戻り値：E_ItemMode : ｱｲﾃﾑﾀｲﾌﾟ列挙値
' 備  考：本関数は、ItemFolderｸﾗｽに搭載されているModeFromStrﾒｿｯﾄﾞと同じです
' ---------------------------------------------------------------------------
Private Function zfunTypeStrToItemMode(ByVal strType As String) As E_ItemMode

    Dim strWork As String
    Dim enmRet  As E_ItemMode
    
    
    enmRet = E_ItemMode.eim_Void
    
    strWork = UCase(Trim(strType))
    Select Case strWork
        Case "F10":     enmRet = E_ItemMode.eim_F10_Binary  '  2進
        Case "F11":     enmRet = E_ItemMode.eim_F11_Bool    '  真理値
        Case "F20":     enmRet = E_ItemMode.eim_F20_Ascii   '  ｱｽｷｰ
        Case "F21":     enmRet = E_ItemMode.eim_F21_Jis     '  JIS-8
        Case "F22":     enmRet = E_ItemMode.eim_F22_Char    '  2ﾊﾞｲﾄｷｬﾗ
        Case "F30":     enmRet = E_ItemMode.eim_F30_SInt8   '  8ﾊﾞｲﾄ整数(符号付き)
        Case "F31":     enmRet = E_ItemMode.eim_F31_SInt1   '  1ﾊﾞｲﾄ整数(符号付き)
        Case "F32":     enmRet = E_ItemMode.eim_F32_SInt2   '  2ﾊﾞｲﾄ整数(符号付き)
        Case "F34":     enmRet = E_ItemMode.eim_F34_SInt4   '  4ﾊﾞｲﾄ整数(符号付き)
        Case "F40":     enmRet = E_ItemMode.eim_F40_Float8  '  8ﾊﾞｲﾄ浮動小数点
        Case "F44":     enmRet = E_ItemMode.eim_F44_Float4  '  4ﾊﾞｲﾄ浮動小数点
        Case "F50":     enmRet = E_ItemMode.eim_F50_USInt8  '  8ﾊﾞｲﾄ整数(符号無し)
        Case "F51":     enmRet = E_ItemMode.eim_F51_USInt1  '  1ﾊﾞｲﾄ整数(符号無し)
        Case "F52":     enmRet = E_ItemMode.eim_F52_USInt2  '  2ﾊﾞｲﾄ整数(符号無し)
        Case "F54":     enmRet = E_ItemMode.eim_F54_USInt4  '  4ﾊﾞｲﾄ整数(符号無し)
        Case "F99":     enmRet = E_ItemMode.eim_F99_Variant '  値
    End Select
    
    zfunTypeStrToItemMode = enmRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    mstrPathName = SYS_MAIN_DIR & SYS_SUB_DIR & SYS_DATABASE_DIR
    
    EcvFileName = MDEF_PCDATA_FILE
    
    Call mclsTextList.Clear
    
    Call Me.ReleaseByIndex(-1)
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ﾃﾞｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    Call Me.ExecTerminate
    
End Sub

