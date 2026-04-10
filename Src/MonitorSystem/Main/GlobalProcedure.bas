Attribute VB_Name = "GlobalProcedure"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：GlobalProcedure
' ﾌｧｲﾙ正式名：GlobalProcedure.cls
' ﾌｧｲﾙの説明：ｼｽﾃﾑ全体で共通の機能を提供するﾓｼﾞｭｰﾙ
'
' 注意：一部の機能の為だけの関数は記述しない事
'
'                       FirstRev.   2009/02/06 By H.Tokieda. 設計
'                       Rev 00      2009/00/00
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

Private mclsEvtLog      As New UnitLogControl

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：GP_LogError
' 出   力：ﾛｸﾞﾌｧｲﾙのｴﾗｰﾌﾟﾛﾊﾟﾃｨを返す
' ===========================================================================
Public Property Get GP_LogError() As Boolean

    Dim blnRet      As Boolean
    
    blnRet = False
    
    If Not mclsEvtLog Is Nothing Then
        blnRet = mclsEvtLog.LogError
    End If
    
    GP_LogError = blnRet
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GF_LogEvtInit
' 機  能：ｲﾍﾞﾝﾄ系ﾛｸﾞ初期化
' 引  数：String  : ﾛｸﾞ生成ﾙｰﾄﾌｫﾙﾀﾞ
'         String  : ﾛｸﾞﾌｧｲﾙ (ﾌｧｲﾙ名のみ)
'         String  : ﾛｸﾞﾀｲﾄﾙ
'         Integer : 履歴制限日数、ｵﾌﾟｼｮﾝ 0:無制限～365日
'         Integer : 書込ｻｲｽﾞ制限、ｵﾌﾟｼｮﾝ 0:無制限～1024(GB)
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GF_LogEvtInit(ByVal strRoot As String, _
                              ByVal strFile As String, _
                              ByVal strTitle As String, _
                              Optional ByVal intDayLimit As Integer = 0, _
                              Optional ByVal intSizeLimit As Integer = 0) As Long
                           
    Dim lngAns  As Long
    Dim lngRet  As Long
    
    
    lngRet = -1
    
    ' ﾛｸﾞ起動
    lngAns = mclsEvtLog.Initialize(strRoot, strFile, strTitle)
    If lngAns <> 0 Then
        lngRet = lngAns
        GoTo ExitFunc
    End If
    
    ' ﾘﾐｯﾄ設定
    lngAns = mclsEvtLog.LogSetConfig(True, intDayLimit, intSizeLimit)
    If lngAns <> 0 Then
        lngRet = lngAns
        Call mclsEvtLog.LogPut("GF_LogEvtInit｡GLogSetConfig sets the wrong initialization [time" & Trim(CStr(lngAns)) & "]", True)
        GoTo ExitFunc
    End If
    
    lngRet = 0
    
ExitFunc:
    GF_LogEvtInit = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GF_LogEvtTerm
' 機  能：ｲﾍﾞﾝﾄ系ﾛｸﾞ停止
' 引  数：なし
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' 備  考：本関数の戻り値は常に0です
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GF_LogEvtTerm() As Long

    Call mclsEvtLog.LogPut("GF_LogEvtTerm: login to stop execution")         '''' ("GF_LogEvtTerm:ログの停止実施")
    Call mclsEvtLog.LogTerminate
    
    GF_LogEvtTerm = 0
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GS_LogEvt
' 機  能：ｲﾍﾞﾝﾄ系ﾛｸﾞ書き込み
' 引  数：String  : ﾛｸﾞ文字列
'         Boolean : ｵﾌﾟｼｮﾝ、ﾏｰｸﾌﾗｸﾞ
' 戻り値：なし
' 備  考：本関数はﾃｷｽﾄﾛｸﾞｸﾗｽへの引継ぎを行うだけです
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub GS_LogEvt(ByVal strLog As String, Optional ByVal blnMark As Boolean)
    
    Call Err.Clear
    On Error Resume Next
    
    If strLog = "" Then
        ' ﾛｸﾞ指定なし
        GoTo ExitFunc
    End If
    
    If Not mclsEvtLog.Enabled Then
        ' ﾛｸﾞ停止中
        GoTo ExitFunc
    End If
    
    Call mclsEvtLog.LogPut(strLog, blnMark)

ExitFunc:
    On Error GoTo 0
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GS_LogError
' 機  能：ﾃﾞﾊﾞｯｸﾞﾛｸﾞを書き込む
' 引  数：String : 代表ﾒｯｾｰｼﾞ
'         Long   : ｴﾗｰ番号
'         String : 発生元
'         String : ｴﾗｰ内容
' 戻り値：なし
' 備  考：引数は代表ﾒｯｾｰｼﾞを除いて全てErrｵﾌﾞｼﾞｪｸﾄから取得した物で良い
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub GS_LogError(ByVal strLog As String, _
                       ByVal lngErrNum As Long, _
                       ByVal strErrSrc As String, _
                       ByVal strErrDesc As String)
    
    Dim pList   As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    Call pList.Clear
    
    Call pList.Add(strLog)
    Call pList.Add("Err.Number:" & Trim(lngErrNum) & " [0x" & Hex(lngErrNum) & "]")
    Call pList.Add("Err.Source:" & strErrSrc)
    Call pList.Add("Err.Desc. :" & strErrDesc)
    
    Call GS_LogEvtEx(pList, True)

ErrExit:
    On Error GoTo 0
    Call GS_LogEvt("GS_LogError:error during exception log generation [" & Err.Number & "]", True)
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GS_LogEvtEx
' 機  能：ﾛｸﾞのﾘｽﾄ書き込み
' 引  数：StringList : ﾛｸﾞ文字列ﾘｽﾄ
'         Boolean    : ｵﾌﾟｼｮﾝ、ﾏｰｸﾌﾗｸﾞ
' 戻り値：なし
' 備  考：本関数はﾃｷｽﾄﾛｸﾞｸﾗｽへのﾘｽﾄ型の引継ぎを行うだけです
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub GS_LogEvtEx(ByRef pLogList As StringListClass, Optional ByVal blnMark As Boolean = False)

    Call Err.Clear
    On Error Resume Next
    
    If Not mclsEvtLog.Enabled Then
        ' ﾛｸﾞ停止中
        GoTo ExitFunc
    End If

    If (pLogList Is Nothing) Then
        ' ﾘｽﾄ参照不可
        Call GS_LogEvt("GlobalProcedure.GS_LogEvtEx:Request to write list that can not be referenced", True)
        GoTo ExitFunc
    End If
    
    If pLogList.Count < 1 Then
        ' ﾘｽﾄが無行
        Call GS_LogEvt("GlobalProcedure.GS_LogEvtEx:empty list authoring request", True)
        GoTo ExitFunc
    End If
    
    Call mclsEvtLog.LogPutEx(pLogList, blnMark)
        
ExitFunc:
    On Error GoTo 0
End Sub

