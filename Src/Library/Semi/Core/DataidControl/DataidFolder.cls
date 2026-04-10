VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "DataidFolder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：DATAIDﾌｫﾙﾀﾞｸﾗｽ
' ﾌｧｲﾙ正式名：DataidFolder.cls
' ﾌｧｲﾙの説明：DATAIDﾕﾆｯﾄを群管理する機能を提供するｸﾗｽ
'
'                       FirstRev.   2009/03/10 By T.Tometsuka. 設計
'                       Rev 00      2009/03/10 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/03/18 By T.Tometsuka. DATAID名の処理手順修正
'                       Rev 02      2009/04/01 By T.Tometsuka. 抹消時の処理追加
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
Private FmobjList       As New Collection   ' ﾘｽﾄ本体


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mclsOpal        As New OpalClass

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：DataidAdd
' 機  能：自身のﾘｽﾄにDATAIDを追加する
' 引  数：E_EventCtrlDATAID : DATAID
' 戻り値：Long : 追加されたｲﾝﾃﾞｯｸｽ (0～)  0未満はNG
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DataidAdd(ByVal enmDataid As E_EventCtrlDATAID) As Long

    Dim lngRet  As Long
    Dim strWork As String
    Dim pUnit   As New DataidUnit
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet = -1
    
    If enmDataid = E_EventCtrlDATAID.eecd_void Then
        lngRet = -2     ' 不正種別
        GoTo ExitFunc
    End If
    
    If Not (Me.UnitByDataid(enmDataid) Is Nothing) Then
        lngRet = -3     ' 重複
        GoTo ExitFunc
    End If
    
    pUnit.enmDataid = enmDataid
    
    strWork = Trim(CStr(mclsOpal.CLngDef(enmDataid)))
    Call FmobjList.Add(pUnit, strWork)
    
    lngRet = (FmobjList.Count - 1)
    
ExitFunc:
    On Error GoTo 0
    DataidAdd = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：DataidDel
' 機  能：自身のﾘｽﾄからDATAIDを削除する
' 引  数：E_EventCtrlDATAID : DATAID
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DataidDel(ByVal enmDataid As E_EventCtrlDATAID) As Long

    Dim lngRet  As Long
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet = -1
    
    ' 実態はﾘﾘｰｽﾒｿｯﾄﾞと同じ
    Call Me.ReleaseByDataid(enmDataid)
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    DataidDel = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Copy
' 機  能：自身へのｺﾋﾟｰを受ける
' 引  数：CeidFolder : ｺﾋﾟｰ元
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function Copy(ByRef pSrc As DataidFolder) As Boolean

    Dim blnRet  As Boolean
    Dim lngLp   As Long
    Dim lngAns  As Long


    Call Err.Clear
    On Error GoTo ExitFunc

    blnRet = False

    If (pSrc Is Nothing) Then
        GoTo ExitFunc
    End If

    If (pSrc Is Me) Then
        GoTo ExitFunc
    End If

    Call Me.ReleaseByIndex(-1)

    lngLp = 0
    Do While (lngLp < pSrc.UnitCount)

        With pSrc

            If (.UnitByIndex(lngLp) Is Nothing) Then
                GoTo ExitFunc
            End If

            lngAns = DataidAdd(.UnitByIndex(lngLp).enmDataid)
            If lngAns < 0 Then
                GoTo ExitFunc
            End If

            If (Me.UnitByDataid(.UnitByIndex(lngLp).enmDataid) Is Nothing) Then
                GoTo ExitFunc
            End If

            If Not Me.UnitByDataid(.UnitByIndex(lngLp).enmDataid).Copy(.UnitByIndex(lngLp)) Then
                GoTo ExitFunc
            End If

        End With

        lngLp = lngLp + 1
    Loop

    blnRet = True

ExitFunc:
    On Error GoTo 0
    Copy = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LoadFromFile
' 機  能：DATAIDとCEIDのﾘﾝｸﾃｰﾌﾞﾙをﾌｧｲﾙから読み込む
' 引  数：String     : ﾌﾙﾊﾟｽ表現のﾌｧｲﾙ名
'         CeidFolder : CEIDﾘﾌｧﾚﾝｽｵﾌﾟｼｮﾝ (指定すればCEIDの妥当性まで検証する、省略時はCEID検査なし)
'         Boolean    : 追加読み込みｵﾌﾟｼｮﾝﾌﾗｸﾞ (既定値はOFF、すなわち新規読み込み)
' 戻り値：Long : 結果 0:成功 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LoadFromFile(ByVal strFileName As String, _
                    Optional ByRef pCeidList As CeidFolder = Nothing, _
                    Optional ByVal blnAddLoad As Boolean = False) As Long

    Dim lngRet      As Long
    Dim lngLp       As Long
    Dim lngCt       As Long
    Dim lngAns      As Long
    Dim blnEnabled  As Boolean
    Dim strDataID   As String
    Dim strCEID     As String
    Dim strTitle    As String
    'Ins.2015/10/14 Y.Tanabe ***> ' 20210514 allen add
    Dim strCeidTitle As String
    '<***
    Dim enmDataid   As E_EventCtrlDATAID
    Dim pOpal       As New OpalClass
    Dim pFile       As New StringListClass
    Dim pLine       As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet = -1
    
    If Not pFile.LoadFromFile(strFileName, True) Then
        lngRet = -2     ' ﾌｧｲﾙﾛｰﾄﾞ物理ｴﾗｰ
        GoTo ExitFunc
    End If
    
    
    If Not blnAddLoad Then
        Call Me.ReleaseByIndex(-1)
    End If
    
    lngLp = 0
    Do While (lngLp < pFile.Count)
    
        pLine.CommaText = pFile.Strings(lngLp)
        If pLine.Count < 1 Then
            lngRet = -3     ' ﾌｨｰﾙﾄﾞ不足
            GoTo ExitFunc
        End If
        
        Call pLine.SetTrim
        
        strTitle$ = pLine.Strings(0)
        Call pLine.Delete(0)
        
        enmDataid = Me.VarToDataid(pLine.Strings(0))
        Call pLine.Delete(0)
        
        lngAns = Me.DataidAdd(enmDataid)
        If lngAns < 0 Then
            lngRet = -4     ' 重複したDATAIDあり (もしくは追加不能な何らかのｴﾗｰ発生)
            GoTo ExitFunc
        End If
        
        If (Me.UnitByDataid(enmDataid) Is Nothing) Then
            lngRet = -5     ' DATAID追加失敗 (Addで成功したが参照できない矛盾したｴﾗｰ？)
            GoTo ExitFunc
        End If
        
        With Me.UnitByDataid(enmDataid)
            .TitleName$ = strTitle$
'Ins.2015/10/14 Y.Tanabe ***> ' 20210514 allen add
            .CeidTitleName$ = .TitleName$ 'strCeidTitle$
            '<***
            lngCt = 0
            Do While (lngCt < pLine.Count)
            
                strCEID = pLine.Strings(lngCt)
                If Not (pCeidList Is Nothing) Then
                    If (pCeidList.UnitByCeid(strCEID) Is Nothing) Then
                        lngRet = -6     ' 無効なCEID (CEIDﾘｽﾄに該当するCEIDなし)
                        Call Me.DataidDel(enmDataid)
                        GoTo ExitFunc
                    End If
                End If
                
                lngAns = .CeidAdd(strCEID)
                If lngAns < 0 Then
                    lngRet = -7     ' CEIDﾘﾝｸ追加失敗 (CEIDﾘﾝｸ数過多もしくはCEID重複)
                    Call Me.DataidDel(enmDataid)
                    GoTo ExitFunc
                End If
                
                lngCt = lngCt + 1
            Loop
        End With

        lngLp = lngLp + 1
    Loop
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    LoadFromFile = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ReleaseByDataid
' 機  能：名前指定のﾕﾆｯﾄ開放処理
' 引  数：String : 名前
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ReleaseByDataid(ByVal enmDataid As E_EventCtrlDATAID)

    Dim lngLp   As Long
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    If enmDataid = E_EventCtrlDATAID.eecd_void Then
        ' 全消去
        Do While 0 < Me.UnitCount
            Call Me.ReleaseByIndex(0)
        Loop
        
    Else
        ' 単一消去
        lngLp = 0
        Do While (lngLp < Me.UnitCount)
            If Me.UnitByIndex(lngLp).enmDataid = enmDataid Then
                Call Me.ReleaseByIndex(lngLp)
                Exit Do
            End If
            lngLp = lngLp + 1
        Loop
    End If

ExitFunc:
    On Error GoTo 0
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ReleaseByIndex
' 機  能：ｲﾝﾃﾞｯｸｽ指定のﾕﾆｯﾄ開放処理
' 引  数：Long : ｲﾝﾃﾞｯｸｽ
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ReleaseByIndex(ByVal lngIndex As Long)

    Call Err.Clear
    On Error GoTo ExitFunc
    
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

ExitFunc:
    On Error GoTo 0
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SaveToFile
' 機  能：DATAIDとCEIDのﾘﾝｸﾃｰﾌﾞﾙをﾌｧｲﾙへ書き出す
' 引  数：String : ﾌﾙﾊﾟｽ表現のﾌｧｲﾙ名
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SaveToFile(ByVal strFileName As String) As Long

    Dim lngRet  As Long
    Dim lngLp   As Long
    Dim pFile   As New StringListClass
    Dim pLine   As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet = -1
    
    Call pFile.Clear
    
    lngLp = 0
    Do While (lngLp < Me.UnitCount)
    
        With Me.UnitByIndex(lngLp)
        
            Call pLine.Clear
            
            If Not .CEIDList(pLine) Then
                lngRet = -2     ' ﾘﾝｸﾃｰﾌﾞﾙ作成不可
                GoTo ExitFunc
            End If
    
            Call pLine.Insert(0, Trim(CStr(CLng(.enmDataid))))
            
        End With
                
        Call pFile.Add(pLine.CommaText)
        
        lngLp = lngLp + 1
    Loop
    
    If Not pFile.SaveToFile(strFileName) Then
        lngRet = -3     ' ﾌｧｲﾙ保存不可
        GoTo ExitFunc
    End If
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    SaveToFile = lngRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitCount
' 出   力：ﾕﾆｯﾄの総ﾘｽﾄ数
' ===========================================================================
Public Property Get UnitCount() As Long

    UnitCount = FmobjList.Count
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitByDataid
' 出   力：ﾕﾆｯﾄ本体への参照
' ===========================================================================
Public Property Get UnitByDataid(ByVal enmDataid As E_EventCtrlDATAID) As DataidUnit

    Dim strWork As String
    
    
    Call Err.Clear
    On Error Resume Next
    
    strWork = Trim(CStr(mclsOpal.CLngDef(enmDataid)))
    
    Set UnitByDataid = FmobjList.Item(strWork)
    
    If Err.Number <> 0 Then
        Set UnitByDataid = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitByIndex
' 出   力：ﾕﾆｯﾄ本体へのｲﾝﾃﾞｯｸｽ参照
' ===========================================================================
Public Property Get UnitByIndex(ByVal lngIndex As Long) As DataidUnit

    Call Err.Clear
    On Error Resume Next
    
    Set UnitByIndex = FmobjList.Item((lngIndex + 1))
    
    If Err.Number <> 0 Then
        Set UnitByIndex = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：VarToDataid
' 機  能：引数をDATAIDへ変換する
' 引  数：Variant : DATAIDを示す値
' 戻り値：E_EventCtrlDATAID : DATAID列挙値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function VarToDataid(ByVal vntDATAID As Variant) As E_EventCtrlDATAID

    Dim lngNum  As Long
    Dim enmRet  As E_EventCtrlDATAID
    Dim pOpal   As New OpalClass
    
    On Error GoTo ExitFunc
    
    Set pOpal = New OpalClass
    lngNum = pOpal.CLngDef(vntDATAID)
    VarToDataid = lngNum
    
    Set pOpal = Nothing
    Exit Function
    
ExitFunc:
    VarToDataid = E_EventCtrlDATAID.eecd_void
    Err.Clear
    Set pOpal = Nothing
    
End Function

