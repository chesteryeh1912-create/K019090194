VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CeidFolder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：CEIDﾌｫﾙﾀﾞｸﾗｽ
' ﾌｧｲﾙ正式名：CeidFolder.cls
' ﾌｧｲﾙの説明：CEIDﾕﾆｯﾄを群管理する機能を提供するｸﾗｽ
'
'                       FirstRev.   2009/03/07 By T.Tometsuka. 設計
'                       Rev 00      2009/03/09 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/03/18 By T.Tometsuka. CEID名の処理手順修正
'                       Rev 02      2009/03/24 By T.Tometsuka. 列挙機能にﾌｨﾙﾀ追加
'                       Rev 03      2009/04/01 By T.Tometsuka. SaveToFile機能修正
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
' 関数名：LoadFromFile
' 機  能：CEIDとRPTIDのﾘﾝｸﾃｰﾌﾞﾙをﾌｧｲﾙから読み込む
' 引  数：String      : ﾌﾙﾊﾟｽ表現のﾌｧｲﾙ名
'         RptidFolder : RPTIDﾘﾌｧﾚﾝｽｵﾌﾟｼｮﾝ (指定すればRPTIDの妥当性まで検証する、省略時はRPTID検査なし)
'         Boolean     : 追加読み込みｵﾌﾟｼｮﾝﾌﾗｸﾞ (既定値はOFF、すなわち新規読み込み)
' 戻り値：Long : 結果 0:成功 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LoadFromFile(ByVal strFileName As String, _
                    Optional ByRef pRptidList As RptidFolder = Nothing, _
                    Optional ByVal blnAddLoad As Boolean = False) As Long

    Dim lngRet      As Long
    Dim lngLp       As Long
    Dim lngCt       As Long
    Dim lngAns      As Long
    Dim blnEnabled  As Boolean
    Dim strCeid     As String
    Dim strRptid    As String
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
        
        strCeid = pLine.Strings(0)
        Call pLine.Delete(0)
        
        lngAns = Me.CeidAdd(strCeid)
        If lngAns < 0 Then
            lngRet = -4     ' 重複したCEIDあり (もしくは追加不能な何らかのｴﾗｰ発生)
            GoTo ExitFunc
        End If
        
        If (Me.UnitByCeid(strCeid) Is Nothing) Then
            lngRet = -5     ' CEID追加失敗 (Addで成功したが参照できない矛盾したｴﾗｰ？)
            GoTo ExitFunc
        End If
        
        blnEnabled = pOpal.CBoolDef(pLine.Strings(0))
        Call pLine.Delete(0)
        
        With Me.UnitByCeid(strCeid)
        
            .blnEnable = blnEnabled
            
            lngCt = 0
            Do While (lngCt < pLine.Count)
            
                strRptid = pLine.Strings(lngCt)
                If Not (pRptidList Is Nothing) Then
                    If (pRptidList.UnitByRptid(strRptid) Is Nothing) Then
                        lngRet = -6     ' 無効なRPTID (RPTIDﾘｽﾄに該当するRPTIDなし)
                        Call Me.CeidDel(strCeid)
                        GoTo ExitFunc
                    End If
                End If
                
                lngAns = .RptidAdd(strRptid)
                If lngAns < 0 Then
                    lngRet = -7     ' RPTIDﾘﾝｸ追加失敗 (たぶん、重複とか)
                    Call Me.CeidDel(strCeid)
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
' 関数名：CeidAdd
' 機  能：自身のﾘｽﾄにCEIDを追加する
' 引  数：String : CEID
' 戻り値：Long : 追加されたｲﾝﾃﾞｯｸｽ (0～)  0未満はNG
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CeidAdd(ByVal strCeid As String) As Long

    Dim lngRet  As Long
    Dim strWork As String
    Dim pUnit   As New CeidUnit
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet = -1
    
    If Trim(strCeid) = "" Then
        lngRet = -2     ' 名前不正
        GoTo ExitFunc
    End If
    
    If Not (Me.UnitByCeid(strCeid) Is Nothing) Then
        lngRet = -3     ' 重複
        GoTo ExitFunc
    End If
    
    strWork = Trim(CStr(mclsOpal.CLngDef(strCeid)))
    pUnit.strCeid = Trim(strWork)
    
    Call FmobjList.Add(pUnit, strWork)
    
    lngRet = (FmobjList.Count - 1)
    
ExitFunc:
    On Error GoTo 0
    CeidAdd = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Copy
' 機  能：自身へのｺﾋﾟｰを受ける
' 引  数：CeidFolder : ｺﾋﾟｰ元
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function Copy(ByRef pSrc As CeidFolder) As Boolean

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

            lngAns = CeidAdd(.UnitByIndex(lngLp).strCeid)
            If lngAns < 0 Then
                GoTo ExitFunc
            End If

            If (Me.UnitByCeid(.UnitByIndex(lngLp).strCeid) Is Nothing) Then
                GoTo ExitFunc
            End If

            If Not Me.UnitByCeid(.UnitByIndex(lngLp).strCeid).Copy(.UnitByIndex(lngLp)) Then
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
' 関数名：CeidDel
' 機  能：自身のﾘｽﾄからCEIDを削除する
' 引  数：String : CEID
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CeidDel(ByVal strCeid As String) As Long

    Dim lngRet  As Long
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet = -1
    
    ' 実態はﾘﾘｰｽﾒｿｯﾄﾞと同じ
    Call Me.ReleaseByCeid(strCeid)
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    CeidDel = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CeidList
' 機  能：自身のCEIDﾘｽﾄを返す
' 引  数：StringList : ﾘｽﾄ格納用
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CeidList(ByRef pList As StringListClass) As Boolean

    Dim blnRet  As Boolean
    Dim lngLp   As Long
    
    
    blnRet = False
    
    If (pList Is Nothing) Then
        blnRet = False
        GoTo ExitFunc
    End If
    
    Call pList.Clear
    
    lngLp = 0
    Do While (lngLp < Me.UnitCount)
        Call pList.Add(Me.UnitByIndex(lngLp).strCeid)
        lngLp = lngLp + 1
    Loop
    
    blnRet = True
    
ExitFunc:
    CeidList = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SaveToFile
' 機  能：CEIDとRPTIDのﾘﾝｸﾃｰﾌﾞﾙをﾌｧｲﾙへ書き出す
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
            
            If Not .RptidList(pLine) Then
                lngRet = -2     ' ﾘﾝｸﾃｰﾌﾞﾙ作成不可
                GoTo ExitFunc
            End If
    
            If .blnEnable Then
                Call pLine.Insert(0, Trim(CStr(1)))
            Else
                Call pLine.Insert(0, Trim(CStr(0)))
            End If
            Call pLine.Insert(0, .strCeid)
            
        End With
                
        If 0 < pLine.Count Then
            Call pFile.Add(pLine.CommaText)
        End If
        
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
' ﾌﾟﾛﾊﾟﾃｨ：UnitByIndex
' 出   力：ﾕﾆｯﾄ本体へのｲﾝﾃﾞｯｸｽ参照
' ===========================================================================
Public Property Get UnitByIndex(ByVal lngIndex As Long) As CeidUnit

    Call Err.Clear
    On Error Resume Next
    
    Set UnitByIndex = FmobjList.Item((lngIndex + 1))
    
    If Err.Number <> 0 Then
        Set UnitByIndex = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitByCEID
' 出   力：ﾕﾆｯﾄ本体への参照
' ===========================================================================
Public Property Get UnitByCeid(ByVal strCeid As String) As CeidUnit

    Dim strWork As String
    
    
    Call Err.Clear
    On Error Resume Next
    
    strWork = Trim(CStr(mclsOpal.CLngDef(strCeid)))
    
    Set UnitByCeid = FmobjList.Item(strWork)
    
    If Err.Number <> 0 Then
        Set UnitByCeid = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitCount
' 引   数：ｵﾌﾟｼｮﾝ ﾌｨﾙﾀ
' 出   力：ﾕﾆｯﾄの総ﾘｽﾄ数
' ===========================================================================
Public Property Get UnitCount(Optional ByVal blnEnable As Boolean = False) As Long

    Dim lngLp   As Long
    Dim lngRet  As Long
    
    
    If Not blnEnable Then
        ' 全部
        UnitCount = FmobjList.Count
    Else
        ' 有効なやつだけ
        lngRet = 0
        lngLp = 0
        Do While (lngLp < FmobjList.Count)
            If Me.UnitByIndex(lngLp).blnEnable Then
                lngRet = lngRet + 1
            End If
            lngLp = lngLp + 1
        Loop
        UnitCount = lngRet
    End If
        
End Property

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
' 関数名：ReleaseByCeid
' 機  能：名前指定のﾕﾆｯﾄ開放処理
' 引  数：String : 名前
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ReleaseByCeid(ByVal strCeid As String)

    Dim strWork As String
    
    
    If UCase(Trim(strCeid)) = "" Then
        ' 全消去
        Do While 0 < FmobjList.Count
            Call FmobjList.Remove(1)
        Loop
        
    Else
        ' 単一消去
        strWork = Trim(CStr(mclsOpal.CLngDef(strCeid)))
        If Not (FmobjList.Item(strWork) Is Nothing) Then
            Call FmobjList.Remove(strWork)
        End If
    End If
    
End Sub

