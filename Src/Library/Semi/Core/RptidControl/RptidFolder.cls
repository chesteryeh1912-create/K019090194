VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "RptidFolder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：RPTIDﾌｫﾙﾀﾞｸﾗｽ
' ﾌｧｲﾙ正式名：RptidFolder.cls
' ﾌｧｲﾙの説明：RPTIDﾕﾆｯﾄを群管理する機能を提供するｸﾗｽ
'
'                       FirstRev.   2009/03/07 By T.Tometsuka. 設計
'                       Rev 00      2009/03/09 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/03/18 By T.Tometsuka. RPTID名の処理手順修正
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
' 機  能：RPTIDとVIDのﾘﾝｸﾃｰﾌﾞﾙをﾌｧｲﾙから読み込む
' 引  数：String    : ﾌﾙﾊﾟｽ表現のﾌｧｲﾙ名
'         VidFolder : VIDﾘﾌｧﾚﾝｽｵﾌﾟｼｮﾝ (指定すればﾌｧｲﾙのVIDの妥当性まで検証する、省略時はVID検査なし)
'         Boolean   : 追加読み込みｵﾌﾟｼｮﾝﾌﾗｸﾞ (既定値はOFF、すなわち新規読み込み)
' 戻り値：Long : 結果 0:成功 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LoadFromFile(ByVal strFileName As String, _
                    Optional ByRef pVidList As VidFolder = Nothing, _
                    Optional ByVal blnAddLoad As Boolean = False) As Long

    Dim lngRet      As Long
    Dim lngLp       As Long
    Dim lngCt       As Long
    Dim lngAns      As Long
    Dim strRptid    As String
    Dim strVid      As String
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
        If pLine.Count < 2 Then
            lngRet = -3     ' ﾌｨｰﾙﾄﾞ不足
            GoTo ExitFunc
        End If
        
        Call pLine.SetTrim
        
        strRptid = pLine.Strings(0)
        Call pLine.Delete(0)
        
        lngAns = Me.RptidAdd(strRptid)
        If lngAns < 0 Then
            lngRet = -4     ' 重複したRPTIDあり (もしくは追加不能な何らかのｴﾗｰ発生)
            GoTo ExitFunc
        End If
        
        If (Me.UnitByRptid(strRptid) Is Nothing) Then
            lngRet = -5     ' RPTID追加失敗 (Addで成功したが参照できない矛盾したｴﾗｰ？)
            GoTo ExitFunc
        End If
        
        With Me.UnitByRptid(strRptid)
            lngCt = 0
            Do While (lngCt < pLine.Count)
            
                strVid = pLine.Strings(lngCt)
                If Not (pVidList Is Nothing) Then
                    If (pVidList.UnitByVID(strVid) Is Nothing) Then
                        lngRet = -6     ' 無効なVID (VIDﾘｽﾄに該当するSVIDもDVIDもない)
                        Call Me.RptidDel(strRptid)
                        GoTo ExitFunc
                    End If
                End If
                
                lngAns = .VidAdd(strVid)
                If lngAns < 0 Then
                    lngRet = -7     ' VIDﾘﾝｸ追加失敗 (たぶん、重複とか)
                    Call Me.RptidDel(strRptid)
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
' 関数名：RptidAdd
' 機  能：自身のﾘｽﾄにRPTIDを追加する
' 引  数：String : RPTID
' 戻り値：Long : 追加されたｲﾝﾃﾞｯｸｽ (0～)  0未満はNG
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RptidAdd(ByVal strRptid As String) As Long

    Dim lngRet  As Long
    Dim strWork As String
    Dim pUnit   As New RptidUnit
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet = -1
    
    If Trim(strRptid) = "" Then
        lngRet = -2     ' 名前不正
        GoTo ExitFunc
    End If
    
    If Not (Me.UnitByRptid(strRptid) Is Nothing) Then
        lngRet = -3     ' 重複
        GoTo ExitFunc
    End If
    
    strWork = Trim(CStr(mclsOpal.CLngDef(strRptid)))
    pUnit.strRptid = strWork
    
    Call FmobjList.Add(pUnit, strWork)
    
    lngRet = (FmobjList.Count - 1)
    
ExitFunc:
    On Error GoTo 0
    RptidAdd = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Copy
' 機  能：自身へのｺﾋﾟｰを受ける
' 引  数：RptidFolder : ｺﾋﾟｰ元
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function Copy(ByRef pSrc As RptidFolder) As Boolean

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

            lngAns = RptidAdd(.UnitByIndex(lngLp).strRptid)
            If lngAns < 0 Then
                GoTo ExitFunc
            End If

            If (Me.UnitByRptid(.UnitByIndex(lngLp).strRptid) Is Nothing) Then
                GoTo ExitFunc
            End If

            If Not Me.UnitByRptid(.UnitByIndex(lngLp).strRptid).Copy(.UnitByIndex(lngLp)) Then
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
' 関数名：RptidDel
' 機  能：自身のﾘｽﾄからRPTIDを削除する
' 引  数：String : RPTID
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RptidDel(ByVal strRptid As String) As Long

    Dim lngRet  As Long
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet = -1
    
    ' 実態はﾘﾘｰｽﾒｿｯﾄﾞと同じ
    Call Me.ReleaseByRptid(strRptid)
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    RptidDel = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RptidList
' 機  能：自身のRPTIDﾘｽﾄを返す
' 引  数：StringList : ﾘｽﾄ格納用
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RptidList(ByRef pList As StringListClass) As Boolean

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
        Call pList.Add(Me.UnitByIndex(lngLp).strRptid)
        lngLp = lngLp + 1
    Loop
    
    blnRet = True
    
ExitFunc:
    RptidList = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SaveToFile
' 機  能：RPTIDとVIDのﾘﾝｸﾃｰﾌﾞﾙをﾌｧｲﾙへ書き出す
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
            
            If Not .VidList(pLine) Then
                lngRet = -2     ' ﾘﾝｸﾃｰﾌﾞﾙ作成不可
                GoTo ExitFunc
            End If
    
            If 0 < pLine.Count Then
                Call pLine.Insert(0, .strRptid)
            End If
            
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
Public Property Get UnitByIndex(ByVal lngIndex As Long) As RptidUnit

    Call Err.Clear
    On Error Resume Next
    
    Set UnitByIndex = FmobjList.Item((lngIndex + 1))
    
    If Err.Number <> 0 Then
        Set UnitByIndex = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitByRPTID
' 出   力：ﾕﾆｯﾄ本体への参照
' ===========================================================================
Public Property Get UnitByRptid(ByVal strRptid As String) As RptidUnit

    Dim strWork As String
    
    
    Call Err.Clear
    On Error Resume Next
    
    strWork = Trim(CStr(mclsOpal.CLngDef(strRptid)))
    
    Set UnitByRptid = FmobjList.Item(strWork)
    
    If Err.Number <> 0 Then
        Set UnitByRptid = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitCount
' 出   力：ﾕﾆｯﾄの総ﾘｽﾄ数
' ===========================================================================
Public Property Get UnitCount() As Long

    UnitCount = FmobjList.Count
    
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
' 関数名：ReleaseByRptid
' 機  能：名前指定のﾕﾆｯﾄ開放処理
' 引  数：String : 名前
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ReleaseByRptid(ByVal strRptid As String)

    Dim strWork As String
    
    If UCase(Trim(strRptid)) = "" Then
        ' 全消去
        Do While 0 < FmobjList.Count
            Call FmobjList.Remove(1)
        Loop
        
    Else
        ' 単一消去
        strWork = Trim(CStr(mclsOpal.CLngDef(strRptid)))
        If Not (FmobjList.Item(strWork) Is Nothing) Then
            Call FmobjList.Remove(strWork)
        End If
    End If
    
End Sub

