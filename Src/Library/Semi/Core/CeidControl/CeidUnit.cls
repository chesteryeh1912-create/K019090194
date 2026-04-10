VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CeidUnit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：CEID単体ｸﾗｽ
' ﾌｧｲﾙ正式名：CeidUnit.cls
' ﾌｧｲﾙの説明：CEIDのﾃﾞｰﾀを単体で持つｸﾗｽ
'
'                       FirstRev.   2009/03/09 By T.Tometsuka. 設計
'                       Rev 00      2009/03/09 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/04/01 By T.Tometsuka. RPTID削除修正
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
' ﾌﾟﾛﾊﾟﾃｨ変数 (実情はPublic宣言)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public blnEnable        As Boolean
Public strCeid          As String


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mclsRptidList   As New StringListClass

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Copy
' 機  能：自身へのｺﾋﾟｰを受ける
' 引  数：CeidUnit : ｺﾋﾟｰ元
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function Copy(ByRef pSrc As CeidUnit) As Boolean

    Dim blnRet  As Boolean
    Dim lngLp   As Long
    Dim lngAns  As Long
    Dim strAns  As String
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    blnRet = False
    
    If (pSrc Is Nothing) Then
        GoTo ExitFunc
    End If
    
    If (pSrc Is Me) Then
        GoTo ExitFunc
    End If
    
    Call Me.RptidDel
    
    Me.blnEnable = pSrc.blnEnable
    Me.strCeid = pSrc.strCeid
    
    lngLp = 0
    Do While (lngLp < pSrc.RptidCount)
    
        With pSrc
        
            strAns = .RptidName(lngLp)
            If strAns = "" Then
                GoTo ExitFunc
            End If
            
            lngAns = Me.RptidAdd(strAns)
            If lngAns < 0 Then
                GoTo ExitFunc
            End If
        
            lngAns = Me.RptidIndex(strAns)
            If lngAns < 0 Then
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
' 関数名：RptidAdd
' 機  能：自身のﾘｽﾄにRPTIDを追加する
' 引  数：String : RPTID
' 戻り値：Long : 追加されたｲﾝﾃﾞｯｸｽ (0～)  0未満はNG
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RptidAdd(ByVal strRptid As String) As Long

    Dim lngRet  As Long
    Dim strWork As String
    
    
    lngRet = -1
    
    If 0 <= Me.RptidIndex(strRptid) Then
        lngRet = -2     ' 重複
        GoTo ExitFunc
    End If
    
    strWork = Trim(strRptid)
    lngRet = mclsRptidList.Add(strWork)
    
ExitFunc:
    RptidAdd = lngRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：RptidCount
' 出   力：自身にﾘﾝｸしているRPTIDﾘｽﾄの数
' ===========================================================================
Public Property Get RptidCount() As Long

    RptidCount = mclsRptidList.Count
    
End Property


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RptidDel
' 機  能：自身のﾘｽﾄからRPTIDを削除する
' 引  数：String : RPTID、省略した場合は全て削除する
' 戻り値：Long : 結果 0:成功 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RptidDel(Optional ByVal strRptid As String = "") As Long

    Dim lngRet  As Long
    Dim lngIdx  As Long
    Dim lngAns  As Long
    
    
    lngRet = -1
    
    If strRptid = "" Then
        Call mclsRptidList.Clear
        lngRet = 0
        GoTo ExitFunc
    End If
    
    lngIdx = Me.RptidIndex(strRptid)
    If lngIdx < 0 Then
        lngRet = -2
        GoTo ExitFunc
    End If
    
    lngAns = Me.RptidDelIndex(lngIdx)
    If lngAns <> 0 Then
        lngRet = -3
        GoTo ExitFunc
    End If
    
    lngRet = 0
    
ExitFunc:
    RptidDel = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RptidDelIndex
' 機  能：自身のﾘｽﾄからRPTIDをｲﾝﾃﾞｯｸｽ指定で削除する
' 引  数：Long : RPTID
' 戻り値：Long : 結果 0:成功 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RptidDelIndex(ByVal lngIndex As Long) As Long

    Dim lngRet  As Long
    
    
    lngRet = -1
    If lngIndex < 0 Or Me.RptidCount <= lngIndex Then
        lngRet = -2
        GoTo ExitFunc
    End If
    
    Call mclsRptidList.Delete(lngIndex)
    
    lngRet = 0
    
ExitFunc:
    RptidDelIndex = lngRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：RptidIndex
' 出   力：名前指定によるRPTIDﾘｽﾄのｲﾝﾃﾞｯｸｽ
' ===========================================================================
Public Property Get RptidIndex(ByVal Rptid As String) As Long

    Dim lngRet  As Long
    Dim lngLp   As Long
    Dim strWork As String
    
    
    lngRet = -1
    strWork = UCase(Trim(Rptid))
    
    lngLp = 0
    Do While (lngLp < Me.RptidCount)
        If UCase(Trim(Me.RptidName(lngLp))) = strWork Then
            lngRet = lngLp
            Exit Do
        End If
        lngLp = lngLp + 1
    Loop
    
    RptidIndex = lngRet
    
End Property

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
    Do While (lngLp < Me.RptidCount)
        Call pList.Add(Me.RptidName(lngLp))
        lngLp = lngLp + 1
    Loop
    
    blnRet = True
    
ExitFunc:
    RptidList = blnRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：RptidName
' 出   力：ｲﾝﾃﾞｯｸｽ指定によるRPTIDﾘｽﾄの名前
' ===========================================================================
Public Property Get RptidName(ByVal Index As Long) As String

    Dim pLine   As New StringListClass
    
    
    If Index < 0 Or Me.RptidCount <= Index Then
        Exit Property
    End If
    
    pLine.CommaText = mclsRptidList.Strings(Index)
    
    RptidName = pLine.Strings(0)
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    Call mclsRptidList.Clear
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    Call mclsRptidList.Clear
    
End Sub

