VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "RptidUnit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：RPTID単体ｸﾗｽ
' ﾌｧｲﾙ正式名：RptidUnit.cls
' ﾌｧｲﾙの説明：RPTIDのﾃﾞｰﾀを単体で持つｸﾗｽ
'
'                       FirstRev.   2009/03/07 By T.Tometsuka. 設計
'                       Rev 00      2009/03/09 By T.Tometsuka. ﾘﾘｰｽ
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
Public strRptid         As String


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mclsVidList     As New StringListClass

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Copy
' 機  能：自身へのｺﾋﾟｰを受ける
' 引  数：RptidUnit : ｺﾋﾟｰ元
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function Copy(ByRef pSrc As RptidUnit) As Boolean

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
    
    Call Me.VidDel
    
    Me.strRptid = pSrc.strRptid
    
    lngLp = 0
    Do While (lngLp < pSrc.VidCount)
    
        With pSrc
        
            strAns = .VidName(lngLp)
            If strAns = "" Then
                GoTo ExitFunc
            End If
            
            lngAns = Me.VidAdd(strAns)
            If lngAns < 0 Then
                GoTo ExitFunc
            End If
        
            lngAns = Me.VidIndex(strAns)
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
' 関数名：VidAdd
' 機  能：自身のﾘｽﾄにVIDを追加する
' 引  数：String : VID
' 戻り値：Long : 追加されたｲﾝﾃﾞｯｸｽ (0～)  0未満はNG
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function VidAdd(ByVal strVid As String) As Long

    Dim lngRet  As Long
    Dim strWork As String
    
    
    lngRet = -1
    
    If 0 <= Me.VidIndex(strVid) Then
        lngRet = -2     ' 重複
        GoTo ExitFunc
    End If
    
    strWork = Trim(strVid)
    lngRet = mclsVidList.Add(strWork)
    
ExitFunc:
    VidAdd = lngRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：VidCount
' 出   力：自身にﾘﾝｸしているVIDﾘｽﾄの数
' ===========================================================================
Public Property Get VidCount() As Long

    VidCount = mclsVidList.Count
    
End Property


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：VidDel
' 機  能：自身のﾘｽﾄからVIDを削除する
' 引  数：String : VID、省略した場合は全て削除する
' 戻り値：Long : 結果 0:成功 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function VidDel(Optional ByVal strVid As String = "") As Long

    Dim lngRet  As Long
    Dim lngIdx  As Long
    Dim lngAns  As Long
    
    
    lngRet = -1
    
    If strVid = "" Then
        Call mclsVidList.Clear
        lngRet = 0
        GoTo ExitFunc
    End If
    
    lngIdx = Me.VidIndex(strVid)
    If lngIdx < 0 Then
        lngRet = -2
        GoTo ExitFunc
    End If
    
    lngAns = Me.VidDelIndex(lngIdx)
    If lngAns <> 0 Then
        lngRet = -3
        GoTo ExitFunc
    End If
    
    lngRet = 0
    
ExitFunc:
    VidDel = lngRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：VidDelIndex
' 機  能：自身のﾘｽﾄからVIDをｲﾝﾃﾞｯｸｽ指定で削除する
' 引  数：Long : VID
' 戻り値：Long : 結果 0:成功 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function VidDelIndex(ByVal lngIndex As Long) As Long

    Dim lngRet  As Long
    
    
    lngRet = -1
    If lngIndex < 0 Or Me.VidCount <= lngIndex Then
        lngRet = -2
        GoTo ExitFunc
    End If
    
    Call mclsVidList.Delete(lngIndex)
    
    lngRet = 0
    
ExitFunc:
    VidDelIndex = lngRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：VidIndex
' 出   力：名前指定によるVIDﾘｽﾄのｲﾝﾃﾞｯｸｽ
' ===========================================================================
Public Property Get VidIndex(ByVal Vid As String) As Long

    Dim lngRet  As Long
    Dim lngLp   As Long
    Dim strWork As String
    
    
    lngRet = -1
    strWork = UCase(Trim(Vid))
    
    lngLp = 0
    Do While (lngLp < Me.VidCount)
        If UCase(Trim(Me.VidName(lngLp))) = strWork Then
            lngRet = lngLp
            Exit Do
        End If
        lngLp = lngLp + 1
    Loop
    
    VidIndex = lngRet
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：VidList
' 機  能：自身のVIDﾘｽﾄを返す
' 引  数：StringList : ﾘｽﾄ格納用
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function VidList(ByRef pList As StringListClass) As Boolean

    Dim blnRet  As Boolean
    Dim lngLp   As Long
    
    
    blnRet = False
    
    If (pList Is Nothing) Then
        blnRet = False
        GoTo ExitFunc
    End If
    
    Call pList.Clear
    
    lngLp = 0
    Do While (lngLp < Me.VidCount)
        Call pList.Add(Me.VidName(lngLp))
        lngLp = lngLp + 1
    Loop
    
    blnRet = True
    
ExitFunc:
    VidList = blnRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：VidName
' 出   力：ｲﾝﾃﾞｯｸｽ指定によるVIDﾘｽﾄの名前
' ===========================================================================
Public Property Get VidName(ByVal Index As Long) As String

    Dim pLine   As New StringListClass
    
    
    If Index < 0 Or Me.VidCount <= Index Then
        Exit Property
    End If
    
    pLine.CommaText = mclsVidList.Strings(Index)
    
    VidName = pLine.Strings(0)
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    Call mclsVidList.Clear
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    Call mclsVidList.Clear
    
End Sub

