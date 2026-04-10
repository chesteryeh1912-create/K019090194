Attribute VB_Name = "modEnumWindow"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：Window列挙ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：modEnumWindow.bas
' ﾌｧｲﾙの説明：Windowのﾊﾝﾄﾞﾙとｷｬﾌﾟｼｮﾝを列挙する機能を提供する
'
'                       FirstRev.   2009/04/10 By T.Tometsuka. 設計 (過去のﾓｼﾞｭｰﾙから移植)
'                       Rev 00      2009/04/10 By T.Tometsuka. ﾘﾘｰｽ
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
' 利用APIの宣言 (全て内部利用)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Declare Function EnumWindows Lib "user32" ( _
    ByVal lptrFunc As Long, _
    ByVal lpdwLParam As Long _
) As Long

Private Declare Function FindWindow Lib "user32" Alias "FindWindowA" ( _
    ByVal lpszClassName As String, _
    ByVal lpszWindowName As String _
) As Long

Private Declare Function GetWindowText Lib "user32" Alias "GetWindowTextA" ( _
    ByVal lpdwHwnd As Long, _
    ByVal lpszString As String, _
    ByVal lpdwBufsize As Long _
) As Long
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mclsList    As New StringListClass
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GF_WindowListGet
' 機  能：ｳｨﾝﾄﾞｳﾘｽﾄの取得
' 引  数：StringListClass : ﾘｽﾄを格納する変数
' 戻り値：Long : 0:正常 n:ｴﾗｰ
' 備  考：この関数はｽﾃｯﾌﾟ実行を禁止します。
'         (ほぼ間違いなくVBが制御できなくなる事を覚悟すればｽﾃｯﾌﾟ実行して良い)
'
' 返されるﾘｽﾄは 'nnnn,xxx....xx' という行の集合であり、nはｳｨﾝﾄﾞｳﾊﾝﾄﾞﾙ値、xはﾀｲﾄﾙｷｬﾌﾟｼｮﾝ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GF_WindowListGet(ByRef pList As StringListClass) As Long
    Dim lngRet  As Long
    Dim lngAns  As Long
        
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet& = -1&
    
    If (pList Is Nothing) Then
        lngRet& = -2&
        GoTo ExitFunc
    End If
    
    Call mclsList.Clear
    
    ' ※ 危険 ※    次行の関数をｽﾃｯﾌﾟで実行するとVBが制御不能になる可能性があります。
    lngAns& = EnumWindows(AddressOf zpfncEnumWindowCallback, 0)
    If lngAns& = 0& Then
        lngRet& = -3&
        GoTo ExitFunc
    End If

    Call pList.CopyFrom(mclsList)
    
    lngRet& = 0&

ExitFunc:
    On Error GoTo 0
    GF_WindowListGet& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：zpfncEnumWindowCallback
' 機  能：EnumWindowsのｺｰﾙﾊﾞｯｸ関数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function zpfncEnumWindowCallback(ByVal lnghWnd As Long, ByVal lngParam As Long) As Long
    Dim lngLen  As Long
    Dim strBuf  As String
    Dim strAns  As String

    ' Windowﾀｲﾄﾙの取得
    strBuf$ = Space(255)
    lngLen& = GetWindowText(lnghWnd&, strBuf$, Len(strBuf$))
    strAns$ = Trim(Left(strBuf$, lngLen&))
    
    If strAns$ <> vbNullString$ Then
        Call mclsList.Add(Trim(CStr(lnghWnd&)) & "," & strAns$)
    End If

    ' 次のWindowへ
    zpfncEnumWindowCallback = True

End Function
