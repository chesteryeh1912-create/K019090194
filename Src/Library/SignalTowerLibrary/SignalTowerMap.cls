VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SignalTowerMap"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：Signal Tower Map Module (ｼｸﾞﾅﾙﾀﾜｰ制御ﾏｯﾌﾟﾓｼﾞｭｰﾙ)
' ﾌｧｲﾙ正式名：SignalTowerMap.cls
' ﾌｧｲﾙの説明：ｼｸﾞﾅﾙﾀﾜｰ制御に必要なﾏｯﾌﾟ機能の集合ｸﾗｽ
'
'                       FirstRev.   2009/02/18 By T.Tometsuka. 設計
'                       Rev 00      2009/02/18 By T.Tometsuka. ﾘﾘｰｽ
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


'
'【Property】
'--------------------------------------------------------------------------------
'   ListSrc        R    内部ﾃﾞｰﾀのﾏｯﾌﾟﾘｽﾄの単一行の参照
'   StatusCount    R    ﾏｯﾌﾟのﾘｽﾄ数の参照
'   StatusUnit     R    制御の対象点数の参照
'   StatusValue    R/W  指定ｲﾝﾃﾞｯｸｽの指定点の制御ﾃﾞｰﾀ値の参照と設定
'--------------------------------------------------------------------------------
'
'【Function】
'--------------------------------------------------------------------------------
'   FileLoad        ﾌｧｲﾙからの読み込み
'   FileSave        ﾌｧｲﾙへの書き込み
'   IndexFromAdd    ｱﾄﾞﾚｽ指定のｲﾝﾃﾞｯｸｽ参照
'   IndexToAdd      ｲﾝﾃﾞｯｸｽ指定のｱﾄﾞﾚｽ参照
'   IndexFromName   名前指定のｲﾝﾃﾞｯｸｽ参照
'   IndexToName     ｲﾝﾃﾞｯｸｽ指定のｱﾄﾞﾚｽ参照
'   ListAdd         ﾘｽﾄの行追加
'   ListClear       ﾘｽﾄの全消去
'   ListCopy        ﾘｽﾄのｺﾋﾟｰ受け
'   ListDel         ﾘｽﾄの行削除
'--------------------------------------------------------------------------------
'

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Const MDEF_UNIT_COUNT   As Long = 4


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 外部提供 列挙体
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Enum E_SignalStatusValue     ' ｼｸﾞﾅﾙﾀﾜｰ状態列挙値
    essv_Void                       '  無効値
    essv_On                         '  点灯
    essv_Blink                      '  点滅
End Enum


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mclsMapList     As New StringListClass
'
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：IndexFromAdd
' 機  能：ｱﾄﾞﾚｽを指定してｲﾝﾃﾞｯｸｽを取得する
' 引  数：Long : ｱﾄﾞﾚｽ
' 戻り値：Long : ｲﾝﾃﾞｯｸｽ  -1:該当なし 0～:ｲﾝﾃﾞｯｸｽ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function IndexFromAdd(ByVal lngAdd As Long) As Long
    
    Dim lngRet      As Long
    Dim lngLp       As Long
    Dim lngAns      As Long
    Dim strAdd      As String
    Dim strName     As String
    Dim pOpal       As New OpalClass
    Dim enmVal()    As E_SignalStatusValue
    
    
    lngRet& = -1
    
    lngLp& = 0
    Do While (lngLp& < mclsMapList.Count&)
        lngAns& = zfunListToParam&(mclsMapList.Strings$(lngLp&), strAdd$, strName$, enmVal)
        If lngAns = 0 Then
            If lngAdd& = pOpal.CLngDef&(strAdd$) Then
                lngRet& = lngLp&
                Exit Do
            End If
        End If
        lngLp& = lngLp& + 1
    Loop
    
    Erase enmVal
    
    IndexFromAdd& = lngRet&
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ListClear
' 機  能：ｼｸﾞﾅﾙ制御ﾏｯﾌﾟを初期化する
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ListClear()

    Call mclsMapList.Clear
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ListCopy
' 機  能：ｺﾋﾟｰ元からｺﾋﾟｰ受けする
' 引  数：SignalTowerMap : ｺﾋﾟｰ元への参照
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ListCopy(ByRef pSrc As SignalTowerMap) As Long

    Dim lngRet  As Long
    Dim lngLp   As Long
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet& = -1
    
    If (pSrc Is Nothing) Then
        ' ｺﾋﾟｰ元 参照不可
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    If (pSrc Is Me) Then
        ' ｺﾋﾟｰ元と自身が同じ
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    Call mclsMapList.Clear
    
    lngLp& = 0
    Do While (lngLp& < pSrc.StatusCount&)
        Call mclsMapList.Add(pSrc.ListSrc(lngLp&))
        lngLp& = lngLp& + 1
    Loop
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    ListCopy& = lngRet&
Exit Function
    
ErrFunc:
    lngRet& = Err.Number
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：IndexToAdd
' 機  能：ｲﾝﾃﾞｯｸｽを指定してｱﾄﾞﾚｽを取得する
' 引  数：Long : ｲﾝﾃﾞｯｸｽ
' 戻り値：Long : ｱﾄﾞﾚｽ  -1:該当なし 0～:有効なｱﾄﾞﾚｽ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function IndexToAdd(ByVal lngIndex As Long) As Long

    Dim lngAns      As Long
    Dim lngRet      As Long
    Dim strLine     As String
    Dim strAdd      As String
    Dim strName     As String
    Dim pOpal       As New OpalClass
    Dim enmAns()    As E_SignalStatusValue
    
    
    lngRet& = -1
    
    If lngIndex& < 0 Or mclsMapList.Count& <= lngIndex& Then
        ' ｲﾝﾃﾞｯｸｽ範囲外
        GoTo ExitFunc
    End If
    
    strLine$ = mclsMapList.Strings$(lngIndex&)
    
    lngAns& = zfunListToParam&(strLine$, strAdd$, strName$, enmAns)
    If lngAns& <> 0 Then
        ' 分解できない
        GoTo ExitFunc
    End If
    
    lngRet& = pOpal.CLngDef&(strAdd$)
    
ExitFunc:
    Erase enmAns
    IndexToAdd& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：FileLoad
' 機  能：ﾌｧｲﾙから読み込む
' 引  数：String : ﾌﾙﾊﾟｽ形式のﾌｧｲﾙ名
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function FileLoad(ByVal strFileName As String) As Long

    Dim lngRet      As Long
    Dim lngLp       As Long
    Dim lngAns      As Long
    Dim strLine     As String
    Dim strAdd      As String
    Dim strName     As String
    Dim pList       As New StringListClass
    Dim pLine       As New StringListClass
    Dim enmAns()    As E_SignalStatusValue
    Dim pOpal       As New OpalClass
    
    
    lngRet& = -1
    
    If Not pList.LoadFromFile(strFileName$, True) Then
        ' ﾛｰﾄﾞ時の物理的ｴﾗｰ
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    Me.ListClear
    
    lngLp& = 0
    Do While (lngLp& < pList.Count&)
        strLine$ = pList.Strings$(lngLp&)
        
        lngAns& = zfunListToParam&(strLine$, strAdd$, strName$, enmAns)
        If lngAns& <> 0 Then
            ' 分解できない
            lngRet& = -3
        Else
            lngAns& = Me.ListAdd(pOpal.CLngDef&(strAdd$), strName$, 4, enmAns)
            If lngAns& <> 0 Then
                ' 登録できない
                lngRet& = -4
            End If
        End If
        lngLp& = lngLp& + 1
    Loop
    
    lngRet& = 0
    
ExitFunc:
    FileLoad& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：IndexFromName
' 機  能：ｽﾃｰﾀｽ名を指定してｲﾝﾃﾞｯｸｽを取得する
' 引  数：String : ｽﾃｰﾀｽ名
' 戻り値：Long : ｲﾝﾃﾞｯｸｽ  -1:該当なし 0～:ｲﾝﾃﾞｯｸｽ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function IndexFromName(ByVal strName As String) As Long

    Dim lngRet  As Long
    Dim lngLp   As Long
    Dim strAns  As String
    
    
    lngRet& = -1
    
    lngLp& = 0
    Do While (lngLp& < mclsMapList.Count&)
        strAns$ = Me.IndexToName$(lngLp&)
        If UCase$(Trim$(strAns$)) = UCase$(Trim$(strName$)) Then
            lngRet& = lngLp&
            Exit Do
        End If
        lngLp& = lngLp& + 1
    Loop
    
    IndexFromName& = lngRet&
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：FileSave
' 機  能：ﾌｧｲﾙへ書き出す
' 引  数：String : ﾌﾙﾊﾟｽ形式のﾌｧｲﾙ名
' 戻り値：Long : 結果 0:正常n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function FileSave(ByVal strFileName As String) As Long

    Dim lngRet  As Long
    Dim pOpal   As New OpalClass
    
    
    lngRet& = -1
    
    If pOpal.CheckFileNameString%(strFileName$, True) <> 0 Then
        ' ﾌｧｲﾙ名不正
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    If Not mclsMapList.SaveToFile(strFileName$) Then
        ' 保存時の物理ｴﾗｰ
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    lngRet& = 0
    
ExitFunc:
    FileSave& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：IndexToName
' 機  能：ｲﾝﾃﾞｯｸｽ指定でｽﾃｰﾀｽ名を返す
' 引  数：Long : ｲﾝﾃﾞｯｸｽ
' 戻り値：String : ｽﾃｰﾀｽ名
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function IndexToName(ByVal lngIndex As Long) As String

    Dim lngAns      As Long
    Dim strRet      As String
    Dim strLine     As String
    Dim strAdd      As String
    Dim strName     As String
    Dim enmAns()    As E_SignalStatusValue
    
    
    strRet$ = ""
    
    If lngIndex& < 0 Or mclsMapList.Count& <= lngIndex& Then
        ' ｲﾝﾃﾞｯｸｽ範囲外
        GoTo ExitFunc
    End If
    
    strLine$ = mclsMapList.Strings$(lngIndex&)
    
    lngAns& = zfunListToParam&(strLine$, strAdd$, strName$, enmAns)
    If lngAns& <> 0 Then
        ' 分解できない
        GoTo ExitFunc
    End If
    
    strRet$ = strName$
    
ExitFunc:
    Erase enmAns
    IndexToName$ = strRet$
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ListSrc
' 引   数：ｲﾝﾃﾞｯｸｽ
' 出   力：生の行ﾃﾞｰﾀを返す
' ===========================================================================
Public Property Get ListSrc(ByVal lngIndex As Long) As String

    Dim strRet  As String
    
    
    strRet$ = ""
    If 0 <= lngIndex& And lngIndex& < mclsMapList.Count& Then
        strRet$ = mclsMapList.Strings$(lngIndex&)
    End If
    
    ListSrc$ = strRet$
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ListAdd
' 機  能：ｼｸﾞﾅﾙ制御ﾏｯﾌﾟを追加する
' 引  数：Long                : ｱﾄﾞﾚｽ
'         String              : ｽﾃｰﾀｽ名
'         Integer             : ﾕﾆｯﾄ数
'         E_SignalStatusValue : 制御値
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ListAdd(ByVal lngAdd As Long, ByVal strName As String, ByVal intUnit As Integer, ByRef enmState() As E_SignalStatusValue) As Long

    Dim lngRet      As Long
    Dim lngAns      As Long
    Dim strAns      As String
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet& = -1
    
    If lngAdd& < 0 Then  ' or 9999 < lngAdd then
        ' ｱﾄﾞﾚｽ不正
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    If Trim$(strName$) = "" Then
        ' ｽﾃｰﾀｽ名 不正
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    lngAns& = Me.IndexFromName&(strName$)
    If 0 <= lngAns& Then
        ' ｽﾃｰﾀｽ名 重複
        lngRet& = -4
        GoTo ExitFunc
    End If
    
    lngAns& = Me.IndexFromAdd&(lngAdd&)
    If 0 <= lngAns Then
        ' ｱﾄﾞﾚｽ重複
        lngRet& = -5
        GoTo ExitFunc
    End If
    
    If intUnit% <> MDEF_UNIT_COUNT& Then
        ' ﾕﾆｯﾄ数不一致
        lngRet& = -6
        GoTo ExitFunc
    End If
    
    strAns$ = zfunListFromParam$(Trim$(CStr(lngAdd&)), strName$, enmState)
    
    If strAns$ = "" Then
        ' 構築不可 (実際のﾕﾆｯﾄ配列数が不一致の場合もここに来る)
        lngRet& = -7
        GoTo ExitFunc
    End If
    
    Call mclsMapList.Add&(strAns$)
    
    lngRet& = 0
    
ExitFunc:
    On Error GoTo 0
    ListAdd& = lngRet&
Exit Function

ErrFunc:
    lngRet& = Err.Number&
GoTo ExitFunc

End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：StatusCount
' 出   力：ｽﾃｰﾀｽ値のﾚｺｰﾄﾞ数
' ===========================================================================
Public Property Get StatusCount() As Long

    StatusCount& = mclsMapList.Count&
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ListDel
' 機  能：ｼｸﾞﾅﾙ制御ﾏｯﾌﾟを削除する
' 引  数：Long : ｲﾝﾃﾞｯｸｽ
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ListDel(ByVal lngIndex As Long) As Long

    Dim lngRet  As Long
    
    
    lngRet& = -1
    
    If lngIndex& < 0 Or mclsMapList.Count& <= lngIndex& Then
        ' ｲﾝﾃﾞｯｸｽ範囲外
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    Call mclsMapList.Delete(lngIndex&)
    
    lngRet& = 0
    
ExitFunc:
    ListDel = lngRet&
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：StatusUnit
' 出   力：ｽﾃｰﾀｽのﾕﾆｯﾄ数
' ===========================================================================
Public Property Get StatusUnit() As Integer

    StatusUnit% = MDEF_UNIT_COUNT&
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：StatusValue
' 引   数：ｲﾝﾃﾞｯｸｽと制御値のﾕﾆｯﾄ番号
' 入   力：状態値
' ===========================================================================
Public Property Let StatusValue(ByVal lngIndex As Long, ByVal intUnit As Integer, ByVal enmState As E_SignalStatusValue)

    Dim lngAns      As Long
    Dim strLine     As String
    Dim strAdd      As String
    Dim strName     As String
    Dim enmAns()    As E_SignalStatusValue
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    If lngIndex& < 0 Or mclsMapList.Count& <= lngIndex& Then
        Exit Property
    End If
    
    If intUnit% < 0 Or MDEF_UNIT_COUNT& <= intUnit% Then
        Exit Property
    End If
    
    strLine$ = mclsMapList.Strings$(lngIndex&)
    lngAns& = zfunListToParam&(strLine$, strAdd$, strName$, enmAns)
    If lngAns& <> 0 Then
        Exit Property
    End If
    
    enmAns(intUnit%) = enmState
    
    strLine$ = zfunListFromParam$(strAdd$, strName$, enmAns)
    
    mclsMapList.Strings$(lngIndex&) = strLine$
    
ErrFunc:
    Erase enmAns
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：StatusValue
' 引   数：ｲﾝﾃﾞｯｸｽと制御値のﾕﾆｯﾄ番号
' 出   力：状態値
' ===========================================================================
Public Property Get StatusValue(ByVal lngIndex As Long, ByVal intUnit As Integer) As E_SignalStatusValue

    Dim lngAns      As Long
    Dim strLine     As String
    Dim strAdd      As String
    Dim strName     As String
    Dim enmRet      As E_SignalStatusValue
    Dim enmAns()    As E_SignalStatusValue
    
    
    enmRet = E_SignalStatusValue.essv_Void
    
    If lngIndex& < 0 Or mclsMapList.Count& <= lngIndex& Then
        GoTo ExitFunc
    End If
    
    If intUnit% < 0 Or MDEF_UNIT_COUNT& <= intUnit% Then
        GoTo ExitFunc
    End If
    
    strLine$ = mclsMapList.Strings$(lngIndex&)
    lngAns& = zfunListToParam&(strLine$, strAdd$, strName$, enmAns)
    If lngAns& <> 0 Then
        GoTo ExitFunc
    End If
    
    If intUnit% < LBound(enmAns) Or UBound(enmAns) < intUnit% Then
        GoTo ExitFunc
    End If
    
    enmRet = enmAns(intUnit%)
    
ExitFunc:
    Erase enmAns
    StatusValue = enmRet
End Property

' ---------------------------------------------------------------------------
' 関数名：zfunListFromParam
' 機  能：譲渡された制御ﾊﾟﾗﾒｰﾀを文字列に構築する
' 引  数：String              : ｱﾄﾞﾚｽ表現文字
'         String              : ｽﾃｰﾀｽ名
'         E_SignalStatusValue : 制御値
' 戻り値：String : ﾇﾙ:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunListFromParam(ByVal strAdd As String, ByVal strName As String, ByRef enmState() As E_SignalStatusValue) As String

    Dim strRet      As String
    Dim lngLp       As Long
    Dim lngLo       As Long
    Dim lngHi       As Long
    Dim pLine       As New StringListClass


    Call Err.Clear
    On Error GoTo ErrFunc
    
    strRet$ = ""
    
    lngLo& = LBound(enmState)
    lngHi& = UBound(enmState)
    
    If MDEF_UNIT_COUNT& <> ((lngHi& - lngLo&) + 1) Then
        ' ﾕﾆｯﾄ配列不正 (過不足)
        GoTo ExitFunc
    End If
    
    Call pLine.Add&(Trim$(strAdd$))
    Call pLine.Add&(Trim$(strName$))
    
    lngLp& = lngLo&
    Do While (lngLp& <= lngHi&)
        Call pLine.Add&(Trim(CStr(CLng(enmState(lngLp&)))))
        lngLp& = lngLp& + 1
    Loop
    
    strRet$ = pLine.CommaText$
    
ExitFunc:
    On Error GoTo 0
    zfunListFromParam$ = strRet$
Exit Function

ErrFunc:
    strRet$ = ""
GoTo ExitFunc

End Function

' ---------------------------------------------------------------------------
' 関数名：zfunListToParam
' 機  能：譲渡された文字列を制御ﾊﾟﾗﾒｰﾀに分解する
' 引  数：String              : 入力文字列
'         String              : ｱﾄﾞﾚｽ表現文字格納変数
'         String              : ｽﾃｰﾀｽ名格納変数
'         E_SignalStatusValue : 制御値格納配列
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' ---------------------------------------------------------------------------
Private Function zfunListToParam(ByVal strList As String, ByRef strAdd As String, ByRef strName As String, ByRef enmState() As E_SignalStatusValue) As Long

    Dim lngRet  As Long
    Dim lngAdd  As Long
    Dim lngVal  As Long
    Dim lngHi   As Long
    Dim lngLp   As Long
    Dim pOpal   As New OpalClass
    Dim pLine   As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet& = -1
    
    pLine.CommaText$ = strList$
    If pLine.Count& < (2 + MDEF_UNIT_COUNT&) Then
        ' 要素不足
        lngRet& = -2
        GoTo ExitFunc
    End If
    
    lngAdd& = pOpal.CLngDef&(pLine.Strings$(0), -1)
    If lngAdd& < 0 Then
        ' ｱﾄﾞﾚｽ表現不正
        lngRet& = -3
        GoTo ExitFunc
    End If
    
    If Trim$(pLine.Strings$(1)) = "" Then
        ' ｽﾃｰﾀｽ名表現不正
        lngRet& = -4
        GoTo ExitFunc
    End If
    
    strAdd$ = Trim$(CStr(lngAdd&))
    strName$ = Trim$(pLine.Strings$(1))
    
    Erase enmState
    
    lngHi& = (pLine.Count& - 3)
    ReDim enmState(0 To lngHi&)
    
    lngLp& = 0
    Do While (lngLp& <= lngHi&)
        lngVal& = pOpal.CLngDef&(pLine.Strings$(2 + lngLp&), -1)
        If lngVal < 0 Then
            ' 制御値表現不正
            lngRet& = -5
            GoTo ExitFunc
        End If
        
        enmState(lngLp&) = E_SignalStatusValue.essv_Void
        Select Case lngVal&
            Case 1: enmState(lngLp&) = E_SignalStatusValue.essv_On
            Case 2: enmState(lngLp&) = E_SignalStatusValue.essv_Blink
        End Select
    
        lngLp& = lngLp& + 1
    Loop
    
    lngRet& = 0
    
ExitFunc:
    On Error GoTo 0
    zfunListToParam& = lngRet&
Exit Function

ErrFunc:
    lngRet& = Err.Number&
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    Call Me.ListClear
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ﾃﾞｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    Call Me.ListClear
    
End Sub

