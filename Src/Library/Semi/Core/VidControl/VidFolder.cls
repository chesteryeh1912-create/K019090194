VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VidFolder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：Vidﾌｫﾙﾀﾞｸﾗｽ
' ﾌｧｲﾙ正式名：VidFolder.cls
' ﾌｧｲﾙの説明：VIDﾕﾆｯﾄを群管理する機能を提供するｸﾗｽ
'
'                       FirstRev.   2009/03/06 By T.Tometsuka. 設計
'                       Rev 00      2009/03/07 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/03/10 By T.Tometsuka. 実体の機能をｱｲﾃﾑｸﾗｽ化
'                       Rev 02      2009/03/11 By T.Tometsuka. 実体の種別初期化機能を追加
'                       Rev 03      2009/03/18 By T.Tometsuka. VID名の扱い手順修正
'                       Rev 04      2009/03/24 By T.Tometsuka. VID列挙関数の追加
'                       Rev 05      2009/03/27 By T.Tometsuka. VIDﾌﾟﾛﾊﾟﾃｨ追加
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
' 内部定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Const MDEF_DEFINE_REMARK    As String = ";"
Private Const MDEF_INI_SEC_SVID     As String = "SVID"
Private Const MDEF_INI_SEC_DVID     As String = "DVID"
' Ins. 2015/11/13 by Y.Tanabe ***>
Private Const MDEF_INI_SEC_ECID     As String = "ECID"
' <***
Private Const MDEF_INI_ENT_VID      As String = "VID_####"
Private Const MDEF_VIDNAME_PREFIX   As String = ""          ' fix_op 指定する場合は任意の文字を数桁で


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mclsOpal                    As New OpalClass
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SvidList
' 機  能：自身のSVIDﾘｽﾄを返す
' 引  数：StringList : ﾘｽﾄ格納用
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SvidList(ByRef pList As StringListClass) As Boolean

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
        If Me.UnitByIndex(lngLp).enmCategory = E_VidCategoryType.evct_StateVar Then
            Call pList.Add(Me.UnitByIndex(lngLp).strVid)
        End If
        lngLp = lngLp + 1
    Loop
    
    blnRet = True
    
ExitFunc:
    SvidList = blnRet
End Function

' Ins. 2015/10/01 by T.Yamashita ==> ' 20210514 allen add
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：DvidList
' 機  能：自身のSVIDﾘｽﾄを返す

' 引  数：StringList : ﾘｽﾄ格納用
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DvidList(ByRef pList As StringListClass) As Boolean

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
        If Me.UnitByIndex(lngLp).enmCategory = E_VidCategoryType.evct_DataVar Then
            Call pList.Add(Me.UnitByIndex(lngLp).strVid)
        End If
        lngLp = lngLp + 1
    Loop
    
    blnRet = True
    
ExitFunc:
    DvidList = blnRet
End Function
' <===


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Clear
' 機  能：全ﾕﾆｯﾄのﾃﾞｰﾀ初期化を行う (登録情報は失われない)
' 引  数：Boolean : ｵﾌﾟｼｮﾝ、DVID型のみ消去ﾌﾗｸﾞ (既定でON)
' 戻り値：なし
' 備  考：引数をFalseとした場合、SVIDのﾃﾞｰﾀ値も初期化するので注意
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Clear(Optional ByVal blnDvidOnly As Boolean = False)

    Dim pUnit   As VidUnit
    
    
    For Each pUnit In FmobjList
        If Not blnDvidOnly Or pUnit.enmCategory = E_VidCategoryType.evct_DataVar Then
            Call pUnit.Unit.Clear
        End If
    Next pUnit
    
    Set pUnit = Nothing
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecInitialize
' 機  能：VIDﾌｫﾙﾀﾞ機能を初期化する
' 引  数：なし
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExecInitialize() As Long

    Dim lngRet  As Long
    
    
    lngRet = -1
    
    Call Me.ReleaseByIndex(-1)
    
    lngRet = 0
    
    ExecInitialize = lngRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExecTerminate
' 機  能：VIDﾌｫﾙﾀﾞ機能を終了する
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ExecTerminate()

    Call Me.ReleaseByIndex(-1)

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LoadFromFile
' 機  能：ﾌｧｲﾙからVID定義情報を読み込む
' 引  数：String  : ﾌﾙﾊﾟｽ表現のﾌｧｲﾙ名
'         Boolean : 追加読み込みｵﾌﾟｼｮﾝﾌﾗｸﾞ (既定値はOFF、すなわち新規読み込み)
' 戻り値：Long : 結果 0:成功 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LoadFromFile(ByVal strFileName As String, Optional ByVal blnAddLoad As Boolean = False) As Long

    Dim lngRet  As Long
    Dim lngLp   As Long
    Dim lngAns  As Long
    Dim lngLen  As Long
    Dim lngCnt  As Long
    Dim lngList As Long
    Dim intPos  As Integer
    Dim strEnt  As String
    Dim strAns  As String
    Dim strVid  As String
    ' Ins. 2015/10/01 by T.Yamashita ===> ' 20210514 allen add
    Dim strUnit As String
    '<===
    Dim strName As String
    Dim enmType As E_ItemMode
    Dim pIni    As New IniFileCtrl
    Dim pOpal   As New OpalClass
    Dim pDvid   As New StringListClass
    Dim pSVID   As New StringListClass
    Dim pEcid   As New StringListClass
    Dim pLine   As New StringListClass


    Call Err.Clear
    On Error GoTo ExitFunc

    lngRet = -1

    ' とりあえずﾌｧｲﾙを読み込んでみる
    If pIni.LoadFromFile(strFileName) <> E_IniCtrlResult.icrSuccess Then
        ' ﾌｧｲﾙﾛｰﾄﾞの物理ｴﾗｰ
        lngRet = -2
        GoTo ExitFunc
    End If

    ' SVIDｴﾝﾄﾘﾘｽﾄ取得
    If pIni.GetEntryList(MDEF_INI_SEC_SVID, pSVID) <> E_IniCtrlResult.icrSuccess Then
        ' ﾌｧｲﾙ構造の不正？
        lngRet = -3
        GoTo ExitFunc
    End If

    ' DVIDｴﾝﾄﾘﾘｽﾄ取得
    If pIni.GetEntryList(MDEF_INI_SEC_DVID, pDvid) <> E_IniCtrlResult.icrSuccess Then
        ' ﾌｧｲﾙ構造の不正？
        lngRet = -4
        GoTo ExitFunc
    End If
    
    ' Ins. 2015/11/13 by Y.Tanabe ***>
    ' ECIDｴﾝﾄﾘﾘｽﾄ取得
    If pIni.GetEntryList(MDEF_INI_SEC_ECID, pEcid) <> E_IniCtrlResult.icrSuccess Then
        ' ﾌｧｲﾙ構造の不正？
        lngRet = -4
        GoTo ExitFunc
    End If
    ' <***

    ' 非追記なら初期化する
    If Not blnAddLoad Then
        Call Me.ReleaseByIndex(-1)
    End If

    strEnt = Replace(MDEF_INI_ENT_VID, "#", "", , , vbTextCompare)


    ' SVID追加
    lngLp = 0
    Do While (lngLp < pSVID.Count)

        If pIni.GetEntry(MDEF_INI_SEC_SVID, strEnt & Format((lngLp + 1), "0000"), strAns) <> E_IniCtrlResult.icrSuccess Then
            lngRet = -5     ' SVIDｴﾝﾄﾘの構造不正
            GoTo ExitFunc
        End If

        intPos = InStr(1, strAns, MDEF_DEFINE_REMARK, vbTextCompare)
        If 0 < intPos Then
            strAns = Left(strAns, (intPos - 1))
        End If
        If Trim(strAns) = "" Then
            ' ｴﾝﾄﾘのﾃﾞｰﾀが空
            lngRet = -6     ' ｴﾝﾄﾘなし
            GoTo ExitFunc
        End If

        pLine.CommaText = Trim(strAns)  ' '0003,F20,16,1,Clock'
        If pLine.Count < 4 Then
            ' ﾌｨｰﾙﾄﾞ足らん
            lngRet = -7     ' ﾚｺｰﾄﾞ不正
            GoTo ExitFunc
        End If

        Call pLine.SetTrim

        ' VID
        strVid = pLine.Strings(0)   ' 名前のﾁｪｯｸはﾕﾆｯﾄ追加関数にて実施するのでここではしない

        ' ﾀｲﾌﾟ
        enmType = zfunTypeStrToItemMode(pLine.Strings(1))
        If enmType = E_ItemMode.eim_Void Then
            lngRet = -8     ' VIDﾘｽﾄﾌｧｲﾙのﾚｺｰﾄﾞのﾃﾞｰﾀﾀｲﾌﾟ定義ﾌｨｰﾙﾄﾞ値の不正
            GoTo ExitFunc
        End If

        ' 長さ
        lngLen = pOpal.CLngDef(pLine.Strings(2))
        If lngLen < 0 Or 32767 < lngLen Then
            lngRet = -9     ' VID長さ物理ｴﾗｰ
            GoTo ExitFunc
        End If

        ' 数
        lngCnt = pOpal.CLngDef(pLine.Strings(3))
        If lngCnt < 1 Or 32767 < lngCnt Then
            lngRet = -9     ' VID数ｴﾗｰ
            GoTo ExitFunc
        End If
        
        ' List形式有無
        lngList = pOpal.CLngDef(pLine.Strings(4))
        If lngList < 0 Then ' Listの2階層対応
            lngRet = -9     ' VIDList有無ｴﾗｰ
            GoTo ExitFunc
        End If
        
        ' ｺﾒﾝﾄ
        strName = pLine.Strings(5)

        ' 実際にﾕﾆｯﾄを追加
        lngAns = zfunUnitAdd(strVid, enmType, lngCnt, CInt(lngLen))
        If lngAns < 0 Then
            lngRet = -9     ' VID追加物理ｴﾗｰ (名前が無いとか重複してるとかﾒﾓﾘが足らんなど)
            GoTo ExitFunc
        End If

        If (Me.UnitByVID(strVid) Is Nothing) Then
            lngRet = -10    ' 追加成功だがｱﾀｯﾁできない不明なｴﾗｰ？
            GoTo ExitFunc
        End If

        With Me.UnitByVID(strVid)
            .enmCategory = E_VidCategoryType.evct_StateVar
            .strVName = strName
            .strVid = strVid
            .lngList = lngList&
            If lngList& > 0& Then
                If lngCnt > 1 Then
                    .blnReady = True
                    Call .Unit.Resize(lngCnt)
                Else
                    .blnReady = False
                End If
            Else
                .blnReady = True
            End If
        End With

        lngLp = lngLp + 1
    Loop


    ' DVID追加
    lngLp = 0
    Do While (lngLp < pDvid.Count)

        If pIni.GetEntry(MDEF_INI_SEC_DVID, strEnt & Format((lngLp + 1), "0000"), strAns) <> E_IniCtrlResult.icrSuccess Then
            lngRet = -15    ' DVIDｴﾝﾄﾘの構造不正
            GoTo ExitFunc
        End If

        intPos = InStr(1, strAns, MDEF_DEFINE_REMARK, vbTextCompare)
        If 0 < intPos Then
            strAns = Left(strAns, (intPos - 1))
        End If
        If Trim(strAns) = "" Then
            ' ｴﾝﾄﾘのﾃﾞｰﾀが空
            lngRet = -16    ' ｴﾝﾄﾘなし
            GoTo ExitFunc
        End If

        pLine.CommaText = Trim(strAns)  ' '0003,F20,16,1,Clock'
        If pLine.Count < 4 Then
            ' ﾌｨｰﾙﾄﾞ足らん
            lngRet = -17    ' ﾚｺｰﾄﾞ不正
            GoTo ExitFunc
        End If

        Call pLine.SetTrim

        ' VID
        strVid = pLine.Strings(0)   ' 名前のﾁｪｯｸはﾕﾆｯﾄ追加関数にて実施するのでここではしない

        ' ﾀｲﾌﾟ
        enmType = zfunTypeStrToItemMode(pLine.Strings(1))
        If enmType = E_ItemMode.eim_Void Then
            lngRet = -18    ' VIDﾘｽﾄﾌｧｲﾙのﾚｺｰﾄﾞのﾃﾞｰﾀﾀｲﾌﾟ定義ﾌｨｰﾙﾄﾞ値の不正
            GoTo ExitFunc
        End If

        ' 長さ
        lngLen = pOpal.CLngDef(pLine.Strings(2))
        If lngLen < 0 Or 32767 < lngLen Then
            lngRet = -19    ' VID長さ物理ｴﾗｰ
            GoTo ExitFunc
        End If

        ' 数
        lngCnt = pOpal.CLngDef(pLine.Strings(3))
        If lngCnt < 1 Or 32767 < lngCnt Then
            lngRet = -9     ' VID数ｴﾗｰ
            GoTo ExitFunc
        End If
        
        lngList = pOpal.CLngDef(pLine.Strings(4))
        If lngList < 0 Then ' Listの2階層対応
            lngRet = -9     ' VIDList有無ｴﾗｰ
            GoTo ExitFunc
        End If
        ' 20210514 allen add
        ' Rep. 2015/10/01 by T.Yamashita ===>
        '' ｺﾒﾝﾄ
        'strName = pLine.Strings(5)
        ' 単位
        strUnit$ = pLine.Strings(5)
        
        ' ｺﾒﾝﾄ
        strName$ = pLine.Strings(6)
        ' <===

        ' 実際にﾕﾆｯﾄを追加
        lngAns = zfunUnitAdd(strVid, enmType, lngCnt, CInt(lngLen))
        If lngAns < 0 Then
            lngRet = -19   ' VID追加物理ｴﾗｰ (名前が無いとか重複してるとかﾒﾓﾘが足らんなど)
            GoTo ExitFunc
        End If

        If (Me.UnitByVID(strVid) Is Nothing) Then
            lngRet = -20    ' 追加成功だがｱﾀｯﾁできない不明なｴﾗｰ？
            GoTo ExitFunc
        End If

        With Me.UnitByVID(strVid)
            .enmCategory = E_VidCategoryType.evct_DataVar
            .strVName = strName
            .strVid = strVid
            ' Rep. 2015/10/01 by T.Yamashita ===> ' 20210514 allen add
            '.strUnits = ""
            .strUnits = strUnit$
            ' <===
            .lngList = lngList&
            If lngList& > 0& Then
                If lngCnt > 1 Then
                    .blnReady = True
                    Call .Unit.Resize(lngCnt)
                Else
                    .blnReady = False
                End If
            Else
                .blnReady = True
            End If
        End With

        lngLp = lngLp + 1
    Loop
    
    ' Ins. 2015/11/13 by Y.Tanabe ***>
    lngLp = 0
    Do While (lngLp < pEcid.Count)

        If pIni.GetEntry(MDEF_INI_SEC_ECID, strEnt & Format((lngLp + 1), "0000"), strAns) <> E_IniCtrlResult.icrSuccess Then
            lngRet = -15    ' ECIDｴﾝﾄﾘの構造不正
            GoTo ExitFunc
        End If

        intPos = InStr(1, strAns, MDEF_DEFINE_REMARK, vbTextCompare)
        If 0 < intPos Then
            strAns = Left(strAns, (intPos - 1))
        End If
        If Trim(strAns) = "" Then
            ' ｴﾝﾄﾘのﾃﾞｰﾀが空
            lngRet = -16    ' ｴﾝﾄﾘなし
            GoTo ExitFunc
        End If

        pLine.CommaText = Trim(strAns)  ' '0003,F20,16,1,Clock'
        If pLine.Count < 4 Then
            ' ﾌｨｰﾙﾄﾞ足らん
            lngRet = -17    ' ﾚｺｰﾄﾞ不正
            GoTo ExitFunc
        End If

        Call pLine.SetTrim

        ' VID
        strVid = pLine.Strings(0)   ' 名前のﾁｪｯｸはﾕﾆｯﾄ追加関数にて実施するのでここではしない

        ' ﾀｲﾌﾟ
        enmType = zfunTypeStrToItemMode(pLine.Strings(1))
        If enmType = E_ItemMode.eim_Void Then
            lngRet = -18    ' VIDﾘｽﾄﾌｧｲﾙのﾚｺｰﾄﾞのﾃﾞｰﾀﾀｲﾌﾟ定義ﾌｨｰﾙﾄﾞ値の不正
            GoTo ExitFunc
        End If

        ' 長さ
        lngLen = pOpal.CLngDef(pLine.Strings(2))
        If lngLen < 0 Or 32767 < lngLen Then
            lngRet = -19    ' VID長さ物理ｴﾗｰ
            GoTo ExitFunc
        End If

        ' 数
        lngCnt = pOpal.CLngDef(pLine.Strings(3))
        If lngCnt < 1 Or 32767 < lngCnt Then
            lngRet = -9     ' VID数ｴﾗｰ
            GoTo ExitFunc
        End If
        
        lngList = pOpal.CLngDef(pLine.Strings(4))
        If lngList < 0 Then ' Listの2階層対応
            lngRet = -9     ' VIDList有無ｴﾗｰ
            GoTo ExitFunc
        End If
        
        ' ｺﾒﾝﾄ
        strName = pLine.Strings(5)

        ' 実際にﾕﾆｯﾄを追加
        lngAns = zfunUnitAdd(strVid, enmType, lngCnt, CInt(lngLen))
        If lngAns < 0 Then
            lngRet = -19   ' VID追加物理ｴﾗｰ (名前が無いとか重複してるとかﾒﾓﾘが足らんなど)
            GoTo ExitFunc
        End If

        If (Me.UnitByVID(strVid) Is Nothing) Then
            lngRet = -20    ' 追加成功だがｱﾀｯﾁできない不明なｴﾗｰ？
            GoTo ExitFunc
        End If

        With Me.UnitByVID(strVid)
            .enmCategory = E_VidCategoryType.evct_EqConstVar
            .strVName = strName
            .strVid = strVid
            .lngList = lngList&
            If lngList& > 0& Then
                If lngCnt > 1 Then
                    .blnReady = True
                    Call .Unit.Resize(lngCnt)
                Else
                    .blnReady = False
                End If
            Else
                .blnReady = True
            End If
        End With

        lngLp = lngLp + 1
    Loop
    ' <***
    
    lngRet = 0

ExitFunc:
    On Error GoTo 0
    LoadFromFile = lngRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitCountDV
' 出   力：ﾕﾆｯﾄのDVﾘｽﾄ数
' ===========================================================================
Public Property Get UnitCountDV() As Long

    Dim lngRet  As Long
    Dim pUnit   As VidUnit
    
    
    lngRet = 0
    For Each pUnit In FmobjList
        If pUnit.enmCategory = E_VidCategoryType.evct_DataVar Then
            lngRet = lngRet + 1
        End If
    Next pUnit
    Set pUnit = Nothing
        
    UnitCountDV = lngRet
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitCountSV
' 出   力：ﾕﾆｯﾄのSVﾘｽﾄ数
' ===========================================================================
Public Property Get UnitCountSV() As Long

    Dim lngRet  As Long
    Dim pUnit   As VidUnit
    
    
    lngRet = 0
    For Each pUnit In FmobjList
        If pUnit.enmCategory = E_VidCategoryType.evct_StateVar Then
            lngRet = lngRet + 1
        End If
    Next pUnit
    Set pUnit = Nothing
        
    UnitCountSV = lngRet
    
End Property

' ---------------------------------------------------------------------------
' 関数名：zfunUnitAdd
' 機  能：Vidﾕﾆｯﾄを単純追加する
' 引  数：String : 名前
' 戻り値：Long : 0～:追加されたｲﾝﾃﾞｯｸｽ番号 0未満:追加失敗
' ---------------------------------------------------------------------------
Private Function zfunUnitAdd(ByVal strName As String, ByVal enmMode As E_ItemMode, Optional ByVal lngCount As Long = 1, Optional ByVal intLength As Integer = 0) As Long

    Dim lngRet  As Long
    Dim strWork As String
    Dim pWork   As New VidUnit


    Call Err.Clear
    On Error GoTo ErrFunc

    lngRet = -1

    If Not (Me.UnitByVID(strName) Is Nothing) Then
        lngRet = -2     ' VID重複
        GoTo ExitFunc
    End If

    strWork = Trim(CStr(mclsOpal.CLngDef(strName)))
    Call pWork.Unit.Define(strWork, enmMode, lngCount, intLength, True)
    
    Call FmobjList.Add(pWork, (MDEF_VIDNAME_PREFIX & strWork))

    lngRet = (FmobjList.Count - 1)

ExitFunc:
    On Error GoTo 0
    zfunUnitAdd = lngRet
Exit Function

ErrFunc:
    lngRet = -1
GoTo ExitFunc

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
        Case "F31":     enmRet = E_ItemMode.eim_F31_SInt1   '  1ﾊﾞｲﾄ整数(符号付き)
        Case "F32":     enmRet = E_ItemMode.eim_F32_SInt2   '  2ﾊﾞｲﾄ整数(符号付き)
        Case "F34":     enmRet = E_ItemMode.eim_F34_SInt4   '  4ﾊﾞｲﾄ整数(符号付き)
        Case "F40":     enmRet = E_ItemMode.eim_F40_Float8  '  8ﾊﾞｲﾄ浮動小数点
        Case "F44":     enmRet = E_ItemMode.eim_F44_Float4  '  4ﾊﾞｲﾄ浮動小数点
        Case "F51":     enmRet = E_ItemMode.eim_F51_USInt1  '  1ﾊﾞｲﾄ整数(符号無し)
        Case "F52":     enmRet = E_ItemMode.eim_F52_USInt2  '  2ﾊﾞｲﾄ整数(符号無し)
        Case "F54":     enmRet = E_ItemMode.eim_F54_USInt4  '  4ﾊﾞｲﾄ整数(符号無し)
        Case "F99":     enmRet = E_ItemMode.eim_F99_Variant '  値
    End Select
    
    zfunTypeStrToItemMode = enmRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ReleaseByVid
' 機  能：名前指定のﾕﾆｯﾄ開放処理
' 引  数：String : 名前
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ReleaseByVid(ByVal strVid As String)

    Dim strWork As String
    
    
    If UCase(Trim(strVid)) = "" Then
        ' 全消去
        Do While 0 < FmobjList.Count
            Call FmobjList.Remove(1)
        Loop
        
    Else
        ' 単一消去
        strWork = MDEF_VIDNAME_PREFIX & Trim(CStr(mclsOpal.CLngDef(strVid)))
        If Not (FmobjList.Item(strWork) Is Nothing) Then
            Call FmobjList.Remove(strWork)
        End If
    End If
    
End Sub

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

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitByIndex
' 出   力：ﾕﾆｯﾄ本体へのｲﾝﾃﾞｯｸｽ参照
' ===========================================================================
Public Property Get UnitByIndex(ByVal lngIndex As Long) As VidUnit

    Call Err.Clear
    On Error Resume Next
    
    Set UnitByIndex = FmobjList.Item((lngIndex + 1))
    
    If Err.Number <> 0 Then
        Set UnitByIndex = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitByVID
' 出   力：ﾕﾆｯﾄ本体への参照
' 備   考：本ﾌﾟﾛﾊﾟﾃｨはSVIDとDVIDを区別せず、全てのVID対象での参照を行う
' ===========================================================================
Public Property Get UnitByVID(ByVal strVid As String) As VidUnit

    Dim strWork As String
    
    
    Call Err.Clear
    On Error Resume Next
    
    strWork = MDEF_VIDNAME_PREFIX & Trim(CStr(mclsOpal.CLngDef(strVid)))
    
    Set UnitByVID = FmobjList.Item(strWork)
    
    If Err.Number <> 0 Then
        Set UnitByVID = Nothing
    End If
    
    On Error GoTo 0
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitByDVID
' 出   力：ﾕﾆｯﾄ本体へのDVID指定による参照
' 備   考：SVIDとDVIDを意図的に別けて探す場合に本ﾌﾟﾛﾊﾟﾃｨを使うが、実体はVID指定と同じ
' ===========================================================================
Public Property Get UnitByDVID(ByVal strDVID As String) As VidUnit

    Dim pRet    As VidUnit
    
    
    Call Err.Clear
    On Error Resume Next
    
    Set pRet = Me.UnitByVID(strDVID)
    
    If Err.Number <> 0 Then
        Set pRet = Nothing
    End If
    
    If Not (pRet Is Nothing) Then
        If pRet.enmCategory = E_VidCategoryType.evct_DataVar Then
            Set UnitByDVID = pRet
        End If
    End If
    
    Set pRet = Nothing
    
    On Error GoTo 0
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：UnitBySVID
' 出   力：ﾕﾆｯﾄ本体へのSVID指定による参照
' 備   考：SVIDとDVIDを意図的に別けて探す場合に本ﾌﾟﾛﾊﾟﾃｨを使うが、実体はVID指定と同じ
' ===========================================================================
Public Property Get UnitBySVID(ByVal strSVID As String) As VidUnit

    Dim pRet    As VidUnit
    
    
    Call Err.Clear
    On Error Resume Next
    
    Set pRet = Me.UnitByVID(strSVID)
    
    If Err.Number <> 0 Then
        Set pRet = Nothing
    End If
    
    If Not (pRet Is Nothing) Then
        If pRet.enmCategory = E_VidCategoryType.evct_StateVar Then
            Set UnitBySVID = pRet
        End If
    End If
    
    Set pRet = Nothing
    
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
' 関数名：ﾃﾞｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    Call Me.ExecTerminate
    
End Sub

