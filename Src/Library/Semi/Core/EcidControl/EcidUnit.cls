VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "EcidUnit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：装置定数ID単体ｸﾗｽ
' ﾌｧｲﾙ正式名：EcidUnit.cls
' ﾌｧｲﾙの説明：装置の固有定数(ECID)のﾃﾞｰﾀを単体で持つﾐﾆｸﾗｽ
'
'                       FirstRev.   2009/03/04 By T.Tometsuka. 設計
'                       Rev 00      2009/03/06 By T.Tometsuka. ﾘﾘｰｽ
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
' 外部提供列挙定数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Enum E_EcidAreaType  ' ECID記憶ｶﾃｺﾞﾘ列挙体
    eeat_PlcTimer = 0       '  PLCﾀｲﾏｰｴﾘｱ
    eeat_PlcParam           '  PLCﾊﾟﾗﾒｰﾀｴﾘｱ
    eeat_PcFile             '  PCﾌｧｲﾙｴﾘｱ
End Enum

Public Enum E_EcidList
    CommTimeout = 5001          ' 5001:通信確立タイムアウト
    TimeFormat                  ' 5002:タイムフォーマット
    LocalRemoteState            ' 5003:オンライン時の移行先
    InitControlState            ' 5004:初期のコントロール状態
    CommErrorState              ' 5005:オンライン確立試行時に失敗した時の移行先
    EqpName                     ' 5006:装置名称
    ' Ins. 2015/11/04 by Y.Tanabe ***>
    FrameIDRecoveryWait = 5021  ' 5021:FrameID Recovery Wait Time
    FrameIDRecoveryType         ' 5022:FrameID Recovery Action Type
    WaferIDRecoveryWait         ' 5023:WaferID Recovery Wait Time
    WaferIDRecoveryType         ' 5024:WaferID Recovery Action Type
    QRRecoveryWait              ' 5025:QR Code Recovery Wait Time
    QRRecoveryType              ' 5026:QR Code Recovery Action Type
    ALRecoveryWait = 5031       ' 5031:Alignment Recovery Wait Time
    ALRecoveryType              ' 5032:Alignment Recovery Action Type
    PeelRecoveryWait = 5041     ' 5041:Peel Recovery Wait Time
    PeelRecoveryType            ' 5042:Peel Recovery Action Type
    OHT_TP1 = 5051              ' 5051:TP1
    OHT_TP2                     ' 5052:TP2
    OHT_TP3                     ' 5053:TP3
    OHT_TP4                     ' 5054:TP4
    OHT_TP5                     ' 5055:TP5
    OHT_TP6                     ' 5055:TP6
    ' <***
    ' Ins. 2015/12/01 by Y.Tanabe ***>
    EnableSubstReadingSM = 5061 ' 5061:FrameIDのSubstReadingStateModel有効/無効
    EnableFrameIDVerification   ' 5062:FrameIDのHOST照合有効/無効
    ' <***
End Enum

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' ﾌﾟﾛﾊﾟﾃｨ変数 (実情はPublic変数)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public enmArea          As E_EcidAreaType   ' ECID記憶ｶﾃｺﾞﾘ
Public lngGroup         As Long             ' ｸﾞﾙｰﾌﾟ種別 (PLC時のみ有効)
Public lngDeviceNo      As Long             ' ﾃｷｽﾄﾃﾞﾊﾞｲｽ番号 (PCﾌｧｲﾙ時はﾚｺｰﾄﾞ番号)
Public strECID          As String           ' ECID値
Public strECNAME        As String           ' EC名
Public enmType          As E_ItemMode       ' ｱｲﾃﾑ化された時のﾀｲﾌﾟ (従ってｱｲﾃﾑ型と同じ列挙値を使う)
Public strUnit          As String           ' 単位
Public strFormat        As String           ' ﾌｫｰﾏｯﾄﾊﾟﾀｰﾝ
Public lngValueMin      As Long             ' 下限
Public lngValueMax      As Long             ' 上限
Public lngValueDef      As Long             ' 既定値
Public lngValue         As Long             ' 値
' Ins. 2015/10/15 by Y.Tanabe ***> ECV F20対応
Public strValue         As String           ' 値(文字)
' <***

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CheckValue
' 機  能：引数の値のﾁｪｯｸを範囲を含めて行う
' 引  数：Variant : 値を示す整数表現値(1.23を123とか)か文字('1.23'など)のどちらか
'         Boolean : 範囲ﾁｪｯｸｵﾌﾟｼｮﾝ (既定でON、任意にOFF)
' 戻り値：Integer : 0:正常 -1:下限未満 1:上限超過 2:ﾌｫｰﾏｯﾄｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CheckValue(ByVal vntValue As Variant, Optional ByVal blnRange As Boolean = True) As Integer

    Dim lngAns  As Long
    Dim strAns  As String
    Dim strWork As String
    Dim intRet  As Integer
    Dim pSCOM   As New ScomClass
    Dim pOpal   As New OpalClass
    
    If Me.enmType = eim_F20_Ascii Or Me.enmType = eim_F21_Jis Or _
        Me.enmType = eim_F22_Char Then
        If VarType(vntValue) <> vbString And VarType(vntValue) <> vbEmpty Then
            ' 型不一致
            intRet = 3
            GoTo ExitFunc
        End If
    ElseIf Me.enmType = eim_F40_Float8 Or Me.enmType = eim_F44_Float4 Then
        If VarType(vntValue) <> vbDouble Then
            ' 型不一致
            intRet = 3
            GoTo ExitFunc
        End If
    Else
        If VarType(vntValue) <> vbLong Then
            ' 型不一致
            intRet = 3
            GoTo ExitFunc
        End If
    End If
    
    If VarType(vntValue) = vbString Then
        ' 文字型
        If Not pSCOM.DIEAnalyze2(vntValue, Me.strFormat, lngAns) Then
            ' 型不一致
            intRet = 2
            GoTo ExitFunc
        End If
    Else
        ' 数値(もしくは他の)型
        strWork = Format(vntValue, Me.strFormat)
        strWork = Replace(strWork, ".", "", , , vbTextCompare)
        lngAns = pOpal.CLngDef(strWork)
    End If
    
    If blnRange Then
        ' 範囲ﾁｪｯｸ
        If lngAns < Me.lngValueMin Then
            ' ｱﾝﾀﾞｰﾌﾛｰ
            intRet = -1
            GoTo ExitFunc
        End If
        
        If Me.lngValueMax < lngAns Then
            ' ｵｰﾊﾞｰﾌﾛｰ
            intRet = 1
            GoTo ExitFunc
        End If
    End If
    
    intRet = 0

ExitFunc:
    CheckValue = intRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：FormatString
' 入   力：形式化された文字に従った値
' ===========================================================================
Public Property Let FormatString(ByVal strValue As String)

    Dim lngVal  As Long
    Dim pSCOM   As New ScomClass
    
    If pSCOM.DIEAnalyze2(strValue, Me.strFormat, lngVal) Then
        Me.lngValue = lngVal
    End If
    
End Property


' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：FormatString
' 出   力：値の形式化された文字
' ===========================================================================
Public Property Get FormatString() As String

    Dim strRet  As String
    Dim pSCOM   As New ScomClass
    
    strRet = pSCOM.DIEFormlize(Me.lngValue, Me.strFormat, True)
    
    FormatString = strRet
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    With Me
        .enmArea = E_EcidAreaType.eeat_PcFile
        .lngGroup = 0
        .lngDeviceNo = 0
        .strECID = ""
        .strECNAME = ""
        .enmType = E_ItemMode.eim_Void
        .strUnit = ""
        .strFormat = ""
        .lngValueMin = 0
        .lngValueMax = 0
        .lngValueDef = 0
        .lngValue = 0
        ' Ins. 2015/10/15 by Y.Tanabe ***> ECV F20対応
        .strValue = ""
        ' <***
    End With
    
End Sub

