VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "StreamFunctionHead"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝﾍｯﾀﾞ型
' ﾌｧｲﾙ正式名：StreamFunctionHead.cls
' ﾌｧｲﾙの説明：ｽﾄﾘｰﾑﾌｧﾝｸｼｮﾝのﾍｯﾀﾞ機能を提供する
'
'                       FirstRev.   2009/02/04 By T.Tometsuka. 設計
'                       Rev 00      2009/02/06 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/02/18 By T.Tometsuka. MbcGet関数追加
'                       Rev 02      2009/02/24 By T.Tometsuka. ByteData関数追加
'                       Rev 03      2009/02/26 By T.Tometsuka. ｾｯｼｮﾝ/ﾃﾞﾊﾞｲｽIDの処理修正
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
'  ﾌﾟﾛﾊﾟﾃｨ変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private FmblnType       As Boolean                  ' ﾒﾃﾞｨｱﾀｲﾌﾟ False:SECS True:HSMS
Private FmblnDir        As Boolean                  ' ﾒｯｾｰｼﾞ方向 Rﾋﾞｯﾄの記憶


' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'  内部変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private mtypHead        As T_HCI_MSGHEADTYPE        ' ﾒｯｾｰｼﾞﾍｯﾀﾞ構造体
' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：BitDir
' 入   力：ﾘﾊﾞｰｽﾋﾞｯﾄの状態 (H→E:False、H←E:True)
' ===========================================================================
Public Property Let BitDir(ByVal blnBit As Boolean)

    FmblnDir = blnBit
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：BitDir
' 出   力：ﾘﾊﾞｰｽﾋﾞｯﾄの状態 (H→E:False、H←E:True、HSMSでは常にFalse)
' ===========================================================================
Public Property Get BitDir() As Boolean

    BitDir = FmblnDir
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：BitWait
' 入   力：ｳｪｲﾄﾋﾞｯﾄの状態 (ﾘﾌﾟﾗｲなし:False、ﾘﾌﾟﾗｲあり:True)
' ===========================================================================
Public Property Let BitWait(ByVal blnBit As Boolean)

    If blnBit Then
        mtypHead.ucByte2 = (mtypHead.ucByte2 Or CByte(&H80))
    Else
        mtypHead.ucByte2 = (mtypHead.ucByte2 And CByte(&H7F))
    End If
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：BitWait
' 出   力：ｳｪｲﾄﾋﾞｯﾄの状態 (ﾘﾌﾟﾗｲなし:False、ﾘﾌﾟﾗｲあり:True)
' ===========================================================================
Public Property Get BitWait() As Boolean

    Dim blnRet  As Boolean
    
    
    blnRet = ((mtypHead.ucByte2 And CByte(&H80)) <> 0)
    BitWait = blnRet
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：ByteData
' 引   数：Integer : ﾊﾞｲﾄ位置
' 出   力：各ﾊﾞｲﾄの値
' ===========================================================================
Public Property Get ByteData(ByVal intPos As Integer) As Byte

    Dim bytRet      As Byte
    Dim intValue    As Integer
    
    
    ' SECS/HSMS 共通 (HSMSのLength部分4ﾊﾞｲﾄはﾍｯﾀﾞより前方のﾃﾞｰﾀと見なして本ﾌﾟﾛﾊﾟﾃｨの対応外とする)
    Select Case intPos
        Case 0:     bytRet = CByte(((mtypHead.usSessionId And &HFF00) \ CInt(&H100)))
        Case 1:     bytRet = CByte((mtypHead.usSessionId And &HFF))
        Case 2:     bytRet = mtypHead.ucByte2
        Case 3:     bytRet = mtypHead.ucByte3
        Case 4:     bytRet = mtypHead.ucPType
        Case 5:     bytRet = mtypHead.ucSType
        ' Rep. 2015/03/13 by Y.Tanabe ***>
        ' オーバーフロー対策
        'Case 6:     bytRet = CByte(((mtypHead.ulSystemByte And &HFF000000) \ CLng(&H1000000)))
        Case 6
            intValue = CInt((mtypHead.ulSystemByte And &HFF000000) \ CLng(&H1000000))
            If (intValue < 0) Then
                intValue = intValue + &H100
            End If
            bytRet = CByte(intValue)
        ' <***
        Case 7:     bytRet = CByte(((mtypHead.ulSystemByte And &HFF0000) \ CLng(&H10000)))
        Case 8:     bytRet = CByte(((mtypHead.ulSystemByte And &HFF00&) \ CLng(&H100)))
        Case 9:     bytRet = CByte((mtypHead.ulSystemByte And &HFF&))
        Case Else:  bytRet = 0
    End Select
    
    ByteData = bytRet
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Clear
' 機  能：初期化
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Clear()

    With mtypHead
        .ulLength = 0       ' Lengthを除いたﾒｯｾｰｼﾞの総ﾊﾞｲﾄ数(10～) SEMI E37-0303の8に準拠(DLLでは自動処理)
        .usSessionId = 0    ' ｾｯｼｮﾝ/ﾃﾞﾊﾞｲｽID
        .ucByte2 = 0        ' ｽﾄﾘｰﾑ番号
        .ucByte3 = 0        ' ﾌｧﾝｸｼｮﾝ番号
        .ucPType = 0        ' HSMSではPType、SECSではﾌﾞﾛｯｸ番号上位(DLLでは自動処理)
        .ucSType = 0        ' HSMSではSType、SECSではﾌﾞﾛｯｸ番号下位(DLLでは自動処理)
        .ulSystemByte = 0   ' ｼｽﾃﾑﾊﾞｲﾄ(DLLでは自動処理)
    End With
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Copy
' 機  能：自身のｺﾋﾟｰを得る
' 引  数：StreamFunctionHead : ｺﾋﾟｰ元
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Copy(ByRef pSrc As StreamFunctionHead)

    If (pSrc Is Nothing) Then
        Exit Sub
    End If
    
    If (pSrc Is Me) Then
        Exit Sub
    End If
    
    FmblnType = pSrc.HsmsType
    
    With mtypHead
        .ulLength = pSrc.length
        .usSessionId = pSrc.SessionID
        .ucByte2 = pSrc.StreamNum
        .ucByte3 = pSrc.FunctionNum
        .ucPType = 0
        .ucSType = 0
        .ulSystemByte = pSrc.SystemByte
        
        FmblnDir = pSrc.BitDir
        
        If pSrc.BitWait Then
            .ucByte2 = (.ucByte2 Or CByte(&H80))
        End If
    End With
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：FunctionNum
' 入   力：ﾌｧﾝｸｼｮﾝ番号
' ===========================================================================
Public Property Let FunctionNum(ByVal bytNum As Byte)

    mtypHead.ucByte3 = bytNum
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：FunctionNum
' 出   力：ﾌｧﾝｸｼｮﾝ番号
' ===========================================================================
Public Property Get FunctionNum() As Byte

    FunctionNum = mtypHead.ucByte3
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：HmiGet
' 機  能：ﾒｯｾｰｼﾞDLLからﾍｯﾀﾞ情報を取得
' 引  数：Long : ﾒｯｾｰｼﾞﾊﾝﾄﾞﾙ
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function HmiGet(ByVal lngMsgHandle As Long) As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim pHead   As T_HCI_MSGHEADTYPE
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    ' 指定ﾒｯｾｰｼﾞﾊﾝﾄﾞﾙからﾒｯｾｰｼﾞﾍｯﾀﾞを取得する
    lngAns = HmiGetMessageHead(lngMsgHandle, pHead)
    If lngAns <> DEF_HMI_RESULT_SUCCESS Then
        lngRet = lngAns ' ﾍｯﾀﾞ取得ｴﾗｰ
        GoTo ExitFunc
    End If
    
    mtypHead = pHead
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    HmiGet = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：HmiPut
' 機  能：ﾒｯｾｰｼﾞDLLへﾍｯﾀﾞ情報を設定
' 引  数：Long : ﾒｯｾｰｼﾞﾊﾝﾄﾞﾙ
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function HmiPut(ByVal lngMsgHandle As Long) As Long
    
    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim pHead   As T_HCI_MSGHEADTYPE
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    pHead = mtypHead
    
    ' 指定ﾒｯｾｰｼﾞﾊﾝﾄﾞﾙへﾒｯｾｰｼﾞﾍｯﾀﾞを設定する
    lngAns = HmiSetMessageHead(lngMsgHandle, pHead)
    If lngAns <> DEF_HMI_RESULT_SUCCESS Then
        lngRet = lngAns ' ﾍｯﾀﾞ設定ｴﾗｰ
        GoTo ExitFunc
    End If
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    HmiPut = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：HsmsType
' 出   力：回線ﾒﾃﾞｨｱﾀｲﾌﾟ SECSの時:False、HSMSの時:True
' ===========================================================================
Public Property Get HsmsType() As Boolean

    HsmsType = FmblnType
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：Length
' 出   力：ﾒｯｾｰｼﾞﾚﾝｸﾞｽ
' ===========================================================================
Public Property Get length() As Long

    length = mtypHead.ulLength
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：MbcGet
' 機  能：ｾｯｼｮﾝDLLからﾍｯﾀﾞ情報を取得
' 引  数：Long   : ｾｯｼｮﾝﾊﾝﾄﾞﾙ値
'         String : MBC識別ID
' 戻り値：Long : 結果 0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function MbcGet(ByVal lngHndl As Long, ByVal strMbcId As String) As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim pHsms   As T_HCI_MSGHEADTYPE
    Dim pSecs   As T_SCI_MSGHEADTYPE
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    ' 指定MBCIDからﾒｯｾｰｼﾞﾍｯﾀﾞを取得する
    If FmblnType Then
        ' HSMS型
        lngAns = HcislGetMbcHeadData(lngHndl, strMbcId, pHsms)
        If lngAns <> DEF_HCI_RESULT_SUCCESS Then
            lngRet = lngAns ' ﾍｯﾀﾞ取得ｴﾗｰ
            GoTo ExitFunc
        End If
    
    Else
        ' SECS型
        lngAns = ScislGetMbcHeadData(lngHndl, strMbcId, pSecs)
        If lngAns <> DEF_SCI_RESULT_SUCCESS Then
            lngRet = lngAns ' ﾍｯﾀﾞ取得ｴﾗｰ
            GoTo ExitFunc
        End If
    
        ' 内部形式(HSMS型と同じ)へ変換
        Call HmiCnvHeadSecsToHsms(pSecs, pHsms)
    End If
    
    mtypHead = pHsms
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    MbcGet = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SecsType
' 出   力：回線ﾒﾃﾞｨｱﾀｲﾌﾟ SECSの時:True、HSMSの時:False
' ===========================================================================
Public Property Get SecsType() As Boolean

    Dim blnRet  As Boolean
    
    
    blnRet = (Not FmblnType)
    SecsType = blnRet
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SessionID
' 入   力：ｾｯｼｮﾝ/ﾃﾞﾊﾞｲｽID
' ===========================================================================
Public Property Let SessionID(ByVal intID As Integer)

    mtypHead.usSessionId = (intID And CInt(&H7FFF))
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SessionID
' 出   力：ｾｯｼｮﾝ/ﾃﾞﾊﾞｲｽID
' ===========================================================================
Public Property Get SessionID() As Integer

    Dim intRet  As Integer
    
    
    intRet = (mtypHead.usSessionId And CInt(&H7FFF))
    SessionID = intRet

End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetHsmsMode
' 機  能：ﾍｯﾀﾞをHSMSﾓｰﾄﾞに設定する
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetHsmsMode()

    If Me.HsmsType Then
        Exit Sub    ' 既にHSMSﾓｰﾄﾞ
    End If
    
    Me.BitDir = False
    
    FmblnType = True
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetSecsMode
' 機  能：ﾍｯﾀﾞをSECSﾓｰﾄﾞに設定する
' 引  数：なし
' 戻り値：なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetSecsMode()

    If Me.SecsType Then
        Exit Sub    ' 既にSECSﾓｰﾄﾞ
    End If
    
    FmblnType = False
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：StreamNum
' 入   力：ｽﾄﾘｰﾑ番号
' ===========================================================================
Public Property Let StreamNum(ByVal bytNum As Byte)

    Dim blnWork As Boolean
    
    
    blnWork = Me.BitWait
    mtypHead.ucByte2 = (bytNum And CByte(&H7F))
    Me.BitWait = blnWork
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：StreamNum
' 出   力：ｽﾄﾘｰﾑ番号
' ===========================================================================
Public Property Get StreamNum() As Byte

    Dim bytRet  As Byte
    
    bytRet = (mtypHead.ucByte2 And CByte(&H7F))
    StreamNum = bytRet
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SystemByte
' 入   力：ｼｽﾃﾑﾊﾞｲﾄ
' ===========================================================================
Public Property Let SystemByte(ByVal lngByte As Long)

    mtypHead.ulSystemByte = lngByte
    
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SystemByte
' 出   力：ｼｽﾃﾑﾊﾞｲﾄ
' ===========================================================================
Public Property Get SystemByte() As Long

    SystemByte = mtypHead.ulSystemByte
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    FmblnType = False
    
    Call Me.Clear
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ﾃﾞｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    ' 特に処理はありません
    
End Sub

