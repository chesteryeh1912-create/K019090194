Attribute VB_Name = "RFIDControl"
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           RFIDControl   RFIDControl.bas
'
'           RFID Ethernet Control Module
'
'
'                               First Revision  Hirami Yuichi 2013/01/25
'
' =============================================================================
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

Option Explicit

'================================================================
'   定数宣言
'================================================================

'============================================================================
' 変数宣言
'============================================================================
Private m_clsRFIDEthernet()     As RFIDEthernetClass

Public Const DEF_IDREAD_COUNT_MAX                   As Integer = 6                  ' ID READERのMAX数
'
Public frmIDRead(1 To DEF_IDREAD_COUNT_MAX%)        As frmRFIDManual
Public g_intFormNumber                              As Integer
'

Public Sub RFIDEthernetInitialize()
    
    Dim blnRet          As Boolean
    Dim strPort         As String
    Dim strLogDir       As String
    Dim intLp           As Integer
    Dim intPortCnt      As Integer
    
    If g_typSystemParam.typFunction.intRFIDSupport <> 1 Then
        Exit Sub
    End If

    intPortCnt% = g_typSystemParam.typWaferMax.intPortCount%
    
    ReDim m_clsRFIDEthernet(1 To intPortCnt%)

    For intLp% = 1 To intPortCnt%
        Set m_clsRFIDEthernet(intLp%) = New RFIDEthernetClass
        strPort$ = Format(intLp%, "00")

        With g_typSystemParam.typRFIDPort(intLp%)

            If .blnCommLog = True Then
                strLogDir$ = g_typSystemParam.typLOG.strRFIDCommLogDir$
            Else
                strLogDir$ = ""
            End If

            blnRet = m_clsRFIDEthernet(intLp%).fncRFIDInitialize(strPort$, 1, .lngSocketPort, .strIpAddress$, strLogDir$, .intReadRetry)
        End With

    Next intLp%

    ' 20200214 allen for NPort RFID (Glass port * 2) ***>
    Call RRFIDIni ' 20200206
    Call OpenNport(1)
    Call OpenNport(2)
    ' ***>
End Sub
'----------------------------------------------------------------------------

Public Sub RFIDEthernetTerminate()
    Dim intLp           As Integer
    Dim intPortCnt      As Integer
    
    If g_typSystemParam.typFunction.intRFIDSupport <> 1 Then
        Exit Sub
    End If
    
    intPortCnt% = g_typSystemParam.typWaferMax.intPortCount%

    For intLp% = 1 To intPortCnt%
        ' <<<<< Communication port off >>>>>
        ' RFID Ethernet communication use.
        If TypeName(m_clsRFIDEthernet(intLp%)) <> "Nothing" Then
            ' Portを開放
            Call m_clsRFIDEthernet(intLp%).subRFIDTerminate
            ' Classを開放
            Set m_clsRFIDEthernet(intLp%) = Nothing
        End If
    Next intLp%
' 20200214 NPort RFID (Glass port * 2) close
Call CloseNPort(1)
Call CloseNPort(2)
End Sub
'----------------------------------------------------------------------------

' ClassにCommandを送る為の関数
' RFIDのClassがここにしか無い為
'
' ReadCommad送信 (Page指定が無い場合は1Pageと2Page)
Public Function fncRFIDRead( _
    ByRef intPort As Integer, _
    ByRef intStackNo As Integer, _
    Optional lngPage As Long = &H3 _
    ) As Boolean

    Dim blnRet          As Boolean
    
    blnRet = m_clsRFIDEthernet(intPort).fncRFIDReadCommandSet(intStackNo, lngPage)
    
    fncRFIDRead = blnRet
End Function
'----------------------------------------------------------------

' WriteCommad送信
Public Function fncRFIDWrite( _
    ByRef intPort As Integer, _
    ByRef intStackNo As Integer, _
    ByVal lngPage As Long, _
    ByRef strIDTag() As String _
    ) As Boolean

    Dim blnRet          As Boolean
    
    blnRet = m_clsRFIDEthernet(intPort).fncRFIDWriteCommandSet(intStackNo, lngPage, strIDTag())
    
    fncRFIDWrite = blnRet
End Function
'----------------------------------------------------------------

' 受信状態の取得
Public Function fncRFIDReadIDGet( _
    ByRef intPort As Integer, _
    ByVal intStackNo As Integer, _
    ByRef blnError As Boolean, _
    ByRef strRecvData() As String, _
    Optional eStackStatus As enumRFIDBufferStatus = erbNoUse&, _
    Optional eErrStatus As enumRFIDErrorStatus = ereNoError&) As Boolean

    Dim blnRet  As Boolean
    
    blnRet = m_clsRFIDEthernet(intPort).fncRFIDReadDataGet(intStackNo, blnError, strRecvData(), eStackStatus, eErrStatus)

    fncRFIDReadIDGet = blnRet
End Function
'----------------------------------------------------------------

' 送信状態の取得
Public Function fncRFIDStatusGet( _
    ByRef intPort As Integer, _
    ByVal intStackNo As Integer, _
    ByRef blnError As Boolean, _
    Optional eStackStatus As enumRFIDBufferStatus = erbNoUse&, _
    Optional eErrStatus As enumRFIDErrorStatus = ereNoError&) As Boolean

    Dim blnRet  As Boolean

    blnRet = m_clsRFIDEthernet(intPort).fncRFIDRecvStatusGet(intStackNo, blnError, eStackStatus, eErrStatus)

    fncRFIDStatusGet = blnRet
End Function
'----------------------------------------------------------------

Public Sub RFIDFormLoad()
    
    Dim intPortMax      As Integer
    Dim intLp1          As Integer
    Dim intPortPosKind  As Integer
    
    intPortMax% = g_typSystemParam.typWaferMax.intPortCount%
    
    For intLp1% = 1 To intPortMax%
            
        intPortPosKind% = g_typSystemParam.typLoadPort(intLp1%).intPosKind%
        If Not fncGetFormLoaded("RFIDManual" & CStr(intLp1%)) Then
            Set frmIDRead(intLp1%) = New frmRFIDManual
            Load frmIDRead(intLp1%)
            frmIDRead(intLp1%).Tag = "RFIDManual" & CStr(intLp1%)
            frmIDRead(intLp1%).LblLoaderUnloader = Get_PortName(intPortPosKind%)
        End If
        
    Next intLp1%
    
End Sub
'----------------------------------------------------------------

Public Sub RFIDFormTreminate(intLp1 As Integer)
    
    Set frmIDRead(intLp1%) = Nothing
    
End Sub
'----------------------------------------------------------------

