Attribute VB_Name = "P_ParamPlcModule"
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           P_ParamPlcModule  ParamPlc.bas
'
'           PLC Parameter Declaration Module
'
'
'                               First Revision  Hideharu Tozawa  2003/04/23
'
' =============================================================================
Option Explicit

'================================================================
'   定数宣言
'================================================================
Private Const M_DEF_INT_BIT_COUNT_OF_WORD       As Integer = 16     ' Bit<->Word変換係数
Public Const M_DEF_INT_ONE_COMMAND_BIT__COUT    As Integer = 3584   ' 1回の交信で可能なBit数
Public Const M_DEF_INT_ONE_COMMAND_WORD_COUT    As Integer = 960    ' 1回の交信で可能なWord数
Public Const M_DEF_INT_PLC_PORT_MAX             As Integer = 16     ' PLCが持っているPortの最大数
Public Const MDEF_MELSEC_COMM_BUFFER_MAX        As Integer = 255
Public Const MDEF_MELSEC_PORT_MAX               As Integer = 5

Public Const M_DEF_RANDOM_DWORD_MAX             As Integer = 14     ' ランダム読み書きDwordの最大数
Public Const M_DEF_RANDOM_WORD_MAX              As Integer = 12     ' ランダム読み書きWordの最大数

'================================================================
'   構造体宣言
'================================================================
Public Enum eDeviceAccess
    edaNormalRead = 1&
    edaRandomRead
    edaMultiRead
    edaNormalWrite = 11&
    edaRandomWrite
    edaMultiWrite
End Enum

Public Type MelsecPortType
    blnCommLog                  As Boolean                          ' Logの有無(True = 有り)
    lngSocketPort               As Long                             ' Port番号
    strIpAddress                As String                           ' Ip Address
End Type

Public Type MelsecStationType
    intNetworkKind              As Integer                          ' Network種別
    intNetWorkNo                As Integer                          ' MELSEC Network番号
    intStationNo                As Integer                          ' 通信先StationNo
    intUsePortNo                As Integer                          ' 使用PortNo
End Type

Public Type MelsecDeviceType
    blnDeviceAccess             As Boolean                          ' 読込み する/しない
    lngTopAddress               As Long
    lngLastAddress              As Long
End Type

Public Type MelsecDeviceOneCommandType
    intDeviceType               As Integer
    intItemCount                As Integer
    intAddressCount             As Integer
    lngDeviceStart()            As Long
    intDeviceCount()            As Integer
End Type

Public Type MelsecDeviceCollectionType
    typOneCommand()             As MelsecDeviceOneCommandType
End Type

Public Type DeviceProcType
    intCommandCount             As Integer
    lngDeviceAccessType         As Long
    intMelsecStation            As Integer                          ' Melsec Station No
    intPortNo                   As Integer                          ' Port No
    intQuantityAreaData         As Integer                          ' Number Area Data  for Device
    typDeviceData()             As MelsecDeviceCollectionType       ' 各Deviceに関する設定
End Type

Public Type MelsecEthernetParameterType
    intOneCommandMaxBit         As Integer
    intOneCommandMaxWord        As Integer
    intMelsecCommunicationMax   As Integer                          ' Melsec通信Station数
    intMelsecPortMax            As Integer                          ' Melsec使用Port数
    intMelsecWritePortMax       As Integer                          ' Melsec書込み用Port数
    intMelsecProcMax            As Integer                          ' Melsec使用Proc数
    strComLogPath               As String                           ' Log保存 Directory
    typMelsecStation()          As MelsecStationType                ' Station毎の通信設定
    typMelsecPort()             As MelsecPortType                   ' 使用Port設定
    typDeviceData()             As MelsecDeviceType                 ' 各Deviceに関する設定
    typMelsecWritePort()        As MelsecPortType                   ' 書込み用Port設定
    typDeviceProc()             As DeviceProcType                   ' 各Deviceに関する設定
End Type

'================================================================
'   変数宣言
'================================================================
Public g_typMelsecPara          As MelsecEthernetParameterType      ' MelsecEthernet Link設定
'----------------------------------------------------------------------------

' Melsec Ethernet Parameterの初期化
Public Function InitMelsecEthernetParameterType(ByVal strFileName As String) As Boolean

    Dim blnRet          As Boolean
    Dim intLp1          As Integer
    Dim intLp2          As Integer
    Dim intLp3          As Integer
    Dim intCount        As Integer
    Dim intFindSock     As Integer
    Dim lngPort         As Long
    Dim strSection      As String
    Dim strRead         As String
    Dim strIpAdd        As String
    Dim strData()       As String
    Dim strData2()      As String
    Dim lngAccessType   As Long
    Dim strDeviceID     As String
    Dim blnHexFlag      As Boolean
    Dim blnBitFlag      As Boolean

    blnRet = False
    intCount% = ReadTextToString%(strFileName$, strData$())
    If intCount% > 0 Then

        GoSub L_InitMelsecEthernetParameterType
        blnRet = True
    End If

    InitMelsecEthernetParameterType = blnRet

Exit Function

L_InitMelsecEthernetParameterType:

    With g_typMelsecPara

        strSection$ = "[MELSEC_SETTING]"

        strRead$ = GetIniFileString$(strSection$, "OneCommandMaxBit", strData$())
        .intOneCommandMaxBit = CInt("0" & Trim$(strRead$))

        strRead$ = GetIniFileString$(strSection$, "OneCommandMaxWord", strData$())
        .intOneCommandMaxWord = CInt("0" & Trim$(strRead$))

        strRead$ = GetIniFileString$(strSection$, "MelsecCommuncationMax", strData$())
        .intMelsecCommunicationMax% = CInt("0" & Trim$(strRead$))

        strRead$ = GetIniFileString$(strSection$, "MelsecPortMax", strData$())
        .intMelsecPortMax% = CInt("0" & Trim$(strRead$))

        strRead$ = GetIniFileString$(strSection$, "MelsecWritePortMax", strData$())
        .intMelsecWritePortMax% = CInt("0" & Trim$(strRead$))

        strRead$ = GetIniFileString$(strSection$, "MelsecProcMax", strData$())
        .intMelsecProcMax% = CInt("0" & Trim$(strRead$))

        strRead$ = GetIniFileString$(strSection$, "ComLog_Path", strData$())
        .strComLogPath$ = Trim$(strRead$)

        intCount% = 0
        Erase .typMelsecPort()
        Erase .typMelsecStation()
        Erase .typMelsecWritePort()
        Erase .typDeviceProc()

        If .intMelsecPortMax% > 0 Then
            ' Port数分Loop
            ReDim .typMelsecPort(1 To .intMelsecPortMax%) As MelsecPortType

            For intLp1% = 1 To .intMelsecPortMax%

                strSection$ = "[MELSEC_PORT_" & Format$(intLp1%, "00") & "]"

                strRead$ = GetIniFileString$(strSection$, "IpAddress", strData$())
                .typMelsecPort(intLp1%).strIpAddress$ = Trim(strRead$)

                strRead$ = GetIniFileString$(strSection$, "SocketPort", strData$())
                .typMelsecPort(intLp1%).lngSocketPort& = CLng("0" & Trim(strRead$))

                strRead$ = GetIniFileString$(strSection$, "LogOnOff", strData$())
                If Trim$(strRead$) = "True" Then
                    .typMelsecPort(intLp1%).blnCommLog = True
                Else
                    .typMelsecPort(intLp1%).blnCommLog = False
                End If

            Next intLp1%
        End If

        ' 書込みPort設定
        If .intMelsecWritePortMax% > 0 Then

            ReDim .typMelsecWritePort(1 To .intMelsecWritePortMax%) As MelsecPortType

            For intLp1% = 1 To .intMelsecPortMax%
                strSection$ = "[MELSEC_WRITE_PORT_" & Format$(intLp1%, "00") & "]"

                strRead$ = GetIniFileString$(strSection$, "IpAddress", strData$())
                .typMelsecWritePort(intLp1%).strIpAddress$ = Trim(strRead$)

                strRead$ = GetIniFileString$(strSection$, "SocketPort", strData$())
                .typMelsecWritePort(intLp1%).lngSocketPort& = CLng("0" & Trim(strRead$))

                strRead$ = GetIniFileString$(strSection$, "LogOnOff", strData$())
                If Trim$(strRead$) = "True" Then
                    .typMelsecWritePort(intLp1%).blnCommLog = True
                Else
                    .typMelsecWritePort(intLp1%).blnCommLog = False
                End If
            Next intLp1%
        End If

        If .intMelsecCommunicationMax% > 0 Then
            ' 通信Station分Loop

            ReDim .typMelsecStation( _
                1 To .intMelsecCommunicationMax%) As MelsecStationType

            For intLp1% = 1 To .intMelsecCommunicationMax%

                strSection$ = "[MELSEC_STATION_" & Format$(intLp1%, "00") & "]"

                strRead$ = GetIniFileString$(strSection$, "NetworkKind", strData$())
                .typMelsecStation(intLp1%).intNetworkKind% = CInt("0" & Trim$(strRead$))

                strRead$ = GetIniFileString$(strSection$, "NetworkNo", strData$())
                .typMelsecStation(intLp1%).intNetWorkNo% = CInt("0" & Trim$(strRead$))

                strRead$ = GetIniFileString$(strSection$, "PortNo", strData$())
                .typMelsecStation(intLp1%).intUsePortNo% = CInt("0" & Trim$(strRead$))

                strRead$ = GetIniFileString$(strSection$, "StationNo", strData$())
                .typMelsecStation(intLp1%).intStationNo% = CInt("0" & Trim$(strRead$))
            Next intLp1%
        End If

        strSection$ = "[DEVICE_SETTING]"

        ReDim .typDeviceData(emdDeviceMin& To emdDeviceMax&)
        For intLp1% = emdDeviceMin To emdDeviceMax
            With .typDeviceData(intLp1%)

            strDeviceID = fncGetDeviceID(intLp1%)
            blnHexFlag = CBool(fncCheckAddressType(CLng(intLp1%)) = 1)
            blnBitFlag = CBool(fncCheckAccessType(CLng(intLp1%)) = 1)

            strRead$ = GetIniFileString$(strSection$, "DeviceRead_" & strDeviceID$, strData$())
            If UCase$(Trim$(strRead$)) = "TRUE" Then
                .blnDeviceAccess = True
            Else
                .blnDeviceAccess = False
            End If

            strRead$ = GetIniFileString$(strSection$, "AccessArea_" & strDeviceID$, strData$())
            If InStr(1, strRead$, ",") Then
                Erase strData2
                strData2$ = Split(strRead$, ",")
            Else
                ReDim strData2(0 To 1)
                strData2$(0) = "0"
                strData2$(1) = strRead$
            End If
            If UBound(strData2$) > 0 Then
                If blnHexFlag Then
                    If HexCheck(Trim(strData2$(0))) = 1 Then
                        .lngTopAddress& = CLng("&h" & Trim(strData2$(0)))
                    Else
                        .lngTopAddress& = 0
                    End If
                    If HexCheck(Trim(strData2$(1))) = 1 Then
                        .lngLastAddress& = CLng("&h" & Trim(strData2$(1)))
                    Else
                        .lngLastAddress& = 0
                    End If
                Else
                    If DegitCheck(Trim(strData2$(0))) = 1 Then
                        .lngTopAddress& = CLng(Trim(strData2$(0)))
                    Else
                        .lngTopAddress& = 0
                    End If
                    If DegitCheck(Trim(strData2$(1))) = 1 Then
                        .lngLastAddress& = CLng(Trim(strData2$(1)))
                    Else
                        .lngLastAddress& = 0
                    End If
                End If
            Else
                .lngTopAddress& = 0
                .lngLastAddress& = 0
            End If

            End With
        Next intLp1%

        If .intMelsecProcMax% > 0 Then

            ReDim .typDeviceProc(1 To .intMelsecProcMax%) As DeviceProcType
            For intLp1% = 1 To .intMelsecProcMax%
                strSection$ = "[DEVICE_PROC_" & Format$(intLp1%, "00") & "]"

                strRead$ = GetIniFileString$(strSection$, "AccessType", strData$())
                If DegitCheck(Trim(strRead$)) = 1 Then
                    .typDeviceProc(intLp1%).lngDeviceAccessType& = CLng(Trim$(strRead$))
                    lngAccessType& = .typDeviceProc(intLp1%).lngDeviceAccessType&

                    With .typDeviceProc(intLp1%)

                        strRead$ = GetIniFileString$(strSection$, "MelsecStation", strData$())
                        If DegitCheck(Trim(strRead$)) = 1 Then
                            .intMelsecStation% = CInt(Trim$(strRead$))
                            If g_typMelsecPara.intMelsecCommunicationMax% < .intMelsecStation% Then
                                .intMelsecStation% = 0
                            End If
                        Else
                            .intMelsecStation% = 0
                        End If

                        strRead$ = GetIniFileString$(strSection$, "PortNo", strData$())
                        If DegitCheck(Trim(strRead$)) = 1 Then
                            .intPortNo% = CInt(Trim$(strRead$))
                            If g_typMelsecPara.intMelsecPortMax% < .intPortNo% Then
                                .intPortNo% = 0
                            End If
                        Else
                            .intPortNo% = 0
                        End If

                        If .intPortNo% > 0 Then
                            strRead$ = GetIniFileString$(strSection$, "QuantityAreaData", strData$())
                            If DegitCheck(Trim(strRead$)) = 1 Then
                                .intQuantityAreaData% = CInt(Trim$(strRead$))
                            Else
                                .intQuantityAreaData% = 0
                            End If
                            If .intQuantityAreaData% > 0 Then
                                For intLp3% = 1 To .intQuantityAreaData%
                                    strRead$ = GetIniFileString$(strSection$, "Address_" & Format$(intLp3%, "00"), strData$())
                                    If LenB(Trim$(strRead$)) > 0 Then
                                        .intCommandCount% _
                                            = fncMakeReadDeviceAddress%(.intCommandCount%, strRead$, _
                                            lngAccessType&, _
                                            .typDeviceData())
                                    Else
                                        .intCommandCount% = 0
                                    End If
                                Next intLp3%
                            End If
                        End If

                    End With
                End If

            Next intLp1%
        End If

    End With

Return

End Function
'----------------------------------------------------------------------------

Private Function fncMakeReadDeviceAddress( _
    ByVal intDeviceLoopCount As Integer, ByVal strReadAddress As String, _
    ByVal lngAccessType As Long, _
    ByRef typCommand() As MelsecDeviceCollectionType) As Integer

    Dim blnBitFlag      As Boolean
    Dim blnHexFlag      As Boolean
    Dim blnBit_to_Word  As Boolean
    Dim blnInc          As Boolean
    Dim blnExit         As Boolean
    Dim intLp1          As Integer
    Dim intMax          As Integer
    Dim intIndex        As Integer
    Dim intCount        As Integer
    Dim intItemCount    As Integer
    Dim intAddCount     As Integer
    Dim intData         As Integer
    Dim lngSingle_Word  As Long
    Dim lngDouble_Word  As Long
    Dim lngDeviceNo     As Long
    Dim lngStart        As Long
    Dim lngEnd          As Long
    Dim lngReadMax      As Long
    Dim lngStartAdd     As Long
    Dim lngEndAdd       As Long
    Dim lngMaxLength    As Long
    Dim strDeviceID     As String
    Dim strData()       As String
    Dim strData2()      As String

    blnExit = False
    blnBit_to_Word = False

    Call ConvertCSVtoIndex(strReadAddress$, strData$())

    intData% = UBound(strData$())
    intMax% = intData% Mod 2
    If Len(Trim$(strData$(1))) > 0 Then
        strDeviceID$ = strData$(1)
        lngDeviceNo& = fncGetDeviceIndex&(strDeviceID$)
        lngStartAdd& = fncGetDeviceTopAddress(lngDeviceNo&)
        lngEndAdd& = fncGetDeviceLastAddress(lngDeviceNo&)
    Else
        strDeviceID$ = "X"
        lngDeviceNo& = fncGetDeviceIndex&(strDeviceID$)
        lngStartAdd& = fncGetDeviceTopAddress(lngDeviceNo&)
        lngEndAdd& = fncGetDeviceLastAddress(lngDeviceNo&)
    End If
    If intData% >= 3 Then

        intMax% = intData% \ 2
        ReDim strData2(1 To intData% - 1) As String
        For intLp1% = 1 To intData% - 1
            strData2$(intLp1%) = strData$(intLp1% + 1)
        Next intLp1%
    Else
        intMax% = 1
        ReDim strData2(1 To 2) As String
        If blnHexFlag Then
            strData2$(1) = Hex$(lngStartAdd&)
            strData2$(2) = Hex$(lngEndAdd&)
        Else
            strData2$(1) = Format$(lngStartAdd&)
            strData2$(2) = Format$(lngEndAdd&)
        End If
    End If
    Erase strData$
    strData$ = strData2$

    blnHexFlag = CBool(fncCheckAddressType(lngDeviceNo&) = 1)
    blnBitFlag = CBool(fncCheckAccessType(lngDeviceNo&) = 1)

    If blnBitFlag Then
        lngReadMax& = CLng(g_typMelsecPara.intOneCommandMaxBit%)
        Select Case lngAccessType&
        Case edaNormalRead&, edaNormalWrite&
        Case edaRandomRead&, edaRandomWrite&
            blnBit_to_Word = True
            lngReadMax& = 188
        Case edaMultiRead&, edaMultiWrite&
            blnBit_to_Word = True
        End Select
    Else
        lngReadMax& = CLng(g_typMelsecPara.intOneCommandMaxWord%)
        Select Case lngAccessType&
        Case edaNormalRead&, edaNormalWrite&
        Case edaRandomRead&
            lngReadMax& = CLng(g_typMelsecPara.intOneCommandMaxWord%) * 2
            If (lngEndAdd& - lngStartAdd& + 1) Mod 2 = 0 Then
                lngSingle_Word = 0
            Else
                lngSingle_Word = 1
            End If
        Case edaRandomWrite&
            lngReadMax& = CLng(g_typMelsecPara.intOneCommandMaxWord%) * 2
            If (lngEndAdd& - lngStartAdd& + 1) Mod 2 = 0 Then
                lngSingle_Word = 0
            Else
                lngSingle_Word = 1
            End If
        Case edaMultiRead&, edaMultiWrite&
        End Select
    End If

    intIndex% = 0
    If intDeviceLoopCount > 0 Then
        intCount% = intDeviceLoopCount
        intItemCount% = typCommand(intCount%).typOneCommand(lngDeviceNo&).intItemCount%
        intAddCount% = typCommand(intCount%).typOneCommand(lngDeviceNo&).intAddressCount%
    Else
        intCount% = 0
        Erase typCommand()
        Erase typCommand()
    End If
    For intLp1% = 1 To intMax%
        If blnHexFlag Then
            intIndex% = intIndex% + 1
            lngStart& = CLng("&h" & strData$(intIndex%))
            intIndex% = intIndex% + 1
            lngEnd& = CLng("&h" & strData$(intIndex%))
        Else
            intIndex% = intIndex% + 1
            lngStart& = CLng(strData$(intIndex%))
            intIndex% = intIndex% + 1
            lngEnd& = CLng(strData$(intIndex%))
        End If

        If UBound(strData$) >= intIndex% + 1 Then
            intIndex% = intIndex% + 1
            lngMaxLength& = CLng(strData$(intIndex%))
        Else
            lngMaxLength& = 0
        End If
        If lngMaxLength& > 0 And lngMaxLength& < lngReadMax& Then
            lngReadMax& = lngMaxLength&
        End If

        Do
            blnExit = False
            blnInc = False
            Select Case lngAccessType&
            Case edaNormalRead&, edaNormalWrite&
                blnInc = True
            Case edaRandomRead&
                If intAddCount% <> 0 Then
                    If (lngSingle_Word&) + (lngDouble_Word&) > (lngReadMax& \ 10) Then
                        blnInc = True
                    End If
                Else
                    blnInc = True
                End If
            Case edaRandomWrite&
                If intAddCount% <> 0 Then
                    If (lngSingle_Word& * M_DEF_RANDOM_WORD_MAX) _
                        + (lngDouble_Word& * M_DEF_RANDOM_DWORD_MAX) > lngReadMax& Then
                        blnInc = True
                    End If
                Else
                    blnInc = True
                End If
            Case edaMultiRead&, edaMultiWrite&
                If intAddCount% <> 0 And intAddCount% < lngReadMax& Then

                Else
                    blnInc = True
                End If
            End Select

            If blnInc Then
                intCount% = intCount% + 1
                intItemCount% = 0
                intAddCount% = 0
                lngDouble_Word& = 0
                ReDim Preserve typCommand(1 To intCount%)
                ReDim typCommand(intCount%).typOneCommand(emdDeviceMin& To emdDeviceMax&)
                Erase typCommand(intCount%).typOneCommand(lngDeviceNo&).lngDeviceStart&()
                Erase typCommand(intCount%).typOneCommand(lngDeviceNo&).intDeviceCount%()
            End If

            With typCommand(intCount%).typOneCommand(lngDeviceNo&)

                intItemCount% = intItemCount% + 1

                ReDim Preserve .lngDeviceStart(1 To intItemCount%)
                ReDim Preserve .intDeviceCount(1 To intItemCount%)

                .lngDeviceStart&(intItemCount%) = lngStart&
                Select Case lngAccessType&
                Case edaNormalRead&, edaNormalWrite&
                    If (lngStart& + lngReadMax&) <= lngEnd& Then
                        lngStart& = lngStart& + lngReadMax&
                        .intDeviceCount%(intItemCount%) = lngReadMax&
                    Else
                        .intDeviceCount%(intItemCount%) = lngEnd& - lngStart& + 1&
                        blnExit = True
                    End If
                Case edaRandomRead&, edaRandomWrite&
                    If lngSingle_Word > 0 Then
                        lngSingle_Word& = lngSingle_Word& - 1
                        lngStart& = lngStart& + 1
                        .intDeviceCount%(intItemCount%) = 1
                    Else
                        If blnBit_to_Word Then
                            If lngStart& + 1 < lngEnd& Then
                                lngStart& = lngStart& + 1&
                                .intDeviceCount%(intItemCount%) = 1
                            Else
                                .intDeviceCount%(intItemCount%) = 1
                                blnExit = True
                            End If
                        Else
                            If (lngStart& + 2&) < lngEnd& Then
                                lngStart& = lngStart& + 2&
                                .intDeviceCount%(intItemCount%) = 2
                            Else
                                .intDeviceCount%(intItemCount%) = 2
                                blnExit = True
                            End If
                        End If
                        If lngAccessType& = edaRandomRead& And lngDeviceNo& = emdDeviceZR& Then
                            lngDouble_Word& = lngDouble_Word& + 2
                        Else
                            lngDouble_Word& = lngDouble_Word& + 1
                        End If
                    End If
                Case edaMultiRead&, edaMultiWrite&
                    If (lngStart& + lngReadMax&) <= lngEnd& Then
                        lngStart& = lngStart& + lngReadMax&
                        .intDeviceCount%(intItemCount%) = lngReadMax&
                    Else
                        .intDeviceCount%(intItemCount%) = lngEnd& - lngStart& + 1&
                        blnExit = True
                    End If
                End Select
                intAddCount% = intAddCount% + .intDeviceCount%(intItemCount%)
                .intAddressCount% = intAddCount%
                .intItemCount% = intItemCount%
                .intDeviceType% = lngDeviceNo&

            End With
            If blnExit Then Exit Do
        Loop
    Next intLp1%

    fncMakeReadDeviceAddress% = intCount%

End Function
'----------------------------------------------------------------------------

Public Function fncGetDeviceIndex( _
    ByVal strDeviceID As String) As Long

    Dim lngResult   As Long

    lngResult = 0
    Select Case UCase$(strDeviceID)
    Case "X"
        lngResult = emdDeviceX&
    Case "Y"
        lngResult = emdDeviceY&
    Case "M"
        lngResult = emdDeviceM&
    Case "L"
        lngResult = emdDeviceL&
    Case "S"
        lngResult = emdDeviceS&
    Case "B"
        lngResult = emdDeviceB&
    Case "F"
        lngResult = emdDeviceF&
    Case "D"
        lngResult = emdDeviceD&
    Case "W"
        lngResult = emdDeviceW&
    Case "R"
        lngResult = emdDeviceR&
    Case "ZR"
        lngResult = emdDeviceZR&
    End Select

    fncGetDeviceIndex = lngResult

End Function
'----------------------------------------------------------------------------

Public Function fncGetDeviceID(ByVal lngDeviceIndex As Long) As String

    Dim strResult   As String

    strResult = ""

    Select Case lngDeviceIndex
    Case emdDeviceX&
        strResult = "X"
    Case emdDeviceY&
        strResult = "Y"
    Case emdDeviceM&
        strResult = "M"
    Case emdDeviceL&
        strResult = "L"
    Case emdDeviceS&
        strResult = "S"
    Case emdDeviceB&
        strResult = "B"
    Case emdDeviceF&
        strResult = "F"
    Case emdDeviceD&
        strResult = "D"
    Case emdDeviceW&
        strResult = "W"
    Case emdDeviceR&
        strResult = "R"
    Case emdDeviceZR&
        strResult = "ZR"
    End Select

    fncGetDeviceID = strResult

End Function
'----------------------------------------------------------------------------

Public Function fncCheckAddressType(ByVal lngDeviceIndex As Long) As Integer
    ' intResult = 0 : Decimal
    '           = 1 : Hexadecimal

    Dim intResult   As Integer

    Err.Clear: On Error Resume Next

    intResult = 0

    Select Case lngDeviceIndex
    Case emdDeviceX&, emdDeviceY&, emdDeviceB&, emdDeviceW&, emdDeviceZR&
        intResult = 1
    Case Else
    End Select

    fncCheckAddressType = intResult

End Function

Public Function fncCheckAccessType(ByVal lngDeviceIndex As Long) As Integer
    ' intResult = 0 : WORD
    '           = 1 : BIT

    Dim intResult   As Integer

    Err.Clear: On Error Resume Next

    intResult = 0

    Select Case lngDeviceIndex
    Case emdDeviceX&, emdDeviceY&, emdDeviceM&, emdDeviceB&
        intResult = 1
    Case Else
    End Select

    fncCheckAccessType = intResult

End Function

Public Function fncGetDeviceTopAddress(ByVal lngDeviceIndex As Long) As Long

    Select Case lngDeviceIndex
    Case Is >= emdDeviceMin&, Is <= emdDeviceMax&
        fncGetDeviceTopAddress = g_typMelsecPara.typDeviceData(lngDeviceIndex).lngTopAddress&
    Case Else
        fncGetDeviceTopAddress = 0
    End Select

End Function

Public Function fncGetDeviceLastAddress(ByVal lngDeviceIndex As Long) As Long

    Select Case lngDeviceIndex
    Case Is >= emdDeviceMin&, Is <= emdDeviceMax&
        fncGetDeviceLastAddress = g_typMelsecPara.typDeviceData(lngDeviceIndex).lngLastAddress
    Case Else
        fncGetDeviceLastAddress = 0
    End Select

End Function

