Attribute VB_Name = "modRFID"


Option Explicit
Public Declare Sub Sleep _
               Lib "kernel32" (ByVal dwMilliseconds As Long)
' 20200204
Private m_TimeOut()           As Long
Private m_intPortCnt          As Integer
Private m_blnPlace(2)         As Boolean
Private m_blnPlace_Old(2)     As Boolean

'g_RFID¶≥®œ•Œ  g_typini¶≥®œ•Œ
Public Type typRFID
    
    lngBaudRate              As Long
    lngDataBit               As Long
    strParity                As String
    lngStopBit               As Long
    lngRtyCntR               As Long     'Read retry timeout
    lngRtyCntW               As Long     'Write retry timeout
    lngMaxLen                As Long
    lngReadSta               As Long
    strRFID                  As String
    lngPortID                As Long
    blnTriger                As Boolean
    blnTimeOut               As Boolean
    blnOutPutOK              As Boolean
    blnOutPutNG              As Boolean
    lngTimeout               As Long
    
    lngChkRFID(1)           As Long
    
End Type

Public g_RFID(2) As typRFID

Public Function OpenPort(ByVal intPTN As Integer, _
                         ByVal strIP As String) As Long
        '<EhHeader>
        On Error GoTo PROC_ERROR
        '</EhHeader>
        Dim ack             As Long
        Dim lngPortID       As Long
'            Call CloseNPort(intPTN)
100     ack = nsio_open(strIP, intPTN, 3000)

102     OpenPort = ack
        '<EhFooter>
PROC_EXIT:
        Exit Function
PROC_ERROR:
        Call WriteLog(Err.Description & vbCrLf & "in nPort_RFID.modRFID.OpenPort " & "at line " & Erl)
        GoTo PROC_EXIT

        '</EhFooter>
End Function

Public Function ClosePort(ByVal intPortID As Integer) As Long
        '<EhHeader>
        On Error GoTo PROC_ERROR
        '</EhHeader>
        Dim ack             As Long
        Dim lngPortID       As Long
    
100     ack = nsio_close(intPortID)
102     ClosePort = ack
        Call nsio_close(1 - 1)  ' (portRFID-1)
        Call nsio_end
        '<EhFooter>
PROC_EXIT:
        Exit Function
PROC_ERROR:
        Call WriteLog(Err.Description & vbCrLf & "in nPort_RFID.modRFID.ClosePort " & "at line " & Erl)
        GoTo PROC_EXIT

        '</EhFooter>
End Function

Public Function IOCtrl(ByVal intPortID As Integer, _
                       ByVal lngBaud As Long, _
                       ByVal strParity As String, _
                       ByVal lngDataBit As Long, _
                       ByVal lngStopBit As Long) As Long
        '<EhHeader>
        On Error GoTo PROC_ERROR
        '</EhHeader>
        Dim Mode            As Long
        Dim lngTmp          As Long
        Dim ack             As Long
        Dim baud            As Long
        Dim DataBit         As Long
        Dim StopBit         As Long
        Dim Parity          As Long
    
100     ack = -1

102     Select Case lngBaud
    
            Case 9600: baud = B9600
    
        End Select

104     DataBit = BIT_8
106     StopBit = STOP_1
108     Parity = P_IP_SERIAL_NONE
110     Mode = DataBit Or StopBit Or Parity
112     ack = nsio_ioctl(intPortID, baud, Mode)
114     IOCtrl = ack
        '<EhFooter>
PROC_EXIT:
        Exit Function
PROC_ERROR:
        Call WriteLog(Err.Description & vbCrLf & "in nPort_RFID.modRFID.IOCtrl " & "at line " & Erl)
        GoTo PROC_EXIT

        '</EhFooter>
End Function

Public Function FlowCtrl(ByVal intPortID As Integer, _
                         ByVal lngFlow As Long) As Long
        '<EhHeader>
        On Error GoTo PROC_ERROR
        '</EhHeader>
        Dim ack             As Long
    
100     ack = nsio_flowctrl(intPortID, lngFlow)
102     FlowCtrl = ack
    
        '<EhFooter>
PROC_EXIT:
        Exit Function
PROC_ERROR:
        Call WriteLog(Err.Description & vbCrLf & "in nPort_RFID.modRFID.FlowCtrl " & "at line " & Erl)
        GoTo PROC_EXIT

        '</EhFooter>
End Function

' Get_RFIDReadReq
Public Function ReadRFIDReq(ByVal intPortID As Integer) As Boolean
        '<EhHeader>
        On Error GoTo PROC_ERROR
        '</EhHeader>
        Dim Ret As Long
        Dim Data(0 To 8) As Byte
        
        Dim intCount        As Integer
        Dim strPath         As String
        Dim ack             As Long
        Dim tmp             As Long

        Dim buf(0 To 32)     As Byte
        Dim strBuf1          As String
        Dim strBuf2          As String
        Dim intPortN         As Integer
        Dim strLog As String ' 20230309 allen add
        strBuf1 = vbNullString
        g_RFID(1).strRFID = vbNullString
        g_RFID(1).blnOutPutOK = False
100     Data(0) = (Asc("~"))
102     Data(1) = (Asc("0"))
104     Data(2) = (Asc(CStr(intPortID)))
106     Data(3) = (Asc(" "))
108     Data(4) = (Asc("R"))
110     Data(5) = (Asc("M"))
112     Data(6) = (Asc("I"))
114     Data(7) = (Asc("D"))
116     Data(8) = (Asc("*"))
118     Ret = nsio_write(intPortID - 1, Data(0), UBound(Data) + 1)
120     ReadRFIDReq = Ret
        '            eStackStatus = enumRFIDBufferStatus.erbRecvWait ' 20202006
        '<EhFooter>

        Dim i            As Integer
        Sleep (500)
        Ret = nsio_read(intPortID - 1, buf(0), 32)

        '
        If Ret > 0 Then
        
            For i = 0 To (Ret - 1)
                strBuf1 = strBuf1 + Chr(buf(i))
            Next i

            Call chkData(strBuf1)
                    
            If InStr(strBuf1, "NO") > 0 Then
                '            staRFID(1) = "ReadOK"
                ReadRFIDReq = True  ' 20200206
                GoTo RE
            End If

            If InStr(strBuf1, "TE") > 0 Then
                '            staRFID(1) = "ReadNG"
                ReadRFIDReq = False ' 20200206
                strBuf1 = "Read fail"
            Else
                '            staRFID(1) = "ReadNG"
                ReadRFIDReq = False ' 20200206
                strBuf1 = "Read fail"
            End If

            '        frmMonitorMain.lblLabel6(1).Caption = strBuf1
        Else
            '        staRFID(1) = "ReadNG"
            '        frmMonitorMain.lblLabel6(1).Caption = "..."
            ReadRFIDReq = False ' 20200206
            strBuf1 = "Read fail"
        End If

        ' ¶r§∏ª›≠nßP¬_ 20200206
RE:
        strBuf1 = Replace(strBuf1, "01 RMIDR NO", "")
        strBuf1 = Replace(strBuf1, "02 RMIDR NO", "")
        strBuf1 = Replace(strBuf1, "~", "")
        strBuf1 = Replace(strBuf1, "*", "")
        strBuf1 = Trim(strBuf1)
        NPort_RFID(intPortID) = strBuf1 ' 20230309 allen fix
'        Debug.Print strBuf1
        Sleep (500)
        strLog$ = "ReadRFIDReq"
        Call zsubLog(strLog$, "IntPortID:[" & intPortID & "], RFID result:[" & strBuf1 & "]", True) ' 20230309 allen add
        'Call CloseNPort(intPortID)
PROC_EXIT:
        Exit Function
PROC_ERROR:
        Call WriteLog(Err.Description & vbCrLf & "in nPort_RFID.modRFID.ReadRFIDReq " & "at line " & Erl)
        GoTo PROC_EXIT

        '</EhFooter>
End Function
'20200204
Public Function RRFIDIni()

        Dim i As Integer
Dim ack  As Long
        
108     Call nsio_init
        
110     m_intPortCnt = g_typINI.intRFIDCnt
112     ReDim m_TimeOut(m_intPortCnt)

114     For i = 1 To 2

116         With g_RFID(i)

118             .blnOutPutOK = False
120             .blnTimeOut = False
122             .blnTriger = False
            End With

'124         m_TimeOut(i) = g_typINI.RFID(i).lngTimeout
'126         m_blnPlace(i) = False
'128         m_blnPlace_Old(i) = False
130     Next i

'        Dim tmpBuf() As String
'
'132     tmpBuf = Split(g_typINI.strChkRFID1, ",")
'
'134     g_RFID(1).lngChkRFID(0) = CLng(Right(Trim(tmpBuf(0)), Len(Trim(tmpBuf(0))) - 1))
'136     g_RFID(1).lngChkRFID(1) = CLng(Trim(tmpBuf(1)))
'        '''
'138     tmpBuf = Split(g_typINI.strChkRFID2, ",")
'
'140     g_RFID(2).lngChkRFID(0) = CLng(Right(Trim(tmpBuf(0)), Len(Trim(tmpBuf(0))) - 1))
'142     g_RFID(2).lngChkRFID(1) = CLng(Trim(tmpBuf(1)))

End Function
Public Sub CloseNPort(ByVal intPortID As Integer)

100     Call nsio_close(intPortID)
'102     Call nsio_close(g_RFID(2).lngPortID)
104     Call nsio_end

End Sub

Public Function OpenNport(ByVal intPortID As Integer) As Boolean '0206
Dim ack As Long
      'open port 1
    ack = -1
    ack = OpenPort(intPortID, "192.0.1.150")    ' IP≠nØ‡ßÏ§Â¶r¿…(´›ßÔ)

    If ack < 0 Then
'        MsgBox "Open port 1 fail!", vbOKOnly, "Open Port"
'        Call WriteLog(" open port 1 fail!")
        OpenNport = False
        Exit Function
    End If
'    Else
'        g_RFID(1).lngPortID = Ack
'    End If

    'ioctrl 1
    ack = -1

'    With g_typINI.RFID(1)
        ack = IOCtrl(intPortID - 1, 9600, "n", 8, 1)
'    End With

    If ack < 0 Then
'        MsgBox "port 1 IO control fail!", vbOKOnly
        OpenNport = False
'        Call WriteLog(" port 1 IO control fail!")
        Exit Function
    Else
            
    End If
        
    'FlowCtrl 1
    ack = -1

'    With g_typINI.RFID(1)
        ack = FlowCtrl(intPortID - 1, 0)
'    End With

    If ack < 0 Then
'        MsgBox "port 1 Flow control fail!", vbOKOnly
        OpenNport = False
'        Call WriteLog(" port 1 Flow control fail!")
        Exit Function
    Else
            
    End If
OpenNport = True

End Function

'----------------------get

Public Function GetRFID(ByVal intPortID As Integer) As Boolean

    If NPort_RFID(intPortID) <> "" Then ' 20230309
        GetRFID = True
    End If



    '    If DateDiff("s", dateRFID(1), Now) > 60 Then
    '        Call WriteRFID(1, "TimeOutR")
    '        staRFID(1) = "TimeOut"
    '    End If

End Function
Private Sub chkData(ByVal strData As String)
        '<EhHeader>
        On Error GoTo PROC_ERROR
        '</EhHeader>
        Dim strDat1()         As String
        Dim strDat2()         As String
        Dim strDat3()         As String
        Dim intDat1           As Integer
        Dim intDat2           As Integer
        Dim intDat3           As Integer
        Dim intPTN            As Integer
        Dim blnChk            As Boolean
        Dim lngMax            As Long
    
100     strDat1 = Split(strData, "*")

102     For intDat1 = 0 To UBound(strDat1)
104         blnChk = False
106         strDat2 = Split(strDat1(intDat1), " ")

108         If UBound(strDat2) >= 3 Then
110             If Left$(strDat2(0), 1) = "~" Then
112                 intPTN = CInt(Right(Trim$(strDat2(0)), 1))

114                 If UCase(Trim$(strDat2(1))) = "RMIDR" Then
116                     If UCase(Trim$(strDat2(2))) = "NO" Then
118                         blnChk = True
                        End If
                    End If
                End If

120             If blnChk Then
122                 lngMax = 40 'g_typINI.RFID(intPtn).lngMaxLen

124                 If lngMax <> 0 Then
126                     g_RFID(intPTN).strRFID = Left$(strDat2(3), lngMax)
128                     Call WriteRFID(intPTN, g_RFID(intPTN).strRFID)
130                     g_RFID(intPTN).blnOutPutOK = True
                    End If

                Else
132                 Call WriteRFID(intPTN, "Err")
134                 g_RFID(intPTN).blnOutPutOK = True
                End If
            End If

136     Next intDat1
    
        '<EhFooter>
PROC_EXIT:
        Exit Sub
PROC_ERROR:
        Call WriteLog(Err.Description & vbCrLf & "in nPort_RFID.Form1.chkData " & "at line " & Erl)
        GoTo PROC_EXIT

        '</EhFooter>
End Sub


' 20230309 allen add

' ---------------------------------------------------------------------------
' ä÷êîñºÅFzsubLog
' ã@  î\ÅF”ºﬁ≠∞ŸêÍóp€∏ﬁ◊Ø ﬂ∞ä÷êî
' à¯  êîÅFString  : €∏ﬁï∂éöóÒ(”ºﬁ≠∞Ÿñº)
' Å@  Å@ÅFString  : €∏ﬁï∂éöóÒ(è⁄ç◊)
' Å@  Å@ÅFBoolean : ¥◊∞ópÃ◊∏ﬁ
' statusÅFºΩ ﬂ◊ëŒâû

' ---------------------------------------------------------------------------
Private Sub zsubLog(ByVal strModName As String, _
           Optional ByVal strDesc As String = "", _
           Optional ByVal blnErr As Boolean = False)

    Dim strLog  As String
    Dim strFail As String

    If strModName$ = "" Then Exit Sub         ' ëŒè€√ﬁ∞¿ñ≥Çµ
    If blnErr Then
            strFail$ = ": ProcessFail "
    Else
        strFail$ = ""
    End If
    strLog$ = strModName$ & strFail$ & strDesc$
    Call GS_LogEvt("SysParaFileControl." & strLog$, blnErr)

End Sub

