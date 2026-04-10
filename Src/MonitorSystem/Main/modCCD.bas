Attribute VB_Name = "modCCD"
Option Explicit

Public Type typCCD
    blnGetBMP As Boolean
    datGetTime As Date
    lngTimeout As Long 'second
    Winsock As Winsock
        
End Type

Public Enum enuCode
    [0.Unknow] = 0
    [1.Send] = 1
    [2.Recv] = 2
    [3.Err] = 3
    [4.NoRec] = 4
        
End Enum

'akliu20230616 insert
Public commCCD As typCCD

Public strImgName As String 'akliu20240827 insert for keep peel image name CEID 346
Public intPort As Integer
Public intBatch As Integer
Public intSlot As Integer

Private Const MDEF_MEI_LOG_FILE As String = "CCD_CommLog"      'CCDêMLogFile

Public Sub SetcommCCD()

    With commCCD
        .lngTimeout = 10
    
        With .Winsock
            .RemoteHost = "192.0.1.231" 'akliu20240827 for self test "192.0.1.231", FTP is 192.0.1.230
            .RemotePort = 8500
            .Connect
            Call WriteLogCCD("set RemoteHost=" & .RemoteHost, [0.Unknow])
            Call WriteLogCCD("set RemotePort=" & .RemotePort, [0.Unknow])
            Call WriteLogCCD("set Connect", [0.Unknow])
    
        End With
    
    End With
    
End Sub

Public Sub WriteLogCCD(ByVal strMsg As String, _
                       Optional ByVal lngCode As enuCode = 0)
        Dim intFileNum      As Integer
        Dim strFile         As String
        Dim strFileName     As String
        Dim intFileNumber   As Integer
        Dim strPre          As String
        
        On Error GoTo PROC_ERROR

104     strMsg$ = Replace$(strMsg$, vbCrLf, vbNullString)
        
        'ΩTª{¨Oß_≠n¨ˆø˝,§£¨ˆø˝´h∏ı¬˜∂}
        If lngCode = [4.NoRec] Then GoTo PROC_EXIT
        
        strPre$ = Switch(lngCode = [1.Send], "[CVX Send]:", lngCode = [2.Recv], "[GUI Recv]:", lngCode = [3.Err], "<<<Error>>>:", 1, "Record:")

        strMsg$ = Format$(Now, "yyyy-mm-dd hh:nn:ss ") & strPre$ & strMsg$
       
        strFile$ = MDEF_MEI_LOG_FILE$ & Format$(Date$, "_yyyymmdd") & ".log"
        strFileName$ = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & "Logs\" & SYS_LINECTRLINI_DIR & MDEF_MEI_LOG_FILE$ & "\" & strFile$

        ' MessageÇÃï€ë∂
        intFileNumber% = FreeFile
        Open strFileName$ For Append As #intFileNumber%

        Print #intFileNumber%, strMsg$

        Close #intFileNumber%

PROC_EXIT:
        '≤M∞£∞Oæ–≈È
128     strFile = vbNullString
130     strFileName = vbNullString
132     strPre = vbNullString
134     strMsg = vbNullString
        Exit Sub
PROC_ERROR:
136     Close #intFileNum
138     GoTo PROC_EXIT
End Sub

