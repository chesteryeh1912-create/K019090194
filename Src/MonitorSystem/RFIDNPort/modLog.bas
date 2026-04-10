Attribute VB_Name = "modLog"
' 20200204

' 20200204
Option Explicit

'==============================================================
'                     Log區  Edit by twobow-ok
'==============================================================

Public Sub WriteLog(ByVal strErrSub As String, _
                    Optional ByVal strMsg As String)
        '目的:將產生的錯誤紀錄到檔案中
        Dim intFileNum      As Integer          '開檔編號
        Dim strFolder       As String           '目錄名稱
        Dim strErr          As String           'Err
        Dim strErrNo        As String           'Err No
        Dim strKey          As String
        
        '先保留錯誤訊息
100     strErr = Err.Description
102     strErrNo = Err.Number
104     strMsg = Replace$(strMsg, vbCrLf, vbNullString)

106     If strErr <> vbNullString Then strErr = "<<<<Error>>>>" & strErr & " " & strErrSub & ",[" & strErrNo & "]"
        
        '確認是否要紀錄,不紀錄則跳離開
        On Error GoTo PROC_ERROR
        
'108     If Not (g_typINI.blnSystemError) Then GoTo PROC_EXIT
       
        '取的目前日期
110     strFolder = Format(Date, "YYYYMMDD")
        'strKey = Format(Now, "YYYY/MM/DD HH:NN:SS")
'        Call WritePrivateProfileString("Main", strKey, strMsg & " " & strErr, "D:\Scientech\Log\Wet" & Format(Now, "YYYYMMDD") & ".log")

        '檢查是否存在Log總目錄和次目錄
112     If Create_Dir_Struct(g_typINI.strLogPath) Then
            '自動刪除舊的Log檔
'114         Call AutoDelete_OldLog(g_strAppPath & c_strLogFolder)
        
            '取的開檔編號
116         intFileNum = FreeFile()
        
            '記錄狀態列
118         Open g_typINI.strLogPath & "nPortRFID_" & Format(Now, "YYYYMMDD") & ".log" For Append As #intFileNum

120         If strMsg = vbNullString Then
122             Print #intFileNum, Format(Now, "YYYY/MM/DD HH:NN:SS") & strErrSub
            Else
124             Print #intFileNum, Format(Now, "YYYY/MM/DD HH:NN:SS") & Chr(32) & strMsg
            End If

126         Close #intFileNum
        End If

PROC_EXIT:
        '清除記憶體
128     strErrSub = vbNullString
130     strFolder = vbNullString
132     strErr = vbNullString
134     strErrNo = vbNullString
        Exit Sub
PROC_ERROR:
136     Close #intFileNum
138     GoTo PROC_EXIT
End Sub

Public Function Create_Dir_Struct(ByVal strPath As String) As Boolean
    '目的:檢查是否有路徑，若沒有則自動產生
    Dim intIndex        As Integer              '計數值
    Dim strTmpPath      As String               '暫時路徑
    Dim fsoFileObj      As FileSystemObject     'FileSystemObject
  
    On Error GoTo PROC_ERROR
  
    '先檢查是否有路徑名稱
    If Len(Trim(strPath)) = 0 Then
        Create_Dir_Struct = False
        GoTo PROC_EXIT
    End If
    
    '宣告變數
    Set fsoFileObj = New Scripting.FileSystemObject
    
    '在後面自動產生斜線
    strPath = Add_Trailing_Slash(strPath)
    intIndex = 0
    
    Do  'get the next path chunk
        intIndex = InStr(intIndex + 1, strPath, "\")
        
        If intIndex > 0 Then
            strTmpPath = Left(strPath, intIndex - 1)
        Else
            Exit Do
        End If
        
        '產生不存在的目錄，只會產生日期的目錄
        If Not fsoFileObj.FolderExists(strTmpPath) Then
            fsoFileObj.CreateFolder strTmpPath
        End If
    Loop
    
    '路徑檢查成功
    Create_Dir_Struct = True
PROC_EXIT:
    '清除記憶體
    strPath = vbNullString
    strTmpPath = vbNullString
    Set fsoFileObj = Nothing
    Exit Function
PROC_ERROR:
    GoTo PROC_EXIT
End Function
Private Function Add_Trailing_Slash(ByVal strPath As String) As String
    '目的:檢查在路徑最後面是否有斜線，沒有則自動產生
    strPath = Trim(strPath)
   
    If Right(strPath, 1) = "\" Then
        Add_Trailing_Slash = strPath
    Else
        Add_Trailing_Slash = strPath & "\"
    End If
End Function

Public Sub WriteRFID(ByVal lngPortID As Long, _
                    ByVal strRFID As String)
        '目的:將產生的錯誤紀錄到檔案中
        Dim intFileNum      As Integer          '開檔編號
        Dim strFolder       As String           '目錄名稱
        Dim strErr          As String           'Err
        Dim strErrNo        As String           'Err No
        Dim strKey          As String
       
        '取的目前日期
110     strFolder = Format(Date, "YYYYMMDD")
        'strKey = Format(Now, "YYYY/MM/DD HH:NN:SS")
'        Call WritePrivateProfileString("Main", strKey, strMsg & " " & strErr, "D:\Scientech\Log\Wet" & Format(Now, "YYYYMMDD") & ".log")

        '檢查是否存在Log總目錄和次目錄
112     If Create_Dir_Struct(g_typINI.strResultPath) Then
        
            '取的開檔編號
116         intFileNum = FreeFile()
        
            '記錄狀態列
118         Open g_typINI.strResultPath & lngPortID & "_" & strRFID & ".Fid" For Append As #intFileNum

            If strRFID = g_RFID(lngPortID).strRFID Then
                Print #intFileNum, Format(Now, "YYYY/MM/DD HH:NN:SS")
            End If

126         Close #intFileNum
        End If
        
'        Call WriteLog(" " & lngPortID & "_" & strRFID)
        Call WriteLog(" [RFID]=" & lngPortID & "_" & strRFID)

PROC_EXIT:
        '清除記憶體

130     strFolder = vbNullString
        Exit Sub
PROC_ERROR:
136     Close #intFileNum
138     GoTo PROC_EXIT
End Sub





