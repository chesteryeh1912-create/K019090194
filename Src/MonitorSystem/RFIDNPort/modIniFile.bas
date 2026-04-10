Attribute VB_Name = "modIniFile"
'20200204

Option Explicit

'=============================================================
'                       讀寫檔案區 by Twobow-ok
'=============================================================
Public g_typINI             As typINI               '全域變數INI

Public g_strIniFile         As String               '系統參數檔

Public g_strAppPath         As String               '預設路徑變換

'    Tool            As String
'    Project         As String
'    Custom          As String



Private Type typINI                                 'INI變數區域

    strIP               As String
    intRFIDCnt          As Integer
    RFID()              As typRFID
    strLogPath          As String
    strResultPath       As String
    
    strChkRFID1         As String
    strChkRFID2         As String
    
End Type

Public Enum enuDataType                             '用來識別資料型態
    [lngNumeric] = 1
    [lngBoolean] = 2
    [lngEmpty] = 3
    [lngPath] = 4
    [lngPathSlash] = 5
End Enum

'讀取INI的資料
Private Declare Function GetPrivateProfileString _
                Lib "kernel32" _
                Alias "GetPrivateProfileStringA" (ByVal lpApplicationName As String, _
                                                  ByVal lpKeyName As Any, _
                                                  ByVal lpDefault As String, _
                                                  ByVal lpReturnedString As String, _
                                                  ByVal nSize As Long, _
                                                  ByVal lpFileName As String) As Long
        
'將資料寫入INI
Public Declare Function WritePrivateProfileString _
               Lib "kernel32" _
               Alias "WritePrivateProfileStringA" (ByVal lpApplicationName As String, _
                                                   ByVal lpKeyName As Any, _
                                                   ByVal lpString As Any, _
                                                   ByVal lpFileName As String) As Long

Public Function GetINIString(ByVal strFileName As String, _
                             ByVal strSection As String, _
                             ByVal strKey As String, _
                             Optional ByVal intDataType As enuDataType, _
                             Optional ByVal strDefault As String) As String
    '目的:取出INI中一個Section中的某一個特定的Key值
    Dim strReturnString         As String * 1024    '固定字串
    Dim lngLength               As Long             '長度
    
    On Error GoTo PROC_ERROR
    
    '呼叫API取出字串
    lngLength = GetPrivateProfileString(strSection, strKey, vbNullString, strReturnString, 1024, strFileName)
    
    '只取回lBytesBack回傳的串長度
    GetINIString = Trim(IIf(lngLength > 0, Left(strReturnString, lngLength), vbNullString))
    
    '去除"空"字
    GetINIString = Replace(GetINIString, Chr(0), vbNullString)
    
    '取出字串為空值則給它預設值
    If GetINIString = vbNullString Then

        '預設值不為空白則填入
        If strDefault <> vbNullString Then
            Call WritePrivateProfileString(strSection, strKey, strDefault, strFileName)
            GetINIString = strDefault
        End If
    End If
    
    Select Case intDataType

        Case lngNumeric

            '檢查是否為數字
            If IsNumeric(GetINIString) Then
                GetINIString = Val(GetINIString)
            Else
                GetINIString = Val(strDefault)
            End If

        Case lngBoolean

            '檢查是否為布林值，不等於零則為True
            If UCase(GetINIString) = "TRUE" Or Val(GetINIString) <> 0 Then
                GetINIString = True
            Else
                GetINIString = False
            End If

        Case lngEmpty

            '檢查是否空白
            If Len(GetINIString) > 0 Then
                GetINIString = GetINIString
            Else
                GoTo PROC_ERROR
            End If

        Case lngPath

            '檢查路徑
            If Len(GetINIString) > 0 Then
                If Right(GetINIString, 1) = "\" Then
                    GetINIString = Left(GetINIString, Len(GetINIString) - 1)
                End If

            Else
                GoTo PROC_ERROR
            End If

        Case lngPathSlash

            '檢查路徑是否有反斜線
            If Len(GetINIString) > 0 Then
                If Right(GetINIString, 1) <> "\" Then
                    GetINIString = GetINIString & "\"
                End If

            Else
                GoTo PROC_ERROR
            End If

        Case Else
    End Select

    Exit Function
PROC_ERROR:
    MsgBox "Please check the [" & strFileName & "],the [" & strSection & "]." & strKey & " is not correct!", vbInformation, "Notice"
    End
End Function

Public Function WriteINIString(ByVal strFileName As String, _
                               ByVal strSec As String, _
                               ByVal strKey As String, _
                               ByVal strData As String) As Boolean
    '目的:將一個Section中的某一個特定的Key值寫入檔案中
    Dim lngDummy    As Long     '回傳值
    
    On Error GoTo PROC_ERROR
    
    lngDummy = -99
    lngDummy = WritePrivateProfileString(strSec, strKey, strData, strFileName)

    If lngDummy >= 0 Then WriteINIString = True
PROC_EXIT:
    '清除記憶體
    strFileName = vbNullString
    strSec = vbNullString
    strKey = vbNullString
    strData = vbNullString
    Exit Function
PROC_ERROR:
    Call WriteLog("modFile-WriteINIString:" & strKey)
    GoTo PROC_EXIT
End Function






