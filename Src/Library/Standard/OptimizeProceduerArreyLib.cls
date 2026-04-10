VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "OpalClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：Optimize Proceduer Arrey Library (最適化関数群ﾗｲﾌﾞﾗﾘ)
' ﾌｧｲﾙ正式名：OptimizeProceduerArreyLibrary.cls
' ﾌｧｲﾙの説明：汎用関数の集合ｸﾗｽ
'
'                       FirstRev.   2000/04/12 By T.Tometsuka. 設計
'                       Rev 00      2004/05/01 By T.Tometsuka. C++Builder版から関数を多数移植してﾘﾘｰｽ
'                       Rev 01      2007/11/28 By T.Tometsuka. LBit系関数のﾊﾞｸﾞFix
'                       Rev 02      2008/11/11 By T.Tometsuka. CheckArray関数のﾊﾞｸﾞFix及び暗号系関数追加
'                       Rev 03      2009/01/29 By T.Tometsuka. ﾊﾞｰｼﾞｮﾝ整合
'                       Rev 04      2009/02/09 By T.Tometsuka. GetSystemTimeのﾊﾞｸﾞ修正
'                       Rev 05      2009/02/12 By T.Tometsuka. CheckFileNameStringのﾌﾙﾊﾟｽ対応
'                       Rev 06      2009/02/15 By T.Tometsuka. Coax系のﾊﾞｸﾞ修正
'                       Rev 07      2009/02/19 By T.Tometsuka. GetTreeFolderList関数追加
'                       Rev 08      2009/03/05 By T.Tometsuka. 数値化 IsXXX系関数を追加
'                       Rev 09      2009/03/23 By T.Tometsuka. StringToDateTimeEx修正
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

' #####                  #####
' ##### 型宣言・定数宣言 #####
' #####                  #####

' ---------------------------------------------------------------------------
' 定数宣言
' ---------------------------------------------------------------------------

' 無効ﾊﾝﾄﾞﾙ定数
Private Const INVALID_HANDLE_VALUE = -1

' ﾌｧｲﾙ属性定数
Private Const FILE_ATTRIBUTE_READONLY = &H1
Private Const FILE_ATTRIBUTE_HIDDEN = &H2
Private Const FILE_ATTRIBUTE_SYSTEM = &H4
Private Const FILE_ATTRIBUTE_DIRECTORY = &H10
Private Const FILE_ATTRIBUTE_ARCHIVE = &H20
Private Const FILE_ATTRIBUTE_DEVICE = &H40
Private Const FILE_ATTRIBUTE_NORMAL = &H80
Private Const FILE_ATTRIBUTE_TEMPORARY = &H100
Private Const FILE_ATTRIBUTE_SPARSE_FILE = &H200
Private Const FILE_ATTRIBUTE_REPARSE_POINT = &H400
Private Const FILE_ATTRIBUTE_COMPRESSED = &H800
Private Const FILE_ATTRIBUTE_OFFLINE = &H1000
Private Const FILE_ATTRIBUTE_NOT_CONTENT_INDEXED = &H2000
Private Const FILE_ATTRIBUTE_ENCRYPTED = &H4000

' ﾊﾟｽ文字列 有効長
Private Const PATH_STRING_MAX = 260

' ---------------------------------------------------------------------------
' 型宣言
' ---------------------------------------------------------------------------

' ﾌｧｲﾙﾀｲﾑｽﾀﾝﾌﾟ構造体
Private Type FILETIME
    dwLowDateTime               As Long
    dwHighDateTime              As Long
End Type

' ﾌｧｲﾙ検索ﾃﾞｰﾀ構造体
Private Type WIN32_FIND_DATA
    dwFileAttributes            As Long
    ftCreationTime              As FILETIME
    ftLastAccessTime            As FILETIME
    ftLastWriteTime             As FILETIME
    dwFileSizeHigh              As Long
    dwFileSizeLow               As Long
    dwReserved0                 As Long
    dwReserved1                 As Long
    cFileName(1 To 260)         As Byte
    cAlternateFileName(0 To 14) As Byte
End Type

' Rect構造体
Private Type T_RECT
    dwLeft      As Long
    dwTop       As Long
    dwRight     As Long
    dwBottom    As Long
End Type

' ---------------------------------------------------------------------------
' 関数ﾌﾟﾛﾄﾀｲﾌﾟ
' ---------------------------------------------------------------------------
Private Declare Function FindClose Lib "kernel32" (ByVal hFindFile As Long) As Long
Private Declare Function FindFirstFile Lib "kernel32" Alias "FindFirstFileA" (ByVal lpFileName As String, lpFindFileData As WIN32_FIND_DATA) As Long
Private Declare Function FindNextFile Lib "kernel32" Alias "FindNextFileA" (ByVal hFindFile As Long, lpFindFileData As WIN32_FIND_DATA) As Long
Private Declare Function GetDiskFreeSpace Lib "kernel32" Alias "GetDiskFreeSpaceA" (ByVal lpszRootPathName As String, lpSectorsPerCluster As Long, lpBytesPerSector As Long, lpFreeClusters As Long, lpClusters As Long) As Long
Private Declare Function SetFileAttributes Lib "kernel32" Alias "SetFileAttributesA" (ByVal lpFileName As String, dwFileAttributes As Long) As Long
Private Declare Function GetFileAttributes Lib "kernel32" Alias "GetFileAttributesA" (ByVal lpszFileName As String) As Long
Private Declare Function MoveFile Lib "kernel32" Alias "MoveFileA" (ByVal lpszExisting As String, ByVal lpszNew As String) As Long
Private Declare Function GetSystemDirectory Lib "kernel32" Alias "GetSystemDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long
Private Declare Function EnvironmentCheck Lib "Opal" (ByVal dwCode As Long) As Long

' URL転送API定義
Private Declare Function URLDownloadToFile Lib "urlmon" Alias "URLDownloadToFileA" ( _
    ByVal dwCaller As Long, _
    ByVal lpszURL As String, _
    ByVal lpszFileName As String, _
    ByVal dwReserved As Long, _
    ByVal dwCB As Long _
) As Long

' JPG変換API定義
Private Declare Function BmpToJpegConvert Lib "Opal" ( _
    ByVal lpszSrcFile As String, _
    ByVal lpszDestFile As String, _
    ByVal dwCompressionLevel As Long, _
    ByVal dwProgressive As Long _
) As Long

' ZOder移行API定義
Private Declare Function SetWindowPos Lib "user32" ( _
    ByVal hWnd As Long, _
    ByVal hWndInsertAfter As Long, _
    ByVal X As Long, _
    ByVal Y As Long, _
    ByVal cx As Long, _
    ByVal cy As Long, _
    ByVal wFlags As Long _
) As Long

' ﾌｫｱｸﾞﾗﾝﾄﾞｳｲﾝﾄﾞｳ取得
Private Declare Function GetForegroundWindow Lib "user32" ( _
) As Long

' ﾌｫｱｸﾞﾗﾝﾄﾞｳｨﾝﾄﾞｳ設定
Private Declare Function SetForegroundWindow Lib "user32" ( _
    ByVal hWnd As Long _
) As Long

' ｳｨﾝﾄﾞｳのRect構造体を取得
Private Declare Function GetWindowRect Lib "user32" ( _
    ByVal hWnd As Long, _
    lpRect As T_RECT _
) As Long

' ｳｨﾝﾄﾞｳ検索
Private Declare Function FindWindow Lib "user32" Alias "FindWindowA" ( _
    ByVal lpszClassName As String, _
    ByVal lpszWindowCaption As String _
) As Long

' ｱｲｺﾝ化判定
Private Declare Function IsIconic Lib "user32" ( _
    ByVal hWnd As Long _
) As Long

' ｳｨﾝﾄﾞｳ復元
Private Declare Function OpenIcon Lib "user32" ( _
    ByVal hWnd As Long _
) As Long

' ｳｨﾝﾄﾞｳ表示
Private Declare Function ShowWindow Lib "user32" ( _
    ByVal dwWnd As Long, _
    ByVal dwCmdShow As Long _
) As Long

' ﾌﾟﾛｾｽのｶﾚﾝﾄﾃﾞｨﾚｸﾄﾘを取得
Private Declare Function GetCurrentDirectory Lib "kernel32" Alias "GetCurrentDirectoryA" ( _
    ByVal dwcchCurDir As Long, _
    ByVal lpszCurDir As String _
) As Long

' ﾌﾟﾛｾｽのｶﾚﾝﾄﾃﾞｨﾚｸﾄﾘを設定
Private Declare Function SetCurrentDirectory Lib "kernel32" Alias "SetCurrentDirectoryA" ( _
    ByVal lpszCurDir As String _
) As Long

' ﾛﾝｸﾞﾊﾟｽの取得(相対→絶対への変換に使用)
Private Declare Function GetFullPathName Lib "kernel32" Alias "GetFullPathNameA" ( _
    ByVal lpszFile As String, _
    ByVal dwcchPath As Long, _
    ByVal lpszPath As String, _
    ByVal ppszFilePart As String _
) As Long

' ﾎﾞﾘｭｰﾑ情報取得
Private Declare Function GetVolumeInformation Lib "kernel32" Alias "GetVolumeInformationA" ( _
    ByVal lpszRootPathName As String, _
    ByVal lpszVolumeNameBuffer As String, _
    ByVal dwVolumeNameSize As Long, _
    ByRef lpdwVolumeSerialNumber As Long, _
    ByRef lpdwMaximumComponentLength As Long, _
    ByRef lpdwFileSystemFlags As Long, _
    ByVal lpszFileSystemNameBuffer As String, _
    ByVal dwFileSystemNameSize As Long _
) As Long

' ﾄﾞﾗｲﾌﾞﾀｲﾌﾟ取得
Private Declare Function GetDriveType Lib "kernel32" Alias "GetDriveTypeA" ( _
    ByVal lpszRootPathName As String _
) As Long

' CreateMutex 関数
Private Declare Function CreateMutex Lib "kernel32" Alias "CreateMutexA" ( _
    ByRef lpdwMutexAttributes As Long, _
    ByVal dwInitialOwner As Long, _
    ByVal lpszName As String _
) As Long

' CloseHandle 関数
Private Declare Function CloseHandle Lib "kernel32" ( _
    ByVal dwHndlObject As Long _
) As Long

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：EncodeInetAddrByStr
' 機  能："127.0.0.1" のような文字列をLong値に変換する
' 引  数：String : IPｱﾄﾞﾚｽ文字
' 戻り値：Long : IPｱﾄﾞﾚｽ文字をLongに換算した値
' 備  考："a.b.c.d" → 全て16進化 → aa.bb.cc.dd → 0xaabbccdd と考える
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function EncodeInetAddrByStr(ByVal strIpAdrs As String, ByRef lngRet As Long) As Boolean
    Dim blnRet  As Boolean
    Dim lngAns  As Long
    Dim strVal  As String
    Dim pLine   As New StringListClass
    
    blnRet = False
    
    lngAns& = CheckInetAddrStr(strIpAdrs$)
    If lngAns& <> 0& Then
        ' 不正文字
        GoTo ExitFunc
    End If
    
    pLine.Delimiter$ = "."
    pLine.CommaText$ = strIpAdrs$
    If pLine.Count& < 4& Then
        ' 記述不正
        GoTo ExitFunc
    End If
    
    strVal$ = vbNullString$
    Do While (0& < pLine.Count&)
        lngAns& = CLngDef&(pLine.Strings$(0&), -1)
        If lngAns& < 0& Or 255& < lngAns& Then
            ' 不正ｱﾄﾞﾚｽ
            GoTo ExitFunc
        End If
        strVal$ = strVal$ & Right("00" & Trim(Hex(lngAns&)), 2)
        
        Call pLine.Delete(0&)
    Loop
    
    lngRet& = CLngDef("&H" & strVal$)
    
    blnRet = True
    
ExitFunc:
    EncodeInetAddrByStr = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：EraseArray
' 機  能：配列かどうか疑わしい変数を消去する
' 引  数：Variant : 配列(かどうか不明な物)をﾊﾞﾘｱﾝﾄ渡しで渡す
' 戻り値：なし
' 備  考：疑わしい変数の消去でｴﾗｰが生じるのを防ぐために
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub EraseArray(vntRef As Variant)

    On Error Resume Next
    
    Erase vntRef
    
    On Error GoTo 0
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetStrEncrypt
' 機  能：引数の文字を暗号化する
' 引  数：String : 文字列
' 戻り値：String : 暗号化された文字列
' 備  考：入力された文字列の長さで暗号鍵はﾀﾞｲﾅｯﾐｯｸに変化します
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetStrEncrypt(ByVal strText As String) As String
    Dim lngAns  As Long
    Dim lngLen  As Long
    Dim bytKey  As Byte
    Dim strAns  As String
    Dim strRet  As String
    
    strRet$ = vbNullString$
    
    lngLen& = Len(strText$)
    
    If 0& < lngLen& Then
        bytKey = CByte(((lngLen& Mod 10) + 1))
        lngAns& = Me.StringCrypt(True, strText$, strAns$, bytKey)
        If lngAns& = 0& Then
            If lngLen& = Len(strAns$) Then
                strRet$ = strAns$
            End If
        End If
    End If
        
    GetStrEncrypt$ = strRet$
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetStrDecrypt
' 機  能：引数の文字を復号化する
' 引  数：String : 暗号化された文字
' 戻り値：String : 復号化された文字列
' 備  考：入力された文字列の長さで暗号鍵はﾀﾞｲﾅｯﾐｯｸに変化します
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetStrDecrypt(ByVal strText As String) As String
    Dim lngAns  As Long
    Dim lngLen  As Long
    Dim bytKey  As Byte
    Dim strAns  As String
    Dim strRet  As String
    
    strRet$ = vbNullString$
    
    lngLen& = Len(strText$)
    
    If 0& < lngLen& Then
        bytKey = CByte(((lngLen& Mod 10) + 1))
        lngAns& = Me.StringCrypt(False, strText$, strAns$, bytKey)
        If lngAns& = 0& Then
            If lngLen& = Len(strAns$) Then
                strRet$ = strAns$
            End If
        End If
    End If
        
    GetStrDecrypt$ = strRet$
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetSystemTime
' 機  能：引数のDate型の値をﾌﾙﾌｫｰﾏｯﾄの日付時刻値の文字へ変換する
' 引  数：Date : 日付時刻値
' 戻り値：String : 'YYYY/MM/DD HH:NN:SS.ZZZ' の文字列
' 備  考：ｵﾌﾟｼｮﾝ指定を省略した場合、ﾐﾘ秒部分は生成しない
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetSystemTime(ByVal dtmVal As Date, Optional ByVal blnMSec As Boolean = False) As String
    Dim strRet      As String
    Dim sngTime     As Single
    Dim lngHoure    As Long
    Dim lngMinute   As Long
    Dim lngSecond   As Long
    Dim lngMSecond  As Long
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    sngTime = Timer
    
    lngHoure& = Int(sngTime \ 3600!)
    
    lngMinute& = Int((sngTime - CSng(lngHoure& * 3600!)) \ 60!)
    If lngMinute& < 0& Then lngMinute& = 0&
    
    lngSecond& = Int(sngTime - CSng(lngHoure& * 3600!) - CSng(lngMinute * 60!))
    If lngSecond& < 0& Then lngSecond& = 0&
    
    strRet$ = Format$(dtmVal, "yyyy/mm/dd ") & _
              Format$(lngHoure&, "00:") & _
              Format$(lngMinute&, "00:") & _
              Format$(lngSecond&, "00")
             
    If blnMSec Then
        lngMSecond& = Int((sngTime - CSng(lngHoure& * 3600!) - CSng(lngMinute& * 60!) - lngSecond&) * 100&)
        If lngMSecond& < 0& Then lngMSecond& = 0&
        
        strRet$ = strRet$ & "." & Format$(lngMSecond&, "000")
    End If

ExitFunc:
    On Error GoTo 0
    GetSystemTime$ = strRet$
Exit Function
    
ErrFunc:
    strRet$ = vbNullString$
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetTreeFileList
' 機　能：指定ﾌｫﾙﾀﾞ下の全てのﾌｫﾙﾀﾞ内の指定ﾜｲﾙﾄﾞｶｰﾄﾞに一致するﾌｧｲﾙ名を取得
' 引　数：String     : 対象ﾌｫﾙﾀﾞ
'         String     : ﾌｧｲﾙﾜｲﾙﾄﾞｶｰﾄﾞ (省略時は "*.*" となる)
'         StringList : ﾌｧｲﾙ名格納ﾘｽﾄ (ﾌﾙﾊﾟｽで格納される)
' 戻り値：Boolean : 良否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetTreeFileList(strTargetPath As String, strTargetFile As String, lstRetList As StringListClass) As Boolean
    Dim blnRet      As Boolean
    Dim blnAns      As Boolean
    Dim lngLp       As Long
    Dim lngHandle   As Long
    Dim strPath     As String
    Dim strTarget   As String
    Dim strFindName As String
    Dim udtFindData As WIN32_FIND_DATA
    Dim pList       As New StringListClass
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    blnRet = False
    
    If (lstRetList Is Nothing) Then
        GoTo ExitFunc
    End If
    
    If Right(strTargetPath$, 1) <> "\" Then
        strPath$ = strTargetPath$
        strTarget$ = strTargetPath$ & "\" & strTargetFile$
    Else
        strPath$ = Left(strTargetPath$, Len(strTargetPath$) - 1)
        strTarget$ = strTargetPath$ & strTargetFile$
    End If

    ' 該当ﾌｫﾙﾀﾞなし
    If Trim(Dir(strPath$, vbDirectory)) = vbNullString$ Then
        GoTo ExitFunc
    End If

    ' この階層のﾌｧｲﾙ名を全て列挙
    lngLp& = 0&
    blnAns = Me.FileNameListUp(strTarget$, pList)
    If blnAns Then
        Do While (lngLp& < pList.Count&)
            Call lstRetList.Add(strPath$ & "\" & pList.Strings$(lngLp&))
            lngLp& = lngLp& + 1&
        Loop
    End If
    
    ' この階層の配下の全てのﾌｫﾙﾀﾞを列挙
    Call pList.Clear
    lngHandle& = FindFirstFile(strPath$ & "\*.*", udtFindData)
    If lngHandle& <> INVALID_HANDLE_VALUE Then
        Do
            strFindName$ = StrConv(udtFindData.cFileName, vbUnicode)
            If (udtFindData.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY) = FILE_ATTRIBUTE_DIRECTORY Then
                strFindName$ = Left(strFindName$, InStr(strFindName$, vbNullChar) - 1)
                If strFindName$ <> "." And strFindName$ <> ".." Then
                    Call pList.Add(strFindName$)
                End If
            End If
        Loop While FindNextFile(lngHandle&, udtFindData)
    End If
    FindClose lngHandle&
    
    ' 列挙できたﾌｫﾙﾀﾞ毎のﾌｧｲﾙを列挙
    lngLp& = 0&
    Do While (lngLp& < pList.Count&)
        strTarget$ = strPath$ & "\" & pList.Strings$(lngLp&)
        blnAns = Me.GetTreeFileList(strTarget$, strTargetFile$, lstRetList)
        If Not blnAns Then
            Exit Do
        End If
        lngLp& = lngLp& + 1&
    Loop
    
    blnRet = True

ExitFunc:
    On Error GoTo 0
    GetTreeFileList = blnRet
Exit Function

ErrFunc:
    blnRet = False
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetTreeFolderList
' 機　能：指定ﾌｫﾙﾀﾞ下の全てのﾌｫﾙﾀﾞの配下のﾌｫﾙﾀﾞ名を全て取得
' 引　数：String     : 対象ﾌｫﾙﾀﾞ
'         StringList : ﾌｫﾙﾀﾞ名格納ﾘｽﾄ (ﾌﾙﾊﾟｽで格納される)
' 戻り値：Boolean : 良否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetTreeFolderList(strTargetPath As String, lstRetList As StringListClass) As Boolean
    Dim blnRet      As Boolean
    Dim blnAns      As Boolean
    Dim lngLp       As Long
    Dim lngHandle   As Long
    Dim strPath     As String
    Dim strTarget   As String
    Dim strFindName As String
    Dim udtFindData As WIN32_FIND_DATA
    Dim pList       As New StringListClass
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    blnRet = False
    
    If (lstRetList Is Nothing) Then
        GoTo ExitFunc
    End If
    
    If Right(strTargetPath$, 1) <> "\" Then
        strPath$ = strTargetPath$
    Else
        strPath$ = Left(strTargetPath$, Len(strTargetPath$) - 1)
    End If

    ' 該当ﾌｫﾙﾀﾞなし
    If Trim(Dir(strPath$, vbDirectory)) = vbNullString$ Then
        GoTo ExitFunc
    End If

    ' この階層の配下の全てのﾌｫﾙﾀﾞを列挙
    Call pList.Clear
    lngHandle& = FindFirstFile(strPath$ & "\*.*", udtFindData)
    If lngHandle& <> INVALID_HANDLE_VALUE Then
        Do
            strFindName$ = StrConv(udtFindData.cFileName, vbUnicode)
            If (udtFindData.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY) = FILE_ATTRIBUTE_DIRECTORY Then
                strFindName$ = Left(strFindName$, InStr(strFindName$, vbNullChar) - 1)
                If strFindName$ <> "." And strFindName$ <> ".." Then
                    Call pList.Add(strFindName$)
                    Call lstRetList.Add(strPath & "\" & strFindName$)
                End If
            End If
        Loop While FindNextFile(lngHandle&, udtFindData)
    End If
    FindClose lngHandle&
    
    ' 列挙できたﾌｫﾙﾀﾞ毎のﾌｫﾙﾀﾞを列挙
    lngLp& = 0&
    Do While (lngLp& < pList.Count&)
        strTarget$ = strPath$ & "\" & pList.Strings$(lngLp&)
        blnAns = Me.GetTreeFolderList(strTarget$, lstRetList)
        If Not blnAns Then
            Exit Do
        End If
        lngLp& = lngLp& + 1&
    Loop
    
    blnRet = True

ExitFunc:
    On Error GoTo 0
    GetTreeFolderList = blnRet
Exit Function

ErrFunc:
    blnRet = False
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：InStrCross
' 機  能：InStr機能追加版
' 引  数：String  : 比較対象文字1
'         String  : 比較対象文字2
' 戻り値：Long : 0:一致無し  0以外:比較対象文字1と2の各桁で互いのどこかに同じ文字がある
' 備  考：検索は常に vbTextCompareﾓｰﾄﾞで行われる
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function InStrCross(ByVal strArg1 As String, ByVal strArg2 As String) As Long
    Dim lngRet  As Long
    Dim lngPos1 As Long
    Dim lngPos2 As Long
    Dim strCh   As String
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet& = -1&
    
    lngPos1& = 0&
    Do While (lngPos1& < Len(strArg1$))
        strCh$ = Mid(strArg1$, (lngPos1& + 1&), 1)
        lngPos2& = InStr(1, strArg2$, strCh$, vbTextCompare)
        If 0& < lngPos2& Then
            lngRet& = lngPos2&
            GoTo ExitFunc
        End If
        lngPos1& = lngPos1& + 1&
    Loop
    
    lngRet& = 0&

ExitFunc:
    On Error GoTo 0
    InStrCross& = lngRet&
Exit Function

ErrFunc:
    lngRet& = Err.Number
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：InStrEx
' 機  能：InStr機能追加版
' 引  数：Long    : 検索開始文字位置(逆方向時、0なら最右から検索する)
'         String  : 検索対象文字
'         String  : 検索文字
'         Boolean : 逆方向検索ｵﾌﾟｼｮﾝ  False:左から検索  True:右から検索
' 戻り値：Long : 検索対象文字の中に見つかった検索文字の先頭の位置、見つからない時は0
' 備  考：検索は常に vbTextCompareﾓｰﾄﾞで行われる
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function InStrEx(ByVal StartPos As Long, _
                        ByVal TargetStr As String, _
                        ByVal SearchStr As String, _
                        Optional ByVal blnReverse As Boolean = False) As Long
    Dim lngRet  As Long
    Dim lngPos  As Long
    Dim strWork As String
    
    lngRet& = 0&
    
    If Len(SearchStr$) < 1 Then
        GoTo ExitFunc
    End If
    
    If Not blnReverse Then
        If StartPos& = 0& Then
            lngPos& = 1&
        Else
            lngPos& = StartPos&
        End If
        lngRet& = InStr(lngPos&, TargetStr$, SearchStr$, vbTextCompare)
    Else
        If StartPos& <> 0& Then
            lngPos& = StartPos&
        Else
            lngPos& = Len(TargetStr$)
        End If
        Do While (0& < lngPos&)
            strWork$ = Mid(TargetStr$, lngPos&, Len(SearchStr$))
            If Len(strWork$) = Len(SearchStr$) And strWork$ = SearchStr$ Then
                lngRet& = lngPos&
                Exit Do
            End If
            lngPos& = lngPos& - 1&
        Loop
    End If
    
ExitFunc:
    InStrEx& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CheckArray
' 機  能：配列に対する添字指定が有効か確認する
' 引  数：Variant : 配列(かどうか不明な物)をﾊﾞﾘｱﾝﾄ渡しで渡す
' 戻り値：Boolean : 添字が有効な配列か否か True:有効  False:有効な添字がない
' 備  考：IsArrayの返す配列か否かという機能に加えて添字が有効かどうかを確認する
'         例えばｻｲｽﾞが初期化されてない動的配列の場合はFalseを返す
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CheckArray(vntRef As Variant) As Boolean
    Dim blnRet  As Boolean
    Dim lngLw   As Long
    Dim lngHi   As Long
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    blnRet = False
    
    If IsArray(vntRef) Then
        lngLw& = LBound(vntRef)
        lngHi& = UBound(vntRef)
        If lngLw& <= lngHi& Then
            blnRet = True
        End If
    End If
    
ExitFunc:
    On Error GoTo 0
    CheckArray = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：StringCrypt
' 機  能：文字列の復号化を行う
' 引  数：Boolean: 方向ﾌﾗｸﾞ (True:復号化  False:暗号化)
'         String : 入力文字
'         String : 出力文字格納変数
'         Byte   : 鍵値(ｵﾌﾟｼｮﾝ、0～10の範囲で指定)
' 戻り値：Long : 結果  0:成功 n:ｴﾗｰ
' 備  考：結果が成功でも正しく暗号復号の処理ができたという事ではない。
'         この成功は「処理に例外が無かった」事を示すだけである。
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function StringCrypt(ByVal blnCrypt As Boolean, ByVal strIn As String, ByRef strOut As String, Optional ByVal bytKey As Byte = 1) As Long
    Dim lngRet      As Long
    Dim lngLen      As Long
    Dim lngPos      As Long
    Dim intCompCode As Integer
    Dim intShift    As Integer
    Dim intNewChar  As Integer
    Dim intMask     As Integer
    Dim intCharCode As Integer
    Dim strChar     As String
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet& = -1&
    
    If 0 < Me.ExistJapanCode(strIn$) Then
        ' 日本語不可
        GoTo ExitFunc
    End If
    
    If bytKey < 0 Or 10 < bytKey Then
        ' 鍵 範囲不正
        GoTo ExitFunc
    End If
    
    strOut$ = vbNullString$
    
    lngPos& = 1&
    lngLen& = Len(strIn$)
    Do While (lngPos& <= lngLen&)
    
        strChar$ = Mid(strIn$, lngPos&, 1)
        intCharCode% = Asc(strChar$)
        
        intMask% = (10 - bytKey)
        
        If (blnCrypt And ((lngPos& Mod 2) = 0)) Or (Not blnCrypt And ((lngPos& Mod 2) <> 0)) Then
            intShift% = (bytKey * -1)
        Else
            intShift% = bytKey
        End If
    
        If blnCrypt Then
            intNewChar% = (intCharCode% + intShift%)
            intCompCode% = (intNewChar% Xor intMask%)
        Else
            intNewChar% = (intCharCode% Xor intMask%)
            intCompCode% = (intNewChar% + intShift%)
        End If
        strOut$ = strOut$ & Chr$(intCompCode%)
        
        lngPos& = lngPos& + 1&
    Loop
    
    lngRet& = 0&
    
ExitFunc:
    On Error GoTo 0
    StringCrypt& = lngRet&
Exit Function

ErrFunc:
    lngRet& = Err.Number
GoTo ExitFunc
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SwapAllOrderPermute
' 関  数：引数のﾘｽﾄの要素を全ての順序ﾊﾟﾀｰﾝで並べ替えたﾘｽﾄを生成する
' 引  数：StringListClass : 入力ﾘｽﾄ
'         StringListClass : 出力ﾘｽﾄ(複合化ﾘｽﾄ)
' 戻り値：Long : 結果 (0:正常)
' 備　考：この関数は単なる順序並べ替えではなく、例えば "1,2,3" を入力した場合、
'         "1,2,3" "2,1,3" "2,3,1" "3,2,1" "3,1,2" "1,3,2" のようにﾘｽﾄを生成
'         求められる解のﾘｽﾄ数は Ax(A-1) の式で「A」に元の要素数を当てはめる
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SwapAllOrderPermute(pSrcList As StringListClass, pDestList As StringListClass) As Long
    Dim lngRet  As Long
    Dim lngLp1  As Long
    Dim lngLp2  As Long
    Dim strVal  As String
    Dim pList   As New StringListClass
    Dim pRet    As New StringListClass
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet& = -1&
    
    Call pRet.Clear
    
    If pSrcList.Count& < 1& Then
        lngRet& = 0&
        GoTo ExitFunc
    End If
    
    Call pList.CopyFrom(pSrcList)
        
    lngLp1& = 0&
    Do While (lngLp1& < pList.Count&)
    
        lngLp2& = 0&
        Do While (lngLp2& < (pList.Count& - 1))
            
            strVal$ = pList.Strings$(lngLp2&)
            pList.Strings$(lngLp2&) = pList.Strings$(lngLp2& + 1&)
            pList.Strings$(lngLp2& + 1&) = strVal$
            Call pRet.Add(pList.CommaText$)
            
            lngLp2& = lngLp2& + 1&
        Loop
        
        lngLp1& = lngLp1& + 1&
    Loop
            
    Call pDestList.CopyFrom(pRet)
    
    lngRet& = 0&
    
ExitFunc:
    On Error GoTo 0
    SwapAllOrderPermute& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：BmpFileToJpegFile
' 関  数：ﾋﾞｯﾄﾏｯﾌﾟﾌｧｲﾙをJPEGﾌｧｲﾙへ変換する
' 引  数：String : 入力ﾌｧｲﾙ
'         String : 出力ﾌｧｲﾙ
' 戻り値：Long : 結果 (0:正常)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function BmpFileToJpegFile(strSrcFile As String, _
                                  strDestFile As String, _
                                  Optional CompressionLevel As Long = 90, _
                                  Optional ProgressiveMode As Long = 1) As Long
    Dim lngRet      As Long
    
    Call Err.Clear
    On Error Resume Next
    
    If Not Me.ExistFile(strSrcFile$) Then
        lngRet& = 53& ' ﾌｧｲﾙが見つからないｴﾗｰ模擬
        GoTo ExitFunc
    End If
    
    lngRet& = BmpToJpegConvert(strSrcFile$, strDestFile$, CompressionLevel&, ProgressiveMode&)

ExitFunc:
    If Err.Number <> 0 Then
        lngRet& = Err.Number
    End If
    BmpFileToJpegFile& = lngRet&
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ByteArrayFromStr
' 機　能：文字列をﾊﾞｲﾄ配列化
' 引　数：String : 文字列
'         Byte   : ﾊﾞｲﾄ配列(関数側でRedimします)
' 戻り値：Long : 0ﾍﾞｰｽの添字数
' 備　考："A" = 1、"Ａ" = 2、"ｱ" = 1、"ア" = 2 のｻｲｽﾞで配列化される
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ByteArrayFromStr(ByVal strData As String, ByRef bytArray() As Byte) As Long
    Dim lngRet      As Long
    Dim lngPos      As Long
    Dim lngByte     As Long
    Dim strChr      As String
    Dim lngChr      As Long

    lngRet& = ByteLen(strData$)
    
    If 0& < lngRet& Then
    
        Erase bytArray
        
        ReDim bytArray(0 To (lngRet& - 1&))
        
        lngPos& = 0&
        lngByte& = 0&
        
        Do Until Len(strData$) <= lngPos& Or lngRet& <= lngByte&
        
            lngPos& = lngPos& + 1&
            strChr$ = Mid(strData$, lngPos&, 1)
            lngChr& = CLng(Asc(strChr$))
            
            Select Case lngChr&
                Case 0 To &HFF
                    bytArray(lngByte&) = CByte(lngChr&)
                    lngByte& = lngByte& + 1&
                    
                Case Else
                    bytArray(lngByte&) = CByte("&H" & Mid(Right("0000" & Trim(Hex(lngChr&)), 4), 1, 2))
                    lngByte& = lngByte& + 1&
                    If lngByte& < lngRet& Then
                        bytArray(lngByte&) = CByte("&H" & Mid(Right("0000" & Trim(Hex(lngChr&)), 4), 3, 2))
                        lngByte& = lngByte& + 1&
                    End If
                    
            End Select
        
        Loop
        
    End If
    
    ByteArrayFromStr& = lngRet&
    
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ByteArrayToStr
' 機　能：JISﾊﾞｲﾄ配列による文字列の生成
' 引　数：Byte    : ﾊﾞｲﾄ配列
'         Integer : ｵﾌﾟｼｮﾝの添字数、省略時は自動
'         Boolean : ｵﾌﾟｼｮﾝの変換ﾓｰﾄﾞ、省略時はFalse(制御ｺｰﾄﾞを除去)
' 戻り値：String : 生成文字列
' 備　考：0x41 = "A"、0x82+0xA0 = "あ" など配列を連続した文字列と見なす
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ByteArrayToStr(bytArray() As Byte, Optional intCount As Integer = 0, Optional blnMode As Boolean = False) As String
    Dim intLw   As Integer
    Dim intHi   As Integer
    Dim lngCode As Long
    Dim strRet  As String
    
    Err.Clear
    On Error GoTo ErrExit
    
    strRet$ = vbNullString$
    
    intLw% = LBound(bytArray)
    If intCount% = 0 Then
        intHi% = UBound(bytArray)
    Else
        intHi% = (intLw% + intCount%) - 1
    End If
    
    Do Until (intHi% < intLw%)
    
        Select Case bytArray(intLw%)
        
            Case &H0 To &H1F
                If Not blnMode Then
                    ' 1ﾊﾞｲﾄ目が制御ｺｰﾄﾞの場合、なにもしない
                    lngCode& = 0&
                Else
                    lngCode& = bytArray(intLw%)
                End If
                
            Case &H20 To &H7E
                ' 通常のAsciiｺｰﾄﾞ範囲
                lngCode& = bytArray(intLw%)
                
            Case &H7F
                ' DELｺｰﾄﾞ
                If Not blnMode Then
                    lngCode& = 0&
                Else
                    lngCode& = bytArray(intLw%)
                End If
                
            Case &H80 To &H9F
                ' 2ﾊﾞｲﾄｺｰﾄﾞの先頭ﾊﾞｲﾄ
                lngCode& = CLng("&H" & Right("00" & Trim(Hex(bytArray(intLw%))), 2) & _
                                      Right("00" & Trim(Hex(bytArray(intLw% + 1))), 2))
                intLw% = intLw% + 1
                
            Case &HA0
                ' 保留ｺｰﾄﾞ
                If Not blnMode Then
                    lngCode& = 0&
                Else
                    lngCode& = bytArray(intLw%)
                End If
                
            Case &HA1 To &HDF
                ' 半角ｶﾀｶﾅｺｰﾄﾞ
                If Not blnMode Then
                    lngCode& = bytArray(intLw%)
                Else
                    lngCode& = bytArray(intLw%)
                End If
                
            Case &HE0 To &HFE
                ' 使われていない
                If Not blnMode Then
                    lngCode& = 0&
                Else
                    lngCode& = bytArray(intLw%)
                End If
            
            Case &HFF
                ' 保留ｺｰﾄﾞ
                If Not blnMode Then
                    lngCode& = 0&
                Else
                    lngCode& = bytArray(intLw%)
                End If
                
        End Select
        
        If Not blnMode Then
            If lngCode& <> 0& Then
                strRet$ = strRet$ & Chr(lngCode&)
            End If
        Else
            strRet$ = strRet$ & Chr(lngCode&)
        End If
        
        intLw% = intLw% + 1
    Loop
    
ErrExit:
    ByteArrayToStr$ = strRet$
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CBoolDef
' 機　能：CBool()のﾃﾞﾌｫﾙﾄ値付き版
' 引　数：String  : 数字
' 戻り値：Boolean : 数値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CBoolDef(ByVal SrcData As String, Optional DefVal As Boolean = False) As Boolean
    Dim Ret As Boolean
    
    Err = 0: On Error GoTo ErrEnd
    
    Ret = DefVal
    Ret = CBool(UCase(Trim$(SrcData$)))
    
ErrEnd:
    CBoolDef = Ret
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ByteLen
' 機　能：文字列の正規ﾊﾞｲﾄ数を取得
' 引　数：String : 文字列
' 戻り値：Long : ﾊﾞｲﾄ数
' 備　考："A" = 1、"Ａ" = 2、"ｱ" = 1、"ア" = 2
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ByteLen(ByVal strData As String) As Long
    Dim lngRet      As Long
    Dim lngPos      As Long
    Dim lngChr      As Long
    Dim strChr      As String

    lngRet& = 0&
    lngPos& = 0&
    
    Do Until (Len(strData$) <= lngPos&)
    
        lngPos& = lngPos& + 1&
        strChr$ = Mid(strData$, lngPos&, 1)
        lngChr& = CLng(Asc(strChr$))
        
        Select Case lngChr
            Case 0 To &HFF:     lngRet& = lngRet& + 1
            Case Else:          lngRet& = lngRet& + 2
        End Select
    
    Loop
    
    ByteLen& = lngRet&
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CDateDef
' 機　能：CDate()のﾃﾞﾌｫﾙﾄ値付き版
' 引　数：String  : 日付時刻文字
' 戻り値：Date : 日時
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CDateDef(ByVal strDateTime As String, Optional ByVal dtmDateTime As Date = 0) As Date
    Dim dtmRet  As Date
   
    Err.Clear
    On Error GoTo ExitFunc
    
    dtmRet = dtmDateTime
    dtmRet = CDate(strDateTime)
    
ExitFunc:
    CDateDef = dtmRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CDblDef
' 機　能：CDbl()のﾃﾞﾌｫﾙﾄ値付き版
' 引　数：String : 倍精度実数文字
' 戻り値：Double : 値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CDblDef(ByVal SrcData As String, Optional DefVal As Double = 0) As Double
    Dim Ret As Double
    
    Err = 0: On Error GoTo ErrEnd
    
    Ret = DefVal
    Ret = CDbl(SrcData$)
    
ErrEnd:

    CDblDef = Ret
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CDblDefFix
' 機　能：CDbl()のﾃﾞﾌｫﾙﾄ値付き版、四捨五入機能付き
' 引　数：String : 倍精度実数文字
' 戻り値：Double : 値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CDblDefFix(ByVal SrcData As String, Optional DefVal As Double = 0) As Double
    Dim Ret         As Double
    Dim intExist    As Integer
    
    Err = 0: On Error GoTo ErrEnd
    
    Ret = DefVal
    If Trim(SrcData$) <> vbNullString$ Then
        intExist% = InStr(1, SrcData$, ".", vbTextCompare)
    Else
        intExist% = 0
    End If
    
    Ret = CDbl(SrcData$)
    If intExist% <> 0 Then
        Ret = Fix(Ret)
    End If
    
ErrEnd:

    CDblDefFix = Ret
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CByteDef
' 機　能：CByte()のﾃﾞﾌｫﾙﾄ値付き版
' 引　数：String  : 数字
' 戻り値：Integer : 数値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CByteDef(ByVal SrcData As String, Optional DefVal As Byte = 0) As Byte
    Dim Ret As Byte
    
    Err = 0: On Error GoTo ErrEnd
    
    Ret = DefVal
    Ret = CByte(Trim$(SrcData$))
    
ErrEnd:
    CByteDef = Ret
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ChangeFileExtend
' 機　能：譲渡されたﾌｧｲﾙ名の拡張子を指定された拡張子に置換する
' 引　数：String  : ﾌﾙﾊﾟｽ構造のﾌｧｲﾙ名 ( "SampleFile.txt" など )
'         String  : 変更拡張子 ( ".dat" あるいは "dat" という具合 )
'         String  : 受け取り用 ﾌｧｲﾙ名 ( "SampleFile.dat" という具合でﾊﾟｽ構造は入力に依存 )
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ChangeFileExtend(ByVal strFileName As String, ByVal strNewExtend As String, ByRef strRetFileName) As Boolean
    Dim blnRet          As Boolean
    Dim strFilePath     As String
    Dim strFileBody     As String
    Dim strFile         As String
    Dim strDummy        As String
    
    If Not ExtractFilePath(strFileName$, strFilePath$, strFileBody$) Then
        blnRet = False
    Else
        If strFileBody$ = vbNullString$ Then
            blnRet = False
        Else
            If Not ExtractFileExtend(strFileBody$, strFile$, strDummy$) Then
                blnRet = False
            Else
                
                If Left(strNewExtend$, 1) <> "." Then
                    strFile$ = strFile$ & "." & strNewExtend$
                Else
                    strFile$ = strFile$ & strNewExtend$
                End If
                    
                If strFilePath$ <> vbNullString$ Then
                    strFilePath$ = strFilePath$ & "\"
                End If
                
                strRetFileName = strFilePath$ & strFile$
                
                blnRet = True
            End If
        End If
    End If
            
    ChangeFileExtend = blnRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CheckDateTimeString
' 機  能：日付時刻表現文字列の妥当性をﾁｪｯｸ
' 引  数：String : 検査対象
' 戻り値：Integer : 0:正常  n:不正文字
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CheckDateTimeString(ByVal strString As String) As Integer
    Dim intResult   As Integer
    Dim dtmCheck    As Date

    Err = 0: On Error GoTo ErrExit
    
    intResult% = 0
    dtmCheck = CDate(strString$)
    
    intResult% = 1   ' ｴﾗｰが出なければここへ来るでしょう。

ErrExit:
    CheckDateTimeString% = intResult%
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CheckFileNameSingleString
' 機  能：単一のﾌｫﾙﾀﾞ名・ﾌｧｲﾙ名としての妥当性をﾁｪｯｸする
' 引  数：String : 検査対象
' 戻り値：integer : 0:正常  n:その文字が不正
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CheckFileNameSingleString(ByVal strFileNameString As String) As Integer
    Dim blnExist    As Boolean
    Dim intRet      As Integer
    Dim intPos      As Integer
    Dim strChr      As String
    
    intRet% = 0
    intPos% = 1
    blnExist = False
    
    Do Until (Len(strFileNameString$) < intPos%)
    
        strChr$ = Mid(strFileNameString$, intPos%, 1)
        
        If (&H0 <= Asc(strChr$) And Asc(strChr$) <= &H1F) Or _
           (&H22 = Asc(strChr$)) Or _
           (&H7F <= Asc(strChr$) And Asc(strChr$) <= &HA0) Or _
           (&HE0 <= Asc(strChr$) And Asc(strChr$) <= &HFF) Or _
           (0 < InStr(1, "\|*:<>/?", strChr$)) Then
            intRet% = intPos%         ' NTFS仕様で禁止されているｺｰﾄﾞ
            Exit Do
        End If
        
        If strChr$ = "." Then
            If blnExist Then
                intRet% = intPos%     ' 2つ以上のﾋﾟﾘｵﾄﾞ
                Exit Do
            Else
                blnExist = True
            End If
        End If
        
        If intPos% = 1 Then
            If strChr$ = " " Then
                intRet% = intPos%     ' 先頭が空白
                Exit Do
            End If
        End If
        
        If intPos% = Len(strFileNameString$) Then
            If strChr$ = " " Then
                intRet% = intPos%     ' 最後尾が空白
                Exit Do
            End If
        End If
        
        intPos% = intPos% + 1
    Loop
    
    If intRet% = 0 Then
        'VBで予約されている「CON、AUX、COM1、COM2、COM3、COM4、LPT1、LPT2、LPT3、PRN、および NUL、NULL」
        strChr$ = UCase(strFileNameString$) ' 大文字化して安定を図る
        If 4 <= Len(strChr$) Then
            If 0 <= CIntDef(Mid(strChr$, 4), -1) Then
                strChr$ = Left(strChr$, 3)    ' 4文字以上かつ4文字目以降が数値の場合、COMn などと考えられるので検査対象を3文字にする
            End If
        End If
        If strChr$ = "CON" Or _
           strChr$ = "COM" Or _
           strChr$ = "LPT" Or _
           strChr$ = "AUX" Or _
           strChr$ = "PRN" Or _
           strChr$ = "NUL" Then
            intRet% = 1  ' VB特定の禁止ﾄｰｸﾝに文字数及び内容が一致(ちなみにCOL とか一文字違えば引っかからない)
        End If
    End If
    
    CheckFileNameSingleString% = intRet%
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CheckFileNameString
' 機  能：ﾌｧｲﾙ名の妥当性をﾁｪｯｸする(ﾊﾟｽ付き対応)
' 引  数：String  : 検査対象
'         Boolean : ﾄﾞﾗｲﾌﾞﾚﾀｰを含む場合のｵﾌﾟｼｮﾝ
' 戻り値：Integer : 0:正常
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CheckFileNameString(strText As String, Optional ByVal blnDrvExist As Boolean = False) As Integer
    Dim intRet  As Integer
    Dim intPos  As Integer
    Dim lngLp   As Long
    Dim strWork As String
    Dim pToken  As New StringListClass
    
    If 255 < ByteLen(strText$) Then
        intRet% = 255    ' 長すぎ
        GoTo ExitFunc
    End If
    
    strWork$ = strText$
    If blnDrvExist Then
        If InStr(1, strText$, ":", vbTextCompare) = 2 Then
            strWork$ = Left(strText$, 1) & Mid(strText$, 3)
        End If
    End If
        
    'ﾊﾟｽ記号でﾄｰｸﾝ分けして個別にﾁｪｯｸ関数を通す
    pToken.Delimiter$ = "\"
    pToken.CommaText$ = strWork$
        
    lngLp& = 0&
    intPos% = 0
    Do Until pToken.Count& <= lngLp&
        intRet% = CheckFileNameSingleString(pToken.Strings$(lngLp&))
        If intRet% <> 0 Then
            intRet% = intPos% + intRet%        ' ﾄｰｸﾝ単位で禁則に引っかかった
            Exit Do
        End If
        intPos% = intPos% + Len(pToken.Strings$(lngLp&)) + 1
        lngLp& = lngLp& + 1&
    Loop
    
ExitFunc:
    CheckFileNameString% = intRet%
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CheckForeGround
' 機  能：指定ﾌｫｰﾑがﾌｫｱｸﾞﾗｳﾝﾄﾞにあるか検査する
' 引  数：Form : 対象ﾌｫｰﾑ
' 戻り値：Boolean : ﾌｫｱｸﾞﾗﾝﾄﾞ状態有無
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CheckForeGround(frmObj As Form) As Boolean
    Dim blnRet  As Boolean
    Dim lngHW   As Long
    
    blnRet = False
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    If Not (frmObj Is Nothing) Then
        lngHW& = GetTopActiveWindow()
        blnRet = (lngHW& = frmObj.hWnd)
    End If
    
ExitFunc:
    CheckForeGround = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CheckIdeMode
' 機  能：実行環境がIDEかRuntimeか識別する
' 引  数：なし
' 戻り値：Boolean : IDEの場合True
' 備  考：本関数はVB6開発環境下での実行かExeによる実行かを判定するのに用いる
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CheckIdeMode() As Boolean
    Dim blnRet  As Boolean
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    blnRet = True
    
    ' 以下の実行文はIDEでのみ実行される為、
    ' 0で除算のｴﾗｰを発生させる事によりIDEの場合に限りｴﾗｰﾄﾗｯﾌﾟへ飛ばす
    Debug.Print (1 / 0)
    
    blnRet = False
    
ExitFunc:
    On Error GoTo 0
    CheckIdeMode = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CheckInetAddrStr
' 機  能：IPｱﾄﾞﾚｽ文字の妥当性をﾁｪｯｸする
' 引  数：String : 検査対象
' 戻り値：Integer : 0:正常  n:その位置が不正文字
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CheckInetAddrStr(ByVal strIpAddress As String) As Integer
    Dim intRet              As Integer
    Dim intLp               As Integer
    Dim intAsc              As Integer
    Dim intOct              As Integer
    Dim strWork             As String
    Dim strOcted(0 To 3)    As String
    
    strWork$ = Trim(strIpAddress$)
    
    strOcted$(0) = "0"
    strOcted$(1) = "0"
    strOcted$(2) = "0"
    strOcted$(3) = "0"
    
    If strWork$ = vbNullString$ Then
        intRet% = 255    ' ｱﾄﾞﾚｽ文字なし
        GoTo ExitFunc
    
    ElseIf 15 < Len(strWork$) Then
        intRet% = 16     ' 長すぎ
        GoTo ExitFunc
    End If
    
    intRet% = 0
    intOct% = 0
    intLp% = 1
    Do Until (Len(strWork$) < intLp%)
        
        intAsc% = Asc(Mid(strWork$, intLp%, 1))
        
        If (&H0 <= intAsc% And intAsc% <= &H1F) Then
            intRet% = intLp%  ' 使えない文字
            Exit Do
        
        ElseIf (&H20 = intAsc%) Then
            ' 無視
            
        ElseIf (&H2E = intAsc%) Then
            intOct% = intOct% + 1
            If 3 < intOct% Then
                intRet% = intLp%  ' 4個めのﾋﾟﾘｵﾄﾞ発見
                Exit Do
            End If
            
        ElseIf (&H30 <= intAsc% And intAsc% <= &H39) Then
            strOcted(intOct%) = strOcted(intOct%) & Chr(intAsc%)
            
        Else
            intRet% = intLp%  ' 以外の文字は全て不正
        End If
        
        intLp% = intLp% + 1
    Loop
        
    If intRet% = 0 Then
        If intOct% <> 3 Then
            intRet% = Len(strWork$) + 1   ' ﾋﾟﾘｵﾄﾞ区切りの数が不正
            GoTo ExitFunc
        End If
        
        If CIntDef(strOcted$(0), -1) < 0 Or 255 < CIntDef(strOcted$(0), -1) Then
            intRet% = Len(strOcted$(0))   ' ｱﾄﾞﾚｽ文字不正
            GoTo ExitFunc

        ElseIf CIntDef(strOcted$(1), -1) < 0 Or 255 < CIntDef(strOcted$(1), -1) Then
            intRet% = Len(strOcted$(0)) + 1 + Len(strOcted$(1))    ' ｱﾄﾞﾚｽ文字不正
            GoTo ExitFunc
    
        ElseIf CIntDef(strOcted$(2), -1) < 0 Or 255 < CIntDef(strOcted$(2), -1) Then
            intRet% = Len(strOcted$(0)) + 1 + Len(strOcted$(1)) + 1 + Len(strOcted$(2))  ' ｱﾄﾞﾚｽ文字不正
            GoTo ExitFunc
    
        ElseIf CIntDef(strOcted$(3), -1) < 0 Or 255 < CIntDef(strOcted$(3), -1) Then
            intRet% = Len(strOcted$(0)) + 1 + Len(strOcted$(1)) + 1 + Len(strOcted$(2)) + 1 + Len(strOcted$(3))  ' ｱﾄﾞﾚｽ文字不正
            GoTo ExitFunc
        End If
    End If

ExitFunc:
    CheckInetAddrStr% = intRet%
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CheckPostCodeString
' 機　能：引き渡された文字列が郵便番号として妥当か検査する
' 引　数：String  : 対象文字列
' 戻り値：Integer : 結果 0:NG 1:OK
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CheckPostCodeString(ByVal strPostCode As String) As Integer
    Dim intRet      As Integer
    Dim lngByte     As Long
    Dim strWork     As String
    Dim strTarget   As String
    
    intRet% = 0
    
    strWork$ = StrConv(Trim(strPostCode$), vbNarrow)
    
    If strWork$ = vbNullString$ Then
        GoTo FuncExit   ' 郵便番号文字なし
    End If
    
    lngByte& = Me.ByteLen(strWork$)
    
    If lngByte& <> Len(strWork$) Then
        GoTo FuncExit   ' 半角化できない全角文字がまぎれている
    End If
    
    strTarget$ = vbNullString$
    lngByte& = 1&
    Do While (lngByte& <= Len(strWork$))
        If Mid(strWork$, lngByte&, 1) <> "-" Then
            strTarget$ = strTarget$ & Mid(strWork$, lngByte&, 1)
        End If
        lngByte& = lngByte& + 1&
    Loop

    If Len(strTarget$) < 3 Or 7 < Len(strTarget$) Then
        GoTo FuncExit   ' 成立しない郵便番号
    End If
    
    If Me.CheckDegitString(strTarget$) = 0 Then
        GoTo FuncExit   ' 数値以外が混入
    End If

    intRet% = 1
    
FuncExit:
    CheckPostCodeString% = intRet%
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CheckProgressiveString
' 機  能：文字列中に制御ｺｰﾄﾞ類が含まれていないかﾁｪｯｸする
' 引  数：String : 検査対象
' 戻り値：Integer : 0:正常
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CheckProgressiveString(strText As String) As Integer
    Dim intRet  As Integer
    Dim intLp   As Integer
    Dim strChr  As String
    
    intRet% = 0
    For intLp% = 1 To Len(strText$)
    
        strChr$ = Mid(strText$, intLp%, 1)
        
        If InStr(1, "!%&-=\|{};+:*,./?" & Chr$(&H22), strChr$) <> 0 Then
            intRet% = 1  ' ﾌｧｲﾙ名などで使えない可能性あり
            Exit For
        End If
        
        If 0 <= Asc(strChr$) And Asc(strChr$) < &H20 Then
            intRet% = 2  ' 制御ｺｰﾄﾞは論外
            Exit For
        End If
        
    Next intLp%
    
    CheckProgressiveString% = intRet%
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CheckProgressiveString2
' 機  能：文字列中に制御ｺｰﾄﾞ類が含まれていないかﾁｪｯｸする(但し「.」ﾄﾞｯﾄは除く)
' 引  数：String : 検査対象
' 戻り値：Integer : 0:正常
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CheckProgressiveString2(strText As String) As Integer
    Dim intRet  As Integer
    Dim intLp   As Integer
    Dim strChr  As String
    
    intRet% = 0
    For intLp% = 1 To Len(strText$)
    
        strChr$ = Mid(strText$, intLp%, 1)
        
        If InStr(1, "!%&-=\|{};+:*,/?" & Chr$(&H22), strChr$) <> 0 Then
            intRet% = 1  ' ﾌｧｲﾙ名などで使えない可能性あり
            Exit For
        End If
        
        If 0 <= Asc(strChr$) And Asc(strChr$) < &H20 Then
            intRet% = 2  ' 制御ｺｰﾄﾞは論外
            Exit For
        End If
        
    Next intLp%
    
    CheckProgressiveString2% = intRet%
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CIntDef
' 機　能：CInt()のﾃﾞﾌｫﾙﾄ値付き版
' 引　数：String  : 数字
' 戻り値：Integer : 数値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CIntDef(ByVal SrcData As String, Optional DefVal As Integer = 0) As Integer
    Dim Ret     As Integer
    Dim strWork As String
    
    Err = 0: On Error GoTo ErrEnd
    
    Ret% = DefVal%
    ' Rep. 2014/10/01 by Y.Tanabe ***>「エラー発生時に中断」に設定すると、停止するので少し変更する
    'Ret% = CInt(Trim$(SrcData$))
    strWork$ = Trim$(SrcData$)
    If IsNumeric(strWork$) Then
        Ret% = CInt(strWork$)
    End If
    ' <***
    
ErrEnd:
    CIntDef% = Ret%
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CLngDef
' 機　能：CLng()のﾃﾞﾌｫﾙﾄ値付き版
' 引　数：String : 数字
' 戻り値：long   : 数値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CLngDef(ByVal SrcData As String, Optional DefVal As Long = 0) As Long
    Dim Ret     As Long
    Dim strWork As String
    
    Err = 0: On Error GoTo ErrEnd
    
    Ret& = DefVal&
    ' Rep. 2014/10/01 by Y.Tanabe ***>「エラー発生時に中断」に設定すると、必ず停止するので少し変更する
    'Ret& = CLng(Trim$(SrcData$))
    strWork$ = Trim$(SrcData$)
    If IsNumeric(strWork$) Then
        Ret& = CLng(strWork$)
    End If
    ' <***
       
ErrEnd:
    CLngDef& = Ret&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ConvertStrToNarrow
' 機  能：混在文字列の指定ｺｰﾄﾞ範囲の全角文字を半角文字へ変換する
' 引  数：String : 入力文字
'         Long   : 範囲ｺｰﾄﾞ下限値(正の整数)
'         Long   : 範囲ｺｰﾄﾞ上限値(正の整数)
' 戻り値：String : 変換結果
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ConvertStrToNarrow(ByVal TextValue As String, ByVal RangeLo As Long, ByVal RangeHi As Long) As String
    Dim lngCode As Long
    Dim lngPos  As Long
    Dim strRet  As String
    Dim strPos1 As String
    Dim strPos2 As String
    
    strRet$ = vbNullString$
    If RangeLo& < 0& Or RangeHi& < 0& Or RangeHi& < RangeLo& Then
        GoTo FuncExit
    End If
    
    lngPos& = 1&
    Do While (lngPos& <= Len(TextValue$))
        strPos1$ = Mid(TextValue$, lngPos&, 1)
        lngCode& = CLng("&H" & Hex(Asc(strPos1$)))
        If RangeLo& <= lngCode& And lngCode& <= RangeHi& Then
            strPos2$ = StrConv(strPos1$, vbNarrow)
        Else
            strPos2$ = strPos1$
        End If
        strRet$ = strRet$ & strPos2$
        lngPos& = lngPos& + 1&
    Loop
        
FuncExit:
    ConvertStrToNarrow$ = strRet$
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ConvertStrToWide
' 機  能：混在文字列の指定ｺｰﾄﾞ範囲の半角文字を全角文字へ変換する
' 引  数：String : 入力文字
'         Long   : 範囲ｺｰﾄﾞ下限値(正の整数)
'         Long   : 範囲ｺｰﾄﾞ上限値(正の整数)
' 戻り値：String : 変換結果
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ConvertStrToWide(ByVal TextValue As String, ByVal RangeLo As Long, ByVal RangeHi As Long) As String
    Dim strRet  As String
    Dim lngCode As Long
    Dim lngPos  As Long
    Dim strPos1 As String
    Dim strPos2 As String
    
    strRet$ = vbNullString$
    If RangeLo& < 0 Or RangeHi& < 0 Or RangeHi& < RangeLo& Then
        GoTo FuncExit
    End If
    
    lngPos& = 1&
    Do While (lngPos& <= Len(TextValue$))
        strPos1$ = Mid(TextValue$, lngPos&, 1)
        lngCode& = CLng("&H" & Hex(Asc(strPos1$)))
        If RangeLo& <= lngCode& And lngCode& <= RangeHi& Then
            strPos2$ = StrConv(strPos1$, vbWide)
        Else
            strPos2$ = strPos1$
        End If
        strRet$ = strRet$ & strPos2$
        lngPos& = lngPos& + 1
    Loop
        
FuncExit:
    ConvertStrToWide$ = strRet$
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CSngDef
' 機　能：CSng()のﾃﾞﾌｫﾙﾄ値付き版
' 引　数：String : 数字
' 戻り値：Single : 数値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CSngDef(ByVal SrcData As String, Optional DefVal As Single = 0) As Single
    Dim Ret As Single
    
    Err = 0: On Error GoTo ErrEnd
    
    Ret = DefVal
    Ret = CSng(SrcData$)
    
ErrEnd:

    CSngDef = Ret

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：BitGet
' 機  能：ﾋﾞｯﾄ状態取得
' 引  数：Integer:対象値
'         Integer:取得するﾋﾞｯﾄの位置(0ﾍﾞｰｽ)
' 戻り値：Boolean:結果
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function BitGet(intValue As Integer, intBitNum As Integer) As Boolean
    Dim blnRet      As Boolean
    Dim lngSrc      As Long
    Dim lngTest     As Long
    
    Err.Clear
    On Error GoTo FuncErr
    
    blnRet = False
    If intBitNum% <= 15 Then
        lngSrc& = CLng(intValue%)
        lngTest& = (2& ^ CLng(intBitNum%))
        blnRet = ((lngSrc& And lngTest&) = lngTest&)
    End If
    
FuncErr:
    BitGet = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：DateTimeToSerial
' 機  能：2000/01/01 00:00:00を起点とした秒値を取得
' 引  数：Date : ｵﾌﾟｼｮﾝ 特定の日時を指定する場合、日付時刻型で指定する
'                省略した場合は現在時刻を適用
' 戻　値：Long : 結果
' 備  考：2000/01/01 00:00:00を0とした通算秒数を返す
'         2000年以前の日時を指定された場合、ｴﾗｰとして-1を返す
'         例えば 2000/01/01 23:59:59の時点では 86399の値を返す
'         また 2000/01/02 23:59:59の時点では 172799の値を返す(86400+86399)
'         この関数は2066/12/31 23:59:59までLong範囲で計時し、毎秒値を返す
'         2067/01/01 00:00:00の時点で0に戻る
'         但し、うるう年などは考慮せず、1年は12ヶ月*31日(372日)の計算をしている為、
'         実際の物理的経過秒と精密に一致する訳ではない。
'         午前0時を跨るような状況での秒経過測定を連続化された値で保証する為の機能である
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DateTimeToSerial(Optional dtmDateTime As Date = 0) As Long
    Dim lngRet      As Long
    Dim strDate     As String
    Dim lngYear     As Long
    Dim lngMonth    As Long
    Dim lngDay      As Long
    Dim lngHour     As Long
    Dim lngMinute   As Long
    Dim lngSec      As Long
    
    lngRet& = -1&
    
    If dtmDateTime = CDate(0) Then
        dtmDateTime = Now()
    End If
    
    strDate$ = Format(dtmDateTime, "YYYYMMDDHHNNSS")
    
    lngYear& = Me.CLngDef(Mid(strDate$, 1, 4))
    lngMonth& = Me.CLngDef(Mid(strDate$, 5, 2))
    lngDay& = Me.CLngDef(Mid(strDate$, 7, 2))
    lngHour& = Me.CLngDef(Mid(strDate$, 9, 2), -1)
    lngMinute& = Me.CLngDef(Mid(strDate$, 11, 2), -1)
    lngSec& = Me.CLngDef(Mid(strDate$, 13, 2), -1)
    
    If lngYear& < 1& Or _
       lngMonth& < 1& Or _
       lngDay& < 1& Or _
       lngHour& < 0& Or _
       lngMinute& < 0& Or _
       lngSec& < 0& Then
        GoTo ExitFunc   ' 不正な日時
    End If
    
    If lngYear& < 2000& Then
        GoTo ExitFunc   ' 2000年未満
    End If
    
    ' 年は0ｵﾘｼﾞﾝの66年ｻｲｸﾙで計算
    lngYear& = ((lngYear& - 2000&) Mod 66)
    If lngYear& < 0& Or 66& < lngYear& Then
        GoTo ExitFunc   ' 例外(理論的には生じないが、一応ｴﾗｰ対策としておく)
    End If
    
    ' 月と日は経過して初めて加味されるべき(当月と当日は含めないから-1しておく)
    lngMonth& = lngMonth& - 1&
    lngDay& = lngDay& - 1&
    
    ' 年 * 12ヶ月 * 31日 * 24時 * 60分 * 60秒  +  月 * 31日 * 24時 * 60分 * 60秒  +  日 * 24時 * 60分 * 60秒  +  時 * 60分 * 60秒  +  分 * 60秒  +  秒
    lngRet& = (lngYear& * 12& * 31& * 24& * 60& * 60&) + (lngMonth& * 31& * 24& * 60& * 60&) + (lngDay& * 24& * 60& * 60&) + _
              (lngHour& * 60& * 60&) + (lngMinute& * 60&) + lngSec&
    
ExitFunc:
    DateTimeToSerial& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：DeleteFile
' 機　能：指定ﾌｧｲﾙを削除
' 引　数：String  : 対象ﾌｧｲﾙ
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DeleteFile(strTargetFile As String) As Boolean
    Dim blnRet      As Boolean
    Dim objFso      As Object
    Dim lngAttr     As Long

    Call Err.Clear
    On Error GoTo ExitFunc

    blnRet = False
    
    Set objFso = CreateObject("Scripting.FileSystemObject")

    ' 該当ﾌｧｲﾙなし
    If Not ExistFile(strTargetFile$) Then
        GoTo ExitFunc
    End If

    Call objFso.DeleteFile(strTargetFile$, True)
    
    blnRet = True
    
ExitFunc:
    Set objFso = Nothing
    DeleteFile = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：EnvCheck
' 機  能：実行環境ﾁｪｯｸ
' 引  数：Long : ﾁｪｯｸﾓｰﾄﾞ
' 戻り値：Boolean : 実行成否
' 備  考：DLLの環境ﾁｪｯｸ関数を呼び出す
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function EnvCheck(ByVal lngCode As Long) As Boolean
    Dim blnRet      As Boolean
    Dim lngRet      As Long
    
    Call Err.Clear
    On Error GoTo FuncExit
    
    blnRet = False
    lngRet& = EnvironmentCheck(lngCode&)
    If lngRet& = 0 Then
        blnRet = True
    End If

FuncExit:
    EnvCheck = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExistControlCode
' 機  能：文字列中の制御ｺｰﾄﾞの有無を取得
' 引  数：String  : 検査対象
' 戻り値：Integer : 結果 0:なし n:その位置が最も先頭の制御ｺｰﾄﾞ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExistControlCode(strText As String) As Integer
    Dim intRet  As Integer
    Dim intLp   As Integer
    Dim strChr  As String
    
    intRet% = 0
    intLp% = 1
    Do While intLp% <= Len(strText$)
    
        strChr$ = Mid(strText$, intLp%, 1)
        
        If (&H0 <= Asc(strChr$) And Asc(strChr$) <= &H1F) Or _
           (&H7F <= Asc(strChr$) And Asc(strChr$) <= &HA0) Or _
           (&HE0 <= Asc(strChr$) And Asc(strChr$) <= &HFF) Then
            intRet% = intLp%  ' 制御ｺｰﾄﾞの位置記憶
            Exit Do
        End If
        
        intLp% = intLp% + 1
    Loop
    
    ExistControlCode% = intRet%
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExistJapanCode
' 機  能：文字列中の日本語ｺｰﾄﾞの有無を取得
' 引  数：String  : 検査対象
' 戻り値：Integer : 結果 0:なし n:その位置が最も先頭の制御ｺｰﾄﾞ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExistJapanCode(strText As String) As Integer
    Dim intRet  As Integer
    Dim intLp   As Integer
    Dim strChr  As String
    Dim lngChr  As Long
    
    intRet% = 0
    intLp% = 1
    
    Do While intLp% <= Len(strText$)
    
        strChr$ = Mid(strText$, intLp%, 1)
        lngChr& = CLng(Asc(strChr$))
        
        If (&H0 <= lngChr& And lngChr& <= &H7F) Then
            ' 制御ｺｰﾄﾞ・半角英数字記号など(半角ｶﾅは含まれない)
        Else
            intRet% = intLp%  ' 日本語ｺｰﾄﾞ(半角含む)の位置記憶
            Exit Do
        End If
        
        intLp% = intLp% + 1
    Loop
    
    ExistJapanCode% = intRet%
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExpandFileName
' 機  能：相対指定のﾌｧｲﾙ名を絶対表現に変換する
' 引  数：String  : 基準ﾊﾟｽ
'         String  : 相対指定ﾌｧｲﾙ
'         String  : 絶対表現ﾌｧｲﾙ名を格納する文字変数
' 戻り値：Boolean : 結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExpandFileName(strBasisPath As String, strSrcFile As String, strExpandFile As String) As Boolean
    Dim blnRet      As Boolean
    Dim lngAns      As Long
    Dim lngLen      As Long
    Dim strCur      As String
    Dim strSrc      As String
    Dim strDest     As String
    Dim strFile     As String

    blnRet = False
    strCur$ = vbNullString$
    
    ' ﾌﾟﾛｾｽのｶﾚﾝﾄﾃﾞｨﾚｸﾄﾘ取得に必要な長さを取得
    lngLen& = GetCurrentDirectory(0, strCur$)
    If lngLen& = 0 Then
        GoTo ExitFunc   ' 失敗
    End If
    
    ' ﾌﾟﾛｾｽのｶﾚﾝﾄﾃﾞｨﾚｸﾄﾘを取得
    lngLen& = (lngLen& + 1&)
    strCur$ = Space(lngLen&)
    lngAns& = GetCurrentDirectory(lngLen&, strCur$)
    If lngAns& = 0& Then
        GoTo ExitFunc   ' 失敗
    End If
    
    ' ｶﾚﾝﾄﾃﾞｨﾚｸﾄﾘを指定の基準ﾊﾟｽに設定
    lngAns& = SetCurrentDirectory(strBasisPath$)
    If lngAns& = 0 Then
        GoTo ExitFunc   ' 失敗
    End If
    
    ' 展開に必要な長さを取得
    strSrc$ = Trim(strSrcFile$)
    strDest$ = vbNullString$
    strFile$ = vbNullString$
    lngLen& = GetFullPathName(strSrc$, 0, strDest$, strFile$)
    If lngLen& = 0& Then
        GoTo ExitFunc   ' 失敗
    End If
    
    ' 展開
    strDest$ = Space(lngLen&)
    strFile$ = Space(lngLen&)
    lngAns& = GetFullPathName(strSrc$, lngLen&, strDest$, strFile$)
    If lngAns& = 0& Then
        GoTo ExitFunc   ' 失敗
    End If

    ' 結果の長さ分だけ取得
    strExpandFile$ = Replace(strDest$, Chr(0), "", , , vbTextCompare)

    ' ｶﾚﾝﾄﾃﾞｨﾚｸﾄﾘを元に戻す
    lngAns& = SetCurrentDirectory(strCur$)
    If lngAns& = 0& Then
        GoTo ExitFunc   ' 失敗
    End If
    
    blnRet = True
    
ExitFunc:
    ExpandFileName = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExpressionEvaluate
' 機  能：入力された文字列数式を四則演算法則に基づき演算した結果を返す
'
' 解　説：文字列で入力された数式の多重した括弧の展開と乗除加減の四則に基づいた計算を行う。
'         従って「1+2*3」は「7」となり、誤った「6」にはならない。
'         しかし「(1+2)*3」の結果は正しく「6」である。
'         また、括弧の入れ子の深さについてはｽﾀｯｸ消費限界から影響を受けるのみで制限はしていないが
'         「演算子の数×２＋入れ子の深さ」分だけ再帰的呼び出しが生じる。
'         1*2+(3+3) などの場合、演算子数 3 と入れ子の深さ 1 で 7段の呼び出しが生じる
'         括弧の数が不等号など例外時はｴﾗｰを発生させる。
'         結果値は計算により整数にも小数にもなり得る為、倍精度実数型とした。
'
' 演算子：^(べき乗) 3^2=9
'         *(乗算) 3*2=6
'         /(除算) 6/3=2
'         \(商算) 10\3=3
'         %(余算) 10%3=1
'         +(加算) 2+3=5
'         -(減算) 3-2=1
'
' 関数子：式中にsin(n)、cos(n)、tan(n)、sqr(n) を含める事も可能であり大文字小文字は区別しない
'
' 引  数：String : 数式  "(1+2)*3" などの演算子と括弧を用いた数式
' 戻り値：Double : 演算結果
'
' 注　意：本関数は再帰的処理のかなり複雑な構造の部類の物です。
'         値の追跡実行は難解であるため、非常に解読力を必要とします。
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExpressionEvaluate(ByVal strExp As String) As Double

    Const mPrecNone     As Integer = 10
    Const mPrecPower    As Integer = 9
    Const mPrecTimes    As Integer = 8
    Const mPrecDiv      As Integer = 7
    Const mPrecIntDiv   As Integer = 6
    Const mPrecMod      As Integer = 5
    Const mPrecPlus     As Integer = 4

    Dim strWorkExp      As String
    Dim strCh           As String
    Dim strLExp         As String
    Dim strRExp         As String
    Dim intWorkLen      As Integer
    Dim intParentheses  As Integer
    Dim blnMonomial     As Boolean
    Dim blnNextMonomial As Boolean
    Dim intPrecedence   As Integer
    Dim intPrecPos      As Integer
    Dim intPos          As Integer
    Dim strVariable     As String
    Dim lngErr          As Long
    Dim dblRet          As Double
    
    ' 空白除去
    strWorkExp$ = Replace(strExp$, " ", "", , , vbTextCompare)
    
    ' 式の長さを評価
    intWorkLen% = Len(strWorkExp$)
    If intWorkLen% < 1 Then
        dblRet = 0
        GoTo ExitFunc
    End If

    ' 単項式ﾌﾗｸﾞをｾｯﾄ(演算の過程でFalseに戻される場合もある)
    blnMonomial = True
    
    ' 前項式状態を初期化
    intPrecedence% = mPrecNone%

    ' 演算子の抽出と展開
    For intPos% = 1 To intWorkLen%
    
        ' 次回参照用の単項式ﾌﾗｸﾞを初期化
        blnNextMonomial = False

        ' 次ｷｬﾗｸﾀの抽出
        strCh$ = Mid(strWorkExp$, intPos%, 1)

        Select Case strCh$
        
            Case " "
                ' 例外処理させる為に何もせずｽｷｯﾌﾟする
                
                
            Case "("
                ' 括弧のﾈｽﾃｨﾝﾝｸﾞ開始
                intParentheses% = intParentheses% + 1

                ' 次回参照用の単項式ﾌﾗｸﾞをｾｯﾄ
                blnNextMonomial = True
                
            Case ")"
                ' 括弧のﾈｽﾃｨﾝｸﾞ終了
                intParentheses% = intParentheses% - 1

                ' 次回参照用の単項式ﾌﾗｸﾞをﾘｾｯﾄ
                blnNextMonomial = False

                ' 括弧数が不等号 ")" が多い
                If intParentheses% < 0 Then
                    Call Err.Raise(vbObjectError + 1001, _
                                   "Opal_ExpressionEvaluate", _
                                   "閉じ括弧が多すぎる式 '" & strWorkExp & "'")
                    GoTo ExitFunc
                End If
            
            Case Else
                If intParentheses% = 0 Then

                    ' 演算子かどうかﾁｪｯｸ
                    If strCh$ = "^" Or _
                       strCh$ = "*" Or _
                       strCh$ = "/" Or _
                       strCh$ = "\" Or _
                       strCh$ = "%" Or _
                       strCh$ = "+" Or _
                       strCh$ = "-" Then

                        ' 次回参照用の単項式ﾌﾗｸﾞをｾｯﾄ
                        blnNextMonomial = True

                        ' 四則優先度を判定
                        Select Case strCh$
                            
                            Case "^"
                                If mPrecPower% <= intPrecedence% Then
                                    intPrecedence% = mPrecPower%
                                    intPrecPos% = intPos%
                                End If
        
                            Case "*", "/"
                                If mPrecTimes% <= intPrecedence% Then
                                    intPrecedence% = mPrecTimes%
                                    intPrecPos% = intPos%
                                End If
        
                            Case "\"
                                If mPrecIntDiv% <= intPrecedence% Then
                                    intPrecedence% = mPrecIntDiv%
                                    intPrecPos% = intPos%
                                End If
        
                            Case "%"
                                If mPrecMod% <= intPrecedence% Then
                                    intPrecedence% = mPrecMod%
                                    intPrecPos% = intPos%
                                End If
        
                            Case "+", "-"
                                If mPrecPlus% <= intPrecedence% Then
                                    If (Not blnMonomial) Then
                                        intPrecedence% = mPrecPlus%
                                        intPrecPos% = intPos%
                                    End If
                                End If
                        End Select
                    End If
                End If
        End Select

        blnMonomial = blnNextMonomial
    
    Next intPos

    ' 括弧が不等号の場合の例外
    If intParentheses% <> 0 Then
        Call Err.Raise(vbObjectError + 1002, _
                       "Opal_ExpressionEvaluate", _
                       "矛盾した括弧が存在する式 '" & strWorkExp & "'")
        GoTo ExitFunc
    End If

    ' 前項式との接合が演算子の場合(演算子の右辺と左辺で新たな演算ｲﾝｽﾀﾝｽを呼び出す)
    If intPrecedence% < mPrecNone% Then
    
        strLExp$ = Left(strWorkExp$, intPrecPos% - 1)
        strRExp$ = Mid(strWorkExp$, intPrecPos% + 1)
        
        Select Case Mid(strWorkExp$, intPrecPos%, 1)
        
            Case "^"
                dblRet = Me.ExpressionEvaluate(strLExp$) ^ Me.ExpressionEvaluate(strRExp$)
                GoTo ExitFunc
                
            Case "*"
                dblRet = Me.ExpressionEvaluate(strLExp$) * Me.ExpressionEvaluate(strRExp$)
                GoTo ExitFunc
                
            Case "/"
                dblRet = Me.ExpressionEvaluate(strLExp$) / Me.ExpressionEvaluate(strRExp$)
                GoTo ExitFunc
            
            Case "\"
                dblRet = Me.ExpressionEvaluate(strLExp$) \ Me.ExpressionEvaluate(strRExp$)
                GoTo ExitFunc
            
            Case "%"
                dblRet = Me.ExpressionEvaluate(strLExp$) Mod Me.ExpressionEvaluate(strRExp$)
                GoTo ExitFunc
                
            Case "+"
                dblRet = Me.ExpressionEvaluate(strLExp$) + Me.ExpressionEvaluate(strRExp$)
                GoTo ExitFunc
            
            Case "-"
                dblRet = Me.ExpressionEvaluate(strLExp$) - Me.ExpressionEvaluate(strRExp$)
                GoTo ExitFunc
                
        End Select
        
        Call Err.Raise(vbObjectError + 1003, _
                       "Opal_ExpressionEvaluate", _
                       "対応できない演算子が含まれる式 '" & strWorkExp & "'")
        GoTo ExitFunc
        
    End If

    
    ' ※ 重要なｺﾒﾝﾄ ※
    
    ' ここに到達する以前にこの関数から抜けた場合、ｴﾗｰが生じたか 多項式であるため展開が行われたという事である。
    ' (式を展開する為に右辺式と左辺式に分割してそれぞれを次の演算ｲﾝｽﾀﾝｽへ渡して結果を求めた場合に相当する)
    ' 括弧や演算子の多い複雑な式の場合にそうなる。
    
    
    ' ここ以降に処理が進んだ場合、式は単項式である為 値として評価していく
    ' (演算ｲﾝｽﾀﾝｽとして式の一部が上位のExpressionEvaluate関数から引き渡されていた場合がこれに相当する)
    ' 括弧も無いﾘﾃﾗﾙな値のみだとか、関数利用のみのような単純な式（複雑な式の分解された一部の場合も）そうなる。

    ' 「(式)」的な表現
    If Left(strWorkExp$, 1) = "(" And Right(strWorkExp$, 1) = ")" Then
        ' 括弧の除去と式の評価（更に演算ｲﾝｽﾀﾝｽへ送り込む)
        dblRet = Me.ExpressionEvaluate(Mid(strWorkExp$, 2, intWorkLen% - 2))
        GoTo ExitFunc
    End If

    ' 「+式」的な表現
    If Left(strWorkExp$, 1) = "+" Then
        ' 「+」の除去と式の評価（更に演算ｲﾝｽﾀﾝｽへ送り込む)
        dblRet = Me.ExpressionEvaluate(Mid(strWorkExp$, 2))
        GoTo ExitFunc
    End If

    ' 「-式」的な表現
    If Left(strWorkExp$, 1) = "-" Then
        ' 「-」の除去と式の評価（更に演算ｲﾝｽﾀﾝｽへ送り込む)
        dblRet = -Me.ExpressionEvaluate(Mid(strWorkExp$, 2))
        GoTo ExitFunc
    End If

    ' 関数評価
    If 5 < intWorkLen% And Right(strWorkExp$, 1) = ")" Then
    
        intPos% = InStr(1, strWorkExp$, "(", vbTextCompare)

        If 0 < intPos% Then
        
            strLExp$ = LCase(Left(strWorkExp$, intPos% - 1))
            strRExp$ = Mid(strWorkExp$, intPos% + 1, intWorkLen% - intPos% - 1)
            
            Select Case strLExp$
            
                Case "sin"
                    dblRet = Sin(Me.ExpressionEvaluate(strRExp$))
                    GoTo ExitFunc

                Case "cos"
                    dblRet = Cos(Me.ExpressionEvaluate(strRExp$))
                    GoTo ExitFunc
                    
                Case "tan"
                    dblRet = Tan(Me.ExpressionEvaluate(strRExp$))
                    GoTo ExitFunc
                    
                Case "sqr"
                    dblRet = Sqr(Me.ExpressionEvaluate(strRExp$))
                    GoTo ExitFunc

                ' 新たな関数機能を追加するには以下のように書け
                
                ' Case 新たな関数名
                    'dblret = 実処理関数( 引数に Me.ExpressionEvaluate(strRExp) を渡す )
                    ' GoTo ExitFunc
                    
                ' 以上の書き方で式展開された値が関数に渡され、関数の戻値がこの式の評価結果として
                ' 呼び出し側へ返される。（という動作の連鎖で式は全て上位へ評価されていく)
                
                Case Else
                
                    Call Err.Raise(vbObjectError + 1004, _
                                   "Opal_ExpressionEvaluate", _
                                   "対応できない関数子が含まれる式 '" & strWorkExp & "'")
                    GoTo ExitFunc
                    
            End Select
        End If
    End If

    ' ※ 重要なｺﾒﾝﾄ ※
    
    ' ここに到達する以前にこの関数から抜けた場合、ｴﾗｰが生じたか 評価されるべき式である
    ' (値として評価する為に単項式を展開していくﾌﾟﾛｾｽがこれにあたる)
    ' 括弧が除去された状態や演算子の左辺と右辺に分割されたものの１つの状態がこれに相当
    
    
    ' ここ以降に処理が進んだ場合、式は展開が完了し値として評価していく
    ' (最も単純な状態に分解された結果、ここにたどり着く)
    ' 括弧も無いﾘﾃﾗﾙな値のみの場合


' 将来のお楽しみ機能（変数評価！）
'
'    ' 変数値の評価
'    On Error Resume Next
'    strVariable = 変数値の取得機能(strWorkExp)
'    lngErr = Err.Number
'    On Error GoTo 0
'    If lngErr = 0 Then
'        dblRet = CDbl(strVariable)
'        Goto ExitFunc
'    End If
'
    
    ' 単純値の評価 (ﾘﾃﾗﾙに記述された "1.23" なども数値化して式評価する)
    On Error Resume Next
    dblRet = CDbl(strWorkExp$)   ' ここではｴﾗｰによる判定を利用しているので CDblDefは使わない
    lngErr& = Err.Number
    On Error GoTo 0
    If lngErr& <> 0 Then
        Call Err.Raise(lngErr, _
                       "Opal_ExpressionEvaluate", _
                       "内部例外が発生した式 '" & strWorkExp & "'")
        GoTo ExitFunc
    End If

    ' 無事にここまで到達した場合、dblRetが評価結果である
    
ExitFunc:
    ExpressionEvaluate = dblRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetAppVersionStr
' 機  能：ｱﾌﾟﾘｹｰｼｮﾝのﾊﾞｰｼﾞｮﾝを文字列で取得
' 戻り値：String : "1.0.0" の形式でﾒｼﾞｬｰ、ﾏｲﾅｰ、ﾚﾋﾞｼﾞｮﾝを返す
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetAppVersionStr() As String
    Dim strRet  As String
    
    Call Err.Clear
    On Error Resume Next
    
    strRet$ = CStr(App.Major) & "." & CStr(App.Minor) & "." & CStr(App.Revision)
    strRet$ = Replace(strRet$, " ", "", , , vbTextCompare)
    
    On Error GoTo 0
    
    GetAppVersionStr$ = strRet$
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetValueMajor
' 機  能：引数から整数部分のみを抽出
' 引  数：Variant : 入力値(浮動小数点値など指数表現を含む場合も対応)
' 戻り値：Long : 入力値の整数部の値(ｴﾗｰが出た場合、0を返す)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetValueMajor(srcValue As Variant) As Long
    Dim lngRet  As Long
    
    Call Err.Clear
    On Error GoTo ErrExit
    
    lngRet& = 0&
    lngRet& = Fix(srcValue)
    
ErrExit:
    On Error GoTo 0
    GetValueMajor& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：FileDecrypt
' 機  能：ﾌｧｲﾙの非暗号化
' 引  数：String : 入力ﾌｧｲﾙのﾌﾙﾊﾟｽ
'         String : 出力ﾌｧｲﾙのﾌﾙﾊﾟｽ
' 戻り値：Integer : 結果(0が正常)
' 備  考：ﾊﾞｲﾅﾘｺｰﾄﾞでXORをとります(なんちゃって暗号化)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function FileDecrypt(strSourceFile As String, strDestFile As String, blnCopyMode As Boolean) As Integer
    Dim Iret    As Integer
   
    Iret% = 1
    If Not blnCopyMode Then
        If strSourceFile$ <> strDestFile$ Then
            Iret% = 1
            GoTo FuncExit       ' 非ｺﾋﾟｰﾓｰﾄﾞなのに変換元・先が違うﾌｧｲﾙ名
        End If
    Else
        If strSourceFile$ = strDestFile$ Then
            Iret% = 2
            GoTo FuncExit       ' ｺﾋﾟｰﾓｰﾄﾞなのに変換元・先が同じﾌｧｲﾙ名
        End If
    End If
    
' 以下 後日実装
    
    If blnCopyMode Then
        Call FileCopy(strSourceFile$, strDestFile$)
    End If
    
    Iret% = 0
    
FuncExit:
    FileDecrypt% = Iret%
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：FileEncrypt
' 機  能：ﾌｧｲﾙの暗号化
' 引  数：String : 入力ﾌｧｲﾙのﾌﾙﾊﾟｽ
'         String : 出力ﾌｧｲﾙのﾌﾙﾊﾟｽ
' 戻り値：Integer : 結果(0が正常)
' 備  考：ﾊﾞｲﾅﾘｺｰﾄﾞでXORをとります(なんちゃって暗号化)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function FileEncrypt(strSourceFile As String, strDestFile As String, blnCopyMode As Boolean) As Integer
    Dim Iret    As Integer
    
    Iret% = 1
    If Not blnCopyMode Then
        If strSourceFile$ <> strDestFile$ Then
            Iret% = 1
            GoTo FuncExit       ' 非ｺﾋﾟｰﾓｰﾄﾞなのに変換元・先が違うﾌｧｲﾙ名
        End If
    Else
        If strSourceFile$ = strDestFile$ Then
            Iret% = 2
            GoTo FuncExit       ' ｺﾋﾟｰﾓｰﾄﾞなのに変換元・先が同じﾌｧｲﾙ名
        End If
    End If
    
' 以下 後日実装
    
    If blnCopyMode Then
        Call FileCopy(strSourceFile$, strDestFile$)
    End If
    
    Iret% = 0
    
FuncExit:
    FileEncrypt% = Iret%
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：FileNameListUp
' 機　能：指定ﾌｫﾙﾀﾞ内の指定ﾜｲﾙﾄﾞｶｰﾄﾞに一致するﾌｧｲﾙを列挙
' 引　数：String          : ﾜｲﾙﾄﾞｶｰﾄﾞを含めた対象ﾊﾟｽ
'         StringListClass : 取得したﾌｧｲﾙ名のﾘｽﾄ(ﾊﾟｽは含まれない)
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function FileNameListUp(strFilePath As String, lstList As StringListClass) As Boolean
    Dim blnRet      As Boolean
    Dim lngHandle   As Long
    Dim strFindName As String
    Dim udtFindData As WIN32_FIND_DATA
    
    Call Err.Clear
    On Error GoTo ExitFunc

    blnRet = False
    If (lstList Is Nothing) Then
        GoTo ExitFunc   ' ｽﾄﾘﾝｸﾞﾘｽﾄ引数がNULL
    End If
    
    lngHandle& = FindFirstFile(strFilePath$, udtFindData)
    If lngHandle& <> INVALID_HANDLE_VALUE Then
        Call lstList.Clear
        Do
            strFindName$ = StrConv(udtFindData.cFileName, vbUnicode)
            If (udtFindData.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
                strFindName$ = Left(strFindName$, InStr(strFindName$, vbNullChar) - 1)
                If strFindName$ <> "." And strFindName$ <> ".." Then
                    Call lstList.Add(strFindName$)
                End If
            End If
        Loop While FindNextFile(lngHandle&, udtFindData)
    End If
    Call FindClose(lngHandle&)
    
    blnRet = True
    
ExitFunc:
    On Error GoTo 0
    FileNameListUp = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：DirectoryListUp
' 機　能：指定ﾌｫﾙﾀﾞ内のﾌｫﾙﾀﾞを列挙
' 引　数：String          : 対象ﾊﾟｽ
'         StringListClass : 取得したﾌｧｲﾙ名のﾘｽﾄ(ﾊﾟｽは含まれない)
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DirectoryListUp(strFilePath As String, lstList As StringListClass) As Boolean
    Dim blnRet      As Boolean
    Dim lngHandle   As Long
    Dim strTarget   As String
    Dim strFindName As String
    Dim udtFindData As WIN32_FIND_DATA

    Err.Clear: On Error GoTo ExitFunc

    blnRet = False
    If (lstList Is Nothing) Then
        GoTo ExitFunc   ' ｽﾄﾘﾝｸﾞﾘｽﾄ引数がNULL
    End If
    
    If Right$(strFilePath$, 1) <> "\" Then
        strTarget$ = strFilePath$ & "\*.*"
    Else
        strTarget$ = strFilePath$ & "*.*"
    End If

    lngHandle& = FindFirstFile(strTarget$, udtFindData)
    If lngHandle& <> INVALID_HANDLE_VALUE Then
        Call lstList.Clear
        Do
            strFindName$ = StrConv(udtFindData.cFileName, vbUnicode)
            If (udtFindData.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY) = FILE_ATTRIBUTE_DIRECTORY Then
                strFindName$ = Left(strFindName$, InStr(strFindName$, vbNullChar) - 1)
                If strFindName$ <> "." And strFindName$ <> ".." Then
                    Call lstList.Add(strFindName$)
                End If
            End If
        Loop While FindNextFile(lngHandle&, udtFindData)
    End If
    Call FindClose(lngHandle&)
    
    blnRet = True
    
ExitFunc:
    DirectoryListUp = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetDriveKind
' 機　能：ﾃﾞｨｽｸの種類を取得する
' 引　数：String : ﾄﾞﾗｲﾌﾞ名
' 戻り値：Integer : 種類値
'                   0:DRIVE_UNKNOWN     判別不能なﾄﾞﾗｲﾌﾞ又はｴﾗｰ
'                   1:DRIVE_NO_ROOT_DIR ﾙｰﾄ検出できないﾄﾞﾗｲﾌﾞ
'                   2:DRIVE_REMOVABLE   ﾒﾃﾞｨｱｲｼﾞｪｸﾄ可能なRWｱｸｾｽﾄﾞﾗｲﾌﾞ
'                   3:DRIVE_FIXED       固定ﾄﾞﾗｲﾌﾞ(通常のHDDがこれである)
'                   4:DRIVE_REMOTE      ﾈｯﾄﾜｰｸ上のﾄﾞﾗｲﾌﾞ
'                   5:DRIVE_CDROM       CD,DVDなどのRｱｸｾｽﾄﾞﾗｲﾌﾞ
'                   6:DRIVE_RAMDISK     揮発性のRAMﾄﾞﾗｲﾌﾞ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetDriveKind(ByVal strDrive As String) As Integer
    Dim lngRet  As Long
    
    lngRet& = GetDriveType(strDrive$)
    
    GetDriveKind% = CInt(lngRet&)
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetDriveVolName
' 機　能：ﾃﾞｨｽｸのﾎﾞﾘｭｰﾑ名を取得する
' 引　数：String : ﾄﾞﾗｲﾌﾞ名
' 戻り値：String : ﾎﾞﾘｭｰﾑ名
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetDriveVolName(ByVal strDrive As String) As String
    Dim lngRet                      As Long
    Dim dwVolumeNameSize            As Long
    Dim lpdwVolumeSerialNumber      As Long
    Dim lpdwMaximumComponentLength  As Long
    Dim lpdwFileSystemFlags         As Long
    Dim dwFileSystemNameSize        As Long
    Dim strRet                      As String
    Dim lpszRootPathName            As String
    Dim lpszVolumeNameBuffer        As String
    Dim lpszFileSystemNameBuffer    As String

    lngRet& = Me.GetDriveKind(strDrive$)
    If lngRet& = 0& Or lngRet& = 1& Or lngRet& = 4& Then
        lngRet& = 0&  ' 不明なﾄﾞﾗｲﾌﾞ、ﾙｰﾄ無きﾄﾞﾗｲﾌﾞ、ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞの場合 無効
    Else
        lpszRootPathName$ = strDrive$
        lpszVolumeNameBuffer$ = Space(512)
        dwVolumeNameSize& = (Len(lpszVolumeNameBuffer$) - 1)
        lpdwVolumeSerialNumber& = 0&
        lpdwMaximumComponentLength& = 0&
        lpdwFileSystemFlags& = 0&
        lpszFileSystemNameBuffer$ = Space(512)
        dwFileSystemNameSize& = (Len(lpszFileSystemNameBuffer$) - 1)
        
        lngRet& = GetVolumeInformation( _
                    lpszRootPathName$, _
                    lpszVolumeNameBuffer$, _
                    dwVolumeNameSize&, _
                    lpdwVolumeSerialNumber&, _
                    lpdwMaximumComponentLength&, _
                    lpdwFileSystemFlags&, _
                    lpszFileSystemNameBuffer$, _
                    dwFileSystemNameSize& _
                )
    End If
        
    If lngRet& <> 0& Then
        strRet$ = Trim(Me.RemoveControlCodeString(lpszVolumeNameBuffer$))
    Else
        strRet$ = vbNullString$
    End If
    
    GetDriveVolName$ = strRet$
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetDriveVolSerial
' 機　能：ﾃﾞｨｽｸのﾎﾞﾘｭｰﾑｼﾘｱﾙ値を取得する
' 引　数：String : ﾄﾞﾗｲﾌﾞ名
' 戻り値：Long : ｼﾘｱﾙ値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetDriveVolSerial(ByVal strDrive As String) As Long
    Dim lngRet                      As Long
    Dim dwVolumeNameSize            As Long
    Dim lpdwVolumeSerialNumber      As Long
    Dim lpdwMaximumComponentLength  As Long
    Dim lpdwFileSystemFlags         As Long
    Dim dwFileSystemNameSize        As Long
    Dim strRet                      As String
    Dim lpszRootPathName            As String
    Dim lpszVolumeNameBuffer        As String
    Dim lpszFileSystemNameBuffer    As String

    lngRet& = Me.GetDriveKind(strDrive$)
    If lngRet& = 0& Or lngRet& = 1& Or lngRet& = 4& Then
        lngRet& = 0&  ' 不明なﾄﾞﾗｲﾌﾞ、ﾙｰﾄ無きﾄﾞﾗｲﾌﾞ、ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞの場合 無効
    Else
        lpszRootPathName$ = strDrive$
        lpszVolumeNameBuffer$ = Space(512)
        dwVolumeNameSize& = (Len(lpszVolumeNameBuffer$) - 1)
        lpdwVolumeSerialNumber& = 0&
        lpdwMaximumComponentLength& = 0&
        lpdwFileSystemFlags& = 0&
        lpszFileSystemNameBuffer$ = Space(512)
        dwFileSystemNameSize& = (Len(lpszFileSystemNameBuffer$) - 1)
        
        lngRet& = GetVolumeInformation( _
                    lpszRootPathName$, _
                    lpszVolumeNameBuffer$, _
                    dwVolumeNameSize&, _
                    lpdwVolumeSerialNumber&, _
                    lpdwMaximumComponentLength&, _
                    lpdwFileSystemFlags&, _
                    lpszFileSystemNameBuffer$, _
                    dwFileSystemNameSize& _
                )
    End If
        
    If lngRet& = 0& Then
        lpdwVolumeSerialNumber& = 0&
    End If
    
    GetDriveVolSerial& = lpdwVolumeSerialNumber&
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetFilesUseByte
' 機　能：単一ﾌｫﾙﾀﾞ内の指定ﾜｲﾙﾄﾞｶｰﾄﾞに一致するﾌｧｲﾙの占める容量を取得
' 引　数：String : 対象ﾌｫﾙﾀﾞ
'         String : ﾌｧｲﾙﾜｲﾙﾄﾞｶｰﾄﾞ (省略時は "*.*" となる)
' 戻り値：Double : ﾊﾞｲﾄ数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetFilesUseByte(strTargetPath As String, Optional strTargetFile As String = "*.*") As Double
    Dim dblAns      As Double
    Dim strPath     As String
    Dim strTarget   As String
    Dim strList()   As String
    Dim strFindName As String
    Dim lngLp       As Long
    Dim lngHandle   As Long
    Dim lngCount    As Long
    Dim lngAttr     As Long
    Dim udtFindData As WIN32_FIND_DATA

    Call Err.Clear
    On Error GoTo ExitFunc

    dblAns = 0
    
    If Right$(strTargetPath$, 1) <> "\" Then
        strPath$ = strTargetPath$
        strTarget$ = strTargetPath$ & "\" & strTargetFile$
    Else
        strPath$ = Left$(strTargetPath$, Len(strTargetPath$) - 1)
        strTarget$ = strTargetPath$ & strTargetFile$
    End If

    ' 該当ﾌｧｲﾙなし
    If Trim$(Dir$(strPath$, vbDirectory)) = vbNullString$ Then
        GoTo ExitFunc
    End If
    
    lngHandle& = FindFirstFile(strTarget$, udtFindData)
    
    lngCount& = 0&
    If lngHandle& <> INVALID_HANDLE_VALUE Then
        Do
            strFindName$ = StrConv(udtFindData.cFileName, vbUnicode)
            
            If (udtFindData.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
                strFindName$ = Left$(strFindName$, InStr(strFindName, vbNullChar) - 1)
                If strFindName$ <> "." And strFindName$ <> ".." Then
                    lngCount& = lngCount& + 1&
                    ReDim Preserve strList(1 To lngCount&)
                    strList$(lngCount&) = strPath$ & "\" & strFindName$
                End If
            End If
            
        Loop While FindNextFile(lngHandle&, udtFindData)
    End If

    FindClose lngHandle&
    
    If 0& < lngCount& Then
        For lngLp& = 1 To lngCount&
            dblAns = dblAns + FileLen(strList(lngLp&))
        Next lngLp&
    End If

    Erase strList$
    
ExitFunc:
    GetFilesUseByte = dblAns
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetStrCompareCount
' 機　能：ある文字列の中に、別のある文字列と同一の文字列部分がいくつあるか検出
' 引　数：String : 検索される文字列
'         String : 検索する文字列
' 戻り値：Integer : 一致数
'
' 例：GetStrCompareCount("123abc234bcd","12") = 1
'     GetStrCompareCount("123abc234bcd","23") = 2
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetStrCompareCount(strTarget As String, strToken As String) As Integer
    Dim intRet  As Integer
    Dim lngLen  As Long
    Dim lngPos  As Long
    
    intRet% = 0
    lngLen& = Len(strToken$)
    If lngLen& < 1& Then
        GoTo ExitFunc
    End If
    
    lngPos& = 1&
    
    Do Until Len(strTarget$) < lngPos&
        If Mid(strTarget$, lngPos&, lngLen&) = strToken$ Then
            intRet% = intRet% + 1
            lngPos& = lngPos& + lngLen&
        Else
            lngPos& = lngPos& + 1&
        End If
    Loop

ExitFunc:
    GetStrCompareCount% = intRet%
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetUrlFile
' 機  能：URLで指定したﾌｧｲﾙを取得する
' 引  数：String : http://で始まるURLのﾌﾙﾊﾟｽ
'         String : 保存先ﾌｧｲﾙのﾌﾙﾊﾟｽ
' 戻り値：Long : 結果(0が正常)
' 備  考：存在しないURLを指定した場合、ﾈｯﾄﾜｰｸﾀｲﾑｱｳﾄが出るまで戻りません。
'         また、存在する場合でも取得良否や速度は使用するﾈｯﾄﾜｰｸに依存します。
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetUrlFile(ByVal strSrcUrl As String, ByVal strDestFile As String) As Long
    Dim lngRet  As Long
    
    If Trim(strSrcUrl$) = vbNullString$ Or Trim(strDestFile$) = vbNullString$ Then
        lngRet& = 1&
    Else
        lngRet& = URLDownloadToFile(0, strSrcUrl$, strDestFile$, 0, 0)
    End If

    GetUrlFile& = lngRet&
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetValueMinor
' 機  能：引数から小数部分のみを抽出
' 引  数：Variant : 入力値(浮動小数点値など指数表現を含む場合も対応)
' 戻り値：Double : 入力値の小数部の値(ｴﾗｰが出た場合、0を返す)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetValueMinor(srcValue As Variant) As Double
    Dim dblRet  As Double
    Dim lngAns  As Long
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    dblRet = 0
    
    lngAns& = Me.GetValueMajor(srcValue) ' 整数部の抽出(失敗すると 0 戻り)
    
    dblRet = (srcValue - lngAns&)        ' 入力値から整数値を引く事で結果の小数値を得る
    If 1! <= Abs(dblRet) Then
        dblRet = 0  ' 失敗の擬似処理(入力値が1未満の場合はここに来ない)
    End If
    
ErrFunc:
    On Error GoTo 0
    GetValueMinor = dblRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetWindowHandle
' 機  能：引数で指定したｷｬﾌﾟｼｮﾝを持つｳｨﾝﾄﾞｳのﾊﾝﾄﾞﾙを取得する
' 引  数：String : ｳｨﾝﾄﾞｳのｷｬﾌﾟｼｮﾝ
' 戻り値：Long : ｳｨﾝﾄﾞｳﾊﾝﾄﾞﾙ
' 備  考：存在しないｷｬﾌﾟｼｮﾝを指定した場合、
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetWindowHandle(strCaption As String) As Long
    Dim lnghWnd     As Long
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lnghWnd& = 0&
    
    lnghWnd& = FindWindow(vbNullString, strCaption$)
    
ExitFunc:
    GetWindowHandle& = lnghWnd&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetWindowSize
' 機  能：引数で指定したｳｨﾝﾄﾞｳﾊﾝﾄﾞﾙのｳｨﾝﾄﾞｳの位置とｻｲｽﾞを取得する
' 引  数：Long : ｳｨﾝﾄﾞｳﾊﾝﾄﾞﾙ
'         Long : 左位置
'         Long : 上位置
'         Long : 幅
'         Long : 高さ
' 戻り値：Boolean : 実行成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetWindowSize(lnghWnd As Long, lngLeft As Long, lngTop As Long, lngWidth As Long, lngHeight As Long) As Boolean
    Dim blnRet  As Boolean
    Dim lngAns  As Long
    Dim pRect   As T_RECT
    
    blnRet = False
    
    Call Err.Clear
    On Error Resume Next
    
    lngAns& = GetWindowRect(lnghWnd&, pRect)
    If lngAns& <> 0& Then
        With pRect
            lngLeft& = .dwLeft
            lngTop& = .dwTop
            lngWidth& = (.dwRight - .dwLeft)
            lngHeight& = (.dwBottom - .dwTop)
        End With
    End If
    
    blnRet = True
    
    On Error GoTo 0
    
    GetWindowSize = blnRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：HalfLen
' 機  能：引数にて譲渡された文字列の表示上の桁数を返す
' 引  数：String  : 文字列
' 戻り値：Integer : 半角桁数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function HalfLen(strValue As String) As Integer
    Dim intLw       As Integer
    Dim intHi       As Integer
    Dim intCount    As Integer
    Dim bytArray()  As Byte
    
    Err.Clear
    On Error GoTo ErrExit
    
    Call ByteArrayFromStr(strValue, bytArray)
    
    intLw% = LBound(bytArray)
    intHi% = UBound(bytArray)
    intCount% = 0
    
    Do Until (intHi% < intLw%)
    
        Select Case bytArray(intLw%)
        
            Case &H0 To &H1F
                    ' 1ﾊﾞｲﾄ目が制御ｺｰﾄﾞの場合、加算しない
                
            Case &H20 To &H7E
                ' 通常のAsciiｺｰﾄﾞ範囲
                intCount% = intCount% + 1
                
            Case &H7F
                ' DELｺｰﾄﾞは加算しない
                
            Case &H80 To &H9F
                ' 2ﾊﾞｲﾄｺｰﾄﾞは2つ加算(ﾊﾞｲﾄ位置も加算)
                intCount% = intCount% + 2
                intLw% = intLw% + 1
                
            Case &HA0
                ' 保留ｺｰﾄﾞは加算しない
                
            Case &HA1 To &HDF
                ' 半角ｶﾀｶﾅｺｰﾄﾞは1加算する
                intCount% = intCount% + 1
                
            Case &HE0 To &HFE
                ' 使われていないｺｰﾄﾞは加算しない
            
            Case &HFF
                ' 保留ｺｰﾄﾞは加算しない
            
        End Select
        
        intLw% = intLw% + 1
    Loop
    
ErrExit:
    HalfLen% = intCount%
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：HalfMidSet
' 機  能：引数にて譲渡された文字列の表示上の桁数を基準に指定位置の文字を置き換え
' 引  数：String  : 文字列
'         Integer : 置き換え開始位置
'         String  : 置き換え文字
'         Integer : 置き換え桁数(ｵﾌﾟｼｮﾝ:省略時は置き換え文字長に依存)
' 戻り値：Integer : 半角桁数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function HalfMidSet(strSource As String, intStartPos As Integer, strChange As String, Optional intLength As Integer = 0) As String
    Dim intLp1      As Integer
    Dim intLp2      As Integer
    Dim intSLen     As Integer
    Dim intDLen     As Integer
    Dim intELen     As Integer
    Dim strRet      As String
    Dim bytSrc()    As Byte
    Dim bytChg()    As Byte
    
    strRet$ = vbNullString$
    If strChange$ = vbNullString$ Then
        strRet$ = strSource$
        GoTo ExitFunc       ' 置き換え文字なし
    End If
    
    If intLength% < 0 Then
        strRet$ = strSource$
        GoTo ExitFunc       ' 置き換え長が不正
    End If
    
    intSLen% = HalfLen(strSource$)
    If intSLen% < intStartPos% Then
        strRet$ = strSource$
        GoTo ExitFunc       ' 置き換え開始位置が元の文字長より後方
    End If
    
    intDLen% = HalfLen(strChange$)
    If 0 < intLength% And intLength% < intDLen% Then
        intDLen% = intLength%
    End If
    
    If intSLen% < (intStartPos% + (intDLen% - 1)) Then
        intELen% = (intStartPos% + (intDLen% - 1))
    Else
        intELen% = intSLen%
    End If
    
    Call ByteArrayFromStr(strSource$, bytSrc)
    Call ByteArrayFromStr(strChange$, bytChg)
    
    If intSLen% < intELen% Then
        ReDim Preserve bytSrc(0 To (intELen% - 1))
        For intLp1% = (intSLen% + 1) To intELen%
            bytSrc(intLp1% - 1) = &H20
        Next intLp1%
    End If
    
    intLp1% = 0
    intLp2% = 0
    Do While intLp1% < intELen%
        If (intStartPos% - 1) <= intLp1% Then
            intLp2% = (intLp1% - (intStartPos% - 1))
            If intLp2% < intDLen% Then
                bytSrc(intLp1%) = bytChg(intLp2%)
            Else
                Exit Do
            End If
        End If
        intLp1% = intLp1% + 1
    Loop
    
    strRet$ = ByteArrayToStr(bytSrc)
        
ExitFunc:
    HalfMidSet$ = strRet$
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LBitGet
' 機  能：ﾋﾞｯﾄ状態取得
' 引  数：Long:対象値
'         Integer:取得するﾋﾞｯﾄの位置(0ﾍﾞｰｽ)
' 戻り値：Boolean:結果
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LBitGet(lngValue As Long, intBitNum As Integer) As Boolean
    Dim blnRet      As Boolean
    Dim lngSrc      As Long
    Dim lngTest     As Long
    
    Err.Clear
    On Error GoTo FuncErr
    
    blnRet = False
    
    If 0 <= intBitNum% Then
        lngSrc& = lngValue&
        If intBitNum% <= 30 Then
            lngTest& = (2& ^ CLng(intBitNum%))
        Else
            lngTest& = &H80000000
        End If
        blnRet = ((lngSrc& And lngTest&) = lngTest&)
    End If
    
FuncErr:
    LBitGet = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LBitOff
' 機  能：ﾋﾞｯﾄOFF操作
' 引  数：Long:対象値
'         Integer:OFFするﾋﾞｯﾄの位置(0ﾍﾞｰｽ)
' 戻り値：Long:結果
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LBitOff(lngValue As Long, intBitNum As Integer) As Long
    Dim lngRet      As Long
    Dim lngSrc      As Long
    Dim lngTest     As Long
    
    Err.Clear
    On Error GoTo FuncErr
    
    lngRet& = lngValue&
    
    If 0 <= intBitNum% Then
        lngSrc& = lngValue&
        If intBitNum% <= 30 Then
            lngTest& = Not (2& ^ CLng(intBitNum%))
        Else
            lngTest& = Not &H80000000
        End If
        lngRet& = (lngSrc& And lngTest&)
    End If
    
FuncErr:
    LBitOff& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LBitOn
' 機  能：ﾋﾞｯﾄON操作
' 引  数：Long:対象値
'         Integer:ONするﾋﾞｯﾄの位置(0ﾍﾞｰｽ)
' 戻り値：Long:結果
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LBitOn(lngValue As Long, intBitNum As Integer) As Long
    Dim lngRet      As Long
    Dim lngSrc      As Long
    Dim lngTest     As Long
    
    Err.Clear
    On Error GoTo FuncErr
    
    lngRet& = lngValue&
    
    If 0 <= intBitNum% Then
        lngSrc& = lngValue&
        If intBitNum% <= 30 Then
            lngTest& = (2& ^ CLng(intBitNum%))
        Else
            lngTest& = &H80000000
        End If
        lngRet& = (lngSrc& Or lngTest&)
    End If
    
FuncErr:
    LBitOn& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RemoveControlCodeString
' 機  能：文字列中の制御ｺｰﾄﾞを除去
' 引  数：String : 除去対象
' 戻り値：String : 除去結果
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RemoveControlCodeString(strText As String) As String
    Dim strRet  As String
    Dim intLp   As Integer
    Dim strChr  As String
    
    strRet$ = vbNullString$
    For intLp% = 1 To Len(strText$)
    
        strChr$ = Mid(strText$, intLp%, 1)
        
        If (&H0 <= Asc(strChr$) And Asc(strChr$) <= &H1F) Or _
           (&H7F <= Asc(strChr$) And Asc(strChr$) <= &HA0) Or _
           (&HE0 <= Asc(strChr$) And Asc(strChr$) <= &HFF) Then
            strChr$ = vbNullString$     ' 制御ｺｰﾄﾞは消す
        End If
        
        strRet$ = strRet$ & strChr$
        
    Next intLp%
    
    RemoveControlCodeString$ = strRet$
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ReplaceTab
' 機  能：文字列中のﾀﾌﾞｺｰﾄﾞを指定文字に置き換え
' 引  数：String : 置換対象
'         String : ｵﾌﾟｼｮﾝ、置換文字(省略時は長さ0の文字と置換)
' 戻り値：String : 置換結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ReplaceTab(ByVal strText As String, Optional ByVal strSet As String = "") As String
    Dim strRet  As String
    Dim intLp   As Integer
    Dim strChr  As String
    
    strRet$ = vbNullString$
    For intLp% = 1 To Len(strText$)
    
        strChr$ = Mid(strText$, intLp%, 1)
        
        If strChr$ = vbTab Then
            strChr$ = strSet$     ' ﾀﾌﾞｺｰﾄﾞは指定文字と置き換える
        End If
        
        strRet$ = strRet$ & strChr$
        
    Next intLp%
    
    ReplaceTab$ = strRet$
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：BitOff
' 機  能：ﾋﾞｯﾄOFF操作
' 引  数：Integer:対象値
'         Integer:OFFするﾋﾞｯﾄの位置(0ﾍﾞｰｽ)
' 戻り値：Integer:結果
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function BitOff(intValue As Integer, intBitNum As Integer) As Integer
    Dim intRet      As Integer
    Dim lngSrc      As Long
    Dim lngTest     As Long
    
    Err.Clear
    On Error GoTo FuncErr
    
    intRet% = intValue%
    If intBitNum% <= 15 Then
        lngSrc& = CLng(intValue%)
        lngTest& = Not (2& ^ CLng(intBitNum%))
        intRet% = CInt("&H" & Right$("0000" & Trim$(Hex$((lngSrc& And lngTest&))), 4))
    End If
    
FuncErr:
    BitOff% = intRet%
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：BitOn
' 機  能：ﾋﾞｯﾄON操作
' 引  数：Integer:対象値
'         Integer:ONするﾋﾞｯﾄの位置(0ﾍﾞｰｽ)
' 戻り値：Integer:結果
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function BitOn(intValue As Integer, intBitNum As Integer) As Integer
    Dim intRet      As Integer
    Dim lngSrc      As Long
    Dim lngTest     As Long
    
    Err.Clear
    On Error GoTo FuncErr
    
    intRet% = intValue%
    If intBitNum% <= 15 Then
        lngSrc& = CLng(intValue%)
        lngTest& = (2& ^ CLng(intBitNum%))
        intRet% = CInt("&H" & Right$("0000" & Trim$(Hex$((lngSrc& Or lngTest&))), 4))
    End If
    
FuncErr:
    BitOn% = intRet%
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ByteLeft
' 機　能：文字列の正規ﾊﾞｲﾄ数によるLeft関数
' 引　数：String : 文字列
'         Long : 取得ﾊﾞｲﾄ数
' 戻り値：String : 取得文字列
' 備　考："A" = 1、"Ａ" = 2、"ｱ" = 1、"ア" = 2
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ByteLeft(ByVal strData As String, ByVal lngByte As Long) As String
    Dim blnFill     As Boolean
    Dim lngLen      As Long
    Dim lngPos      As Long
    Dim lngChr      As Long
    Dim strChr      As String
    Dim strRet      As String

    lngLen& = 0&
    lngPos& = 0&
    strRet$ = vbNullString$
    
    Do Until (Len(strData$) <= lngPos&)
    
        lngPos& = lngPos& + 1&
        strChr$ = Mid(strData$, lngPos&, 1)
        lngChr& = CLng(Asc(strChr$))
        
        Select Case lngChr
            Case 0 To &HFF:     lngLen& = lngLen& + 1&
            Case Else:          lngLen& = lngLen& + 2&
        End Select
    
        If lngLen& <= lngByte& Then
            strRet$ = strRet$ & strChr$
        Else
            blnFill = True
            Exit Do
        End If
    Loop
    
    lngLen& = (lngByte& - ByteLen(strRet$))
    If blnFill And 0& < lngLen& Then
        strRet$ = strRet$ & String(lngLen&, " ")
    End If
    
    ByteLeft$ = strRet$
    
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ByteMid
' 機　能：文字列の正規ﾊﾞｲﾄ数によるMid関数
' 引　数：String : 文字列
'         Long : 取得ﾊﾞｲﾄ位置
'         Long : 取得ﾊﾞｲﾄ数
' 戻り値：String : 取得文字列
' 備　考："A" = 1、"Ａ" = 2、"ｱ" = 1、"ア" = 2
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ByteMid(ByVal strData As String, ByVal lngStart As Long, Optional ByVal lngByte As Long = 0) As String
    Dim blnFill     As Boolean
    Dim lngUnit     As Long
    Dim lngLen      As Long
    Dim lngCount    As Long
    Dim lngPos      As Long
    Dim strChr      As String
    Dim lngChr      As Long
    Dim strRet      As String

    lngLen& = 0&
    lngCount& = 0&
    lngPos& = 0&
    strRet$ = vbNullString$
    blnFill = False
    
    Do Until (Len(strData$) <= lngPos&)
    
        lngPos& = lngPos& + 1&
        strChr$ = Mid(strData$, lngPos&, 1)
        lngChr& = CLng(Asc(strChr$))
        
        Select Case lngChr&
            Case 0 To &HFF:     lngUnit& = 1&
            Case Else:          lngUnit& = 2&
        End Select
    
        lngLen& = lngLen& + lngUnit&
        
        If lngStart& <= lngLen& Then
            lngCount& = lngCount& + lngUnit&
            If 0& < lngByte& Then
                If lngCount& <= lngByte& Then
                    strRet$ = strRet$ & strChr$
                Else
                    blnFill = True
                    Exit Do
                End If
            Else
                strRet$ = strRet$ & strChr$
            End If
        End If
    Loop
    
    If blnFill And 0& < lngByte& Then
        lngLen& = (lngByte& - ByteLen(strRet$))
        If 0& < lngLen& Then
            strRet$ = strRet$ & String(lngLen&, " ")
        End If
    End If
    
    ByteMid$ = strRet$

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ByteRight
' 機　能：文字列の正規ﾊﾞｲﾄ数によるRight関数
' 引　数：String : 文字列
'         Long : 取得ﾊﾞｲﾄ数
' 戻り値：String : 取得文字列
' 備　考："A" = 1、"Ａ" = 2、"ｱ" = 1、"ア" = 2
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ByteRight(ByVal strData As String, ByVal lngByte As Long) As String
    Dim blnFill     As Boolean
    Dim lngLen      As Long
    Dim lngPos      As Long
    Dim lngChr      As Long
    Dim strChr      As String
    Dim strRet      As String

    lngLen& = 0&
    lngPos& = Len(strData$)
    strRet$ = vbNullString$
    
    Do Until (lngPos& < 1&)
    
        strChr$ = Mid(strData$, lngPos&, 1)
        lngChr& = CLng(Asc(strChr$))
        
        Select Case lngChr&
            Case 0 To &HFF:     lngLen& = lngLen& + 1&
            Case Else:          lngLen& = lngLen& + 2&
        End Select
    
        If lngLen& <= lngByte& Then
            strRet$ = strChr$ & strRet$
        Else
            blnFill = True
            Exit Do
        End If
    
        lngPos& = lngPos& - 1&
    Loop
    
    lngLen& = (lngByte& - ByteLen(strRet$))
    If blnFill And 0& < lngLen& Then
        strRet$ = String(lngLen&, " ") & strRet$
    End If
    
    ByteRight$ = strRet$
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CheckDegitString
' 機　能：引き渡された文字列が数字として妥当か検査する
' 引　数：String  : 対象文字列
' 戻り値：Integer : 結果 0:NG 1:OK
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CheckDegitString(ByVal strString As String) As Integer
    Dim intResult   As Integer
    Dim lngCheck    As Long

    Err = 0: On Error GoTo ErrExit
    
    intResult% = 0
    lngCheck& = CLng(strString$)
    
    intResult% = 1   ' ｴﾗｰが出なければここへ来るでしょう。

ErrExit:
    CheckDegitString% = intResult%
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CheckFloatString
' 機　能：引き渡された文字列が浮動小数点数字として妥当か検査する
' 引　数：String  : 対象文字列
' 戻り値：Integer : 結果 0:NG 1:OK
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CheckFloatString(ByVal strString As String) As Integer
    Dim intResult   As Integer
    Dim dblCheck    As Double

    Err = 0: On Error GoTo ErrExit
    
    intResult% = 0
    dblCheck = CDbl(strString$)
    
    intResult% = 1   ' ｴﾗｰが出なければここへ来るでしょう。

ErrExit:
    CheckFloatString% = intResult%
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CheckHexString
' 機　能：引き渡された文字列が16進数字として妥当か検査する
' 引　数：String  : 対象文字列
' 戻り値：Integer : 結果 0:NG 1:OK
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CheckHexString(ByVal strString As String) As Integer
    Dim intResult   As Integer
    Dim lngCheck    As Long

    Err = 0: On Error GoTo ErrExit
    
    intResult% = 0
    If Left$(UCase(strString$), 2) = "&H" Then
        lngCheck& = CLng(strString$)
    Else
        lngCheck& = CLng("&H" & Trim$(strString$))
    End If
        
    intResult% = 1   ' ｴﾗｰが出なければここへ来るでしょう。

ErrExit:
    CheckHexString% = intResult%
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Coax_Int
' 機　能：引き渡された数値を指定範囲で増し調整する
' 引　数：Integer : 対象数値
'         Single  : 増し調整範囲
' 戻り値：Integer : 結果値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function Coax_Int(intValue As Integer, sngAdd As Single) As Integer
    Dim intRet  As Integer
    
    Err.Clear: On Error GoTo FuncExit
    
    intRet% = 0
    
    intRet% = intValue% + CInt(CSng(intValue%) * sngAdd)                ' 割増し
    
    intRet% = ((10 - (CInt(intRet% / 5) Mod 10)) + CInt(intRet% / 5)) * 5  ' 調整
    '      │││  │   └----①------┘   ││     └----①----┘│  │
    '      │││  └-------------②-------┘│                   │  │
    '      ││└-----------------③---------┘                   │  │
    '      │└-------------------④------------------------------┘  │
    '      └---------------------⑤----------------------------------┘
    ' intRet = 1200 の時の例
    '       ①.1200/5=240 → ②.(240 mod 10)=0 → ③.10-0=10 → ④.10+240=250 → ⑤.250*5=1250
    '
    ' intRet = 120 の時の例
    '       ①.120/5=24   → ②.(24 mod 10)=4  → ③.10-4=6  → ④.6+24=30    → ⑤.30*5=150
    '
    '     (元値の大きさに比例して +α の大きさが変化する)

FuncExit:
    Coax_Int% = intRet%
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Coax_Long
' 機　能：引き渡された数値を指定範囲で増し調整する
' 引　数：Long   : 対象数値
'         Single : 増し調整範囲
' 戻り値：Long   : 結果値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function Coax_Long(lngValue As Long, sngAdd As Single) As Long
    Dim lngRet  As Long
    
    Err.Clear: On Error GoTo FuncExit
    
    lngRet& = 0&
    
    lngRet& = lngValue& + CLng(CSng(lngValue&) * sngAdd)                ' 割増し
    
    lngRet& = ((10 - (CLng(lngRet& / 5) Mod 10)) + CLng(lngRet& / 5)) * 5  ' 調整
    '      │││  │   └----①------┘   ││     └----①----┘│  │
    '      │││  └-------------②-------┘│                   │  │
    '      ││└-----------------③---------┘                   │  │
    '      │└-------------------④------------------------------┘  │
    '      └---------------------⑤----------------------------------┘
    ' intRet = 1200 の時の例
    '       ①.1200/5=240 → ②.(240 mod 10)=0 → ③.10-0=10 → ④.10+240=250 → ⑤.250*5=1250
    '
    ' intRet = 120 の時の例
    '       ①.120/5=24   → ②.(24 mod 10)=4  → ③.10-4=6  → ④.6+24=30    → ⑤.30*5=150
    '
    '     (元値の大きさに比例して +α の大きさが変化する)

FuncExit:
    Coax_Long& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExistFile
' 機　能：ﾌｧｲﾙの存在確認
' 引　数：String : ﾌﾙﾊﾟｽ形式のﾌｧｲﾙ名
' 戻り値：Boolean : 検出有無
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExistFile(strFileName As String) As Boolean
    Dim blnRet  As Boolean
    Dim strPath As String
    Dim strFile As String
    Dim strRet  As String
    
    Err.Clear
    On Error GoTo ExitFunc
    
    blnRet = False
    If Not ExtractFilePath(strFileName$, strPath$, strFile$) Then
        GoTo ExitFunc
    End If
    
    strRet$ = Trim(Dir(strFileName$))
    If UCase(strRet$) = UCase(strFile$) Then
        blnRet = True
    End If
    
ExitFunc:
    ExistFile = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExistPath
' 機　能：指定されたﾌｫﾙﾀﾞが存在するか確認
' 引　数：String  : ﾌｫﾙﾀﾞ構造
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExistPath(strPathName As String) As Boolean
    Dim blnRet      As Boolean
    
    Err.Clear: On Error GoTo ExitFunc

    blnRet = False
    
    If Trim(Dir(strPathName$, vbDirectory)) <> vbNullString$ Then
        blnRet = True
    End If
    
ExitFunc:
    ExistPath = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetCommandLine
' 機　能：実行時のｺﾏﾝﾄﾞﾗｲﾝ引数を文字配列に取り込む
' 引　数：String() : 引数格納 文字配列
' 戻り値：Boolean  : 実行成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetCommandLine(ByRef ArgArray() As String) As Boolean
    Dim blnRet      As Boolean
    Dim strChar     As String
    Dim strLine     As String
    Dim blnArg      As Boolean
    Dim intLen      As Integer
    Dim intLp1      As Integer
    Dim intArgs     As Integer
    
    On Error GoTo FuncExit
    
    blnRet = False

    ReDim ArgArray(0)
    
    intArgs% = 0
    blnArg = False
    strLine$ = Trim$(Command())
    intLen% = Len(strLine$)
    
    For intLp1% = 1 To intLen%
        strChar$ = Mid(strLine$, intLp1%, 1)
        If (strChar$ <> " " And strChar$ <> vbTab) Then
            If Not blnArg Then
                intArgs% = intArgs% + 1
                blnArg = True
                ReDim Preserve ArgArray(0 To intArgs%)
            End If
            ArgArray(intArgs%) = ArgArray(intArgs%) & strChar$
        Else
            blnArg = False
        End If
    Next intLp1%

    blnRet = True
    
FuncExit:
    GetCommandLine = blnRet

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetSystemPath
' 機　能：ｼｽﾃﾑﾃﾞｨﾚｸﾄﾘの取得
' 引　数：なし
' 戻り値：String : ﾊﾟｽ文字列
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetSystemPath() As String
    Dim strBuff     As String * PATH_STRING_MAX
    Dim lngLen      As Long
    
    ' Windowsｼｽﾃﾑﾊﾟｽを取得
    lngLen& = GetSystemDirectory(strBuff$, Len(strBuff$))
    
    GetSystemPath$ = Left$(strBuff$, InStr(strBuff$, vbNullChar) - 1)
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetTopActiveWindow
' 機　能：最前面のｱｸﾃｨﾌﾞなｳｨﾝﾄﾞｳのﾊﾝﾄﾞﾙを取得
' 戻り値：Long : ｳｨﾝﾄﾞｳﾊﾝﾄﾞﾙ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetTopActiveWindow() As Long
    Dim lngRet  As Long
    
    lngRet& = 0&
    
    Call Err.Clear
    On Error Resume Next
    
    lngRet& = GetForegroundWindow()

ExitFunc:
    On Error GoTo 0
    GetTopActiveWindow& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetTreeUseByte
' 機　能：指定ﾌｫﾙﾀﾞ下の全てのﾌｫﾙﾀﾞ内の指定ﾜｲﾙﾄﾞｶｰﾄﾞに一致するﾌｧｲﾙの占める容量を取得
' 引　数：String : 対象ﾌｫﾙﾀﾞ
'         String : ﾌｧｲﾙﾜｲﾙﾄﾞｶｰﾄﾞ (省略時は "*.*" となる)
' 戻り値：Double : ﾊﾞｲﾄ数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetTreeUseByte(strTargetPath As String, Optional strTargetFile As String = "*.*") As Double
    Dim dblAns      As Double
    Dim strPath     As String
    Dim strTarget   As String
    Dim strList()   As String
    Dim strFindName As String
    Dim lngLp       As Long
    Dim lngHandle   As Long
    Dim lngCount    As Long
    Dim udtFindData As WIN32_FIND_DATA

    Call Err.Clear
    On Error GoTo ExitFunc

    dblAns = 0
    
    If Right$(strTargetPath$, 1) <> "\" Then
        strPath$ = strTargetPath$
        strTarget$ = strTargetPath$ & "\*.*"
    Else
        strPath$ = Left$(strTargetPath$, Len(strTargetPath$) - 1)
        strTarget$ = strTargetPath$ & "*.*"
    End If

    ' 該当ﾌｫﾙﾀﾞなし
    If Trim$(Dir$(strPath$, vbDirectory)) = vbNullString$ Then
        GoTo ExitFunc
    End If

    ' まずﾌｧｲﾙ全体を取得する
    dblAns = GetFilesUseByte(strPath$, strTargetFile$)
    
    lngHandle& = FindFirstFile(strTarget$, udtFindData)
    
    lngCount& = 0&
    If lngHandle& <> INVALID_HANDLE_VALUE Then
        Do
            strFindName$ = StrConv(udtFindData.cFileName, vbUnicode)
            
            If (udtFindData.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY) = FILE_ATTRIBUTE_DIRECTORY Then
                strFindName$ = Left(strFindName$, InStr(strFindName$, vbNullChar) - 1)
                If strFindName$ <> "." And strFindName$ <> ".." Then
                    lngCount = lngCount + 1&
                    ReDim Preserve strList(1& To lngCount&)
                    strList(lngCount&) = strPath$ & "\" & strFindName$
                End If
            End If
            
        Loop While FindNextFile(lngHandle&, udtFindData)
    End If

    FindClose lngHandle&
    
    If 0& < lngCount& Then
        For lngLp& = 1& To lngCount&
            dblAns = dblAns + GetTreeUseByte(strList(lngLp&), strTargetFile$)
        Next lngLp&
    End If
    
    Erase strList
    
    
ExitFunc:
    GetTreeUseByte = dblAns
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExtractFileExtend
' 機　能：譲渡されたﾌｧｲﾙ名をﾌｧｲﾙ名と拡張子に分解する
'         ﾌﾙﾊﾟｽ構造のﾌｧｲﾙ名の場合、ﾊﾟｽを含むﾌｧｲﾙ名と拡張子のみに分解する
' 引　数：String  : ﾌﾙﾊﾟｽ構造のﾌｧｲﾙ名 ( "SampleFile.txt" など )
'         String  : 受け取り用 ﾌｧｲﾙ名 ( "SampleFile" という具合 )
'         String  : 受け取り用 拡張子 ( "txt" という具合でﾋﾟﾘｵﾄﾞは含まない )
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExtractFileExtend(strFileName As String, _
                                  ByRef strRetFileName As String, _
                                  ByRef strRetFileExt As String) As Boolean
    Dim blnRet  As Boolean
    Dim strProc As String

    blnRet = False
    strProc$ = Trim$(strFileName$)
    strRetFileName$ = vbNullString$
    strRetFileExt$ = vbNullString$


    Err.Clear: On Error GoTo ExitFunc

    If strProc$ = vbNullString$ Then GoTo ExitFunc

    If InStr(1, strProc$, ".", vbTextCompare) < 1 Then
        strRetFileName$ = strProc$
    Else
        strRetFileName$ = Left$(strProc$, InStr(1, strProc$, ".", vbTextCompare) - 1)
        strRetFileExt$ = Mid$(strProc$, InStr(1, strProc$, ".", vbTextCompare) + 1)
    End If

    blnRet = True

ExitFunc:

    ExtractFileExtend = blnRet

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExtractFilePath
' 機　能：譲渡されたﾌﾙﾊﾟｽ構造のﾌｧｲﾙ名をﾊﾟｽとﾌｧｲﾙ名に分解する
'         但し、拡張子のないﾌｧｲﾙ名が含まれている文字列を指定した場合、
'         結果は未定である
' 引　数：String  : ﾌﾙﾊﾟｽ構造のﾌｧｲﾙ名
'         String  : 受け取り用 ﾊﾟｽ名
'         String  : 受け取り用 ﾌｧｲﾙ名
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExtractFilePath(strFileName As String, _
                                ByRef strRetPathName As String, _
                                ByRef strRetFileName As String) As Boolean
    Dim blnRet  As Boolean
    Dim strProc As String
    Dim strChar As String

    blnRet = False
    strProc$ = Trim$(strFileName$)
    strRetPathName$ = vbNullString$
    strRetFileName$ = vbNullString$

    Err.Clear: On Error GoTo ExitFunc

    If strProc$ = vbNullString$ Then GoTo ExitFunc

    Do
        strChar$ = Right$(strProc$, 1)
        If strChar$ <> "\" Then
            strRetFileName$ = strChar$ + strRetFileName$
        Else
            strRetPathName$ = Left$(strProc$, Len(strProc$) - 1)
            Exit Do
        End If
        strProc$ = Left$(strProc$, Len(strProc$) - 1)
    Loop Until strProc$ = vbNullString$

    If strRetFileName$ <> vbNullString$ Then
        If InStr(1, strRetFileName$, ".", vbTextCompare) < 1 Then
            If strRetPathName$ <> vbNullString$ Then
                strRetPathName$ = strRetPathName$ & "\"
            End If
            strRetPathName$ = strRetPathName$ & strRetFileName$
            strRetFileName$ = vbNullString$
        End If
    End If

    blnRet = True

ExitFunc:

    ExtractFilePath = blnRet

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetForeGround
' 機　能：指定ﾊﾝﾄﾞﾙを持つｳｨﾝﾄﾞｳを前景化する
' 引　数：Long : ｳｨﾝﾄﾞｳﾊﾝﾄﾞﾙ
' 戻り値：Boolean : 実行成否
' 備　考：ｱｲｺﾝ化されているｳｨﾝﾄﾞｳは復元され、HideｳｨﾝﾄﾞｳはShowされ、
'         最終的に必ず前面に出されてActivateする(固定はしない)
'         なお、他のｱﾌﾟﾘｹｰｼｮﾝでもﾊﾝﾄﾞﾙさえ一致すれば指定可能(ｱﾌﾟﾘ切替用途)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SetForeGround(lnghWnd As Long) As Boolean
    Dim blnRet  As Boolean
    
    blnRet = (IsIconic(lnghWnd&) <> 0)
    If blnRet Then
        Call OpenIcon(lnghWnd&)
    Else
        Call ShowWindow(lnghWnd&, 5)
    End If
    
    blnRet = (SetForegroundWindow(lnghWnd&) <> 0)
    
ExitFunc:
    SetForeGround = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetFormPosition
' 機　能：譲渡されたﾌｫｰﾑ型の表示位置を指定した場所へ移動する
' 引　数：Form    : 対象ﾌｫｰﾑ
'         Integer : 位置ｺｰﾄﾞ 0:中央 1:右上 2:右下 3:左下 4:左上
' 戻り値：なし
' 備  考：位置ｺｰﾄﾞの規定値は 0 である
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetFormPosition(objForm As Form, Optional intPos As Integer = 0)
    Dim sngClientWidth      As Single
    Dim sngClientHeight     As Single
    Dim sngScreenWidth      As Single
    Dim sngScreenHeight     As Single
    
    Err.Clear
    On Error GoTo ErrExit
    
    ' ﾌｫｰﾑ参照不可
    If (objForm Is Nothing) Then
        GoTo ErrExit
    End If
    
    ' ﾃﾞｽｸﾄｯﾌﾟ領域取得
    sngScreenWidth = Screen.Width
    sngScreenHeight = Screen.Height
    
    ' ﾌｫｰﾑｻｲｽﾞ取得
    sngClientWidth = objForm.Width
    sngClientHeight = objForm.Height
    
    ' 不可判定
    If sngScreenWidth < sngClientWidth Or sngScreenHeight < sngClientHeight Then
        GoTo ErrExit
    End If
    
    ' 位置振り分け
    Select Case intPos
    
        Case 1      ' 右上
            objForm.Top = 0
            objForm.Left = (sngScreenWidth - sngClientWidth)
            
        Case 2      ' 右下
            objForm.Top = (sngScreenHeight - sngClientHeight)
            objForm.Left = (sngScreenWidth - sngClientWidth)
            
        Case 3      ' 左下
            objForm.Top = (sngScreenHeight - sngClientHeight)
            objForm.Left = 0
            
        Case 4      ' 左上
            objForm.Top = 0
            objForm.Left = 0
            
        Case Else   ' 中央
            objForm.Top = ((sngScreenHeight - sngClientHeight) / 2)
            objForm.Left = ((sngScreenWidth - sngClientWidth) / 2)
            
    End Select
    
ErrExit:
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetFormZOrder
' 機　能：譲渡されたﾌｫｰﾑ型のZOder表示順を指定した場所へ移す
' 引　数：Form    : 対象ﾌｫｰﾑ
'         Integer : 位置ｺｰﾄﾞ 0:標準  1:最背面  2:前面  3:最前面
' 戻り値：なし
' 備  考：位置ｺｰﾄﾞの規定値は 0 である
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SetFormZOrder(ByRef objForm As Form, Optional ByVal intPos As Integer = 0) As Boolean
    Dim lngRet  As Long
    Dim lngHndl As Long
    
    Select Case intPos%
    
        Case 1      ' HWND_BOTTOM
            lngHndl& = 1&
            
        Case 2      ' HWND_TOP
            lngHndl& = 0&
            
        Case 3      ' HWND_TOPMOST
            lngHndl& = -1&
            
        Case Else   ' HWND_NOTOPMOST
            lngHndl& = -2&
            
    End Select
    
    lngRet& = SetWindowPos(objForm.hWnd, lngHndl&, 0, 0, 0, 0, &H1 + &H2)
    
    SetFormZOrder = (lngRet& <> 0&)

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetIniFileString
' 機　能：Iniﾌｧｲﾙﾚｺｰﾄﾞ文字配列中の指定ｾｸｼｮﾝ･ｴﾝﾄﾘにﾃﾞｰﾀ文字を埋め込む
'         (残念ながら対象行の;以降のｺﾒﾝﾄは消滅する)
' 引　数：String : ｾｸｼｮﾝ
'         String : ｴﾝﾄﾘ
'         String : ﾃﾞｰﾀ
'         String : Iniﾌｧｲﾙﾚｺｰﾄﾞ配列
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SetIniFileString(strSection As String, _
                                 strEntry As String, _
                                 strData As String, _
                                 ByRef strBuff() As String) As Boolean
    Dim blnRet          As Boolean
    Dim intFlag         As Integer
    Dim I1              As Integer
    Dim I2              As Integer
    Dim intLp1          As Integer
    Dim str1            As String
    Dim str2            As String

    Err.Clear: On Error GoTo ExitFunc

    blnRet = False
    intFlag% = 0

    For intLp1% = 1 To UBound(strBuff$)

        str1$ = Trim$(strBuff$(intLp1%))

        I1% = InStr(str1$, ";")
        If I1% = 1 Then
            str1$ = vbNullString$
        ElseIf I1% > 1 Then
            str1$ = Trim$(Mid$(str1$, 1, I1% - 1))
        End If

        If Len(str1$) > 0 Then
            If Mid$(str1$, 1, 1) = "[" Then
                ' SECTION
                If str1$ = strSection$ Then
                    intFlag% = 1
                Else
                    intFlag% = 0
                End If
            ElseIf intFlag% = 1 Then
                ' ENTRY
                I2% = InStr(str1$, "=")
                If I2% > 0 Then
                    str2$ = Trim$(Mid$(str1$, 1, (I2% - 1)))
                    If str2$ = strEntry$ Then
                        strBuff$(intLp1%) = str2$ & "=" & strData$
                        blnRet = True
                        Exit For
                    End If
                End If
            End If
        End If
    Next intLp1%
    
ExitFunc:

    SetIniFileString = blnRet

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：DecodeDateTime
' 機　能：Date型を年月日時分秒の各単位に分解
' 引　数：Date    : 日時
'         Integer : 年取得用変数
'         Integer : 月取得用変数
'         Integer : 日取得用変数
'         Integer : 時取得用変数
'         Integer : 分取得用変数
'         Integer : 秒取得用変数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub DecodeDateTime(dtmDateTime As Date, _
                          ByRef intYear As Integer, ByRef intMonth As Integer, ByRef intDay As Integer, _
                          ByRef intHour As Integer, ByRef intMinute As Integer, ByRef intSecond As Integer)

    intYear% = CInt(Format$(dtmDateTime, "yyyy"))
    intMonth% = CInt(Format$(dtmDateTime, "mm"))
    intDay% = CInt(Format$(dtmDateTime, "dd"))
    intHour% = CInt(Format$(dtmDateTime, "hh"))
    intMinute% = CInt(Format$(dtmDateTime, "nn"))
    intSecond% = CInt(Format$(dtmDateTime, "ss"))
    
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：DirectoryExists
' 機　能：指定された構造のﾌｫﾙﾀﾞが存在するか調べる
' 引　数：String  : ﾌｫﾙﾀﾞ構造
' 戻り値：Boolean : True:あり False:なし
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DirectoryExists(strPathName As String) As Boolean
    Dim blnRet      As Boolean
    
    Err.Clear: On Error GoTo ExitFunc

    blnRet = False
    
    If Trim$(Dir$(strPathName$, vbDirectory)) <> vbNullString$ Then
        blnRet = True
    End If
    
ExitFunc:
    
    DirectoryExists = blnRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：DivInt
' 機　能：Source値を Devide値で除算し除算結果の整数値部分のみを返す。
' 引　数：Source (任意の数式)
'         Devide (任意の数式)
' 戻り値：L& = Divint(15,4)  この時、L& は 3 である。
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DivInt(Source, Devide) As Integer
    
    If Devide <> 0 Then
        DivInt% = Fix(Int(Source) / Int(Devide))
    Else
        DivInt% = 0
    End If
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：EncodeDateTime
' 機　能：年月日時分秒を指定してDate型を生成
' 引　数：Integer : 年
'         Integer : 月
'         Integer : 日
'         Integer : 時
'         Integer : 分
'         Integer : 秒
' 戻り値：Date    : 指定された日時を表すDate型
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function EncodeDateTime(intYear As Integer, intMonth As Integer, intDay As Integer, _
                               intHour As Integer, intMinute As Integer, intSecond As Integer) As Date
    Dim dtmRet  As Date
    Dim strDate As String
    
    strDate$ = Format$(intYear%, "0000") & "/" & _
               Format$(intMonth%, "00") & "/" & _
               Format$(intDay%, "00") & " " & _
               Format$(intHour%, "00") & ":" & _
               Format$(intMinute%, "00") & ":" & _
               Format$(intSecond%, "00")
               
    dtmRet = CDate(strDate$)
    
    EncodeDateTime = dtmRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：FileRename
' 機　能：ﾌｧｲﾙ名を置き換える
' 引　数：String  : 現在のﾌｧｲﾙ名
'         String  : 置き換え後のﾌｧｲﾙ名
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function FileRename(ByVal strNowFileName As String, ByVal strNewFileName As String) As Boolean
    Dim blnRet  As Boolean
    
    Err.Clear: On Error GoTo ExitFunc

    blnRet = False
    
    If Trim$(Dir$(strNowFileName$, vbNormal)) = vbNullString$ Then
        GoTo ExitFunc:
    End If
    
    If Trim$(Dir$(strNewFileName$, vbNormal)) <> vbNullString$ Then
        GoTo ExitFunc:
    End If
    
    blnRet = MoveFile(strNowFileName$, strNewFileName$)
    
ExitFunc:

    FileRename = blnRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ForceDirectories
' 機　能：指定された構造のﾌｫﾙﾀﾞを一括して作る
' 引　数：String  : ﾌｫﾙﾀﾞ構造
' 戻り値：Boolean : 成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ForceDirectories(strPath As String) As Boolean
    Dim blnRet      As Boolean
    Dim blnChFlag   As Boolean
    Dim strCurrent  As String
    Dim pList       As StringListClass
    
    Err.Clear: On Error GoTo ExitFunc

    blnRet = False
    
    If Trim$(Dir$(strPath$, vbDirectory)) <> "" Then
        blnRet = True
        GoTo ExitFunc
    End If
    
    strCurrent$ = CurDir$
    
    Set pList = New StringListClass
    
    pList.Delimiter$ = "\"
    pList.CommaText$ = Trim$(strPath$)
    
    pList.Strings$(0) = pList.Strings$(0) + "\"
    If (Left(pList.Strings$(0), 2) Like "*:") Then
        ChDrive Left(pList.Strings$(0), 1)
        ChDir Left(pList.Strings$(0), 3)
    Else
        ChDir pList.Strings$(0)
    End If
    pList.Delete 0
    
    Do While (0 < pList.Count)
        If Trim$(Dir$(pList.Strings$(0), vbDirectory)) = vbNullString$ Then
            MkDir pList.Strings$(0)
        End If
        ChDir pList.Strings$(0)
        pList.Delete 0
    Loop
    
    Set pList = Nothing
    
    ChDrive Left(strCurrent$, 1)
    ChDir strCurrent$
    
    blnRet = True
    
ExitFunc:
    
    ForceDirectories = blnRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetDriveFreeByte
' 機　能：２Gを超えるﾃﾞｨｽｸの残り容量を調べる
' 引　数：String : ﾄﾞﾗｲﾌﾞ名
' 戻り値：Double : 総ﾊﾞｲﾄ数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetDriveFreeByte(ByVal strDrive As String) As Double
    Dim blnRet              As Boolean
    Dim dblAns              As Double
    Dim dwSectorsPerCluster As Long
    Dim dwBytesPerSector    As Long
    Dim dwFreeClusters      As Long
    Dim dwClusters          As Long

    blnRet = GetDiskFreeSpace(strDrive$, _
                              dwSectorsPerCluster&, _
                              dwBytesPerSector&, _
                              dwFreeClusters&, _
                              dwClusters&)
    
    If blnRet = False Then
        dblAns# = 0
    Else
        dblAns# = CDbl(dwFreeClusters&) * CDbl((dwSectorsPerCluster& * dwBytesPerSector&))
    End If
    
    GetDriveFreeByte = dblAns#

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetMaxDayByMonth
' 機　能：指定年月の月末日を算出
' 引　数：Date : 年月(年月日時分秒でも良い)
' 戻り値：Integer : 例外を除いて 28,29,30,31のいずれか
'
' 例:GetMaxDayByMonth("2000/02/01") = 29
'    GetMaxDayByMonth("2001/02/01") = 28 など
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetMaxDayByMonth(dtmMonth As Date) As Integer
    Dim intRet      As Integer
    Dim strValue    As String
    Dim dtmValue    As Date
    
    Err.Clear
    On Error GoTo FuncExit
    
    intRet% = 0
    strValue$ = Format(dtmMonth, "YYYY/MM") & "/01 00:00:00"
    dtmValue = DateAdd("M", 1, CDate(strValue$))
    dtmValue = DateAdd("d", -1, dtmValue)
    
    intRet% = DatePart("d", dtmValue)
    
FuncExit:
    GetMaxDayByMonth% = intRet%
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：DeleteAllFile
' 機　能：指定ﾌｫﾙﾀﾞ内の全てのﾌｧｲﾙを削除(ﾌｫﾙﾀﾞ内のﾌｫﾙﾀﾞは削除されない)
' 引　数：String  : 対象ﾌｫﾙﾀﾞ
' 戻り値：Boolean : 成否
'
' ※重要※
'   指定ﾌｫﾙﾀﾞ下のﾌｧｲﾙは必ず消滅しますので重要なﾃﾞｰﾀを破壊しないように
'   慎重に使用してください
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DeleteAllFile(strTargetPath As String) As Boolean
    Dim blnRet      As Boolean
    Dim blnAns      As Boolean
    Dim strPath     As String
    Dim strTarget   As String
    Dim strList()   As String
    Dim strFindName As String
    Dim lngLp       As Long
    Dim lngHandle   As Long
    Dim lngCount    As Long
    Dim lngAttr     As Long
    Dim udtFindData As WIN32_FIND_DATA

    Err.Clear: On Error GoTo ExitFunc

    blnRet = False
    
    If Right$(strTargetPath$, 1) <> "\" Then
        strPath$ = strTargetPath$
        strTarget$ = strTargetPath$ & "\*.*"
    Else
        strPath$ = Left$(strTargetPath$, Len(strTargetPath$) - 1)
        strTarget$ = strTargetPath$ & "*.*"
    End If

    ' 該当ﾌｫﾙﾀﾞなし
    If Trim$(Dir$(strPath$, vbDirectory)) = vbNullString$ Then
        GoTo ExitFunc
    End If

    lngHandle& = FindFirstFile(strTarget$, udtFindData)
    
    lngCount& = 0&
    If lngHandle& <> INVALID_HANDLE_VALUE Then
        Do
            strFindName$ = StrConv(udtFindData.cFileName, vbUnicode)
            
            If (udtFindData.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
                strFindName$ = Left$(strFindName$, InStr(strFindName, vbNullChar) - 1)
                If strFindName$ <> "." And strFindName$ <> ".." Then
                    lngCount& = lngCount& + 1&
                    ReDim Preserve strList(1 To lngCount&)
                    strList$(lngCount&) = strPath$ & "\" & strFindName$
                End If
            End If
            
        Loop While FindNextFile(lngHandle&, udtFindData)
    End If

    FindClose lngHandle&
    
    If 0& < lngCount& Then
        For lngLp& = 1& To lngCount&
            
            lngAttr& = GetFileAttributes(strList$(lngLp&))
            lngAttr& = (lngAttr& And (Not FILE_ATTRIBUTE_READONLY))
            lngAttr& = (lngAttr& And (Not FILE_ATTRIBUTE_SYSTEM))
            SetFileAttributes strList$(lngLp&), lngAttr&
            Kill strList$(lngLp&)
            
        Next lngLp&
        
    End If

    Erase strList$
    
    blnRet = True
    
ExitFunc:

    DeleteAllFile = blnRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：DeleteAllFileEx
' 機　能：指定ﾌｫﾙﾀﾞ内の全てのﾌｧｲﾙを削除(ﾌｫﾙﾀﾞ内のﾌｫﾙﾀﾞは削除されない)
' 引　数：String  : 対象ﾌｫﾙﾀﾞ
' 戻り値：Boolean : 成否
'
' ※重要※
'   指定ﾌｫﾙﾀﾞ下のﾌｧｲﾙは必ず消滅しますので重要なﾃﾞｰﾀを破壊しないように
'   慎重に使用してください
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DeleteAllFileEx(strTargetPath As String) As Boolean
    Dim blnRet      As Boolean
    Dim blnAns      As Boolean
    Dim strPath     As String
    Dim strTarget   As String
    Dim strList()   As String
    Dim strFindName As String
    Dim lngLp       As Long
    Dim lngHandle   As Long
    Dim lngCount    As Long
    Dim lngAttr     As Long
    Dim udtFindData As WIN32_FIND_DATA

    Err.Clear: On Error GoTo ExitFunc

    blnRet = False
    
    If Right$(strTargetPath$, 1) <> "\" Then
        strPath$ = strTargetPath$
        strTarget$ = strTargetPath$ & "\*.*"
    Else
        strPath$ = Left$(strTargetPath$, Len(strTargetPath$) - 1)
        strTarget$ = strTargetPath$ & "*.*"
    End If

    ' 該当ﾌｫﾙﾀﾞなし
    If Trim$(Dir$(strPath$, vbDirectory)) = vbNullString$ Then
        GoTo ExitFunc
    End If

    lngHandle& = FindFirstFile(strTarget$, udtFindData)
    
    lngCount& = 0&
    If lngHandle& <> INVALID_HANDLE_VALUE Then
        Do
            strFindName$ = StrConv(udtFindData.cFileName, vbUnicode)
            
            If (udtFindData.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
                strFindName$ = Left$(strFindName$, InStr(strFindName, vbNullChar) - 1)
                If strFindName$ <> "." And strFindName$ <> ".." Then
                    lngCount& = lngCount& + 1&
                    ReDim Preserve strList(1 To lngCount&)
                    strList$(lngCount&) = strPath$ & "\" & strFindName$
                End If
            End If
            
        Loop While FindNextFile(lngHandle&, udtFindData)
    End If

    FindClose lngHandle&
    
    If 0& < lngCount& Then
        For lngLp& = 1 To lngCount&
            
            blnAns = False
            lngAttr& = GetFileAttributes(strList$(lngLp&))
            If (lngAttr& And FILE_ATTRIBUTE_READONLY) = FILE_ATTRIBUTE_READONLY Then
                blnAns = True
                lngAttr& = (lngAttr& And (Not FILE_ATTRIBUTE_READONLY))
            End If
            If (lngAttr& And FILE_ATTRIBUTE_SYSTEM) = FILE_ATTRIBUTE_SYSTEM Then
                blnAns = True
                lngAttr& = (lngAttr& And (Not FILE_ATTRIBUTE_SYSTEM))
            End If
            If (lngAttr& And FILE_ATTRIBUTE_HIDDEN) = FILE_ATTRIBUTE_HIDDEN Then
                blnAns = True
                lngAttr& = (lngAttr& And (Not FILE_ATTRIBUTE_HIDDEN))
            End If
            If blnAns Then
                SetFileAttributes strList$(lngLp&), lngAttr&
            End If
            
            Kill strList$(lngLp&)
            
        Next lngLp&
        
    End If

    Erase strList$
    
    blnRet = True
    
ExitFunc:

    DeleteAllFileEx = blnRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：DeleteSubTree
' 機　能：指定ﾌｫﾙﾀﾞ内の全てのｻﾌﾞﾌｫﾙﾀﾞを削除(ｻﾌﾞﾌｫﾙﾀﾞ内のﾌｫﾙﾀﾞも削除される)
' 引　数：String  : 対象ﾌｫﾙﾀﾞ
' 戻り値：Boolean : 成否
'
' ※重要※
'   指定ﾌｫﾙﾀﾞ下のﾌｫﾙﾀﾞとﾌｧｲﾙは必ず消滅しますので重要なﾃﾞｰﾀを破壊しないように
'   慎重に使用してください
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DeleteSubTree(strTargetPath As String) As Boolean
    Dim blnRet      As Boolean
    Dim blnAns      As Boolean
    Dim strPath     As String
    Dim strTarget   As String
    Dim strList()   As String
    Dim strFindName As String
    Dim lngLp       As Long
    Dim lngHandle   As Long
    Dim lngCount    As Long
    Dim lngAttr     As Long
    Dim udtFindData As WIN32_FIND_DATA

    Err.Clear: On Error GoTo ExitFunc

    blnRet = False
    
    If Right$(strTargetPath$, 1) <> "\" Then
        strPath$ = strTargetPath$
        strTarget$ = strTargetPath$ & "\*.*"
    Else
        strPath$ = Left$(strTargetPath$, Len(strTargetPath$) - 1)
        strTarget$ = strTargetPath$ & "*.*"
    End If

    ' 該当ﾌｫﾙﾀﾞなし
    If Trim$(Dir$(strPath$, vbDirectory)) = vbNullString$ Then
        GoTo ExitFunc
    End If

    ' まずﾌｧｲﾙを全滅させる
    blnAns = DeleteAllFile(strPath$)
    If Not blnAns Then
        GoTo ExitFunc
    End If
    
    lngHandle& = FindFirstFile(strTarget$, udtFindData)
    
    lngCount& = 0&
    If lngHandle& <> INVALID_HANDLE_VALUE Then
        Do
            strFindName$ = StrConv(udtFindData.cFileName, vbUnicode)
            
            If (udtFindData.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY) = FILE_ATTRIBUTE_DIRECTORY Then
                strFindName$ = Left$(strFindName$, InStr(strFindName, vbNullChar) - 1)
                If strFindName$ <> "." And strFindName$ <> ".." Then
                    lngCount& = lngCount& + 1&
                    ReDim Preserve strList(1 To lngCount&)
                    strList$(lngCount&) = strPath$ & "\" & strFindName$
                End If
            End If
            
        Loop While FindNextFile(lngHandle&, udtFindData)
    End If

    FindClose lngHandle&
    
    If 0& < lngCount& Then
        For lngLp& = 1 To lngCount&
            
            lngAttr& = GetFileAttributes(strList$(lngLp&))
            lngAttr& = (lngAttr& And (Not FILE_ATTRIBUTE_READONLY))
            lngAttr& = (lngAttr& And (Not FILE_ATTRIBUTE_SYSTEM))
            SetFileAttributes strList$(lngLp&), lngAttr&
            blnAns = DeleteTree(strList$(lngLp&))
            If Not blnAns Then GoTo ExitFunc
            
        Next lngLp&
        
    End If
    
    strFindName$ = Dir$(strPath$)   ' これやらないとﾌｫﾙﾀﾞが空になった直後は記憶が残っているらしい
    
    Erase strList$
    
    blnRet = True

ExitFunc:
    DeleteSubTree = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：DeleteSubTreeEx
' 機　能：指定ﾌｫﾙﾀﾞ内の全てのｻﾌﾞﾌｫﾙﾀﾞを削除(ｻﾌﾞﾌｫﾙﾀﾞ内のﾌｫﾙﾀﾞも削除される)
' 引　数：String  : 対象ﾌｫﾙﾀﾞ
' 戻り値：Boolean : 成否
'
' ※重要※
'   指定ﾌｫﾙﾀﾞ下のﾌｫﾙﾀﾞとﾌｧｲﾙは必ず消滅しますので重要なﾃﾞｰﾀを破壊しないように
'   慎重に使用してください
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DeleteSubTreeEx(strTargetPath As String) As Boolean
    Dim blnRet      As Boolean
    Dim blnAns      As Boolean
    Dim strPath     As String
    Dim strTarget   As String
    Dim strList()   As String
    Dim strFindName As String
    Dim lngLp       As Long
    Dim lngHandle   As Long
    Dim lngCount    As Long
    Dim lngAttr     As Long
    Dim udtFindData As WIN32_FIND_DATA

    Err.Clear: On Error GoTo ExitFunc

    blnRet = False
    
    If Right$(strTargetPath$, 1) <> "\" Then
        strPath$ = strTargetPath$
        strTarget$ = strTargetPath$ & "\*.*"
    Else
        strPath$ = Left$(strTargetPath$, Len(strTargetPath$) - 1)
        strTarget$ = strTargetPath$ & "*.*"
    End If

    ' 該当ﾌｫﾙﾀﾞなし
    If Trim$(Dir$(strPath$, vbDirectory)) = vbNullString$ Then
        GoTo ExitFunc
    End If

    ' まずﾌｧｲﾙを全滅させる
    blnAns = DeleteAllFileEx(strPath$)
    If Not blnAns Then
        GoTo ExitFunc
    End If
    
    lngHandle& = FindFirstFile(strTarget$, udtFindData)
    
    lngCount& = 0&
    If lngHandle& <> INVALID_HANDLE_VALUE Then
        Do
            strFindName$ = StrConv(udtFindData.cFileName, vbUnicode)
            
            If (udtFindData.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY) = FILE_ATTRIBUTE_DIRECTORY Then
                strFindName$ = Left$(strFindName$, InStr(strFindName, vbNullChar) - 1)
                If strFindName$ <> "." And strFindName$ <> ".." Then
                    lngCount& = lngCount& + 1&
                    ReDim Preserve strList(1 To lngCount&)
                    strList$(lngCount&) = strPath$ & "\" & strFindName$
                End If
            End If
            
        Loop While FindNextFile(lngHandle&, udtFindData)
    End If

    FindClose lngHandle&
    
    If 0& < lngCount& Then
        For lngLp& = 1 To lngCount&
            
            blnAns = False
            lngAttr& = GetFileAttributes(strList$(lngLp&))
            If (lngAttr& And FILE_ATTRIBUTE_READONLY) = FILE_ATTRIBUTE_READONLY Then
                blnAns = True
                lngAttr& = (lngAttr& And (Not FILE_ATTRIBUTE_READONLY))
            End If
            If (lngAttr& And FILE_ATTRIBUTE_SYSTEM) = FILE_ATTRIBUTE_SYSTEM Then
                blnAns = True
                lngAttr& = (lngAttr& And (Not FILE_ATTRIBUTE_SYSTEM))
            End If
            If (lngAttr& And FILE_ATTRIBUTE_HIDDEN) = FILE_ATTRIBUTE_HIDDEN Then
                blnAns = True
                lngAttr& = (lngAttr& And (Not FILE_ATTRIBUTE_HIDDEN))
            End If
            If blnAns Then
                SetFileAttributes strList$(lngLp&), lngAttr&
            End If
            
            blnAns = DeleteTreeEx(strList$(lngLp&))
            If Not blnAns Then GoTo ExitFunc
            
        Next lngLp&
        
    End If
    
    strFindName$ = Dir$(strPath$)   ' これやらないとﾌｫﾙﾀﾞが空になった直後は記憶が残っているらしい
    
    Erase strList$
    
    blnRet = True

ExitFunc:
    DeleteSubTreeEx = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：DeleteTree
' 機　能：指定ﾌｫﾙﾀﾞを含む、それ以下のﾌｫﾙﾀﾞとﾌｧｲﾙを一斉に削除
' 引　数：String : 対象ﾌｫﾙﾀﾞ
' 戻り値：Boolean : 成否
'
' ※重要※
'   指定ﾌｫﾙﾀﾞ下はｻﾌﾞﾌｫﾙﾀﾞも含めて全てのﾌｧｲﾙが必ず消滅しますので
'   重要なﾃﾞｰﾀを破壊しないように慎重に使用してください
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DeleteTree(strTargetPath As String) As Boolean
    Dim blnRet      As Boolean
    Dim blnAns      As Boolean
    Dim strPath     As String
    Dim strTarget   As String
    Dim strList()   As String
    Dim strFindName As String
    Dim lngLp       As Long
    Dim lngHandle   As Long
    Dim lngCount    As Long
    Dim lngAttr     As Long
    Dim udtFindData As WIN32_FIND_DATA

    Err.Clear: On Error GoTo ExitFunc

    blnRet = False
    
    If Right$(strTargetPath$, 1) <> "\" Then
        strPath$ = strTargetPath$
        strTarget$ = strTargetPath$ & "\*.*"
    Else
        strPath$ = Left$(strTargetPath$, Len(strTargetPath$) - 1)
        strTarget$ = strTargetPath$ & "*.*"
    End If

    ' 該当ﾌｫﾙﾀﾞなし
    If Trim$(Dir$(strPath$, vbDirectory)) = vbNullString$ Then
        GoTo ExitFunc
    End If

    ' まずﾌｧｲﾙを全滅させる
    blnAns = DeleteAllFile(strPath$)
    If Not blnAns Then
        GoTo ExitFunc
    End If
    
    lngHandle& = FindFirstFile(strTarget$, udtFindData)
    
    lngCount& = 0&
    If lngHandle& <> INVALID_HANDLE_VALUE Then
        Do
            strFindName$ = StrConv(udtFindData.cFileName, vbUnicode)
            
            If (udtFindData.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY) = FILE_ATTRIBUTE_DIRECTORY Then
                strFindName$ = Left$(strFindName$, InStr(strFindName, vbNullChar) - 1)
                If strFindName$ <> "." And strFindName$ <> ".." Then
                    lngCount& = lngCount& + 1&
                    ReDim Preserve strList(1 To lngCount&)
                    strList$(lngCount&) = strPath$ & "\" & strFindName$
                End If
            End If
            
        Loop While FindNextFile(lngHandle&, udtFindData)
    End If

    FindClose lngHandle&
    
    If 0& < lngCount& Then
        For lngLp& = 1 To lngCount&
            
            lngAttr& = GetFileAttributes(strList$(lngLp&))
            lngAttr& = (lngAttr& And (Not FILE_ATTRIBUTE_READONLY))
            lngAttr& = (lngAttr& And (Not FILE_ATTRIBUTE_SYSTEM))
            SetFileAttributes strList$(lngLp&), lngAttr&
            blnAns = DeleteTree(strList$(lngLp&))
            If Not blnAns Then GoTo ExitFunc
            
        Next lngLp&
        
    End If
    
    strFindName$ = Dir$(strPath$)   ' これやらないとﾌｫﾙﾀﾞが空になった直後は記憶が残っているらしい
    
    RmDir strPath$

    Erase strList$
    
    blnRet = True

ExitFunc:

    DeleteTree = blnRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：DeleteTreeEx
' 機　能：指定ﾌｫﾙﾀﾞを含む、それ以下のﾌｫﾙﾀﾞとﾌｧｲﾙを一斉に削除
' 引　数：String : 対象ﾌｫﾙﾀﾞ
' 戻り値：Boolean : 成否
'
' ※重要※
'   指定ﾌｫﾙﾀﾞ下はｻﾌﾞﾌｫﾙﾀﾞも含めて全てのﾌｧｲﾙが必ず消滅しますので
'   重要なﾃﾞｰﾀを破壊しないように慎重に使用してください
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DeleteTreeEx(strTargetPath As String) As Boolean
    Dim blnRet      As Boolean
    Dim blnAns      As Boolean
    Dim strPath     As String
    Dim strTarget   As String
    Dim strList()   As String
    Dim strFindName As String
    Dim lngLp       As Long
    Dim lngHandle   As Long
    Dim lngCount    As Long
    Dim lngAttr     As Long
    Dim udtFindData As WIN32_FIND_DATA

    Err.Clear: On Error GoTo ExitFunc

    blnRet = False
    
    If Right$(strTargetPath$, 1) <> "\" Then
        strPath$ = strTargetPath$
        strTarget$ = strTargetPath$ & "\*.*"
    Else
        strPath$ = Left$(strTargetPath$, Len(strTargetPath$) - 1)
        strTarget$ = strTargetPath$ & "*.*"
    End If

    ' 該当ﾌｫﾙﾀﾞなし
    If Trim$(Dir$(strPath$, vbDirectory)) = vbNullString$ Then
        GoTo ExitFunc
    End If

    ' まずﾌｧｲﾙを全滅させる
    blnAns = DeleteAllFileEx(strPath$)
    If Not blnAns Then
        GoTo ExitFunc
    End If
    
    lngHandle& = FindFirstFile(strTarget$, udtFindData)
    
    lngCount& = 0&
    If lngHandle& <> INVALID_HANDLE_VALUE Then
        Do
            strFindName$ = StrConv(udtFindData.cFileName, vbUnicode)
            
            If (udtFindData.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY) = FILE_ATTRIBUTE_DIRECTORY Then
                strFindName$ = Left$(strFindName$, InStr(strFindName, vbNullChar) - 1)
                If strFindName$ <> "." And strFindName$ <> ".." Then
                    lngCount& = lngCount& + 1&
                    ReDim Preserve strList(1 To lngCount&)
                    strList$(lngCount&) = strPath$ & "\" & strFindName$
                End If
            End If
            
        Loop While FindNextFile(lngHandle&, udtFindData)
    End If

    FindClose lngHandle&
    
    If 0& < lngCount& Then
        For lngLp& = 1 To lngCount&
            
            blnAns = False
            lngAttr& = GetFileAttributes(strList$(lngLp&))
            If (lngAttr& And FILE_ATTRIBUTE_READONLY) = FILE_ATTRIBUTE_READONLY Then
                blnAns = True
                lngAttr& = (lngAttr& And (Not FILE_ATTRIBUTE_READONLY))
            End If
            If (lngAttr& And FILE_ATTRIBUTE_SYSTEM) = FILE_ATTRIBUTE_SYSTEM Then
                blnAns = True
                lngAttr& = (lngAttr& And (Not FILE_ATTRIBUTE_SYSTEM))
            End If
            If (lngAttr& And FILE_ATTRIBUTE_HIDDEN) = FILE_ATTRIBUTE_HIDDEN Then
                blnAns = True
                lngAttr& = (lngAttr& And (Not FILE_ATTRIBUTE_HIDDEN))
            End If
            If blnAns Then
                SetFileAttributes strList$(lngLp&), lngAttr&
            End If
            blnAns = DeleteTreeEx(strList$(lngLp&))
            If Not blnAns Then GoTo ExitFunc
            
        Next lngLp&
        
    End If
    
    strFindName$ = Dir$(strPath$)   ' これやらないとﾌｫﾙﾀﾞが空になった直後は記憶が残っているらしい
    
    RmDir strPath$

    Erase strList$
    
    blnRet = True

ExitFunc:

    DeleteTreeEx = blnRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetShowWindow
' 機　能：指定ﾊﾝﾄﾞﾙのｳｨﾝﾄﾞｳに表示ﾊﾟﾗﾒｰﾀを設定します
' 引　数：Long : 対象ｳｨﾝﾄﾞｳﾊﾝﾄﾞﾙ
'         long : ﾊﾟﾗﾒｰﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SetShowWindow(lnghWnd As Long, Optional lngSwMode As Long = 5)
    Dim lngRet  As Long
    
    Call Err.Clear
    On Error Resume Next
    
    lngRet& = ShowWindow(lnghWnd&, lngSwMode&)

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetSystemDate
' 機　能：引き渡された文字列群をｼｽﾃﾑｸﾛｯｸICに書き込みます
' 引　数：String  : 8byteの文字列 ("20070123"など)
' 戻り値：Boolean : 実行成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Function SetSystemDate(Da As String) As Boolean
    Dim S1 As String, S2 As String

    Err = 0
    On Error Resume Next

    If Len(Da$) = 6 Then
        If CInt(Mid$(Da$, 1, 2)) >= 0 And 50 >= CInt(Mid$(Da$, 1, 2)) Then
            S1$ = "20" & Mid$(Da$, 1, 2) & "/" & Mid$(Da$, 3, 2) & "/" & Mid$(Da$, 5, 2)
        Else
            S1$ = "19" & Mid$(Da$, 1, 2) & "/" & Mid$(Da$, 3, 2) & "/" & Mid$(Da$, 5, 2)
        End If
    Else
        S1$ = Mid$(Da$, 1, 4) & "/" & Mid$(Da$, 5, 2) & "/" & Mid$(Da$, 7, 2)
    End If

    'DATEを書き込みます。
    Date$ = S1$

    If Err = 0 Then
        SetSystemDate = True
    Else
        SetSystemDate = False
    End If

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetSystemTime
' 機　能：引き渡された文字列群をｼｽﾃﾑｸﾛｯｸICに書き込みます
' 引　数：String  : 6byteの文字列 ("090000"など)
' 戻り値：Boolean : 実行成否
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Function SetSystemTime(Ti As String) As Boolean
    Dim S1 As String, S2 As String

    Err = 0
    On Error Resume Next

    S1$ = Mid$(Ti$, 1, 2) & ":" & Mid$(Ti$, 3, 2) & ":" & Mid$(Ti$, 5, 2)

    'TIMEを書き込みます。
    time$ = S1$

    If Err = 0 Then
        SetSystemTime = True
    Else
        SetSystemTime = False
    End If

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：StringDevider
' 機  能：括り文字を加味して文字列の指定記号による分割を行う
' 引  数：String  : 入力ﾃﾞｰﾀ
'         Integer : 分割指定文字ｺｰﾄﾞ(制御ｺｰﾄﾞ以外であれば全角でも可)
'         String  : 分割指定文字の左辺の結果値
'         String  : 分割指定文字の右辺の結果値
'         Long    : 括り文字ｵﾌﾟｼｮﾝ (ここで指定した括り文字を発見した場合、対応する括り文字が登場するまで分割を無視する)
' 戻り値：Boolean : 成否
' 備  考：本関数は以下のようなﾗｲﾝ文を適切に左辺と右辺へ分離する事を目的としている。
'         「Entry = "AAA;BBB"   ; Comment」
'         この文の場合、";" 記号により「Entry = "AAA;BBB"   」と「 Comment」に分割する。
'         これは通常のInstr関数では ";" 記号を探すと前方の"AAA;BBB"部で検出されてしまう事に対応する手段である。
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function StringDevider(strSource As String, _
                              intDevChrAsc As Integer, _
                              strAnsL As String, _
                              strAnsR As String, _
                              Optional strTieChar As String = """", _
                              Optional blnExistFlag As Boolean) As Boolean
    Dim blnRet      As Boolean
    Dim strExp      As String
    Dim strExpL     As String
    Dim strExpR     As String
    Dim intPos      As Integer
    Dim intTie      As Integer
    
    blnRet = False
    
    If (&H0 <= intDevChrAsc% And intDevChrAsc% <= &H1F) Or _
       (&H7F <= intDevChrAsc% And intDevChrAsc% <= &HA0) Or _
       (&HE0 <= intDevChrAsc% And intDevChrAsc% <= &HFF) Then
        GoTo ExitFunc   ' 制御ｺｰﾄﾞによる分割指定はNG
    End If
    
    If (&H0 <= Asc(strTieChar$) And Asc(strTieChar$) <= &H1F) Or _
       (&H7F <= Asc(strTieChar$) And Asc(strTieChar$) <= &HA0) Or _
       (&HE0 <= Asc(strTieChar$) And Asc(strTieChar$) <= &HFF) Then
        GoTo ExitFunc   ' 制御ｺｰﾄﾞによる括り文字はNG
    End If
    
    intPos% = 1
    Do While intPos% <= Len(strSource$)
    
        strExp$ = Mid(strSource$, intPos%, 1)
        
        If intTie% = 0 Then
            If strExp$ = strTieChar$ Then
                intTie% = 1
                strExpL$ = strExpL$ & strExp$
                strExp$ = vbNullString$
            End If
        Else
            If strExp$ = strTieChar$ Then
                intTie% = 0
                strExpL$ = strExpL$ & strExp$
                strExp$ = vbNullString$
            End If
        End If
        
        If strExp$ <> vbNullString$ Then
            If intTie% <> 0 Then
                strExpL$ = strExpL$ & strExp$
            Else
                If Asc(strExp$) <> intDevChrAsc% Then
                    strExpL$ = strExpL$ & strExp$
                Else
                    strExpR$ = Mid(strSource$, (intPos% + 1))
                    blnExistFlag = True
                    Exit Do
                End If
            End If
        End If
        
        intPos% = intPos% + 1
    Loop
    
    If intTie% <> 0 Then
        strExpL$ = vbNullString$
        strExpR$ = vbNullString$
        GoTo ExitFunc   ' 括り文字の途中で終了
    End If
    
    blnRet = True   ' OK
    
ExitFunc:
    strAnsL$ = strExpL$
    strAnsR$ = strExpR$
    StringDevider = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：StringMixer
' 機  能：文字列の合成演算を行う
' 引  数：String : 入力ﾃﾞｰﾀ
'         Long   : 転送元ｵﾌｾｯﾄ位置
'         String : 転送ﾊﾟﾀｰﾝ
'         String : 出力ﾃﾞｰﾀ元本
'         Long   : 転送先ｵﾌｾｯﾄ位置
'         String : 結果文字列を格納する変数
' 戻り値：Long   : 結果 0:成功 n:失敗
' 備  考：
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function StringMixer(ByVal strSource As String, ByVal lngSourceOffset As Long, ByVal strMixPattern As String, ByVal strMixTarget As String, ByVal lngTargetOffset As Long, ByRef strResult As String) As Long
    Dim lngRet              As Long
    Dim lngInLen            As Long
    Dim lngPtnLen           As Long
    Dim lngOutLen           As Long
    Dim lngLp1              As Long
    Dim lngLp2              As Long
    Dim lngInPos            As Long
    Dim lngOutPos           As Long
    Dim bytInArray()        As Byte
    Dim bytPtnArray()       As Byte
    Dim bytOutArray()       As Byte
        
    lngInLen& = ByteArrayFromStr(strSource$, bytInArray)
    If lngInLen& <= lngSourceOffset& Then
        lngRet& = 1&      ' 入力ﾃﾞｰﾀより転送元ｵﾌｾｯﾄ値が大きい
        GoTo FuncExit
    End If
        
    lngPtnLen& = ByteArrayFromStr(strMixPattern$, bytPtnArray)
    If lngPtnLen& < 1& Then
        lngRet& = 2&      ' 転送ﾊﾟﾀｰﾝなし
        GoTo FuncExit
    End If
    
    lngOutLen& = ByteArrayFromStr(strMixTarget$, bytOutArray)
    If lngOutLen& < 1& Then
        ReDim bytOutArray(0)
    End If
    
    lngLp1& = 0&
    Do While (lngLp1& < lngPtnLen&)
        
        If bytPtnArray(lngLp1&) < &H30 Or &H39 < bytPtnArray(lngLp1&) Then
            lngRet& = 3&      ' 転送ﾊﾟﾀｰﾝ異常
            GoTo FuncExit
        End If
    
        lngInPos& = lngSourceOffset& + lngLp1&
        
        If lngInLen& <= lngInPos& Then
            lngRet& = 4&      ' 入力ﾃﾞｰﾀが足りない
            GoTo FuncExit
        End If
        
        lngOutPos& = lngTargetOffset& + CLng((bytPtnArray(lngLp1&) - &H30))
        
        If lngOutLen& <= lngOutPos& Then
            ReDim Preserve bytOutArray(lngOutPos&)
            lngLp2& = lngOutLen&
            lngOutLen& = lngOutPos& + 1&
            Do While (lngLp2& < lngOutPos&)
                bytOutArray(lngLp2&) = &H20
                lngLp2& = lngLp2& + 1&
            Loop
        End If
        
        bytOutArray(lngOutPos&) = bytInArray(lngInPos&)
        
        lngLp1& = lngLp1& + 1&
    Loop
    
    If 0& < lngOutLen& Then
        strResult$ = ByteArrayToStr(bytOutArray)
    End If
    
    lngRet& = 0&
        
FuncExit:
    Erase bytInArray
    Erase bytPtnArray
    Erase bytOutArray
    StringMixer& = lngRet&
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：StringToCenter
' 機  能：文字列を指定長へ伸ばし、元々の文字列を中央に配置する(ｾﾝﾀﾘﾝｸﾞ動作です)
' 引  数：String  : 入力文字列
'         Integer : 結果文字列長の指定(半角単位)
' 戻り値：String : 結果文字列
' 備  考：指定長が入力文字列より短い場合、入力文字がそのまま返されます
'         中央に寄り切れない場合、左へ1桁ずれます
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function StringToCenter(ByVal strSource As String, ByVal intTragetLen) As String
    Dim intLt   As Integer
    Dim intRt   As Integer
    Dim lngLen  As Long
    Dim strRet  As String
    
    strRet$ = strSource$
    lngLen& = Me.HalfLen(strSource$)
    If intTragetLen <= lngLen& Then
        GoTo ExitFunc
    End If
    
    intLt% = (intTragetLen - CInt(lngLen&)) \ 2
    intRt% = intTragetLen - (intLt% + CInt(lngLen&))
    
    strRet$ = Space(intLt%) & strRet$ & Space(intRt%)
    
ExitFunc:
    StringToCenter$ = strRet$
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：StringToDateTime
' 機  能：文字列を指定ﾀｲﾌﾟに従いDate型へ変換します
' 引  数：String  : 入力文字列
'         Integer : ﾀｲﾌﾟｵﾌﾟｼｮﾝ  0:YYMMDDHHNNSS(既定)
'                               1:YYMMDD
'                               2:HHNNSS
' 戻り値：Date : 結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function StringToDateTime(strValue As String, Optional intType = 0) As Date
    Dim dtmRet  As Date
    Dim strDtm  As String
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    dtmRet = 0
    
    Select Case intType
        Case 1
            strDtm$ = Mid(strValue$, 1, 2) & "/" & Mid(strValue$, 3, 2) & "/" & Mid(strValue$, 5, 2)
            
        Case 2
            strDtm$ = Mid(strValue$, 1, 2) & ":" & Mid(strValue$, 3, 2) & ":" & Mid(strValue$, 5, 2)
    
        Case Else
            strDtm$ = Mid(strValue$, 1, 2) & "/" & Mid(strValue$, 3, 2) & "/" & Mid(strValue$, 5, 2) & " " & _
                      Mid(strValue$, 7, 2) & ":" & Mid(strValue$, 9, 2) & ":" & Mid(strValue$, 11, 2)
    End Select
    
    dtmRet = CDate(strDtm)
    
ExitFunc:
    StringToDateTime = dtmRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：StringToDateTimeEx
' 機  能：文字列を指定ﾀｲﾌﾟに従いDate型へ変換し、結果を返します。
' 引  数：String  : 入力文字列
'         Date    : 結果格納変数
'         String  : ﾌｫｰﾏｯﾄｵﾌﾟｼｮﾝ  例:"YYYYMMDDHHNNSS" などの文字、省略時は左の例と同じ
' 戻り値：Long : 変換結果 0:正常 n:ｴﾗｰ
' 備　考：ﾌｫｰﾏｯﾄｵﾌﾟｼｮﾝは対応できないﾊﾟﾀｰﾝもあるので矛盾した指定をしない事
'         なお、ﾌｫｰﾏｯﾄｵﾌﾟｼｮﾝの大文字小文字は同一視する
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function StringToDateTimeEx(ByVal strVal As String, ByRef dtmRet As Date, Optional ByVal strFmt As String = "YYYYMMDDHHNNSS") As Long
    Dim lngRet          As Long
    Dim intLp           As Integer
    Dim intNf           As Integer
    Dim intCh           As Integer
    Dim intPos          As Integer
    Dim strCh           As String
    Dim strWork         As String
    Dim strDummy        As String
    Dim strFch(1 To 6)  As String
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet& = -1&
    
    dtmRet = CDate(0)
    
    If Me.CDblDef(strVal$) = 0 Then
        ' 変換できない入力文字
        GoTo ExitFunc
    End If
    
    strWork$ = UCase(Trim(strFmt$))
    If strWork$ = vbNullString$ Then
        ' 変換ﾊﾟﾀｰﾝ無効
        GoTo ExitFunc
    End If
    
    intLp% = 1
    intNf% = 0
    
    Do While (intLp% <= Len(strWork$))
    
        strCh$ = Mid(strWork$, intLp%, 1)
        intCh% = InStr(1, "YMDHNS", strCh$, vbTextCompare)
        
        If intCh% < 1 Or 6 < intCh% Then
            ' 不正ﾌｫｰﾏｯﾄ
            GoTo ExitFunc
        End If
        
        If intNf% <> intCh% Then
            If strFch(intCh%) <> vbNullString$ Then
                ' ﾌｫｰﾏｯﾄ順序混在
                GoTo ExitFunc
            End If
            intNf% = intCh%
        End If
        
        strFch(intCh%) = strFch(intCh%) & strCh$
        intLp% = intLp% + 1
    Loop
      
    intLp% = 1
    intPos% = 0
    Do While (intLp% <= 6)
        intPos% = intPos% + Len(strFch(intLp%))
        intLp% = intLp% + 1
    Loop
            
    If Len(strVal$) <> intPos% Then
        ' 指定ﾌｫｰﾏｯﾄと入力文字数が合わない
        GoTo ExitFunc
    End If
    
    ' 年指定が4桁未満の場合の特殊処理
    If Len(strFch(1)) < 4 Then
        
        ' 2000年前後の推測判定
        If Len(strFch(1)) < 3 Then
            If Me.CIntDef(Mid(strVal, 1, Len(strFch(1)))) <= 50 Then
                strDummy$ = Left(Format(Now(), "YYYY"), (4 - Len(strFch(1)))) ' 年を1桁のみ指定した場合は、こちらになる
            Else
                strDummy$ = Left("1999", (4 - Len(strFch(1))))
            End If
        Else
            If Me.CIntDef(Mid(strVal, 1, Len(strFch(1)))) <= 500 Then
                strDummy$ = "2"
            Else
                strDummy$ = "1"
            End If
        End If
        strFch(1) = "YYYY"
    Else
        strDummy$ = vbNullString$
    End If
    
    strWork$ = strDummy$ & strVal$
    
    intPos% = 1
    strDummy$ = vbNullString$
    If strFch(1) <> vbNullString$ Then
        strDummy$ = strDummy$ & Mid(strWork$, intPos%, Len(strFch(1))) & "/": intPos% = intPos% + Len(strFch(1))
    Else
        strDummy$ = strDummy$ & Format(Now(), "YYYY") & "/"
    End If
    
    If strFch(2) <> vbNullString$ Then
        strDummy$ = strDummy$ & Mid(strWork$, intPos%, Len(strFch(2))) & "/": intPos% = intPos% + Len(strFch(2))
    Else
        strDummy$ = strDummy$ & Format(Now(), "MM") & "/"
    End If
    
    If strFch(3) <> vbNullString$ Then
        strDummy$ = strDummy$ & Mid(strWork$, intPos%, Len(strFch(3))) & " ": intPos% = intPos% + Len(strFch(3))
    Else
        strDummy$ = strDummy$ & Format(Now(), "DD") & " "
    End If
    
    If strFch(4) <> vbNullString$ Then
        strDummy$ = strDummy$ & Mid(strWork$, intPos%, Len(strFch(4))) & ":": intPos% = intPos% + Len(strFch(4))
    Else
        strDummy$ = strDummy$ & "00:"
    End If
    
    If strFch(5) <> vbNullString$ Then
        strDummy$ = strDummy$ & Mid(strWork$, intPos%, Len(strFch(5))) & ":": intPos% = intPos% + Len(strFch(5))
    Else
        strDummy$ = strDummy$ & "00:"
    End If
        
    If strFch(6) <> vbNullString$ Then
        strDummy$ = strDummy$ & Mid(strWork$, intPos%, Len(strFch(6)))
    Else
        strDummy$ = strDummy$ & "00"
    End If
        
    dtmRet = Me.CDateDef(strDummy$)
    If CSng(dtmRet) = CSng(0) Then
        lngRet& = -1&
        GoTo ExitFunc
    End If
        
    lngRet& = 0&
    
ExitFunc:
    On Error GoTo 0
    StringToDateTimeEx& = lngRet&
Exit Function

ErrFunc:
    lngRet& = Err.Number
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：IsLong
' 機  能：引数の値がLong型に代入できるか検査する
' 引  数：Variant : 値
' 戻り値：Boolean : 成否
' 備  考：IsNumericでは数値であるかどうかしか判定ができないが、
'         本関数では物理的にLongに収まるかどうかまで検査する。
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function IsLong(ByVal vntValue As Variant) As Boolean
    Dim blnRet  As Boolean
    Dim lngVal  As Long
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    blnRet = False
    
    ' ｷｬｽﾄを試みる (数値以外もしくはｻｲｽﾞの異なる値ならこの時点でNG)
    lngVal& = CLng(vntValue)
    
    ' ｷｬｽﾄが成功しても小数点以下の値を含んでいるかどうかの検査にはならないので
    ' 小数を含むかﾁｪｯｸ
    If lngVal& = CDbl(vntValue) Then
        ' Double型で見た値と一致している場合、小数部は含んでない
        blnRet = True
    End If
    
ExitFunc:
    On Error GoTo 0
    IsLong = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：IsInteger
' 機  能：引数の値がInteger型に代入できるか検査する
' 引  数：Variant : 値
' 戻り値：Boolean : 成否
' 備  考：IsNumericでは数値であるかどうかしか判定ができないが、
'         本関数では物理的にIntegerに収まるかどうかまで検査する。
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function IsInteger(ByVal vntValue As Variant) As Boolean
    Dim blnRet  As Boolean
    Dim intVal  As Integer
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    blnRet = False
    
    ' ｷｬｽﾄを試みる (数値以外もしくはｻｲｽﾞの異なる値ならこの時点でNG)
    intVal% = CInt(vntValue)
    
    ' ｷｬｽﾄが成功しても小数点以下の値を含んでいるかどうかの検査にはならないので
    ' 小数を含むかﾁｪｯｸ
    If intVal% = CDbl(vntValue) Then
        ' Double型で見た値と一致している場合、小数部は含んでない
        blnRet = True
    End If
    
ExitFunc:
    On Error GoTo 0
    IsInteger = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：IsBoolean
' 機  能：引数の値がBoolean型に代入できるか検査する
' 引  数：Variant : 値
' 戻り値：Boolean : 成否
' 備  考：IsBooleanでは数値であるかどうかしか判定ができないが、
'         本関数では物理的にBooleanに収まるかどうかまで検査する。
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function IsBoolean(ByVal vntValue As Variant) As Boolean
    Dim blnRet  As Boolean
    Dim strVal  As String
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    blnRet = False
    
    ' Boolean型は殆どの値を受け入れる事ができるため、
    ' 正確な検査は文字にして行う
    strVal$ = UCase(Trim(CStr(vntValue)))
    
    ' 検査は整数化可能もしくはFalse/Trueを示す文字であるかを見る
    If Me.IsLong(strVal) Or strVal$ = "FALSE" Or strVal$ = "TRUE" Then
        blnRet = True
    End If
    
ExitFunc:
    On Error GoTo 0
    IsBoolean = blnRet
End Function
