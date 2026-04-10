VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "BrowseFolder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：Browse Folder Library
' ﾌｧｲﾙ正式名：BrowseFolder.cls
' ﾌｧｲﾙの説明：ﾌｫﾙﾀﾞｰ選択ﾀﾞｲｱﾛｸﾞ機能を提供するｸﾗｽ
'
'                       FirstRev.   1999/04/30 By T.Tometsuka. 設計
'                       Rev 00      1999/05/02 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2007/05/29 By T.Tometsuka. C++Builderの機能を融合
'                       Rev 02      2009/02/05 By T.Tometsuka. ｽﾀﾝﾀﾞｰﾄﾞﾗｲﾌﾞﾗﾘ化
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


' ---------------------------------------------------------------------------
' 列挙型宣言
' ---------------------------------------------------------------------------

' SHBrowseForFolderのﾌﾗｸﾞ (ﾒﾝﾊﾞの論理和を使う)
Public Enum E_SHBrowseFolderType        ' SHBrowseForFolderのﾌﾗｸﾞ
    eBIF_RETURNONLYFSDIRS = &H1         '  ﾌｧｲﾙｼｽﾃﾑ内のﾌｫﾙﾀﾞのみ
    eBIF_DONTGOBELOWDOMAIN = &H2        '  ﾈｯﾄﾜｰｸﾌｫﾙﾀﾞ除外
    eBIF_STATUSTEXT = &H4               '  ｽﾃｰﾀｽ表示
    eBIF_RETURNFSANCESTORS = &H8        '  親ﾃﾞｨﾚｸﾄﾘ以上に移行させない
    eBIF_EDITBOX = &H10                 '  ｴﾃﾞｨﾄﾎﾞｯｸｽ追加
    eBIF_VALIDATE = &H20                '  無効なﾊﾟｽ入力でCallbackにBFFM_VALIDATEFAILED送出
    eBIF_NEWDIALOGSTYLE = &H40          '  新ｽﾀｲﾙを使う
    eBIF_USENEWUI = &H50                '  新ｽﾀｲﾙのｴﾃﾞｨﾄﾎﾞｯｸｽ付き
    eBIF_BROWSEINCLUDEURLS = &H80       '  BIF_USENEWUI + BIF_BROWSEINCLUDEURLS でURL表示付き
    eBIF_BROWSEFORCOMPUTER = &H1000&    '  ｺﾝﾋﾟｭｰﾀｰ表示
    eBIF_BROWSEFORPRINTER = &H2000&     '  ﾌﾟﾘﾝﾀ表示
    eBIF_BROWSEINCLUDEFILES = &H4000&   '  ﾌｧｲﾙ表示
    eBIF_SHAREABLE = &H8000&            '  共有ﾘｿｰｽ
End Enum

' CSIDﾘｽﾄ定数
Public Enum E_SHCsidList                    ' CSIDﾘｽﾄ列挙体
    eCSIDL_DESKTOP = &H0                    '  ﾃﾞｽｸﾄｯﾌﾟ
    eCSIDL_PROGRAMS = &H2                   '  ﾌﾟﾛｸﾞﾗﾑﾒﾆｭｰ
    eCSIDL_CONTROLS = &H3                   '  ｺﾝﾄﾛｰﾙﾊﾟﾈﾙ
    eCSIDL_PRINTERS = &H4                   '  ﾌﾟﾘﾝﾀｰ
    eCSIDL_MYDOCUMENT = &H5                 '  ﾏｲﾄﾞｷｭﾒﾝﾄ
    eCSIDL_FAVORITIES = &H6                 '  お気に入り
    eCSIDL_STARTUP = &H7                    '  ｽﾀｰﾄｱｯﾌﾟ
    eCSIDL_RECENT = &H8                     '  最近開いたﾌｧｲﾙ
    eCSIDL_SENDTO = &H9                     '  送る
    eCSIDL_TRASHBOX = &HA                   '  ｺﾞﾐ箱
    eCSIDL_STARTMENU = &HB                  '  ｽﾀｰﾄﾒﾆｭｰ
    eCSIDL_DESKTOPDIRECTORY = &H10          '  AllUser ﾃﾞｽｸﾄｯﾌﾟ
    eCSIDL_MYCOMPUTER = &H11                '  ﾏｲｺﾝﾋﾟｭｰﾀｰ
    eCSIDL_NETWORK = &H12                   '  ﾏｲﾈｯﾄﾜｰｸ
    eCSIDL_FONTS = &H14                     '  ﾌｫﾝﾄ
    eCSIDL_TEMPLATES = &H15                 '  ﾃﾝﾌﾟﾚｰﾄ
    eCSIDL_COMMON_STARTMENU = &H16          '  AllUser ｽﾀｰﾄﾒﾆｭｰ
    eCSIDL_COMMON_PROGRAMS = &H17           '  AllUser ﾌﾟﾛｸﾞﾗﾑﾒﾆｭｰ
    eCSIDL_COMMON_STARTUP = &H18            '  AllUser ｽﾀｰﾄｱｯﾌﾟ
    eCSIDL_COMMON_DESKTOPDIRECTORY = &H19   '  AllUser ﾃﾞｽｸﾄｯﾌﾟ
    eCSIDL_COMMON_FAVORITES = &H1F          '  AllUser お気に入り
    eCSIDL_WINDOWS = &H24                   '  Windowsﾌｫﾙﾀﾞ
    eCSIDL_SYSTEM = &H25                    '  System32ﾌｫﾙﾀﾞ
    eCSIDL_PROGRAM_FILES = &H26             '  Program Filesﾌｫﾙﾀﾞ
End Enum
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
' 型宣言
' ---------------------------------------------------------------------------

' ﾌｫﾙﾀﾞﾌﾞﾗｳｽﾞｲﾝﾌｫ構造体
Private Type T_SHBrowseInfo                     ' ﾌｫﾙﾀﾞﾌﾞﾗｳｽﾞｲﾝﾌｫ構造体
    dwOwner             As Long                 '  ｵｰﾅｰｳｨﾝﾄﾞｳのﾊﾝﾄﾞﾙ
    dwRoot              As E_SHCsidList         '  ﾙｰﾄにするCSIDﾘｽﾄのﾎﾟｲﾝﾀ
    lpszDisplayName     As String               '  選択されたﾌｫﾙﾀﾞ名が格納される
    lpszTitle           As String               '  ﾀﾞｲｱﾛｸﾞに表示するﾒｯｾｰｼﾞ
    dwFlags             As E_SHBrowseFolderType '  動作ﾌﾗｸﾞ
    dwFn                As Long                 '  ｺｰﾙﾊﾞｯｸ関数のｱﾄﾞﾚｽ
    lpszParam           As String               '  ｺｰﾙﾊﾞｯｸ関数に渡す値
    dwImage             As Long                 '  ﾌｫﾙﾀﾞ用ｱｲｺﾝのｼｽﾃﾑｲﾒｰｼﾞﾘｽﾄのID
End Type
' ---------------------------------------------------------------------------



' ---------------------------------------------------------------------------
' 関数ﾌﾟﾛﾄﾀｲﾌﾟ
' ---------------------------------------------------------------------------

'ITEMIDリストの解放
Private Declare Sub CoTaskMemFree Lib "ole32.dll" ( _
    ByVal dwPv As Long _
)

'IDリストからフルパス名を取得
Private Declare Function SHGetPathFromIDList Lib "shell32.dll" Alias "SHGetPathFromIDListA" ( _
    ByVal dwPidl As Long, _
    ByVal lppszPath As String _
) As Long

'特殊フォルダを取得する
Private Declare Function SHGetSpecialFolderPath Lib "shell32.dll" Alias "SHGetSpecialFolderPathA" ( _
    ByVal dwOwner As Long, _
    ByVal lpszPath As String, _
    ByVal dwFolder As Long, _
    ByVal dwCreate As Long _
) As Long

' ﾌｫﾙﾀﾞﾌﾞﾗｳｽﾞｳｨﾝﾄﾞｳ生成
Private Declare Function SHBrowseForFolder Lib "shell32.dll" Alias "SHBrowseForFolderA" ( _
    lpBrowseInfo As T_SHBrowseInfo _
) As Long
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
' ﾀﾞｲｱﾛｸﾞ属性ﾌﾟﾛﾊﾟﾃｨ
' ---------------------------------------------------------------------------
Public BrowseInfoFlag                   As E_SHBrowseFolderType
' ---------------------------------------------------------------------------

' ---------------------------------------------------------------------------
' 関数名：zfunGetLpszBody
' 機  能：NULL終了文字列のNULL手前までを取得
' 引  数：String : NULL文字以降の桁を含む文字列
' 戻り値：String : NULL文字以降の桁を含まない文字列
' 備  考：NULLを含まない文字列を引数に与えた場合、そのまま返します
' ---------------------------------------------------------------------------
Private Function zfunGetLpszBody(ByVal lpszData As String) As String

    Dim intPos  As Integer
    Dim strRet  As String
    
    
    intPos = InStr(lpszData, vbNullChar)
    If 0 < intPos Then
        strRet = Left(lpszData, intPos - 1)
    Else
        strRet = lpszData
    End If
    
    zfunGetLpszBody = strRet
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Execute
' 機  能：ﾌｫﾙﾀﾞ選択ﾀﾞｲｱﾛｸﾞを表示する
' 引  数：Long   : 所有者ﾊﾝﾄﾞﾙ
'         String : 表示ﾒｯｾｰｼﾞ文字ｵﾌﾟｼｮﾝ
'         String : 初期表示ﾌｫﾙﾀﾞｵﾌﾟｼｮﾝ
' 戻り値：String : 選択ﾌｫﾙﾀﾞ(ｷｬﾝｾﾙされた場合、空の文字を返す)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function Execute(hndlWnd As Long, _
                        Optional strMsg As String = "", _
                        Optional strDefPath As String = "", _
                        Optional enmCSIDL As E_SHCsidList = E_SHCsidList.eCSIDL_DESKTOP) As String

    Dim lngRet      As Long
    Dim lngRoot     As E_SHCsidList
    Dim strRet      As String
    Dim strPath     As String
    Dim strRoot     As String
    Dim strTitle    As String
    Dim typBif      As T_SHBrowseInfo


    Call Err.Clear
    On Error GoTo ExitFunc
    
    
    ' 初期ﾌｫﾙﾀﾞ値の準備
    If strDefPath = "" Then
        strPath = String(2048, Chr(0))
        Call SHGetSpecialFolderPath(hndlWnd, strPath, enmCSIDL, 0)
        strRoot = zfunGetLpszBody(strPath)  ' 省略時の値はﾃﾞｽｸﾄｯﾌﾟ
    Else
        strRoot = strDefPath                ' 指定時は指定ﾌｫﾙﾀﾞ
    End If
    
    
    ' 表示ﾒｯｾｰｼﾞの準備
    If strMsg = "" Then
        strTitle = "Folder Select."
    Else
        strTitle = strMsg
    End If
    
    
    ' 渡す構造体に詰める
    With typBif
        .dwOwner = hndlWnd
        .dwRoot = enmCSIDL
        .lpszDisplayName = strRoot ' String(2048, Chr(0))
        .lpszTitle = strTitle
        .dwFn = zfunAddressOf(AddressOf zpfncBrowseCallback)
        .dwFlags = BrowseInfoFlag
        .lpszParam = strRoot
        .dwImage = 0
    End With


    strRet = ""
    
    ' ﾀﾞｲｱﾛｸﾞを開いて制御を渡す
    lngRet = SHBrowseForFolder(typBif)
    If lngRet = 0 Then
        GoTo ExitFunc   ' ｷｬﾝｾﾙされた
    End If

    ' 選択値を取り出す
    strPath = String(2048, Chr(0))
    
    Call SHGetPathFromIDList(lngRet, strPath)
    Call CoTaskMemFree(lngRet)
    
    strRet = zfunGetLpszBody(strPath)
    
    
ExitFunc:
    On Error GoTo 0
    Execute = strRet
End Function

' ---------------------------------------------------------------------------
' 関数名：zfunAddressOf
' 機  能：AddressOf関数の変数CAST版
' ---------------------------------------------------------------------------
Private Function zfunAddressOf(ByVal lngFunc As Long) As Long

    zfunAddressOf = lngFunc
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    ' 既定のﾀﾞｲｱﾛｸﾞﾌﾗｸﾞを設定
    BrowseInfoFlag = (E_SHBrowseFolderType.eBIF_NEWDIALOGSTYLE Or _
                      E_SHBrowseFolderType.eBIF_STATUSTEXT Or _
                      E_SHBrowseFolderType.eBIF_VALIDATE Or _
                      E_SHBrowseFolderType.eBIF_RETURNONLYFSDIRS)
    
End Sub

