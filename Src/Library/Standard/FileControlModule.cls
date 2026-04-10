VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "FcomClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：File Control Optimize Module (ﾌｧｲﾙ制御最適化ﾓｼﾞｭｰﾙ)
' ﾌｧｲﾙ正式名：FileControlModule.cls
' ﾌｧｲﾙの説明：ﾌｧｲﾙ制御機能の集合ｸﾗｽ
'
'                       FirstRev.   2000/04/12 By T.Tometsuka. 設計
'                       Rev 00      2000/06/24 By T.Tometsuka. ｸﾗｽ化
'                       Rev 01      2001/02/07 By T.Tometsuka. 大半の機能をOpalへｺﾋﾟｰ(どちらでも同じ処理を可能に)
'                       Rev 02      2006/04/21 By T.Tometsuka. Opalから機能を戻し独立化
'                       Rev 03      2008/10/22 By T.Tometsuka. ｼｽﾃﾑ系ﾌｧｲﾙｵﾌﾞｼﾞｪｸﾄ関連の処理を追加
'                       Rev 04      2009/02/09 By T.Tometsuka. ﾊﾞｰｼﾞｮﾝ整合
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



' ﾌｧｲﾙ属性値 ﾋﾞｯﾄｱｻｲﾝ列挙定数
Public Enum E_FileAttributeValue
    favNormal = &H0         ' 0x00 : vbNormal    標準ファイル
    favReadOnly = &H1       ' 0x01 : vbReadOnly  読み取り専用ファイル
    favHidden = &H2         ' 0x02 : vbHidden    隠しファイル
    favSystem = &H4         ' 0x04 : vbSystem    システム ファイル
    favVolume = &H8         ' 0x08 : vbVolume    ディスク ドライブ ボリューム ラベル
    favDirectory = &H10     ' 0x10 : vbDirectory フォルダまたはディレクトリ
    favArchive = &H20       ' 0x20 : vbArchive   ファイルが前回のバックアップ以降に変更されているかどうか
    favAlias = &H40         ' 0x40 : vbAlias     リンクまたはショートカット
    favCompressed = &H80    ' 0x80 : Compressed  圧縮ファイル、この属性は、vb定数がありません(だからここでENUM定義してます)
End Enum


' ﾌｧｲﾙｼｽﾃﾑｵﾌﾞｼﾞｪｸﾄ
Private mobjFileSystem          As Object
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：CheckFileNameString
' 機  能：ﾌｧｲﾙ名の妥当性をﾁｪｯｸする(ﾌﾙﾊﾟｽ形式に対応)
' 引  数：String  : 検査対象
'         Boolean : ｵﾌﾟｼｮﾝ、ﾈｯﾄﾜｰｸﾊﾟｽ含む
' 戻り値：Long : 0:正常 n:不正
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function CheckFileNameString(ByVal strFileName As String, Optional blnNetwork As Boolean = False) As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim strDrv  As String
    Dim strPath As String
    Dim strPtn  As String
    Dim pOpal   As New OpalClass
    Dim pList   As New StringListClass
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    ' 低ﾚﾍﾞﾙ判定
    lngAns = pOpal.ExistControlCode(strFileName)
    If lngAns <> 0 Then
        ' 制御ｺｰﾄﾞあり
        lngRet = lngAns
        GoTo ExitFunc
    End If
    
    
    ' ﾄﾞﾗｲﾌﾞ名の領域
    lngAns = Me.ExtractDrive(strFileName, strDrv)
    If lngAns <> 0 Then
        ' 判定の為の分離失敗
        lngRet = lngAns
        GoTo ExitFunc
    End If
    
    strPtn = """" & "\|*<>/?"       ' ﾄﾞﾗｲﾌﾞ名の場合「:」の存在は許可
    lngAns = pOpal.InStrCross(strDrv, strPtn)
    If lngAns <> 0 Then
        ' ﾄﾞﾗｲﾌﾞ名に不正文字あり
        lngRet = lngAns
        GoTo ExitFunc
    End If
    
    
    ' ﾌｫﾙﾀﾞ/ﾌｧｲﾙ名の領域
    lngAns = Me.ExtractPath(strFileName, strPath)
    If lngAns <> 0 Then
        ' 判定の為の分離失敗
        lngRet = lngAns
        GoTo ExitFunc
    End If
    
    If strDrv <> "" Then
        ' ﾄﾞﾗｲﾌﾞ文字相当分を排除
        strPath = Mid(strPath, (Len(strDrv) + 2))
    End If
    
    lngAns = 0
    pList.Delimiter = "\"
    pList.CommaText = strPath
    Do While (0 < pList.Count)
        
        lngAns = lngAns + 1
        
        If pList.Strings(0) = "" Then
            ' ﾈｯﾄﾜｰｸﾊﾟｽ？
            If Not blnNetwork Then
                lngRet = lngAns
                GoTo ExitFunc
            End If
        Else
        
            strPtn = """" & "\|:*<>/?"
            If pOpal.InStrCross(pList.Strings(0), strPtn) <> 0 Then
                ' ﾌｨｰﾙﾄﾞにNTFS禁止文字あり
                lngRet = lngAns
                GoTo ExitFunc
            End If
            
            strPtn = UCase(pList.Strings(0))
            If Left(strPtn, 1) = Space(1) Or Right(strPtn, 1) = Space(1) Then
                ' 各ﾌｨｰﾙﾄﾞの先頭か最後の文字が空白
                lngRet = lngAns
                GoTo ExitFunc
            End If
            
            If strPtn = "CON" Or _
               strPtn = "AUX" Or _
               strPtn = "NUL" Or _
               strPtn = "PRN" Or _
               strPtn = "NULL" Or _
               (strPtn Like "COM#") Or (strPtn Like "COM##") Or _
               (strPtn Like "LPT#") Or (strPtn Like "LPT##") Then
                ' VB特定の禁止ﾄｰｸﾝに文字数及び内容が一致
                lngRet = lngAns
                GoTo ExitFunc
            End If
            
        End If
        
        Call pList.Delete(0)
    Loop
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    CheckFileNameString = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ChangeExt
' 機  能：拡張子を変更する
' 引  数：String  : 変更対象となるﾌｧｲﾙ名のﾌﾙﾊﾟｽ
'         String  : 拡張子
' 戻り値：Long : 結果  0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ChangeExt(ByVal strFileName As String, ByVal strNewExt As String) As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim strPath As String
    Dim strFile As String
    Dim strExt  As String
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngAns = Me.ExtractPath(strFileName, strPath)
    If lngAns <> 0 Then
        lngRet = lngAns
        GoTo ExitFunc
    End If
    If Right(strPath, 1) <> "\" Then
        strPath = strPath & "\"
    End If
    
    lngAns = Me.ExtractFile(strFileName, strFile)
    If lngAns <> 0 Then
        lngRet = lngAns
        GoTo ExitFunc
    End If
    
    lngAns = Me.ExtractExt(strFileName, strExt)
    If lngAns <> 0 Then
        lngRet = lngAns
        GoTo ExitFunc
    End If
    If strExt <> "" Then
        strFile = Left(strFile, Len(strFile) - (Len(strExt) + 1))
    End If
    
    If strNewExt <> "" Then
        strExt = "." & Replace(strNewExt, ".", "", , , vbTextCompare)
    Else
        strExt = ""
    End If
    strFile = strPath & strFile & strExt
    
    lngAns = Me.ChangeName(strFileName, strFile)
    If lngAns <> 0 Then
        lngRet = lngAns
        GoTo ExitFunc
    End If
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    ChangeExt = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc
        
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ChangeName
' 機  能：名前を変更する
' 引  数：String  : 変更対象となるﾌｫﾙﾀﾞまたはﾌｧｲﾙのﾌﾙﾊﾟｽ
'         String  : 変更後のﾌｫﾙﾀﾞまたはﾌｧｲﾙのﾌﾙﾊﾟｽ
'         Boolean : 変更前後ﾊﾟｽの比較をUCASE抜きで実施するｵﾌﾟｼｮﾝ
' 戻り値：Long : 結果  0:正常 n:ｴﾗｰ
' 備  考：変更前後で同じﾊﾟｽでないと失敗する(ﾊﾟｽ部分の変更前後の比較は既定でUCASE処理している)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ChangeName(ByVal strOldName As String, ByVal strNewName As String, Optional blnPathCase As Boolean = True) As Long

    Dim lngRet      As Long
    Dim pTarget     As Object
    Dim strPathOld  As String
    Dim strPathNew  As String
    Dim strNew      As String
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    If (blnPathCase And UCase(strOldName) = UCase(strNewName)) Or _
                              (strOldName = strNewName) Then
        lngRet = 0
        GoTo ExitFunc   ' 変更前後で同じ(変更完了に等しい)
    End If
    
    If Me.IsFile(strOldName) Then
        Set pTarget = mobjFileSystem.GetFile(strOldName)
    Else
        Set pTarget = mobjFileSystem.getfolder(strOldName)
    End If
    
    strPathOld = pTarget.ParentFolder
    strPathNew = mobjFileSystem.GetParentFolderName(strNewName)
    If blnPathCase Then
        strPathOld = UCase(strPathOld)
        strPathNew = UCase(strPathNew)
    End If
    
    If strPathOld <> strPathNew Then
        ' 変更前後で親ﾊﾟｽ不一致
        GoTo ExitFunc
    End If
    
    strNew = mobjFileSystem.GetFileName(strNewName)
    
    pTarget.Name = strNew
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    Set pTarget = Nothing
    ChangeName = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExtractDrive
' 機  能：ﾌﾙﾊﾟｽのﾌｧｲﾙ名からﾄﾞﾗｲﾌﾞ名を取得する
' 引  数：String : 対象となるﾌｧｲﾙ名のﾌﾙﾊﾟｽ
'         String : ﾄﾞﾗｲﾌﾞ名格納変数 (\記号は含まない結果を返す)
' 戻り値：Long : 結果  0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExtractDrive(ByVal strFileName As String, ByRef strRetDrvName As String) As Long

    Dim lngRet  As Long
    Dim strDrv  As String
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    strDrv = mobjFileSystem.GetDriveName(strFileName)
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    strRetDrvName = strDrv
    ExtractDrive = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExtractPath
' 機  能：ﾌﾙﾊﾟｽのﾌｧｲﾙ名からﾌｫﾙﾀﾞ名を取得する
' 引  数：String : 対象となるﾌｧｲﾙ名のﾌﾙﾊﾟｽ
'         String : ﾌｫﾙﾀﾞ名格納変数 (ﾙｰﾄの場合を除いて最後の\記号は含まない結果を返す)
' 戻り値：Long : 結果  0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExtractPath(ByVal strFileName As String, ByRef strRetPathName As String) As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim strPath As String
    Dim strExt  As String
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    strPath = strFileName
    
    lngAns = Me.ExtractExt(strFileName, strExt)
    If lngAns <> 0 Then
        lngRet = lngAns
        GoTo ExitFunc
    End If
    
    If strExt <> "" Then
        strPath = mobjFileSystem.GetParentFolderName(strFileName)
    End If
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    strRetPathName = strPath
    ExtractPath = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExtractExt
' 機  能：ﾌｧｲﾙ名から拡張子を取得する
' 引  数：String : 対象となるﾌｧｲﾙ名のﾌﾙﾊﾟｽ
'         String : 拡張子格納変数 (拡張子を示すﾄﾞｯﾄは含まない結果を返す)
' 戻り値：Long : 結果  0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExtractExt(ByVal strFileName As String, ByRef strRetExt As String) As Long

    Dim lngRet  As Long
    Dim strExt  As String
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    strExt = mobjFileSystem.GetExtensionName(strFileName)
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    strRetExt = strExt
    ExtractExt = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ExtractFile
' 機  能：ﾌﾙﾊﾟｽのﾌｧｲﾙ名からﾌｧｲﾙ名のみを取得する
' 引  数：String : 対象となるﾌｧｲﾙ名のﾌﾙﾊﾟｽ
'         String : ﾌｧｲﾙ名格納変数
' 戻り値：Long : 結果  0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ExtractFile(ByVal strFileName As String, ByRef strRetFileName As String) As Long

    Dim lngRet  As Long
    Dim lngAns  As Long
    Dim strFile As String
    Dim strExt  As String
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    strFile = ""
    
    lngAns = Me.ExtractExt(strFileName, strExt)
    If lngAns <> 0 Then
        lngRet = lngAns
        GoTo ExitFunc
    End If
    
    If strExt <> "" Then
        strFile = mobjFileSystem.GetFileName(strFileName)
    End If
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    strRetFileName = strFile
    ExtractFile = lngRet
Exit Function

ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetAttribute
' 機  能：ﾌﾙﾊﾟｽのﾌｧｲﾙ名もしくはﾌｫﾙﾀﾞ名から属性を取得し、属性ｺｰﾄﾞで返す
' 引  数：String : 対象ﾌﾙﾊﾟｽ
'         Long   : 属性値格納変数
' 戻り値：Long : 結果  0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetAttribute(ByVal strFullName As String, ByRef lngRetAtrbCode As Long) As Long

    Dim lngRet      As Long
    Dim lngVal      As Long
    Dim pTarget     As Object
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    If Me.IsFile(strFullName) Then
        Set pTarget = mobjFileSystem.GetFile(strFullName)
    Else
        Set pTarget = mobjFileSystem.getfolder(strFullName)
    End If
    
    lngVal = pTarget.Attributes
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    Set pTarget = Nothing
    lngRetAtrbCode = lngVal
    GetAttribute = lngRet
Exit Function
    
ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetDateCreate
' 機  能：ﾌﾙﾊﾟｽのﾌｧｲﾙ名もしくはﾌｫﾙﾀﾞ名の作成日時を取得する
' 引  数：String : 対象ﾌﾙﾊﾟｽ
'         Date   : 日時値格納変数
' 戻り値：Long : 結果  0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetDateCreate(ByVal strFullName As String, ByRef dtmRetDate As Date) As Long

    Dim lngRet      As Long
    Dim dtmVal      As Date
    Dim pTarget     As Object
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    If Me.IsFile(strFullName) Then
        Set pTarget = mobjFileSystem.GetFile(strFullName)
    Else
        Set pTarget = mobjFileSystem.getfolder(strFullName)
    End If
    
    dtmVal = pTarget.DateCreated
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    Set pTarget = Nothing
    dtmRetDate = dtmVal
    GetDateCreate = lngRet
Exit Function
    
ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetDateLastAccess
' 機  能：ﾌﾙﾊﾟｽのﾌｧｲﾙ名もしくはﾌｫﾙﾀﾞ名の最終ｱｸｾｽ日時を取得する
' 引  数：String : 対象ﾌﾙﾊﾟｽ
'         Date   : 日時値格納変数
' 戻り値：Long : 結果  0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetDateLastAccess(ByVal strFullName As String, ByRef dtmRetDate As Date) As Long

    Dim lngRet      As Long
    Dim dtmVal      As Date
    Dim pTarget     As Object
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    If Me.IsFile(strFullName) Then
        Set pTarget = mobjFileSystem.GetFile(strFullName)
    Else
        Set pTarget = mobjFileSystem.getfolder(strFullName)
    End If
    
    dtmVal = pTarget.DateLastAccessed
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    Set pTarget = Nothing
    dtmRetDate = dtmVal
    GetDateLastAccess = lngRet
Exit Function
    
ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetDateLastModifi
' 機  能：ﾌﾙﾊﾟｽのﾌｧｲﾙ名もしくはﾌｫﾙﾀﾞ名の最終操作日時を取得する
' 引  数：String : 対象ﾌﾙﾊﾟｽ
'         Date   : 日時値格納変数
' 戻り値：Long : 結果  0:正常 n:ｴﾗｰ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetDateLastModifi(ByVal strFullName As String, ByRef dtmRetDate As Date) As Long

    Dim lngRet      As Long
    Dim dtmVal      As Date
    Dim pTarget     As Object
    
    
    Call Err.Clear
    On Error GoTo ErrFunc
    
    lngRet = -1
    
    If Me.IsFile(strFullName) Then
        Set pTarget = mobjFileSystem.GetFile(strFullName)
    Else
        Set pTarget = mobjFileSystem.getfolder(strFullName)
    End If
    
    dtmVal = pTarget.DateLastModified
    
    lngRet = 0
    
ExitFunc:
    On Error GoTo 0
    Set pTarget = Nothing
    dtmRetDate = dtmVal
    GetDateLastModifi = lngRet
Exit Function
    
ErrFunc:
    lngRet = Err.Number
GoTo ExitFunc

End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：IsFile
' 機  能：ﾌﾙﾊﾟｽのﾌｧｲﾙ名もしくはﾌｫﾙﾀﾞ名を検査し、ﾌｧｲﾙかどうかを返す
' 引  数：String  : 対象ﾌﾙﾊﾟｽ
' 戻り値：Boolean : 結果  True:ﾌｧｲﾙ  Flase:ﾌｧｲﾙ以外(あるいは実在しない)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function IsFile(ByVal strFullName As String) As Boolean

    Dim blnRet  As Boolean
    Dim pWork   As Object
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    blnRet = False
    
    Set pWork = mobjFileSystem.GetFile(strFullName)
    
    blnRet = True
    
ExitFunc:
    On Error GoTo 0
    Set pWork = Nothing
    IsFile = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：IsFolder
' 機  能：ﾌﾙﾊﾟｽのﾌｧｲﾙ名もしくはﾌｫﾙﾀﾞ名を検査し、ﾌｫﾙﾀﾞかどうかを返す
' 引  数：String  : 対象ﾌﾙﾊﾟｽ
' 戻り値：Boolean : 結果  True:ﾌｫﾙﾀﾞ  Flase:ﾌｫﾙﾀﾞ以外(あるいは実在しない)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function IsFolder(ByVal strFullName As String) As Boolean

    Dim blnRet  As Boolean
    Dim pWork   As Object
    
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    blnRet = False
    
    Set pWork = mobjFileSystem.getfolder(strFullName)
    
    blnRet = True
    
ExitFunc:
    On Error GoTo 0
    Set pWork = Nothing
    IsFolder = blnRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    Set mobjFileSystem = CreateObject("Scripting.FileSystemObject")

End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ﾃﾞｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    Set mobjFileSystem = Nothing
    
End Sub

