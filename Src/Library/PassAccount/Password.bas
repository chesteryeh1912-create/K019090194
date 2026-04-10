Attribute VB_Name = "Password"
'============================================================================
'
'       ウェハー剥離装置
'
'           [ Password ]
'
'           Password Control Module
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit
'
'=======================================================================
'       Define
'=======================================================================
Public Const DEF_PASSWORD_MAX% = 9                  ' 管理する Password Level 数
Public Const DEF_PWNAME_CHARNUM% = 16               ' Password 名称文字数
Public Const DEF_PASSWORD_CHARNUM% = 16             ' Password 文字数

' パスワード入力時のモード
Public Const DEF_FUNC_LOGIN = 0
Public Const DEF_FUNC_EXEC = 1
Public Const DEF_FUNC_EDIT = 2
Public Const DEF_FUNC_MOVE = 3                      'メンテ移動・削除で使用


Private Const DEFP_PASSWORD_MDB$ = "Password.mdb"   ' Password Data-Base
Private Const DEFP_PASSWORD_WORK$ = "Work.mdb"      ' ワークDB
Private Const DEFP_PASSWORD_TABLE$ = "PASSWORDTB"   ' Password Table

Public Const DEF_AUTH_WAY% = 1                      ' Password 認証方法(0:DB,1:TEXT)
Private Const DEFP_PASSWORD_DATA$ = "Password.DAT"  ' Password CSV

Private Const DEFP_PASSWORD_KEY$ = "PASSWORDKEY"    ' Password Table Key
Private Const DEFP_PASSIN_MAXINST% = 10             ' Password Input Formの最大インスタンス数
'
Private Const DEFP_PASSWORD_H777$ = "SCT"    ''"SEFATEC"

'パスワード認証結果のリザルト定数
Public Enum PasswordAuthResultConst
    PASS_AUTH_ABORT = -2                     'ﾕｰｻﾞｰ中断
    PASS_AUTH_ERROR = -1                     'エラー
    PASS_AUTH_EXECUTING = 0                  '実行中
    PASS_AUTH_NG = 1                         '認証失敗
    PASS_AUTH_OK = 2                         '認証成功
    PASS_AUTH_SUPERUSER = 3                  'スーパーユーザーで認証成功
End Enum

' パスワード認証の現在状況
Public Enum AuthStateConst
    AUTH_NONE = 0                               '未認証
    AUTH_NOW = 1                                '認証中
    AUTH_FINISHED = 2                           '認証済み
    AUTH_SUPERUSER = 3                              ' スーバーユーザーで認証済み
    AUTH_STATUS_EXEC = 0
    AUTH_STATUS_EDIT = 1
    AUTH_STATUS_MOVE = 2
End Enum

'
'=======================================================================
'       ユーザ定義型
'=======================================================================
Public Type PasswordDataType
    intLevelNumber      As Integer                  ' LEVEL番号
    strLevelName        As String                   ' LEVEL
    strLastEditting     As String                   ' 最終編集日時
    strPassword         As String                   ' Password
End Type
'
'=======================================================================
'       変数定義
'=======================================================================
Private uPasswordTable(1 To DEF_PASSWORD_MAX% + 1) _
                                As PasswordDataType ' Password Table
Private wkWorkSpace     As Workspace                ' WorkSpace
Private dbDatabase      As Database                 ' DataBase


Private m_intOpenCount  As Integer                  'DBのオープン回数を記録します。

Private m_fPassInFlag(1 To DEFP_PASSIN_MAXINST%) _
                        As Boolean
Private m_frmPassInAry(1 To DEFP_PASSIN_MAXINST%) _
                        As frmPasswordInput

' Private Routin -------------------------------------------------------
'=======================================================================
'       パスワード初期化
'=======================================================================
Private Sub pInitPassword(intFlag As Integer)
    Dim Ip1     As Integer
    Dim strDate As String
    Dim S1      As String
    Dim S2      As String
    Dim intWeek As Integer
    '
    Call GetNowLocalDate(S1$, S2$, intWeek%)
    strDate$ = S1$ & " " & S2$                          ' 現在日付/時刻
    For Ip1% = 1 To DEF_PASSWORD_MAX%
        S1$ = Right$("00" & Trim$(Str$(Ip1%)), 2)
        With uPasswordTable(Ip1%)
            .intLevelNumber% = Ip1%
            .strLevelName$ = "LEVEL-" & S1$
            .strLastEditting$ = strDate$
            .strPassword$ = S1$
        End With
    Next Ip1%
    ' Super Userの定義
    With uPasswordTable(DEF_PASSWORD_MAX% + 1)
        .intLevelNumber% = DEF_PASSWORD_MAX% + 1
        .strLevelName$ = "SuperUser"
        .strLastEditting$ = strDate$
        .strPassword$ = DEFP_PASSWORD_H777$
    End With
End Sub
'
'=======================================================================
'       Create Data-Base
'=======================================================================
'Private Function pCreatePasswordDataBase(strDirectory As String) As Integer
Private Function pCreatePasswordDataBase(strDirectory As String) As Long
    Dim Ip1         As Integer
    Dim nResult     As Integer
    Dim intMax      As Integer
    Dim strFile     As String
    Dim MyTableDef  As TableDef
    Dim MyField     As Field
    Dim MyIndex     As Index
    '
    Err.Clear: On Local Error GoTo pErr
    '
    strFile$ = strDirectory$ & DEFP_PASSWORD_MDB$
    '
    Call pInitPassword(0)       ' Password Table 初期化
    '
    ' 既に同じファイルが存在する場合は消す。
    If Dir$(strFile$) = DEFP_PASSWORD_MDB$ Then
        Kill strFile$
    End If
    '
    ' Data-Base New Create
    Set wkWorkSpace = DBEngine.CreateWorkspace("JetWorkspace", "admin", "")
    Set dbDatabase = wkWorkSpace.CreateDatabase(strFile$, dbLangJapanese)
    Set MyTableDef = dbDatabase.CreateTableDef(DEFP_PASSWORD_TABLE$)
    '
    ' テーブル作成
    GoSub LpCreatePasswordDataBase_Table
    '
    ' インデックス作成
    GoSub LpCreatePasswordDataBase_Index
    '
    ' 初期データ設定
    intMax% = UBound(uPasswordTable)
    For Ip1% = 1 To intMax%
        uPasswordTable(Ip1%).intLevelNumber = RecNo2LevelNo%(Ip1%)
        nResult% = InsertPasswordField%(uPasswordTable(Ip1%))
        If nResult% <> 0 Then
            'pCreatePasswordDataBase% = -100
            pCreatePasswordDataBase& = -100
            Exit Function
        End If
    Next Ip1%
    '
' <<<<< Error 処理 >>>>>
pErr:
    ' エリア開放
    Set MyIndex = Nothing
    Set MyField = Nothing
    dbDatabase.Close
    wkWorkSpace.Close
    Set dbDatabase = Nothing
    Set wkWorkSpace = Nothing
    '
    'pCreatePasswordDataBase% = Err.Number
    pCreatePasswordDataBase& = Err.Number

Exit Function

' <<<<< テーブル作成 >>>>>
LpCreatePasswordDataBase_Table:
    With MyTableDef
        ' Password Level
        Set MyField = .CreateField("PWLEVEL", dbInteger)
        .Fields.Append MyField
        ' Password Level Name
        Set MyField = .CreateField("NAME", dbText, 16)
        MyField.AllowZeroLength = True
        .Fields.Append MyField
        ' Last Editting Data/Time
        Set MyField = .CreateField("DATE_TIME", dbText, Len("yyyy/mm/dd_hh:nn:ss"))
        MyField.AllowZeroLength = True
        .Fields.Append MyField
        ' Password
        Set MyField = .CreateField("PASSWORD", dbText, DEF_PASSWORD_CHARNUM%)
        MyField.AllowZeroLength = True
        .Fields.Append MyField
    End With
    ' テーブル確定
    dbDatabase.TableDefs.Append MyTableDef
Return
'
' <<<<< インデックス作成 >>>>>
LpCreatePasswordDataBase_Index:
    Set MyIndex = MyTableDef.CreateIndex(DEFP_PASSWORD_KEY$)
    With MyIndex
        MyIndex.Primary = True
        MyIndex.Unique = True
        MyIndex.Required = True
        Set MyField = MyTableDef.CreateField("PWLEVEL")
        .Fields.Append MyField
    End With
    MyTableDef.Indexes.Append MyIndex
Return
'
End Function


'内部レコード番号とレベルの相互変換
'失敗:0 成功:-1,1-DEF_PASSWORD_MAX
Private Function RecNo2LevelNo(ByVal intRecNo As Integer) As Integer

    Dim intRet      As Integer

    If IsRecNo(intRecNo%) Then
        If intRecNo% = (DEF_PASSWORD_MAX% + 1) Then
            intRet% = -1
        Else
            intRet% = intRecNo%
        End If
    Else
        intRet% = 0
    End If

    RecNo2LevelNo% = intRet%

End Function
'レベルと内部レコード番号の相互変換
'失敗:-1 成功:1-(DEF_PASSWORD_MAX+1)
Private Function LevelNo2RecNo(ByVal intLevel As Integer) As Integer

    Dim intRet      As Integer

    If IsLevelNo(intLevel%) Then
        If intLevel% = -1 Then
            intRet% = DEF_PASSWORD_MAX% + 1
        Else
            intRet% = intLevel%
        End If
    Else
        intRet% = -1
    End If

    LevelNo2RecNo% = intRet%
End Function

'レベル番号の正当性をチェックします。正当ならTrue
Private Function IsRecNo(ByVal intRecNo As Integer) As Boolean

    On Error GoTo Err_IsRecNo

    Dim fRet        As Boolean

    fRet = False
    If intRecNo% >= 1 And intRecNo% <= (DEF_PASSWORD_MAX% + 1) Then
        fRet = True
    End If

Err_Ret:
    IsRecNo = fRet
    Exit Function

Err_IsRecNo:
    fRet = False
    Resume Err_Ret

End Function

'レベル番号の正当性をチェックします。正当ならTrue
Public Function IsLevelNo(ByVal intLevel As Integer) As Boolean

    On Error GoTo Err_IsLevelNo

    Dim fRet        As Boolean

    fRet = False
    If intLevel% = -1 Then
        fRet = True
    ElseIf intLevel% >= 1 And intLevel% <= DEF_PASSWORD_MAX% Then
        fRet = True
    End If

Err_Ret:
    IsLevelNo = fRet
    Exit Function

Err_IsLevelNo:
    fRet = False
    Resume Err_Ret

End Function

'
' Public Routin --------------------------------------------------------
'=======================================================================
'       パスワードテーブルとコネクト
'=======================================================================
Public Sub InitPasswordTable(strDirectory As String)
    Dim Ip1         As Integer
    Dim nResult     As Long
    Dim strFile     As String

    Select Case DEF_AUTH_WAY%
    'mdb認証
    Case 0
    ' ---

        strFile$ = strDirectory$ & DEFP_PASSWORD_MDB$
        '
        If Dir$(strFile$) <> DEFP_PASSWORD_MDB$ Then
            ' ファイルが無い場合は新規に作成する
            nResult& = pCreatePasswordDataBase&(strDirectory$)
        End If

    'CSV認証(ファイルの存在チェック)
    Case 1
        strFile$ = strDirectory$ & DEFP_PASSWORD_DATA$
        '
        If Dir$(strFile$, vbHidden) <> DEFP_PASSWORD_DATA$ Then
            ' ファイルが無い場合は新規に作成する
            nResult& = pCreatePasswordCSV&(strDirectory$)
        End If
    End Select

End Sub
'
'=======================================================================
'       Connect Data-Base
'=======================================================================
Public Function ConnectPasswordDataBase(strDirectory As String) As Integer
    Dim strFile     As String
    '
    Err.Clear: On Local Error GoTo pErr


    If m_intOpenCount = 0 Then
        '
        strFile$ = strDirectory$ & DEFP_PASSWORD_MDB$
        '
        Set wkWorkSpace = DBEngine.CreateWorkspace("JetWorkspace", "admin", "")
        Set dbDatabase = wkWorkSpace.OpenDatabase(strFile$)
    End If

    m_intOpenCount = m_intOpenCount + 1
    '
pErr:
    ConnectPasswordDataBase% = Err.Number

End Function
'
'=======================================================================
'       Disconnect Data-Base
'=======================================================================
Public Function DisconnectPasswordDataBase(strDirectory As String) As Integer
    Dim strFile     As String
    Dim strWork     As String
    '
    Err.Clear: On Local Error Resume Next
    '

    m_intOpenCount = m_intOpenCount - 1

    If m_intOpenCount <= 0 Then
        dbDatabase.Close
        wkWorkSpace.Close
        Set dbDatabase = Nothing
        Set wkWorkSpace = Nothing
        '
        ' DataBaseの最適化
        strFile$ = strDirectory$ & DEFP_PASSWORD_MDB$
        strWork$ = strDirectory$ & DEFP_PASSWORD_WORK$
        '
        If Dir$(strWork$) = DEFP_PASSWORD_WORK$ Then
            Kill strWork$
        End If
        Name strFile$ As strWork$
        If Err.Number = 0 Then
            DBEngine.CompactDatabase strWork$, strFile$, dbLangJapanese
            If Err.Number <> 0 Then
                If Dir$(strFile$) = DEFP_PASSWORD_MDB$ Then
                    Kill strFile$
                End If
                Name strWork$ As strFile$
            End If
        End If
    End If
    '
    DisconnectPasswordDataBase% = Err.Number
    '
End Function

'=======================================================================
'       Field Insert
'=======================================================================
Public Function InsertPasswordField(uParam As PasswordDataType) As Integer
    Dim intNo   As Integer
    Dim SQL     As String
    '
    Err.Clear: On Local Error GoTo pErr
    '
    'レベルからレコード番号へ
    intNo% = LevelNo2RecNo%(uParam.intLevelNumber%)
    If intNo% <> -1 Then
        ' テーブル更新
        uPasswordTable(intNo%) = uParam
        '
        wkWorkSpace.BeginTrans      ' 新しいトランザクションを開始
        '
        ' フィールド定義
        SQL$ = "INSERT INTO " & DEFP_PASSWORD_TABLE$
        SQL$ = SQL$ & " ("
        SQL$ = SQL$ & "PWLEVEL,"
        SQL$ = SQL$ & "NAME,"
        SQL$ = SQL$ & "DATE_TIME,"
        SQL$ = SQL$ & "PASSWORD"
        SQL$ = SQL$ & ")"
        ' 追加データの設定
        SQL$ = SQL$ & " VALUES ("
        SQL$ = SQL$ & Format$(intNo%) & ","
        SQL$ = SQL$ & "'" & uParam.strLevelName$ & "',"
        SQL$ = SQL$ & "'" & uParam.strLastEditting$ & "',"
        SQL$ = SQL$ & "'" & uParam.strPassword$ & "'"
        SQL$ = SQL$ & ");"
        '
        dbDatabase.Execute SQL$, dbFailOnError
        '
        wkWorkSpace.CommitTrans
        '
        InsertPasswordField% = 0
    Else
        InsertPasswordField% = -1
    End If
    Exit Function
    '
pErr:
    wkWorkSpace.Rollback
    InsertPasswordField% = Err.Number
    Resume Next

End Function
'
'=======================================================================
'       Field Update
'=======================================================================
Public Function UpdatePasswordField(uParam As PasswordDataType) As Integer
    
    Dim intNo               As Integer
    Dim intLp               As Integer
    Dim SQL                 As String
    Dim strPasswordArray()  As String
    Dim strLevelValue       As String
    Dim strNewValue         As String
    Dim strFile             As String

    '
    Err.Clear: On Local Error GoTo pErr

    'レベルからレコード番号へ
    intNo% = LevelNo2RecNo%(uParam.intLevelNumber%)
    If intNo% <> -1 Then

        Select Case DEF_AUTH_WAY%
        Case 0

            ' テーブル更新
            uPasswordTable(intNo%) = uParam
            '
            wkWorkSpace.BeginTrans      ' 新しいトランザクションを開始
            '
            ' SQL Commnad Create
            SQL$ = "UPDATE " & DEFP_PASSWORD_TABLE$ & " SET "
            SQL$ = SQL$ & "NAME='" & uParam.strLevelName$ & "',"
            SQL$ = SQL$ & "DATE_TIME='" & uParam.strLastEditting$ & "',"
            SQL$ = SQL$ & "PASSWORD='" & uParam.strPassword$ & "'"
            SQL$ = SQL$ & " WHERE PWLEVEL=" & Format$(intNo%) & ";"
            '
            dbDatabase.Execute SQL$, dbFailOnError
            '
            wkWorkSpace.CommitTrans
            '
            UpdatePasswordField% = 0

        'テキストファイルの行更新
        Case 1
            '既存ファイルの読込み
            strFile = SYS_MAIN_DIR & _
                      SYS_SUB_DIR$ & _
                      SYS_DATABASE_DIR$ & _
                      DEFP_PASSWORD_DATA$
            fncLoadPassWordArray strFile, strPasswordArray

            '変更行位置の取得(同一レベル番号行)
            For intLp = LBound(strPasswordArray) To UBound(strPasswordArray)
                fncReadCSV strPasswordArray(intLp), 1, strLevelValue
                If strLevelValue = intNo% Then
                    Exit For
                End If
            Next intLp

            '更新データをセット
            With uParam
                strNewValue = .intLevelNumber & "," & _
                              .strLevelName & "," & _
                              .strLastEditting & "," & _
                              .strPassword
            End With
            strPasswordArray(intLp) = strNewValue

            'ファイルを削除して保存
            If Dir$(strFile$, vbHidden) = DEFP_PASSWORD_DATA$ Then
                SetAttr strFile$, vbNormal
                Kill strFile$
            End If
            WriteTextFile strFile, strPasswordArray(), "Output"
            SetAttr strFile$, vbHidden
        End Select

    Else
        UpdatePasswordField% = -1
    End If
    Exit Function
    '
pErr:
    wkWorkSpace.Rollback
    UpdatePasswordField% = Err.Number
    Resume Next

End Function
'

'=======================================================================
'       Field Read
'intLevel   : -1 or 1 - 9
'uParam     : Return data struct.
'ret        : -1    intLevel Value Error
'           : 0     Success
'           : Any   ErrorCode
'=======================================================================
Public Function ReadPasswordField(ByVal intLevel As Integer, uParam As PasswordDataType) As Integer

    On Error GoTo Err_ReadPasswordField

    Dim blnNoMatch  As Boolean
    Dim intResult   As Integer
    Dim intRet      As Integer
    Dim intRecNo    As Integer
    Dim intLp       As Integer
    Dim intWeek     As Integer
    Dim lngRet      As Long
    Dim strDate     As String
    Dim strTime     As String
    Dim strValue    As String
    Dim uPassTable  As PasswordDataType
    Dim rec         As Recordset
    Dim strPasswordArray()  As String
    ' ---

    'レベルからレコード番号へ
    intRecNo% = LevelNo2RecNo%(intLevel%)
    If intRecNo% <> -1 Then

    Select Case DEF_AUTH_WAY%
    'MDB認証
    Case 0

        '未読 DBより
        If dbDatabase Is Nothing Then
            ' データベース連結が無い
            intRet% = -1
            GoTo Err_Ret
        End If
        'ＤＢオープン
        Set rec = dbDatabase.OpenRecordset(DEFP_PASSWORD_TABLE, dbOpenSnapshot, dbReadOnly)
        'レコードサーチ
        rec.FindFirst "PWLEVEL=" & Format$(LevelNo2RecNo%(intLevel%))
        If rec.NoMatch Then
            'レコード無し(基本的にはありえない？)
            With uParam
            .intLevelNumber% = intLevel
            If intLevel = -1 Then
                .strLevelName$ = "SuperVisor"
                .strPassword$ = DEFP_PASSWORD_H777$
            Else
                .strLevelName$ = "Level-" & Format$(intLevel, "00")
                .strPassword$ = Format$(intLevel, "00")
            End If
            Call GetNowLocalDate(strDate$, strTime$, intWeek%)
            .strLastEditting$ = strDate$ & " " & strTime$
            End With
            intResult% = InsertPasswordField%(uParam)
            If intResult% = 0 Then
                '成功
                intRet% = 0
            Else
                '失敗
                intRet% = intResult%
            End If
        Else
            'レコード有り
            With uParam
            .intLevelNumber% = RecNo2LevelNo%(NullPatchInteger%(rec("PWLEVEL")))
            .strLevelName$ = NullPatchString$(rec("NAME"))
            .strPassword$ = NullPatchString$(rec("PASSWORD"))
            .strLastEditting$ = NullPatchString$(rec("DATE_TIME"))
            End With
            intRet% = 0
        End If
        uPasswordTable(intRecNo%) = uParam
        rec.Close

    'スーパーユーザの処理

    'テキストファイル認証
    Case 1
        'テキストファイルオープン
        lngRet = fncLoadPassWordArray(SYS_MAIN_DIR & _
                                      SYS_SUB_DIR$ & _
                                      SYS_DATABASE_DIR$ & _
                                      DEFP_PASSWORD_DATA$, _
                                      strPasswordArray)
        If lngRet = 0 Then
            ' ファイルが見つからない
            intRet% = -1
            GoTo Err_Ret
        End If

        'レコードサーチの代替（配列番号の取得）
        For intLp = LBound(strPasswordArray) To UBound(strPasswordArray)
            fncReadCSV strPasswordArray(intLp), 1, strValue
            If strValue = intRecNo% Then
                Exit For
            End If
            If intLp = UBound(strPasswordArray) Then blnNoMatch = True
        Next intLp

        '上記関数の実行失敗フラグがTRUEの場合
        If blnNoMatch Then
            'レコード無し(基本的にはありえない？)
            With uParam
                .intLevelNumber% = intLevel
                'スーパーユーザ／一般ユーザ別の名称設定
                If intLevel = -1 Then
                    .strLevelName$ = "SuperVisor"
                    .strPassword$ = DEFP_PASSWORD_H777$
                Else
                    .strLevelName$ = "Level-" & Format$(intLevel, "00")
                    .strPassword$ = Format$(intLevel, "00")
                End If

                '日付文字列の取得
                Call GetNowLocalDate(strDate$, strTime$, intWeek%)
                .strLastEditting$ = strDate$ & " " & strTime$
            End With
            'パスワードフィールドの読込
            intResult% = InsertPasswordField%(uParam)
            If intResult% = 0 Then
                '成功
                intRet% = 0
            Else
                '失敗
                intRet% = intResult%
            End If
        Else
            'レコード有り
            With uParam
                fncReadCSV strPasswordArray(intLp%), 1, strValue
                .intLevelNumber% = RecNo2LevelNo%(NullPatchInteger%(strValue))
                fncReadCSV strPasswordArray(intLp%), 2, strValue
                .strLevelName$ = NullPatchString$(strValue)
                fncReadCSV strPasswordArray(intLp%), 3, strValue
                .strLastEditting$ = NullPatchString$(strValue)
                fncReadCSV strPasswordArray(intLp%), 4, strValue
                .strPassword$ = NullPatchString$(strValue)
            End With
            intRet% = 0
        End If
    End Select
    ' ---

    Else
        intRet% = -1
    End If

Err_Ret:
    ReadPasswordField = intRet%
    Exit Function

Err_ReadPasswordField:
    intRet% = Err.Number
    Resume Err_Ret
End Function


'Passinのハンドルの正当性を調べます
'True:正当
Public Function IsPassInHandle(ByVal hPassIn As Integer) As Integer

    On Error GoTo Err_IsPassInHandle

    Dim intRet      As Integer

    If hPassIn% > 0 And hPassIn% <= DEFP_PASSIN_MAXINST% Then
        If m_fPassInFlag(hPassIn%) Then
            intRet% = 1
        Else
            intRet% = 0
        End If
    Else
        intRet% = -1
    End If

Err_Ret:
    IsPassInHandle% = intRet%
    Exit Function

Err_IsPassInHandle:
    intRet% = -1
    Resume Err_Ret

End Function

'新しいPassinのハンドルを取得します。
'戻り値 ：-1    ハンドル取得失敗
'       :>0     ハンドル
Public Function GetNewPassInHandle() As Integer

    On Error GoTo Err_GetNewPassInHandle

    Dim intLp       As Integer
    Dim intRet      As Integer

    intRet% = 0
    For intLp% = 1 To DEFP_PASSIN_MAXINST%
        If Not m_fPassInFlag(intLp%) Then
            intRet% = intLp%
            'ハンドル使用中に
            m_fPassInFlag(intLp%) = True
            Set m_frmPassInAry(intLp%) = New frmPasswordInput
            Load m_frmPassInAry(intLp%)
            Exit For
        End If
    Next intLp%

Err_Ret:
    GetNewPassInHandle% = intRet%
    Exit Function

Err_GetNewPassInHandle:
    intRet% = -1
    Resume Err_Ret

End Function

'PassInハンドルを開放します。
Public Function ReleasePassInHandle(ByVal hPassIn As Integer) As Integer

    On Error GoTo Err_ReleasePassInHandle

    Dim intRet      As Integer

    If IsPassInHandle(hPassIn%) = 1 Then
        Unload m_frmPassInAry(hPassIn%)
        Set m_frmPassInAry(hPassIn%) = Nothing
        m_fPassInFlag(hPassIn%) = False
        intRet% = 0
    Else
        intRet% = -1
    End If

Err_Ret:
    ReleasePassInHandle% = intRet%
    Exit Function

Err_ReleasePassInHandle:
    intRet% = Err.Number
    Resume Err_Ret

End Function

'=======================================================================
' パスワードチェック
'引数
'intLevel       :対象のパスワードレベル -1:ｽｰﾊﾟｰﾕｰｻﾞｰ 1-9:ﾉｰﾏﾙﾕｰｻﾞｰLevel 0:認証しない(すぐ戻ってくる)
'intRetry       :リトライ回数 -1:無限 0:リトライ無し >=1:n回リトライする（省略可：でふぉ 3）
'fUpperAuth     :上位権限の有無（省略可：でふぉ 有）
'fWaitCancel    :リトライアウトの時、キャンセル入力を待つかどうか（省略可：でふぉ 待たない)
'戻り値
'   -1          :インスタンスオーバー（最大インスタンス数制限）
'   0           :成功
'   n>0         :エラー
'=======================================================================
Public Function PasswordCheck( _
    ByVal hPassIn As Integer, _
    ByVal intLevel As Integer, _
    Optional ByVal intRetry As Integer = 3, _
    Optional ByVal fUpperAuth As Boolean = True, _
    Optional ByVal fWaitCancel As Boolean = False, _
    Optional ByVal OwnerForm As Form = Nothing _
    ) As Integer

    On Error GoTo Err_PasswordCheck

    Dim intRet      As Integer

    If IsPassInHandle(hPassIn%) = 1 Then

        With m_frmPassInAry(hPassIn%)
            '認証呼び出し
            .PasswordLevel = intLevel           'パスワード認証レベル
            .AuthRetry = intRetry               'リトライ回数
            .UpperAuth = fUpperAuth             '上権限認証フラグ
            .WaitCancel = fWaitCancel           'キャンセル待ちフラグ
            If Not (OwnerForm Is Nothing) Then
                .OwnerForm = OwnerForm
            End If

            '認証フォーム起動
            .AuthRequest

        End With
        intRet% = 0
    Else
        intRet% = -1
    End If

Err_Ret:
    PasswordCheck% = intRet%
    Exit Function

Err_PasswordCheck:
    intRet% = Err.Number
    Resume Err_Ret
End Function

'=======================================================================
' パスワードチェック
'引数
'intLevel       :対象のパスワードレベル -1:ｽｰﾊﾟｰﾕｰｻﾞｰ 1-9:ﾉｰﾏﾙﾕｰｻﾞｰLevel 0:認証しない(すぐ戻ってくる)
'intRetry       :リトライ回数 -1:無限 0:リトライ無し >=1:n回リトライする（省略可：でふぉ 3）
'fUpperAuth     :上位権限の有無（省略可：でふぉ 有）
'fWaitCancel    :リトライアウトの時、キャンセル入力を待つかどうか（省略可：でふぉ 待たない)
'戻り値
'   -1          :エラー
'   0           :インスタンスオーバー（最大インスタンス数制限）
'   >0          :成功(ハンドル)
'=======================================================================
Public Function PasswordCheckEx(ByVal intLevel As Integer, Optional ByVal intRetry As Integer = 3, Optional ByVal fUpperAuth As Boolean = True, Optional ByVal fWaitCancel As Boolean = False) As Integer

    On Error GoTo Err_PasswordCheckEx

    Dim hPassIn     As Integer
    Dim intRet      As Integer

    hPassIn% = GetNewPassInHandle
    If hPassIn% > 0 Then
        With m_frmPassInAry(hPassIn%)
            '認証呼び出し
            .PasswordLevel = intLevel           'パスワード認証レベル
            .AuthRetry = intRetry               'リトライ回数
            .UpperAuth = fUpperAuth             '上権限認証フラグ
            .WaitCancel = fWaitCancel           'キャンセル待ちフラグ

            '認証フォーム起動
            .AuthRequest
        End With
        intRet% = hPassIn%
    Else
        intRet% = 0
    End If

Err_Ret:
    PasswordCheckEx% = intRet%
    Exit Function

Err_PasswordCheckEx:
    intRet% = -1
    Resume Err_Ret
End Function

'=======================================================================
' パスワードチェックのステイタスを調べます。
'戻り値
'Return Value   :   -1      エラー
'               :   0      実行中
'               :   1       認証失敗
'               :   2       ノーマルユーザー
'               :   3       スーパーユーザー
'=======================================================================
Public Function PasswordCheckStatus(ByVal hPassIn As Integer) As PasswordAuthResultConst

    On Error GoTo Err_PasswordCheckStatus

    Dim intRet      As PasswordAuthResultConst

    '使用中の有効なハンドルか？
    If IsPassInHandle(hPassIn) = 1 Then

        With m_frmPassInAry(hPassIn%)
        If .AuthTerminate Then
            If .AuthSuccess Then
                If .SuperUser Then
                    intRet = PASS_AUTH_SUPERUSER
                Else
                    intRet = PASS_AUTH_OK
                End If
            Else
                intRet = PASS_AUTH_NG
            End If
        Else
            intRet = PASS_AUTH_EXECUTING
        End If
        End With
    Else
        intRet = PASS_AUTH_ERROR
    End If

Err_Ret:
    PasswordCheckStatus = intRet
    Exit Function

Err_PasswordCheckStatus:
    intRet = PASS_AUTH_ERROR
    Resume Err_Ret

End Function

'=======================================================================
' パスワードチェックのステイタスを調べます。
'戻り値
'Return Value   :   -1      エラー
'               :   0      実行中
'               :   1       認証失敗
'               :   2       ノーマルユーザー
'               :   3       スーパーユーザー
'=======================================================================
Public Function PasswordCheckStatusEx(ByVal hPassIn As Integer) As PasswordAuthResultConst

    On Error GoTo Err_PasswordCheckStatusEx

    Dim intRet      As PasswordAuthResultConst

    '使用中の有効なハンドルか？
    If IsPassInHandle(hPassIn) = 1 Then

        With m_frmPassInAry(hPassIn%)
        If .AuthTerminate Then
            If .AuthSuccess Then
                If .SuperUser Then
                    intRet = PASS_AUTH_SUPERUSER
                Else
                    intRet = PASS_AUTH_OK
                End If
            Else
                intRet = PASS_AUTH_NG
            End If
            Call ReleasePassInHandle(hPassIn%)
        Else
            intRet = PASS_AUTH_EXECUTING
        End If
        End With
    Else
        intRet = PASS_AUTH_ERROR
    End If

Err_Ret:
    PasswordCheckStatusEx = intRet
    Exit Function

Err_PasswordCheckStatusEx:
    intRet = PASS_AUTH_ERROR
    Resume Err_Ret

End Function

'=======================================================================
' パスワードチェックを中断します。ABORTとしてイベントを起動します。
'戻り値
'Return Value   :   -1     NG
'               :   0      OK
'備考
' ハンドルの開放はしません。
'=======================================================================
Public Function AbortPasswordCheck(hPassIn As Integer) As Integer
    Dim intRet      As Integer

    If IsPassInHandle(hPassIn) = 1 Then
        m_frmPassInAry(hPassIn).AuthAbort (True)
        intRet = 0
    Else
        intRet = -1
    End If
    AbortPasswordCheck = intRet

End Function

'=======================================================================
' すべてのパスワードチェックを中断します。
'備考
' すべてのハンドルを開放します。イベントは発生しません。
'=======================================================================
Public Sub AbortAllPasswordCheck()

    Dim intLp       As Integer

    For intLp = 1 To DEFP_PASSIN_MAXINST%
        If m_fPassInFlag(intLp) Then
            Call m_frmPassInAry(intLp).AuthAbort(False)
            Call ReleasePassInHandle(intLp)
        End If
    Next intLp

End Sub


'PassInフォームのインスタンスへの参照を取得します。
Public Function GetPassInFormInstance(ByVal hPassIn As Integer) As frmPasswordInput

    If IsPassInHandle(hPassIn%) = 1 Then
        Set GetPassInFormInstance = m_frmPassInAry(hPassIn%)
    End If

    Exit Function

End Function

' 再度DBから情報を取得する為にパスワードテーブル初期化
Public Sub subInitPassWordTable()

    Dim intLp1      As Integer

    For intLp1% = 1 To DEF_PASSWORD_MAX% + 1
        ' 初期化
        uPasswordTable(intLp1%).strLastEditting$ = ""
    Next intLp1%

End Sub

Public Function fncLoadPassWordArray(ByVal strFilename As String, _
                                    ByRef strPasswordArray() As String, _
                                    Optional ByVal strCommentOut As String = ";") As Long

    Dim lngRet              As Long
    Dim strValue            As String
    Dim intLp               As Integer
    Dim intLevel            As Integer
    Dim intCount            As Integer

    'テキストファイルオープン
    If 0 < ReadTextToString(strFilename, strPasswordArray()) Then
        For intLp = LBound(strPasswordArray) To UBound(strPasswordArray)
            '行の分割
            If 0 < InStr(strPasswordArray(intLp), strCommentOut) Then
                strPasswordArray(intLp) = Left(strPasswordArray(intLp), InStr(strPasswordArray(intLp), strCommentOut) - 1)
            End If

            '空白行の除去
            If strPasswordArray(intLp) <> "" Then
                '1行目がLevel番号として無効な行を除去
                lngRet = fncReadCSV(strPasswordArray(intLp), 1, strValue)
                lngRet = lngRet + lngRet: intLevel = NullPatchInteger%(strValue)
                If IsNumeric(intLevel) And lngRet = 0 Then
                    intCount = intCount + 1

                    '配列に取得
                    If intCount = 1 Then
                        ReDim strDestArray(1 To 1)
                    Else
                        ReDim Preserve strDestArray(1 To intCount)
                    End If
                    strDestArray(intCount) = strPasswordArray(intLp)

                End If
            End If
        Next intLp

        If (intCount = DEF_PASSWORD_MAX% + 1) And (lngRet = 0) Then _
            fncLoadPassWordArray = True
    End If

End Function

'PW配列から単一のセクションを取得
Public Function fncReadCSV(ByVal strSourceValue As String, _
                            ByVal intSectionPos As Integer, _
                            ByRef strValue As String, _
                            Optional ByVal strDemiliter As String = ",") As Long

On Error GoTo ErrorExit

    Dim strTempArray()  As String
    Dim tmpValue        As String

    '初期化
    tmpValue = ""

    '区切文字のチェック
    If 0 < InStr(strSourceValue, strDemiliter) Then
        strTempArray = Split(strSourceValue, strDemiliter)
        '取得位置のチェック
        If intSectionPos <= UBound(strTempArray) + 1 Then
            tmpValue = strTempArray(intSectionPos - 1)
        End If
    End If

    strValue = tmpValue

ErrorExit:
    fncReadCSV = Err.Number

End Function

'=======================================================================
'       Create CSV
'=======================================================================
Private Function pCreatePasswordCSV(strDirectory As String) As Long

    Dim strFile     As String
    Dim Ip1         As Integer
    Dim strValue    As String
    Dim strTempValue() As String
    '
    Err.Clear: On Local Error GoTo pErr
    '
    strFile$ = strDirectory$ & DEFP_PASSWORD_DATA$

    'パスワードの初期化
    Call pInitPassword(0)       ' Password Table 初期化
    '
    ' 既に同じファイルが存在する場合は消す。
    If Dir$(strFile$, vbHidden) = DEFP_PASSWORD_DATA$ Then
        SetAttr strFile$, vbNormal
        Kill strFile$
    End If

    'Password構造体から書込み用配列へコピー
    ReDim strTempValue(1 To DEF_PASSWORD_MAX% + 1) As String
    For Ip1 = 1 To DEF_PASSWORD_MAX% + 1
        With uPasswordTable(Ip1)
            strValue = .intLevelNumber & "," & _
                       .strLevelName & "," & _
                       .strLastEditting & "," & _
                       .strPassword
            strTempValue(Ip1) = strValue
        End With
    Next Ip1

    'テキストファイルへ書き込み
    WriteTextFile strFile$, strTempValue(), "Output"
    SetAttr strFile$, vbHidden

' <<<<< Error 処理 >>>>>
pErr:
    pCreatePasswordCSV& = Err.Number

End Function

