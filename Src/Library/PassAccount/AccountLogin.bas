Attribute VB_Name = "AccountLogin"
'============================================================================
'
'       ウェハー剥離装置
'
'           [ AccountLogin ]
'
'           Account Login Form Control Module
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit

Public Const DEFP_LOGIN_MAXINST% = 1                  ' Password Input Formの最大インスタンス数

Private m_fLoginFlag(1 To DEFP_LOGIN_MAXINST%) As Boolean
Private m_frmLoginAry(1 To DEFP_LOGIN_MAXINST%) As frmAccountInput

Private m_fAccountLibInitialized As Boolean              'Account Lib初期化済みフラグ

Private m_fNoPasswordCheck As Boolean                     'PasswordCheckを省略する時にTrue

Private m_strConfPath   As String
Private m_strDataPath   As String

'アカウント認証結果のリザルト定数
Public Enum AccountAuthResultConst
    AC_AUTH_ERROR = -1                     'エラー
    AC_AUTH_EXECUTING = 0                  '実行中
    AC_AUTH_NG = 1                         '認証失敗
    AC_AUTH_OK = 2                         '認証成功
End Enum

'アカウントLibの初期化
Public Function InitializeAccountLogin(Optional swNoPassCheck As Boolean = False) As Boolean

    Dim intResult       As Integer
    Dim intLp           As Integer
    Dim strConfPath     As String
    Dim strDataPath     As String

    '内部参照配列の明示的開放(念のため)
    For intLp = 1 To DEFP_LOGIN_MAXINST%
        m_fLoginFlag(intLp) = False
        Set m_frmLoginAry(intLp) = Nothing
    Next intLp

    m_strConfPath = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST1_DIR$ 'List1
    m_strDataPath = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_LIST2_DIR$ 'List2

    'AccountLibの初期化
    intResult = AccountInfoInitialize(m_strConfPath, m_strDataPath)

    'パスワードチェックフラグの設定
    m_fNoPasswordCheck = swNoPassCheck

    '初期化済みフラグの設定
    If intResult = 0 Then
        m_fAccountLibInitialized = True
    Else
        m_fAccountLibInitialized = False
    End If

    InitializeAccountLogin = intResult

End Function

Public Sub TerminateAccountLogin(bMode As Boolean)

    Dim intLp           As Integer
    Dim strAccount      As String
    Dim strLoginName    As String

    '現在のログイン情報の初期化
    If Not bMode Then
        Call SetCurrentLoginUserName("")
    
    Else
        ' 起動時の自動ログインアカウントを設定する
        strAccount$ = g_typSystemParam.typOther.strAutoLoginAccount$
        strLoginName$ = GetCurrentLoginUserName()
        If strAccount$ <> "" And strAccount$ <> strLoginName$ Then
            Call SetCurrentLoginUserName(strAccount$)
        End If
    End If

    '内部参照配列の明示的開放
    For intLp = 1 To DEFP_LOGIN_MAXINST%
        m_fLoginFlag(intLp) = False
        Set m_frmLoginAry(intLp) = Nothing
    Next intLp

    'アカウントLibの終了処理
    Call AccountInfoTerminate

End Sub

'パスワードをチェックしない時にTrueを返します。
Public Function GetNoPasswordCheckFlag() As Boolean

    GetNoPasswordCheckFlag = m_fNoPasswordCheck

End Function

'現在のアクティブなログインユーザーの名前を設定します。
Public Sub SetCurrentLoginUserName(strUserName As String)

    If m_fAccountLibInitialized Then
        Call WriteCurrentUserName(strUserName)
    End If

End Sub

'現在のアクティブなログインユーザーの名前を返します。
Public Function GetCurrentLoginUserName() As String

    If m_fAccountLibInitialized Then
        GetCurrentLoginUserName = ReadCurrentUserName()
    Else
        GetCurrentLoginUserName = ""
    End If

End Function

'現在のアクティブなログインユーザーNoを返します。
Public Function GetCurrentLoginUserNo() As Integer
    Dim strUser         As String
    Dim intUserNo       As Integer
    Dim intLp           As Integer
    Dim clsAccounts     As CAccounts

    intUserNo% = 0
    Set clsAccounts = GetAccountInfos()
    strUser$ = GetCurrentLoginUserName$
    With clsAccounts
        For intLp% = 1 To .AccountCount
            If strUser$ = .Item(intLp%).Name$ Then
                intUserNo% = intLp%
                Exit For
            End If
        Next intLp%
    End With
    Set clsAccounts = Nothing
    GetCurrentLoginUserNo% = intUserNo%
End Function

'現在のアクティブなログインユーザーの情報を設定します。
Public Sub SetCurrentLoginAccount(clsAccount As CAccount)

    If m_fAccountLibInitialized Then
        Call WriteCurrentUserName(clsAccount.Name)
    End If

End Sub

'現在のアクティブなログインユーザーの情報を返します。
Public Function GetCurrentLoginAccount(clsAccount As CAccount) As Integer
    Dim strName         As String

    If m_fAccountLibInitialized Then
        strName = ReadCurrentUserName()
        If Len(Trim$(strName)) <= 0 Then
            Set clsAccount = New CAccount
            clsAccount.Name = ""
            GetCurrentLoginAccount = -1
        Else
            If strName = DEF_SV_ACCOUNT Then
                Set clsAccount = New CAccount
                clsAccount.Name = DEF_SV_ACCOUNT
                GetCurrentLoginAccount = 0
            Else
                On Error Resume Next
                Set clsAccount = GetAccountInfos.Item(strName)
                If Err.Number = 0 Then
                    GetCurrentLoginAccount = 0
                Else
                    Set clsAccount = New CAccount
                    clsAccount.Name = ""
                    GetCurrentLoginAccount = -1
                End If
            End If
        End If
    Else
        Set clsAccount = New CAccount
        clsAccount.Name = ""
        GetCurrentLoginAccount = -1
    End If

End Function

' 機能ごとのログインユーザーの名前を設定します
Public Sub SetFunctionLoginUserName(ByVal intFunctionNO As Integer, _
                                    ByVal strUserName As String)

    If m_fAccountLibInitialized Then
        Call WriteFunctionLoginUserName(intFunctionNO, strUserName)
    End If

End Sub

'機能ごとのログインユーザーの名前を返します。
Public Function GetFunctionLoginUserName(intFunctionNO As Integer) As String
    If m_fAccountLibInitialized Then
        GetFunctionLoginUserName$ = ReadFunctionLoginUserName$(intFunctionNO%)
    Else
        GetFunctionLoginUserName$ = ""
    End If
End Function

'Loginのハンドルの正当性を調べます
'True:正当
Public Function IsLoginHandle(ByVal hLogin As Integer) As Integer
    Dim intRet      As Integer

    If hLogin% >= 0 And hLogin% <= DEFP_LOGIN_MAXINST% Then
        If m_fLoginFlag(hLogin%) Then
            intRet% = 1
        Else
            intRet% = 0
        End If
    Else
        intRet% = -1
    End If

    IsLoginHandle% = intRet%

End Function

'新しいLoginのハンドルを取得します。
'戻り値 ：-1    ハンドル取得失敗
'       :>0     ハンドル
Public Function GetNewLoginHandle() As Integer
    Dim intLp       As Integer
    Dim intRet      As Integer

    intRet% = -1
    For intLp% = 1 To DEFP_LOGIN_MAXINST%
        If Not m_fLoginFlag(intLp%) Then
            intRet% = intLp%
            'ハンドル使用中に
            m_fLoginFlag(intLp%) = True
            Set m_frmLoginAry(intLp%) = New frmAccountInput
            Load m_frmLoginAry(intLp%)
            Exit For
        End If
    Next intLp%
    GetNewLoginHandle% = intRet%

End Function

'Loginハンドルを開放します。
Public Function ReleaseLoginHandle(ByVal hLogin As Integer) As Integer
    Dim intRet      As Integer

    If IsLoginHandle(hLogin%) = 1 Then
        Unload m_frmLoginAry(hLogin%)
        Set m_frmLoginAry(hLogin%) = Nothing
        m_fLoginFlag(hLogin%) = False
        intRet% = 0
    Else
        intRet% = -1
    End If

    ReleaseLoginHandle% = intRet%

End Function

'=======================================================================
' パスワードチェック
'引数
'intRetry       :リトライ回数 -1:無限 0:リトライ無し >=1:n回リトライする（省略可：でふぉ 3）
'fWaitCancel    :リトライアウトの時、キャンセル入力を待つかどうか（省略可：でふぉ 待たない)
'戻り値
'   -1          :インスタンスオーバー（最大インスタンス数制限）
'   0           :成功
'   n>0         :エラー
'=======================================================================
Public Function LoginCheck(ByVal hLogin As Integer, Optional ByVal intRetry As Integer = 3, Optional ByVal fWaitCancel As Boolean = False) As Integer
    Dim intRet      As Integer

    If IsLoginHandle(hLogin%) = 1 Then

        With m_frmLoginAry(hLogin%)
            '認証呼び出し
            .AuthRetry = intRetry               'リトライ回数
            .WaitCancel = fWaitCancel           'キャンセル待ちフラグ

            '認証フォーム起動
            .AuthRequest

        End With
        intRet% = 0
    Else
        intRet% = -1
    End If

    LoginCheck% = intRet%

End Function

'=======================================================================
' パスワードチェック
'引数
'intRetry       :リトライ回数 -1:無限 0:リトライ無し >=1:n回リトライする（省略可：でふぉ 3）
'fWaitCancel    :リトライアウトの時、キャンセル入力を待つかどうか（省略可：でふぉ 待たない)
'戻り値
'   -1          :エラー
'   0           :インスタンスオーバー（最大インスタンス数制限）
'   >0          :成功(ハンドル)
'=======================================================================
Public Function LoginCheckEx(Optional ByVal intRetry As Integer = 3, Optional ByVal fWaitCancel As Boolean = False) As Integer
    Dim hLogin  As Integer
    Dim intRet  As Integer

    hLogin% = GetNewLoginHandle
    If hLogin% > 0 Then
        With m_frmLoginAry(hLogin%)
            '認証呼び出し
            .AuthRetry = intRetry               'リトライ回数
            .WaitCancel = fWaitCancel           'キャンセル待ちフラグ

            '認証フォーム起動
            .AuthRequest
        End With
        intRet% = hLogin%
    Else
        intRet% = 0
    End If

    LoginCheckEx% = intRet%

End Function

'=======================================================================
' パスワードチェックのステイタスを調べます。
'戻り値
'Return Value   :   -1      エラー
'               :   0      実行中
'               :   1       認証失敗
'               :   2       認証成功
'=======================================================================
Public Function LoginCheckStatus(ByVal hLogin As Integer, clsAccount As CAccount) As AccountAuthResultConst

    Dim intRet      As AccountAuthResultConst

    '使用中の有効なハンドルか？
    If IsLoginHandle(hLogin) = 1 Then

        With m_frmLoginAry(hLogin%)
        If .AuthTerminate Then
            If .AuthSuccess Then
                intRet = AC_AUTH_OK
                Set clsAccount = GetAccountInfos.Item(.Account)
            Else
                intRet = AC_AUTH_NG
            End If
        Else
            intRet = AC_AUTH_EXECUTING
        End If
        End With
    Else
        intRet = AC_AUTH_ERROR
    End If

    LoginCheckStatus = intRet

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
Public Function LoginCheckStatusEx(ByVal hLogin As Integer, clsAccount As CAccount) As AccountAuthResultConst

    Dim intRet      As AccountAuthResultConst

    '使用中の有効なハンドルか？
    If IsLoginHandle(hLogin) = 1 Then

        With m_frmLoginAry(hLogin%)
        If .AuthTerminate Then
            If .AuthSuccess Then
                intRet = AC_AUTH_OK
                Set clsAccount = GetAccountInfos.Item(.Account)
            Else
                intRet = AC_AUTH_NG
            End If
            Call ReleaseLoginHandle(hLogin%)
        Else
            intRet = AC_AUTH_EXECUTING
        End If
        End With
    Else
        intRet = AC_AUTH_ERROR
    End If

    LoginCheckStatusEx = intRet

End Function

'Loginフォームのインスタンスへの参照を取得します。
Public Function GetLoginFormInstance(ByVal hLogin As Integer) As frmAccountInput

    If IsLoginHandle(hLogin%) = 1 Then
        Set GetLoginFormInstance = m_frmLoginAry(hLogin%)
    End If

End Function


'指定された機能番号の機能のカレントユーザーの利用が許可されているかを返します。
Public Function CheckExecuteEnabled(ByVal intFuncNo As Integer) As Boolean

    Dim intLp           As Integer
    Dim fRet            As Boolean
    Dim strName         As String
    Dim clsCurAccount   As CAccount

    fRet = False
    If GetCurrentLoginAccount(clsCurAccount) = 0 Then
        '誰かログイン中
        With clsCurAccount
        If .Name = DEF_SV_ACCOUNT Then
            'SuperUser 無条件OK
            fRet = True
        Else
            '利用可能機能リストより検索
            For intLp = 1 To .UseFunctionsCount
                If .UseFunctions(intLp) = intFuncNo Then
                    fRet = True
                    Exit For
                End If
            Next intLp
        End If
        End With
    End If

    CheckExecuteEnabled = fRet

End Function

'現在のアクティブユーザーの設定
Private Sub WriteCurrentUserName(strUserName As String)

    Dim intResult   As Integer
    Dim strKey      As String
    Dim strPath     As String
    Dim strData     As String

    strKey$ = DEF_ACCOUNT_SYSTEM_KEY
    strPath$ = m_strDataPath & DEF_ACCOUNT_DATFILE$
    strData$ = DEF_ACCOUNT_CURUSER_NAME

    intResult = vbPutIniString(strKey$, strData$, strUserName, strPath$)

End Sub

'現在のアクティブユーザーの取得
Private Function ReadCurrentUserName() As String
    Dim strKey      As String
    Dim strPath     As String
    Dim strData     As String
    Dim strWk       As String

    strKey$ = DEF_ACCOUNT_SYSTEM_KEY
    strPath$ = m_strDataPath & DEF_ACCOUNT_DATFILE$
    strData$ = DEF_ACCOUNT_CURUSER_NAME

    strWk = vbGetIniString(strKey, strData, "", strPath, ";")
    strWk = vbTrim$(strWk)

    ReadCurrentUserName = strWk

End Function

' 機能(Function No)ごとのログインユーザーの設定
Private Sub WriteFunctionLoginUserName(ByVal intFunctionNO As Integer, _
                                       ByVal strLoginUserName As String)

    Dim intResult   As Integer
    Dim strKey      As String
    Dim strPath     As String
    Dim strData     As String

    strKey$ = DEF_ACCOUNT_LOGIN_KEY
    strPath$ = m_strDataPath & DEF_ACCOUNT_DATFILE$
    strData$ = DEF_ACCOUNT_FUNCTION_NAME & Right$("000" & Trim$(CStr(intFunctionNO%)), 3)

    intResult = vbPutIniString(strKey$, strData$, strLoginUserName, strPath$)

End Sub

' 機能(Function No)ごとのログインユーザーの取得
Private Function ReadFunctionLoginUserName(intFunctionNO As Integer) As String

    Dim strKey      As String
    Dim strPath     As String
    Dim strData     As String
    Dim strWk       As String

    strKey$ = DEF_ACCOUNT_LOGIN_KEY
    strPath$ = m_strDataPath & DEF_ACCOUNT_DATFILE$
    strData$ = DEF_ACCOUNT_FUNCTION_NAME & _
               Right$("000" & Trim$(CStr(intFunctionNO%)), 3)

    strWk = vbGetIniString(strKey, strData, "", strPath, ";")
    strWk = vbTrim$(strWk)

    ReadFunctionLoginUserName$ = strWk

End Function

Public Function CheckExecutable(ByVal intFuncNo As Integer, _
                                Optional ByVal blnOtherCondition As Boolean = False, _
                                Optional ByVal strFuncName As String = "") As Boolean

    Dim blnRet      As Boolean
    Dim blnResult   As Boolean
    Dim strMsg      As String
    
    blnRet = True
    
    blnResult = CheckExecuteEnabled(intFuncNo%)
    If (blnOtherCondition <> True) And (blnResult <> True) Then
        strMsg$ = "There is no executed authority."

        Call frmMsgBox.ShowMessageBox(strFuncName$, strMsg$, 5000)
        blnRet = False
    End If

    CheckExecutable = blnRet

End Function
