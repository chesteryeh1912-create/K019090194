Attribute VB_Name = "ParameterLibrary"
Option Explicit

Public Const C_EX_TYPE  As String = ".dat"      ' 引き渡しデータファイル拡張子
Public Const C_SV_FILE  As String = "SV"        ' SetValueファイル
Public Const C_EQ_FILE  As String = "EQ"        ' EquipmentParameterファイル
Public Const C_PS_FILE  As String = "PS"        ' PSIOCSファイル

Public Const C_RANDOM   As String = "R_"        ' ランダムファイル識別子
Public Const C_SEQENT   As String = "S_"        ' シーケンシャルファイル識別子

Private Const m_C_SEQFILE_MAX% = 10     ' Sequentialファイル最大数

Public Type ParamValueType
    strItemNo   As String * 4           ' アイテム番号
    strUnUse    As String * 1           ' 未使用項目
    strWProtect As String * 1           ' 書き込み禁止項目
    strChange   As String * 1           ' 変更フラグ 0:変更無し 1:変更あり
    strValue    As String * 8           ' 設定値
End Type

Public typParamValue As ParamValueType

' フォーム番号定義
Public Enum enmParameterFormStatus
    eFormSetValue& = 0
    eFormEquipmentPara&
    eFormPsiocsPara&
    eFormIOMonitor&
End Enum

Public Enum eParameterSaveFunction
    sftNothing& = 0&
    sftSaveEq&
    sftSaveSetvalue&
    sftSavePsiocs&
    sftFncAuthSaveEq& = 21&
    sftFncAuthFileEq&
    sftFncAuthSaveSetValue&
    sftFncAuthFileSetValue&
    sftFncAhthSavePsiocs&
    sftFncAuthFilePsiocs&
End Enum

' パラメータユーティリティフォーム表示ステータスフラグ
Private intParameterFormEnableFlag      As Integer

' パラメータユーティリティフォームステータス設定(モニタ側にて使用)
Public Function fncSetParamFormEnableFlag(ByVal intFlag As Integer) As Integer

    intParameterFormEnableFlag% = intFlag%
    
End Function

' パラメータユーティリティフォームステータス取得(モニタ側にて使用)
Public Function fncGetParamFormEnableFlag() As Integer

    fncGetParamFormEnableFlag% = intParameterFormEnableFlag%

End Function

' パラメータユーティリティフォームステータスフラグ取得(モニタ側にて使用)
Public Function fncCheckParamFormEnableFlag(ByVal intFormNo As Integer) As Boolean

    Dim blnResult       As Boolean
    
    If BitGet%(intParameterFormEnableFlag%, intFormNo%) <> 0 Then
        blnResult = True
    Else
        blnResult = False
    End If
    
    fncCheckParamFormEnableFlag = blnResult

End Function

' 設定値引き渡し未使用シーケンシャルデータファイルを検索する。(モニタのみ使用)
' 見つかれば、未使用ファイル番号を返し、見つからなければ""を返す。
Private Function fncSearchParamSequentialFile(strFileType As String, strDataPath As String) As String

    Dim intCounter      As Integer
    Dim strFileName     As String
    
    For intCounter = 1 To m_C_SEQFILE_MAX%
    
        strFileName = C_SEQENT$ & strFileType & Right$("00" & CStr(intCounter), 2) & C_EX_TYPE$
        If Dir$(strDataPath & strFileName$) <> strFileName$ Then
            fncSearchParamSequentialFile$ = strFileName$            ' 空きシーケンシャルファイル名設定
            Exit Function
        End If
    
    Next intCounter
    
    fncSearchParamSequentialFile$ = ""

End Function

' 設定値引き渡しシーケンシャルデータファイルを削除する。(パラメータユーティリティのみ使用)
' データフォルダ内にシーケンシャルファイルが存在すれば、すべて削除する。
Private Function fncDeleteParamSequentialFile(strFileType As String, strDataPath As String) As Integer

    Dim intCounter      As Integer
    Dim strFileName     As String
    
    On Error GoTo Err
    
    For intCounter = 1 To m_C_SEQFILE_MAX%
    
        strFileName = C_SEQENT$ & strFileType & Right$("00" & CStr(intCounter), 2) & C_EX_TYPE$
        
        If Dir$(strDataPath & strFileName) = strFileName$ Then
            Kill (strDataPath$ & strFileName$)
        End If
    
    Next intCounter
    
    fncDeleteParamSequentialFile = 0
    
    Exit Function
    
Err:
    Resume ErrExit:
    
ErrExit:
    fncDeleteParamSequentialFile = Err.Number
    ' Error Log
    Call subLocalLogPrintAlwaysER("ParameterLibrary fncDeleteParamSequentialFile ERR NO = " & CStr(Err.Number) & " " & Err.Description, True)

End Function

' 設定値引き渡しランダムデータファイルを初期化する(パラメータユーティリティのみ使用)
Public Function fncInitParamDataFile(intFileNo As Integer, strFileType As String, strNo() As String, _
                                        strAt() As String, strProtect() As String, strSetValue() As String) As Integer

    Dim intRet              As Integer
    Dim intMax              As Integer
    Dim intCounter          As Integer
    Dim intFileNumber       As Integer
    Dim strDataPath         As String
    Dim strFileName         As String
    
    On Error GoTo Err
    
    intFileNumber% = 0
    
    ' 引数チェック
    If intFileNo < 1 Then
        fncInitParamDataFile = -1
        Exit Function
    End If
        
    ' データファイルパス設定
    strDataPath = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_TMP_DIR$ & SYS_PARAM_DIR$
    
    ' ファイル名設定
    strFileName = C_RANDOM$ & strFileType & Right$("00" & CStr(intFileNo), 2) & C_EX_TYPE$
    
    ' ランダムファイル存在チェック
    If Dir$(strDataPath$ & strFileName$) = strFileName$ Then
        Kill (strDataPath$ & strFileName$)
    End If
    
    ' シーケンシャルファイル存在チェック
    intRet = fncDeleteParamSequentialFile(strFileType, strDataPath)
    
    ' データファイル作成
    intFileNumber% = FreeFile
    Open strDataPath & strFileName For Random Access Write As #intFileNumber% Len = Len(typParamValue)
        
        intMax% = UBound(strSetValue)
        For intCounter = 1 To intMax%
            
            typParamValue.strItemNo = Right$("0000" & strNo(intCounter), 4)
            typParamValue.strUnUse = strAt(intCounter)
            typParamValue.strWProtect = strProtect(intCounter)
            typParamValue.strChange = "0"
            typParamValue.strValue = strSetValue(intCounter)
            
            Put #intFileNumber%, CInt("0" & strNo(intCounter)), typParamValue
        
        Next intCounter
        
    Close #intFileNumber%
    
    intFileNumber% = 0
    
    fncInitParamDataFile = 0
    
    Exit Function
    
Err:
    Resume ErrExit
    
ErrExit:
    ' Error Log
    Call subLocalLogPrintAlwaysER("ParameterLibrary fncInitParamDataFile ERR NO = " & CStr(Err.Number) & " " & Err.Description, True)
    
    If intFileNumber% > 0 Then
        Close #intFileNumber%
    End If
    fncInitParamDataFile = Err.Number
End Function

' 設定値引き渡しデータファイル(ランダム形式)を一括更新する(パラメータユーティリティで使用)
Public Function fncSetParamRandomFile1(intFileNo As Integer, strFileType As String, strNo() As String, strSetValue() As String) As Integer

    Dim intRet              As Integer
    Dim intMax              As Integer
    Dim intCounter          As Integer
    Dim intFileNumber       As Integer
    Dim intItemNo           As Integer
    Dim strFileNumber       As String
    Dim strDataPath         As String
    Dim strFileName         As String
    
    On Error GoTo Err
    
    intFileNumber% = 0
    
    ' 引数チェック
    If intFileNo < 1 Then
        fncSetParamRandomFile1 = -1
        Exit Function
    End If
        
    strFileNumber$ = CStr(intFileNo%)
    
    ' データファイルパス設定
    strDataPath = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_TMP_DIR$ & SYS_PARAM_DIR$
    
    ' ファイル名設定
    strFileName = C_RANDOM$ & strFileType & Right$("00" & CStr(intFileNo), 2) & C_EX_TYPE$
    
    intMax% = UBound(strSetValue)
    
    ' 書き込み前データチェック
    For intCounter% = 1 To intMax%
    
        intItemNo% = CInt("0" & strNo(intCounter%))
        
        If intItemNo% > 0 Then
            intRet% = fncSetParameterCheck%(strFileType$, strFileNumber$, strNo$(intCounter%), strSetValue$(intCounter%))
    
            ' 書き込み予定データ異常
            If intRet% <> 0 Then
                fncSetParamRandomFile1% = intRet%
                Exit Function
            End If
        End If
        
    Next intCounter%
    
    ' データファイル更新
    intFileNumber% = FreeFile
    Open strDataPath & strFileName For Random Access Read Write As #intFileNumber Len = Len(typParamValue)
        
        For intCounter = 1 To intMax%
            
            intItemNo = CInt("0" & strNo(intCounter))
            
            If intItemNo > 0 Then
            
                Get #intFileNumber%, intItemNo, typParamValue
                
                typParamValue.strValue = strSetValue(intCounter)
                
                Put #intFileNumber%, intItemNo, typParamValue
        
            End If
        
        Next intCounter
        
    Close #intFileNumber%
    
    intFileNumber% = 0
    
    fncSetParamRandomFile1 = 0
    
    Exit Function
    
Err:
    ' Error Log
    Call subLocalLogPrintAlwaysER("ParameterLibrary fncSetParamRandomFile1 ERR NO = " & CStr(Err.Number) & " " & Err.Description, True)
    
    If intFileNumber% > 0 Then
        Close #intFileNumber%
    End If
    Resume ErrExit
    
ErrExit:
    fncSetParamRandomFile1 = -99
    
End Function

' 設定値引き渡しデータファイル(ランダム形式)を更新する(パラメータユーティリティのみ使用)
'   intFileType     = 変更するパラメータ種別(C_SV_FILE$等)
'   intFileNo       = 更新するファイル番号
'   strNo           = 変更する設定値番号
'   strSetValue     = 設定値
' をセットして実行する。
' エラーコードが帰ってきた場合は、書込みを行なっていない。
Public Function fncSetParamRandomFile2(strFileType As String, intFileNo As Integer, intItemNo As Integer, strSetValue As String) As Integer

    Dim intRet              As Integer
    Dim intFileNumber       As Integer
    Dim strDataPath         As String
    Dim strFileName         As String
    
    On Error GoTo Err
        
    intFileNumber% = 0
    
    ' データファイルパス設定
    strDataPath = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_TMP_DIR$ & SYS_PARAM_DIR$
    
    ' ファイル名設定
    strFileName = C_RANDOM$ & strFileType & Right$("00" & CStr(intFileNo), 2) & C_EX_TYPE$
    
    ' ファイル存在チェック
    If Dir$(strDataPath$ & strFileName$) <> strFileName$ Then
        Err.Raise 32763                 ' データファイル無し
    End If
    
    ' データファイル更新
    If intItemNo > 0 Then
        intFileNumber% = FreeFile
        Open strDataPath & strFileName For Random Access Read Write As #intFileNumber Len = Len(typParamValue)
        
     
            Get #intFileNumber%, intItemNo, typParamValue
            
            typParamValue.strValue = strSetValue
            
            Put #intFileNumber%, intItemNo, typParamValue
    
    
        Close #intFileNumber%
    End If
    
    intFileNumber% = 0
    
    fncSetParamRandomFile2% = 0
    
    Exit Function
    
Err:
    ' Error Log
    Call subLocalLogPrintAlwaysER("ParameterLibrary fncSetParamRandomFile2 ERR NO = " & CStr(Err.Number) & " " & Err.Description, True)

    If intFileNumber% > 0 Then
        Close #intFileNumber%
    End If
    Resume ErrExit
    
ErrExit:
    fncSetParamRandomFile2% = Err.Number
End Function

' 設定値引き渡しデータ(ランダム形式)を取得する
'   intFileType     = 変更するパラメータ種別(C_SV_FILE$等)
'   intFileNo       = 更新するファイル番号
'   strNo           = 変更する設定値番号
'   strSetValue     = 設定値
' をセットして実行する。
' エラーコードが帰ってきた場合は、書込みを行なっていない。
Public Function fncGetParamRandomFile2( _
    ByVal strFileType As String, ByVal intFileNo As Integer, _
    ByVal intItemNo As Integer, _
    ByRef strSetValue As String) As Integer

    Dim intRet              As Integer
    Dim intFileNumber       As Integer
    Dim strDataPath         As String
    Dim strFileName         As String
    
    On Error GoTo Err
    
    strSetValue = ""
    
    intFileNumber% = 0
    
    ' データファイルパス設定
    strDataPath = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_TMP_DIR$ & SYS_PARAM_DIR$
    
    ' ファイル名設定
    strFileName = C_RANDOM$ & strFileType & Right$("00" & CStr(intFileNo%), 2) & C_EX_TYPE$
    
    ' ファイル存在チェック
    If Dir$(strDataPath$ & strFileName$) <> strFileName$ Then
        Err.Raise 32763                 ' データファイル無し
    End If
    
    If intItemNo > 0 Then
        ' データファイル更新
        intFileNumber% = FreeFile
        Open strDataPath & strFileName For Random Access Read As #intFileNumber Len = Len(typParamValue)
        
     
            Get #intFileNumber%, intItemNo, typParamValue
            
            strSetValue = typParamValue.strValue
    
    
        Close #intFileNumber%
    End If
    
    intFileNumber% = 0
    
    fncGetParamRandomFile2% = 0
    
    Exit Function
    
Err:
    ' Error Log
    Call subLocalLogPrintAlwaysER("ParameterLibrary fncGetParamRandomFile2 ERR NO = " & CStr(Err.Number) & " " & Err.Description, True)
    
    If intFileNumber% > 0 Then
        Close #intFileNumber%
    End If
    Resume ErrExit
    
ErrExit:
    fncGetParamRandomFile2% = Err.Number
End Function

' 設定値が書き込み可能かチェックする
'   strFileType     = パラメータ種別  C_SV_FILE$=SetValue
'                                    C_EQ_FILE$=EquipmentParameter
'                                    C_PS_FILE$=PSIOCS
'   strFileNo       = ファイル番号
'   strItemNo       = 項目番号
'   strSetValue     = 設定値
Public Function fncSetParameterCheck(strFileType As String, strFileNo As String, strItemNo As String, strSetValue As String) As Integer

    Dim intRet              As Integer
    Dim intCounter          As Integer
    Dim intFileNumber       As Integer
    Dim intFileNo           As Integer  ' ファイル番号(複数ノード対応)
    Dim intItemNumber       As Integer  ' 項目番号
    Dim intMaxRecord        As Integer
    Dim strDataPath         As String
    Dim strFileName         As String
    Dim lngErr              As Long
    
    On Error GoTo Err
    
    intFileNumber% = 0
    
    ' ファイル番号チェック
    If DegitCheck(strFileNo$) = 0 Then
        Err.Raise 32762                 ' 引数異常
        Exit Function
    End If
    
    ' 項目番号チェック
    If DegitCheck(strItemNo$) = 0 Then
        Err.Raise 32762                 ' 引数異常
        Exit Function
    End If
    
    intFileNo% = CInt("0" & strFileNo$)
    intItemNumber% = CInt("0" & strItemNo$)
    
    ' 引数チェック
    If intFileNo% < 1 Or intItemNumber% < 1 Or _
        Len(Trim$(strSetValue)) <= 0 Or _
        Len(Trim$(strFileType)) <= 0 Then
        
        Err.Raise 32762                 ' 引数異常
        Exit Function
    
    End If
        
    ' データファイルパス設定
    strDataPath = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_TMP_DIR$ & SYS_PARAM_DIR$
    
    ' ファイル名設定
    strFileName = C_RANDOM$ & strFileType & Right$("00" & CStr(intFileNo), 2) & C_EX_TYPE$
    
    ' ファイル存在チェック
    If Dir$(strDataPath$ & strFileName$) <> strFileName$ Then
        Err.Raise 32763                 ' データファイル無し
    End If
    
    ' 書き込みプロテクトチェック
    intFileNumber% = FreeFile
    
    Open strDataPath & strFileName For Random Access Read As #intFileNumber Len = Len(typParamValue)
            
        intMaxRecord% = LOF(intFileNumber%) \ Len(typParamValue)
    
        If intItemNumber% <= intMaxRecord% Then
            
            If HexCheck(strSetValue) = 0 Then
                Err.Raise 32765         ' 設定値不正
            End If
            
            Get #intFileNumber%, intItemNumber%, typParamValue
            
            If typParamValue.strUnUse = "@" Then
                Err.Raise 32766         ' 未使用項目
            End If
            
            If typParamValue.strWProtect = "1" Then
                Err.Raise 32767         ' 書込禁止
            End If
            
        Else
            Err.Raise 32762             ' 引数異常
        End If
    Close #intFileNumber%
    
    intFileNumber% = 0
    
    fncSetParameterCheck% = 0
    
    Exit Function
    
Err:
    ' Error Log
    Call subLocalLogPrintAlwaysER("ParameterLibrary fncSetParameterCheck ERR NO = " & CStr(Err.Number) & " " & Err.Description, True)
    
    If intFileNumber% > 0 Then
        Close #intFileNumber%
    End If
    
    ' 異常判定
    lngErr& = Err.Number
    Select Case lngErr&
    Case 32762          ' 引数異常
        fncSetParameterCheck% = -1
    
    Case 32763          ' データファイル無し
        fncSetParameterCheck% = -2
    
    Case 32764          ' 予備
        fncSetParameterCheck% = -3
    
    Case 32765          ' 設定値不正
        fncSetParameterCheck% = -4
    
    Case 32766          ' 未使用項目
        fncSetParameterCheck% = -5
    
    Case 32767          ' 書込禁止
        fncSetParameterCheck% = -6
        
    Case Else           ' その他(レコード番号不正等)
        fncSetParameterCheck% = -7
    
    End Select
    
    Resume ErrExit
    
ErrExit:

End Function

' 設定値引き渡しデータファイル(シーケンシャル形式)を作成する(モニタ -> パラメータユーティリティ)
' モニタ側から設定値を変更するには、
'   strFileType     = 変更するパラメータ種別(C_SV_FILE$等)
'   strFileNo()     = 設定値番号
'   strItemNo()     = 変更する設定値番号
'   strSetValue()   = 設定値
' をセットして実行する。
' セットされるデータは書き込み可能判定を終了しているものとする。
'
Public Function fncSetParamSequentialFile(strFileType As String, strFileNo() As String, strItemNo() As String, strSetValue() As String) As Integer

    Dim intRet              As Integer
    Dim intMax              As Integer
    Dim intCounter          As Integer
    Dim intFileNumber       As Integer
    Dim intItemNo           As Integer
    Dim strDataPath         As String
    Dim strFileName         As String
    Dim strSendData         As String

    On Error GoTo Err

    intFileNumber% = 0
    
    ' データファイルパス設定
    strDataPath = SYS_MAIN_DIR$ & SYS_SUB_DIR$ & SYS_TMP_DIR$ & SYS_PARAM_DIR$
    
    ' 空きファイル名検索
    strFileName = fncSearchParamSequentialFile$(strFileType, strDataPath)
    
    If Len(Trim$(strFileName)) <= 0 Then
        ' 空きファイル名無し
        fncSetParamSequentialFile% = -1
    End If
    
    intFileNumber% = FreeFile
    
    ' ファイルオープン
    Open strDataPath & strFileName For Output As #intFileNumber%
    
        ' ファイル作成
        intMax% = UBound(strFileNo)
        For intCounter = 1 To intMax%
            
            Print #intFileNumber%, strFileNo(intCounter) & "," & strItemNo(intCounter) & "," & strSetValue(intCounter)
            
        Next intCounter
        
    Close #intFileNumber%
    
    intFileNumber% = 0
    
    ' パラメータユーティリティに書き込み要求送信
    ' 変更内容の格納されたシーケンシャルファイル名を送信
'    strSendData = typTcpIpParam.strMyHostID$ & typTcpIpParam.strTaskID(SYS_PARAM_TASK%) & _
'                    TCP_PARAMT_WRITEREQ$ & strFileName$
'    intRet = clsTaskComm(SYS_PARAM_TASK%).TcpIpSend(strSendData)
'    intRet% = g_SysMakeSendTcpIpSignal(SYS_PARAM_TASK%, TCP_PARAMT_WRITEREQ$, strFileName$)
    
    If intRet = 0 Then
        fncSetParamSequentialFile% = 0
    Else
        fncSetParamSequentialFile% = -2
    End If
    
    Exit Function
    
Err:
    Resume ErrExit:
    
ErrExit:
    ' Error Log
    Call subLocalLogPrintAlwaysER("ParameterLibrary fncSetParamSequentialFile ERR NO = " & CStr(Err.Number) & " " & Err.Description, True)
    
    If intFileNumber% > 0 Then
        Close #intFileNumber
    End If
    fncSetParamSequentialFile% = Err.Number
    
End Function

' パラメータユーティリティを使用してモニタ側から設定値を書き込む場合のサンプルコード
Private Sub subSetValueWriteSample()

    ' SetValueに3項目分のデータを書き込みます。
    
    Dim intRet              As Integer
    Dim intCounter          As Integer
    Dim strFileType         As String
    Dim strFileNo(1 To 3)   As String
    Dim strNo(1 To 3)       As String
    Dim strSetValue(1 To 3) As String
    
    ' ファイル番号(V2.1では'1'固定)
    strFileNo(1) = "1"
    strFileNo(2) = "1"
    strFileNo(3) = "1"
    
    ' 項目番号
    strNo(1) = "2"
    strNo(2) = "3"
    strNo(3) = "4"
    
    ' 設定値
    strSetValue(1) = "1111"
    strSetValue(2) = "2222"
    strSetValue(3) = "3333"
    
    ' 書き込み可能かチェック
    For intCounter% = 1 To 3
        
        intRet% = fncSetParameterCheck%(C_SV_FILE$, strFileNo$(intCounter%), strNo$(intCounter%), strSetValue$(intCounter%))
        
        ' intRet%が'0'以外であれば書き込み出来ません。
        
        
    Next intCounter%
    
    ' 書き込み実行
    intRet% = fncSetParamSequentialFile%(C_SV_FILE$, strFileNo$(), strNo$(), strSetValue$())
    
End Sub
