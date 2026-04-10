VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "TextLogClass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'       TextLogClass    TextLog.cls
'
'           Log File入出力に関する標準Class
'
'
'                               First Revision  Hideharu Tozawa  2005/02/10
'
' =============================================================================
Option Explicit

'================================================================
' 定数宣言
'================================================================
Private Const MDEF_FILE_MAXBYTE     As Long = 1024000           ' 1 File 最大Byte数
Private Const MDEF_FILE_DATE_FORMAT As String = "yyyy_mm_dd_hh" ' 日付 Format
Private Const MDEF_FILE_DATE_HEAD   As String = "@"             ' File Header
Private Const MDEF_FILE_DATE_KIND   As String = ".LOG"          ' File 拡張子

'================================================================
' 変数宣言
'================================================================
Private m_intLimitDay               As Integer                  ' Log保存期限(日付単位)
Private m_lngLimitByte              As Long                     ' Log保存最大件数(1 File)
Private m_strLogFolder              As String                   ' Log保存Folder
'
'------------------------------------------------------------------------------

' Log File名の生成
Private Function fncMakeLogFileName( _
    ByRef strFolder As String, _
    Optional ByVal strFileIndex As String = "", _
    Optional ByVal strFileFormat As String = "") As String

    Dim strRet      As String
    Dim strDate     As String

    If Len(Trim$(strFileFormat$)) > 0 Then
        strDate$ = Format$(Now, strFileFormat$)
    Else
        strDate$ = Format$(Now, MDEF_FILE_DATE_FORMAT$)
    End If

    strFolder$ = MDEF_FILE_DATE_HEAD$ & Left$(strDate$, 10) & "\"
    strRet$ = MDEF_FILE_DATE_HEAD$ & strDate$
    If Len(strFileIndex$) > 0 Then
        strRet$ = strRet$ & "_" & strFileIndex$
    End If
    strRet$ = strRet$ & MDEF_FILE_DATE_KIND$

    fncMakeLogFileName$ = strRet$

End Function
'------------------------------------------------------------------------------

' Lot履歴 Log File名の生成
Private Function fncMakeLotLogFileName( _
    ByRef strFolder As String, _
    Optional ByVal strFileIndex As String = "", _
    Optional ByVal strFileFormat As String = "") As String

    Dim strRet      As String
    Dim strDate     As String

    If Len(Trim$(strFileFormat$)) > 0 Then
        strDate$ = Format$(Now, strFileFormat$)
    Else
        strDate$ = Format$(Now, MDEF_FILE_DATE_FORMAT$)
    End If

    strFolder$ = MDEF_FILE_DATE_HEAD$ & Left$(strDate$, 10) & "\"
    
    If Len(strFileIndex$) > 0 Then
        strRet$ = MDEF_FILE_DATE_HEAD$ & strFileIndex$
    End If
    strRet$ = strRet$ & MDEF_FILE_DATE_KIND$

    fncMakeLotLogFileName$ = strRet$

End Function
'------------------------------------------------------------------------------

' Log機能 期限切れFileの消去
' Monitor側から任意のTimingで消去するよう変更
Public Sub subDeleteLog()

    Dim blnRet          As Boolean
    Dim intLen          As Integer
    Dim lngFileDate     As Long
    Dim lngDeleteDate   As Long
    Dim strWork         As String
    Dim strFolder       As String
    Dim strFormatData   As String
    Dim strDate         As String
    Dim strDeleteDate   As String
    Dim strDeleteFile   As String

    Err.Clear: On Error GoTo L_subDeleteLog_Exit

    strDate$ = Format$(Now, "yyyy-MM-dd")

    ' Monitor側から任意のTimingで消去するよう変更
    If m_intLimitDay% > 0 Then
        ' Log保持期限 有 ＆ 日付 変更(もしくは 処理一回目)

        blnRet = getBeforeDate(strDate$, m_intLimitDay%, strDeleteDate$)
        If blnRet Then

            strFolder$ _
                = m_strLogFolder$ _
                & MDEF_FILE_DATE_HEAD$ & "*"
            strFormatData$ _
                = MDEF_FILE_DATE_HEAD$ & "####_##_##"
            lngDeleteDate& = CLng(Format$(strDeleteDate$, "yyyymmdd"))
            strDeleteFile$ = Dir$(strFolder$, vbDirectory)

            Do
                If Len(strDeleteFile$) > 0& Then
                    If (strDeleteFile$ Like strFormatData$) Then
                        ' ファイル名整合性チェック 完了

                        intLen% = Len(MDEF_FILE_DATE_HEAD$) + 1
                        strWork$ _
                            = Mid$(strDeleteFile$, intLen%, 4) _
                            & Mid$(strDeleteFile$, (intLen% + 5), 2) _
                            & Mid$(strDeleteFile$, (intLen% + 8), 2)
                        lngFileDate& = CLng(strWork$)
                        ' ファイルの作成日が期日を過ぎている場合
                        If lngDeleteDate& >= lngFileDate& Then
                            Kill (m_strLogFolder$ & strDeleteFile$ & "\*.*")
                            RmDir (m_strLogFolder$ & strDeleteFile$)
                        End If
                    End If
                    ' 次のファイルを検索
                    strDeleteFile$ = Dir$
                Else

                    Exit Do
                End If
            Loop
        End If
    End If

L_subDeleteLog_Exit:

End Sub
'------------------------------------------------------------------------------

' Log機能の初期化
'
' strLogDir     : Log保存Folder
' intLimitDay   : Log保存期限(日付単位)
' lngLimitByte  : Log保存最大件数(1 File)
Public Sub subInitLogSetting( _
    ByVal strLogFolder As String, _
    ByVal intLimitDay As Integer, _
    Optional ByVal lngLimitByte As Long = MDEF_FILE_MAXBYTE&)

    m_strLogFolder$ = strLogFolder$
    m_intLimitDay% = intLimitDay%
    m_lngLimitByte& = lngLimitByte&

    ' 期限切れFileを消去
    Call subDeleteLog

End Sub
'------------------------------------------------------------------------------

' Log機能の保存
Public Function fncWriteLog( _
    ByVal strSaveMes As String, _
    Optional ByVal blnOverWrite As Boolean = False, _
    Optional ByVal strFileIndex As String = "", _
    Optional ByVal strFileFormat As String = "") As Boolean

    Dim blnRet      As Boolean
    Dim intFileNo   As Integer
    Dim strFolder   As String
    Dim strFileName As String

    Err.Clear: On Error GoTo L_fncWriteLog_Err

    blnRet = False

    ' LogFile名 取得
    strFileName$ = fncMakeLogFileName$(strFolder$, strFileIndex$, strFileFormat$)
    strFileName$ = m_strLogFolder$ & strFolder$ & strFileName$

    If Len(Trim$(Dir$((m_strLogFolder$ & strFolder$), vbDirectory))) <= 0 Then
        MkDir (m_strLogFolder$ & strFolder$)
    End If

    intFileNo% = FreeFile
    If blnOverWrite Then
        Open strFileName$ For Output Access Write As #intFileNo%
    Else
        Open strFileName$ For Append Access Write As #intFileNo%
    End If

    Print #intFileNo%, strSaveMes$

    blnRet = True

L_fncWriteLog_Exit:

    Close #intFileNo%

    fncWriteLog = blnRet

Exit Function

L_fncWriteLog_Err:
    ' Error Log
    Call subLocalLogPrintAlwaysER( _
                            "TextLogClass fncWriteLog [Save Failure] FileName=" & strFileName$, True)
    On Error Resume Next
    Resume L_fncWriteLog_Exit

End Function
'------------------------------------------------------------------------------

' Lot履歴 Log機能の保存
Public Function fncWriteLotLog( _
    ByVal strSaveMes As String, _
    Optional ByVal blnOverWrite As Boolean = False, _
    Optional ByVal strFileIndex As String = "", _
    Optional ByVal strFileFormat As String = "") As Boolean

    Dim blnRet      As Boolean
    Dim intFileNo   As Integer
    Dim strFolder   As String
    Dim strFileName As String
    Dim strBefore   As String

    Err.Clear: On Error GoTo L_fncWriteLotLog_Err

    blnRet = False

    ' LogFile名 取得
    strFileName$ = fncMakeLotLogFileName$(strFolder$, strFileIndex$, strFileFormat$)
    strFileName$ = m_strLogFolder$ & strFolder$ & strFileName$

    If Len(Trim$(Dir$((m_strLogFolder$ & strFolder$), vbDirectory))) <= 0 Then
        MkDir (m_strLogFolder$ & strFolder$)
    End If
    
    strBefore$ = strFileName$
    If fncChangeWrongFileName(strFileName$) Then
        ' FileNameに使用できない文字が含まれている
        ' Error Log
        Call subLocalLogPrintAlwaysER( _
                                "TextLogClass fncWriteLotLog [""Lot History"" Wrong FileName] FileName=" & strBefore$, True)
    End If

    intFileNo% = FreeFile
    If blnOverWrite Then
        Open strFileName$ For Output Access Write As #intFileNo%
    Else
        Open strFileName$ For Append Access Write As #intFileNo%
    End If

    Print #intFileNo%, strSaveMes$

    blnRet = True

L_fncWriteLotLog_Exit:

    Close #intFileNo%

    fncWriteLotLog = blnRet

Exit Function

L_fncWriteLotLog_Err:
    ' Error Log
    Call subLocalLogPrintAlwaysER( _
                            "TextLogClass fncWriteLotLog [""Lot History"" Save Failure] FileName=" & strFileName$, True)
    On Error Resume Next
    Resume L_fncWriteLotLog_Exit

End Function
'------------------------------------------------------------------------------

' File Nameをチェックし、使用できない文字を変換
Public Function fncChangeWrongFileName( _
    ByRef strFileName As String, _
    Optional ByVal strChangeStr As String = "@") As Boolean

    Dim blnChange       As Boolean
    Dim intLp1          As Integer
    Dim intLen          As Integer
    Dim intI1           As Integer
    Dim strWork         As String

    blnChange = False
    intLen% = Len(strFileName)
    
    For intLp1% = 1 To intLen%

        strWork$ = Mid$(strFileName$, intLp1%, 1)
        intI1% = Asc(strWork$)

        Select Case intI1%
        Case 34, 42, 44, 47, 59, 60, 62, 63, 124
            strFileName$ = Replace$(strFileName$, strWork$, strChangeStr$)
            blnChange = True
        End Select
    Next intLp1%

    fncChangeWrongFileName = blnChange
    
End Function
'----------------------------------------------------------------------------

