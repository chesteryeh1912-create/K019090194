Attribute VB_Name = "SystemCommonModule"
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           SystemCommonModule    SystemCommon.bas
'
'           OS操作全般に関する標準関数Module
'
'
'                               First Revision  Hideharu Tozawa  1999/09/18
'                               8th   Revision  Hideharu Tozawa  2002/07/06
'
' =============================================================================
Option Explicit
'
' --- ﾌﾟﾛﾊﾟﾃｨ変数 ---
Private mlngForce           As Long
Private mlngAPIReVal        As Long
Private hFileChange         As Long
Private blnChangeDirFlag    As Boolean
Private strChangeDir        As String

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： RunProgram
' 機能：   指定されたプログラムを起動する。
' 説明：   戻り値として、ｳｲﾝﾄﾞｳのﾊﾝﾄﾞﾙを返す。
'  [引数]
'    strFileName : 実行するExeﾌｧｲﾙ名（ﾌﾙﾊﾟｽ）
'    lngOption   : ウインドウ起動状態
' [戻り値]
'      実行したEXEのｳｲﾝﾄﾞｳﾊﾝﾄﾞﾙ
'      hWnd
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RunProgram(strFilename As String, Optional lngProcessID As Long, _
    Optional lngOption As Long = vbNormalFocus) As Long
    
    Dim hProcessProgram As Long
    Dim hWnd            As Long
    '
    RunProgram& = 0&
    ' ｴﾗｰﾄﾗｯﾌﾟ有効
    On Local Error GoTo RunProgram_Error
    '
    If Len(strFilename$) = 0 Then
        Exit Function
    End If
   
    hProcessProgram& = Shell(strFilename$, lngOption&)
    '
    If hProcessProgram& <> 0& Then
        '
        hWnd& = GetWindowHandleSystemCom(hProcessProgram&)
        If hWnd& <> 0& Then
            RunProgram& = hWnd&
        End If
    End If
    '
    lngProcessID& = hProcessProgram&
    '
RunProgram_Error:
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： Force
' 機能：   Windowsの終了通知を行なわないか否か
' 説明：   このﾌﾟﾛﾊﾟﾃｨがFalseの時、「Windowsが終了する」
'          というﾒｯｾｰｼﾞが各ｱﾌﾟﾘｹｰｼｮﾝに送信され、
'          ﾕｰｻﾞｰが編集中のﾌｧｲﾙを保存したりすることが
'          可能になります。
'          逆に、Trueの時は強制的に終了されます。
'  [引数]
'    なし
' [戻り値]
'    Ture - 終了通知を行なわない
'    False - 終了通知を行なう
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Property Get Force() As Boolean
    If mlngForce = 0 Then
        Force = False
    Else
        Force = True
    End If
End Property

Public Property Let Force(bolNewForce As Boolean)
    If bolNewForce Then
        mlngForce& = EWX_FORCE
    Else
        mlngForce& = 0&
    End If
End Property

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： ShutDownProc
' 機能：   PCをｼｬｯﾄﾀﾞｳﾝする
' 説明：   Windows 95ではPowerOffﾒｿｯﾄﾞと同じ動作。
'          Windows NTでは電源を切断できる状態になる。
'  [引数]
'    なし
' [戻り値]
'    0 - 失敗
'    1 - 成功
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ShutDownProc() As Long
    ShutDownProc& = prvExitWindows(EWX_SHUTDOWN)
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： LogOff
' 機能：   Windowsをﾛｸﾞｵﾌする(再ﾛｸﾞｵﾝ)
' 説明：
'  [引数]
'    なし
' [戻り値]
'    0 - 失敗
'    1 - 成功
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LogOff() As Long
    LogOff& = prvExitWindows(EWX_LOGOFF)
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： ReBoot
' 機能：   PCを再起動する(Windowsだけではない)
' 説明：
'  [引数]
'    なし
' [戻り値]
'    0 - 失敗
'    1 - 成功
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ReBoot() As Long
    ReBoot& = prvExitWindows(EWX_REBOOT)
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： PowerOff
' 機能：   PCの電源を切断する
' 説明：   Windows 95ではLogOffﾒｿｯﾄﾞと同じ動作。
'          Windows NTではReBootﾒｿｯﾄﾞと同じ動作を
'          行なってしまう場合がある。(HAL.DLL&BIOSによる)
'  [引数]
'    なし
' [戻り値]
'    0 - 失敗
'    1 - 成功
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function PowerOff() As Long
    PowerOff& = prvExitWindows(EWX_POWEROFF)
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： IsWindowsNT
' 機能：   WindowsNTであるかどうかの取得
' 説明：
'  [引数]
'    なし
' [戻り値]
'    True - Windows NTである
'    False - Windows95である
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Function IsWindowsNT() As Boolean
    
    Dim typOSVersionInfo As OSVERSIONINFO

    '構造体のサイズを設定
    typOSVersionInfo.dwOSVersionInfoSize = Len(typOSVersionInfo)
    'OSのﾊﾞｰｼﾞｮﾝ情報を取得
    mlngAPIReVal = GetVersionEx(typOSVersionInfo)
    
    Select Case typOSVersionInfo.dwPlatformId
    Case VER_PLATFORM_WIN32_NT: IsWindowsNT = True  '現在のOSはWindows NT
    Case Else:                  IsWindowsNT = False '現在のOSはNT以外
    End Select
    
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： prvExitWindows
' 機能：   Windowsを終了する
' 説明：
'  [引数]
'    lngExitMode - 終了ﾓｰﾄﾞ
' [戻り値]
'    内部で実行されるExitWindows関数の戻り値
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Function prvExitWindows(lngExitMode As Long) As Long
    
    Dim lngToken As Long
    Dim typTokenPrivileges As TOKEN_PRIVILEGES
    
    'Windows NTと95で処理を分岐
    If IsWindowsNT Then   'NT
        'ﾄｰｸﾝと関連付けられたﾌﾟﾛｾｽを開く
        mlngAPIReVal& = OpenProcessToken(GetCurrentProcess(), _
                                        TOKEN_ADJUST_PRIVILEGES Or TOKEN_QUERY, _
                                        lngToken)   'TOKEN_ALL_ACCESS
        '権限の値を取得
        mlngAPIReVal& = LookupPrivilegeValue(0, _
                                            SE_SHUTDOWN_NAME, _
                                            typTokenPrivileges.Privileges(0).pLuid)
        With typTokenPrivileges
            .PrivilegeCount = 1
            .Privileges(0).Attributes = SE_PRIVILEGE_ENABLED
        End With
        'ﾄｰｸﾝの権限を設定する
        mlngAPIReVal& = AdjustTokenPrivileges(lngToken, _
                                             0, _
                                             typTokenPrivileges, _
                                             0, 0, 0)
    End If
    
    'Windowsを終了する
    mlngAPIReVal& = ExitWindowsEx(lngExitMode& Or mlngForce&, 0)

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： SysMenuCloseDisable
' 機能：   System Menu の「閉じる」を無効
' 説明：
'  [引数]
'      hWnd   : ｳｲﾝﾄﾞｳﾊﾝﾄﾞﾙ
'      lngTopPos : ﾒﾆｭｰ番号 (0～?)
'      lngSubPos : ｻﾌﾞﾒﾆｭｰ番号 (0～?)
'
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub SysMenuCloseDisable(ByVal hWnd As Long)
    '
    Dim lngResult     As Long
    Dim lngHandle     As Long
    Dim strMenuString As String
    
    Const DEF_BUFF_MAX = 256
    'ﾌｫｰﾑのｼｽﾃﾑﾒﾆｭｰのﾊﾝﾄﾞﾙを取得
    lngHandle& = GetSystemMenu(hWnd&, 0)
    
    '空の文字列をｾｯﾄ
    strMenuString$ = Space$(DEF_BUFF_MAX)
    
    'ｼｽﾃﾑﾒﾆｭｰから[閉じる]のﾗﾍﾞﾙを取得
    lngResult& = GetMenuString(lngHandle&, SC_CLOSE, _
                strMenuString$, Len(strMenuString$), MF_BYCOMMAND Or MF_GRAYED)
        
    strMenuString$ = Left$(strMenuString$, InStr(strMenuString$, vbNullChar) - 1)
    '[閉じる]ﾒﾆｭｰの属性を変更、無効化する
    lngResult& = ModifyMenu(lngHandle&, SC_CLOSE, MF_BYCOMMAND Or MF_GRAYED, 0, strMenuString$)
    
    '変更を反映するため再描画する
    lngResult& = DrawMenuBar(hWnd&)
    
End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： MyPCName
' 機能：   PCのコンピュータ名を取得する
' 説明：
'  [引数]
'  [戻り値]
'        コンピュータ名
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Property Get MyPCName() As String
    
    Dim lngLength   As Long
    Dim lngResult   As Long
    Dim strBuff     As String * DEF_NAMEBUFF_MAX
    
    ' コンピューター名の長さを設定
    lngLength& = DEF_NAMEBUFF_MAX
    ' コンピューター名を取得
    lngResult& = GetComputerName(strBuff$, lngLength&)
    
    MyPCName$ = Left$(strBuff$, InStr(strBuff$, vbNullChar) - 1)

End Property

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： MyPCName
' 機能：   PCのコンピュータ名を設定する
' 説明：
'  [引数]
'       strPcName : コンピュータ名
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Property Let MyPCName(ByVal strPCName As String)
    
    Dim lngResult   As Long
    
    ' コンピューター名を設定
    lngResult& = SetComputerName(strPCName$)

End Property

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetUser
' 機能：   現在使用中のユーザー名を取得する
' 説明：
'  [戻り値]
'       ユーザー名
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Function GetUser() As String
    
    Dim lngLength    As Long
    Dim lngResult    As Long
    Dim strBuff      As String * DEF_USRENAME_MAX
    
    ' ユーザー名の長さを設定
    lngLength& = DEF_USRENAME_MAX
    ' ユーザー名を取得
    lngResult& = GetUserName(strBuff$, lngLength&)
    
    GetUser$ = Left$(strBuff$, InStr(strBuff$, vbNullChar) - 1)

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetWindowsPath
' 機能：   Windowsﾃﾞｨﾚｸﾄﾘの取得
' 説明：
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetWindowsPath() As String
    Dim strBuff     As String * DEF_PATH_MAX
    Dim lngLen      As Long
    
    ' Windowsディレクトリのパス名を取得
    lngLen& = GetWindowsDirectory(strBuff$, Len(strBuff$))
    
    GetWindowsPath$ = Left$(strBuff$, InStr(strBuff$, vbNullChar) - 1)
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetSystemPath
' 機能：   ｼｽﾃﾑﾃﾞｨﾚｸﾄﾘの取得
' 説明：
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetSystemPath() As String
    Dim strBuff     As String * DEF_PATH_MAX
    Dim lngLen      As Long
    
    ' Windowsディレクトリのパス名を取得
    lngLen& = GetSystemDirectory(strBuff$, Len(strBuff$))
    
    GetSystemPath$ = Left$(strBuff$, InStr(strBuff$, vbNullChar) - 1)
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetSystemTemporaryPath
' 機能：   ｼｽﾃﾑ作業ﾃﾞｨﾚｸﾄﾘの取得
' 説明：
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetSystemTemporaryPath() As String
    Dim strBuff     As String * DEF_PATH_MAX
    Dim lngLen      As Long

    ' Windowsディレクトリのパス名を取得
    lngLen& = GetTempPath(Len(strBuff$), strBuff$)

    GetSystemTemporaryPath$ = Left$(strBuff$, InStr(strBuff$, vbNullChar) - 1)
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： ChangeWallpaper
' 機能：   ﾃﾞｨｽｸﾄｯﾌﾟの壁紙の変更を行う
' 説明：
'  [引数]
'       strBmpPath: ﾋﾞｯﾄﾏｯﾌﾟﾌｧｲﾙ名（ﾌﾙﾊﾟｽ）
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ChangeWallpaper(ByVal strBmpPath As String)
    
    Dim lngResult As Long
    
    ' デスクトップの壁紙を設定
    lngResult& = SystemParametersInfo(SPI_SETDESKWALLPAPER, 0, ByVal strBmpPath$, 0)
End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetDiskSpace
' 機能：   ﾃﾞｨｽｸの容量と空き容量を返す
' 説明：
'  [引数]
'       strDir : ﾄﾞﾗｲﾌﾞのﾙｰﾄ（例　C:\など）フォルダの指定OK
'  [戻り値]
'        lngResult     容量
'        dblFreeSpace 空き容量
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetDiskSpace(ByVal strDir As String, Optional dblFreeSpace As Double) As Double
    
    Dim lngSectorsPerCluste   As Long
    Dim lngBytesPerSector     As Long
    Dim lngFreeClusters       As Long
    Dim lngClusters           As Long
    Dim lngResult             As Long
    Dim dblDiskSpace          As Double
    
    ' ディスクに関する情報を取得
    lngResult& = GetDiskFreeSpace(strDir$, lngSectorsPerCluste&, lngBytesPerSector&, lngFreeClusters&, lngClusters&)
    ' ディスクの空き容量を算出
    dblFreeSpace = lngSectorsPerCluste& * lngBytesPerSector& * lngFreeClusters&
    ' ディスクの容量を算出
    dblDiskSpace = lngSectorsPerCluste& * lngBytesPerSector& * lngClusters&

    GetDiskSpace = dblDiskSpace

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetDrive
' 機能：   使用可能ﾄﾞﾗｲﾌﾞを列挙する
' 説明：
'  [引数]
'  [戻り値]
'        strDrive()     ドライブの配列
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub GetDrive(strDrive() As String)
    
    Dim lngDiskDrivesBitMask As Long
    Dim lngDiskDrivesNumber  As Long
    Dim lngCount             As Long
    
    ' 現在利用可能なディスクドライブを表すビットマスクを取得
    lngDiskDrivesBitMask& = GetLogicalDrives()
    
    lngCount& = 0&
    ' 現在利用可能なディスクドライブ名を列挙
    For lngDiskDrivesNumber& = Asc("A") To Asc("Z")
        ' マスクがオンである場合は
        If lngDiskDrivesBitMask& And &H1& Then
            lngCount& = lngCount& + 1&
            ReDim Preserve strDrive(1& To lngCount&) As String
            strDrive(lngCount&) = Chr$(lngDiskDrivesNumber&)
        End If
        ' 1ビット右へシフト
        lngDiskDrivesBitMask& = lngDiskDrivesBitMask& \ (2 ^ 1)
    Next lngDiskDrivesNumber&

End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetDriveName
' 機能：   使用可能ﾄﾞﾗｲﾌﾞ名を列挙する
' 説明：
'  [引数]
'  [戻り値]
'        strDriveName()     ドライブ名の配列
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub GetDriveName(strDriveName() As String)
    
    Dim lngStringPoint      As Long
    Dim lngNullStringPoint  As Long
    Dim lngTerminatePoint   As Long
    Dim lngResult           As Long
    Dim lngCount            As Long
    Dim strDriveStrings     As String * 256
    
    ' 有効なドライブを指定する文字列を取得
    lngResult& = GetLogicalDriveStrings(Len(strDriveStrings$), strDriveStrings$)
    ' ドライブ名の先頭位置を初期化
    lngStringPoint& = 1&
    lngCount& = 0&
    ' ドライブを指定する文字列の終端位置を算出
    lngTerminatePoint& = InStr(strDriveStrings$, vbNullChar & vbNullChar)
    
    ' ドライブを指定する文字列の終端位置より手前である場合は
    Do While lngNullStringPoint& < lngTerminatePoint&
        ' ドライブ名の区切り位置を算出
        lngNullStringPoint& = InStr(lngStringPoint&, strDriveStrings$, vbNullChar)
            
        ReDim Preserve strDriveName(0& To lngCount&) As String
        
        ' 有効なドライブ名を列挙
        strDriveName$(lngCount&) = Mid$(strDriveStrings$, lngStringPoint&, lngNullStringPoint& - lngStringPoint&)
        ' 次のドライブ名の先頭位置をセット
        lngCount& = lngCount& + 1&
        lngStringPoint& = lngNullStringPoint& + 1&
    Loop

End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetDrvType
' 機能：   ﾄﾞﾗｲﾌﾞﾀｲﾌﾟを返す。
' 説明：
'  [引数]
'        strDrive      ﾄﾞﾗｲﾌﾞの指定( "D:" など）
'  [戻り値]
'       判断不能                       0
'       ルートディレクトリなし         1
'       ディスク脱着可能               2
'       ディスク脱着不能               3
'       リモート                       4
'       CD-ROM                         5
'       RAMDISK                        6
'       装着されていません｡            21&
'       フォーマットされていません｡    31&
'       状態を取得できません｡          -1&
'
'   通常ﾌﾛｯﾋﾟｰﾃﾞｨｽｸは、ﾃﾞｨｽｸ脱着可能(1)を返すが、
'   ﾌｫｰﾏｯﾄされていない場合は (31) 装着されていない場合 (21)
'   ﾌﾛｯﾋﾟｰが壊れている可能性がある場合は (-1)を返す。
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetDrvType(ByVal strDrive As String) As eSysLibDrvType
    
    Dim lngDriveType    As Long
    Dim lngAttrivutes   As Long
    Dim lngResult       As Long
        
    Const INVALID_DRIVE_VALUE = (-1)
    
    ' ドライブの種類を取得
    lngDriveType& = GetDriveType(strDrive$)
    ' ドライブの種類
    
    GetDrvType = lngDriveType&
    
    Select Case lngDriveType&
        Case DRIVE_NODETERMINE_DRIVETYPE    ' 判断不能
        Case DRIVE_NOEXIST_ROOTDIRECTORY    ' ルートディレクトリなし
        Case DRIVE_REMOVABLE                ' ディスク脱着可能
            ' システムエラーを抑制
            lngResult& = SetErrorMode(SEM_FAILCRITICALERRORS)
            ' ルートディレクトリのファイル属性を取得
            lngAttrivutes& = GetFileAttributes(strDrive$)
            ' ファイル属性を取得できない場合は
            If lngAttrivutes& = &HFFFFFFFF Then
                Select Case Err.LastDllError
                    Case ERROR_NOT_READY    ' 装着されていません。
                        GetDrvType = ERROR_NOT_READY
                    Case ERROR_GEN_FAILURE  ' フォーマットされていません。
                        GetDrvType = ERROR_GEN_FAILURE
                    Case Else               ' 状態を取得できません。
                        GetDrvType = INVALID_DRIVE_VALUE
                End Select
            Else
                ' 装着されています。
            End If
            ' システムエラーを既定
            lngResult& = SetErrorMode(0)
        Case DRIVE_FIXED        ' ディスク脱着不能
        Case DRIVE_REMOTE       ' リモート
        Case DRIVE_CDROM        ' CD-ROM
        Case DRIVE_RAMDISK      ' RAMDISK
    End Select
    
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： FormatDialog
' 機能：   ﾌｫｰﾏｯﾄﾀﾞｲｱﾛｸﾞを表示する。
' 説明：
'  [引数]
'          hWnd            : 呼び出し元 ｳｲﾝﾄﾞｳﾊﾝﾄﾞﾙ
'          strDstDriveName : ﾌｫｰﾏｯﾄするﾄﾞﾗｲﾌﾞ名(D:)
'          eFormatOpt      :
'                            DRIVEFORMATQUICK    ｸｲｯｸﾌｫｰﾏｯﾄ
'                            DRIVEFORMATFULL     完全ﾌｫｰﾏｯﾄ
'                            DRIVEFORMATSYSONLY  ｼｽﾃﾑ転送
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function FormatDialog(ByVal hWnd As Long, ByVal strDstDriveName As String, _
                                Optional ByVal eFormatOpt As DiskFormatOptionCode = DRIVEFORMATQUICK) As eDiskFormatResultCode
    Dim lngDrive    As Long
    Dim lngDriveCnt As Long
    Dim lngLoopCnt  As Long
    Dim lngResult   As Long
    Dim strDrive()  As String

    '' 利用可能なドライブ情報を取得する
    Call GetDriveName(strDrive$())
    lngDriveCnt& = UBound(strDrive$())
    For lngLoopCnt& = 0& To lngDriveCnt&
        If Left$(UCase$(strDrive$(lngLoopCnt&)), 1) = Left$(UCase$(strDstDriveName$), 1) Then
            lngDrive& = lngLoopCnt&
            Exit For
        End If
    Next lngLoopCnt&
    '' ドライブのフォーマットダイアログを表示する
    lngResult& = SHFormatDrive(hWnd&, lngDrive&, 0, eFormatOpt)
    If lngResult& > 0& Then
        FormatDialog = DRIVEFORMAT  ' ﾄﾞﾗｲﾌﾞをﾌｫｰﾏｯﾄする。
    Else
        FormatDialog = lngResult&   ' ｴﾗｰ
    End If
    
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： ChangeDir
' 機能：   変更を監視するﾃﾞｨﾚｸﾄﾘのﾌﾟﾛﾊﾟﾃｨ関数
' 説明：   ﾌｫﾙﾀﾞのふるﾊﾟｽを指定する
'      監視開始は、ChangeDirStart関数で
'      引続き関しは、ChangeDirWatch関数で
'      中断の場合は、ChangeDirEnd関数で行う
'
'     obj.ChangeDir = "C:\Windows\*.*
'     obj.ChangeDirStart   ' 開始
'     Do While obj.ChangeDirWatch = False   ' 変化するまで監視
'         DoEvents
'         If blnCancel Then
'             obj.ChangeDirEnd   ' ｷｬﾝｾﾙﾎﾞﾀﾝが押されたら終了
'     Loop
'     こんな感じの処理で OK
'
'  [引数]
'       lpSearchName : 検索ﾊﾟﾗﾒｰﾀ 例："C:\Windows\Help\*.hlp"
'  [戻り値]
'       lpFileName() : 見つけたﾌｧｲﾙ名を列挙する
'       result       : 見つけたﾌｧｲﾙの件数
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Property Get ChangeDir() As String
    ChangeDir$ = strChangeDir$
End Property

Public Property Let ChangeDir(ByVal vNewValue As String)
    strChangeDir$ = vNewValue$
End Property

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： ChangeDirStart
' 機能：   ﾌｧｲﾙ又はﾃﾞｨﾚｸﾄﾘの変更監視を開始関数
' 説明：
'      監視開始は、ChangeDirStart関数で
'      引続き関しは、ChangeDirWatch関数で
'      中断の場合は、ChangeDirEnd関数で行う
'
'     obj.ChangeDir = "C:\Windows\*.*
'     obj.ChangeDirStart   ' 開始
'     Do While obj.ChangeDirWatch = False   ' 変化するまで監視
'         DoEvents
'         If blnCancel Then
'             obj.ChangeDirEnd   ' ｷｬﾝｾﾙﾎﾞﾀﾝが押されたら終了
'     Loop
'     こんな感じの処理で OK
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ChangeDirStart()
    Const INVALID_HANDLE_VALUE = (-1)

    If Not blnChangeDirFlag And Len(strChangeDir) = 0 Then
        hFileChange = FindFirstChangeNotification(strChangeDir, 0, FILE_NOTIFY_CHANGE_FILE_NAME Or FILE_NOTIFY_CHANGE_DIR_NAME)
        If hFileChange <> INVALID_HANDLE_VALUE Then
            blnChangeDirFlag = True
        End If
    End If

End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： ChangeDirEnd
' 機能：   ﾌｧｲﾙ又はﾃﾞｨﾚｸﾄﾘの変更監視を終了
' 説明：
'      監視開始は、ChangeDirStart関数で
'      引続き関しは、ChangeDirWatch関数で
'      中断の場合は、ChangeDirEnd関数で行う
'
'     obj.ChangeDir = "C:\Windows\*.*
'     obj.ChangeDirStart   ' 開始
'     Do While obj.ChangeDirWatch = False   ' 変化するまで監視
'         DoEvents
'         If blnCancel Then
'             obj.ChangeDirEnd   ' ｷｬﾝｾﾙﾎﾞﾀﾝが押されたら終了
'     Loop
'     こんな感じの処理で OK
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ChangeDirEnd()
    
    Dim lngResult As Long
    
    If blnChangeDirFlag Then
        blnChangeDirFlag = False
        lngResult& = FindCloseChangeNotification(hFileChange)
    End If

End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： ChangeDirWatch
' 機能：   ﾌｧｲﾙ又はﾃﾞｨﾚｸﾄﾘの変更があったか？を要求
' 説明：
'      監視開始は、ChangeDirStart関数で
'      引続き関しは、ChangeDirWatch関数で
'      中断の場合は、ChangeDirEnd関数で行う
'
'     obj.ChangeDir = "C:\Windows\*.*
'     obj.ChangeDirStart   ' 開始
'     Do While obj.ChangeDirWatch = False   ' 変化するまで監視
'         DoEvents
'         If blnCancel Then
'             obj.ChangeDirEnd   ' ｷｬﾝｾﾙﾎﾞﾀﾝが押されたら終了
'     Loop
'     こんな感じの処理で OK
'
'  [戻り値]
'      変化があれば、 True
'      なければ       False
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ChangeDirWatch() As Boolean
    
    Dim lngResult As Long
    
    If blnChangeDirFlag Then
       ' オブジェクトのシグナル状態を監視
        lngResult& = WaitForSingleObject(hFileChange, 100&)
        If lngResult& = 0& Then
            lngResult& = FindNextChangeNotification(hFileChange)
            ChangeDirWatch = True
        Else
            ChangeDirWatch = False
        End If
    End If

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： FindExecute
' 機能：   関連付けされた Exe ﾌｧｲﾙを見つける関数
' 説明：

'  [引数]
'       strFileName   : ﾌｧｲﾙのﾌﾙﾊﾟｽ名
'       strDefaultDir : ﾃﾞﾌｫﾙﾄﾃﾞｨﾚｸﾄﾘ
'  [戻り値]
'       result      : True の場合
'       strExecFile : 実行可能ﾌｧｲﾙ名
'       result      : False の場合
'       strExecFile : ｴﾗｰﾒｯｾｰｼﾞ
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function FindExecute(ByVal strFilename As String, ByVal strDefaultDir As String, strExecFile As String) As Boolean
    
    Dim hInstExec               As Long
    Dim strExecutableFileName    As String * 516
    
    ' 関連付けられている実行可能ファイルの名前とハンドルを取得
    hInstExec& = FindExecutable(strFilename$, strDefaultDir$, strExecutableFileName$)
    
    ' インスタンスハンドルが取得できた場合は
    If hInstExec& > 32& Then
        strExecFile$ = Left$(strExecutableFileName$, InStr(strExecutableFileName$, vbNullChar) - 1)
        FindExecute = True
    Else
        FindExecute = False
        ' エラー値により分岐
        Select Case hInstExec
            Case OUT_OF_MEMORY_OR_RESOURCES
                strExecFile = "Memory or resources are insufficient."
            Case ERROR_FILE_NOT_FOUND
                strExecFile = "File not found."
            Case ERROR_PATH_NOT_FOUND
                strExecFile = "Path not found."
            Case ERROR_BAD_FORMAT
                strExecFile = "It is a malformed file."
            Case NO_ASSOCIATION
                strExecFile = "Access is denied."
            Case Else
                strExecFile = "Can not open the file."
        End Select
    End If

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： ShellExec
' 機能：   関連付けされた Exe でﾌｧｲﾙを開く関数
' 説明：

'  [引数]
'       strFileName   : ﾌｧｲﾙのﾌﾙﾊﾟｽ名
'       strDefaultDir : ﾃﾞﾌｫﾙﾄﾃﾞｨﾚｸﾄﾘ
'  [戻り値]
'       result     : True の場合
'       lpExecFile : 実行可能ﾌｧｲﾙ名
'       result     : False の場合
'       lpExecFile : ｴﾗｰﾒｯｾｰｼﾞ
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ShellExec(ByVal hWnd As Long, ByVal strFilename As String, ByVal strDefaultDir As String, Optional strMessage As String = "") As Boolean
    
    Dim hInstExec        As Long
    Dim strOperation     As String
    
    ' 実行する操作を指定
    strOperation$ = "open"
    ' 関連付けられている実行可能ファイルによりファイルを開く
    hInstExec& = ShellExecute(hWnd&, strOperation$, strFilename$, vbNullString, strDefaultDir$, SW_HIDE)
    ' インスタンスハンドルが取得できた場合は
    If hInstExec& > 32& Then
        strMessage$ = "We opened the file"
        ShellExec = True
    Else
        ShellExec = False
        ' エラー値により分岐
        Select Case hInstExec
            Case OUT_OF_MEMORY_OR_RESOURCES
                strMessage = "Memory or resources are insufficient."
            Case ERROR_FILE_NOT_FOUND
                strMessage = "File not found."
            Case ERROR_PATH_NOT_FOUND
                strMessage = "Path not found."
            Case ERROR_BAD_FORMAT
                strMessage = "It is a malformed file."
            Case SE_ERR_ACCESSDENIED
                strMessage = "Access is denied."
            Case SE_ERR_ASSOCINCOMPLETE
                strMessage = "The association is incomplete."
            Case SE_ERR_NOASSOC
                strMessage = "No association has been specified."
            Case Else
                strMessage = "Can not open the file."
        End Select
    End If

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： ShellPrint
' 機能：   関連付けされた Exe でﾌｧｲﾙを印刷
' 説明：

'  [引数]
'       strFileName   : ﾌｧｲﾙのﾌﾙﾊﾟｽ名
'       strDefaultDir : ﾃﾞﾌｫﾙﾄﾃﾞｨﾚｸﾄﾘ
'  [戻り値]
'       result     : True の場合
'       strMessage : ﾌｧｲﾙを印刷しましたを返す
'       result     : False の場合
'       strMessage : ｴﾗｰﾒｯｾｰｼﾞ
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function ShellPrint(ByVal hWnd As Long, ByVal strFilename As String, ByVal strDefaultDir As String, Optional strMessage As String = "") As Boolean
    
    Dim hInstExec             As Long
    Dim strOperation           As String
    
    ' 実行する操作を指定
    strOperation$ = "print"
    ' 関連付けられている実行可能ファイルによりファイルを開く
    hInstExec& = ShellExecute(hWnd&, strOperation$, strFilename$, vbNullString, strDefaultDir$, SW_SHOWNORMAL)
    ' インスタンスハンドルが取得できた場合は
    If hInstExec& > 32& Then
        strMessage$ = "We opened the file."
        ShellPrint = True
    Else
        ShellPrint = False
        ' エラー値により分岐
        Select Case hInstExec
            Case OUT_OF_MEMORY_OR_RESOURCES
                strMessage = "Memory or resources are insufficient."
            Case ERROR_FILE_NOT_FOUND
                strMessage = "File not found."
            Case ERROR_PATH_NOT_FOUND
                strMessage = "Path not found."
            Case ERROR_BAD_FORMAT
                strMessage = "It is a malformed file."
            Case SE_ERR_ACCESSDENIED
                strMessage = "Access is denied."
            Case SE_ERR_ASSOCINCOMPLETE
                strMessage = "The association is incomplete."
            Case SE_ERR_NOASSOC
                strMessage = "No association has been specified."
            Case Else
                strMessage = "Can not open the file."
        End Select
    End If

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： ShellAddDocs
' 機能：   最近使ったﾌｧｲﾙに追加する
' 説明：

'  [引数]
'       strFileName   : ﾌｧｲﾙのﾌﾙﾊﾟｽ名
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub ShellAddDocs(ByVal strFilename As String)
    Dim lngParameterFlag As Long

    ' パスの文字列を指定
    lngParameterFlag& = SHARD_PATH
    ' 追加するファイル名を指定
    ' 最近使ったファイルのリストにファイル名を追加
    SHAddToRecentDocs lngParameterFlag&, ByVal strFilename$
    
End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetFolderPath
' 機能：   特殊フォルダのﾊﾟｽを取得する
' 説明：

'  [引数]
'       hWnd   : ｳｲﾝﾄﾞｳのﾊﾝﾄﾞﾙ
'       intFlag   : 種類
'              0: ﾃﾞｨｽｸﾄｯﾌﾟﾌｫﾙﾀﾞ
'              1: 未使用
'              2: Program Files ﾌｫﾙﾀﾞ
'              3: ｺﾝﾄﾛｰﾙﾊﾟﾈﾙﾌｫﾙﾀﾞ
'              4: ﾌﾟﾘﾝﾀﾌｫﾙﾀﾞ
'              5: MyDocuments ﾌｫﾙﾀﾞ
'              6: Favorites ﾌｫﾙﾀﾞ
'              7: ｽﾀｰﾄｱｯﾌﾟﾌｫﾙﾀﾞ
'              8: ごみ箱ﾌｫﾙﾀﾞ
'  [戻り値]
'       ﾊﾟｽ（ﾌﾙﾊﾟｽ）を返す
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetFolderPath(ByVal hWnd As Long, ByVal intFlag As Integer) As String
    
    Dim lngFolderIndex      As Long
    Dim lngFolderLocation   As Long
    Dim lngResult           As Long
    Dim strFolderPath       As String * DEF_PATH_MAX

    ' 文書の共通ファイルシステムディレクトリを指定
    lngFolderIndex& = CLng(intFlag%)
    ' 文書の共通ファイルシステムディレクトリの位置を取得
    lngResult& = SHGetSpecialFolderLocation(hWnd&, lngFolderIndex&, lngFolderLocation&)
    ' 項目識別子リストが取得できた場合は
    If lngFolderLocation& <> 0& Then
        ' 項目識別子リストをファイルシステムパスに変換
        lngResult& = SHGetPathFromIDList(lngFolderLocation&, strFolderPath$)
        ' 選択されたパスを表示
        GetFolderPath$ = Left$(strFolderPath$, InStr(strFolderPath$, vbNullChar) - 1)
    Else
        '取得できません
        GetFolderPath$ = vbNullString$
    End If

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： DebugCheck
' 機能：   ﾃﾞﾊﾞｯｸﾞﾓｰﾄﾞかﾁｪｯｸする
' 説明：   現在の実行環境が、ExeかＶＢ開発環境か？を返す
'  [引数]
'  [戻り値]
'       True ：ﾃﾞﾊﾞｯｸﾞﾓｰﾄﾞ
'       False：Exe
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DebugCheck() As Boolean
    
    Dim lngAPIReVal As Long
    Dim strModuleName As String
    
    Const DEF_BUFF_MAX = 255
    'スペースを入れて、後々で除去する
    strModuleName$ = Space$(DEF_BUFF_MAX)
    'モジュールハンドルを0にして取得しているので、
    '自モジュールのハンドルが指定されたのと同じ事になる
    lngAPIReVal& = GetModuleFileName(0, strModuleName$, DEF_BUFF_MAX)
    '戻り値などからモジュール名を取得
    strModuleName$ = UCase$(Left$(strModuleName$, lngAPIReVal&))
    '"H:\VISUAL BASIC\VB32.EXE"のように文字列が渡されるので
    '右から8文字の"VB32.EXE"を識別する
    Select Case Right$(strModuleName$, 8)
        Case "VB32.EXE"         'コンパイル済みではない
            DebugCheck = True
        Case "\VB5.EXE"         'コンパイル済みではない
            DebugCheck = True
        Case "\VB6.EXE"         'コンパイル済みではない
            DebugCheck = True
        Case Else               'コンパイル済み
            DebugCheck = False
    End Select

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： MachineType
' 機能：   PCの機種を確認する
' 説明：
'  [引数]
'  [戻り値]
'       True ：PC/AT互換機
'       False：NEC PC-98互換機
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function MachineType() As Boolean
    
    MachineType = True
    'ｷｰﾎﾞｰﾄﾞのｻﾌﾞﾀｲﾌﾟを取得
    Select Case GetKeyboardType(1)
    Case KBT_IBM_PCAT_101       'IBM PC/AT互換機 101ｷｰﾎﾞｰﾄﾞ
    Case KBT_IBM_PCAT_AX        'IBM PC/AT互換機 AXｷｰﾎﾞｰﾄﾞ
    Case KBT_IBM_PCAT_106       'IBM PC/AT互換機 106ｷｰﾎﾞｰﾄﾞ
    Case KBT_IBM_PCAT_5576_23   'IBM PC/AT互換機 IBM-5576 002/003ｷｰﾎﾞｰﾄﾞ
    Case KBT_IBM_PCAT_5576_1    'IBM PC/AT互換機 IBM-5576 001ｷｰﾎﾞｰﾄﾞ
    Case KBT_PC9800_PUB         'NEC PC-98互換機 PC-9800ｼﾘｰｽﾞ一般のｷｰﾎﾞｰﾄﾞ
        MachineType = False
    Case KBT_PC9801VXUXXLXL2    'NEC PC-98互換機 PC-9801 VX/UX、PC-98XL/XL2用ｷｰﾎﾞｰﾄﾞ(ﾉｰﾏﾙ)
        MachineType = False
    Case KBT_PC98XLXL2_HIGH     'NEC PC-98互換機 PC-98XL/XL2用ｷｰﾎﾞｰﾄﾞ(ﾊｲﾚｿﾞﾘｭｰｼｮﾝﾓｰﾄﾞ)
        MachineType = False
    Case KBT_PC9800_LAPTOP      'NEC PC-98互換機 PC-9800ｼﾘｰｽﾞﾗｯﾌﾟﾄｯﾌﾟ用ｷｰﾎﾞｰﾄﾞ
        MachineType = False
    Case Else                   '機種は不明です  ｷｰﾎﾞｰﾄﾞﾀｲﾌﾟも不明です
    End Select

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： CapsLock
' 機能：   CAPS LOCK を取得する
' 説明：
'  [引数]
'  [戻り値]
'       True   ：CAPS LOCK ON
'       False  ：CAPS LOCK OFF
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Property Get CapsLock() As Boolean
    
    Dim lngResult       As Long
    Dim bytKeyBuff(256) As Byte
    
    'ｷｰﾏｯﾌﾟの取得
    lngResult& = GetKeyboardState(bytKeyBuff(0))
    'CapsLockｷｰ
    If bytKeyBuff(VK_CAPITAL) <> 0 Then
        CapsLock = True
    Else
        CapsLock = False
    End If

End Property

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： CapsLock
' 機能：   CAPS LOCK を設定する
' 説明：
'  [引数]
'       True   ：CAPS LOCK ON
'       False  ：CAPS LOCK OFF
'  [戻り値]
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Property Let CapsLock(ByVal vNewValue As Boolean)
    
    Dim lngResult       As Long
    Dim bytKeyBuff(256) As Byte
    
    'ｷｰﾏｯﾌﾟの取得
    lngResult& = GetKeyboardState(bytKeyBuff(0))
    
    'CapsLockｷｰ
    If vNewValue Then
        If bytKeyBuff(VK_CAPITAL) = 0 Then
            bytKeyBuff(VK_CAPITAL) = 1
            'ｷｰﾏｯﾌﾟをｾｯﾄ
            lngResult& = SetKeyboardState(bytKeyBuff(0))
        End If
    Else
        If bytKeyBuff(VK_CAPITAL) <> 0 Then
            bytKeyBuff(VK_CAPITAL) = 0
            'ｷｰﾏｯﾌﾟをｾｯﾄ
            lngResult& = SetKeyboardState(bytKeyBuff(0))
        End If
    End If

End Property

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： sendKeyCode
' 機能：   フォームにKeyCodeを 送る
' 説明：
'  [引数]
'       KeyCode : イベントを発生させたいキーコード
'  [戻り値]
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub sendKeyCode(ByVal intKeyCode As Integer, Optional blnSendFlag As Boolean = False)
    
    If blnSendFlag = True Then
        SendKeys Chr(intKeyCode), True
    Else
        Call keybd_event(CByte(intKeyCode%), 0, 0, 0)
        Call keybd_event(CByte(intKeyCode%), 0, 2, 0)
    End If

End Sub

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： SetSystemDate
' 機能：   ｼｽﾃﾑｸﾛｯｸ (日付 年＋日) を変更する。
' 説明：
'   [引数]
'      strDate     : 年（2桁 OR 4桁）＋月（２桁）＋日（２桁）
'              例  : "990705" 又は、"19990705" この時1999年7月5日になる
'                    年が50年以下の場合 20XX年となる
'   [戻り値]
'      成功すれば True
'      失敗の場合 False を返す
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SetSystemDate(ByVal strDate As String) As Integer
    '
    Dim intDate As Integer
    Dim strBuff As String
    '
    On Local Error GoTo SystemDateError
    '
    intDate% = CInt("0" & Mid$(strDate$, 1, 2))
        
    ' 日付設定文字列の作成
    If Len(strDate$) = 6 Then   ' ６桁の場合
        If intDate% >= 0 And 50 >= intDate% Then
            ' 20XX年
            strBuff$ = "20" & Mid$(strDate$, 1, 2) _
                    & "/" & Mid$(strDate$, 3, 2) _
                        & "/" & Mid$(strDate$, 5, 2)
        Else
            ' 19XX年
            strBuff$ = "19" & Mid$(strDate$, 1, 2) _
                    & "/" & Mid$(strDate$, 3, 2) _
                        & "/" & Mid$(strDate$, 5, 2)
        End If
    ElseIf Len(strDate$) = 8 Then ' ８桁の場合
        strBuff$ = Mid$(strDate$, 1, 4) & _
                "/" & Mid$(strDate$, 5, 2) & _
                    "/" & Mid$(strDate$, 7, 2)
    Else ' ６又は８桁で無い場合はエラーとする
        SetSystemDate = False
        Exit Function
    End If
    
    ' DATEを書き込みます。
    Date$ = strBuff$
    SetSystemDate = True
    
Exit Function

SystemDateError:
    SetSystemDate = False
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： SetSystemTime
' 機能：   ｼｽﾃﾑｸﾛｯｸ (時間) を変更する。
' 説明：
'   [引数]
'      strTime     : 時（2桁）＋分（２桁）＋秒（２桁）
'              例  : "153108" この時 15時31分08秒になる
'   [戻り値]
'      成功すれば True
'      失敗の場合 False を返す
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SetSystemTime(ByVal strTime As String) As Integer
    '
    Dim strBuff As String
    '
    On Local Error GoTo SystemTimeError
    
    If Len(strTime$) = 6 Then   ' 6桁の場合
        strBuff$ = Mid$(strTime$, 1, 2) & ":" _
                    & Mid$(strTime$, 3, 2) & ":" _
                        & Mid$(strTime$, 5, 2)
    Else    ' 6桁以外の場合はエラーとする
        SetSystemTime = False
        Exit Function
    End If
    'TIMEを書き込みます。
    Time$ = strBuff$
    SetSystemTime = True
Exit Function

SystemTimeError:
    SetSystemTime = False
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'Windows System Colorの RGB値を取得する。
'引数   lngSysColorConst    VisualBasic SystemColor定数(vbButtonFace等)
'備考   APIへカラー値を渡す時は必ずRGBで渡さないと正常に動作しない。
'       そのため、対応するｼｽﾃﾑｶﾗｰのRGB値を取得する必要がある。
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function vbGetSysColor(lngSysColorConst As Long) As Long
    vbGetSysColor& = GetSysColor(&HFF& And lngSysColorConst)
End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetWindowHandleSystemCom
' 機能：   ﾌﾟﾛｾｽIDからｳｲﾝﾄﾞｳﾊﾝﾄﾞﾙを取得する
' 説明：   すべてのウインドウハンドルを再帰的に調べ、プロセスハンドル（ｈProcess)を検索する
'          呼び出し側に返す（無い場合０を返す）
'  [引数]
'    hProcess: Shell で起動したﾌﾟﾛｾｽID
' [戻り値]
'      指定された ProcessIDを元に、ﾃﾞｨｽｸﾄｯﾌﾟ内をすべて検索
'      hWnd (ｳｲﾝﾄﾞｳのﾊﾝﾄﾞﾙ）
'      0の場合、失敗
' 注, WindowCommonModuleのGetWindowHandleと同一処理の関数です。
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Function GetWindowHandleSystemCom(hProcess As Long) As Long
    '
    ' すべてのウインドウハンドルを再帰的に調べ、プロセスハンドル（ｈProcess)を検索する
    ' 呼び出し側に返す（無い場合０を返す）
    '
    GetWindowHandleSystemCom& = GetWindowHandleLowSystemCom(GetDesktopWindow(), hProcess)

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetWindowHandleLowSystemCom
' 機能：   子ｳｲﾝﾄﾞｳのﾊﾝﾄﾞﾙを検索する。
' 説明：   Shell で起動した時の戻り値である ProcessIDにより
'          子ｳｲﾝﾄﾞｳを検索し、一致するものを戻り値として返す。
'  [引数]
'    hWndStart : 検索する最初のｳｲﾝﾄﾞｳﾊﾝﾄﾞﾙ
'    hProcess  : Shellで起動された時のProcessID
' [戻り値]
'          hWnd (ProcessIDが一致した子ｳｲﾝﾄﾞｳのﾊﾝﾄﾞﾙ）
' 注, WindowCommonModuleのGetWindowHandleと同一処理の関数です。
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Function GetWindowHandleLowSystemCom(ByVal hWndStart As Long, hProcess As Long) As Long
    '
    Dim hWnd        As Long
    Dim hWndReturn  As Long
    Dim hProcessCur As Long
    Dim lngResult   As Long
    '
    ' 最初の子ウインドウを取得する
    hWnd& = GetWindow(hWndStart&, GW_CHILD)
    '
    ' すべての子について一巡する
    Do Until hWnd& = 0&
        '
        ' ウインドウのプロセスハンドルを取得する
        lngResult& = GetWindowThreadProcessId(hWnd&, hProcessCur&)
        '
        ' プロセスハンドルが一致したら、ウインドウのハンドルを返す
        If hProcessCur& = hProcess& Then
            GetWindowHandleLowSystemCom& = hWnd&
            Exit Function
        End If
        '
        ' このウインドウの子をすべて検索する
        hWndReturn& = GetWindowHandleLowSystemCom(hWnd&, hProcess&)
        '
        ' 値が０でなければ、ハンドルを呼び出し側に返す
        If hWndReturn& <> 0& Then
            GetWindowHandleLowSystemCom& = hWndReturn&
            Exit Function
        End If
        '
        ' 一致するものがない。次のウインドウへ移る
        hWnd& = GetWindow(hWnd&, GW_HWNDNEXT)
    Loop
    '
    ' ウインドウハンドルが見つからなかったことを返す
    GetWindowHandleLowSystemCom& = 0&

End Function

' 日付表記形式を指定して、現在の日時を取得する
Public Sub GetNowLocalDate( _
    ByRef strDate As String, _
    ByRef strTime As String, _
    ByRef intWeek As Integer, _
    Optional ByVal bytDateFormat As Byte = 1, _
    Optional ByVal bytTimeFormat As Byte = 1)
    
    ' 英語環境では、Dateで受け取る日付フォーマットが異なる（Windowsの日付フォーマットを変更しても変わらない）
    ' bytDateFormat                 bytDateFormat
    '   0:"YYYYMMDD"                  0:"HHNNSS"
    '   1:"YYYY/MM/DD"                1:"HH:NN:SS"
    '   2:"YYYY-MM-DD"                2:"HH-NN-SS"
    '   3:"YYYY,MM,DD"                3:"HH,NN,SS"
    '   4:"YYYY_MM_DD"                4:"HH_NN_SS"
    '   5:"YYYY MM DD"                5:"HH NN SS"
    '
    Dim strSepalate     As String
    Dim strDateTime     As String
    Dim strWeek         As String

    strDateTime$ = Format$(Now, "yyyymmddhhnnssw")

    strDate$ = Mid$(strDateTime$, 1, 4)
    strDate$ = strDate$ & " " & Mid$(strDateTime$, 5, 2)
    strDate$ = strDate$ & " " & Mid$(strDateTime$, 7, 2)

    strWeek$ = Mid$(strDateTime$, 15, 1)

    strTime$ = Mid$(strDateTime$, 9, 2)
    strTime$ = strTime$ & " " & Mid$(strDateTime$, 11, 2)
    strTime$ = strTime$ & " " & Mid$(strDateTime$, 13, 2)

    intWeek% = 0
    If DegitCheck%(strWeek$) = 1 Then
        intWeek% = CInt(Trim$(strWeek$))
        If intWeek% > 0 Then
            intWeek% = intWeek% - 1
        End If
    End If

    Select Case bytDateFormat
    Case 0
        strSepalate$ = ""
    Case 1
        strSepalate$ = "/"
    Case 2
        strSepalate$ = "-"
    Case 3
        strSepalate$ = ","
    Case 4
        strSepalate$ = "_"
    Case 5
        strSepalate$ = " "
    End Select
    
    strDate$ = Replace$(strDate$, " ", strSepalate$)
    
    Select Case bytTimeFormat
    Case 0
        strSepalate$ = ""
    Case 1
        strSepalate$ = ":"
    Case 2
        strSepalate$ = "-"
    Case 3
        strSepalate$ = ","
    Case 4
        strSepalate$ = "_"
    Case 5
        strSepalate$ = " "
    End Select
    
    strTime$ = Replace$(strTime$, " ", strSepalate$)

End Sub

'*******************************************************************************
'
' SetComboListDispRows : コンボボックスリストの表示行数を設定する
'
'                 引数 : <ByVal hCbo As Long> コンボボックスのウィンドウハンドル
'                        <ByVal Rows As Long> 表示行数
'
'               戻り値 : なし
'
'*******************************************************************************
Public Sub SetComboListDispRows(ByVal hCbo As Long, ByVal Rows As Long)

    Dim wRect               As RECT
    Dim wLngComboItemHeight As Long
    Dim wLngHeight          As Long

    Call GetClientRect(hCbo&, wRect)
    wLngComboItemHeight& = SendMessage(hCbo&, CB_GETITEMHEIGHT, 0&, ByVal 0&)
    wLngHeight& = (wRect.Bottom - wRect.Top) + wLngComboItemHeight * Rows + (1 * 2) '(1 * 2) = 境界線の上下

    Call SetWindowPos(hCbo&, 0, 0, 0, wRect.Right, wLngHeight, SWP_NOMOVE)

End Sub

' パソコン名を指定し、IPアドレスを取得する
Public Function GetIpAddress(strPCName As String) As String

    Dim wsa     As WSADATA
    Dim sName   As String * 65
    Dim he      As hostent
    Dim p       As Long
    Dim b(3)    As Byte

    Err.Clear: On Error GoTo LErr

    If WSAStartup(&H101, wsa) <> 0 Then Exit Function

    sName$ = strPCName$ & Chr(&H0)
    
    p = gethostbyname(sName$)
    If p <> 0 Then
        vbMemMove1 he, p, 16
        vbMemMove2 p, he.h_addr_list, 4
        vbMemMove1 b(0), p, 4
        GetIpAddress = CStr(b(0)) & "." & CStr(b(1)) & "." & CStr(b(2)) & "." & CStr(b(3))
    End If

LErr:

    WSACleanup

End Function

'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名： GetNowLocalTime
' 機能  ： 現在時刻を"yyyy/mm/dd hh:mm:ss.fff"形式で取得する
' 戻り値： 現在時刻
'          エラーの場合は、""を返す
'++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetNowLocalTime() As String
    Dim t As SYSTEMTIME

    On Error GoTo Err_NowTime
    
    Call GetLocalTime(t)
    GetNowLocalTime = Format$(t.wYear, "0000") & "/" & _
                      Format$(t.wMonth, "00") & "/" & _
                      Format$(t.wDay, "00") & " " & _
                      Format$(t.wHour, "00") & ":" & _
                      Format$(t.wMinute, "00") & ":" & _
                      Format$(t.wSecond, "00") & "." & _
                      Format$(t.wMilliseconds, "000")
    Exit Function

Err_NowTime:
    GetNowLocalTime = ""
    Exit Function

End Function
