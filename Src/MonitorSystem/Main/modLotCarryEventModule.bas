Attribute VB_Name = "modLotCarryEventModule"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：Host報告用ｲﾍﾞﾝﾄ制御ﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：modLotCarryEventModule
' ﾌｧｲﾙの説明：Host報告用ｲﾍﾞﾝﾄの制御用ﾓｼﾞｭｰﾙ
'
'                       FirstRev.   2009/03/11 By H.Tokieda.   設計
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

Public Const DEFP_WPS_00_RESERVED0      As Integer = 0  ' 00.予約済み0
Public Const DEFP_WPS_01_RESERVED1      As Integer = 1  ' 01.予約済み1
Public Const DEFP_WPS_02_WAITSTART      As Integer = 2  ' 02.ロット開始待ち
Public Const DEFP_WPS_03_WAITLOAD       As Integer = 3  ' 03.ウェハ持ち出し待ち
Public Const DEFP_WPS_04_PRE_LDALGN     As Integer = 4  ' 04.Before in alignment
Public Const DEFP_WPS_05_SKIP_LDALGN    As Integer = 5  ' 05.In alignment skip
Public Const DEFP_WPS_06_NG_LDALGN      As Integer = 6  ' 06.In-alignment problem
Public Const DEFP_WPS_07_COMP_LDALGN    As Integer = 7  ' 07.In-alignment completed
'
Public Const DEFP_WPS_08_PRE_QRREAD     As Integer = 8  ' 08.ＱＲ読込前
Public Const DEFP_WPS_09_SKIP_QRREAD    As Integer = 9  ' 09.ＱＲ読込スキップ
Public Const DEFP_WPS_10_NG_QRREAD      As Integer = 10 ' 10.ＱＲ読込不良
Public Const DEFP_WPS_11_COMP_QRREAD    As Integer = 11 ' 11.ＱＲ読込完了
Public Const DEFP_WPS_12_PRE_LASER      As Integer = 12 ' 12.レーザー照射前
Public Const DEFP_WPS_13_SKIP_LASER     As Integer = 13 ' 13.レーザー照射スキップ
Public Const DEFP_WPS_14_NG_LASER       As Integer = 14 ' 14.レーザー照射失敗
Public Const DEFP_WPS_15_COMP_LASER     As Integer = 15 ' 15.レーザー照射完了
'
Public Const DEFP_WPS_16_PRE_GLASS      As Integer = 16 ' 16.ガラス剥離前
Public Const DEFP_WPS_17_SKIP_GLASS     As Integer = 17 ' 17.ガラス剥離スキップ
Public Const DEFP_WPS_18_NG_GLASS       As Integer = 18 ' 18.ガラス剥離失敗
Public Const DEFP_WPS_19_COMP_GLASS     As Integer = 19 ' 19.ガラス剥離完了
Public Const DEFP_WPS_20_PRE_PEEL       As Integer = 20 ' 20.ピール前
Public Const DEFP_WPS_21_SKIP_PEEL      As Integer = 21 ' 21.ピールスキップ
Public Const DEFP_WPS_22_NG_PEEL        As Integer = 22 ' 22.ピール失敗
Public Const DEFP_WPS_23_COMP_PEEL      As Integer = 23 ' 23.ピール完了
'
Public Const DEFP_WPS_24_PRE_UDALGN     As Integer = 24 ' 24.アウトアライメント前
Public Const DEFP_WPS_25_SKIP_UDALGN    As Integer = 25 ' 25.アウトアライメントスキップ
Public Const DEFP_WPS_26_NG_UDALGN      As Integer = 26 ' 26.アウトアライメント失敗
Public Const DEFP_WPS_27_COMP_UDALGN    As Integer = 27 ' 27.アウトアライメント完了
Public Const DEFP_WPS_28_COMP_PROC      As Integer = 28 ' 28.処理済み

Public Enum E_WaferProcStat ' ｳｪﾊのﾌﾟﾛｾｽ状態に関する列挙値
    ewps_NoWafer = 0        ' 初期値/Waferﾅｼ
    ewps_LoadWait           ' Waferｱﾘ(未処理),ﾏｯﾋﾟﾝｸﾞ完了
    '
    ewps_Loading            ' ﾛｰﾄﾞﾜｰｸ               ﾛｰﾃﾞｨﾝｸﾞ搬送中(正常ｽﾃｰﾀｽのみ)
                            ' 以下処理中(ｶｾｯﾄ外ｽﾃｰﾀｽ)
    ewps_LdAlgnEnd          ' ﾛｰﾄﾞｱﾗｲﾒﾝﾄ完了        ' ｳｪﾊ偏芯異常
    ewps_QrReadEnd          ' Qrｺｰﾄﾞ読取完了        ' QR読取異常
    ewps_LaserWait          ' ﾃｰﾌﾞﾙ/未処理
    ewps_LaserEnd           ' ﾃｰﾌﾞﾙ/ﾚｰｻﾞ処理済      ' ｴﾗｰｽﾃｰﾀｽ無
    ewps_GlassEnd           ' ﾃｰﾌﾞﾙ/ｶﾞﾗｽ処理済      ' ｴﾗｰｽﾃｰﾀｽ無
    ewps_PeelWait           ' ﾃｰﾌﾞﾙ/未処理
    ewps_PeelEnd            ' ﾃｰﾌﾞﾙ/ﾋﾟｰﾙ処理済      ' ﾋﾟｰﾙ開始位置異常
    ewps_UdAlgnEnd          ' ｱﾝﾛｰﾄﾞｱﾗｲﾒﾝﾄ完了      ' ｴﾗｰｽﾃｰﾀｽ無
    '
    ewps_Unloading          ' ｱﾝﾛｰﾄﾞﾜｰｸ(正常完了)   ｱﾝﾛｰﾃﾞｨﾝｸﾞ搬送中(正常な処理完了時)
    ewps_Aborting           ' ｱﾝﾛｰﾄﾞﾜｰｸ(中止中)     ｱﾝﾛｰﾃﾞｨﾝｸﾞ搬送中(ｷｬﾝｾﾙ系ｽﾃｰﾀｽ用)
                            ' 以下ｱﾝﾛｰﾄﾞｳｪﾊ
    ewps_UnloadEnd          ' Waferｱﾘ(処理済)
    ewps_ProcAbort          ' ﾌﾟﾛｾｽ中止
End Enum
'
Public Enum E_CasProcStat   ' ｶｾｯﾄのﾌﾟﾛｾｽ状態に関する列挙値
    ecps_NoCas = 0          ' 初期値/ｶｾｯﾄﾅｼ
    ecps_ExistCas           '
    ecps_PPSelect           '
    ecps_MapComp            '
    ecps_PPStart            '
    ecps_Proccing           ' PPｽﾀｰﾄ済
    ecps_LotEnd             ' ﾛｯﾄｴﾝﾄﾞ報告済
    ecps_LotCancel          ' ﾛｯﾄｷｬﾝｾﾙ
    ecps_LotAbort           ' 処理中止
End Enum
'
Public Type T_ProcState
    enmWaferStat()          As E_WaferProcStat
    enmCasStat              As E_CasProcStat
    lngMaxWaferCount        As Long
End Type

Private m_typPortProc(0 To 3) As T_ProcState
Private m_intEqProcStat     As Integer              ' 装置ﾌﾟﾛｾｯｼﾝｸﾞ状態
                                                    ' 0:VOID, 1:INIT, 2:IDLE, 3:SETUP, 4:READY, 5:EXECUTING
Private m_clsOpal           As New OpalClass
'----------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：subSetPortProcStat
' 機  能：ｶｾｯﾄｽﾃｰﾀｽを外部から設定する
' 引  数：Integer       : ﾎﾟｰﾄ番号
' 　  　：E_CasProcStat : ｶｾｯﾄｽﾃｰﾀｽ列挙値
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub subSetPortProcStat(ByVal intPortNum As Integer, _
                              ByVal enmStat As E_CasProcStat)

    Dim intMax  As Integer
    
    intMax% = g_typSystemParam.typWaferMax.intPortCount%
    If intPortNum < 1 Or intMax% < intPortNum% Then
        ' ﾎﾟｰﾄ範囲ｴﾗｰ
        Exit Sub
    End If
    
    m_typPortProc(intPortNum - 1).enmCasStat = enmStat

End Sub

Public Function InitWaferStat(ByVal intPortNum As Integer) As Long

    Dim lngRet      As Long
    '
    Dim lngPortLp   As Long
    Dim lngPortMax  As Long
    Dim intAns      As Integer
    '
    Dim lngWaferLp  As Long
    Dim lngWaferMax As Long
    
    Call Err.Clear
    On Error GoTo ExitFunc
    
    lngRet& = -1

    lngPortMax& = g_typSystemParam.typWaferMax.intPortCount%
    If intPortNum% < 1 Or lngPortMax& < intPortNum% Then
        ' ﾎﾟｰﾄ範囲外
        GoTo ExitFunc
    End If
    lngPortLp& = intPortNum% - 1
    lngPortMax& = intPortNum%
    
    ' 初期値に戻す
    Do While lngPortLp& < lngPortMax&
        lngWaferMax& = g_typSystemParam.typWaferMax.intMaxWafer(lngPortLp&)
        lngWaferLp& = 1
        If 0 < lngWaferMax& Then
            ' ｳｪﾊ枚数が1枚以上
            Erase m_typPortProc(lngPortLp&).enmWaferStat
            ReDim m_typPortProc(lngPortLp&).enmWaferStat(1 To lngWaferMax&)
            ' 値の初期化
            Do Until lngWaferMax& < lngWaferLp&
                m_typPortProc(lngPortLp&).enmWaferStat(lngWaferLp&) = E_WaferProcStat.ewps_NoWafer
                lngWaferLp& = lngWaferLp& + 1
            Loop
        End If
        lngPortLp& = lngPortLp& + 1
    Loop
    
    lngRet& = 0

ExitFunc:
    On Error GoTo 0
    InitWaferStat& = lngRet&
End Function

' ---------------------------------------------------------------------------
' 関数名：zsubErrLog
' 機  能：ﾓｼﾞｭｰﾙ専用ｴﾗｰﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
' ---------------------------------------------------------------------------
Private Sub zsubErrLog(ByVal strModName As String, _
                       ByVal lngErrNum As Long, _
                       ByVal strErrSrc As String, _
                       ByVal strErrDesc As String)

    Dim strLog  As String
    
    If strModName$ = "" Then Exit Sub          ' 対象ﾃﾞｰﾀ無し
    
        strLog$ = strModName$ & ": Error Occured "
    
    Call GS_LogError("modLotCarryEventModule." & strLog$, lngErrNum&, strErrSrc$, strErrDesc$)
    
End Sub

' ---------------------------------------------------------------------------
' 関数名：zsubLog
' 機  能：ﾓｼﾞｭｰﾙ専用ﾛｸﾞﾗｯﾊﾟｰ関数
' 引  数：String  : ﾛｸﾞ文字列(ﾓｼﾞｭｰﾙ名)
' 　  　：String  : ﾛｸﾞ文字列(詳細)
' 　  　：Boolean : ｴﾗｰ用ﾌﾗｸﾞ
' ---------------------------------------------------------------------------
Private Sub zsubLog(ByVal strModName As String, _
           Optional ByVal strDesc As String = "", _
           Optional ByVal blnErr As Boolean = False)
    
    Dim strLog  As String
    Dim strFail As String
    
    If strModName$ = "" Then Exit Sub         ' 対象ﾃﾞｰﾀ無し
    
    If blnErr Then
            strFail$ = ": ProcessFail "
    Else
        strFail$ = ""
    End If
    
    strLog$ = strModName$ & strFail$ & strDesc$
    
    Call GS_LogEvt("modLotCarryEventModule." & strLog$, blnErr)
    
End Sub


