Attribute VB_Name = "ApiSioModule"
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'   『ＡＰＩＳＩＯ通信』
'
'       APISIO.DLLでの通信をサポートするモジュール
'
'
'                               First Revision  Y.Matsuyama 1999/09/25
'                                 2nd Revision  H.Tozawa    2002/04/16
'
' =============================================================================
Option Explicit

' 定数
Public Const SIO_PORT_MAX       As Integer = 32         ' 最大ポート数
Public Const SIO_BUFFER_MAX     As Integer = 2048       ' 通信バッファサイズ
Public Const SIO_WAIT_TIME      As Long = 10&           ' SIOコマンド待ち時間

Public Const SIO_LENGTH         As Long = &H0&          ' 固定長
Public Const SIO_DELIMITER      As Long = &H100&        ' デリミタ

Public Const SIO_RESET_COMM     As Long = &H1&          ' 通信エラーのリセット
Public Const SIO_RESET_RBUFF    As Long = &H2&          ' 受信バッファのクリア

Public Const SIO_EV_NONE        As Long = &H0&          ' イベントなし
Public Const SIO_EV_READ        As Long = &H1&          ' 受信完了イベント
Public Const SIO_EV_READERROR   As Long = &H2&          ' 受信エラーイベント

Public Const SIO_DATABIT_5      As Long = 5&            ' 5 データビット
Public Const SIO_DATABIT_6      As Long = 6&            ' 6 データビット
Public Const SIO_DATABIT_7      As Long = 7&            ' 7 データビット
Public Const SIO_DATABIT_8      As Long = 8&            ' 8 データビット

Public Const SIO_STOPBIT_1      As Long = 0&            ' 1   ストップビット
Public Const SIO_STOPBIT_15     As Long = 1&            ' 1.5 ストップビット
Public Const SIO_STOPBIT_2      As Long = 2&            ' 2   ストップビット

Public Const SIO_PARITY_NONE    As Long = 0&            ' パリティなし
Public Const SIO_PARITY_ODD     As Long = 1&            ' 奇数パリティ
Public Const SIO_PARITY_EVEN    As Long = 2&            ' 偶数パリティ
Public Const SIO_PARITY_MARK    As Long = 3&            ' パリティビットは常に1
Public Const SIO_PARITY_SPACE   As Long = 4&            ' パリティビットは常に0

Public Const SIO_FLOW_OFF       As Long = 0&            ' フロー制御なし
Public Const SIO_FLOW_ON        As Long = 1&            ' フロー制御あり

Public Const SIO_HDFLOW_OFF     As Long = &H0&          ' ハードウェアフロー制御なし
Public Const SIO_HDFLOW_CTS     As Long = &H1&          ' CTSフロー制御あり
Public Const SIO_HDFLOW_DSR     As Long = &H2&          ' DSRフロー制御あり
Public Const SIO_HDFLOW_RTS     As Long = &H4&          ' RTSフロー制御あり
Public Const SIO_HDFLOW_DTR     As Long = &H8&          ' DTRフロー制御あり

Public Const SIO_DUPLEX         As Long = 0&            ' 全二重
Public Const SIO_HALFDUPLEX     As Long = 1&            ' 半二重

Public Const SIO_DCTS_ON        As Long = &H1&          ' DCTS(Delta Clear To Send) ON
Public Const SIO_DDSR_ON        As Long = &H2&          ' DDSR(Delta Data Set Ready) ON
Public Const SIO_TERI_ON        As Long = &H4&          ' TERI(Trailing Edge Ring Indicator) ON
Public Const SIO_DDCD_ON        As Long = &H8&          ' DDCD(Delta Data Carrier Detect) ON
Public Const SIO_CTS_ON         As Long = &H10&         ' CTS(Clear To Send) ON
Public Const SIO_DSR_ON         As Long = &H20&         ' DSR(Data Set Ready) ON
Public Const SIO_RI_ON          As Long = &H40&         ' RI(Ring Indicator) ON
Public Const SIO_DCD_ON         As Long = &H80&         ' DCD(Data Carrier Detect) ON

Public Const SIO_DR_ON          As Long = &H1&          ' DR(Data Ready) ON
Public Const SIO_OE_ON          As Long = &H2&          ' OE(Overrun Error) ON
Public Const SIO_PE_ON          As Long = &H4&          ' PE(Parity Error) ON
Public Const SIO_FE_ON          As Long = &H8&          ' FE(Framing Error) ON
Public Const SIO_BI_ON          As Long = &H10&         ' BI(Break Interrupt) ON
Public Const SIO_THRE_ON        As Long = &H20&         ' THRE(Transmitter Holding Register) ON
Public Const SIO_TEMT_ON        As Long = &H40&         ' TEMT(Transmitter Empty) ON
Public Const SIO_RBOF_ON        As Long = &H80&         ' RBOF(Receive Buffer Over Flow) ON

Public Const SIO_XOFF_RECEIVE   As Long = &H1&          ' XOFFコード受信中
Public Const SIO_XOFF_SEND      As Long = &H2&          ' XOFFコード送信中

Public Const SIO_RTS_OFF        As Long = 0&            ' RTS(Request To Send) OFF
Public Const SIO_RTS_ON         As Long = 1&            ' RTS(Request To Send) ON

Public Const SIO_DTR_OFF        As Long = 0&            ' DTR(Data Terminal Ready) OFF
Public Const SIO_DTR_ON         As Long = 1&            ' DTR(Data Terminal Ready) ON

Public Const SIO_BREAK_OFF      As Long = 0&            ' ブレーク信号OFF
Public Const SIO_BREAK_ON       As Long = 1&            ' ブレーク信号ON(スペース状態)

' エラーコード
Public Const APISIO_NORMAL      As Long = 0&            ' 正常終了
Public Const APISIO_ERROR       As Long = -1&           ' その他異常終了

Public Const SIODLL_NORMAL      As Long = 1&            ' SIO関数正常終了

Public Const APITOOL_ERROR_OPEN As Long = &H2C000001    ' 初期化エラー
Public Const APITOOL_ERROR_PARAMETER _
                                As Long = &H2C000002    ' パラメータエラー

Public Const SIO_ERROR_TIMEOUT  As Long = &H2C010001    ' タイムアウトエラー
Public Const SIO_ERROR_RCVBUFFER _
                                As Long = &H2C010002    ' 受信バッファエラー
Public Const SIO_ERROR_BOARD    As Long = &H2C010003    ' ボードエラー
Public Const SIO_ERROR_COMMUNICATION _
                                As Long = &H2C010004    ' 通信エラー

' SIO_OPENTYPE    SioOpen()で使用
Public Type SIO_OPENTYPE
    szBaudrate      As Long                             ' ボーレート
    szDataBits      As Long                             ' データビット長
    szStopBits      As Long                             ' ストップビット長
    szParity        As Long                             ' パリティ
    szXonXoffFlow   As Long                             ' フロー制御
    szXonCode       As Long                             ' XONコード
    szXoffCode      As Long                             ' XOFFコード
    szHardFlow      As Long                             ' ハードウェアフロー制御
    szDuplex        As Long                             ' 全二重/半二重
    szRcvSize       As Long                             ' 受信バッファサイズ
End Type

' SIO_STATUSTYPE    SioStatus()で使用
Public Type SIO_STATUSTYPE
    szModemStatus   As Long                             ' モデムステータス
    szLineStatus    As Long                             ' ラインステータス
    szFlowStatus    As Long                             ' フロー制御ステータス
    szReceiveLength As Long                             ' 受信データ長
    szDelimiterCode As Long                             ' デリミタコード
    szDelimiterLength As Long                           ' デリミタまでの受信データ長
End Type

' SIO_CONTROLTYPE    SioControl()で使用
Public Type SIO_CONTROLTYPE
    szRtsLine       As Long                             ' RTS
    szDtrLine       As Long                             ' DTR
    szBreakSignal   As Long                             ' ブレーク信号
End Type

' SIO_INFORMATIONTYPE    ポート情報
Private Type SIO_INFORMATIONTYPE
    szSioDevice As Long
    szRDelim As Long
    szWDelim As Long
    szSioOpenInf As SIO_OPENTYPE
    szSioControl As SIO_CONTROLTYPE
    szSioStatus As SIO_STATUSTYPE
End Type
Private szPortInformation(1 To SIO_PORT_MAX) As SIO_INFORMATIONTYPE

' SIO関数 Declare宣言
Private Declare Function SioOpen Lib "apisio.dll" (ByVal dwPortCh As Long, lpOpen As SIO_OPENTYPE) As Long
Private Declare Function SioClose Lib "apisio.dll" (ByVal hDevice As Long) As Long
Private Declare Function SioRead Lib "apisio.dll" (ByVal hDevice As Long, ByVal dwRDelim As Long, ByVal dwRLen As Long, ByVal dwRTime As Long, bRBuf As Any) As Long
Private Declare Function SioWrite Lib "apisio.dll" (ByVal hDevice As Long, ByVal dwWDelim As Long, ByVal dwWLen As Long, ByVal dwWTime As Long, bWBuf As Any) As Long
Private Declare Function SioStatus Lib "apisio.dll" (ByVal hDevice As Long, lpStatus As SIO_STATUSTYPE) As Long
Private Declare Function SioControl Lib "apisio.dll" (ByVal hDevice As Long, lpControl As SIO_CONTROLTYPE) As Long
Private Declare Function SioReset Lib "apisio.dll" (ByVal hDevice As Long, ByVal dwResType As Long) As Long
Private Declare Function SioSetEvent Lib "apisio.dll" (ByVal hDevice As Long, ByVal dwEventMask As Long, ByVal dwParam1 As Long, ByVal dwParam2 As Long) As Long
Private Declare Function SioWaitEvent Lib "apisio.dll" (ByVal hDevice As Long, dwEventStatus As Long) As Long

'
'   通信ポート初期化
'
'   返り値：    エラーコード
'
'   引数：      チャネル番号、デリミタ、オープン定義、コントロール定義
'
Public Function ApiSioOpen(lngPortCh As Long, lngDelim As Long, typSioOpen As SIO_OPENTYPE, typSioControl As SIO_CONTROLTYPE) As Long
    Dim dwRet       As Long
    Dim hDevice     As Long
    Dim typStatus   As SIO_STATUSTYPE
    
    Err.Clear: On Local Error Resume Next
    
    ' 初期化処理
    hDevice& = SioOpen(lngPortCh&, typSioOpen)
    If hDevice& < SIODLL_NORMAL Then
        If Err.Number = 0& Then
            ApiSioOpen& = Err.LastDllError
            Exit Function
        End If
    End If
    
    ' 各種状態のコントロール
    dwRet& = SioControl(hDevice&, typSioControl)
    If dwRet& <> SIODLL_NORMAL Then
        If Err.Number = 0& Then
            ApiSioOpen& = Err.LastDllError
            Exit Function
        End If
    End If
    
    ' 通信状態の取得
    dwRet& = SioStatus(hDevice&, typStatus)
    If dwRet& <> SIODLL_NORMAL Then
        If Err.Number = 0& Then
            ApiSioOpen& = Err.LastDllError
            Exit Function
        End If
    End If
    
    ' ポート情報を保存
    szPortInformation(lngPortCh&).szSioDevice& = hDevice&
    szPortInformation(lngPortCh&).szRDelim = lngDelim&
    szPortInformation(lngPortCh&).szWDelim = lngDelim&
    szPortInformation(lngPortCh&).szSioOpenInf = typSioOpen
    szPortInformation(lngPortCh&).szSioControl = typSioControl
    szPortInformation(lngPortCh&).szSioStatus = typStatus
    
    ' 念の為にリセットする
    dwRet& = ApiSioReset(lngPortCh&)
    
    If Err.Number <> 0& Then
        ApiSioOpen& = APISIO_ERROR
    Else
        ApiSioOpen& = APISIO_NORMAL
    End If
    
End Function

'
'   データ受信関数（テキストデータ）
'
'   返り値：    エラーコード
'
'   引数：      チャネル番号、（受信データ）
'
Public Function ApiSioRead(lngPortCh As Long, szBuffer As String) As Long
    Dim dwRet           As Long
    Dim dwRLen          As Long
    Dim dwRTime         As Long
    Dim dwDevice        As Long
    Dim dwRDelim        As Long
    Dim wDataPoint      As Long
    Dim lngRet          As Long
    Dim szRBuf(SIO_BUFFER_MAX)  As Byte
    
    Err.Clear: On Local Error Resume Next
      
    szBuffer$ = ""
    dwRTime& = SIO_WAIT_TIME                                ' 受信タイムアウト値
    dwRDelim& = szPortInformation(lngPortCh&).szRDelim      ' デリミタ
    dwDevice& = szPortInformation(lngPortCh&).szSioDevice   ' ポートハンドル
    dwRLen& = ApiSioLoc(lngPortCh&)                         ' 受信データ長
    
    If dwRLen& = 0 Then                                     ' 読み込むデータが無い
        szBuffer$ = ""
        lngRet& = APISIO_NORMAL
    Else
        ' データ受信
        dwRet& = SioRead(dwDevice&, dwRDelim&, dwRLen&, dwRTime&, szRBuf(0))
        If dwRet& = SIODLL_NORMAL Then
            szBuffer$ = ""
            For wDataPoint& = 0& To dwRLen& - 1&
                szBuffer$ = szBuffer$ & Chr$(szRBuf(wDataPoint&))
                If (szRBuf(wDataPoint&) Or SIO_DELIMITER) = dwRDelim& Then
                    wDataPoint& = dwRLen&
                End If
            Next wDataPoint&
            lngRet& = APISIO_NORMAL
        Else
            szBuffer$ = ""
            lngRet& = Err.LastDllError
        End If
    End If
    '
    ApiSioRead& = lngRet&
    If Err.Number <> 0& And lngRet& = APISIO_NORMAL Then
        ApiSioRead& = APISIO_ERROR
    End If
End Function

'
'   データ受信関数（バイナリデータ）
'
'   返り値：    エラーコード
'
'   引数：      チャネル番号、（受信データ）
'
Public Function ApiSioReadByte(lngPortCh As Long, szBuffer As String) As Long
    Dim dwRet       As Long
    Dim dwRLen      As Long
    Dim dwRTime     As Long
    Dim dwDevice    As Long
    Dim dwRDelim    As Long
    Dim wDataPoint  As Long
    Dim lngRet      As Long
    Dim szRBuf(SIO_BUFFER_MAX) As Byte
    
    Err.Clear: On Local Error Resume Next
      
    szBuffer$ = ""
    dwRTime& = SIO_WAIT_TIME                                ' 受信タイムアウト値
    dwRDelim& = szPortInformation(lngPortCh&).szRDelim      ' デリミタ
    dwDevice& = szPortInformation(lngPortCh&).szSioDevice   ' ポートハンドル
    dwRLen& = ApiSioLoc(lngPortCh&)                         ' 受信データ長
    
    If dwRLen& = 0 Then                                     ' 読み込むデータが無い
        szBuffer$ = ""
        lngRet& = APISIO_NORMAL
    Else
        ' データ受信
        dwRet& = SioRead(dwDevice&, dwRDelim&, dwRLen&, dwRTime&, szRBuf(0))
        If dwRet& = SIODLL_NORMAL Then
            szBuffer$ = ""
            For wDataPoint& = 0& To dwRLen& - 1&
                szBuffer$ = szBuffer$ & ChrB$(szRBuf(wDataPoint&))
                If (szRBuf(wDataPoint&) Or SIO_DELIMITER) = dwRDelim& Then
                    wDataPoint& = dwRLen&
                End If
            Next wDataPoint&
            lngRet& = APISIO_NORMAL
        Else
            szBuffer$ = ""
            lngRet& = Err.LastDllError
        End If
    End If
    '
    ApiSioReadByte& = lngRet&
    If Err.Number <> 0& And lngRet& = APISIO_NORMAL Then
        ApiSioReadByte& = APISIO_ERROR
    End If
End Function

'
'   データ受信関数（１バイト受信）
'
'   返り値：    エラーコード
'
'   引数：      チャネル番号、（受信データ）
'
Public Function ApiSioRecive(lngPortCh As Long, szBuffer As String) As Long
    Dim dwRet       As Long
    Dim dwRLen      As Long
    Dim dwRTime     As Long
    Dim dwDevice    As Long
    Dim dwRDelim    As Long
    Dim wDataPoint  As Long
    Dim lngRet          As Long
    Dim szRBuf(SIO_BUFFER_MAX) As Byte
    
    Err.Clear: On Local Error Resume Next
      
    szBuffer$ = ""
    dwRTime& = SIO_WAIT_TIME                                ' 受信タイムアウト値
    dwRDelim& = szPortInformation(lngPortCh&).szRDelim      ' デリミタ
    dwDevice& = szPortInformation(lngPortCh&).szSioDevice   ' ポートハンドル
    dwRLen& = ApiSioLoc(lngPortCh&)                         ' 受信データ長
    
    If dwRLen& = 0 Then                                     ' 読み込むデータが無い
        szBuffer$ = ""
        lngRet& = APISIO_NORMAL
    Else
        ' データ受信 (１バイトのみ受信)
        dwRet& = SioRead(dwDevice&, dwRDelim&, 1&, dwRTime&, szRBuf(0))
        If dwRet& = SIODLL_NORMAL Then
            szBuffer$ = ChrB$(szRBuf(wDataPoint&))
            If (szRBuf(wDataPoint&) Or SIO_DELIMITER) = dwRDelim& Then
                wDataPoint& = dwRLen&
            End If
            lngRet& = APISIO_NORMAL
        Else
            szBuffer$ = ""
            lngRet& = Err.LastDllError
        End If
    End If
    '
    ApiSioRecive& = lngRet&
    If Err.Number <> 0& And lngRet& = APISIO_NORMAL Then
        ApiSioRecive& = APISIO_ERROR
    End If
End Function

'
'   データ送信関数（テキストデータ）
'
'   返り値：    エラーコード
'
'   引数：      チャネル番号、送信データ
'
Public Function ApiSioWrite(lngPortCh As Long, szBuffer As String) As Long
    Dim dwRet       As Long
    Dim dwWLen      As Long
    Dim dwWTime     As Long
    Dim dwDevice    As Long
    Dim dwWDelim    As Long
    Dim wDataPoint  As Long
    Dim lngRet      As Long
    Dim szWBuf(SIO_BUFFER_MAX) As Byte
    
    Err.Clear: On Local Error Resume Next
  
    dwWTime& = SIO_WAIT_TIME                                ' 送信タイムアウト値
    dwDevice& = szPortInformation(lngPortCh&).szSioDevice   ' ポートハンドル
    dwWDelim& = szPortInformation(lngPortCh&).szWDelim      ' デリミタ
    If dwWDelim& <> 0 Then
        dwWDelim& = SIO_DELIMITER Or dwWDelim&
    End If
    
    dwWLen& = Len(szBuffer$)                                ' 送信データ長設定
    ' 送信データ設定
    For wDataPoint& = 0& To dwWLen& - 1&
        szWBuf(wDataPoint&) = Asc(Mid$(szBuffer$, wDataPoint& + 1&, 1))
        If (szWBuf(wDataPoint&) Or SIO_DELIMITER) = dwWDelim& Then
            wDataPoint& = dwWLen&
        End If
    Next wDataPoint&
    
    ' データ送信
    dwRet& = SioWrite(dwDevice&, dwWDelim&, dwWLen&, dwWTime&, szWBuf(0))
    If dwRet& = SIODLL_NORMAL Then
        lngRet& = APISIO_NORMAL
    Else
        lngRet& = Err.LastDllError
        ' エラー時はリセットする
        dwRet& = ApiSioReset(lngPortCh&)
    End If
    '
    ApiSioWrite& = lngRet&
    If Err.Number <> 0& And lngRet& = APISIO_NORMAL Then
        ApiSioWrite& = APISIO_ERROR
    End If
End Function

'
'   データ送信関数（バイナリデータ）
'
'   返り値：    エラーコード
'
'   引数：      チャネル番号、送信データ
'
Public Function ApiSioWriteByte(lngPortCh As Long, szBuffer As String) As Long
    Dim dwRet       As Long
    Dim dwWLen      As Long
    Dim dwWTime     As Long
    Dim dwDevice    As Long
    Dim dwWDelim    As Long
    Dim wDataPoint  As Long
    Dim lngRet      As Long
    Dim szWBuf(SIO_BUFFER_MAX) As Byte
    
    Err.Clear: On Local Error Resume Next
  
    dwWTime& = SIO_WAIT_TIME                                ' 送信タイムアウト値
    dwDevice& = szPortInformation(lngPortCh&).szSioDevice   ' ポートハンドル
    dwWDelim& = szPortInformation(lngPortCh&).szWDelim      ' デリミタ
    If dwWDelim& <> 0 Then
        dwWDelim& = SIO_DELIMITER Or dwWDelim&
    End If
    
    dwWLen& = LenB(szBuffer$)                               ' 送信データ長設定
    ' 送信データ設定
    For wDataPoint& = 0& To dwWLen& - 1&
        szWBuf(wDataPoint&) = AscB(MidB$(szBuffer$, wDataPoint& + 1&, 1))
        If (szWBuf(wDataPoint&) Or SIO_DELIMITER) = dwWDelim& Then
            wDataPoint& = dwWLen&
        End If
    Next wDataPoint&
    
    ' データ送信
    dwRet& = SioWrite(dwDevice&, dwWDelim&, dwWLen&, dwWTime&, szWBuf(0))
    If dwRet& = SIODLL_NORMAL Then
        lngRet& = APISIO_NORMAL
    Else
        lngRet& = Err.LastDllError
        ' エラー時はリセットする
        dwRet& = ApiSioReset(lngPortCh&)
    End If
    '
    ApiSioWriteByte& = lngRet&
    If Err.Number <> 0& And lngRet& = APISIO_NORMAL Then
        ApiSioWriteByte& = APISIO_ERROR
    End If
End Function

'
'   通信ポートクローズ
'
'   返り値：    エラーコード
'
'   引数：      チャネル番号
'
Public Function ApiSioClose(lngPortCh As Long) As Long
    Dim dwRet       As Long
    Dim dwDevice    As Long
    
    Err.Clear: On Local Error Resume Next
  
    dwDevice& = szPortInformation(lngPortCh&).szSioDevice   ' ポートハンドル
  
    ' 終了処理
    dwRet& = SioClose(dwDevice&)
    If dwRet& <> SIODLL_NORMAL Then
        If Err.Number <> 0& Then
            ApiSioClose& = APISIO_ERROR
        Else
            ApiSioClose& = Err.LastDllError
        End If
    Else
        If Err.Number <> 0& Then
            ApiSioClose& = APISIO_ERROR
        Else
            ApiSioClose& = APISIO_NORMAL
        End If
    End If
    '
End Function

'
'   受信データ長の取得
'
'   返り値：    エラーコード
'
'   引数：      チャネル番号、（受信データ長）
'
Public Function ApiSioLoc(lngPortCh As Long) As Long
    Dim dwRet       As Long
    Dim dwDevice    As Long
    Dim lngLength   As Long
    Dim lpStatus    As SIO_STATUSTYPE
    
    Err.Clear: On Local Error Resume Next
  
    dwDevice& = szPortInformation(lngPortCh&).szSioDevice   ' ポートハンドル
  
    ' 通信状態の取得
    dwRet& = SioStatus(dwDevice&, lpStatus)
    If dwRet& <> SIODLL_NORMAL Then
        lngLength& = 0&
    Else
        ' 指定のフォーマットで受信データが入っていればデータ数を返す
        If lpStatus.szDelimiterLength& <> 0& Or lpStatus.szReceiveLength& >= 0& Then
            lngLength& = lpStatus.szReceiveLength&
        Else
            lngLength& = 0&
        End If
    End If
    
    ApiSioLoc& = lngLength&
    
End Function

'
'   通信ポートの初期化
'
'   返り値：    エラーコード
'
'   引数：      チャネル番号
'
Public Function ApiSioReset(lngPortCh As Long) As Long
    Dim dwRet           As Long
    Dim dwDevice        As Long
    
    Err.Clear: On Local Error Resume Next
    
    dwDevice& = szPortInformation(lngPortCh&).szSioDevice   ' ポートハンドル
    
    ' 通信エラーのリセット
    dwRet& = SioReset(dwDevice&, SIO_RESET_COMM)
    If dwRet& <> SIODLL_NORMAL Then
        ApiSioReset& = Err.LastDllError
        Exit Function
    End If

    ' 通信バッファのリセット
    dwRet& = SioReset(dwDevice&, SIO_RESET_RBUFF)
    If dwRet& <> SIODLL_NORMAL Then
        ApiSioReset& = Err.LastDllError
        Exit Function
    End If

    If Err.Number <> 0& Then
        ApiSioReset& = APISIO_ERROR
    Else
        ApiSioReset& = APISIO_NORMAL
    End If
End Function

'
'   受信バッファのクリアー
'
'   引数：      チャネル番号
'
Public Sub ApiSioRecvBufferClear(lngPortCh As Long)
    Dim lngResult   As Long
    Dim strBuff     As String
    '
    lngResult& = ApiSioRead(lngPortCh&, strBuff$)
    '
End Sub

'
'   チャネルステータスの取得
'
'   引数：      チャネル番号、（チャネルステータス）
'
Public Sub GetApiSioStatus(lngPortCh As Long, typSioStatus As SIO_STATUSTYPE)
    Dim dwRet           As Long
    Dim dwDevice        As Long
    
    Err.Clear: On Local Error Resume Next
    
    dwDevice& = szPortInformation(lngPortCh&).szSioDevice   ' ポートハンドル
  
    ' 通信状態の取得
    dwRet& = SioStatus(dwDevice&, typSioStatus)
End Sub

'
'   チャネルコントロールの再設定
'
'   返り値：    エラーコード
'
'   引数：      チャネル番号、チャネルコントロール
'
Public Function SetApiSioControl(lngPortCh As Long, typSioControl As SIO_CONTROLTYPE) As Long
    Dim dwRet       As Long
    Dim dwDevice    As Long
    
    Err.Clear: On Local Error Resume Next
    
    dwDevice& = szPortInformation(lngPortCh&).szSioDevice   ' ポートハンドル
    
    
    ' 各種状態のコントロール
    dwRet& = SioControl(dwDevice&, typSioControl)
    If dwRet& <> SIODLL_NORMAL Then
        SetApiSioControl& = Err.LastDllError
        Exit Function
    End If

    szPortInformation(lngPortCh&).szSioControl = typSioControl
    If Err.Number <> 0& Then
        SetApiSioControl& = APISIO_ERROR
    Else
        SetApiSioControl& = APISIO_NORMAL
    End If
End Function

'
'   チャネルコントロールの現在情報取得
'
'   引数：      チャネル番号、(チャネルコントロール)
'
Public Sub GetApiSioControl(lngPortCh As Long, typSioControl As SIO_CONTROLTYPE)
    
    Err.Clear: On Local Error Resume Next
    
    typSioControl = szPortInformation(lngPortCh&).szSioControl
End Sub

