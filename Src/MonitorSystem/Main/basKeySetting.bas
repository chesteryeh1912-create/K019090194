Attribute VB_Name = "basKeySetting"
'============================================================================
'
'       ウェハー剥離装置
'
'           [ basKeySetting ]
'
'           キー設定モジュール
'
'----------------------------------------------------------------------------
'
'                           First-Revision  2008/12/01
'
'============================================================================
Option Explicit

' KeyBoard / Ten キーコントロール定数
Public Enum EnumSetting
    INPUTFLAG_LBL = 0                               ' ラベルコントロール
    INPUTFLAG_TXT = 1                               ' テキストコントロール
    INPUTFLAG_TXT2 = 2                              ' テキストコントロール(Type2)
End Enum

'-----------------------------------------------------------------------
' 機能      : キーボード入力
'
' 返り値    :
'
' 引き数    : ARG1 - 入力対象コントロール
'             ARG2 - 対象オブジェクトフラグ
'             ARG3 - 入力最大レングス
'             ARG4 - (Optional) TRUE:入力項目マスク / FALSE
'             ARG5 - (Optional) TRUE:PPID / FALSE:
'             ARG6 - (Optional) モードレスフラグ ( TRUE:モードレス / FALSE:モーダル )
'
' 機能説明  :
'
' 備考      :
'
'-----------------------------------------------------------------------
Public Sub InPutKeyBoard(ctrObj As Control, iSetting As EnumSetting, _
                            IMax As Integer, Optional bSecurity As Boolean = False, _
                                    Optional bPPIDFlg As Boolean = False, _
                                    Optional bModeless As Boolean = False, _
                                    Optional oForm As Form = Nothing)


    With dlgKeyBoard
        Set .mKeyBoardCntl = ctrObj         ' 入力対象オブジェクト 設定
        .mKeyBoardFlag = iSetting           ' 対象オブジェクトフラグ
        .mKeyBoardMaxLen% = IMax%           ' 入力最大レングス
        .mSecurity = bSecurity              ' 入力マスク判定フラグ　設定
        .mPPIDFlg = bPPIDFlg                ' PPID 入力判定フラグ　設定

        If oForm Is Nothing Then
            If bModeless = False Then
                .Show vbModal               ' モーダルフォーム( デフォルト )
            Else
                .Show vbModeless            ' モードレスフォーム
            End If
        Else
            If bModeless = False Then
                .Show vbModal, oForm        ' モーダルフォーム( デフォルト )
            Else
                .Show vbModeless, oForm     ' モードレスフォーム
            End If
        End If
    End With

End Sub

'-----------------------------------------------------------------------
' 機能      : 入力制御処理
'
' 返り値    :
'
' 引き数    : ARG1 - KeyAscii
'             ARG2 - 0: 小数点不可 , 0以外: 小数点可
'
' 機能説明  : テキストボックスの入力制御処理
'
' 備考      : 数字と制御キー以外を無効にする処理
'
'-----------------------------------------------------------------------
Public Function CheckTxtNum(KeyAscii As Integer, _
                             Optional iFlg As Integer = 0) As Integer

    CheckTxtNum% = KeyAscii%

    ' 小数点不可の場合以下の処理を行う
    If iFlg% = 0 Then

        ' 数字と制御キー以外無効
        If (KeyAscii% < 0 Or KeyAscii% > 31) And _
           (Chr(KeyAscii%) < "0" Or Chr(KeyAscii%) > "9") Then
            CheckTxtNum% = 0
        End If


    ' 小数点可の場合以下の処理を行う
    Else

        ' 数字と小数点と制御キー以外無効
        If (KeyAscii% < 0 Or KeyAscii% > 31) And _
           (Chr(KeyAscii%) < "0" Or Chr(KeyAscii%) > "9") And _
           (Chr(KeyAscii%) <> ".") Then
           CheckTxtNum% = 0
        End If

    End If

End Function

'-----------------------------------------------------------------------
' 機能      : フォームがロードされているか調べる
'
' 返り値    : TRUE/FALSE
'
' 引き数    : ARG1 - (i)oForm           調べたいフォーム
'
' 機能説明  : フォーム上のボタンを有効/無効にするときに使用
'
' 備考      : メイン/リスト画面共用
'
'-----------------------------------------------------------------------
Public Function IsLoadForm(oForm As Form) As Integer

    Dim i               As Integer
    Dim oLoadForm       As Form

    IsLoadForm = False

    For i% = 0 To Forms.Count - 1

        Set oLoadForm = Forms(i%)

        If oLoadForm Is oForm Then
            IsLoadForm = True
            Exit For
        End If

    Next i%
End Function

'-----------------------------------------------------------------------
' 機能      : フォーム中央下移動処理関数
'
' 返り値    :
'
' 引き数    : ARG1 - フォームオブジェクト
'
' 機能説明  : フォームを画面の中央下に設定します
'
' 備考      :
'
'-----------------------------------------------------------------------
Public Sub FormCenteringDown(frmFrom As Form)

On Error GoTo Err_Execute

    'フォームのオブジェクトの設定を行います
    With frmFrom
        .Left = (Screen.Width - .Width) / 2     ' センタリング 水平方向
        .Top = (Screen.Height - .Height)        ' 下 縦方向
    End With

Err_Ret:
    Exit Sub

Err_Execute:
    Resume Err_Ret

End Sub


