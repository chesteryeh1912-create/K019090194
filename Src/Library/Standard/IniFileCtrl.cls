VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "IniFileCtrl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：初期化ﾌｧｲﾙ制御ﾗｲﾌﾞﾗﾘﾓｼﾞｭｰﾙ
' ﾌｧｲﾙ正式名：IniFileCtrl.cls
' ﾌｧｲﾙの説明：初期化ﾌｧｲﾙへの完全ｱｸｾｽを提供するｸﾗｽﾗｲﾌﾞﾗﾘ
'
'                       FirstRev.   2008/03/06 By T.Tometsuka. 設計
'                       Rev 00      2008/03/17 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2009/02/16 By T.Tometsuka. ﾊﾞｰｼﾞｮﾝ整合
'
' ===========================================================================
'
' ===========================================================================
' 【ご注意】
' このｸﾗｽﾗｲﾌﾞﾗﾘを動作させる為には以下のｸﾗｽが同一ﾌﾟﾛｼﾞｪｸﾄに必要です。
'
'   OpalClass       : OptimizeProceduerArreyLib.cls
'   StringListClass : StringList.cls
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

' 利用方法は↓の方に書いてます。

' ---------------------------------------------------------------------------
' 外部提供用 各種宣言
' ---------------------------------------------------------------------------

' 列挙定数
Public Enum E_IniCtrlResult
    icrSuccess = 0                  ' 正常
    
    icrFileFail                     ' 指定ﾌｧｲﾙ無効(無い、読み書きできないﾌｧｲﾙなど)
    icrPathFail                     ' 指定ﾊﾟｽ無効(無い、読み書きできないﾊﾟｽなど)
    icrInvalidFile                  ' 無効な内容のﾌｧｲﾙ(読めたが内容がIniﾌｧｲﾙではない)
    icrInvalidData                  ' 無効な内容のﾃﾞｰﾀ(構築・分解に関する規則ｴﾗｰ)
    
    icrSectionNotExist              ' 指定ｾｸｼｮﾝなし
    icrSectionFail                  ' 無効なｾｸｼｮﾝ名
    icrSectionError                 ' ｾｸｼｮﾝ構造不正
    icrSectionOther                 ' ｾｸｼｮﾝ操作ｴﾗｰ
    
    icrEntryNotExist                ' 指定ｴﾝﾄﾘなし
    icrEntryFail                    ' 無効なｴﾝﾄﾘ名
    icrEntryError                   ' ｴﾝﾄﾘ構造不正
    icrEntryOther                   ' ｴﾝﾄﾘ操作ｴﾗｰ
    
    icrOtherFail                    ' その他の例外
End Enum

' ---------------------------------------------------------------------------
' 内部用 各種宣言
' ---------------------------------------------------------------------------

' 定数
Private Const MDEF_DEVID_CHAR   As String = "="     ' ｴﾝﾄﾘとﾃﾞｰﾀのｾﾊﾟﾚｰﾀ
Private Const MDEF_SEC_CHAR1    As String = "["     ' ｾｸｼｮﾝ区切り文字
Private Const MDEF_SEC_CHAR2    As String = "]"     ' ｾｸｼｮﾝ区切り文字
Private Const MDEF_REM_CHAR     As String = ";"     ' ｺﾒﾝﾄ開始文字の規定値(ﾌﾟﾛﾊﾟﾃｨで変更可)
Private Const MDEF_TIE_CHAR1    As String = """"    ' 括り文字 その１
Private Const MDEF_TIE_CHAR2    As String = "'"     ' 括り文字 その２
                                                    ' 括り文字は意味のある空白を示す場合等に使う
                                                    ' その１と２のどちらでも使えるが、文字列の前方と後方で同じ括り文字を使う事

' ｾｸｼｮﾝﾌﾞﾛｯｸ構造体
Private Type T_SectionUnit
    strName             As String               ' ｾｸｼｮﾝ名
    strComment          As String               ' ｾｸｼｮﾝｺﾒﾝﾄ(ｾｸｼｮﾝ区切り以右の文字は全てｺﾒﾝﾄ側へ加味される)
    intSpc              As Integer              ' ｺﾒﾝﾄまでの空白数
    slcBlock            As StringListClass      ' ｾｸｼｮﾝの内容
End Type

' ﾌｧｲﾙ構造体
Private Type T_FileUnit
    slcHead             As StringListClass      ' ﾍｯﾀﾞｺﾒﾝﾄ
    intSectionCount     As Integer              ' ｾｸｼｮﾝﾌﾞﾛｯｸ数
    typSectionUnit()    As T_SectionUnit        ' ｾｸｼｮﾝﾌﾞﾛｯｸ
End Type

' ﾌﾟﾛﾊﾟﾃｨ変数
Private FmstrPath           As String           ' ﾊﾟｽ(開いたか保存した場合に設定される)
Private FmstrFile           As String           ' ﾌｧｲﾙ(開いたか保存した場合に設定される)
Private FmstrCommentMark    As String           ' ｺﾒﾝﾄ開始文字
Private FmtypBody           As T_FileUnit       ' ﾌｧｲﾙﾃﾞｰﾀ

Private mclsOpal            As New OpalClass    ' 最適化ｸﾗｽ
'
'
' 【利用方法】
'
'
' ①．読み込み
' 　　LoadFromFileﾒｿｯﾄﾞを使います。
' 　　読み込んだﾃﾞｰﾀはClearﾒｿｯﾄﾞを使うまで保持されます。
'
' ②．ﾃﾞｰﾀ取得
' 　　GetEntryが基本的なｴﾝﾄﾘ値の取得ﾒｿｯﾄﾞです。
' 　　他にGetSectionListやGetEntryListなどの列挙取得系のﾒｿｯﾄﾞがあります。
' 　　また、EntCountやSecCountなどの計数系のﾌﾟﾛﾊﾟﾃｨを実装しています。
'
' ③．ﾃﾞｰﾀ設定
' 　　SetEntryがｴﾝﾄﾘ値の設定ﾒｿｯﾄﾞです。
'
' ④．ﾃﾞｰﾀ構造の加工
' 　　AddSectionやAddEntryでｾｸｼｮﾝやｴﾝﾄﾘの追加ができます。
' 　　DelSectionやDelEntryでｾｸｼｮﾝやｴﾝﾄﾘの削除ができます。
' 　　RenameSectionやRenameEntryでｾｸｼｮﾝやｴﾝﾄﾘの名前変更ができます。
'
' ⑤．書込み
' 　　保存が必要な場合、SaveToFileﾒｿｯﾄﾞを使います。
' 　　保存した後もﾃﾞｰﾀはClearﾒｿｯﾄﾞを使うまで保持されます。
'
' 詳細は以下の各ﾌﾟﾛﾊﾟﾃｨとﾒｿｯﾄﾞ一覧から必要な部分を参照してください。
'
'
'
' ===========================================================================
' 【ﾌﾟﾛﾊﾟﾃｨ一覧】
'
' ﾌﾟﾛﾊﾟﾃｨ：CommentMarkChr
'    用途：ｺﾒﾝﾄ開始文字の取得・設定
'    方向：入出力
'
' ﾌﾟﾛﾊﾟﾃｨ：CurrentFile
'    用途：現在有効なﾌｧｲﾙ名の取得
'    方向：出力
'
' ﾌﾟﾛﾊﾟﾃｨ：CurrentPath
'    用途：現在有効なﾊﾟｽ名の取得
'    方向：出力
'
' ﾌﾟﾛﾊﾟﾃｨ：EntCount
' 引   数：String : ｾｸｼｮﾝ名
'    用途：指定ｾｸｼｮﾝ内のｴﾝﾄﾘ数の取得
'    方向：出力
'
' ﾌﾟﾛﾊﾟﾃｨ：SecCount
'    用途：ｾｸｼｮﾝ数の取得
'    方向：出力
' ===========================================================================
'
' 【関数一覧】
'
' 関数名：AddComment
' 機  能：ﾍｯﾀﾞやｾｸｼｮﾝにｺﾒﾝﾄを追加する
' 備　考：ｾｸｼｮﾝ名が空白の場合、ﾍｯﾀﾞを指定したと見なす
'
' 関数名：AddEntry
' 機  能：ｾｸｼｮﾝにｴﾝﾄﾘを追加する
'
' 関数名：AddSection
' 機  能：ｾｸｼｮﾝを追加する
'
' 関数名：Clear
' 機  能：初期化
' 備  考：ﾌｧｲﾙﾃﾞｰﾀを開放する
'
' 関数名：DelEntry
' 機  能：ｾｸｼｮﾝのｴﾝﾄﾘを削除する
'
' 関数名：DelSection
' 機  能：ｾｸｼｮﾝを削除する
'
' 関数名：GetEntryList
' 機  能：ｴﾝﾄﾘﾘｽﾄを取得
'
' 関数名：GetEntry
' 機  能：ｴﾝﾄﾘ値を取得
'
' 関数名：GetSectionList
' 機  能：ｾｸｼｮﾝﾘｽﾄを取得
'
' 関数名：LoadFromFile
' 機  能：ﾌｧｲﾙを開く
'
' 関数名：LoadFromStringList
' 機  能：StringListからﾃﾞｰﾀを分解する
' 備　考：本ﾒｿｯﾄﾞは、StringListにﾌｧｲﾙﾚｺｰﾄﾞを保持した物からIniﾃﾞｰﾀ構造を取得する
'
' 関数名：RenameEntry
' 機  能：ｴﾝﾄﾘ名を変更する
'
' 関数名：RenameSection
' 機  能：ｾｸｼｮﾝ名を変更する
'
' 関数名：SaveToStringList
' 機  能：StringListへﾃﾞｰﾀを構築する
' 備　考：本ﾒｿｯﾄﾞは、StringListへIniﾌｧｲﾙﾚｺｰﾄﾞ内容を構築する
'
' 関数名：SearchEntry
' 機  能：指定ｴﾝﾄﾘが指定ｾｸｼｮﾝ内に存在するか調査する
'
' 関数名：SearchSection
' 機  能：指定ｾｸｼｮﾝが存在するか調査する
'
' 関数名：SaveToFile
' 機  能：ﾌｧｲﾙへ保存する
'
' 関数名：SetEntry
' 機  能：ｴﾝﾄﾘ値を更新
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：AddComment
' 機  能：ﾍｯﾀﾞやｾｸｼｮﾝにｺﾒﾝﾄを追加する
' 引  数：String  : ｾｸｼｮﾝ名(空白時はﾍｯﾀﾞ指定)
'         String  : ｺﾒﾝﾄ
' 戻り値：E_IniCtrlResult : 実行結果
' 備　考：ｾｸｼｮﾝ名が空白の場合、ﾍｯﾀﾞを指定したと見なす
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function AddComment(strSec As String, strVal As String) As E_IniCtrlResult
    Dim intAns  As Integer
    Dim strLine As String
    Dim enmRet  As E_IniCtrlResult
    
    intAns% = -1
    
    strLine$ = MDEF_REM_CHAR$
    If Trim(strVal$) <> vbNullString$ Then
        strLine$ = strLine$ & " " & strVal$
    End If
    
    If Trim(strSec$) <> vbNullString$ Then
        intAns% = SearchSection(strSec$)
        If intAns% < 0 Then
            enmRet = E_IniCtrlResult.icrSectionNotExist
            GoTo ExitFunc
        End If
    End If
    
    If intAns% < 0 Then
        Call FmtypBody.slcHead.Add(strLine$)
    Else
        Call FmtypBody.typSectionUnit(intAns%).slcBlock.Add(strLine$)
    End If
    
    enmRet = E_IniCtrlResult.icrSuccess
    
ExitFunc:
    AddComment = enmRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：AddEntry
' 機  能：ｾｸｼｮﾝにｴﾝﾄﾘを追加する
' 引  数：String  : ｾｸｼｮﾝ名
'         String  : ｴﾝﾄﾘ名
'         String  : ｴﾝﾄﾘ値 (ｵﾌﾟｼｮﾝ引数)
'         Boolean : ｺﾒﾝﾄON/OFF (ｵﾌﾟｼｮﾝ引数、規定値はOFF)
'         Integer : ｺﾒﾝﾄまでのｲﾝﾃﾞﾝﾄ数 (ｵﾌﾟｼｮﾝ引数、規定値は8)
'         String  : ｺﾒﾝﾄ (ｵﾌﾟｼｮﾝ引数、規定値は"")
' 戻り値：E_IniCtrlResult : 実行結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function AddEntry(strSec As String, strEnt As String, _
                         Optional strVal As String = "", _
                         Optional blnCommentSw As Boolean = False, _
                         Optional intSpc As Integer = 8, _
                         Optional strComment As String = "") As E_IniCtrlResult
    Dim intAns1 As Integer
    Dim intAns2 As Integer
    Dim intTie1 As Integer
    Dim intTie2 As Integer
    Dim strKey  As String
    Dim strData As String
    Dim enmRet  As E_IniCtrlResult
    
    intAns1% = SearchSection(strSec$)
    If intAns1% < 0 Then
        enmRet = E_IniCtrlResult.icrSectionNotExist
        GoTo ExitFunc   ' 指定ｾｸｼｮﾝなし
    End If
    
    If Trim(strEnt$) = vbNullString$ Then
        enmRet = E_IniCtrlResult.icrEntryFail
        GoTo ExitFunc   ' ｴﾝﾄﾘ不正文字
    End If
    
    If 0 < InStr(1, strEnt$, " ", vbTextCompare) Or _
       0 < InStr(1, strEnt$, MDEF_DEVID_CHAR$, vbTextCompare) Or _
       0 < InStr(1, strEnt$, FmstrCommentMark$, vbTextCompare) Or _
       0 < InStr(1, strEnt$, MDEF_TIE_CHAR1$, vbTextCompare) Or _
       0 < InStr(1, strEnt$, MDEF_TIE_CHAR2$, vbTextCompare) Or _
       0 < InStr(1, strEnt$, MDEF_SEC_CHAR1$, vbTextCompare) Or _
       0 < InStr(1, strEnt$, MDEF_SEC_CHAR2$, vbTextCompare) Then
        enmRet = E_IniCtrlResult.icrEntryFail
        GoTo ExitFunc   ' ｴﾝﾄﾘ不正文字
    End If
    
    intAns2% = SearchEntry(strSec$, strEnt$)
    If 0 <= intAns2% Then
        enmRet = E_IniCtrlResult.icrEntryFail
        GoTo ExitFunc   ' 追加ｴﾝﾄﾘ指定の重複
    End If
    
    If InStr(1, strVal$, " ", vbTextCompare) < 1 Then
        ' 空白なし
        strData$ = strVal$
    Else
        intTie1% = InStr(1, strVal$, MDEF_TIE_CHAR1$, vbTextCompare)
        intTie2% = InStr(1, strVal$, MDEF_TIE_CHAR2$, vbTextCompare)
        
        If 0 < intTie1% And 0 < intTie2% Then
            ' 括り文字の乱用
            enmRet = E_IniCtrlResult.icrEntryOther
            GoTo ExitFunc
        Else
            ' 括り文字を適用可能
            If intTie1% < 1 Then
                strData$ = MDEF_TIE_CHAR1$ & strVal$ & MDEF_TIE_CHAR1$
            Else
                strData$ = MDEF_TIE_CHAR2$ & strVal$ & MDEF_TIE_CHAR2$
            End If
        End If
    End If
            
    strKey$ = Trim(strEnt$) & " " & MDEF_DEVID_CHAR$ & " " & strData$
    If blnCommentSw Then
        If intSpc% < 0 Then
            intSpc% = 0
        End If
        strKey$ = strKey$ & Space(intSpc%) & FmstrCommentMark$ & " " & strComment$
    End If
    
    Call FmtypBody.typSectionUnit(intAns1%).slcBlock.Add(strKey$)
    
    enmRet = E_IniCtrlResult.icrSuccess
    
ExitFunc:
    AddEntry = enmRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：AddSection
' 機  能：ｾｸｼｮﾝを追加する
' 引  数：String  : ｾｸｼｮﾝ名
'         Boolean : ｺﾒﾝﾄON/OFF (ｵﾌﾟｼｮﾝ引数、規定値はOFF)
'         Integer : ｺﾒﾝﾄまでのｲﾝﾃﾞﾝﾄ数 (ｵﾌﾟｼｮﾝ引数、規定値は8)
'         String  : ｺﾒﾝﾄ (ｵﾌﾟｼｮﾝ引数、規定値は"")
' 戻り値：E_IniCtrlResult : 実行結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function AddSection(strKey As String, _
                           Optional blnCommentSw As Boolean = False, _
                           Optional intSpc As Integer = 8, _
                           Optional strComment As String = "") As E_IniCtrlResult
    Dim intAns  As Integer
    Dim strVal  As String
    Dim enmRet  As E_IniCtrlResult
    
    strVal$ = Trim(strKey$)
    
    If strVal$ = vbNullString$ Then
        enmRet = E_IniCtrlResult.icrSectionFail
        GoTo ExitFunc   ' ｾｸｼｮﾝ指定不正
    End If
    
    If 0 < InStr(1, strVal$, " ", vbTextCompare) Or _
       0 < InStr(1, strVal$, MDEF_DEVID_CHAR$, vbTextCompare) Or _
       0 < InStr(1, strVal$, FmstrCommentMark$, vbTextCompare) Or _
       0 < InStr(1, strVal$, MDEF_TIE_CHAR1$, vbTextCompare) Or _
       0 < InStr(1, strVal$, MDEF_TIE_CHAR2$, vbTextCompare) Or _
       0 < InStr(1, strVal$, MDEF_SEC_CHAR1$, vbTextCompare) Or _
       0 < InStr(1, strVal$, MDEF_SEC_CHAR2$, vbTextCompare) Then
        enmRet = E_IniCtrlResult.icrSectionFail
        GoTo ExitFunc   ' ｾｸｼｮﾝ指定不正
    End If
    
    intAns% = SearchSection(strVal$)
    If 0 <= intAns% Then
        enmRet = E_IniCtrlResult.icrSectionFail
        GoTo ExitFunc   ' ｾｸｼｮﾝ重複不正
    End If
    
    With FmtypBody
    
        ReDim Preserve .typSectionUnit(0 To .intSectionCount%)
        
        With .typSectionUnit(.intSectionCount%)
        
            .strName$ = strVal$
            .strComment$ = strComment$
            Set .slcBlock = New StringListClass
            
            If blnCommentSw Then
                .intSpc% = intSpc%
            Else
                .intSpc% = -1
            End If
            
        End With
        
        .intSectionCount% = .intSectionCount% + 1
        
    End With
    
    enmRet = E_IniCtrlResult.icrSuccess
    
ExitFunc:
    AddSection = enmRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：Clear
' 機  能：初期化
' 引  数：なし
' 戻り値：なし
' 備  考：ﾌｧｲﾙﾃﾞｰﾀを開放する
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Sub Clear()
    Dim intLp   As Integer
    
    With FmtypBody
    
        Call .slcHead.Clear
        
        intLp% = 0
        Do While (intLp% < .intSectionCount%)
            With .typSectionUnit(intLp%)
                Set .slcBlock = Nothing
            End With
            intLp% = intLp% + 1
        Loop
        
        Erase .typSectionUnit
        .intSectionCount% = 0
        
    End With
    
    FmstrPath$ = vbNullString$
    FmstrFile$ = vbNullString$
    
End Sub

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：CommentMarkChr
' 入   力：ｺﾒﾝﾄ記号
' ===========================================================================
Public Property Let CommentMarkChr(strCh As String)

    If strCh$ = vbNullString$ Then
        ' ﾇﾙ指定の場合、規定値に戻す
        FmstrCommentMark$ = MDEF_REM_CHAR$
        Exit Property
    End If
    
    If 1 < Len(strCh$) Then
        Exit Property   ' 長さ不正
    End If
    
    If 0 < mclsOpal.ExistControlCode(strCh$) Then
        Exit Property   ' 制御ｺｰﾄﾞである
    End If
    
    If strCh$ = MDEF_DEVID_CHAR$ Or strCh$ = MDEF_TIE_CHAR1$ Or strCh$ = MDEF_TIE_CHAR2$ Then
        Exit Property   ' 内部的に不許可
    End If
    
    If strCh$ = " " Then
        Exit Property   ' 基本的にむり
    End If
    
    FmstrCommentMark = strCh$    ' OK
        
End Property

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：CommentMarkChr
' 出   力：ｺﾒﾝﾄ記号
' ===========================================================================
Public Property Get CommentMarkChr() As String

    CommentMarkChr$ = FmstrCommentMark$
    
End Property
' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：CurrentFile
' 出   力：現在有効なﾌｧｲﾙ名
' ===========================================================================
Public Property Get CurrentFile() As String

    CurrentFile$ = FmstrFile$
    
End Property
' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：CurrentPath
' 出   力：現在有効なﾊﾟｽ名
' ===========================================================================
Public Property Get CurrentPath() As String

    CurrentPath$ = FmstrPath$
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：DelEntry
' 機  能：ｾｸｼｮﾝのｴﾝﾄﾘを削除する
' 引  数：String : ｾｸｼｮﾝ名
'         String : ｴﾝﾄﾘ名
' 戻り値：E_IniCtrlResult : 実行結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DelEntry(strSec As String, strEnt As String) As E_IniCtrlResult
    Dim intAns1 As Integer
    Dim intAns2 As Integer
    Dim enmRet  As E_IniCtrlResult
    
    intAns1% = SearchSection(strSec$)
    If intAns1% < 0 Then
        enmRet = E_IniCtrlResult.icrSectionNotExist
        GoTo ExitFunc   ' 指定ｾｸｼｮﾝなし
    End If
    
    intAns2% = SearchEntry(strSec$, strEnt$)
    If intAns2% < 0 Then
        enmRet = E_IniCtrlResult.icrEntryNotExist
        GoTo ExitFunc   ' 指定ｴﾝﾄﾘなし
    End If
    
    Call FmtypBody.typSectionUnit(intAns1%).slcBlock.Delete(intAns2%)
    
    enmRet = E_IniCtrlResult.icrSuccess
    
ExitFunc:
    DelEntry = enmRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：DelSection
' 機  能：ｾｸｼｮﾝを削除する
' 引  数：String : ｾｸｼｮﾝ名
' 戻り値：E_IniCtrlResult : 実行結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function DelSection(strSec As String) As E_IniCtrlResult
    Dim intAns  As Integer
    Dim intLp   As Integer
    Dim enmRet  As E_IniCtrlResult
    
    intAns% = SearchSection(strSec$)
    If intAns% < 0 Then
        enmRet = E_IniCtrlResult.icrSectionNotExist
        GoTo ExitFunc   ' 指定ｾｸｼｮﾝなし
    End If
    
    With FmtypBody
    
        intLp% = intAns%
        Do While (intLp% < (.intSectionCount% - 1))
            
            With .typSectionUnit(intLp%)
                .strName$ = FmtypBody.typSectionUnit(intLp% + 1).strName$
                .strComment$ = FmtypBody.typSectionUnit(intLp% + 1).strComment$
                .intSpc% = FmtypBody.typSectionUnit(intLp% + 1).intSpc%
                Call .slcBlock.CopyFrom(FmtypBody.typSectionUnit(intLp% + 1).slcBlock)
            End With
            
            intLp% = intLp% + 1
        Loop
                
        .intSectionCount% = .intSectionCount% - 1
        
        Set .typSectionUnit(.intSectionCount%).slcBlock = Nothing
        
        If 0 < .intSectionCount% Then
            ReDim Preserve .typSectionUnit(0 To (.intSectionCount% - 1))
        Else
            Erase .typSectionUnit
        End If
        
    End With
    
    enmRet = E_IniCtrlResult.icrSuccess
    
ExitFunc:
    DelSection = enmRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：EntCount
' 引   数：String : ｾｸｼｮﾝ名
' 出   力：ｴﾝﾄﾘ数
' ===========================================================================
Public Property Get EntCount(strSec As String) As Integer
    Dim intPos  As Integer
    
    intPos% = SearchSection(strSec$)
    If intPos% < 0 Then
        EntCount% = -1
    Else
        EntCount% = FmtypBody.typSectionUnit(intPos%).slcBlock.Count
    End If
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetEntryList
' 機  能：ｴﾝﾄﾘﾘｽﾄを取得
' 引  数：String          : ｾｸｼｮﾝ名
'         StringListClass : ﾘｽﾄ
' 戻り値：E_IniCtrlResult : 実行結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetEntryList(strSec As String, pList As StringListClass) As E_IniCtrlResult
    Dim intLp   As Integer
    Dim intAns  As Integer
    Dim strLine As String
    Dim strKey  As String
    Dim strVal  As String
    Dim enmRet  As E_IniCtrlResult
    
    If (pList Is Nothing) Then
        enmRet = E_IniCtrlResult.icrOtherFail
        GoTo ExitFunc
    End If
    
    intAns% = SearchSection(strSec$)
    If intAns% < 0 Then
        enmRet = E_IniCtrlResult.icrSectionNotExist
        GoTo ExitFunc
    End If
    
    With FmtypBody.typSectionUnit(intAns%)
    
        Call pList.Clear
        
        intLp% = 0
        Do While (intLp% < .slcBlock.Count)
            strLine$ = Trim(.slcBlock.Strings(intLp%))
            If strLine$ <> vbNullString$ And _
               (InStr(1, strLine$, MDEF_REM_CHAR$, vbTextCompare) = 0 Or 1 < InStr(1, strLine$, MDEF_REM_CHAR$, vbTextCompare)) Then
                If mclsOpal.StringDevider(.slcBlock.Strings(intLp%), Asc(MDEF_DEVID_CHAR$), strKey$, strVal$) Then
                    If Trim(strKey$) <> vbNullString$ Then
                        Call pList.Add(Trim(strKey$))
                    End If
                End If
            End If
            intLp% = intLp% + 1
        Loop
        
    End With
    
    enmRet = E_IniCtrlResult.icrSuccess
    
ExitFunc:
    GetEntryList = enmRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetEntry
' 機  能：ｴﾝﾄﾘ値を取得
' 引  数：String : ｾｸｼｮﾝ名
'         String : ｴﾝﾄﾘ
'         String : ｴﾝﾄﾘ値格納文字列
' 戻り値：E_IniCtrlResult : 実行結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetEntry(strSec As String, strEnt As String, strRet As String) As E_IniCtrlResult
    Dim blnAns  As Boolean
    Dim intAns1 As Integer
    Dim intAns2 As Integer
    Dim intTie1 As Integer
    Dim intTie2 As Integer
    Dim strKey  As String
    Dim strVal  As String
    Dim strRem  As String
    Dim enmRet  As E_IniCtrlResult
    
    intAns1% = SearchSection(strSec$)
    If intAns1% < 0 Then
        enmRet = E_IniCtrlResult.icrSectionNotExist
        GoTo ExitFunc   ' ｾｸｼｮﾝなし
    End If
    
    intAns2% = SearchEntry(strSec$, strEnt$)
    If intAns2% < 0 Then
        enmRet = E_IniCtrlResult.icrEntryNotExist
        GoTo ExitFunc   ' ｴﾝﾄﾘなし
    End If
    
    With FmtypBody.typSectionUnit(intAns1%)
    
        If Not mclsOpal.StringDevider(.slcBlock.Strings(intAns2%), Asc(MDEF_DEVID_CHAR$), strKey$, strVal$) Then
            enmRet = E_IniCtrlResult.icrOtherFail
            GoTo ExitFunc   ' 分解できないｴﾝﾄﾘ？（通常、起きない）
        End If
            
        If UCase(Trim(strKey$)) <> UCase(Trim(strEnt$)) Then
            enmRet = E_IniCtrlResult.icrEntryNotExist
            GoTo ExitFunc   ' ｴﾝﾄﾘなし
        End If
        
        strKey$ = strVal$
        intTie1% = InStr(1, strKey$, MDEF_TIE_CHAR1$, vbTextCompare)
        intTie2% = InStr(1, strKey$, MDEF_TIE_CHAR2$, vbTextCompare)
        
        If intTie1% < 1 Then
            blnAns = mclsOpal.StringDevider(strKey$, Asc(FmstrCommentMark$), strVal$, strRem$, MDEF_TIE_CHAR2$)
        ElseIf intTie2% < 1 Then
            blnAns = mclsOpal.StringDevider(strKey$, Asc(FmstrCommentMark$), strVal$, strRem$, MDEF_TIE_CHAR1$)
        Else
            If intTie1% < intTie2% Then
                blnAns = mclsOpal.StringDevider(strKey$, Asc(FmstrCommentMark$), strVal$, strRem$, MDEF_TIE_CHAR1$)
            Else
                blnAns = mclsOpal.StringDevider(strKey$, Asc(FmstrCommentMark$), strVal$, strRem$, MDEF_TIE_CHAR2$)
            End If
        End If
        
        If Not blnAns Then
            enmRet = E_IniCtrlResult.icrOtherFail
            GoTo ExitFunc   ' 分解できないｴﾝﾄﾘ？（通常、起きない）
        End If
        
        strVal$ = Trim(strVal$)
        If 2 <= Len(strVal$) Then
            If Left(strVal$, 1) = Right(strVal$, 1) And (Left(strVal$, 1) = MDEF_TIE_CHAR1$ Or Left(strVal$, 1) = MDEF_TIE_CHAR2$) Then
                strVal$ = Mid(strVal$, 2, Len(strVal$) - 2)
            End If
        End If

        strRet$ = strVal$
        
    End With
    
    enmRet = E_IniCtrlResult.icrSuccess
    
ExitFunc:
    GetEntry = enmRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：GetSectionList
' 機  能：ｾｸｼｮﾝﾘｽﾄを取得
' 引  数：StringListClass : ﾘｽﾄ
' 戻り値：E_IniCtrlResult : 実行結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function GetSectionList(pList As StringListClass) As E_IniCtrlResult
    Dim intLp   As Integer
    Dim enmRet  As E_IniCtrlResult
    
    If (pList Is Nothing) Then
        enmRet = E_IniCtrlResult.icrOtherFail
        GoTo ExitFunc
    End If
    
    Call pList.Clear
    
    intLp% = 0
    Do While (intLp% < FmtypBody.intSectionCount%)
        Call pList.Add(FmtypBody.typSectionUnit(intLp%).strName$)
        intLp% = intLp% + 1
    Loop
    
    enmRet = E_IniCtrlResult.icrSuccess
    
ExitFunc:
    GetSectionList = enmRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LoadFromFile
' 機  能：ﾌｧｲﾙを開く
' 引  数：String : ﾌｧｲﾙのﾌﾙﾊﾟｽ
' 戻り値：E_IniCtrlResult : 実行結果
' 備  考：指定Iniﾌｧｲﾙをﾛｰﾄﾞする
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LoadFromFile(strFileName As String) As E_IniCtrlResult
    Dim sPath   As String
    Dim sFile   As String
    Dim enmAns  As E_IniCtrlResult
    Dim enmRet  As E_IniCtrlResult
    Dim pFile   As New StringListClass
    
    If Not mclsOpal.ExistFile(strFileName$) Then
        enmRet = E_IniCtrlResult.icrFileFail
        GoTo ExitFunc   ' ﾌｧｲﾙなし
    End If
    
    If Not mclsOpal.ExtractFilePath(strFileName$, sPath$, sFile$) Then
        enmRet = E_IniCtrlResult.icrPathFail
        GoTo ExitFunc   ' ﾊﾟｽ分解失敗
    End If
    
    If Trim(sFile$) = vbNullString$ Then
        enmRet = E_IniCtrlResult.icrFileFail
        GoTo ExitFunc   ' 分解結果のﾌｧｲﾙ名無効
    End If
    
    If Not pFile.LoadFromFile(strFileName$, True) Then
        enmRet = E_IniCtrlResult.icrOtherFail
        GoTo ExitFunc   ' ﾛｰﾄﾞ時の内部例外(ﾒﾓﾘ不足やﾌｧｲﾙｱｸｾｽ失敗など、正常時は発生しない)
    End If
    
    If pFile.Count& < 1& Then
        enmRet = E_IniCtrlResult.icrInvalidFile
        GoTo ExitFunc   ' ﾌｧｲﾙ内容不正(空のﾌｧｲﾙ)
    End If
    
    enmAns = LoadFromStringList(pFile)
    If enmAns <> E_IniCtrlResult.icrSuccess Then
        enmRet = E_IniCtrlResult.icrInvalidFile
        GoTo ExitFunc   ' ﾌｧｲﾙ内容不正(ﾌｧｲﾙ破損や文法の矛盾など)
    End If
        
    FmstrPath$ = sPath$
    FmstrFile$ = sFile$
    
    enmRet = E_IniCtrlResult.icrSuccess
    
ExitFunc:
    LoadFromFile = enmRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：LoadFromStringList
' 機  能：StringListからﾃﾞｰﾀを分解する
' 引  数：StringList : ﾃﾞｰﾀ
' 戻り値：E_IniCtrlResult : 結果
' 備　考：本ﾒｿｯﾄﾞは、StringListにﾌｧｲﾙﾚｺｰﾄﾞを保持した物からIniﾃﾞｰﾀ構造を取得する
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function LoadFromStringList(pFile As StringListClass) As E_IniCtrlResult
    Dim blnAns  As Boolean
    Dim intVal  As Integer
    Dim intPos  As Integer
    Dim intTie1 As Integer
    Dim intTie2 As Integer
    Dim strLine As String
    Dim strKey  As String
    Dim strVal  As String
    Dim strLT   As String
    Dim strRT   As String
    Dim enmRet  As E_IniCtrlResult
    
    If (pFile Is Nothing) Then
        enmRet = E_IniCtrlResult.icrOtherFail
        GoTo ExitFunc   ' 引数不正
    End If
        
    Call Me.Clear
    
    Call pFile.SetTrim
    
    Do While (0& < pFile.Count&)
        
        strLine$ = pFile.Strings$(0&)
        
        If (strLine Like ("[" & MDEF_SEC_CHAR1$ & "]*[" & MDEF_SEC_CHAR2$ & "]*")) Then
            ' ｾｸｼｮﾝの始まり
            
            strVal$ = Left(strLine$, InStr(1, strLine$, MDEF_SEC_CHAR2$, vbTextCompare))
            If Not (strVal$ Like ("[" & MDEF_SEC_CHAR1$ & "]*[" & MDEF_SEC_CHAR2$ & "]")) Then
                enmRet = E_IniCtrlResult.icrSectionError    ' ｾｸｼｮﾝでないｾｸｼｮﾝ風の記述あり
                GoTo ExitFunc
            End If
            
            strKey$ = Mid(strVal$, 2, Len(strVal$) - 2)
            
            intVal% = InStr((Len(strKey$) + 2) + 1, strLine$, FmstrCommentMark$, vbTextCompare)
            If intVal% < 1 Then
                If Len(Trim(strLine$)) <> (Len(strKey$) + 2) Then
                    enmRet = E_IniCtrlResult.icrSectionFail     ' 不正なｾｸｼｮﾝ記述 "[aaa] x" のような
                    GoTo ExitFunc
                End If
                If Me.AddSection(strKey$) <> E_IniCtrlResult.icrSuccess Then
                    enmRet = E_IniCtrlResult.icrSectionOther    ' ｾｸｼｮﾝ(ｺﾒﾝﾄなし)追加失敗
                    GoTo ExitFunc
                End If
            Else
                strVal$ = Mid(strLine$, (intVal% + Len(FmstrCommentMark$)))
                intPos% = (intVal% - 1) - (Len(strKey$) + 2)
                If intPos% < 1 Then
                    intPos% = 0
                End If

                If Trim(Mid(strLine$, (Len(strKey$) + 2) + 1, intPos%)) <> vbNullString$ Then
                    enmRet = E_IniCtrlResult.icrSectionFail     ' 不正なｾｸｼｮﾝ記述 "[aaa] x ;" のような
                    GoTo ExitFunc
                End If

                If Me.AddSection(strKey$, True, intPos%, strVal$) <> E_IniCtrlResult.icrSuccess Then
                    enmRet = E_IniCtrlResult.icrSectionOther    ' ｾｸｼｮﾝ(ｺﾒﾝﾄあり)追加失敗
                    GoTo ExitFunc
                End If
            End If
            
        Else
            If FmtypBody.intSectionCount% < 1 Then
            
                ' ﾍｯﾀﾞ部の処理
                
                If strLine$ = vbNullString$ Then
                    ' 改行のみの行はｺﾒﾝﾄ扱い
                    Call FmtypBody.slcHead.Add(strLine$)
                
                Else
                    If Left(strLine$, Len(FmstrCommentMark$)) = FmstrCommentMark$ Then
                        ' ｺﾒﾝﾄ文字で始まる行はｺﾒﾝﾄ扱い
                        Call FmtypBody.slcHead.Add(strLine$)
                    Else
                        enmRet = E_IniCtrlResult.icrInvalidData     ' ﾍｯﾀﾞ部にｺﾒﾝﾄでもｾｸｼｮﾝでもない物が登場
                        GoTo ExitFunc
                    End If
                End If
        
            Else
                ' ｾｸｼｮﾝ部の処理
                If strLine$ = vbNullString$ Then
                    ' 改行のみの行はｾｸｼｮﾝに付帯するｺﾒﾝﾄ行の扱い
                    Call FmtypBody.typSectionUnit(FmtypBody.intSectionCount% - 1).slcBlock.Add(strLine$)
                
                Else
                    If Left(strLine$, Len(FmstrCommentMark$)) = FmstrCommentMark$ Then
                        ' ｺﾒﾝﾄ文字で始まる行はｺﾒﾝﾄ扱い
                        Call FmtypBody.typSectionUnit(FmtypBody.intSectionCount% - 1).slcBlock.Add(strLine$)
                        
                    Else
                        ' ｴﾝﾄﾘと値とｺﾒﾝﾄ
                        blnAns = mclsOpal.StringDevider(strLine$, Asc(MDEF_DEVID_CHAR$), strKey$, strRT$)
                        If Not blnAns Then
                            enmRet = E_IniCtrlResult.icrEntryError      ' ｴﾝﾄﾘでないｴﾝﾄﾘ風の記述あり
                            GoTo ExitFunc
                        End If
                        
                        strKey$ = Trim(strKey$)
                        
                        If strKey$ = vbNullString$ Then
                            enmRet = E_IniCtrlResult.icrEntryFail
                            GoTo ExitFunc   ' ｴﾝﾄﾘ不正文字
                        End If
                        
                        If 0 < InStr(1, strKey$, " ", vbTextCompare) Or _
                           0 < InStr(1, strKey$, MDEF_DEVID_CHAR$, vbTextCompare) Or _
                           0 < InStr(1, strKey$, FmstrCommentMark$, vbTextCompare) Or _
                           0 < InStr(1, strKey$, MDEF_TIE_CHAR1$, vbTextCompare) Or _
                           0 < InStr(1, strKey$, MDEF_TIE_CHAR2$, vbTextCompare) Or _
                           0 < InStr(1, strKey$, MDEF_SEC_CHAR1$, vbTextCompare) Or _
                           0 < InStr(1, strKey$, MDEF_SEC_CHAR2$, vbTextCompare) Then
                            enmRet = E_IniCtrlResult.icrEntryFail       ' 不正なｴﾝﾄﾘ文字
                            GoTo ExitFunc
                        End If
                        
                        strVal$ = FmtypBody.typSectionUnit(FmtypBody.intSectionCount% - 1).strName$
                        intPos% = SearchEntry(strVal$, strKey$)
                        If 0 <= intPos% Then
                            enmRet = E_IniCtrlResult.icrEntryOther      ' ｴﾝﾄﾘ追加失敗(重複)
                            GoTo ExitFunc
                        End If
                        
                        strVal$ = strRT$
                        intTie1% = InStr(1, strVal$, MDEF_TIE_CHAR1$, vbTextCompare)
                        intTie2% = InStr(1, strVal$, MDEF_TIE_CHAR2$, vbTextCompare)
                        If intTie1% < 1 Then
                            blnAns = mclsOpal.StringDevider(strVal$, Asc(FmstrCommentMark$), strLT$, strRT$, MDEF_TIE_CHAR2$)
                        ElseIf intTie2% < 1 Then
                            blnAns = mclsOpal.StringDevider(strVal$, Asc(FmstrCommentMark$), strLT$, strRT$, MDEF_TIE_CHAR1$)
                        Else
                            If intTie1% < intTie2% Then
                                blnAns = mclsOpal.StringDevider(strVal$, Asc(FmstrCommentMark$), strLT$, strRT$, MDEF_TIE_CHAR1$)
                            Else
                                blnAns = mclsOpal.StringDevider(strVal$, Asc(FmstrCommentMark$), strLT$, strRT$, MDEF_TIE_CHAR2$)
                            End If
                        End If
                        If Not blnAns Then
                            enmRet = E_IniCtrlResult.icrEntryOther      ' ｴﾝﾄﾘ追加失敗(不正な値)
                            GoTo ExitFunc
                        End If
                        
                        Call FmtypBody.typSectionUnit(FmtypBody.intSectionCount% - 1).slcBlock.Add(strLine$)
                        
                    End If
                End If
            End If
        End If
        
        Call pFile.Delete(0)
    Loop
    
    enmRet = E_IniCtrlResult.icrSuccess
    
ExitFunc:
    LoadFromStringList = enmRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RenameEntry
' 機  能：ｴﾝﾄﾘ名を変更する
' 引  数：String : ｾｸｼｮﾝ
'         String : 変更対象ｴﾝﾄﾘ名
'         String : 新ｴﾝﾄﾘ名
' 戻り値：E_IniCtrlResult : 結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RenameEntry(strSec As String, strEnt As String, strEntNew As String) As E_IniCtrlResult
    Dim blnAns  As Boolean
    Dim intAns1 As Integer
    Dim intAns2 As Integer
    Dim strKey  As String
    Dim strVal  As String
    Dim strData As String
    Dim enmRet  As E_IniCtrlResult
    
    intAns1% = SearchSection(strSec$)
    If intAns1% < 0 Then
        enmRet = E_IniCtrlResult.icrSectionNotExist
        GoTo ExitFunc   ' ｾｸｼｮﾝなし
    End If
    
    strVal$ = Trim(strEntNew$)
    If 0 < InStr(1, strVal$, " ", vbTextCompare) Or _
       0 < InStr(1, strVal$, MDEF_DEVID_CHAR$, vbTextCompare) Or _
       0 < InStr(1, strVal$, FmstrCommentMark$, vbTextCompare) Or _
       0 < InStr(1, strVal$, MDEF_TIE_CHAR1$, vbTextCompare) Or _
       0 < InStr(1, strVal$, MDEF_TIE_CHAR2$, vbTextCompare) Or _
       0 < InStr(1, strVal$, MDEF_SEC_CHAR1$, vbTextCompare) Or _
       0 < InStr(1, strVal$, MDEF_SEC_CHAR2$, vbTextCompare) Then
        enmRet = E_IniCtrlResult.icrEntryFail
        GoTo ExitFunc   ' 不正なｴﾝﾄﾘ文字
    End If
    
    intAns2% = SearchEntry(strSec$, strVal$)
    If 0 <= intAns2% Then
        enmRet = E_IniCtrlResult.icrEntryFail
        GoTo ExitFunc   ' 指定した新ｴﾝﾄﾘ名は既に存在(重複)
    End If
    
    intAns2% = SearchEntry(strSec$, strEnt$)
    If intAns2% < 0 Then
        enmRet = E_IniCtrlResult.icrEntryNotExist
        GoTo ExitFunc   ' 変更対象ｴﾝﾄﾘなし
    End If
    
    With FmtypBody.typSectionUnit(intAns1%)
    
        If Not mclsOpal.StringDevider(.slcBlock.Strings(intAns2%), Asc(MDEF_DEVID_CHAR$), strKey$, strData$) Then
            enmRet = E_IniCtrlResult.icrOtherFail
            GoTo ExitFunc   ' 分解できないｴﾝﾄﾘ？（通常、起きない）
        End If
    
        If UCase(Trim(strKey$)) <> UCase(Trim(strEnt$)) Then
            enmRet = E_IniCtrlResult.icrEntryNotExist
            GoTo ExitFunc   ' ｴﾝﾄﾘなし
        End If
        
        If Trim(strData$) = vbNullString$ Then
            .slcBlock.Strings(intAns2%) = strVal$ & " " & MDEF_DEVID_CHAR$
        Else
            .slcBlock.Strings(intAns2%) = strVal$ & " " & MDEF_DEVID_CHAR$ & strData$
        End If
    
    End With
    
    enmRet = E_IniCtrlResult.icrSuccess
    
ExitFunc:
    RenameEntry = enmRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：RenameSection
' 機  能：ｾｸｼｮﾝ名を変更する
' 引  数：String : 変更対象ｾｸｼｮﾝ名
'         String : 新ｾｸｼｮﾝ名
' 戻り値：E_IniCtrlResult : 結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function RenameSection(strSec As String, strSecNew As String) As E_IniCtrlResult
    Dim intAns  As Integer
    Dim strVal  As String
    Dim enmRet  As E_IniCtrlResult
    
    strVal$ = Trim(strSecNew$)
    If 0 < InStr(1, strVal$, " ", vbTextCompare) Or _
       0 < InStr(1, strVal$, MDEF_DEVID_CHAR$, vbTextCompare) Or _
       0 < InStr(1, strVal$, FmstrCommentMark$, vbTextCompare) Or _
       0 < InStr(1, strVal$, MDEF_TIE_CHAR1$, vbTextCompare) Or _
       0 < InStr(1, strVal$, MDEF_TIE_CHAR2$, vbTextCompare) Or _
       0 < InStr(1, strVal$, MDEF_SEC_CHAR1$, vbTextCompare) Or _
       0 < InStr(1, strVal$, MDEF_SEC_CHAR2$, vbTextCompare) Then
        enmRet = E_IniCtrlResult.icrSectionFail
        GoTo ExitFunc   ' 不正な文字
    End If
    
    intAns% = SearchSection(strSecNew$)
    If 0 <= intAns% Then
        enmRet = E_IniCtrlResult.icrSectionFail
        GoTo ExitFunc   ' 指定した新ｾｸｼｮﾝ名は既に存在(重複)
    End If
    
    intAns% = SearchSection(strSec$)
    If intAns% < 0 Then
        enmRet = E_IniCtrlResult.icrSectionNotExist
        GoTo ExitFunc   ' ｾｸｼｮﾝなし
    End If
    
    If UCase(Trim(FmtypBody.typSectionUnit(intAns%).strName$)) <> UCase(Trim(strSec$)) Then
        enmRet = E_IniCtrlResult.icrSectionNotExist
        GoTo ExitFunc   ' ｾｸｼｮﾝなし
    End If
    
    FmtypBody.typSectionUnit(intAns%).strName$ = strVal$
    
    enmRet = E_IniCtrlResult.icrSuccess

ExitFunc:
    RenameSection = enmRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SaveToStringList
' 機  能：StringListへﾃﾞｰﾀを構築する
' 引  数：StringList : ﾃﾞｰﾀ
' 戻り値：E_IniCtrlResult : 結果
' 備　考：本ﾒｿｯﾄﾞは、StringListへIniﾌｧｲﾙﾚｺｰﾄﾞ内容を構築する
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SaveToStringList(pFile As StringListClass) As E_IniCtrlResult
    Dim lngLp1  As Long
    Dim lngLp2  As Long
    Dim strKey  As String
    Dim enmRet  As E_IniCtrlResult
    
    If (pFile Is Nothing) Then
        enmRet = E_IniCtrlResult.icrOtherFail
        GoTo ExitFunc   ' 引数不正
    End If
        
    Call pFile.Clear
    
    With FmtypBody
    
        With .slcHead
            lngLp1& = 0&
            Do While (lngLp1& < .Count&)
                Call pFile.Add(.Strings$(lngLp1&))
                lngLp1& = lngLp1& + 1&
            Loop
        End With
        
        lngLp1& = 0&
        Do While (CInt(lngLp1&) < .intSectionCount%)
        
            With .typSectionUnit(CInt(lngLp1&))
                strKey$ = MDEF_SEC_CHAR1$ & .strName$ & MDEF_SEC_CHAR2$
                If 0 <= .intSpc% Then
                    strKey$ = strKey$ & Space(.intSpc%) & FmstrCommentMark$ & " " & .strComment$
                End If
                Call pFile.Add(strKey$)
                
                lngLp2& = 0&
                Do While (lngLp2& < .slcBlock.Count&)
                    Call pFile.Add(.slcBlock.Strings$(lngLp2&))
                    lngLp2& = lngLp2& + 1&
                Loop
            End With
            
            lngLp1& = lngLp1& + 1&
        Loop
        
    End With
    
ExitFunc:
    SaveToStringList = enmRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SearchEntry
' 機  能：指定ｴﾝﾄﾘが指定ｾｸｼｮﾝ内に存在するか調査する
' 引  数：String : ｾｸｼｮﾝ
'         String : ｴﾝﾄﾘ
' 戻り値：Integer : 結果 (存在する場合、0以上  ｾｸｼｮﾝまたはｴﾝﾄﾘのどちらかが存在しない場合、-1)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SearchEntry(strSearchSec As String, strSearchEnt As String) As Integer
    Dim intAns  As Integer
    Dim intRet  As Integer
    Dim intVal  As Integer
    Dim lngLp   As Long
    Dim strLine As String
    Dim strVal  As String
    
    intRet% = -1
    
    intAns% = SearchSection(strSearchSec$)
    If intAns% < 0 Then
        GoTo ExitFunc
    End If
    
    With FmtypBody.typSectionUnit(intAns%)
    
        lngLp& = 0&
        Do While (lngLp& < .slcBlock.Count)
            
            strLine$ = .slcBlock.Strings(lngLp&)
    
            intVal% = InStr(1, strLine$, MDEF_DEVID_CHAR$, vbTextCompare)
            If 1 < intVal% Then
                strVal = UCase(Trim(Left(strLine$, (intVal% - 1))))
                If strVal$ = UCase(Trim(strSearchEnt$)) Then
                    intRet% = CInt(lngLp&)
                    Exit Do
                End If
            End If
            
            lngLp& = lngLp& + 1&
        Loop
        
    End With
    
ExitFunc:
    SearchEntry% = intRet%
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SearchSection
' 機  能：指定ｾｸｼｮﾝが存在するか調査する
' 引  数：String : ｾｸｼｮﾝ
' 戻り値：Integer : 結果  (存在する場合、0以上  存在しない場合、-1)
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SearchSection(strSearchKey As String) As Integer
    Dim intRet  As Integer
    Dim intLp   As Integer
    Dim strVal  As String
    
    strVal$ = UCase(Trim(strSearchKey$))
    intRet% = -1
    intLp% = 0
    Do While (intLp% < FmtypBody.intSectionCount%)
        If strVal$ = UCase(FmtypBody.typSectionUnit(intLp%).strName$) Then
            intRet% = intLp%
            Exit Do
        End If
        intLp% = intLp% + 1
    Loop
    
    SearchSection% = intRet%
    
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SaveToFile
' 機  能：ﾌｧｲﾙへ保存する
' 引  数：String : ﾌｧｲﾙのﾌﾙﾊﾟｽ(上書きの場合を想定して省略可)
' 戻り値：E_IniCtrlResult : 実行結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SaveToFile(Optional strFileName As String = "") As E_IniCtrlResult
    Dim strFile As String
    Dim enmAns  As E_IniCtrlResult
    Dim enmRet  As E_IniCtrlResult
    Dim pFile   As New StringListClass
    
    enmAns = SaveToStringList(pFile)
    If enmAns <> E_IniCtrlResult.icrSuccess Then
        enmRet = E_IniCtrlResult.icrOtherFail
        GoTo ExitFunc   ' 構築時の内部ｴﾗｰ
    End If
    
    If pFile.Count& < 1& Then
        enmRet = E_IniCtrlResult.icrOtherFail
        GoTo ExitFunc   ' 内容不正(空のﾃﾞｰﾀ)
    End If
    
    strFile$ = Trim(strFileName$)
    If strFile$ = vbNullString$ Then
        If FmstrPath$ <> vbNullString$ Then
            strFile$ = FmstrPath$
            If Right(strFile$, 1) <> "\" Then
                strFile$ = strFile$ & "\"
            End If
        End If
        strFile$ = strFile$ & FmstrFile$
    End If
    
    If Not mclsOpal.ExtractFilePath(strFile$, FmstrPath$, FmstrFile$) Then
        enmRet = E_IniCtrlResult.icrPathFail
        GoTo ExitFunc   ' ﾊﾟｽ分解失敗
    End If
    
    If mclsOpal.CheckFileNameString(FmstrFile$) <> 0 Then
        enmRet = E_IniCtrlResult.icrFileFail
        GoTo ExitFunc   ' 無効なﾌｧｲﾙ名
    End If
        
    If Trim(FmstrFile$) = vbNullString$ Then
        enmRet = E_IniCtrlResult.icrFileFail
        GoTo ExitFunc   ' 分解結果のﾌｧｲﾙ名無効
    End If
    
    If Not pFile.SaveToFile(strFile$) Then
        enmRet = E_IniCtrlResult.icrOtherFail
        GoTo ExitFunc   ' ｾｰﾌﾞ時の内部例外(ﾒﾓﾘ不足やﾌｧｲﾙｱｸｾｽ失敗など、正常時は発生しない)
    End If
    
    enmRet = E_IniCtrlResult.icrSuccess
    
ExitFunc:
    SaveToFile = enmRet
End Function

' ===========================================================================
' ﾌﾟﾛﾊﾟﾃｨ：SecCount
' 出   力：ｾｸｼｮﾝ数
' ===========================================================================
Public Property Get SecCount() As Integer

    SecCount% = FmtypBody.intSectionCount%
    
End Property

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：SetEntry
' 機  能：ｴﾝﾄﾘ値を更新
' 引  数：String : ｾｸｼｮﾝ名
'         String : ｴﾝﾄﾘ
'         String : ｴﾝﾄﾘ値
' 戻り値：E_IniCtrlResult : 実行結果
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function SetEntry(strSec As String, strEnt As String, strVal As String) As E_IniCtrlResult
    Dim blnAns  As Boolean
    Dim blnRem  As Boolean
    Dim intAns1 As Integer
    Dim intAns2 As Integer
    Dim intTie1 As Integer
    Dim intTie2 As Integer
    Dim intLen  As Integer
    Dim strKey  As String
    Dim strData As String
    Dim strSrc  As String
    Dim strRem  As String
    Dim enmRet  As E_IniCtrlResult
    
    intAns1% = SearchSection(strSec$)
    If intAns1% < 0 Then
        enmRet = E_IniCtrlResult.icrSectionNotExist
        GoTo ExitFunc   ' ｾｸｼｮﾝなし
    End If
    
    intAns2% = SearchEntry(strSec$, strEnt$)
    If intAns2% < 0 Then
        enmRet = E_IniCtrlResult.icrEntryNotExist
        GoTo ExitFunc   ' ｴﾝﾄﾘなし
    End If
    
    With FmtypBody.typSectionUnit(intAns1%)
    
        If Not mclsOpal.StringDevider(.slcBlock.Strings(intAns2%), Asc(MDEF_DEVID_CHAR$), strKey$, strData$) Then
            enmRet = E_IniCtrlResult.icrOtherFail
            GoTo ExitFunc   ' 分解できないｴﾝﾄﾘ？（通常、起きない）
        End If
            
        If UCase(Trim(strKey$)) <> UCase(Trim(strEnt$)) Then
            enmRet = E_IniCtrlResult.icrEntryNotExist
            GoTo ExitFunc   ' ｴﾝﾄﾘなし
        End If
        
        intTie1% = InStr(1, strData$, MDEF_TIE_CHAR1$, vbTextCompare)
        intTie2% = InStr(1, strData$, MDEF_TIE_CHAR2$, vbTextCompare)
    
        If intTie1% < 1 Then
            blnAns = mclsOpal.StringDevider(strData$, Asc(FmstrCommentMark$), strSrc$, strRem$, MDEF_TIE_CHAR2$, blnRem)
        ElseIf intTie2% < 1 Then
            blnAns = mclsOpal.StringDevider(strData$, Asc(FmstrCommentMark$), strSrc$, strRem$, MDEF_TIE_CHAR1$, blnRem)
        Else
            If intTie1% < intTie2% Then
                blnAns = mclsOpal.StringDevider(strData$, Asc(FmstrCommentMark$), strSrc$, strRem$, MDEF_TIE_CHAR1$, blnRem)
            Else
                blnAns = mclsOpal.StringDevider(strData$, Asc(FmstrCommentMark$), strSrc$, strRem$, MDEF_TIE_CHAR2$, blnRem)
            End If
        End If
        
        If Not blnAns Then
            enmRet = E_IniCtrlResult.icrOtherFail
            GoTo ExitFunc   ' 分解できないｴﾝﾄﾘ？（通常、起きない）
        End If

        If blnRem Then
            strSrc$ = LTrim(strSrc$)
            intLen% = Len(strSrc$) - Len(Trim(strSrc$))
            If intLen% < 1 Then
                intLen% = 1
            End If
        Else
            intLen% = 0
        End If
        
        strData$ = strVal$
        
        intTie1% = InStr(1, strData$, MDEF_TIE_CHAR1$, vbTextCompare)
        intTie2% = InStr(1, strData$, MDEF_TIE_CHAR2$, vbTextCompare)
        
        If 0 < InStr(1, strData$, MDEF_DEVID_CHAR$, vbTextCompare) Or _
           0 < InStr(1, strData$, MDEF_REM_CHAR$, vbTextCompare) Or _
           0 < InStr(1, strData$, " ", vbTextCompare) Then
            If intTie1% < 1 Then
                strData$ = MDEF_TIE_CHAR1$ & strData$ & MDEF_TIE_CHAR1$
            ElseIf intTie2% < 1 Then
                strData$ = MDEF_TIE_CHAR2$ & strData$ & MDEF_TIE_CHAR2$
            Else
                enmRet = E_IniCtrlResult.icrOtherFail
                GoTo ExitFunc   ' 構築できないｴﾝﾄﾘ
            End If
            
        Else
            If 0 < intTie1% Then
                If intTie2% < 1 Then
                    strData$ = MDEF_TIE_CHAR2$ & strData$ & MDEF_TIE_CHAR2$
                Else
                    enmRet = E_IniCtrlResult.icrOtherFail
                    GoTo ExitFunc   ' 構築できないｴﾝﾄﾘ
                End If
            End If
        End If
        
        If intLen% < 1 Then
            .slcBlock.Strings(intAns2%) = strKey$ & MDEF_DEVID_CHAR$ & " " & strData$
        Else
            .slcBlock.Strings(intAns2%) = strKey$ & MDEF_DEVID_CHAR$ & " " & strData$ & Space(intLen%) & MDEF_REM_CHAR$ & strRem$
        End If

    End With
    
    enmRet = E_IniCtrlResult.icrSuccess

ExitFunc:
    SetEntry = enmRet
End Function

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ｺﾝｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Initialize()

    FmstrPath$ = vbNullString$
    FmstrFile$ = vbNullString$
    
    FmstrCommentMark$ = MDEF_REM_CHAR$        ' 規定のｺﾒﾝﾄ記号
    
    With FmtypBody
        Set .slcHead = New StringListClass
        Erase .typSectionUnit
        .intSectionCount% = 0
    End With
    
    Call Me.Clear
        
End Sub

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：ﾃﾞｽﾄﾗｸﾀ
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Private Sub Class_Terminate()

    Call Me.Clear
        
    With FmtypBody
        Set .slcHead = Nothing
    End With
    
End Sub
