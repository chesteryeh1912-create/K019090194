Attribute VB_Name = "modBrowseFolder"
' ===========================================================================
' Copyright SEFA TECHNOLOGY INC.
' ﾓｼﾞｭｰﾙ名称：Browse Folder Library
' ﾌｧｲﾙ正式名：modBrowseFolder.bas
' ﾌｧｲﾙの説明：ﾌｫﾙﾀﾞｰ選択ﾀﾞｲｱﾛｸﾞ機能を提供するｸﾗｽ
'
'                       FirstRev.   1999/04/30 By T.Tometsuka. 設計
'                       Rev 00      1999/05/02 By T.Tometsuka. ﾘﾘｰｽ
'                       Rev 01      2007/05/29 By T.Tometsuka. C++Builderの機能を融合
'                       Rev 02      2009/02/05 By T.Tometsuka. ｽﾀﾝﾀﾞｰﾄﾞﾗｲﾌﾞﾗﾘ化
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


' ---------------------------------------------------------------------------
' 定数宣言
' ---------------------------------------------------------------------------
' zpfncBrowseCallbackｺｰﾙﾊﾞｯｸ関数用
Private Const BFFM_USER                 As Long = &H400
Private Const BFFM_INITIALIZED          As Long = 1
Private Const BFFM_SETSTATUSTEXTA       As Long = (BFFM_USER + 100)
Private Const BFFM_SETSTATUSTEXTW       As Long = (BFFM_USER + 104)
Private Const BFFM_ENABLEOK             As Long = (BFFM_USER + 101)
Private Const BFFM_SETSELECTIONA        As Long = (BFFM_USER + 102)
Private Const BFFM_SETSELECTIONW        As Long = (BFFM_USER + 103)
' ---------------------------------------------------------------------------


' ---------------------------------------------------------------------------
' 関数ﾌﾟﾛﾄﾀｲﾌﾟ
' ---------------------------------------------------------------------------

' ﾒﾓﾘﾌﾞﾛｯｸ転送
Private Declare Sub MoveMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
    ByRef Dest As Any, _
    ByRef Source As Any, _
    ByVal length As Long _
)

' ﾒｯｾｰｼﾞ送出
Private Declare Function SendMessageChar Lib "user32" Alias "SendMessageA" ( _
    ByVal dwhWnd As Long, _
    ByVal dwMsg As Long, _
    ByVal dwWParam As Long, _
    ByVal dwLParam As Any _
) As Long
' ---------------------------------------------------------------------------

' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
' 関数名：zpfncBrowseCallback
' 機  能：SHBrowseForFolderのｺｰﾙﾊﾞｯｸ関数
' +++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++
Public Function zpfncBrowseCallback(ByVal lnghWnd As Long, _
                                    ByVal lngMsg As Long, _
                                    ByVal lngParam As Long, _
                                    ByVal lpszData As Long) As Long

    Dim strVal  As String
    
    Select Case lngMsg
    
        Case BFFM_INITIALIZED
        
            ' lpszData で戻ったルートディレクトリを設定
            Call SendMessageChar(lnghWnd, BFFM_SETSELECTIONA, 1, ByVal lpszData)
            
        Case Else
            ' 処理なし
            
    End Select

    zpfncBrowseCallback = 0
    
End Function

