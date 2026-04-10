Attribute VB_Name = "CalculationCommonModule"
' =============================================================================
'   Copyright(C) SEFA Technology,Inc.
'
'           CalculationCommonModule    CalculationCommon.bas
'
'           計算に関する標準関数Module
'
'
'                               First Revision  Hideharu Tozawa  1999/09/18
'                                 2nd Revision  Hideharu Tozawa  2002/04/16
'
' =============================================================================
Option Explicit

'
'   この関数は、引き渡された Source値を Devide値で除算し
'   除算結果の整数値部分のみを返す。
'
'   呼出し：Source (任意の数式)
'           Devide (任意の数式)
'
'   戻り値：除算結果の整数部分
'
'   呼出例：L& = Divint(15,4)  この時、L& は 3 である。
'
Public Function DivInt(ByVal Source As Variant, ByVal Devide As Variant) As Long

    DivInt& = Fix(Int(Source) / Int(Devide))

End Function

'   この関数は、引き渡された Source値を Devide値で除算し
'   除算結果の余りを返す。
'
'   呼出し：Source (任意の数式)
'           Devide (任意の数式)
'
'   戻り値：除算結果の余り
'
'   呼出例：L& = Modint(10,3)  この時、L& は 1 である。
'           なお、Devide値が 0の場合 除算結果として 0を返す
'
Public Function ModInt(ByVal Source As Integer, ByVal Devide As Integer) As Integer

    Dim intI1 As Integer

    If Devide% <> 0 Then
        intI1% = Fix(Source% / Devide%)
        ModInt% = Source% - (intI1% * Devide%)
    Else
        ModInt% = 0
    End If

End Function
