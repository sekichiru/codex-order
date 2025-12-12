Option Explicit

Public Function IsTarget(ByRef arr As Variant, ByVal r As Long) As Boolean
    Dim d As Variant: d = ParseDateV(arr(r, CsvCol.OrderDate))
    If IsEmpty(d) Then Exit Function

    Dim v1 As Variant: v1 = arr(r, CsvCol.UnitPrice1)
    Dim v2 As Variant: v2 = arr(r, CsvCol.UnitPrice2)
    If Not IsNumeric(v1) Or Not IsNumeric(v2) Then Exit Function
    If CDbl(v1) < 1 Or CDbl(v2) < 1 Then Exit Function

    If CDbl(v1) <> CDbl(v2) Then IsTarget = True
End Function
