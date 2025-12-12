Option Explicit

Public Function CreateOutputWorkbook() As Workbook
    Dim wb As Workbook: Set wb = Workbooks.Add(xlWBATWorksheet)

    Dim names As Variant
    names = Array(SH_OUT_TOP50, SH_OUT_ORDER, SH_OUT_SHORT, SH_OUT_ATTEN, SH_OUT_PRICE, SH_OUT_DUPLI)

    Dim i As Long
    For i = LBound(names) To UBound(names)
        If wb.Worksheets.Count < (i + 1) Then wb.Worksheets.Add After:=wb.Worksheets(wb.Worksheets.Count)
        wb.Worksheets(i + 1).Name = CStr(names(i))
    Next

    Dim oldAlerts As Boolean: oldAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    Do While wb.Worksheets.Count > UBound(names) + 1
        wb.Worksheets(wb.Worksheets.Count).Delete
    Loop
    Application.DisplayAlerts = oldAlerts

    Set CreateOutputWorkbook = wb
End Function
