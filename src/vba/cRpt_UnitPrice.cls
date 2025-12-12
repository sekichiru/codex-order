Option Explicit
Implements IReport

Private mSvc As cCore_UnitPriceService

Public Sub Init(ByVal svc As cCore_UnitPriceService)
    Set mSvc = svc
End Sub

Private Sub IReport_Execute(ByVal ctx As cApp_Context)
    Dim ws As Worksheet: Set ws = ctx.Sheet(SH_OUT_PRICE)
    Dim arr As Variant: arr = ctx.Csv.Data
    Dim headers As Variant: headers = ctx.Csv.Header

    Dim targets As Object: Set targets = CreateObject("System.Collections.ArrayList")
    Dim nRows As Long: nRows = UBound(arr, 1)

    Dim r As Long
    For r = 2 To nRows
        If mSvc.IsTarget(arr, r) Then targets.Add r
    Next

    Dim cnt As Long: cnt = targets.Count
    Dim outData As Variant
    If cnt > 0 Then
        ReDim outData(1 To cnt, 1 To UBound(headers))

        Dim dateSet As Object: Set dateSet = BuildColSet(Array(CsvCol.OrderDate, CsvCol.SalesDate))
        Dim i As Long
        For i = 0 To cnt - 1
            Dim srcRow As Long: srcRow = CLng(targets(i))
            ' ★1関数に集約：行コピー＋日付Parse
            CopyCsvRowToOut arr, srcRow, outData, i + 1, 1, UBound(headers), dateSet
        Next
    Else
        outData = Empty
    End If

    Dim opt As cAdp_StyleOptions: Set opt = New cAdp_StyleOptions
    opt.TableName = "tblUnitPrice"
    opt.DateColumns = Array(CsvCol.OrderDate, CsvCol.SalesDate)
    opt.JanColumn = CsvCol.JanCode
    opt.FilterF1 = True
    opt.FilterDateD = True
    opt.HideSheetIfEmpty = True

    Dim lo As ListObject
    Set lo = ctx.Writer.Write(ws, opt, headers, outData, cnt)

    If Not lo Is Nothing And cnt > 0 Then
        ctx.Writer.HideCols ws, CsvCol.PriceDiff, CsvCol.RouteCode

        Dim colStaff As Long: colStaff = FindHeaderIndex(headers, "担当者")
        Dim colSlip As Long: colSlip = FindHeaderIndex(headers, "伝票")
        ctx.Writer.ApplySort lo, CsvCol.OrderDate, xlDescending, colStaff, xlAscending, colSlip, xlAscending
    End If
End Sub
