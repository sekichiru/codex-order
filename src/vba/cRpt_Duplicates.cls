Option Explicit
Implements IReport

Private mSvc As cCore_DuplicateService

Public Sub Init(ByVal svc As cCore_DuplicateService)
    Set mSvc = svc
End Sub

Private Sub IReport_Execute(ByVal ctx As cApp_Context)
    Dim ws As Worksheet: Set ws = ctx.Sheet(SH_OUT_DUPLI)
    Dim arr As Variant: arr = ctx.Csv.Data
    Dim headers As Variant: headers = ctx.Csv.Header

    Dim targets As Object: Set targets = mSvc.BuildDuplicateRowIndexList(arr)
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
    opt.TableName = "tblDuplicates"
    opt.DateColumns = Array(CsvCol.OrderDate, CsvCol.SalesDate)
    opt.JanColumn = CsvCol.JanCode
    opt.HideSheetIfEmpty = True

    Dim lo As ListObject
    Set lo = ctx.Writer.Write(ws, opt, headers, outData, cnt)

    If Not lo Is Nothing And cnt > 0 Then
        ctx.Writer.ApplySort lo, CsvCol.SalesDate, xlDescending, CsvCol.CustCode, xlAscending, CsvCol.ProdCode, xlAscending
    End If
End Sub
