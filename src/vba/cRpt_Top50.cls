Option Explicit
Implements IReport

Private mSvc As cCore_Top50Service

Public Sub Init(ByVal svc As cCore_Top50Service)
    Set mSvc = svc
End Sub

Private Sub IReport_Execute(ByVal ctx As cApp_Context)
    Dim ws As Worksheet: Set ws = ctx.Sheet(SH_OUT_TOP50)
    Dim arr As Variant: arr = ctx.Csv.Data
    Dim headers As Variant: headers = ctx.Csv.Header

    Dim stats As Object: Set stats = mSvc.CalculateStats(arr, headers)
    Dim outHeader As Variant, outData As Variant, cnt As Long
    outData = mSvc.BuildRows(arr, headers, stats, ctx.Masters.Top50, cnt, outHeader)

    Dim opt As cAdp_StyleOptions: Set opt = New cAdp_StyleOptions
    opt.TableName = "tblTop50"
    opt.DateColumns = Array(CsvCol.OrderDate, CsvCol.SalesDate)
    opt.JanColumn = CsvCol.JanCode
    opt.FilterF1 = True
    opt.FilterDateD = True
    opt.HideSheetIfEmpty = True
    opt.ExtraDateStart = HISTORY_START_COL
    opt.ExtraDateCount = MAX_HISTORY_DATES

    Dim lo As ListObject
    Set lo = ctx.Writer.Write(ws, opt, outHeader, outData, cnt)

    If Not lo Is Nothing And cnt > 0 Then
        Dim slipCol As Long: slipCol = FindHeaderIndex(headers, "伝票")
        If slipCol > 0 Then mSvc.SortAndCleanup lo, CsvCol.OrderDate, slipCol

        ctx.Writer.HideCols ws, CsvCol.HiddenCol, CsvCol.HiddenCol
        ctx.Writer.HideCols ws, CsvCol.JanCode, CsvCol.JanCode
        ctx.Writer.HideCols ws, CsvCol.UnitPrice1, HISTORY_START_COL - 1
    End If
End Sub
