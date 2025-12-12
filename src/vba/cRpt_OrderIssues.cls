Option Explicit
Implements IReport

Private mEval As cCore_LeadTimeEvaluator

Public Sub Init(ByVal evaluator As cCore_LeadTimeEvaluator)
    Set mEval = evaluator
End Sub

Private Sub IReport_Execute(ByVal ctx As cApp_Context)
    Dim ws As Worksheet: Set ws = ctx.Sheet(SH_OUT_ORDER)
    Dim arr As Variant: arr = ctx.Csv.Data
    Dim headers As Variant: headers = ctx.Csv.Header

    Dim issues As New Collection
    Dim nRows As Long: nRows = UBound(arr, 1)

    Dim r As Long
    For r = 2 To nRows
        Dim ordDt As Variant: ordDt = ParseDateV(arr(r, CsvCol.OrderDate))
        Dim saleDt As Variant: saleDt = ParseDateV(arr(r, CsvCol.SalesDate))
        If Not IsEmpty(ordDt) And Not IsEmpty(saleDt) Then
            Dim c As ValidationContextT
            c.OrderDate = CDate(ordDt)
            c.SalesDate = CDate(saleDt)
            c.CustName = CStr(arr(r, CsvCol.CustName))
            c.SuppCode = CStr(arr(r, CsvCol.SuppCode))
            c.RouteCode = CStr(arr(r, CsvCol.RouteCode))
            c.ProdCode = CStr(arr(r, CsvCol.ProdCode))
            c.ProdName = CStr(arr(r, CsvCol.ProdName))
            c.FilterFlag = NzLng(arr(r, CsvCol.FilterFlag))

            Dim res As cCore_LeadTimeResult
            Set res = mEval.Evaluate(c, ctx.Masters)
            If Not res Is Nothing Then issues.Add Array(r, res)
        End If
    Next

    Dim cnt As Long: cnt = issues.Count
    Dim baseCols As Long: baseCols = UBound(headers)

    Dim outHeader As Variant, outData As Variant
    If cnt > 0 Then
        ReDim outHeader(1 To baseCols + 5)
        outHeader(1) = "種別"

        Dim i As Long
        For i = 1 To baseCols: outHeader(i + 1) = headers(i): Next

        outHeader(baseCols + 2) = "判定用売上日"
        outHeader(baseCols + 3) = "売上曜(1-7)"
        outHeader(baseCols + 4) = "最短日数"
        outHeader(baseCols + 5) = "実リードタイム"

        ReDim outData(1 To cnt, 1 To baseCols + 5)

        Dim dateSet As Object: Set dateSet = BuildColSet(Array(CsvCol.OrderDate, CsvCol.SalesDate))

        For i = 1 To cnt
            Dim it As Variant: it = issues(i)
            Dim srcRow As Long: srcRow = CLng(it(0))
            Dim resObj As cCore_LeadTimeResult: Set resObj = it(1)

            outData(i, 1) = resObj.RuleName

            ' ★1関数に集約：行コピー＋日付Parse（出力2列目から）
            CopyCsvRowToOut arr, srcRow, outData, i, 2, baseCols, dateSet

            outData(i, baseCols + 2) = resObj.SaleAdjusted
            outData(i, baseCols + 3) = resObj.WeekdayCode
            outData(i, baseCols + 4) = resObj.MinDays
            outData(i, baseCols + 5) = resObj.ActualDays
        Next
    Else
        outHeader = headers
        outData = Empty
    End If

    Dim opt As cAdp_StyleOptions: Set opt = New cAdp_StyleOptions
    opt.TableName = "tblOrderIssues"
    opt.ColOffset = 1
    opt.DateColumns = Array(CsvCol.OrderDate + 1, CsvCol.SalesDate + 1, baseCols + 2)
    opt.JanColumn = CsvCol.JanCode + 1
    opt.FilterF1 = True
    opt.FilterK = True
    opt.SortDescCol = CsvCol.OrderDate + 1
    opt.SortAscCol = CsvCol.Code + 1
    opt.HideSheetIfEmpty = True

    Dim lo As ListObject
    Set lo = ctx.Writer.Write(ws, opt, outHeader, outData, cnt)

    If Not lo Is Nothing Then
        lo.Range.AutoFilter Field:=4, Criteria1:="<>*" & KEYWORD_DIRECT_LONG & "*"
    End If
End Sub
