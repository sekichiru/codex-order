Option Explicit

Public Function CalculateStats(ByRef arr As Variant, ByRef headers As Variant) As Object
    Dim stats As Object: Set stats = CreateObject("Scripting.Dictionary")
    stats.CompareMode = vbTextCompare

    Dim nRows As Long: nRows = UBound(arr, 1)

    Dim slipCol As Long: slipCol = FindHeaderIndex(headers, "伝票")
    If slipCol = 0 Then Err.Raise 9, , "CSVヘッダに「伝票」列が見つかりません"

    Dim r As Long
    For r = 2 To nRows
        Dim qty As Long: qty = NzLng(arr(r, CsvCol.QtyHistory))
        If qty > 0 Then
            Dim vDate As Variant: vDate = ParseDateV(arr(r, CsvCol.OrderDate))
            If IsEmpty(vDate) Then GoTo ContinueLoop

            Dim key As String: key = DuplicateKeyFromRow(arr, r)
            Dim ordDate As Date: ordDate = CDate(vDate)

            Dim slipNum As Double
            If IsNumeric(arr(r, slipCol)) Then slipNum = CDbl(arr(r, slipCol)) Else slipNum = 999999999#

            Dim st As cCore_Top50Stat
            If stats.Exists(key) Then
                Set st = stats(key)
            Else
                Set st = New cCore_Top50Stat
                stats(key) = st
            End If
            st.Add qty, ordDate, slipNum
        End If
ContinueLoop:
    Next

    Set CalculateStats = stats
End Function

Public Function BuildHeaders(ByVal headers As Variant) As Variant
    Dim h As Variant: h = headers
    If UBound(h) < (HISTORY_START_COL - 1) Then ReDim Preserve h(1 To HISTORY_START_COL - 1)
    ReDim Preserve h(1 To HISTORY_START_COL + MAX_HISTORY_DATES - 1)

    Dim i As Long
    For i = 1 To MAX_HISTORY_DATES
        h(HISTORY_START_COL + i - 1) = "履歴" & i
    Next
    BuildHeaders = h
End Function

Public Function BuildRows(ByRef arr As Variant, ByRef headers As Variant, ByVal stats As Object, _
                          ByVal historyMaster As Object, ByRef outCnt As Long, ByRef outHeader As Variant) As Variant
    outHeader = BuildHeaders(headers)

    Dim helperStart As Long: helperStart = UBound(outHeader) + 1
    ReDim Preserve outHeader(1 To helperStart + 2)
    outHeader(helperStart) = "_GrpDate"
    outHeader(helperStart + 1) = "_GrpSlip"
    outHeader(helperStart + 2) = "_GrpKey"

    Dim nRows As Long: nRows = UBound(arr, 1)
    Dim baseCols As Long: baseCols = UBound(headers)

    Dim r As Long, count As Long
    For r = 2 To nRows
        If NzLng(arr(r, CsvCol.QtyHistory)) > 0 Then
            Dim k As String: k = DuplicateKeyFromRow(arr, r)
            If stats.Exists(k) Then
                Dim st As cCore_Top50Stat: Set st = stats(k)
                If st.Qty >= TOP50_THRESHOLD Then count = count + 1
            End If
        End If
    Next

    outCnt = count
    If count = 0 Then BuildRows = Empty: Exit Function

    Dim outData As Variant: ReDim outData(1 To count, 1 To UBound(outHeader))
    Dim outR As Long: outR = 1
    Dim dateSet As Object: Set dateSet = BuildColSet(Array(CsvCol.OrderDate, CsvCol.SalesDate))

    For r = 2 To nRows
        Dim qty As Long: qty = NzLng(arr(r, CsvCol.QtyHistory))
        If qty > 0 Then
            Dim key As String: key = DuplicateKeyFromRow(arr, r)
            Dim vDate As Variant: vDate = ParseDateV(arr(r, CsvCol.OrderDate))

            If Not IsEmpty(vDate) And stats.Exists(key) Then
                Dim st2 As cCore_Top50Stat: Set st2 = stats(key)
                If st2.Qty >= TOP50_THRESHOLD Then
                    ' ★1関数に集約：行コピー＋日付Parse
                    CopyCsvRowToOut arr, r, outData, outR, 1, baseCols, dateSet

                    Dim histKey As String: histKey = MakeKey2(arr(r, CsvCol.CustCode), arr(r, CsvCol.ProdCode))
                    If historyMaster.Exists(histKey) Then
                        Dim hist As Variant: hist = historyMaster(histKey)
                        Dim limit As Long: limit = MinLng(MAX_HISTORY_DATES, SafeUbound(hist) + 1)
                        Dim i As Long
                        For i = 1 To limit
                            outData(outR, HISTORY_START_COL + i - 1) = hist(i - 1)
                        Next
                    End If

                    outData(outR, helperStart) = st2.MaxDate
                    outData(outR, helperStart + 1) = st2.MinSlip
                    outData(outR, helperStart + 2) = key

                    outR = outR + 1
                End If
            End If
        End If
    Next

    BuildRows = outData
End Function

Public Sub SortAndCleanup(ByVal lo As ListObject, ByVal orderDateCol As Long, ByVal slipCol As Long)
    Dim helperStart As Long: helperStart = lo.ListColumns.Count - 2
    With lo.Sort
        .SortFields.Clear
        .SortFields.Add Key:=lo.ListColumns(helperStart).DataBodyRange, SortOn:=xlSortOnValues, Order:=xlDescending
        .SortFields.Add Key:=lo.ListColumns(helperStart + 1).DataBodyRange, SortOn:=xlSortOnValues, Order:=xlAscending
        .SortFields.Add Key:=lo.ListColumns(helperStart + 2).DataBodyRange, SortOn:=xlSortOnValues, Order:=xlAscending
        .SortFields.Add Key:=lo.ListColumns(orderDateCol).DataBodyRange, SortOn:=xlSortOnValues, Order:=xlDescending
        .SortFields.Add Key:=lo.ListColumns(slipCol).DataBodyRange, SortOn:=xlSortOnValues, Order:=xlAscending
        .Header = xlYes
        .Apply
    End With

    lo.ListColumns(helperStart + 2).Delete
    lo.ListColumns(helperStart + 1).Delete
    lo.ListColumns(helperStart).Delete
End Sub
