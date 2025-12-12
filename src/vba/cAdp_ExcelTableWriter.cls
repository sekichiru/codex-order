Option Explicit

Private mSettings As cAdp_SettingsRepo

Public Sub Init(ByVal settings As cAdp_SettingsRepo)
    Set mSettings = settings
End Sub

Public Function Write(ByVal ws As Worksheet, ByVal opt As cAdp_StyleOptions, _
                      ByVal headers As Variant, ByVal data As Variant, ByVal recCount As Long) As ListObject
    ws.Cells.Clear

    If recCount = 0 And opt.HideSheetIfEmpty Then
        ws.Visible = xlSheetVeryHidden
        Set Write = Nothing
        Exit Function
    End If

    Dim colCount As Long: colCount = UBound(headers)

    Dim h2D As Variant: ReDim h2D(1 To 1, 1 To colCount)
    Dim i As Long
    For i = 1 To colCount: h2D(1, i) = headers(i): Next

    ws.Range("A1").Resize(1, colCount).Value = h2D
    If recCount > 0 Then ws.Range("A2").Resize(recCount, colCount).Value = data

    Dim lo As ListObject
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1").Resize(recCount + 1, colCount), , xlYes)
    lo.Name = opt.TableName
    lo.TableStyle = TABLE_STYLE_NAME

    If Not lo.DataBodyRange Is Nothing Then
        If IsArray(opt.DateColumns) Then
            Dim v As Variant
            For Each v In opt.DateColumns
                If CLng(v) <= lo.ListColumns.Count Then
                    lo.ListColumns(CLng(v)).DataBodyRange.NumberFormatLocal = "yyyy/mm/dd"
                End If
            Next
        End If

        If opt.ExtraDateStart > 0 And opt.ExtraDateCount > 0 Then
            Dim rB As Range: Set rB = lo.DataBodyRange
            ws.Range(ws.Cells(rB.Row, opt.ExtraDateStart), _
                     ws.Cells(rB.Row + rB.Rows.Count - 1, opt.ExtraDateStart + opt.ExtraDateCount - 1)).NumberFormatLocal = "yyyy/mm/dd"
        End If

        If opt.JanColumn > 0 And opt.JanColumn <= lo.ListColumns.Count Then
            lo.ListColumns(opt.JanColumn).DataBodyRange.NumberFormatLocal = "0"
        End If
    End If

    Dim offs As Long: offs = opt.ColOffset

    If opt.FilterF1 And mSettings.IsFilterEnabled And lo.ListColumns.Count >= CsvCol.FilterFlag + offs Then
        lo.Range.AutoFilter Field:=CsvCol.FilterFlag + offs, Criteria1:="1"
    End If
    If opt.FilterK And lo.ListColumns.Count >= CsvCol.QtyHistory + offs Then
        lo.Range.AutoFilter Field:=CsvCol.QtyHistory + offs, Criteria1:=">0"
    End If
    If opt.FilterDateD And lo.ListColumns.Count >= CsvCol.OrderDate + offs Then
        lo.Range.AutoFilter Field:=CsvCol.OrderDate + offs, Criteria1:=">=" & CLng(GetThresholdDate())
    End If

    If opt.SortDescCol > 0 And Not lo.DataBodyRange Is Nothing Then
        ApplySort lo, opt.SortDescCol, xlDescending, opt.SortAscCol, xlAscending
    End If

    ws.Columns.AutoFit
    On Error Resume Next
    ws.Columns(CsvCol.CustCode + offs).ColumnWidth = 8
    ws.Columns(CsvCol.FilterFlag + offs).ColumnWidth = 3
    On Error GoTo 0

    ws.Visible = xlSheetVisible
    Set Write = lo
End Function

Public Sub ApplySort(ByVal lo As ListObject, ByVal k1 As Long, ByVal o1 As XlSortOrder, _
                     Optional ByVal k2 As Long = 0, Optional ByVal o2 As XlSortOrder = xlAscending, _
                     Optional ByVal k3 As Long = 0, Optional ByVal o3 As XlSortOrder = xlAscending)
    If lo.DataBodyRange Is Nothing Then Exit Sub
    With lo.Sort
        .SortFields.Clear
        If k1 > 0 Then .SortFields.Add Key:=lo.ListColumns(k1).DataBodyRange, SortOn:=xlSortOnValues, Order:=o1
        If k2 > 0 Then .SortFields.Add Key:=lo.ListColumns(k2).DataBodyRange, SortOn:=xlSortOnValues, Order:=o2
        If k3 > 0 Then .SortFields.Add Key:=lo.ListColumns(k3).DataBodyRange, SortOn:=xlSortOnValues, Order:=o3
        .Header = xlYes
        .Apply
    End With
End Sub

Public Sub HideCols(ByVal ws As Worksheet, ByVal c1 As Long, ByVal c2 As Long)
    On Error Resume Next
    ws.Range(ws.Columns(c1), ws.Columns(c2)).EntireColumn.Hidden = True
End Sub
