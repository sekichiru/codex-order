Option Explicit

Public Function Read(ByVal path As String, ByVal trace As cInfra_TraceStack) As cAdp_CsvData
    Dim srcWb As Workbook, openedByMacro As Boolean
    openedByMacro = True

    Dim wb As Workbook
    For Each wb In Workbooks
        If LCase$(wb.FullName) = LCase$(path) Then
            Set srcWb = wb
            openedByMacro = False
            Exit For
        End If
    Next

    If srcWb Is Nothing Then
        Dim initialCount As Long: initialCount = Workbooks.Count

        Application.Workbooks.OpenText Filename:=path, Origin:=CP_SJIS, DataType:=xlDelimited, _
                                       Comma:=True, Local:=True, FieldInfo:=FieldInfoText(255)

        If Workbooks.Count > initialCount Then
            Set srcWb = Workbooks(Workbooks.Count)
        Else
            Set srcWb = ActiveWorkbook
        End If
        openedByMacro = True
    End If

    Dim ws As Worksheet: Set ws = srcWb.Worksheets(1)
    Dim lastR As Long: lastR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Dim lastC As Long: lastC = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    Dim headers() As Variant: ReDim headers(1 To lastC)
    Dim hVal As Variant: hVal = ws.Range(ws.Cells(1, 1), ws.Cells(1, lastC)).Value

    Dim c As Long
    If IsArray(hVal) Then
        For c = 1 To lastC: headers(c) = hVal(1, c): Next
    Else
        headers(1) = hVal
    End If

    Dim dataArr As Variant
    dataArr = ws.Range(ws.Cells(1, 1), ws.Cells(lastR, lastC)).Value

    Dim csv As cAdp_CsvData: Set csv = New cAdp_CsvData
    csv.Init headers, dataArr, srcWb, openedByMacro
    Set Read = csv
End Function

Private Function FieldInfoText(ByVal totalCols As Long) As Variant
    Dim arr() As Variant: ReDim arr(0 To totalCols - 1)

    Dim i As Long
    For i = 0 To totalCols - 1
        arr(i) = Array(i + 1, 2) ' 2=Text
    Next
    FieldInfoText = arr
End Function
