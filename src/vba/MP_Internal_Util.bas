Option Explicit
Option Private Module

Public Function NzLng(ByVal v As Variant) As Long
    If IsNumeric(v) Then NzLng = CLng(v) Else NzLng = 0
End Function

Public Function MinLng(ByVal a As Long, ByVal b As Long) As Long
    If a < b Then MinLng = a Else MinLng = b
End Function

' ★UBound失敗時は -1
Public Function SafeUbound(ByVal v As Variant) As Long
    On Error GoTo EH
    SafeUbound = UBound(v)
    Exit Function
EH:
    SafeUbound = -1
End Function

Public Function ParseDateV(ByVal v As Variant) As Variant
    If IsDate(v) Then
        ParseDateV = CDate(v)
    Else
        Dim s As String: s = Replace(Trim$(CStr(v)), "-", "/")
        If IsDate(s) Then ParseDateV = CDate(s) Else ParseDateV = Empty
    End If
End Function

Public Function MakeKey2(ByVal a As Variant, ByVal b As Variant) As String
    MakeKey2 = Trim$(CStr(a)) & "|" & Trim$(CStr(b))
End Function

Public Function DuplicateKeyFromRow(ByRef arr As Variant, ByVal r As Long) As String
    Dim rawDate As Variant: rawDate = ParseDateV(arr(r, CsvCol.SalesDate))
    Dim dateKey As String
    If Not IsEmpty(rawDate) Then
        dateKey = CStr(CLng(rawDate))
    Else
        dateKey = Trim$(CStr(arr(r, CsvCol.SalesDate)))
    End If

    DuplicateKeyFromRow = Trim$(CStr(arr(r, CsvCol.CustCode))) & "|" & dateKey & "|" & Trim$(CStr(arr(r, CsvCol.ProdCode)))
End Function

Public Function FindHeaderIndex(ByVal headers As Variant, ByVal token As String) As Long
    Dim i As Long
    For i = LBound(headers) To UBound(headers)
        If StrComp(CStr(headers(i)), token, vbTextCompare) = 0 Then
            FindHeaderIndex = i
            Exit Function
        End If
    Next

    For i = LBound(headers) To UBound(headers)
        If InStr(1, CStr(headers(i)), token, vbTextCompare) > 0 Then
            FindHeaderIndex = i
            Exit Function
        End If
    Next
End Function

Public Function ExtendHeaders(ByVal baseHeaders As Variant, ByVal addHeaders As Variant) As Variant
    Dim h As Variant: h = baseHeaders
    ReDim Preserve h(1 To UBound(baseHeaders) + UBound(addHeaders) - LBound(addHeaders) + 1)

    Dim i As Long
    For i = LBound(addHeaders) To UBound(addHeaders)
        h(UBound(baseHeaders) + 1 + i - LBound(addHeaders)) = addHeaders(i)
    Next

    ExtendHeaders = h
End Function

' ★月曜ロジックは仕様
Public Function GetThresholdDate() As Date
    GetThresholdDate = Date - IIf(Weekday(Date, vbSunday) = vbMonday, 2, 1)
End Function

Public Function NormalizeKeyword(ByVal s As String) As String
    NormalizeKeyword = StrConv(LCase$(CStr(s)), vbNarrow)
End Function

Public Sub ResetAllSheetsSelection(ByVal wb As Workbook)
    Dim ws As Worksheet, firstVisible As Worksheet
    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible Then
            If firstVisible Is Nothing Then Set firstVisible = ws
            ws.Activate
            ws.Range("A1").Select
            ActiveWindow.ScrollRow = 1
            ActiveWindow.ScrollColumn = 1
        End If
    Next
    If Not firstVisible Is Nothing Then firstVisible.Activate
End Sub

Public Sub RaiseWithTrace(ByVal trace As cInfra_TraceStack, ByVal msg As String, _
                         Optional ByVal number As Long = 9, Optional ByVal src As String = "MisorderPrevention")
    Dim full As String: full = msg

    If Not trace Is Nothing Then
        Dim st As String: st = trace.FormatStack
        If Len(st) > 0 Then
            full = full & vbCrLf & vbCrLf & "---- Call Trace ----" & vbCrLf & st
        End If
    End If

    If number = 0 Then number = 9
    Err.Raise number, src, full
End Sub

' =============================================================================
' ★ここが「1関数に集約」：CSV行コピー＋日付列Parseの重複を根絶
' =============================================================================
Public Function BuildColSet(ByVal cols As Variant) As Object
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbBinaryCompare
    If IsArray(cols) Then
        Dim v As Variant
        For Each v In cols
            d(CLng(v)) = True
        Next
    End If
    Set BuildColSet = d
End Function

' src: CSV 2D array (1-based), dest: 2D array (1-based)
' destStartCol: 出力側の開始列（例：OrderIssuesは1列目が種別なので2）
Public Sub CopyCsvRowToOut(ByRef src As Variant, ByVal srcRow As Long, _
                          ByRef dest As Variant, ByVal destRow As Long, _
                          ByVal destStartCol As Long, ByVal baseCols As Long, _
                          ByVal dateColSet As Object)
    Dim c As Long, v As Variant
    For c = 1 To baseCols
        v = src(srcRow, c)
        If Not dateColSet Is Nothing Then
            If dateColSet.Exists(c) Then
                Dim d As Variant: d = ParseDateV(v)
                If Not IsEmpty(d) Then
                    dest(destRow, destStartCol + c - 1) = d
                Else
                    dest(destRow, destStartCol + c - 1) = v
                End If
            Else
                dest(destRow, destStartCol + c - 1) = v
            End If
        Else
            dest(destRow, destStartCol + c - 1) = v
        End If
    Next
End Sub
