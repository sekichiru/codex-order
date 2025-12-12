Option Explicit

Private mWb As Workbook

Public Sub Init(ByVal wb As Workbook)
    Set mWb = wb
End Sub

Public Function SheetMust(ByVal name As String) As Worksheet
    On Error Resume Next
    Set SheetMust = mWb.Worksheets(name)
    On Error GoTo 0
    If SheetMust Is Nothing Then Err.Raise 9, , "Sheet not found: " & name
End Function

Public Sub LoadSimpleWeek(ByVal dict As Object, ByVal sheetName As String)
    Dim ws As Worksheet: Set ws = SheetMust(sheetName)
    Dim a As Variant: a = ws.Range(ws.Cells(2, 2), ws.Cells(2, 8)).Value

    Dim days As Variant: days = Array("2", "3", "4", "5", "6", "7", "1")
    Dim i As Long
    For i = 1 To 7
        dict(days(i - 1)) = NzLng(a(1, i))
    Next
End Sub

Public Sub LoadSimpleDate(ByVal dict As Object, ByVal sheetName As String)
    Dim ws As Worksheet: Set ws = SheetMust(sheetName)
    Dim lastC As Long: lastC = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastC < 2 Then Exit Sub

    Dim hdr As Variant: hdr = ws.Range(ws.Cells(1, 2), ws.Cells(1, lastC)).Value
    Dim val As Variant: val = ws.Range(ws.Cells(2, 2), ws.Cells(2, lastC)).Value

    Dim c As Long
    For c = 1 To UBound(hdr, 2)
        If IsDate(hdr(1, c)) And IsNumeric(val(1, c)) Then
            Dim d As Date: d = CDate(hdr(1, c))
            Dim v As Long: v = CLng(val(1, c))
            If v > 0 Then dict(CStr(CLng(d))) = v
        End If
    Next
End Sub

Public Sub LoadGridHeader(ByVal dict As Object, ByVal sheetName As String, ByVal keyCol As Long, ByVal startCol As Long, _
                          ByVal colCount As Long, ByVal isDateHdr As Boolean, Optional ByVal suppSet As Object = Nothing)
    Dim ws As Worksheet: Set ws = SheetMust(sheetName)

    Dim lastR As Long: lastR = ws.Cells(ws.Rows.Count, keyCol).End(xlUp).Row
    If lastR < 2 Then Exit Sub

    Dim endCol As Long
    If colCount > 0 Then
        endCol = startCol + colCount - 1
    Else
        endCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    End If
    If endCol < startCol Then Exit Sub

    Dim block As Variant
    block = ws.Range(ws.Cells(1, 1), ws.Cells(lastR, endCol)).Value

    Dim r As Long, c As Long
    For r = 2 To UBound(block, 1)
        Dim k As String: k = Trim$(CStr(block(r, keyCol)))
        If Len(k) > 0 Then
            If Not suppSet Is Nothing Then suppSet(k) = True

            For c = startCol To endCol
                Dim days As Long: days = NzLng(block(r, c))
                If days > 0 Then
                    Dim subKey As String: subKey = GridSubKey(block, c, startCol, isDateHdr)
                    If Len(subKey) > 0 Then dict(k & "|" & subKey) = days
                End If
            Next
        End If
    Next
End Sub

Public Sub LoadGridPartial(ByVal dict As Object, ByVal sheetName As String, ByVal keyCol As Long, ByVal startCol As Long, _
                           ByVal colCount As Long, ByVal isDateHdr As Boolean)
    Dim ws As Worksheet: Set ws = SheetMust(sheetName)

    Dim lastR As Long: lastR = ws.Cells(ws.Rows.Count, keyCol).End(xlUp).Row
    If lastR < 2 Then Exit Sub

    Dim endCol As Long
    If colCount > 0 Then
        endCol = startCol + colCount - 1
    Else
        endCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    End If
    If endCol < startCol Then Exit Sub

    Dim block As Variant
    block = ws.Range(ws.Cells(1, 1), ws.Cells(lastR, endCol)).Value

    Dim r As Long, c As Long
    For r = 2 To UBound(block, 1)
        Dim namePart As String: namePart = Trim$(CStr(block(r, keyCol)))
        If Len(namePart) > 0 Then
            For c = startCol To endCol
                Dim days As Long: days = NzLng(block(r, c))
                If days > 0 Then
                    Dim subKey As String: subKey = GridSubKey(block, c, startCol, isDateHdr)
                    If Len(subKey) > 0 Then
                        If Not dict.Exists(subKey) Then Set dict(subKey) = CreateObject("System.Collections.ArrayList")
                        Dim nr As cCore_NameRule: Set nr = New cCore_NameRule
                        nr.Init namePart, days
                        dict(subKey).Add nr
                    End If
                End If
            Next
        End If
    Next
End Sub

Public Sub LoadTop50Master(ByVal dict As Object)
    Dim ws As Worksheet: Set ws = SheetMust(SH_MST_50)

    Dim lastR As Long: lastR = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If lastR < 2 Then Exit Sub

    Dim block As Variant
    block = ws.Range("A1").Resize(lastR, 4).Value

    Dim r As Long
    For r = 2 To UBound(block, 1)
        Dim k As String: k = MakeKey2(block(r, 1), block(r, 2))
        Dim q As Long: q = NzLng(block(r, 3))
        Dim d As Variant: d = ParseDateV(block(r, 4))
        If q >= 50 And Not IsEmpty(d) Then
            If Not dict.Exists(k) Then Set dict(k) = CreateObject("System.Collections.ArrayList")
            dict(k).Add CDbl(CDate(d))
        End If
    Next

    Dim key As Variant
    For Each key In dict.Keys
        Dim al As Object: Set al = dict(key)
        al.Sort: al.Reverse
        dict(key) = al.ToArray()
    Next
End Sub

Public Function LoadList(ByVal sheetName As String, ByVal startCell As String, Optional ByVal normalize As Boolean = False) As Variant
    Dim ws As Worksheet: Set ws = SheetMust(sheetName)
    Dim colIdx As Long: colIdx = ws.Range(startCell).Column
    Dim lastR As Long: lastR = ws.Cells(ws.Rows.Count, colIdx).End(xlUp).Row
    If lastR < ws.Range(startCell).Row Then LoadList = Array(): Exit Function

    Dim block As Variant
    block = ws.Range(ws.Range(startCell), ws.Cells(lastR, colIdx)).Value

    Dim list As Object: Set list = CreateObject("System.Collections.ArrayList")
    Dim i As Long
    For i = 1 To UBound(block, 1)
        Dim s As String: s = CStr(block(i, 1))
        If Len(s) > 0 Then
            If normalize Then list.Add NormalizeKeyword(s) Else list.Add s
        End If
    Next

    If list.Count > 0 Then LoadList = list.ToArray Else LoadList = Array()
End Function

Private Function GridSubKey(ByVal block As Variant, ByVal colIdx As Long, ByVal startCol As Long, ByVal isDateHdr As Boolean) As String
    If isDateHdr Then
        Dim h As Variant: h = block(1, colIdx)
        If IsDate(h) Then GridSubKey = CStr(CLng(CDate(h)))
    Else
        GridSubKey = DayCodeFromIndex(colIdx - startCol)
    End If
End Function

Private Function DayCodeFromIndex(ByVal zeroBased As Long) As String
    Dim days As Variant: days = Array("2", "3", "4", "5", "6", "7", "1")
    If zeroBased >= 0 And zeroBased <= 6 Then DayCodeFromIndex = days(zeroBased)
End Function
