Option Explicit

Public Function BuildDuplicateRowIndexList(ByRef arr As Variant) As Object
    Dim counts As Object: Set counts = CreateObject("Scripting.Dictionary")
    counts.CompareMode = vbTextCompare

    Dim nRows As Long: nRows = UBound(arr, 1)

    Dim r As Long
    For r = 2 To nRows
        If NzLng(arr(r, CsvCol.QtyHistory)) > 0 Then
            Dim k As String: k = DuplicateKeyFromRow(arr, r)
            If counts.Exists(k) Then counts(k) = counts(k) + 1 Else counts(k) = 1
        End If
    Next

    Dim targets As Object: Set targets = CreateObject("System.Collections.ArrayList")
    For r = 2 To nRows
        If NzLng(arr(r, CsvCol.QtyHistory)) > 0 Then
            Dim kk As String: kk = DuplicateKeyFromRow(arr, r)
            If counts.Exists(kk) Then
                If counts(kk) > 1 Then targets.Add r
            End If
        End If
    Next

    Set BuildDuplicateRowIndexList = targets
End Function
