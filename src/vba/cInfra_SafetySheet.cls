Option Explicit

Public Sub Attach(ByVal wb As Workbook, Optional ByVal tempName As String = "Processing...")
    Dim wsOld As Worksheet
    On Error Resume Next
    Set wsOld = wb.Worksheets(tempName)
    On Error GoTo 0

    If Not wsOld Is Nothing Then
        Dim oldAlerts As Boolean: oldAlerts = Application.DisplayAlerts
        Application.DisplayAlerts = False
        wsOld.Delete
        Application.DisplayAlerts = oldAlerts
    End If

    Dim ws As Worksheet
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = tempName
End Sub

Public Sub Finalize(ByVal wb As Workbook, Optional ByVal tempName As String = "Processing...", Optional ByVal noneName As String = "結果なし")
    Dim wsSafety As Worksheet
    On Error Resume Next
    Set wsSafety = wb.Worksheets(tempName)
    On Error GoTo 0
    If wsSafety Is Nothing Then Exit Sub

    Dim hasVisible As Boolean, ws As Worksheet
    For Each ws In wb.Worksheets
        If ws.Name <> tempName And ws.Visible = xlSheetVisible Then
            hasVisible = True
            Exit For
        End If
    Next

    Dim oldAlerts As Boolean: oldAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False

    If hasVisible Then
        wsSafety.Delete
    Else
        wsSafety.Name = noneName
        wsSafety.Range("A1").Value = "該当するデータはありませんでした。"
        wsSafety.Columns("A").AutoFit
    End If

    Application.DisplayAlerts = oldAlerts
End Sub
