Option Explicit

Private mWb As Workbook

Public Sub Init(ByVal wb As Workbook)
    Set mWb = wb
End Sub

Public Function GetCsvPath() As String
    Dim ws As Worksheet
    Set ws = mWb.Worksheets(SH_SETTINGS)

    Dim p As String: p = Trim$(CStr(ws.Range("B2").Value))
    If Len(p) = 0 Then Err.Raise 53, , "設定シート(B2)にCSVパスが指定されていません。"
    GetCsvPath = p
End Function

Public Function IsFilterEnabled() As Boolean
    On Error GoTo EH
    IsFilterEnabled = (mWb.Worksheets(SH_SETTINGS).Range("B1").Value = 1)
    Exit Function
EH:
    IsFilterEnabled = False
End Function
