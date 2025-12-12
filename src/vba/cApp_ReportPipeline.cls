Option Explicit

Private mReports As Collection
Private mTrace As cInfra_TraceStack

Private Sub Class_Initialize()
    Set mReports = New Collection
End Sub

Public Sub Init(ByVal trace As cInfra_TraceStack)
    Set mTrace = trace
End Sub

Public Sub Add(ByVal report As IReport)
    mReports.Add report
End Sub

' ★失敗したら止める
Public Sub RunAll(ByVal ctx As cApp_Context)
    Dim v As Variant
    For Each v In mReports
        Dim r As IReport: Set r = v
        Dim name As String: name = TypeName(r)

        On Error GoTo EH
        mTrace.Enter name
        r.Execute ctx
        mTrace.Leave
    Next
    Exit Sub

EH:
    RaiseWithTrace mTrace, Err.Description, Err.Number, "ReportPipeline:" & name
End Sub
