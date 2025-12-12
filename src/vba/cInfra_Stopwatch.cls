Option Explicit
Private mStart As Double

Public Sub Start()
    mStart = Timer
End Sub

Public Function ElapsedSeconds() As Double
    Dim e As Double: e = Timer - mStart
    If e < 0 Then e = e + 86400#
    ElapsedSeconds = e
End Function
