Option Explicit

Private mSaved As Boolean
Private mState As Variant

Public Sub Begin()
    If mSaved Then Exit Sub
    mState = Array(Application.ScreenUpdating, Application.EnableEvents, Application.Calculation, Application.DisplayAlerts)
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.DisplayAlerts = False
    mSaved = True
End Sub

Public Sub Dispose()
    If Not mSaved Then Exit Sub
    Application.ScreenUpdating = mState(0)
    Application.EnableEvents = mState(1)
    Application.Calculation = mState(2)
    Application.DisplayAlerts = mState(3)
    mSaved = False
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    Dispose
End Sub
