Option Explicit

Public Const MISORDER_PREVENTION_VERSION As String = "2025-12-12.museum.onefunc"

' ★唯一のPublic API
Public Sub Run_MisorderPrevention()
    On Error GoTo EH
    MP_CompositionRoot.Run ThisWorkbook
    Exit Sub
EH:
    MsgBox "エラー発生: " & Err.Description, vbCritical, "MisorderPrevention"
End Sub
