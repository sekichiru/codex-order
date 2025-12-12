Option Explicit

Private mFrames As Collection

Private Sub Class_Initialize()
    Set mFrames = New Collection
End Sub

Public Sub Enter(ByVal frame As String)
    mFrames.Add frame
End Sub

Public Sub Leave()
    If mFrames.Count > 0 Then mFrames.Remove mFrames.Count
End Sub

Public Function FormatStack() As String
    Dim i As Long, s As String
    For i = 1 To mFrames.Count
        s = s & String$(i - 1, " ") & "· " & CStr(mFrames(i)) & vbCrLf
    Next
    If Len(s) > 0 Then s = Left$(s, Len(s) - 2)
    FormatStack = s
End Function
