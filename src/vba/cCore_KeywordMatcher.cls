Option Explicit

Public Function TryMatch(ByVal text As String, ByVal keywords As Variant, ByRef matched As String) As Boolean
    matched = vbNullString
    If IsEmpty(keywords) Then Exit Function

    Dim t As String: t = NormalizeKeyword(text)
    Dim k As Variant
    For Each k In keywords
        If Len(k) > 0 And InStr(1, t, CStr(k)) > 0 Then
            matched = CStr(k)
            TryMatch = True
            Exit Function
        End If
    Next
End Function
