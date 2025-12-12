Option Explicit

Private mNamePart As String
Private mDays As Long

Public Sub Init(ByVal namePart As String, ByVal days As Long)
    mNamePart = namePart
    mDays = days
End Sub

Public Property Get NamePart() As String: NamePart = mNamePart: End Property
Public Property Get Days() As Long: Days = mDays: End Property
