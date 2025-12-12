Option Explicit

Private mHeader As Variant
Private mData As Variant
Private mWb As Workbook
Private mOpenedByMacro As Boolean

Friend Sub Init(ByVal header As Variant, ByVal data As Variant, ByVal wb As Workbook, ByVal openedByMacro As Boolean)
    mHeader = header
    mData = data
    Set mWb = wb
    mOpenedByMacro = openedByMacro
End Sub

Public Property Get Header() As Variant: Header = mHeader: End Property
Public Property Get Data() As Variant: Data = mData: End Property

Public Sub Dispose()
    On Error Resume Next
    If Not mWb Is Nothing And mOpenedByMacro Then mWb.Close SaveChanges:=False
End Sub
