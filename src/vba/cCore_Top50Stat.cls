Option Explicit

Private mQty As Long
Private mMaxDate As Date
Private mMinSlip As Double
Private mInit As Boolean

Public Sub Add(ByVal qty As Long, ByVal ordDate As Date, ByVal slip As Double)
    If Not mInit Then
        mQty = qty
        mMaxDate = ordDate
        mMinSlip = slip
        mInit = True
        Exit Sub
    End If

    mQty = mQty + qty

    If ordDate > mMaxDate Then
        mMaxDate = ordDate
        mMinSlip = slip
    ElseIf ordDate = mMaxDate Then
        If slip < mMinSlip Then mMinSlip = slip
    End If
End Sub

Public Property Get Qty() As Long: Qty = mQty: End Property
Public Property Get MaxDate() As Date: MaxDate = mMaxDate: End Property
Public Property Get MinSlip() As Double: MinSlip = mMinSlip: End Property
