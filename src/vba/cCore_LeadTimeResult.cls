Option Explicit

Private mRule As String
Private mSaleAdj As Date
Private mWk As Long
Private mMinDays As Long
Private mActual As Long

Public Sub Init(ByVal rule As String, ByVal saleAdj As Date, ByVal wk As Long, ByVal minDays As Long, ByVal actual As Long)
    mRule = rule
    mSaleAdj = saleAdj
    mWk = wk
    mMinDays = minDays
    mActual = actual
End Sub

Public Property Get RuleName() As String: RuleName = mRule: End Property
Public Property Get SaleAdjusted() As Date: SaleAdjusted = mSaleAdj: End Property
Public Property Get WeekdayCode() As Long: WeekdayCode = mWk: End Property
Public Property Get MinDays() As Long: MinDays = mMinDays: End Property
Public Property Get ActualDays() As Long: ActualDays = mActual: End Property
