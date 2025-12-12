Option Explicit

Private mOrderDay As Object
Private mIrregular As Object
Private mHoliday As Object
Private mYearEnd As Object
Private mRouteWeek As Object
Private mRouteSale As Object
Private mCustWeek As Object
Private mCustSaleDate As Object
Private mOrderProduct As Object
Private mSpecialPermit As Object

Private mSuppliers As Object
Private mTop50 As Object

Private mShortage As Variant
Private mAttention As Variant
Private mSpecialCustNames As Variant

Friend Sub InitEmpty()
    Set mOrderDay = NewDictText()
    Set mIrregular = NewDictText()
    Set mHoliday = NewDictText()
    Set mYearEnd = NewDictText()
    Set mRouteWeek = NewDictText()
    Set mRouteSale = NewDictText()
    Set mCustWeek = NewDictText()
    Set mCustSaleDate = NewDictText()
    Set mOrderProduct = NewDictText()
    Set mSpecialPermit = NewDictText()

    Set mSuppliers = NewDictText()
    Set mTop50 = NewDictText()

    mShortage = Array()
    mAttention = Array()
    mSpecialCustNames = Array()
End Sub

Private Function NewDictText() As Object
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    Set NewDictText = d
End Function

Public Property Get OrderDay() As Object: Set OrderDay = mOrderDay: End Property
Public Property Get Irregular() As Object: Set Irregular = mIrregular: End Property
Public Property Get Holiday() As Object: Set Holiday = mHoliday: End Property
Public Property Get YearEnd() As Object: Set YearEnd = mYearEnd: End Property
Public Property Get RouteWeek() As Object: Set RouteWeek = mRouteWeek: End Property
Public Property Get RouteSale() As Object: Set RouteSale = mRouteSale: End Property
Public Property Get CustWeek() As Object: Set CustWeek = mCustWeek: End Property
Public Property Get CustSaleDate() As Object: Set CustSaleDate = mCustSaleDate: End Property
Public Property Get OrderProduct() As Object: Set OrderProduct = mOrderProduct: End Property
Public Property Get SpecialPermit() As Object: Set SpecialPermit = mSpecialPermit: End Property

Public Property Get Suppliers() As Object: Set Suppliers = mSuppliers: End Property
Public Property Get Top50() As Object: Set Top50 = mTop50: End Property

Public Property Get ShortageKeywords() As Variant: ShortageKeywords = mShortage: End Property
Public Property Get AttentionKeywords() As Variant: AttentionKeywords = mAttention: End Property
Public Property Get SpecialCustNames() As Variant: SpecialCustNames = mSpecialCustNames: End Property

Friend Property Let _Shortage(ByVal v As Variant): mShortage = v: End Property
Friend Property Let _Attention(ByVal v As Variant): mAttention = v: End Property
Friend Property Let _SpecialCustNames(ByVal v As Variant): mSpecialCustNames = v: End Property
