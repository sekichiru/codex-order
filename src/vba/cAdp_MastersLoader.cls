Option Explicit

Private mReader As cAdp_MasterSheetReader

Public Sub Init(ByVal reader As cAdp_MasterSheetReader)
    Set mReader = reader
End Sub

Public Function LoadAll(ByVal trace As cInfra_TraceStack) As cAdp_Masters
    Dim m As cAdp_Masters: Set m = New cAdp_Masters
    m.InitEmpty

    mReader.LoadSimpleWeek m.OrderDay, SH_MST_WEEK
    mReader.LoadSimpleDate m.YearEnd, SH_MST_DATE

    mReader.LoadGridHeader m.Irregular, SH_MST_IRREGULAR, 1, 4, 7, False, m.Suppliers
    mReader.LoadGridHeader m.RouteWeek, SH_MST_ROUTE_WEEK, 1, 3, 7, False
    mReader.LoadGridHeader m.OrderProduct, SH_MST_PROD_WEEK, 1, 4, 7, False

    mReader.LoadGridHeader m.Holiday, SH_MST_HOLIDAY, 1, 4, -1, True, m.Suppliers
    mReader.LoadGridHeader m.RouteSale, SH_MST_ROUTE_SALE, 1, 4, -1, True

    mReader.LoadGridPartial m.CustWeek, SH_MST_CUST_WEEK, 1, 4, 7, False
    mReader.LoadGridPartial m.CustSaleDate, SH_MST_CUST_SALE, 1, 4, -1, True
    mReader.LoadGridPartial m.SpecialPermit, SH_MST_SPECIAL, 1, 3, -1, True

    mReader.LoadTop50Master m.Top50
    m._Shortage = mReader.LoadList(SH_MST_SHORT, "A1", True)
    m._Attention = mReader.LoadList(SH_MST_ATTEN, "A1", True)

    Dim raw As Variant: raw = Split(SPECIAL_CUST_NAMES, ",")
    Dim i As Long
    For i = LBound(raw) To UBound(raw)
        raw(i) = Trim$(CStr(raw(i)))
    Next
    m._SpecialCustNames = raw

    Set LoadAll = m
End Function
