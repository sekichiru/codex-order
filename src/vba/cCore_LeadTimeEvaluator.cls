Option Explicit

Public Function Evaluate(ByRef ctx As ValidationContextT, ByVal m As cAdp_Masters) As cCore_LeadTimeResult
    ComputeDerived ctx

    Dim rule As String, minDays As Long
    Dim matched As Boolean

    If Check_Generic(m.YearEnd, ctx.SaleStr, ctx.ActualDays, minDays) Then
        rule = RULE_NAME_SALES_DATE: matched = True
    ElseIf Len(ctx.SuppCode) > 0 And Check_Generic(m.Holiday, MakeKey2(ctx.SuppCode, ctx.SaleStr), ctx.ActualDays, minDays) Then
        rule = RULE_NAME_HOLIDAY: matched = True
    ElseIf Len(ctx.RouteCode) > 0 And Check_Generic(m.RouteSale, MakeKey2(ctx.RouteCode, ctx.SaleStr), ctx.ActualDays, minDays) Then
        rule = RULE_NAME_ROUTE_SALE: matched = True
    ElseIf Check_Partial(m.CustSaleDate, ctx.SaleStr, ctx.CustName, ctx.ActualDays, minDays) Then
        rule = RULE_NAME_CUST_SALE: matched = True

    ElseIf Check_Generic(m.OrderDay, ctx.WkStr, ctx.ActualDays, minDays) Then
        rule = RULE_NAME_ORDER_DAY: matched = True
    ElseIf Check_Generic(m.OrderProduct, MakeKey2(ctx.ProdCode, ctx.WkStr), ctx.ActualDays, minDays) Then
        rule = RULE_NAME_ORDER_PRODUCT: matched = True
    ElseIf Len(ctx.SuppCode) > 0 And Check_Generic(m.Irregular, MakeKey2(ctx.SuppCode, ctx.WkStr), ctx.ActualDays, minDays) Then
        rule = RULE_NAME_IRREGULAR: matched = True
    ElseIf Len(ctx.RouteCode) > 0 And Check_Generic(m.RouteWeek, MakeKey2(ctx.RouteCode, ctx.WkStr), ctx.ActualDays, minDays) Then
        rule = RULE_NAME_ROUTE_WEEK: matched = True
    ElseIf Check_Partial(m.CustWeek, ctx.WkStr, ctx.CustName, ctx.ActualDays, minDays) Then
        rule = RULE_NAME_CUST_WEEK: matched = True

    ElseIf Check_Special(m.OrderDay, m.SpecialCustNames, ctx, minDays) Then
        rule = SPECIAL_RULE_NAME: matched = True
    End If

    If matched And IsOverrideAllowed(rule) Then
        If Check_Permit(m.SpecialPermit, ctx.SaleStr, ctx.CustName, ctx.ActualDays) Then matched = False
    End If

    If matched Then
        Dim res As cCore_LeadTimeResult: Set res = New cCore_LeadTimeResult
        res.Init rule, ctx.SaleAdj, CLng(ctx.WkStr), minDays, ctx.ActualDays
        Set Evaluate = res
    Else
        Set Evaluate = Nothing
    End If
End Function

Private Sub ComputeDerived(ByRef ctx As ValidationContextT)
    ctx.SaleAdj = ctx.SalesDate
    If InStr(1, ctx.CustName, EXCEPTION_MARK, vbTextCompare) > 0 Then
        ctx.SaleAdj = DateAdd("d", -1, ctx.SaleAdj)
    End If
    ctx.ActualDays = CLng(ctx.SaleAdj) - CLng(ctx.OrderDate)
    ctx.WkStr = CStr(Weekday(ctx.SaleAdj, vbSunday))
    ctx.SaleStr = CStr(CLng(ctx.SaleAdj))
End Sub

Private Function Check_Generic(ByVal dict As Object, ByVal key As String, ByVal actual As Long, ByRef outMin As Long) As Boolean
    If dict.Exists(key) Then
        outMin = CLng(dict(key))
        If actual < outMin Then Check_Generic = True
    End If
End Function

Private Function Check_Partial(ByVal dict As Object, ByVal primaryKey As String, ByVal name As String, _
                               ByVal actual As Long, ByRef outMin As Long) As Boolean
    If Not dict.Exists(primaryKey) Then Exit Function
    Dim list As Object: Set list = dict(primaryKey)

    Dim i As Long
    For i = 0 To list.Count - 1
        Dim nr As cCore_NameRule: Set nr = list(i)
        If InStr(1, name, nr.NamePart, vbTextCompare) > 0 Then
            outMin = nr.Days
            If actual < outMin Then Check_Partial = True
            Exit Function
        End If
    Next
End Function

Private Function Check_Special(ByVal dict As Object, ByVal specialNames As Variant, _
                               ByRef ctx As ValidationContextT, ByRef outMin As Long) As Boolean
    If ctx.FilterFlag <> TARGET_FILTER_FLAG Then Exit Function
    If ctx.SuppCode <> SPECIAL_SUPP_CODE Then Exit Function
    If Not dict.Exists(ctx.WkStr) Then Exit Function

    Dim k As Variant
    For Each k In specialNames
        If Len(k) > 0 And InStr(1, ctx.CustName, k, vbTextCompare) > 0 Then
            outMin = CLng(dict(ctx.WkStr)) + 1
            If ctx.ActualDays < outMin Then Check_Special = True
            Exit Function
        End If
    Next
End Function

Private Function IsOverrideAllowed(ByVal rule As String) As Boolean
    IsOverrideAllowed = (rule = RULE_NAME_ROUTE_SALE Or rule = RULE_NAME_CUST_SALE Or _
                         rule = RULE_NAME_ROUTE_WEEK Or rule = RULE_NAME_CUST_WEEK)
End Function

Private Function Check_Permit(ByVal dict As Object, ByVal dateKey As String, ByVal name As String, ByVal actual As Long) As Boolean
    If Not dict.Exists(dateKey) Then Exit Function
    Dim list As Object: Set list = dict(dateKey)

    Dim i As Long
    For i = 0 To list.Count - 1
        Dim nr As cCore_NameRule: Set nr = list(i)
        If InStr(1, name, nr.NamePart, vbTextCompare) > 0 Then
            If actual >= nr.Days Then Check_Permit = True
            Exit Function
        End If
    Next
End Function
