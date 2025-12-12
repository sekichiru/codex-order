Option Explicit
Option Private Module

Public Enum CsvCol
    Code = 1
    CustCode = 2
    CustName = 3
    OrderDate = 4
    SalesDate = 5
    FilterFlag = 6
    HiddenCol = 7
    ProdCode = 8
    JanCode = 9
    ProdName = 10
    QtyHistory = 11
    UnitPrice1 = 12
    UnitPrice2 = 13
    PriceDiff = 14
    OrderNum = 15
    SuppCode = 16
    DirectFlagCol = 17
    RouteCode = 18
End Enum

Public Type ValidationContextT
    OrderDate   As Date
    SalesDate   As Date
    CustName    As String
    SuppCode    As String
    RouteCode   As String
    ProdCode    As String
    ProdName    As String
    FilterFlag  As Long

    SaleAdj     As Date
    WkStr       As String
    SaleStr     As String
    ActualDays  As Long
End Type
