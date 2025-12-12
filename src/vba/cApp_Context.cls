Option Explicit

Private mCsv As cAdp_CsvData
Private mMasters As cAdp_Masters
Private mOutWb As Workbook
Private mWriter As cAdp_ExcelTableWriter
Private mTrace As cInfra_TraceStack

Public Sub Init(ByVal csv As cAdp_CsvData, ByVal masters As cAdp_Masters, ByVal outWb As Workbook, _
                ByVal writer As cAdp_ExcelTableWriter, ByVal trace As cInfra_TraceStack)
    Set mCsv = csv
    Set mMasters = masters
    Set mOutWb = outWb
    Set mWriter = writer
    Set mTrace = trace
End Sub

Public Property Get Csv() As cAdp_CsvData: Set Csv = mCsv: End Property
Public Property Get Masters() As cAdp_Masters: Set Masters = mMasters: End Property
Public Property Get OutWorkbook() As Workbook: Set OutWorkbook = mOutWb: End Property
Public Property Get Writer() As cAdp_ExcelTableWriter: Set Writer = mWriter: End Property
Public Property Get Trace() As cInfra_TraceStack: Set Trace = mTrace: End Property

Public Function Sheet(ByVal name As String) As Worksheet
    Set Sheet = mOutWb.Worksheets(name)
End Function
