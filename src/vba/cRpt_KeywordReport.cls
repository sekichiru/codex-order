Option Explicit
Implements IReport

Private mMatcher As cCore_KeywordMatcher
Private mSheetName As String
Private mTableName As String
Private mMasterSheetName As String
Private mKeywords As Variant
Private mLoaded As Boolean

Public Sub Init(ByVal matcher As cCore_KeywordMatcher, ByVal sheetName As String, ByVal tableName As String, ByVal masterSheetName As String)
    Set mMatcher = matcher
    mSheetName = sheetName
    mTableName = tableName
    mMasterSheetName = masterSheetName
End Sub

Private Sub EnsureKeywordsLoaded(ByVal ctx As cApp_Context)
    If mLoaded Then Exit Sub
    If mMasterSheetName = SH_MST_SHORT Then
        mKeywords = ctx.Masters.ShortageKeywords
    ElseIf mMasterSheetName = SH_MST_ATTEN Then
        mKeywords = ctx.Masters.AttentionKeywords
    Else
        mKeywords = Array()
    End If
    mLoaded = True
End Sub

Private Sub IReport_Execute(ByVal ctx As cApp_Context)
    EnsureKeywordsLoaded ctx

    Dim ws As Worksheet: Set ws = ctx.Sheet(mSheetName)
    Dim arr As Variant: arr = ctx.Csv.Data
    Dim headers As Variant: headers = ctx.Csv.Header

    Dim hits As Object: Set hits = CreateObject("System.Collections.ArrayList")
    Dim nRows As Long: nRows = UBound(arr, 1)

    Dim r As Long
    For r = 2 To nRows
        Dim matched As String
        If mMatcher.TryMatch(CStr(arr(r, CsvCol.ProdName)), mKeywords, matched) Then
            hits.Add Array(r, matched)
        End If
    Next

    Dim cnt As Long: cnt = hits.Count
    Dim outHeader As Variant, outData As Variant

    If cnt > 0 Then
        outHeader = ExtendHeaders(headers, Array("一致キーワード"))
        ReDim outData(1 To cnt, 1 To UBound(outHeader))

        Dim cols As Long: cols = UBound(headers)
        Dim dateSet As Object: Set dateSet = BuildColSet(Array(CsvCol.OrderDate, CsvCol.SalesDate))

        Dim i As Long
        For i = 0 To cnt - 1
            Dim it As Variant: it = hits(i)
            Dim srcRow As Long: srcRow = CLng(it(0))

            ' ★1関数に集約：行コピー＋日付Parse
            CopyCsvRowToOut arr, srcRow, outData, i + 1, 1, cols, dateSet

            outData(i + 1, cols + 1) = it(1)
        Next
    Else
        outHeader = headers
        outData = Empty
    End If

    Dim opt As cAdp_StyleOptions: Set opt = New cAdp_StyleOptions
    opt.TableName = mTableName
    opt.DateColumns = Array(CsvCol.OrderDate, CsvCol.SalesDate)
    opt.JanColumn = CsvCol.JanCode
    opt.FilterF1 = True
    opt.FilterK = True
    opt.SortDescCol = CsvCol.OrderDate
    opt.SortAscCol = CsvCol.Code
    opt.HideSheetIfEmpty = True

    ctx.Writer.Write ws, opt, outHeader, outData, cnt
End Sub
