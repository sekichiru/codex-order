Option Explicit
Option Private Module

Public Sub Run(ByVal hostWb As Workbook)
    Dim guard As cInfra_AppStateGuard: Set guard = New cInfra_AppStateGuard
    Dim sw As cInfra_Stopwatch: Set sw = New cInfra_Stopwatch
    Dim trace As cInfra_TraceStack: Set trace = New cInfra_TraceStack

    Dim settings As cAdp_SettingsRepo: Set settings = New cAdp_SettingsRepo
    settings.Init hostWb

    Dim csvReader As cAdp_CsvOpenTextReader: Set csvReader = New cAdp_CsvOpenTextReader

    Dim masterReader As cAdp_MasterSheetReader: Set masterReader = New cAdp_MasterSheetReader
    masterReader.Init hostWb

    Dim mastersLoader As cAdp_MastersLoader: Set mastersLoader = New cAdp_MastersLoader
    mastersLoader.Init masterReader

    Dim outFactory As cAdp_OutputWorkbookFactory: Set outFactory = New cAdp_OutputWorkbookFactory
    Dim safety As cInfra_SafetySheet: Set safety = New cInfra_SafetySheet

    Dim writer As cAdp_ExcelTableWriter: Set writer = New cAdp_ExcelTableWriter
    writer.Init settings

    ' Core
    Dim evaluator As cCore_LeadTimeEvaluator: Set evaluator = New cCore_LeadTimeEvaluator
    Dim matcher As cCore_KeywordMatcher: Set matcher = New cCore_KeywordMatcher
    Dim top50Svc As cCore_Top50Service: Set top50Svc = New cCore_Top50Service
    Dim dupeSvc As cCore_DuplicateService: Set dupeSvc = New cCore_DuplicateService
    Dim priceSvc As cCore_UnitPriceService: Set priceSvc = New cCore_UnitPriceService

    ' Reports (Plugins)
    Dim rptTop50 As cRpt_Top50: Set rptTop50 = New cRpt_Top50: rptTop50.Init top50Svc
    Dim rptOrder As cRpt_OrderIssues: Set rptOrder = New cRpt_OrderIssues: rptOrder.Init evaluator
    Dim rptShort As cRpt_KeywordReport: Set rptShort = New cRpt_KeywordReport: rptShort.Init matcher, SH_OUT_SHORT, "tblShortage", SH_MST_SHORT
    Dim rptAtten As cRpt_KeywordReport: Set rptAtten = New cRpt_KeywordReport: rptAtten.Init matcher, SH_OUT_ATTEN, "tblAttention", SH_MST_ATTEN
    Dim rptPrice As cRpt_UnitPrice: Set rptPrice = New cRpt_UnitPrice: rptPrice.Init priceSvc
    Dim rptDupe As cRpt_Duplicates: Set rptDupe = New cRpt_Duplicates: rptDupe.Init dupeSvc

    Dim pipeline As cApp_ReportPipeline: Set pipeline = New cApp_ReportPipeline
    pipeline.Init trace
    pipeline.Add rptTop50
    pipeline.Add rptOrder
    pipeline.Add rptShort
    pipeline.Add rptAtten
    pipeline.Add rptPrice
    pipeline.Add rptDupe

    Dim usecase As cApp_RunMisorderPrevention: Set usecase = New cApp_RunMisorderPrevention
    usecase.Init guard, sw, trace, settings, csvReader, mastersLoader, outFactory, safety, writer, pipeline
    usecase.Execute
End Sub
