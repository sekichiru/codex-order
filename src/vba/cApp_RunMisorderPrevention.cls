Option Explicit

Private mGuard As cInfra_AppStateGuard
Private mSw As cInfra_Stopwatch
Private mTrace As cInfra_TraceStack

Private mSettings As cAdp_SettingsRepo
Private mCsvReader As cAdp_CsvOpenTextReader
Private mMastersLoader As cAdp_MastersLoader
Private mOutFactory As cAdp_OutputWorkbookFactory
Private mSafety As cInfra_SafetySheet
Private mWriter As cAdp_ExcelTableWriter
Private mPipeline As cApp_ReportPipeline

Public Sub Init(ByVal guard As cInfra_AppStateGuard, ByVal sw As cInfra_Stopwatch, ByVal trace As cInfra_TraceStack, _
                ByVal settings As cAdp_SettingsRepo, ByVal csvReader As cAdp_CsvOpenTextReader, _
                ByVal mastersLoader As cAdp_MastersLoader, ByVal outFactory As cAdp_OutputWorkbookFactory, _
                ByVal safety As cInfra_SafetySheet, ByVal writer As cAdp_ExcelTableWriter, _
                ByVal pipeline As cApp_ReportPipeline)
    Set mGuard = guard
    Set mSw = sw
    Set mTrace = trace
    Set mSettings = settings
    Set mCsvReader = csvReader
    Set mMastersLoader = mastersLoader
    Set mOutFactory = outFactory
    Set mSafety = safety
    Set mWriter = writer
    Set mPipeline = pipeline
End Sub

Public Sub Execute()
    Dim csv As cAdp_CsvData
    Dim masters As cAdp_Masters
    Dim wbOut As Workbook
    Dim ctx As cApp_Context

    On Error GoTo EH

    mTrace.Enter "UseCase.Execute"
    mGuard.Begin
    mSw.Start

    mTrace.Enter "LoadMasters"
    Set masters = mMastersLoader.LoadAll(mTrace)
    mTrace.Leave

    mTrace.Enter "LoadCsv"
    Set csv = mCsvReader.Read(mSettings.GetCsvPath, mTrace)
    mTrace.Leave

    mTrace.Enter "CreateOutput"
    Set wbOut = mOutFactory.CreateOutputWorkbook
    mSafety.Attach wbOut, "Processing..."
    mTrace.Leave

    Set ctx = New cApp_Context
    ctx.Init csv, masters, wbOut, mWriter, mTrace

    mTrace.Enter "RunReports"
    mPipeline.RunAll ctx
    mTrace.Leave

    mTrace.Enter "Finalize"
    mSafety.Finalize wbOut, "Processing...", "結果なし"
    ResetAllSheetsSelection wbOut
    mTrace.Leave

    csv.Dispose
    mGuard.Dispose
    mTrace.Leave

    MsgBox "処理完了" & vbCrLf & "時間: " & Format$(mSw.ElapsedSeconds, "0.0") & "秒", vbInformation
    Exit Sub

EH:
    On Error Resume Next
    If Not csv Is Nothing Then csv.Dispose
    If Not wbOut Is Nothing Then wbOut.Close SaveChanges:=False
    mGuard.Dispose
    On Error GoTo 0

    RaiseWithTrace mTrace, Err.Description, Err.Number, "UseCase"
End Sub
