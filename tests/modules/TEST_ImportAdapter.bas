Attribute VB_Name = "TEST_ImportAdapter"

Option Explicit
Option Private Module

'
'==============================================================================
' MODULE: TEST_ImportAdapter
'==============================================================================
' PURPOSE
'   DATA-REJECT-01 in the test build: the import adapter WB_Import, driven
'   through WB_ImportBytes with the committed fixtures (no file is read,
'   W10)
'
' WHY THIS EXISTS
'   The all-or-nothing import holds only if the adapter, not just the core,
'   leaves the accepted dataset and its areas unchanged
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   After the core checks of every variant (TEST_Import):
'     - the accepted variant is imported and its Import, Reconciliation and
'       Run areas are checked against the expected file
'     - each rejected variant must leave the accepted dataset and its areas
'       unchanged, mark the result sheets STALE and the run FAILED, and log
'       the rejection
'     - the preflight of WB_Import must report a missing name and a missing
'       attestation, and an import with a missing name must write nothing
'     - at the capacity boundary, an import whose tables fit exactly is
'       accepted, and one row fewer fails before anything is committed or
'       written, for an accepted and for a rejected import
'
' ERROR POLICY
'   A VBA error in a check is raised as vbObjectError + 6 after the inputs,
'   the removed name and the row limit are restored
'
' DEPENDENCIES
'   TEST_Import, TEST_Harness, TEST_Expected, TEST_Fixtures,
'   WB_ImportAdapter, PREPAY_Dataset, CORE_Csv, CORE_Parse
'
' NOTES
'   State: sets the run settings and Controls_Totals of the test build for
'   the run and restores them on every exit path, with any name it removed
'   and the row limit of the capacity check. The Import, Findings,
'   Reconciliation and Log areas keep what the last import wrote
'
' UPDATED
'   2026-12-05
'==============================================================================

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const CASE_ID       As String = "DATA-REJECT-01"        'Case of the register
    Private Const SEP           As String = "; "                    'Row separator of table text
    Private Const SOURCE        As String = "TEST_ImportAdapter"    'Error source

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    Private mStep               As String       'Step running, named in an error message
    Private mRemovedName        As String       'Name removed by a check, "" when none
    Private mRemovedRefersTo    As String       'Its RefersTo, to put it back


'
'------------------------------------------------------------------------------
'
'                                  ENTRY POINT
'
'------------------------------------------------------------------------------
'

Public Sub TEST_DataReject01()

'
'------------------------------------------------------------------------------
'                              RUN DATA-REJECT-01
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every check of DATA-REJECT-01 through the import adapter
'
' WHY THIS EXISTS
'   The harness entry of the case (TEST_Harness registry)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs the core checks, saves and sets the inputs, runs the adapter
'   checks, then restores the inputs, any removed name and the row limit
'
' ERROR POLICY
'   Raises vbObjectError + 6 with the failed step after restoring
'
' DEPENDENCIES
'   TEST_Import.TEST_ImportCase, CheckImports, CheckPreflight,
'   CheckCapacity, RestoreInputs, RestoreName, WB_ImportSetRowLimit
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "TEST_ImportAdapter.TEST_DataReject01"

    Dim Saved               As Variant      'Inputs saved before the run
    Dim Failure             As String       'Error of a check, "" when none

'------------------------------------------------------------------------------
' RUN CORE CHECKS
'------------------------------------------------------------------------------
    'Check every variant in the core first
        mStep = "core checks"
        TEST_Import.TEST_ImportCase CASE_ID
    'Save the inputs before changing them
        mStep = "saving the inputs"
        Saved = SaveInputs()

'------------------------------------------------------------------------------
' ENABLE RESTORE
'------------------------------------------------------------------------------
    'Restore on every exit path from here
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' RUN ADAPTER CHECKS
'------------------------------------------------------------------------------
    'Set the case inputs
        mStep = "setting the inputs"
        SetInputs
    'Check the imports, the preflight and the capacity boundary
        CheckImports
        CheckPreflight
        CheckCapacity

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Restore the row limit, any removed name and the inputs
        On Error GoTo 0
        WB_ImportSetRowLimit 0
        RestoreName
        RestoreInputs Saved
    'Report a failed step
        If Len(Failure) > 0 Then
            Err.Raise vbObjectError + 6, SOURCE, _
                Failure
        End If
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Keep the error with its step, then restore
        Failure = "VBA error " & Err.Number & " at " & mStep & ": " & Err.Description
        Resume SafeExit

End Sub

Private Sub CheckImports()
    Dim Errors As Long, RunA As String, Before As String, Variants As Variant, Name As Variant, V As String
    Dim Sheet As Variant, RunId As String, Logged As Variant
    mStep = "accepted import"
    Errors = ImportVariant("accepted")
    TEST_Harness.TEST_CheckTrue "accepted import has no error", Errors = 0
    RunA = PREPAY_DatasetRunId()
    TEST_Harness.TEST_CheckEqual "dataset run ID", RunA, NamedText("Run_ID")
    TEST_Harness.TEST_CheckTrue "run ID form", RunA Like "IMPORT-########-######*"
    TEST_Harness.TEST_CheckEqual "Run_Status", Left$(NamedText("Run_Status"), Len(StatusPrefix("CURRENT", RunA))), _
        StatusPrefix("CURRENT", RunA)
    For Each Sheet In Array("Import", "Findings", "Reconciliation")
        TEST_Harness.TEST_CheckEqual Sheet & "_Status", Left$(NamedText(Sheet & "_Status"), Len(StatusPrefix("CURRENT", RunA))), _
            StatusPrefix("CURRENT", RunA)
    Next Sheet
    mStep = "accepted areas"
    CheckAccepted
    mStep = "snapshot"
    Before = Snapshot()
    Variants = Array("invalid-loans", "invalid-panel", "invalid-rates")
    For Each Name In Variants
        V = "/variants/" & Name
        mStep = Name & " import"
        Errors = ImportVariant(CStr(Name))
        mStep = Name & " checks"
        RunId = NamedText("Run_ID")
        TEST_Harness.TEST_CheckEqual Name & " errors", CStr(Errors), CStr(TEST_Expected.TEST_Count(CASE_ID, V & "/errors"))
        TEST_Harness.TEST_CheckTrue Name & " has its own run ID", RunId <> RunA And Len(RunId) > 0
        TEST_Harness.TEST_CheckEqual Name & " leaves the dataset and its areas", Snapshot(), Before
        TEST_Harness.TEST_CheckEqual Name & " Run_Status", Left$(NamedText("Run_Status"), Len(StatusPrefix("FAILED", RunId))), _
            StatusPrefix("FAILED", RunId)
        TEST_Harness.TEST_CheckEqual Name & " Findings_Status", _
            Left$(NamedText("Findings_Status"), Len(StatusPrefix("CURRENT", RunId))), StatusPrefix("CURRENT", RunId)
        For Each Sheet In Array("Calibration", "Backtest", "CashFlows", "EVE", "Gap", "Measures")
            TEST_Harness.TEST_CheckEqual Name & " " & Sheet & "_Status", _
                Left$(NamedText(Sheet & "_Status"), Len(StatusPrefix("STALE", RunId))), StatusPrefix("STALE", RunId)
        Next Sheet
        TEST_Harness.TEST_CheckEqual Name & " first finding", FirstFinding(), _
            TEST_Expected.TEST_Value(CASE_ID, V & "/errors/0/2") & ":" & _
            TEST_Expected.TEST_Value(CASE_ID, V & "/errors/0/0") & ":" & TEST_Expected.TEST_Value(CASE_ID, V & "/errors/0/1")
        Logged = LastLogRow()
        TEST_Harness.TEST_CheckEqual Name & " log row", Logged(1) & ":" & Logged(2) & ":" & Logged(5) & ":" & Logged(7), _
            RunId & ":IMPORT:REJECTED:Y"
    Next Name
End Sub

Private Sub CheckAccepted()
    'Import_Counts, Import_Outcomes, Reconciliation_Totals and
    'Reconciliation_Controls of the accepted variant.
    Dim V As String, Want As String, I As Long, File As String, Item As String, N As Long, Key As String
    Dim Parts As Variant, Path As String, Items() As String
    V = "/variants/accepted"
    mStep = "Import_Counts"
    Path = V & "/counts"
    For I = 0 To TEST_Expected.TEST_Count(CASE_ID, Path) - 1
        File = TEST_Expected.TEST_Key(CASE_ID, Path, I)
        Item = Path & "/" & File
        If I > 0 Then Want = Want & SEP
        Want = Want & File & ":" & TEST_Expected.TEST_Value(CASE_ID, V & "/sizes/" & File) & ":" & _
               TEST_Expected.TEST_Value(CASE_ID, V & "/fingerprints/" & File) & ":" & _
               TEST_Expected.TEST_Value(CASE_ID, Item & "/rows_read") & ":" & _
               TEST_Expected.TEST_Value(CASE_ID, Item & "/rows_accepted") & ":" & _
               TEST_Expected.TEST_Value(CASE_ID, Item & "/rows_outside_window") & ":" & _
               TEST_Expected.TEST_Value(CASE_ID, Item & "/loans")
    Next I
    TEST_Harness.TEST_CheckEqual "Import_Counts", TableText("Import_Counts", ":", False), Want
    mStep = "Import_Outcomes"
    Path = V & "/import_outcomes"
    N = TEST_Expected.TEST_Count(CASE_ID, Path)
    ReDim Items(1 To N)
    For I = 1 To N
        Key = TEST_Expected.TEST_Key(CASE_ID, Path, I - 1)
        Parts = Split(Key, "|")
        Items(I) = Join(Parts, ":") & ":" & TEST_Expected.TEST_Value(CASE_ID, Path & "/" & Key & "/loan_months") & ":" & _
                   CORE_DecimalText(Exact(TEST_Expected.TEST_Value(CASE_ID, Path & "/" & Key & "/balance")))
    Next I
    TEST_Harness.TEST_CheckEqual "Import_Outcomes", TableText("Import_Outcomes", ":", True), JoinSorted(Items, N)
    mStep = "Reconciliation"
    TEST_Harness.TEST_CheckEqual "Reconciliation_Totals", TableText("Reconciliation_Totals", ":", False), _
        ResultText(PREPAY_DatasetResult("totals"))
    TEST_Harness.TEST_CheckEqual "Reconciliation_Controls", TableText("Reconciliation_Controls", ":", False), _
        ResultText(PREPAY_DatasetResult("comparisons"))
    TEST_Harness.TEST_CheckEqual "Reconciliation_Controls rows", CStr(TableRows("Reconciliation_Controls")), _
        TEST_Expected.TEST_Value(CASE_ID, V & "/comparison_count")
    mStep = "Findings_Summary"
    TEST_Harness.TEST_CheckEqual "Findings_Summary", TableText("Findings_Summary", ":", False), _
        "W02:WARNING:1; W04:WARNING:2"
End Sub

'
'------------------------------------------------------------------------------
'
'                            PREFLIGHT AND CAPACITY
'
'------------------------------------------------------------------------------
'

Private Sub CheckPreflight()

'
'------------------------------------------------------------------------------
'                       CHECK THE PREFLIGHT OF WB_IMPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Checks that the preflight passes on a set-up workbook and reports a
'   missing name or attestation, and that an import with a missing name
'   writes nothing
'
' WHY THIS EXISTS
'   WB_Import must check every used name before it reads a file (workbook
'   contract, defined names); the source order of WB_Import is pinned by
'   the tests of tools/test_workbook_tools.py
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Removes Import_Counts and puts it back; sets the attestation to N and
'   back to Y
'
' ERROR POLICY
'   A VBA error propagates; TEST_DataReject01 puts the name back
'
' DEPENDENCIES
'   WB_ImportPreflight, ImportVariant, RemoveName, RestoreName
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "TEST_ImportAdapter.CheckPreflight"

    Dim RunBefore           As String       'Accepted run ID before the import
    Dim LogBefore           As Variant      'Last Log row before the import
    Dim LogAfter            As Variant      'Last Log row after the import

'------------------------------------------------------------------------------
' CHECK A SET-UP WORKBOOK
'------------------------------------------------------------------------------
    'Expect no reason on the workbook as set up
        mStep = "preflight"
        TEST_Harness.TEST_CheckEqual "preflight passes", WB_ImportPreflight(), vbNullString

'------------------------------------------------------------------------------
' CHECK A MISSING NAME
'------------------------------------------------------------------------------
    'Expect the missing name to be reported
        mStep = "preflight without Import_Counts"
        RemoveName "Import_Counts"
        TEST_Harness.TEST_CheckEqual "preflight reports a missing name", WB_ImportPreflight(), _
            "The workbook is not set up for an import: Name Import_Counts is missing."
    'Expect an import with the name missing to change and log nothing
        RunBefore = PREPAY_DatasetRunId()
        LogBefore = LastLogRow()
        TEST_Harness.TEST_CheckEqual "import without a name fails", CStr(ImportVariant("accepted")), "-1"
        LogAfter = LastLogRow()
        TEST_Harness.TEST_CheckEqual "import without a name keeps the dataset", PREPAY_DatasetRunId(), RunBefore
        TEST_Harness.TEST_CheckEqual "import without a name logs nothing", Join(LogAfter, ":"), Join(LogBefore, ":")
    'Put the name back
        RestoreName

'------------------------------------------------------------------------------
' CHECK A MISSING ATTESTATION
'------------------------------------------------------------------------------
    'Expect the attestation to be required
        mStep = "preflight without attestation"
        SetText NamedRange("cfg_timely_reporting_attested"), "N"
        TEST_Harness.TEST_CheckEqual "preflight requires the attestation", WB_ImportPreflight(), _
            "Set timely_reporting_attested to Y on Settings before an import."
        SetText NamedRange("cfg_timely_reporting_attested"), "Y"

End Sub

Private Sub CheckCapacity()

'
'------------------------------------------------------------------------------
'                  CHECK THE CAPACITY BOUNDARY OF THE IMPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Checks that an import whose tables end exactly on the last usable row
'   is accepted, and that one row fewer fails before anything is committed
'   or written, for an accepted and for a rejected import. Also checks that
'   a validation that raises drops the dataset the failure left prepared
'
' WHY THIS EXISTS
'   A table that would exceed its sheet fails the operation before anything
'   is written (workbook contract, layout); the accepted dataset and every
'   table must then be unchanged
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Measures the last row each import writes with no limit, then lowers the
'   limit with WB_ImportSetRowLimit to that row and to one row less
'
' ERROR POLICY
'   A VBA error propagates; TEST_DataReject01 restores the limit
'
' DEPENDENCIES
'   ImportVariant, LastWrittenRow, Snapshot, FindingsText, LastLogRow,
'   FacadeError, WB_ImportSetRowLimit
'
' NOTES
'   The limit stands for the 1,048,576 rows of a sheet, which a test cannot
'   reach without enlarging the used range of the sheet
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "TEST_ImportAdapter.CheckCapacity"

    Dim Need                As Long         'Last row the accepted import writes
    Dim NeedRejected        As Long         'Last row the rejected import writes
    Dim Before              As String       'Dataset and areas before an import
    Dim FindingsBefore      As String       'Findings tables before an import
    Dim RunBefore           As String       'Accepted run ID before an import
    Dim RunId               As String       'Run ID of the failed import
    Dim Logged              As Variant      'Last Log row

'------------------------------------------------------------------------------
' MEASURE
'------------------------------------------------------------------------------
    'Measure the rejected import, then the accepted one, with no limit
        mStep = "capacity: measuring"
        WB_ImportSetRowLimit 0
        TEST_Harness.TEST_CheckEqual "rejected import without limit", CStr(ImportVariant("invalid-loans") > 0), "True"
        NeedRejected = LastWrittenRow(Array("Findings_Rows", "Findings_Summary"))
        TEST_Harness.TEST_CheckEqual "accepted import without limit", CStr(ImportVariant("accepted")), "0"
        Need = LastWrittenRow(Array("Findings_Rows", "Findings_Summary", "Import_Lineage", "Import_Counts", _
            "Import_Outcomes", "Reconciliation_Totals", "Reconciliation_Controls"))

'------------------------------------------------------------------------------
' CHECK AN ACCEPTED IMPORT ONE ROW SHORT
'------------------------------------------------------------------------------
    'Expect a failure that keeps the dataset, its areas and the findings
        mStep = "capacity: accepted import one row short"
        Before = Snapshot()
        FindingsBefore = FindingsText()
        RunBefore = PREPAY_DatasetRunId()
        WB_ImportSetRowLimit Need - 1
        TEST_Harness.TEST_CheckEqual "accepted import one row short fails", CStr(ImportVariant("accepted")), "-1"
        RunId = NamedText("Run_ID")
        TEST_Harness.TEST_CheckEqual "one row short keeps the dataset and its areas", Snapshot(), Before
        TEST_Harness.TEST_CheckEqual "one row short keeps the findings", FindingsText(), FindingsBefore
        TEST_Harness.TEST_CheckTrue "one row short has its own run ID", RunId <> RunBefore And Len(RunId) > 0
        TEST_Harness.TEST_CheckEqual "one row short Run_Status", _
            Left$(NamedText("Run_Status"), Len(StatusPrefix("FAILED", RunId))), StatusPrefix("FAILED", RunId)
        TEST_Harness.TEST_CheckEqual "one row short Findings_Status", _
            Left$(NamedText("Findings_Status"), Len(StatusPrefix("FAILED", RunId))), StatusPrefix("FAILED", RunId)
    'Expect the Log to name the capacity stage and the last row
        Logged = LastLogRow()
        TEST_Harness.TEST_CheckEqual "one row short log row", Logged(1) & ":" & Logged(2) & ":" & Logged(5) & ":" & _
            Logged(7), RunId & ":IMPORT:FAILED:Y"
        TEST_Harness.TEST_CheckTrue "one row short log names the capacity", _
            InStr(1, Logged(8), " in capacity: ", vbBinaryCompare) > 0 And _
            InStr(1, Logged(8), "the sheet ends at row " & CStr(Need - 1), vbBinaryCompare) > 0

'------------------------------------------------------------------------------
' CHECK THE DATASET LEFT PREPARED
'------------------------------------------------------------------------------
    'Expect a validation that raises to drop the dataset left prepared
        mStep = "capacity: dataset left prepared"
        TEST_Harness.TEST_CheckTrue "one row short leaves a prepared dataset", _
            Not IsEmpty(PREPAY_StagedResult("counts"))
        TEST_Harness.TEST_CheckEqual "invalid window raises the argument error", CStr(FacadeError("validate")), _
            CStr(vbObjectError + 1002)
        TEST_Harness.TEST_CheckTrue "invalid window drops the prepared dataset", _
            IsEmpty(PREPAY_StagedResult("counts"))
    'Expect the commit to find nothing and to keep the accepted dataset
        TEST_Harness.TEST_CheckEqual "commit after the invalid window is refused", CStr(FacadeError("commit")), _
            CStr(vbObjectError + 1003)
        TEST_Harness.TEST_CheckEqual "refused commit keeps the dataset", PREPAY_DatasetRunId(), RunBefore

'------------------------------------------------------------------------------
' CHECK AN ACCEPTED IMPORT THAT FITS EXACTLY
'------------------------------------------------------------------------------
    'Expect the import to be accepted when the last row is exactly enough
        mStep = "capacity: accepted import that fits exactly"
        WB_ImportSetRowLimit Need
        TEST_Harness.TEST_CheckEqual "accepted import that fits exactly", CStr(ImportVariant("accepted")), "0"
        TEST_Harness.TEST_CheckEqual "fits exactly commits the dataset", PREPAY_DatasetRunId(), NamedText("Run_ID")

'------------------------------------------------------------------------------
' CHECK A REJECTED IMPORT ONE ROW SHORT
'------------------------------------------------------------------------------
    'Expect a failure that keeps the findings of the accepted import
        mStep = "capacity: rejected import one row short"
        Before = Snapshot()
        FindingsBefore = FindingsText()
        WB_ImportSetRowLimit NeedRejected - 1
        TEST_Harness.TEST_CheckEqual "rejected import one row short fails", CStr(ImportVariant("invalid-loans")), "-1"
        TEST_Harness.TEST_CheckEqual "rejected one row short keeps the dataset and its areas", Snapshot(), Before
        TEST_Harness.TEST_CheckEqual "rejected one row short keeps the findings", FindingsText(), FindingsBefore
    'Remove the limit
        WB_ImportSetRowLimit 0

End Sub

Private Function FacadeError(ByVal Action As String) As Long

'
'------------------------------------------------------------------------------
'                       READ THE ERROR OF A FACADE CALL
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the error number that PREPAY_ValidateImport raises for a window
'   start that is not a month end ("validate"), or that PREPAY_CommitImport
'   raises ("commit"); 0 when the call raises none
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Bytes(0 To 0)       As Byte         'One byte standing for each file
    Dim Errors              As Long         'Number of errors of the import

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Capture the error of the call
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' CALL
'------------------------------------------------------------------------------
    'Validate with a window start that is not a month end, or commit
        If Action = "validate" Then
            Errors = PREPAY_ValidateImport(Bytes, 1, Bytes, 1, Bytes, 1, "2024-01-15", "2024-12-31", "EUR", _
                Empty)
        Else
            PREPAY_CommitImport "STALE-CHECK"
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Return the error number
        FacadeError = Err.Number

End Function

Private Function LastWrittenRow(ByVal Names As Variant) As Long

'
'------------------------------------------------------------------------------
'                       FIND THE LAST ROW OF SOME TABLES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the last row holding a value in any of the named tables
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Name                As Variant      'A table anchor name
    Dim Header              As Range        'Header cell of the table
    Dim Bottom              As Long         'Last row of the table

'------------------------------------------------------------------------------
' FIND
'------------------------------------------------------------------------------
    'Keep the lowest last row
        For Each Name In Names
            Set Header = NamedRange(CStr(Name))
            Bottom = LastRow(Header, TableWidth(Header))
            If Bottom > LastWrittenRow Then LastWrittenRow = Bottom
        Next Name

End Function

Private Function FindingsText() As String

'
'------------------------------------------------------------------------------
'                           READ THE FINDINGS TABLES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the rows of Findings_Rows and Findings_Summary as text
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Join both tables
        FindingsText = TableText("Findings_Rows", ":", False) & "|" & TableText("Findings_Summary", ":", False)

End Function

Private Function TableWidth(ByVal Header As Range) As Long

'
'------------------------------------------------------------------------------
'                            COUNT THE HEADER CELLS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of header cells, from the named cell to the first
'   empty one
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
    'Count up to the first empty header cell
        Do While Len(CStr(Header.Offset(0, TableWidth).Value)) > 0
            TableWidth = TableWidth + 1
        Loop

End Function

Private Sub RemoveName(ByVal Name As String)

'
'------------------------------------------------------------------------------
'                            REMOVE A DEFINED NAME
'------------------------------------------------------------------------------
' PURPOSE
'   Removes a workbook name and keeps its reference for RestoreName
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' REMOVE
'------------------------------------------------------------------------------
    'Keep the reference, then delete the name
        mRemovedRefersTo = ThisWorkbook.Names(Name).RefersTo
        mRemovedName = Name
        ThisWorkbook.Names(Name).Delete

End Sub

Private Sub RestoreName()

'
'------------------------------------------------------------------------------
'                           PUT A REMOVED NAME BACK
'------------------------------------------------------------------------------
' PURPOSE
'   Adds back the name removed by RemoveName, if any
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
    'Add the name back with its reference
        If Len(mRemovedName) = 0 Then Exit Sub
        ThisWorkbook.Names.Add Name:=mRemovedName, RefersTo:=mRemovedRefersTo
        mRemovedName = vbNullString

End Sub

'
'------------------------------------------------------------------------------
'
'                             DRIVING THE ADAPTER
'
'------------------------------------------------------------------------------
'

Private Function ImportVariant(ByVal Name As String) As Long
    Dim L() As Byte, LN As Long, P() As Byte, PN As Long, R() As Byte, RN As Long, Prefix As String
    Prefix = CASE_ID & "/" & Name & "/"
    L = TEST_Fixtures.TEST_FixtureBytes(Prefix & "loans.csv", LN)
    P = TEST_Fixtures.TEST_FixtureBytes(Prefix & "loan_panel.csv", PN)
    R = TEST_Fixtures.TEST_FixtureBytes(Prefix & "market_rates.csv", RN)
    ImportVariant = WB_ImportBytes(L, LN, P, PN, R, RN, Array("loans.csv", "loan_panel.csv", "market_rates.csv"))
End Function

Private Sub SetInputs()
    'The case settings and the controls.csv of the accepted variant (all
    'variants share it), as text.
    Dim Data() As Byte, Length As Long, Lines() As String, Ascii() As Boolean, N As Long, I As Long
    Dim Header As Range, Fields As Variant, Allow As String, J As Long
    SetText NamedRange("cfg_data_window_start"), TEST_Expected.TEST_Value(CASE_ID, "/settings/window_start")
    SetText NamedRange("cfg_data_window_end"), TEST_Expected.TEST_Value(CASE_ID, "/settings/window_end")
    For I = 0 To TEST_Expected.TEST_Count(CASE_ID, "/settings/currency_allowlist") - 1
        If I > 0 Then Allow = Allow & ","
        Allow = Allow & TEST_Expected.TEST_Value(CASE_ID, "/settings/currency_allowlist/" & I)
    Next I
    SetText NamedRange("cfg_currency_allowlist"), Allow
    SetText NamedRange("cfg_timely_reporting_attested"), "Y"
    Set Header = NamedRange("Controls_Totals")
    ClearBody Header, 19
    Data = TEST_Fixtures.TEST_FixtureBytes(CASE_ID & "/accepted/controls.csv", Length)
    N = CORE_SplitLines(Data, Length, Lines, Ascii)
    For I = 2 To N
        Fields = Split(Lines(I), ",")
        For J = 0 To UBound(Fields)
            SetText Header.Offset(I - 1, J), CStr(Fields(J))
        Next J
    Next I
End Sub

Private Function SaveInputs() As Variant
    'The four settings and the Controls_Totals body, values and formats.
    Dim Header As Range, Height As Long
    Set Header = NamedRange("Controls_Totals")
    Height = MaxOf(LastRow(Header, 19) - Header.Row, 20)
    SaveInputs = Array( _
        SavedCell("cfg_data_window_start"), SavedCell("cfg_data_window_end"), _
        SavedCell("cfg_currency_allowlist"), SavedCell("cfg_timely_reporting_attested"), _
        Height, Header.Offset(1, 0).Resize(Height, 19).Value, Header.Offset(1, 0).Resize(Height, 19).NumberFormat)
End Function

Private Function SavedCell(ByVal Name As String) As Variant
    SavedCell = Array(Name, NamedRange(Name).Value, NamedRange(Name).NumberFormat)
End Function

Private Sub RestoreInputs(ByVal Saved As Variant)
    Dim I As Long, Header As Range, Body As Range, Cell As Variant
    On Error Resume Next    'restore as much as possible; a failure here is reported by the checks that follow
    For I = 0 To 3
        Cell = Saved(I)
        NamedRange(CStr(Cell(0))).NumberFormat = Cell(2)
        If IsEmpty(Cell(1)) Then
            NamedRange(CStr(Cell(0))).ClearContents
        Else
            NamedRange(CStr(Cell(0))).Value = Cell(1)
        End If
    Next I
    Set Header = NamedRange("Controls_Totals")
    ClearBody Header, 19
    Set Body = Header.Offset(1, 0).Resize(Saved(4), 19)
    Body.NumberFormat = "@"
    Body.Value = Saved(5)
    If Not IsNull(Saved(6)) Then Body.NumberFormat = Saved(6)
End Sub

'
'------------------------------------------------------------------------------
'
'                             READING THE WORKBOOK
'
'------------------------------------------------------------------------------
'

Private Function Snapshot() As String
    'Everything a rejected import must leave unchanged: the dataset and the
    'Import and Reconciliation areas with their statuses.
    Dim Kind As Variant, Name As Variant
    Snapshot = PREPAY_DatasetRunId()
    For Each Kind In Array("counts", "outcomes", "loan_outcomes", "totals", "comparisons", "warnings", "gaps", _
                           "loan_months")
        Snapshot = Snapshot & "|" & Kind & "=" & ResultText(PREPAY_DatasetResult(CStr(Kind)))
    Next Kind
    For Each Name In Array("Import_Lineage", "Import_Counts", "Import_Outcomes", "Reconciliation_Totals", _
                           "Reconciliation_Controls")
        Snapshot = Snapshot & "|" & Name & "=" & TableText(CStr(Name), ":", False)
    Next Name
    Snapshot = Snapshot & "|" & NamedText("Import_Status") & "|" & NamedText("Reconciliation_Status")
End Function

Private Function FirstFinding() As String
    'code:file:line of the first Findings_Rows row.
    Dim Header As Range
    Set Header = NamedRange("Findings_Rows")
    FirstFinding = CStr(Header.Offset(1, 0).Value) & ":" & CStr(Header.Offset(1, 1).Value) & ":" & _
                   CStr(Header.Offset(1, 2).Value)
End Function

Private Function LastLogRow() As Variant
    'The cells of the last Log_Runs row, 1-based.
    Dim Header As Range, Last As Long, Out(1 To 8) As String, J As Long
    Set Header = NamedRange("Log_Runs")
    Last = LastRow(Header, 8)
    For J = 1 To 8
        Out(J) = CStr(Header.Worksheet.Cells(Last, Header.Column + J - 1).Value)
    Next J
    LastLogRow = Out
End Function

Private Function TableText(ByVal Name As String, ByVal Joint As String, ByVal Sort As Boolean) As String
    'The rows under a table's header as "a:b:c; a:b:c", optionally sorted.
    Dim Header As Range, Width As Long, N As Long, I As Long, J As Long, Row As String, Items() As String
    Set Header = NamedRange(Name)
    Do While Len(CStr(Header.Offset(0, Width).Value)) > 0
        Width = Width + 1
    Loop
    N = LastRow(Header, Width) - Header.Row
    If N = 0 Then Exit Function
    ReDim Items(1 To N)
    For I = 1 To N
        Row = ""
        For J = 0 To Width - 1
            If J > 0 Then Row = Row & Joint
            Row = Row & CStr(Header.Offset(I, J).Value)
        Next J
        Items(I) = Row
    Next I
    If Sort Then
        TableText = JoinSorted(Items, N)
    Else
        TableText = Join(Items, SEP)
    End If
End Function

Private Function TableRows(ByVal Name As String) As Long
    Dim Header As Range
    Set Header = NamedRange(Name)
    TableRows = LastRow(Header, 1) - Header.Row
End Function

Private Function ResultText(ByVal Table As Variant) As String
    Dim I As Long, J As Long, Row As String
    If IsEmpty(Table) Then Exit Function
    For I = 1 To UBound(Table, 1)
        Row = ""
        For J = 1 To UBound(Table, 2)
            If J > 1 Then Row = Row & ":"
            Row = Row & Table(I, J)
        Next J
        If I > 1 Then ResultText = ResultText & SEP
        ResultText = ResultText & Row
    Next I
End Function

Private Function JoinSorted(ByRef Items() As String, ByVal N As Long) As String
    'Insertion sort by binary text; the lists here are short.
    Dim I As Long, J As Long, T As String
    For I = 2 To N
        T = Items(I)
        J = I - 1
        Do While J >= 1
            If StrComp(Items(J), T, vbBinaryCompare) <= 0 Then Exit Do
            Items(J + 1) = Items(J)
            J = J - 1
        Loop
        Items(J + 1) = T
    Next I
    For I = 1 To N
        If I > 1 Then JoinSorted = JoinSorted & SEP
        JoinSorted = JoinSorted & Items(I)
    Next I
End Function

Private Function StatusPrefix(ByVal State As String, ByVal RunId As String) As String
    StatusPrefix = State & ": " & RunId & ", "
End Function

Private Function NamedRange(ByVal Name As String) As Range
    Set NamedRange = ThisWorkbook.Names(Name).RefersToRange
End Function

Private Function NamedText(ByVal Name As String) As String
    NamedText = CStr(NamedRange(Name).Value)
End Function

Private Sub SetText(ByVal Cell As Range, ByVal Text As String)
    Cell.NumberFormat = "@"
    Cell.Value = Text
End Sub

Private Sub ClearBody(ByVal Header As Range, ByVal Width As Long)
    Dim Last As Long
    Last = LastRow(Header, Width)
    If Last > Header.Row Then Header.Offset(1, 0).Resize(Last - Header.Row, Width).ClearContents
End Sub

Private Function LastRow(ByVal Header As Range, ByVal Width As Long) As Long
    'The last row with a value in the columns of the table, at least the
    'header row: one read of the block between the header and the bottom
    'of the used range.
    Dim Used As Range, Bottom As Long, Block As Variant, I As Long, J As Long
    LastRow = Header.Row
    Set Used = Header.Worksheet.UsedRange
    Bottom = Used.Row + Used.Rows.Count - 1
    If Bottom <= Header.Row Then Exit Function
    Block = Header.Offset(1, 0).Resize(Bottom - Header.Row, Width).Value
    If Not IsArray(Block) Then
        If Not IsEmpty(Block) Then LastRow = Header.Row + 1
        Exit Function
    End If
    For I = UBound(Block, 1) To 1 Step -1
        For J = 1 To Width
            If Not IsEmpty(Block(I, J)) Then
                LastRow = Header.Row + I
                Exit Function
            End If
        Next J
    Next I
End Function

Private Function MaxOf(ByVal A As Long, ByVal B As Long) As Long
    If A > B Then MaxOf = A Else MaxOf = B
End Function

Private Function Exact(ByVal Text As String) As Variant
    Dim V As Variant
    If Not CORE_ParseDecimal(Text, 28, V) Then
        Err.Raise vbObjectError + 5, "TEST_ImportAdapter", "Not a decimal: " & Text
    End If
    Exact = V
End Function
