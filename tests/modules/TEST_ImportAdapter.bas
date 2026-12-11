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
'   W10). UNIT-CLEAR-01: the clear adapter WB_ClearOutputs, driven through
'   WB_ClearOutputsSilent after the same accepted import
'
' WHY THIS EXISTS
'   The all-or-nothing import holds only if the adapter, not just the core,
'   leaves the accepted dataset and its areas unchanged; the clear must
'   keep them too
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
'   UNIT-CLEAR-01 checks what a clear empties and keeps, its statuses, run
'   IDs and Log rows, a clear with a missing name and a clear that fails
'   while clearing
'
' ERROR POLICY
'   A VBA error in a check is raised as vbObjectError + 6 after the inputs,
'   the removed or moved name, the row limit and the Parameters marker are
'   restored
'
' DEPENDENCIES
'   TEST_Import, TEST_Harness, TEST_Expected, TEST_Fixtures,
'   WB_ImportAdapter, WB_ClearAdapter, WB_Common, PREPAY_Dataset, CORE_Csv,
'   CORE_Parse
'
' NOTES
'   State: sets the run settings and Controls_Totals of the test build for
'   the run and restores them on every exit path, with any name it removed
'   and the row limit of the capacity check. The Import, Findings,
'   Reconciliation and Log areas keep what the last import or clear wrote
'
' UPDATED
'   2026-12-05
'==============================================================================

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const CASE_ID       As String = "DATA-REJECT-01"        'Case of the register
    Private Const SEP           As String = "; "                    'Row separator of table text
    Private Const RUN_STAMP     As Long = 21                        'Length of CLEAR-yyyymmdd-hhnnss
    Private Const ERR_SOURCE    As String = "TEST_ImportAdapter"    'Error source

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    Private mStep               As String       'Step running, named in an error message
    Private mRemovedName        As String       'Name removed by a check, "" when none
    Private mRemovedRefersTo    As String       'Its RefersTo, to put it back
    Private mMarkedParameters   As Boolean      'True while Parameters_Sets holds a marker


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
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
' INITIALIZE
'------------------------------------------------------------------------------
    'Check every variant in the core first, before any input changes
        mStep = "core checks"
        TEST_Import.TEST_ImportCase CASE_ID
    'Save the inputs before changing them
        mStep = "saving the inputs"
        Saved = SaveInputs()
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
            Err.Raise vbObjectError + 6, ERR_SOURCE, _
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

Public Sub TEST_UnitClear01()

'
'------------------------------------------------------------------------------
'                       UNIT-CLEAR-01: CLEAR THE OUTPUTS
'------------------------------------------------------------------------------
' PURPOSE
'   Checks WB_ClearOutputs through WB_ClearOutputsSilent after an accepted
'   import: what it clears, what it keeps, its statuses, its run ID and its
'   Log rows, a missing name and a failure while clearing
'
' WHY THIS EXISTS
'   The clear must empty every result area and Findings and mark them
'   STALE, and keep Import, Reconciliation, Parameters, the accepted
'   dataset and the Log (workbook contract, operations; W14)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sets the inputs of DATA-REJECT-01, imports its accepted variant, then
'   runs CheckClear, CheckClearNames and CheckClearFailure
'
' ERROR POLICY
'   A VBA error in a check is raised as vbObjectError + 6 after the inputs,
'   any moved name and the Parameters marker are restored
'
' DEPENDENCIES
'   CheckClear, CheckClearNames, CheckClearFailure, SaveInputs, SetInputs,
'   RestoreInputs, RestoreName, ReleaseClearState
'
' NOTES
'   Leaves the result areas and Findings cleared
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "TEST_ImportAdapter.TEST_UnitClear01"

    Dim Saved               As Variant      'Inputs saved before the run
    Dim Failure             As String       'Error of a check, "" when none

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Save the inputs before changing them
        mStep = "clear: saving the inputs"
        Saved = SaveInputs()
    'Restore on every exit path from here
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' RUN CHECKS
'------------------------------------------------------------------------------
    'Import the accepted variant
        mStep = "clear: accepted import"
        SetInputs
        TEST_Harness.TEST_CheckEqual "clear: accepted import", CStr(ImportVariant("accepted")), "0"
    'Check the clear, a missing name and a failure while clearing
        CheckClear
        CheckClearNames
        CheckClearFailure

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
SafeExit:
    'Restore the marker, any moved name and the inputs
        On Error GoTo 0
        ReleaseClearState
        RestoreName
        RestoreInputs Saved
    'Report a failed step
        If Len(Failure) > 0 Then
            Err.Raise vbObjectError + 6, ERR_SOURCE, _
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

'
'------------------------------------------------------------------------------
'                   CHECK THE ACCEPTED AND REJECTED IMPORTS
'------------------------------------------------------------------------------
' PURPOSE
'   Imports the accepted variant and checks its run ID, statuses and areas,
'   then imports each rejected variant and checks what it leaves unchanged
'
' WHY THIS EXISTS
'   A rejected import must leave the accepted dataset and its areas as they
'   were, and still record its own run (data contract, all-or-nothing
'   import; DATA-REJECT-01)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - imports the accepted variant and checks the run ID, Run_Status and
'     the statuses of Import, Findings and Reconciliation
'   - checks the accepted areas (CheckAccepted) and takes a snapshot
'   - for invalid-loans, invalid-panel and invalid-rates: checks the error
'     count, a new run ID, the unchanged snapshot, the FAILED run, the
'     CURRENT Findings, the STALE result sheets, the first finding and the
'     Log row
'
' ERROR POLICY
'   Failed checks are recorded by TEST_Harness; a VBA error propagates to
'   the caller with mStep naming the step
'
' DEPENDENCIES
'   ImportVariant, CheckAccepted, Snapshot, FirstFinding, LastLogRow,
'   StatusPrefix, NamedText, PREPAY_DatasetRunId, TEST_Harness,
'   TEST_Expected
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
    Const PROC_NAME         As String = "TEST_ImportAdapter.CheckImports"

    Dim Errors              As Long         'Error count of an import
    Dim RunA                As String       'Run ID of the accepted import
    Dim Before              As String       'Snapshot after the accepted import
    Dim Variants            As Variant      'Rejected variant names
    Dim Name                As Variant      'A rejected variant name
    Dim V                   As String       'Expected-file path of the variant
    Dim Sheet               As Variant      'A sheet name
    Dim RunId               As String       'Run ID of a rejected import
    Dim Logged              As Variant      'Last Log_Runs row

'------------------------------------------------------------------------------
' CHECK THE ACCEPTED IMPORT
'------------------------------------------------------------------------------
    'Import the accepted variant
        mStep = "accepted import"
        Errors = ImportVariant("accepted")
        TEST_Harness.TEST_CheckTrue "accepted import has no error", Errors = 0
    'Expect its run ID in the Run cells
        RunA = PREPAY_DatasetRunId()
        TEST_Harness.TEST_CheckEqual "dataset run ID", RunA, NamedText("Run_ID")
        TEST_Harness.TEST_CheckTrue "run ID form", RunA Like "IMPORT-########-######*"
        TEST_Harness.TEST_CheckEqual "Run_Status", _
            Left$(NamedText("Run_Status"), Len(StatusPrefix("CURRENT", RunA))), _
            StatusPrefix("CURRENT", RunA)
    'Expect the dataset sheets CURRENT
        For Each Sheet In Array("Import", "Findings", "Reconciliation")
            TEST_Harness.TEST_CheckEqual Sheet & "_Status", _
                Left$(NamedText(Sheet & "_Status"), Len(StatusPrefix("CURRENT", RunA))), _
                StatusPrefix("CURRENT", RunA)
        Next Sheet
    'Check the accepted areas, then keep a snapshot
        mStep = "accepted areas"
        CheckAccepted
        mStep = "snapshot"
        Before = Snapshot()

'------------------------------------------------------------------------------
' CHECK THE REJECTED IMPORTS
'------------------------------------------------------------------------------
    'Import each rejected variant and check what it leaves
        Variants = Array("invalid-loans", "invalid-panel", "invalid-rates")
        For Each Name In Variants
            V = "/variants/" & Name
            mStep = Name & " import"
            Errors = ImportVariant(CStr(Name))
            mStep = Name & " checks"
            RunId = NamedText("Run_ID")
            TEST_Harness.TEST_CheckEqual Name & " errors", CStr(Errors), _
                CStr(TEST_Expected.TEST_Count(CASE_ID, V & "/errors"))
            TEST_Harness.TEST_CheckTrue Name & " has its own run ID", RunId <> RunA And Len(RunId) > 0
            TEST_Harness.TEST_CheckEqual Name & " leaves the dataset and its areas", Snapshot(), Before
            TEST_Harness.TEST_CheckEqual Name & " Run_Status", _
                Left$(NamedText("Run_Status"), Len(StatusPrefix("FAILED", RunId))), _
                StatusPrefix("FAILED", RunId)
            TEST_Harness.TEST_CheckEqual Name & " Findings_Status", _
                Left$(NamedText("Findings_Status"), Len(StatusPrefix("CURRENT", RunId))), _
                StatusPrefix("CURRENT", RunId)
            For Each Sheet In Array("Calibration", "Backtest", "CashFlows", "EVE", "Gap", "Measures")
                TEST_Harness.TEST_CheckEqual Name & " " & Sheet & "_Status", _
                    Left$(NamedText(Sheet & "_Status"), Len(StatusPrefix("STALE", RunId))), _
                    StatusPrefix("STALE", RunId)
            Next Sheet
            TEST_Harness.TEST_CheckEqual Name & " first finding", FirstFinding(), _
                TEST_Expected.TEST_Value(CASE_ID, V & "/errors/0/2") & ":" & _
                TEST_Expected.TEST_Value(CASE_ID, V & "/errors/0/0") & ":" & _
                TEST_Expected.TEST_Value(CASE_ID, V & "/errors/0/1")
            Logged = LastLogRow()
            TEST_Harness.TEST_CheckEqual Name & " log row", _
                Logged(1) & ":" & Logged(2) & ":" & Logged(5) & ":" & Logged(7), _
                RunId & ":IMPORT:REJECTED:Y"
        Next Name

End Sub

Private Sub CheckAccepted()

'
'------------------------------------------------------------------------------
'                    CHECK THE AREAS OF THE ACCEPTED IMPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Checks Import_Counts, Import_Outcomes, Reconciliation_Totals,
'   Reconciliation_Controls and Findings_Summary after the accepted import
'
' WHY THIS EXISTS
'   The adapter must write what the expected file and the accepted dataset
'   hold, not only accept the import
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Import_Counts against the sizes, fingerprints and counts of the
'     expected file, in its order
'   - Import_Outcomes against the expected outcomes, both sorted
'   - the Reconciliation tables against PREPAY_DatasetResult, and the
'     number of control rows against the expected file
'   - Findings_Summary against the two expected warning lines
'
' ERROR POLICY
'   Failed checks are recorded by TEST_Harness; a VBA error propagates to
'   the caller with mStep naming the step
'
' DEPENDENCIES
'   TableText, TableRows, ResultText, JoinSorted, Exact, CORE_DecimalText,
'   PREPAY_DatasetResult, TEST_Harness, TEST_Expected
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
    Const PROC_NAME         As String = "TEST_ImportAdapter.CheckAccepted"

    Dim V                   As String       'Expected-file path of the variant
    Dim Want                As String       'Expected table text
    Dim I                   As Long         'Row index
    Dim File                As String       'A file name
    Dim Item                As String       'Expected-file path of a file
    Dim N                   As Long         'Number of expected outcomes
    Dim Key                 As String       'Key of an expected outcome
    Dim Parts               As Variant      'Parts of the key
    Dim Path                As String       'Expected-file path of a table
    Dim Items()             As String       'Expected outcome rows

'------------------------------------------------------------------------------
' CHECK IMPORT_COUNTS
'------------------------------------------------------------------------------
    'Build the expected rows, one per file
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
    'Compare with the table
        TEST_Harness.TEST_CheckEqual "Import_Counts", TableText("Import_Counts", ":", False), Want

'------------------------------------------------------------------------------
' CHECK IMPORT_OUTCOMES
'------------------------------------------------------------------------------
    'Build the expected rows, one per outcome key
        mStep = "Import_Outcomes"
        Path = V & "/import_outcomes"
        N = TEST_Expected.TEST_Count(CASE_ID, Path)
        ReDim Items(1 To N)
        For I = 1 To N
            Key = TEST_Expected.TEST_Key(CASE_ID, Path, I - 1)
            Parts = Split(Key, "|")
            Items(I) = Join(Parts, ":") & ":" & _
                       TEST_Expected.TEST_Value(CASE_ID, Path & "/" & Key & "/loan_months") & ":" & _
                       CORE_DecimalText(Exact(TEST_Expected.TEST_Value(CASE_ID, Path & "/" & Key & "/balance")))
        Next I
    'Compare with the table, both sorted
        TEST_Harness.TEST_CheckEqual "Import_Outcomes", TableText("Import_Outcomes", ":", True), _
            JoinSorted(Items, N)

'------------------------------------------------------------------------------
' CHECK RECONCILIATION AND FINDINGS
'------------------------------------------------------------------------------
    'Compare the Reconciliation tables with the accepted dataset
        mStep = "Reconciliation"
        TEST_Harness.TEST_CheckEqual "Reconciliation_Totals", TableText("Reconciliation_Totals", ":", False), _
            ResultText(PREPAY_DatasetResult("totals"))
        TEST_Harness.TEST_CheckEqual "Reconciliation_Controls", TableText("Reconciliation_Controls", ":", False), _
            ResultText(PREPAY_DatasetResult("comparisons"))
        TEST_Harness.TEST_CheckEqual "Reconciliation_Controls rows", CStr(TableRows("Reconciliation_Controls")), _
            TEST_Expected.TEST_Value(CASE_ID, V & "/comparison_count")
    'Expect the two warnings of the accepted variant
        mStep = "Findings_Summary"
        TEST_Harness.TEST_CheckEqual "Findings_Summary", TableText("Findings_Summary", ":", False), _
            "W02:WARNING:1; W04:WARNING:2"

End Sub

'
'------------------------------------------------------------------------------
'
'                                    CLEAR
'
'------------------------------------------------------------------------------
'

Private Sub CheckClear()

'
'------------------------------------------------------------------------------
'                    CHECK WHAT THE CLEAR CHANGES AND KEEPS
'------------------------------------------------------------------------------
' PURPOSE
'   Checks a successful clear, then clears started in the same second
'
' WHY THIS EXISTS
'   The clear empties every result table and Findings, marks them STALE,
'   describes itself in the Run cells and appends one Log row; Import,
'   Reconciliation, Parameters, the dataset and the earlier Log rows stay
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes a marker row in every result table and in Parameters_Sets,
'   clears, then reads every area back. Then clears again, up to five
'   times, until a clear starts in the same second as the one before: its
'   run ID must carry the -n suffix of W13, and every clear must add one
'   Log row
'
' ERROR POLICY
'   A VBA error propagates; TEST_UnitClear01 restores the state
'
' DEPENDENCIES
'   WB_ClearOutputsSilent, SeedMarkers, BodyCount, LogCount, LastLogRow,
'   Snapshot, StatusPrefix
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
    Const PROC_NAME         As String = "TEST_ImportAdapter.CheckClear"

    Dim Before              As String       'Dataset and areas before the clear
    Dim Rows                As Long         'Log rows before the clear
    Dim RunId               As String       'Run ID of the clear
    Dim Previous            As String       'Run ID of the clear before
    Dim Repeated            As String       'Run ID of a repeated clear
    Dim Clears              As Long         'Number of repeated clears
    Dim Table               As Variant      'A table that must be empty
    Dim Sheet               As Variant      'A sheet that must be STALE
    Dim Logged              As Variant      'Last Log row

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
    'Fill every result table and Parameters, then clear
        mStep = "clear: clearing"
        SeedMarkers
        TEST_Harness.TEST_CheckTrue "clear: findings before the clear", BodyCount("Findings_Rows") > 0
        Before = Snapshot()
        Rows = LogCount()
        TEST_Harness.TEST_CheckEqual "clear: cleared", CStr(WB_ClearOutputsSilent()), "0"
        RunId = NamedText("Run_ID")

'------------------------------------------------------------------------------
' CHECK CLEARED AREAS
'------------------------------------------------------------------------------
    'Expect every result table and both Findings tables empty
        mStep = "clear: cleared areas"
        For Each Table In ClearedTables()
            TEST_Harness.TEST_CheckEqual "clear: " & Table & " empty", CStr(BodyCount(CStr(Table))), "0"
        Next Table
    'Expect Findings and every result sheet STALE under the clear
        For Each Sheet In Array("Findings", "Calibration", "Backtest", "CashFlows", "EVE", "Gap", "Measures")
            TEST_Harness.TEST_CheckEqual "clear: " & Sheet & "_Status", _
                Left$(NamedText(Sheet & "_Status"), Len(StatusPrefix("STALE", RunId))), StatusPrefix("STALE", RunId)
        Next Sheet

'------------------------------------------------------------------------------
' CHECK RUN AND KEPT AREAS
'------------------------------------------------------------------------------
    'Expect the Run cells to describe the clear
        mStep = "clear: run and kept areas"
        TEST_Harness.TEST_CheckTrue "clear: run ID form", RunId Like "CLEAR-########-######*"
        TEST_Harness.TEST_CheckEqual "clear: Run_Status", _
            Left$(NamedText("Run_Status"), Len(StatusPrefix("CURRENT", RunId))), StatusPrefix("CURRENT", RunId)
        TEST_Harness.TEST_CheckEqual "clear: Run_Operation", NamedText("Run_Operation"), "CLEAR"
    'Expect the dataset, Import, Reconciliation and Parameters unchanged
        TEST_Harness.TEST_CheckEqual "clear: keeps the dataset and its areas", Snapshot(), Before
        TEST_Harness.TEST_CheckEqual "clear: keeps Parameters", CStr(BodyCount("Parameters_Sets")), "1"
    'Expect one Log row for the clear
        Logged = LastLogRow()
        TEST_Harness.TEST_CheckEqual "clear: one Log row", CStr(LogCount()), CStr(Rows + 1)
        TEST_Harness.TEST_CheckEqual "clear: Log row", Logged(1) & ":" & Logged(2) & ":" & Logged(5) & ":" & _
            Logged(7) & ":" & Logged(8), RunId & ":CLEAR:CLEARED:Y:"

'------------------------------------------------------------------------------
' CHECK A CLEAR IN THE SAME SECOND
'------------------------------------------------------------------------------
    'Clear again until a clear starts in the same second as the one before
        mStep = "clear: same second"
        Repeated = RunId
        Do
            Previous = Repeated
            TEST_Harness.TEST_CheckEqual "clear: repeated clear", CStr(WB_ClearOutputsSilent()), "0"
            Repeated = NamedText("Run_ID")
            Clears = Clears + 1
        Loop Until Left$(Repeated, RUN_STAMP) = Left$(Previous, RUN_STAMP) Or Clears = 5
    'Expect the -n suffix of W13 and one Log row per clear
        TEST_Harness.TEST_CheckTrue "clear: a clear in the same second", _
            Left$(Repeated, RUN_STAMP) = Left$(Previous, RUN_STAMP)
        TEST_Harness.TEST_CheckTrue "clear: suffix of a repeated run ID", _
            Repeated <> Previous And Repeated Like Left$(Previous, RUN_STAMP) & "-#*"
        TEST_Harness.TEST_CheckEqual "clear: one Log row per clear", CStr(LogCount()), CStr(Rows + 1 + Clears)

End Sub

Private Sub CheckClearNames()

'
'------------------------------------------------------------------------------
'                      CHECK A CLEAR WITH A MISSING NAME
'------------------------------------------------------------------------------
' PURPOSE
'   Checks that a clear with a missing name fails before it writes or logs
'   anything
'
' WHY THIS EXISTS
'   The clear checks every name it uses before it writes (workbook
'   contract, defined names)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Removes Gap_Table, clears, then puts the name back
'
' ERROR POLICY
'   A VBA error propagates; TEST_UnitClear01 restores the name
'
' DEPENDENCIES
'   WB_ClearOutputsSilent, RemoveName, RestoreName, SeedMarkers, BodyCount,
'   LogCount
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
    Const PROC_NAME         As String = "TEST_ImportAdapter.CheckClearNames"

    Dim Rows                As Long         'Log rows before the clear
    Dim RunBefore           As String       'Run ID before the clear

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
    'Expect a failure that writes and logs nothing
        mStep = "clear: missing name"
        SeedMarkers
        Rows = LogCount()
        RunBefore = NamedText("Run_ID")
        RemoveName "Gap_Table"
        TEST_Harness.TEST_CheckEqual "clear: missing name fails", CStr(WB_ClearOutputsSilent()), "-1"
        RestoreName
        TEST_Harness.TEST_CheckEqual "clear: missing name keeps the tables", CStr(BodyCount("Calibration_Optimiser")), "1"
        TEST_Harness.TEST_CheckEqual "clear: missing name keeps Run_ID", NamedText("Run_ID"), RunBefore
        TEST_Harness.TEST_CheckEqual "clear: missing name logs nothing", CStr(LogCount()), CStr(Rows)

End Sub

Private Sub CheckClearFailure()

'
'------------------------------------------------------------------------------
'                   CHECK A CLEAR THAT FAILS WHILE CLEARING
'------------------------------------------------------------------------------
' PURPOSE
'   Checks that a clear that fails after it has started marks the areas and
'   the run FAILED, logs the failure and keeps the dataset areas
'
' WHY THIS EXISTS
'   A failed clear may have cleared some tables; no area it may have
'   changed may stay STALE or CURRENT (status and staleness)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Widens Gap_Table to two header cells, on its own sheet, so that
'   reading its header raises after the earlier tables are cleared; then
'   puts the name back, and a clear after that must succeed
'
' ERROR POLICY
'   A VBA error propagates; TEST_UnitClear01 puts the name back
'
' DEPENDENCIES
'   WB_ClearOutputsSilent, SeedMarkers, Snapshot, LastLogRow, StatusPrefix,
'   RemoveName, RestoreName, ReleaseClearState
'
' NOTES
'   A protected sheet would be the natural failure in Excel, but LibreOffice
'   lets a macro write to it; a widened name fails in both
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "TEST_ImportAdapter.CheckClearFailure"

    Dim Before              As String       'Dataset and areas before the clear
    Dim Header              As Range        'Header cell of Gap_Table
    Dim RunId               As String       'Run ID of the failed clear
    Dim State               As Variant      'A status that must be FAILED
    Dim Logged              As Variant      'Last Log row

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
    'Widen Gap_Table to two header cells, then clear
        mStep = "clear: failure while clearing"
        SeedMarkers
        Before = Snapshot()
        Set Header = NamedRange("Gap_Table")
        RemoveName "Gap_Table"
        ThisWorkbook.Names.Add Name:="Gap_Table", RefersTo:="='" & Header.Worksheet.Name & "'!" & _
            Header.Resize(1, 2).Address
        TEST_Harness.TEST_CheckEqual "clear: widened table fails", CStr(WB_ClearOutputsSilent()), "-1"
        RunId = NamedText("Run_ID")
        RestoreName

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
    'Expect the run, Findings and every result sheet FAILED
        TEST_Harness.TEST_CheckTrue "clear: failed run ID", RunId Like "CLEAR-########-######*"
        For Each State In Array("Run", "Findings", "Calibration", "Backtest", "CashFlows", "EVE", "Gap", "Measures")
            TEST_Harness.TEST_CheckEqual "clear: failed " & State & "_Status", _
                Left$(NamedText(State & "_Status"), Len(StatusPrefix("FAILED", RunId))), StatusPrefix("FAILED", RunId)
        Next State
    'Expect the dataset areas unchanged and the failure logged
        TEST_Harness.TEST_CheckEqual "clear: failure keeps the dataset and its areas", Snapshot(), Before
        Logged = LastLogRow()
        TEST_Harness.TEST_CheckEqual "clear: failure Log row", Logged(1) & ":" & Logged(2) & ":" & Logged(5) & ":" & _
            Logged(7), RunId & ":CLEAR:FAILED:Y"
        TEST_Harness.TEST_CheckTrue "clear: failure Log names the stage", _
            InStr(1, Logged(8), " in clear: ", vbBinaryCompare) > 0
    'Expect a clear to succeed once the name is back
        ReleaseClearState
        TEST_Harness.TEST_CheckEqual "clear: clear after the failure", CStr(WB_ClearOutputsSilent()), "0"

End Sub

Private Function ClearedTables() As Variant

'
'------------------------------------------------------------------------------
'                       LIST THE TABLES A CLEAR EMPTIES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns every result table and both Findings tables
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the tables, listed apart from the adapter
        ClearedTables = Array("Calibration_Optimiser", "Calibration_Buckets", "Calibration_Residuals", _
            "Backtest_Scores", "Backtest_Outcome", "CashFlows_Table", "EVE_Scenarios", "EVE_Summary", _
            "Gap_Table", "Measures_Table", "Findings_Rows", "Findings_Summary")

End Function

Private Sub SeedMarkers()

'
'------------------------------------------------------------------------------
'                         WRITE ONE ROW IN EACH TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Writes a marker in the first body cell of every result table and of
'   Parameters_Sets
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Table               As Variant      'A table to mark

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Mark every result table
        For Each Table In ClearedTables()
            If Left$(CStr(Table), 9) <> "Findings_" Then SetText NamedRange(CStr(Table)).Offset(1, 0), "marker"
        Next Table
    'Mark Parameters_Sets, which the clear must keep
        SetText NamedRange("Parameters_Sets").Offset(1, 0), "marker"
        mMarkedParameters = True

End Sub

Private Sub ReleaseClearState()

'
'------------------------------------------------------------------------------
'                      CLEAR THE EDGE CELL AND THE MARKER
'------------------------------------------------------------------------------
' PURPOSE
'   Clears the Parameters_Sets marker
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RELEASE
'------------------------------------------------------------------------------
    'Clear the Parameters marker
        If mMarkedParameters Then
            NamedRange("Parameters_Sets").Offset(1, 0).ClearContents
            mMarkedParameters = False
        End If

End Sub

Private Function BodyCount(ByVal Name As String) As Long

'
'------------------------------------------------------------------------------
'                         COUNT THE FILLED BODY CELLS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of cells with a value below the header of a table
'
' WHY THIS EXISTS
'   The clear checks read the tables without WB_Common, so that a fault in
'   its LastRow cannot hide a table left filled
'
' INPUTS
'   Name
'     Table anchor name
'
' RETURNS
'   The count of non-empty cells from the row below the header to the
'   bottom of the used range, across the header width
'
' BEHAVIOR
'   One read of the block
'
' ERROR POLICY
'   A missing name raises the Excel error
'
' DEPENDENCIES
'   TableWidth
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
    Const PROC_NAME         As String = "TEST_ImportAdapter.BodyCount"

    Dim Header              As Range        'Header cell of the table
    Dim Bottom              As Long         'Last row of the used range
    Dim Block               As Variant      'Values below the header
    Dim Value               As Variant      'A value of Block

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
    'Read the block between the header and the bottom of the used range
        Set Header = ThisWorkbook.Names(Name).RefersToRange
        With Header.Worksheet.UsedRange
            Bottom = .Row + .Rows.Count - 1
        End With
        If Bottom <= Header.Row Then Exit Function
        Block = Header.Offset(1, 0).Resize(Bottom - Header.Row, TableWidth(Header)).Value
    'Count the cells with a value
        If Not IsArray(Block) Then
            If Not IsEmpty(Block) Then BodyCount = 1
            Exit Function
        End If
        For Each Value In Block
            If Not IsEmpty(Value) Then BodyCount = BodyCount + 1
        Next Value

End Function

Private Function LogCount() As Long

'
'------------------------------------------------------------------------------
'                              COUNT THE LOG ROWS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of Log_Runs rows with a run ID
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Header              As Range        'Header cell of Log_Runs
    Dim RowIndex            As Long         'Row below the header

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
    'Count down to the first empty run ID
        Set Header = ThisWorkbook.Names("Log_Runs").RefersToRange
        RowIndex = 1
        Do While Len(CStr(Header.Offset(RowIndex, 0).Value)) > 0
            LogCount = LogCount + 1
            RowIndex = RowIndex + 1
        Loop

End Function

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

'
'------------------------------------------------------------------------------
'                        IMPORT ONE VARIANT OF THE CASE
'------------------------------------------------------------------------------
' PURPOSE
'   Imports the three fixture files of a variant through WB_ImportBytes
'
' RETURNS
'   The number of errors of the import (0: accepted)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim L()                 As Byte         'Bytes of loans.csv
    Dim LN                  As Long         'Length of loans.csv
    Dim P()                 As Byte         'Bytes of loan_panel.csv
    Dim PN                  As Long         'Length of loan_panel.csv
    Dim R()                 As Byte         'Bytes of market_rates.csv
    Dim RN                  As Long         'Length of market_rates.csv
    Dim Prefix              As String       'Fixture path of the variant

'------------------------------------------------------------------------------
' READ FIXTURES
'------------------------------------------------------------------------------
    'Read the three files of the variant
        Prefix = CASE_ID & "/" & Name & "/"
        L = TEST_Fixtures.TEST_FixtureBytes(Prefix & "loans.csv", LN)
        P = TEST_Fixtures.TEST_FixtureBytes(Prefix & "loan_panel.csv", PN)
        R = TEST_Fixtures.TEST_FixtureBytes(Prefix & "market_rates.csv", RN)

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Import them through the adapter
        ImportVariant = WB_ImportBytes(L, LN, P, PN, R, RN, _
            Array("loans.csv", "loan_panel.csv", "market_rates.csv"))

End Function

Private Sub SetInputs()

'
'------------------------------------------------------------------------------
'                          SET THE INPUTS OF THE CASE
'------------------------------------------------------------------------------
' PURPOSE
'   Writes the case settings and the controls.csv of the accepted variant
'   into the workbook, as text
'
' WHY THIS EXISTS
'   The adapter reads its settings and control totals from the workbook, so
'   the case must put its own there (all variants share one controls.csv)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - writes the data window, the currency allowlist (comma-joined) and
'     the attestation "Y"
'   - clears the Controls_Totals body and writes the controls.csv rows
'     below its header, one field per cell
'
' ERROR POLICY
'   None; an error propagates to the caller, which restores the inputs
'
' DEPENDENCIES
'   SetText, NamedRange, ClearBody, CORE_SplitLines, TEST_Fixtures,
'   TEST_Expected
'
' NOTES
'   SaveInputs and RestoreInputs keep and put back what this overwrites
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "TEST_ImportAdapter.SetInputs"

    Dim Data()              As Byte         'Bytes of controls.csv
    Dim Length              As Long         'Length of controls.csv
    Dim Lines()             As String       'Lines of controls.csv
    Dim Ascii()             As Boolean      'True for each ASCII line
    Dim N                   As Long         'Number of lines
    Dim I                   As Long         'Line or allowlist index
    Dim Header              As Range        'Header cell of Controls_Totals
    Dim Fields              As Variant      'Fields of a line
    Dim Allow               As String       'Comma-joined allowlist
    Dim J                   As Long         'Field index

'------------------------------------------------------------------------------
' WRITE SETTINGS
'------------------------------------------------------------------------------
    'Write the data window
        SetText NamedRange("cfg_data_window_start"), TEST_Expected.TEST_Value(CASE_ID, "/settings/window_start")
        SetText NamedRange("cfg_data_window_end"), TEST_Expected.TEST_Value(CASE_ID, "/settings/window_end")
    'Join the currency allowlist with commas
        For I = 0 To TEST_Expected.TEST_Count(CASE_ID, "/settings/currency_allowlist") - 1
            If I > 0 Then Allow = Allow & ","
            Allow = Allow & TEST_Expected.TEST_Value(CASE_ID, "/settings/currency_allowlist/" & I)
        Next I
    'Write the allowlist and the attestation
        SetText NamedRange("cfg_currency_allowlist"), Allow
        SetText NamedRange("cfg_timely_reporting_attested"), "Y"

'------------------------------------------------------------------------------
' WRITE CONTROL TOTALS
'------------------------------------------------------------------------------
    'Empty the Controls_Totals body
        Set Header = NamedRange("Controls_Totals")
        ClearBody Header, 19
    'Split controls.csv into lines
        Data = TEST_Fixtures.TEST_FixtureBytes(CASE_ID & "/accepted/controls.csv", Length)
        N = CORE_SplitLines(Data, Length, Lines, Ascii)
    'Write each row after the file header, one field per cell
        For I = 2 To N
            Fields = Split(Lines(I), ",")
            For J = 0 To UBound(Fields)
                SetText Header.Offset(I - 1, J), CStr(Fields(J))
            Next J
        Next I

End Sub

Private Function SaveInputs() As Variant

'
'------------------------------------------------------------------------------
'                               SAVE THE INPUTS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the four settings and the Controls_Totals body, values and
'   formats, for RestoreInputs
'
' RETURNS
'   A 0-based array: four SavedCell entries, the body height, the body
'   values and the body number formats
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Header              As Range        'Header cell of Controls_Totals
    Dim Height              As Long         'Rows of the body to keep

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Keep at least 20 rows of the body
        Set Header = NamedRange("Controls_Totals")
        Height = MaxOf(LastRow(Header, 19) - Header.Row, 20)
    'Return the settings and the body
        SaveInputs = Array( _
            SavedCell("cfg_data_window_start"), SavedCell("cfg_data_window_end"), _
            SavedCell("cfg_currency_allowlist"), SavedCell("cfg_timely_reporting_attested"), _
            Height, Header.Offset(1, 0).Resize(Height, 19).Value, Header.Offset(1, 0).Resize(Height, 19).NumberFormat)

End Function

Private Function SavedCell(ByVal Name As String) As Variant

'
'------------------------------------------------------------------------------
'                               SAVE ONE SETTING
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the name, value and number format of a named cell
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the name with its value and format
        SavedCell = Array(Name, NamedRange(Name).Value, NamedRange(Name).NumberFormat)

End Function

Private Sub RestoreInputs(ByVal Saved As Variant)

'
'------------------------------------------------------------------------------
'                              RESTORE THE INPUTS
'------------------------------------------------------------------------------
' PURPOSE
'   Puts back the settings and the Controls_Totals body saved by
'   SaveInputs
'
' WHY THIS EXISTS
'   A case must leave the test workbook's inputs as it found them, on every
'   exit path
'
' INPUTS
'   Saved
'     The array returned by SaveInputs
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - each setting gets back its number format, then its value (an empty
'     value is cleared)
'   - the Controls_Totals body is cleared and gets back its values as
'     text, then its number format when it was uniform (a mixed format
'     reads as Null)
'
' ERROR POLICY
'   Best effort: errors are suppressed so that as much as possible is
'   restored; a failure here is reported by the checks that follow
'
' DEPENDENCIES
'   NamedRange, ClearBody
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
    Const PROC_NAME         As String = "TEST_ImportAdapter.RestoreInputs"

    Dim I                   As Long         'Setting index
    Dim Header              As Range        'Header cell of Controls_Totals
    Dim Body                As Range        'Saved body of Controls_Totals
    Dim Cell                As Variant      'A saved setting

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Restore as much as possible; a failure here is reported by the checks that follow
        On Error Resume Next

'------------------------------------------------------------------------------
' RESTORE SETTINGS
'------------------------------------------------------------------------------
    'Put back the format, then the value, of each setting
        For I = 0 To 3
            Cell = Saved(I)
            NamedRange(CStr(Cell(0))).NumberFormat = Cell(2)
            If IsEmpty(Cell(1)) Then
                NamedRange(CStr(Cell(0))).ClearContents
            Else
                NamedRange(CStr(Cell(0))).Value = Cell(1)
            End If
        Next I

'------------------------------------------------------------------------------
' RESTORE CONTROL TOTALS
'------------------------------------------------------------------------------
    'Empty the body, then write the saved values as text
        Set Header = NamedRange("Controls_Totals")
        ClearBody Header, 19
        Set Body = Header.Offset(1, 0).Resize(Saved(4), 19)
        Body.NumberFormat = "@"
        Body.Value = Saved(5)
    'Put back the saved formats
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

'
'------------------------------------------------------------------------------
'                    READ WHAT A REJECTED IMPORT MUST KEEP
'------------------------------------------------------------------------------
' PURPOSE
'   Returns, as one text, everything a rejected import must leave
'   unchanged: the dataset and the Import and Reconciliation areas with
'   their statuses
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Kind                As Variant      'A dataset result kind
    Dim Name                As Variant      'A table anchor name

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Start with the dataset run ID and every result kind
        Snapshot = PREPAY_DatasetRunId()
        For Each Kind In Array("counts", "outcomes", "loan_outcomes", "totals", "comparisons", "warnings", "gaps", _
                               "loan_months")
            Snapshot = Snapshot & "|" & Kind & "=" & ResultText(PREPAY_DatasetResult(CStr(Kind)))
        Next Kind
    'Add the Import and Reconciliation tables
        For Each Name In Array("Import_Lineage", "Import_Counts", "Import_Outcomes", "Reconciliation_Totals", _
                               "Reconciliation_Controls")
            Snapshot = Snapshot & "|" & Name & "=" & TableText(CStr(Name), ":", False)
        Next Name
    'Add their statuses
        Snapshot = Snapshot & "|" & NamedText("Import_Status") & "|" & NamedText("Reconciliation_Status")

End Function

Private Function FirstFinding() As String

'
'------------------------------------------------------------------------------
'                            READ THE FIRST FINDING
'------------------------------------------------------------------------------
' PURPOSE
'   Returns code:file:line of the first Findings_Rows row
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Header              As Range        'Header cell of Findings_Rows

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Join the first three cells below the header
        Set Header = NamedRange("Findings_Rows")
        FirstFinding = CStr(Header.Offset(1, 0).Value) & ":" & CStr(Header.Offset(1, 1).Value) & ":" & _
                       CStr(Header.Offset(1, 2).Value)

End Function

Private Function LastLogRow() As Variant

'
'------------------------------------------------------------------------------
'                            READ THE LAST LOG ROW
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the cells of the last Log_Runs row as a 1-based array
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Header              As Range        'Header cell of Log_Runs
    Dim Last                As Long         'Last row of the Log
    Dim Out(1 To 8)         As String       'Cells of the row
    Dim J                   As Long         'Column index

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Read the eight cells of the last row
        Set Header = NamedRange("Log_Runs")
        Last = LastRow(Header, 8)
        For J = 1 To 8
            Out(J) = CStr(Header.Worksheet.Cells(Last, Header.Column + J - 1).Value)
        Next J
        LastLogRow = Out

End Function

Private Function TableText(ByVal Name As String, ByVal Joint As String, ByVal Sort As Boolean) As String

'
'------------------------------------------------------------------------------
'                             READ A TABLE AS TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the rows under a table's header as "a:b:c; a:b:c", optionally
'   sorted
'
' WHY THIS EXISTS
'   The checks compare whole tables with one expected text
'
' INPUTS
'   Name
'     Table anchor name
'
'   Joint
'     Separator between the cells of a row
'
'   Sort
'     True to sort the rows by binary text
'
' RETURNS
'   The rows joined with SEP, or "" when the table has no row
'
' BEHAVIOR
'   The width is the number of header cells up to the first empty one; the
'   rows run to WB_Common.LastRow
'
' ERROR POLICY
'   None; a missing name raises the Excel error
'
' DEPENDENCIES
'   NamedRange, LastRow, JoinSorted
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
    Const PROC_NAME         As String = "TEST_ImportAdapter.TableText"

    Dim Header              As Range        'Header cell of the table
    Dim Width               As Long         'Number of header cells
    Dim N                   As Long         'Number of rows
    Dim I                   As Long         'Row index
    Dim J                   As Long         'Column index
    Dim Row                 As String       'Text of a row
    Dim Items()             As String       'Text of every row

'------------------------------------------------------------------------------
' MEASURE THE TABLE
'------------------------------------------------------------------------------
    'Count the header cells
        Set Header = NamedRange(Name)
        Do While Len(CStr(Header.Offset(0, Width).Value)) > 0
            Width = Width + 1
        Loop
    'Count the rows; an empty table reads as ""
        N = LastRow(Header, Width) - Header.Row
        If N = 0 Then Exit Function

'------------------------------------------------------------------------------
' READ ROWS
'------------------------------------------------------------------------------
    'Join the cells of each row
        ReDim Items(1 To N)
        For I = 1 To N
            Row = vbNullString
            For J = 0 To Width - 1
                If J > 0 Then Row = Row & Joint
                Row = Row & CStr(Header.Offset(I, J).Value)
            Next J
            Items(I) = Row
        Next I

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Join the rows, sorted when asked
        If Sort Then
            TableText = JoinSorted(Items, N)
        Else
            TableText = Join(Items, SEP)
        End If

End Function

Private Function TableRows(ByVal Name As String) As Long

'
'------------------------------------------------------------------------------
'                          COUNT THE ROWS OF A TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of rows under a table's header, by its first column
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Header              As Range        'Header cell of the table

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Count from the header to the last row
        Set Header = NamedRange(Name)
        TableRows = LastRow(Header, 1) - Header.Row

End Function

Private Function ResultText(ByVal Table As Variant) As String

'
'------------------------------------------------------------------------------
'                            WRITE A RESULT AS TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a 1-based (n x k) result as "a:b:c; a:b:c", or "" when Empty
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim I                   As Long         'Row index
    Dim J                   As Long         'Column index
    Dim Row                 As String       'Text of a row

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return "" for no result
        If IsEmpty(Table) Then Exit Function
    'Join the cells of each row, then the rows
        For I = 1 To UBound(Table, 1)
            Row = vbNullString
            For J = 1 To UBound(Table, 2)
                If J > 1 Then Row = Row & ":"
                Row = Row & Table(I, J)
            Next J
            If I > 1 Then ResultText = ResultText & SEP
            ResultText = ResultText & Row
        Next I

End Function

Private Function JoinSorted(ByRef Items() As String, ByVal N As Long) As String

'
'------------------------------------------------------------------------------
'                              SORT AND JOIN ROWS
'------------------------------------------------------------------------------
' PURPOSE
'   Sorts Items(1 To N) by binary text and joins them with SEP
'
' WHY THIS EXISTS
'   Tables whose row order is not fixed are compared as sorted text
'
' INPUTS
'   Items
'     Rows to sort, 1-based; sorted in place
'
'   N
'     Number of rows in Items
'
' RETURNS
'   The sorted rows joined with SEP, or "" when N is 0
'
' BEHAVIOR
'   Insertion sort with StrComp in binary mode, so equal rows keep their
'   order
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   Insertion sort is enough: the lists here are short
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "TEST_ImportAdapter.JoinSorted"

    Dim I                   As Long         'Item being placed
    Dim J                   As Long         'Position being compared
    Dim T                   As String       'Item being placed

'------------------------------------------------------------------------------
' SORT
'------------------------------------------------------------------------------
    'Insert each item after the last one not greater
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

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Join the sorted items
        For I = 1 To N
            If I > 1 Then JoinSorted = JoinSorted & SEP
            JoinSorted = JoinSorted & Items(I)
        Next I

End Function

Private Function StatusPrefix(ByVal State As String, ByVal RunId As String) As String

'
'------------------------------------------------------------------------------
'                            BUILD A STATUS PREFIX
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the start of a status cell: "<State>: <RunId>, "
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Join the state and the run ID
        StatusPrefix = State & ": " & RunId & ", "

End Function

Private Sub ClearBody(ByVal Header As Range, ByVal Width As Long)

'
'------------------------------------------------------------------------------
'                          EMPTY THE BODY OF A TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Clears the cells below a header, across Width columns, to the last row
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Last                As Long         'Last row of the table

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
    'Clear the rows below the header, if any
        Last = LastRow(Header, Width)
        If Last > Header.Row Then Header.Offset(1, 0).Resize(Last - Header.Row, Width).ClearContents

End Sub

Private Function MaxOf(ByVal A As Long, ByVal B As Long) As Long

'
'------------------------------------------------------------------------------
'                            TAKE THE GREATER VALUE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the greater of A and B
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the greater value
        If A > B Then
            MaxOf = A
        Else
            MaxOf = B
        End If

End Function

Private Function Exact(ByVal Text As String) As Variant

'
'------------------------------------------------------------------------------
'                          PARSE AN EXPECTED DECIMAL
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the exact Decimal of an expected amount
'
' ERROR POLICY
'   Raises vbObjectError + 5 when Text is not a decimal
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim V                   As Variant      'Parsed Decimal

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Parse the text, rejecting anything but a decimal
        If Not CORE_ParseDecimal(Text, 28, V) Then
            Err.Raise vbObjectError + 5, "TEST_ImportAdapter", "Not a decimal: " & Text
        End If
        Exact = V

End Function
