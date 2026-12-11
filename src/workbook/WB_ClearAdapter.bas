Attribute VB_Name = "WB_ClearAdapter"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: WB_ClearAdapter
'------------------------------------------------------------------------------
' PURPOSE
'   Workbook adapter of the clear (docs/WORKBOOK_CONTRACT.md, operation
'   WB_ClearOutputs): clears every result area and Findings, marks them
'   STALE and logs the run
'
' WHY THIS EXISTS
'   W6 names WB_ClearOutputs as an entry point; W14 sets its run ID, its
'   Log outcomes and what the Run cells show
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Entry points:
'     - WB_ClearOutputs clears and shows the outcome in a message box
'     - WB_ClearOutputsSilent clears without a message box; used by
'       WB_ClearOutputs and by the tests. Returns 0 when cleared, -1 when
'       the operation failed
'   Outcomes:
'     - CLEARED: every result table and both Findings tables are empty;
'       Findings and every result sheet STALE; Run_Status CURRENT
'     - FAILED: Findings, every result sheet and Run_Status FAILED; a table
'       may be partly cleared
'   Import, Reconciliation, Parameters, the accepted dataset and the
'   earlier Log rows are never changed. Every outcome appends one Log row,
'   after Calculation, EnableEvents, ScreenUpdating and DisplayAlerts are
'   restored; a failed Log write is reported apart. A missing or misplaced
'   name stops the operation before anything is written or logged
'
' ERROR POLICY
'   No VBA error leaves WB_ClearOutputs or WB_ClearOutputsSilent: each is
'   reported as the FAILED outcome, or in a message box
'
' DEPENDENCIES
'   WB_Common; the defined names of the workbook contract
'
' NOTES
'   Run ID CLEAR-yyyymmdd-hhnnss, with -2, -3, ... when Log_Runs already
'   holds that ID (W13, W14). Reads no file (W10)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const OPERATION_NAME         As String = "CLEAR"             'Operation name of the Log
    Private Const ERR_SOURCE            As String = "WB_ClearAdapter"   'Error source

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    Private mFailure                As String       'Error that made the last clear fail
    Private mLogError               As String       'Error that stopped its Log row, if any


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Sub WB_ClearOutputs()

'
'------------------------------------------------------------------------------
'                      CLEAR THE RESULTS AND THE FINDINGS
'------------------------------------------------------------------------------
' PURPOSE
'   Clears every result area and Findings and shows the outcome
'
' WHY THIS EXISTS
'   The entry point of W6 that a user runs from the macro list
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs WB_ClearOutputsSilent, then shows CLEARED with the run ID, or the
'   failure; a failed Log write is shown apart
'
' ERROR POLICY
'   No error leaves the procedure
'
' DEPENDENCIES
'   WB_ClearOutputsSilent, NamedText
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
    Const PROC_NAME         As String = "WB_ClearAdapter.WB_ClearOutputs"

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
    'Clear, then show the outcome
        If WB_ClearOutputsSilent() = 0 Then
            MsgBox "Outputs cleared: " & NamedText("Run_ID") & ". Import, Reconciliation, " & _
                "Parameters and Log are unchanged.", vbInformation, ERR_SOURCE
        Else
            MsgBox "Clear failed: " & mFailure, vbCritical, ERR_SOURCE
        End If
    'Report a Log row that could not be written
        If Len(mLogError) > 0 Then MsgBox "The Log row could not be written: " & mLogError, vbExclamation, ERR_SOURCE

End Sub

Public Function WB_ClearOutputsSilent() As Long

'
'------------------------------------------------------------------------------
'                      CLEAR WITHOUT SHOWING THE OUTCOME
'------------------------------------------------------------------------------
' PURPOSE
'   Clears every result area and Findings, sets the statuses and logs the
'   run
'
' WHY THIS EXISTS
'   WB_ClearOutputs and the tests share one path, and a test cannot answer
'   a message box
'
' INPUTS
'   None
'
' RETURNS
'   0 when cleared, -1 when the operation failed
'
' BEHAVIOR
'   In order:
'     - checks the names it uses, then builds the run ID
'     - clears every result table, then Findings_Rows and
'       Findings_Summary
'     - marks Findings and every result sheet STALE and the run CURRENT
'     - restores the Excel settings and appends the Log row CLEARED
'
' ERROR POLICY
'   A VBA error is recorded as the FAILED outcome and returns -1; the
'   message is kept for WB_ClearOutputs
'
' DEPENDENCIES
'   CheckNames, ResultTables, RecordFailure, WB_Common
'
' NOTES
'   A failure at the names stage writes nothing, not even a Log row
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "WB_ClearAdapter.WB_ClearOutputsSilent"

    Dim State               As Variant      'Saved Excel settings
    Dim Started             As Date         'Start of the operation
    Dim RunId               As String       'Run ID of the operation
    Dim Result              As Long         'Return value, -1 when failed
    Dim Outcome             As String       'CLEARED or FAILED
    Dim FirstError          As String       'First error, for the Log
    Dim Restored            As Boolean      'True when the settings came back
    Dim Stage               As String       'Stage running, for the error text
    Dim Table               As Variant      'A table to clear

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Start the run and quiet Excel
        Started = Now
        mFailure = vbNullString
        mLogError = vbNullString
        State = SaveState()
        Result = -1
        On Error GoTo Failed
        QuietState

'------------------------------------------------------------------------------
' READ SETUP
'------------------------------------------------------------------------------
    'Check every name before anything is written
        Stage = "names"
        CheckNames
        RunId = NewRunId(OPERATION_NAME, Started)

'------------------------------------------------------------------------------
' CLEAR TABLES
'------------------------------------------------------------------------------
    'Clear every result table, then the findings
        Stage = "clear"
        For Each Table In ResultTables()
            WriteTable CStr(Table), Empty
        Next Table
        WriteTable "Findings_Rows", Empty
        WriteTable "Findings_Summary", Empty

'------------------------------------------------------------------------------
' SET STATUSES
'------------------------------------------------------------------------------
    'Mark the cleared areas stale and the run current
        Stage = "statuses"
        SetStatus "Findings", "STALE", RunId, Started
        MarkResults "STALE", RunId, Started
        SetRun OPERATION_NAME, "CURRENT", RunId, Started
        Outcome = "CLEARED"
        Result = 0

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
Finish:
    'Restore Excel and log the run, except after a names failure
        Restored = RestoreState(State)
        If Stage <> "names" Then mLogError = AppendLog(OPERATION_NAME, RunId, Started, Outcome, Restored, FirstError)
    'Return the outcome
        WB_ClearOutputsSilent = Result
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Failed:
    'Keep the error for the Log and for WB_ClearOutputs
        FirstError = "VBA error " & Err.Number & " in " & Stage & ": " & Err.Description
        mFailure = FirstError
        Result = -1
        Outcome = "FAILED"
    'Record the failure after the names stage
        If Stage <> "names" Then RecordFailure RunId, Started
        Resume Finish

End Function

'
'------------------------------------------------------------------------------
'
'                              NAMES AND FAILURE
'
'------------------------------------------------------------------------------
'

Private Function ResultTables() As Variant

'
'------------------------------------------------------------------------------
'                            LIST THE RESULT TABLES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns every table of the result areas
'
' WHY THIS EXISTS
'   The clear empties every result area (workbook contract, operations)
'
' INPUTS
'   None
'
' RETURNS
'   0-based array of table anchor names, sheet by sheet
'
' BEHAVIOR
'   Constant list, in the order of the sheets of WB_Common.ResultSheets
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   tools/test_workbook_tools.py checks the list against the layout
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the tables of every result sheet
        ResultTables = Array( _
            "Calibration_Optimiser", "Calibration_Buckets", "Calibration_Residuals", _
            "Backtest_Scores", "Backtest_Outcome", _
            "CashFlows_Table", _
            "EVE_Scenarios", "EVE_Summary", _
            "Gap_Table", _
            "Measures_Table")

End Function

Private Sub CheckNames()

'
'------------------------------------------------------------------------------
'                        REQUIRE THE NAMES OF THE CLEAR
'------------------------------------------------------------------------------
' PURPOSE
'   Requires every name the clear uses to exist and to be on its sheet
'
' WHY THIS EXISTS
'   The clear checks every name before it writes anything (workbook
'   contract, defined names)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Passes the names of each sheet to RequireNames
'
' ERROR POLICY
'   As RequireNames: raises vbObjectError + 1401 for a missing or misplaced
'   name
'
' DEPENDENCIES
'   RequireNames
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CHECK NAMES
'------------------------------------------------------------------------------
    'Require the names of every sheet the clear writes
        RequireNames Array( _
            "shFindings", "Findings_Status Findings_Summary Findings_Rows", _
            "shCalibration", "Calibration_Status Calibration_Optimiser Calibration_Buckets Calibration_Residuals", _
            "shBacktest", "Backtest_Status Backtest_Scores Backtest_Outcome", _
            "shCashFlows", "CashFlows_Status CashFlows_Table", _
            "shEVE", "EVE_Status EVE_Scenarios EVE_Summary", _
            "shGap", "Gap_Status Gap_Table", _
            "shMeasures", "Measures_Status Measures_Table", _
            "shLog", "Log_Runs Run_Status Run_ID Run_Operation Run_Timestamp Run_Commit", _
            "shReadme", "Build_Commit")

End Sub

Private Sub RecordFailure(ByVal RunId As String, ByVal Started As Date)

'
'------------------------------------------------------------------------------
'                            RECORD A FAILED CLEAR
'------------------------------------------------------------------------------
' PURPOSE
'   After a VBA error, marks Findings, every result sheet and the run
'   FAILED
'
' WHY THIS EXISTS
'   A failed clear may have cleared some tables and not others; no area it
'   may have changed can stay CURRENT or STALE (status and staleness)
'
' INPUTS
'   RunId
'     Run ID of the operation
'
'   Started
'     Start of the operation
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sets each status on its own, so that a sheet that cannot be written
'   does not stop the others. Import and Reconciliation keep their status:
'   the clear never writes them
'
' ERROR POLICY
'   Best-effort: an error in one step leaves that step undone and the next
'   steps run
'
' DEPENDENCIES
'   SetStatus, ResultSheets, SetRun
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
    Const PROC_NAME         As String = "WB_ClearAdapter.RecordFailure"

    Dim Sheet               As Variant      'A result sheet

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Do as much as possible after an error
        On Error Resume Next

'------------------------------------------------------------------------------
' RECORD FAILURE
'------------------------------------------------------------------------------
    'Mark the findings and each result sheet failed
        SetStatus "Findings", "FAILED", RunId, Started
        For Each Sheet In ResultSheets()
            SetStatus CStr(Sheet), "FAILED", RunId, Started
        Next Sheet
    'Mark the run failed
        SetRun OPERATION_NAME, "FAILED", RunId, Started

End Sub
