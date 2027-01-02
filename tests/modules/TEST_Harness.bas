Attribute VB_Name = "TEST_Harness"

Option Explicit

'
'==============================================================================
' MODULE: TEST_Harness
'==============================================================================
' PURPOSE
'   Test harness of the test build (docs/WORKBOOK_CONTRACT.md, W8): a case
'   registry, a runner with the outcomes NOT RUN, ERROR, FAIL and PASS, and
'   the failure-injection path of docs/EXCEL_EVIDENCE.md, stage 4
'
' WHY THIS EXISTS
'   The VBA cases run in Excel only; the harness runs them all, records each
'   outcome in the Tests sheet and proves that a failing check is reported
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Entry points:
'     - TEST_RunAll        Runs every case, writes the Tests sheet and shows
'                          the summary line in a message box
'     - TEST_RunInjected   The same with an injected failure in
'                          INJECTED_CASE
'     - TEST_Run           Function behind both; returns the summary line
'     - TEST_RunCases      Pure runner; returns the case table without
'                          touching the workbook
'   Outcomes:
'     - PASS     the case ran and every check held
'     - FAIL     the case ran and at least one check failed
'     - ERROR    the case raised a VBA error
'     - NOT RUN  the case was not reached because the run stopped
'
' ERROR POLICY
'   An error of a case is recorded as its ERROR outcome; an error of the
'   harness itself is returned as a FAILED summary line and written to
'   Tests_Status where possible
'
' DEPENDENCIES
'   TEST_Rates, TEST_Incentive, TEST_Data, TEST_Import,
'   TEST_ImportAdapter; Excel object model (Application, ThisWorkbook
'   names Tests_Cases and Tests_Status)
'
' NOTES
'   State ownership: writes the Tests_Cases table and Tests_Status.
'   DATA-REJECT-01 drives the import adapter, which writes the Import,
'   Findings, Reconciliation and Log areas and the statuses; the case
'   restores the settings and control totals it sets. Saves Calculation,
'   EnableEvents, ScreenUpdating and DisplayAlerts and restores them on
'   every exit path
'
' UPDATED
'   2027-01-02
'==============================================================================

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const COLS          As Long = 4         'case_id, outcome, injected, message

'------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'------------------------------------------------------------------------------
    Public Const INJECTED_CASE As String = "RATE-CONV-02"   'Case of the injected failure

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    Private mFailures           As String           'Failures of the running case, "; " joined
    Private mInjectActive       As Boolean          'True while the running case is injected


'
'------------------------------------------------------------------------------
'
'                                   REGISTRY
'
'------------------------------------------------------------------------------
'

Private Function CaseIds() As Variant

'
'------------------------------------------------------------------------------
'                            LIST THE HARNESS CASES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns every case of the harness, in run order
'
' WHY THIS EXISTS
'   TEST_Run runs and reports the cases in this order; RunCase maps each to
'   its procedure
'
' INPUTS
'   None
'
' RETURNS
'   0-based array of case IDs. IDs without a UNIT- prefix are cases of
'   docs/methodology/TEST_CASES.md
'
' BEHAVIOR
'   Constant list
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   UNIT-CLEAR-01 runs after DATA-REJECT-01 and leaves the outputs cleared
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the cases in run order
        CaseIds = Array("UNIT-HARNESS-01", "RATE-CONV-01", "RATE-CONV-02", "UNIT-RATE-BOUNDS-01", _
            "RATE-POOL-01", "RATE-POOL-02", "RATE-PERIOD-01", "UNIT-POOL-ARGS-01", _
            "INC-CALC-01", "INC-CURVE-01", "INC-LAG-01", "UNIT-INC-ARGS-01", _
            "UNIT-CSV-01", "DATA-PARSE-01", "DATA-SHA-01", "DATA-IDENT-01", "DATA-EXPO-01", _
            "DATA-RENEG-01", "DATA-EVENT-01", "DATA-INVALID-01", "DATA-PIT-01", "DATA-VALID-01", _
            "DATA-RECON-01", "DATA-REJECT-01", "UNIT-CLEAR-01")

End Function

Private Sub RunCase(ByVal CaseId As String)

'
'------------------------------------------------------------------------------
'                                 RUN ONE CASE
'------------------------------------------------------------------------------
' PURPOSE
'   Runs the procedure of one case
'
' WHY THIS EXISTS
'   The registry of the harness: one case ID, one procedure
'
' INPUTS
'   CaseId
'     A case ID of CaseIds
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls the procedure of the case; its checks report through TEST_Check*
'
' ERROR POLICY
'   Raises vbObjectError + 1 for an ID not in the registry; an error of the
'   case procedure propagates
'
' DEPENDENCIES
'   TEST_Rates, TEST_Incentive, TEST_Data, TEST_Import,
'   TEST_ImportAdapter, CaseHarness
'
' NOTES
'   None
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "TEST_Harness.RunCase"

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Call the procedure of the case
        Select Case CaseId
            Case "UNIT-HARNESS-01"
                CaseHarness
            Case "RATE-CONV-01"
                TEST_Rates.TEST_RateConv01
            Case "RATE-CONV-02"
                TEST_Rates.TEST_RateConv02
            Case "UNIT-RATE-BOUNDS-01"
                TEST_Rates.TEST_RateBounds01
            Case "RATE-POOL-01", "RATE-POOL-02"
                TEST_Rates.TEST_RatePool CaseId
            Case "RATE-PERIOD-01"
                TEST_Rates.TEST_RatePeriod01
            Case "UNIT-POOL-ARGS-01"
                TEST_Rates.TEST_PoolArgs01
            Case "INC-CALC-01"
                TEST_Incentive.TEST_IncCalc01
            Case "INC-CURVE-01"
                TEST_Incentive.TEST_IncCurve01
            Case "INC-LAG-01"
                TEST_Incentive.TEST_IncLag01
            Case "UNIT-INC-ARGS-01"
                TEST_Incentive.TEST_IncArgs01
            Case "UNIT-CSV-01"
                TEST_Data.TEST_UnitCsv01
            Case "DATA-PARSE-01"
                TEST_Data.TEST_DataParse01
            Case "DATA-SHA-01"
                TEST_Data.TEST_DataSha01
            Case "DATA-IDENT-01", "DATA-EXPO-01", "DATA-RENEG-01", "DATA-EVENT-01", "DATA-INVALID-01", _
                "DATA-PIT-01", "DATA-VALID-01", "DATA-RECON-01"
                TEST_Import.TEST_ImportCase CaseId
            Case "DATA-REJECT-01"
                TEST_ImportAdapter.TEST_DataReject01
            Case "UNIT-CLEAR-01"
                TEST_ImportAdapter.TEST_UnitClear01
            Case Else
                Err.Raise vbObjectError + 1, "TEST_Harness", _
                    "Case not in the registry: " & CaseId
        End Select

End Sub

'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Sub TEST_RunAll()

'
'------------------------------------------------------------------------------
'                                RUN EVERY CASE
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every case and shows the summary line
'
' WHY THIS EXISTS
'   The macro the operator runs from the test build
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs TEST_Run without an injected case, then shows its summary line
'
' ERROR POLICY
'   None; a harness failure is shown as a FAILED summary line
'
' DEPENDENCIES
'   TEST_Run, Report
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN CASES
'------------------------------------------------------------------------------
    'Run every case and show the outcome
        Report TEST_Run(vbNullString)

End Sub

Public Sub TEST_RunInjected()

'
'------------------------------------------------------------------------------
'                   RUN EVERY CASE WITH AN INJECTED FAILURE
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every case with an injected failure in INJECTED_CASE and shows the
'   summary line
'
' WHY THIS EXISTS
'   The failure-injection path of docs/EXCEL_EVIDENCE.md, stage 4
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs TEST_Run with INJECTED_CASE, then shows its summary line
'
' ERROR POLICY
'   None; a harness failure is shown as a FAILED summary line
'
' DEPENDENCIES
'   TEST_Run, Report
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN CASES
'------------------------------------------------------------------------------
    'Run every case with the injected failure and show the outcome
        Report TEST_Run(INJECTED_CASE)

End Sub

Public Function TEST_Run(Optional ByVal InjectCase As String = "") As String ' style-ignore: NullString

'
'------------------------------------------------------------------------------
'                          RUN AND RECORD EVERY CASE
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every case, writes the Tests sheet and returns the summary line
'
' WHY THIS EXISTS
'   One function behind TEST_RunAll and TEST_RunInjected, also called by
'   tools/Certify-Workbook.ps1
'
' INPUTS
'   InjectCase
'     Case whose checks are inverted; "" for none
'
' RETURNS
'   "<passed> of <total> PASS", with " (injected failure in <case>)" when a
'   case is injected; "FAILED harness error <number>: <description>" when
'   the harness itself fails
'
' BEHAVIOR
'   Saves the application settings, runs the cases with screen updating off,
'   writes the case table and a CURRENT status, then restores the settings
'
' ERROR POLICY
'   A harness error is returned as the FAILED line and written to
'   Tests_Status where possible; the settings are restored on every path
'
' DEPENDENCIES
'   TEST_RunCases, SummaryLine, WriteResults, MarkFailed
'
' NOTES
'   The signature and the summary text are pinned by
'   tools/test_workbook_tools.py and read by tools/Certify-Workbook.ps1
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "TEST_Harness.TEST_Run"

    Dim Calc                As Long         'Saved Calculation
    Dim Events              As Boolean      'Saved EnableEvents
    Dim Screen              As Boolean      'Saved ScreenUpdating
    Dim Alerts              As Boolean      'Saved DisplayAlerts
    Dim Results             As Variant      'Case table
    Dim Summary             As String       'Summary line

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Save the application settings the run may change
        Calc = Application.Calculation
        Events = Application.EnableEvents
        Screen = Application.ScreenUpdating
        Alerts = Application.DisplayAlerts
    'Report a harness error as the FAILED line
        On Error GoTo Failed

'------------------------------------------------------------------------------
' RUN CASES
'------------------------------------------------------------------------------
    'Run every case without redrawing the screen
        Application.ScreenUpdating = False
        Results = TEST_RunCases(InjectCase)
    'Write the case table and the CURRENT status
        Summary = SummaryLine(Results, InjectCase)
        WriteResults Results, "CURRENT " & Summary & " at " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    'Return the summary line
        TEST_Run = Summary

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
Restore:
    'Restore the application settings
        Application.Calculation = Calc
        Application.EnableEvents = Events
        Application.ScreenUpdating = Screen
        Application.DisplayAlerts = Alerts
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Failed:
    'Return and record the harness error
        TEST_Run = "FAILED harness error " & Err.Number & ": " & Err.Description
        MarkFailed TEST_Run
    'Restore the settings on the way out
        Resume Restore

End Function

Public Function TEST_RunCases(Optional ByVal InjectCase As String = "") As Variant ' style-ignore: NullString

'
'------------------------------------------------------------------------------
'                     RUN EVERY CASE WITHOUT THE WORKBOOK
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every case and returns the case table
'
' WHY THIS EXISTS
'   The pure runner behind TEST_Run, which does not touch the workbook
'
' INPUTS
'   InjectCase
'     Case whose checks are inverted; "" for none
'
' RETURNS
'   A 1-based (cases x 4) array of case_id, outcome, injected flag and
'   message
'
' BEHAVIOR
'   Marks every case NOT RUN, then runs each in registry order
'
' ERROR POLICY
'   An error of a case is recorded as its ERROR outcome. Cases after a
'   harness failure stay NOT RUN
'
' DEPENDENCIES
'   CaseIds, RunOne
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
    Const PROC_NAME         As String = "TEST_Harness.TEST_RunCases"

    Dim Ids                 As Variant      'Case IDs in run order
    Dim Out()               As Variant      'Case table
    Dim I                   As Long         'Case row
    Dim N                   As Long         'Number of cases

'------------------------------------------------------------------------------
' PREPARE TABLE
'------------------------------------------------------------------------------
    'Mark every case NOT RUN
        Ids = CaseIds()
        N = UBound(Ids) - LBound(Ids) + 1
        ReDim Out(1 To N, 1 To COLS)
        For I = 1 To N
            Out(I, 1) = Ids(LBound(Ids) + I - 1)
            Out(I, 2) = "NOT RUN"
            Out(I, 3) = (Out(I, 1) = InjectCase)
            Out(I, 4) = vbNullString
        Next I

'------------------------------------------------------------------------------
' RUN CASES
'------------------------------------------------------------------------------
    'Run each case in order
        For I = 1 To N
            RunOne Out, I
        Next I
    'Return the case table
        TEST_RunCases = Out

End Function

'
'------------------------------------------------------------------------------
'
'                                    CHECKS
'
'------------------------------------------------------------------------------
'

Public Sub TEST_CheckNear( _
    ByVal Label As String, _
    ByVal Actual As Double, _
    ByVal Expected As Double, _
    ByVal Tolerance As Double, _
    Optional ByVal Relative As Boolean = False)
'
'------------------------------------------------------------------------------
'                      CHECK A NUMBER WITHIN A TOLERANCE
'------------------------------------------------------------------------------
' PURPOSE
'   Records a failure when Actual is not within the tolerance of Expected
'
' WHY THIS EXISTS
'   The numeric check of the case modules, with the tolerances of
'   docs/methodology/TEST_CASES.md
'
' INPUTS
'   Label
'     Name of the check in the failure message
'
'   Actual
'     Value computed
'
'   Expected
'     Value expected
'
'   Tolerance
'     Absolute tolerance, or relative tolerance when Relative is True
'
'   Relative
'     True for a relative tolerance
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Abs: |actual - expected| <= tol. Rel: <= tol x max(1, |expected|)
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   AddFailure
'
' NOTES
'   An injected case compares with expected + 1, so the real comparison
'   path must report the failure
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "TEST_Harness.TEST_CheckNear"

    Dim Limit               As Double       'Tolerance in effect

'------------------------------------------------------------------------------
' COMPUTE LIMIT
'------------------------------------------------------------------------------
    'Shift the expected value of an injected case
        If mInjectActive Then Expected = Expected + 1#
    'Scale a relative tolerance by max(1, |expected|)
        Limit = Tolerance
        If Relative Then
            If Abs(Expected) > 1# Then Limit = Tolerance * Abs(Expected)
        End If

'------------------------------------------------------------------------------
' CHECK VALUE
'------------------------------------------------------------------------------
    'Record a value outside the limit
        If Not (Abs(Actual - Expected) <= Limit) Then
            AddFailure Label & ": got " & CStr(Actual) & ", expected " & CStr(Expected) & _
                       " within " & CStr(Limit)
        End If

End Sub

Public Sub TEST_CheckTrue(ByVal Label As String, ByVal Condition As Boolean)

'
'------------------------------------------------------------------------------
'                              CHECK A CONDITION
'------------------------------------------------------------------------------
' PURPOSE
'   Records a failure when Condition is False
'
' WHY THIS EXISTS
'   The boolean check of the case modules
'
' INPUTS
'   Label
'     Name of the check, recorded as the failure
'
'   Condition
'     Condition that must hold
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   An injected case inverts the condition
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   AddFailure
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CHECK CONDITION
'------------------------------------------------------------------------------
    'Invert the condition of an injected case
        If mInjectActive Then Condition = Not Condition
    'Record a condition that does not hold
        If Not Condition Then AddFailure Label

End Sub

Public Sub TEST_CheckEqual(ByVal Label As String, ByVal Actual As String, ByVal Expected As String)

'
'------------------------------------------------------------------------------
'                               CHECK EQUAL TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Records a failure when Actual differs from Expected
'
' WHY THIS EXISTS
'   The text check of the case modules
'
' INPUTS
'   Label
'     Name of the check in the failure message
'
'   Actual
'     Text computed
'
'   Expected
'     Text expected
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Exact, case-sensitive text comparison
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   AddFailure
'
' NOTES
'   An injected case compares with a changed expected text, so the real
'   comparison path must report it
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CHECK TEXT
'------------------------------------------------------------------------------
    'Change the expected text of an injected case
        If mInjectActive Then Expected = Expected & "#"
    'Record a text that differs
        If StrComp(Actual, Expected, vbBinaryCompare) <> 0 Then
            AddFailure Label & ": got """ & Actual & """, expected """ & Expected & """"
        End If

End Sub

'
'------------------------------------------------------------------------------
'
'                                  INTERNALS
'
'------------------------------------------------------------------------------
'

Private Sub RunOne(ByRef Out() As Variant, ByVal Row As Long)

'
'------------------------------------------------------------------------------
'                          RUN ONE CASE AND RECORD IT
'------------------------------------------------------------------------------
' PURPOSE
'   Runs the case of one row of the case table and records its outcome
'
' WHY THIS EXISTS
'   An error of one case must not stop the run
'
' INPUTS
'   Out
'     Case table of TEST_RunCases
'
'   Row
'     Row of the case
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs the case with its injection flag, then records PASS, or FAIL with
'   the failures, prefixed "INJECTED: " for an injected case
'
' ERROR POLICY
'   An error of the case is recorded as ERROR with its number and
'   description
'
' DEPENDENCIES
'   RunCase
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
    Const PROC_NAME         As String = "TEST_Harness.RunOne"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Start the case with no failure and its injection flag
        mFailures = vbNullString
        mInjectActive = CBool(Out(Row, 3))
    'Record an error of the case as ERROR
        On Error GoTo Errored

'------------------------------------------------------------------------------
' RUN CASE
'------------------------------------------------------------------------------
    'Run the case
        RunCase CStr(Out(Row, 1))
        On Error GoTo 0
        mInjectActive = False

'------------------------------------------------------------------------------
' RECORD OUTCOME
'------------------------------------------------------------------------------
    'Record PASS, or FAIL with the failures
        If Len(mFailures) = 0 Then
            Out(Row, 2) = "PASS"
        Else
            Out(Row, 2) = "FAIL"
            Out(Row, 4) = mFailures
        End If
    'Mark the message of an injected case
        If Out(Row, 3) Then Out(Row, 4) = "INJECTED: " & Out(Row, 4)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Errored:
    'Record the error of the case
        mInjectActive = False
        Out(Row, 2) = "ERROR"
        Out(Row, 4) = "VBA error " & Err.Number & ": " & Err.Description

End Sub

Private Sub Report(ByVal Summary As String)

'
'------------------------------------------------------------------------------
'                            SHOW THE SUMMARY LINE
'------------------------------------------------------------------------------
' PURPOSE
'   Shows the outcome to the operator
'
' INPUTS
'   Summary
'     Summary line of TEST_Run
'
' NOTES
'   A harness failure is never silent
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' SHOW OUTCOME
'------------------------------------------------------------------------------
    'Show a failure as critical, any other line as information
        If Left$(Summary, 6) = "FAILED" Then
            MsgBox Summary, vbCritical, "TEST_Harness"
        Else
            MsgBox Summary, vbInformation, "TEST_Harness"
        End If

End Sub

Private Sub MarkFailed(ByVal Text As String)

'
'------------------------------------------------------------------------------
'                           RECORD A HARNESS FAILURE
'------------------------------------------------------------------------------
' PURPOSE
'   Replaces an earlier CURRENT status where the sheet can still be written
'
' INPUTS
'   Text
'     FAILED line of TEST_Run
'
' ERROR POLICY
'   Best-effort: the status cell itself may be what failed, so a second
'   error here is ignored
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WRITE STATUS
'------------------------------------------------------------------------------
    'Ignore a second error while writing the status
        On Error Resume Next
        ThisWorkbook.Names("Tests_Status").RefersToRange.Value = Text

End Sub

Private Sub AddFailure(ByVal Text As String)

'
'------------------------------------------------------------------------------
'                               RECORD A FAILURE
'------------------------------------------------------------------------------
' PURPOSE
'   Appends one failure to the failures of the running case
'
' INPUTS
'   Text
'     Failure message
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RECORD FAILURE
'------------------------------------------------------------------------------
    'Append the failure, "; " joined
        If Len(mFailures) > 0 Then mFailures = mFailures & "; "
        mFailures = mFailures & Text

End Sub

Private Sub CaseHarness()

'
'------------------------------------------------------------------------------
'                             RUN UNIT-HARNESS-01
'------------------------------------------------------------------------------
' PURPOSE
'   Checks that the checks detect a mismatch
'
' BEHAVIOR
'   Runs one failing check in isolation and confirms it was recorded, then
'   restores the state of the real case
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "TEST_Harness.CaseHarness"

    Dim Saved               As String       'Failures of the real case
    Dim Detected            As Boolean      'True when the probe failure was recorded
    Dim Inject              As Boolean      'Injection flag of the real case

'------------------------------------------------------------------------------
' PROBE CHECK
'------------------------------------------------------------------------------
    'Isolate the probe from the state of the real case
        Saved = mFailures
        Inject = mInjectActive
        mInjectActive = False
        mFailures = vbNullString
    'Run one failing check and see whether it was recorded
        TEST_CheckNear "probe", 1#, 2#, 0.5
        Detected = (Len(mFailures) > 0)
    'Restore the state of the real case
        mFailures = Saved
        mInjectActive = Inject

'------------------------------------------------------------------------------
' CHECK RESULT
'------------------------------------------------------------------------------
    'Check that the failure was recorded and that an equal value passes
        TEST_CheckTrue "a failing check is recorded", Detected
        TEST_CheckNear "an equal value passes", 0.25, 0.25, 0#

End Sub

Private Function SummaryLine(ByVal Results As Variant, ByVal InjectCase As String) As String

'
'------------------------------------------------------------------------------
'                            BUILD THE SUMMARY LINE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns "<passed> of <total> PASS", with the injected case when there is
'   one
'
' INPUTS
'   Results
'     Case table of TEST_RunCases
'
'   InjectCase
'     Injected case; "" for none
'
' NOTES
'   The text is pinned by tools/test_workbook_tools.py and read by
'   tools/Certify-Workbook.ps1
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "TEST_Harness.SummaryLine"

    Dim I                   As Long         'Case row
    Dim Passed              As Long         'Cases that passed
    Dim Total               As Long         'Cases in the table

'------------------------------------------------------------------------------
' COUNT PASSES
'------------------------------------------------------------------------------
    'Count the cases that passed
        Total = UBound(Results, 1)
        For I = 1 To Total
            If Results(I, 2) = "PASS" Then Passed = Passed + 1
        Next I

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the counts and any injected case
        SummaryLine = Passed & " of " & Total & " PASS"
        If Len(InjectCase) > 0 Then SummaryLine = SummaryLine & " (injected failure in " & InjectCase & ")"

End Function

Private Sub WriteResults(ByVal Results As Variant, ByVal Status As String)

'
'------------------------------------------------------------------------------
'                            WRITE THE TESTS SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Replaces the rows of Tests_Cases with the case table and sets
'   Tests_Status
'
' INPUTS
'   Results
'     Case table of TEST_RunCases
'
'   Status
'     Text of Tests_Status
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "TEST_Harness.WriteResults"

    Dim Header              As Range        'Header row of Tests_Cases
    Dim LastRow             As Long         'Last used row below the header

'------------------------------------------------------------------------------
' CLEAR ROWS
'------------------------------------------------------------------------------
    'Clear the rows of the previous run
        Set Header = ThisWorkbook.Names("Tests_Cases").RefersToRange
        With Header.Worksheet
            LastRow = .Cells(.Rows.Count, Header.Column).End(xlUp).Row
            If LastRow > Header.Row Then
                .Range(Header.Offset(1, 0), .Cells(LastRow, Header.Column + COLS - 1)).ClearContents
            End If
        End With

'------------------------------------------------------------------------------
' WRITE ROWS
'------------------------------------------------------------------------------
    'Write the case table and the status
        Header.Offset(1, 0).Resize(UBound(Results, 1), COLS).Value = Results
        ThisWorkbook.Names("Tests_Status").RefersToRange.Value = Status

End Sub
