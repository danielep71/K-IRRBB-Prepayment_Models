Attribute VB_Name = "EXAMPLE_Rates"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: EXAMPLE_Rates
'------------------------------------------------------------------------------
' PURPOSE
'   Example of the supported facade on synthetic data: the pool SMM of one
'   month, its CPR, the SMM of a target CPR and the range error
'
' WHY THIS EXISTS
'   Shows a caller how to use the SMM and CPR conversions listed in
'   docs/PUBLIC_API.txt, and what they return, on numbers anyone can check
'   by hand (#44). It is in the test build only; the production build
'   excludes examples/
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   EXAMPLE_Rates_Run runs four steps and returns one line per step and a
'   summary line
'
' ERROR POLICY
'   See EXAMPLE_Rates_Run
'
' DEPENDENCIES
'   PREPAY_Rates only: PREPAY_CprFromSmm and PREPAY_SmmFromCpr
'
' NOTES
'   The inputs are synthetic, made up for this example and taken from no
'   portfolio: one month of two loans, written in EXAMPLE_Rates_Run. The
'   expected values were computed outside the toolkit with the Python 3
'   decimal module at 50 digits on 2026-12-11, rounded to double. Run it
'   from the Immediate window of the test workbook:
'       ?EXAMPLE_Rates_Run
'
' UPDATED
'   2026-12-11
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'Range error of the facade, as docs/PUBLIC_API.txt lists it
    Private Const ERR_RANGE     As Long = 1001                  'A rate is outside [0, 1] or not a number
    Private Const ERR_SOURCE    As String = "PREPAY_Rates"      'Error source of the facade

    'Steps of the example
    Private Const STEP_COUNT    As Long = 4                     'Steps in EXAMPLE_Rates_Run


'
'------------------------------------------------------------------------------
'
'                                    EXAMPLE
'
'------------------------------------------------------------------------------
'

Public Function EXAMPLE_Rates_Run() As String

'
'------------------------------------------------------------------------------
'                         RUN THE FACADE RATES EXAMPLE
'------------------------------------------------------------------------------
' PURPOSE
'   Runs the four steps of the example and returns what each one gave
'
' WHY THIS EXISTS
'   The entry point of the example, for the Immediate window
'   (?EXAMPLE_Rates_Run) and for tools/Certify-Workbook.ps1
'
' INPUTS
'   None
'
' RETURNS
'   One line per step, starting PASS or FAIL, then the summary
'   "EXAMPLE_Rates_Run: <n> of 4 as expected"; lines joined by vbLf. A
'   PASS line shows the expected value as written here, so the text is the
'   same on every host; a FAIL line adds the value the step gave
'
' BEHAVIOR
'   One synthetic month, two loans of one segment and currency:
'     - L1: balance(t-1) 150,000, scheduled principal 1,500, no other
'       change, prepaid 4,950 (PARTIAL), so A = 148,500
'     - L2: balance(t-1) 100,000, scheduled principal 1,000, no other
'       change, nothing prepaid, so A = 99,000
'   Steps, each compared with its expected value at abs 1e-12:
'     - 1: pool SMM = (4,950 + 0) / (148,500 + 99,000) = 0.02, balance
'       weighted as docs/methodology/MODEL_CONTRACTS.md defines it
'     - 2: PREPAY_CprFromSmm(0.02) = 1 - 0.98^12 = 0.21528327626519997
'     - 3: PREPAY_SmmFromCpr(0.1) = 1 - 0.9^(1/12) = 0.008741610954696706
'     - 4: PREPAY_CprFromSmm(1.2) raises vbObjectError + 1001 with source
'       PREPAY_Rates: the facade rejects a rate outside [0, 1]
'
' ERROR POLICY
'   The range error of step 4 is expected and reported as a line; any
'   other error propagates to the caller
'
' DEPENDENCIES
'   PREPAY_CprFromSmm, PREPAY_SmmFromCpr, AddCheck, AddLine, RaisesRange
'
' NOTES
'   Writes no cell and changes no Excel setting
'
' UPDATED
'   2026-12-11
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "EXAMPLE_Rates.EXAMPLE_Rates_Run"

    Dim Available       As Double       'Pool amount available to prepay, sum of A
    Dim Prepaid         As Double       'Pool prepaid principal, sum of P
    Dim PoolSmm         As Double       'Pool SMM of the month
    Dim Report          As String       'Lines written so far
    Dim Passed          As Long         'Steps as expected

'------------------------------------------------------------------------------
' COMPUTE POOL SMM
'------------------------------------------------------------------------------
    'Sum A and P over the two synthetic loans
        Available = (150000# - 1500#) + (100000# - 1000#)
        Prepaid = 4950# + 0#
    'Weight by balance: pool SMM = sum of P / sum of A
        PoolSmm = Prepaid / Available
        AddCheck "1 pool SMM", PoolSmm, "0.02", Report, Passed

'------------------------------------------------------------------------------
' CONVERT WITH THE FACADE
'------------------------------------------------------------------------------
    'Annualise the pool SMM
        AddCheck "2 CPR of SMM 0.02", PREPAY_CprFromSmm(PoolSmm), _
            "0.21528327626519997", Report, Passed
    'Convert a target CPR of 10 % to its monthly rate
        AddCheck "3 SMM of CPR 0.1", PREPAY_SmmFromCpr(0.1), _
            "0.008741610954696706", Report, Passed

'------------------------------------------------------------------------------
' REJECT A RATE OUT OF RANGE
'------------------------------------------------------------------------------
    'Expect the range error of the facade for SMM 1.2
        If RaisesRange(1.2) Then
            Passed = Passed + 1
            AddLine Report, "PASS 4 SMM 1.2 rejected: vbObjectError + " & CStr(ERR_RANGE) & _
                " from " & ERR_SOURCE
        Else
            AddLine Report, "FAIL 4 SMM 1.2 not rejected with vbObjectError + " & CStr(ERR_RANGE)
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Append the summary line and return the report
        AddLine Report, "EXAMPLE_Rates_Run: " & CStr(Passed) & " of " & CStr(STEP_COUNT) & " as expected"
        EXAMPLE_Rates_Run = Report

End Function

'
'------------------------------------------------------------------------------
'
'                                    HELPERS
'
'------------------------------------------------------------------------------
'

Private Sub AddCheck( _
    ByVal Label As String, _
    ByVal Actual As Double, _
    ByVal ExpectedText As String, _
    ByRef Report As String, _
    ByRef Passed As Long)
'
'------------------------------------------------------------------------------
'                        COMPARE ONE STEP AND REPORT IT
'------------------------------------------------------------------------------
' PURPOSE
'   Adds a PASS line and counts the step when Actual is within abs 1e-12
'   of the expected value, else adds a FAIL line with both values
'
' INPUTS
'   Label
'     Step number and what it computes
'
'   Actual
'     Value the step gave
'
'   ExpectedText
'     Value computed outside the toolkit, as text with a full stop; read
'     with Val, which ignores the regional settings
'
'   Report
'     Lines so far; the new line is appended
'
'   Passed
'     Steps as expected so far; incremented on a pass
'
' RETURNS
'   Nothing
'
' UPDATED
'   2026-12-11
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'Report the step against its expected value
        If Abs(Actual - Val(ExpectedText)) <= Val("1E-12") Then
            Passed = Passed + 1
            AddLine Report, "PASS " & Label & " = " & ExpectedText & " (abs 1e-12)"
        Else
            AddLine Report, "FAIL " & Label & " = " & NumberText(Actual) & ", expected " & _
                ExpectedText & " (abs 1e-12)"
        End If

End Sub

Private Sub AddLine(ByRef Report As String, ByVal Text As String)

'
'------------------------------------------------------------------------------
'                         APPEND A LINE TO THE REPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Appends Text to Report, after a vbLf when Report is not empty
'
' INPUTS
'   Report
'     Lines so far
'
'   Text
'     Line to append
'
' RETURNS
'   Nothing
'
' UPDATED
'   2026-12-11
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' APPEND
'------------------------------------------------------------------------------
    'Separate lines with vbLf
        If Len(Report) = 0 Then
            Report = Text
        Else
            Report = Report & vbLf & Text
        End If

End Sub

Private Function NumberText(ByVal Value As Double) As String

'
'------------------------------------------------------------------------------
'                        PRINT A NUMBER WITHOUT LOCALE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Value as Str$ prints it, with a leading zero before the point;
'   used for the value of a failed step
'
' RETURNS
'   The text of Value, with a full stop as decimal separator whatever the
'   regional settings and up to 15 significant digits, for example "0.02"
'   for 0.02
'
' NOTES
'   Str$ always uses a full stop, unlike CStr and Format$
'
' UPDATED
'   2026-12-11
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Print without the leading space of a positive number
        NumberText = Trim$(Str$(Value))
    'Add the zero that Str$ omits before the point
        If Left$(NumberText, 1) = "." Then NumberText = "0" & NumberText

End Function

Private Function RaisesRange(ByVal Smm As Double) As Boolean

'
'------------------------------------------------------------------------------
'                     CHECK THAT THE FACADE REJECTS A RATE
'------------------------------------------------------------------------------
' PURPOSE
'   True when PREPAY_CprFromSmm raises its range error for Smm
'
' INPUTS
'   Smm
'     Monthly rate passed to the facade
'
' RETURNS
'   True when the call raises vbObjectError + 1001 with source
'   PREPAY_Rates, False when it returns or raises another error
'
' UPDATED
'   2026-12-11
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "EXAMPLE_Rates.RaisesRange"

    Dim Cpr             As Double       'Converted rate, unused

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Catch the range error of the facade
        On Error GoTo Raised

'------------------------------------------------------------------------------
' CALL FACADE
'------------------------------------------------------------------------------
    'Convert the rate; reaching the next line means it was accepted
        Cpr = PREPAY_CprFromSmm(Smm)
        RaisesRange = False

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Raised:
    'Report whether the error is the range error of the facade
        RaisesRange = ((Err.Number = vbObjectError + ERR_RANGE) And (Err.Source = ERR_SOURCE))

End Function
