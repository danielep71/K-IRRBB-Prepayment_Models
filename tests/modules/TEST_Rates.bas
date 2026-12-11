Attribute VB_Name = "TEST_Rates"

Option Explicit
Option Private Module

'
'==============================================================================
' MODULE: TEST_Rates
'==============================================================================
' PURPOSE
'   VBA tests of the SMM and CPR conversions, run by TEST_Harness
'
' WHY THIS EXISTS
'   The conversions of the facade must hold on the grid and the worked check
'   of docs/methodology/TEST_CASES.md, and reject rates out of bounds
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Cases:
'     - RATE-CONV-01  Round trips SMM -> CPR -> SMM and CPR -> SMM -> CPR on
'       the grid of docs/methodology/TEST_CASES.md; rel 1e-12. At SMM
'       0.999999 the CPR, 1 - 1e-72, rounds to 1 in double precision, so no
'       round trip exists; that point checks CPR = 1 instead
'     - RATE-CONV-02  Worked check of the model contracts: A = 99,000,
'       SMM = 2,000 / 99,000, CPR = 1 - (1 - SMM)^12; abs 1e-12. Expected
'       values computed outside the toolkit with the Python 3.13 decimal
'       module at 50 digits on 2026-10-26, rounded to double:
'       SMM 0.020202020202020204, CPR 0.21722224381820712
'     - UNIT-RATE-BOUNDS-01  The facade rejects rates outside [0, 1] with
'       vbObjectError + 1001; not a register case
'
' ERROR POLICY
'   Checks report through TEST_Harness; an unexpected error propagates to
'   the harness, which records the case as ERROR
'
' DEPENDENCIES
'   PREPAY_Rates (PREPAY_CprFromSmm, PREPAY_SmmFromCpr), TEST_Harness
'
' NOTES
'   Long and very small literals are written as Val strings: the VBE
'   re-prints numeric literals, which would change the exported source and
'   may round them
'
' UPDATED
'   2026-10-26
'==============================================================================


'
'------------------------------------------------------------------------------
'
'                                    CASES
'
'------------------------------------------------------------------------------
'

Public Sub TEST_RateConv01()

'
'------------------------------------------------------------------------------
'                               RUN RATE-CONV-01
'------------------------------------------------------------------------------
' PURPOSE
'   Checks the SMM and CPR round trips on the grid of the case
'
' WHY THIS EXISTS
'   The harness entry of RATE-CONV-01 (TEST_Harness registry)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   For each grid point checks SMM -> CPR -> SMM (CPR = 1 at SMM 0.999999)
'   and CPR -> SMM -> CPR, relative tolerance 1e-12
'
' ERROR POLICY
'   Checks report through TEST_Harness; an error propagates
'
' DEPENDENCIES
'   PREPAY_CprFromSmm, PREPAY_SmmFromCpr, TEST_Harness.TEST_CheckNear, Tol
'
' NOTES
'   None
'
' UPDATED
'   2026-10-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Rates.TEST_RateConv01"

    Dim Grid            As Variant      'SMM and CPR points of the case
    Dim I               As Long         'Grid position
    Dim X               As Double       'Grid value

'------------------------------------------------------------------------------
' CHECK ROUND TRIPS
'------------------------------------------------------------------------------
    'Build the grid of the case
        Grid = Array(0#, Val("1E-08"), 0.02, 0.5, 0.999999, 1#)
    'Check both round trips at every grid point
        For I = LBound(Grid) To UBound(Grid)
            X = Grid(I)
            If X = 0.999999 Then
                TEST_Harness.TEST_CheckNear "CPR at SMM " & CStr(X), PREPAY_CprFromSmm(X), 1#, 0#
            Else
                TEST_Harness.TEST_CheckNear "SMM round trip at " & CStr(X), _
                    PREPAY_SmmFromCpr(PREPAY_CprFromSmm(X)), X, Tol(), True
            End If
            TEST_Harness.TEST_CheckNear "CPR round trip at " & CStr(X), _
                PREPAY_CprFromSmm(PREPAY_SmmFromCpr(X)), X, Tol(), True
        Next I

End Sub

Public Sub TEST_RateConv02()

'
'------------------------------------------------------------------------------
'                               RUN RATE-CONV-02
'------------------------------------------------------------------------------
' PURPOSE
'   Checks the worked example of the model contracts
'
' WHY THIS EXISTS
'   The harness entry of RATE-CONV-02 (TEST_Harness registry), also the
'   case of the injected failure (TEST_Harness.INJECTED_CASE)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Checks the available amount, the SMM, the CPR from the SMM and the SMM
'   from the CPR against values computed outside the toolkit, abs 1e-12
'
' ERROR POLICY
'   Checks report through TEST_Harness; an error propagates
'
' DEPENDENCIES
'   PREPAY_CprFromSmm, PREPAY_SmmFromCpr, TEST_Harness.TEST_CheckNear, Tol
'
' NOTES
'   None
'
' UPDATED
'   2026-10-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Rates.TEST_RateConv02"

    Dim Available       As Double       'Available amount A
    Dim Smm             As Double       'SMM of the example

'------------------------------------------------------------------------------
' COMPUTE EXAMPLE
'------------------------------------------------------------------------------
    'Compute A as balance(t-1) - scheduled_principal, no other_change
        Available = 100000# - 1000#
    'Compute the SMM of the prepaid amount
        Smm = 2000# / Available

'------------------------------------------------------------------------------
' CHECK VALUES
'------------------------------------------------------------------------------
    'Check A, the SMM and both conversions
        TEST_Harness.TEST_CheckNear "available amount A", Available, 99000#, Tol()
        TEST_Harness.TEST_CheckNear "SMM", Smm, Val("0.020202020202020204"), Tol()
        TEST_Harness.TEST_CheckNear "CPR", PREPAY_CprFromSmm(Smm), Val("0.21722224381820712"), Tol()
        TEST_Harness.TEST_CheckNear "SMM from CPR", PREPAY_SmmFromCpr(Val("0.21722224381820712")), _
            Val("0.020202020202020204"), Tol()

End Sub

Public Sub TEST_RateBounds01()

'
'------------------------------------------------------------------------------
'                           RUN UNIT-RATE-BOUNDS-01
'------------------------------------------------------------------------------
' PURPOSE
'   Checks that the facade rejects rates outside [0, 1]
'
' WHY THIS EXISTS
'   The harness entry of UNIT-RATE-BOUNDS-01 (TEST_Harness registry)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Checks that -0.01 and 1.01 are rejected and the bounds 0 and 1 accepted,
'   in both directions
'
' ERROR POLICY
'   Checks report through TEST_Harness; an error propagates
'
' DEPENDENCIES
'   Rejects, TEST_Harness.TEST_CheckTrue
'
' NOTES
'   None
'
' UPDATED
'   2026-10-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CHECK BOUNDS
'------------------------------------------------------------------------------
    'Reject rates just outside the bounds
        TEST_Harness.TEST_CheckTrue "SMM -0.01 rejected", Rejects(-0.01, True)
        TEST_Harness.TEST_CheckTrue "SMM 1.01 rejected", Rejects(1.01, True)
        TEST_Harness.TEST_CheckTrue "CPR -0.01 rejected", Rejects(-0.01, False)
        TEST_Harness.TEST_CheckTrue "CPR 1.01 rejected", Rejects(1.01, False)
    'Accept the bounds themselves
        TEST_Harness.TEST_CheckTrue "SMM 0 accepted", Not Rejects(0#, True)
        TEST_Harness.TEST_CheckTrue "CPR 1 accepted", Not Rejects(1#, False)

End Sub

'
'------------------------------------------------------------------------------
'
'                                   HELPERS
'
'------------------------------------------------------------------------------
'

Private Function Tol() As Double

'
'------------------------------------------------------------------------------
'                             RETURN THE TOLERANCE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the tolerance 1e-12 of the cases
'
' NOTES
'   Written as a Val string so that the VBE does not re-print the literal
'
' UPDATED
'   2026-10-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return 1e-12
        Tol = Val("1E-12")

End Function

Private Function Rejects(ByVal Value As Double, ByVal FromSmm As Boolean) As Boolean

'
'------------------------------------------------------------------------------
'                     CHECK THAT THE FACADE REJECTS A RATE
'------------------------------------------------------------------------------
' PURPOSE
'   True when the facade raises its range error for Value
'
' INPUTS
'   Value
'     Rate passed to the facade
'
'   FromSmm
'     True to call PREPAY_CprFromSmm, False to call PREPAY_SmmFromCpr
'
' RETURNS
'   True when the call raises vbObjectError + 1001, False when it returns
'
' UPDATED
'   2026-10-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Rates.Rejects"

    Dim Result          As Double       'Converted rate, unused

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Catch the range error of the facade
        On Error GoTo Raised

'------------------------------------------------------------------------------
' CALL FACADE
'------------------------------------------------------------------------------
    'Convert in the requested direction
        If FromSmm Then
            Result = PREPAY_CprFromSmm(Value)
        Else
            Result = PREPAY_SmmFromCpr(Value)
        End If
    'Report an accepted rate
        Rejects = False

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
        Rejects = (Err.Number = vbObjectError + 1001)

End Function
