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
'     - RATE-POOL-01, RATE-POOL-02  Pool SMM = sum P / sum A with its
'       PARTIAL, FULL and RENEG parts, the exclusions of D4 and D5 and of
'       A <= 0, against tests/expected and tests/fixtures; sums exact, SMMs
'       abs 1e-12
'     - RATE-PERIOD-01  Realised CPR over 3 and 12 months compounds the
'       monthly SMMs, never the average of monthly CPRs; abs 1e-12
'     - UNIT-POOL-ARGS-01  The pool and period facades reject arguments of
'       the wrong form with vbObjectError + 1004 and rates outside [0, 1]
'       with vbObjectError + 1001; not a register case
'
' ERROR POLICY
'   Checks report through TEST_Harness; an unexpected error propagates to
'   the harness, which records the case as ERROR
'
' DEPENDENCIES
'   PREPAY_Rates, CORE_Csv, CORE_Parse, TEST_Expected, TEST_Fixtures
'   (generated), TEST_Harness
'
' NOTES
'   Long and very small literals are written as Val strings: the VBE
'   re-prints numeric literals, which would change the exported source and
'   may round them
'
' UPDATED
'   2026-12-25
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

Public Sub TEST_RatePool(ByVal CaseId As String)

'
'------------------------------------------------------------------------------
'                       RUN RATE-POOL-01 OR RATE-POOL-02
'------------------------------------------------------------------------------
' PURPOSE
'   Checks the pool sums and SMMs of a pool case against its expected file
'
' WHY THIS EXISTS
'   The harness entry of RATE-POOL-01 and RATE-POOL-02 (TEST_Harness
'   registry)
'
' INPUTS
'   CaseId
'     RATE-POOL-01 or RATE-POOL-02
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   For each variant of the expected file, pools the loan-months of the
'   case fixture with the variant's RENEG setting, then checks the number
'   of pools and, for each expected pool, its sums and loan-month count
'   exactly, its SMMs to abs 1e-12, SMM = SMM_partial + SMM_full +
'   SMM_reneg, and that the SMM is not the mean of the loan SMMs
'
' ERROR POLICY
'   Checks report through TEST_Harness; an error propagates
'
' DEPENDENCIES
'   PREPAY_PoolRates, TEST_Expected, TEST_Harness, LoanMonthsOf, PoolRow,
'   TEST_Exact, TEST_Fraction, Tol
'
' NOTES
'   The sums are compared as Decimals; the SMMs as Doubles, the expected
'   fractions divided in Double
'
' UPDATED
'   2026-12-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Rates.TEST_RatePool"

    Dim Months          As Variant      'Loan-months of the fixture
    Dim Pools           As Variant      'Result of the facade
    Dim Spec            As String       'Path of a variant
    Dim Pool            As String       'Path of a pool
    Dim Key             As String       'Key of a pool
    Dim Label           As String       'Prefix of the check labels
    Dim Row             As Long         'Row of the pool in the result
    Dim Count           As Long         'Pools of the result
    Dim V               As Long         'Variant position
    Dim I               As Long         'Pool position
    Dim C               As Long         'Column checked
    Dim Names           As Variant      'Expected names of columns 4 to 13

'------------------------------------------------------------------------------
' CHECK VARIANTS
'------------------------------------------------------------------------------
    'Read the fixture once, and name the columns of the result
        Months = LoanMonthsOf(CaseId & "/loan_months.csv")
        Names = Array("available", "prepaid", "partial", "full", "reneg", "loan_months", _
            "smm", "smm_partial", "smm_full", "smm_reneg")
    'Pool the loan-months of each variant and compare every pool
        For V = 0 To TEST_Expected.TEST_Count(CaseId, "/variants") - 1
            Spec = "/variants/" & TEST_Expected.TEST_Key(CaseId, "/variants", V)
            Label = TEST_Expected.TEST_Key(CaseId, "/variants", V) & ": "
            Pools = PREPAY_PoolRates(Months, TEST_Expected.TEST_Value(CaseId, Spec & "/include_reneg") = "1")
            Count = 0
            If Not IsEmpty(Pools) Then Count = UBound(Pools, 1)
            TEST_Harness.TEST_CheckEqual Label & "number of pools", CStr(Count), _
                CStr(TEST_Expected.TEST_Count(CaseId, Spec & "/pools"))
            For I = 0 To TEST_Expected.TEST_Count(CaseId, Spec & "/pools") - 1
                Key = TEST_Expected.TEST_Key(CaseId, Spec & "/pools", I)
                Pool = Spec & "/pools/" & Key
                Row = PoolRow(Pools, Key)
                TEST_Harness.TEST_CheckTrue Label & "pool " & Key & " present", Row > 0
                If Row > 0 Then
                    For C = 4 To 13
                        If Len(TEST_Expected.TEST_Kind(CaseId, Pool & "/" & Names(C - 4))) > 0 Then
                            If C <= 8 Then
                                TEST_Harness.TEST_CheckTrue Label & Key & " " & Names(C - 4), _
                                    Pools(Row, C) = TEST_Exact(TEST_Expected.TEST_Value(CaseId, _
                                        Pool & "/" & Names(C - 4)))
                            ElseIf C = 9 Then
                                TEST_Harness.TEST_CheckEqual Label & Key & " loan_months", CStr(Pools(Row, C)), _
                                    TEST_Expected.TEST_Value(CaseId, Pool & "/loan_months")
                            Else
                                TEST_Harness.TEST_CheckNear Label & Key & " " & Names(C - 4), Pools(Row, C), _
                                    TEST_Fraction(TEST_Expected.TEST_Value(CaseId, Pool & "/" & Names(C - 4))), Tol()
                            End If
                        End If
                    Next C
                    TEST_Harness.TEST_CheckNear Label & Key & " SMM equals the sum of its parts", Pools(Row, 10), _
                        Pools(Row, 11) + Pools(Row, 12) + Pools(Row, 13), Tol()
                    If Len(TEST_Expected.TEST_Kind(CaseId, Pool & "/mean_of_loan_smms")) > 0 Then
                        TEST_Harness.TEST_CheckTrue Label & Key & " SMM is not the mean of loan SMMs", _
                            Abs(Pools(Row, 10) - TEST_Fraction(TEST_Expected.TEST_Value(CaseId, _
                                Pool & "/mean_of_loan_smms"))) > Val("1E-6")
                    End If
                End If
            Next I
        Next V

End Sub

Public Sub TEST_RatePeriod01()

'
'------------------------------------------------------------------------------
'                              RUN RATE-PERIOD-01
'------------------------------------------------------------------------------
' PURPOSE
'   Checks the realised CPR over 3 and 12 months against the expected file
'
' WHY THIS EXISTS
'   The harness entry of RATE-PERIOD-01 (TEST_Harness registry)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads the monthly SMMs of the fixture; for each window of the expected
'   file compounds its first n months with the facade, abs 1e-12, checks
'   that the average of the n monthly CPRs is the figure the case rules out
'   and that the realised CPR differs from it
'
' ERROR POLICY
'   Checks report through TEST_Harness; an error propagates
'
' DEPENDENCIES
'   PREPAY_RealisedCpr, PREPAY_CprFromSmm, TEST_Expected, TEST_Harness,
'   TEST_FixtureLines, TEST_Exact, Tol
'
' NOTES
'   The expected values have 40 significant digits; Val rounds them to
'   Double without the host locale
'
' UPDATED
'   2026-12-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Rates.TEST_RatePeriod01"
    Const PERIOD        As String = "RATE-PERIOD-01"

    Dim Lines()         As String       'Lines of the fixture, header first
    Dim Smms()          As Double       'Monthly SMMs of the fixture
    Dim Window()        As Double       'First n SMMs
    Dim Fields          As Variant      'Fields of a line
    Dim Path            As String       'Path of a window
    Dim Realised        As Double       'Realised CPR of the facade
    Dim Average         As Double       'Average of the monthly CPRs
    Dim N               As Long         'Months of a window
    Dim Count           As Long         'Months of the fixture
    Dim W               As Long         'Window position
    Dim I               As Long         'Month

'------------------------------------------------------------------------------
' READ FIXTURE
'------------------------------------------------------------------------------
    'Read the SMM of every month after the header
        Count = TEST_FixtureLines(PERIOD & "/monthly_smm.csv", Lines) - 1
        ReDim Smms(1 To Count)
        For I = 1 To Count
            Fields = CORE_SplitFields(Lines(I + 1))
            Smms(I) = CDbl(TEST_Exact(CStr(Fields(1))))
        Next I

'------------------------------------------------------------------------------
' CHECK WINDOWS
'------------------------------------------------------------------------------
    'Compound the first n months of each window and compare
        For W = 0 To TEST_Expected.TEST_Count(PERIOD, "/windows") - 1
            Path = "/windows/" & TEST_Expected.TEST_Key(PERIOD, "/windows", W)
            N = CLng(TEST_Expected.TEST_Value(PERIOD, Path & "/months"))
            ReDim Window(1 To N)
            Average = 0#
            For I = 1 To N
                Window(I) = Smms(I)
                Average = Average + PREPAY_CprFromSmm(Smms(I)) / N
            Next I
            Realised = PREPAY_RealisedCpr(Window)
            TEST_Harness.TEST_CheckNear "realised CPR over " & N & " months", Realised, _
                Val(TEST_Expected.TEST_Value(PERIOD, Path & "/realised_cpr")), Tol()
            TEST_Harness.TEST_CheckNear "average of " & N & " monthly CPRs", Average, _
                Val(TEST_Expected.TEST_Value(PERIOD, Path & "/average_of_monthly_cprs")), Tol()
            TEST_Harness.TEST_CheckTrue "realised CPR over " & N & " months is not the average", _
                Abs(Realised - Average) > Val("1E-6")
        Next W

End Sub

Public Sub TEST_PoolArgs01()

'
'------------------------------------------------------------------------------
'                            RUN UNIT-POOL-ARGS-01
'------------------------------------------------------------------------------
' PURPOSE
'   Checks that the pool and period facades reject arguments of the wrong
'   form and rates out of bounds, and handle the edge cases
'
' WHY THIS EXISTS
'   The harness entry of UNIT-POOL-ARGS-01 (TEST_Harness registry); not a
'   register case
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   PREPAY_PoolRates: vbObjectError + 1004 for a scalar, a 1-D array, 7
'   columns, an amount as text, an empty segment, a control character in
'   a segment, a date that is not a month end and an unknown event; a
'   segment above U+8000 accepted; Empty when only exits remain; a Date
'   month end and a 0-based array accepted.
'   PREPAY_RealisedCpr: vbObjectError + 1004 for a scalar, an empty array
'   and a rate as text, vbObjectError + 1001 for -0.01 and 1.01; one month
'   equal to its CPR; 1 when a month has SMM 1
'
' ERROR POLICY
'   Checks report through TEST_Harness; an error propagates
'
' DEPENDENCIES
'   PREPAY_PoolRates, PREPAY_RealisedCpr, PREPAY_CprFromSmm, TEST_Harness,
'   PoolError, CprError, OneMonth, Tol
'
' NOTES
'   None
'
' UPDATED
'   2026-12-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Rates.TEST_PoolArgs01"

    Dim Months          As Variant      'Loan-months under test
    Dim Pools           As Variant      'Result of the facade
    Dim Seven()         As Variant      'Table with one column short
    Dim Shifted()       As Variant      'Valid 0-based table
    Dim Col             As Long         'Column copied

'------------------------------------------------------------------------------
' CHECK POOL ARGUMENTS
'------------------------------------------------------------------------------
    'Reject a scalar, a 1-D array and a table with 7 columns
        ReDim Seven(1 To 1, 1 To 7)
        TEST_Harness.TEST_CheckTrue "pool: scalar rejected", PoolError(1#) = vbObjectError + 1004
        TEST_Harness.TEST_CheckTrue "pool: 1-D array rejected", PoolError(Array(1#, 2#)) = vbObjectError + 1004
        TEST_Harness.TEST_CheckTrue "pool: 7 columns rejected", PoolError(Seven) = vbObjectError + 1004
    'Reject an amount as text, an empty segment, a day that is not a month end
    'and an unknown event
        Months = OneMonth("PARTIAL")
        Months(1, 7) = "200"
        TEST_Harness.TEST_CheckTrue "pool: amount as text rejected", PoolError(Months) = vbObjectError + 1004
        Months = OneMonth("PARTIAL")
        Months(1, 1) = vbNullString
        TEST_Harness.TEST_CheckTrue "pool: empty segment rejected", PoolError(Months) = vbObjectError + 1004
        Months = OneMonth("PARTIAL")
        Months(1, 1) = "MTG" & ChrW(9)
        TEST_Harness.TEST_CheckTrue "pool: control character in segment rejected", _
            PoolError(Months) = vbObjectError + 1004
    'Accept a segment with characters at or above U+8000, where AscW is negative
        Months = OneMonth("PARTIAL")
        Months(1, 1) = ChrW(&HC8FC&) & ChrW(&HD0DD&)
        TEST_Harness.TEST_CheckTrue "pool: segment above U+8000 accepted", PoolError(Months) = 0
        Months = OneMonth("PARTIAL")
        Months(1, 3) = "2024-02-28"
        TEST_Harness.TEST_CheckTrue "pool: day not a month end rejected", PoolError(Months) = vbObjectError + 1004
        TEST_Harness.TEST_CheckTrue "pool: unknown event rejected", PoolError(OneMonth("PREPAID")) = vbObjectError + 1004
    'Return Empty when only competing exits remain
        TEST_Harness.TEST_CheckTrue "pool: Empty without a loan-month in the sums", _
            IsEmpty(PREPAY_PoolRates(OneMonth("DEFAULT"), True))
    'Accept a Date month end in a 0-based table
        Months = OneMonth("PARTIAL")
        ReDim Shifted(0 To 0, 0 To 7)
        For Col = 0 To 7
            Shifted(0, Col) = Months(1, Col + 1)
        Next Col
        Shifted(0, 2) = DateSerial(2024, 2, 29)
        Pools = PREPAY_PoolRates(Shifted, False)
        TEST_Harness.TEST_CheckEqual "pool: Date month end read", CStr(Pools(1, 3)), "2024-02-29"
        TEST_Harness.TEST_CheckNear "pool: SMM of one loan-month", Pools(1, 10), 200# / 9900#, Tol()

'------------------------------------------------------------------------------
' CHECK PERIOD ARGUMENTS
'------------------------------------------------------------------------------
    'Reject a scalar, an empty array and a rate as text
        TEST_Harness.TEST_CheckTrue "period: scalar rejected", CprError(0.01) = vbObjectError + 1004
        TEST_Harness.TEST_CheckTrue "period: empty array rejected", CprError(Array()) = vbObjectError + 1004
        TEST_Harness.TEST_CheckTrue "period: rate as text rejected", CprError(Array("0.01")) = vbObjectError + 1004
    'Reject rates just outside the bounds
        TEST_Harness.TEST_CheckTrue "period: SMM -0.01 rejected", CprError(Array(0.01, -0.01)) = vbObjectError + 1001
        TEST_Harness.TEST_CheckTrue "period: SMM 1.01 rejected", CprError(Array(1.01)) = vbObjectError + 1001
    'Match the CPR of one month, and return 1 when a month prepays in full
        TEST_Harness.TEST_CheckNear "period: one month is its CPR", PREPAY_RealisedCpr(Array(0.02)), _
            PREPAY_CprFromSmm(0.02), Tol()
        TEST_Harness.TEST_CheckNear "period: SMM 1 gives CPR 1", PREPAY_RealisedCpr(Array(0.5, 1#)), 1#, 0#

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

Private Function LoanMonthsOf(ByVal Path As String) As Variant

'
'------------------------------------------------------------------------------
'                      READ THE LOAN-MONTHS OF A FIXTURE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the loan-months of a loan_months.csv fixture in the form of
'   PREPAY_PoolRates
'
' WHY THIS EXISTS
'   The pool cases feed the facade the committed fixture, as the Python
'   reference reads it
'
' INPUTS
'   Path
'     Fixture path under tests/fixtures
'
' RETURNS
'   1-based (n x 8) array: segment, currency, as_of_date (text), the four
'   amounts (Decimal) and event; loan_id is dropped
'
' BEHAVIOR
'   Splits the fixture into lines and every line after the header into
'   its nine fields
'
' ERROR POLICY
'   Raises vbObjectError + 5 (TEST_Exact) for an amount that is not a decimal
'
' DEPENDENCIES
'   TEST_FixtureLines, CORE_SplitFields, TEST_Exact
'
' NOTES
'   The header is not checked; the Python reference checks it
'
' UPDATED
'   2026-12-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Rates.LoanMonthsOf"

    Dim Lines()         As String       'Lines of the fixture, header first
    Dim Months()        As Variant      'Loan-months read
    Dim Fields          As Variant      'Fields of a line
    Dim N               As Long         'Loan-months of the fixture
    Dim R               As Long         'Loan-month
    Dim C               As Long         'Column

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Read every line after the header, dropping loan_id
        N = TEST_FixtureLines(Path, Lines) - 1
        ReDim Months(1 To N, 1 To 8)
        For R = 1 To N
            Fields = CORE_SplitFields(Lines(R + 1))
            Months(R, 1) = CStr(Fields(1))
            Months(R, 2) = CStr(Fields(2))
            Months(R, 3) = CStr(Fields(3))
            For C = 4 To 7
                Months(R, C) = TEST_Exact(CStr(Fields(C)))
            Next C
            Months(R, 8) = CStr(Fields(8))
        Next R
        LoanMonthsOf = Months

End Function

Public Function TEST_FixtureLines(ByVal Path As String, ByRef Lines() As String) As Long

'
'------------------------------------------------------------------------------
'                         READ THE LINES OF A FIXTURE
'------------------------------------------------------------------------------
' PURPOSE
'   Splits a fixture of the test build into lines; returns their number
'
' WHY THIS EXISTS
'   The tests read the committed fixtures from the generated module, never
'   from disk (workbook contract W10); TEST_Incentive reads them here too
'
' INPUTS
'   Path
'     Fixture path under tests/fixtures
'
'   Lines
'     Set to the lines, 1-based, header first
'
' RETURNS
'   The number of lines
'
' BEHAVIOR
'   Decodes the bytes of the fixture, then splits them
'
' ERROR POLICY
'   Raises vbObjectError + 1 (TEST_Fixtures) for an unknown path
'
' DEPENDENCIES
'   TEST_Fixtures.TEST_FixtureBytes, CORE_SplitLines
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
    Const PROC_NAME     As String = "TEST_Rates.TEST_FixtureLines"

    Dim Data()          As Byte         'Bytes of the fixture
    Dim Ascii()         As Boolean      'True for each ASCII line
    Dim Length          As Long         'Bytes of the fixture

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Split the bytes of the fixture
        Data = TEST_Fixtures.TEST_FixtureBytes(Path, Length)
        TEST_FixtureLines = CORE_SplitLines(Data, Length, Lines, Ascii)

End Function

Private Function PoolRow(ByRef Pools As Variant, ByVal Key As String) As Long

'
'------------------------------------------------------------------------------
'                            FIND THE ROW OF A POOL
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the row of the pool "segment|currency|month end" in a result
'   of PREPAY_PoolRates; 0 when it is absent or the result is Empty
'
' UPDATED
'   2026-12-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim R               As Long         'Row searched

'------------------------------------------------------------------------------
' SEARCH
'------------------------------------------------------------------------------
    'Compare the key of every row
        If IsEmpty(Pools) Then Exit Function
        For R = 1 To UBound(Pools, 1)
            If Pools(R, 1) & "|" & Pools(R, 2) & "|" & Pools(R, 3) = Key Then PoolRow = R
        Next R

End Function

Public Function TEST_Exact(ByVal Text As String) As Variant

'
'------------------------------------------------------------------------------
'                            PARSE AN EXACT DECIMAL
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Decimal value of a decimal text of up to 28 decimals
'
' WHY THIS EXISTS
'   Fixtures and expected files state decimals as text; they are read
'   without the host locale
'
' INPUTS
'   Text
'     A decimal such as -0.0125
'
' RETURNS
'   The value, a Decimal
'
' BEHAVIOR
'   Parses Text with CORE_ParseDecimal
'
' ERROR POLICY
'   Raises vbObjectError + 5 when Text is not a decimal
'
' DEPENDENCIES
'   CORE_ParseDecimal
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
    Const PROC_NAME     As String = "TEST_Rates.TEST_Exact"

    Dim V               As Variant      'Parsed value

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Parse the text, rejecting one that is not a decimal
        If Not CORE_ParseDecimal(Text, 28, V) Then
            Err.Raise vbObjectError + 5, "TEST_Rates", "Not a decimal: " & Text
        End If
        TEST_Exact = V

End Function

Public Function TEST_Fraction(ByVal Text As String) As Double

'
'------------------------------------------------------------------------------
'                             EVALUATE A FRACTION
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Double value of "a/b" or of a plain decimal of an expected
'   file
'
' WHY THIS EXISTS
'   The expected files hold exact rationals, which a decimal would round
'
' INPUTS
'   Text
'     "a/b" or a decimal
'
' RETURNS
'   The value, a Double
'
' BEHAVIOR
'   Divides the Double value of a by that of b
'
' ERROR POLICY
'   Raises vbObjectError + 5 (TEST_Exact) for a part that is not a decimal
'
' DEPENDENCIES
'   TEST_Exact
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
    Const PROC_NAME     As String = "TEST_Rates.TEST_Fraction"

    Dim Slash           As Long         'Position of the "/", 0 when none

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Divide numerator by denominator, or read the decimal
        Slash = InStr(1, Text, "/", vbBinaryCompare)
        If Slash = 0 Then
            TEST_Fraction = CDbl(TEST_Exact(Text))
        Else
            TEST_Fraction = CDbl(TEST_Exact(Left$(Text, Slash - 1))) / CDbl(TEST_Exact(Mid$(Text, Slash + 1)))
        End If

End Function

Private Function OneMonth(ByVal Ev As String) As Variant

'
'------------------------------------------------------------------------------
'                       BUILD A ONE-ROW LOAN-MONTH TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns one valid loan-month, A = 9,900 and prepaid 200, with event Ev
'
' UPDATED
'   2026-12-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Months()        As Variant      'The loan-month

'------------------------------------------------------------------------------
' BUILD
'------------------------------------------------------------------------------
    'Fill the eight columns
        ReDim Months(1 To 1, 1 To 8)
        Months(1, 1) = "MTG_FIX"
        Months(1, 2) = "EUR"
        Months(1, 3) = "2024-02-29"
        Months(1, 4) = CDec(10000)
        Months(1, 5) = CDec(100)
        Months(1, 6) = CDec(0)
        Months(1, 7) = CDec(200)
        Months(1, 8) = Ev
        OneMonth = Months

End Function

Private Function PoolError(ByVal Value As Variant) As Long

'
'------------------------------------------------------------------------------
'                      READ THE ERROR OF THE POOL FACADE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the error number PREPAY_PoolRates raises for Value; 0 when it
'   returns
'
' UPDATED
'   2026-12-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result          As Variant      'Pool table, unused

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Catch the error of the facade
        On Error GoTo Raised

'------------------------------------------------------------------------------
' CALL FACADE
'------------------------------------------------------------------------------
    'Pool Value, reporting no error when it returns
        Result = PREPAY_PoolRates(Value, False)
        PoolError = 0

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Raised:
    'Report the error number
        PoolError = Err.Number

End Function

Private Function CprError(ByVal Value As Variant) As Long

'
'------------------------------------------------------------------------------
'                     READ THE ERROR OF THE PERIOD FACADE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the error number PREPAY_RealisedCpr raises for Value; 0 when it
'   returns
'
' UPDATED
'   2026-12-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result          As Double       'Realised CPR, unused

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Catch the error of the facade
        On Error GoTo Raised

'------------------------------------------------------------------------------
' CALL FACADE
'------------------------------------------------------------------------------
    'Compound Value, reporting no error when it returns
        Result = PREPAY_RealisedCpr(Value)
        CprError = 0

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Raised:
    'Report the error number
        CprError = Err.Number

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
