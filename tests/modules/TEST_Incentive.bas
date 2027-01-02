Attribute VB_Name = "TEST_Incentive"

Option Explicit
Option Private Module

'
'==============================================================================
' MODULE: TEST_Incentive
'==============================================================================
' PURPOSE
'   VBA tests of the rate incentive, run by TEST_Harness
'
' WHY THIS EXISTS
'   The incentive facade must reproduce the committed expected files of the
'   INC cases of docs/methodology/TEST_CASES.md and refuse what the
'   contract leaves open
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - TEST_IncCalc01 runs INC-CALC-01: incentives, curve gaps, term ends
'   - TEST_IncCurve01 runs INC-CURVE-01: curve reads and conversion controls
'   - TEST_IncLag01 runs INC-LAG-01: rates after t-L do not matter
'   - TEST_IncArgs01 runs UNIT-INC-ARGS-01: argument errors
'
' ERROR POLICY
'   Checks report through TEST_Harness; an unexpected error propagates to
'   the harness, which records it as ERROR
'
' DEPENDENCIES
'   TEST_Harness, TEST_Expected, TEST_Rates, CORE_Csv, CORE_Parse and the
'   PREPAY_Rates facade under test
'
' NOTES
'   None
'
' UPDATED
'   2027-01-02
'==============================================================================

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const ERR_FORM          As Long = vbObjectError + 1004      'Argument of the wrong form
    Private Const ERR_UNDEFINED     As Long = vbObjectError + 1005      'The contract defines no result


'
'------------------------------------------------------------------------------
'
'                                    CASES
'
'------------------------------------------------------------------------------
'

Public Sub TEST_IncCalc01()

'
'------------------------------------------------------------------------------
'                               RUN INC-CALC-01
'------------------------------------------------------------------------------
' PURPOSE
'   Checks the incentive of every loan-month of INC-CALC-01 and the end of
'   the fixed term of its loans against the expected file
'
' WHY THIS EXISTS
'   The harness entry of INC-CALC-01 (TEST_Harness registry)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Checks the rate date, R, m, the penalty and I of every loan-month,
'     abs 1e-12
'   - Checks that R at the month ends t and t-2 differs, so that the
'     fixture tells the lag of M4 from 0 and 2
'   - Expects vbObjectError + 1005 for a configured series without a rate
'     at t-L and for two series with one tenor
'   - Checks the term end of every loan, and vbObjectError + 1005 for a
'     RESET loan with t-1 at fixed_until
'
' ERROR POLICY
'   Checks report through TEST_Harness; an error propagates
'
' DEPENDENCIES
'   PREPAY_Incentives, PREPAY_RefinancingRate, PREPAY_TermEnd,
'   TEST_Expected, TEST_Harness, RatesOf, MonthsOf, KeysOf, SeriesOf,
'   MarginsOf, OneRow, IncentiveError, TermEndText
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
    Const PROC_NAME     As String = "TEST_Incentive.TEST_IncCalc01"
    Const CASE_CALC     As String = "INC-CALC-01"

    Dim Months          As Variant      'Loan-months of the fixture
    Dim Keys            As Variant      'Key of each loan-month
    Dim Rates           As Variant      'Market rates of the fixture
    Dim Series          As Variant      'Configured series
    Dim Margins         As Variant      'Margins
    Dim Results         As Variant      'Table of the facade
    Dim Altered         As Variant      'Market rates with a gap or a twin
    Dim Fields          As Variant      'Fields of a term-end line
    Dim Lines()         As String       'Lines of term_ends.csv
    Dim Path            As String       'Expected path of a loan-month
    Dim AsOf            As Date         'Month end t
    Dim Other           As Double       'Refinancing rate at another lag
    Dim Gap             As Long         'Row of the series removed or doubled
    Dim Loan            As Long         'Row of the loan-month with the gap
    Dim R               As Long         'Row

'------------------------------------------------------------------------------
' READ FIXTURE
'------------------------------------------------------------------------------
    'Read the loan-months, market rates and settings
        Months = MonthsOf(CASE_CALC & "/loan_months.csv")
        Keys = KeysOf(CASE_CALC & "/loan_months.csv")
        Rates = RatesOf(CASE_CALC & "/market_rates.csv")
        Series = SeriesOf(CASE_CALC)
        Margins = MarginsOf(CASE_CALC)

'------------------------------------------------------------------------------
' CHECK INCENTIVES
'------------------------------------------------------------------------------
    'Compare every loan-month with the expected file
        Results = PREPAY_Incentives(Months, Rates, Series, Margins)
        TEST_Harness.TEST_CheckEqual "loan-months", CStr(UBound(Results, 1)), _
            CStr(TEST_Expected.TEST_Count(CASE_CALC, "/incentives"))
        For R = 1 To UBound(Months, 1)
            Path = "/incentives/" & Keys(R)
            TEST_Harness.TEST_CheckEqual Keys(R) & " rate date", CStr(Results(R, 1)), _
                TEST_Expected.TEST_Value(CASE_CALC, Path & "/rate_date")
            CheckValue Keys(R) & " R", Results(R, 2), CASE_CALC, Path & "/refinancing_rate"
            CheckValue Keys(R) & " m", Results(R, 3), CASE_CALC, Path & "/margin"
            CheckValue Keys(R) & " penalty", Results(R, 4), CASE_CALC, Path & "/penalty"
            CheckValue Keys(R) & " I", Results(R, 5), CASE_CALC, Path & "/incentive"
            'The fixture tells the lag of M4 from lags 0 and 2
            If Not CORE_ParseDate(CStr(Months(R, 3)), AsOf) Then Err.Raise vbObjectError + 5, PROC_NAME, "Bad date"
            Other = PREPAY_RefinancingRate(Rates, Series, CStr(Months(R, 2)), AsOf, Months(R, 5))
            TEST_Harness.TEST_CheckTrue Keys(R) & " R differs at lag 0", Abs(Other - Results(R, 2)) > Tol()
            Other = PREPAY_RefinancingRate(Rates, Series, CStr(Months(R, 2)), _
                CORE_PreviousMonthEnd(CORE_PreviousMonthEnd(AsOf)), Months(R, 5))
            TEST_Harness.TEST_CheckTrue Keys(R) & " R differs at lag 2", Abs(Other - Results(R, 2)) > Tol()
            If Keys(R) = "C2|2024-07-31" Then Loan = R
        Next R

'------------------------------------------------------------------------------
' CHECK CURVE GAPS
'------------------------------------------------------------------------------
    'Find the 60-month EUR rate at t-L of loan C2
        For R = 1 To UBound(Rates, 1)
            If Rates(R, 1) = "2024-06-30" And Rates(R, 2) = "EUR_SWAP_60M" Then Gap = R
        Next R
        TEST_Harness.TEST_CheckTrue "gap row and loan found", Gap > 0 And Loan > 0
    'Refuse the curve without it
        Altered = WithoutRow(Rates, Gap)
        TEST_Harness.TEST_CheckTrue "series without a rate at t-L refused", _
            IncentiveError(OneRow(Months, Loan), Altered, Series, Margins) = ERR_UNDEFINED
    'Refuse a second configured series with the same tenor
        Altered = WithRow(Rates, Array("2024-06-30", "EUR_SWAP_60M_B", "EUR", 60#, 0.0175))
        TEST_Harness.TEST_CheckTrue "two series with one tenor refused", _
            IncentiveError(OneRow(Months, Loan), Altered, WithItem(Series, "EUR_SWAP_60M_B"), Margins) = ERR_UNDEFINED

'------------------------------------------------------------------------------
' CHECK TERM ENDS
'------------------------------------------------------------------------------
    'Compare the end of the fixed term of every loan, "" for none
        For R = 2 To TEST_Rates.TEST_FixtureLines(CASE_CALC & "/term_ends.csv", Lines)
            Fields = CORE_SplitFields(Lines(R))
            TEST_Harness.TEST_CheckEqual "term end of " & Fields(0), _
                TermEndText(CStr(Fields(1)), Fields(2), Fields(3), Fields(4)), _
                TEST_Expected.TEST_Value(CASE_CALC, "/term_ends/" & Fields(0))
        Next R
    'Refuse a RESET loan with t-1 at fixed_until
        TEST_Harness.TEST_CheckEqual "RESET with t-1 at fixed_until", _
            TermEndText("RESET", "2039-06-30", "2024-02-29", "2024-02-29"), "error 1005"

End Sub

Public Sub TEST_IncCurve01()

'
'------------------------------------------------------------------------------
'                               RUN INC-CURVE-01
'------------------------------------------------------------------------------
' PURPOSE
'   Checks the refinancing rate of every query of INC-CURVE-01 against the
'   expected file
'
' WHY THIS EXISTS
'   The harness entry of INC-CURVE-01 (TEST_Harness registry)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads R(s, T) of every query, abs 1e-12, checks that the incentive of a
'   loan-month with client rate, margin and penalty 0 is -R, so that R
'   enters as quoted (M19), and that neither is a value of a conversion
'   control; expects vbObjectError + 1004 for a negative term and
'   vbObjectError + 1005 for a currency without a series
'
' ERROR POLICY
'   Checks report through TEST_Harness; an error propagates
'
' DEPENDENCIES
'   PREPAY_RefinancingRate, PREPAY_Incentives, TEST_Expected,
'   TEST_Harness, RatesOf, SeriesOf, CheckValue, RateError
'
' NOTES
'   The conversion controls have 40 significant digits; Val rounds them to
'   Double without the host locale
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Incentive.TEST_IncCurve01"
    Const CASE_CURVE    As String = "INC-CURVE-01"

    Dim Rates           As Variant      'Market rates of the fixture
    Dim Series          As Variant      'Configured series
    Dim Results         As Variant      'Table of the facade
    Dim Fields          As Variant      'Fields of a query
    Dim Months()        As Variant      'Loan-month with R as its only term
    Dim Margins()       As Variant      'Margin 0
    Dim Lines()         As String       'Lines of queries.csv
    Dim Control         As String       'Expected path of a conversion control
    Dim RateDate        As Date         'Month end s of a query
    Dim Converted       As Double       'Value of a conversion control
    Dim Refi            As Double       'Refinancing rate of the facade
    Dim Count           As Long         'Lines of queries.csv
    Dim Q               As Long         'Query line
    Dim C               As Long         'Conversion control

'------------------------------------------------------------------------------
' READ FIXTURE
'------------------------------------------------------------------------------
    'Read the market rates, settings and queries
        Rates = RatesOf(CASE_CURVE & "/market_rates.csv")
        Series = SeriesOf(CASE_CURVE)
        Count = TEST_Rates.TEST_FixtureLines(CASE_CURVE & "/queries.csv", Lines)
        TEST_Harness.TEST_CheckEqual "queries", CStr(Count - 1), CStr(TEST_Expected.TEST_Count(CASE_CURVE, "/rates"))
        ReDim Months(1 To 1, 1 To 7)
        ReDim Margins(1 To 1, 1 To 2)
        Margins(1, 1) = "SEG"
        Margins(1, 2) = 0#

'------------------------------------------------------------------------------
' CHECK QUERIES
'------------------------------------------------------------------------------
    'Read the curve at each query, alone and through the incentive
        For Q = 2 To Count
            Fields = CORE_SplitFields(Lines(Q))
            Refi = PREPAY_RefinancingRate(Rates, Series, CStr(Fields(2)), CStr(Fields(1)), _
                CDbl(TEST_Rates.TEST_Exact(CStr(Fields(3)))))
            CheckValue Fields(0) & " R", Refi, CASE_CURVE, "/rates/" & Fields(0)
            If Not CORE_ParseDate(CStr(Fields(1)), RateDate) Then
                Err.Raise vbObjectError + 5, PROC_NAME, "Bad date"
            End If
            Months(1, 1) = "SEG"
            Months(1, 2) = CStr(Fields(2))
            Months(1, 3) = CORE_NextMonthEnd(RateDate)
            Months(1, 4) = 0#
            Months(1, 5) = TEST_Rates.TEST_Exact(CStr(Fields(3)))
            Months(1, 6) = "NONE"
            Months(1, 7) = Empty
            Results = PREPAY_Incentives(Months, Rates, Series, Margins)
            CheckValue Fields(0) & " -I", -Results(1, 5), CASE_CURVE, "/rates/" & Fields(0)
            'No conversion of R reproduces the quoted rate
            For C = 0 To TEST_Expected.TEST_Count(CASE_CURVE, "/conversion_controls") - 1
                Control = TEST_Expected.TEST_Key(CASE_CURVE, "/conversion_controls", C)
                Converted = Val(TEST_Expected.TEST_Value(CASE_CURVE, "/conversion_controls/" & Control & "/" & Fields(0)))
                TEST_Harness.TEST_CheckTrue Fields(0) & " R is not " & Control, Abs(Refi - Converted) > Tol()
                TEST_Harness.TEST_CheckTrue Fields(0) & " I does not use " & Control, _
                    Abs(-Results(1, 5) - Converted) > Tol()
            Next C
        Next Q

'------------------------------------------------------------------------------
' CHECK REFUSALS
'------------------------------------------------------------------------------
    'Refuse a negative term and a currency without a configured series
        TEST_Harness.TEST_CheckTrue "negative term refused", _
            RateError(Rates, Series, "EUR", "2024-02-29", -0.5, Refi) = ERR_FORM
        TEST_Harness.TEST_CheckTrue "currency without a series refused", _
            RateError(Rates, Series, "CHF", "2024-02-29", 1#, Refi) = ERR_UNDEFINED

End Sub

Public Sub TEST_IncLag01()

'
'------------------------------------------------------------------------------
'                                RUN INC-LAG-01
'------------------------------------------------------------------------------
' PURPOSE
'   Checks that market rates dated after t-L leave the incentive at t
'   unchanged
'
' WHY THIS EXISTS
'   The harness entry of INC-LAG-01 (TEST_Harness registry)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   For each loan-month, drops or redraws every rate after t-L and adds
'   later ones, in as many trials as the expected file states, and expects
'   the same Double incentive. Negative controls: the curve at t changes in
'   some trial, a shift of the rates at t-L moves the incentive. A
'   configured series first quoted at t leaves it unchanged
'
' ERROR POLICY
'   Checks report through TEST_Harness; an error propagates
'
' DEPENDENCIES
'   PREPAY_Incentives, PREPAY_RefinancingRate, TEST_Expected,
'   TEST_Harness, RatesOf, MonthsOf, KeysOf, SeriesOf, MarginsOf, OneRow,
'   CopyOf, Perturbed, RateError
'
' NOTES
'   The draws come from a fixed linear congruential generator, so every
'   host runs the same trials; they are not those of the Python reference
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Incentive.TEST_IncLag01"
    Const CASE_LAG      As String = "INC-LAG-01"

    Dim Months          As Variant      'Loan-months of the fixture
    Dim Month1          As Variant      'The loan-month under test
    Dim Keys            As Variant      'Key of each loan-month
    Dim Rates           As Variant      'Market rates of the fixture
    Dim Altered         As Variant      'Market rates of a trial
    Dim Series          As Variant      'Configured series
    Dim Margins         As Variant      'Margins
    Dim Results         As Variant      'Table of the facade
    Dim RateDate        As String       'Month end t-L
    Dim AsOf            As String       'Month end t
    Dim Ccy             As String       'Currency of the loan-month
    Dim Unaltered       As Double       'Incentive with the fixture's rates
    Dim AtT             As Double       'Refinancing rate at t
    Dim Refi            As Double       'Refinancing rate at t in a trial
    Dim Term            As Double       'Remaining fixed term
    Dim Seed            As Double       'State of the generator
    Dim Trials          As Long         'Trials per loan-month
    Dim Trial           As Long         'Trial
    Dim Same            As Long         'Trials that leave the incentive unchanged
    Dim Moved           As Long         'Trials that change the curve at t
    Dim M               As Long         'Loan-month
    Dim R               As Long         'Market rate

'------------------------------------------------------------------------------
' READ FIXTURE
'------------------------------------------------------------------------------
    'Read the loan-months, market rates and settings
        Months = MonthsOf(CASE_LAG & "/loan_months.csv")
        Keys = KeysOf(CASE_LAG & "/loan_months.csv")
        Rates = RatesOf(CASE_LAG & "/market_rates.csv")
        Series = SeriesOf(CASE_LAG)
        Margins = MarginsOf(CASE_LAG)
        Trials = CLng(TEST_Expected.TEST_Value(CASE_LAG, "/perturbation/trials"))
        Seed = Val(TEST_Expected.TEST_Value(CASE_LAG, "/perturbation/seed"))
        TEST_Harness.TEST_CheckEqual "loan-months", CStr(UBound(Months, 1)), _
            CStr(TEST_Expected.TEST_Count(CASE_LAG, "/rate_dates"))

'------------------------------------------------------------------------------
' CHECK LOAN-MONTHS
'------------------------------------------------------------------------------
    'Compute the incentive with the rates of the fixture
        For M = 1 To UBound(Months, 1)
            Month1 = OneRow(Months, M)
            Ccy = Month1(1, 2)
            AsOf = Month1(1, 3)
            Term = Month1(1, 5)
            Results = PREPAY_Incentives(Month1, Rates, Series, Margins)
            RateDate = Results(1, 1)
            Unaltered = Results(1, 5)
            AtT = PREPAY_RefinancingRate(Rates, Series, Ccy, AsOf, Term)
            TEST_Harness.TEST_CheckEqual Keys(M) & " rate date", RateDate, _
                TEST_Expected.TEST_Value(CASE_LAG, "/rate_dates/" & Keys(M))
            'Alter every rate after t-L, trial by trial
            Same = 0
            Moved = 0
            For Trial = 1 To Trials
                Altered = Perturbed(Rates, RateDate, Seed)
                Results = PREPAY_Incentives(Month1, Altered, Series, Margins)
                If Results(1, 5) = Unaltered Then Same = Same + 1
                If RateError(Altered, Series, Ccy, AsOf, Term, Refi) <> 0 Then
                    Moved = Moved + 1
                ElseIf Refi <> AtT Then
                    Moved = Moved + 1
                End If
            Next Trial
            TEST_Harness.TEST_CheckEqual Keys(M) & " trials with the same incentive", CStr(Same), CStr(Trials)
            TEST_Harness.TEST_CheckTrue Keys(M) & " control: the curve at t reads the altered rates", Moved > 0
            'Shift the rates at t-L, which must move the incentive
            Altered = CopyOf(Rates)
            For R = 1 To UBound(Altered, 1)
                If Altered(R, 1) = RateDate Then
                    Altered(R, 5) = Altered(R, 5) + Val(TEST_Expected.TEST_Value(CASE_LAG, "/perturbation/control_shift"))
                End If
            Next R
            Results = PREPAY_Incentives(Month1, Altered, Series, Margins)
            TEST_Harness.TEST_CheckTrue Keys(M) & " control: a rate at t-L moves the incentive", Results(1, 5) <> Unaltered
            'Quote a further configured series from t on
            Altered = WithRow(Rates, Array(AsOf, "LATE_SERIES", Ccy, 36#, 0.5))
            Results = PREPAY_Incentives(Month1, Altered, WithItem(Series, "LATE_SERIES"), Margins)
            TEST_Harness.TEST_CheckTrue Keys(M) & " series first quoted after t-L", Results(1, 5) = Unaltered
        Next M

End Sub

Public Sub TEST_IncArgs01()

'
'------------------------------------------------------------------------------
'                             RUN UNIT-INC-ARGS-01
'------------------------------------------------------------------------------
' PURPOSE
'   Checks that the incentive facade rejects arguments of the wrong form
'   and handles the edge cases
'
' WHY THIS EXISTS
'   The harness entry of UNIT-INC-ARGS-01 (TEST_Harness registry); not a
'   register case
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Changes one value of a valid loan-month, market rate, series list or
'   margin table at a time and expects vbObjectError + 1004, or + 1005 for
'   two rates of one series at t-L; accepts Date month ends, 0-based arrays
'   and a series listed twice; keeps the order of the loan-months
'
' ERROR POLICY
'   Checks report through TEST_Harness; an error propagates
'
' DEPENDENCIES
'   PREPAY_Incentives, PREPAY_TermEnd, TEST_Harness, IncentiveError,
'   Changed, WithRow, TermEndText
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
    Const PROC_NAME     As String = "TEST_Incentive.TEST_IncArgs01"

    Dim Months()        As Variant      'Two valid loan-months
    Dim Rates()         As Variant      'Valid market rates
    Dim Margins()       As Variant      'Valid margins
    Dim Shifted()       As Variant      'Valid 0-based margins
    Dim Series          As Variant      'Valid series
    Dim Results         As Variant      'Table of the facade
    Dim C               As Long         'Column

'------------------------------------------------------------------------------
' BUILD VALID INPUTS
'------------------------------------------------------------------------------
    'Two loan-months, the second of an earlier currency and date
        ReDim Months(1 To 2, 1 To 7)
        FillRow Months, 1, Array("MTG_FIX", "USD", "2024-03-31", 0.05, 2#, "PCT", 0.01)
        FillRow Months, 2, Array("CON_FIX", "EUR", DateSerial(2024, 2, 29), 0.04, 0.5, "NONE", vbNullString)
        ReDim Rates(1 To 2, 1 To 5)
        FillRow Rates, 1, Array(DateSerial(2024, 2, 29), "USD_12M", "USD", 12, 0.03)
        FillRow Rates, 2, Array("2024-01-31", "EUR_12M", "EUR", 12&, CDec(2) / 100)
        ReDim Margins(1 To 2, 1 To 2)
        FillRow Margins, 1, Array("MTG_FIX", 0.005)
        FillRow Margins, 2, Array("CON_FIX", 0.01)
        Series = Array("EUR_12M", "USD_12M")

'------------------------------------------------------------------------------
' CHECK VALID INPUTS
'------------------------------------------------------------------------------
    'Keep the order of the loan-months: 0.05 - 0.035 - 0.005 and 0.04 - 0.03
        Results = PREPAY_Incentives(Months, Rates, Series, Margins)
        TEST_Harness.TEST_CheckEqual "first rate date", CStr(Results(1, 1)), "2024-02-29"
        TEST_Harness.TEST_CheckNear "first incentive", Results(1, 5), 0.01, Tol()
        TEST_Harness.TEST_CheckEqual "second rate date", CStr(Results(2, 1)), "2024-01-31"
        TEST_Harness.TEST_CheckNear "second incentive", Results(2, 5), 0.01, Tol()
    'Accept a series listed twice and a 0-based table
        TEST_Harness.TEST_CheckTrue "series listed twice accepted", _
            IncentiveError(Months, Rates, Array("EUR_12M", "USD_12M", "EUR_12M"), Margins) = 0
        ReDim Shifted(0 To 1, 0 To 1)
        For C = 0 To 1
            Shifted(0, C) = Margins(1, C + 1)
            Shifted(1, C) = Margins(2, C + 1)
        Next C
        TEST_Harness.TEST_CheckTrue "0-based margins accepted", IncentiveError(Months, Rates, Series, Shifted) = 0

'------------------------------------------------------------------------------
' CHECK LOAN-MONTHS
'------------------------------------------------------------------------------
    'Reject a loan-month with one value of the wrong form
        TEST_Harness.TEST_CheckTrue "scalar loan-months", IncentiveError(1#, Rates, Series, Margins) = ERR_FORM
        TEST_Harness.TEST_CheckTrue "5 columns", IncentiveError(Rates, Rates, Series, Margins) = ERR_FORM
        CheckMonth Months, Rates, Series, Margins, 1, "SME_FIX", "segment without a margin"
        CheckMonth Months, Rates, Series, Margins, 2, vbNullString, "empty currency"
        CheckMonth Months, Rates, Series, Margins, 3, "2024-03-30", "day not a month end"
        CheckMonth Months, Rates, Series, Margins, 4, "0.05", "client rate as text"
        CheckMonth Months, Rates, Series, Margins, 5, -0.5, "negative term"
        CheckMonth Months, Rates, Series, Margins, 6, "MONTHS", "unknown penalty type"
        CheckMonth Months, Rates, Series, Margins, 6, "NONE", "value given for NONE"
        TEST_Harness.TEST_CheckTrue "text value given for NONE rejected", _
            IncentiveError(Changed(Changed(Months, 6, "NONE"), 7, "0.01"), Rates, Series, Margins) = ERR_FORM
        CheckMonth Months, Rates, Series, Margins, 7, Empty, "PCT without a value"
        CheckMonth Months, Rates, Series, Margins, 7, -0.01, "negative penalty"

'------------------------------------------------------------------------------
' CHECK RATES, SERIES AND MARGINS
'------------------------------------------------------------------------------
    'Reject a market rate with one value of the wrong form
        CheckRateRow Months, Rates, Series, Margins, 1, "2024-02-28", "rate date not a month end"
        CheckRateRow Months, Rates, Series, Margins, 2, vbNullString, "empty rate_id"
        CheckRateRow Months, Rates, Series, Margins, 4, 0, "tenor 0"
        CheckRateRow Months, Rates, Series, Margins, 4, 12.5, "tenor 12.5"
        CheckRateRow Months, Rates, Series, Margins, 5, "0.03", "rate as text"
    'Refuse two rates of one series at t-L
        TEST_Harness.TEST_CheckTrue "two rates of one series refused", IncentiveError(Months, _
            WithRow(Rates, Array("2024-02-29", "USD_12M", "USD", 24, 0.04)), Series, Margins) = ERR_UNDEFINED
    'Reject series and margins of the wrong form
        TEST_Harness.TEST_CheckTrue "series as text", IncentiveError(Months, Rates, "EUR_12M", Margins) = ERR_FORM
        TEST_Harness.TEST_CheckTrue "no series", IncentiveError(Months, Rates, Array(), Margins) = ERR_FORM
        TEST_Harness.TEST_CheckTrue "segment with two margins", IncentiveError(Months, Rates, Series, _
            WithRow(Margins, Array("MTG_FIX", 0.006))) = ERR_FORM

'------------------------------------------------------------------------------
' CHECK TERM ENDS
'------------------------------------------------------------------------------
    'Reject an unknown rate type, and RESET without fixed_until
        TEST_Harness.TEST_CheckEqual "unknown rate type", _
            TermEndText("fixed", "2034-01-15", Empty, "2024-02-29"), "error 1004"
        TEST_Harness.TEST_CheckEqual "RESET without fixed_until", _
            TermEndText("RESET", "2034-01-15", vbNullString, "2024-02-29"), "error 1004"
        TEST_Harness.TEST_CheckEqual "period start not a month end", _
            TermEndText("FIXED", "2034-01-15", Empty, "2024-02-28"), "error 1004"
    'Accept Date arguments
        TEST_Harness.TEST_CheckEqual "Date arguments", TermEndText("RESET", DateSerial(2034, 1, 15), _
            DateSerial(2027, 1, 15), DateSerial(2024, 2, 29)), "2027-01-15"

End Sub

'
'------------------------------------------------------------------------------
'
'                                    CHECKS
'
'------------------------------------------------------------------------------
'

Private Sub CheckValue( _
    ByVal Label As String, _
    ByVal Actual As Double, _
    ByVal CaseId As String, _
    ByVal Path As String)
'
'------------------------------------------------------------------------------
'                      CHECK A VALUE OF AN EXPECTED FILE
'------------------------------------------------------------------------------
' PURPOSE
'   Checks Actual against a decimal or fraction of an expected file, abs
'   1e-12
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
    'Compare with the value of the expected file
        TEST_Harness.TEST_CheckNear Label, Actual, _
            TEST_Rates.TEST_Fraction(TEST_Expected.TEST_Value(CaseId, Path)), Tol()

End Sub

Private Sub CheckMonth( _
    ByRef Months() As Variant, _
    ByRef Rates() As Variant, _
    ByVal Series As Variant, _
    ByRef Margins() As Variant, _
    ByVal Col As Long, _
    ByVal Value As Variant, _
    ByVal Label As String)
'
'------------------------------------------------------------------------------
'                      EXPECT A LOAN-MONTH TO BE REJECTED
'------------------------------------------------------------------------------
' PURPOSE
'   Checks that the facade raises vbObjectError + 1004 with Value in column
'   Col of the first loan-month
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
    'Change one value and expect the argument error
        TEST_Harness.TEST_CheckTrue Label & " rejected", _
            IncentiveError(Changed(Months, Col, Value), Rates, Series, Margins) = ERR_FORM

End Sub

Private Sub CheckRateRow( _
    ByRef Months() As Variant, _
    ByRef Rates() As Variant, _
    ByVal Series As Variant, _
    ByRef Margins() As Variant, _
    ByVal Col As Long, _
    ByVal Value As Variant, _
    ByVal Label As String)
'
'------------------------------------------------------------------------------
'                     EXPECT A MARKET RATE TO BE REJECTED
'------------------------------------------------------------------------------
' PURPOSE
'   Checks that the facade raises vbObjectError + 1004 with Value in column
'   Col of the first market rate
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
    'Change one value and expect the argument error
        TEST_Harness.TEST_CheckTrue Label & " rejected", _
            IncentiveError(Months, Changed(Rates, Col, Value), Series, Margins) = ERR_FORM

End Sub

Private Function Tol() As Double

'
'------------------------------------------------------------------------------
'                             RETURN THE TOLERANCE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the tolerance of the INC cases, abs 1e-12
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Parse the tolerance without the host locale
        Tol = Val("1E-12")

End Function

'
'------------------------------------------------------------------------------
'
'                                   FIXTURES
'
'------------------------------------------------------------------------------
'

Private Function MonthsOf(ByVal Path As String) As Variant

'
'------------------------------------------------------------------------------
'                      READ THE LOAN-MONTHS OF A FIXTURE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the loan-months of a loan_months.csv fixture in the form of
'   PREPAY_Incentives, without loan_id
'
' WHY THIS EXISTS
'   The cases feed the facade the committed fixture, as the Python
'   reference reads it
'
' INPUTS
'   Path
'     Fixture path under tests/fixtures
'
' RETURNS
'   1-based (n x 7) array: segment, currency, as_of_date (text),
'   client_rate, term_years (Double), penalty_type and penalty_value
'   (Double, Empty when the field is empty)
'
' BEHAVIOR
'   Splits every line after the header into its fields
'
' ERROR POLICY
'   Raises vbObjectError + 5 (TEST_Exact) for a number that is not a
'   decimal
'
' DEPENDENCIES
'   TEST_Rates.TEST_FixtureLines, TEST_Rates.TEST_Exact, CORE_SplitFields
'
' NOTES
'   The header is not checked; the Python reference checks it
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Incentive.MonthsOf"

    Dim Lines()         As String       'Lines of the fixture, header first
    Dim Months()        As Variant      'Loan-months read
    Dim Fields          As Variant      'Fields of a line
    Dim N               As Long         'Loan-months of the fixture
    Dim R               As Long         'Loan-month

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Read every line after the header
        N = TEST_Rates.TEST_FixtureLines(Path, Lines) - 1
        ReDim Months(1 To N, 1 To 7)
        For R = 1 To N
            Fields = CORE_SplitFields(Lines(R + 1))
            Months(R, 1) = CStr(Fields(1))
            Months(R, 2) = CStr(Fields(2))
            Months(R, 3) = CStr(Fields(3))
            Months(R, 4) = CDbl(TEST_Rates.TEST_Exact(CStr(Fields(4))))
            Months(R, 5) = CDbl(TEST_Rates.TEST_Exact(CStr(Fields(5))))
            Months(R, 6) = CStr(Fields(6))
            If Len(Fields(7)) > 0 Then Months(R, 7) = CDbl(TEST_Rates.TEST_Exact(CStr(Fields(7))))
        Next R
        MonthsOf = Months

End Function

Private Function KeysOf(ByVal Path As String) As Variant

'
'------------------------------------------------------------------------------
'                       LIST THE KEYS OF THE LOAN-MONTHS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns "loan_id|as_of_date" of every loan-month of a fixture, the key
'   of the expected files, 1-based
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Lines()         As String       'Lines of the fixture, header first
    Dim Keys()          As Variant      'Keys read
    Dim Fields          As Variant      'Fields of a line
    Dim N               As Long         'Loan-months of the fixture
    Dim R               As Long         'Loan-month

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Join the identifiers of every line after the header
        N = TEST_Rates.TEST_FixtureLines(Path, Lines) - 1
        ReDim Keys(1 To N)
        For R = 1 To N
            Fields = CORE_SplitFields(Lines(R + 1))
            Keys(R) = Fields(0) & "|" & Fields(3)
        Next R
        KeysOf = Keys

End Function

Private Function RatesOf(ByVal Path As String) As Variant

'
'------------------------------------------------------------------------------
'                      READ THE MARKET RATES OF A FIXTURE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the rows of a market_rates.csv fixture in the form of
'   PREPAY_Incentives
'
' WHY THIS EXISTS
'   The cases feed the facade the committed fixture, as the Python
'   reference reads it
'
' INPUTS
'   Path
'     Fixture path under tests/fixtures
'
' RETURNS
'   1-based (n x 5) array: as_of_date (text), rate_id, currency,
'   tenor_months and rate (Double)
'
' BEHAVIOR
'   Splits every line after the header into its fields
'
' ERROR POLICY
'   Raises vbObjectError + 5 (TEST_Exact) for a number that is not a
'   decimal
'
' DEPENDENCIES
'   TEST_Rates.TEST_FixtureLines, TEST_Rates.TEST_Exact, CORE_SplitFields
'
' NOTES
'   The header is not checked; the Python reference checks it
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Incentive.RatesOf"

    Dim Lines()         As String       'Lines of the fixture, header first
    Dim Rates()         As Variant      'Market rates read
    Dim Fields          As Variant      'Fields of a line
    Dim N               As Long         'Market rates of the fixture
    Dim R               As Long         'Market rate

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Read every line after the header
        N = TEST_Rates.TEST_FixtureLines(Path, Lines) - 1
        ReDim Rates(1 To N, 1 To 5)
        For R = 1 To N
            Fields = CORE_SplitFields(Lines(R + 1))
            Rates(R, 1) = CStr(Fields(0))
            Rates(R, 2) = CStr(Fields(1))
            Rates(R, 3) = CStr(Fields(2))
            Rates(R, 4) = CDbl(TEST_Rates.TEST_Exact(CStr(Fields(3))))
            Rates(R, 5) = CDbl(TEST_Rates.TEST_Exact(CStr(Fields(4))))
        Next R
        RatesOf = Rates

End Function

Private Function SeriesOf(ByVal CaseId As String) As Variant

'
'------------------------------------------------------------------------------
'                     READ THE CONFIGURED SERIES OF A CASE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns refi_curve_series of the expected file's settings
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const SERIES_PATH   As String = "/settings/refi_curve_series"

    Dim Series()        As Variant      'Series read
    Dim I               As Long         'Series

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Copy every item of the list
        ReDim Series(0 To TEST_Expected.TEST_Count(CaseId, SERIES_PATH) - 1)
        For I = 0 To UBound(Series)
            Series(I) = TEST_Expected.TEST_Value(CaseId, SERIES_PATH & "/" & I)
        Next I
        SeriesOf = Series

End Function

Private Function MarginsOf(ByVal CaseId As String) As Variant

'
'------------------------------------------------------------------------------
'                          READ THE MARGINS OF A CASE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the margins of the expected file's settings in the form of
'   PREPAY_Incentives
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const MARGIN_PATH   As String = "/settings/margins"

    Dim Margins()       As Variant      'Margins read
    Dim Count           As Long         'Segments
    Dim I               As Long         'Segment

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Copy every member of the object
        Count = TEST_Expected.TEST_Count(CaseId, MARGIN_PATH)
        ReDim Margins(1 To Count, 1 To 2)
        For I = 1 To Count
            Margins(I, 1) = TEST_Expected.TEST_Key(CaseId, MARGIN_PATH, I - 1)
            Margins(I, 2) = CDbl(TEST_Rates.TEST_Exact(TEST_Expected.TEST_Value(CaseId, _
                MARGIN_PATH & "/" & Margins(I, 1))))
        Next I
        MarginsOf = Margins

End Function

'
'------------------------------------------------------------------------------
'
'                                    TABLES
'
'------------------------------------------------------------------------------
'

Private Sub FillRow(ByRef Target() As Variant, ByVal Row As Long, ByVal Values As Variant)

'
'------------------------------------------------------------------------------
'                            FILL A ROW OF A TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Copies the 0-based Values into a row of a 1-based table
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim C               As Long         'Column

'------------------------------------------------------------------------------
' COPY
'------------------------------------------------------------------------------
    'Copy every column
        For C = 1 To UBound(Target, 2)
            Target(Row, C) = Values(C - 1)
        Next C

End Sub

Private Function Changed(ByVal Source As Variant, ByVal Col As Long, ByVal Value As Variant) As Variant

'
'------------------------------------------------------------------------------
'                       CHANGE A VALUE OF THE FIRST ROW
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a copy of a 1-based table with Value in column Col of row 1
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Target          As Variant      'Copy of the table

'------------------------------------------------------------------------------
' CHANGE
'------------------------------------------------------------------------------
    'Copy the table, then replace the value
        Target = CopyOf(Source)
        Target(1, Col) = Value
        Changed = Target

End Function

Private Function CopyOf(ByVal Source As Variant) As Variant

'
'------------------------------------------------------------------------------
'                                 COPY A TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a 1-based table with the values of another
'
' NOTES
'   Copies value by value, because LibreOffice, used for local smoke runs,
'   assigns an array by reference
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Target()        As Variant      'The copy
    Dim R               As Long         'Row
    Dim C               As Long         'Column

'------------------------------------------------------------------------------
' COPY
'------------------------------------------------------------------------------
    'Copy every value
        ReDim Target(1 To UBound(Source, 1), 1 To UBound(Source, 2))
        For R = 1 To UBound(Source, 1)
            For C = 1 To UBound(Source, 2)
                Target(R, C) = Source(R, C)
            Next C
        Next R
        CopyOf = Target

End Function

Private Function OneRow(ByVal Source As Variant, ByVal Row As Long) As Variant

'
'------------------------------------------------------------------------------
'                            TAKE A ROW OF A TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns one row of a 1-based table as a one-row table
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Target()        As Variant      'The one-row table
    Dim C               As Long         'Column

'------------------------------------------------------------------------------
' COPY
'------------------------------------------------------------------------------
    'Copy every column
        ReDim Target(1 To 1, 1 To UBound(Source, 2))
        For C = 1 To UBound(Source, 2)
            Target(1, C) = Source(Row, C)
        Next C
        OneRow = Target

End Function

Private Function WithoutRow(ByVal Source As Variant, ByVal Row As Long) As Variant

'
'------------------------------------------------------------------------------
'                            DROP A ROW OF A TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a 1-based table without one row
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Target()        As Variant      'Table without the row
    Dim R               As Long         'Row read
    Dim K               As Long         'Row written
    Dim C               As Long         'Column

'------------------------------------------------------------------------------
' COPY
'------------------------------------------------------------------------------
    'Copy every other row
        ReDim Target(1 To UBound(Source, 1) - 1, 1 To UBound(Source, 2))
        For R = 1 To UBound(Source, 1)
            If R <> Row Then
                K = K + 1
                For C = 1 To UBound(Source, 2)
                    Target(K, C) = Source(R, C)
                Next C
            End If
        Next R
        WithoutRow = Target

End Function

Private Function WithRow(ByVal Source As Variant, ByVal Values As Variant) As Variant

'
'------------------------------------------------------------------------------
'                             ADD A ROW TO A TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a 1-based table with the 0-based Values as a further row
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Target()        As Variant      'Table with the row
    Dim N               As Long         'Rows of the source
    Dim R               As Long         'Row
    Dim C               As Long         'Column

'------------------------------------------------------------------------------
' COPY
'------------------------------------------------------------------------------
    'Copy the table, then fill the further row
        N = UBound(Source, 1)
        ReDim Target(1 To N + 1, 1 To UBound(Source, 2))
        For R = 1 To N
            For C = 1 To UBound(Source, 2)
                Target(R, C) = Source(R, C)
            Next C
        Next R
        FillRow Target, N + 1, Values
        WithRow = Target

End Function

Private Function WithItem(ByVal Source As Variant, ByVal Value As Variant) As Variant

'
'------------------------------------------------------------------------------
'                            ADD AN ITEM TO A LIST
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a 1-D array with Value as a further item
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Target          As Variant      'List with the item

'------------------------------------------------------------------------------
' COPY
'------------------------------------------------------------------------------
    'Grow a copy by one item
        Target = Source
        ReDim Preserve Target(LBound(Source) To UBound(Source) + 1)
        Target(UBound(Target)) = Value
        WithItem = Target

End Function

'
'------------------------------------------------------------------------------
'
'                                 PERTURBATION
'
'------------------------------------------------------------------------------
'

Private Function Perturbed(ByRef Rates As Variant, ByVal After As String, ByRef Seed As Double) As Variant

'
'------------------------------------------------------------------------------
'                         ALTER THE RATES AFTER A DATE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the market rates with every row after a month end dropped or
'   redrawn and rows added at later month ends
'
' WHY THIS EXISTS
'   INC-LAG-01 alters whatever a leak could read, with the probabilities and
'   ranges of its expected file
'
' INPUTS
'   Rates
'     Market rates of the fixture, dates as YYYY-MM-DD
'
'   After
'     Last month end left unchanged, YYYY-MM-DD
'
'   Seed
'     State of the generator, advanced by every draw
'
' RETURNS
'   1-based (n x 5) table in the form of PREPAY_Incentives
'
' BEHAVIOR
'   Drops a later row with drop_probability, otherwise redraws its rate
'   between rate_low and rate_high; adds a rate at every month end of
'   added_month_ends for the series at the last month end of the fixture
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   Draw, TEST_Expected
'
' NOTES
'   Every series of the fixture has a rate at its last month end
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Incentive.Perturbed"
    Const TRIAL_PATH    As String = "/perturbation"

    Dim Kept()          As Variant      'Rows kept and added, oversized
    Dim Target()        As Variant      'Rows kept and added
    Dim LastDate        As String       'Last month end of the fixture
    Dim AddedDate       As String       'Month end added
    Dim Low             As Double       'Lowest redrawn rate
    Dim High            As Double       'Highest redrawn rate
    Dim Drop            As Double       'Probability of a dropped row
    Dim Added           As Long         'Month ends added
    Dim N               As Long         'Rows of the fixture
    Dim Count           As Long         'Rows kept and added
    Dim Keep            As Boolean      'True when the row stays
    Dim R               As Long         'Row
    Dim A               As Long         'Month end added
    Dim C               As Long         'Column

'------------------------------------------------------------------------------
' READ SETTINGS
'------------------------------------------------------------------------------
    'Read the ranges of the expected file
        Low = Val(TEST_Expected.TEST_Value("INC-LAG-01", TRIAL_PATH & "/rate_low"))
        High = Val(TEST_Expected.TEST_Value("INC-LAG-01", TRIAL_PATH & "/rate_high"))
        Drop = Val(TEST_Expected.TEST_Value("INC-LAG-01", TRIAL_PATH & "/drop_probability"))
        Added = TEST_Expected.TEST_Count("INC-LAG-01", TRIAL_PATH & "/added_month_ends")
        N = UBound(Rates, 1)
        For R = 1 To N
            If Rates(R, 1) > LastDate Then LastDate = Rates(R, 1)
        Next R

'------------------------------------------------------------------------------
' ALTER ROWS
'------------------------------------------------------------------------------
    'Keep the rows up to the date; drop or redraw the later ones
        ReDim Kept(1 To N * (1 + Added), 1 To 5)
        For R = 1 To N
            Keep = (Rates(R, 1) <= After)
            If Not Keep Then Keep = (Draw(Seed) >= Drop)
            If Keep Then
                Count = Count + 1
                For C = 1 To 5
                    Kept(Count, C) = Rates(R, C)
                Next C
                If Rates(R, 1) > After Then Kept(Count, 5) = Low + (High - Low) * Draw(Seed)
            End If
        Next R
    'Add every series at the later month ends
        For A = 0 To Added - 1
            AddedDate = TEST_Expected.TEST_Value("INC-LAG-01", TRIAL_PATH & "/added_month_ends/" & A)
            For R = 1 To N
                If Rates(R, 1) = LastDate Then
                    Count = Count + 1
                    Kept(Count, 1) = AddedDate
                    For C = 2 To 4
                        Kept(Count, C) = Rates(R, C)
                    Next C
                    Kept(Count, 5) = Low + (High - Low) * Draw(Seed)
                End If
            Next R
        Next A

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Trim the table to the rows in use
        ReDim Target(1 To Count, 1 To 5)
        For R = 1 To Count
            For C = 1 To 5
                Target(R, C) = Kept(R, C)
            Next C
        Next R
        Perturbed = Target

End Function

Private Function Draw(ByRef Seed As Double) As Double

'
'------------------------------------------------------------------------------
'                           DRAW A NUMBER IN [0, 1)
'------------------------------------------------------------------------------
' PURPOSE
'   Advances the generator x -> 16807 x mod (2^31 - 1) and returns x / (2^31
'   - 1)
'
' NOTES
'   Every product stays below 2^53, so a Double holds it exactly
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const MODULUS       As Double = 2147483647      '2^31 - 1

    Dim Product         As Double       'Product before the reduction

'------------------------------------------------------------------------------
' DRAW
'------------------------------------------------------------------------------
    'Advance the state
        Product = 16807# * Seed
        Seed = Product - Int(Product / MODULUS) * MODULUS
        Draw = Seed / MODULUS

End Function

'
'------------------------------------------------------------------------------
'
'                             ERRORS OF THE FACADE
'
'------------------------------------------------------------------------------
'

Private Function IncentiveError( _
    ByVal LoanMonths As Variant, _
    ByVal MarketRates As Variant, _
    ByVal Series As Variant, _
    ByVal Margins As Variant) As Long
'
'------------------------------------------------------------------------------
'                    READ THE ERROR OF THE INCENTIVE FACADE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the error number PREPAY_Incentives raises; 0 when it returns
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Result          As Variant      'Table of the facade, unused

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Catch the error of the facade
        On Error GoTo Raised

'------------------------------------------------------------------------------
' CALL FACADE
'------------------------------------------------------------------------------
    'Compute, reporting no error when it returns
        Result = PREPAY_Incentives(LoanMonths, MarketRates, Series, Margins)
        IncentiveError = 0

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
        IncentiveError = Err.Number

End Function

Private Function RateError( _
    ByVal MarketRates As Variant, _
    ByVal Series As Variant, _
    ByVal CurrencyCode As String, _
    ByVal RateDate As Variant, _
    ByVal TermYears As Double, _
    ByRef Refi As Double) As Long
'
'------------------------------------------------------------------------------
'                      READ THE ERROR OF THE CURVE FACADE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the error number PREPAY_RefinancingRate raises; 0 when it
'   returns, with the rate in Refi
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Catch the error of the facade
        On Error GoTo Raised

'------------------------------------------------------------------------------
' CALL FACADE
'------------------------------------------------------------------------------
    'Read the curve, reporting no error when it returns
        Refi = PREPAY_RefinancingRate(MarketRates, Series, CurrencyCode, RateDate, TermYears)
        RateError = 0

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
        RateError = Err.Number

End Function

Private Function TermEndText( _
    ByVal RateType As String, _
    ByVal MaturityDate As Variant, _
    ByVal FixedUntil As Variant, _
    ByVal PeriodStart As Variant) As String
'
'------------------------------------------------------------------------------
'                    READ THE RESULT OF THE TERM-END FACADE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the date of PREPAY_TermEnd, "" for Empty and "error n" when it
'   raises vbObjectError + n
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Catch the error of the facade
        On Error GoTo Raised

'------------------------------------------------------------------------------
' CALL FACADE
'------------------------------------------------------------------------------
    'Find the end date
        TermEndText = CStr(PREPAY_TermEnd(RateType, MaturityDate, FixedUntil, PeriodStart))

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
        TermEndText = "error " & CStr(Err.Number - vbObjectError)

End Function
