Attribute VB_Name = "PREPAY_Rates"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: PREPAY_Rates
'------------------------------------------------------------------------------
' PURPOSE
'   Supported facade for the SMM and CPR conversions, the pool SMM, the
'   realised CPR and the rate incentive of
'   docs/methodology/MODEL_CONTRACTS.md, sections "CPR and SMM" and "Rate
'   incentive". Listed in docs/PUBLIC_API.txt
'
' WHY THIS EXISTS
'   Callers get the calculations of CORE_Rates and CORE_Incentive with their
'   arguments checked first, so no value outside [0, 1] is converted or
'   clamped and no loan-month of the wrong form is used
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - PREPAY_CprFromSmm returns the CPR of a monthly rate
'   - PREPAY_SmmFromCpr returns the SMM of an annual rate
'   - PREPAY_PoolRates returns the sums and SMMs of each pool of loan-months
'   - PREPAY_RealisedCpr returns the CPR realised over n monthly rates
'   - PREPAY_Incentives returns the rate incentive of each loan-month
'   - PREPAY_RefinancingRate returns the refinancing rate for a term
'   - PREPAY_TermEnd returns the end of the remaining fixed term
'
' ERROR POLICY
'   A rate outside [0, 1], or not a number, raises error vbObjectError +
'   1001 and an argument of the wrong form raises vbObjectError + 1004,
'   both before any calculation. Valid arguments for which the contract
'   defines no result raise vbObjectError + 1005. The source is
'   "PREPAY_Rates". No value is clamped
'
' DEPENDENCIES
'   CORE_Rates, CORE_Incentive, CORE_Parse
'
' NOTES
'   None
'
' UNITS AND BOUNDS
'   SMM is a monthly rate and CPR an annual rate, both decimals in [0, 1]
'   (0.02 = 2 %). Amounts are in the currency of their pool. Client and
'   market rates, margins and incentives are decimals per annum, without
'   bounds here
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'Error numbers and source
    Private Const ERR_RANGE     As Long = 1001                  'A rate is outside [0, 1] or not a number
    Private Const ERR_ARGUMENT  As Long = 1004                  'Argument of the wrong form
    Private Const ERR_UNDEFINED As Long = 1005                  'The contract defines no result
    Private Const ERR_SOURCE    As String = "PREPAY_Rates"      'Error source of the facade

    'Number subtypes that VBA names only on some hosts
    Private Const VT_DECIMAL    As Long = 14                    'VarType of a Decimal
    Private Const VT_LONGLONG   As Long = 20                    'VarType of a LongLong


'
'------------------------------------------------------------------------------
'
'                                  CONVERSIONS
'
'------------------------------------------------------------------------------
'

Public Function PREPAY_CprFromSmm(ByVal Smm As Double) As Double

'
'------------------------------------------------------------------------------
'                        CONVERT A MONTHLY RATE TO CPR
'------------------------------------------------------------------------------
' PURPOSE
'   Returns CPR = 1 - (1 - SMM)^12 for a monthly rate Smm
'
' WHY THIS EXISTS
'   Supported entry point of the conversion, with the argument checked
'
' INPUTS
'   Smm
'     Monthly rate, a decimal in [0, 1]
'
' RETURNS
'   The CPR, a decimal in [0, 1]
'
' BEHAVIOR
'   Checks Smm, then converts it with CORE_CprFromSmm
'
' ERROR POLICY
'   Raises vbObjectError + 1001 when Smm is outside [0, 1] or not a number
'
' DEPENDENCIES
'   CheckRate, CORE_CprFromSmm
'
' NOTES
'   None
'
' UPDATED
'   2026-10-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Reject a rate outside [0, 1]
        CheckRate Smm, "Smm"

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Convert the rate
        PREPAY_CprFromSmm = CORE_CprFromSmm(Smm)

End Function

Public Function PREPAY_SmmFromCpr(ByVal Cpr As Double) As Double

'
'------------------------------------------------------------------------------
'                        CONVERT AN ANNUAL RATE TO SMM
'------------------------------------------------------------------------------
' PURPOSE
'   Returns SMM = 1 - (1 - CPR)^(1/12) for an annual rate Cpr
'
' WHY THIS EXISTS
'   Supported entry point of the conversion, with the argument checked
'
' INPUTS
'   Cpr
'     Annual rate, a decimal in [0, 1]
'
' RETURNS
'   The SMM, a decimal in [0, 1]
'
' BEHAVIOR
'   Checks Cpr, then converts it with CORE_SmmFromCpr
'
' ERROR POLICY
'   Raises vbObjectError + 1001 when Cpr is outside [0, 1] or not a number
'
' DEPENDENCIES
'   CheckRate, CORE_SmmFromCpr
'
' NOTES
'   None
'
' UPDATED
'   2026-10-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Reject a rate outside [0, 1]
        CheckRate Cpr, "Cpr"

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Convert the rate
        PREPAY_SmmFromCpr = CORE_SmmFromCpr(Cpr)

End Function

'
'------------------------------------------------------------------------------
'
'                              POOLS AND PERIODS
'
'------------------------------------------------------------------------------
'

Public Function PREPAY_PoolRates(ByVal LoanMonths As Variant, ByVal IncludeReneg As Boolean) As Variant

'
'------------------------------------------------------------------------------
'                         COMPUTE THE SMM OF EACH POOL
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the balance-weighted SMM of each segment, currency and month end
'   of a set of loan-months, sum P / sum A, with its PARTIAL, FULL and
'   RENEG parts
'
' WHY THIS EXISTS
'   Supported entry point of the pool SMM, with the form of every
'   loan-month checked before anything is summed
'
' INPUTS
'   LoanMonths
'     2-D array with 8 columns, one row per loan-month of the risk set:
'     segment, currency, as_of_date (month end t, a Date or YYYY-MM-DD
'     text), opening_balance (balance at t-1), scheduled_principal,
'     other_change, prepaid_principal (numbers) and event (NONE, PARTIAL,
'     FULL, RENEG, DEFAULT, SALE or MATURITY)
'
'   IncludeReneg
'     True when RENEG loan-months enter the sums (data decision D4)
'
' RETURNS
'   Empty when no loan-month enters the sums; otherwise a 1-based (m x 13)
'   array, one row per pool sorted by segment, currency and month end in
'   binary order: segment, currency, as_of_date (YYYY-MM-DD), available,
'   prepaid, partial, full, reneg (Decimal), loan_months (Long), smm,
'   smm_partial, smm_full, smm_reneg (Double, decimals in [0, 1] for data
'   that meet the data contract)
'
' BEHAVIOR
'   Normalises every row, raising on the first one of the wrong form, then
'   pools them with CORE_PoolRates: A = opening_balance -
'   scheduled_principal + max(other_change, 0); NONE, PARTIAL and FULL
'   enter, RENEG only when IncludeReneg is True with P = -other_change,
'   DEFAULT, SALE and MATURITY never; a loan-month with A <= 0 is left out
'
' ERROR POLICY
'   Raises vbObjectError + 1004 for an argument of the wrong form: not a
'   2-D array with 8 columns, a segment or currency that is not non-empty
'   text or holds a control character, an as_of_date that is not a month
'   end, an amount that is not a number or an unknown event. Nothing is
'   computed then
'
' DEPENDENCIES
'   Dimensions, CodeOf, MonthEndOf, AmountOf, EventOf, CORE_PoolRates
'
' NOTES
'   The amounts are not checked against the data contract; the import does
'   that (docs/methodology/DATA_CONTRACT.md)
'
' UPDATED
'   2026-12-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "PREPAY_Rates.PREPAY_PoolRates"

    Dim Months()        As Variant      'Normalised loan-months
    Dim First           As Long         'First row of LoanMonths
    Dim Col             As Long         'First column of LoanMonths
    Dim N               As Long         'Number of loan-months
    Dim R               As Long         'Row of Months
    Dim C               As Long         'Amount column
    Dim Where           As String       'Row named in an error

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Require a 2-D array with 8 columns
        If Dimensions(LoanMonths) <> 2 Then Fail "LoanMonths must be a 2-D array"
        If UBound(LoanMonths, 2) - LBound(LoanMonths, 2) + 1 <> 8 Then
            Fail "LoanMonths must have 8 columns"
        End If
    'Normalise every row into a 1-based copy
        First = LBound(LoanMonths, 1)
        Col = LBound(LoanMonths, 2)
        N = UBound(LoanMonths, 1) - First + 1
        ReDim Months(1 To N, 1 To 8)
        For R = 1 To N
            Where = "LoanMonths row " & CStr(First + R - 1)
            Months(R, 1) = CodeOf(LoanMonths(First + R - 1, Col), Where & ", segment")
            Months(R, 2) = CodeOf(LoanMonths(First + R - 1, Col + 1), Where & ", currency")
            Months(R, 3) = MonthEndOf(LoanMonths(First + R - 1, Col + 2), Where & ", as_of_date")
            For C = 4 To 7
                Months(R, C) = AmountOf(LoanMonths(First + R - 1, Col + C - 1), Where & ", column " & CStr(C))
            Next C
            Months(R, 8) = EventOf(LoanMonths(First + R - 1, Col + 7), Where & ", event")
        Next R

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Pool the loan-months
        PREPAY_PoolRates = CORE_PoolRates(Months, IncludeReneg)

End Function

Public Function PREPAY_RealisedCpr(ByVal Smms As Variant) As Double

'
'------------------------------------------------------------------------------
'                      COMPOUND MONTHLY RATES INTO A CPR
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the CPR realised over n months, 1 - (prod (1 - SMM(t)))^(12/n)
'
' WHY THIS EXISTS
'   Supported entry point of the realised CPR, with every rate checked; the
'   average of monthly CPRs is never used
'
' INPUTS
'   Smms
'     1-D array of the n >= 1 monthly rates, decimals in [0, 1], numbers
'
' RETURNS
'   The CPR, an annual decimal rate in [0, 1]; 1 when any rate is 1
'
' BEHAVIOR
'   Checks every rate, then compounds them with CORE_RealisedCpr
'
' ERROR POLICY
'   Raises vbObjectError + 1004 when Smms is not a 1-D array of numbers,
'   and vbObjectError + 1001 when a rate is outside [0, 1]. Nothing is
'   computed then
'
' DEPENDENCIES
'   Dimensions, IsNumber, CheckRate, CORE_RealisedCpr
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
    Const PROC_NAME     As String = "PREPAY_Rates.PREPAY_RealisedCpr"

    Dim Rates()         As Double       'Checked rates, 1 To N
    Dim First           As Long         'First position of Smms
    Dim N               As Long         'Number of months
    Dim I               As Long         'Month

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Require a 1-D array
        If Dimensions(Smms) <> 1 Then Fail "Smms must be a 1-D array of monthly rates"
    'Check every rate into a 1-based copy
        First = LBound(Smms)
        N = UBound(Smms) - First + 1
        If N < 1 Then Fail "Smms must hold at least one monthly rate"
        ReDim Rates(1 To N)
        For I = 1 To N
            If Not IsNumber(Smms(First + I - 1)) Then Fail "Smms must hold numbers"
            Rates(I) = CDbl(Smms(First + I - 1))
            CheckRate Rates(I), "Smms(" & CStr(First + I - 1) & ")"
        Next I

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Compound the rates
        PREPAY_RealisedCpr = CORE_RealisedCpr(Rates, N)

End Function

'
'------------------------------------------------------------------------------
'
'                                RATE INCENTIVE
'
'------------------------------------------------------------------------------
'

Public Function PREPAY_Incentives( _
    ByVal LoanMonths As Variant, _
    ByVal MarketRates As Variant, _
    ByVal Series As Variant, _
    ByVal Margins As Variant) As Variant
'
'------------------------------------------------------------------------------
'                   COMPUTE THE INCENTIVE OF EACH LOAN-MONTH
'------------------------------------------------------------------------------
' PURPOSE
'   Returns I = client_rate(t-1) - (R(t-L, T) + m) - penalty for a set of
'   fixed-rate loan-months, with R, m and the penalty
'
' WHY THIS EXISTS
'   Supported entry point of the rate incentive, with the form of every
'   input checked before anything is computed
'
' INPUTS
'   LoanMonths
'     2-D array with 7 columns, one row per loan-month with a remaining
'     fixed term: segment, currency, as_of_date (month end t, a Date or
'     YYYY-MM-DD text), client_rate (at t-1, a decimal per annum),
'     term_years (T at t-1, 0 or more), penalty_type (NONE, PCT or
'     MONTHS_INTEREST) and penalty_value (0 or more; Empty or empty text
'     for NONE)
'
'   MarketRates
'     2-D array with 5 columns: as_of_date (month end), rate_id, currency,
'     tenor_months (positive integer) and rate (a decimal per annum)
'
'   Series
'     1-D array of the rate_id values of the configured refinancing series
'
'   Margins
'     2-D array with 2 columns: segment and new-business margin m (a
'     decimal per annum), one row per segment
'
' RETURNS
'   A 1-based (n x 5) array in the order of LoanMonths: rate_date
'   (YYYY-MM-DD), refinancing_rate, margin, penalty and incentive (Double,
'   decimals per annum)
'
' BEHAVIOR
'   Normalises every input, raising on the first value of the wrong form,
'   then computes the incentives with CORE_Incentives. The curve is read at
'   the month end one month before t (decision M4), linearly in rate and
'   flat outside the nodes, as quoted (M19)
'
' ERROR POLICY
'   Raises vbObjectError + 1004 for an argument of the wrong form or a
'   segment without a margin, and vbObjectError + 1005 when a curve cannot
'   be formed. Nothing is returned then
'
' DEPENDENCIES
'   Table, CodeOf, MonthEndOf, NumberOf, TermOf, PenaltyValueOf,
'   ReadMargins, MarginOf, ReadSeries, ReadRates, CORE_Incentives
'
' NOTES
'   The values are not checked against the data contract; the import does
'   that (docs/methodology/DATA_CONTRACT.md)
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "PREPAY_Rates.PREPAY_Incentives"

    Dim Months()        As Variant      'Normalised loan-months
    Dim Rates           As Variant      'Market rates of the configured series
    Dim Names()         As String       'Configured series
    Dim Segments()      As String       'Segments with a margin
    Dim SegmentRates()  As Double       'Margin of each segment
    Dim Problem         As String       'Why a curve cannot be formed
    Dim Where           As String       'Row named in an error
    Dim RateCount       As Long         'Market rates of the configured series
    Dim First           As Long         'First row of LoanMonths
    Dim Col             As Long         'First column of LoanMonths
    Dim N               As Long         'Number of loan-months
    Dim R               As Long         'Row of Months

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Read the configured series, their market rates and the margins
        ReadSeries Series, Names
        RateCount = ReadRates(MarketRates, Names, Rates)
        ReadMargins Margins, Segments, SegmentRates
    'Normalise every loan-month into a 1-based copy
        N = Table(LoanMonths, 7, "LoanMonths")
        First = LBound(LoanMonths, 1)
        Col = LBound(LoanMonths, 2)
        ReDim Months(1 To N, 1 To 7)
        For R = 1 To N
            Where = "LoanMonths row " & CStr(First + R - 1)
            Months(R, 1) = CodeOf(LoanMonths(First + R - 1, Col + 1), Where & ", currency")
            Months(R, 2) = MonthEndOf(LoanMonths(First + R - 1, Col + 2), Where & ", as_of_date")
            Months(R, 3) = NumberOf(LoanMonths(First + R - 1, Col + 3), Where & ", client_rate")
            Months(R, 4) = TermOf(LoanMonths(First + R - 1, Col + 4), Where & ", term_years")
            Months(R, 6) = PenaltyValueOf(LoanMonths(First + R - 1, Col + 5), LoanMonths(First + R - 1, Col + 6), Where)
            Months(R, 5) = LoanMonths(First + R - 1, Col + 5)
            Months(R, 7) = MarginOf(CodeOf(LoanMonths(First + R - 1, Col), Where & ", segment"), _
                Segments, SegmentRates, Where)
        Next R

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Compute the incentives, raising when a curve cannot be formed
        PREPAY_Incentives = CORE_Incentives(Months, Rates, RateCount, Names, Problem)
        If Len(Problem) > 0 Then RaiseUndefined Problem

End Function

Public Function PREPAY_RefinancingRate( _
    ByVal MarketRates As Variant, _
    ByVal Series As Variant, _
    ByVal CurrencyCode As String, _
    ByVal RateDate As Variant, _
    ByVal TermYears As Double) As Double
'
'------------------------------------------------------------------------------
'                          READ THE REFINANCING RATE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns R(s, T), the refinancing rate for term T at month end s
'
' WHY THIS EXISTS
'   Supported entry point of the curve read of the rate incentive, so that
'   a refinancing rate can be checked apart from the loan terms
'
' INPUTS
'   MarketRates
'     Market rates, as in PREPAY_Incentives
'
'   Series
'     Configured refinancing series, as in PREPAY_Incentives
'
'   CurrencyCode
'     Currency of the curve
'
'   RateDate
'     Month end s whose rates are read, a Date or YYYY-MM-DD text
'
'   TermYears
'     Term T in years, 0 or more
'
' RETURNS
'   The rate as quoted, a decimal per annum
'
' BEHAVIOR
'   Interpolates linearly in rate between the nodes of the configured
'   series of the currency at s, flat outside them, without a compounding
'   conversion (decisions M3 and M19). No lag is applied
'
' ERROR POLICY
'   Raises vbObjectError + 1004 for an argument of the wrong form and
'   vbObjectError + 1005 when the curve cannot be formed
'
' DEPENDENCIES
'   ReadSeries, ReadRates, CodeOf, MonthEndOf, TermOf, CORE_RefiCurve,
'   CORE_CurveRate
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
    Const PROC_NAME     As String = "PREPAY_Rates.PREPAY_RefinancingRate"

    Dim Rates           As Variant      'Market rates of the configured series
    Dim Curve           As Variant      'Nodes of the currency at s
    Dim Names()         As String       'Configured series
    Dim Ccy             As String       'Checked currency
    Dim Problem         As String       'Why the curve cannot be formed
    Dim Term            As Double       'Checked term
    Dim RateCount       As Long         'Market rates of the configured series

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Check every argument
        ReadSeries Series, Names
        RateCount = ReadRates(MarketRates, Names, Rates)
        Ccy = CodeOf(CurrencyCode, "CurrencyCode")
        Term = TermOf(TermYears, "TermYears")

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Form the curve, raising when it cannot be formed, then read it
        Curve = CORE_RefiCurve(Rates, RateCount, Names, Ccy, MonthEndOf(RateDate, "RateDate"), Problem)
        If Len(Problem) > 0 Then RaiseUndefined Problem
        PREPAY_RefinancingRate = CORE_CurveRate(Curve, Term)

End Function

Public Function PREPAY_TermEnd( _
    ByVal RateType As String, _
    ByVal MaturityDate As Variant, _
    ByVal FixedUntil As Variant, _
    ByVal PeriodStart As Variant) As Variant
'
'------------------------------------------------------------------------------
'                        FIND THE END OF THE FIXED TERM
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the date to which the remaining fixed term of a loan-month
'   runs, from t-1
'
' WHY THIS EXISTS
'   Supported entry point of the rule that decides which loan-months have a
'   refinancing incentive
'
' INPUTS
'   RateType
'     FIXED, RESET or FLOAT
'
'   MaturityDate
'     Maturity, a Date or YYYY-MM-DD text
'
'   FixedUntil
'     End of the fixed period, a Date or YYYY-MM-DD text; read for RESET
'     only
'
'   PeriodStart
'     Month end t-1, a Date or YYYY-MM-DD text
'
' RETURNS
'   maturity_date for FIXED and fixed_until for RESET in its fixed period,
'   YYYY-MM-DD; Empty for FLOAT and for RESET past fixed_until, which have
'   no refinancing incentive
'
' BEHAVIOR
'   Checks every argument, then applies CORE_TermEnd
'
' ERROR POLICY
'   Raises vbObjectError + 1004 for an argument of the wrong form and
'   vbObjectError + 1005 for a RESET loan with t-1 exactly at fixed_until,
'   which the contract does not decide
'
' DEPENDENCIES
'   DateOf, MonthEndOf, CORE_IsoDate, CORE_TermEnd
'
' NOTES
'   The year fraction from t-1 to this date is not stated by the contract
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "PREPAY_Rates.PREPAY_TermEnd"

    Dim FixedEnd        As String       'Checked end of the fixed period
    Dim Problem         As String       'Why the contract gives no answer

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Accept only the rate types of the data contract, in upper case
        Select Case RateType
            Case "RESET"
                FixedEnd = CORE_IsoDate(DateOf(FixedUntil, "FixedUntil"))
            Case "FIXED", "FLOAT"
                FixedEnd = vbNullString
            Case Else
                Fail "RateType is not a rate type of the data contract: " & RateType
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Find the end date, raising when the contract does not decide it
        PREPAY_TermEnd = CORE_TermEnd(RateType, CORE_IsoDate(DateOf(MaturityDate, "MaturityDate")), FixedEnd, _
            MonthEndOf(PeriodStart, "PeriodStart"), Problem)
        If Len(Problem) > 0 Then RaiseUndefined Problem

End Function

'
'------------------------------------------------------------------------------
'
'                                  VALIDATION
'
'------------------------------------------------------------------------------
'

Private Sub CheckRate(ByVal Value As Double, ByVal Name As String)

'
'------------------------------------------------------------------------------
'                                 CHECK A RATE
'------------------------------------------------------------------------------
' PURPOSE
'   Raises an error when Value is not a decimal rate in [0, 1]
'
' ERROR POLICY
'   Raises vbObjectError + 1001 with source "PREPAY_Rates"
'
' NOTES
'   NaN fails every comparison, so the valid range is tested positively
'
' UPDATED
'   2026-10-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Test for the valid range positively, so NaN fails too
        If Not (Value >= 0# And Value <= 1#) Then
            Err.Raise vbObjectError + ERR_RANGE, ERR_SOURCE, _
                Name & " must be a decimal rate in [0, 1]; got " & CStr(Value)
        End If

End Sub

Private Function Dimensions(ByRef Value As Variant) As Long

'
'------------------------------------------------------------------------------
'                       COUNT THE DIMENSIONS OF AN ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of dimensions of Value; 0 when it is not an array or
'   an array without bounds
'
' NOTES
'   VBA has no dimension count; the first dimension whose bound cannot be
'   read ends the count
'
' UPDATED
'   2026-12-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Bound           As Long         'Lower bound read, unused
    Dim D               As Long         'Dimension tried

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Stop at the first bound that cannot be read
        If Not IsArray(Value) Then Exit Function
        On Error GoTo NoBound

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
    'Read the lower bound of each dimension in turn
        For D = 1 To 60
            Bound = LBound(Value, D)
            Dimensions = D
        Next D

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
NoBound:
    'Keep the count of the dimensions read

End Function

Private Function IsNumber(ByRef Value As Variant) As Boolean

'
'------------------------------------------------------------------------------
'                              TEST FOR A NUMBER
'------------------------------------------------------------------------------
' PURPOSE
'   True when Value holds a number subtype; text that looks like a number
'   is not one, so no locale is involved
'
' UPDATED
'   2026-12-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' TEST
'------------------------------------------------------------------------------
    'Accept the integer, floating, currency and decimal subtypes
        Select Case VarType(Value)
            Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, VT_DECIMAL, vbByte, VT_LONGLONG
                IsNumber = True
            Case Else
                IsNumber = False
        End Select

End Function

Private Function CodeOf(ByRef Value As Variant, ByVal Where As String) As String

'
'------------------------------------------------------------------------------
'                                 READ A CODE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Value as a segment or currency code
'
' ERROR POLICY
'   Raises vbObjectError + 1004 unless Value is non-empty text without a
'   control character
'
' UPDATED
'   2026-12-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Text            As String       'Text of the code
    Dim I               As Long         'Character position
    Dim Code            As Long         'Unsigned UTF-16 code unit of a character

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Require non-empty text
        If VarType(Value) <> vbString Then Fail Where & " must be text"
        Text = Value
        If Len(Text) = 0 Then Fail Where & " must not be empty"
    'Reject a control character, which would break the order of the pools;
    'AscW is signed, so mask it to the unsigned code unit first
        For I = 1 To Len(Text)
            Code = AscW(Mid$(Text, I, 1)) And &HFFFF&
            If Code < 32 Then Fail Where & " must not hold a control character"
        Next I
        CodeOf = Text

End Function

Private Function MonthEndOf(ByRef Value As Variant, ByVal Where As String) As String

'
'------------------------------------------------------------------------------
'                               READ A MONTH END
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a month end given as a Date or as YYYY-MM-DD text, as
'   YYYY-MM-DD
'
' ERROR POLICY
'   Raises vbObjectError + 1004 for another subtype, text that is not a
'   date or a date that is not a month end
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim D               As Date         'Date of the month end

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Read the date and require a month end
        D = DateOf(Value, Where)
        If Not CORE_IsMonthEnd(D) Then Fail Where & " must be a month end"
        MonthEndOf = CORE_IsoDate(D)

End Function

Private Function AmountOf(ByRef Value As Variant, ByVal Where As String) As Variant

'
'------------------------------------------------------------------------------
'                                READ AN AMOUNT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a number as a Decimal
'
' ERROR POLICY
'   Raises vbObjectError + 1004 for a value that is not a number or that a
'   Decimal cannot hold
'
' UPDATED
'   2026-12-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Amount          As Variant      'Value as a Decimal

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Require a number subtype
        If Not IsNumber(Value) Then Fail Where & " must be a number"
    'Convert it, catching a value out of the Decimal range
        On Error GoTo OutOfRange
        Amount = CDec(Value)
        On Error GoTo 0
        AmountOf = Amount

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
OutOfRange:
    'Leave the handler, then report the value of the wrong form
        On Error GoTo 0
        Fail Where & " is out of the range of a Decimal"

End Function

Private Function EventOf(ByRef Value As Variant, ByVal Where As String) As String

'
'------------------------------------------------------------------------------
'                                READ AN EVENT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns an event code of the data contract
'
' ERROR POLICY
'   Raises vbObjectError + 1004 for another value
'
' UPDATED
'   2026-12-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Require text
        If VarType(Value) <> vbString Then Fail Where & " must be text"
    'Accept only the events of the data contract, in upper case
        Select Case CStr(Value)
            Case "NONE", "PARTIAL", "FULL", "RENEG", "DEFAULT", "SALE", "MATURITY"
                EventOf = Value
            Case Else
                Fail Where & " is not an event of the data contract: " & CStr(Value)
        End Select

End Function

Private Function Table(ByRef Value As Variant, ByVal Columns As Long, ByVal Name As String) As Long

'
'------------------------------------------------------------------------------
'                          CHECK THE SHAPE OF A TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of rows of a 2-D array with the given columns
'
' ERROR POLICY
'   Raises vbObjectError + 1004 for another shape
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Require two dimensions and the number of columns
        If Dimensions(Value) <> 2 Then Fail Name & " must be a 2-D array"
        If UBound(Value, 2) - LBound(Value, 2) + 1 <> Columns Then
            Fail Name & " must have " & CStr(Columns) & " columns"
        End If
        Table = UBound(Value, 1) - LBound(Value, 1) + 1

End Function

Private Sub ReadSeries(ByRef Series As Variant, ByRef Names() As String)

'
'------------------------------------------------------------------------------
'                          READ THE CONFIGURED SERIES
'------------------------------------------------------------------------------
' PURPOSE
'   Copies the configured series into Names, 1-based
'
' ERROR POLICY
'   Raises vbObjectError + 1004 unless Series is a non-empty 1-D array of
'   codes
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim First           As Long         'First position of Series
    Dim N               As Long         'Number of series
    Dim I               As Long         'Series

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Require a 1-D array with at least one series
        If Dimensions(Series) <> 1 Then Fail "Series must be a 1-D array of rate_id values"
        First = LBound(Series)
        N = UBound(Series) - First + 1
        If N < 1 Then Fail "Series must hold at least one rate_id"
    'Copy every code
        ReDim Names(1 To N)
        For I = 1 To N
            Names(I) = CodeOf(Series(First + I - 1), "Series(" & CStr(First + I - 1) & ")")
        Next I

End Sub

Private Function ReadRates(ByRef MarketRates As Variant, ByRef Names() As String, ByRef Rates As Variant) As Long

'
'------------------------------------------------------------------------------
'                     READ THE MARKET RATES OF THE SERIES
'------------------------------------------------------------------------------
' PURPOSE
'   Checks every market rate and copies those of the configured series into
'   Rates, in the form of CORE_RefiCurve
'
' WHY THIS EXISTS
'   The core reads only the configured series, by their position, so the
'   curve of a date needs no comparison of series names
'
' INPUTS
'   MarketRates
'     Market rates, as in PREPAY_Incentives
'
'   Names
'     Configured series of ReadSeries
'
'   Rates
'     Set to the rows kept: as_of_date, position in Names, currency,
'     tenor_months and rate
'
' RETURNS
'   The number of rows kept, 0 when no series is configured
'
' BEHAVIOR
'   Checks a row before it looks for its series; a series listed twice in
'   Names counts once
'
' ERROR POLICY
'   Raises vbObjectError + 1004 for a value of the wrong form, in a row of
'   any series
'
' DEPENDENCIES
'   Table, MonthEndOf, CodeOf, NumberOf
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
    Const PROC_NAME     As String = "PREPAY_Rates.ReadRates"

    Dim Kept()          As Variant      'Market rates of the configured series
    Dim Id              As String       'Series of a row
    Dim Ccy             As String       'Currency of a row
    Dim AsOf            As String       'Month end of a row
    Dim Where           As String       'Row named in an error
    Dim Tenor           As Double       'Tenor of a row in months
    Dim Quoted          As Double       'Rate of a row
    Dim First           As Long         'First row of MarketRates
    Dim Col             As Long         'First column of MarketRates
    Dim N               As Long         'Rows of MarketRates
    Dim Count           As Long         'Rows kept
    Dim R               As Long         'Row
    Dim Pos             As Long         'Position in Names

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Check every row, then keep it when its series is configured
        N = Table(MarketRates, 5, "MarketRates")
        First = LBound(MarketRates, 1)
        Col = LBound(MarketRates, 2)
        ReDim Kept(1 To N, 1 To 5)
        For R = 1 To N
            Where = "MarketRates row " & CStr(First + R - 1)
            AsOf = MonthEndOf(MarketRates(First + R - 1, Col), Where & ", as_of_date")
            Id = CodeOf(MarketRates(First + R - 1, Col + 1), Where & ", rate_id")
            Ccy = CodeOf(MarketRates(First + R - 1, Col + 2), Where & ", currency")
            Tenor = NumberOf(MarketRates(First + R - 1, Col + 3), Where & ", tenor_months")
            If Tenor < 1# Or Tenor <> Int(Tenor) Then Fail Where & ", tenor_months must be a positive integer"
            Quoted = NumberOf(MarketRates(First + R - 1, Col + 4), Where & ", rate")
            For Pos = 1 To UBound(Names)
                If Names(Pos) = Id Then
                    Count = Count + 1
                    Kept(Count, 1) = AsOf
                    Kept(Count, 2) = Pos
                    Kept(Count, 3) = Ccy
                    Kept(Count, 4) = Tenor
                    Kept(Count, 5) = Quoted
                    Exit For
                End If
            Next Pos
        Next R
        Rates = Kept
        ReadRates = Count

End Function

Private Sub ReadMargins(ByRef Margins As Variant, ByRef Segments() As String, ByRef SegmentRates() As Double)

'
'------------------------------------------------------------------------------
'                       READ THE MARGIN OF EACH SEGMENT
'------------------------------------------------------------------------------
' PURPOSE
'   Copies the margins into Segments and SegmentRates, 1-based
'
' WHY THIS EXISTS
'   The margin is an assumption per segment (decision M5), so a segment has
'   exactly one
'
' INPUTS
'   Margins
'     Margins, as in PREPAY_Incentives
'
'   Segments
'     Set to the segment of each row
'
'   SegmentRates
'     Set to the margin of each row
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Checks each row and compares its segment with the earlier ones
'
' ERROR POLICY
'   Raises vbObjectError + 1004 for a value of the wrong form or a segment
'   given twice
'
' DEPENDENCIES
'   Table, CodeOf, NumberOf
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
    Const PROC_NAME     As String = "PREPAY_Rates.ReadMargins"

    Dim Where           As String       'Row named in an error
    Dim First           As Long         'First row of Margins
    Dim Col             As Long         'First column of Margins
    Dim N               As Long         'Number of segments
    Dim R               As Long         'Row
    Dim I               As Long         'Earlier row

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Copy every row, refusing a second margin of one segment
        N = Table(Margins, 2, "Margins")
        First = LBound(Margins, 1)
        Col = LBound(Margins, 2)
        ReDim Segments(1 To N)
        ReDim SegmentRates(1 To N)
        For R = 1 To N
            Where = "Margins row " & CStr(First + R - 1)
            Segments(R) = CodeOf(Margins(First + R - 1, Col), Where & ", segment")
            SegmentRates(R) = NumberOf(Margins(First + R - 1, Col + 1), Where & ", margin")
            For I = 1 To R - 1
                If Segments(I) = Segments(R) Then Fail Where & " repeats segment " & Segments(R)
            Next I
        Next R

End Sub

Private Function MarginOf( _
    ByVal Segment As String, _
    ByRef Segments() As String, _
    ByRef SegmentRates() As Double, _
    ByVal Where As String) As Double
'
'------------------------------------------------------------------------------
'                         FIND THE MARGIN OF A SEGMENT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the margin of Segment
'
' ERROR POLICY
'   Raises vbObjectError + 1004 when the segment has no margin
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim I               As Long         'Segment

'------------------------------------------------------------------------------
' FIND
'------------------------------------------------------------------------------
    'Return the margin of the matching segment
        For I = 1 To UBound(Segments)
            If Segments(I) = Segment Then
                MarginOf = SegmentRates(I)
                Exit Function
            End If
        Next I
    'Refuse a segment without one
        Fail Where & ": Margins has no row for segment " & Segment

End Function

Private Function PenaltyValueOf( _
    ByRef PenaltyType As Variant, _
    ByRef PenaltyValue As Variant, _
    ByVal Where As String) As Double
'
'------------------------------------------------------------------------------
'                                READ A PENALTY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the penalty value of a loan-month; 0 for NONE
'
' ERROR POLICY
'   Raises vbObjectError + 1004 for an unknown type, a value given for
'   NONE, or a value that is missing, not a number or negative for PCT and
'   MONTHS_INTEREST
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Require text
        If VarType(PenaltyType) <> vbString Then Fail Where & ", penalty_type must be text"
    'Require an empty value for NONE and a nonnegative number otherwise
        Select Case CStr(PenaltyType)
            Case "NONE"
                If Not IsEmpty(PenaltyValue) Then
                    If VarType(PenaltyValue) <> vbString Then Fail Where & ", penalty_value must be empty for NONE"
                    If Len(PenaltyValue) > 0 Then Fail Where & ", penalty_value must be empty for NONE"
                End If
                PenaltyValueOf = 0#
            Case "PCT", "MONTHS_INTEREST"
                PenaltyValueOf = NumberOf(PenaltyValue, Where & ", penalty_value")
                If PenaltyValueOf < 0# Then Fail Where & ", penalty_value must not be negative"
            Case Else
                Fail Where & ", penalty_type is not a type of the data contract: " & CStr(PenaltyType)
        End Select

End Function

Private Function TermOf(ByRef Value As Variant, ByVal Where As String) As Double

'
'------------------------------------------------------------------------------
'                             READ A TERM IN YEARS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a term as a Double
'
' ERROR POLICY
'   Raises vbObjectError + 1004 for a value that is not a number or is
'   negative
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Require a nonnegative number
        TermOf = NumberOf(Value, Where)
        If TermOf < 0# Then Fail Where & " must not be negative"

End Function

Private Function NumberOf(ByRef Value As Variant, ByVal Where As String) As Double

'
'------------------------------------------------------------------------------
'                                READ A NUMBER
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a number as a Double
'
' ERROR POLICY
'   Raises vbObjectError + 1004 for a value that is not a number or that a
'   Decimal cannot hold, which rules out NaN and infinities
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Checked         As Variant      'Value as a Decimal, unused

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Check the value, then convert it without the rounding of a Decimal
        Checked = AmountOf(Value, Where)
        NumberOf = CDbl(Value)

End Function

Private Function DateOf(ByRef Value As Variant, ByVal Where As String) As Date

'
'------------------------------------------------------------------------------
'                                 READ A DATE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a date given as a Date or as YYYY-MM-DD text
'
' ERROR POLICY
'   Raises vbObjectError + 1004 for another subtype or text that is not a
'   date
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim D               As Date         'Date read

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Read a Date, or parse YYYY-MM-DD text
        Select Case VarType(Value)
            Case vbDate
                D = Value
            Case vbString
                If Not CORE_ParseDate(CStr(Value), D) Then Fail Where & " must be a date YYYY-MM-DD"
            Case Else
                Fail Where & " must be a Date or YYYY-MM-DD text"
        End Select
        DateOf = D

End Function

Private Sub Fail(ByVal Message As String)

'
'------------------------------------------------------------------------------
'                           RAISE AN ARGUMENT ERROR
'------------------------------------------------------------------------------
' PURPOSE
'   Raises vbObjectError + 1004 with the facade's source and Message
'
' UPDATED
'   2026-12-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RAISE
'------------------------------------------------------------------------------
    'Raise the facade argument error
        Err.Raise vbObjectError + ERR_ARGUMENT, ERR_SOURCE, Message

End Sub

Private Sub RaiseUndefined(ByVal Message As String)

'
'------------------------------------------------------------------------------
'                       RAISE AN UNDEFINED-RESULT ERROR
'------------------------------------------------------------------------------
' PURPOSE
'   Raises vbObjectError + 1005 with the facade's source and Message
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RAISE
'------------------------------------------------------------------------------
    'Raise the facade error of a result the contract does not define
        Err.Raise vbObjectError + ERR_UNDEFINED, ERR_SOURCE, Message

End Sub
