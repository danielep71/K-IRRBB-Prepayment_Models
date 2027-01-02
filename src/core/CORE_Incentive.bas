Attribute VB_Name = "CORE_Incentive"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: CORE_Incentive
'------------------------------------------------------------------------------
' PURPOSE
'   Refinancing incentive of a fixed-rate loan-month, as specified in
'   docs/methodology/MODEL_CONTRACTS.md, section "Rate incentive":
'       I(i,t) = client_rate(i,t-1) - [ R(t-L, T(i,t)) + m ] - penalty(i,t)
'
' WHY THIS EXISTS
'   The model contract fixes the lag, the curve and the annualised penalty
'   of the incentive; this module holds them, apart from the argument
'   checks of the PREPAY_Rates facade
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - CORE_Incentives returns R, m, the penalty and I of each loan-month
'   - CORE_RateDate returns the month end t-L of a loan-month
'   - CORE_RefiCurve returns the nodes of a currency at a month end
'   - CORE_CurveRate interpolates a curve at a term
'   - CORE_Penalty returns the annualised early-repayment charge
'   - CORE_TermEnd returns the end of the remaining fixed term
'
' ERROR POLICY
'   Arguments are not validated here. Where the contract gives no value,
'   the function returns Empty and describes the reason in Problem
'
' DEPENDENCIES
'   CORE_Import (CORE_SortedOrder), CORE_Parse. Arrays and scalars only; no
'   workbook, UI, file or COM access
'
' NOTES
'   R enters as quoted on its configured series, with no compounding
'   conversion before or after the interpolation (decision M19). The year
'   fraction that turns the end of the fixed term into T is not stated by
'   the contract, so T is an input in years
'
' UNITS
'   Rates, margins and incentives are decimals per annum, T is in years and
'   tenors are in months
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'Incentive lag L in months (decision M4), a code constant and not a setting
    Private Const LAG_MONTHS        As Long = 1             'Months between t-L and t

    'Columns of the normalised loan-months of CORE_Incentives
    Private Const IM_CURRENCY       As Long = 1             'Currency code
    Private Const IM_AS_OF          As Long = 2             'Month end t, YYYY-MM-DD
    Private Const IM_CLIENT_RATE    As Long = 3             'Client rate at t-1, Double
    Private Const IM_TERM           As Long = 4             'Remaining fixed term T in years, Double
    Private Const IM_PENALTY_TYPE   As Long = 5             'Penalty type code
    Private Const IM_PENALTY_VALUE  As Long = 6             'Penalty value, Double
    Private Const IM_MARGIN         As Long = 7             'Margin m of the segment, Double

    'Columns of the normalised market rates of the configured series
    Private Const MR_AS_OF          As Long = 1             'Month end, YYYY-MM-DD
    Private Const MR_SERIES         As Long = 2             'Position in the configured series, Long
    Private Const MR_CURRENCY       As Long = 3             'Currency code
    Private Const MR_TENOR          As Long = 4             'Tenor in months, Double
    Private Const MR_RATE           As Long = 5             'Quoted rate, Double

    'Columns of the table returned by CORE_Incentives
    Private Const IC_RATE_DATE      As Long = 1             'Month end t-L, YYYY-MM-DD
    Private Const IC_REFI_RATE      As Long = 2             'Refinancing rate R
    Private Const IC_MARGIN         As Long = 3             'Margin m
    Private Const IC_PENALTY        As Long = 4             'Annualised penalty
    Private Const IC_INCENTIVE      As Long = 5             'Incentive I
    Private Const IC_COLUMNS        As Long = 5             'Columns of the table


'
'------------------------------------------------------------------------------
'
'                                  INCENTIVE
'
'------------------------------------------------------------------------------
'

Public Function CORE_Incentives( _
    ByRef Months As Variant, _
    ByRef Rates As Variant, _
    ByVal RateCount As Long, _
    ByRef Series() As String, _
    ByRef Problem As String) As Variant
'
'------------------------------------------------------------------------------
'                   COMPUTE THE INCENTIVE OF EACH LOAN-MONTH
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the refinancing rate, margin, penalty and incentive of every
'   loan-month
'
' WHY THIS EXISTS
'   The model contract defines I = client_rate(t-1) - (R(t-L, T) + m) -
'   penalty, with every market rate read at t-L
'
' INPUTS
'   Months
'     1-based (n x 7) array of loan-months, normalised by the facade:
'     currency, as_of_date (YYYY-MM-DD), client_rate, term_years (Double),
'     penalty_type, penalty_value and margin (Double)
'
'   Rates
'     1-based array of the market rates of the configured series, in its
'     first RateCount rows: as_of_date (YYYY-MM-DD), position in Series,
'     currency, tenor_months and rate (Double)
'
'   RateCount
'     Rows of Rates in use, 0 or more
'
'   Series
'     Configured series, 1-based, named in Problem
'
'   Problem
'     Set to the reason when a curve cannot be formed
'
' RETURNS
'   Empty when a curve cannot be formed; otherwise a 1-based (n x 5) array
'   in the order of Months: rate_date (YYYY-MM-DD), refinancing_rate,
'   margin, penalty and incentive (Double)
'
' BEHAVIOR
'   Sorts the loan-months by currency and rate date, forms each curve once
'   and reads it at the term of every loan-month of its run
'
' ERROR POLICY
'   None. Problem carries the reason of an Empty result
'
' DEPENDENCIES
'   CORE_RateDate, CORE_RefiCurve, CORE_CurveRate, CORE_Penalty,
'   CORE_SortedOrder
'
' NOTES
'   Market rates dated after t-L never enter the incentive of t
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Incentive.CORE_Incentives"

    Dim Keys()          As String       'Currency and rate date of each loan-month
    Dim Results()       As Variant      'Table being built
    Dim Order           As Variant      'Sorted order of the keys
    Dim Curve           As Variant      'Curve of the current run
    Dim ClientRate      As Double       'Client rate at t-1
    Dim Term            As Double       'Remaining fixed term in years
    Dim NewRun          As Boolean      'True at the first loan-month of a run
    Dim N               As Long         'Number of loan-months
    Dim R               As Long         'Loan-month
    Dim I               As Long         'Position in the sorted order

'------------------------------------------------------------------------------
' FIND RATE DATES
'------------------------------------------------------------------------------
    'Key every loan-month by currency and the month end whose rates it reads
        Problem = vbNullString
        N = UBound(Months, 1)
        ReDim Keys(1 To N)
        ReDim Results(1 To N, 1 To IC_COLUMNS)
        For R = 1 To N
            Results(R, IC_RATE_DATE) = CORE_RateDate(Months(R, IM_AS_OF))
            Keys(R) = Months(R, IM_CURRENCY) & ChrW$(1) & Results(R, IC_RATE_DATE)
        Next R

'------------------------------------------------------------------------------
' COMPUTE INCENTIVES
'------------------------------------------------------------------------------
    'Form the curve of each run of equal keys, then read it for each loan-month
        Order = CORE_SortedOrder(Keys, N)
        For I = 1 To N
            R = Order(I)
            NewRun = (I = 1)
            If Not NewRun Then NewRun = (Keys(R) <> Keys(Order(I - 1)))
            If NewRun Then
                Curve = CORE_RefiCurve(Rates, RateCount, Series, Months(R, IM_CURRENCY), _
                    Results(R, IC_RATE_DATE), Problem)
                If Len(Problem) > 0 Then
                    CORE_Incentives = Empty
                    Exit Function
                End If
            End If
            ClientRate = Months(R, IM_CLIENT_RATE)
            Term = Months(R, IM_TERM)
            Results(R, IC_REFI_RATE) = CORE_CurveRate(Curve, Term)
            Results(R, IC_MARGIN) = Months(R, IM_MARGIN)
            Results(R, IC_PENALTY) = CORE_Penalty(Months(R, IM_PENALTY_TYPE), Months(R, IM_PENALTY_VALUE), _
                ClientRate, Term)
            Results(R, IC_INCENTIVE) = ClientRate - (Results(R, IC_REFI_RATE) + Results(R, IC_MARGIN)) _
                - Results(R, IC_PENALTY)
        Next I

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the table in the order of the loan-months
        CORE_Incentives = Results

End Function

Public Function CORE_RateDate(ByVal AsOf As String) As String

'
'------------------------------------------------------------------------------
'                      FIND THE RATE DATE OF A LOAN-MONTH
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the month end t-L whose market rates enter the incentive at t
'
' WHY THIS EXISTS
'   The lag L stands for the application and completion time (decision M4)
'
' INPUTS
'   AsOf
'     Month end t, YYYY-MM-DD
'
' RETURNS
'   The month end LAG_MONTHS before t, YYYY-MM-DD
'
' BEHAVIOR
'   Steps back one month end per month of lag
'
' ERROR POLICY
'   None. AsOf is not validated here
'
' DEPENDENCIES
'   CORE_ParseDate, CORE_PreviousMonthEnd, CORE_IsoDate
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
    Const PROC_NAME     As String = "CORE_Incentive.CORE_RateDate"

    Dim MonthEnd        As Date         'Month end reached
    Dim Parsed          As Boolean      'Result of the parser, unused
    Dim I               As Long         'Month of lag

'------------------------------------------------------------------------------
' STEP BACK
'------------------------------------------------------------------------------
    'Step back from t over the lag
        Parsed = CORE_ParseDate(AsOf, MonthEnd)
        For I = 1 To LAG_MONTHS
            MonthEnd = CORE_PreviousMonthEnd(MonthEnd)
        Next I
        CORE_RateDate = CORE_IsoDate(MonthEnd)

End Function

'
'------------------------------------------------------------------------------
'
'                               REFINANCING RATE
'
'------------------------------------------------------------------------------
'

Public Function CORE_RefiCurve( _
    ByRef Rates As Variant, _
    ByVal RateCount As Long, _
    ByRef Series() As String, _
    ByVal Ccy As String, _
    ByVal RateDate As String, _
    ByRef Problem As String) As Variant
'
'------------------------------------------------------------------------------
'                         FORM THE CURVE OF A CURRENCY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the nodes of the configured series of a currency at a month end
'
' WHY THIS EXISTS
'   R(s, T) is read between the configured refinancing series; a curve with
'   a missing or doubtful node is refused rather than guessed
'
' INPUTS
'   Rates
'     Market rates of the configured series, as in CORE_Incentives
'
'   RateCount
'     Rows of Rates in use, 0 or more
'
'   Series
'     Configured series, 1-based, named in Problem
'
'   Ccy
'     Currency code
'
'   RateDate
'     Month end s, YYYY-MM-DD
'
'   Problem
'     Set to the reason when the curve cannot be formed
'
' RETURNS
'   Empty when the curve cannot be formed; otherwise a 1-based (k x 2)
'   array sorted by tenor: tenor in years and rate (Double)
'
' BEHAVIOR
'   - Reads only rows dated at or before s
'   - Refuses a configured series of the currency seen by s without a rate
'     at s, two rates of one series at s, two series with one tenor at s
'     and a currency without any rate at s
'
' ERROR POLICY
'   None. Problem carries the reason of an Empty result
'
' DEPENDENCIES
'   None
'
' NOTES
'   A series first quoted after s is not yet known at s, so it does not
'   change the curve
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Incentive.CORE_RefiCurve"

    Dim Known()         As Boolean      'True for a series seen by s
    Dim RowAt()         As Long         'Row of each series at s, 0 when none
    Dim Points()        As Double       'Nodes, sorted by tenor
    Dim Tenor           As Double       'Tenor of a node in years
    Dim Count           As Long         'Nodes found
    Dim R               As Long         'Row of Rates
    Dim Pos             As Long         'Position of a series
    Dim J               As Long         'Node shifted by the insertion

'------------------------------------------------------------------------------
' FIND NODES
'------------------------------------------------------------------------------
    'Find the row at s of every series of the currency seen by s
        Problem = vbNullString
        CORE_RefiCurve = Empty
        ReDim Known(1 To UBound(Series))
        ReDim RowAt(1 To UBound(Series))
        For R = 1 To RateCount
            If Rates(R, MR_CURRENCY) = Ccy Then
                If Rates(R, MR_AS_OF) <= RateDate Then
                    Pos = Rates(R, MR_SERIES)
                    Known(Pos) = True
                    If Rates(R, MR_AS_OF) = RateDate Then
                        If RowAt(Pos) > 0 Then
                            Problem = "Two rates of series " & Series(Pos) & " at " & RateDate
                            Exit Function
                        End If
                        RowAt(Pos) = R
                        Count = Count + 1
                    End If
                End If
            End If
        Next R
    'Refuse a gap in a known series, and a currency without any node
        For Pos = 1 To UBound(Series)
            If Known(Pos) And RowAt(Pos) = 0 Then
                Problem = "Configured series " & Series(Pos) & " has no rate at " & RateDate
                Exit Function
            End If
        Next Pos
        If Count = 0 Then
            Problem = "No configured " & Ccy & " series has a rate at " & RateDate
            Exit Function
        End If

'------------------------------------------------------------------------------
' SORT NODES
'------------------------------------------------------------------------------
    'Insert each node in order of tenor, refusing a tenor already there
        ReDim Points(1 To Count, 1 To 2)
        Count = 0
        For Pos = 1 To UBound(Series)
            If RowAt(Pos) > 0 Then
                Tenor = Rates(RowAt(Pos), MR_TENOR) / 12#
                J = Count
                Do While J > 0
                    If Points(J, 1) <= Tenor Then Exit Do
                    Points(J + 1, 1) = Points(J, 1)
                    Points(J + 1, 2) = Points(J, 2)
                    J = J - 1
                Loop
                If J > 0 Then
                    If Points(J, 1) = Tenor Then
                        Problem = "Two configured " & Ccy & " series share the tenor of " & Series(Pos) & _
                            " at " & RateDate
                        Exit Function
                    End If
                End If
                Points(J + 1, 1) = Tenor
                Points(J + 1, 2) = Rates(RowAt(Pos), MR_RATE)
                Count = Count + 1
            End If
        Next Pos

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the nodes
        CORE_RefiCurve = Points

End Function

Public Function CORE_CurveRate(ByRef Curve As Variant, ByVal Term As Double) As Double

'
'------------------------------------------------------------------------------
'                            READ A CURVE AT A TERM
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the rate of a curve for a term in years
'
' WHY THIS EXISTS
'   The contract interpolates linearly in rate and holds the curve flat
'   outside its nodes (decisions M3 and M19)
'
' INPUTS
'   Curve
'     Nodes of CORE_RefiCurve
'
'   Term
'     Term in years, 0 or more
'
' RETURNS
'   The rate, a decimal per annum as quoted
'
' BEHAVIOR
'   Returns the first rate up to the shortest tenor and the last one above
'   the longest; otherwise interpolates between the two nodes around Term
'
' ERROR POLICY
'   None. Arguments are not validated here
'
' DEPENDENCIES
'   None
'
' NOTES
'   No compounding conversion is applied
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Incentive.CORE_CurveRate"

    Dim K               As Long         'Node at or above Term

'------------------------------------------------------------------------------
' READ CURVE
'------------------------------------------------------------------------------
    'Hold the curve flat up to the shortest tenor
        If Term <= Curve(1, 1) Then
            CORE_CurveRate = Curve(1, 2)
            Exit Function
        End If
    'Interpolate up to the first node at or above the term
        For K = 2 To UBound(Curve, 1)
            If Term <= Curve(K, 1) Then
                CORE_CurveRate = Curve(K - 1, 2) + (Curve(K, 2) - Curve(K - 1, 2)) * _
                    (Term - Curve(K - 1, 1)) / (Curve(K, 1) - Curve(K - 1, 1))
                Exit Function
            End If
        Next K
    'Hold the curve flat above the longest tenor
        CORE_CurveRate = Curve(UBound(Curve, 1), 2)

End Function

'
'------------------------------------------------------------------------------
'
'                                  LOAN TERMS
'
'------------------------------------------------------------------------------
'

Public Function CORE_Penalty( _
    ByVal PenaltyType As String, _
    ByVal PenaltyValue As Double, _
    ByVal ClientRate As Double, _
    ByVal Term As Double) As Double
'
'------------------------------------------------------------------------------
'                     ANNUALISE AN EARLY-REPAYMENT CHARGE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the contractual charge as a rate per annum over the remaining
'   fixed term
'
' WHY THIS EXISTS
'   The incentive compares annual rates, so the contract spreads the charge
'   over max(T, 1) years
'
' INPUTS
'   PenaltyType
'     NONE, PCT or MONTHS_INTEREST
'
'   PenaltyValue
'     Share of principal (PCT) or months of interest (MONTHS_INTEREST)
'
'   ClientRate
'     Client rate at t-1, a decimal per annum
'
'   Term
'     Remaining fixed term T in years
'
' RETURNS
'   The penalty, a decimal per annum; 0 for NONE
'
' BEHAVIOR
'   PCT: value / max(T, 1). MONTHS_INTEREST: value x client_rate / 12 /
'   max(T, 1)
'
' ERROR POLICY
'   None. Arguments are not validated here
'
' DEPENDENCIES
'   None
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
    Const PROC_NAME     As String = "CORE_Incentive.CORE_Penalty"

    Dim Years           As Double       'Years over which the charge is spread

'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    'Spread the charge over at least one year
        Years = Term
        If Years < 1# Then Years = 1#
        Select Case PenaltyType
            Case "PCT"
                CORE_Penalty = PenaltyValue / Years
            Case "MONTHS_INTEREST"
                CORE_Penalty = PenaltyValue * ClientRate / 12# / Years
            Case Else
                CORE_Penalty = 0#
        End Select

End Function

Public Function CORE_TermEnd( _
    ByVal RateType As String, _
    ByVal MaturityDate As String, _
    ByVal FixedUntil As String, _
    ByVal PeriodStart As String, _
    ByRef Problem As String) As Variant
'
'------------------------------------------------------------------------------
'                        FIND THE END OF THE FIXED TERM
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the date to which a loan-month's remaining fixed term runs
'
' WHY THIS EXISTS
'   T(i,t) runs from t-1 to maturity_date for FIXED and to fixed_until for
'   RESET; the other loan-months have no refinancing incentive
'
' INPUTS
'   RateType
'     FIXED, RESET or FLOAT
'
'   MaturityDate
'     Maturity, YYYY-MM-DD
'
'   FixedUntil
'     End of the fixed period, YYYY-MM-DD; read for RESET only
'
'   PeriodStart
'     Month end t-1, YYYY-MM-DD
'
'   Problem
'     Set to the reason when the contract gives no answer
'
' RETURNS
'   The end date, YYYY-MM-DD; Empty without a refinancing incentive (FLOAT,
'   or RESET past fixed_until) or when Problem is set
'
' BEHAVIOR
'   Compares the ISO dates as text, whose order is the order of the dates
'
' ERROR POLICY
'   None. Problem is set for a RESET loan with t-1 at fixed_until
'
' DEPENDENCIES
'   None
'
' NOTES
'   The contract does not say whether the fixed term of a RESET loan with
'   t-1 exactly at fixed_until is zero or over
'
' UPDATED
'   2027-01-02
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' FIND END DATE
'------------------------------------------------------------------------------
    'Pick the date by rate type
        Problem = vbNullString
        CORE_TermEnd = Empty
        Select Case RateType
            Case "FIXED"
                CORE_TermEnd = MaturityDate
            Case "RESET"
                If PeriodStart < FixedUntil Then
                    CORE_TermEnd = FixedUntil
                ElseIf PeriodStart = FixedUntil Then
                    Problem = "The fixed term of a RESET loan with t-1 at fixed_until is not defined"
                End If
            Case Else
                'FLOAT has no refinancing incentive
        End Select

End Function
