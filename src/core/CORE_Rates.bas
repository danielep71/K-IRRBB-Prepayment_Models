Attribute VB_Name = "CORE_Rates"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: CORE_Rates
'------------------------------------------------------------------------------
' PURPOSE
'   Conversions between the monthly prepayment rate (SMM) and its annualised
'   equivalent (CPR), the balance-weighted pool SMM and the realised CPR
'   over n months, as specified in docs/methodology/MODEL_CONTRACTS.md,
'   section "CPR and SMM":
'       CPR = 1 - (1 - SMM)^12        SMM = 1 - (1 - CPR)^(1/12)
'       pool SMM = sum P / sum A      CPR(n) = 1 - (prod (1 - SMM))^(12/n)
'   CPR / 12 is never used as a monthly rate, and neither the mean of loan
'   SMMs nor the average of monthly CPRs is ever reported
'
' WHY THIS EXISTS
'   The model contract fixes one conversion between monthly and annual
'   prepayment rates and one way to pool and compound them; this module
'   holds them, apart from the argument checks of the PREPAY_Rates facade
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - CORE_CprFromSmm returns the CPR of a monthly rate
'   - CORE_SmmFromCpr returns the SMM of an annual rate
'   - CORE_PoolRates returns the sums and SMMs of each pool of loan-months
'   - CORE_RealisedCpr returns the CPR of n monthly rates
'
' ERROR POLICY
'   None. Arguments are not validated here
'
' DEPENDENCIES
'   CORE_Import (CORE_SortedOrder). Arrays and scalars only; no workbook,
'   UI, file or COM access
'
' NOTES
'   None
'
' NUMERICS
'   Both conversions are evaluated through log1p and expm1 so that rates
'   close to 0 keep full relative precision. Rates of exactly 1 map to 1
'
' BOUNDS
'   Rates are decimals in [0, 1]. This module does not validate them, nor
'   the form of the loan-months; PREPAY_Rates does, before calling it
'
' UPDATED
'   2026-12-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'Columns of the normalised loan-months of CORE_PoolRates
    Private Const LM_SEGMENT        As Long = 1             'Segment code
    Private Const LM_CURRENCY       As Long = 2             'Currency code
    Private Const LM_AS_OF          As Long = 3             'Month end t, YYYY-MM-DD
    Private Const LM_OPENING        As Long = 4             'Balance at t-1, Decimal
    Private Const LM_SCHEDULED      As Long = 5             'Scheduled principal, Decimal
    Private Const LM_OTHER          As Long = 6             'Other change, Decimal
    Private Const LM_PREPAID        As Long = 7             'Prepaid principal, Decimal
    Private Const LM_EVENT          As Long = 8             'Event code

    'Columns of the pool table returned by CORE_PoolRates
    Private Const PL_AVAILABLE      As Long = 4             'Sum of A
    Private Const PL_PREPAID        As Long = 5             'Sum of P
    Private Const PL_PARTIAL        As Long = 6             'Sum of P over PARTIAL rows
    Private Const PL_FULL           As Long = 7             'Sum of P over FULL rows
    Private Const PL_RENEG          As Long = 8             'Sum of P over RENEG rows
    Private Const PL_COUNT          As Long = 9             'Loan-months in the sums
    Private Const PL_SMM            As Long = 10            'Pool SMM
    Private Const PL_COLUMNS        As Long = 13            'Columns of the pool table


'
'------------------------------------------------------------------------------
'
'                                  CONVERSIONS
'
'------------------------------------------------------------------------------
'

Public Function CORE_CprFromSmm(ByVal Smm As Double) As Double

'
'------------------------------------------------------------------------------
'                        CONVERT A MONTHLY RATE TO CPR
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the annualised CPR of a constant monthly rate Smm
'
' WHY THIS EXISTS
'   The model contract defines CPR = 1 - (1 - SMM)^12
'
' INPUTS
'   Smm
'     Constant monthly rate, a decimal in [0, 1]
'
' RETURNS
'   The CPR, a decimal in [0, 1]; 1 when Smm is 1 or more
'
' BEHAVIOR
'   Evaluates -expm1(12 * log1p(-Smm)), which keeps full relative precision
'   for rates close to 0
'
' ERROR POLICY
'   None. Smm is not validated here
'
' DEPENDENCIES
'   Expm1, Log1p
'
' NOTES
'   None
'
' UPDATED
'   2026-10-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CONVERT
'------------------------------------------------------------------------------
    'Map a rate of 1 to 1, otherwise annualise through log1p and expm1
        If Smm >= 1# Then
            CORE_CprFromSmm = 1#
        Else
            CORE_CprFromSmm = -Expm1(12# * Log1p(-Smm))
        End If

End Function

Public Function CORE_SmmFromCpr(ByVal Cpr As Double) As Double

'
'------------------------------------------------------------------------------
'                        CONVERT AN ANNUAL RATE TO SMM
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the constant monthly rate SMM equivalent to an annual Cpr
'
' WHY THIS EXISTS
'   The model contract defines SMM = 1 - (1 - CPR)^(1/12)
'
' INPUTS
'   Cpr
'     Annual rate, a decimal in [0, 1]
'
' RETURNS
'   The SMM, a decimal in [0, 1]; 1 when Cpr is 1 or more
'
' BEHAVIOR
'   Evaluates -expm1(log1p(-Cpr) / 12), which keeps full relative precision
'   for rates close to 0
'
' ERROR POLICY
'   None. Cpr is not validated here
'
' DEPENDENCIES
'   Expm1, Log1p
'
' NOTES
'   None
'
' UPDATED
'   2026-10-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CONVERT
'------------------------------------------------------------------------------
    'Map a rate of 1 to 1, otherwise convert through log1p and expm1
        If Cpr >= 1# Then
            CORE_SmmFromCpr = 1#
        Else
            CORE_SmmFromCpr = -Expm1(Log1p(-Cpr) / 12#)
        End If

End Function

'
'------------------------------------------------------------------------------
'
'                              POOLS AND PERIODS
'
'------------------------------------------------------------------------------
'

Public Function CORE_PoolRates(ByRef Months As Variant, ByVal IncludeReneg As Boolean) As Variant

'
'------------------------------------------------------------------------------
'                         COMPUTE THE SMM OF EACH POOL
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the balance-weighted SMM of each segment, currency and month end
'   of a set of loan-months, with its PARTIAL, FULL and RENEG parts
'
' WHY THIS EXISTS
'   The model contract defines the pool SMM as sum P / sum A over the
'   loan-months of the risk set, never as the mean of loan SMMs
'
' INPUTS
'   Months
'     1-based (n x 8) array of loan-months, normalised by PREPAY_PoolRates:
'     segment, currency, as_of_date (YYYY-MM-DD), opening_balance,
'     scheduled_principal, other_change, prepaid_principal (Decimal) and
'     event
'
'   IncludeReneg
'     True when RENEG loan-months enter the sums (data decision D4)
'
' RETURNS
'   Empty when no loan-month enters the sums; otherwise a 1-based (m x 13)
'   array, one row per pool sorted by segment, currency and month end in
'   binary order: segment, currency, as_of_date, available, prepaid,
'   partial, full, reneg (Decimal), loan_months (Long), smm, smm_partial,
'   smm_full, smm_reneg (Double)
'
' BEHAVIOR
'   - A = opening_balance - scheduled_principal + max(other_change, 0)
'   - NONE, PARTIAL and FULL loan-months enter; RENEG enters only when
'     IncludeReneg is True, with P = -other_change; DEFAULT, SALE and
'     MATURITY never enter (data decision D5); a loan-month with A <= 0 is
'     left out
'   - Sorts the keys of the loan-months that enter, then sums each run of
'     equal keys
'
' ERROR POLICY
'   None. Months is not validated here
'
' DEPENDENCIES
'   CORE_SortedOrder
'
' NOTES
'   Sums are exact Decimals; each SMM is the Double quotient of two sums,
'   so SMM = SMM_partial + SMM_full + SMM_reneg to the precision of a
'   Double
'
' UPDATED
'   2026-12-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Rates.CORE_PoolRates"

    Dim Keys()          As String       'Pool key of each loan-month that enters
    Dim Source()        As Long         'Row of Months of each key
    Dim Amounts()       As Variant      'A of each key
    Dim Order           As Variant      'Sorted order of the keys
    Dim Pools()         As Variant      'Pool table being built
    Dim KeySep          As String       'Separator of the key parts
    Dim Ev              As String       'Event of a loan-month
    Dim Available       As Variant      'A of a loan-month
    Dim N               As Long         'Loan-months that enter
    Dim R               As Long         'Row of Months
    Dim I               As Long         'Position in the sorted order
    Dim K               As Long         'Key at that position
    Dim P               As Long         'Current pool
    Dim C               As Long         'Column of the pool table

'------------------------------------------------------------------------------
' SELECT LOAN-MONTHS
'------------------------------------------------------------------------------
    'Size the keys for every row
        ReDim Keys(1 To UBound(Months, 1))
        ReDim Source(1 To UBound(Months, 1))
        ReDim Amounts(1 To UBound(Months, 1))
        KeySep = ChrW$(1)
    'Keep the loan-months whose event enters and whose A is positive
        For R = 1 To UBound(Months, 1)
            Ev = Months(R, LM_EVENT)
            If Ev = "NONE" Or Ev = "PARTIAL" Or Ev = "FULL" Or (IncludeReneg And Ev = "RENEG") Then
                Available = Months(R, LM_OPENING) - Months(R, LM_SCHEDULED)
                If Months(R, LM_OTHER) > 0 Then Available = Available + Months(R, LM_OTHER)
                If Available > 0 Then
                    N = N + 1
                    Keys(N) = Months(R, LM_SEGMENT) & KeySep & Months(R, LM_CURRENCY) & KeySep & Months(R, LM_AS_OF)
                    Source(N) = R
                    Amounts(N) = Available
                End If
            End If
        Next R
    'Return Empty when no loan-month enters
        If N = 0 Then
            CORE_PoolRates = Empty
            Exit Function
        End If

'------------------------------------------------------------------------------
' SUM POOLS
'------------------------------------------------------------------------------
    'Sort the keys and count the runs of equal keys
        Order = CORE_SortedOrder(Keys, N)
        P = 1
        For I = 2 To N
            If Keys(Order(I)) <> Keys(Order(I - 1)) Then P = P + 1
        Next I
        ReDim Pools(1 To P, 1 To PL_COLUMNS)
    'Add each loan-month to the pool of its run
        P = 0
        For I = 1 To N
            K = Order(I)
            R = Source(K)
            If I = 1 Then
                P = 1
            ElseIf Keys(K) <> Keys(Order(I - 1)) Then
                P = P + 1
            End If
            If IsEmpty(Pools(P, LM_SEGMENT)) Then
                Pools(P, LM_SEGMENT) = Months(R, LM_SEGMENT)
                Pools(P, LM_CURRENCY) = Months(R, LM_CURRENCY)
                Pools(P, LM_AS_OF) = Months(R, LM_AS_OF)
                For C = PL_AVAILABLE To PL_RENEG
                    Pools(P, C) = CDec(0)
                Next C
                Pools(P, PL_COUNT) = 0&
            End If
            Pools(P, PL_AVAILABLE) = Pools(P, PL_AVAILABLE) + Amounts(K)
            Pools(P, PL_COUNT) = Pools(P, PL_COUNT) + 1&
            Select Case Months(R, LM_EVENT)
                Case "PARTIAL"
                    Pools(P, PL_PARTIAL) = Pools(P, PL_PARTIAL) + Months(R, LM_PREPAID)
                Case "FULL"
                    Pools(P, PL_FULL) = Pools(P, PL_FULL) + Months(R, LM_PREPAID)
                Case "RENEG"
                    Pools(P, PL_RENEG) = Pools(P, PL_RENEG) - Months(R, LM_OTHER)
                Case Else
                    'NONE adds to A only
            End Select
        Next I

'------------------------------------------------------------------------------
' COMPUTE RATES
'------------------------------------------------------------------------------
    'Total the parts, then divide each by the sum of A
        For P = 1 To UBound(Pools, 1)
            Pools(P, PL_PREPAID) = Pools(P, PL_PARTIAL) + Pools(P, PL_FULL) + Pools(P, PL_RENEG)
            For C = 0 To 3
                Pools(P, PL_SMM + C) = CDbl(Pools(P, PL_PREPAID + C)) / CDbl(Pools(P, PL_AVAILABLE))
            Next C
        Next P

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the pool table
        CORE_PoolRates = Pools

End Function

Public Function CORE_RealisedCpr(ByRef Smms() As Double, ByVal N As Long) As Double

'
'------------------------------------------------------------------------------
'                      COMPOUND MONTHLY RATES INTO A CPR
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the CPR realised over the n monthly rates Smms(1 To N)
'
' WHY THIS EXISTS
'   The model contract compounds monthly SMMs, CPR = 1 - (prod (1 -
'   SMM(t)))^(12/n), and never averages monthly CPRs
'
' INPUTS
'   Smms
'     Monthly rates, decimals in [0, 1], at positions 1 To N
'
'   N
'     Number of months, at least 1
'
' RETURNS
'   The CPR, a decimal in [0, 1]; 1 when any rate is 1 or more
'
' BEHAVIOR
'   Evaluates -expm1(12 / N * sum log1p(-SMM(t))), which keeps full
'   relative precision for rates close to 0
'
' ERROR POLICY
'   None. Smms and N are not validated here
'
' DEPENDENCIES
'   Expm1, Log1p
'
' NOTES
'   With N = 12 the result is 1 - prod (1 - SMM(t)); with one month it is
'   CORE_CprFromSmm of that month
'
' UPDATED
'   2026-12-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Rates.CORE_RealisedCpr"

    Dim Total           As Double       'Sum of log1p(-SMM)
    Dim I               As Long         'Month

'------------------------------------------------------------------------------
' COMPOUND
'------------------------------------------------------------------------------
    'Map any rate of 1 to a CPR of 1, otherwise sum the logarithms
        For I = 1 To N
            If Smms(I) >= 1# Then
                CORE_RealisedCpr = 1#
                Exit Function
            End If
            Total = Total + Log1p(-Smms(I))
        Next I
    'Annualise the mean logarithm
        CORE_RealisedCpr = -Expm1(12# / N * Total)

End Function

'
'------------------------------------------------------------------------------
'
'                              ACCURATE FUNCTIONS
'
'------------------------------------------------------------------------------
'

Private Function Log1p(ByVal X As Double) As Double

'
'------------------------------------------------------------------------------
'                              COMPUTE LOG(1 + X)
'------------------------------------------------------------------------------
' PURPOSE
'   Returns log(1 + x) for x > -1, accurate for small x (Goldberg/Kahan
'   correction)
'
' UPDATED
'   2026-10-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim U       As Double       'Rounded value of 1 + X

'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    'Round 1 + X once
        U = 1# + X
    'Return X when the rounding loses it, otherwise correct the logarithm
        If U = 1# Then
            Log1p = X
        Else
            Log1p = Log(U) * X / (U - 1#)
        End If

End Function

Private Function Expm1(ByVal X As Double) As Double

'
'------------------------------------------------------------------------------
'                              COMPUTE EXP(X) - 1
'------------------------------------------------------------------------------
' PURPOSE
'   Returns exp(x) - 1, accurate for small x (Kahan correction)
'
' UPDATED
'   2026-10-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim U       As Double       'Rounded value of exp(X)

'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    'Round exp(X) once
        U = Exp(X)
    'Return X when the rounding loses it, -1 when exp(X) is negligible beside 1,
    'otherwise correct the difference
        If U = 1# Then
            Expm1 = X
        ElseIf U - 1# = -1# Then
            Expm1 = -1#
        Else
            Expm1 = (U - 1#) * X / Log(U)
        End If

End Function
