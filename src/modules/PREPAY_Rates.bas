Attribute VB_Name = "PREPAY_Rates"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: PREPAY_Rates
'------------------------------------------------------------------------------
' PURPOSE
'   Supported facade for the SMM and CPR conversions, the pool SMM and the
'   realised CPR of docs/methodology/MODEL_CONTRACTS.md, section "CPR and
'   SMM". Listed in docs/PUBLIC_API.txt
'
' WHY THIS EXISTS
'   Callers get the calculations of CORE_Rates with their arguments checked
'   first, so no value outside [0, 1] is converted or clamped and no
'   loan-month of the wrong form is pooled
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
'
' ERROR POLICY
'   A rate outside [0, 1], or not a number, raises error vbObjectError +
'   1001 and an argument of the wrong form raises vbObjectError + 1004,
'   both with source "PREPAY_Rates" before any calculation. No value is
'   clamped
'
' DEPENDENCIES
'   CORE_Rates, CORE_Parse
'
' NOTES
'   None
'
' UNITS AND BOUNDS
'   SMM is a monthly rate and CPR an annual rate, both decimals in [0, 1]
'   (0.02 = 2 %). Amounts are in the currency of their pool
'
' UPDATED
'   2026-12-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'Error numbers and source
    Private Const ERR_RANGE     As Long = 1001                  'A rate is outside [0, 1] or not a number
    Private Const ERR_ARGUMENT  As Long = 1004                  'Argument of the wrong form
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
'   2026-12-25
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim D               As Date         'Date of the month end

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
    'Require a month end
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
