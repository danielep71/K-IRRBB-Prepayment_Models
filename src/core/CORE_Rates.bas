Attribute VB_Name = "CORE_Rates"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: CORE_Rates
'------------------------------------------------------------------------------
' PURPOSE
'   Conversions between the monthly prepayment rate (SMM) and its annualised
'   equivalent (CPR), as specified in docs/methodology/MODEL_CONTRACTS.md,
'   section "CPR and SMM":
'       CPR = 1 - (1 - SMM)^12        SMM = 1 - (1 - CPR)^(1/12)
'   CPR / 12 is never used as a monthly rate
'
' WHY THIS EXISTS
'   The model contract fixes one conversion between monthly and annual
'   prepayment rates; this module holds it, apart from the argument checks
'   of the PREPAY_Rates facade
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
'
' ERROR POLICY
'   None. Arguments are not validated here
'
' DEPENDENCIES
'   None. Scalars only; no workbook, UI, file or COM access
'
' NOTES
'   None
'
' NUMERICS
'   Both conversions are evaluated through log1p and expm1 so that rates
'   close to 0 keep full relative precision. Rates of exactly 1 map to 1
'
' BOUNDS
'   Arguments are decimals in [0, 1]. This module does not validate them;
'   PREPAY_Rates does, before calling it
'
' UPDATED
'   2026-10-26
'------------------------------------------------------------------------------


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
