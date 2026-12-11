Attribute VB_Name = "PREPAY_Rates"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: PREPAY_Rates
'------------------------------------------------------------------------------
' PURPOSE
'   Supported facade for the SMM and CPR conversions of
'   docs/methodology/MODEL_CONTRACTS.md, section "CPR and SMM". Listed in
'   docs/PUBLIC_API.txt
'
' WHY THIS EXISTS
'   Callers get the conversions of CORE_Rates with their arguments checked
'   first, so no value outside [0, 1] is converted or clamped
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
'
' ERROR POLICY
'   An argument outside [0, 1], or not a number, raises error
'   vbObjectError + 1001 with source "PREPAY_Rates" before any calculation.
'   No value is clamped
'
' DEPENDENCIES
'   CORE_Rates
'
' NOTES
'   None
'
' UNITS AND BOUNDS
'   SMM is a monthly rate and CPR an annual rate, both decimals in [0, 1]
'   (0.02 = 2 %)
'
' UPDATED
'   2026-10-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'Error number and source
    Private Const ERR_RANGE     As Long = 1001                  'A rate is outside [0, 1] or not a number
    Private Const ERR_SOURCE    As String = "PREPAY_Rates"      'Error source of the facade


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
