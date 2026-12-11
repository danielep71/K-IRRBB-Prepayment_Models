Attribute VB_Name = "CORE_Parse"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: CORE_Parse
'------------------------------------------------------------------------------
' PURPOSE
'   Locale-independent parsing of the field types of the file format in
'   docs/methodology/DATA_CONTRACT.md: ISO dates, month ends, decimals,
'   codes, identifiers, currency codes and positive integers; the canonical
'   text of a decimal and of a date; and month-end steps
'
' WHY THIS EXISTS
'   A file must read the same on every host, so no field is parsed with
'   CDate, CDbl, Val or any other conversion that depends on the host locale
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - CORE_ParseDate, CORE_ParseDecimal parse a date and a decimal
'   - CORE_IsCode, CORE_IsId, CORE_IsCurrency, CORE_IsPositiveInteger test
'     the text of a field
'   - CORE_DecimalText, CORE_IsoDate give the canonical text of a value
'   - CORE_DaysInMonth, CORE_IsMonthEnd, CORE_MonthEnd,
'     CORE_PreviousMonthEnd, CORE_NextMonthEnd work with month ends
'
' ERROR POLICY
'   Parsers return False for text that does not parse; only CORE_IsCode
'   raises, for an unknown code list
'
' DEPENDENCIES
'   None. Scalars only; no workbook, UI, file or COM access
'
' NOTES
'   None
'
' DATES
'   YYYY-MM-DD, year 1900 to 9999, a real calendar date
'
' DECIMALS
'   An optional leading "-", digits, and optionally "." followed by digits;
'   no "+", thousands separator or exponent; leading zeros are accepted
'   (decision D16). At most Places digits after the point, and an absolute
'   value below 10^15 (decision D17), so the value and every total of such
'   values are exact in a VBA Decimal. The value is a Variant of subtype
'   Decimal, built digit by digit
'
' CODES
'   Exact, case-sensitive members of the code lists of the data contract;
'   identifiers [A-Za-z0-9_-]{1,32}, currencies [A-Z]{3} and positive
'   integers [1-9][0-9]*
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const MAX_INTEGER_DIGITS    As Long = 15    'Decision D17: below 10^15


'
'------------------------------------------------------------------------------
'
'                                     DATES
'
'------------------------------------------------------------------------------
'

Public Function CORE_ParseDate(ByVal Text As String, ByRef Value As Date) As Boolean

'
'------------------------------------------------------------------------------
'                              PARSE AN ISO DATE
'------------------------------------------------------------------------------
' PURPOSE
'   Parses an ISO date YYYY-MM-DD from 1900 to 9999
'
' WHY THIS EXISTS
'   Dates of the file format are read without the host locale
'
' INPUTS
'   Text
'     Text of the field
'
'   Value
'     Receives the date when Text parses
'
' RETURNS
'   True when Text is a real calendar date in the format; False otherwise,
'   with Value unchanged
'
' BEHAVIOR
'   Checks the length and the two separators, reads year, month and day as
'   digits, checks their ranges, then builds the date
'
' ERROR POLICY
'   None. Text that does not parse returns False
'
' DEPENDENCIES
'   Digits, CORE_DaysInMonth
'
' NOTES
'   None
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Parse.CORE_ParseDate"

    Dim Y       As Long     'Year
    Dim M       As Long     'Month
    Dim D       As Long     'Day

'------------------------------------------------------------------------------
' VALIDATE FORMAT
'------------------------------------------------------------------------------
    'Require ten characters with "-" at positions 5 and 8
        If Len(Text) <> 10 Then Exit Function
        If Mid$(Text, 5, 1) <> "-" Or Mid$(Text, 8, 1) <> "-" Then Exit Function
    'Read year, month and day as digits
        If Not Digits(Mid$(Text, 1, 4), Y) Then Exit Function
        If Not Digits(Mid$(Text, 6, 2), M) Then Exit Function
        If Not Digits(Mid$(Text, 9, 2), D) Then Exit Function

'------------------------------------------------------------------------------
' VALIDATE RANGES
'------------------------------------------------------------------------------
    'Require a year from 1900 to 9999, a month and a day of that month
        If Y < 1900 Or Y > 9999 Or M < 1 Or M > 12 Then Exit Function
        If D < 1 Or D > CORE_DaysInMonth(Y, M) Then Exit Function

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Build the date
        Value = DateSerial(Y, M, D)
        CORE_ParseDate = True

End Function

Public Function CORE_DaysInMonth(ByVal Y As Long, ByVal M As Long) As Long

'
'------------------------------------------------------------------------------
'                          COUNT THE DAYS OF A MONTH
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of days in month M of year Y
'
' WHY THIS EXISTS
'   Date checks and month ends need the length of a month
'
' INPUTS
'   Y
'     Year
'
'   M
'     Month, 1 to 12
'
' RETURNS
'   28 to 31, in the Gregorian calendar
'
' BEHAVIOR
'   30 for April, June, September and November; 29 or 28 for February by
'   the Gregorian leap-year rule; 31 otherwise
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Pick the length of the month
        Select Case M
            Case 4, 6, 9, 11
                CORE_DaysInMonth = 30
            Case 2
                If (Y Mod 4 = 0 And Y Mod 100 <> 0) Or Y Mod 400 = 0 Then
                    CORE_DaysInMonth = 29
                Else
                    CORE_DaysInMonth = 28
                End If
            Case Else
                CORE_DaysInMonth = 31
        End Select

End Function

Public Function CORE_IsMonthEnd(ByVal Value As Date) As Boolean

'
'------------------------------------------------------------------------------
'                             TEST FOR A MONTH END
'------------------------------------------------------------------------------
' PURPOSE
'   Tells whether Value is the last day of its month
'
' WHY THIS EXISTS
'   Several fields of the file format must be month ends
'
' INPUTS
'   Value
'     Date to test
'
' RETURNS
'   True when Value is the last day of its month
'
' BEHAVIOR
'   Compares the day of Value with the length of its month
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   CORE_DaysInMonth
'
' NOTES
'   None
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Compare the day with the length of the month
        CORE_IsMonthEnd = (Day(Value) = CORE_DaysInMonth(Year(Value), Month(Value)))

End Function

Public Function CORE_MonthEnd(ByVal D As Date) As Date

'
'------------------------------------------------------------------------------
'                             RETURN THE MONTH END
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the month end of the month of D
'
' WHY THIS EXISTS
'   Monthly data are keyed by month end
'
' INPUTS
'   D
'     Any date
'
' RETURNS
'   The last day of the month of D
'
' BEHAVIOR
'   Builds the date of the last day of the month of D
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   CORE_DaysInMonth
'
' NOTES
'   None
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Build the last day of the month
        CORE_MonthEnd = DateSerial(Year(D), Month(D), CORE_DaysInMonth(Year(D), Month(D)))

End Function

Public Function CORE_PreviousMonthEnd(ByVal D As Date) As Date

'
'------------------------------------------------------------------------------
'                        RETURN THE PREVIOUS MONTH END
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the month end before the month of D
'
' WHY THIS EXISTS
'   Monthly steps go back one month end at a time
'
' INPUTS
'   D
'     Any date
'
' RETURNS
'   The last day of the month before the month of D
'
' BEHAVIOR
'   Takes the day before the first day of the month of D
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Step back from the first day of the month
        CORE_PreviousMonthEnd = DateSerial(Year(D), Month(D), 1) - 1

End Function

Public Function CORE_NextMonthEnd(ByVal D As Date) As Date

'
'------------------------------------------------------------------------------
'                          RETURN THE NEXT MONTH END
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the month end after the month of D
'
' WHY THIS EXISTS
'   Monthly steps go forward one month end at a time
'
' INPUTS
'   D
'     Any date
'
' RETURNS
'   The last day of the month after the month of D
'
' BEHAVIOR
'   Moves to the next month, into the next year after December, and builds
'   its last day
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   CORE_DaysInMonth
'
' NOTES
'   None
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Parse.CORE_NextMonthEnd"

    Dim Y       As Long     'Year of the next month
    Dim M       As Long     'Next month

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Find the next month and its year
        Y = Year(D) + IIf(Month(D) = 12, 1, 0)
        M = Month(D) Mod 12 + 1
    'Build its last day
        CORE_NextMonthEnd = DateSerial(Y, M, CORE_DaysInMonth(Y, M))

End Function

Public Function CORE_IsoDate(ByVal D As Date) As String

'
'------------------------------------------------------------------------------
'                              FORMAT AN ISO DATE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns D as YYYY-MM-DD
'
' WHY THIS EXISTS
'   Dates are written in one canonical form, independent of the locale
'
' INPUTS
'   D
'     Date to format
'
' RETURNS
'   The text YYYY-MM-DD
'
' BEHAVIOR
'   Formats year, month and day as numbers with fixed digits
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Join year, month and day with fixed digits
        CORE_IsoDate = Format$(Year(D), "0000") & "-" & Format$(Month(D), "00") & "-" & Format$(Day(D), "00")

End Function

'
'------------------------------------------------------------------------------
'
'                                   DECIMALS
'
'------------------------------------------------------------------------------
'

Public Function CORE_ParseDecimal(ByVal Text As String, ByVal Places As Long, ByRef Value As Variant) As Boolean

'
'------------------------------------------------------------------------------
'                               PARSE A DECIMAL
'------------------------------------------------------------------------------
' PURPOSE
'   Parses a decimal of the file format with at most Places decimals and an
'   absolute value below 10^15
'
' WHY THIS EXISTS
'   Amounts are read exactly and without the host locale (decisions D16,
'   D17)
'
' INPUTS
'   Text
'     Text of the field
'
'   Places
'     Largest number of digits accepted after the point
'
'   Value
'     Receives the value, subtype Decimal, when Text parses
'
' RETURNS
'   True when Text is a decimal of the file format within the limits; False
'   otherwise, with Value unchanged
'
' BEHAVIOR
'   Reads an optional "-", then digits with at most one ".", accumulating
'   the digits in a Decimal; then divides by 10 once per decimal
'
' ERROR POLICY
'   None. Text that does not parse returns False
'
' DEPENDENCIES
'   None
'
' NOTES
'   The digit that would break a limit stops the parse before it is added,
'   so the accumulator never exceeds 23 significant digits and cannot
'   overflow
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Parse.CORE_ParseDecimal"

    Dim I               As Long         'Character position
    Dim Code            As Long         'Code of the character
    Dim Negative        As Boolean      'True after a leading "-"
    Dim Point           As Long         'Position of the ".", 0 when none
    Dim IntDigits       As Long         'Digits before the point
    Dim Significant     As Long         'Integer digits after the leading zeros
    Dim Decimals        As Long         'Digits after the point
    Dim Acc             As Variant      'Digits read so far, as a Decimal
    Dim Divisor         As Variant      '10 to the number of decimals

'------------------------------------------------------------------------------
' READ SIGN
'------------------------------------------------------------------------------
    'Start after a leading "-"
        I = 1
        If Left$(Text, 1) = "-" Then
            Negative = True
            I = 2
        End If

'------------------------------------------------------------------------------
' READ DIGITS
'------------------------------------------------------------------------------
    'Accumulate the digits, with at most one point
        Acc = CDec(0)
        For I = I To Len(Text)
            Code = AscW(Mid$(Text, I, 1))
            If Code = 46 Then
                'A point, accepted once
                If Point > 0 Then Exit Function
                Point = I
            ElseIf Code >= 48 And Code <= 57 Then
                'Stop before a digit that breaks a limit, so Acc never exceeds
                '23 significant digits and cannot overflow.
                If Point > 0 Then
                    Decimals = Decimals + 1
                    If Decimals > Places Then Exit Function
                Else
                    IntDigits = IntDigits + 1
                    If Significant > 0 Or Code > 48 Then Significant = Significant + 1
                    If Significant > MAX_INTEGER_DIGITS Then Exit Function
                End If
                Acc = Acc * 10 + (Code - 48)
            Else
                Exit Function
            End If
        Next I
    'Require a digit before the point, and one after a point
        If IntDigits = 0 Then Exit Function
        If Point > 0 And Decimals = 0 Then Exit Function

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Divide by 10 once per decimal
        Divisor = CDec(1)
        For I = 1 To Decimals
            Divisor = Divisor * 10
        Next I
        Acc = Acc / Divisor
    'Apply the sign and return the value
        If Negative Then Acc = -Acc
        Value = Acc
        CORE_ParseDecimal = True

End Function

Public Function CORE_DecimalText(ByVal Value As Variant) As String

'
'------------------------------------------------------------------------------
'                               FORMAT A DECIMAL
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the canonical text of a decimal
'
' WHY THIS EXISTS
'   Decimals are written in one canonical form, independent of the locale
'
' INPUTS
'   Value
'     A number below 10^15 in absolute value with at most 8 decimals
'
' RETURNS
'   "-" for negatives, no leading or trailing zeros, "." only when there
'   are decimals
'
' BEHAVIOR
'   Converts Value to a Decimal, writes the sign, the integer digits from
'   the last, then up to 8 decimals while any fraction is left
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   Locale-independent
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Parse.CORE_DecimalText"

    Dim Units       As Variant      'Integer part still to write
    Dim Fraction    As Variant      'Fraction still to write
    Dim Digit       As Long         'Digit being written
    Dim Text        As String       'Digits written so far
    Dim I           As Long         'Decimal position

'------------------------------------------------------------------------------
' WRITE SIGN
'------------------------------------------------------------------------------
    'Work on a Decimal, and write "-" for a negative value
        Value = CDec(Value)
        If Value < 0 Then
            CORE_DecimalText = "-"
            Value = -Value
        End If

'------------------------------------------------------------------------------
' WRITE DIGITS
'------------------------------------------------------------------------------
    'Split the integer part from the fraction
        Units = Fix(Value)
        Fraction = Value - Units
        Text = vbNullString
    'Write the integer digits from the last
        Do
            Digit = CLng(Units - Fix(Units / 10) * 10)
            Text = ChrW$(48 + Digit) & Text
            Units = Fix(Units / 10)
        Loop While Units > 0
    'Write up to 8 decimals while any fraction is left
        If Fraction > 0 Then
            Text = Text & "."
            For I = 1 To 8
                If Fraction = 0 Then Exit For
                Fraction = Fraction * 10
                Digit = CLng(Fix(Fraction))
                Text = Text & ChrW$(48 + Digit)
                Fraction = Fraction - Digit
            Next I
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Append the digits to the sign
        CORE_DecimalText = CORE_DecimalText & Text

End Function

'
'------------------------------------------------------------------------------
'
'                             CODES AND IDENTIFIERS
'
'------------------------------------------------------------------------------
'

Public Function CORE_IsCode(ByVal CodeSet As String, ByVal Text As String) As Boolean

'
'------------------------------------------------------------------------------
'                               TEST FOR A CODE
'------------------------------------------------------------------------------
' PURPOSE
'   Tells whether Text is a member of the named code list of the data
'   contract
'
' WHY THIS EXISTS
'   Coded fields accept only the exact, case-sensitive members of their list
'
' INPUTS
'   CodeSet
'     Name of the code list: segment, rate_type, amortisation,
'     payment_months, penalty_type or event
'
'   Text
'     Text of the field
'
' RETURNS
'   True when Text is a member of the list
'
' BEHAVIOR
'   Picks the members of the list, rejects an empty Text or one holding the
'   separator "|", then looks Text up between separators
'
' ERROR POLICY
'   Raises vbObjectError + 1101 with source "CORE_Parse" for an unknown
'   code list
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Parse.CORE_IsCode"

    Dim Members     As String       'Members of the list between separators

'------------------------------------------------------------------------------
' LOAD CODE LIST
'------------------------------------------------------------------------------
    'Pick the members of the named list
        Select Case CodeSet
            Case "segment"
                Members = "|MTG_FIX|MTG_RST|MTG_FLT|CON_FIX|SME_FIX|"
            Case "rate_type"
                Members = "|FIXED|RESET|FLOAT|"
            Case "amortisation"
                Members = "|ANNUITY|LINEAR|BULLET|"
            Case "payment_months"
                Members = "|1|3|6|12|"
            Case "penalty_type"
                Members = "|NONE|PCT|MONTHS_INTEREST|"
            Case "event"
                Members = "|NONE|PARTIAL|FULL|MATURITY|DEFAULT|RENEG|SALE|"
            Case Else
                Err.Raise vbObjectError + 1101, "CORE_Parse", "Unknown code list: " & CodeSet
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Reject an empty text or one holding the separator
        If Len(Text) = 0 Or InStr(1, Text, "|", vbBinaryCompare) > 0 Then Exit Function
    'Look the text up between separators
        CORE_IsCode = (InStr(1, Members, "|" & Text & "|", vbBinaryCompare) > 0)

End Function

Public Function CORE_IsId(ByVal Text As String) As Boolean

'
'------------------------------------------------------------------------------
'                            TEST FOR AN IDENTIFIER
'------------------------------------------------------------------------------
' PURPOSE
'   Tells whether Text is an identifier [A-Za-z0-9_-]{1,32}
'
' WHY THIS EXISTS
'   Identifier fields accept only these characters and lengths
'
' INPUTS
'   Text
'     Text of the field
'
' RETURNS
'   True when Text is 1 to 32 letters, digits, "_" or "-"
'
' BEHAVIOR
'   Checks the length, then every character
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Parse.CORE_IsId"

    Dim I       As Long     'Character position
    Dim C       As Long     'Code of the character

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Require 1 to 32 characters
        If Len(Text) < 1 Or Len(Text) > 32 Then Exit Function
    'Require a letter, digit, "_" or "-" at every position
        For I = 1 To Len(Text)
            C = AscW(Mid$(Text, I, 1))
            If Not ((C >= 48 And C <= 57) Or (C >= 65 And C <= 90) Or (C >= 97 And C <= 122) Or C = 95 Or C = 45) Then
                Exit Function
            End If
        Next I
        CORE_IsId = True

End Function

Public Function CORE_IsCurrency(ByVal Text As String) As Boolean

'
'------------------------------------------------------------------------------
'                           TEST FOR A CURRENCY CODE
'------------------------------------------------------------------------------
' PURPOSE
'   Tells whether Text is a currency code [A-Z]{3}
'
' WHY THIS EXISTS
'   Currency fields accept only three upper-case letters
'
' INPUTS
'   Text
'     Text of the field
'
' RETURNS
'   True when Text is three upper-case ASCII letters
'
' BEHAVIOR
'   Checks the length, then every character
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Parse.CORE_IsCurrency"

    Dim I       As Long     'Character position
    Dim C       As Long     'Code of the character

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Require three characters
        If Len(Text) <> 3 Then Exit Function
    'Require an upper-case letter at every position
        For I = 1 To 3
            C = AscW(Mid$(Text, I, 1))
            If C < 65 Or C > 90 Then Exit Function
        Next I
        CORE_IsCurrency = True

End Function

Public Function CORE_IsPositiveInteger(ByVal Text As String) As Boolean

'
'------------------------------------------------------------------------------
'                         TEST FOR A POSITIVE INTEGER
'------------------------------------------------------------------------------
' PURPOSE
'   Tells whether Text is a positive integer [1-9][0-9]*
'
' WHY THIS EXISTS
'   Count fields accept only digits without a leading zero
'
' INPUTS
'   Text
'     Text of the field
'
' RETURNS
'   True when Text is digits that do not start with 0
'
' BEHAVIOR
'   Rejects an empty text, then checks every character
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Parse.CORE_IsPositiveInteger"

    Dim I       As Long     'Character position
    Dim C       As Long     'Code of the character

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Reject an empty text
        If Len(Text) = 0 Then Exit Function
    'Require a digit at every position, and no leading 0
        For I = 1 To Len(Text)
            C = AscW(Mid$(Text, I, 1))
            If C < 48 Or C > 57 Or (I = 1 And C = 48) Then Exit Function
        Next I
        CORE_IsPositiveInteger = True

End Function

Private Function Digits(ByVal Text As String, ByRef Value As Long) As Boolean

'
'------------------------------------------------------------------------------
'                                 READ DIGITS
'------------------------------------------------------------------------------
' PURPOSE
'   Reads Text as a number when it is one or more ASCII digits
'
' RETURNS
'   True and Value set when Text is one or more ASCII digits; False for an
'   empty text, with Value unchanged, or for any other character
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim I       As Long     'Character position
    Dim Code    As Long     'Code of the character

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Reject an empty text
        If Len(Text) = 0 Then Exit Function
    'Accumulate the digits, stopping at any other character
        Value = 0
        For I = 1 To Len(Text)
            Code = AscW(Mid$(Text, I, 1))
            If Code < 48 Or Code > 57 Then Exit Function
            Value = Value * 10 + (Code - 48)
        Next I
        Digits = True

End Function
