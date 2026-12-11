Attribute VB_Name = "TEST_Data"

Option Explicit
Option Private Module

'
'==============================================================================
' MODULE: TEST_Data
'==============================================================================
' PURPOSE
'   VBA tests of the data-contract primitives, run by TEST_Harness against
'   the committed expected files (tests/expected), which the test build
'   carries in the generated TEST_Fixtures module
'
' WHY THIS EXISTS
'   Parsing, hashing and line splitting are the base of every import and
'   must agree with the reference reader
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Cases:
'     - DATA-PARSE-01  Dates, month ends, decimals (with D17) and codes of
'       tests/expected/DATA-PARSE-01.json through CORE_Parse
'     - DATA-SHA-01    SHA-256 of the FIPS 180 examples, including one
'       million "a", and of the three files of the fixture named in
'       tests/expected/DATA-SHA-01.json, through CORE_Sha256
'     - UNIT-CSV-01    Line and field splitting of CORE_Csv: LF and CRLF, a
'       final LF, an empty line, a missing final LF, a lone CR inside a line
'       and a non-ASCII byte; not a register case
'
' ERROR POLICY
'   Checks report through TEST_Harness; an unexpected error propagates to
'   the harness, which records the case as ERROR
'
' DEPENDENCIES
'   CORE_Parse, CORE_Sha256, CORE_Csv, TEST_Expected, TEST_Fixtures,
'   TEST_Harness
'
' NOTES
'   None
'
' UPDATED
'   2026-10-28
'==============================================================================

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const PARSE     As String = "DATA-PARSE-01"     'Case of the parsing checks
    Private Const SHA       As String = "DATA-SHA-01"       'Case of the hashing checks


'
'------------------------------------------------------------------------------
'
'                                    CASES
'
'------------------------------------------------------------------------------
'

Public Sub TEST_DataParse01()

'
'------------------------------------------------------------------------------
'                              RUN DATA-PARSE-01
'------------------------------------------------------------------------------
' PURPOSE
'   Checks dates, month ends, decimals and codes against the expected file
'
' WHY THIS EXISTS
'   The harness entry of DATA-PARSE-01 (TEST_Harness registry)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   For each expected input checks, in turn:
'     - dates: whether CORE_ParseDate accepts it
'     - month ends: that it parses and whether CORE_IsMonthEnd holds
'     - decimals: rejected, or accepted as a Decimal with the expected
'       canonical text
'     - codes: whether CORE_IsCode accepts it in its code set
'
' ERROR POLICY
'   Checks report through TEST_Harness; an error propagates
'
' DEPENDENCIES
'   CORE_ParseDate, CORE_IsMonthEnd, CORE_ParseDecimal, CORE_DecimalText,
'   CORE_IsCode, TEST_Expected, TEST_Harness, Quote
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
    Const PROC_NAME     As String = "TEST_Data.TEST_DataParse01"

    Dim I               As Long         'Item position
    Dim Path            As String       'Path of the item
    Dim Text            As String       'Input text
    Dim Valid           As Boolean      'Expected acceptance
    Dim D               As Date         'Parsed date
    Dim V               As Variant      'Parsed decimal

'------------------------------------------------------------------------------
' CHECK DATES
'------------------------------------------------------------------------------
    'Check whether each date parses
        For I = 0 To TEST_Expected.TEST_Count(PARSE, "/dates") - 1
            Path = "/dates/" & I
            Text = TEST_Expected.TEST_Value(PARSE, Path & "/input")
            Valid = (TEST_Expected.TEST_Value(PARSE, Path & "/valid") = "1")
            TEST_Harness.TEST_CheckTrue "date " & Quote(Text), CORE_ParseDate(Text, D) = Valid
        Next I

'------------------------------------------------------------------------------
' CHECK MONTH ENDS
'------------------------------------------------------------------------------
    'Check that each date parses and whether it is a month end
        For I = 0 To TEST_Expected.TEST_Count(PARSE, "/month_ends") - 1
            Path = "/month_ends/" & I
            Text = TEST_Expected.TEST_Value(PARSE, Path & "/input")
            Valid = (TEST_Expected.TEST_Value(PARSE, Path & "/valid") = "1")
            TEST_Harness.TEST_CheckTrue "date " & Quote(Text) & " parses", CORE_ParseDate(Text, D)
            TEST_Harness.TEST_CheckTrue "month end " & Quote(Text), CORE_IsMonthEnd(D) = Valid
        Next I

'------------------------------------------------------------------------------
' CHECK DECIMALS
'------------------------------------------------------------------------------
    'Check each decimal: rejected, or accepted as the expected Decimal
        For I = 0 To TEST_Expected.TEST_Count(PARSE, "/decimals") - 1
            Path = "/decimals/" & I
            Text = TEST_Expected.TEST_Value(PARSE, Path & "/input")
            If TEST_Expected.TEST_Kind(PARSE, Path & "/value") = "z" Then
                TEST_Harness.TEST_CheckTrue "decimal " & Quote(Text) & " rejected", _
                    Not CORE_ParseDecimal(Text, CLng(TEST_Expected.TEST_Value(PARSE, Path & "/places")), V)
            ElseIf CORE_ParseDecimal(Text, CLng(TEST_Expected.TEST_Value(PARSE, Path & "/places")), V) Then
                TEST_Harness.TEST_CheckEqual "decimal " & Quote(Text), CORE_DecimalText(V), _
                    TEST_Expected.TEST_Value(PARSE, Path & "/value")
                TEST_Harness.TEST_CheckTrue "decimal " & Quote(Text) & " is a Decimal", VarType(V) = vbDecimal
            Else
                TEST_Harness.TEST_CheckTrue "decimal " & Quote(Text) & " accepted", False
            End If
        Next I

'------------------------------------------------------------------------------
' CHECK CODES
'------------------------------------------------------------------------------
    'Check whether each code belongs to its code set
        For I = 0 To TEST_Expected.TEST_Count(PARSE, "/codes") - 1
            Path = "/codes/" & I
            Text = TEST_Expected.TEST_Value(PARSE, Path & "/input")
            Valid = (TEST_Expected.TEST_Value(PARSE, Path & "/valid") = "1")
            TEST_Harness.TEST_CheckTrue "code " & Quote(Text), _
                CORE_IsCode(TEST_Expected.TEST_Value(PARSE, Path & "/set"), Text) = Valid
        Next I

End Sub

Public Sub TEST_DataSha01()

'
'------------------------------------------------------------------------------
'                               RUN DATA-SHA-01
'------------------------------------------------------------------------------
' PURPOSE
'   Checks the SHA-256 of the FIPS 180 examples and of the fixture files
'
' WHY THIS EXISTS
'   The harness entry of DATA-SHA-01 (TEST_Harness registry)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Hashes each expected message, repeated as listed, then each file of the
'   named fixture, and compares with the expected digests
'
' ERROR POLICY
'   Checks report through TEST_Harness; an error propagates
'
' DEPENDENCIES
'   CORE_Sha256Hex, TEST_Expected, TEST_Fixtures, TEST_Harness, Repeated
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
    Const PROC_NAME     As String = "TEST_Data.TEST_DataSha01"

    Dim I               As Long         'Item position
    Dim Path            As String       'Path of the message
    Dim Data()          As Byte         'Bytes hashed
    Dim Length          As Long         'Bytes in Data
    Dim Fixture         As String       'Fixture whose files are hashed
    Dim Name            As String       'File name in the fixture

'------------------------------------------------------------------------------
' CHECK MESSAGES
'------------------------------------------------------------------------------
    'Hash every expected message
        For I = 0 To TEST_Expected.TEST_Count(SHA, "/messages") - 1
            Path = "/messages/" & I
            Data = Repeated(TEST_Expected.TEST_Value(SHA, Path & "/text"), _
                            CLng(TEST_Expected.TEST_Value(SHA, Path & "/repeat")), Length)
            TEST_Harness.TEST_CheckEqual "SHA-256 of message " & I, CORE_Sha256Hex(Data, Length), _
                TEST_Expected.TEST_Value(SHA, Path & "/sha256")
        Next I

'------------------------------------------------------------------------------
' CHECK FILES
'------------------------------------------------------------------------------
    'Hash every file of the fixture
        Fixture = TEST_Expected.TEST_Value(SHA, "/fixture")
        For I = 0 To TEST_Expected.TEST_Count(SHA, "/files") - 1
            Name = TEST_Expected.TEST_Key(SHA, "/files", I)
            Data = TEST_Fixtures.TEST_FixtureBytes(Fixture & "/" & Name, Length)
            TEST_Harness.TEST_CheckEqual "SHA-256 of " & Name, CORE_Sha256Hex(Data, Length), _
                TEST_Expected.TEST_Value(SHA, "/files/" & Name)
        Next I

End Sub

Public Sub TEST_UnitCsv01()

'
'------------------------------------------------------------------------------
'                               RUN UNIT-CSV-01
'------------------------------------------------------------------------------
' PURPOSE
'   Checks the line and field splitting of CORE_Csv
'
' WHY THIS EXISTS
'   The harness entry of UNIT-CSV-01 (TEST_Harness registry)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Splits text with LF, CRLF, an empty line, a lone CR and a final CR; a
'   final LF; an empty file; a non-ASCII byte; then splits fields of a line
'   with an empty field and of an empty line
'
' ERROR POLICY
'   Checks report through TEST_Harness; an error propagates
'
' DEPENDENCIES
'   CORE_SplitLines, CORE_SplitFields, TEST_Harness, Repeated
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
    Const PROC_NAME     As String = "TEST_Data.TEST_UnitCsv01"

    Dim Data()          As Byte         'Bytes split
    Dim Length          As Long         'Bytes in Data
    Dim Lines()         As String       'Lines of Data
    Dim Ascii()         As Boolean      'True for each ASCII line
    Dim N               As Long         'Number of lines
    Dim F               As Variant      'Fields of a line

'------------------------------------------------------------------------------
' CHECK LINE ENDINGS
'------------------------------------------------------------------------------
    'Split LF, CRLF, an empty line, a lone CR and a final CR
        Data = Repeated("a,b" & vbLf & "c" & vbCrLf & vbLf & "d" & vbCr & "e" & vbCr, 1, Length)
        N = CORE_SplitLines(Data, Length, Lines, Ascii)
        TEST_Harness.TEST_CheckEqual "line count", CStr(N), "4"
    'Check each line when the count holds
        If N = 4 Then
            TEST_Harness.TEST_CheckEqual "LF line", Lines(1), "a,b"
            TEST_Harness.TEST_CheckEqual "CRLF line", Lines(2), "c"
            TEST_Harness.TEST_CheckEqual "empty line", Lines(3), vbNullString
            TEST_Harness.TEST_CheckEqual "lone CR kept, final CR dropped", Lines(4), "d" & vbCr & "e"
        End If
    'Check a final LF and an empty file
        Data = Repeated("x" & vbLf, 1, Length)
        TEST_Harness.TEST_CheckEqual "a final LF adds no line", CStr(CORE_SplitLines(Data, Length, Lines, Ascii)), "1"
        TEST_Harness.TEST_CheckEqual "no lines in an empty file", CStr(CORE_SplitLines(Data, 0, Lines, Ascii)), "0"

'------------------------------------------------------------------------------
' CHECK NON-ASCII BYTES
'------------------------------------------------------------------------------
    'Put e acute (233 in Windows-1252 and ISO 8859-1) in the second line
        Data = Repeated("ok" & vbLf & "caf?", 1, Length)
        Data(Length - 1) = 233
    'Check the ASCII flags and that the byte keeps its code
        N = CORE_SplitLines(Data, Length, Lines, Ascii)
        TEST_Harness.TEST_CheckTrue "ASCII line", Ascii(1)
        TEST_Harness.TEST_CheckTrue "non-ASCII line", Not Ascii(2)
        TEST_Harness.TEST_CheckEqual "non-ASCII byte kept as its code", CStr(AscW(Right$(Lines(2), 1))), "233"

'------------------------------------------------------------------------------
' CHECK FIELDS
'------------------------------------------------------------------------------
    'Split a line with an empty field
        F = CORE_SplitFields("a,,b")
        TEST_Harness.TEST_CheckEqual "fields", CStr(UBound(F) - LBound(F) + 1) & ":" & F(1) & ":" & F(2), "3::b"
    'Split an empty line
        F = CORE_SplitFields(vbNullString)
        TEST_Harness.TEST_CheckEqual "an empty line has one field", CStr(UBound(F) - LBound(F) + 1), "1"

End Sub

'
'------------------------------------------------------------------------------
'
'                                   HELPERS
'
'------------------------------------------------------------------------------
'

Private Function Repeated(ByVal Text As String, ByVal Times As Long, ByRef Length As Long) As Variant

'
'------------------------------------------------------------------------------
'                             REPEAT TEXT AS BYTES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Text repeated Times as bytes, in a Variant
'
' WHY THIS EXISTS
'   The checks build their input bytes from text, including one million "a"
'
' INPUTS
'   Text
'     ASCII text to repeat
'
'   Times
'     Number of repetitions
'
'   Length
'     Set to the number of bytes
'
' RETURNS
'   A 0-based Byte array in a Variant; one zero byte when Length is 0
'
' BEHAVIOR
'   Sizes the array, then writes the code of every character of every
'   repetition
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   Each character is ASCII, so each becomes one byte
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Data.Repeated"

    Dim B()             As Byte         'Bytes built
    Dim I               As Long         'Repetition
    Dim J               As Long         'Character position
    Dim K               As Long         'Byte position

'------------------------------------------------------------------------------
' SIZE BYTES
'------------------------------------------------------------------------------
    'Size the array, keeping at least one byte
        Length = Len(Text) * Times
        If Length = 0 Then
            ReDim B(0 To 0)
        Else
            ReDim B(0 To Length - 1)
        End If

'------------------------------------------------------------------------------
' FILL BYTES
'------------------------------------------------------------------------------
    'Write the code of every character of every repetition
        For I = 1 To Times
            For J = 1 To Len(Text)
                B(K) = AscW(Mid$(Text, J, 1))
                K = K + 1
            Next J
        Next I

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the bytes
        Repeated = B

End Function

Private Function Quote(ByVal Text As String) As String

'
'------------------------------------------------------------------------------
'                                  QUOTE TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Text between double quotes, for check labels
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Wrap the text in double quotes
        Quote = """" & Text & """"

End Function
