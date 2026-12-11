Attribute VB_Name = "CORE_Csv"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: CORE_Csv
'------------------------------------------------------------------------------
' PURPOSE
'   Splits the bytes of an input file into lines and fields, following the
'   file format of docs/methodology/DATA_CONTRACT.md: ASCII text, LF or CRLF
'   line endings, comma separator, no quoting
'
' WHY THIS EXISTS
'   The import works on the bytes of each file, so that its lines never
'   depend on the host code page
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - CORE_SplitLines splits bytes into lines and marks the ASCII ones
'   - CORE_SplitFields splits one line into its comma-separated fields
'
' ERROR POLICY
'   None. A line with a byte above 127 is reported to the caller, not raised
'
' DEPENDENCIES
'   None. Arrays and scalars only; no workbook, UI, file or COM access
'
' NOTES
'   None
'
' LINES
'   Lines end at LF; one CR immediately before the LF, or at the end of the
'   last line, is dropped. A final LF ends the last line, so it adds no empty
'   line; an empty file has no lines. A line with a byte above 127 is not
'   ASCII (error E01); its text maps each byte to the character with that
'   code, so it never depends on the host code page
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------


'
'------------------------------------------------------------------------------
'
'                               LINES AND FIELDS
'
'------------------------------------------------------------------------------
'

Public Function CORE_SplitLines( _
    ByRef Data() As Byte, _
    ByVal Length As Long, _
    ByRef Lines() As String, _
    ByRef Ascii() As Boolean) As Long
'
'------------------------------------------------------------------------------
'                            SPLIT BYTES INTO LINES
'------------------------------------------------------------------------------
' PURPOSE
'   Splits the first Length bytes of Data into lines
'
' WHY THIS EXISTS
'   Each file of an import is validated line by line
'
' INPUTS
'   Data
'     0-based array of the bytes of the file
'
'   Length
'     Number of bytes of Data to split
'
'   Lines
'     Receives the text of each line, 1 To N, when N > 0
'
'   Ascii
'     Receives, for each line, True when every byte is ASCII, 1 To N, when
'     N > 0
'
' RETURNS
'   The number of lines N
'
' BEHAVIOR
'   Counts the lines first, sizes Lines and Ascii, then cuts each line at
'   its LF and drops one CR before it, as described in the module header
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   LineText
'
' NOTES
'   Lines and Ascii are left unchanged when N is 0
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Csv.CORE_SplitLines"

    Dim Count       As Long     'Number of lines
    Dim I           As Long     'Byte position
    Dim Start       As Long     'First byte of the current line
    Dim StopAt      As Long     'Byte after the current line, or -1 inside a line
    Dim N           As Long     'Lines stored so far

'------------------------------------------------------------------------------
' COUNT LINES
'------------------------------------------------------------------------------
    'Count the LF bytes
        For I = 0 To Length - 1
            If Data(I) = 10 Then Count = Count + 1
        Next I
    'Count a last line without a final LF
        If Length > 0 Then
            If Data(Length - 1) <> 10 Then Count = Count + 1
        End If
    'Return the count, and stop when there is no line
        CORE_SplitLines = Count
        If Count = 0 Then Exit Function

'------------------------------------------------------------------------------
' SPLIT LINES
'------------------------------------------------------------------------------
    'Size the results
        ReDim Lines(1 To Count)
        ReDim Ascii(1 To Count)
    'Cut a line at each LF and at the end of the data
        Start = 0
        For I = 0 To Length
            If I = Length Then
                'The final LF already ended the last line
                If Start = Length Then Exit For
                StopAt = Length
            ElseIf Data(I) = 10 Then
                StopAt = I
            Else
                StopAt = -1
            End If
            If StopAt >= 0 Then
                N = N + 1
                'Drop one CR before the end of the line
                If StopAt > Start Then
                    If Data(StopAt - 1) = 13 Then StopAt = StopAt - 1
                End If
                Lines(N) = LineText(Data, Start, StopAt, Ascii(N))
                Start = I + 1
            End If
        Next I

End Function

Public Function CORE_SplitFields(ByVal Line As String) As Variant

'
'------------------------------------------------------------------------------
'                           SPLIT A LINE INTO FIELDS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the comma-separated fields of Line
'
' WHY THIS EXISTS
'   The file format separates fields with commas and has no quoting
'
' INPUTS
'   Line
'     Text of one line
'
' RETURNS
'   A 0-based array of the fields; an empty line has one empty field
'
' BEHAVIOR
'   Splits Line at every comma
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
    'Split at every comma
        CORE_SplitFields = Split(Line, ",")
    'Give an empty line one empty field
        If Len(Line) = 0 Then CORE_SplitFields = Array("")

End Function

Private Function LineText( _
    ByRef Data() As Byte, _
    ByVal Start As Long, _
    ByVal StopAt As Long, _
    ByRef IsAscii As Boolean) As String
'
'------------------------------------------------------------------------------
'                           READ THE TEXT OF A LINE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns bytes Start to StopAt - 1 as text, one character per byte, and
'   sets IsAscii
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim I       As Long         'Byte position
    Dim Text    As String       'Text being built

'------------------------------------------------------------------------------
' BUILD TEXT
'------------------------------------------------------------------------------
    'Assume ASCII, and stop at an empty line
        IsAscii = True
        If StopAt <= Start Then Exit Function
    'Map each byte to the character with that code
        Text = String$(StopAt - Start, " ")
        For I = Start To StopAt - 1
            If Data(I) > 127 Then IsAscii = False
            Mid$(Text, I - Start + 1, 1) = ChrW$(Data(I))
        Next I
        LineText = Text

End Function
