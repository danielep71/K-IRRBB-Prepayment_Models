Attribute VB_Name = "TEST_Import"

Option Explicit
Option Private Module

'
'==============================================================================
' MODULE: TEST_Import
'==============================================================================
' PURPOSE
'   VBA tests of CORE_Import against the committed fixtures and expected
'   files of the data-contract cases, carried by the generated TEST_Fixtures
'   module
'
' WHY THIS EXISTS
'   The VBA import must agree with the reference reader on every variant of
'   the data-contract cases
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Every variant of a case is read with the case's settings and compared
'   with its expected file the way tools/test_reference_cases.py compares
'   the reference reader:
'     accepted, errors        always, as exact lists
'     warnings, gaps,         when the expected file has them, as exact lists
'     missing_extracts
'     warning_counts          the count of each warning code
'     outcomes                the whole outcome table
'     loan_months             each listed loan-month: available, prepaid and,
'                             when given, SMM = prepaid / available, exactly
'     totals                  every key, each measure exactly (unlisted = 0)
'     control_differences     as an exact list
'     counts                  rows read, accepted and outside the window,
'                             and loans, per file
'     comparison_count,       the number of control comparisons and those
'     comparison_differences  with a nonzero difference
'   A variant with a controls.csv passes its lines as the control totals
'
' ERROR POLICY
'   Checks report through TEST_Harness. A bad window setting raises
'   vbObjectError + 4 and an expected value that is not a decimal
'   vbObjectError + 5
'
' DEPENDENCIES
'   CORE_Import, CORE_Parse, CORE_Csv, TEST_Expected, TEST_Fixtures,
'   TEST_Harness
'
' NOTES
'   Cases: DATA-VALID-01, DATA-INVALID-01, DATA-EVENT-01, DATA-IDENT-01,
'   DATA-EXPO-01, DATA-RENEG-01, DATA-PIT-01 and DATA-RECON-01 through
'   TEST_ImportCase; DATA-REJECT-01 through TEST_ImportCase and then
'   TEST_ImportAdapter
'
' UPDATED
'   2026-10-28
'==============================================================================

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const SEP       As String = "; "        'Separator of list items


'
'------------------------------------------------------------------------------
'
'                                    CASES
'
'------------------------------------------------------------------------------
'

Public Sub TEST_ImportCase(ByVal CaseId As String)

'
'------------------------------------------------------------------------------
'                           RUN A DATA-CONTRACT CASE
'------------------------------------------------------------------------------
' PURPOSE
'   Reads every variant of CaseId and compares it with the expected file
'
' WHY THIS EXISTS
'   The harness entry of the data-contract cases (TEST_Harness registry)
'
' INPUTS
'   CaseId
'     Case of docs/methodology/TEST_CASES.md with fixtures and an expected
'     file
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Parses the window and the currency allowlist of the case settings, then
'   checks each variant in file order
'
' ERROR POLICY
'   Raises vbObjectError + 4 for a window date that does not parse; checks
'   report through TEST_Harness
'
' DEPENDENCIES
'   CORE_ParseDate, TEST_Expected, Strings, CheckVariant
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
    Const PROC_NAME     As String = "TEST_Import.TEST_ImportCase"

    Dim I               As Long         'Variant position
    Dim Name            As String       'Variant name
    Dim V               As String       'Path of the variant
    Dim Start           As Date         'First month end of the window
    Dim Finish          As Date         'Last month end of the window
    Dim Allow           As Variant      'Currency allowlist

'------------------------------------------------------------------------------
' LOAD SETTINGS
'------------------------------------------------------------------------------
    'Parse the window of the case
        If Not CORE_ParseDate(TEST_Expected.TEST_Value(CaseId, "/settings/window_start"), Start) Then
            Err.Raise vbObjectError + 4, "TEST_Import", "Bad window_start in " & CaseId
        End If
        If Not CORE_ParseDate(TEST_Expected.TEST_Value(CaseId, "/settings/window_end"), Finish) Then
            Err.Raise vbObjectError + 4, "TEST_Import", "Bad window_end in " & CaseId
        End If
    'Read the currency allowlist
        Allow = Strings(CaseId, "/settings/currency_allowlist")

'------------------------------------------------------------------------------
' CHECK VARIANTS
'------------------------------------------------------------------------------
    'Check every variant of the case
        For I = 0 To TEST_Expected.TEST_Count(CaseId, "/variants") - 1
            Name = TEST_Expected.TEST_Key(CaseId, "/variants", I)
            V = "/variants/" & Name
            CheckVariant CaseId, Name, V, Start, Finish, Allow
        Next I

End Sub

Private Sub CheckVariant( _
    ByVal CaseId As String, _
    ByVal Name As String, _
    ByVal V As String, _
    ByVal Start As Date, _
    ByVal Finish As Date, _
    ByVal Allow As Variant)
'
'------------------------------------------------------------------------------
'                              CHECK ONE VARIANT
'------------------------------------------------------------------------------
' PURPOSE
'   Reads one variant and compares every result the expected file lists
'
' WHY THIS EXISTS
'   Each variant is one import of the case, with its own expected results
'
' INPUTS
'   CaseId
'     Case of the variant
'
'   Name
'     Variant name
'
'   V
'     Path of the variant in the expected file
'
'   Start
'     First month end of the window
'
'   Finish
'     Last month end of the window
'
'   Allow
'     Currency allowlist
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads the three files, and the control totals when the variant has a
'   controls.csv, with CORE_ReadImport; checks acceptance and errors, then
'   each optional result the expected file has
'
' ERROR POLICY
'   Checks report through TEST_Harness; an error propagates
'
' DEPENDENCIES
'   CORE_ReadImport, CORE_ImportResult, TEST_Fixtures, TEST_Expected,
'   TEST_Harness and the list helpers of this module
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
    Const PROC_NAME     As String = "TEST_Import.CheckVariant"

    Dim L()             As Byte         'loans.csv
    Dim LN              As Long         'Bytes in L
    Dim P()             As Byte         'loan_panel.csv
    Dim PN              As Long         'Bytes in P
    Dim R()             As Byte         'market_rates.csv
    Dim RN              As Long         'Bytes in R
    Dim Errors          As Long         'Number of errors of the import
    Dim Label           As String       'Prefix of the check labels
    Dim Accepted        As Boolean      'Expected acceptance
    Dim Controls        As Variant      'Control-total lines
    Dim C()             As Byte         'controls.csv
    Dim CN              As Long         'Bytes in C

'------------------------------------------------------------------------------
' READ IMPORT
'------------------------------------------------------------------------------
    'Read the three files of the variant
        Label = CaseId & "/" & Name & " "
        L = TEST_Fixtures.TEST_FixtureBytes(CaseId & "/" & Name & "/loans.csv", LN)
        P = TEST_Fixtures.TEST_FixtureBytes(CaseId & "/" & Name & "/loan_panel.csv", PN)
        R = TEST_Fixtures.TEST_FixtureBytes(CaseId & "/" & Name & "/market_rates.csv", RN)
    'Import, with the control totals when the variant has them
        If TEST_Fixtures.TEST_HasFixture(CaseId & "/" & Name & "/controls.csv") Then
            C = TEST_Fixtures.TEST_FixtureBytes(CaseId & "/" & Name & "/controls.csv", CN)
            Controls = ControlLines(C, CN)
            Errors = CORE_ReadImport(L, LN, P, PN, R, RN, Start, Finish, Allow, Controls)
        Else
            Errors = CORE_ReadImport(L, LN, P, PN, R, RN, Start, Finish, Allow)
        End If

'------------------------------------------------------------------------------
' CHECK ACCEPTANCE
'------------------------------------------------------------------------------
    'Check acceptance and the errors
        Accepted = (TEST_Expected.TEST_Value(CaseId, V & "/accepted") = "1")
        TEST_Harness.TEST_CheckTrue Label & "accepted", (Errors = 0) = Accepted
        TEST_Harness.TEST_CheckEqual Label & "errors", ResultText(CORE_ImportResult("errors"), 3), _
            ExpectedText(CaseId, V & "/errors", 3)

'------------------------------------------------------------------------------
' CHECK FINDINGS
'------------------------------------------------------------------------------
    'Check the warnings
        If Len(TEST_Expected.TEST_Kind(CaseId, V & "/warnings")) > 0 Then
            TEST_Harness.TEST_CheckEqual Label & "warnings", ResultText(CORE_ImportResult("warnings"), 3), _
                ExpectedText(CaseId, V & "/warnings", 3)
        End If
    'Check the gaps
        If Len(TEST_Expected.TEST_Kind(CaseId, V & "/gaps")) > 0 Then
            TEST_Harness.TEST_CheckEqual Label & "gaps", ResultText(CORE_ImportResult("gaps"), 2), _
                ExpectedText(CaseId, V & "/gaps", 2)
        End If
    'Check the missing extracts
        If Len(TEST_Expected.TEST_Kind(CaseId, V & "/missing_extracts")) > 0 Then
            TEST_Harness.TEST_CheckEqual Label & "missing extracts", ResultText(CORE_ImportResult("missing"), 1), _
                ExpectedText(CaseId, V & "/missing_extracts", 0)
        End If
    'Check the count of each warning code
        If Len(TEST_Expected.TEST_Kind(CaseId, V & "/warning_counts")) > 0 Then
            TEST_Harness.TEST_CheckEqual Label & "warning counts", WarningCounts(CORE_ImportResult("warnings")), _
                ExpectedCounts(CaseId, V & "/warning_counts")
        End If

'------------------------------------------------------------------------------
' CHECK RESULTS
'------------------------------------------------------------------------------
    'Check the outcome table
        If Len(TEST_Expected.TEST_Kind(CaseId, V & "/outcomes")) > 0 Then
            TEST_Harness.TEST_CheckEqual Label & "outcomes", Outcomes(CORE_ImportResult("outcomes")), _
                ExpectedOutcomes(CaseId, V & "/outcomes")
        End If
    'Check the listed loan-months
        If Len(TEST_Expected.TEST_Kind(CaseId, V & "/loan_months")) > 0 Then
            CheckLoanMonths Label, CaseId, V & "/loan_months", CORE_ImportResult("loan_months")
        End If
    'Check the reconciliation totals
        If Len(TEST_Expected.TEST_Kind(CaseId, V & "/totals")) > 0 Then
            TEST_Harness.TEST_CheckEqual Label & "totals", Totals(CORE_ImportResult("totals")), _
                ExpectedTotals(CaseId, V & "/totals")
        End If
    'Check the control differences
        If Len(TEST_Expected.TEST_Kind(CaseId, V & "/control_differences")) > 0 Then
            TEST_Harness.TEST_CheckEqual Label & "control differences", _
                ResultText(CORE_ImportResult("differences"), 3), ExpectedText(CaseId, V & "/control_differences", 3)
        End If
    'Check the lineage counts
        If Len(TEST_Expected.TEST_Kind(CaseId, V & "/counts")) > 0 Then
            TEST_Harness.TEST_CheckEqual Label & "counts", ResultText(CORE_ImportResult("counts"), 5), _
                ExpectedCounts5(CaseId, V & "/counts")
        End If
    'Check the control comparisons
        If Len(TEST_Expected.TEST_Kind(CaseId, V & "/comparison_count")) > 0 Then
            CheckComparisons Label, CaseId, V, CORE_ImportResult("comparisons")
        End If

End Sub

Private Function ExpectedCounts5(ByVal CaseId As String, ByVal Path As String) As String

'
'------------------------------------------------------------------------------
'                           LIST THE EXPECTED COUNTS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the expected counts as "file:read:accepted:outside:loans; ...",
'   null loans as empty text
'
' INPUTS
'   CaseId
'     Case of the expected file
'
'   Path
'     Path of the counts object
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Import.ExpectedCounts5"

    Dim I               As Long         'File position
    Dim File            As String       'File name
    Dim Item            As String       'Path of the file counts

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Join the counts of every file
        For I = 0 To TEST_Expected.TEST_Count(CaseId, Path) - 1
            File = TEST_Expected.TEST_Key(CaseId, Path, I)
            Item = Path & "/" & File
            If I > 0 Then ExpectedCounts5 = ExpectedCounts5 & SEP
            ExpectedCounts5 = ExpectedCounts5 & File & ":" & TEST_Expected.TEST_Value(CaseId, Item & "/rows_read") & ":" & _
                TEST_Expected.TEST_Value(CaseId, Item & "/rows_accepted") & ":" & _
                TEST_Expected.TEST_Value(CaseId, Item & "/rows_outside_window") & ":" & _
                TEST_Expected.TEST_Value(CaseId, Item & "/loans")
        Next I

End Function

Private Sub CheckComparisons( _
    ByVal Label As String, _
    ByVal CaseId As String, _
    ByVal V As String, _
    ByVal Table As Variant)
'
'------------------------------------------------------------------------------
'                        CHECK THE CONTROL COMPARISONS
'------------------------------------------------------------------------------
' PURPOSE
'   Checks the number of comparisons, that every one is MATCH, and those
'   with a nonzero difference as "key:measure:control:computed:difference"
'
' WHY THIS EXISTS
'   The comparison with control totals (E17, D13) must agree with the
'   reference reader
'
' INPUTS
'   Label
'     Prefix of the check labels
'
'   CaseId
'     Case of the expected file
'
'   V
'     Path of the variant
'
'   Table
'     The "comparisons" result of CORE_ImportResult
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Counts the rows, checks every status, then compares the nonzero
'   differences with the expected list, amounts as canonical decimal text
'
' ERROR POLICY
'   Checks report through TEST_Harness; an error propagates
'
' DEPENDENCIES
'   TEST_Expected, TEST_Harness, CORE_DecimalText, Exact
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
    Const PROC_NAME     As String = "TEST_Import.CheckComparisons"

    Dim I               As Long         'Row or item position
    Dim N               As Long         'Number of comparisons
    Dim Got             As String       'Nonzero differences of the import
    Dim Want            As String       'Expected nonzero differences
    Dim J               As Long         'Amount position
    Dim Path            As String       'Path of the expected differences
    Dim Matches         As Boolean      'True while every comparison is MATCH

'------------------------------------------------------------------------------
' CHECK COMPARISONS
'------------------------------------------------------------------------------
    'Check the number of comparisons
        If Not IsEmpty(Table) Then N = UBound(Table, 1)
        TEST_Harness.TEST_CheckEqual Label & "comparison count", CStr(N), _
            TEST_Expected.TEST_Value(CaseId, V & "/comparison_count")
    'Check every status and collect the nonzero differences
        Matches = True
        For I = 1 To N
            If Table(I, 8) <> "MATCH" Then Matches = False
            If Table(I, 7) <> "0" Then
                If Len(Got) > 0 Then Got = Got & SEP
                Got = Got & Table(I, 1) & "|" & Table(I, 2) & "|" & Table(I, 3) & ":" & Table(I, 4) & ":" & _
                      Table(I, 5) & ":" & Table(I, 6) & ":" & Table(I, 7)
            End If
        Next I
        TEST_Harness.TEST_CheckTrue Label & "every comparison MATCH", Matches

'------------------------------------------------------------------------------
' CHECK DIFFERENCES
'------------------------------------------------------------------------------
    'Build the expected nonzero differences
        Path = V & "/comparison_differences"
        For I = 0 To TEST_Expected.TEST_Count(CaseId, Path) - 1
            If I > 0 Then Want = Want & SEP
            Want = Want & TEST_Expected.TEST_Value(CaseId, Path & "/" & I & "/0") & ":" & _
                   TEST_Expected.TEST_Value(CaseId, Path & "/" & I & "/1")
            For J = 2 To 4
                Want = Want & ":" & CORE_DecimalText(Exact(TEST_Expected.TEST_Value(CaseId, Path & "/" & I & "/" & J)))
            Next J
        Next I
    'Compare them with the import
        TEST_Harness.TEST_CheckEqual Label & "comparison differences", Got, Want

End Sub

Private Function ControlLines(ByRef Data() As Byte, ByVal Length As Long) As Variant

'
'------------------------------------------------------------------------------
'                           SPLIT THE CONTROL TOTALS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the lines of a controls.csv, 1-based; an empty file gives no
'   lines
'
' INPUTS
'   Data
'     Bytes of the controls.csv
'
'   Length
'     Number of bytes
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Import.ControlLines"

    Dim Lines()         As String       'Lines of the file
    Dim Ascii()         As Boolean      'True for each ASCII line
    Dim N               As Long         'Number of lines

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the lines, or an empty array for an empty file
        N = CORE_SplitLines(Data, Length, Lines, Ascii)
        If N = 0 Then
            ControlLines = Array()
        Else
            ControlLines = Lines
        End If

End Function

'
'------------------------------------------------------------------------------
'
'                            RECONCILIATION TOTALS
'
'------------------------------------------------------------------------------
'

Private Function MeasureNames() As Variant

'
'------------------------------------------------------------------------------
'                              LIST THE MEASURES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the 16 reconciliation measures in table column order
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the measures in column order
        MeasureNames = Array("loans", "balance", "scheduled_principal", "prepaid_partial", "prepaid_full", _
                             "other_change", "full_count", "full_balance", "maturity_count", "maturity_balance", _
                             "default_count", "default_balance", "reneg_count", "reneg_balance", "sale_count", _
                             "sale_balance")

End Function

Private Function Totals(ByVal Table As Variant) As String

'
'------------------------------------------------------------------------------
'                        LIST THE TOTALS OF THE IMPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns every total as "date|segment|currency=v1,...,v16" in key order,
'   each value as canonical decimal text
'
' WHY THIS EXISTS
'   The totals are compared with ExpectedTotals as one text
'
' INPUTS
'   Table
'     The "totals" result of CORE_ImportResult
'
' RETURNS
'   The sorted entries, SEP joined; "" when Table is Empty
'
' BEHAVIOR
'   Builds one entry per row from the key columns and the 16 measures, then
'   sorts them
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   JoinSorted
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
    Const PROC_NAME     As String = "TEST_Import.Totals"

    Dim Items()         As String       'One entry per key
    Dim I               As Long         'Row
    Dim J               As Long         'Column
    Dim N               As Long         'Number of rows

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return nothing for no totals
        If IsEmpty(Table) Then Exit Function
    'Build one entry per key, then sort them
        N = UBound(Table, 1)
        ReDim Items(1 To N)
        For I = 1 To N
            Items(I) = Table(I, 1) & "|" & Table(I, 2) & "|" & Table(I, 3) & "="
            For J = 4 To 19
                If J > 4 Then Items(I) = Items(I) & ","
                Items(I) = Items(I) & Table(I, J)
            Next J
        Next I
        Totals = JoinSorted(Items, N)

End Function

Private Function ExpectedTotals(ByVal CaseId As String, ByVal Path As String) As String

'
'------------------------------------------------------------------------------
'                           LIST THE EXPECTED TOTALS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the expected totals in the form of Totals
'
' WHY THIS EXISTS
'   The expected file lists only the nonzero measures of each key
'
' INPUTS
'   CaseId
'     Case of the expected file
'
'   Path
'     Path of the totals object
'
' RETURNS
'   "date|segment|currency=v1,...,v16" entries in key order; "" when there
'   are none
'
' BEHAVIOR
'   A measure not listed is 0
'
' ERROR POLICY
'   Raises vbObjectError + 5 (Exact) for a value that is not a decimal
'
' DEPENDENCIES
'   TEST_Expected, MeasureNames, CORE_DecimalText, Exact, JoinSorted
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
    Const PROC_NAME     As String = "TEST_Import.ExpectedTotals"

    Dim Items()         As String       'One entry per key
    Dim I               As Long         'Key position
    Dim J               As Long         'Measure position
    Dim N               As Long         'Number of keys
    Dim Key             As String       'Key of the totals
    Dim Names           As Variant      'Measures in column order
    Dim Item            As String       'Path of one measure

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return nothing for no totals
        N = TEST_Expected.TEST_Count(CaseId, Path)
        If N = 0 Then Exit Function
    'Build one entry per key, 0 for a measure not listed
        Names = MeasureNames()
        ReDim Items(1 To N)
        For I = 1 To N
            Key = TEST_Expected.TEST_Key(CaseId, Path, I - 1)
            Items(I) = Key & "="
            For J = 0 To 15
                If J > 0 Then Items(I) = Items(I) & ","
                Item = Path & "/" & Key & "/" & Names(J)
                If Len(TEST_Expected.TEST_Kind(CaseId, Item)) > 0 Then
                    Items(I) = Items(I) & CORE_DecimalText(Exact(TEST_Expected.TEST_Value(CaseId, Item)))
                Else
                    Items(I) = Items(I) & "0"
                End If
            Next J
        Next I
    'Sort the entries
        ExpectedTotals = JoinSorted(Items, N)

End Function

'
'------------------------------------------------------------------------------
'
'                                LISTS AS TEXT
'
'------------------------------------------------------------------------------
'

Private Function ResultText(ByVal Table As Variant, ByVal Width As Long) As String

'
'------------------------------------------------------------------------------
'                          LIST THE ROWS OF A RESULT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the rows of a result table as "a:b:c; a:b:c"
'
' INPUTS
'   Table
'     A result of CORE_ImportResult, or Empty
'
'   Width
'     Number of columns listed
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Import.ResultText"

    Dim I               As Long         'Row
    Dim J               As Long         'Column
    Dim Row             As String       'Text of one row

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return nothing for no rows
        If IsEmpty(Table) Then Exit Function
    'Join the columns of each row, then the rows
        For I = 1 To UBound(Table, 1)
            Row = vbNullString
            For J = 1 To Width
                If J > 1 Then Row = Row & ":"
                Row = Row & Table(I, J)
            Next J
            If I > 1 Then ResultText = ResultText & SEP
            ResultText = ResultText & Row
        Next I

End Function

Private Function ExpectedText(ByVal CaseId As String, ByVal Path As String, ByVal Width As Long) As String

'
'------------------------------------------------------------------------------
'                            LIST AN EXPECTED LIST
'------------------------------------------------------------------------------
' PURPOSE
'   Returns an expected list in the form of ResultText
'
' WHY THIS EXISTS
'   Expected lists are compared with ResultText as one text
'
' INPUTS
'   CaseId
'     Case of the expected file
'
'   Path
'     Path of the list
'
'   Width
'     Number of columns listed; 0 for a list of scalars
'
' RETURNS
'   "a:b:c; a:b:c"; "" for an empty list
'
' BEHAVIOR
'   Joins the first Width items of each list item, or takes the scalar
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   TEST_Expected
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
    Const PROC_NAME     As String = "TEST_Import.ExpectedText"

    Dim I               As Long         'Item position
    Dim J               As Long         'Column
    Dim Row             As String       'Text of one item

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Join the columns of each item, then the items
        For I = 0 To TEST_Expected.TEST_Count(CaseId, Path) - 1
            If Width = 0 Then
                Row = TEST_Expected.TEST_Value(CaseId, Path & "/" & I)
            Else
                Row = vbNullString
                For J = 0 To Width - 1
                    If J > 0 Then Row = Row & ":"
                    Row = Row & TEST_Expected.TEST_Value(CaseId, Path & "/" & I & "/" & J)
                Next J
            End If
            If I > 0 Then ExpectedText = ExpectedText & SEP
            ExpectedText = ExpectedText & Row
        Next I

End Function

Private Function Strings(ByVal CaseId As String, ByVal Path As String) As Variant

'
'------------------------------------------------------------------------------
'                       READ AN EXPECTED LIST OF STRINGS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns an expected list of strings as a 0-based array
'
' INPUTS
'   CaseId
'     Case of the expected file
'
'   Path
'     Path of the list
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Import.Strings"

    Dim N               As Long         'Number of items
    Dim I               As Long         'Item position
    Dim Out()           As String       'Items read

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Read every item
        N = TEST_Expected.TEST_Count(CaseId, Path)
        ReDim Out(0 To N - 1)
        For I = 0 To N - 1
            Out(I) = TEST_Expected.TEST_Value(CaseId, Path & "/" & I)
        Next I
        Strings = Out

End Function

Private Function WarningCounts(ByVal Table As Variant) As String

'
'------------------------------------------------------------------------------
'                          COUNT THE WARNINGS BY CODE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the count of each warning code, as "W01=1; W03=2" in code order
'
' WHY THIS EXISTS
'   Some expected files list only the count of each warning code
'
' INPUTS
'   Table
'     The "warnings" result of CORE_ImportResult, or Empty
'
' RETURNS
'   The codes that occur, with their counts; "" for none
'
' BEHAVIOR
'   Counts the rows of each code W01 to W06, in code order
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
    Const PROC_NAME     As String = "TEST_Import.WarningCounts"

    Dim Codes           As Variant      'Warning codes in order
    Dim Code            As Variant      'One warning code
    Dim I               As Long         'Row
    Dim N               As Long         'Count of the code
    Dim Text            As String       'Counts listed

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'List each code that occurs, with its count
        Codes = Array("W01", "W02", "W03", "W04", "W05", "W06")
        For Each Code In Codes
            N = 0
            If Not IsEmpty(Table) Then
                For I = 1 To UBound(Table, 1)
                    If Table(I, 3) = Code Then N = N + 1
                Next I
            End If
            If N > 0 Then
                If Len(Text) > 0 Then Text = Text & SEP
                Text = Text & Code & "=" & N
            End If
        Next Code
        WarningCounts = Text

End Function

Private Function ExpectedCounts(ByVal CaseId As String, ByVal Path As String) As String

'
'------------------------------------------------------------------------------
'                       LIST THE EXPECTED WARNING COUNTS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the expected warning counts in the form of WarningCounts
'
' INPUTS
'   CaseId
'     Case of the expected file
'
'   Path
'     Path of the warning_counts object
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Import.ExpectedCounts"

    Dim Codes           As Variant      'Warning codes in order
    Dim Code            As Variant      'One warning code
    Dim Text            As String       'Counts listed

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'List each code the expected file has, with its count
        Codes = Array("W01", "W02", "W03", "W04", "W05", "W06")
        For Each Code In Codes
            If Len(TEST_Expected.TEST_Kind(CaseId, Path & "/" & Code)) > 0 Then
                If Len(Text) > 0 Then Text = Text & SEP
                Text = Text & Code & "=" & TEST_Expected.TEST_Value(CaseId, Path & "/" & Code)
            End If
        Next Code
        ExpectedCounts = Text

End Function

Private Function Outcomes(ByVal Table As Variant) As String

'
'------------------------------------------------------------------------------
'                       LIST THE OUTCOMES OF THE IMPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the outcome table as "loan|start=outcome" entries in text order
'
' INPUTS
'   Table
'     The "outcomes" result of CORE_ImportResult, or Empty
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Import.Outcomes"

    Dim Items()         As String       'One entry per row
    Dim I               As Long         'Row
    Dim N               As Long         'Number of rows

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return nothing for no outcomes
        If IsEmpty(Table) Then Exit Function
    'Build one entry per row, then sort them
        N = UBound(Table, 1)
        ReDim Items(1 To N)
        For I = 1 To N
            Items(I) = Table(I, 1) & "|" & Table(I, 2) & "=" & Table(I, 3)
        Next I
        Outcomes = JoinSorted(Items, N)

End Function

Private Function ExpectedOutcomes(ByVal CaseId As String, ByVal Path As String) As String

'
'------------------------------------------------------------------------------
'                          LIST THE EXPECTED OUTCOMES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the expected outcomes in the form of Outcomes
'
' INPUTS
'   CaseId
'     Case of the expected file
'
'   Path
'     Path of the outcomes object
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Import.ExpectedOutcomes"

    Dim Items()         As String       'One entry per key
    Dim I               As Long         'Key position
    Dim N               As Long         'Number of keys
    Dim Key             As String       'Loan and start month

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return nothing for no outcomes
        N = TEST_Expected.TEST_Count(CaseId, Path)
        If N = 0 Then Exit Function
    'Build one entry per key, then sort them
        ReDim Items(1 To N)
        For I = 1 To N
            Key = TEST_Expected.TEST_Key(CaseId, Path, I - 1)
            Items(I) = Key & "=" & TEST_Expected.TEST_Value(CaseId, Path & "/" & Key)
        Next I
        ExpectedOutcomes = JoinSorted(Items, N)

End Function

Private Function JoinSorted(ByRef Items() As String, ByVal N As Long) As String

'
'------------------------------------------------------------------------------
'                             SORT AND JOIN ITEMS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Items sorted by binary text and joined with SEP
'
' WHY THIS EXISTS
'   Lists are compared independently of the order the import produces
'
' INPUTS
'   Items
'     1-based items, sorted in place
'
'   N
'     Number of items
'
' RETURNS
'   The sorted items, SEP joined; "" for none
'
' BEHAVIOR
'   Insertion sort, then join
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   Insertion sort by binary text; the lists here are short
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Import.JoinSorted"

    Dim I               As Long         'Item being placed, then item joined
    Dim J               As Long         'Position compared
    Dim T               As String       'Item being placed

'------------------------------------------------------------------------------
' SORT ITEMS
'------------------------------------------------------------------------------
    'Insert each item after the last one not greater
        For I = 2 To N
            T = Items(I)
            J = I - 1
            Do While J >= 1
                If StrComp(Items(J), T, vbBinaryCompare) <= 0 Then Exit Do
                Items(J + 1) = Items(J)
                J = J - 1
            Loop
            Items(J + 1) = T
        Next I

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Join the sorted items
        For I = 1 To N
            If I > 1 Then JoinSorted = JoinSorted & SEP
            JoinSorted = JoinSorted & Items(I)
        Next I

End Function

'
'------------------------------------------------------------------------------
'
'                             LOAN-MONTH EXPOSURES
'
'------------------------------------------------------------------------------
'

Private Sub CheckLoanMonths( _
    ByVal Label As String, _
    ByVal CaseId As String, _
    ByVal Path As String, _
    ByVal Table As Variant)
'
'------------------------------------------------------------------------------
'                            CHECK THE LOAN-MONTHS
'------------------------------------------------------------------------------
' PURPOSE
'   Checks each listed loan-month: present, available, prepaid and, when
'   given, SMM = prepaid / available, exactly
'
' WHY THIS EXISTS
'   The exposures are the input of every later model and must agree with
'   the reference reader exactly
'
' INPUTS
'   Label
'     Prefix of the check labels
'
'   CaseId
'     Case of the expected file
'
'   Path
'     Path of the loan_months object
'
'   Table
'     The "loan_months" result of CORE_ImportResult, or Empty
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Finds the row of each listed "loan|month" key, then compares its amounts
'   as Decimals
'
' ERROR POLICY
'   Checks report through TEST_Harness; raises vbObjectError + 5 (Exact)
'   for a value that is not a decimal
'
' DEPENDENCIES
'   TEST_Expected, TEST_Harness, Exact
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
    Const PROC_NAME     As String = "TEST_Import.CheckLoanMonths"

    Dim I               As Long         'Key position
    Dim J               As Long         'Row searched
    Dim Key             As String       'Loan and month
    Dim Row             As Long         'Row of the key, 0 when absent
    Dim Available       As Variant      'Available amount of the import
    Dim Prepaid         As Variant      'Prepaid amount of the import
    Dim Want            As Variant      'Expected SMM
    Dim Item            As String       'Path of the key

'------------------------------------------------------------------------------
' CHECK LOAN-MONTHS
'------------------------------------------------------------------------------
    'Check every listed loan-month
        For I = 0 To TEST_Expected.TEST_Count(CaseId, Path) - 1
            Key = TEST_Expected.TEST_Key(CaseId, Path, I)
            Item = Path & "/" & Key
            Row = 0
            If Not IsEmpty(Table) Then
                For J = 1 To UBound(Table, 1)
                    If Table(J, 1) & "|" & Table(J, 2) = Key Then Row = J
                Next J
            End If
            TEST_Harness.TEST_CheckTrue Label & "loan-month " & Key & " present", Row > 0
            If Row > 0 Then
                Available = Exact(Table(Row, 3))
                Prepaid = Exact(Table(Row, 4))
                TEST_Harness.TEST_CheckTrue Label & Key & " available", _
                    Available = Exact(TEST_Expected.TEST_Value(CaseId, Item & "/available"))
                TEST_Harness.TEST_CheckTrue Label & Key & " prepaid", _
                    Prepaid = Exact(TEST_Expected.TEST_Value(CaseId, Item & "/prepaid"))
                If Len(TEST_Expected.TEST_Kind(CaseId, Item & "/smm")) > 0 Then
                    Want = Exact(TEST_Expected.TEST_Value(CaseId, Item & "/smm"))
                    TEST_Harness.TEST_CheckTrue Label & Key & " SMM", Prepaid / Available = Want
                End If
            End If
        Next I

End Sub

Private Function Exact(ByVal Text As String) As Variant

'
'------------------------------------------------------------------------------
'                            PARSE AN EXACT DECIMAL
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Decimal value of a decimal text of up to 28 decimals
'
' INPUTS
'   Text
'     Decimal text
'
' ERROR POLICY
'   Raises vbObjectError + 5 when Text is not a decimal
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Import.Exact"

    Dim V               As Variant      'Parsed value

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Parse the text, rejecting one that is not a decimal
        If Not CORE_ParseDecimal(Text, 28, V) Then
            Err.Raise vbObjectError + 5, "TEST_Import", "Not a decimal: " & Text
        End If
        Exact = V

End Function
