Attribute VB_Name = "TEST_Expected"

Option Explicit
Option Private Module

'
'==============================================================================
' MODULE: TEST_Expected
'==============================================================================
' PURPOSE
'   Reads the expected files of tests/expected as flattened by
'   tools/vba_fixtures.py into the generated TEST_Fixtures module: one path,
'   kind and value per JSON node. Paths are "/" joined, for example
'   "/decimals/3/input"; the root is ""
'
' WHY THIS EXISTS
'   The VBA cases compare with the same committed expected files as the
'   Python reference tests, without a JSON parser in the workbook
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Functions:
'     - TEST_Kind(CaseId, Path)        o, a, s, n, b or z; "" when absent
'     - TEST_Value(CaseId, Path)       the value text; raises when absent
'     - TEST_Count(CaseId, Path)       number of items or keys of a or o
'     - TEST_Key(CaseId, Path, Index)  the Index-th key (0-based) of an o
'
' ERROR POLICY
'   TEST_Value raises vbObjectError + 2 for a path that is absent;
'   TEST_Count raises vbObjectError + 3 for a path that is not an array or
'   an object
'
' DEPENDENCIES
'   TEST_Fixtures (generated), CORE_Csv
'
' NOTES
'   State: keeps the flattened lines of the last case read
'
' UPDATED
'   2026-10-28
'==============================================================================

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    Private mCase           As String           'Case of the lines kept
    Private mKinds          As Collection       'Kind of each node, by path key
    Private mValues         As Collection       'Value text of each node, by path key


'
'------------------------------------------------------------------------------
'
'                                   READERS
'
'------------------------------------------------------------------------------
'

Public Function TEST_Kind(ByVal CaseId As String, ByVal Path As String) As String

'
'------------------------------------------------------------------------------
'                           READ THE KIND OF A NODE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the kind of the node at Path in the expected file of CaseId
'
' WHY THIS EXISTS
'   Cases check whether an optional expectation is present before reading it
'
' INPUTS
'   CaseId
'     Case whose expected file is read
'
'   Path
'     "/" joined path of the node; "" for the root
'
' RETURNS
'   o, a, s, n, b or z; "" when the node is absent
'
' BEHAVIOR
'   Loads the case, then looks the path up
'
' ERROR POLICY
'   An absent path is not an error
'
' DEPENDENCIES
'   Load, KeyOf
'
' NOTES
'   None
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' READ KIND
'------------------------------------------------------------------------------
    'Load the case
        Load CaseId
    'Look the path up; an absent path leaves the result empty
        On Error Resume Next
        TEST_Kind = mKinds.Item(KeyOf(Path))
        On Error GoTo 0

End Function

Public Function TEST_Value(ByVal CaseId As String, ByVal Path As String) As String

'
'------------------------------------------------------------------------------
'                           READ THE VALUE OF A NODE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the value text of the node at Path in the expected file of
'   CaseId
'
' WHY THIS EXISTS
'   Cases compare results with the expected values as text
'
' INPUTS
'   CaseId
'     Case whose expected file is read
'
'   Path
'     "/" joined path of the node
'
' RETURNS
'   The value text; the item or key count of an array or object
'
' BEHAVIOR
'   Loads the case, checks that the node exists, then reads its value
'
' ERROR POLICY
'   Raises vbObjectError + 2 when the node is absent
'
' DEPENDENCIES
'   Load, TEST_Kind, KeyOf
'
' NOTES
'   None
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Load the case
        Load CaseId
    'Reject an absent node
        If Len(TEST_Kind(CaseId, Path)) = 0 Then
            Err.Raise vbObjectError + 2, "TEST_Expected", "No value at " & CaseId & Path
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the value text
        TEST_Value = mValues.Item(KeyOf(Path))

End Function

Public Function TEST_Count(ByVal CaseId As String, ByVal Path As String) As Long

'
'------------------------------------------------------------------------------
'                          COUNT THE ITEMS OF A NODE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of items of an array or keys of an object
'
' WHY THIS EXISTS
'   Cases loop over the items of an expected list
'
' INPUTS
'   CaseId
'     Case whose expected file is read
'
'   Path
'     "/" joined path of an array or object node
'
' RETURNS
'   The number of items or keys
'
' BEHAVIOR
'   Checks the kind of the node, then reads its count
'
' ERROR POLICY
'   Raises vbObjectError + 3 when the node is not an array or an object
'
' DEPENDENCIES
'   TEST_Kind, TEST_Value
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
    Const PROC_NAME     As String = "TEST_Expected.TEST_Count"

    Dim Kind            As String       'Kind of the node

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Reject a node that is not an array or an object
        Kind = TEST_Kind(CaseId, Path)
        If Kind <> "a" And Kind <> "o" Then
            Err.Raise vbObjectError + 3, "TEST_Expected", "Not an array or object: " & CaseId & Path
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the count
        TEST_Count = CLng(TEST_Value(CaseId, Path))

End Function

Public Function TEST_Key(ByVal CaseId As String, ByVal Path As String, ByVal Index As Long) As String

'
'------------------------------------------------------------------------------
'                           READ A KEY OF AN OBJECT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Index-th key of an object node
'
' WHY THIS EXISTS
'   Cases loop over the keys of an expected object in file order
'
' INPUTS
'   CaseId
'     Case whose expected file is read
'
'   Path
'     "/" joined path of an object node
'
'   Index
'     0-based position of the key
'
' RETURNS
'   The key text
'
' BEHAVIOR
'   Reads the node "/~<Index>" that the flattening adds for each key
'
' ERROR POLICY
'   Raises vbObjectError + 2 (TEST_Value) when there is no such key
'
' DEPENDENCIES
'   TEST_Value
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
    'Return the key
        TEST_Key = TEST_Value(CaseId, Path & "/~" & CStr(Index))

End Function

'
'------------------------------------------------------------------------------
'
'                                   HELPERS
'
'------------------------------------------------------------------------------
'

Private Sub Load(ByVal CaseId As String)

'
'------------------------------------------------------------------------------
'                       LOAD THE EXPECTED FILE OF A CASE
'------------------------------------------------------------------------------
' PURPOSE
'   Parses the flattened file of CaseId once
'
' WHY THIS EXISTS
'   Every reader looks paths up in the kept lines of the last case read
'
' INPUTS
'   CaseId
'     Case whose expected file is read
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Keeps the case already loaded; otherwise splits the flattened lines into
'   path, kind and value and keeps them by path key
'
' ERROR POLICY
'   An error of TEST_Fixtures or of the Collection propagates
'
' DEPENDENCIES
'   TEST_Fixtures.TEST_ExpectedBytes, CORE_SplitLines, KeyOf
'
' NOTES
'   Keys are hex so that the case-insensitive Collection keeps paths that
'   differ only in case apart
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Expected.Load"

    Dim Data()          As Byte         'Flattened file
    Dim Length          As Long         'Bytes in Data
    Dim Lines()         As String       'Lines of the file
    Dim Ascii()         As Boolean      'True for each ASCII line
    Dim N               As Long         'Number of lines
    Dim I               As Long         'Line position
    Dim Parts           As Variant      'Path, kind and value of a line

'------------------------------------------------------------------------------
' LOAD CASE
'------------------------------------------------------------------------------
    'Keep the case already loaded
        If CaseId = mCase And Not mKinds Is Nothing Then Exit Sub
    'Split the flattened file into lines
        Data = TEST_Fixtures.TEST_ExpectedBytes(CaseId, Length)
        N = CORE_SplitLines(Data, Length, Lines, Ascii)
    'Keep the kind and value of every path
        Set mKinds = New Collection
        Set mValues = New Collection
        For I = 1 To N
            Parts = Split(Lines(I), vbTab)
            mKinds.Add CStr(Parts(1)), KeyOf(CStr(Parts(0)))
            mValues.Add CStr(Parts(2)), KeyOf(CStr(Parts(0)))
        Next I
    'Record the case loaded
        mCase = CaseId

End Sub

Private Function KeyOf(ByVal Path As String) As String

'
'------------------------------------------------------------------------------
'                           BUILD THE KEY OF A PATH
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Collection key of Path: "k" and four hex digits per
'   character
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_Expected.KeyOf"

    Dim I               As Long         'Character position

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Encode every character as four hex digits
        KeyOf = "k"
        For I = 1 To Len(Path)
            KeyOf = KeyOf & Right$("000" & Hex$(AscW(Mid$(Path, I, 1))), 4)
        Next I

End Function
