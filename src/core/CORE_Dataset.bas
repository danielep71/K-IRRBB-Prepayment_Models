Attribute VB_Name = "CORE_Dataset"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: CORE_Dataset
'------------------------------------------------------------------------------
' PURPOSE
'   Keeps the accepted dataset of the Excel session (docs/WORKBOOK_CONTRACT.md,
'   W7): the results of the last accepted import, held in memory until the
'   next accepted import
'
' WHY THIS EXISTS
'   Only an import without error may replace the accepted dataset, so a
'   rejected import leaves it unchanged (data contract, all-or-nothing
'   import; DATA-REJECT-01). The dataset is first prepared apart, so that a
'   caller can check what it would write before anything is replaced
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - CORE_DatasetStage prepares a dataset from the last CORE_ReadImport,
'     with the size and SHA-256 of each file, without replacing anything
'   - CORE_DatasetStagedResult reads the prepared dataset
'   - CORE_DatasetCommit makes the prepared dataset the accepted one
'   - CORE_DatasetDiscard drops the prepared dataset
'   - CORE_DatasetRunId and CORE_DatasetResult read the accepted dataset
'   Results are 1-based (n x k) arrays or Empty, by kind:
'     counts         file, size_bytes, sha256, rows_read, rows_accepted,
'                    rows_outside_window, loans (table Import_Counts)
'     outcomes       as_of_date (t-1), segment, currency, outcome,
'                    loan_months, sum of the balances at t-1, by key
'                    (table Import_Outcomes, W12)
'     loan_outcomes, totals, comparisons, warnings, gaps, loan_months
'                    as CORE_ImportResult ("outcomes" for loan_outcomes)
'
' ERROR POLICY
'   Raises vbObjectError + 1301 when the last import has an error, + 1302
'   for an unknown result kind, + 1303 for a balance that does not parse
'   and + 1304 when nothing is prepared to commit
'
' DEPENDENCIES
'   CORE_Import, CORE_Parse. Arrays and scalars only; no workbook, UI, file
'   or COM access
'
' NOTES
'   The prepared dataset is a copy: a later CORE_ReadImport does not change
'   it. CORE_DatasetRunId is "" until a dataset is committed
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'Result kinds, in storage order
    Private Const KINDS         As String = "|counts|outcomes|loan_outcomes|totals|comparisons|warnings|gaps|loan_months|"
    Private Const KIND_COUNT    As Long = 8                 'Number of kinds

    'Error numbers
    Private Const ERR_HAS_ERRORS    As Long = 1301          'The last import has an error
    Private Const ERR_UNKNOWN_KIND  As Long = 1302          'Unknown result kind
    Private Const ERR_BALANCE       As Long = 1303          'A balance does not parse
    Private Const ERR_NOT_STAGED    As Long = 1304          'Nothing prepared to commit

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    Private mRunId              As String                   'Run ID of the accepted dataset
    Private mResults(1 To 8)    As Variant                  'Accepted results, by kind position
    Private mStaged(1 To 8)     As Variant                  'Prepared results, by kind position
    Private mIsStaged           As Boolean                  'True while a dataset is prepared


'
'------------------------------------------------------------------------------
'
'                               PREPARE AND COMMIT
'
'------------------------------------------------------------------------------
'

Public Sub CORE_DatasetStage(ByVal Sizes As Variant, ByVal Hashes As Variant)

'
'------------------------------------------------------------------------------
'                      PREPARE THE DATASET OF THE IMPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Prepares the dataset of the last CORE_ReadImport without replacing the
'   accepted one
'
' WHY THIS EXISTS
'   A caller must be able to check every output of an import, for example
'   the worksheet capacity, before the accepted dataset changes
'
' INPUTS
'   Sizes
'     0-based array of the file sizes in bytes, for loans.csv,
'     loan_panel.csv and market_rates.csv
'
'   Hashes
'     0-based array of the SHA-256 of the same files, as hex text
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Drops any prepared dataset, builds every result, then keeps them as the
'   prepared dataset
'
' ERROR POLICY
'   Raises vbObjectError + 1301 when the last import has an error, and
'   + 1303 when a balance does not parse; nothing is prepared then
'
' DEPENDENCIES
'   CORE_ImportResult, Counts, Summary, CORE_DatasetDiscard
'
' NOTES
'   The loan outcomes are built once and summarized from that copy
'
' UPDATED
'   2026-12-20
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "CORE_Dataset.CORE_DatasetStage"

    Dim Results(1 To 8)     As Variant      'Results being built, by kind position
    Dim KindIndex           As Long         'Position of a kind

'------------------------------------------------------------------------------
' VALIDATE STATE
'------------------------------------------------------------------------------
    'Drop the dataset prepared before
        CORE_DatasetDiscard
    'Prepare only an import without error
        If Not IsEmpty(CORE_ImportResult("errors")) Then
            Err.Raise vbObjectError + ERR_HAS_ERRORS, PROC_NAME, _
                "Only an import without error can be committed"
        End If

'------------------------------------------------------------------------------
' BUILD RESULTS
'------------------------------------------------------------------------------
    'Build every result before keeping any
        Results(1) = Counts(Sizes, Hashes)
        Results(3) = CORE_ImportResult("outcomes")
        Results(2) = Summary(Results(3))
        Results(4) = CORE_ImportResult("totals")
        Results(5) = CORE_ImportResult("comparisons")
        Results(6) = CORE_ImportResult("warnings")
        Results(7) = CORE_ImportResult("gaps")
        Results(8) = CORE_ImportResult("loan_months")

'------------------------------------------------------------------------------
' KEEP RESULTS
'------------------------------------------------------------------------------
    'Keep the results as the prepared dataset
        For KindIndex = 1 To KIND_COUNT
            mStaged(KindIndex) = Results(KindIndex)
        Next KindIndex
        mIsStaged = True

End Sub

Public Sub CORE_DatasetCommit(ByVal RunId As String)

'
'------------------------------------------------------------------------------
'                         COMMIT THE PREPARED DATASET
'------------------------------------------------------------------------------
' PURPOSE
'   Makes the prepared dataset the accepted dataset under RunId
'
' WHY THIS EXISTS
'   The accepted dataset changes only after the caller has checked the
'   prepared one
'
' INPUTS
'   RunId
'     Run ID recorded with the accepted dataset
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Copies every prepared result over the accepted one, records RunId and
'   drops the prepared dataset
'
' ERROR POLICY
'   Raises vbObjectError + 1304 when nothing is prepared; the accepted
'   dataset is then unchanged
'
' DEPENDENCIES
'   CORE_DatasetDiscard
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "CORE_Dataset.CORE_DatasetCommit"

    Dim KindIndex           As Long         'Position of a kind

'------------------------------------------------------------------------------
' VALIDATE STATE
'------------------------------------------------------------------------------
    'Commit only a prepared dataset
        If Not mIsStaged Then
            Err.Raise vbObjectError + ERR_NOT_STAGED, PROC_NAME, _
                "No prepared dataset to commit"
        End If

'------------------------------------------------------------------------------
' COMMIT
'------------------------------------------------------------------------------
    'Replace the accepted results
        For KindIndex = 1 To KIND_COUNT
            mResults(KindIndex) = mStaged(KindIndex)
        Next KindIndex
    'Record the run ID
        mRunId = RunId
    'Drop the prepared copy
        CORE_DatasetDiscard

End Sub

Public Sub CORE_DatasetDiscard()

'
'------------------------------------------------------------------------------
'                          DROP THE PREPARED DATASET
'------------------------------------------------------------------------------
' PURPOSE
'   Drops the prepared dataset, if any
'
' WHY THIS EXISTS
'   A new validation must never leave the dataset of an earlier one
'   prepared
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Empties every prepared result and marks nothing prepared
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   The accepted dataset is not changed
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "CORE_Dataset.CORE_DatasetDiscard"

    Dim KindIndex           As Long         'Position of a kind

'------------------------------------------------------------------------------
' DISCARD
'------------------------------------------------------------------------------
    'Empty every prepared result
        For KindIndex = 1 To KIND_COUNT
            mStaged(KindIndex) = Empty
        Next KindIndex
        mIsStaged = False

End Sub

'
'------------------------------------------------------------------------------
'
'                                    RESULTS
'
'------------------------------------------------------------------------------
'

Public Function CORE_DatasetRunId() As String

'
'------------------------------------------------------------------------------
'                       RETURN THE RUN ID OF THE DATASET
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the run ID of the accepted dataset
'
' WHY THIS EXISTS
'   Callers tell whether a dataset is accepted, and which, from the run ID
'
' INPUTS
'   None
'
' RETURNS
'   The run ID; "" until a dataset is committed
'
' BEHAVIOR
'   Reads the module state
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
    'Return the stored run ID
        CORE_DatasetRunId = mRunId

End Function

Public Function CORE_DatasetResult(ByVal Kind As String) As Variant

'
'------------------------------------------------------------------------------
'                   RETURN A RESULT OF THE ACCEPTED DATASET
'------------------------------------------------------------------------------
' PURPOSE
'   Returns one result of the accepted dataset
'
' WHY THIS EXISTS
'   Callers read the accepted dataset by kind, as listed in the module
'   header
'
' INPUTS
'   Kind
'     One of the kinds listed in the module header
'
' RETURNS
'   A 1-based (n x k) array, or Empty until a dataset is committed or when
'   the result has no rows
'
' BEHAVIOR
'   Finds the position of the kind and returns the stored result
'
' ERROR POLICY
'   Raises vbObjectError + 1302 for an unknown kind
'
' DEPENDENCIES
'   KindPosition
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the accepted result of the kind
        CORE_DatasetResult = mResults(KindPosition(Kind))

End Function

Public Function CORE_DatasetStagedResult(ByVal Kind As String) As Variant

'
'------------------------------------------------------------------------------
'                   RETURN A RESULT OF THE PREPARED DATASET
'------------------------------------------------------------------------------
' PURPOSE
'   Returns one result of the prepared dataset
'
' WHY THIS EXISTS
'   A caller checks what a commit would write before committing
'
' INPUTS
'   Kind
'     One of the kinds listed in the module header
'
' RETURNS
'   A 1-based (n x k) array, or Empty when nothing is prepared or when the
'   result has no rows
'
' BEHAVIOR
'   Finds the position of the kind and returns the prepared result
'
' ERROR POLICY
'   Raises vbObjectError + 1302 for an unknown kind
'
' DEPENDENCIES
'   KindPosition
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the prepared result of the kind
        CORE_DatasetStagedResult = mStaged(KindPosition(Kind))

End Function

'
'------------------------------------------------------------------------------
'
'                                    HELPERS
'
'------------------------------------------------------------------------------
'

Private Function KindPosition(ByVal Kind As String) As Long

'
'------------------------------------------------------------------------------
'                         FIND THE POSITION OF A KIND
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the storage position, 1 to 8, of a result kind
'
' ERROR POLICY
'   Raises vbObjectError + 1302 for an unknown kind
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "CORE_Dataset.KindPosition"

    Dim At                  As Long         'Position of the kind in KINDS

'------------------------------------------------------------------------------
' FIND
'------------------------------------------------------------------------------
    'Look the kind up between separators
        At = InStr(1, KINDS, "|" & Kind & "|", vbBinaryCompare)
    'Reject an empty, compound or unknown kind
        If Len(Kind) = 0 Or InStr(1, Kind, "|", vbBinaryCompare) > 0 Or At = 0 Then
            Err.Raise vbObjectError + ERR_UNKNOWN_KIND, PROC_NAME, _
                "Unknown result: " & Kind
        End If
    'Count the separators up to the kind
        KindPosition = UBound(Split(Left$(KINDS, At), "|"))

End Function

Private Function Counts(ByVal Sizes As Variant, ByVal Hashes As Variant) As Variant

'
'------------------------------------------------------------------------------
'                           BUILD THE IMPORT COUNTS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the import counts with the size and SHA-256 of each file
'   inserted
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Table               As Variant      'Counts of the last import
    Dim Out()               As Variant      'Counts with sizes and hashes
    Dim FileIndex           As Long         'Row of a file

'------------------------------------------------------------------------------
' BUILD
'------------------------------------------------------------------------------
    'Read the counts of the last import
        Table = CORE_ImportResult("counts")
        ReDim Out(1 To 3, 1 To 7)
    'Insert the size and the SHA-256 after the file name
        For FileIndex = 1 To 3
            Out(FileIndex, 1) = Table(FileIndex, 1)
            Out(FileIndex, 2) = CStr(Sizes(FileIndex - 1))
            Out(FileIndex, 3) = Hashes(FileIndex - 1)
            Out(FileIndex, 4) = Table(FileIndex, 2)
            Out(FileIndex, 5) = Table(FileIndex, 3)
            Out(FileIndex, 6) = Table(FileIndex, 4)
            Out(FileIndex, 7) = Table(FileIndex, 5)
        Next FileIndex
        Counts = Out

End Function

Private Function Summary(ByVal Outcomes As Variant) As Variant

'
'------------------------------------------------------------------------------
'                         SUMMARIZE THE LOAN OUTCOMES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the loan-months and the sum of their balances at t-1 per t-1,
'   segment, currency and outcome, in key order
'
' WHY THIS EXISTS
'   Import_Outcomes shows the risk-set outcomes by key, not by loan (W12)
'
' INPUTS
'   Outcomes
'     The loan outcomes of CORE_ImportResult, or Empty
'
' RETURNS
'   A 1-based (n x 6) array, or Empty when Outcomes is Empty
'
' BEHAVIOR
'   Indexes the keys in order of first appearance, adds the balances as
'   exact decimals, then sorts the keys
'
' ERROR POLICY
'   Raises vbObjectError + 1303 for a balance that does not parse
'
' DEPENDENCIES
'   CORE_ParseDecimal, CORE_SortedOrder, CORE_DecimalText, Position, HexKey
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
    Const PROC_NAME         As String = "CORE_Dataset.Summary"

    Dim Index               As Collection   'Key position by hex key
    Dim Keys()              As String       'Keys in order of first appearance
    Dim KeyCount            As Long         'Number of distinct keys
    Dim RowIndex            As Long         'Row of Outcomes or of the output
    Dim Key                 As String       'Key of a row
    Dim KeyIndex            As Long         'Position of a key
    Dim Count()             As Long         'Loan-months by key
    Dim Balance()           As Variant      'Sum of the balances by key
    Dim Value               As Variant      'Parsed balance
    Dim Order               As Variant      'Key positions in key order
    Dim Out()               As Variant      'Summary rows
    Dim Parts               As Variant      'Fields of a key

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Return Empty without outcomes, explicitly as in CORE_Import
        Summary = Empty
        If IsEmpty(Outcomes) Then Exit Function

'------------------------------------------------------------------------------
' AGGREGATE
'------------------------------------------------------------------------------
    'Size the key arrays for one key per row at most
        Set Index = New Collection
        ReDim Keys(1 To UBound(Outcomes, 1))
        ReDim Count(1 To UBound(Outcomes, 1))
        ReDim Balance(1 To UBound(Outcomes, 1))
    'Add each loan-month to its t-1, segment, currency and outcome
        For RowIndex = 1 To UBound(Outcomes, 1)
            Key = Outcomes(RowIndex, 2) & vbTab & Outcomes(RowIndex, 4) & vbTab & Outcomes(RowIndex, 5) & _
                vbTab & Outcomes(RowIndex, 3)
            KeyIndex = Position(Index, Key)
            If KeyIndex = 0 Then
                KeyCount = KeyCount + 1
                Keys(KeyCount) = Key
                Balance(KeyCount) = CDec(0)
                Index.Add KeyCount, HexKey(Key)
                KeyIndex = KeyCount
            End If
            If Not CORE_ParseDecimal(CStr(Outcomes(RowIndex, 6)), 8, Value) Then
                Err.Raise vbObjectError + ERR_BALANCE, PROC_NAME, _
                    "Not a balance: " & Outcomes(RowIndex, 6)
            End If
            Count(KeyIndex) = Count(KeyIndex) + 1
            Balance(KeyIndex) = Balance(KeyIndex) + Value
        Next RowIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Write the keys in key order
        Order = CORE_SortedOrder(Keys, KeyCount)
        ReDim Out(1 To KeyCount, 1 To 6)
        For RowIndex = 1 To KeyCount
            KeyIndex = Order(RowIndex)
            Parts = Split(Keys(KeyIndex), vbTab)
            Out(RowIndex, 1) = Parts(0)
            Out(RowIndex, 2) = Parts(1)
            Out(RowIndex, 3) = Parts(2)
            Out(RowIndex, 4) = Parts(3)
            Out(RowIndex, 5) = CStr(Count(KeyIndex))
            Out(RowIndex, 6) = CORE_DecimalText(Balance(KeyIndex))
        Next RowIndex
        Summary = Out

End Function

Private Function Position(ByVal Index As Collection, ByVal Key As String) As Long

'
'------------------------------------------------------------------------------
'                          FIND THE POSITION OF A KEY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the position of a key in the index, 0 when it is absent
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' FIND
'------------------------------------------------------------------------------
    'Treat a missing key as position 0
        On Error Resume Next
        Position = Index.Item(HexKey(Key))
        On Error GoTo 0

End Function

Private Function HexKey(ByVal Text As String) As String

'
'------------------------------------------------------------------------------
'                          BUILD A CASE-SENSITIVE KEY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a Collection key for case-sensitive text, since Collection keys
'   ignore case
'
' NOTES
'   The key is written into a buffer of its final length, without
'   concatenation
'
' UPDATED
'   2026-12-20
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CharIndex           As Long         'Position of a character
    Dim Buffer              As String       'Key being written

'------------------------------------------------------------------------------
' BUILD
'------------------------------------------------------------------------------
    'Write each character as four hex digits after a letter
        Buffer = "k" & String$(4 * Len(Text), "0")
        For CharIndex = 1 To Len(Text)
            Mid$(Buffer, 4 * CharIndex - 2, 4) = Right$("000" & Hex$(AscW(Mid$(Text, CharIndex, 1))), 4)
        Next CharIndex
        HexKey = Buffer

End Function
