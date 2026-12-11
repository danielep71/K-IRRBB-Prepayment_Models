Attribute VB_Name = "PREPAY_Dataset"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: PREPAY_Dataset
'------------------------------------------------------------------------------
' PURPOSE
'   Supported facade for one import of docs/methodology/DATA_CONTRACT.md
'   from the bytes of its three files, and for the accepted dataset of the
'   Excel session (docs/WORKBOOK_CONTRACT.md, W7). Listed in
'   docs/PUBLIC_API.txt
'
' WHY THIS EXISTS
'   Adapters and examples call only the facade; the core modules may change
'   without notice
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   All or nothing:
'     - PREPAY_Import validates an import and, without error, makes it the
'       accepted dataset, with the size and SHA-256 of each file; with any
'       error the accepted dataset stays as it was
'     - PREPAY_ValidateImport does the same validation but only prepares
'       the dataset; PREPAY_StagedResult reads the prepared dataset and
'       PREPAY_CommitImport makes it the accepted one. An adapter uses them
'       to check every output before anything changes
'   Invalid data is never a VBA error: it is reported as findings, read
'   with PREPAY_ImportResult
'
' ERROR POLICY
'   An argument of the wrong form raises vbObjectError + 1002 with source
'   "PREPAY_Dataset" before any validation of the data; an unknown result
'   kind raises the same error. PREPAY_CommitImport raises vbObjectError +
'   1003 when no validated import is prepared
'
' DEPENDENCIES
'   CORE_Import, CORE_Dataset, CORE_Parse, CORE_Sha256
'
' NOTES
'   A signature change follows the rules of docs/PUBLIC_API.txt
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const ERR_SOURCE            As String = "PREPAY_Dataset"    'Error source of the register

    'Error numbers
    Private Const ERR_ARGUMENT          As Long = 1002              'Argument of the wrong form
    Private Const ERR_NOT_PREPARED      As Long = 1003              'No validated import to commit
    Private Const ERR_CORE_NOT_STAGED   As Long = 1304              'CORE_Dataset: nothing prepared


'
'------------------------------------------------------------------------------
'
'                                    IMPORT
'
'------------------------------------------------------------------------------
'

Public Function PREPAY_Import( _
    ByRef LoansData() As Byte, _
    ByVal LoansLength As Long, _
    ByRef PanelData() As Byte, _
    ByVal PanelLength As Long, _
    ByRef RatesData() As Byte, _
    ByVal RatesLength As Long, _
    ByVal WindowStart As String, _
    ByVal WindowEnd As String, _
    ByVal Allowlist As String, _
    ByVal ControlLines As Variant, _
    ByVal RunId As String) As Long
'
'------------------------------------------------------------------------------
'                       VALIDATE AN IMPORT AND ACCEPT IT
'------------------------------------------------------------------------------
' PURPOSE
'   Imports loans.csv, loan_panel.csv and market_rates.csv and, without
'   error, makes them the accepted dataset under RunId
'
' WHY THIS EXISTS
'   The one-call import of the facade register
'
' INPUTS
'   LoansData
'     0-based Byte array holding loans.csv
'
'   LoansLength
'     Number of bytes of LoansData to read
'
'   PanelData
'     0-based Byte array holding loan_panel.csv
'
'   PanelLength
'     Number of bytes of PanelData to read
'
'   RatesData
'     0-based Byte array holding market_rates.csv
'
'   RatesLength
'     Number of bytes of RatesData to read
'
'   WindowStart
'     Month end YYYY-MM-DD, not after WindowEnd
'
'   WindowEnd
'     Month end YYYY-MM-DD
'
'   Allowlist
'     Comma-separated ISO 4217 currency codes
'
'   ControlLines
'     Empty without a Controls_Totals table, else a 1-based array of its
'     lines, header first, fields joined with commas
'
'   RunId
'     Run ID recorded with the accepted dataset; not empty
'
' RETURNS
'   The number of errors; 0 when the import was accepted and committed
'
' BEHAVIOR
'   Drops any prepared dataset, checks RunId, validates and prepares the
'   dataset as PREPAY_ValidateImport, then commits it when there is no error
'
' ERROR POLICY
'   Raises vbObjectError + 1002 for an argument of the wrong form, before
'   any validation; the accepted dataset is then unchanged and no dataset
'   is prepared
'
' DEPENDENCIES
'   CORE_DatasetDiscard, ValidateAndStage, CORE_DatasetCommit
'
' NOTES
'   Unchanged signature of the facade register (#39, #114)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "PREPAY_Dataset.PREPAY_Import"

    Dim Errors              As Long         'Number of errors of the import

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Drop the dataset prepared by an earlier validation
        CORE_DatasetDiscard

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Reject an empty run ID before reading any data
        If Len(RunId) = 0 Then Fail "RunId must not be empty"

'------------------------------------------------------------------------------
' IMPORT
'------------------------------------------------------------------------------
    'Validate and prepare the dataset
        Errors = ValidateAndStage(LoansData, LoansLength, PanelData, PanelLength, RatesData, RatesLength, _
            WindowStart, WindowEnd, Allowlist, ControlLines)
    'Accept the dataset when there is no error
        If Errors = 0 Then CORE_DatasetCommit RunId

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the number of errors
        PREPAY_Import = Errors

End Function

Public Function PREPAY_ValidateImport( _
    ByRef LoansData() As Byte, _
    ByVal LoansLength As Long, _
    ByRef PanelData() As Byte, _
    ByVal PanelLength As Long, _
    ByRef RatesData() As Byte, _
    ByVal RatesLength As Long, _
    ByVal WindowStart As String, _
    ByVal WindowEnd As String, _
    ByVal Allowlist As String, _
    ByVal ControlLines As Variant) As Long
'
'------------------------------------------------------------------------------
'                   VALIDATE AN IMPORT WITHOUT ACCEPTING IT
'------------------------------------------------------------------------------
' PURPOSE
'   Validates an import and, without error, prepares its dataset without
'   replacing the accepted one
'
' WHY THIS EXISTS
'   An adapter must check every output, for example the worksheet capacity,
'   before the accepted dataset changes (workbook contract, layout)
'
' INPUTS
'   LoansData
'     0-based Byte array holding loans.csv
'
'   LoansLength
'     Number of bytes of LoansData to read
'
'   PanelData
'     0-based Byte array holding loan_panel.csv
'
'   PanelLength
'     Number of bytes of PanelData to read
'
'   RatesData
'     0-based Byte array holding market_rates.csv
'
'   RatesLength
'     Number of bytes of RatesData to read
'
'   WindowStart
'     Month end YYYY-MM-DD, not after WindowEnd
'
'   WindowEnd
'     Month end YYYY-MM-DD
'
'   Allowlist
'     Comma-separated ISO 4217 currency codes
'
'   ControlLines
'     Empty without a Controls_Totals table, else a 1-based array of its
'     lines, header first, fields joined with commas
'
' RETURNS
'   The number of errors; 0 when the dataset is prepared
'
' BEHAVIOR
'   Drops any prepared dataset, validates the import, and without error
'   prepares its dataset for PREPAY_StagedResult and PREPAY_CommitImport.
'   The findings are read with PREPAY_ImportResult
'
' ERROR POLICY
'   Raises vbObjectError + 1002 for an argument of the wrong form, before
'   any validation; no dataset is then prepared
'
' DEPENDENCIES
'   ValidateAndStage
'
' NOTES
'   Added to the facade register by #42 on 2026-12-05
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "PREPAY_Dataset.PREPAY_ValidateImport"

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Validate and prepare the dataset
        PREPAY_ValidateImport = ValidateAndStage(LoansData, LoansLength, PanelData, PanelLength, RatesData, _
            RatesLength, WindowStart, WindowEnd, Allowlist, ControlLines)

End Function

Public Sub PREPAY_CommitImport(ByVal RunId As String)

'
'------------------------------------------------------------------------------
'                         ACCEPT THE VALIDATED IMPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Makes the dataset prepared by PREPAY_ValidateImport the accepted dataset
'   under RunId
'
' WHY THIS EXISTS
'   The second step of a checked import: commit only after every output has
'   been checked
'
' INPUTS
'   RunId
'     Run ID recorded with the accepted dataset; not empty
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Replaces the accepted dataset with the prepared one and drops the
'   prepared one, so a second call raises
'
' ERROR POLICY
'   Raises vbObjectError + 1002 for an empty RunId and vbObjectError + 1003
'   when no validated import is prepared; the accepted dataset is then
'   unchanged
'
' DEPENDENCIES
'   CORE_DatasetCommit
'
' NOTES
'   Added to the facade register by #42 on 2026-12-05
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "PREPAY_Dataset.PREPAY_CommitImport"

    Dim ErrorNumber         As Long         'Captured error number
    Dim ErrorSource         As String       'Captured error source
    Dim ErrorDescription    As String       'Captured error description

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Translate the core error of a missing prepared dataset
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Reject an empty run ID
        If Len(RunId) = 0 Then Fail "RunId must not be empty"

'------------------------------------------------------------------------------
' COMMIT
'------------------------------------------------------------------------------
    'Accept the prepared dataset
        CORE_DatasetCommit RunId

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error source and description
        ErrorSource = Err.Source
        ErrorDescription = Err.Description
    'Restore normal error handling
        On Error GoTo 0
    'Report a missing prepared dataset with the facade error
        If ErrorNumber = vbObjectError + ERR_CORE_NOT_STAGED Then
            Err.Raise vbObjectError + ERR_NOT_PREPARED, ERR_SOURCE, _
                "No validated import to commit"
        End If
    'Pass any other error on unchanged
        Err.Raise ErrorNumber, ErrorSource, ErrorDescription

End Sub

'
'------------------------------------------------------------------------------
'
'                                    RESULTS
'
'------------------------------------------------------------------------------
'

Public Function PREPAY_ImportResult(ByVal Kind As String) As Variant

'
'------------------------------------------------------------------------------
'                      RETURN A RESULT OF THE LAST IMPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the findings and results of the last import, accepted or not
'
' WHY THIS EXISTS
'   Adapters report findings and check outputs without the core modules
'
' INPUTS
'   Kind
'     errors, warnings, gaps, missing, differences, counts, loan_months,
'     outcomes, totals or comparisons, as listed in CORE_Import
'
' RETURNS
'   A 1-based (n x k) array, or Empty when there is none
'
' BEHAVIOR
'   Checks the kind and reads the core result
'
' ERROR POLICY
'   Raises vbObjectError + 1002 for another Kind
'
' DEPENDENCIES
'   CORE_ImportResult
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
    'Return a known kind; reject any other
        Select Case Kind
            Case "errors", "warnings", "gaps", "missing", "differences", "counts", "loan_months", "outcomes", _
                 "totals", "comparisons"
                PREPAY_ImportResult = CORE_ImportResult(Kind)
            Case Else
                Fail "Unknown import result: " & Kind
        End Select

End Function

Public Function PREPAY_DatasetRunId() As String

'
'------------------------------------------------------------------------------
'                  RETURN THE RUN ID OF THE ACCEPTED DATASET
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the run ID of the accepted dataset
'
' WHY THIS EXISTS
'   Adapters tell whether, and which, dataset is accepted
'
' INPUTS
'   None
'
' RETURNS
'   The run ID; "" when no import has been accepted in this Excel session
'
' BEHAVIOR
'   Reads the core state
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   CORE_DatasetRunId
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
    'Return the run ID of the accepted dataset
        PREPAY_DatasetRunId = CORE_DatasetRunId()

End Function

Public Function PREPAY_DatasetResult(ByVal Kind As String) As Variant

'
'------------------------------------------------------------------------------
'                   RETURN A RESULT OF THE ACCEPTED DATASET
'------------------------------------------------------------------------------
' PURPOSE
'   Returns one result of the accepted dataset
'
' WHY THIS EXISTS
'   Adapters write the accepted dataset without the core modules
'
' INPUTS
'   Kind
'     counts, outcomes, loan_outcomes, totals, comparisons, warnings, gaps
'     or loan_months, as listed in CORE_Dataset
'
' RETURNS
'   A 1-based (n x k) array, or Empty when no import has been accepted or
'   the result has no rows
'
' BEHAVIOR
'   Checks the kind and reads the core result
'
' ERROR POLICY
'   Raises vbObjectError + 1002 for another Kind
'
' DEPENDENCIES
'   CORE_DatasetResult, IsDatasetKind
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
    'Return a known kind; reject any other
        If Not IsDatasetKind(Kind) Then Fail "Unknown dataset result: " & Kind
        PREPAY_DatasetResult = CORE_DatasetResult(Kind)

End Function

Public Function PREPAY_StagedResult(ByVal Kind As String) As Variant

'
'------------------------------------------------------------------------------
'                   RETURN A RESULT OF THE VALIDATED IMPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns one result of the dataset prepared by PREPAY_ValidateImport
'
' WHY THIS EXISTS
'   An adapter checks what a commit would write, for example the number of
'   rows of each table, before committing
'
' INPUTS
'   Kind
'     A kind of PREPAY_DatasetResult
'
' RETURNS
'   A 1-based (n x k) array, or Empty when nothing is prepared or the
'   result has no rows
'
' BEHAVIOR
'   Checks the kind and reads the prepared result
'
' ERROR POLICY
'   Raises vbObjectError + 1002 for another Kind
'
' DEPENDENCIES
'   CORE_DatasetStagedResult, IsDatasetKind
'
' NOTES
'   Added to the facade register by #42 on 2026-12-05
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return a known kind; reject any other
        If Not IsDatasetKind(Kind) Then Fail "Unknown dataset result: " & Kind
        PREPAY_StagedResult = CORE_DatasetStagedResult(Kind)

End Function

'
'------------------------------------------------------------------------------
'
'                                    HELPERS
'
'------------------------------------------------------------------------------
'

Private Function ValidateAndStage( _
    ByRef LoansData() As Byte, _
    ByVal LoansLength As Long, _
    ByRef PanelData() As Byte, _
    ByVal PanelLength As Long, _
    ByRef RatesData() As Byte, _
    ByVal RatesLength As Long, _
    ByVal WindowStart As String, _
    ByVal WindowEnd As String, _
    ByVal Allowlist As String, _
    ByVal ControlLines As Variant) As Long
'
'------------------------------------------------------------------------------
'                      VALIDATE AN IMPORT AND PREPARE IT
'------------------------------------------------------------------------------
' PURPOSE
'   Checks the arguments, validates the import and, without error,
'   prepares its dataset with the size and SHA-256 of each file
'
' WHY THIS EXISTS
'   PREPAY_Import and PREPAY_ValidateImport share one validation
'
' INPUTS
'   LoansData
'     As PREPAY_ValidateImport
'
'   LoansLength
'     As PREPAY_ValidateImport
'
'   PanelData
'     As PREPAY_ValidateImport
'
'   PanelLength
'     As PREPAY_ValidateImport
'
'   RatesData
'     As PREPAY_ValidateImport
'
'   RatesLength
'     As PREPAY_ValidateImport
'
'   WindowStart
'     As PREPAY_ValidateImport
'
'   WindowEnd
'     As PREPAY_ValidateImport
'
'   Allowlist
'     As PREPAY_ValidateImport
'
'   ControlLines
'     As PREPAY_ValidateImport
'
' RETURNS
'   The number of errors
'
' BEHAVIOR
'   Drops the prepared dataset first, so that an argument error leaves no
'   dataset to commit, then checks every argument before any data is read
'
' ERROR POLICY
'   Raises vbObjectError + 1002 for an argument of the wrong form
'
' DEPENDENCIES
'   CORE_ReadImport, CORE_DatasetDiscard, CORE_DatasetStage, CORE_Sha256Hex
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
    Const PROC_NAME         As String = "PREPAY_Dataset.ValidateAndStage"

    Dim Start               As Date         'First month end of the window
    Dim Finish              As Date         'Last month end of the window
    Dim Codes               As Variant      'Allowed currency codes
    Dim Errors              As Long         'Number of errors of the import

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Drop the dataset prepared by an earlier validation
        CORE_DatasetDiscard

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Check the three byte arrays
        CheckBytes LoansData, LoansLength, "LoansData"
        CheckBytes PanelData, PanelLength, "PanelData"
        CheckBytes RatesData, RatesLength, "RatesData"
    'Check the data window
        Start = MonthEndArgument(WindowStart, "WindowStart")
        Finish = MonthEndArgument(WindowEnd, "WindowEnd")
        If Finish < Start Then Fail "WindowEnd must not be before WindowStart"
    'Check the allowlist and the control lines
        Codes = Currencies(Allowlist)
        If Not IsEmpty(ControlLines) Then CheckLines ControlLines

'------------------------------------------------------------------------------
' VALIDATE IMPORT
'------------------------------------------------------------------------------
    'Validate the three files, with the control lines when there are any
        If IsEmpty(ControlLines) Then
            Errors = CORE_ReadImport(LoansData, LoansLength, PanelData, PanelLength, RatesData, RatesLength, _
                Start, Finish, Codes)
        Else
            Errors = CORE_ReadImport(LoansData, LoansLength, PanelData, PanelLength, RatesData, RatesLength, _
                Start, Finish, Codes, ControlLines)
        End If

'------------------------------------------------------------------------------
' PREPARE DATASET
'------------------------------------------------------------------------------
    'Prepare the dataset of an import without error
        If Errors = 0 Then
            CORE_DatasetStage Array(LoansLength, PanelLength, RatesLength), _
                Array(CORE_Sha256Hex(LoansData, LoansLength), CORE_Sha256Hex(PanelData, PanelLength), _
                CORE_Sha256Hex(RatesData, RatesLength))
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the number of errors
        ValidateAndStage = Errors

End Function

Private Function IsDatasetKind(ByVal Kind As String) As Boolean

'
'------------------------------------------------------------------------------
'                           RECOGNIZE A DATASET KIND
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True for a kind of PREPAY_DatasetResult and PREPAY_StagedResult
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Accept the listed kinds only
        Select Case Kind
            Case "counts", "outcomes", "loan_outcomes", "totals", "comparisons", "warnings", "gaps", "loan_months"
                IsDatasetKind = True
            Case Else
                IsDatasetKind = False
        End Select

End Function

Private Sub CheckBytes(ByRef Data() As Byte, ByVal Length As Long, ByVal Name As String)

'
'------------------------------------------------------------------------------
'                            CHECK A BYTE ARGUMENT
'------------------------------------------------------------------------------
' PURPOSE
'   Requires a 0-based Byte array holding at least Length bytes
'
' ERROR POLICY
'   Raises vbObjectError + 1002 otherwise
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Lower               As Long         'Lower bound of Data
    Dim Upper               As Long         'Upper bound of Data

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Read the bounds; an unallocated array has none
        On Error GoTo Unallocated
        Lower = LBound(Data)
        Upper = UBound(Data)
        On Error GoTo 0
    'Require a 0-based array long enough for Length
        If Lower <> 0 Or Length < 0 Or Length > Upper + 1 Then
            Fail Name & " must be a 0-based Byte array of at least " & CStr(Length) & " bytes"
        End If
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Unallocated:
    'Report an unallocated array
        Fail Name & " must be an allocated Byte array"

End Sub

Private Function MonthEndArgument(ByVal Text As String, ByVal Name As String) As Date

'
'------------------------------------------------------------------------------
'                          PARSE A MONTH-END ARGUMENT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the date of a month end written YYYY-MM-DD
'
' ERROR POLICY
'   Raises vbObjectError + 1002 for another form or a day that is not the
'   last of its month
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Parsed              As Date         'Parsed date

'------------------------------------------------------------------------------
' PARSE
'------------------------------------------------------------------------------
    'Require an ISO date that is a month end
        If Not CORE_ParseDate(Text, Parsed) Then Fail Name & " must be a date YYYY-MM-DD: " & Text
        If Not CORE_IsMonthEnd(Parsed) Then Fail Name & " must be a month end: " & Text
        MonthEndArgument = Parsed

End Function

Private Function Currencies(ByVal Allowlist As String) As Variant

'
'------------------------------------------------------------------------------
'                             SPLIT THE ALLOWLIST
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the comma-separated codes as a 0-based array; spaces around a
'   code are ignored
'
' ERROR POLICY
'   Raises vbObjectError + 1002 for an empty list or a code that is not ISO
'   4217
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Parts               As Variant      'Codes of the list
    Dim PartIndex           As Long         'Position of a code

'------------------------------------------------------------------------------
' SPLIT
'------------------------------------------------------------------------------
    'Require at least one code
        Parts = Split(Allowlist, ",")
        If UBound(Parts) < 0 Then Fail "Allowlist must name at least one currency"
    'Trim each code and require ISO 4217
        For PartIndex = 0 To UBound(Parts)
            Parts(PartIndex) = Trim$(Parts(PartIndex))
            If Not CORE_IsCurrency(CStr(Parts(PartIndex))) Then
                Fail "Allowlist must hold ISO 4217 codes: " & Allowlist
            End If
        Next PartIndex
        Currencies = Parts

End Function

Private Sub CheckLines(ByVal Lines As Variant)

'
'------------------------------------------------------------------------------
'                           CHECK THE CONTROL LINES
'------------------------------------------------------------------------------
' PURPOSE
'   Requires an array of text lines
'
' ERROR POLICY
'   Raises vbObjectError + 1002 otherwise
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LineIndex           As Long         'Position of a line

'------------------------------------------------------------------------------
' VALIDATE
'------------------------------------------------------------------------------
    'Require an array
        If Not IsArray(Lines) Then Fail "ControlLines must be Empty or an array of lines"
    'Require text in every element
        For LineIndex = LBound(Lines) To UBound(Lines)
            If VarType(Lines(LineIndex)) <> vbString Then Fail "ControlLines must hold text lines"
        Next LineIndex

End Sub

Private Sub Fail(ByVal Message As String)

'
'------------------------------------------------------------------------------
'                           RAISE AN ARGUMENT ERROR
'------------------------------------------------------------------------------
' PURPOSE
'   Raises vbObjectError + 1002 with the register's source and Message
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RAISE
'------------------------------------------------------------------------------
    'Raise the facade argument error
        Err.Raise vbObjectError + ERR_ARGUMENT, ERR_SOURCE, Message

End Sub
