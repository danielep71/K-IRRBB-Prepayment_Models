Attribute VB_Name = "WB_ImportAdapter"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: WB_ImportAdapter
'------------------------------------------------------------------------------
' PURPOSE
'   Workbook adapter of the import (docs/WORKBOOK_CONTRACT.md, operation
'   WB_Import): reads the run settings and Controls_Totals, calls the
'   PREPAY_Dataset facade and writes the Import, Findings, Reconciliation and
'   Log areas and the statuses
'
' WHY THIS EXISTS
'   W6 names WB_Import as the entry point of the import; the facade knows
'   nothing of worksheets, so this module owns every cell it reads or writes
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Entry points:
'     - WB_Import asks for the three files, reads them read-only and
'       imports them; shows the outcome in a message box
'     - WB_ImportBytes imports from bytes already read, with the file names
'       to record. Used by WB_Import and by the tests, so that no test reads
'       a file (W10). Returns the number of errors, or -1 when the operation
'       failed before or outside the validation (a name, a setting, the
'       capacity of a sheet or a VBA error)
'     - WB_ImportPreflight checks the workbook setup that WB_Import needs
'       before it shows a dialog or reads a file
'   Outcomes:
'     - ACCEPTED: Import, Findings, Reconciliation and Run_Status CURRENT
'     - REJECTED: Findings CURRENT; Import, Reconciliation and the accepted
'       dataset unchanged; Run_Status FAILED
'     - FAILED: Run_Status and Findings_Status FAILED; the accepted dataset
'       unchanged unless it was already committed by this run, in which
'       case Import and Reconciliation are FAILED. Findings is cleared,
'       except when a table would not fit on its sheet: that is found
'       before the dataset is committed and before any table is written,
'       so every table keeps its rows
'   Every outcome marks every result sheet STALE and appends one Log row,
'   after Calculation, EnableEvents, ScreenUpdating and DisplayAlerts are
'   restored; a failed Log write is reported apart. A missing or misplaced
'   name stops the operation before anything is written, so it is reported
'   by WB_Import only. A cancelled file selection changes and logs nothing
'
' ERROR POLICY
'   No VBA error leaves WB_Import or WB_ImportBytes: each is reported as
'   the FAILED outcome, or by WB_Import in a message box
'
' DEPENDENCIES
'   PREPAY_Dataset; the defined names of the workbook contract
'
' NOTES
'   File access (W10): only WB_Import reads files, the three files the user
'   selects, read-only and whole, after WB_ImportPreflight has passed. No
'   directory path is kept; the lineage records file names.
'   Values: settings and control-total cells are read as text in the file
'   format (W11); every value written is text, so nothing depends on the
'   host locale or loses decimals.
'   Capacity: every table is checked against the rows below its header
'   before the dataset is committed (workbook contract, layout); a table is
'   never truncated
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const OPERATION         As String = "IMPORT"            'Operation name of the Log
    Private Const MAX_FINDING_ROWS  As Long = 100000                'Findings_Rows limit (W4)
    Private Const XL_MANUAL         As Long = -4135                 'xlCalculationManual
    Private Const SOURCE            As String = "WB_ImportAdapter"  'Error source

    'Error numbers
    Private Const ERR_SETUP         As Long = 1401                  'Workbook setup or file error
    Private Const ERR_CAPACITY      As Long = 1402                  'A table does not fit its sheet

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    Private mFailure                As String       'Error that made the last WB_ImportBytes fail
    Private mLogError               As String       'Error that stopped its Log row, if any
    Private mRowLimit               As Long         'Last usable row set by a test; 0 for the sheet's


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Sub WB_Import()

'
'------------------------------------------------------------------------------
'                   IMPORT THREE FILES SELECTED BY THE USER
'------------------------------------------------------------------------------
' PURPOSE
'   Asks for loans.csv, loan_panel.csv and market_rates.csv, reads them
'   read-only and imports them
'
' WHY THIS EXISTS
'   The W6 entry point of the import, run from the workbook
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Checks the workbook setup with WB_ImportPreflight before any dialog or
'   file read, asks for the three files, reads them whole, imports them
'   with WB_ImportBytes and shows the outcome
'
' ERROR POLICY
'   A setup failure, a cancelled selection or an unreadable file is shown
'   in a message box and changes nothing; WB_ImportBytes reports its own
'   failures
'
' DEPENDENCIES
'   WB_ImportPreflight, ReadFile, WB_ImportBytes, Application.GetOpenFilename
'
' NOTES
'   Reads files only after WB_ImportPreflight has passed (W10; workbook
'   contract, defined names)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "WB_ImportAdapter.WB_Import"

    Dim Roles               As Variant      'File roles, in import order
    Dim Paths(0 To 2)       As String       'Selected paths, by role
    Dim Picked              As Variant      'Result of the file dialog
    Dim RoleIndex           As Long         'Position of a role
    Dim Errors              As Long         'Result of WB_ImportBytes
    Dim Setup               As String       'Setup failure, "" when none
    Dim LoansData()         As Byte         'Bytes of loans.csv
    Dim LoansLength         As Long         'Length of loans.csv
    Dim PanelData()         As Byte         'Bytes of loan_panel.csv
    Dim PanelLength         As Long         'Length of loan_panel.csv
    Dim RatesData()         As Byte         'Bytes of market_rates.csv
    Dim RatesLength         As Long         'Length of market_rates.csv

'------------------------------------------------------------------------------
' CHECK SETUP
'------------------------------------------------------------------------------
    'Stop before any dialog or file read when the workbook is not set up
        Setup = WB_ImportPreflight()
        If Len(Setup) > 0 Then
            MsgBox Setup & " No file was read and nothing was changed.", vbExclamation, SOURCE
            Exit Sub
        End If

'------------------------------------------------------------------------------
' SELECT FILES
'------------------------------------------------------------------------------
    'Ask for each file; a cancelled dialog ends the operation
        Roles = Array("loans.csv", "loan_panel.csv", "market_rates.csv")
        For RoleIndex = 0 To 2
            Picked = Application.GetOpenFilename("CSV files (*.csv),*.csv", , "Select " & Roles(RoleIndex))
            If VarType(Picked) = vbBoolean Then
                MsgBox "Import cancelled; nothing was changed.", vbInformation, SOURCE
                Exit Sub
            End If
            Paths(RoleIndex) = CStr(Picked)
        Next RoleIndex

'------------------------------------------------------------------------------
' READ FILES
'------------------------------------------------------------------------------
    'Read the three files whole; any failure changes nothing
        On Error GoTo Unreadable
        ReadFile Paths(0), LoansData, LoansLength
        ReadFile Paths(1), PanelData, PanelLength
        ReadFile Paths(2), RatesData, RatesLength
        On Error GoTo 0

'------------------------------------------------------------------------------
' IMPORT
'------------------------------------------------------------------------------
    'Import the bytes with the selected file names
        Errors = WB_ImportBytes(LoansData, LoansLength, PanelData, PanelLength, RatesData, RatesLength, _
            Array(BaseName(Paths(0)), BaseName(Paths(1)), BaseName(Paths(2))))
    'Show the outcome
        Select Case Errors
            Case 0
                MsgBox "Import accepted: " & NamedText("Run_ID") & ". Warnings are on Findings.", _
                    vbInformation, SOURCE
            Case Is > 0
                MsgBox "Import rejected with " & Errors & " errors; see Findings. " & _
                    "The accepted dataset is unchanged.", vbExclamation, SOURCE
            Case Else
                MsgBox "Import failed: " & mFailure, vbCritical, SOURCE
        End Select
    'Report a Log row that could not be written
        If Len(mLogError) > 0 Then MsgBox "The Log row could not be written: " & mLogError, vbExclamation, SOURCE

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Unreadable:
    'Report the file that could not be read
        MsgBox "A selected file could not be read: " & Err.Description & ". Nothing was changed.", _
            vbCritical, SOURCE

End Sub

Public Function WB_ImportPreflight() As String

'
'------------------------------------------------------------------------------
'                     CHECK THE WORKBOOK BEFORE AN IMPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Checks every name the import uses and the timeliness attestation,
'   without reading a file or writing a cell
'
' WHY THIS EXISTS
'   The workbook contract requires every used name to be checked before
'   anything is read; WB_Import calls this before its first file dialog
'
' INPUTS
'   None
'
' RETURNS
'   "" when an import may start, else the reason it may not, as a sentence
'
' BEHAVIOR
'   Checks the names first, then that timely_reporting_attested is Y
'
' ERROR POLICY
'   Never raises: every failure is returned as text
'
' DEPENDENCIES
'   CheckNames, Attested
'
' NOTES
'   Public for the tests of the test build; not in the facade register
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "WB_ImportAdapter.WB_ImportPreflight"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Turn a failed name check into the returned reason
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' CHECK SETUP
'------------------------------------------------------------------------------
    'Check every name the import uses
        CheckNames
    'Require the timeliness attestation
        If Not Attested() Then
            WB_ImportPreflight = "Set timely_reporting_attested to Y on Settings before an import."
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Return the failed check as a sentence
        WB_ImportPreflight = "The workbook is not set up for an import: " & Err.Description & "."

End Function

Public Sub WB_ImportSetRowLimit(ByVal LastRow As Long)

'
'------------------------------------------------------------------------------
'                   SET THE LAST ROW FOR THE CAPACITY CHECK
'------------------------------------------------------------------------------
' PURPOSE
'   Sets the last usable worksheet row of the capacity check
'
' WHY THIS EXISTS
'   A test proves the capacity boundary without writing near the last row
'   of a sheet, which would enlarge its used range for the rest of the run
'
' INPUTS
'   LastRow
'     Last usable row; 0 restores the row count of the sheet
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Stores LastRow; a value above the row count of a sheet has no effect
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   Used only by the tests of the test build; a production workbook never
'   calls it, so the limit is the row count of the sheet
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' STORE LIMIT
'------------------------------------------------------------------------------
    'Keep the limit for RowLimit
        mRowLimit = LastRow

End Sub

Public Function WB_ImportBytes( _
    ByRef LoansData() As Byte, _
    ByVal LoansLength As Long, _
    ByRef PanelData() As Byte, _
    ByVal PanelLength As Long, _
    ByRef RatesData() As Byte, _
    ByVal RatesLength As Long, _
    ByVal FileNames As Variant) As Long
'
'------------------------------------------------------------------------------
'                        IMPORT FROM BYTES ALREADY READ
'------------------------------------------------------------------------------
' PURPOSE
'   Imports the three files from their bytes and writes every area of the
'   outcome
'
' WHY THIS EXISTS
'   WB_Import and the tests share one import path, and no test reads a file
'   (W10)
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
'   FileNames
'     0-based array of the selected file names, without directory, for
'     loans.csv, loan_panel.csv and market_rates.csv
'
' RETURNS
'   The number of errors, or -1 when the operation failed
'
' BEHAVIOR
'   In order:
'     - checks the names, then reads the settings and the control totals
'     - validates the import and prepares its dataset without committing
'     - builds every table the outcome writes and checks that each fits
'       below its header
'     - commits the dataset when there is no error, then writes Findings,
'       and for an accepted import Import and Reconciliation
'     - sets the statuses, restores the Excel settings and logs the run
'
' ERROR POLICY
'   A VBA error is recorded as the FAILED outcome and returns -1; the
'   message is kept for WB_Import
'
' DEPENDENCIES
'   PREPAY_ValidateImport, PREPAY_CommitImport, PREPAY_StagedResult,
'   BuildFindings, DatasetTables, CheckTable, WriteTable, RecordFailure
'
' NOTES
'   A failure at the names stage writes nothing, not even a Log row; a
'   failure at the capacity stage writes no table
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "WB_ImportAdapter.WB_ImportBytes"

    Dim State               As Variant      'Saved Excel settings
    Dim Started             As Date         'Start of the operation
    Dim RunId               As String       'Run ID of the operation
    Dim Errors              As Long         'Number of errors, -1 when failed
    Dim Outcome             As String       'ACCEPTED, REJECTED or FAILED
    Dim FirstError          As String       'First error, for the Log
    Dim Restored            As Boolean      'True when the settings came back
    Dim Stage               As String       'Stage running, for the error text
    Dim Settings            As Collection   'Run settings by code
    Dim Controls            As Variant      'Controls_Totals lines
    Dim Found               As Variant      'Findings_Rows table or Empty
    Dim Summary             As Variant      'Findings_Summary table or Empty
    Dim Tables              As Variant      'Dataset tables: name, data pairs
    Dim TableIndex          As Long         'Position of a name in Tables

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Start the run and quiet Excel
        Started = Now
        mFailure = vbNullString
        mLogError = vbNullString
        State = SaveState()
        Errors = -1
        On Error GoTo Failed
        QuietState

'------------------------------------------------------------------------------
' READ SETUP
'------------------------------------------------------------------------------
    'Check every name before anything else
        Stage = "names"
        CheckNames
        RunId = NewRunId(Started)
    'Read the run settings and require the attestation
        Stage = "settings"
        Set Settings = ReadSettings()
        If Settings.Item("timely_reporting_attested") <> "Y" Then
            Err.Raise vbObjectError + ERR_SETUP, SOURCE, _
                "timely_reporting_attested must be Y"
        End If
        Controls = ControlLines()

'------------------------------------------------------------------------------
' VALIDATE IMPORT
'------------------------------------------------------------------------------
    'Validate and prepare the dataset without committing it
        Stage = "import"
        Errors = PREPAY_ValidateImport(LoansData, LoansLength, PanelData, PanelLength, RatesData, RatesLength, _
            Settings.Item("data_window_start"), Settings.Item("data_window_end"), _
            Settings.Item("currency_allowlist"), Controls)

'------------------------------------------------------------------------------
' BUILD AND CHECK TABLES
'------------------------------------------------------------------------------
    'Build every table the outcome writes
        Stage = "findings"
        BuildFindings Found, Summary
        If Errors = 0 Then
            Stage = "dataset"
            Tables = DatasetTables(RunId, Started, FileNames, Settings, UBound(Controls) - 1)
        End If
    'Check that each table fits below its header before anything changes
        Stage = "capacity"
        CheckTable "Findings_Rows", Found
        CheckTable "Findings_Summary", Summary
        If Errors = 0 Then
            For TableIndex = 0 To UBound(Tables) Step 2
                CheckTable CStr(Tables(TableIndex)), Tables(TableIndex + 1)
            Next TableIndex
        End If

'------------------------------------------------------------------------------
' COMMIT AND WRITE
'------------------------------------------------------------------------------
    'Accept the dataset of an import without error
        If Errors = 0 Then
            Stage = "commit"
            PREPAY_CommitImport RunId
        End If
    'Write the findings
        Stage = "findings"
        WriteTable "Findings_Rows", Found
        WriteTable "Findings_Summary", Summary
    'Write Import and Reconciliation, or keep the first error
        If Errors = 0 Then
            Stage = "dataset"
            For TableIndex = 0 To UBound(Tables) Step 2
                WriteTable CStr(Tables(TableIndex)), Tables(TableIndex + 1)
            Next TableIndex
            SetStatus "Import", "CURRENT", RunId, Started
            SetStatus "Reconciliation", "CURRENT", RunId, Started
            Outcome = "ACCEPTED"
        Else
            Outcome = "REJECTED"
            FirstError = FirstFinding()
        End If

'------------------------------------------------------------------------------
' SET STATUSES
'------------------------------------------------------------------------------
    'Mark Findings current, every result stale and the run
        SetStatus "Findings", "CURRENT", RunId, Started
        MarkResultsStale RunId, Started
        SetRun IIf(Errors = 0, "CURRENT", "FAILED"), RunId, Started

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
Finish:
    'Restore Excel and log the run, except after a names failure
        Restored = RestoreState(State)
        If Stage <> "names" Then mLogError = AppendLog(RunId, Started, Outcome, Restored, FirstError)
    'Return the number of errors
        WB_ImportBytes = Errors
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Failed:
    'Keep the error for the Log and for WB_Import
        FirstError = "VBA error " & Err.Number & " in " & Stage & ": " & Err.Description
        mFailure = FirstError
        Errors = -1
        Outcome = "FAILED"
    'Record the failure; a capacity failure leaves every table as it was
        If Stage <> "names" Then RecordFailure RunId, Started, Stage <> "capacity"
        Resume Finish

End Function

'
'------------------------------------------------------------------------------
'
'                                    INPUTS
'
'------------------------------------------------------------------------------
'

Private Function ControlLines() As Variant
    'The Controls_Totals table as lines, header first: every row from the
    'header down to the last row with a value, its cells joined with commas.
    'A cell holding a number or date instead of text becomes "?", which no
    'rule accepts, so its row is invalid (W11).
    Dim Header As Range, Width As Long, Last As Long, Lines() As String, I As Long, J As Long, Line As String
    Set Header = NamedRange("Controls_Totals")
    Width = HeaderWidth(Header)
    Last = LastRow(Header, Width)
    ReDim Lines(1 To Last - Header.Row + 1)
    For I = 0 To Last - Header.Row
        Line = ""
        For J = 0 To Width - 1
            If J > 0 Then Line = Line & ","
            Line = Line & CellText(Header.Offset(I, J), True)
        Next J
        Lines(I + 1) = Line
    Next I
    ControlLines = Lines
End Function

Private Function ReadSettings() As Collection
    'The run settings the import uses or records, keyed by code, as typed; a
    'number or date value stops the operation (W11).
    Dim Code As Variant, Cell As Range, Out As Collection
    Set Out = New Collection
    For Each Code In SettingCodes()
        Set Cell = NamedRange("cfg_" & Code)
        If Not IsEmpty(Cell.Value) And VarType(Cell.Value) <> vbString Then
            Err.Raise vbObjectError + ERR_SETUP, SOURCE, Code & " must be text in the file format (W11)"
        End If
        Out.Add CellText(Cell, False), CStr(Code)
    Next Code
    Set ReadSettings = Out
End Function

Private Function SettingCodes() As Variant
    SettingCodes = Array("data_window_start", "data_window_end", "segment_list", "currency_allowlist", _
                         "refi_curve_series", "timely_reporting_attested")
End Function

Private Function CellText(ByVal Cell As Range, ByVal MarkNonText As Boolean) As String
    Dim V As Variant
    V = Cell.Value
    If IsEmpty(V) Then
        CellText = ""
    ElseIf VarType(V) = vbString Then
        CellText = V
    ElseIf MarkNonText Then
        CellText = "?"
    Else
        CellText = CStr(V)
    End If
End Function

Private Function Attested() As Boolean
    On Error Resume Next
    Attested = (CellText(NamedRange("cfg_timely_reporting_attested"), True) = "Y")
End Function

Private Sub ReadFile(ByVal Path As String, ByRef Data() As Byte, ByRef Length As Long)
    'The whole file, opened read-only and shared; closed on every path.
    Dim F As Integer, Message As String
    F = FreeFile
    Open Path For Binary Access Read Shared As #F
    On Error GoTo Closing
    Length = LOF(F)
    If Length = 0 Then
        ReDim Data(0 To 0)
    Else
        ReDim Data(0 To Length - 1)
        Get #F, , Data
    End If
    Close #F
    Exit Sub
Closing:
    Message = Err.Description
    Close #F
    Err.Raise vbObjectError + ERR_SETUP, SOURCE, Message
End Sub

Private Function BaseName(ByVal Path As String) As String
    'The name without directory, for any of the separators \ / :.
    Dim I As Long
    For I = Len(Path) To 1 Step -1
        If InStr(1, "\/:", Mid$(Path, I, 1), vbBinaryCompare) > 0 Then Exit For
    Next I
    BaseName = Mid$(Path, I + 1)
End Function

'
'------------------------------------------------------------------------------
'
'                                   OUTPUTS
'
'------------------------------------------------------------------------------
'

Private Sub BuildFindings(ByRef Found As Variant, ByRef Summary As Variant)

'
'------------------------------------------------------------------------------
'                          BUILD THE FINDINGS TABLES
'------------------------------------------------------------------------------
' PURPOSE
'   Builds Findings_Rows and Findings_Summary from the last validation,
'   without writing them
'
' WHY THIS EXISTS
'   Both tables are checked against their sheet before anything is written
'
' INPUTS
'   Found
'     Receives Findings_Rows: errors, then warnings, in the contract order,
'     at most MAX_FINDING_ROWS rows of code, file, line, key and message;
'     Empty when there is no finding
'
'   Summary
'     Receives Findings_Summary: code, severity and count of every code
'     found, in code order; Empty when there is no finding
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   E12, W01 and E17 carry their keys; E17 adds what differs. Every finding
'   is counted, also those beyond MAX_FINDING_ROWS
'
' ERROR POLICY
'   None of its own; a facade error propagates
'
' DEPENDENCIES
'   PREPAY_ImportResult, AddFinding, SummaryRows, CodeMessage, RowCount
'
' NOTES
'   Was WriteFindings, which also wrote the two tables
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "WB_ImportAdapter.BuildFindings"

    Dim Errors              As Variant      'Errors of the last validation
    Dim Warnings            As Variant      'Warnings of the last validation
    Dim Gaps                As Variant      'Keys of the W01 findings
    Dim Missing             As Variant      'Keys of the E12 findings
    Dim Differences         As Variant      'Keys and measures of the E17 findings
    Dim FindingCount        As Long         'Errors and warnings
    Dim Rows()              As Variant      'Findings_Rows being built
    Dim RowsWritten         As Long         'Rows filled in Rows
    Dim FindingIndex        As Long         'Row of Errors or Warnings
    Dim GapIndex            As Long         'Next W01 key
    Dim MissingIndex        As Long         'Next E12 key
    Dim DifferenceIndex     As Long         'Next E17 key
    Dim Code                As String       'Code of a finding
    Dim Key                 As String       'Key of a finding
    Dim Message             As String       'Message of a finding
    Dim Counts              As Collection   'Findings by code

'------------------------------------------------------------------------------
' READ FINDINGS
'------------------------------------------------------------------------------
    'Read the findings of the last validation
        Errors = PREPAY_ImportResult("errors")
        Warnings = PREPAY_ImportResult("warnings")
        Gaps = PREPAY_ImportResult("gaps")
        Missing = PREPAY_ImportResult("missing")
        Differences = PREPAY_ImportResult("differences")
    'Size the rows for every finding, up to the limit
        FindingCount = RowCount(Errors) + RowCount(Warnings)
        Set Counts = New Collection
        If FindingCount > 0 Then ReDim Rows(1 To MinOf(FindingCount, MAX_FINDING_ROWS), 1 To 5)

'------------------------------------------------------------------------------
' BUILD ROWS
'------------------------------------------------------------------------------
    'Add the errors with the keys of E12 and E17
        For FindingIndex = 1 To RowCount(Errors)
            Code = Errors(FindingIndex, 3)
            Key = vbNullString
            Message = CodeMessage(Code)
            If Code = "E12" Then
                MissingIndex = MissingIndex + 1
                Key = Missing(MissingIndex, 1)
            ElseIf Code = "E17" Then
                DifferenceIndex = DifferenceIndex + 1
                Key = Differences(DifferenceIndex, 2)
                If Len(Differences(DifferenceIndex, 3)) > 0 Then
                    Message = Message & ": " & Differences(DifferenceIndex, 3)
                ElseIf CLng(Differences(DifferenceIndex, 1)) = 1 Then
                    Message = Message & ": the header differs"
                Else
                    Message = Message & ": the row is empty, duplicated or does not parse"
                End If
            End If
            AddFinding Rows, RowsWritten, Counts, Code, CStr(Errors(FindingIndex, 1)), _
                CStr(Errors(FindingIndex, 2)), Key, Message
        Next FindingIndex
    'Add the warnings with the keys of W01
        For FindingIndex = 1 To RowCount(Warnings)
            Code = Warnings(FindingIndex, 3)
            Key = vbNullString
            If Code = "W01" Then
                GapIndex = GapIndex + 1
                Key = Gaps(GapIndex, 1) & "|" & Gaps(GapIndex, 2)
            End If
            AddFinding Rows, RowsWritten, Counts, Code, CStr(Warnings(FindingIndex, 1)), _
                CStr(Warnings(FindingIndex, 2)), Key, CodeMessage(Code)
        Next FindingIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the rows, or Empty without findings
        If FindingCount > 0 Then
            Found = Rows
        Else
            Found = Empty
        End If
    'Return the counts by code
        Summary = SummaryRows(Counts)

End Sub

Private Sub AddFinding(ByRef Found() As Variant, ByRef K As Long, ByVal Counts As Collection, ByVal Code As String, _
                       ByVal File As String, ByVal Line As String, ByVal Key As String, ByVal Message As String)
    Dim Count As Long
    On Error Resume Next
    Count = Counts.Item(Code)
    If Count > 0 Then Counts.Remove Code
    On Error GoTo 0
    Counts.Add Count + 1, Code
    If K >= MAX_FINDING_ROWS Then Exit Sub
    K = K + 1
    Found(K, 1) = Code
    Found(K, 2) = File
    Found(K, 3) = Line
    Found(K, 4) = Key
    Found(K, 5) = Message
End Sub

Private Function SummaryRows(ByVal Counts As Collection) As Variant
    'code, severity, count for every code found, in code order.
    Dim Codes As Variant, Code As Variant, Out() As Variant, N As Long, Count As Long, I As Long
    SummaryRows = Empty
    Codes = Split("E01 E02 E03 E04 E05 E06 E07 E08 E09 E10 E11 E12 E13 E14 E15 E16 E17 " & _
                  "W01 W02 W03 W04 W05 W06", " ")
    If Counts.Count = 0 Then Exit Function
    ReDim Out(1 To Counts.Count, 1 To 3)
    For Each Code In Codes
        Count = 0
        On Error Resume Next
        Count = Counts.Item(CStr(Code))
        On Error GoTo 0
        If Count > 0 Then
            N = N + 1
            Out(N, 1) = Code
            Out(N, 2) = IIf(Left$(Code, 1) = "E", "ERROR", "WARNING")
            Out(N, 3) = CStr(Count)
        End If
    Next Code
    SummaryRows = Out
End Function

Private Function CodeMessage(ByVal Code As String) As String
    'The rule of each code, as worded in the data contract.
    Select Case Code
        Case "E01": CodeMessage = "Header or field count does not match, or a non-ASCII character"
        Case "E02": CodeMessage = "Invalid ISO date, or as_of_date not a month end"
        Case "E03": CodeMessage = "A required field is empty, or a field that must be empty is not"
        Case "E04": CodeMessage = "Value cannot be parsed or is out of range"
        Case "E05": CodeMessage = "Duplicate key"
        Case "E06": CodeMessage = "Unknown code"
        Case "E07": CodeMessage = "Currency not in the run allowlist"
        Case "E08": CodeMessage = "Unknown loan_id or predecessor_id, or market series currency or tenor differs"
        Case "E09": CodeMessage = "Negative balance, scheduled or prepaid principal"
        Case "E10": CodeMessage = "Row dated after the loan's terminal event"
        Case "E11": CodeMessage = "Inconsistent dates"
        Case "E12": CodeMessage = "Missing extract: no panel rows at this month end"
        Case "E13": CodeMessage = "Balance identity broken"
        Case "E14": CodeMessage = "Event inconsistent with its required flows or dates"
        Case "E15": CodeMessage = "Prepayment above exposure"
        Case "E16": CodeMessage = "RENEG successor mismatch"
        Case "E17": CodeMessage = "Control-total mismatch"
        Case "W01": CodeMessage = "Gap: loan missing in a month between its first and last row"
        Case "W02": CodeMessage = "Censored disappearance: loan stops before the window end without a terminal event"
        Case "W03": CodeMessage = "Non-zero other_change"
        Case "W04": CodeMessage = "Row outside the data window; excluded and counted"
        Case "W05": CodeMessage = "Past maturity: positive balance after the month end of maturity_date"
        Case "W06": CodeMessage = "Segment change at RENEG"
        Case Else: CodeMessage = "Unknown finding"
    End Select
End Function

Private Function FirstFinding() As String
    Dim Errors As Variant
    Errors = PREPAY_ImportResult("errors")
    If RowCount(Errors) > 0 Then FirstFinding = Errors(1, 3) & " " & Errors(1, 1) & " line " & Errors(1, 2)
End Function

Private Function DatasetTables( _
    ByVal RunId As String, _
    ByVal Started As Date, _
    ByVal FileNames As Variant, _
    ByVal Settings As Collection, _
    ByVal ControlRows As Long) As Variant
'
'------------------------------------------------------------------------------
'                   BUILD THE TABLES OF THE PREPARED DATASET
'------------------------------------------------------------------------------
' PURPOSE
'   Builds the Import and Reconciliation tables of the dataset prepared by
'   PREPAY_ValidateImport, without writing them
'
' WHY THIS EXISTS
'   Every table is checked against its sheet before the dataset is
'   committed; the tables written are the ones checked
'
' INPUTS
'   RunId
'     Run ID of the operation
'
'   Started
'     Start of the operation
'
'   FileNames
'     0-based array of the selected file names
'
'   Settings
'     Run settings by code
'
'   ControlRows
'     Number of Controls_Totals data rows
'
' RETURNS
'   A 0-based array of pairs: table name, then its data (a 1-based array
'   or Empty), in writing order
'
' BEHAVIOR
'   Reads the prepared results with PREPAY_StagedResult
'
' ERROR POLICY
'   None of its own; a facade error propagates
'
' DEPENDENCIES
'   PREPAY_StagedResult, Lineage
'
' NOTES
'   Was WriteDataset, which read the committed dataset and wrote the tables
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "WB_ImportAdapter.DatasetTables"

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Pair each table with its prepared data
        DatasetTables = Array( _
            "Import_Lineage", Lineage(RunId, Started, FileNames, Settings, ControlRows), _
            "Import_Counts", PREPAY_StagedResult("counts"), _
            "Import_Outcomes", PREPAY_StagedResult("outcomes"), _
            "Reconciliation_Totals", PREPAY_StagedResult("totals"), _
            "Reconciliation_Controls", PREPAY_StagedResult("comparisons"))

End Function

Private Function Lineage( _
    ByVal RunId As String, _
    ByVal Started As Date, _
    ByVal FileNames As Variant, _
    ByVal Settings As Collection, _
    ByVal ControlRows As Long) As Variant
'
'------------------------------------------------------------------------------
'                           BUILD THE IMPORT LINEAGE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the lineage items of the data contract that are not in
'   Import_Counts, as item and value rows
'
' WHY THIS EXISTS
'   The lineage records what produced the accepted dataset
'
' INPUTS
'   RunId
'     Run ID of the operation
'
'   Started
'     Start of the operation
'
'   FileNames
'     0-based array of the selected file names
'
'   Settings
'     Run settings by code
'
'   ControlRows
'     Number of Controls_Totals data rows
'
' RETURNS
'   A 1-based (n x 2) array: 13 fixed items and the settings
'
' BEHAVIOR
'   Counts the warnings by code from the prepared dataset
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   PREPAY_StagedResult, SettingCodes, AddItem, Stamp, NamedText, RowCount
'
' NOTES
'   Reads the prepared dataset, so it is built before the commit
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "WB_ImportAdapter.Lineage"

    Dim Warnings            As Variant      'Warnings of the prepared dataset
    Dim Code                As Variant      'A setting or warning code
    Dim WarningIndex        As Long         'Row of Warnings
    Dim Count               As Long         'Warnings of one code
    Dim Out()               As Variant      'Lineage rows
    Dim ItemCount           As Long         'Rows filled in Out

'------------------------------------------------------------------------------
' BUILD ITEMS
'------------------------------------------------------------------------------
    'Size the rows for the 13 fixed items and the settings
        ReDim Out(1 To 13 + UBound(SettingCodes()) + 1, 1 To 2)
    'Record the run, the build and the file names
        AddItem Out, ItemCount, "run_id", RunId
        AddItem Out, ItemCount, "import_timestamp", Stamp(Started)
        AddItem Out, ItemCount, "commit", NamedText("Build_Commit")
        AddItem Out, ItemCount, "source_loans.csv", CStr(FileNames(0))
        AddItem Out, ItemCount, "source_loan_panel.csv", CStr(FileNames(1))
        AddItem Out, ItemCount, "source_market_rates.csv", CStr(FileNames(2))
    'Record the settings and the control rows
        For Each Code In SettingCodes()
            AddItem Out, ItemCount, CStr(Code), Settings.Item(CStr(Code))
        Next Code
        AddItem Out, ItemCount, "control_total_rows", CStr(ControlRows)
    'Count the warnings by code
        Warnings = PREPAY_StagedResult("warnings")
        For Each Code In Array("W01", "W02", "W03", "W04", "W05", "W06")
            Count = 0
            For WarningIndex = 1 To RowCount(Warnings)
                If Warnings(WarningIndex, 3) = Code Then Count = Count + 1
            Next WarningIndex
            AddItem Out, ItemCount, "warnings_" & Code, CStr(Count)
        Next Code

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the rows
        Lineage = Out

End Function

Private Sub AddItem(ByRef Out() As Variant, ByRef N As Long, ByVal Item As String, ByVal Value As String)
    N = N + 1
    Out(N, 1) = Item
    Out(N, 2) = Value
End Sub

Private Sub WriteTable(ByVal Name As String, ByVal Data As Variant)
    'Replace the rows under the header of table Name with Data, a 1-based
    '(n x width) array or Empty, written as text.
    Dim Header As Range, Width As Long, Last As Long, Body As Range
    Set Header = NamedRange(Name)
    Width = HeaderWidth(Header)
    Last = LastRow(Header, Width)
    If Last > Header.Row Then Header.Offset(1, 0).Resize(Last - Header.Row, Width).ClearContents
    If IsEmpty(Data) Then Exit Sub
    If UBound(Data, 2) <> Width Then
        Err.Raise vbObjectError + ERR_SETUP, SOURCE, Name & " has " & Width & " columns, not " & UBound(Data, 2)
    End If
    Set Body = Header.Offset(1, 0).Resize(UBound(Data, 1), Width)
    Body.NumberFormat = "@"
    Body.Value = Data
End Sub

Private Sub MarkResultsStale(ByVal RunId As String, ByVal Started As Date)
    Dim Sheet As Variant
    For Each Sheet In Array("Calibration", "Backtest", "CashFlows", "EVE", "Gap", "Measures")
        SetStatus CStr(Sheet), "STALE", RunId, Started
    Next Sheet
End Sub

Private Sub SetStatus(ByVal Sheet As String, ByVal State As String, ByVal RunId As String, ByVal Started As Date)
    SetText NamedRange(Sheet & "_Status"), StatusText(State, RunId, Started)
End Sub

Private Sub SetRun(ByVal State As String, ByVal RunId As String, ByVal Started As Date)
    SetText NamedRange("Run_Status"), StatusText(State, RunId, Started)
    SetText NamedRange("Run_ID"), RunId
    SetText NamedRange("Run_Operation"), OPERATION
    SetText NamedRange("Run_Timestamp"), Stamp(Started)
    SetText NamedRange("Run_Commit"), NamedText("Build_Commit")
End Sub

Private Sub RecordFailure(ByVal RunId As String, ByVal Started As Date, ByVal ClearFindings As Boolean)

'
'------------------------------------------------------------------------------
'                            RECORD A FAILED IMPORT
'------------------------------------------------------------------------------
' PURPOSE
'   After a VBA error, marks Findings FAILED, every result STALE and the
'   run FAILED
'
' WHY THIS EXISTS
'   A failed run must never leave an area marked CURRENT that it may have
'   changed
'
' INPUTS
'   RunId
'     Run ID of the operation
'
'   Started
'     Start of the operation
'
'   ClearFindings
'     True to clear Findings_Rows and Findings_Summary; False when no table
'     was written, so every table keeps its rows
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   The Import and Reconciliation areas are marked FAILED only when this
'   run's dataset was committed, since they may no longer match it
'
' ERROR POLICY
'   Best-effort: a second error leaves the remaining steps undone
'
' DEPENDENCIES
'   WriteTable, SetStatus, MarkResultsStale, SetRun, PREPAY_DatasetRunId
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Do as much as possible after an error
        On Error Resume Next

'------------------------------------------------------------------------------
' RECORD FAILURE
'------------------------------------------------------------------------------
    'Clear the findings unless no table may change
        If ClearFindings Then
            WriteTable "Findings_Rows", Empty
            WriteTable "Findings_Summary", Empty
        End If
        SetStatus "Findings", "FAILED", RunId, Started
    'Mark the dataset areas FAILED when this run committed its dataset
        If PREPAY_DatasetRunId() = RunId Then
            SetStatus "Import", "FAILED", RunId, Started
            SetStatus "Reconciliation", "FAILED", RunId, Started
        End If
    'Mark every result stale and the run failed
        MarkResultsStale RunId, Started
        SetRun "FAILED", RunId, Started

End Sub

Private Function AppendLog(ByVal RunId As String, ByVal Started As Date, ByVal Outcome As String, _
                           ByVal Restored As Boolean, ByVal FirstError As String) As String
    'One Log_Runs row per operation; never edits an earlier row. Returns ""
    'or the error that stopped the write, reported apart from the outcome.
    Dim Header As Range, Values(1 To 1, 1 To 8) As Variant, Target As Range
    On Error GoTo Unwritten
    Set Header = NamedRange("Log_Runs")
    Values(1, 1) = RunId
    Values(1, 2) = OPERATION
    Values(1, 3) = Stamp(Started)
    Values(1, 4) = Stamp(Now)
    Values(1, 5) = Outcome
    Values(1, 6) = ""
    Values(1, 7) = IIf(Restored, "Y", "N")
    Values(1, 8) = FirstError
    Set Target = Header.Offset(LastRow(Header, 8) - Header.Row + 1, 0).Resize(1, 8)
    Target.NumberFormat = "@"
    Target.Value = Values
    Exit Function
Unwritten:
    AppendLog = "VBA error " & Err.Number & ": " & Err.Description
End Function

'
'------------------------------------------------------------------------------
'
'                     RUN IDS, STATUS TEXT AND TIME STAMPS
'
'------------------------------------------------------------------------------
'

Private Function NewRunId(ByVal Started As Date) As String
    'IMPORT-yyyymmdd-hhnnss in host local time; -2, -3, ... when the Log
    'already has that ID (W13).
    Dim Prefix As String, Header As Range, Last As Long, Ids As Collection, I As Long, N As Long, Id As String
    Prefix = OPERATION & "-" & Replace(Stamp(Started), "-", "")
    Prefix = Replace(Replace(Prefix, " ", "-"), ":", "")
    Set Header = NamedRange("Log_Runs")
    Last = LastRow(Header, 8)
    Set Ids = New Collection
    On Error Resume Next
    For I = Header.Row + 1 To Last
        Id = CStr(Header.Worksheet.Cells(I, Header.Column).Value)
        If Left$(Id, Len(Prefix)) = Prefix Then Ids.Add Id, Id
    Next I
    On Error GoTo 0
    Id = Prefix
    N = 1
    Do While Contains(Ids, Id)
        N = N + 1
        Id = Prefix & "-" & N
    Loop
    NewRunId = Id
End Function

Private Function Contains(ByVal Items As Collection, ByVal Key As String) As Boolean
    Dim V As Variant
    On Error GoTo Absent
    V = Items.Item(Key)
    Contains = True
Absent:
End Function

Private Function StatusText(ByVal State As String, ByVal RunId As String, ByVal Started As Date) As String
    StatusText = State & ": " & RunId & ", " & Stamp(Started)
End Function

Private Function Stamp(ByVal T As Date) As String
    'yyyy-mm-dd hh:nn:ss, independent of the host date and time separators.
    Stamp = Format$(Year(T), "0000") & "-" & Format$(Month(T), "00") & "-" & Format$(Day(T), "00") & " " & _
            Format$(Hour(T), "00") & ":" & Format$(Minute(T), "00") & ":" & _
            Format$(Second(T), "00")
End Function

'
'------------------------------------------------------------------------------
'
'                        NAMES, RANGES AND EXCEL STATE
'
'------------------------------------------------------------------------------
'

Private Sub CheckTable(ByVal Name As String, ByVal Data As Variant)

'
'------------------------------------------------------------------------------
'                      CHECK THAT A TABLE FITS ITS SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Requires Data to have the width of table Name and to fit below its
'   header
'
' WHY THIS EXISTS
'   A table that would exceed the rows of its sheet fails the operation
'   before anything is written; it is never truncated (workbook contract,
'   layout)
'
' INPUTS
'   Name
'     Table anchor name
'
'   Data
'     1-based (n x width) array, or Empty
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Empty always fits. Otherwise the header row plus the data rows must not
'   pass RowLimit, and the data width must match the header
'
' ERROR POLICY
'   Raises vbObjectError + 1402 when the table does not fit and + 1401 when
'   the width differs
'
' DEPENDENCIES
'   NamedRange, HeaderWidth, RowLimit
'
' NOTES
'   Reads cells only; writes nothing
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "WB_ImportAdapter.CheckTable"

    Dim Header              As Range        'Header cell of the table
    Dim Width               As Long         'Header width
    Dim Limit               As Long         'Last usable row of the sheet

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Accept an empty table
        If IsEmpty(Data) Then Exit Sub

'------------------------------------------------------------------------------
' CHECK TABLE
'------------------------------------------------------------------------------
    'Require the width of the header
        Set Header = NamedRange(Name)
        Width = HeaderWidth(Header)
        If UBound(Data, 2) <> Width Then
            Err.Raise vbObjectError + ERR_SETUP, SOURCE, _
                Name & " has " & Width & " columns, not " & UBound(Data, 2)
        End If
    'Require every row to fit below the header
        Limit = RowLimit(Header)
        If UBound(Data, 1) > Limit - Header.Row Then
            Err.Raise vbObjectError + ERR_CAPACITY, SOURCE, _
                Name & " needs " & UBound(Data, 1) & " rows below row " & Header.Row & _
                ", but the sheet ends at row " & Limit
        End If

End Sub

Private Function RowLimit(ByVal Header As Range) As Long

'
'------------------------------------------------------------------------------
'                           FIND THE LAST USABLE ROW
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the last row of the sheet of Header, or the lower limit set by
'   WB_ImportSetRowLimit
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Use the sheet's row count unless a test set a lower limit
        RowLimit = Header.Worksheet.Rows.Count
        If mRowLimit > 0 And mRowLimit < RowLimit Then RowLimit = mRowLimit

End Function

Private Sub CheckNames()
    'Every name the operation uses exists and is on its sheet, before any
    'calculation (workbook contract, defined names).
    Dim Pairs As Variant, I As Long, Names As Variant, Name As Variant, Target As Range
    Pairs = Array( _
        "shSettings", "cfg_data_window_start cfg_data_window_end cfg_segment_list cfg_currency_allowlist " & _
                      "cfg_refi_curve_series cfg_timely_reporting_attested", _
        "shControls", "Controls_Totals", _
        "shImport", "Import_Status Import_Lineage Import_Counts Import_Outcomes", _
        "shFindings", "Findings_Status Findings_Summary Findings_Rows", _
        "shReconciliation", "Reconciliation_Status Reconciliation_Totals Reconciliation_Controls", _
        "shCalibration", "Calibration_Status", "shBacktest", "Backtest_Status", "shCashFlows", "CashFlows_Status", _
        "shEVE", "EVE_Status", "shGap", "Gap_Status", "shMeasures", "Measures_Status", _
        "shLog", "Log_Runs Run_Status Run_ID Run_Operation Run_Timestamp Run_Commit", _
        "shReadme", "Build_Commit")
    For I = 0 To UBound(Pairs) Step 2
        Names = Split(Pairs(I + 1), " ")
        For Each Name In Names
            Set Target = Nothing
            On Error Resume Next
            Set Target = ThisWorkbook.Names(CStr(Name)).RefersToRange
            On Error GoTo 0
            If Target Is Nothing Then
                Err.Raise vbObjectError + ERR_SETUP, SOURCE, "Name " & Name & " is missing"
            End If
            If Target.Worksheet.CodeName <> Pairs(I) Then
                Err.Raise vbObjectError + ERR_SETUP, SOURCE, "Name " & Name & " is not on " & Pairs(I)
            End If
        Next Name
    Next I
End Sub

Private Function NamedRange(ByVal Name As String) As Range
    Set NamedRange = ThisWorkbook.Names(Name).RefersToRange
End Function

Private Function NamedText(ByVal Name As String) As String
    NamedText = CellText(NamedRange(Name), False)
End Function

Private Sub SetText(ByVal Cell As Range, ByVal Text As String)
    Cell.NumberFormat = "@"
    Cell.Value = Text
End Sub

Private Function HeaderWidth(ByVal Header As Range) As Long
    'The number of header cells, from the named cell to the first empty one.
    Do While Len(CStr(Header.Offset(0, HeaderWidth).Value)) > 0
        HeaderWidth = HeaderWidth + 1
    Loop
End Function

Private Function LastRow(ByVal Header As Range, ByVal Width As Long) As Long
    'The last row with a value in the columns of the table, at least the
    'header row: one read of the block between the header and the bottom
    'of the used range.
    Dim Used As Range, Bottom As Long, Block As Variant, I As Long, J As Long
    LastRow = Header.Row
    Set Used = Header.Worksheet.UsedRange
    Bottom = Used.Row + Used.Rows.Count - 1
    If Bottom <= Header.Row Then Exit Function
    Block = Header.Offset(1, 0).Resize(Bottom - Header.Row, Width).Value
    If Not IsArray(Block) Then
        If Not IsEmpty(Block) Then LastRow = Header.Row + 1
        Exit Function
    End If
    For I = UBound(Block, 1) To 1 Step -1
        For J = 1 To Width
            If Not IsEmpty(Block(I, J)) Then
                LastRow = Header.Row + I
                Exit Function
            End If
        Next J
    Next I
End Function

Private Function RowCount(ByVal Table As Variant) As Long
    If Not IsEmpty(Table) Then RowCount = UBound(Table, 1)
End Function

Private Function MinOf(ByVal A As Long, ByVal B As Long) As Long
    If A < B Then MinOf = A Else MinOf = B
End Function

Private Function SaveState() As Variant
    SaveState = Array(Application.Calculation, Application.EnableEvents, Application.ScreenUpdating, _
                      Application.DisplayAlerts)
End Function

Private Sub QuietState()
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = XL_MANUAL
End Sub

Private Function RestoreState(ByVal State As Variant) As Boolean
    'Restore and confirm the saved settings; False when any differs.
    On Error GoTo Unrestored
    Application.Calculation = State(0)
    Application.EnableEvents = State(1)
    Application.ScreenUpdating = State(2)
    Application.DisplayAlerts = State(3)
    RestoreState = (Application.Calculation = State(0) And Application.EnableEvents = State(1) And _
                    Application.ScreenUpdating = State(2) And Application.DisplayAlerts = State(3))
Unrestored:
End Function
