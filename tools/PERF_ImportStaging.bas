Attribute VB_Name = "PERF_ImportStaging"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: PERF_ImportStaging
'------------------------------------------------------------------------------
' PURPOSE
'   Times the validation and the staging of synthetic imports of growing
'   size, and fingerprints the staged result, so two builds can be compared
'   on the same data and host (#255)
'
' WHY THIS EXISTS
'   Issue #255 makes the import staging linear in the number of rows. Only
'   a run on Windows Excel can show the gain: this harness times the same
'   imports in the build before the change and in the build after it, and
'   prints a result line per size that must be the same in both
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - PERF_ImportStaging_Run asks for the folder written by
'     tools/make_perf_import.py, times every n<loans> folder in it in
'     ascending order, shows the report and writes it to a text file there
'   - PERF_ImportStaging_Report does the same without any dialog and
'     returns the report
'
' ERROR POLICY
'   See PERF_ImportStaging_Run
'
' DEPENDENCIES
'   PREPAY_ValidateImport and PREPAY_StagedResult (facade),
'   CORE_DatasetStage and CORE_Sha256Hex (internal, called the way the
'   facade calls them)
'
' NOTES
'   Timing tool only: it is in no build (tools/components.py stages
'   src/, tests/modules/ and examples/ only), and is imported by hand into a
'   built workbook for a timing run. See tools/README.md, Import timing.
'   It prepares a dataset but never commits one. The times come from the
'   VBA Timer function, in seconds
'
' UPDATED
'   2026-12-20
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'Result kinds of PREPAY_StagedResult, fingerprinted in this order
    Private Const RESULT_KINDS  As String = "counts,outcomes,loan_outcomes,totals,comparisons,warnings,gaps,loan_months"

    'Files of one import, as tools/make_perf_import.py writes them
    Private Const LOANS_FILE    As String = "loans.csv"         'Loan register
    Private Const PANEL_FILE    As String = "loan_panel.csv"    'Loan panel
    Private Const RATES_FILE    As String = "market_rates.csv"  'Market rates
    Private Const MANIFEST_FILE As String = "perf_import.txt"   'Window and allowlist

    'Larger sizes are skipped once one size takes longer than this
    Private Const MAX_SECONDS   As Double = 900                 'Seconds per size

    'Error raised for a folder without imports or a bad manifest
    Private Const ERR_SETUP     As Long = 1901                  'Folder or manifest not usable


'
'------------------------------------------------------------------------------
'
'                                  TIMING RUN
'
'------------------------------------------------------------------------------
'

Public Sub PERF_ImportStaging_Run()

'
'------------------------------------------------------------------------------
'                  TIME THE STAGING OF THE SYNTHETIC IMPORTS
'------------------------------------------------------------------------------
' PURPOSE
'   Asks for the folder of synthetic imports, times them and shows and
'   saves the report
'
' WHY THIS EXISTS
'   The entry point of a timing run, from the Macros dialog or the
'   Immediate window
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Proposes the folder perf-import next to the workbook; stops when the
'   dialog is cancelled. Prints the report to the Immediate window, writes
'   it to perf-result-<yyyymmdd-hhnnss>.txt in the folder and shows it
'
' ERROR POLICY
'   Any error is shown in a message box with its number and source; nothing
'   is raised to the caller
'
' DEPENDENCIES
'   PERF_ImportStaging_Report, WriteText
'
' NOTES
'   None
'
' UPDATED
'   2026-12-20
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "PERF_ImportStaging.PERF_ImportStaging_Run"

    Dim Root                As String       'Folder of the n<loans> folders
    Dim Report              As String       'Report of every size
    Dim OutPath             As String       'Text file of the report

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Show any error to the operator
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' ASK FOLDER
'------------------------------------------------------------------------------
    'Propose the folder next to the workbook
        Root = InputBox("Folder written by tools/make_perf_import.py:", PROC_NAME, _
            ThisWorkbook.Path & Application.PathSeparator & "perf-import")
        If Len(Root) = 0 Then Exit Sub

'------------------------------------------------------------------------------
' TIME IMPORTS
'------------------------------------------------------------------------------
    'Time every size and keep the report
        Report = PERF_ImportStaging_Report(Root)
        OutPath = Root & Application.PathSeparator & "perf-result-" & Format$(Now, "yyyymmdd-hhnnss") & ".txt"
        WriteText OutPath, Report
        Debug.Print Report

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Show the report and where it is
        MsgBox Report & vbLf & vbLf & "Saved to " & OutPath, vbInformation, PROC_NAME
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Show the error; nothing is raised from a macro
        MsgBox "Error " & Err.Number & " (" & Err.Source & "): " & Err.Description, vbExclamation, PROC_NAME

End Sub

Public Function PERF_ImportStaging_Report(ByVal Root As String) As String

'
'------------------------------------------------------------------------------
'                         TIME EVERY SIZE IN A FOLDER
'------------------------------------------------------------------------------
' PURPOSE
'   Times every n<loans> folder of Root in ascending order and returns the
'   report
'
' WHY THIS EXISTS
'   The timing without any dialog, for PERF_ImportStaging_Run and for a
'   run from the Immediate window
'
' INPUTS
'   Root
'     Folder written by tools/make_perf_import.py
'
' RETURNS
'   One header line, then two lines per size (see TimeImport), joined by
'   vbLf
'
' BEHAVIOR
'   Once a size takes longer than MAX_SECONDS, the larger sizes are listed
'   as skipped instead of timed
'
' ERROR POLICY
'   Raises vbObjectError + 1901 when Root holds no n<loans> folder; errors
'   of a size propagate
'
' DEPENDENCIES
'   SizeFolders, TimeImport
'
' NOTES
'   None
'
' UPDATED
'   2026-12-20
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "PERF_ImportStaging.PERF_ImportStaging_Report"

    Dim Folders             As Variant      'Size folders in ascending order
    Dim Index               As Long         'Position in Folders
    Dim Lines()             As String       'Report lines
    Dim Seconds             As Double       'Time of the last size timed

'------------------------------------------------------------------------------
' LIST SIZES
'------------------------------------------------------------------------------
    'Find the size folders
        Folders = SizeFolders(Root)
        If IsEmpty(Folders) Then
            Err.Raise vbObjectError + ERR_SETUP, PROC_NAME, _
                "No n<loans> folder in " & Root
        End If
        ReDim Lines(0 To UBound(Folders) + 1)
        Lines(0) = "PERF_ImportStaging " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & ", " & _
            Application.Name & " " & Application.Version

'------------------------------------------------------------------------------
' TIME SIZES
'------------------------------------------------------------------------------
    'Time each size until one takes too long
        For Index = 0 To UBound(Folders)
            If Seconds > MAX_SECONDS Then
                Lines(Index + 1) = Folders(Index) & ": skipped, the size before took over " & MAX_SECONDS & " s"
            Else
                Lines(Index + 1) = TimeImport(Root & Application.PathSeparator & Folders(Index), _
                    Folders(Index), Seconds)
            End If
        Next Index

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Join the lines
        PERF_ImportStaging_Report = Join(Lines, vbLf)

End Function


'
'------------------------------------------------------------------------------
'
'                                   HELPERS
'
'------------------------------------------------------------------------------
'

Private Function TimeImport(ByVal Folder As String, ByVal Label As String, ByRef Seconds As Double) As String

'
'------------------------------------------------------------------------------
'                               TIME ONE IMPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Validates and stages one import, times its steps and fingerprints the
'   staged result
'
' INPUTS
'   Folder
'     Folder of the three files and the manifest
'
'   Label
'     Name of the folder, for the report
'
'   Seconds
'     Receives the time of PREPAY_ValidateImport
'
' RETURNS
'   Two lines joined by vbLf: "<name> time: ..." with the seconds of
'   PREPAY_ValidateImport (validation, hashes and staging), of the three
'   SHA-256 and of CORE_DatasetStage alone; "<name> result: ..." with the
'   errors, the rows of each staged kind and the SHA-256 of their text
'
' BEHAVIOR
'   The files are read before the clock starts. CORE_DatasetStage is run a
'   second time on the same import, with the hashes the facade passes, to
'   time the staging alone; the fingerprint reads that dataset
'
' ERROR POLICY
'   Errors propagate
'
' UPDATED
'   2026-12-20
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "PERF_ImportStaging.TimeImport"

    Dim Manifest            As String       'Text of perf_import.txt
    Dim LoansData()         As Byte         'Bytes of loans.csv
    Dim PanelData()         As Byte         'Bytes of loan_panel.csv
    Dim RatesData()         As Byte         'Bytes of market_rates.csv
    Dim LoansLength         As Long         'Length of loans.csv
    Dim PanelLength         As Long         'Length of loan_panel.csv
    Dim RatesLength         As Long         'Length of market_rates.csv
    Dim Errors              As Long         'Errors of the import
    Dim Started             As Double       'Timer value at the start of a step
    Dim HashSeconds         As Double       'Time of the three SHA-256
    Dim StageSeconds        As Double       'Time of CORE_DatasetStage
    Dim Hashes              As Variant      'SHA-256 of the three files

'------------------------------------------------------------------------------
' READ FILES
'------------------------------------------------------------------------------
    'Read the manifest and the three files before timing
        Manifest = ReadText(Folder & Application.PathSeparator & MANIFEST_FILE)
        ReadFile Folder & Application.PathSeparator & LOANS_FILE, LoansData, LoansLength
        ReadFile Folder & Application.PathSeparator & PANEL_FILE, PanelData, PanelLength
        ReadFile Folder & Application.PathSeparator & RATES_FILE, RatesData, RatesLength

'------------------------------------------------------------------------------
' TIME STEPS
'------------------------------------------------------------------------------
    'Time the validation, the hashes and the staging through the facade
        Started = Timer
        Errors = PREPAY_ValidateImport(LoansData, LoansLength, PanelData, PanelLength, RatesData, RatesLength, _
            ManifestValue(Manifest, "window_start"), ManifestValue(Manifest, "window_end"), _
            ManifestValue(Manifest, "allowlist"), Empty)
        Seconds = Elapsed(Started)
    'Time the three hashes alone
        Started = Timer
        Hashes = Array(CORE_Sha256Hex(LoansData, LoansLength), CORE_Sha256Hex(PanelData, PanelLength), _
            CORE_Sha256Hex(RatesData, RatesLength))
        HashSeconds = Elapsed(Started)
    'Time the staging alone, as the facade calls it
        If Errors = 0 Then
            Started = Timer
            CORE_DatasetStage Array(LoansLength, PanelLength, RatesLength), Hashes
            StageSeconds = Elapsed(Started)
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Write the time line and the result line
        TimeImport = Label & " time: loans " & ManifestValue(Manifest, "loans") & ", panel rows " & _
            ManifestValue(Manifest, "panel_rows") & ", validate+stage " & Format$(Seconds, "0.00") & _
            " s, sha256 " & Format$(HashSeconds, "0.00") & " s, stage " & Format$(StageSeconds, "0.00") & _
            " s" & vbLf & Label & " result: errors " & Errors & ", " & Fingerprint(Errors)

End Function

Private Function Fingerprint(ByVal Errors As Long) As String

'
'------------------------------------------------------------------------------
'                        FINGERPRINT THE STAGED RESULT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the rows of each staged kind and the SHA-256 of their text
'
' INPUTS
'   Errors
'     Errors of the import; nothing is staged when it is not 0
'
' RETURNS
'   "<kind> <rows>, ..., sha256 <64 hex digits>", or "nothing staged"
'
' BEHAVIOR
'   Each kind is written as its rows, cells joined by a tab and rows by a
'   line feed, in the order of RESULT_KINDS, then hashed as one text
'
' UPDATED
'   2026-12-20
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Kinds               As Variant      'Result kinds
    Dim KindIndex           As Long         'Position in Kinds
    Dim Table               As Variant      'One staged result
    Dim Texts()             As String       'Text of each kind
    Dim Counts()            As String       'Rows of each kind
    Dim Data()              As Byte         'Text of every kind as bytes

'------------------------------------------------------------------------------
' BUILD TEXT
'------------------------------------------------------------------------------
    'Report nothing for a rejected import
        If Errors <> 0 Then
            Fingerprint = "nothing staged"
            Exit Function
        End If
    'Write each kind as text
        Kinds = Split(RESULT_KINDS, ",")
        ReDim Texts(0 To UBound(Kinds))
        ReDim Counts(0 To UBound(Kinds))
        For KindIndex = 0 To UBound(Kinds)
            Table = PREPAY_StagedResult(Kinds(KindIndex))
            If IsEmpty(Table) Then
                Counts(KindIndex) = Kinds(KindIndex) & " 0"
            Else
                Counts(KindIndex) = Kinds(KindIndex) & " " & UBound(Table, 1)
                Texts(KindIndex) = TableText(Table)
            End If
        Next KindIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Hash the text of every kind
        Data = StrConv(Join(Texts, vbLf & "#" & vbLf), vbFromUnicode)
        Fingerprint = Join(Counts, ", ") & ", sha256 " & CORE_Sha256Hex(Data, UBound(Data) + 1)

End Function

Private Function TableText(ByRef Table As Variant) As String

'
'------------------------------------------------------------------------------
'                            WRITE A TABLE AS TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the cells of a 1-based 2-D array, joined by a tab within a row
'   and by a line feed between rows
'
' NOTES
'   Joins arrays of strings, so the time is linear in the number of cells.
'   Table is passed ByRef to avoid a copy and is not changed
'
' UPDATED
'   2026-12-20
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim RowTexts()          As String       'Text of each row
    Dim CellTexts()         As String       'Text of each cell of a row
    Dim RowIndex            As Long         'Row of Table
    Dim ColumnIndex         As Long         'Column of Table

'------------------------------------------------------------------------------
' BUILD TEXT
'------------------------------------------------------------------------------
    'Join the cells of each row, then the rows
        ReDim RowTexts(1 To UBound(Table, 1))
        ReDim CellTexts(1 To UBound(Table, 2))
        For RowIndex = 1 To UBound(Table, 1)
            For ColumnIndex = 1 To UBound(Table, 2)
                CellTexts(ColumnIndex) = CStr(Table(RowIndex, ColumnIndex))
            Next ColumnIndex
            RowTexts(RowIndex) = Join(CellTexts, vbTab)
        Next RowIndex
        TableText = Join(RowTexts, vbLf)

End Function

Private Function SizeFolders(ByVal Root As String) As Variant

'
'------------------------------------------------------------------------------
'                            LIST THE SIZE FOLDERS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the names of the n<loans> folders of Root, in ascending order;
'   Empty when there is none
'
' NOTES
'   tools/make_perf_import.py pads the loan count to five digits, so the
'   text order is the size order
'
' UPDATED
'   2026-12-20
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Entry               As String       'Entry of the folder
    Dim Found               As Collection   'Size folders found
    Dim Names()             As String       'Size folders, being sorted
    Dim Index               As Long         'Position in Names
    Dim Other               As Long         'Position compared with Index
    Dim Swap                As String       'Name being moved

'------------------------------------------------------------------------------
' LIST FOLDERS
'------------------------------------------------------------------------------
    'Collect the folders named n<digits>
        Set Found = New Collection
        Entry = Dir$(Root & Application.PathSeparator & "n*", vbDirectory)
        Do While Len(Entry) > 0
            If Entry Like "n#*" Then Found.Add Entry
            Entry = Dir$()
        Loop
        SizeFolders = Empty
        If Found.Count = 0 Then Exit Function

'------------------------------------------------------------------------------
' SORT FOLDERS
'------------------------------------------------------------------------------
    'Sort the few names by insertion
        ReDim Names(0 To Found.Count - 1)
        For Index = 0 To Found.Count - 1
            Names(Index) = Found.Item(Index + 1)
        Next Index
        For Index = 1 To UBound(Names)
            Swap = Names(Index)
            Other = Index - 1
            Do While Other >= 0
                If StrComp(Names(Other), Swap, vbBinaryCompare) <= 0 Then Exit Do
                Names(Other + 1) = Names(Other)
                Other = Other - 1
            Loop
            Names(Other + 1) = Swap
        Next Index
        SizeFolders = Names

End Function

Private Function ManifestValue(ByVal Manifest As String, ByVal Key As String) As String

'
'------------------------------------------------------------------------------
'                            READ A MANIFEST VALUE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the value of a "key=value" line of perf_import.txt
'
' ERROR POLICY
'   Raises vbObjectError + 1901 when the key is missing
'
' UPDATED
'   2026-12-20
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "PERF_ImportStaging.ManifestValue"

    Dim Lines               As Variant      'Lines of the manifest
    Dim Index               As Long         'Position in Lines

'------------------------------------------------------------------------------
' FIND VALUE
'------------------------------------------------------------------------------
    'Return the text after the first matching key
        Lines = Split(Replace(Manifest, vbCr, vbNullString), vbLf)
        For Index = 0 To UBound(Lines)
            If Left$(Lines(Index), Len(Key) + 1) = Key & "=" Then
                ManifestValue = Mid$(Lines(Index), Len(Key) + 2)
                Exit Function
            End If
        Next Index
        Err.Raise vbObjectError + ERR_SETUP, PROC_NAME, _
            "No " & Key & " in " & MANIFEST_FILE

End Function

Private Function Elapsed(ByVal Started As Double) As Double

'
'------------------------------------------------------------------------------
'                        MEASURE THE TIME SINCE A START
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the seconds since a value of Timer, across midnight
'
' UPDATED
'   2026-12-20
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' MEASURE
'------------------------------------------------------------------------------
    'Add a day when Timer passed midnight
        Elapsed = Timer - Started
        If Elapsed < 0 Then Elapsed = Elapsed + 86400#

End Function

Private Sub ReadFile(ByVal Path As String, ByRef Data() As Byte, ByRef Length As Long)

'
'------------------------------------------------------------------------------
'                              READ A FILE WHOLE
'------------------------------------------------------------------------------
' PURPOSE
'   Reads the whole file at Path into Data, 0-based, and its length
'
' ERROR POLICY
'   Errors propagate; the file is closed first
'
' UPDATED
'   2026-12-20
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "PERF_ImportStaging.ReadFile"

    Dim F                   As Integer      'File number
    Dim ErrorNumber         As Long         'Number of a read failure
    Dim ErrorDescription    As String       'Description of a read failure

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Close the file on a failure
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' READ FILE
'------------------------------------------------------------------------------
    'Read the length and the bytes
        F = FreeFile
        Open Path For Binary Access Read Shared As #F
        Length = LOF(F)
        If Length = 0 Then
            ReDim Data(0 To 0)
        Else
            ReDim Data(0 To Length - 1)
            Get #F, , Data
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Close the file
        Close #F
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Suppress cleanup errors
        On Error Resume Next
    'Close the file if it is open
        If F <> 0 Then Close #F
    'Restore normal error handling
        On Error GoTo 0
    'Raise a descriptive error
        Err.Raise ErrorNumber, PROC_NAME, "Cannot read " & Path & ": " & ErrorDescription

End Sub

Private Function ReadText(ByVal Path As String) As String

'
'------------------------------------------------------------------------------
'                               READ A TEXT FILE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the ASCII text of the file at Path
'
' DEPENDENCIES
'   ReadFile
'
' UPDATED
'   2026-12-20
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Data()              As Byte         'Bytes of the file
    Dim Length              As Long         'Length of the file

'------------------------------------------------------------------------------
' READ TEXT
'------------------------------------------------------------------------------
    'Read the bytes and convert them
        ReadFile Path, Data, Length
        If Length = 0 Then Exit Function
        ReadText = StrConv(Data, vbUnicode)

End Function

Private Sub WriteText(ByVal Path As String, ByVal Text As String)

'
'------------------------------------------------------------------------------
'                              WRITE A TEXT FILE
'------------------------------------------------------------------------------
' PURPOSE
'   Writes Text to a new file at Path, with CRLF line ends
'
' ERROR POLICY
'   Errors propagate
'
' UPDATED
'   2026-12-20
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim F                   As Integer      'File number

'------------------------------------------------------------------------------
' WRITE FILE
'------------------------------------------------------------------------------
    'Write the text and close the file
        F = FreeFile
        Open Path For Output As #F
        Print #F, Replace(Text, vbLf, vbCrLf)
        Close #F

End Sub
