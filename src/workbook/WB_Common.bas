Attribute VB_Name = "WB_Common"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: WB_Common
'------------------------------------------------------------------------------
' PURPOSE
'   Worksheet helpers shared by the workbook adapters: defined names, table
'   bodies, statuses, run IDs, Log rows and the Excel settings
'
' WHY THIS EXISTS
'   Every entry point of W6 writes the same statuses and Log row and builds
'   its run ID the same way (W13); one copy keeps them in line
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Helpers only; no entry point. Option Private Module keeps them out of
'   the macro list
'
' ERROR POLICY
'   A helper raises vbObjectError + 1401 for a workbook that is not set up
'   as the workbook contract requires; AppendLog and RestoreState report
'   their own failure instead of raising
'
' DEPENDENCIES
'   The defined names of the workbook contract
'
' NOTES
'   Every value written is text, so nothing depends on the host locale
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const XL_MANUAL         As Long = -4135                 'xlCalculationManual
    Private Const LOG_WIDTH         As Long = 8                     'Columns of Log_Runs
    Private Const ERR_SOURCE            As String = "WB_Common"         'Error source

    'Error numbers
    Private Const ERR_SETUP         As Long = 1401                  'Workbook setup error


'
'------------------------------------------------------------------------------
'
'                              NAMES AND CELL TEXT
'
'------------------------------------------------------------------------------
'

Public Sub RequireNames(ByVal Pairs As Variant)

'
'------------------------------------------------------------------------------
'                     REQUIRE THE NAMES AN OPERATION USES
'------------------------------------------------------------------------------
' PURPOSE
'   Requires every listed name to exist and to refer to its sheet
'
' WHY THIS EXISTS
'   An operation checks every name it uses before it calculates or writes
'   anything (workbook contract, defined names)
'
' INPUTS
'   Pairs
'     0-based array of pairs: a sheet CodeName, then the names on that
'     sheet separated by spaces
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Checks the names in the order given and stops at the first problem
'
' ERROR POLICY
'   Raises vbObjectError + 1401 for a missing name or a name on another
'   sheet
'
' DEPENDENCIES
'   ThisWorkbook.Names
'
' NOTES
'   Reads names only; writes nothing
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "WB_Common.RequireNames"

    Dim PairIndex           As Long         'Position of a sheet in Pairs
    Dim Name                As Variant      'A name of that sheet
    Dim Target              As Range        'Range the name refers to

'------------------------------------------------------------------------------
' CHECK NAMES
'------------------------------------------------------------------------------
    'Require each name, on its sheet
        For PairIndex = 0 To UBound(Pairs) Step 2
            For Each Name In Split(Pairs(PairIndex + 1), " ")
                Set Target = Nothing
                On Error Resume Next
                Set Target = ThisWorkbook.Names(CStr(Name)).RefersToRange
                On Error GoTo 0
                If Target Is Nothing Then
                    Err.Raise vbObjectError + ERR_SETUP, ERR_SOURCE, _
                        "Name " & Name & " is missing"
                End If
                If Target.Worksheet.CodeName <> Pairs(PairIndex) Then
                    Err.Raise vbObjectError + ERR_SETUP, ERR_SOURCE, _
                        "Name " & Name & " is not on " & Pairs(PairIndex)
                End If
            Next Name
        Next PairIndex

End Sub

Public Function NamedRange(ByVal Name As String) As Range

'
'------------------------------------------------------------------------------
'                           READ THE RANGE OF A NAME
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the range a workbook name refers to
'
' WHY THIS EXISTS
'   Every cell an adapter reads or writes is reached through a defined name
'   (W2)
'
' INPUTS
'   Name
'     Workbook-scoped defined name
'
' RETURNS
'   The range of the name
'
' BEHAVIOR
'   Reads ThisWorkbook.Names
'
' ERROR POLICY
'   A missing name raises the Excel error; RequireNames checks first
'
' DEPENDENCIES
'   ThisWorkbook.Names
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
    'Return the range of the name
        Set NamedRange = ThisWorkbook.Names(Name).RefersToRange

End Function

Public Function NamedText(ByVal Name As String) As String

'
'------------------------------------------------------------------------------
'                           READ THE TEXT OF A NAME
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the value of a named cell as text
'
' WHY THIS EXISTS
'   Statuses and the build commit are read as text (W11)
'
' INPUTS
'   Name
'     Workbook-scoped name of one cell
'
' RETURNS
'   The cell text; a value that is not text is converted with CStr
'
' BEHAVIOR
'   As CellText with MarkNonText False
'
' ERROR POLICY
'   A missing name raises the Excel error
'
' DEPENDENCIES
'   CellText, NamedRange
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
    'Return the text of the named cell
        NamedText = CellText(NamedRange(Name), False)

End Function

Public Function CellText(ByVal Cell As Range, ByVal MarkNonText As Boolean) As String

'
'------------------------------------------------------------------------------
'                           READ THE TEXT OF A CELL
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the value of a cell as it was typed
'
' WHY THIS EXISTS
'   Input cells are read as typed, in the file format; a number or date
'   value must not pass for text (W11)
'
' INPUTS
'   Cell
'     One cell
'
'   MarkNonText
'     True to return "?" for a value that is not text, so that it fails
'     validation
'
' RETURNS
'   "" for an empty cell, the text of a text cell, else "?" or CStr of the
'   value
'
' BEHAVIOR
'   Reads Cell.Value once
'
' ERROR POLICY
'   An error value raises when MarkNonText is False
'
' DEPENDENCIES
'   None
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
    Const PROC_NAME         As String = "WB_Common.CellText"

    Dim Value               As Variant      'Value of the cell

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the text, marking a value that is not text when asked
        Value = Cell.Value
        If IsEmpty(Value) Then
            CellText = vbNullString
        ElseIf VarType(Value) = vbString Then
            CellText = Value
        ElseIf MarkNonText Then
            CellText = "?"
        Else
            CellText = CStr(Value)
        End If

End Function

Public Sub SetText(ByVal Cell As Range, ByVal Text As String)

'
'------------------------------------------------------------------------------
'                             WRITE TEXT TO A CELL
'------------------------------------------------------------------------------
' PURPOSE
'   Writes Text to Cell as text
'
' WHY THIS EXISTS
'   Every value the toolkit writes is text, so no value depends on the host
'   locale (workbook contract, import)
'
' INPUTS
'   Cell
'     One cell
'
'   Text
'     Text to write
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Formats the cell as Text, then writes
'
' ERROR POLICY
'   A protected cell raises the Excel error
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Format the cell as text, then write
        Cell.NumberFormat = "@"
        Cell.Value = Text

End Sub

'
'------------------------------------------------------------------------------
'
'                                    TABLES
'
'------------------------------------------------------------------------------
'

Public Function HeaderWidth(ByVal Header As Range) As Long

'
'------------------------------------------------------------------------------
'                         COUNT THE HEADER OF A TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of header cells of a table
'
' WHY THIS EXISTS
'   A table is its named header cell and the header cells to its right
'
' INPUTS
'   Header
'     Named header cell of the table
'
' RETURNS
'   The count from Header to the first empty cell on its right
'
' BEHAVIOR
'   Reads the header row cell by cell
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
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Count the header cells up to the first empty one
        Do While Len(CStr(Header.Offset(0, HeaderWidth).Value)) > 0
            HeaderWidth = HeaderWidth + 1
        Loop

End Function

Public Function LastRow(ByVal Header As Range, ByVal Width As Long) As Long

'
'------------------------------------------------------------------------------
'                         FIND THE LAST ROW OF A TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the last row with a value in the columns of a table
'
' WHY THIS EXISTS
'   A table is cleared and appended below its last row, not below a fixed
'   size
'
' INPUTS
'   Header
'     Named header cell of the table
'
'   Width
'     Number of columns of the table
'
' RETURNS
'   The last row with a value, at least the header row
'
' BEHAVIOR
'   One read of the block between the header and the bottom of the used
'   range, scanned from the bottom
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
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "WB_Common.LastRow"

    Dim Used                As Range        'Used range of the sheet
    Dim Bottom              As Long         'Last row of the used range
    Dim Block               As Variant      'Values below the header
    Dim RowIndex            As Long         'Row of Block
    Dim ColumnIndex         As Long         'Column of Block

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Start from the header row
        LastRow = Header.Row
        Set Used = Header.Worksheet.UsedRange
        Bottom = Used.Row + Used.Rows.Count - 1
        If Bottom <= Header.Row Then Exit Function

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Read the block below the header once
        Block = Header.Offset(1, 0).Resize(Bottom - Header.Row, Width).Value
    'Handle a block of one cell
        If Not IsArray(Block) Then
            If Not IsEmpty(Block) Then LastRow = Header.Row + 1
            Exit Function
        End If
    'Return the lowest row holding a value
        For RowIndex = UBound(Block, 1) To 1 Step -1
            For ColumnIndex = 1 To Width
                If Not IsEmpty(Block(RowIndex, ColumnIndex)) Then
                    LastRow = Header.Row + RowIndex
                    Exit Function
                End If
            Next ColumnIndex
        Next RowIndex

End Function

Public Sub WriteTable(ByVal Name As String, ByVal Data As Variant)

'
'------------------------------------------------------------------------------
'                         REPLACE THE BODY OF A TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Replaces the rows under the header of a table with Data, as text
'
' WHY THIS EXISTS
'   An operation clears and writes every area it owns in one step
'
' INPUTS
'   Name
'     Table anchor name
'
'   Data
'     1-based (n x width) array, or Empty to clear the table
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Clears the rows from the header to the last row of the table, then
'   writes Data below the header, formatted as Text
'
' ERROR POLICY
'   Raises vbObjectError + 1401 when Data does not have the width of the
'   header; a protected sheet raises the Excel error
'
' DEPENDENCIES
'   NamedRange, HeaderWidth, LastRow
'
' NOTES
'   An adapter checks the capacity before it writes; this procedure does
'   not
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "WB_Common.WriteTable"

    Dim Header              As Range        'Header cell of the table
    Dim Width               As Long         'Header width
    Dim Last                As Long         'Last row of the table
    Dim Body                As Range        'Cells written

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
    'Clear the rows below the header
        Set Header = NamedRange(Name)
        Width = HeaderWidth(Header)
        Last = LastRow(Header, Width)
        If Last > Header.Row Then Header.Offset(1, 0).Resize(Last - Header.Row, Width).ClearContents
    'Stop for an empty table
        If IsEmpty(Data) Then Exit Sub

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Require the width of the header
        If UBound(Data, 2) <> Width Then
            Err.Raise vbObjectError + ERR_SETUP, ERR_SOURCE, _
                Name & " has " & Width & " columns, not " & UBound(Data, 2)
        End If
    'Write the rows as text
        Set Body = Header.Offset(1, 0).Resize(UBound(Data, 1), Width)
        Body.NumberFormat = "@"
        Body.Value = Data

End Sub

'
'------------------------------------------------------------------------------
'
'                              STATUSES AND THE LOG
'
'------------------------------------------------------------------------------
'

Public Function ResultSheets() As Variant

'
'------------------------------------------------------------------------------
'                            LIST THE RESULT SHEETS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the sheets of the result areas
'
' WHY THIS EXISTS
'   Every operation marks the result areas, and the workbook contract names
'   them once (status and staleness)
'
' INPUTS
'   None
'
' RETURNS
'   0-based array: Calibration, Backtest, CashFlows, EVE, Gap, Measures
'
' BEHAVIOR
'   Constant list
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
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the result sheets
        ResultSheets = Array("Calibration", "Backtest", "CashFlows", "EVE", "Gap", "Measures")

End Function

Public Sub SetStatus(ByVal Sheet As String, ByVal State As String, ByVal RunId As String, ByVal Started As Date)

'
'------------------------------------------------------------------------------
'                          SET THE STATUS OF A SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Writes the status line of a sheet
'
' WHY THIS EXISTS
'   Each output sheet shows whether its area is CURRENT, STALE or FAILED,
'   with the run that set it (status and staleness)
'
' INPUTS
'   Sheet
'     Sheet name; its status cell is <Sheet>_Status
'
'   State
'     CURRENT, STALE or FAILED
'
'   RunId
'     Run ID of the operation
'
'   Started
'     Start of the operation
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes "<State>: <RunId>, <yyyy-mm-dd hh:nn:ss>"
'
' ERROR POLICY
'   A missing name or a protected cell raises the Excel error
'
' DEPENDENCIES
'   SetText, NamedRange, StatusText
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Write the status line
        SetText NamedRange(Sheet & "_Status"), StatusText(State, RunId, Started)

End Sub

Public Sub MarkResults(ByVal State As String, ByVal RunId As String, ByVal Started As Date)

'
'------------------------------------------------------------------------------
'                           MARK EVERY RESULT SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Sets the status of every result sheet
'
' WHY THIS EXISTS
'   An import or a clear marks every result STALE; a failed clear marks
'   them FAILED
'
' INPUTS
'   State
'     CURRENT, STALE or FAILED
'
'   RunId
'     Run ID of the operation
'
'   Started
'     Start of the operation
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sets the sheets of ResultSheets in order
'
' ERROR POLICY
'   As SetStatus
'
' DEPENDENCIES
'   ResultSheets, SetStatus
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
    Const PROC_NAME         As String = "WB_Common.MarkResults"

    Dim Sheet               As Variant      'A result sheet

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Set every result sheet
        For Each Sheet In ResultSheets()
            SetStatus CStr(Sheet), State, RunId, Started
        Next Sheet

End Sub

Public Sub SetRun( _
    ByVal Operation As String, _
    ByVal State As String, _
    ByVal RunId As String, _
    ByVal Started As Date)
'
'------------------------------------------------------------------------------
'                         DESCRIBE THE LAST OPERATION
'------------------------------------------------------------------------------
' PURPOSE
'   Writes Run_Status, Run_ID, Run_Operation, Run_Timestamp and Run_Commit
'
' WHY THIS EXISTS
'   The Log sheet shows the last operation and its outcome (status and
'   staleness)
'
' INPUTS
'   Operation
'     Operation name, for example IMPORT or CLEAR
'
'   State
'     CURRENT or FAILED
'
'   RunId
'     Run ID of the operation
'
'   Started
'     Start of the operation
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes the five cells in order; Run_Commit is copied from Build_Commit
'
' ERROR POLICY
'   A missing name or a protected cell raises the Excel error
'
' DEPENDENCIES
'   SetText, NamedRange, NamedText, StatusText, Stamp
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Write the run cells
        SetText NamedRange("Run_Status"), StatusText(State, RunId, Started)
        SetText NamedRange("Run_ID"), RunId
        SetText NamedRange("Run_Operation"), Operation
        SetText NamedRange("Run_Timestamp"), Stamp(Started)
        SetText NamedRange("Run_Commit"), NamedText("Build_Commit")

End Sub

Public Function AppendLog( _
    ByVal Operation As String, _
    ByVal RunId As String, _
    ByVal Started As Date, _
    ByVal Outcome As String, _
    ByVal Restored As Boolean, _
    ByVal FirstError As String) As String
'
'------------------------------------------------------------------------------
'                               APPEND A LOG ROW
'------------------------------------------------------------------------------
' PURPOSE
'   Appends one Log_Runs row for an operation
'
' WHY THIS EXISTS
'   Every operation, including a failed one, appends one Log row; the
'   toolkit never edits an earlier row (status and staleness)
'
' INPUTS
'   Operation
'     Operation name, for example IMPORT or CLEAR
'
'   RunId
'     Run ID of the operation
'
'   Started
'     Start of the operation
'
'   Outcome
'     Outcome of the operation, for example ACCEPTED or CLEARED
'
'   Restored
'     True when the Excel settings were restored
'
'   FirstError
'     First error, or "" when none
'
' RETURNS
'   "" when the row was written, else the error that stopped the write
'
' BEHAVIOR
'   Writes, below the last row of Log_Runs, as text: run ID, operation,
'   start, finish, outcome, an empty parameter-set ID, Y or N for the
'   settings, and the first error
'
' ERROR POLICY
'   Never raises: an error is returned, so that the caller reports it apart
'   from the outcome
'
' DEPENDENCIES
'   NamedRange, LastRow, Stamp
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
    Const PROC_NAME         As String = "WB_Common.AppendLog"

    Dim Header              As Range        'Header cell of Log_Runs
    Dim Values              As Variant      'Cells of the row
    Dim Target              As Range        'Cells written

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Return the error instead of raising it
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Build the row
        Set Header = NamedRange("Log_Runs")
        ReDim Values(1 To 1, 1 To LOG_WIDTH)
        Values(1, 1) = RunId
        Values(1, 2) = Operation
        Values(1, 3) = Stamp(Started)
        Values(1, 4) = Stamp(Now)
        Values(1, 5) = Outcome
        Values(1, 6) = vbNullString
        Values(1, 7) = IIf(Restored, "Y", "N")
        Values(1, 8) = FirstError
    'Write it below the last row, as text
        Set Target = Header.Offset(LastRow(Header, LOG_WIDTH) - Header.Row + 1, 0).Resize(1, LOG_WIDTH)
        Target.NumberFormat = "@"
        Target.Value = Values

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Return the error that stopped the write
        AppendLog = "VBA error " & Err.Number & ": " & Err.Description

End Function

'
'------------------------------------------------------------------------------
'
'                     RUN IDS, STATUS TEXT AND TIME STAMPS
'
'------------------------------------------------------------------------------
'

Public Function NewRunId(ByVal Operation As String, ByVal Started As Date) As String

'
'------------------------------------------------------------------------------
'                                BUILD A RUN ID
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the run ID of an operation that started at Started
'
' WHY THIS EXISTS
'   A run ID is the operation and the host local start time, unique in the
'   Log (D8, W13)
'
' INPUTS
'   Operation
'     Operation name, for example IMPORT or CLEAR
'
'   Started
'     Start of the operation
'
' RETURNS
'   <Operation>-yyyymmdd-hhnnss, with -2, -3, ... when Log_Runs already
'   holds that ID
'
' BEHAVIOR
'   Collects the Log IDs that start with the prefix, then takes the first
'   free suffix
'
' ERROR POLICY
'   A Log cell that cannot be read as text is skipped
'
' DEPENDENCIES
'   NamedRange, LastRow, Stamp, Contains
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
    Const PROC_NAME         As String = "WB_Common.NewRunId"

    Dim Prefix              As String       'Run ID without a suffix
    Dim Header              As Range        'Header cell of Log_Runs
    Dim Last                As Long         'Last row of Log_Runs
    Dim Ids                 As Collection   'Log IDs with the prefix
    Dim RowIndex            As Long         'Row of Log_Runs
    Dim Suffix              As Long         'Suffix tried
    Dim Id                  As String       'A run ID

'------------------------------------------------------------------------------
' COLLECT LOG IDS
'------------------------------------------------------------------------------
    'Build the prefix from the start time
        Prefix = Operation & "-" & Replace(Stamp(Started), "-", "")
        Prefix = Replace(Replace(Prefix, " ", "-"), ":", "")
    'Collect the Log IDs with that prefix, once each
        Set Header = NamedRange("Log_Runs")
        Last = LastRow(Header, LOG_WIDTH)
        Set Ids = New Collection
        On Error Resume Next
        For RowIndex = Header.Row + 1 To Last
            Id = CStr(Header.Worksheet.Cells(RowIndex, Header.Column).Value)
            If Left$(Id, Len(Prefix)) = Prefix Then Ids.Add Id, Id
        Next RowIndex
        On Error GoTo 0

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Take the first ID the Log does not hold
        Id = Prefix
        Suffix = 1
        Do While Contains(Ids, Id)
            Suffix = Suffix + 1
            Id = Prefix & "-" & Suffix
        Loop
        NewRunId = Id

End Function

Public Function Contains(ByVal Items As Collection, ByVal Key As String) As Boolean

'
'------------------------------------------------------------------------------
'                         CHECK A KEY OF A COLLECTION
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when Items holds Key
'
' WHY THIS EXISTS
'   A Collection has no key lookup that does not raise
'
' INPUTS
'   Items
'     Collection of values added with keys
'
'   Key
'     Key to look up
'
' RETURNS
'   True when the key is present
'
' BEHAVIOR
'   Reads the item and catches the error of a missing key
'
' ERROR POLICY
'   Any error reads as a missing key
'
' DEPENDENCIES
'   None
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
    Const PROC_NAME         As String = "WB_Common.Contains"

    Dim Item                As Variant      'Item read

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Read a missing key as absent
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Read the item
        Item = Items.Item(Key)
        Contains = True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Report the key as absent
        Contains = False

End Function

Public Function StatusText(ByVal State As String, ByVal RunId As String, ByVal Started As Date) As String

'
'------------------------------------------------------------------------------
'                             BUILD A STATUS LINE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the text of a status cell
'
' WHY THIS EXISTS
'   A status holds the state, then the run ID and the timestamp (status
'   and staleness)
'
' INPUTS
'   State
'     CURRENT, STALE or FAILED
'
'   RunId
'     Run ID of the operation
'
'   Started
'     Start of the operation
'
' RETURNS
'   "<State>: <RunId>, <yyyy-mm-dd hh:nn:ss>"
'
' BEHAVIOR
'   Joins the three parts
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   Stamp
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
    'Join the state, the run ID and the timestamp
        StatusText = State & ": " & RunId & ", " & Stamp(Started)

End Function

Public Function Stamp(ByVal Moment As Date) As String

'
'------------------------------------------------------------------------------
'                             FORMAT A TIME STAMP
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a date and time as yyyy-mm-dd hh:nn:ss
'
' WHY THIS EXISTS
'   Time stamps must not depend on the host date and time separators
'
' INPUTS
'   Moment
'     Date and time to format
'
' RETURNS
'   yyyy-mm-dd hh:nn:ss
'
' BEHAVIOR
'   Formats each part as digits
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
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Join the date and the time parts
        Stamp = Format$(Year(Moment), "0000") & "-" & Format$(Month(Moment), "00") & "-" & _
            Format$(Day(Moment), "00") & " " & Format$(Hour(Moment), "00") & ":" & _
            Format$(Minute(Moment), "00") & ":" & Format$(Second(Moment), "00")

End Function

'
'------------------------------------------------------------------------------
'
'                                 EXCEL STATE
'
'------------------------------------------------------------------------------
'

Public Function SaveState() As Variant

'
'------------------------------------------------------------------------------
'                           SAVE THE EXCEL SETTINGS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the Excel settings an operation changes
'
' WHY THIS EXISTS
'   Every entry point restores Calculation, EnableEvents, ScreenUpdating and
'   DisplayAlerts on every exit path (workbook contract, operations)
'
' INPUTS
'   None
'
' RETURNS
'   0-based array: Calculation, EnableEvents, ScreenUpdating, DisplayAlerts
'
' BEHAVIOR
'   Reads the four settings
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   Application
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
    'Return the four settings
        SaveState = Array(Application.Calculation, Application.EnableEvents, Application.ScreenUpdating, _
            Application.DisplayAlerts)

End Function

Public Sub QuietState()

'
'------------------------------------------------------------------------------
'                             QUIET THE EXCEL HOST
'------------------------------------------------------------------------------
' PURPOSE
'   Turns off screen updating, events and alerts, and sets manual
'   calculation
'
' WHY THIS EXISTS
'   An operation writes many cells; Excel must not recalculate or redraw
'   between them
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sets the four settings that SaveState reads
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   Application
'
' NOTES
'   Call SaveState first, and RestoreState on every exit path
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Quiet the host
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.DisplayAlerts = False
        Application.Calculation = XL_MANUAL

End Sub

Public Function RestoreState(ByVal State As Variant) As Boolean

'
'------------------------------------------------------------------------------
'                          RESTORE THE EXCEL SETTINGS
'------------------------------------------------------------------------------
' PURPOSE
'   Restores the settings that SaveState returned and confirms them
'
' WHY THIS EXISTS
'   The Log records whether the Excel state was restored (workbook
'   contract, Log)
'
' INPUTS
'   State
'     Array returned by SaveState
'
' RETURNS
'   True when every setting is back; False when any differs or an error
'   occurred
'
' BEHAVIOR
'   Sets the four settings, then reads them back
'
' ERROR POLICY
'   Never raises: an error returns False
'
' DEPENDENCIES
'   Application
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
    Const PROC_NAME         As String = "WB_Common.RestoreState"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Report an error as settings not restored
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
    'Set the four settings
        Application.Calculation = State(0)
        Application.EnableEvents = State(1)
        Application.ScreenUpdating = State(2)
        Application.DisplayAlerts = State(3)

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Confirm every setting
        RestoreState = (Application.Calculation = State(0) And Application.EnableEvents = State(1) And _
            Application.ScreenUpdating = State(2) And Application.DisplayAlerts = State(3))

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Report the settings as not restored
        RestoreState = False

End Function
