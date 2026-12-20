Attribute VB_Name = "CORE_Import"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: CORE_Import
'------------------------------------------------------------------------------
' PURPOSE
'   Validates one import of docs/methodology/DATA_CONTRACT.md from the bytes
'   of its three files: errors E01 to E16 in the contract's first-error
'   order, warnings W01 to W06, the data window, RENEG successor
'   reconciliation (D11, D15), loan-month exposures and the risk-set outcome
'   of every loan-month, with the validation conventions of D16; the lineage
'   counts of each file; and, when the three files have no error, the
'   reconciliation totals (D12) and the comparison with optional control
'   totals (E17, D13)
'
' WHY THIS EXISTS
'   The rules of the data contract are kept apart from the workbook: the
'   caller reads the files and this module validates their bytes, so the
'   same rules apply whoever reads the files
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - CORE_ReadImport reads one import and keeps the results of that import
'     in module state
'   - CORE_ImportResult returns each kind of result as an array
'   - CORE_SortedOrder, the stable sort used here, is shared with
'     CORE_Dataset
'   The caller reads the files; this module touches no file. Control totals
'   come as text lines in the file format (header first), so the workbook
'   adapter joins the cells of each Controls_Totals row with commas
'
' ERROR POLICY
'   Findings in the data are results, not raised errors. CORE_ImportResult
'   raises vbObjectError + 1201 for an unknown result kind
'
' DEPENDENCIES
'   CORE_Csv, CORE_Parse. Arrays and scalars only; no workbook, UI, file or
'   COM access
'
' NOTES
'   None
'
' ORDER OF FINDINGS
'   Errors by file (loans.csv, loan_panel.csv, market_rates.csv, then
'   Controls_Totals), then line; warnings by file, line and code (D16). E12
'   and W01 are at line 0, with their keys in the "missing" and "gaps"
'   results
'
' AMOUNTS
'   Every amount is an exact Decimal (D17); no comparison rounds
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'Input files and the Controls_Totals table, as named in the findings
    Private Const LOANS_FILE        As String = "loans.csv"             'Loan register
    Private Const PANEL_FILE        As String = "loan_panel.csv"        'Monthly loan panel
    Private Const RATES_FILE        As String = "market_rates.csv"      'Market rates
    Private Const CONTROLS_FILE     As String = "Controls_Totals"       'Control totals of the workbook

    'Header line of the loan register
    Private Const LOANS_HEADER As String = "loan_id,segment,currency,origination_date,maturity_date,original_balance," & _
        "rate_type,fixed_until,reset_months,amortisation,payment_months,penalty_type,penalty_value,predecessor_id"

    'Header line of the loan panel
    Private Const PANEL_HEADER As String = "as_of_date,loan_id,balance,client_rate,scheduled_principal," & _
        "prepaid_principal,other_change,event"

    'Header line of the market rates
    Private Const RATES_HEADER      As String = "as_of_date,rate_id,currency,tenor_months,rate"

    'Reconciliation measures in the Controls_Totals column order (workbook
    'contract, D12, D13)
    Private Const MEASURES As String = "loans,balance,scheduled_principal,prepaid_partial,prepaid_full,other_change," & _
        "full_count,full_balance,maturity_count,maturity_balance,default_count,default_balance," & _
        "reneg_count,reneg_balance,sale_count,sale_balance"

    'Measures that are counts, and the terminal events
    Private Const COUNT_MEASURES    As String = "|loans|full_count|maturity_count|default_count|reneg_count|sale_count|"
    Private Const TERMINAL          As String = "|FULL|MATURITY|DEFAULT|RENEG|SALE|"
    Private Const SEP               As String = vbTab                   'Separator of joined records

    'Register fields (0-based)
    Private Const L_ID              As Long = 0                         'loan_id
    Private Const L_SEGMENT         As Long = 1                         'segment
    Private Const L_CURRENCY        As Long = 2                         'currency
    Private Const L_ORIGINATION     As Long = 3                         'origination_date
    Private Const L_MATURITY        As Long = 4                         'maturity_date
    Private Const L_BALANCE         As Long = 5                         'original_balance
    Private Const L_RATE_TYPE       As Long = 6                         'rate_type
    Private Const L_FIXED           As Long = 7                         'fixed_until
    Private Const L_RESET           As Long = 8                         'reset_months
    Private Const L_AMORTISATION    As Long = 9                         'amortisation
    Private Const L_PAYMENT         As Long = 10                        'payment_months
    Private Const L_PENALTY_TYPE    As Long = 11                        'penalty_type
    Private Const L_PENALTY_VALUE   As Long = 12                        'penalty_value
    Private Const L_PREDECESSOR     As Long = 13                        'predecessor_id

    'Panel fields (0-based)
    Private Const P_AS_OF           As Long = 0                         'as_of_date
    Private Const P_ID              As Long = 1                         'loan_id
    Private Const P_EVENT           As Long = 7                         'event

    'Market-rate fields (0-based)
    Private Const R_AS_OF           As Long = 0                         'as_of_date
    Private Const R_ID              As Long = 1                         'rate_id
    Private Const R_CURRENCY        As Long = 2                         'currency
    Private Const R_TENOR           As Long = 3                         'tenor_months
    Private Const R_RATE            As Long = 4                         'rate

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    'Register rows
    Private mLN                     As Long                             'Rows that passed E01
    Private mLLine()                As Long                             'Line of each row
    Private mLF()                   As Variant                          'Fields of each row
    Private mLOk()                  As Boolean                          'True while the row is valid
    Private mLOrig()                As Date                             'Origination date
    Private mLMat()                 As Date                             'Maturity date
    Private mLHasFixed()            As Boolean                          'True when fixed_until is given
    Private mLFixed()               As Date                             'Fixed-until date
    Private mLBal()                 As Variant                          'Original balance

    'Panel rows
    Private mPN                     As Long                             'Rows that passed E01
    Private mPLine()                As Long                             'Line of each row
    Private mPF()                   As Variant                          'Fields of each row
    Private mPOk()                  As Boolean                          'True while the row is valid
    Private mPInside()              As Boolean                          'True inside the data window
    Private mPAsOf()                As Date                             'As-of date
    Private mPBal()                 As Variant                          'Balance
    Private mPRate()                As Variant                          'Client rate
    Private mPSched()               As Variant                          'Scheduled principal
    Private mPPrepaid()             As Variant                          'Prepaid principal
    Private mPOther()               As Variant                          'Other change

    'Market-rate rows
    Private mRN                     As Long                             'Rows that passed E01
    Private mRLine()                As Long                             'Line of each row
    Private mRF()                   As Variant                          'Fields of each row
    Private mROk()                  As Boolean                          'True while the row is valid
    Private mRInside()              As Boolean                          'True inside the data window
    Private mRAsOf()                As Date                             'As-of date

    'Results, each a list of tab-joined records
    Private mErrors                 As Collection                       'Errors
    Private mWarnings               As Collection                       'Warnings
    Private mGaps                   As Collection                       'Missing months of a loan (W01)
    Private mMissing                As Collection                       'Missing extracts (E12)
    Private mLoanMonths             As Collection                       'Loan-month exposures
    Private mOutcomes               As Collection                       'Risk-set outcomes
    Private mDifferences            As Collection                       'Control-total differences (E17)
    Private mComparisons            As Collection                       'Control-total comparisons

    'Rows read after the header and rows outside the window, per file (1
    'loans, 2 panel, 3 rates)
    Private mRead(1 To 3)           As Long                             'Rows read after the header
    Private mOutside(1 To 3)        As Long                             'Rows outside the window

    'Reconciliation totals: key "as_of_date<TAB>segment<TAB>currency" ->
    'index into mTotal*
    Private mTotalIndex             As Collection                       'Index of each key
    Private mTotalN                 As Long                             'Number of keys
    Private mTotalCap               As Long                             'Allocated size of mTotal*
    Private mTotalKey()             As String                           'Key by index
    Private mTotalValue()           As Variant                          'The 16 measures by index

    'Comparison tolerance
    Private mTolerance              As Variant                          'Decision D9


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Function CORE_ReadImport( _
    ByRef LoansData() As Byte, _
    ByVal LoansLength As Long, _
    ByRef PanelData() As Byte, _
    ByVal PanelLength As Long, _
    ByRef RatesData() As Byte, _
    ByVal RatesLength As Long, _
    ByVal WindowStart As Date, _
    ByVal WindowEnd As Date, _
    ByVal Allowlist As Variant, _
    Optional ByVal ControlLines As Variant) As Long
'
'------------------------------------------------------------------------------
'                             VALIDATE ONE IMPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Validates one import and keeps its results in module state
'
' WHY THIS EXISTS
'   One call applies every rule of the data contract in the contract's
'   first-error order, so a caller cannot run the rules out of order
'
' INPUTS
'   LoansData
'     Bytes of loans.csv (0-based)
'
'   LoansLength
'     Number of bytes of LoansData to read
'
'   PanelData
'     Bytes of loan_panel.csv (0-based)
'
'   PanelLength
'     Number of bytes of PanelData to read
'
'   RatesData
'     Bytes of market_rates.csv (0-based)
'
'   RatesLength
'     Number of bytes of RatesData to read
'
'   WindowStart
'     First month end of the data window
'
'   WindowEnd
'     Last month end of the data window
'
'   Allowlist
'     0-based array of ISO currency codes
'
'   ControlLines
'     Optional 1-based array of the control-total lines, header first; a
'     header alone means no control totals (D13)
'
' RETURNS
'   The number of errors (0: accepted)
'
' BEHAVIOR
'   Clears the results of the previous import, then runs, in order: file
'   format (E01), single-row rules, dates, data window, duplicates,
'   references, loan histories, RENEG successors and missing extracts.
'   When the three files have no error, computes the reconciliation totals
'   and compares them with the control totals, if any (D13)
'
' ERROR POLICY
'   Findings are kept as results, not raised
'
' DEPENDENCIES
'   CORE_Csv, CORE_Parse, and the checks of this module
'
' NOTES
'   Read the results with CORE_ImportResult
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "CORE_Import.CORE_ReadImport"

    Dim Register            As Collection   'Register row by loan_id

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Clear the results of the previous import
        Set mErrors = New Collection
        Set mWarnings = New Collection
        Set mGaps = New Collection
        Set mMissing = New Collection
        Set mLoanMonths = New Collection
        Set mOutcomes = New Collection
        Set mDifferences = New Collection
        Set mComparisons = New Collection
        Set mTotalIndex = New Collection
        mTotalN = 0
        mTotalCap = 0
        mOutside(2) = 0
        mOutside(3) = 0
    'Set the comparison tolerance
        mTolerance = CDec(5) / CDec(1000)    'decision D9

'------------------------------------------------------------------------------
' VALIDATE ROWS
'------------------------------------------------------------------------------
    'Read the rows and apply the rules in the contract's first-error order
        LoadRows LoansData, LoansLength, PanelData, PanelLength, RatesData, RatesLength
        CheckSingleRows Allowlist
        CheckDates
        MarkWindow WindowStart, WindowEnd
        CheckDuplicates
        Set Register = RegisterIndex()
        CheckReferences Register
        CheckHistories Register, WindowEnd
        CheckSuccessors Register, WindowStart, WindowEnd
        CheckExtracts WindowStart, WindowEnd

'------------------------------------------------------------------------------
' RECONCILE TOTALS
'------------------------------------------------------------------------------
    'D13: totals and E17 only when the three files have no error
        If mErrors.Count = 0 Then
            ComputeTotals Register
            If Not IsMissing(ControlLines) Then
                If Not IsEmpty(ControlLines) Then CheckControls ControlLines
            End If
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the number of errors
        CORE_ReadImport = mErrors.Count

End Function

Public Function CORE_ImportResult(ByVal Kind As String) As Variant

'
'------------------------------------------------------------------------------
'                       READ A RESULT OF THE LAST IMPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns one kind of result of the last import as an array
'
' WHY THIS EXISTS
'   The results are kept as lists of records; callers need them as tables
'
' INPUTS
'   Kind
'     The kind of result, one of the kinds listed under RETURNS
'
' RETURNS
'   A 1-based (n x k) array, or Empty when there are none:
'     errors, warnings   file, line, code
'     gaps               loan_id, missing month end (ISO), sorted
'     missing            month end (ISO) of each E12
'     loan_months        loan_id, as_of_date (ISO), available, prepaid
'     outcomes           loan_id, start month end t-1 (ISO), outcome, and
'                        the loan's segment, currency and balance at t-1
'     totals             as_of_date, segment, currency, then the 16
'                        measures of Controls_Totals as decimal text; by key
'     differences        Controls_Totals line, key "date|segment|currency",
'                        measure (empty for an invalid row), one per E17
'     comparisons        as_of_date, segment, currency, measure, control,
'                        computed, control - computed, MATCH or DIFFER, for
'                        every measure of a key with a valid control row
'                        and a total; in key and measure order
'     counts             file, rows read after the header, rows accepted
'                        (valid, and inside the window for panel and
'                        rates), rows outside the window, loans (register
'                        rows, or distinct loans of the accepted panel
'                        rows; empty for market rates); one row per input
'                        file
'
' BEHAVIOR
'   Sorts the findings, the gaps, the totals and the differences; the other
'   kinds keep the order in which they were recorded
'
' ERROR POLICY
'   Raises vbObjectError + 1201 for an unknown kind
'
' DEPENDENCIES
'   Table, Sorted, TotalRows, CountRows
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
    Const PROC_NAME         As String = "CORE_Import.CORE_ImportResult"

    Dim Items               As Collection   'Records of an unsorted kind

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Build the table of the kind
        Select Case Kind
            Case "errors"
                CORE_ImportResult = Table(Sorted(mErrors, True), 3)
            Case "warnings"
                CORE_ImportResult = Table(Sorted(mWarnings, False), 3)
            Case "gaps"
                CORE_ImportResult = Table(Sorted(mGaps, False), 2)
            Case "missing"
                Set Items = mMissing
                CORE_ImportResult = Table(Items, 1)
            Case "loan_months"
                Set Items = mLoanMonths
                CORE_ImportResult = Table(Items, 4)
            Case "outcomes"
                Set Items = mOutcomes
                CORE_ImportResult = Table(Items, 6)
            Case "totals"
                CORE_ImportResult = Table(Sorted(TotalRows(), False), 19)
            Case "differences"
                CORE_ImportResult = Table(Sorted(mDifferences, True), 3)
            Case "comparisons"
                Set Items = mComparisons
                CORE_ImportResult = Table(Items, 8)
            Case "counts"
                CORE_ImportResult = Table(CountRows(), 5)
            Case Else
                Err.Raise vbObjectError + 1201, "CORE_Import", "Unknown result: " & Kind
        End Select

End Function

'
'------------------------------------------------------------------------------
'
'                              FILE FORMAT (E01)
'
'------------------------------------------------------------------------------
'

Private Sub LoadRows( _
    ByRef LoansData() As Byte, _
    ByVal LoansLength As Long, _
    ByRef PanelData() As Byte, _
    ByVal PanelLength As Long, _
    ByRef RatesData() As Byte, _
    ByVal RatesLength As Long)
'
'------------------------------------------------------------------------------
'                       READ THE ROWS OF THE THREE FILES
'------------------------------------------------------------------------------
' PURPOSE
'   Splits the three files into rows and sizes the row state
'
' WHY THIS EXISTS
'   Every later rule reads the rows that passed E01 from module state
'
' INPUTS
'   LoansData
'     Bytes of loans.csv (0-based)
'
'   LoansLength
'     Number of bytes of LoansData to read
'
'   PanelData
'     Bytes of loan_panel.csv (0-based)
'
'   PanelLength
'     Number of bytes of PanelData to read
'
'   RatesData
'     Bytes of market_rates.csv (0-based)
'
'   RatesLength
'     Number of bytes of RatesData to read
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Splits each file with SplitFile, sizes the parsed values of each row,
'   and marks every row that passed E01 as valid
'
' ERROR POLICY
'   E01 findings are recorded by SplitFile, not raised
'
' DEPENDENCIES
'   SplitFile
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
    Const PROC_NAME         As String = "CORE_Import.LoadRows"

    Dim I                   As Long         'Row index

'------------------------------------------------------------------------------
' SPLIT FILES
'------------------------------------------------------------------------------
    'Keep the rows of each file that pass E01
        mLN = SplitFile(LoansData, LoansLength, LOANS_FILE, LOANS_HEADER, mLLine, mLF)
        mPN = SplitFile(PanelData, PanelLength, PANEL_FILE, PANEL_HEADER, mPLine, mPF)
        mRN = SplitFile(RatesData, RatesLength, RATES_FILE, RATES_HEADER, mRLine, mRF)

'------------------------------------------------------------------------------
' SIZE ROW STATE
'------------------------------------------------------------------------------
    'Size the register values
        ReDim mLOk(0 To mLN)
        ReDim mLOrig(0 To mLN)
        ReDim mLMat(0 To mLN)
        ReDim mLHasFixed(0 To mLN)
        ReDim mLFixed(0 To mLN)
        ReDim mLBal(0 To mLN)
    'Size the panel values
        ReDim mPOk(0 To mPN)
        ReDim mPInside(0 To mPN)
        ReDim mPAsOf(0 To mPN)
        ReDim mPBal(0 To mPN)
        ReDim mPRate(0 To mPN)
        ReDim mPSched(0 To mPN)
        ReDim mPPrepaid(0 To mPN)
        ReDim mPOther(0 To mPN)
    'Size the market-rate values
        ReDim mROk(0 To mRN)
        ReDim mRInside(0 To mRN)
        ReDim mRAsOf(0 To mRN)

'------------------------------------------------------------------------------
' MARK VALID ROWS
'------------------------------------------------------------------------------
    'Every row that passed E01 starts valid
        For I = 1 To mLN
            mLOk(I) = True
        Next I
        For I = 1 To mPN
            mPOk(I) = True
        Next I
        For I = 1 To mRN
            mROk(I) = True
        Next I

End Sub

Private Function SplitFile( _
    ByRef Data() As Byte, _
    ByVal Length As Long, _
    ByVal FileName As String, _
    ByVal Header As String, _
    ByRef LineNo() As Long, _
    ByRef Fields() As Variant) As Long
'
'------------------------------------------------------------------------------
'                           SPLIT ONE FILE INTO ROWS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the rows of one file that pass E01, numbered by line
'
' WHY THIS EXISTS
'   The three files share the same file-format rule (E01)
'
' INPUTS
'   Data
'     Bytes of the file (0-based)
'
'   Length
'     Number of bytes of Data to read
'
'   FileName
'     Name of the file, as recorded in the findings
'
'   Header
'     The header line the file must start with
'
'   LineNo
'     Receives the line of each row, 1-based by row
'
'   Fields
'     Receives the fields of each row, 1-based by row
'
' RETURNS
'   The number of rows that pass E01
'
' BEHAVIOR
'   Records the rows read after the header, then E01 at line 1 for an empty
'   file or a header that differs (no rows are read), else E01 at each row
'   that is not ASCII or has the wrong number of fields
'
' ERROR POLICY
'   E01 findings are recorded, not raised
'
' DEPENDENCIES
'   CORE_SplitLines, CORE_SplitFields, AddError, FileRank, MaxOf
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
    Const PROC_NAME         As String = "CORE_Import.SplitFile"

    Dim Lines()             As String       'Lines of the file
    Dim Ascii()             As Boolean      'True for each ASCII line
    Dim N                   As Long         'Number of lines
    Dim I                   As Long         'Line index
    Dim F                   As Variant      'Fields of a line
    Dim Count               As Long         'Rows that pass E01
    Dim Width               As Long         'Number of header fields

'------------------------------------------------------------------------------
' SPLIT LINES
'------------------------------------------------------------------------------
    'Split the bytes into lines and clear the outputs
        N = CORE_SplitLines(Data, Length, Lines, Ascii)
        ReDim LineNo(0 To 0)
        ReDim Fields(0 To 0)
    'Record the rows read after the header
        mRead(FileRank(FileName)) = MaxOf(N - 1, 0)

'------------------------------------------------------------------------------
' VALIDATE HEADER
'------------------------------------------------------------------------------
    'Reject an empty file at line 1
        If N = 0 Then
            AddError FileName, 1, "E01"
            Exit Function
        End If
    'Reject a header that differs at line 1, reading no rows
        If Not Ascii(1) Or Lines(1) <> Header Then
            AddError FileName, 1, "E01"
            Exit Function
        End If

'------------------------------------------------------------------------------
' READ ROWS
'------------------------------------------------------------------------------
    'Keep each row with the width of the header, else record E01
        Width = UBound(Split(Header, ",")) + 1
        ReDim LineNo(0 To N)
        ReDim Fields(0 To N)
        For I = 2 To N
            F = CORE_SplitFields(Lines(I))
            If Not Ascii(I) Or UBound(F) + 1 <> Width Then
                AddError FileName, I, "E01"
            Else
                Count = Count + 1
                LineNo(Count) = I
                Fields(Count) = F
            End If
        Next I

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the number of rows kept
        SplitFile = Count

End Function

'
'------------------------------------------------------------------------------
'
'                  SINGLE-ROW RULES E03, E02, E04, E06, E07, E09
'
'------------------------------------------------------------------------------
'

Private Sub CheckSingleRows(ByVal Allowlist As Variant)

'
'------------------------------------------------------------------------------
'                          APPLY THE SINGLE-ROW RULES
'------------------------------------------------------------------------------
' PURPOSE
'   Applies the single-row rules to every row of the three files and fails
'   each row at its first error
'
' INPUTS
'   Allowlist
'     0-based array of ISO currency codes
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim I                   As Long         'Row index
    Dim Code                As String       'First error of a row, or empty

'------------------------------------------------------------------------------
' CHECK ROWS
'------------------------------------------------------------------------------
    'Check the register rows
        For I = 1 To mLN
            Code = LoanRowError(I, Allowlist)
            If Len(Code) > 0 Then FailLoan I, Code
        Next I
    'Check the panel rows
        For I = 1 To mPN
            Code = PanelRowError(I)
            If Len(Code) > 0 Then FailPanel I, Code
        Next I
    'Check the market-rate rows
        For I = 1 To mRN
            Code = RateRowError(I, Allowlist)
            If Len(Code) > 0 Then FailRate I, Code
        Next I

End Sub

Private Function LoanRowError(ByVal I As Long, ByVal Allowlist As Variant) As String

'
'------------------------------------------------------------------------------
'                    FIND THE FIRST ERROR OF A REGISTER ROW
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the first single-row error of register row I, and keeps its
'   parsed dates and balance
'
' WHY THIS EXISTS
'   The data contract checks a register row in a fixed order: E03, E02,
'   E04, E06, E07
'
' INPUTS
'   I
'     Register row
'
'   Allowlist
'     0-based array of ISO currency codes
'
' RETURNS
'   The code of the first error, or an empty string when the row passes
'
' BEHAVIOR
'   E03 for a required field that is empty, or a field that the rate type
'   or the penalty type requires or forbids; E02 for a date that does not
'   parse; E04 for an invalid identifier, currency, balance, predecessor,
'   reset period or penalty value; E06 for an unknown code; E07 for a
'   currency outside the allowlist
'
' ERROR POLICY
'   None; the error is returned
'
' DEPENDENCIES
'   CORE_ParseDate, CORE_IsId, CORE_IsCurrency, CORE_ParseDecimal,
'   CORE_IsPositiveInteger, CORE_IsCode, InList
'
' NOTES
'   The parsed values are kept in mLOrig, mLMat, mLHasFixed, mLFixed and
'   mLBal as each one passes
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "CORE_Import.LoanRowError"

    Dim F                   As Variant      'Fields of the row
    Dim RateType            As String       'rate_type
    Dim Penalty             As String       'penalty_type
    Dim D                   As Date         'Parsed date
    Dim V                   As Variant      'Parsed decimal
    Dim K                   As Variant      'Required field

'------------------------------------------------------------------------------
' CHECK REQUIRED FIELDS (E03)
'------------------------------------------------------------------------------
    'Require the fields every row has
        F = mLF(I)
        For Each K In Array(L_ID, L_SEGMENT, L_CURRENCY, L_ORIGINATION, L_MATURITY, L_BALANCE, L_RATE_TYPE, _
            L_AMORTISATION, L_PAYMENT, L_PENALTY_TYPE)
            If Len(F(K)) = 0 Then
                LoanRowError = "E03"
                Exit Function
            End If
        Next K
    'Require or forbid the fields of the rate type
        RateType = F(L_RATE_TYPE)
        Penalty = F(L_PENALTY_TYPE)
        If RateType = "RESET" And Len(F(L_FIXED)) = 0 Then
            LoanRowError = "E03"
            Exit Function
        End If
        If (RateType = "FIXED" Or RateType = "FLOAT") And Len(F(L_FIXED)) > 0 Then
            LoanRowError = "E03"
            Exit Function
        End If
        If (RateType = "RESET" Or RateType = "FLOAT") And Len(F(L_RESET)) = 0 Then
            LoanRowError = "E03"
            Exit Function
        End If
        If RateType = "FIXED" And Len(F(L_RESET)) > 0 Then
            LoanRowError = "E03"
            Exit Function
        End If
    'Require or forbid the penalty value of the penalty type
        If Penalty = "NONE" And Len(F(L_PENALTY_VALUE)) > 0 Then
            LoanRowError = "E03"
            Exit Function
        End If
        If (Penalty = "PCT" Or Penalty = "MONTHS_INTEREST") And Len(F(L_PENALTY_VALUE)) = 0 Then
            LoanRowError = "E03"
            Exit Function
        End If

'------------------------------------------------------------------------------
' PARSE DATES (E02)
'------------------------------------------------------------------------------
    'Parse the origination and maturity dates
        If Not CORE_ParseDate(F(L_ORIGINATION), D) Then
            LoanRowError = "E02"
            Exit Function
        End If
        mLOrig(I) = D
        If Not CORE_ParseDate(F(L_MATURITY), D) Then
            LoanRowError = "E02"
            Exit Function
        End If
        mLMat(I) = D
    'Parse the fixed-until date when given
        If Len(F(L_FIXED)) > 0 Then
            If Not CORE_ParseDate(F(L_FIXED), D) Then
                LoanRowError = "E02"
                Exit Function
            End If
            mLHasFixed(I) = True
            mLFixed(I) = D
        End If

'------------------------------------------------------------------------------
' CHECK VALUES (E04)
'------------------------------------------------------------------------------
    'Check the identifier and the currency
        If Not CORE_IsId(F(L_ID)) Or Not CORE_IsCurrency(F(L_CURRENCY)) Then
            LoanRowError = "E04"
            Exit Function
        End If
    'Require a positive original balance
        If Not CORE_ParseDecimal(F(L_BALANCE), 4, V) Then
            LoanRowError = "E04"
            Exit Function
        End If
        If V <= 0 Then
            LoanRowError = "E04"
            Exit Function
        End If
        mLBal(I) = V
    'Check the predecessor and the reset period when given
        If Len(F(L_PREDECESSOR)) > 0 And Not CORE_IsId(F(L_PREDECESSOR)) Then
            LoanRowError = "E04"
            Exit Function
        End If
        If Len(F(L_RESET)) > 0 And Not CORE_IsPositiveInteger(F(L_RESET)) Then
            LoanRowError = "E04"
            Exit Function
        End If
    'Require a penalty value that parses and is not negative, when given
        If Len(F(L_PENALTY_VALUE)) > 0 Then
            If Not CORE_ParseDecimal(F(L_PENALTY_VALUE), 8, V) Then
                LoanRowError = "E04"
                Exit Function
            End If
            If V < 0 Then
                LoanRowError = "E04"
                Exit Function
            End If
        End If

'------------------------------------------------------------------------------
' CHECK CODES (E06, E07)
'------------------------------------------------------------------------------
    'Require known codes
        If Not CORE_IsCode("segment", F(L_SEGMENT)) Or Not CORE_IsCode("rate_type", RateType) _
            Or Not CORE_IsCode("amortisation", F(L_AMORTISATION)) Or Not CORE_IsCode("payment_months", F(L_PAYMENT)) _
            Or Not CORE_IsCode("penalty_type", Penalty) Then
            LoanRowError = "E06"
            Exit Function
        End If
    'Require a currency of the allowlist
        If Not InList(F(L_CURRENCY), Allowlist) Then LoanRowError = "E07"

End Function

Private Function PanelRowError(ByVal I As Long) As String

'
'------------------------------------------------------------------------------
'                     FIND THE FIRST ERROR OF A PANEL ROW
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the first single-row error of panel row I, and keeps its parsed
'   date and amounts
'
' WHY THIS EXISTS
'   The data contract checks a panel row in a fixed order: E03, E02, E04,
'   E06, E09
'
' INPUTS
'   I
'     Panel row
'
' RETURNS
'   The code of the first error, or an empty string when the row passes
'
' BEHAVIOR
'   E03 for an empty field; E02 for an as_of_date that does not parse or is
'   not a month end; E04 for an invalid identifier, an amount that does not
'   parse or a client rate outside -5% to 50%; E06 for an unknown event;
'   E09 for a negative balance, scheduled or prepaid principal
'
' ERROR POLICY
'   None; the error is returned
'
' DEPENDENCIES
'   CORE_ParseDate, CORE_IsMonthEnd, CORE_IsId, CORE_ParseDecimal,
'   CORE_IsCode
'
' NOTES
'   The parsed values are kept in mPAsOf, mPBal, mPRate, mPSched,
'   mPPrepaid and mPOther as each one passes
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "CORE_Import.PanelRowError"

    Dim F                   As Variant      'Fields of the row
    Dim K                   As Long         'Field index
    Dim D                   As Date         'Parsed date
    Dim V                   As Variant      'Parsed decimal

'------------------------------------------------------------------------------
' CHECK REQUIRED FIELDS (E03)
'------------------------------------------------------------------------------
    'Require every field
        F = mPF(I)
        For K = 0 To 7
            If Len(F(K)) = 0 Then
                PanelRowError = "E03"
                Exit Function
            End If
        Next K

'------------------------------------------------------------------------------
' PARSE DATE (E02)
'------------------------------------------------------------------------------
    'Require a month-end as_of_date
        If Not CORE_ParseDate(F(P_AS_OF), D) Then
            PanelRowError = "E02"
            Exit Function
        End If
        If Not CORE_IsMonthEnd(D) Then
            PanelRowError = "E02"
            Exit Function
        End If
        mPAsOf(I) = D

'------------------------------------------------------------------------------
' CHECK VALUES (E04)
'------------------------------------------------------------------------------
    'Check the identifier
        If Not CORE_IsId(F(P_ID)) Then
            PanelRowError = "E04"
            Exit Function
        End If
    'Parse the balance, client rate, scheduled and prepaid principal and
    'other change
        If Not CORE_ParseDecimal(F(2), 4, V) Then
            PanelRowError = "E04"
            Exit Function
        End If
        mPBal(I) = V
        If Not CORE_ParseDecimal(F(3), 8, V) Then
            PanelRowError = "E04"
            Exit Function
        End If
        mPRate(I) = V
        If Not CORE_ParseDecimal(F(4), 4, V) Then
            PanelRowError = "E04"
            Exit Function
        End If
        mPSched(I) = V
        If Not CORE_ParseDecimal(F(5), 4, V) Then
            PanelRowError = "E04"
            Exit Function
        End If
        mPPrepaid(I) = V
        If Not CORE_ParseDecimal(F(6), 4, V) Then
            PanelRowError = "E04"
            Exit Function
        End If
        mPOther(I) = V
    'Require a client rate from -5% to 50%
        If mPRate(I) < CDec(-5) / CDec(100) Or mPRate(I) > CDec(50) / CDec(100) Then
            PanelRowError = "E04"
            Exit Function
        End If

'------------------------------------------------------------------------------
' CHECK EVENT AND SIGNS (E06, E09)
'------------------------------------------------------------------------------
    'Require a known event
        If Not CORE_IsCode("event", F(P_EVENT)) Then
            PanelRowError = "E06"
            Exit Function
        End If
    'Reject a negative balance, scheduled or prepaid principal
        If mPBal(I) < 0 Or mPSched(I) < 0 Or mPPrepaid(I) < 0 Then PanelRowError = "E09"

End Function

Private Function RateRowError(ByVal I As Long, ByVal Allowlist As Variant) As String

'
'------------------------------------------------------------------------------
'                  FIND THE FIRST ERROR OF A MARKET-RATE ROW
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the first single-row error of market-rate row I, and keeps its
'   parsed date
'
' WHY THIS EXISTS
'   The data contract checks a market-rate row in a fixed order: E03, E02,
'   E04, E07
'
' INPUTS
'   I
'     Market-rate row
'
'   Allowlist
'     0-based array of ISO currency codes
'
' RETURNS
'   The code of the first error, or an empty string when the row passes
'
' BEHAVIOR
'   E03 for an empty field; E02 for an as_of_date that does not parse or is
'   not a month end; E04 for an invalid identifier, currency or tenor, or a
'   rate that does not parse or is outside -5% to 25%; E07 for a currency
'   outside the allowlist
'
' ERROR POLICY
'   None; the error is returned
'
' DEPENDENCIES
'   CORE_ParseDate, CORE_IsMonthEnd, CORE_IsId, CORE_IsCurrency,
'   CORE_IsPositiveInteger, CORE_ParseDecimal, InList
'
' NOTES
'   The parsed date is kept in mRAsOf
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "CORE_Import.RateRowError"

    Dim F                   As Variant      'Fields of the row
    Dim K                   As Long         'Field index
    Dim D                   As Date         'Parsed date
    Dim V                   As Variant      'Parsed rate

'------------------------------------------------------------------------------
' CHECK REQUIRED FIELDS (E03)
'------------------------------------------------------------------------------
    'Require every field
        F = mRF(I)
        For K = 0 To 4
            If Len(F(K)) = 0 Then
                RateRowError = "E03"
                Exit Function
            End If
        Next K

'------------------------------------------------------------------------------
' PARSE DATE (E02)
'------------------------------------------------------------------------------
    'Require a month-end as_of_date
        If Not CORE_ParseDate(F(R_AS_OF), D) Then
            RateRowError = "E02"
            Exit Function
        End If
        If Not CORE_IsMonthEnd(D) Then
            RateRowError = "E02"
            Exit Function
        End If
        mRAsOf(I) = D

'------------------------------------------------------------------------------
' CHECK VALUES (E04, E07)
'------------------------------------------------------------------------------
    'Check the identifier, the currency and the tenor
        If Not CORE_IsId(F(R_ID)) Or Not CORE_IsCurrency(F(R_CURRENCY)) Or Not CORE_IsPositiveInteger(F(R_TENOR)) Then
            RateRowError = "E04"
            Exit Function
        End If
    'Require a rate from -5% to 25%
        If Not CORE_ParseDecimal(F(R_RATE), 8, V) Then
            RateRowError = "E04"
            Exit Function
        End If
        If V < CDec(-5) / CDec(100) Or V > CDec(25) / CDec(100) Then
            RateRowError = "E04"
            Exit Function
        End If
    'Require a currency of the allowlist
        If Not InList(F(R_CURRENCY), Allowlist) Then RateRowError = "E07"

End Function

'
'------------------------------------------------------------------------------
'
'                    E11, DATA WINDOW (W04), E05, E08
'
'------------------------------------------------------------------------------
'

Private Sub CheckDates()

'
'------------------------------------------------------------------------------
'                      CHECK THE ORDER OF THE DATES (E11)
'------------------------------------------------------------------------------
' PURPOSE
'   Records E11 for register rows, then for panel rows dated before their
'   loan's origination month end
'
' WHY THIS EXISTS
'   A loan must mature after it starts, with any fixed-until date in
'   between, and the panel cannot report a loan before it exists
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Fails a register row whose maturity is not after its origination, or
'   whose fixed-until date is not strictly between them. Then fails a panel
'   row dated before the origination month end of its loan
'
' ERROR POLICY
'   E11 findings are recorded, not raised
'
' DEPENDENCIES
'   RegisterIndex, Lookup, CORE_MonthEnd, FailLoan, FailPanel
'
' NOTES
'   The panel check uses the register as it stood after the single-row
'   rules (the last row of a duplicated loan_id), and skips a loan whose
'   register row has itself failed
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "CORE_Import.CheckDates"

    Dim I                   As Long         'Row index
    Dim Loans               As Collection   'Register row by loan_id
    Dim J                   As Long         'Register row of a panel row

'------------------------------------------------------------------------------
' CHECK REGISTER DATES
'------------------------------------------------------------------------------
    'Index the register rows still valid
        Set Loans = RegisterIndex()
    'Require origination < fixed-until < maturity
        For I = 1 To mLN
            If mLOk(I) Then
                If mLMat(I) <= mLOrig(I) Then
                    FailLoan I, "E11"
                ElseIf mLHasFixed(I) Then
                    If Not (mLOrig(I) < mLFixed(I) And mLFixed(I) < mLMat(I)) Then FailLoan I, "E11"
                End If
            End If
        Next I

'------------------------------------------------------------------------------
' CHECK PANEL DATES
'------------------------------------------------------------------------------
    'Reject a panel row before the origination month end of a valid loan
        For I = 1 To mPN
            If mPOk(I) Then
                J = Lookup(Loans, mPF(I)(P_ID))
                If J > 0 Then
                    If mLOk(J) Then
                        If mPAsOf(I) < CORE_MonthEnd(mLOrig(J)) Then FailPanel I, "E11"
                    End If
                End If
            End If
        Next I

End Sub

Private Sub MarkWindow(ByVal WindowStart As Date, ByVal WindowEnd As Date)

'
'------------------------------------------------------------------------------
'                     MARK THE ROWS INSIDE THE DATA WINDOW
'------------------------------------------------------------------------------
' PURPOSE
'   Marks the valid panel and market-rate rows inside the data window, and
'   records W04 and the count of each row outside it
'
' WHY THIS EXISTS
'   The later rules, the totals and the outcomes read only the rows inside
'   the window
'
' INPUTS
'   WindowStart
'     First month end of the data window
'
'   WindowEnd
'     Last month end of the data window
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   A valid row dated from WindowStart to WindowEnd is marked inside;
'   any other valid row gets W04 and adds to the count outside the window
'   of its file
'
' ERROR POLICY
'   W04 findings are recorded, not raised
'
' DEPENDENCIES
'   AddWarning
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
    Const PROC_NAME         As String = "CORE_Import.MarkWindow"

    Dim I                   As Long         'Row index

'------------------------------------------------------------------------------
' MARK ROWS
'------------------------------------------------------------------------------
    'Mark the panel rows
        For I = 1 To mPN
            If mPOk(I) Then
                If mPAsOf(I) >= WindowStart And mPAsOf(I) <= WindowEnd Then
                    mPInside(I) = True
                Else
                    AddWarning PANEL_FILE, mPLine(I), "W04"
                    mOutside(2) = mOutside(2) + 1
                End If
            End If
        Next I
    'Mark the market-rate rows
        For I = 1 To mRN
            If mROk(I) Then
                If mRAsOf(I) >= WindowStart And mRAsOf(I) <= WindowEnd Then
                    mRInside(I) = True
                Else
                    AddWarning RATES_FILE, mRLine(I), "W04"
                    mOutside(3) = mOutside(3) + 1
                End If
            End If
        Next I

End Sub

Private Sub CheckDuplicates()

'
'------------------------------------------------------------------------------
'                          FIND DUPLICATED KEYS (E05)
'------------------------------------------------------------------------------
' PURPOSE
'   Records E05 among the rows that passed the earlier rules, in line order
'   (D16)
'
' WHY THIS EXISTS
'   Each loan_id appears once in the register, and each as_of_date and
'   identifier once in the panel and in the market rates
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   For each file, keeps the first row of each key and fails every later
'   one; panel and market-rate rows count only inside the data window
'
' ERROR POLICY
'   E05 findings are recorded, not raised
'
' DEPENDENCIES
'   KeyOf, Lookup, FailLoan, FailPanel, FailRate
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
    Const PROC_NAME         As String = "CORE_Import.CheckDuplicates"

    Dim Seen                As Collection   'First row by key
    Dim I                   As Long         'Row index
    Dim K                   As String       'Key of a row

'------------------------------------------------------------------------------
' CHECK REGISTER
'------------------------------------------------------------------------------
    'One row per loan_id
        Set Seen = New Collection
        For I = 1 To mLN
            If mLOk(I) Then
                K = KeyOf(mLF(I)(L_ID))
                If Lookup(Seen, K, True) > 0 Then
                    FailLoan I, "E05"
                Else
                    Seen.Add I, K
                End If
            End If
        Next I

'------------------------------------------------------------------------------
' CHECK PANEL
'------------------------------------------------------------------------------
    'One row per as_of_date and loan_id inside the window
        Set Seen = New Collection
        For I = 1 To mPN
            If mPInside(I) And mPOk(I) Then
                K = KeyOf(mPF(I)(P_AS_OF) & SEP & mPF(I)(P_ID))
                If Lookup(Seen, K, True) > 0 Then
                    FailPanel I, "E05"
                Else
                    Seen.Add I, K
                End If
            End If
        Next I

'------------------------------------------------------------------------------
' CHECK MARKET RATES
'------------------------------------------------------------------------------
    'One row per as_of_date and rate_id inside the window
        Set Seen = New Collection
        For I = 1 To mRN
            If mRInside(I) And mROk(I) Then
                K = KeyOf(mRF(I)(R_AS_OF) & SEP & mRF(I)(R_ID))
                If Lookup(Seen, K, True) > 0 Then
                    FailRate I, "E05"
                Else
                    Seen.Add I, K
                End If
            End If
        Next I

End Sub

Private Sub CheckReferences(ByVal Register As Collection)

'
'------------------------------------------------------------------------------
'                          CHECK THE REFERENCES (E08)
'------------------------------------------------------------------------------
' PURPOSE
'   Records E08 for a reference that does not resolve
'
' WHY THIS EXISTS
'   A predecessor and a panel loan_id must name a register loan, and every
'   row of a rate series must have the same currency and tenor
'
' INPUTS
'   Register
'     Register row by loan_id, from RegisterIndex
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Fails a register row whose predecessor is not in the register, a panel
'   row inside the window whose loan_id is not in the register, and a
'   market-rate row inside the window whose currency or tenor differs from
'   the first row of its rate_id
'
' ERROR POLICY
'   E08 findings are recorded, not raised
'
' DEPENDENCIES
'   Lookup, KeyOf, FailLoan, FailPanel, FailRate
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
    Const PROC_NAME         As String = "CORE_Import.CheckReferences"

    Dim I                   As Long         'Row index
    Dim Pred                As String       'predecessor_id of a register row
    Dim Series              As Collection   'First row of each rate_id
    Dim K                   As String       'Key of a rate_id
    Dim J                   As Long         'First row of a series

'------------------------------------------------------------------------------
' CHECK LOANS
'------------------------------------------------------------------------------
    'Require a predecessor in the register
        For I = 1 To mLN
            If mLOk(I) Then
                Pred = mLF(I)(L_PREDECESSOR)
                If Len(Pred) > 0 Then
                    If Lookup(Register, Pred) = 0 Then FailLoan I, "E08"
                End If
            End If
        Next I
    'Require the loan of each panel row in the register
        For I = 1 To mPN
            If mPInside(I) And mPOk(I) Then
                If Lookup(Register, mPF(I)(P_ID)) = 0 Then FailPanel I, "E08"
            End If
        Next I

'------------------------------------------------------------------------------
' CHECK RATE SERIES
'------------------------------------------------------------------------------
    'Require the currency and tenor of the first row of each rate_id
        Set Series = New Collection    'rate_id -> first row of the series
        For I = 1 To mRN
            If mRInside(I) And mROk(I) Then
                K = KeyOf(mRF(I)(R_ID))
                J = Lookup(Series, K, True)
                If J = 0 Then
                    Series.Add I, K
                ElseIf mRF(J)(R_CURRENCY) <> mRF(I)(R_CURRENCY) Or mRF(J)(R_TENOR) <> mRF(I)(R_TENOR) Then
                    FailRate I, "E08"
                End If
            End If
        Next I

End Sub

'
'------------------------------------------------------------------------------
'
'           LOAN HISTORIES: E14, E10, E13, E15, W01, W02, W03, W05
'
'------------------------------------------------------------------------------
'

Private Sub CheckHistories(ByVal Register As Collection, ByVal WindowEnd As Date)

'
'------------------------------------------------------------------------------
'                        CHECK THE HISTORY OF EACH LOAN
'------------------------------------------------------------------------------
' PURPOSE
'   Groups the panel rows still valid by loan in date order, then checks
'   the history and records the outcomes of each loan
'
' WHY THIS EXISTS
'   The history rules, exposures and outcomes read the rows of one loan in
'   date order
'
' INPUTS
'   Register
'     Register row by loan_id, from RegisterIndex
'
'   WindowEnd
'     Last month end of the data window
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sorts the valid panel rows inside the window by loan_id, as_of_date and
'   line, then calls CheckHistory and RecordOutcomes once per loan
'
' ERROR POLICY
'   Findings are recorded by CheckHistory, not raised
'
' DEPENDENCIES
'   KeyOf, CORE_SortedOrder, LoanOfKey, RowOfKey, Lookup, CheckHistory,
'   RecordOutcomes, MaxOf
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
    Const PROC_NAME         As String = "CORE_Import.CheckHistories"

    Dim Keys()              As String       'Sort key of each row: loan, date, line
    Dim Order               As Variant      'Key positions in key order
    Dim N                   As Long         'Number of keys
    Dim I                   As Long         'Row or key index
    Dim First               As Long         'First key of the current loan
    Dim Rows()              As Long         'Panel rows of the current loan
    Dim K                   As Long         'Key index within a loan
    Dim Last                As Boolean      'True at the last key of a loan
    Dim Loan                As Long         'Register row of the loan

'------------------------------------------------------------------------------
' SORT ROWS
'------------------------------------------------------------------------------
    'Build a sort key for each valid panel row inside the window
        ReDim Keys(1 To MaxOf(mPN, 1))
        For I = 1 To mPN
            If mPInside(I) And mPOk(I) Then
                N = N + 1
                Keys(N) = KeyOf(mPF(I)(P_ID)) & "|" & Format$(CLng(mPAsOf(I)), "0000000") & "|" & _
                    Format$(I, "0000000000")
            End If
        Next I
    'Stop without rows
        If N = 0 Then Exit Sub
    'Sort the keys
        Order = CORE_SortedOrder(Keys, N)

'------------------------------------------------------------------------------
' CHECK EACH LOAN
'------------------------------------------------------------------------------
    'Check the rows of each loan at its last key
        First = 1
        For I = 1 To N
            If I = N Then
                Last = True
            Else
                Last = (LoanOfKey(Keys(Order(I + 1))) <> LoanOfKey(Keys(Order(I))))
            End If
            If Last Then
                ReDim Rows(1 To I - First + 1)
                For K = First To I
                    Rows(K - First + 1) = RowOfKey(Keys(Order(K)))
                Next K
                Loan = Lookup(Register, mPF(Rows(1))(P_ID))
                CheckHistory Loan, Rows, WindowEnd
                RecordOutcomes Loan, Rows, WindowEnd
                First = I + 1
            End If
        Next I

End Sub

Private Sub CheckHistory(ByVal Loan As Long, ByRef Rows() As Long, ByVal WindowEnd As Date)

'
'------------------------------------------------------------------------------
'                        CHECK THE HISTORY OF ONE LOAN
'------------------------------------------------------------------------------
' PURPOSE
'   Applies the history rules to the panel rows of one loan, and records
'   its loan-month exposures and history warnings
'
' WHY THIS EXISTS
'   Each row of a loan is checked against the balance it opens with, which
'   comes from the row before it or from the register
'
' INPUTS
'   Loan
'     Register row of the loan
'
'   Rows
'     Panel rows of the loan in date order
'
'   WindowEnd
'     Last month end of the data window
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   For each row, in order:
'     - E14 for an event that does not match the amounts
'     - E10 for a row after a terminal event
'     - E13 when the balance does not roll forward from the opening
'       balance within the tolerance
'     - E15 when the prepaid principal exceeds what was available, also on
'       a first row in the origination month (D16)
'     - a loan-month exposure for a NONE, PARTIAL or FULL row with an
'       amount available, after the first row and before maturity
'     - W03 for an other change, W05 for a balance after maturity, and W01
'       at line 0 for each missing month before the row
'   Then W02 when the history ends before the window end without a
'   terminal event
'
' ERROR POLICY
'   Findings are recorded, not raised
'
' DEPENDENCIES
'   EventConsistent, Positive, CORE_MonthEnd, CORE_PreviousMonthEnd,
'   CORE_DecimalText, CORE_IsoDate, FailPanel, AddWarning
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
    Const PROC_NAME         As String = "CORE_Import.CheckHistory"

    Dim MaturityEnd         As Date         'Maturity month end of the loan
    Dim TerminalSeen        As Boolean      'True after a terminal event
    Dim Prev                As Long         'Previous panel row, 0 for none
    Dim R                   As Long         'Current panel row
    Dim I                   As Long         'Position in Rows
    Dim Opening             As Variant      'Opening balance of the row
    Dim HasOpening          As Boolean      'True when the opening balance is known
    Dim Available           As Variant      'Principal available to prepay
    Dim Month               As Date         'Missing month end
    Dim Ev                  As String       'Event of the row

'------------------------------------------------------------------------------
' CHECK ROWS
'------------------------------------------------------------------------------
    'Read the maturity month end of the loan
        MaturityEnd = CORE_MonthEnd(mLMat(Loan))
    'Check each row against its opening balance
        For I = LBound(Rows) To UBound(Rows)
            R = Rows(I)
            HasOpening = False
            If Prev > 0 Then
                If mPAsOf(Prev) = CORE_PreviousMonthEnd(mPAsOf(R)) Then
                    Opening = mPBal(Prev)
                    HasOpening = True
                End If
            ElseIf mPAsOf(R) = CORE_MonthEnd(mLOrig(Loan)) Then
                Opening = mLBal(Loan)
                HasOpening = True
            End If
            Ev = mPF(R)(P_EVENT)
            If Not EventConsistent(Ev, R, HasOpening, Opening, MaturityEnd) Then
                FailPanel R, "E14"
            ElseIf TerminalSeen Then
                FailPanel R, "E10"
            ElseIf HasOpening Then
                If Abs(mPBal(R) - (Opening - mPSched(R) - mPPrepaid(R) + mPOther(R))) > mTolerance Then
                    FailPanel R, "E13"
                ElseIf mPPrepaid(R) > Opening - mPSched(R) + Positive(mPOther(R)) Then
                    FailPanel R, "E15"    'also on a first row in the origination month (D16)
                End If
            End If
            If Prev > 0 And HasOpening Then
                If Opening > 0 And mPAsOf(Prev) < MaturityEnd Then
                    Available = Opening - mPSched(R) + Positive(mPOther(R))
                    If Available > 0 And (Ev = "NONE" Or Ev = "PARTIAL" Or Ev = "FULL") Then
                        mLoanMonths.Add Join(Array(mPF(R)(P_ID), mPF(R)(P_AS_OF), CORE_DecimalText(Available), _
                            CORE_DecimalText(mPPrepaid(R))), SEP)
                    End If
                End If
            End If
            If mPOther(R) <> 0 Then AddWarning PANEL_FILE, mPLine(R), "W03"
            If mPBal(R) > 0 And mPAsOf(R) > MaturityEnd Then AddWarning PANEL_FILE, mPLine(R), "W05"
            If Prev > 0 And mPOk(R) Then
                Month = CORE_PreviousMonthEnd(mPAsOf(R))
                Do While Month > mPAsOf(Prev)
                    AddWarning PANEL_FILE, 0, "W01"    'at the missing month: line 0 (D16)
                    mGaps.Add mPF(R)(P_ID) & SEP & CORE_IsoDate(Month)
                    Month = CORE_PreviousMonthEnd(Month)
                Loop
            End If
            If InStr(1, TERMINAL, "|" & Ev & "|", vbBinaryCompare) > 0 Then TerminalSeen = True
            Prev = R
        Next I

'------------------------------------------------------------------------------
' CHECK THE END OF THE HISTORY
'------------------------------------------------------------------------------
    'W02 for a history that ends early without a terminal event
        If Prev > 0 And Not TerminalSeen And mPAsOf(Prev) < WindowEnd Then
            AddWarning PANEL_FILE, mPLine(Prev), "W02"
        End If

End Sub

Private Function EventConsistent( _
    ByVal Ev As String, _
    ByVal R As Long, _
    ByVal HasOpening As Boolean, _
    ByVal Opening As Variant, _
    ByVal MaturityEnd As Date) As Boolean
'
'------------------------------------------------------------------------------
'                   CHECK AN EVENT AGAINST THE AMOUNTS (E14)
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when the event of panel row R matches its amounts
'
' RETURNS
'   True when consistent: NONE without prepayment and with a balance;
'   PARTIAL with both; FULL with prepayment, no balance and before
'   maturity; MATURITY without balance at the maturity month end; DEFAULT
'   and SALE without prepayment; RENEG without prepayment or balance, with
'   an opening balance whose remainder after the scheduled principal is
'   transferred as other change
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
    'Compare the amounts with the event
        Select Case Ev
            Case "NONE"
                EventConsistent = (mPPrepaid(R) = 0 And mPBal(R) > 0)
            Case "PARTIAL"
                EventConsistent = (mPPrepaid(R) > 0 And mPBal(R) > 0)
            Case "FULL"
                EventConsistent = (mPPrepaid(R) > 0 And mPBal(R) = 0 And mPAsOf(R) < MaturityEnd)
            Case "MATURITY"
                EventConsistent = (mPBal(R) = 0 And mPAsOf(R) = MaturityEnd)
            Case "DEFAULT", "SALE"
                EventConsistent = (mPPrepaid(R) = 0)
            Case Else    'RENEG
                If mPPrepaid(R) <> 0 Or mPBal(R) <> 0 Or Not HasOpening Then Exit Function
                EventConsistent = (mPSched(R) <= Opening And mPOther(R) = -(Opening - mPSched(R)))
        End Select

End Function

Private Sub RecordOutcomes(ByVal Loan As Long, ByRef Rows() As Long, ByVal WindowEnd As Date)

'
'------------------------------------------------------------------------------
'                       RECORD THE OUTCOMES OF ONE LOAN
'------------------------------------------------------------------------------
' PURPOSE
'   Records one outcome per loan-month starting at a non-terminal row still
'   valid
'
' WHY THIS EXISTS
'   The risk set needs the outcome of every loan-month, also when the next
'   month is missing or outside the window
'
' INPUTS
'   Loan
'     Register row of the loan
'
'   Rows
'     Panel rows of the loan in date order
'
'   WindowEnd
'     Last month end of the data window
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   The outcome of a row is PAST_MATURITY from the maturity month end,
'   END_OF_WINDOW at the window end, CENSORED for the last valid row, the
'   event of the next row when it is the next month end, else GAP
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   CORE_MonthEnd, CORE_NextMonthEnd, CORE_DecimalText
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
    Const PROC_NAME         As String = "CORE_Import.RecordOutcomes"

    Dim Valid()             As Long         'Panel rows still valid
    Dim N                   As Long         'Number of valid rows
    Dim I                   As Long         'Position in Rows or Valid
    Dim R                   As Long         'Panel row
    Dim MaturityEnd         As Date         'Maturity month end of the loan
    Dim Outcome             As String       'Outcome of the loan-month

'------------------------------------------------------------------------------
' SELECT VALID ROWS
'------------------------------------------------------------------------------
    'Keep the rows still valid
        ReDim Valid(1 To UBound(Rows) - LBound(Rows) + 1)
        For I = LBound(Rows) To UBound(Rows)
            If mPOk(Rows(I)) Then
                N = N + 1
                Valid(N) = Rows(I)
            End If
        Next I

'------------------------------------------------------------------------------
' RECORD OUTCOMES
'------------------------------------------------------------------------------
    'Record the outcome of each loan-month that starts at a non-terminal row
        MaturityEnd = CORE_MonthEnd(mLMat(Loan))
        For I = 1 To N
            R = Valid(I)
            If InStr(1, TERMINAL, "|" & mPF(R)(P_EVENT) & "|", vbBinaryCompare) = 0 Then
                If mPAsOf(R) >= MaturityEnd Then
                    Outcome = "PAST_MATURITY"
                ElseIf mPAsOf(R) = WindowEnd Then
                    Outcome = "END_OF_WINDOW"
                ElseIf I = N Then
                    Outcome = "CENSORED"
                ElseIf mPAsOf(Valid(I + 1)) = CORE_NextMonthEnd(mPAsOf(R)) Then
                    Outcome = mPF(Valid(I + 1))(P_EVENT)
                Else
                    Outcome = "GAP"
                End If
                mOutcomes.Add Join(Array(mPF(R)(P_ID), mPF(R)(P_AS_OF), Outcome, mLF(Loan)(L_SEGMENT), _
                    mLF(Loan)(L_CURRENCY), CORE_DecimalText(mPBal(R))), SEP)
            End If
        Next I

End Sub

'
'------------------------------------------------------------------------------
'
'         E16 RENEG SUCCESSORS (D11, D15) AND E12 MISSING EXTRACTS
'
'------------------------------------------------------------------------------
'

Private Sub CheckSuccessors( _
    ByVal Register As Collection, _
    ByVal WindowStart As Date, _
    ByVal WindowEnd As Date)
'
'------------------------------------------------------------------------------
'                       RECONCILE RENEG SUCCESSORS (E16)
'------------------------------------------------------------------------------
' PURPOSE
'   Records E16 and W06 for the RENEG successor reconciliation (D11, D15)
'
' WHY THIS EXISTS
'   A renegotiated loan continues under a new loan_id that names it as
'   predecessor, and the balance transferred must reach that successor
'
' INPUTS
'   Register
'     Register row by loan_id, from RegisterIndex
'
'   WindowStart
'     First month end of the data window
'
'   WindowEnd
'     Last month end of the data window
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - E16 for a loan that names itself as predecessor (D6: a modification
'     continues under a new loan_id)
'   - For the last RENEG row of each loan: when the balance transferred is
'     within the tolerance, E16 for every successor (D15: none is needed,
'     and none may name it); else E16 on the RENEG row unless exactly one
'     successor starts in the RENEG month, in the same currency, with the
'     balance transferred; W06 when its segment differs
'   - E16 for a successor that starts inside the window without a RENEG
'     row of its predecessor in its start month
'
' ERROR POLICY
'   Findings are recorded, not raised
'
' DEPENDENCIES
'   IsRegistered, AppendRow, RowsOf, Lookup, KeyOf, CORE_MonthEnd,
'   FailLoan, FailPanel, AddWarning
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
    Const PROC_NAME         As String = "CORE_Import.CheckSuccessors"

    Dim I                   As Long         'Row index
    Dim J                   As Long         'Row index or register row
    Dim Pred                As String       'predecessor_id of a register row
    Dim Successors          As Collection   'Successor rows by predecessor key
    Dim Reneg               As Collection   'Last RENEG row by loan key
    Dim Found               As Variant      'Successor rows of a RENEG loan
    Dim Transferred         As Variant      'Balance transferred by a RENEG row
    Dim S                   As Long         'Register row of the successor
    Dim Ending              As Long         'RENEG row of a predecessor
    Dim Start               As Date         'Origination month end of a successor
    Dim Item                As Variant      'RENEG row

'------------------------------------------------------------------------------
' INDEX SUCCESSORS
'------------------------------------------------------------------------------
    'Index the successors of each predecessor
        Set Successors = New Collection    'predecessor key -> tab-joined successor rows
        For I = 1 To mLN
            If IsRegistered(Register, I) Then
                Pred = mLF(I)(L_PREDECESSOR)
                If Pred = mLF(I)(L_ID) Then
                    FailLoan I, "E16"    'D6: a modification continues under a new loan_id
                ElseIf Len(Pred) > 0 Then
                    AppendRow Successors, KeyOf(Pred), I
                End If
            End If
        Next I

'------------------------------------------------------------------------------
' INDEX RENEG ROWS
'------------------------------------------------------------------------------
    'Keep the last RENEG row of each loan
        Set Reneg = New Collection    'loan key -> its RENEG row (the last one)
        For I = 1 To mPN
            If mPInside(I) And mPOk(I) Then
                If mPF(I)(P_EVENT) = "RENEG" Then
                    If Lookup(Reneg, KeyOf(mPF(I)(P_ID)), True) > 0 Then Reneg.Remove KeyOf(mPF(I)(P_ID))
                    Reneg.Add I, KeyOf(mPF(I)(P_ID))
                End If
            End If
        Next I

'------------------------------------------------------------------------------
' CHECK RENEG ROWS
'------------------------------------------------------------------------------
    'Require one matching successor for each RENEG row that transfers a balance
        For Each Item In Reneg
            I = Item
            Found = RowsOf(Successors, KeyOf(mPF(I)(P_ID)))
            Transferred = -mPOther(I)
            If Transferred <= mTolerance Then    'D15: no successor needed, and none may name it
                For J = 1 To UBound(Found)
                    FailLoan CLng(Found(J)), "E16"
                Next J
            ElseIf UBound(Found) <> 1 Then
                FailPanel I, "E16"
            Else
                S = Found(1)
                J = Lookup(Register, mPF(I)(P_ID))
                If CORE_MonthEnd(mLOrig(S)) <> mPAsOf(I) Or mLF(S)(L_CURRENCY) <> mLF(J)(L_CURRENCY) _
                    Or Abs(mLBal(S) - Transferred) > mTolerance Then
                    FailPanel I, "E16"
                ElseIf mLF(S)(L_SEGMENT) <> mLF(J)(L_SEGMENT) Then
                    AddWarning LOANS_FILE, mLLine(S), "W06"
                End If
            End If
        Next Item

'------------------------------------------------------------------------------
' CHECK SUCCESSORS
'------------------------------------------------------------------------------
    'Require a RENEG row of the predecessor in the start month of a successor
    'that starts inside the window
        For I = 1 To mLN
            If IsRegistered(Register, I) Then
                Pred = mLF(I)(L_PREDECESSOR)
                If Len(Pred) > 0 And Pred <> mLF(I)(L_ID) Then
                    Start = CORE_MonthEnd(mLOrig(I))
                    If Start >= WindowStart And Start <= WindowEnd And mLOk(I) Then
                        Ending = Lookup(Reneg, KeyOf(Pred), True)
                        If Ending = 0 Then
                            FailLoan I, "E16"
                        ElseIf mPAsOf(Ending) <> Start Then
                            FailLoan I, "E16"
                        End If
                    End If
                End If
            End If
        Next I

End Sub

Private Sub CheckExtracts(ByVal WindowStart As Date, ByVal WindowEnd As Date)

'
'------------------------------------------------------------------------------
'                         FIND MISSING EXTRACTS (E12)
'------------------------------------------------------------------------------
' PURPOSE
'   Records E12 at line 0 for each month end of the window without a panel
'   row that entered the window (D14)
'
' WHY THIS EXISTS
'   A month end without any panel row means a missing extract, not a month
'   without loans
'
' INPUTS
'   WindowStart
'     First month end of the data window
'
'   WindowEnd
'     Last month end of the data window
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Indexes the month ends of the panel rows inside the window, then walks
'   the month ends of the window and records E12 and the missing month for
'   each one without a row
'
' ERROR POLICY
'   E12 findings are recorded, not raised
'
' DEPENDENCIES
'   Lookup, CORE_MonthEnd, CORE_NextMonthEnd, CORE_IsoDate, AddError
'
' NOTES
'   The walk stops at the window end, so it never builds the month after
'   9999-12
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "CORE_Import.CheckExtracts"

    Dim Present             As Collection   'Month ends with a panel row
    Dim I                   As Long         'Panel row
    Dim Month               As Date         'Month end of the window

'------------------------------------------------------------------------------
' INDEX MONTHS
'------------------------------------------------------------------------------
    'Index the month ends of the panel rows inside the window
        Set Present = New Collection
        For I = 1 To mPN
            If mPInside(I) Then
                If Lookup(Present, "d" & CLng(mPAsOf(I)), True) = 0 Then Present.Add I, "d" & CLng(mPAsOf(I))
            End If
        Next I

'------------------------------------------------------------------------------
' FIND MISSING MONTHS
'------------------------------------------------------------------------------
    'Record E12 for each month end of the window without a row
        Month = CORE_MonthEnd(WindowStart)
        Do While Month <= WindowEnd
            If Lookup(Present, "d" & CLng(Month), True) = 0 Then
                AddError PANEL_FILE, 0, "E12"
                mMissing.Add CORE_IsoDate(Month)
            End If
            If Month >= WindowEnd Then Exit Do    'never build the month after 9999-12
            Month = CORE_NextMonthEnd(Month)
        Loop

End Sub

'
'------------------------------------------------------------------------------
'
'       RECONCILIATION TOTALS (D12) AND CONTROL TOTALS (E17, D13)
'
'------------------------------------------------------------------------------
'

Private Sub ComputeTotals(ByVal Register As Collection)

'
'------------------------------------------------------------------------------
'                   COMPUTE THE RECONCILIATION TOTALS (D12)
'------------------------------------------------------------------------------
' PURPOSE
'   Adds the 16 measures of each as_of_date, segment and currency over the
'   panel rows inside the window
'
' WHY THIS EXISTS
'   The totals reconcile the panel with the control totals (D12, D13)
'
' INPUTS
'   Register
'     Register row by loan_id, from RegisterIndex
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Per key: loans, balance, scheduled principal, prepaid principal of
'   PARTIAL and FULL rows, other_change, and the count and reported balance
'   of the rows of each terminal event. Keys are indexed in order of first
'   appearance
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   Lookup, KeyOf, ZeroMeasures, ExitColumn
'
' NOTES
'   Runs only when the three files have no error, so every panel row has a
'   register row. The key arrays grow by doubling; only the first mTotalN
'   entries are used
'
' UPDATED
'   2026-12-20
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "CORE_Import.ComputeTotals"

    Dim I                   As Long         'Panel row
    Dim Loan                As Long         'Register row of the loan
    Dim K                   As String       'Key of the row
    Dim T                   As Long         'Index of the key
    Dim Values              As Variant      'Measures of the key
    Dim Ev                  As String       'Event of the row
    Dim M                   As Long         'Count column of a terminal event

'------------------------------------------------------------------------------
' ADD ROWS
'------------------------------------------------------------------------------
    'Add each valid panel row inside the window to its key
        For I = 1 To mPN
            If mPInside(I) And mPOk(I) Then
                Loan = Lookup(Register, mPF(I)(P_ID))
                K = mPF(I)(P_AS_OF) & SEP & mLF(Loan)(L_SEGMENT) & SEP & mLF(Loan)(L_CURRENCY)
                T = Lookup(mTotalIndex, KeyOf(K), True)
                If T = 0 Then
                    mTotalN = mTotalN + 1
                    If mTotalN > mTotalCap Then
                        mTotalCap = mTotalCap * 2
                        If mTotalCap < 64 Then mTotalCap = 64
                        ReDim Preserve mTotalKey(1 To mTotalCap)
                        ReDim Preserve mTotalValue(1 To mTotalCap)
                    End If
                    mTotalKey(mTotalN) = K
                    mTotalValue(mTotalN) = ZeroMeasures()
                    mTotalIndex.Add mTotalN, KeyOf(K)
                    T = mTotalN
                End If
                Values = mTotalValue(T)
                Values(0) = Values(0) + 1
                Values(1) = Values(1) + mPBal(I)
                Values(2) = Values(2) + mPSched(I)
                Values(5) = Values(5) + mPOther(I)
                Ev = mPF(I)(P_EVENT)
                If Ev = "PARTIAL" Then Values(3) = Values(3) + mPPrepaid(I)
                If Ev = "FULL" Then Values(4) = Values(4) + mPPrepaid(I)
                M = ExitColumn(Ev)
                If M >= 0 Then
                    Values(M) = Values(M) + 1
                    Values(M + 1) = Values(M + 1) + mPBal(I)
                End If
                mTotalValue(T) = Values
            End If
        Next I

End Sub

Private Function ExitColumn(ByVal Ev As String) As Long

'
'------------------------------------------------------------------------------
'                  FIND THE COUNT COLUMN OF A TERMINAL EVENT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the 0-based measure column of the count of a terminal event, or
'   -1
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' FIND
'------------------------------------------------------------------------------
    'Map the event to its count column
        Select Case Ev
            Case "FULL"
                ExitColumn = 6
            Case "MATURITY"
                ExitColumn = 8
            Case "DEFAULT"
                ExitColumn = 10
            Case "RENEG"
                ExitColumn = 12
            Case "SALE"
                ExitColumn = 14
            Case Else
                ExitColumn = -1
        End Select

End Function

Private Function ZeroMeasures() As Variant

'
'------------------------------------------------------------------------------
'                             BUILD ZERO MEASURES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the 16 measures of a new key, each a Decimal zero
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Out(0 To 15)        As Variant      'Measures
    Dim I                   As Long         'Measure index

'------------------------------------------------------------------------------
' BUILD
'------------------------------------------------------------------------------
    'Set every measure to a Decimal zero
        For I = 0 To 15
            Out(I) = CDec(0)
        Next I
        ZeroMeasures = Out

End Function

Private Function TotalRows() As Collection

'
'------------------------------------------------------------------------------
'                          LIST THE TOTALS AS RECORDS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the totals as tab-joined rows: the key, then the measures as
'   text
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim I                   As Long         'Index of a key
    Dim J                   As Long         'Measure index
    Dim Row                 As String       'Record being built
    Dim Out                 As Collection   'Records

'------------------------------------------------------------------------------
' BUILD
'------------------------------------------------------------------------------
    'Join the key and its measures
        Set Out = New Collection
        For I = 1 To mTotalN
            Row = mTotalKey(I)
            For J = 0 To 15
                Row = Row & SEP & CORE_DecimalText(mTotalValue(I)(J))
            Next J
            Out.Add Row
        Next I
        Set TotalRows = Out

End Function

Private Sub CheckControls(ByVal Lines As Variant)

'
'------------------------------------------------------------------------------
'                       COMPARE THE CONTROL TOTALS (E17)
'------------------------------------------------------------------------------
' PURPOSE
'   Compares the control totals with the reconciliation totals, and records
'   E17 for each difference (D13, D16)
'
' WHY THIS EXISTS
'   Control totals let the data owner confirm that the panel is complete
'
' INPUTS
'   Lines
'     1-based array of the control-total lines, header first
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - One E17 at line 1 for a header that differs
'   - Nothing more when the table has no rows
'   - One E17 per invalid or duplicated control line
'   - For each key of either side, in key order: one E17 per measure at
'     the control line (line 0 when the key has no control row) when the
'     control row or the total is missing or the values differ beyond the
'     tolerance; and one comparison per measure when both exist
'
' ERROR POLICY
'   E17 findings are recorded, not raised
'
' DEPENDENCIES
'   IsAscii, ParseControl, Differ, AddKey, Lookup, KeyOf,
'   CORE_SplitFields, CORE_SortedOrder, CORE_DecimalText
'
' NOTES
'   Counts parse as integers only, so the tolerance compares them exactly
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "CORE_Import.CheckControls"

    Dim Header              As String       'Expected header line
    Dim First               As Long         'First index of Lines
    Dim Last                As Long         'Last index of Lines
    Dim I                   As Long         'Index of Lines or of a key
    Dim J                   As Long         'Control line, then measure index
    Dim F                   As Variant      'Fields of a line
    Dim Keys                As Collection   'Position of each key in AllKeys
    Dim Controls            As Collection   'Control line by key
    Dim Parsed()            As Variant      'Parsed measures of each line
    Dim Valid               As Boolean      'True for an ASCII line of 19 fields
    Dim HasKey              As Boolean      'True when the line stands for a key
    Dim K                   As String       'Key of a line
    Dim AllKeys()           As String       'Keys of either side
    Dim N                   As Long         'Number of keys
    Dim Order               As Variant      'Key positions in key order
    Dim Line                As Long         'Line of the control row, 0 for none
    Dim T                   As Long         'Index of the key in the totals
    Dim Names               As Variant      'Measure names
    Dim Control             As Variant      'Control measures of a key
    Dim Computed            As Variant      'Computed measures of a key
    Dim Matches             As Boolean      'True when a measure matches

'------------------------------------------------------------------------------
' VALIDATE HEADER
'------------------------------------------------------------------------------
    'Read the expected header and the measure names
        Header = "as_of_date,segment,currency," & MEASURES
        Names = Split(MEASURES, ",")
        First = LBound(Lines)
        Last = UBound(Lines)
    'One E17 at line 1 for a missing or different header
        If Last < First Then
            Differ 1, vbNullString, vbNullString
            Exit Sub
        End If
        If Not IsAscii(CStr(Lines(First))) Or CStr(Lines(First)) <> Header Then
            Differ 1, vbNullString, vbNullString
            Exit Sub
        End If
    'An empty Controls_Totals table: no control totals
        If Last = First Then Exit Sub

'------------------------------------------------------------------------------
' READ CONTROL ROWS
'------------------------------------------------------------------------------
    'Parse each control line and record E17 for an invalid or duplicated one
        Set Controls = New Collection    'key -> control line
        ReDim Parsed(First To Last)
        For I = First + 1 To Last
            Line = I - First + 1
            F = CORE_SplitFields(CStr(Lines(I)))
            Valid = IsAscii(CStr(Lines(I))) And UBound(F) = 18
            HasKey = Valid
            If Valid Then
                K = F(0) & SEP & F(1) & SEP & F(2)
                Parsed(I) = ParseControl(F)
            Else
                K = vbNullString
                Parsed(I) = Empty
            End If
            If IsEmpty(Parsed(I)) Then
                Differ Line, Replace(K, SEP, "|"), vbNullString
            ElseIf Lookup(Controls, KeyOf(K), True) > 0 Then
                Differ Line, Replace(K, SEP, "|"), vbNullString
            End If
            If HasKey Then
                'An invalid row still stands for its key
                If Lookup(Controls, KeyOf(K), True) = 0 Then Controls.Add I, KeyOf(K)
            End If
        Next I

'------------------------------------------------------------------------------
' COLLECT KEYS
'------------------------------------------------------------------------------
    'Every key of either side, in key order
        Set Keys = New Collection
        ReDim AllKeys(1 To mTotalN + Last - First + 1)
        For I = 1 To mTotalN
            AddKey Keys, AllKeys, N, mTotalKey(I)
        Next I
        For I = First + 1 To Last
            F = CORE_SplitFields(CStr(Lines(I)))
            If IsAscii(CStr(Lines(I))) And UBound(F) = 18 Then AddKey Keys, AllKeys, N, F(0) & SEP & F(1) & SEP & F(2)
        Next I
        If N = 0 Then Exit Sub
        Order = CORE_SortedOrder(AllKeys, N)

'------------------------------------------------------------------------------
' COMPARE MEASURES
'------------------------------------------------------------------------------
    'Compare each measure of each key that has no invalid control row
        For I = 1 To N
            K = AllKeys(Order(I))
            J = Lookup(Controls, KeyOf(K), True)
            If J > 0 Then
                Line = J - First + 1
                Control = Parsed(J)
            Else
                Line = 0
                Control = Empty
            End If
            If Not (J > 0 And IsEmpty(Control)) Then
                T = Lookup(mTotalIndex, KeyOf(K), True)
                If T > 0 Then
                    Computed = mTotalValue(T)
                Else
                    Computed = Empty
                End If
                For J = 0 To 15
                    If IsEmpty(Control) Or IsEmpty(Computed) Then
                        Differ Line, Replace(K, SEP, "|"), CStr(Names(J))
                    Else
                        'Counts parse as integers only, so the tolerance compares them exactly
                        Matches = (Abs(Control(J) - Computed(J)) <= mTolerance)
                        If Not Matches Then Differ Line, Replace(K, SEP, "|"), CStr(Names(J))
                        mComparisons.Add Join(Array(K, Names(J), CORE_DecimalText(Control(J)), _
                            CORE_DecimalText(Computed(J)), CORE_DecimalText(Control(J) - Computed(J)), _
                            IIf(Matches, "MATCH", "DIFFER")), SEP)
                    End If
                Next J
            End If
        Next I

End Sub

Private Function ParseControl(ByVal F As Variant) As Variant

'
'------------------------------------------------------------------------------
'                             PARSE A CONTROL ROW
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the 16 measures of a control row as Decimals, or Empty when a
'   cell is empty or does not parse
'
' WHY THIS EXISTS
'   Only a valid control row is compared with the totals (D16, D17)
'
' INPUTS
'   F
'     The 19 fields of a control line (0-based)
'
' RETURNS
'   A 0-based array of 16 Decimals, or Empty
'
' BEHAVIOR
'   Requires every cell, a month-end as_of_date, a known segment, a
'   three-letter currency, counts as unsigned integers and amounts with at
'   most four decimals, all below 10^15
'
' ERROR POLICY
'   None; an invalid row returns Empty
'
' DEPENDENCIES
'   CORE_ParseDate, CORE_IsMonthEnd, CORE_IsCode, CORE_IsCurrency,
'   CORE_ParseDecimal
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
    Const PROC_NAME         As String = "CORE_Import.ParseControl"

    Dim D                   As Date         'Parsed as_of_date
    Dim Out(0 To 15)        As Variant      'Parsed measures
    Dim J                   As Long         'Field or measure index
    Dim Names               As Variant      'Measure names
    Dim V                   As Variant      'Parsed measure
    Dim Text                As String       'Cell of a measure

'------------------------------------------------------------------------------
' VALIDATE KEY
'------------------------------------------------------------------------------
    'Return Empty unless every check passes
        ParseControl = Empty
    'Require every cell
        For J = 0 To 18
            If Len(F(J)) = 0 Then Exit Function
        Next J
    'Require a month-end date, a known segment and a currency
        If Not CORE_ParseDate(F(0), D) Then Exit Function
        If Not CORE_IsMonthEnd(D) Then Exit Function
        If Not CORE_IsCode("segment", F(1)) Or Not CORE_IsCurrency(F(2)) Then Exit Function

'------------------------------------------------------------------------------
' PARSE MEASURES
'------------------------------------------------------------------------------
    'Parse counts as unsigned integers and amounts with four decimals
        Names = Split(MEASURES, ",")
        For J = 0 To 15
            Text = F(J + 3)
            If InStr(1, COUNT_MEASURES, "|" & Names(J) & "|", vbBinaryCompare) > 0 Then
                If Left$(Text, 1) = "-" Or Not CORE_ParseDecimal(Text, 0, V) Then Exit Function
            ElseIf Not CORE_ParseDecimal(Text, 4, V) Then
                Exit Function
            End If
            Out(J) = V
        Next J

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the measures
        ParseControl = Out

End Function

Private Sub AddKey(ByVal Keys As Collection, ByRef AllKeys() As String, ByRef N As Long, ByVal K As String)

'
'------------------------------------------------------------------------------
'                                ADD A KEY ONCE
'------------------------------------------------------------------------------
' PURPOSE
'   Appends key K to AllKeys unless Keys already holds it
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' ADD
'------------------------------------------------------------------------------
    'Append a new key and index its position
        If Lookup(Keys, KeyOf(K), True) = 0 Then
            N = N + 1
            AllKeys(N) = K
            Keys.Add N, KeyOf(K)
        End If

End Sub

Private Sub Differ(ByVal Line As Long, ByVal Key As String, ByVal Measure As String)

'
'------------------------------------------------------------------------------
'                      RECORD A CONTROL-TOTAL DIFFERENCE
'------------------------------------------------------------------------------
' PURPOSE
'   Records E17 at a control line, with its key and measure
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RECORD
'------------------------------------------------------------------------------
    'Record the error and the difference
        AddError CONTROLS_FILE, Line, "E17"
        mDifferences.Add CStr(Line) & SEP & Key & SEP & Measure

End Sub

Private Function IsAscii(ByVal Text As String) As Boolean

'
'------------------------------------------------------------------------------
'                           CHECK THAT TEXT IS ASCII
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when every character of Text is ASCII
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim I                   As Long         'Character position

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
    'Stop at the first character outside 0 to 127
        For I = 1 To Len(Text)
            If AscW(Mid$(Text, I, 1)) > 127 Or AscW(Mid$(Text, I, 1)) < 0 Then Exit Function
        Next I
        IsAscii = True

End Function

Private Function CountRows() As Collection

'
'------------------------------------------------------------------------------
'                         COUNT THE ROWS OF EACH FILE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the lineage counts of each input file as tab-joined rows
'
' WHY THIS EXISTS
'   The counts show how many rows of each file were read, accepted and left
'   outside the window
'
' INPUTS
'   None
'
' RETURNS
'   A Collection of three records: file, rows read, rows accepted, rows
'   outside the window, loans
'
' BEHAVIOR
'   Loans are the valid register rows for loans.csv, the distinct loans of
'   the accepted panel rows for loan_panel.csv, and empty for
'   market_rates.csv
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   Lookup, KeyOf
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
    Const PROC_NAME         As String = "CORE_Import.CountRows"

    Dim Out                 As Collection   'Records
    Dim I                   As Long         'Row index
    Dim Accepted            As Long         'Rows accepted
    Dim Distinct            As Collection   'Distinct loans of the panel

'------------------------------------------------------------------------------
' COUNT REGISTER
'------------------------------------------------------------------------------
    'Count the valid register rows
        Set Out = New Collection
        For I = 1 To mLN
            If mLOk(I) Then Accepted = Accepted + 1
        Next I
        Out.Add Join(Array(LOANS_FILE, CStr(mRead(1)), CStr(Accepted), "0", CStr(Accepted)), SEP)

'------------------------------------------------------------------------------
' COUNT PANEL
'------------------------------------------------------------------------------
    'Count the accepted panel rows and their distinct loans
        Accepted = 0
        Set Distinct = New Collection
        For I = 1 To mPN
            If mPOk(I) And mPInside(I) Then
                Accepted = Accepted + 1
                If Lookup(Distinct, mPF(I)(P_ID)) = 0 Then Distinct.Add I, KeyOf(mPF(I)(P_ID))
            End If
        Next I
        Out.Add Join(Array(PANEL_FILE, CStr(mRead(2)), CStr(Accepted), CStr(mOutside(2)), CStr(Distinct.Count)), SEP)

'------------------------------------------------------------------------------
' COUNT MARKET RATES
'------------------------------------------------------------------------------
    'Count the accepted market-rate rows
        Accepted = 0
        For I = 1 To mRN
            If mROk(I) And mRInside(I) Then Accepted = Accepted + 1
        Next I
        Out.Add Join(Array(RATES_FILE, CStr(mRead(3)), CStr(Accepted), CStr(mOutside(3)), vbNullString), SEP)

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the records
        Set CountRows = Out

End Function

'
'------------------------------------------------------------------------------
'
'                                   FINDINGS
'
'------------------------------------------------------------------------------
'

Private Sub FailLoan(ByVal I As Long, ByVal Code As String)

'
'------------------------------------------------------------------------------
'                             FAIL A REGISTER ROW
'------------------------------------------------------------------------------
' PURPOSE
'   Records the first error of register row I and marks the row invalid; a
'   row already invalid keeps its first error
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RECORD
'------------------------------------------------------------------------------
    'Record only the first error of the row
        If mLOk(I) Then
            mLOk(I) = False
            AddError LOANS_FILE, mLLine(I), Code
        End If

End Sub

Private Sub FailPanel(ByVal I As Long, ByVal Code As String)

'
'------------------------------------------------------------------------------
'                               FAIL A PANEL ROW
'------------------------------------------------------------------------------
' PURPOSE
'   Records the first error of panel row I and marks the row invalid; a row
'   already invalid keeps its first error
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RECORD
'------------------------------------------------------------------------------
    'Record only the first error of the row
        If mPOk(I) Then
            mPOk(I) = False
            AddError PANEL_FILE, mPLine(I), Code
        End If

End Sub

Private Sub FailRate(ByVal I As Long, ByVal Code As String)

'
'------------------------------------------------------------------------------
'                            FAIL A MARKET-RATE ROW
'------------------------------------------------------------------------------
' PURPOSE
'   Records the first error of market-rate row I and marks the row
'   invalid; a row already invalid keeps its first error
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RECORD
'------------------------------------------------------------------------------
    'Record only the first error of the row
        If mROk(I) Then
            mROk(I) = False
            AddError RATES_FILE, mRLine(I), Code
        End If

End Sub

Private Sub AddError(ByVal FileName As String, ByVal Line As Long, ByVal Code As String)

'
'------------------------------------------------------------------------------
'                               RECORD AN ERROR
'------------------------------------------------------------------------------
' PURPOSE
'   Records an error as a tab-joined record: file, line, code
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RECORD
'------------------------------------------------------------------------------
    'Append the record
        mErrors.Add FileName & SEP & CStr(Line) & SEP & Code

End Sub

Private Sub AddWarning(ByVal FileName As String, ByVal Line As Long, ByVal Code As String)

'
'------------------------------------------------------------------------------
'                               RECORD A WARNING
'------------------------------------------------------------------------------
' PURPOSE
'   Records a warning as a tab-joined record: file, line, code
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RECORD
'------------------------------------------------------------------------------
    'Append the record
        mWarnings.Add FileName & SEP & CStr(Line) & SEP & Code

End Sub

Private Function Sorted(ByVal Items As Collection, ByVal FileAndLineOnly As Boolean) As Collection

'
'------------------------------------------------------------------------------
'                            SORT A LIST OF RECORDS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the records of a result list in their reporting order
'
' WHY THIS EXISTS
'   Findings are reported by file, line and code (D16), whatever the order
'   in which the rules found them
'
' INPUTS
'   Items
'     The records to sort
'
'   FileAndLineOnly
'     True to sort findings by file and line only, keeping the rule order
'     within a line
'
' RETURNS
'   A new Collection with the records in order; the sort is stable
'
' BEHAVIOR
'   Findings sort by file order, then line, then (for warnings, unless
'   FileAndLineOnly) code; differences by their line; other lists by their
'   text
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   FileRank, CORE_SortedOrder
'
' NOTES
'   The kind of list is recognized by identity with mErrors, mWarnings and
'   mDifferences. The records are copied once into an array: reading a
'   Collection by index walks it from its head
'
' UPDATED
'   2026-12-20
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "CORE_Import.Sorted"

    Dim Records()           As Variant      'Records in list order
    Dim Record              As Variant      'One record of the list
    Dim Keys()              As String       'Sort key of each record
    Dim Order               As Variant      'Record positions in key order
    Dim I                   As Long         'Record index
    Dim Parts               As Variant      'Fields of a record
    Dim Result              As Collection   'Sorted records

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Return an empty list for no records
        Set Result = New Collection
        Set Sorted = Result
        If Items.Count = 0 Then Exit Function

'------------------------------------------------------------------------------
' COPY RECORDS
'------------------------------------------------------------------------------
    'Copy the records into an array in one pass
        ReDim Records(1 To Items.Count)
        I = 0
        For Each Record In Items
            I = I + 1
            Records(I) = Record
        Next Record

'------------------------------------------------------------------------------
' BUILD KEYS
'------------------------------------------------------------------------------
    'Build the sort key of each record
        ReDim Keys(1 To Items.Count)
        For I = 1 To Items.Count
            Parts = Split(Records(I), SEP)
            If Items Is mErrors Or Items Is mWarnings Then
                Keys(I) = CStr(FileRank(CStr(Parts(0)))) & Format$(CLng(Parts(1)), "0000000000")
                If Not FileAndLineOnly Then Keys(I) = Keys(I) & Parts(2)
            ElseIf Items Is mDifferences Then
                Keys(I) = Format$(CLng(Parts(0)), "0000000000")
            Else
                Keys(I) = Records(I)
            End If
        Next I

'------------------------------------------------------------------------------
' SORT
'------------------------------------------------------------------------------
    'Copy the records in key order
        Order = CORE_SortedOrder(Keys, Items.Count)
        For I = 1 To Items.Count
            Result.Add Records(Order(I))
        Next I

End Function

Private Function FileRank(ByVal FileName As String) As Long

'
'------------------------------------------------------------------------------
'                                 RANK A FILE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the reporting position of a file: 1 loans, 2 panel, 3 rates,
'   4 anything else (Controls_Totals)
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RANK
'------------------------------------------------------------------------------
    'Map the file to its position
        Select Case FileName
            Case LOANS_FILE
                FileRank = 1
            Case PANEL_FILE
                FileRank = 2
            Case RATES_FILE
                FileRank = 3
            Case Else
                FileRank = 4
        End Select

End Function

Private Function Table(ByVal Items As Collection, ByVal Width As Long) As Variant

'
'------------------------------------------------------------------------------
'                           BUILD A TABLE OF RECORDS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a 1-based (n x Width) array of the tab-separated items; Empty
'   if none
'
' NOTES
'   Empty is set explicitly: LibreOffice Basic, used for smoke runs, may
'   otherwise return Nothing. The records are read with For Each: reading
'   a Collection by index walks it from its head
'
' UPDATED
'   2026-12-20
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Out()               As Variant      'Table
    Dim Record              As Variant      'One record of the list
    Dim I                   As Long         'Record index
    Dim J                   As Long         'Column index
    Dim Parts               As Variant      'Fields of a record

'------------------------------------------------------------------------------
' BUILD
'------------------------------------------------------------------------------
    'Return Empty without records
        Table = Empty    'explicit: LibreOffice Basic, used for smoke runs, may otherwise return Nothing
        If Items.Count = 0 Then Exit Function
    'Split each record into its row
        ReDim Out(1 To Items.Count, 1 To Width)
        I = 0
        For Each Record In Items
            I = I + 1
            Parts = Split(Record, SEP)
            For J = 1 To Width
                Out(I, J) = Parts(J - 1)
            Next J
        Next Record
        Table = Out

End Function

'
'------------------------------------------------------------------------------
'
'                               REGISTER LOOKUPS
'
'------------------------------------------------------------------------------
'

Private Function RegisterIndex() As Collection

'
'------------------------------------------------------------------------------
'                              INDEX THE REGISTER
'------------------------------------------------------------------------------
' PURPOSE
'   Returns loan_id -> register row, among the rows still valid; the last
'   row of a duplicated loan_id wins (after E05 only the first one is still
'   valid)
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim I                   As Long         'Register row
    Dim K                   As String       'Key of the loan_id
    Dim Index               As Collection   'Register row by key

'------------------------------------------------------------------------------
' BUILD
'------------------------------------------------------------------------------
    'Index each valid row, replacing an earlier row of the same loan_id
        Set Index = New Collection
        For I = 1 To mLN
            If mLOk(I) Then
                K = KeyOf(mLF(I)(L_ID))
                If Lookup(Index, K, True) > 0 Then Index.Remove K
                Index.Add I, K
            End If
        Next I
        Set RegisterIndex = Index

End Function

Private Function IsRegistered(ByVal Register As Collection, ByVal I As Long) As Boolean

'
'------------------------------------------------------------------------------
'                    CHECK THAT A ROW IS THE REGISTERED ONE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when register row I is the one the register holds for its
'   loan_id
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CHECK
'------------------------------------------------------------------------------
    'Compare the row with the indexed one
        IsRegistered = (Lookup(Register, mLF(I)(L_ID)) = I)

End Function

Private Function Lookup( _
    ByVal Index As Collection, _
    ByVal Key As String, _
    Optional ByVal IsKey As Boolean = False) As Long
'
'------------------------------------------------------------------------------
'                                LOOK UP A ROW
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the row stored under Key (a loan_id, or a prepared key when
'   IsKey), or 0
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' FIND
'------------------------------------------------------------------------------
    'Prepare the key of a loan_id
        If Not IsKey Then Key = KeyOf(Key)
    'Treat a missing key as row 0
        On Error Resume Next
        Lookup = Index.Item(Key)
        On Error GoTo 0

End Function

Private Sub AppendRow(ByVal Index As Collection, ByVal Key As String, ByVal Row As Long)

'
'------------------------------------------------------------------------------
'                           APPEND A ROW UNDER A KEY
'------------------------------------------------------------------------------
' PURPOSE
'   Appends Row to the tab-joined rows stored under Key
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Text                As String       'Rows stored under Key

'------------------------------------------------------------------------------
' APPEND
'------------------------------------------------------------------------------
    'Read the rows stored so far, none when the key is missing
        On Error Resume Next
        Text = Index.Item(Key)
        On Error GoTo 0
    'Replace the stored rows with the rows and Row
        If Len(Text) > 0 Then
            Index.Remove Key
            Text = Text & SEP
        End If
        Index.Add Text & CStr(Row), Key

End Sub

Private Function RowsOf(ByVal Index As Collection, ByVal Key As String) As Variant

'
'------------------------------------------------------------------------------
'                          READ THE ROWS UNDER A KEY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the rows appended under Key with AppendRow
'
' WHY THIS EXISTS
'   A Collection holds one value per key, so the rows of a key are stored
'   as tab-joined text
'
' INPUTS
'   Index
'     The Collection the rows were appended to
'
'   Key
'     The key of the rows
'
' RETURNS
'   A 1-based array of the rows (UBound 0 when none)
'
' BEHAVIOR
'   Reads the text stored under Key, an empty text when the key is
'   missing, and converts each row to a number
'
' ERROR POLICY
'   A missing key is not an error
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
    Const PROC_NAME         As String = "CORE_Import.RowsOf"

    Dim Text                As String       'Rows stored under Key
    Dim Parts               As Variant      'Stored rows as text
    Dim Out()               As Variant      'Rows
    Dim I                   As Long         'Position in Parts

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Read the stored rows, none when the key is missing
        On Error Resume Next
        Text = Index.Item(Key)
        On Error GoTo 0
    'Convert them to numbers from position 1
        If Len(Text) = 0 Then
            ReDim Out(0 To 0)
        Else
            Parts = Split(Text, SEP)
            ReDim Out(0 To UBound(Parts) + 1)
            For I = 0 To UBound(Parts)
                Out(I + 1) = CLng(Parts(I))
            Next I
        End If
        RowsOf = Out

End Function

Private Function KeyOf(ByVal Text As String) As String

'
'------------------------------------------------------------------------------
'                          BUILD A CASE-SENSITIVE KEY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a Collection key for case-sensitive text: "k" and four hex
'   digits per character, since Collection keys ignore case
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
    Dim I                   As Long         'Character position
    Dim Buffer              As String       'Key being written

'------------------------------------------------------------------------------
' BUILD
'------------------------------------------------------------------------------
    'Write each character as four hex digits after a letter
        Buffer = "k" & String$(4 * Len(Text), "0")
        For I = 1 To Len(Text)
            Mid$(Buffer, 4 * I - 2, 4) = Right$("000" & Hex$(AscW(Mid$(Text, I, 1))), 4)
        Next I
        KeyOf = Buffer

End Function

Private Function LoanOfKey(ByVal SortKey As String) As String

'
'------------------------------------------------------------------------------
'                         READ THE LOAN OF A SORT KEY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the loan part of a history sort key, before the first "|"
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Take the text before the first separator
        LoanOfKey = Left$(SortKey, InStr(1, SortKey, "|", vbBinaryCompare) - 1)

End Function

Private Function RowOfKey(ByVal SortKey As String) As Long

'
'------------------------------------------------------------------------------
'                          READ THE ROW OF A SORT KEY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the panel row of a history sort key, after the last "|"
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Take the number after the last separator
        RowOfKey = CLng(Mid$(SortKey, InStrRev(SortKey, "|") + 1))

End Function

'
'------------------------------------------------------------------------------
'
'                    SORTING, DATES AND FIELD CHECKS
'
'------------------------------------------------------------------------------
'

Public Function CORE_SortedOrder(ByRef Keys() As String, ByVal N As Long) As Variant

'
'------------------------------------------------------------------------------
'                               SORT KEYS STABLY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the order (1-based) of Keys(1 To N) by binary text
'
' WHY THIS EXISTS
'   Findings and results must sort the same way on every host, and keys
'   that compare equal must keep their order
'
' INPUTS
'   Keys
'     The keys to sort, from 1 to at least N
'
'   N
'     Number of keys to sort
'
' RETURNS
'   A 1-based array of Long: the positions of the keys in sorted order
'
' BEHAVIOR
'   Bottom-up merge sort with binary comparison; stable
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   MinOf
'
' NOTES
'   Also used by CORE_Dataset
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "CORE_Import.CORE_SortedOrder"

    Dim Order()             As Long         'Current order
    Dim Buffer()            As Long         'Order after a merge pass
    Dim Width               As Long         'Length of the runs being merged
    Dim Lo                  As Long         'Start of the left run
    Dim Middle              As Long         'End of the left run
    Dim Hi                  As Long         'End of the right run
    Dim I                   As Long         'Position in the left run
    Dim J                   As Long         'Position in the right run
    Dim K                   As Long         'Position in Buffer

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Start from the original order
        ReDim Order(1 To N)
        ReDim Buffer(1 To N)
        For I = 1 To N
            Order(I) = I
        Next I

'------------------------------------------------------------------------------
' MERGE RUNS
'------------------------------------------------------------------------------
    'Merge runs of doubling width; on equal keys the left run comes first
        Width = 1
        Do While Width < N
            Lo = 1
            Do While Lo <= N
                Middle = MinOf(Lo + Width - 1, N)
                Hi = MinOf(Lo + 2 * Width - 1, N)
                I = Lo
                J = Middle + 1
                K = Lo
                Do While I <= Middle Or J <= Hi
                    If J > Hi Then
                        Buffer(K) = Order(I)
                        I = I + 1
                    ElseIf I > Middle Then
                        Buffer(K) = Order(J)
                        J = J + 1
                    ElseIf StrComp(Keys(Order(J)), Keys(Order(I)), vbBinaryCompare) < 0 Then
                        Buffer(K) = Order(J)
                        J = J + 1
                    Else
                        Buffer(K) = Order(I)
                        I = I + 1
                    End If
                    K = K + 1
                Loop
                Lo = Lo + 2 * Width
            Loop
            For I = 1 To N
                Order(I) = Buffer(I)
            Next I
            Width = Width * 2
        Loop

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the order
        CORE_SortedOrder = Order

End Function

Private Function MinOf(ByVal A As Long, ByVal B As Long) As Long

'
'------------------------------------------------------------------------------
'                           TAKE THE SMALLER NUMBER
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the smaller of A and B
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'Return the smaller value
        If A < B Then
            MinOf = A
        Else
            MinOf = B
        End If

End Function

Private Function MaxOf(ByVal A As Long, ByVal B As Long) As Long

'
'------------------------------------------------------------------------------
'                            TAKE THE LARGER NUMBER
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the larger of A and B
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'Return the larger value
        If A > B Then
            MaxOf = A
        Else
            MaxOf = B
        End If

End Function

Private Function Positive(ByVal V As Variant) As Variant

'
'------------------------------------------------------------------------------
'                            TAKE THE POSITIVE PART
'------------------------------------------------------------------------------
' PURPOSE
'   Returns V when it is positive, else a Decimal zero
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'Return the positive part
        If V > 0 Then
            Positive = V
        Else
            Positive = CDec(0)
        End If

End Function

Private Function InList(ByVal Text As String, ByVal Items As Variant) As Boolean

'
'------------------------------------------------------------------------------
'                             FIND TEXT IN A LIST
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when Text equals an item of Items, case-sensitively
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Item                As Variant      'Item of the list

'------------------------------------------------------------------------------
' FIND
'------------------------------------------------------------------------------
    'Stop at the first equal item
        For Each Item In Items
            If StrComp(CStr(Item), Text, vbBinaryCompare) = 0 Then
                InList = True
                Exit Function
            End If
        Next Item

End Function
