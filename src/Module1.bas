Attribute VB_Name = "Module1"
Option Explicit

Private Const PRODUCT_NAME As String = "TheoryCashing"

' Product branding may change. Worksheet names, table names, and public macro
' entry points are compatibility-sensitive and should remain stable.
Private Const INCOME_TABLE As String = "IncomeSources"
Private Const OBLIGATION_TABLE As String = "FixedObligations"
Private Const FOUR_TIMES_MONTHLY As String = "Four Times Monthly"
Private Const LEGACY_FOUR_TIMES_MONTHLY As String = "Weekly (4x)"

Private Const INPUT_FILL_R As Long = 255
Private Const INPUT_FILL_G As Long = 242
Private Const INPUT_FILL_B As Long = 204

Private Const CALC_FILL_R As Long = 217
Private Const CALC_FILL_G As Long = 234
Private Const CALC_FILL_B As Long = 247


'===============================================================================
' USER-CALLABLE MACRO
'===============================================================================

Public Sub ReinstallAllButtons()

    Dim oldScreenUpdating As Boolean
    Dim errorMessage As String

    oldScreenUpdating = Application.ScreenUpdating

    On Error GoTo CleanFail

    If GetWorksheetOrNothing( _
        ThisWorkbook, "Obligations") Is Nothing Then

        Err.Raise vbObjectError + 1300, _
                  "ReinstallAllButtons", _
                  "The Obligations worksheet was not found."
    End If

    If GetWorksheetOrNothing( _
        ThisWorkbook, "Income Setup") Is Nothing Then

        Err.Raise vbObjectError + 1301, _
                  "ReinstallAllButtons", _
                  "The Income Setup worksheet was not found."
    End If

    If GetWorksheetOrNothing( _
        ThisWorkbook, "Budget Summary") Is Nothing Then

        Err.Raise vbObjectError + 1302, _
                  "ReinstallAllButtons", _
                  "The Budget Summary worksheet was not found."
    End If

    Application.ScreenUpdating = False

    RefreshProductReleaseText _
        ThisWorkbook.Worksheets("Income Setup"), _
        ThisWorkbook.Worksheets("Obligations")

    RepairAllForecastHeaderLayouts ThisWorkbook

    InstallAddObligationButton
    InstallAddIncomeButton
    InstallCreateBudgetButton

    Application.ScreenUpdating = oldScreenUpdating

    MsgBox "Workbook buttons and forecast headers were repaired successfully.", _
           vbInformation

    Exit Sub

CleanFail:
    errorMessage = Err.description
    Application.ScreenUpdating = oldScreenUpdating

    MsgBox "The workbook repairs could not be completed: " & _
           errorMessage, vbCritical

End Sub


'===============================================================================
' BUTTON HANDLERS
'===============================================================================

Public Sub CreateAnnualBudget( _
    Optional ByVal calledByButton As Boolean = True)

    Dim wb As Workbook
    Dim incomeWS As Worksheet
    Dim obligationsWS As Worksheet
    Dim newWS As Worksheet
    Dim existingWS As Worksheet

    Dim incomeSources As ListObject
    Dim fixedObligations As ListObject

    Dim requestedYear As Variant
    Dim budgetYear As Long
    Dim sheetName As String
    Dim duplicateChoice As VbMsgBoxResult
    Dim replaceExisting As Boolean

    Dim scheduleStart As Date
    Dim startingFormula As String
    Dim manualBalance As Double
    Dim useManualBalance As Boolean
    Dim customCheckpoint As Boolean

    Dim oldCalculation As XlCalculation
    Dim oldAutoFill As Boolean
    Dim oldEnableEvents As Boolean
    Dim oldScreenUpdating As Boolean
    Dim oldDisplayAlerts As Boolean
    Dim stateCaptured As Boolean

    Dim launchWS As Worksheet
    Dim preflightScreenUpdating As Boolean
    Dim preflightStateCaptured As Boolean

    Dim errorMessage As String

    Set wb = ThisWorkbook

    On Error GoTo CleanFail

    Set launchWS = _
        GetWorksheetOrNothing(wb, "Budget Summary")

    If launchWS Is Nothing Then
        If TypeName(ActiveSheet) = "Worksheet" Then
            Set launchWS = ActiveSheet
        End If
    End If

    Set incomeWS = _
        GetWorksheetOrNothing(wb, "Income Setup")

    Set obligationsWS = _
        GetWorksheetOrNothing(wb, "Obligations")

    If incomeWS Is Nothing Then
        Err.Raise vbObjectError + 1000, _
                  "CreateAnnualBudget", _
                  "The Income Setup worksheet was not found."
    End If

    If obligationsWS Is Nothing Then
        Err.Raise vbObjectError + 1001, _
                  "CreateAnnualBudget", _
                  "The Obligations worksheet was not found."
    End If

    Set incomeSources = _
        GetTableOrNothing(incomeWS, INCOME_TABLE)

    Set fixedObligations = _
        GetTableOrNothing(obligationsWS, OBLIGATION_TABLE)

    If incomeSources Is Nothing Then
        Err.Raise vbObjectError + 1002, _
                  "CreateAnnualBudget", _
                  "IncomeSources was not found on Income Setup."
    End If

    If fixedObligations Is Nothing Then
        Err.Raise vbObjectError + 1003, _
                  "CreateAnnualBudget", _
                  "FixedObligations was not found on Obligations."
    End If

    preflightScreenUpdating = Application.ScreenUpdating
    preflightStateCaptured = True

    Application.ScreenUpdating = False

    EnsureStartMonthColumn fixedObligations
    EnsureValidationInfrastructure

    RestoreCalculatedSetupFormulas _
        incomeSources, fixedObligations

    ApplySetupValidation _
        incomeSources, fixedObligations

    ValidateBudgetInputs _
        incomeSources, fixedObligations

    If Not launchWS Is Nothing Then
        launchWS.Activate
    End If

    Application.ScreenUpdating = preflightScreenUpdating
    preflightStateCaptured = False

    requestedYear = Application.InputBox( _
        Prompt:="Enter the budget year:", _
        Title:="Create Annual Budget", _
        Default:=Year(Date) + 1, _
        Type:=1)

    If VarType(requestedYear) = vbBoolean Then Exit Sub

    If Not IsNumeric(requestedYear) Then
        MsgBox "Enter a valid four-digit year.", vbExclamation
        Exit Sub
    End If

    If CDbl(requestedYear) <> Fix(CDbl(requestedYear)) Then
        MsgBox "Enter a whole four-digit year.", vbExclamation
        Exit Sub
    End If

    If CDbl(requestedYear) < 1900 _
       Or CDbl(requestedYear) > 9999 Then

        MsgBox "Enter a valid four-digit year.", vbExclamation
        Exit Sub
    End If

    budgetYear = CLng(requestedYear)

    Set existingWS = GetWorksheetOrNothing(wb, CStr(budgetYear))

    If Not existingWS Is Nothing Then

        duplicateChoice = MsgBox( _
            "A " & budgetYear & " forecast already exists." & _
            vbCrLf & vbCrLf & _
            "Yes = Replace the existing forecast" & vbCrLf & _
            "No = Create a new version" & vbCrLf & _
            "Cancel = Stop", _
            vbYesNoCancel + vbQuestion, _
            "Existing Budget Forecast")

        Select Case duplicateChoice

            Case vbCancel
                Exit Sub

            Case vbYes
                replaceExisting = True

            Case vbNo
                'Keep the existing forecast and create a new version below.

        End Select

    End If

    ValidateYearSpecificIncomeRules _
        incomeSources, budgetYear

    If Not ResolveStartingPlan( _
        wb, budgetYear, scheduleStart, startingFormula, _
        manualBalance, useManualBalance, customCheckpoint) Then

        Exit Sub
    End If

    If replaceExisting Then
        DeleteBudgetSheet existingWS
    End If

    sheetName = UniqueBudgetSheetName(wb, budgetYear)

    oldCalculation = Application.Calculation
    oldAutoFill = _
        Application.AutoCorrect.AutoFillFormulasInLists
    oldEnableEvents = Application.EnableEvents
    oldScreenUpdating = Application.ScreenUpdating
    oldDisplayAlerts = Application.DisplayAlerts
    stateCaptured = True

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Application.AutoCorrect.AutoFillFormulasInLists = False

    Set newWS = wb.Worksheets.Add( _
        After:=wb.Worksheets(wb.Worksheets.Count))

    newWS.Name = sheetName

    BuildBudgetSheet _
        ws:=newWS, _
        fixedObligations:=fixedObligations, _
        incomeSources:=incomeSources, _
        budgetYear:=budgetYear, _
        scheduleStart:=scheduleStart, _
        startingFormula:=startingFormula, _
        manualBalance:=manualBalance, _
        useManualBalance:=useManualBalance, _
        customCheckpoint:=customCheckpoint

    RepairAllForecastHeaderLayouts wb

    RestoreApplicationState _
        oldCalculation, oldAutoFill, oldEnableEvents, _
        oldScreenUpdating, oldDisplayAlerts

    stateCaptured = False

    newWS.Activate

    If budgetYear = Year(Date) Then
        GoToBudgetDate newWS, scheduleStart, Date
    Else
        newWS.Range("C1").Select
    End If

    MsgBox _
        "Budget sheet '" & sheetName & _
        "' was created successfully." & vbCrLf & vbCrLf & _
        "Normalized Annual Surplus is a fixed snapshot of " & _
        "the average monthly planning estimate." & vbCrLf & vbCrLf & _
        "Forecast-Period Change uses the actual scheduled " & _
        "dates in this forecast and may differ because of " & _
        "calendar occurrence counts or a partial-year start.", _
        vbInformation

    Exit Sub

CleanFail:
    errorMessage = Err.description

    If preflightStateCaptured Then
        Application.ScreenUpdating = preflightScreenUpdating
        preflightStateCaptured = False
    End If

    If Not newWS Is Nothing Then
        On Error Resume Next
        Application.DisplayAlerts = False
        newWS.Delete
        On Error GoTo 0
    End If

    If stateCaptured Then
        RestoreApplicationState _
            oldCalculation, oldAutoFill, oldEnableEvents, _
            oldScreenUpdating, oldDisplayAlerts
    End If

    MsgBox "The budget could not be created:" & _
           vbCrLf & vbCrLf & errorMessage, vbCritical

End Sub


Public Sub AddObligationRow( _
    Optional ByVal calledByButton As Boolean = True)

    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim newRow As ListRow

    On Error GoTo CleanFail

    Set ws = ThisWorkbook.Worksheets("Obligations")
    Set tbl = ws.ListObjects(OBLIGATION_TABLE)

    EnsureStartMonthColumn tbl
    EnsureValidationInfrastructure

    Set newRow = tbl.ListRows.Add(AlwaysInsert:=True)

    ConfigureObligationRow newRow

    ws.Activate
    ' Application.Goto newRow.Range.Cells(1, 1), True

    Exit Sub

CleanFail:
    MsgBox "The obligation row could not be added: " & _
           Err.description, vbCritical

End Sub


Public Sub AddIncomeSourceRow( _
    Optional ByVal calledByButton As Boolean = True)

    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim newRow As ListRow

    On Error GoTo CleanFail

    Set ws = ThisWorkbook.Worksheets("Income Setup")
    Set tbl = ws.ListObjects(INCOME_TABLE)

    EnsureValidationInfrastructure

    Set newRow = tbl.ListRows.Add(AlwaysInsert:=True)

    ConfigureIncomeRow newRow

    ws.Activate
    ' Application.Goto newRow.Range.Cells(1, 1), True

    Exit Sub

CleanFail:
    MsgBox "The income row could not be added: " & _
           Err.description, vbCritical

End Sub


'===============================================================================
' STARTING BALANCE AND PRIOR-YEAR SELECTION
'===============================================================================

Private Function ResolveStartingPlan( _
    ByVal wb As Workbook, _
    ByVal budgetYear As Long, _
    ByRef scheduleStart As Date, _
    ByRef startingFormula As String, _
    ByRef manualBalance As Double, _
    ByRef useManualBalance As Boolean, _
    ByRef customCheckpoint As Boolean) As Boolean

    Dim response As VbMsgBoxResult
    Dim selectedPriorSheet As Worksheet
    Dim priorSelectionCancelled As Boolean

    scheduleStart = DateSerial(budgetYear, 1, 1)
    startingFormula = vbNullString
    manualBalance = 0
    useManualBalance = False
    customCheckpoint = False

    If budgetYear = Year(Date) Then

        response = MsgBox( _
            "Should this forecast begin from a current-year " & _
            "end-of-day reconciliation checkpoint?" & vbCrLf & vbCrLf & _
            "Choose Yes to enter an actual cleared balance and date. " & _
            "Dates before the checkpoint will not be included." & _
            vbCrLf & vbCrLf & _
            "Choose No to begin on January 1.", _
            vbYesNoCancel + vbQuestion, _
            "Starting Point")

        If response = vbCancel Then Exit Function

        If response = vbYes Then

            If Not PromptForCheckpointDate( _
                budgetYear, scheduleStart) Then

                Exit Function
            End If

            If Not PromptForStartingBalance( _
                manualBalance, _
                "Enter the end-of-day cleared balance for " & _
                Format$(scheduleStart, "mmmm d, yyyy") & ":") Then

                Exit Function
            End If

            useManualBalance = True
            customCheckpoint = True
            ResolveStartingPlan = True
            Exit Function

        End If

    End If

    Set selectedPriorSheet = _
        SelectPriorYearSheet( _
            wb, budgetYear, priorSelectionCancelled)

    If priorSelectionCancelled Then Exit Function

    If Not selectedPriorSheet Is Nothing Then

        startingFormula = _
            PriorSheetBalanceFormula(selectedPriorSheet)

        ResolveStartingPlan = True
        Exit Function

    End If

    If Not PromptForStartingBalance( _
        manualBalance, _
        "No prior-year forecast was selected." & _
        vbCrLf & vbCrLf & _
        "Enter the starting balance for January 1, " & _
        budgetYear & ":") Then

        Exit Function
    End If

    useManualBalance = True
    ResolveStartingPlan = True

End Function


Private Function PromptForCheckpointDate( _
    ByVal budgetYear As Long, _
    ByRef checkpointDate As Date) As Boolean

    Dim response As Variant
    Dim suggestedDate As Date
    Dim parsedDate As Date

    suggestedDate = Date

    If Year(suggestedDate) <> budgetYear Then
        suggestedDate = DateSerial(budgetYear, 1, 1)
    End If

    Do
        response = Application.InputBox( _
            Prompt:="Enter the end-of-day reconciliation date:", _
            Title:="Checkpoint Date", _
            Default:=Format$(suggestedDate, "m/d/yyyy"), _
            Type:=2)

        If VarType(response) = vbBoolean Then Exit Function

        If IsDate(response) Then
            parsedDate = CDate(response)

            If Year(parsedDate) = budgetYear Then
                checkpointDate = DateValue(parsedDate)
                PromptForCheckpointDate = True
                Exit Function
            End If
        End If

        MsgBox "Enter a valid date within " & budgetYear & ".", _
               vbExclamation
    Loop

End Function


Private Function PromptForStartingBalance( _
    ByRef balanceValue As Double, _
    ByVal promptText As String) As Boolean

    Dim response As Variant

    response = Application.InputBox( _
        Prompt:=promptText, _
        Title:="Starting Balance", _
        Default:=0, _
        Type:=1)

    If VarType(response) = vbBoolean Then Exit Function

    If Not IsNumeric(response) Then
        MsgBox "Enter a numeric balance.", vbExclamation
        Exit Function
    End If

    balanceValue = CDbl(response)
    PromptForStartingBalance = True

End Function


Private Function SelectPriorYearSheet( _
    ByVal wb As Workbook, _
    ByVal budgetYear As Long, _
    ByRef userCancelled As Boolean) As Worksheet

    Dim priorYearText As String
    Dim matches() As Worksheet
    Dim matchCount As Long
    Dim ws As Worksheet
    Dim i As Long
    Dim j As Long
    Dim temp As Worksheet
    Dim promptText As String
    Dim response As Variant
    Dim selectionNumber As Long

    priorYearText = CStr(budgetYear - 1)
    userCancelled = False

    For Each ws In wb.Worksheets

        If IsPriorYearCandidate(ws, priorYearText) Then
            matchCount = matchCount + 1
            ReDim Preserve matches(1 To matchCount)
            Set matches(matchCount) = ws
        End If

    Next ws

    If matchCount = 0 Then Exit Function

    For i = 1 To matchCount - 1
        For j = i + 1 To matchCount

            If PriorSheetSortKey(matches(j)) > _
               PriorSheetSortKey(matches(i)) Then

                Set temp = matches(i)
                Set matches(i) = matches(j)
                Set matches(j) = temp
            End If

        Next j
    Next i

    If matchCount = 1 Then
        Set SelectPriorYearSheet = matches(1)
        Exit Function
    End If

    promptText = _
        "Select the prior-year forecast to use." & _
        vbCrLf & vbCrLf

    For i = 1 To matchCount
        promptText = promptText & i & ". " & _
                     matches(i).Name & vbCrLf
    Next i

    promptText = promptText & vbCrLf & _
                 "Enter 0 to use a manual starting balance."

    Do
        response = Application.InputBox( _
            Prompt:=promptText, _
            Title:="Choose Prior-Year Forecast", _
            Default:=1, _
            Type:=1)

        If VarType(response) = vbBoolean Then
            userCancelled = True
            Exit Function
        End If

        If IsNumeric(response) Then

            If CDbl(response) = Fix(CDbl(response)) Then

                selectionNumber = CLng(response)

                If selectionNumber = 0 Then Exit Function

                If selectionNumber >= 1 _
                   And selectionNumber <= matchCount Then

                    Set SelectPriorYearSheet = _
                        matches(selectionNumber)

                    Exit Function
                End If
            End If
        End If

        MsgBox "Enter a number from 0 to " & _
               matchCount & ".", vbExclamation
    Loop

End Function


Private Function IsPriorYearCandidate( _
    ByVal ws As Worksheet, _
    ByVal priorYearText As String) As Boolean

    Dim forecastTable As ListObject

    If ws.Name <> priorYearText _
       And Left$(ws.Name, Len(priorYearText) + 1) <> _
           priorYearText & "_" Then

        Exit Function
    End If

    Set forecastTable = GetForecastTableOrNothing(ws)

    IsPriorYearCandidate = Not forecastTable Is Nothing

End Function


Private Function PriorSheetSortKey( _
    ByVal ws As Worksheet) As Double

    Dim underscorePosition As Long
    Dim suffixText As String
    Dim parsedDate As Date

    underscorePosition = InStr(1, ws.Name, "_")

    If underscorePosition > 0 Then
        suffixText = Mid$( _
            ws.Name, underscorePosition + 1, 8)

        If Len(suffixText) = 8 _
           And IsNumeric(suffixText) Then

            On Error Resume Next

            parsedDate = DateSerial( _
                CLng(Left$(suffixText, 4)), _
                CLng(Mid$(suffixText, 5, 2)), _
                CLng(Right$(suffixText, 2)))

            If Err.Number = 0 Then
                PriorSheetSortKey = _
                    CDbl(parsedDate) * 1000 + ws.Index
            End If

            Err.Clear
            On Error GoTo 0

            Exit Function
        End If
    End If

    PriorSheetSortKey = ws.Index

End Function


Private Function PriorSheetBalanceFormula( _
    ByVal priorSheet As Worksheet) As String

    Dim forecastTable As ListObject
    Dim finalCell As Range

    Set forecastTable = _
        GetForecastTableOrNothing(priorSheet)

    If forecastTable Is Nothing Then
        Err.Raise vbObjectError + 1400, _
                  "PriorSheetBalanceFormula", _
                  "The selected prior-year sheet is not a valid forecast."
    End If

    If forecastTable.DataBodyRange Is Nothing Then
        PriorSheetBalanceFormula = "=0"
        Exit Function
    End If

    Set finalCell = forecastTable.ListColumns( _
        "Running Balance").DataBodyRange.Cells( _
        forecastTable.ListRows.Count, 1)

    PriorSheetBalanceFormula = _
        "='" & Replace(priorSheet.Name, "'", "''") & _
        "'!" & finalCell.address(False, False)

End Function


Private Function GetForecastTableOrNothing( _
    ByVal ws As Worksheet) As ListObject

    Dim tbl As ListObject

    For Each tbl In ws.ListObjects

        If TableHasColumn(tbl, "Date") _
           And TableHasColumn(tbl, "Running Balance") _
           And TableHasColumn(tbl, "Marker") Then

            Set GetForecastTableOrNothing = tbl
            Exit Function
        End If

    Next tbl

End Function


Private Function TableHasColumn( _
    ByVal tbl As ListObject, _
    ByVal columnName As String) As Boolean

    Dim item As ListColumn

    On Error Resume Next
    Set item = tbl.ListColumns(columnName)
    TableHasColumn = Not item Is Nothing
    On Error GoTo 0

End Function


'===============================================================================
' BUDGET CONSTRUCTION
'===============================================================================

Private Sub BuildBudgetSheet( _
    ByVal ws As Worksheet, _
    ByVal fixedObligations As ListObject, _
    ByVal incomeSources As ListObject, _
    ByVal budgetYear As Long, _
    ByVal scheduleStart As Date, _
    ByVal startingFormula As String, _
    ByVal manualBalance As Double, _
    ByVal useManualBalance As Boolean, _
    ByVal customCheckpoint As Boolean)

    Dim firstRow As Long
    Dim lastRow As Long
    Dim currentRow As Long
    Dim obligationRow As Long
    Dim currentDate As Date

    Dim description As String
    Dim expenseFormula As String
    Dim incomeDescription As String
    Dim incomeFormula As String

    Dim obligationName As String
    Dim frequency As String
    Dim typicalDay As String
    Dim startMonth As String
    Dim lastDayValue As Variant
    Dim amount As Double

    Dim headers As Variant
    Dim headerIndex As Long
    Dim tbl As ListObject

    Dim obligationData As Variant
    Dim obligationCount As Long
    Dim obligationColumns As Variant

    Dim incomeData As Variant
    Dim incomeCount As Long
    Dim incomeColumns As Variant

    firstRow = 8

    lastRow = firstRow + _
        DateDiff( _
            "d", scheduleStart, _
            DateSerial(budgetYear, 12, 31))

    CacheForecastSourceData _
        fixedObligations, incomeSources, _
        obligationData, obligationCount, _
        obligationColumns, _
        incomeData, incomeCount, _
        incomeColumns

    ws.Cells.Clear
    ws.Cells.Font.Strikethrough = False
    ws.Cells.FormatConditions.Delete

    SetBudgetColumnWidths ws

    ws.Range("C1:J1").Merge
    ws.Range("C1").Value = _
        UCase$(PRODUCT_NAME) & " " & ChrW(&H2014) & " " & budgetYear & " FORECAST"

    ws.Range("C2:J2").Merge
    ws.Range("C2").Value = _
        "Planning note: normalized monthly figures are planning averages; " & _
        "forecast totals use actual calendar occurrences."

    CreateMergedBlock ws, "C3:D3", "STARTING BALANCE"
    CreateMergedBlock ws, "E3:F3", "YEAR-END BALANCE"
    CreateMergedBlock ws, "G3:H3", "LAST X DATE"
    CreateMergedBlock ws, "I3:J3", "LOW AFTER LAST X"

    ws.Range("C4:D4").Merge
    ws.Range("E4:F4").Merge
    ws.Range("G4:H4").Merge
    ws.Range("I4:J4").Merge

    CreateMergedBlock ws, "C5:D5", _
        "LOW AFTER LAST X DATE"

    CreateMergedBlock ws, "E5:F5", _
        "NORMALIZED ANNUAL SURPLUS"

    CreateMergedBlock ws, "G5:H5", _
        "FORECAST-PERIOD CHANGE"

    CreateMergedBlock ws, "I5:J5", _
        "VARIANCE VS NORMALIZED"

    ws.Range("C6:D6").Merge
    ws.Range("E6:F6").Merge
    ws.Range("G6:H6").Merge
    ws.Range("I6:J6").Merge

    If useManualBalance Then
        ws.Range("C4").Value = manualBalance
    Else
        ws.Range("C4").Formula = startingFormula
    End If

    ws.Range("E4").Formula = _
        "=IF(SUMPRODUCT(--NOT(ISNUMBER(H" & firstRow & ":H" & lastRow & _
        ")))>0,"""",H" & lastRow & ")"

    ws.Range("G4").Formula = _
        "=IF(SUMPRODUCT(--NOT(ISNUMBER(H" & firstRow & ":H" & lastRow & _
        ")))>0,"""",IFERROR(LOOKUP(2,1/(J" & firstRow & _
        ":J" & lastRow & "=""X""),C" & firstRow & _
        ":C" & lastRow & "),""""))"

    ws.Range("I4").Formula = _
        "=IF(SUMPRODUCT(--NOT(ISNUMBER(H" & firstRow & ":H" & lastRow & _
        ")))>0,""Forecast contains an invalid balance value"",IF(COUNTIF(J" & _
        firstRow & ":J" & lastRow & ",""X"")=0,MIN(H" & firstRow & ":H" & lastRow & _
        "),MIN(INDEX(H:H,LOOKUP(2,1/(J" & firstRow & _
        ":J" & lastRow & "=""X""),ROW(J" & firstRow & _
        ":J" & lastRow & "))):H" & lastRow & ")))"

    ws.Range("C6").Formula = _
        "=IF(SUMPRODUCT(--NOT(ISNUMBER(H" & firstRow & ":H" & lastRow & _
        ")))>0,"""",IFERROR(AGGREGATE(15,6,C" & firstRow & _
        ":C" & lastRow & "/((C" & firstRow & ":C" & _
        lastRow & ">=IF(G4="""",C" & firstRow & ",G4))*" & _
        "(H" & firstRow & ":H" & lastRow & "=I4)),1),""""))"

    'Capture a fixed snapshot at generation time.
    ws.Range("E6").Value = _
        ThisWorkbook.Worksheets( _
            "Budget Summary").Range("B10").Value

    ws.Range("G6").Formula = "=IF(E4="""","""",E4-C4)"
    ws.Range("I6").Formula = "=IF(OR(G6="""",E6=""""),"""",G6-E6)"

    headers = Array( _
        "Balance", "Day #", "Date", "Income", "Amount In", _
        "Planned Expenses", "Amount Out", "Running Balance", _
        "Day", "Marker")

    For headerIndex = LBound(headers) To UBound(headers)
        ws.Cells(7, headerIndex + 1).Value = _
            headers(headerIndex)
    Next headerIndex

    Set tbl = ws.ListObjects.Add( _
        xlSrcRange, ws.Range("A7:J" & lastRow), , xlYes)

    tbl.Name = UniqueTableName( _
        ThisWorkbook, _
        "Budget_" & CleanObjectName(ws.Name))

    tbl.TableStyle = "TableStyleMedium2"

    For currentRow = firstRow To lastRow

        currentDate = _
            scheduleStart + currentRow - firstRow

        description = vbNullString
        expenseFormula = vbNullString
        incomeDescription = vbNullString
        incomeFormula = vbNullString

        For obligationRow = 1 To obligationCount

            obligationName = Trim$(CStr( _
                obligationData( _
                    obligationRow, obligationColumns(0))))

            If Len(obligationName) > 0 Then

                frequency = Trim$(CStr( _
                    obligationData( _
                        obligationRow, obligationColumns(1))))

                typicalDay = Trim$(CStr( _
                    obligationData( _
                        obligationRow, obligationColumns(2))))

                startMonth = Trim$(CStr( _
                    obligationData( _
                        obligationRow, obligationColumns(3))))

                lastDayValue = obligationData( _
                    obligationRow, obligationColumns(4))

                If IsObligationDate( _
                    currentDate, frequency, typicalDay, _
                    lastDayValue, startMonth) Then

                    amount = CDbl(obligationData( _
                        obligationRow, obligationColumns(5)))

                    AppendText _
                        description, obligationName, " / "

                    AppendText _
                        expenseFormula, _
                        FormulaNumber(amount), "+"
                End If

            End If

        Next obligationRow

        BuildIncomeForDate _
            currentDate, incomeData, incomeCount, _
            incomeColumns, _
            incomeDescription, incomeFormula

        ws.Cells(currentRow, "A").Formula = _
            "=H" & currentRow

        ws.Cells(currentRow, "B").Value = _
            currentRow - firstRow + 1

        ws.Cells(currentRow, "C").Value = currentDate
        ws.Cells(currentRow, "D").Value = incomeDescription

        If Len(incomeFormula) > 0 Then
            ws.Cells(currentRow, "E").Formula = _
                "=" & incomeFormula
        Else
            ws.Cells(currentRow, "E").Formula = "=0"
        End If

        ws.Cells(currentRow, "F").Value = description

        If Len(expenseFormula) > 0 Then
            ws.Cells(currentRow, "G").Formula = _
                "=" & expenseFormula
        Else
            ws.Cells(currentRow, "G").Formula = "=0"
        End If

        If currentRow = firstRow _
           And customCheckpoint Then

            'Checkpoint is an end-of-day cleared balance.
            'Do not apply this date's scheduled activity again.
            ws.Cells(currentRow, "D").ClearContents
            ws.Cells(currentRow, "E").Formula = "=0"
            ws.Cells(currentRow, "F").ClearContents
            ws.Cells(currentRow, "G").Formula = "=0"

            ws.Cells(currentRow, "H").Value = manualBalance
            ws.Cells(currentRow, "J").Value = "X"

        ElseIf currentRow = firstRow Then

            ws.Cells(currentRow, "H").Formula = _
                "=$C$4+E" & currentRow & _
                "-G" & currentRow

            ws.Cells(currentRow, "J").ClearContents

        Else

            ws.Cells(currentRow, "H").Formula = _
                "=H" & (currentRow - 1) & _
                "+E" & currentRow & _
                "-G" & currentRow

            ws.Cells(currentRow, "J").ClearContents

        End If

        ws.Cells(currentRow, "I").Formula = _
            "=TEXT(C" & currentRow & ",""dddd"")"

    Next currentRow

    AddMarkerValidation _
        ws.Range("J" & firstRow & ":J" & lastRow)

    ApplyBudgetFormatting ws, firstRow, lastRow

    ws.Columns("A:B").Hidden = True

    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("C8").Select
    ActiveWindow.FreezePanes = True

    ws.Calculate

End Sub


Private Sub CacheForecastSourceData( _
    ByVal fixedObligations As ListObject, _
    ByVal incomeSources As ListObject, _
    ByRef obligationData As Variant, _
    ByRef obligationCount As Long, _
    ByRef obligationColumns As Variant, _
    ByRef incomeData As Variant, _
    ByRef incomeCount As Long, _
    ByRef incomeColumns As Variant)

    obligationColumns = Array( _
        fixedObligations.ListColumns("Obligation").Index, _
        fixedObligations.ListColumns("Frequency").Index, _
        fixedObligations.ListColumns("Typical Day").Index, _
        fixedObligations.ListColumns("Start Month").Index, _
        fixedObligations.ListColumns( _
            "Biweekly Anchor Date").Index, _
        fixedObligations.ListColumns("Amount").Index)

    If Not fixedObligations.DataBodyRange Is Nothing Then
        obligationData = fixedObligations.DataBodyRange.Value2
        obligationCount = fixedObligations.ListRows.Count
    End If

    incomeColumns = Array( _
        incomeSources.ListColumns("Person").Index, _
        incomeSources.ListColumns("Employer").Index, _
        incomeSources.ListColumns("Display Label").Index, _
        incomeSources.ListColumns("Frequency").Index, _
        incomeSources.ListColumns("Timing Method").Index, _
        incomeSources.ListColumns("Timing 1").Index, _
        incomeSources.ListColumns("Timing 2").Index, _
        incomeSources.ListColumns( _
            "Biweekly Anchor Date").Index, _
        incomeSources.ListColumns("Pay Amount").Index)

    If Not incomeSources.DataBodyRange Is Nothing Then
        incomeData = incomeSources.DataBodyRange.Value2
        incomeCount = incomeSources.ListRows.Count
    End If

End Sub


Private Sub BuildIncomeForDate( _
    ByVal targetDate As Date, _
    ByRef incomeData As Variant, _
    ByVal incomeCount As Long, _
    ByRef incomeColumns As Variant, _
    ByRef description As String, _
    ByRef incomeFormula As String)

    Dim rowNumber As Long
    Dim person As String
    Dim employer As String
    Dim displayLabel As String
    Dim frequency As String
    Dim timingMethod As String
    Dim timing1 As String
    Dim timing2 As String
    Dim lastPayDate As Variant
    Dim payAmount As Double
    Dim label As String

    For rowNumber = 1 To incomeCount

        person = Trim$(CStr( _
            incomeData(rowNumber, incomeColumns(0))))

        employer = Trim$(CStr( _
            incomeData(rowNumber, incomeColumns(1))))

        displayLabel = Trim$(CStr( _
            incomeData(rowNumber, incomeColumns(2))))

        If Len(person & employer & displayLabel) > 0 Then

            frequency = Trim$(CStr( _
                incomeData(rowNumber, incomeColumns(3))))

            timingMethod = Trim$(CStr( _
                incomeData(rowNumber, incomeColumns(4))))

            timing1 = Trim$(CStr( _
                incomeData(rowNumber, incomeColumns(5))))

            timing2 = Trim$(CStr( _
                incomeData(rowNumber, incomeColumns(6))))

            lastPayDate = incomeData( _
                rowNumber, incomeColumns(7))

            If IsIncomeDate( _
                targetDate, frequency, timingMethod, _
                timing1, timing2, lastPayDate) Then

                payAmount = CDbl(incomeData( _
                    rowNumber, incomeColumns(8)))

                label = IncomeDisplayName( _
                    person, employer, displayLabel)

                AppendText description, label, " / "

                AppendText incomeFormula, _
                    FormulaNumber(payAmount), "+"
            End If

        End If

    Next rowNumber

End Sub


'===============================================================================
' SCHEDULING RULES
'===============================================================================

Private Function IsIncomeDate( _
    ByVal targetDate As Date, _
    ByVal frequency As String, _
    ByVal timingMethod As String, _
    ByVal timing1 As String, _
    ByVal timing2 As String, _
    ByVal lastPayValue As Variant) As Boolean

    Dim anchorDate As Date
    Dim normalizedFrequency As String
    Dim normalizedMethod As String
    Dim firstPayDate As Date
    Dim secondPayDate As Date

    normalizedFrequency = LCase$(Trim$(frequency))
    normalizedMethod = LCase$(Trim$(timingMethod))

    Select Case normalizedFrequency

        Case "weekly"

            IsIncomeDate = _
                Weekday(targetDate, vbSunday) = _
                WeekdayFromName(timing1)

        Case "biweekly", "bi-weekly"

            If Not TryGetAnchorDate( _
                lastPayValue, anchorDate) Then

                Err.Raise vbObjectError + 1100, _
                    "IsIncomeDate", _
                    "Biweekly income requires a Biweekly Anchor Date."
            End If

            If targetDate >= anchorDate Then
                IsIncomeDate = _
                    DateDiff("d", anchorDate, targetDate) Mod 14 = 0
            Else
                IsIncomeDate = False
            End If

        Case "semimonthly"

            If normalizedMethod = "calendar day" Then

                GetDistinctSemimonthlyDates _
                    Year(targetDate), Month(targetDate), _
                    timing1, timing2, _
                    firstPayDate, secondPayDate

                IsIncomeDate = _
                    targetDate = firstPayDate _
                    Or targetDate = secondPayDate

            Else

                IsIncomeDate = _
                    MatchesWeekdayPattern( _
                        targetDate, timing1) _
                    Or MatchesWeekdayPattern( _
                        targetDate, timing2)
            End If

        Case "monthly"

            If normalizedMethod = "calendar day" Then
                IsIncomeDate = _
                    MatchesCalendarDay(targetDate, timing1)
            Else
                IsIncomeDate = _
                    MatchesWeekdayPattern(targetDate, timing1)
            End If

    End Select

End Function


Private Sub GetDistinctSemimonthlyDates( _
    ByVal targetYear As Long, _
    ByVal targetMonth As Long, _
    ByVal timing1 As String, _
    ByVal timing2 As String, _
    ByRef firstPayDate As Date, _
    ByRef secondPayDate As Date)

    Dim requestedDay1 As Long
    Dim requestedDay2 As Long
    Dim finalDay As Long
    Dim actualDay1 As Long
    Dim actualDay2 As Long

    requestedDay1 = ExtractDayNumber(timing1)
    requestedDay2 = ExtractDayNumber(timing2)

    finalDay = Day(DateSerial( _
        targetYear, targetMonth + 1, 0))

    actualDay1 = requestedDay1
    actualDay2 = requestedDay2

    If actualDay1 > finalDay Then actualDay1 = finalDay
    If actualDay2 > finalDay Then actualDay2 = finalDay

    If actualDay1 = actualDay2 Then
        'If both rules adjust to the same month-end date, count one occurrence.
        actualDay2 = actualDay1
    End If

    firstPayDate = DateSerial( _
        targetYear, targetMonth, actualDay1)

    secondPayDate = DateSerial( _
        targetYear, targetMonth, actualDay2)

End Sub


Private Function IsObligationDate( _
    ByVal targetDate As Date, _
    ByVal frequency As String, _
    ByVal typicalDay As String, _
    ByVal lastDayValue As Variant, _
    ByVal startMonth As String) As Boolean

    Dim normalizedFrequency As String
    Dim scheduledDay As Long
    Dim targetWeekday As Long
    Dim annualMonth As Long
    Dim quarterlyStart As Long
    Dim anchorDate As Date

    normalizedFrequency = LCase$(Trim$(frequency))
    scheduledDay = ExtractDayNumber(typicalDay)
    targetWeekday = WeekdayFromName(typicalDay)

    Select Case normalizedFrequency

        Case "four times monthly", "weekly (4x)"

            If Weekday(targetDate, vbSunday) = _
               targetWeekday Then

                IsObligationDate = _
                    WeekdayOccurrenceInMonth( _
                        targetDate) <= 4
            End If

        Case "biweekly", "bi-weekly"

            If Not TryGetAnchorDate( _
                lastDayValue, anchorDate) Then

                Err.Raise vbObjectError + 1101, _
                    "IsObligationDate", _
                    "A biweekly obligation requires a Biweekly Anchor Date."
            End If

            If targetDate >= anchorDate Then
                IsObligationDate = _
                    DateDiff("d", anchorDate, targetDate) Mod 14 = 0
            Else
                IsObligationDate = False
            End If

        Case "weekly"

            IsObligationDate = _
                Weekday(targetDate, vbSunday) = _
                targetWeekday

        Case "quarterly"

            quarterlyStart = _
                MonthNumberFromName(startMonth)

            If quarterlyStart > 0 Then

                If ((Month(targetDate) - _
                    quarterlyStart + 12) Mod 3) = 0 Then

                    IsObligationDate = _
                        Day(targetDate) = _
                        AdjustedDay( _
                            targetDate, scheduledDay)
                End If

            End If

        Case "monthly"

            IsObligationDate = _
                Day(targetDate) = _
                AdjustedDay(targetDate, scheduledDay)

        Case Else

            If Left$(normalizedFrequency, 6) = _
               "annual" Then

                annualMonth = _
                    MonthFromFrequency( _
                        normalizedFrequency)

                If Month(targetDate) = annualMonth Then

                    IsObligationDate = _
                        Day(targetDate) = _
                        AdjustedDay( _
                            targetDate, scheduledDay)
                End If

            End If

    End Select

End Function


Private Function WeekdayOccurrenceInMonth( _
    ByVal targetDate As Date) As Long

    WeekdayOccurrenceInMonth = _
        ((Day(targetDate) - 1) \ 7) + 1

End Function


Private Function MatchesCalendarDay( _
    ByVal targetDate As Date, _
    ByVal timingText As String) As Boolean

    Dim requestedDay As Long

    requestedDay = ExtractDayNumber(timingText)

    If requestedDay = 0 Then Exit Function

    MatchesCalendarDay = _
        Day(targetDate) = _
        AdjustedDay(targetDate, requestedDay)

End Function


Private Function MatchesWeekdayPattern( _
    ByVal targetDate As Date, _
    ByVal patternText As String) As Boolean

    Dim parts() As String
    Dim ordinalText As String
    Dim weekdayText As String
    Dim ordinal As Long
    Dim occurrence As Long

    patternText = Trim$(patternText)

    If Len(patternText) = 0 Then Exit Function

    parts = Split(patternText, " ")

    If UBound(parts) < 1 Then Exit Function

    ordinalText = LCase$(parts(0))
    weekdayText = parts(UBound(parts))

    If ordinalText = "5th" Then
        ordinalText = "last"
    End If

    If Weekday(targetDate, vbSunday) <> _
       WeekdayFromName(weekdayText) Then

        Exit Function
    End If

    If ordinalText = "last" Then

        MatchesWeekdayPattern = _
            Month(targetDate + 7) <> _
            Month(targetDate)

        Exit Function
    End If

    ordinalText = Replace(ordinalText, "st", "")
    ordinalText = Replace(ordinalText, "nd", "")
    ordinalText = Replace(ordinalText, "rd", "")
    ordinalText = Replace(ordinalText, "th", "")

    If Not IsNumeric(ordinalText) Then Exit Function

    ordinal = CLng(ordinalText)
    occurrence = ((Day(targetDate) - 1) \ 7) + 1

    MatchesWeekdayPattern = occurrence = ordinal

End Function


Private Function TryWeekdayPatternDate( _
    ByVal targetYear As Long, _
    ByVal targetMonth As Long, _
    ByVal patternText As String, _
    ByRef resultDate As Date) As Boolean

    Dim parts() As String
    Dim ordinalText As String
    Dim weekdayText As String
    Dim targetWeekday As Long
    Dim occurrence As Long
    Dim firstDate As Date
    Dim finalDate As Date
    Dim dayNumber As Long

    On Error GoTo InvalidPattern

    parts = Split(Trim$(patternText), " ")

    If UBound(parts) <> 1 Then Exit Function

    ordinalText = LCase$(parts(0))
    weekdayText = parts(1)

    If ordinalText = "5th" Then
        ordinalText = "last"
    End If

    targetWeekday = WeekdayFromName(weekdayText)

    If targetWeekday = 0 Then Exit Function

    firstDate = DateSerial( _
        targetYear, targetMonth, 1)

    finalDate = DateSerial( _
        targetYear, targetMonth + 1, 0)

    If ordinalText = "last" Then

        dayNumber = Day(finalDate) - _
            ((Weekday(finalDate, vbSunday) - _
              targetWeekday + 7) Mod 7)

    Else

        ordinalText = Replace(ordinalText, "st", "")
        ordinalText = Replace(ordinalText, "nd", "")
        ordinalText = Replace(ordinalText, "rd", "")
        ordinalText = Replace(ordinalText, "th", "")

        If Not IsNumeric(ordinalText) Then Exit Function

        occurrence = CLng(ordinalText)

        dayNumber = 1 + _
            ((targetWeekday - _
              Weekday(firstDate, vbSunday) + 7) Mod 7) + _
            7 * (occurrence - 1)
    End If

    resultDate = DateSerial( _
        targetYear, targetMonth, dayNumber)

    If Month(resultDate) <> targetMonth Then Exit Function

    TryWeekdayPatternDate = True
    Exit Function

InvalidPattern:
    TryWeekdayPatternDate = False

End Function


Private Function AdjustedDay( _
    ByVal targetDate As Date, _
    ByVal requestedDay As Long) As Long

    Dim finalDay As Long

    finalDay = Day(DateSerial( _
        Year(targetDate), Month(targetDate) + 1, 0))

    If requestedDay > finalDay Then
        AdjustedDay = finalDay
    Else
        AdjustedDay = requestedDay
    End If

End Function


Private Function TryGetAnchorDate( _
    ByVal sourceValue As Variant, _
    ByRef resultDate As Date) As Boolean

    Dim parts() As String
    Dim dateText As String

    On Error GoTo InvalidDate

    If IsEmpty(sourceValue) Then Exit Function
    If IsError(sourceValue) Then Exit Function

    If Len(Trim$(CStr(sourceValue))) = 0 Then _
        Exit Function

    If IsNumeric(sourceValue) Then
        resultDate = CDate(CDbl(sourceValue))
        TryGetAnchorDate = True
        Exit Function
    End If

    If IsDate(sourceValue) Then
        resultDate = CDate(sourceValue)
        TryGetAnchorDate = True
        Exit Function
    End If

    dateText = Trim$(CStr(sourceValue))
    parts = Split(dateText, "-")

    If UBound(parts) = 2 _
       And Len(parts(0)) = 4 Then

        resultDate = DateSerial( _
            CLng(parts(0)), _
            CLng(parts(1)), _
            CLng(parts(2)))

        TryGetAnchorDate = True
    End If

    Exit Function

InvalidDate:
    TryGetAnchorDate = False

End Function


Private Function ExtractDayNumber( _
    ByVal sourceText As String) As Long

    Dim digits As String
    Dim position As Long
    Dim character As String

    For position = 1 To Len(sourceText)

        character = Mid$(sourceText, position, 1)

        If character Like "#" Then
            digits = digits & character
        End If

    Next position

    If Len(digits) > 0 Then
        ExtractDayNumber = CLng(digits)
    End If

End Function


Private Function WeekdayFromName( _
    ByVal dayName As String) As Long

    Select Case LCase$(Trim$(dayName))
        Case "sunday": WeekdayFromName = vbSunday
        Case "monday": WeekdayFromName = vbMonday
        Case "tuesday": WeekdayFromName = vbTuesday
        Case "wednesday": WeekdayFromName = vbWednesday
        Case "thursday": WeekdayFromName = vbThursday
        Case "friday": WeekdayFromName = vbFriday
        Case "saturday": WeekdayFromName = vbSaturday
    End Select

End Function


Private Function MonthNumberFromName( _
    ByVal monthName As String) As Long

    Select Case LCase$(Trim$(monthName))
        Case "january", "jan": MonthNumberFromName = 1
        Case "february", "feb": MonthNumberFromName = 2
        Case "march", "mar": MonthNumberFromName = 3
        Case "april", "apr": MonthNumberFromName = 4
        Case "may": MonthNumberFromName = 5
        Case "june", "jun": MonthNumberFromName = 6
        Case "july", "jul": MonthNumberFromName = 7
        Case "august", "aug": MonthNumberFromName = 8
        Case "september", "sep": MonthNumberFromName = 9
        Case "october", "oct": MonthNumberFromName = 10
        Case "november", "nov": MonthNumberFromName = 11
        Case "december", "dec": MonthNumberFromName = 12
    End Select

End Function


Private Function MonthFromFrequency( _
    ByVal frequency As String) As Long

    Dim monthNames As Variant
    Dim i As Long

    monthNames = Array( _
        "jan", "feb", "mar", "apr", "may", "jun", _
        "jul", "aug", "sep", "oct", "nov", "dec")

    For i = LBound(monthNames) To UBound(monthNames)

        If InStr( _
            1, frequency, monthNames(i), _
            vbTextCompare) > 0 Then

            MonthFromFrequency = i + 1
            Exit Function
        End If

    Next i

End Function


'===============================================================================
' VALIDATION INFRASTRUCTURE
'===============================================================================

Private Sub MigrateBiweeklyAnchorColumnNames( _
    ByVal incomeWS As Worksheet, _
    ByVal obligationsWS As Worksheet)

    Dim incomeSources As ListObject
    Dim fixedObligations As ListObject

    Set incomeSources = incomeWS.ListObjects(INCOME_TABLE)
    Set fixedObligations = obligationsWS.ListObjects(OBLIGATION_TABLE)

    On Error Resume Next

    incomeSources.ListColumns("Last Pay Date").Name = _
        "Biweekly Anchor Date"

    fixedObligations.ListColumns("Last Day").Name = _
        "Biweekly Anchor Date"

    On Error GoTo 0

End Sub


Private Sub RefreshProductReleaseText( _
    ByVal incomeWS As Worksheet, _
    ByVal obligationsWS As Worksheet)

    Dim summaryWS As Worksheet
    Dim ws As Worksheet

    Set summaryWS = _
        GetWorksheetOrNothing(ThisWorkbook, "Budget Summary")

    incomeWS.Range("A1").Value = _
        UCase$(PRODUCT_NAME) & " " & ChrW(&H2014) & " INCOME SETUP"

    incomeWS.Range("A2").Value = _
        "Add as many household income sources as needed. " & _
        "Blank identity fields disable a row. Examples: " & _
        "Wednesday, Day 1, or 1st Friday. Biweekly income " & _
        "requires a Biweekly Anchor Date."

    obligationsWS.Range("A1").Value = _
        UCase$(PRODUCT_NAME) & " " & ChrW(&H2014) & " OBLIGATIONS"

    obligationsWS.Range("A2").Value = _
        "Recurring expenses used by " & PRODUCT_NAME & " forecasts. " & _
        "Bi-weekly items use Biweekly Anchor Date as their " & _
        "14-day anchor."

    If Not summaryWS Is Nothing Then
        summaryWS.Range("A1").Value = UCase$(PRODUCT_NAME)
        summaryWS.Range("A31").Value = "Supported frequencies"
        summaryWS.Range("B31").Value = _
            "Weekly, Biweekly, Semimonthly, and Monthly."
    End If

    ' Refresh branding in existing instructions and previously generated
    ' forecasts without changing worksheet, table, or macro identifiers.
    For Each ws In ThisWorkbook.Worksheets
        ws.UsedRange.Replace _
            What:="CASHCAST", _
            Replacement:=UCase$(PRODUCT_NAME), _
            LookAt:=xlPart, _
            SearchOrder:=xlByRows, _
            MatchCase:=True

        ws.UsedRange.Replace _
            What:="CashCast", _
            Replacement:=PRODUCT_NAME, _
            LookAt:=xlPart, _
            SearchOrder:=xlByRows, _
            MatchCase:=True
    Next ws

End Sub


Private Sub EnsureValidationInfrastructure()

    Dim incomeWS As Worksheet
    Dim obligationsWS As Worksheet

    Dim weekdays As Variant
    Dim ordinals As Variant
    Dim months As Variant
    Dim frequencies As Variant

    Dim rowNumber As Long
    Dim ordinalIndex As Long
    Dim weekdayIndex As Long

    Set incomeWS = _
        ThisWorkbook.Worksheets("Income Setup")

    Set obligationsWS = _
        ThisWorkbook.Worksheets("Obligations")

    MigrateBiweeklyAnchorColumnNames incomeWS, obligationsWS
    RefreshProductReleaseText incomeWS, obligationsWS

    weekdays = Array( _
        "Sunday", "Monday", "Tuesday", "Wednesday", _
        "Thursday", "Friday", "Saturday")

    ordinals = Array( _
        "1st", "2nd", "3rd", "4th", "5th", "Last")

    months = Array( _
        "January", "February", "March", "April", _
        "May", "June", "July", "August", _
        "September", "October", "November", "December")

    frequencies = Array( _
        "Monthly", "Weekly", FOUR_TIMES_MONTHLY, _
        "Bi-weekly", "Quarterly", _
        "Annual (Jan)", "Annual (Feb)", "Annual (Mar)", _
        "Annual (Apr)", "Annual (May)", "Annual (Jun)", _
        "Annual (Jul)", "Annual (Aug)", "Annual (Sep)", _
        "Annual (Oct)", "Annual (Nov)", "Annual (Dec)")

    incomeWS.Range("L1:L80").ClearContents

    rowNumber = 1

    For weekdayIndex = LBound(weekdays) To UBound(weekdays)

        incomeWS.Cells(rowNumber, "L").Value = _
            weekdays(weekdayIndex)

        rowNumber = rowNumber + 1
    Next weekdayIndex

    For weekdayIndex = 1 To 31

        incomeWS.Cells(rowNumber, "L").Value = _
            "Day " & weekdayIndex

        rowNumber = rowNumber + 1
    Next weekdayIndex

    For ordinalIndex = LBound(ordinals) To UBound(ordinals)

        For weekdayIndex = LBound(weekdays) To UBound(weekdays)

            incomeWS.Cells(rowNumber, "L").Value = _
                ordinals(ordinalIndex) & " " & _
                weekdays(weekdayIndex)

            rowNumber = rowNumber + 1
        Next weekdayIndex

    Next ordinalIndex

    obligationsWS.Range("J1:L38").ClearContents

    For weekdayIndex = LBound(weekdays) To UBound(weekdays)

        obligationsWS.Cells( _
            weekdayIndex + 1, "J").Value = _
            weekdays(weekdayIndex)

    Next weekdayIndex

    For weekdayIndex = 1 To 31

        obligationsWS.Cells( _
            weekdayIndex + 7, "J").Value = _
            "Day " & weekdayIndex

    Next weekdayIndex

    For rowNumber = LBound(frequencies) To UBound(frequencies)

        obligationsWS.Cells( _
            rowNumber + 1, "K").Value = _
            frequencies(rowNumber)

    Next rowNumber

    For rowNumber = LBound(months) To UBound(months)

        obligationsWS.Cells( _
            rowNumber + 1, "L").Value = _
            months(rowNumber)

    Next rowNumber

    incomeWS.Columns("L").Hidden = True
    obligationsWS.Columns("J:L").Hidden = True

    MigrateLegacyFourTimesMonthlyValues

    ReplaceWorkbookName _
        "IncomeTimingOptions", _
        "='Income Setup'!$L$1:$L$80"

    ReplaceWorkbookName _
        "ObligationTimingOptions", _
        "=Obligations!$J$1:$J$38"

    ReplaceWorkbookName _
        "ObligationFrequencyOptions", _
        "=Obligations!$K$1:$K$17"

    ReplaceWorkbookName _
        "QuarterlyStartMonths", _
        "=Obligations!$L$1:$L$12"

End Sub


Private Sub MigrateLegacyFourTimesMonthlyValues()

    Dim tbl As ListObject
    Dim rowNumber As Long
    Dim frequency As String

    Set tbl = ThisWorkbook.Worksheets("Obligations") _
        .ListObjects(OBLIGATION_TABLE)

    If tbl.DataBodyRange Is Nothing Then Exit Sub

    For rowNumber = 1 To tbl.ListRows.Count

        frequency = Trim$(CStr(TableValue( _
            tbl, "Frequency", rowNumber)))

        If StrComp( _
            frequency, LEGACY_FOUR_TIMES_MONTHLY, _
            vbTextCompare) = 0 Then

            tbl.ListColumns("Frequency") _
               .DataBodyRange.Cells(rowNumber, 1).Value = _
                FOUR_TIMES_MONTHLY
        End If

    Next rowNumber

End Sub


Private Sub ReplaceWorkbookName( _
    ByVal nameText As String, _
    ByVal refersToText As String)

    On Error Resume Next
    ThisWorkbook.Names(nameText).Delete
    On Error GoTo 0

    ThisWorkbook.Names.Add _
        Name:=nameText, _
        RefersTo:=refersToText

End Sub


Private Sub EnsureStartMonthColumn( _
    ByVal tbl As ListObject)

    Dim startMonthColumn As ListColumn
    Dim rowNumber As Long
    Dim frequency As String
    Dim currentValue As String

    Set startMonthColumn = _
        GetTableColumnOrNothing(tbl, "Start Month")

    If startMonthColumn Is Nothing Then

        Set startMonthColumn = tbl.ListColumns.Add
        startMonthColumn.Name = "Start Month"
    End If

    If Not startMonthColumn.DataBodyRange Is Nothing Then

        For rowNumber = 1 To tbl.ListRows.Count

            frequency = Trim$(CStr(TableValue( _
                tbl, "Frequency", rowNumber)))

            currentValue = Trim$(CStr(TableValue( _
                tbl, "Start Month", rowNumber)))

            If LCase$(frequency) = "quarterly" _
               And Len(currentValue) = 0 Then

                tbl.ListColumns("Start Month") _
                   .DataBodyRange.Cells( _
                        rowNumber, 1).Value = "January"
            End If

        Next rowNumber

    End If

    tbl.ListColumns("Start Month").Range.ColumnWidth = 14

End Sub


Private Sub RestoreCalculatedSetupFormulas( _
    ByVal incomeSources As ListObject, _
    ByVal fixedObligations As ListObject)

    If Not incomeSources.DataBodyRange Is Nothing Then

        incomeSources.ListColumns( _
            "Projected Monthly").DataBodyRange.Formula = _
            "=IF(COUNTA([@Person],[@Employer]," & _
            "[@[Display Label]])=0,0," & _
            "IF([@Frequency]=""Weekly""," & _
            "[@[Pay Amount]]*52/12," & _
            "IF([@Frequency]=""Biweekly""," & _
            "[@[Pay Amount]]*26/12," & _
            "IF([@Frequency]=""Semimonthly""," & _
            "[@[Pay Amount]]*2," & _
            "IF([@Frequency]=""Monthly""," & _
            "[@[Pay Amount]],0)))))"
    End If

    If Not fixedObligations.DataBodyRange Is Nothing Then

        fixedObligations.ListColumns( _
            "Monthly Cost").DataBodyRange.Formula = _
            "=IF([@Obligation]="""",0," & _
            "IF([@Frequency]=""Weekly"",[@Amount]*52/12," & _
            "IF(OR([@Frequency]=""Four Times Monthly"",[@Frequency]=""Weekly (4x)""),[@Amount]*4," & _
            "IF(OR([@Frequency]=""Bi-weekly""," & _
            "[@Frequency]=""Biweekly""),[@Amount]*26/12," & _
            "IF([@Frequency]=""Quarterly"",[@Amount]/3," & _
            "IF(LEFT([@Frequency],6)=""Annual""," & _
            "[@Amount]/12," & _
            "IF([@Frequency]=""Monthly""," & _
            "[@Amount],0)))))))"
    End If

End Sub


Private Sub ConfigureIncomeRow(ByVal newRow As ListRow)

    Dim rowRange As Range
    Dim formulaCell As Range

    Set rowRange = newRow.Range
    Set formulaCell = rowRange.Cells(1, 10)

    rowRange.ClearContents

    ApplyInputStyle rowRange.Cells(1, 1).Resize(1, 9)
    ApplyCalculatedStyle formulaCell

    ApplyIncomeRowValidation rowRange

    formulaCell.Formula = _
        "=IF(COUNTA([@Person],[@Employer]," & _
        "[@[Display Label]])=0,0," & _
        "IF([@Frequency]=""Weekly""," & _
        "[@[Pay Amount]]*52/12," & _
        "IF([@Frequency]=""Biweekly""," & _
        "[@[Pay Amount]]*26/12," & _
        "IF([@Frequency]=""Semimonthly""," & _
        "[@[Pay Amount]]*2," & _
        "IF([@Frequency]=""Monthly""," & _
        "[@[Pay Amount]],0)))))"

    rowRange.Cells(1, 8).NumberFormat = _
        "$#,##0.00;[Red]-$#,##0.00"

    rowRange.Cells(1, 9).NumberFormat = "yyyy-mm-dd"

    formulaCell.NumberFormat = _
        "$#,##0.00;[Red]-$#,##0.00"

End Sub


Private Sub ConfigureObligationRow( _
    ByVal newRow As ListRow)

    Dim tbl As ListObject
    Dim rowRange As Range
    Dim formulaCell As Range

    Set tbl = newRow.Parent
    Set rowRange = newRow.Range

    Set formulaCell = _
        tbl.ListColumns("Monthly Cost") _
           .DataBodyRange.Cells(newRow.Index, 1)

    rowRange.ClearContents

    ApplyInputStyle rowRange
    ApplyCalculatedStyle formulaCell

    ApplyObligationRowValidation _
        tbl, newRow.Index

    formulaCell.Formula = _
        "=IF([@Obligation]="""",0," & _
        "IF([@Frequency]=""Weekly"",[@Amount]*52/12," & _
        "IF(OR([@Frequency]=""Four Times Monthly"",[@Frequency]=""Weekly (4x)""),[@Amount]*4," & _
        "IF(OR([@Frequency]=""Bi-weekly""," & _
        "[@Frequency]=""Biweekly""),[@Amount]*26/12," & _
        "IF([@Frequency]=""Quarterly"",[@Amount]/3," & _
        "IF(LEFT([@Frequency],6)=""Annual""," & _
        "[@Amount]/12," & _
        "IF([@Frequency]=""Monthly"",[@Amount],0)))))))"

    tbl.ListColumns("Amount").DataBodyRange.Cells( _
        newRow.Index, 1).NumberFormat = _
        "$#,##0.00;[Red]-$#,##0.00"

    formulaCell.NumberFormat = _
        "$#,##0.00;[Red]-$#,##0.00"

    tbl.ListColumns("Biweekly Anchor Date").DataBodyRange.Cells( _
        newRow.Index, 1).NumberFormat = "yyyy-mm-dd"

End Sub


Private Sub ApplySetupValidation( _
    ByVal incomeSources As ListObject, _
    ByVal fixedObligations As ListObject)

    Dim rowNumber As Long

    If Not incomeSources.DataBodyRange Is Nothing Then

        For rowNumber = 1 To incomeSources.ListRows.Count

            ApplyIncomeRowValidation _
                incomeSources.ListRows(rowNumber).Range

            ApplyInputStyle _
                incomeSources.ListRows(rowNumber).Range _
                    .Cells(1, 1).Resize(1, 9)

            ApplyCalculatedStyle _
                incomeSources.ListRows(rowNumber).Range _
                    .Cells(1, 10)

        Next rowNumber
    End If

    If Not fixedObligations.DataBodyRange Is Nothing Then

        For rowNumber = 1 To fixedObligations.ListRows.Count

            ApplyObligationRowValidation _
                fixedObligations, rowNumber

            ApplyInputStyle _
                fixedObligations.ListRows(rowNumber).Range

            ApplyCalculatedStyle _
                fixedObligations.ListColumns( _
                    "Monthly Cost").DataBodyRange.Cells( _
                        rowNumber, 1)

        Next rowNumber
    End If

End Sub


Private Sub ApplyIncomeRowValidation( _
    ByVal rowRange As Range)

    AddOptionalTextValidation _
        rowRange.Cells(1, 1), 100, _
        "Person", "Enter up to 100 characters."

    AddOptionalTextValidation _
        rowRange.Cells(1, 2), 100, _
        "Employer", "Enter up to 100 characters."

    AddOptionalTextValidation _
        rowRange.Cells(1, 3), 100, _
        "Display Label", "Enter up to 100 characters."

    AddListValidation _
        rowRange.Cells(1, 4), _
        "Weekly,Biweekly,Semimonthly,Monthly", _
        "Income Frequency", _
        "Select a supported income frequency."

    AddListValidation _
        rowRange.Cells(1, 5), _
        "Weekday Pattern,Calendar Day", _
        "Timing Method", _
        "Select Weekday Pattern or Calendar Day."

    AddListValidation _
        rowRange.Cells(1, 6), _
        "=IncomeTimingOptions", _
        "Timing 1", _
        "Select a supported timing value."

    AddListValidation _
        rowRange.Cells(1, 7), _
        "=IncomeTimingOptions", _
        "Timing 2", _
        "Required only for Semimonthly income."

    AddNonnegativeDecimalValidation _
        rowRange.Cells(1, 8), _
        "Pay Amount", _
        "Enter a numeric amount of zero or greater."

    AddOptionalDateValidation _
        rowRange.Cells(1, 9), _
        "Biweekly Anchor Date", _
        "Biweekly income requires a valid anchor date."

End Sub


Private Sub ApplyObligationRowValidation( _
    ByVal tbl As ListObject, _
    ByVal rowNumber As Long)

    AddOptionalTextValidation _
        tbl.ListColumns("Obligation") _
           .DataBodyRange.Cells(rowNumber, 1), _
        100, "Obligation", _
        "Enter up to 100 characters."

    AddOptionalTextValidation _
        tbl.ListColumns("Category") _
           .DataBodyRange.Cells(rowNumber, 1), _
        60, "Category", _
        "Enter up to 60 characters."

    AddListValidation _
        tbl.ListColumns("Frequency") _
           .DataBodyRange.Cells(rowNumber, 1), _
        "=ObligationFrequencyOptions", _
        "Obligation Frequency", _
        "Select a supported frequency."

    AddNonnegativeDecimalValidation _
        tbl.ListColumns("Amount") _
           .DataBodyRange.Cells(rowNumber, 1), _
        "Amount", _
        "Enter a numeric amount of zero or greater."

    AddListValidation _
        tbl.ListColumns("Typical Day") _
           .DataBodyRange.Cells(rowNumber, 1), _
        "=ObligationTimingOptions", _
        "Typical Day", _
        "Select a weekday or Day 1 through Day 31."

    AddOptionalDateValidation _
        tbl.ListColumns("Biweekly Anchor Date") _
           .DataBodyRange.Cells(rowNumber, 1), _
        "Biweekly Anchor Date", _
        "Bi-weekly obligations require a valid anchor."

    AddListValidation _
        tbl.ListColumns("Start Month") _
           .DataBodyRange.Cells(rowNumber, 1), _
        "=QuarterlyStartMonths", _
        "Start Month", _
        "Required only for Quarterly obligations."

End Sub


'===============================================================================
' PREFLIGHT VALIDATION
'===============================================================================

Private Sub ValidateBudgetInputs( _
    ByVal incomeSources As ListObject, _
    ByVal fixedObligations As ListObject)

    ValidateIncomeSources incomeSources
    ValidateFixedObligations fixedObligations

End Sub


Private Sub ValidateIncomeSources( _
    ByVal tbl As ListObject)

    Dim rowNumber As Long
    Dim person As String
    Dim employer As String
    Dim displayLabel As String
    Dim frequency As String
    Dim timingMethod As String
    Dim timing1 As String
    Dim timing2 As String
    Dim payAmount As Variant
    Dim lastPayDate As Variant

    For rowNumber = 1 To tbl.ListRows.Count

        person = Trim$(CStr(TableValue( _
            tbl, "Person", rowNumber)))

        employer = Trim$(CStr(TableValue( _
            tbl, "Employer", rowNumber)))

        displayLabel = Trim$(CStr(TableValue( _
            tbl, "Display Label", rowNumber)))

        If Len(person & employer & displayLabel) > 0 Then

            frequency = Trim$(CStr(TableValue( _
                tbl, "Frequency", rowNumber)))

            timingMethod = Trim$(CStr(TableValue( _
                tbl, "Timing Method", rowNumber)))

            timing1 = Trim$(CStr(TableValue( _
                tbl, "Timing 1", rowNumber)))

            timing2 = Trim$(CStr(TableValue( _
                tbl, "Timing 2", rowNumber)))

            payAmount = TableValue( _
                tbl, "Pay Amount", rowNumber)

            lastPayDate = TableValue( _
                tbl, "Biweekly Anchor Date", rowNumber)

            If Not IsSupportedIncomeFrequency( _
                frequency) Then

                RaiseValidationError _
                    tbl, rowNumber, "Frequency", frequency, _
                    "Use Weekly, Biweekly, Semimonthly, " & _
                    "or Monthly."
            End If

            If Not IsSupportedTimingMethod( _
                timingMethod) Then

                RaiseValidationError _
                    tbl, rowNumber, _
                    "Timing Method", timingMethod, _
                    "Use Weekday Pattern or Calendar Day."
            End If

            ValidateNonnegativeAmount _
                tbl, rowNumber, "Pay Amount", payAmount

            Select Case LCase$(frequency)

                Case "weekly"

                    If LCase$(timingMethod) <> _
                       "weekday pattern" Then

                        RaiseValidationError _
                            tbl, rowNumber, _
                            "Timing Method", timingMethod, _
                            "Weekly income requires " & _
                            "Weekday Pattern."
                    End If

                    If Not IsWeekdayName(timing1) Then

                        RaiseValidationError _
                            tbl, rowNumber, _
                            "Timing 1", timing1, _
                            "Enter a weekday such as Friday."
                    End If

                Case "biweekly", "bi-weekly"

                    If Not HasValidAnchorDate( _
                        lastPayDate) Then

                        RaiseValidationError _
                            tbl, rowNumber, _
                            "Biweekly Anchor Date", lastPayDate, _
                            "Biweekly income requires a valid Biweekly Anchor Date."
                    End If

                Case "monthly"

                    ValidateIncomeTimingRule _
                        tbl, rowNumber, timingMethod, _
                        "Timing 1", timing1

                Case "semimonthly"

                    ValidateIncomeTimingRule _
                        tbl, rowNumber, timingMethod, _
                        "Timing 1", timing1

                    ValidateIncomeTimingRule _
                        tbl, rowNumber, timingMethod, _
                        "Timing 2", timing2

                    If StrComp( _
                        timing1, timing2, _
                        vbTextCompare) = 0 Then

                        RaiseValidationError _
                            tbl, rowNumber, _
                            "Timing 2", timing2, _
                            "Semimonthly timing rules " & _
                            "must be different."
                    End If

            End Select

        End If

    Next rowNumber

End Sub


Private Sub ValidateYearSpecificIncomeRules( _
    ByVal incomeSources As ListObject, _
    ByVal budgetYear As Long)

    Dim rowNumber As Long
    Dim frequency As String
    Dim timingMethod As String
    Dim timing1 As String
    Dim timing2 As String
    Dim monthNumber As Long
    Dim firstDate As Date
    Dim secondDate As Date

    For rowNumber = 1 To incomeSources.ListRows.Count

        If Len(Trim$(CStr(TableValue( _
            incomeSources, "Person", rowNumber))) & _
            Trim$(CStr(TableValue( _
            incomeSources, "Employer", rowNumber))) & _
            Trim$(CStr(TableValue( _
            incomeSources, _
            "Display Label", rowNumber)))) > 0 Then

            frequency = LCase$(Trim$(CStr(TableValue( _
                incomeSources, "Frequency", rowNumber))))

            timingMethod = LCase$(Trim$(CStr(TableValue( _
                incomeSources, _
                "Timing Method", rowNumber))))

            timing1 = Trim$(CStr(TableValue( _
                incomeSources, "Timing 1", rowNumber)))

            timing2 = Trim$(CStr(TableValue( _
                incomeSources, "Timing 2", rowNumber)))

            If frequency = "semimonthly" _
               And timingMethod = "weekday pattern" Then

                For monthNumber = 1 To 12

                    If Not TryWeekdayPatternDate( _
                        budgetYear, monthNumber, _
                        timing1, firstDate) Then

                        RaiseValidationError _
                            incomeSources, rowNumber, _
                            "Timing 1", timing1, _
                            "This timing rule does not " & _
                            "occur in every month."
                    End If

                    If Not TryWeekdayPatternDate( _
                        budgetYear, monthNumber, _
                        timing2, secondDate) Then

                        RaiseValidationError _
                            incomeSources, rowNumber, _
                            "Timing 2", timing2, _
                            "This timing rule does not " & _
                            "occur in every month."
                    End If

                    If firstDate = secondDate Then
                        'A collision is intentional after month-end adjustment;
                        'the forecast counts one occurrence on that date.
                    End If

                Next monthNumber

            End If

        End If

    Next rowNumber

End Sub


Private Sub ValidateIncomeTimingRule( _
    ByVal tbl As ListObject, _
    ByVal rowNumber As Long, _
    ByVal timingMethod As String, _
    ByVal fieldName As String, _
    ByVal timingValue As String)

    If LCase$(timingMethod) = "calendar day" Then

        If Not IsCalendarDayRule(timingValue) Then

            RaiseValidationError _
                tbl, rowNumber, _
                fieldName, timingValue, _
                "Enter Day 1 through Day 31."
        End If

    Else

        If Not IsWeekdayPatternRule(timingValue) Then

            RaiseValidationError _
                tbl, rowNumber, _
                fieldName, timingValue, _
                "Enter a rule such as 1st Friday " & _
                "or Last Friday."
        End If

    End If

End Sub


Private Sub ValidateFixedObligations( _
    ByVal tbl As ListObject)

    Dim rowNumber As Long
    Dim obligationName As String
    Dim frequency As String
    Dim amount As Variant
    Dim monthlyCost As Variant
    Dim typicalDay As String
    Dim lastDay As Variant
    Dim startMonth As String
    Dim activeRow As Boolean

    For rowNumber = 1 To tbl.ListRows.Count

        obligationName = Trim$(CStr(TableValue( _
            tbl, "Obligation", rowNumber)))

        frequency = Trim$(CStr(TableValue( _
            tbl, "Frequency", rowNumber)))

        amount = TableValue( _
            tbl, "Amount", rowNumber)

        monthlyCost = TableValue( _
            tbl, "Monthly Cost", rowNumber)

        typicalDay = Trim$(CStr(TableValue( _
            tbl, "Typical Day", rowNumber)))

        lastDay = TableValue( _
            tbl, "Biweekly Anchor Date", rowNumber)

        startMonth = Trim$(CStr(TableValue( _
            tbl, "Start Month", rowNumber)))

        activeRow = _
            Len(obligationName & frequency & _
                typicalDay & startMonth) > 0 _
            Or (IsNumeric(amount) _
                And CDbl(amount) <> 0)

        If activeRow Then

            If Len(obligationName) = 0 Then

                RaiseValidationError _
                    tbl, rowNumber, _
                    "Obligation", obligationName, _
                    "Enter an obligation name."
            End If

            If Not IsSupportedObligationFrequency( _
                frequency) Then

                RaiseValidationError _
                    tbl, rowNumber, _
                    "Frequency", frequency, _
                    "Use Monthly, Weekly, Four Times Monthly, " & _
                    "Bi-weekly, Quarterly, or Annual (month)."
            End If

            ValidateNonnegativeAmount _
                tbl, rowNumber, "Amount", amount

            ValidateNonnegativeAmount _
                tbl, rowNumber, _
                "Monthly Cost", monthlyCost

            Select Case LCase$(frequency)

                Case "weekly", "four times monthly", "weekly (4x)"

                    If Not IsWeekdayName(typicalDay) Then

                        RaiseValidationError _
                            tbl, rowNumber, _
                            "Typical Day", typicalDay, _
                            "Weekly obligations require a weekday."
                    End If

                    If Len(Trim$(CStr(lastDay))) > 0 Then

                        RaiseValidationError _
                            tbl, rowNumber, _
                            "Biweekly Anchor Date", lastDay, _
                            "Leave Biweekly Anchor Date blank for this frequency."
                    End If

                Case "biweekly", "bi-weekly"

                    If Not IsWeekdayName(typicalDay) Then

                        RaiseValidationError _
                            tbl, rowNumber, _
                            "Typical Day", typicalDay, _
                            "Biweekly obligations require a weekday."
                    End If

                    If Not HasValidAnchorDate(lastDay) Then

                        RaiseValidationError _
                            tbl, rowNumber, _
                            "Biweekly Anchor Date", lastDay, _
                            "Biweekly obligations require " & _
                            "a valid anchor date."
                    End If

                Case "quarterly"

                    If Not IsCalendarDayRule(typicalDay) Then

                        RaiseValidationError _
                            tbl, rowNumber, _
                            "Typical Day", typicalDay, _
                            "Enter Day 1 through Day 31."
                    End If

                    If MonthNumberFromName(startMonth) = 0 Then

                        RaiseValidationError _
                            tbl, rowNumber, _
                            "Start Month", startMonth, _
                            "Quarterly obligations require " & _
                            "a Start Month."
                    End If

                Case Else

                    If Not IsCalendarDayRule(typicalDay) Then

                        RaiseValidationError _
                            tbl, rowNumber, _
                            "Typical Day", typicalDay, _
                            "Enter Day 1 through Day 31."
                    End If

            End Select

            If LCase$(frequency) <> "quarterly" _
               And Len(startMonth) > 0 Then

                RaiseValidationError _
                    tbl, rowNumber, _
                    "Start Month", startMonth, _
                    "Start Month is used only for " & _
                    "Quarterly obligations."
            End If

        End If

    Next rowNumber

End Sub


Private Sub ValidateNonnegativeAmount( _
    ByVal tbl As ListObject, _
    ByVal rowNumber As Long, _
    ByVal fieldName As String, _
    ByVal fieldValue As Variant)

    If IsError(fieldValue) Then

        RaiseValidationError _
            tbl, rowNumber, _
            fieldName, fieldValue, _
            "The value contains an Excel error."
    End If

    If IsEmpty(fieldValue) _
       Or Len(Trim$(CStr(fieldValue))) = 0 Then

        RaiseValidationError _
            tbl, rowNumber, _
            fieldName, fieldValue, _
            "Enter a numeric amount of zero or greater."
    End If

    If Not IsNumeric(fieldValue) Then

        RaiseValidationError _
            tbl, rowNumber, _
            fieldName, fieldValue, _
            "Enter a numeric amount."
    End If

    If CDbl(fieldValue) < 0 Then

        RaiseValidationError _
            tbl, rowNumber, _
            fieldName, fieldValue, _
            "The amount cannot be negative."
    End If

End Sub


Private Sub RaiseValidationError( _
    ByVal tbl As ListObject, _
    ByVal rowNumber As Long, _
    ByVal fieldName As String, _
    ByVal fieldValue As Variant, _
    ByVal guidance As String)

    Dim worksheetRow As Long
    Dim displayedValue As String

    worksheetRow = _
        tbl.DataBodyRange.Rows(rowNumber).Row

    If IsError(fieldValue) Then
        displayedValue = "<Excel error>"

    ElseIf IsEmpty(fieldValue) _
       Or Len(Trim$(CStr(fieldValue))) = 0 Then

        displayedValue = "<blank>"

    Else
        displayedValue = CStr(fieldValue)
    End If

    Err.Raise vbObjectError + 1200, _
        "ValidateBudgetInputs", _
        "Invalid setup value." & vbCrLf & vbCrLf & _
        "Table: " & tbl.Name & vbCrLf & _
        "Table row: " & rowNumber & vbCrLf & _
        "Worksheet row: " & worksheetRow & vbCrLf & _
        "Field: " & fieldName & vbCrLf & _
        "Value: " & displayedValue & vbCrLf & vbCrLf & _
        guidance

End Sub


Private Function IsSupportedIncomeFrequency( _
    ByVal frequency As String) As Boolean

    Select Case LCase$(Trim$(frequency))
        Case "weekly", "biweekly", "bi-weekly", _
             "semimonthly", "monthly"

            IsSupportedIncomeFrequency = True
    End Select

End Function


Private Function IsSupportedTimingMethod( _
    ByVal timingMethod As String) As Boolean

    Select Case LCase$(Trim$(timingMethod))
        Case "weekday pattern", "calendar day"
            IsSupportedTimingMethod = True
    End Select

End Function


Private Function IsSupportedObligationFrequency( _
    ByVal frequency As String) As Boolean

    Dim normalized As String

    normalized = LCase$(Trim$(frequency))

    Select Case normalized
        Case "monthly", "weekly", "four times monthly", "weekly (4x)", _
             "bi-weekly", "biweekly", "quarterly"

            IsSupportedObligationFrequency = True
            Exit Function
    End Select

    If Left$(normalized, 8) = "annual (" _
       And Right$(normalized, 1) = ")" _
       And MonthFromFrequency(normalized) > 0 Then

        IsSupportedObligationFrequency = True
    End If

End Function


Private Function IsWeekdayName( _
    ByVal sourceText As String) As Boolean

    IsWeekdayName = _
        WeekdayFromName(sourceText) > 0

End Function


Private Function IsCalendarDayRule( _
    ByVal sourceText As String) As Boolean

    Dim normalized As String
    Dim requestedDay As Long

    normalized = LCase$(Trim$(sourceText))

    If Left$(normalized, 4) <> "day " Then Exit Function

    requestedDay = ExtractDayNumber(normalized)

    If requestedDay < 1 _
       Or requestedDay > 31 Then

        Exit Function
    End If

    IsCalendarDayRule = _
        normalized = "day " & CStr(requestedDay)

End Function


Private Function IsWeekdayPatternRule( _
    ByVal sourceText As String) As Boolean

    Dim parts() As String
    Dim ordinalText As String
    Dim weekdayText As String

    sourceText = Trim$(sourceText)

    If Len(sourceText) = 0 Then Exit Function

    parts = Split(sourceText, " ")

    If UBound(parts) <> 1 Then Exit Function

    ordinalText = LCase$(parts(0))
    weekdayText = parts(1)

    If Not IsWeekdayName(weekdayText) Then Exit Function

    Select Case ordinalText
        Case "1st", "2nd", "3rd", _
             "4th", "5th", "last"

            IsWeekdayPatternRule = True
    End Select

End Function


Private Function HasValidAnchorDate( _
    ByVal sourceValue As Variant) As Boolean

    Dim resultDate As Date

    HasValidAnchorDate = _
        TryGetAnchorDate(sourceValue, resultDate)

End Function


'===============================================================================
' DATA VALIDATION HELPERS
'===============================================================================

Private Sub AddOptionalTextValidation( _
    ByVal targetCell As Range, _
    ByVal maximumLength As Long, _
    ByVal inputTitle As String, _
    ByVal inputMessage As String)

    With targetCell.Validation
        .Delete

        .Add Type:=xlValidateTextLength, _
             AlertStyle:=xlValidAlertStop, _
             Operator:=xlLessEqual, _
             Formula1:=CStr(maximumLength)

        .IgnoreBlank = True
        .ShowInput = True
        .ShowError = True
        .inputTitle = inputTitle
        .inputMessage = inputMessage
        .ErrorTitle = "Text too long"
        .errorMessage = _
            "Enter no more than " & _
            maximumLength & " characters."
    End With

End Sub


Private Sub AddListValidation( _
    ByVal targetCell As Range, _
    ByVal listSource As String, _
    ByVal inputTitle As String, _
    ByVal errorMessage As String)

    With targetCell.Validation
        .Delete

        .Add Type:=xlValidateList, _
             AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, _
             Formula1:=listSource

        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowInput = True
        .ShowError = True
        .inputTitle = inputTitle
        .inputMessage = errorMessage
        .ErrorTitle = "Invalid selection"
        .errorMessage = errorMessage
    End With

End Sub


Private Sub AddNonnegativeDecimalValidation( _
    ByVal targetCell As Range, _
    ByVal inputTitle As String, _
    ByVal errorMessage As String)

    With targetCell.Validation
        .Delete

        .Add Type:=xlValidateDecimal, _
             AlertStyle:=xlValidAlertStop, _
             Operator:=xlGreaterEqual, _
             Formula1:="0"

        .IgnoreBlank = True
        .ShowInput = True
        .ShowError = True
        .inputTitle = inputTitle
        .inputMessage = errorMessage
        .ErrorTitle = "Invalid amount"
        .errorMessage = errorMessage
    End With

End Sub


Private Sub AddOptionalDateValidation( _
    ByVal targetCell As Range, _
    ByVal inputTitle As String, _
    ByVal errorMessage As String)

    With targetCell.Validation
        .Delete

        .Add Type:=xlValidateDate, _
             AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, _
             Formula1:="1/1/1900", _
             Formula2:="12/31/9999"

        .IgnoreBlank = True
        .ShowInput = True
        .ShowError = True
        .inputTitle = inputTitle
        .inputMessage = errorMessage
        .ErrorTitle = "Invalid date"
        .errorMessage = errorMessage
    End With

End Sub


Private Sub ApplyInputStyle(ByVal targetRange As Range)

    With targetRange
        .Interior.Color = RGB( _
            INPUT_FILL_R, INPUT_FILL_G, INPUT_FILL_B)

        .Font.Color = RGB(63, 63, 63)
        .Font.Bold = False
    End With

End Sub


Private Sub ApplyCalculatedStyle( _
    ByVal targetRange As Range)

    With targetRange
        .Interior.Color = RGB( _
            CALC_FILL_R, CALC_FILL_G, CALC_FILL_B)

        .Font.Color = RGB(23, 54, 93)
        .Font.Bold = True
    End With

End Sub


'===============================================================================
' FORECAST FORMATTING
'===============================================================================

Private Sub ApplyBudgetFormatting( _
    ByVal ws As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long)

    ws.Range("A1:J" & lastRow).Font.Strikethrough = False
    ws.Range("A1:J" & lastRow).FormatConditions.Delete

    With ws.Range("C2:J2")
        .Font.Color = RGB(89, 89, 89)
        .Font.Italic = True
        .Font.Size = 10
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With

    ws.Rows(2).RowHeight = 30

    With ws.Range("C1:J1")
        .Interior.Color = RGB(23, 54, 93)
        .Font.Color = vbWhite
        .Font.Bold = True
        .Font.Size = 18
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .RowHeight = 32
    End With

    With ws.Range("C3:J3,C5:J5")
        .Interior.Color = RGB(68, 114, 196)
        .Font.Color = vbWhite
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    ApplyForecastHeaderLayout ws

    With ws.Range("C4:J4,C6:J6")
        .Interior.Color = RGB(217, 234, 247)
        .Font.Color = RGB(23, 54, 93)
        .Font.Bold = True
        .Font.Size = 14
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    ws.Rows(4).RowHeight = 38
    ws.Rows(5).RowHeight = 24
    ws.Rows(6).RowHeight = 34
    ws.Rows(7).RowHeight = 24

    ws.Range("C4:F4,I4:J4").NumberFormat = _
        "$#,##0.00;[Red]-$#,##0.00"

    ws.Range("G4:H4,C6:D6").NumberFormat = _
        "mmm d, yyyy"

    ws.Range("E6:J6").NumberFormat = _
        "$#,##0.00;[Red]-$#,##0.00"

    ws.Range("A" & firstRow & _
             ":A" & lastRow).NumberFormat = _
        "$#,##0.00;[Red]-$#,##0.00"

    ws.Range("C" & firstRow & _
             ":C" & lastRow).NumberFormat = _
        "mmm d, yyyy"

    ws.Range("E" & firstRow & _
             ":H" & lastRow).NumberFormat = _
        "$#,##0.00;[Red]-$#,##0.00"

    ApplyCalculatedStyle _
        Union( _
            ws.Range("A" & firstRow & _
                     ":C" & lastRow), _
            ws.Range("I" & firstRow & _
                     ":I" & lastRow))

    ApplyInputStyle _
        Union( _
            ws.Range("D" & firstRow & _
                     ":H" & lastRow), _
            ws.Range("J" & firstRow & _
                     ":J" & lastRow))

    ws.Range("D" & firstRow & _
             ":D" & lastRow).WrapText = True

    ws.Range("F" & firstRow & _
             ":F" & lastRow).WrapText = True

    ws.Range("J" & firstRow & _
             ":J" & lastRow).HorizontalAlignment = xlCenter

    AddForecastInputValidation _
        ws, firstRow, lastRow

    ws.Rows(firstRow & ":" & lastRow).AutoFit

    With ws.Range("H" & firstRow & ":H" & lastRow)

        With .FormatConditions.Add( _
            Type:=xlCellValue, _
            Operator:=xlLess, _
            Formula1:="=0")

            .Interior.Color = RGB(255, 199, 206)
            .Font.Color = RGB(156, 0, 6)
        End With

    End With

    With ws.Range("J" & firstRow & ":J" & lastRow)

        With .FormatConditions.Add( _
            Type:=xlCellValue, _
            Operator:=xlEqual, _
            Formula1:="=""X""")

            .Interior.Color = RGB(198, 239, 206)
            .Font.Color = RGB(0, 97, 0)
            .Font.Bold = True
        End With

    End With

End Sub


Private Sub RepairAllForecastHeaderLayouts(ByVal wb As Workbook)

    Dim ws As Worksheet
    Dim forecastTable As ListObject

    For Each ws In wb.Worksheets

        Set forecastTable = GetForecastTableOrNothing(ws)

        If Not forecastTable Is Nothing Then
            ApplyForecastHeaderLayout ws
        End If

        Set forecastTable = Nothing

    Next ws

End Sub


Private Sub ApplyForecastHeaderLayout(ByVal ws As Worksheet)

    'The I:J metric block is intentionally narrow because those columns also
    'serve the Day and Marker fields. Reduce only its longest label so the
    'full text remains visible without widening the forecast table.
    ws.Range("I5:J5").Font.Size = 10

End Sub


Private Sub AddForecastInputValidation( _
    ByVal ws As Worksheet, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long)

    AddForecastTextValidation _
        ws.Range("D" & firstRow & ":D" & lastRow), _
        "D", firstRow, 250, _
        "Income description"

    AddForecastNumberValidation _
        ws.Range("E" & firstRow & ":E" & lastRow), _
        "E", firstRow, True, _
        "Amount In"

    AddForecastTextValidation _
        ws.Range("F" & firstRow & ":F" & lastRow), _
        "F", firstRow, 500, _
        "Planned expenses"

    AddForecastNumberValidation _
        ws.Range("G" & firstRow & ":G" & lastRow), _
        "G", firstRow, True, _
        "Amount Out"

    AddForecastNumberValidation _
        ws.Range("H" & firstRow & ":H" & lastRow), _
        "H", firstRow, False, _
        "Running Balance"

End Sub


Private Sub AddForecastTextValidation( _
    ByVal targetRange As Range, _
    ByVal columnLetter As String, _
    ByVal firstRow As Long, _
    ByVal maximumLength As Long, _
    ByVal titleText As String)

    With targetRange.Validation
        .Delete

        .Add Type:=xlValidateCustom, _
             AlertStyle:=xlValidAlertStop, _
             Formula1:="=LEN(" & columnLetter & _
                       firstRow & ")<=" & maximumLength

        .IgnoreBlank = True
        .ShowInput = True
        .ShowError = True
        .inputTitle = titleText
        .inputMessage = _
            "Enter or revise this description."
        .ErrorTitle = "Description too long"
        .errorMessage = _
            "Enter no more than " & _
            maximumLength & " characters."
    End With

End Sub


Private Sub AddForecastNumberValidation( _
    ByVal targetRange As Range, _
    ByVal columnLetter As String, _
    ByVal firstRow As Long, _
    ByVal requireNonnegative As Boolean, _
    ByVal titleText As String)

    Dim validationFormula As String

    validationFormula = _
        "=ISNUMBER(" & columnLetter & firstRow & ")"

    If requireNonnegative Then
        validationFormula = _
            "=AND(ISNUMBER(" & columnLetter & firstRow & ")," & _
            columnLetter & firstRow & ">=0)"
    End If

    With targetRange.Validation
        .Delete

        .Add Type:=xlValidateCustom, _
             AlertStyle:=xlValidAlertStop, _
             Formula1:=validationFormula

        .IgnoreBlank = False
        .ShowInput = True
        .ShowError = True
        .inputTitle = titleText
        .inputMessage = _
            "Enter a valid numeric value."
        .ErrorTitle = "Invalid number"
        .errorMessage = _
            "Enter a valid numeric value."
    End With

End Sub


Private Sub SetBudgetColumnWidths(ByVal ws As Worksheet)

    ws.Columns("A").ColumnWidth = 14
    ws.Columns("B").ColumnWidth = 9
    ws.Columns("C").ColumnWidth = 14
    ws.Columns("D").ColumnWidth = 20
    ws.Columns("E").ColumnWidth = 14
    ws.Columns("F").ColumnWidth = 45
    ws.Columns("G").ColumnWidth = 14
    ws.Columns("H").ColumnWidth = 16
    ws.Columns("I").ColumnWidth = 12
    ws.Columns("J").ColumnWidth = 10

End Sub


Private Sub CreateMergedBlock( _
    ByVal ws As Worksheet, _
    ByVal address As String, _
    ByVal label As String)

    ws.Range(address).Merge
    ws.Range(address).Cells(1, 1).Value = label

End Sub


Private Sub AddMarkerValidation( _
    ByVal markerRange As Range)

    With markerRange.Validation
        .Delete

        .Add Type:=xlValidateList, _
             AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, _
             Formula1:="X"

        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowError = True
        .ErrorTitle = "Invalid marker"
        .errorMessage = _
            "Enter X or leave the marker blank."
    End With

End Sub


Private Sub GoToBudgetDate( _
    ByVal ws As Worksheet, _
    ByVal scheduleStart As Date, _
    ByVal targetDate As Date)

    Const FIRST_DATA_ROW As Long = 8

    Dim targetRow As Long
    Dim finalDate As Date

    finalDate = _
        DateSerial(Year(scheduleStart), 12, 31)

    If targetDate < scheduleStart _
       Or targetDate > finalDate Then

        ws.Range("C1").Select
        Exit Sub
    End If

    targetRow = FIRST_DATA_ROW + _
        DateDiff( _
            "d", scheduleStart, DateValue(targetDate))

    Application.GoTo _
        ws.Cells(targetRow, "C"), True

End Sub


'===============================================================================
' BUTTON INSTALLATION
'===============================================================================

Private Sub InstallAddObligationButton()

    InstallMacroButton _
        ws:=ThisWorkbook.Worksheets("Obligations"), _
        buttonAreaAddress:="E3:H3", _
        shapeName:="AddObligationButton", _
        macroName:="AddObligationRow", _
        buttonCaption:="+ ADD OBLIGATION"

End Sub


Private Sub InstallAddIncomeButton()

    InstallMacroButton _
        ws:=ThisWorkbook.Worksheets("Income Setup"), _
        buttonAreaAddress:="H3:J3", _
        shapeName:="AddIncomeButton", _
        macroName:="AddIncomeSourceRow", _
        buttonCaption:="+ ADD INCOME SOURCE"

End Sub


Private Sub InstallCreateBudgetButton()

    InstallMacroButton _
        ws:=ThisWorkbook.Worksheets("Budget Summary"), _
        buttonAreaAddress:="D10:F10", _
        shapeName:="CreateAnnualBudgetButton", _
        macroName:="CreateAnnualBudget", _
        buttonCaption:="CREATE ANNUAL BUDGET"

End Sub


' Existing buttons are repaired in place; they are not deleted/recreated.

Private Sub InstallMacroButton( _
    ByVal ws As Worksheet, _
    ByVal buttonAreaAddress As String, _
    ByVal shapeName As String, _
    ByVal macroName As String, _
    ByVal buttonCaption As String)

    Dim button As Shape
    Dim buttonArea As Range
    Dim qualifiedMacroName As String

    Set buttonArea = ws.Range(buttonAreaAddress)

    qualifiedMacroName = _
        "'" & Replace(ThisWorkbook.Name, "'", "''") & _
        "'!" & macroName

    ' Prefer the existing workbook Shape.  Do not delete/recreate it.
    ' This avoids unnecessary Shape/COM object creation and preserves the
    ' button's existing drawing identity and placement.
    On Error Resume Next
    Set button = ws.Shapes(shapeName)
    On Error GoTo 0

    If button Is Nothing Then

        On Error GoTo CreateShapeFail

        Set button = ws.Shapes.AddShape( _
            msoShapeRoundedRectangle, _
            buttonArea.Left, _
            buttonArea.Top, _
            buttonArea.Width, _
            buttonArea.Height)

        button.Name = shapeName

    End If

    On Error GoTo ConfigureShapeFail

    With button
        .OnAction = qualifiedMacroName

        ' Use the legacy TextFrame object for maximum Excel compatibility.
        ' Existing buttons retain their existing formatting; this only repairs
        ' the caption/formatting when the button is installed or repaired.
        With .TextFrame
            .Characters.Text = buttonCaption
            .HorizontalAlignment = xlHAlignCenter
            .VerticalAlignment = xlVAlignCenter
            .Characters.Font.Bold = True
            .Characters.Font.Size = 11
            .Characters.Font.Color = RGB(255, 255, 255)
        End With

        .Fill.ForeColor.RGB = RGB(68, 114, 196)
        .Line.ForeColor.RGB = RGB(47, 84, 150)
        .Placement = xlFreeFloating
    End With

    Exit Sub

CreateShapeFail:
    Err.Raise vbObjectError + 1350, _
              "InstallMacroButton", _
              "Could not create button '" & shapeName & _
              "' on '" & ws.Name & "': " & Err.description

ConfigureShapeFail:
    Err.Raise vbObjectError + 1351, _
              "InstallMacroButton", _
              "Could not configure button '" & shapeName & _
              "' on '" & ws.Name & "': " & Err.description

End Sub


Private Sub DeleteMacroButtonsAcrossWorkbook( _
    ByVal macroName As String, _
    ByVal expectedShapeName As String)

    Dim ws As Worksheet
    Dim shapeIndex As Long
    Dim assignedMacro As String
    Dim currentShape As Shape

    For Each ws In ThisWorkbook.Worksheets

        For shapeIndex = _
            ws.Shapes.Count To 1 Step -1

            Set currentShape = _
                ws.Shapes(shapeIndex)

            assignedMacro = vbNullString

            On Error Resume Next
            assignedMacro = currentShape.OnAction
            On Error GoTo 0

            assignedMacro = _
                NormalizeMacroName(assignedMacro)

            If StrComp( _
                currentShape.Name, _
                expectedShapeName, _
                vbTextCompare) = 0 _
            Or StrComp( _
                assignedMacro, _
                macroName, _
                vbTextCompare) = 0 Then

                currentShape.Delete
            End If

        Next shapeIndex

    Next ws

End Sub


Private Function NormalizeMacroName( _
    ByVal assignedMacro As String) As String

    assignedMacro = Trim$(assignedMacro)

    If Len(assignedMacro) = 0 Then Exit Function

    If InStrRev(assignedMacro, "!") > 0 Then

        assignedMacro = Mid$( _
            assignedMacro, _
            InStrRev(assignedMacro, "!") + 1)
    End If

    assignedMacro = _
        Replace(assignedMacro, "'", "")

    assignedMacro = _
        Replace(assignedMacro, """", "")

    NormalizeMacroName = Trim$(assignedMacro)

End Function


'===============================================================================
' APPLICATION AND GENERAL HELPERS
'===============================================================================

Private Sub RestoreApplicationState( _
    ByVal oldCalculation As XlCalculation, _
    ByVal oldAutoFill As Boolean, _
    ByVal oldEnableEvents As Boolean, _
    ByVal oldScreenUpdating As Boolean, _
    ByVal oldDisplayAlerts As Boolean)

    On Error Resume Next

    Application.AutoCorrect.AutoFillFormulasInLists = _
        oldAutoFill

    Application.DisplayAlerts = oldDisplayAlerts
    Application.EnableEvents = oldEnableEvents
    Application.Calculation = oldCalculation

    Application.ScreenUpdating = oldScreenUpdating

    On Error GoTo 0

End Sub


Private Function GetWorksheetOrNothing( _
    ByVal wb As Workbook, _
    ByVal sheetName As String) As Worksheet

    On Error Resume Next
    Set GetWorksheetOrNothing = _
        wb.Worksheets(sheetName)
    On Error GoTo 0

End Function


Private Function GetTableOrNothing( _
    ByVal ws As Worksheet, _
    ByVal tableName As String) As ListObject

    On Error Resume Next
    Set GetTableOrNothing = _
        ws.ListObjects(tableName)
    On Error GoTo 0

End Function


Private Function GetTableColumnOrNothing( _
    ByVal tbl As ListObject, _
    ByVal columnName As String) As ListColumn

    On Error Resume Next
    Set GetTableColumnOrNothing = _
        tbl.ListColumns(columnName)
    On Error GoTo 0

End Function


Private Sub AppendText( _
    ByRef destination As String, _
    ByVal newText As String, _
    ByVal separator As String)

    If Len(destination) > 0 Then
        destination = destination & separator
    End If

    destination = destination & newText

End Sub


Private Function IncomeDisplayName( _
    ByVal person As String, _
    ByVal employer As String, _
    ByVal displayLabel As String) As String

    If Len(displayLabel) > 0 Then

        IncomeDisplayName = displayLabel

    ElseIf Len(person) > 0 _
       And Len(employer) > 0 Then

        IncomeDisplayName = _
            person & " - " & employer

    ElseIf Len(person) > 0 Then

        IncomeDisplayName = person

    Else

        IncomeDisplayName = employer

    End If

End Function


Private Function TableValue( _
    ByVal tbl As ListObject, _
    ByVal columnName As String, _
    ByVal rowNumber As Long) As Variant

    TableValue = _
        tbl.ListColumns(columnName) _
           .DataBodyRange.Cells(rowNumber, 1).Value

End Function


Private Function FormulaNumber( _
    ByVal amount As Double) As String

    Dim result As String
    Dim separator As String

    separator = _
        Application.International(xlDecimalSeparator)

    result = Format$(amount, "0.############")

    If separator <> "." Then
        result = Replace(result, separator, ".")
    End If

    FormulaNumber = result

End Function


Private Sub DeleteBudgetSheet(ByVal ws As Worksheet)

    Dim oldDisplayAlerts As Boolean

    oldDisplayAlerts = Application.DisplayAlerts

    On Error GoTo CleanFail

    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = oldDisplayAlerts

    Exit Sub

CleanFail:
    Application.DisplayAlerts = oldDisplayAlerts
    Err.Raise Err.Number, "DeleteBudgetSheet", Err.description

End Sub


Private Function UniqueBudgetSheetName( _
    ByVal wb As Workbook, _
    ByVal budgetYear As Long) As String

    Dim baseName As String
    Dim candidate As String
    Dim counter As Long

    baseName = CStr(budgetYear)

    If Not WorksheetExists(wb, baseName) Then
        UniqueBudgetSheetName = baseName
        Exit Function
    End If

    candidate = _
        baseName & "_" & Format$(Date, "yyyymmdd")

    counter = 2

    Do While WorksheetExists(wb, candidate)

        candidate = _
            baseName & "_" & _
            Format$(Date, "yyyymmdd") & _
            "_" & counter

        counter = counter + 1
    Loop

    UniqueBudgetSheetName = candidate

End Function


Private Function WorksheetExists( _
    ByVal wb As Workbook, _
    ByVal sheetName As String) As Boolean

    Dim ws As Worksheet

    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    WorksheetExists = Not ws Is Nothing
    On Error GoTo 0

End Function


Private Function UniqueTableName( _
    ByVal wb As Workbook, _
    ByVal requestedName As String) As String

    Dim candidate As String
    Dim counter As Long
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim found As Boolean

    candidate = requestedName
    counter = 2

    Do
        found = False

        For Each ws In wb.Worksheets

            For Each tbl In ws.ListObjects

                If StrComp( _
                    tbl.Name, candidate, _
                    vbTextCompare) = 0 Then

                    found = True
                    Exit For
                End If

            Next tbl

            If found Then Exit For
        Next ws

        If found Then
            candidate = _
                requestedName & "_" & counter

            counter = counter + 1
        End If

    Loop While found

    UniqueTableName = candidate

End Function


Private Function CleanObjectName( _
    ByVal sourceName As String) As String

    Dim result As String

    result = Replace(sourceName, "-", "_")
    result = Replace(result, " ", "_")
    result = Replace(result, ".", "_")

    CleanObjectName = result

End Function
