Attribute VB_Name = "ProductionOptimizer"
Option Explicit

' Main optimization routine
Sub OptimizeProductionPlan()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long, day As Long, part As Long
    Dim totalCapacity As Double
    Dim capacityUsed As Double
    Dim overloadDays As String
    Dim maxOverload As Double

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ' Clear previous results
    Call ClearResults

    ' Get data ranges
    Set ws = ThisWorkbook.Worksheets("Production Plan")

    ' Run the optimization algorithm
    Call CalculateProductionNeeds
    Call AllocateProduction
    Call AnalyzeCapacity

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True

    MsgBox "Production optimization complete!" & vbCrLf & _
           "Check the 'Production Plan' and 'Capacity Analysis' sheets for results.", _
           vbInformation, "Optimization Complete"
End Sub

' Calculate production needs based on consumption and inventory levels
Sub CalculateProductionNeeds()
    Dim wsInput As Worksheet, wsConfig As Worksheet, wsOutput As Worksheet
    Dim part As Long, day As Long
    Dim stockOnHand As Double, consumption As Double
    Dim minThreshold As Double, targetThreshold As Double
    Dim projectedInventory As Double
    Dim productionNeeded As Double

    Set wsInput = ThisWorkbook.Worksheets("Consumption Data")
    Set wsConfig = ThisWorkbook.Worksheets("Configuration")
    Set wsOutput = ThisWorkbook.Worksheets("Production Plan")

    ' Process each part number
    For part = 1 To 7
        ' Get initial stock and thresholds
        stockOnHand = wsConfig.Cells(part + 1, 3).Value
        minThreshold = wsConfig.Cells(part + 1, 4).Value
        targetThreshold = wsConfig.Cells(part + 1, 5).Value

        projectedInventory = stockOnHand

        ' Process each day
        For day = 1 To 30
            ' Get consumption for this day
            consumption = wsInput.Cells(day + 1, part + 1).Value

            ' Project inventory without production
            projectedInventory = projectedInventory - consumption

            ' Determine if production is needed
            productionNeeded = 0

            ' If below minimum, produce to get back to target
            If projectedInventory < minThreshold Then
                productionNeeded = targetThreshold - projectedInventory
            ' If below target but above minimum, produce to get closer to target
            ElseIf projectedInventory < targetThreshold * 0.9 Then
                productionNeeded = targetThreshold - projectedInventory
            End If

            ' Store production need (before allocation)
            wsOutput.Cells(day + 1, part + 8).Value = productionNeeded

            ' Update projected inventory (will be adjusted after allocation)
            wsOutput.Cells(day + 1, part + 1).Value = projectedInventory
        Next day
    Next part
End Sub

' Allocate production based on capacity constraints
Sub AllocateProduction()
    Dim wsOutput As Worksheet
    Dim day As Long, part As Long
    Dim dailyCapacity As Double
    Dim totalNeeded As Double
    Dim allocated As Double
    Dim productionAmount As Double
    Dim priorities() As Variant
    Dim sortedParts() As Long
    Dim i As Long, j As Long
    Dim tempPart As Long, tempPriority As Double

    Set wsOutput = ThisWorkbook.Worksheets("Production Plan")
    dailyCapacity = 480 ' Maximum daily capacity

    ' Process each day
    For day = 1 To 30
        allocated = 0

        ' Create priority array (urgency based on inventory level vs minimum)
        ReDim priorities(1 To 7, 1 To 2)
        ReDim sortedParts(1 To 7)

        For part = 1 To 7
            priorities(part, 1) = part
            ' Priority based on production need
            priorities(part, 2) = wsOutput.Cells(day + 1, part + 8).Value
            sortedParts(part) = part
        Next part

        ' Simple bubble sort by priority (descending)
        For i = 1 To 6
            For j = i + 1 To 7
                If priorities(sortedParts(j), 2) > priorities(sortedParts(i), 2) Then
                    tempPart = sortedParts(i)
                    sortedParts(i) = sortedParts(j)
                    sortedParts(j) = tempPart
                End If
            Next j
        Next i

        ' Allocate production based on priority and capacity
        For i = 1 To 7
            part = sortedParts(i)
            productionAmount = priorities(part, 2)

            If productionAmount > 0 Then
                ' Check if we have capacity
                If allocated + productionAmount <= dailyCapacity Then
                    ' Full allocation possible
                    wsOutput.Cells(day + 1, part + 15).Value = productionAmount
                    allocated = allocated + productionAmount
                ElseIf allocated < dailyCapacity Then
                    ' Partial allocation
                    wsOutput.Cells(day + 1, part + 15).Value = dailyCapacity - allocated
                    allocated = dailyCapacity
                Else
                    ' No capacity left
                    wsOutput.Cells(day + 1, part + 15).Value = 0
                End If
            End If
        Next i

        ' Update projected inventory with allocated production
        For part = 1 To 7
            productionAmount = wsOutput.Cells(day + 1, part + 15).Value
            wsOutput.Cells(day + 1, part + 1).Value = _
                wsOutput.Cells(day + 1, part + 1).Value + productionAmount
        Next part
    Next day
End Sub

' Analyze capacity utilization and identify overloads
Sub AnalyzeCapacity()
    Dim wsOutput As Worksheet, wsCapacity As Worksheet
    Dim day As Long, part As Long
    Dim dailyUsed As Double, dailyNeeded As Double
    Dim dailyCapacity As Double
    Dim overload As Double
    Dim totalOverload As Double
    Dim overloadDays As Long

    Set wsOutput = ThisWorkbook.Worksheets("Production Plan")
    Set wsCapacity = ThisWorkbook.Worksheets("Capacity Analysis")

    dailyCapacity = 480
    totalOverload = 0
    overloadDays = 0

    ' Analyze each day
    For day = 1 To 30
        dailyUsed = 0
        dailyNeeded = 0

        ' Sum up actual production and needed production
        For part = 1 To 7
            dailyUsed = dailyUsed + wsOutput.Cells(day + 1, part + 15).Value
            dailyNeeded = dailyNeeded + wsOutput.Cells(day + 1, part + 8).Value
        Next part

        ' Calculate overload
        overload = dailyNeeded - dailyCapacity
        If overload > 0 Then
            totalOverload = totalOverload + overload
            overloadDays = overloadDays + 1
        End If

        ' Write to capacity analysis sheet
        wsCapacity.Cells(day + 1, 1).Value = day
        wsCapacity.Cells(day + 1, 2).Value = dailyNeeded
        wsCapacity.Cells(day + 1, 3).Value = dailyUsed
        wsCapacity.Cells(day + 1, 4).Value = dailyCapacity
        wsCapacity.Cells(day + 1, 5).Value = dailyCapacity - dailyUsed ' Remaining capacity
        wsCapacity.Cells(day + 1, 6).Value = IIf(overload > 0, overload, 0) ' Overload amount
        wsCapacity.Cells(day + 1, 7).Value = (dailyUsed / dailyCapacity) * 100 ' Utilization %

        ' Highlight overload days
        If overload > 0 Then
            wsCapacity.Range(wsCapacity.Cells(day + 1, 1), wsCapacity.Cells(day + 1, 7)).Interior.Color = RGB(255, 200, 200)
        End If
    Next day

    ' Write summary
    wsCapacity.Cells(33, 1).Value = "Summary:"
    wsCapacity.Cells(34, 1).Value = "Total Overload Days:"
    wsCapacity.Cells(34, 2).Value = overloadDays
    wsCapacity.Cells(35, 1).Value = "Total Overload Units:"
    wsCapacity.Cells(35, 2).Value = totalOverload
    wsCapacity.Cells(36, 1).Value = "Average Overload per Day:"
    wsCapacity.Cells(36, 2).Value = IIf(overloadDays > 0, totalOverload / overloadDays, 0)

    ' Format summary
    With wsCapacity.Range("A33:B36")
        .Font.Bold = True
        .Interior.Color = RGB(220, 230, 241)
    End With
End Sub

' Clear previous results
Sub ClearResults()
    Dim wsOutput As Worksheet, wsCapacity As Worksheet

    Set wsOutput = ThisWorkbook.Worksheets("Production Plan")
    Set wsCapacity = ThisWorkbook.Worksheets("Capacity Analysis")

    ' Clear production plan data (keep headers)
    wsOutput.Range("B2:V31").ClearContents
    wsOutput.Range("B2:V31").Interior.ColorIndex = xlNone

    ' Clear capacity analysis data (keep headers)
    wsCapacity.Range("A2:G31").ClearContents
    wsCapacity.Range("A2:G31").Interior.ColorIndex = xlNone
    wsCapacity.Range("A33:B36").ClearContents
    wsCapacity.Range("A33:B36").Interior.ColorIndex = xlNone
End Sub

' Helper function to count setup changes
Function CountSetupChanges() As Long
    Dim wsOutput As Worksheet
    Dim day As Long, part As Long
    Dim setupCount As Long
    Dim currentPart As Long
    Dim previousPart As Long

    Set wsOutput = ThisWorkbook.Worksheets("Production Plan")
    setupCount = 0
    previousPart = 0

    For day = 1 To 30
        currentPart = 0
        For part = 1 To 7
            If wsOutput.Cells(day + 1, part + 15).Value > 0 Then
                If currentPart <> 0 Then
                    setupCount = setupCount + 1
                End If
                currentPart = part
            End If
        Next part

        ' Check if part changed from previous day
        If previousPart > 0 And currentPart > 0 And currentPart <> previousPart Then
            setupCount = setupCount + 1
        End If

        previousPart = currentPart
    Next day

    CountSetupChanges = setupCount
End Function
