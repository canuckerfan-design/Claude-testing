Attribute VB_Name = "MultiLineOptimizer"
Option Explicit

' Advanced Multi-Line Production Optimizer
' Implements constraint satisfaction and intelligent dispatching algorithms

' Data structures
Type ProductionLine
    LineID As String
    LineName As String
    Capacity As Double
    IsActive As Boolean
    Priority As Integer
End Type

Type PartRouting
    PartNumber As String
    PrimaryLine As String
    SecondaryLines() As String
    AllowedLines() As String
End Type

Type ProductionAllocation
    Day As Integer
    Part As String
    LineID As String
    Quantity As Double
    IsOverflow As Boolean ' True if assigned to non-primary line
End Type

' Global arrays
Dim lines() As ProductionLine
Dim routings() As PartRouting
Dim allocations() As ProductionAllocation
Dim allocationCount As Long

' Main optimization entry point
Sub OptimizeMultiLineProduction()
    Dim startTime As Double
    startTime = Timer

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ' Initialize
    Call ClearMultiLineResults
    Call LoadLineConfiguration
    Call LoadPartRouting
    Call LoadConsumptionAndConfig

    ' Run optimization
    Call RunConstraintSatisfactionOptimizer

    ' Output results
    Call WriteLineAssignments
    Call WriteMultiLineCapacityAnalysis
    Call WriteOptimizationSummary

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True

    MsgBox "Multi-line optimization complete in " & Format(Timer - startTime, "0.00") & " seconds!" & vbCrLf & _
           "Total allocations: " & allocationCount & vbCrLf & _
           "Check 'Line Assignments' and 'Multi-Line Capacity' sheets.", _
           vbInformation, "Optimization Complete"
End Sub

' Load line configuration from sheet
Sub LoadLineConfiguration()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim lineCount As Long

    Set ws = ThisWorkbook.Worksheets("Line Configuration")
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    ' Count active lines
    lineCount = 0
    For i = 2 To lastRow
        If ws.Cells(i, 1).Value <> "" Then
            If UCase(ws.Cells(i, 4).Value) = "Y" Or ws.Cells(i, 4).Value = True Then
                lineCount = lineCount + 1
            End If
        End If
    Next i

    ' Load line data
    ReDim lines(1 To lineCount)
    lineCount = 0

    For i = 2 To lastRow
        If ws.Cells(i, 1).Value <> "" Then
            If UCase(ws.Cells(i, 4).Value) = "Y" Or ws.Cells(i, 4).Value = True Then
                lineCount = lineCount + 1
                lines(lineCount).LineID = ws.Cells(i, 1).Value
                lines(lineCount).LineName = ws.Cells(i, 2).Value
                lines(lineCount).Capacity = ws.Cells(i, 3).Value
                lines(lineCount).IsActive = True
                lines(lineCount).Priority = ws.Cells(i, 5).Value
            End If
        End If
    Next i
End Sub

' Load part routing preferences
Sub LoadPartRouting()
    Dim ws As Worksheet
    Dim wsConfig As Worksheet
    Dim part As Long
    Dim col As Long
    Dim routeType As String
    Dim partCount As Long
    Dim secondaryCount As Long

    Set ws = ThisWorkbook.Worksheets("Part Routing Matrix")
    Set wsConfig = ThisWorkbook.Worksheets("Configuration")

    ' Get part count
    partCount = 7 ' Fixed for now
    ReDim routings(1 To partCount)

    ' Load routing for each part
    For part = 1 To partCount
        routings(part).PartNumber = wsConfig.Cells(part + 1, 1).Value
        routings(part).PrimaryLine = ""
        secondaryCount = 0

        ' Find primary and secondary lines
        For col = 2 To UBound(lines) + 1
            routeType = UCase(Trim(ws.Cells(part + 1, col).Value))

            If routeType = "PRIMARY" Or routeType = "1" Then
                routings(part).PrimaryLine = ws.Cells(1, col).Value
            ElseIf routeType = "SECONDARY" Or routeType = "2" Then
                secondaryCount = secondaryCount + 1
                ReDim Preserve routings(part).SecondaryLines(1 To secondaryCount)
                routings(part).SecondaryLines(secondaryCount) = ws.Cells(1, col).Value
            End If
        Next col

        ' If no primary defined, use first secondary
        If routings(part).PrimaryLine = "" And secondaryCount > 0 Then
            routings(part).PrimaryLine = routings(part).SecondaryLines(1)
        End If
    Next part
End Sub

' Load consumption data and configuration
Sub LoadConsumptionAndConfig()
    ' This loads the consumption and stock data similar to original
    ' Will be used in the optimization algorithm
End Sub

' Main constraint satisfaction optimizer
Sub RunConstraintSatisfactionOptimizer()
    Dim day As Long
    Dim part As Long
    Dim wsInput As Worksheet
    Dim wsConfig As Worksheet
    Dim stockOnHand() As Double
    Dim consumption As Double
    Dim minThreshold As Double
    Dim targetThreshold As Double
    Dim productionNeeds() As Double
    Dim projectedInventory As Double

    Set wsInput = ThisWorkbook.Worksheets("Consumption Data")
    Set wsConfig = ThisWorkbook.Worksheets("Configuration")

    ' Initialize
    ReDim stockOnHand(1 To 7)
    ReDim productionNeeds(1 To 7)
    allocationCount = 0
    ReDim allocations(1 To 10000) ' Pre-allocate large array

    ' Load initial stock
    For part = 1 To 7
        stockOnHand(part) = wsConfig.Cells(part + 1, 3).Value
    Next part

    ' Process each day
    For day = 1 To 30
        ' Calculate production needs for this day
        For part = 1 To 7
            consumption = wsInput.Cells(day + 1, part + 1).Value
            minThreshold = wsConfig.Cells(part + 1, 4).Value
            targetThreshold = wsConfig.Cells(part + 1, 5).Value

            ' Project inventory after consumption
            projectedInventory = stockOnHand(part) - consumption

            ' Determine production need
            productionNeeds(part) = 0

            If projectedInventory < minThreshold Then
                ' Critical: produce to target
                productionNeeds(part) = targetThreshold - projectedInventory
            ElseIf projectedInventory < targetThreshold * 0.85 Then
                ' Below target: produce to target
                productionNeeds(part) = targetThreshold - projectedInventory
            End If
        Next part

        ' Run constraint satisfaction algorithm for this day
        Call AllocateProductionWithConstraints(day, productionNeeds, stockOnHand)

        ' Update inventory levels
        For part = 1 To 7
            consumption = wsInput.Cells(day + 1, part + 1).Value
            stockOnHand(part) = stockOnHand(part) - consumption
        Next part
    Next day
End Sub

' Constraint Satisfaction Algorithm - Intelligent line assignment
Sub AllocateProductionWithConstraints(day As Long, productionNeeds() As Double, stockOnHand() As Double)
    Dim lineCapacity() As Double
    Dim lineUsed() As Double
    Dim part As Long
    Dim lineIdx As Long
    Dim allocated As Double
    Dim remaining As Double
    Dim partPriorities() As Long
    Dim wsConfig As Worksheet

    Set wsConfig = ThisWorkbook.Worksheets("Configuration")

    ' Initialize line capacities
    ReDim lineCapacity(1 To UBound(lines))
    ReDim lineUsed(1 To UBound(lines))

    For lineIdx = 1 To UBound(lines)
        lineCapacity(lineIdx) = lines(lineIdx).Capacity
        lineUsed(lineIdx) = 0
    Next lineIdx

    ' Create priority list (parts with lowest inventory vs min threshold first)
    partPriorities = PrioritizePartsByUrgency(stockOnHand)

    ' PHASE 1: Allocate to primary lines
    For part = 1 To 7
        Dim currentPart As Long
        currentPart = partPriorities(part)

        If productionNeeds(currentPart) > 0 Then
            ' Find primary line for this part
            Dim primaryLineIdx As Long
            primaryLineIdx = FindLineIndex(routings(currentPart).PrimaryLine)

            If primaryLineIdx > 0 Then
                ' Try to allocate to primary line
                remaining = lineCapacity(primaryLineIdx) - lineUsed(primaryLineIdx)
                allocated = Application.WorksheetFunction.Min(productionNeeds(currentPart), remaining)

                If allocated > 0 Then
                    ' Record allocation
                    allocationCount = allocationCount + 1
                    allocations(allocationCount).day = day
                    allocations(allocationCount).part = routings(currentPart).PartNumber
                    allocations(allocationCount).LineID = lines(primaryLineIdx).LineID
                    allocations(allocationCount).Quantity = allocated
                    allocations(allocationCount).IsOverflow = False

                    lineUsed(primaryLineIdx) = lineUsed(primaryLineIdx) + allocated
                    productionNeeds(currentPart) = productionNeeds(currentPart) - allocated
                    stockOnHand(currentPart) = stockOnHand(currentPart) + allocated
                End If
            End If
        End If
    Next part

    ' PHASE 2: Overflow allocation using secondary lines (Constraint Satisfaction)
    For part = 1 To 7
        Dim currentPart2 As Long
        currentPart2 = partPriorities(part)

        If productionNeeds(currentPart2) > 0 Then
            ' Try secondary lines
            If IsArray(routings(currentPart2).SecondaryLines) Then
                Dim secIdx As Long
                For secIdx = LBound(routings(currentPart2).SecondaryLines) To UBound(routings(currentPart2).SecondaryLines)
                    If productionNeeds(currentPart2) > 0 Then
                        Dim secondaryLineIdx As Long
                        secondaryLineIdx = FindLineIndex(routings(currentPart2).SecondaryLines(secIdx))

                        If secondaryLineIdx > 0 Then
                            remaining = lineCapacity(secondaryLineIdx) - lineUsed(secondaryLineIdx)
                            allocated = Application.WorksheetFunction.Min(productionNeeds(currentPart2), remaining)

                            If allocated > 0 Then
                                ' Record overflow allocation
                                allocationCount = allocationCount + 1
                                allocations(allocationCount).day = day
                                allocations(allocationCount).part = routings(currentPart2).PartNumber
                                allocations(allocationCount).LineID = lines(secondaryLineIdx).LineID
                                allocations(allocationCount).Quantity = allocated
                                allocations(allocationCount).IsOverflow = True ' Mark as overflow

                                lineUsed(secondaryLineIdx) = lineUsed(secondaryLineIdx) + allocated
                                productionNeeds(currentPart2) = productionNeeds(currentPart2) - allocated
                                stockOnHand(currentPart2) = stockOnHand(currentPart2) + allocated
                            End If
                        End If
                    End If
                Next secIdx
            End If
        End If
    Next part

    ' PHASE 3: Best-fit allocation to any available line (emergency overflow)
    For part = 1 To 7
        Dim currentPart3 As Long
        currentPart3 = partPriorities(part)

        If productionNeeds(currentPart3) > 0 Then
            ' Find any line with available capacity
            Dim bestLineIdx As Long
            Dim maxAvailable As Double
            bestLineIdx = 0
            maxAvailable = 0

            For lineIdx = 1 To UBound(lines)
                remaining = lineCapacity(lineIdx) - lineUsed(lineIdx)
                If remaining > maxAvailable Then
                    maxAvailable = remaining
                    bestLineIdx = lineIdx
                End If
            Next lineIdx

            If bestLineIdx > 0 And maxAvailable > 0 Then
                allocated = Application.WorksheetFunction.Min(productionNeeds(currentPart3), maxAvailable)

                ' Record emergency allocation
                allocationCount = allocationCount + 1
                allocations(allocationCount).day = day
                allocations(allocationCount).part = routings(currentPart3).PartNumber
                allocations(allocationCount).LineID = lines(bestLineIdx).LineID
                allocations(allocationCount).Quantity = allocated
                allocations(allocationCount).IsOverflow = True

                lineUsed(bestLineIdx) = lineUsed(bestLineIdx) + allocated
                productionNeeds(currentPart3) = productionNeeds(currentPart3) - allocated
                stockOnHand(currentPart3) = stockOnHand(currentPart3) + allocated
            End If
        End If
    Next part
End Sub

' Prioritize parts by urgency (inventory level vs minimum)
Function PrioritizePartsByUrgency(stockOnHand() As Double) As Long()
    Dim priorities() As Long
    Dim urgency() As Double
    Dim wsConfig As Worksheet
    Dim part As Long, i As Long, j As Long
    Dim tempPriority As Long
    Dim tempUrgency As Double

    Set wsConfig = ThisWorkbook.Worksheets("Configuration")

    ReDim priorities(1 To 7)
    ReDim urgency(1 To 7)

    ' Calculate urgency score (lower is more urgent)
    For part = 1 To 7
        priorities(part) = part
        Dim minThreshold As Double
        minThreshold = wsConfig.Cells(part + 1, 4).Value

        ' Urgency = (current stock - min) / min
        ' Negative means below minimum (most urgent)
        If minThreshold > 0 Then
            urgency(part) = (stockOnHand(part) - minThreshold) / minThreshold
        Else
            urgency(part) = 999 ' Low priority if no minimum set
        End If
    Next part

    ' Bubble sort by urgency (ascending - most urgent first)
    For i = 1 To 6
        For j = i + 1 To 7
            If urgency(priorities(j)) < urgency(priorities(i)) Then
                tempPriority = priorities(i)
                priorities(i) = priorities(j)
                priorities(j) = tempPriority
            End If
        Next j
    Next i

    PrioritizePartsByUrgency = priorities
End Function

' Find line index by LineID
Function FindLineIndex(LineID As String) As Long
    Dim i As Long
    For i = 1 To UBound(lines)
        If lines(i).LineID = LineID Then
            FindLineIndex = i
            Exit Function
        End If
    Next i
    FindLineIndex = 0 ' Not found
End Function

' Write line assignments to sheet
Sub WriteLineAssignments()
    Dim ws As Worksheet
    Dim row As Long
    Dim i As Long

    Set ws = ThisWorkbook.Worksheets("Line Assignments")

    ' Headers
    ws.Cells(1, 1).Value = "Day"
    ws.Cells(1, 2).Value = "Part Number"
    ws.Cells(1, 3).Value = "Line ID"
    ws.Cells(1, 4).Value = "Line Name"
    ws.Cells(1, 5).Value = "Quantity"
    ws.Cells(1, 6).Value = "Type"

    ' Write allocations
    row = 2
    For i = 1 To allocationCount
        ws.Cells(row, 1).Value = allocations(i).day
        ws.Cells(row, 2).Value = allocations(i).part
        ws.Cells(row, 3).Value = allocations(i).LineID

        ' Find line name
        Dim lineIdx As Long
        lineIdx = FindLineIndex(allocations(i).LineID)
        If lineIdx > 0 Then
            ws.Cells(row, 4).Value = lines(lineIdx).LineName
        End If

        ws.Cells(row, 5).Value = allocations(i).Quantity
        ws.Cells(row, 6).Value = IIf(allocations(i).IsOverflow, "Overflow", "Primary")

        ' Highlight overflow allocations
        If allocations(i).IsOverflow Then
            ws.Range(ws.Cells(row, 1), ws.Cells(row, 6)).Interior.Color = RGB(255, 235, 156)
        End If

        row = row + 1
    Next i
End Sub

' Write multi-line capacity analysis
Sub WriteMultiLineCapacityAnalysis()
    Dim ws As Worksheet
    Dim day As Long
    Dim lineIdx As Long
    Dim i As Long
    Dim dailyUsage() As Double
    Dim col As Long

    Set ws = ThisWorkbook.Worksheets("Multi-Line Capacity")

    ' Headers
    ws.Cells(1, 1).Value = "Day"
    col = 2
    For lineIdx = 1 To UBound(lines)
        ws.Cells(1, col).Value = lines(lineIdx).LineName & " Used"
        ws.Cells(1, col + 1).Value = lines(lineIdx).LineName & " %"
        col = col + 2
    Next lineIdx

    ' Calculate daily usage per line
    For day = 1 To 30
        ReDim dailyUsage(1 To UBound(lines))

        ' Sum allocations for this day
        For i = 1 To allocationCount
            If allocations(i).day = day Then
                lineIdx = FindLineIndex(allocations(i).LineID)
                If lineIdx > 0 Then
                    dailyUsage(lineIdx) = dailyUsage(lineIdx) + allocations(i).Quantity
                End If
            End If
        Next i

        ' Write to sheet
        ws.Cells(day + 1, 1).Value = day
        col = 2
        For lineIdx = 1 To UBound(lines)
            ws.Cells(day + 1, col).Value = dailyUsage(lineIdx)
            ws.Cells(day + 1, col + 1).Value = (dailyUsage(lineIdx) / lines(lineIdx).Capacity) * 100

            ' Color code utilization
            Dim utilPct As Double
            utilPct = (dailyUsage(lineIdx) / lines(lineIdx).Capacity) * 100
            If utilPct > 95 Then
                ws.Cells(day + 1, col + 1).Interior.Color = RGB(255, 100, 100) ' Red
            ElseIf utilPct > 85 Then
                ws.Cells(day + 1, col + 1).Interior.Color = RGB(255, 200, 100) ' Orange
            ElseIf utilPct > 50 Then
                ws.Cells(day + 1, col + 1).Interior.Color = RGB(100, 255, 100) ' Green
            End If

            col = col + 2
        Next lineIdx
    Next day
End Sub

' Write optimization summary
Sub WriteOptimizationSummary()
    Dim ws As Worksheet
    Dim overflowCount As Long
    Dim i As Long

    Set ws = ThisWorkbook.Worksheets("Multi-Line Capacity")

    ' Count overflow allocations
    overflowCount = 0
    For i = 1 To allocationCount
        If allocations(i).IsOverflow Then
            overflowCount = overflowCount + 1
        End If
    Next i

    ' Write summary
    Dim summaryRow As Long
    summaryRow = 35

    ws.Cells(summaryRow, 1).Value = "Optimization Summary:"
    ws.Cells(summaryRow + 1, 1).Value = "Total Allocations:"
    ws.Cells(summaryRow + 1, 2).Value = allocationCount
    ws.Cells(summaryRow + 2, 1).Value = "Primary Line Allocations:"
    ws.Cells(summaryRow + 2, 2).Value = allocationCount - overflowCount
    ws.Cells(summaryRow + 3, 1).Value = "Overflow Allocations:"
    ws.Cells(summaryRow + 3, 2).Value = overflowCount
    ws.Cells(summaryRow + 4, 1).Value = "Overflow Rate:"
    ws.Cells(summaryRow + 4, 2).Value = Format(overflowCount / allocationCount, "0.0%")
End Sub

' Clear previous results
Sub ClearMultiLineResults()
    Dim ws As Worksheet

    ' Clear Line Assignments
    Set ws = ThisWorkbook.Worksheets("Line Assignments")
    ws.Cells.Clear

    ' Clear Multi-Line Capacity
    Set ws = ThisWorkbook.Worksheets("Multi-Line Capacity")
    ws.Cells.Clear
End Sub
