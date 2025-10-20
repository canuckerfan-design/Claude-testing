# Production Planning Optimizer - VBA Excel Solution

A comprehensive Excel-based production planning optimization tool that helps optimize production schedules across 7 part numbers sharing a single production line.

## Overview

This solution provides:
- **Production optimization** across 7 unique part numbers
- **Capacity management** with a shared line capacity of 480 units/day
- **Inventory management** to maintain levels between minimum and target thresholds
- **Capacity analysis** showing overload situations and utilization
- **30-day planning horizon** with daily consumption tracking

## Problem Statement

The tool solves the following production planning challenge:
- **7 unique part numbers** compete for production capacity on the same line
- **Shared capacity**: 480 units/day maximum across all parts
- **Customer consumption**: 30 days of daily demand data (including weekends with zero consumption)
- **Inventory control**: Maintain stock between minimum threshold (never go below) and target threshold (aim to reach and maintain)
- **Objective**: Minimize production setups while respecting capacity and inventory constraints

## Files Included

1. **generate_production_planner.py** - Python script that creates the Excel workbook structure
2. **ProductionOptimizer.bas** - VBA module containing the optimization algorithms
3. **Production_Planner.xlsx** - Generated Excel file (needs VBA added to become .xlsm)
4. **README.md** - This documentation file

## Quick Start

### Step 1: Generate the Excel File (Already Done)
```bash
python3 generate_production_planner.py
```

### Step 2: Add VBA Code to Excel

1. Open `Production_Planner.xlsx` in Microsoft Excel
2. Press `Alt + F11` to open the VBA Editor
3. In the VBA Editor, click `Insert > Module`
4. Open `ProductionOptimizer.bas` in a text editor
5. Copy all the code from `ProductionOptimizer.bas`
6. Paste it into the new module in the VBA Editor
7. Close the VBA Editor (Alt + Q or click the X)
8. Save the file as `Production_Planner.xlsm` (Excel Macro-Enabled Workbook)

### Step 3: Add the Optimization Button

1. Enable the Developer tab if not visible:
   - File > Options > Customize Ribbon
   - Check "Developer" on the right side
   - Click OK

2. Insert a button:
   - Go to the "Dashboard" sheet
   - Click Developer tab > Insert > Button (Form Control)
   - Draw the button over the placeholder area (rows 30-31)
   - When the "Assign Macro" dialog appears, select `OptimizeProductionPlan`
   - Click OK
   - Right-click the button > Edit Text > Change to "Optimize Production Plan"

## How to Use

### 1. Configure Your Parts (Configuration Sheet)

- **Part Numbers**: 7 unique parts (PART-001 through PART-007)
- **Stock on Hand**: Current inventory level for each part
- **Minimum Threshold**: Minimum inventory level (never go below this)
- **Target Threshold**: Target inventory level (aim to maintain this)
- **Daily Capacity**: Maximum production capacity per day (default: 480)

### 2. Enter Consumption Data (Consumption Data Sheet)

- Enter 30 days of daily consumption for each part number
- Weekends typically show 0 consumption
- Sample data is pre-populated for reference

### 3. Run the Optimization

- Click the "Optimize Production Plan" button on the Dashboard
- The algorithm will:
  - Calculate production needs based on consumption and inventory
  - Prioritize parts closest to minimum threshold
  - Allocate production within daily capacity limits
  - Generate a 30-day production schedule

### 4. Review Results

#### Production Plan Sheet

Shows three key sections:
- **Projected Inventory Levels**: Expected inventory for each part each day
- **Production Needed (Unconstrained)**: Ideal production without capacity limits
- **Allocated Production**: Actual production after capacity constraints

#### Capacity Analysis Sheet

Displays:
- **Total Needed**: Sum of unconstrained production needs per day
- **Total Allocated**: Actual production allocated per day
- **Daily Capacity**: Maximum capacity (480 units)
- **Remaining Capacity**: Unused capacity per day
- **Overload Amount**: How much demand exceeds capacity (if any)
- **Utilization %**: Percentage of capacity used
- **Summary Section**: Overall statistics on overload days

Days with capacity overload are highlighted in red.

## Optimization Algorithm

The VBA code implements a priority-based production scheduling algorithm:

### Algorithm Steps:

1. **Calculate Production Needs**
   - For each part and each day:
     - Project inventory after consumption
     - If below minimum: schedule production to reach target
     - If below 90% of target: schedule production to reach target
     - Otherwise: no production needed

2. **Prioritize Parts**
   - Parts are prioritized by production need (highest first)
   - Parts closer to minimum threshold get higher priority

3. **Allocate Production**
   - For each day, allocate production in priority order
   - Respect daily capacity limit of 480 units
   - If capacity is insufficient, highest priority parts get allocated first

4. **Analyze Capacity**
   - Calculate utilization for each day
   - Identify overload situations
   - Generate summary statistics

### Key Features:

- **Priority-based allocation**: Ensures critical parts (near minimum) get produced first
- **Capacity awareness**: Respects daily production limits
- **Inventory optimization**: Aims to maintain target levels
- **Overload detection**: Identifies when demand exceeds capacity

## Excel Sheet Descriptions

### Dashboard
- Welcome screen with instructions
- Button to run optimization
- Quick reference guide

### Configuration
- Part number definitions
- Stock on hand levels
- Minimum and target thresholds
- Production capacity settings

### Consumption Data
- 30 days × 7 part numbers
- Daily consumption values
- Weekends pre-marked with 0 consumption

### Production Plan
- 30 days of detailed production schedule
- Projected inventory levels
- Unconstrained production needs
- Capacity-constrained allocated production

### Capacity Analysis
- Daily capacity utilization
- Overload identification
- Summary statistics
- Visual highlighting of problem days

## Customization Options

### Modify Capacity
Change the daily capacity in the Configuration sheet (default: 480)

### Adjust Optimization Logic
Edit the VBA code to:
- Change priority algorithms
- Modify target inventory rules
- Add setup change penalties
- Implement different scheduling strategies

### Add More Parts
The current design supports 7 parts. To add more:
1. Modify the VBA loops (change `For part = 1 To 7` to desired number)
2. Add columns in all sheets
3. Update headers accordingly

## Technical Details

### Dependencies
- **Python 3.x** with openpyxl library (for file generation)
- **Microsoft Excel** with VBA support (2013 or later recommended)

### VBA Modules

**ProductionOptimizer.bas** contains:
- `OptimizeProductionPlan()`: Main entry point
- `CalculateProductionNeeds()`: Determines what to produce
- `AllocateProduction()`: Assigns production within capacity limits
- `AnalyzeCapacity()`: Evaluates capacity utilization
- `ClearResults()`: Resets output sheets
- `CountSetupChanges()`: Helper to count production changeovers

## Troubleshooting

### Macro Security Warning
If you see a security warning when opening the file:
- Click "Enable Content" to allow macros to run
- Or adjust Trust Center settings to allow macros

### Button Doesn't Work
- Ensure the macro is properly linked to the button
- Check that VBA code was pasted into a Module (not Sheet or ThisWorkbook)

### Calculation Errors
- Verify all input data is numeric
- Check that Stock on Hand, Min, and Target values are properly set
- Ensure consumption data doesn't have blanks (use 0 for no consumption)

### Performance Issues
For larger datasets:
- The current algorithm processes 30 days × 7 parts efficiently
- For significantly larger problems, consider optimizing the VBA code or using solver add-ins

## Future Enhancements

Potential improvements:
- Setup cost optimization (minimize line changeovers)
- Multi-week planning horizons
- Safety stock calculations
- Production lot sizing
- Graphical dashboard with charts
- Export to PDF reports
- Integration with ERP systems

## License

This tool is provided as-is for production planning purposes.

## Support

For questions or issues:
- Review the VBA code comments for algorithm details
- Check the Dashboard sheet for usage instructions
- Verify input data format matches examples

---

**Created**: 2025-10-20
**Version**: 1.0
**Compatible with**: Microsoft Excel 2013 and later
