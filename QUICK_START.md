# Quick Start Guide - Production Planning Optimizer

## 5-Minute Setup

### What You Need
- Microsoft Excel (2013 or later)
- The files in this repository

### Steps

#### 1. Open the Excel File (1 minute)
- Open `Production_Planner.xlsx` in Excel
- You'll see 5 sheets: Dashboard, Configuration, Consumption Data, Production Plan, Capacity Analysis

#### 2. Enable Macros & Add VBA Code (2 minutes)

**Add the VBA Module:**
1. Press `Alt + F11` to open VBA Editor
2. In VBA Editor: `Insert > Module`
3. Open `ProductionOptimizer.bas` in Notepad/TextEdit
4. Copy all code (Ctrl+A, Ctrl+C)
5. Paste into the VBA module window
6. Close VBA Editor (Alt+Q)

**Save as Macro-Enabled:**
1. `File > Save As`
2. Change file type to: **Excel Macro-Enabled Workbook (*.xlsm)**
3. Name it `Production_Planner.xlsm`
4. Click Save

#### 3. Add the Button (1 minute)

**Enable Developer Tab (one-time setup):**
- `File > Options > Customize Ribbon`
- Check "Developer" box
- Click OK

**Insert Button:**
1. Go to "Dashboard" sheet
2. `Developer tab > Insert > Button (Form Control)`
3. Draw button over the green placeholder area
4. In "Assign Macro" dialog, select: `OptimizeProductionPlan`
5. Click OK
6. Right-click button > "Edit Text" > type: "Optimize Production Plan"

#### 4. Try It! (1 minute)

1. Go to "Configuration" sheet - review the sample data
2. Go to "Consumption Data" sheet - review 30 days of sample data
3. Go back to "Dashboard" sheet
4. Click "Optimize Production Plan" button
5. View results in "Production Plan" and "Capacity Analysis" sheets

## Understanding the Results

### Production Plan Sheet
- **Blue columns**: Projected inventory for each part
- **Orange columns**: Production needed (before capacity limits)
- **Green columns**: Actual production allocated (after capacity limits)

### Capacity Analysis Sheet
- **Green rows**: Normal capacity usage
- **Red rows**: Days where demand exceeds capacity (overload!)
- **Summary section**: Shows total overload across all days

## Customizing for Your Data

### Step 1: Edit Configuration Sheet
- Change Stock on Hand for each part
- Set your Minimum Threshold (never go below)
- Set your Target Threshold (ideal inventory level)
- Adjust Daily Production Capacity if needed

### Step 2: Enter Your Consumption Data
- Replace sample data with your actual 30-day forecast
- Enter 0 for days with no consumption (weekends, holidays)
- Make sure all 7 parts have data for all 30 days

### Step 3: Run Optimization
- Click the "Optimize Production Plan" button
- Review the recommended production schedule
- Check for capacity overload warnings

## Key Concepts

### Inventory Thresholds
- **Minimum**: Safety stock level - never go below this
- **Target**: Ideal inventory - algorithm tries to maintain this
- **Stock on Hand**: Starting inventory

### Capacity
- **480 units/day** is shared across ALL 7 parts
- If total demand > 480, some parts won't get full production
- Priority goes to parts closest to minimum threshold

### Optimization Goals
1. Never drop below minimum inventory
2. Get inventory to target level and maintain it
3. Respect daily capacity constraint
4. Minimize wasted capacity

## Example Scenario

**Part PART-001:**
- Stock on Hand: 500 units
- Minimum: 200 units
- Target: 800 units
- Daily consumption: ~50 units/day (weekdays), 0 (weekends)

**What the optimizer does:**
- Days 1-10: Produces to build inventory toward 800
- Days 11-30: Produces just enough to maintain ~800
- If capacity is tight: Reduces production but ensures never below 200

## Common Issues

### "Macros are disabled"
- Click "Enable Content" when you open the file
- Or go to: File > Options > Trust Center > Trust Center Settings > Macro Settings > Enable all macros

### "Button does nothing"
- Make sure you saved as .xlsm (not .xlsx)
- Check that VBA code is in a Module
- Verify button is linked to `OptimizeProductionPlan` macro

### "Overload warnings"
- Red rows in Capacity Analysis mean demand > 480 units/day
- Options:
  - Reduce target inventory levels
  - Increase production capacity
  - Accept that some parts will run below target
  - Adjust consumption forecast if possible

## Next Steps

Once comfortable with the tool:
- Experiment with different threshold settings
- Try "what-if" scenarios
- Use the overload analysis to make capacity decisions
- Customize the VBA code for your specific needs

## Need Help?

Check the full README.md for:
- Detailed algorithm explanation
- VBA code documentation
- Customization options
- Troubleshooting guide

---

**Ready to optimize? Open the Excel file and click the button!**
