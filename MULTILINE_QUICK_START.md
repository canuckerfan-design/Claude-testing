# Multi-Line Optimizer - Quick Start Guide

## 🚀 Get Started in 10 Minutes

### Prerequisites
- Microsoft Excel 2013 or later
- Files: `MultiLine_Production_Planner.xlsx` and `MultiLineOptimizer.bas`

---

## Step 1: Setup Excel File (3 minutes)

### 1.1 Open the Workbook
- Open `MultiLine_Production_Planner.xlsx`

### 1.2 Add VBA Code
1. Press **Alt + F11** (opens VBA Editor)
2. Click **Insert > Module**
3. Open `MultiLineOptimizer.bas` in a text editor
4. **Copy all code** (Ctrl+A, Ctrl+C)
5. **Paste** into the VBA module window
6. Close VBA Editor (Alt+Q)

### 1.3 Save as Macro-Enabled
1. **File > Save As**
2. File type: **Excel Macro-Enabled Workbook (*.xlsm)**
3. Name: `MultiLine_Production_Planner.xlsm`
4. Click **Save**

### 1.4 Add Optimization Button
1. Enable Developer tab: **File > Options > Customize Ribbon** → Check "Developer"
2. Go to **Dashboard** sheet
3. **Developer > Insert > Button (Form Control)**
4. Draw button over green placeholder
5. When "Assign Macro" appears: select **OptimizeMultiLineProduction**
6. Click **OK**
7. Right-click button > **Edit Text** > type "Optimize Multi-Line Production"

---

## Step 2: Configure Your Lines (2 minutes)

### Go to "Line Configuration" Sheet

**Sample lines are pre-populated. Customize them:**

| Line ID | Line Name | Daily Capacity | Active | Priority |
|---------|-----------|----------------|--------|----------|
| LINE-01 | Your Primary Line | 480 | Y | 1 |
| LINE-02 | Your Secondary Line | 320 | Y | 2 |
| LINE-03 | Backup Line | 240 | Y | 3 |

**Tips:**
- **Line ID**: Make it unique and memorable
- **Capacity**: Enter actual maximum daily units
- **Active Y/N**: Set to Y to include, N to skip
- **Priority**: 1 = first choice for overflow, higher = lower priority

**To add a line**: Just add a new row with unique Line ID

---

## Step 3: Define Part Routing (3 minutes)

### Go to "Part Routing Matrix" Sheet

**For each part, specify which lines it can use:**

Example:
```
              LINE-01    LINE-02    LINE-03
PART-001      PRIMARY    SECONDARY
PART-002      PRIMARY    SECONDARY
PART-003                 PRIMARY    SECONDARY
```

**Rules:**
- **PRIMARY** = Preferred line (optimizer tries first)
- **SECONDARY** = Backup line (used if primary full)
- **Blank** = Part cannot run on this line

**Strategic Tips:**

1. **Load Balancing**: Distribute primaries across lines
   ```
   PART-001: Primary on LINE-01
   PART-002: Primary on LINE-01
   PART-003: Primary on LINE-02
   PART-004: Primary on LINE-02
   ```

2. **Maximum Flexibility**: Give parts multiple secondary options
   ```
   PART-001: PRIMARY on LINE-01, SECONDARY on LINE-02 and LINE-03
   ```

3. **Dedicated Lines**: Some parts only on specific lines
   ```
   PART-007: PRIMARY on LINE-03, no secondaries (dedicated)
   ```

---

## Step 4: Configure Parts & Consumption (1 minute)

### Configuration Sheet
Review and adjust:
- **Stock on Hand**: Current inventory
- **Minimum Threshold**: Never go below this (critical level)
- **Target Threshold**: Ideal inventory to maintain

### Consumption Data Sheet
- Pre-populated with sample data
- Replace with your 30-day forecast
- Use 0 for days with no consumption (weekends, holidays)

---

## Step 5: Run Optimization! (1 minute)

1. Go to **Dashboard** sheet
2. Click **"Optimize Multi-Line Production"** button
3. Wait for confirmation message
4. Review results!

---

## Step 6: Understand the Results

### Line Assignments Sheet
Shows every production allocation:

**Key columns:**
- **Day**: Which day
- **Part Number**: Which part
- **Line ID & Name**: Which line assigned
- **Quantity**: How much to produce
- **Type**: PRIMARY or OVERFLOW

**Look for:**
- 🟡 **Yellow rows** = Overflow (part on non-primary line)
- High overflow = capacity issue or routing problem

### Multi-Line Capacity Sheet
Shows capacity utilization per line:

**Color coding:**
- 🟢 **Green** (50-85%): Good utilization
- 🟠 **Orange** (85-95%): Near capacity
- 🔴 **Red** (>95%): At capacity limit

**Summary section shows:**
- Total allocations made
- Primary vs. overflow split
- Overflow rate %

**Target**: <30% overflow rate indicates healthy routing

---

## Common Scenarios

### Scenario: Adding a New Production Line

**Steps:**
1. Go to "Line Configuration"
2. Add new row: `LINE-04 | New Line | 400 | Y | 4`
3. Go to "Part Routing Matrix"
4. Add column for LINE-04
5. Mark which parts can use it (PRIMARY or SECONDARY)
6. Run optimization

**Result**: New line immediately available for production

---

### Scenario: Taking a Line Offline

**Steps:**
1. Go to "Line Configuration"
2. Find the line
3. Change Active from Y to **N**
4. Run optimization

**Result**: Parts automatically route to remaining active lines

---

### Scenario: Too Much Overflow

**Problem**: 50%+ allocations showing as overflow

**Solutions:**

1. **Add Secondary Routes**
   - Go to Part Routing Matrix
   - Add more SECONDARY options for parts

2. **Increase Line Capacity**
   - Go to Line Configuration
   - Increase Daily Capacity values

3. **Lower Inventory Targets**
   - Go to Configuration
   - Reduce Target Threshold values

4. **Add New Line**
   - Follow "Adding a New Line" scenario above

---

### Scenario: Testing "What If"

**Question**: What if demand increases 20%?

**Steps:**
1. Go to Consumption Data
2. Multiply all values by 1.2
3. Run optimization
4. Check Multi-Line Capacity for red zones
5. If too many red zones → need more capacity

**Restore original**: Just reload the file without saving

---

## Optimization Algorithm - Simple Explanation

The optimizer works in **3 phases**:

### Phase 1: Primary Allocation
- Tries to put each part on its PRIMARY line
- Prioritizes parts with lowest inventory first
- Respects line capacity limits

### Phase 2: Secondary Overflow
- For parts that didn't fit on primary
- Tries each part's SECONDARY lines
- Still prioritizes by inventory urgency

### Phase 3: Emergency Best-Fit
- Last resort for remaining parts
- Finds ANY line with available capacity
- Ensures critical parts don't fail

**Smart features:**
- **Urgency scoring**: Parts near minimum threshold get priority
- **Constraint satisfaction**: Only assigns to allowed lines
- **Capacity awareness**: Never exceeds line limits

---

## Troubleshooting

### "No results appearing"
**Check:**
- [ ] Lines marked Active = Y?
- [ ] Parts have routing defined?
- [ ] Consumption data has values > 0?
- [ ] Macro enabled when opening file?

### "Everything is overflow"
**Possible causes:**
- Primary line capacity too small
- All parts routed to same primary
- Target thresholds too high

**Fix**: Spread parts across multiple primaries or increase capacity

### "Button does nothing"
**Check:**
- [ ] File saved as .xlsm (not .xlsx)?
- [ ] VBA code in a Module (not Sheet)?
- [ ] Macro security enabled?
- [ ] Button linked to correct macro?

### "Results look wrong"
**Verify:**
- [ ] Stock on Hand values correct?
- [ ] Min/Target thresholds make sense?
- [ ] Consumption forecast realistic?
- [ ] Line capacities accurate?

---

## Next Steps

### After Basic Setup

1. **Review Historical Data**
   - Compare optimizer results to actual production
   - Adjust routing based on real constraints

2. **Experiment with Routing**
   - Try different PRIMARY/SECONDARY combinations
   - Find optimal load balancing

3. **Capacity Planning**
   - Run scenarios with increased demand
   - Identify when new capacity needed

4. **Customize**
   - Modify VBA for your specific constraints
   - Add cost optimization
   - Include setup times

### Advanced Usage

- Read **MULTILINE_README.md** for algorithm details
- Explore VBA code customization options
- Implement multi-week planning horizons

---

## Quick Reference

### Sheet Purposes

| Sheet | Input/Output | Purpose |
|-------|--------------|---------|
| Dashboard | Info | Instructions and button |
| Line Configuration | **INPUT** | Define your lines |
| Part Routing Matrix | **INPUT** | Define routing preferences |
| Configuration | **INPUT** | Part thresholds |
| Consumption Data | **INPUT** | 30-day forecast |
| Line Assignments | **OUTPUT** | Detailed allocations |
| Multi-Line Capacity | **OUTPUT** | Utilization analysis |

### Color Codes

| Color | Meaning |
|-------|---------|
| 🟢 Green | Healthy (50-85% utilization) |
| 🟠 Orange | Near capacity (85-95%) |
| 🔴 Red | At capacity (>95%) |
| 🟡 Yellow | Overflow allocation |

### Key Metrics

- **Overflow Rate**: % of allocations to non-primary lines
  - Target: <30%
  - >50% = routing needs improvement

- **Line Utilization**: % of capacity used
  - Ideal: 70-85%
  - >95% = bottleneck risk

---

## Support

**Documentation:**
- Full details: `MULTILINE_README.md`
- Algorithm deep-dive: Section "Optimization Algorithm" in README
- VBA code comments: Open VBA editor to see inline docs

**Common Questions:**
- "How does it choose which part to produce?" → Urgency score (inventory vs. minimum)
- "Why did part go to secondary line?" → Primary line at capacity
- "Can I add more than 3 lines?" → Yes, unlimited lines supported
- "How do I model setup times?" → See README customization section

---

## ✅ You're Ready!

You now have a powerful multi-line production optimizer that:
- Intelligently routes parts across multiple lines
- Handles capacity overflow automatically
- Provides detailed visibility into allocations
- Adapts to changing production environments

**Click the button and optimize!**

---

**Version**: 2.0 Multi-Line
**Last Updated**: 2025-10-20
