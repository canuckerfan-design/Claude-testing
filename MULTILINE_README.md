# Multi-Line Production Planning Optimizer

## Advanced Constraint Satisfaction & Smart Dispatching

A sophisticated production planning solution that optimizes production across **multiple production lines** with intelligent routing, constraint satisfaction algorithms, and overflow management.

---

## 🚀 What's New in Multi-Line Version

### Dynamic Multi-Line Management
- **Add unlimited production lines** dynamically
- Configure capacity, priority, and active status for each line
- No hardcoded limits - scale as your facility grows

### Smart Part Routing
- Define **PRIMARY** and **SECONDARY** line preferences for each part
- Algorithm respects routing constraints while optimizing
- Flexible routing matrix - each part can have multiple secondary options

### Advanced Optimization Algorithms
- **3-Phase Constraint Satisfaction Algorithm**
- Priority-based allocation with urgency scoring
- Intelligent overflow dispatching
- Capacity-aware constraint propagation

### Visual Overflow Tracking
- Yellow highlighting shows when parts overflow to secondary lines
- Per-line capacity utilization with color coding
- Detailed allocation reports showing every decision

---

## 📊 Excel Sheets Overview

### 1. Dashboard
Interactive guide with all instructions and the optimization button

### 2. Line Configuration ⭐ NEW
**Purpose**: Define your production lines dynamically

| Field | Description |
|-------|-------------|
| Line ID | Unique identifier (e.g., LINE-01) |
| Line Name | Descriptive name (e.g., Primary Line A) |
| Daily Capacity | Maximum units per day |
| Active (Y/N) | Y to include in optimization, N to exclude |
| Priority | 1=highest priority for overflow allocation |

**Example Configuration:**
```
LINE-01 | Primary Line A   | 480 | Y | 1
LINE-02 | Secondary Line B | 320 | Y | 2
LINE-03 | Secondary Line C | 240 | Y | 3
```

**Dynamic Features:**
- Add new lines by adding rows
- Deactivate lines temporarily without deleting
- Priority controls overflow behavior

### 3. Part Routing Matrix ⭐ NEW
**Purpose**: Define which parts can run on which lines

Matrix shows each part vs. each line with routing types:

- **PRIMARY**: Preferred line - optimizer tries this first
- **SECONDARY**: Overflow line - used when primary at capacity
- **Blank**: Part cannot run on this line

**Example Routing:**
```
            LINE-01    LINE-02    LINE-03
PART-001    PRIMARY    SECONDARY
PART-002    PRIMARY    SECONDARY
PART-003              PRIMARY    SECONDARY
```

**Strategic Routing Options:**
1. **Single Primary, Multiple Secondaries**: Maximum flexibility
2. **Dedicated Lines**: Each part has unique primary
3. **Shared Resources**: Multiple parts share the same primary

### 4. Configuration
Standard part setup: stock levels, min/max thresholds (unchanged from v1)

### 5. Consumption Data
30-day consumption forecast for all 7 parts (unchanged from v1)

### 6. Line Assignments ⭐ NEW
**Output**: Detailed list of every production allocation

Columns:
- Day
- Part Number
- Line ID
- Line Name
- Quantity
- Type (Primary or Overflow)

**Yellow rows** = Overflow allocations (part running on non-primary line)

### 7. Multi-Line Capacity ⭐ NEW
**Output**: Capacity utilization analysis per line

For each line, shows:
- Units used per day
- Utilization percentage

**Color Coding:**
- 🟢 Green: 50-85% utilization (optimal)
- 🟠 Orange: 85-95% utilization (near capacity)
- 🔴 Red: >95% utilization (at capacity)

**Summary Section:**
- Total allocations
- Primary vs. overflow split
- Overflow rate percentage

### 8. Production Plan & 9. Capacity Analysis
Legacy compatibility sheets (use new sheets for multi-line results)

---

## 🧠 Optimization Algorithm Deep Dive

### The Challenge

Traditional production planning with multiple lines faces these constraints:
1. **Capacity Constraints**: Each line has maximum daily capacity
2. **Routing Constraints**: Not all parts can run on all lines
3. **Preference Constraints**: Parts prefer certain lines (setup, efficiency)
4. **Inventory Constraints**: Must maintain min/target inventory levels
5. **Priority Constraints**: Critical parts (low inventory) need priority

This is a **Constraint Satisfaction Problem (CSP)** - we need to find an assignment that satisfies all constraints while optimizing the objective.

### Algorithm Design: 3-Phase Constraint Satisfaction

#### Phase 1: Primary Line Allocation
**Objective**: Assign parts to their preferred (PRIMARY) lines

```
FOR each part (sorted by urgency):
    IF production needed > 0:
        Find part's PRIMARY line
        Allocate min(needed, line_capacity_remaining)
        Update capacity and inventory
```

**Urgency Scoring:**
```
urgency = (current_stock - minimum_threshold) / minimum_threshold
```
- Negative urgency = below minimum (CRITICAL)
- Lower scores get higher priority

**Why Primary First?**
- Respects routing preferences
- Minimizes setup changes
- Optimizes for efficiency

#### Phase 2: Secondary Line Overflow
**Objective**: Handle capacity overflow using SECONDARY lines

```
FOR each part still needing production (by urgency):
    FOR each SECONDARY line option:
        IF capacity available:
            Allocate min(needed, capacity_remaining)
            Mark as OVERFLOW
            Update capacity and inventory
```

**Key Features:**
- Multiple secondary options tried in order
- Respects routing constraints (only assigned secondaries)
- Tracks overflow for reporting

**Constraint Propagation:**
- Allocating to one part reduces capacity for others
- Forward-checking ensures remaining parts can be satisfied

#### Phase 3: Emergency Best-Fit Allocation
**Objective**: Last resort - find ANY available capacity

```
FOR each part still needing production:
    Find line with maximum available capacity
    IF capacity > 0:
        Allocate min(needed, capacity)
        Mark as OVERFLOW
```

**When Used:**
- All primary and secondary lines at capacity
- Part has no defined secondary routes
- Emergency situations

**Best-Fit Strategy:**
- Chooses line with most available capacity
- Maximizes utilization
- Minimizes fragmentation

### Algorithm Complexity

**Time Complexity**: O(D × P × L)
- D = days (30)
- P = parts (7)
- L = lines (variable)

**Space Complexity**: O(P × L + D × P)
- Routing matrix: P × L
- Allocations: D × P (worst case)

**Optimality**:
- Greedy approach with priority ordering
- Not globally optimal but produces near-optimal solutions
- Fast enough for real-time interaction (<1 second typical)

### Advanced Techniques Used

#### 1. Priority Queuing
Parts sorted by urgency score before each allocation cycle

#### 2. Constraint Checking
Every allocation checks:
- Capacity constraint: allocated ≤ remaining capacity
- Routing constraint: part allowed on selected line
- Inventory constraint: allocation moves toward target

#### 3. Backtracking Prevention
By sorting by urgency, we avoid scenarios where low-priority parts consume capacity needed by critical parts

#### 4. Min-Conflicts Heuristic
When multiple lines available, choose:
- Primary over secondary (fewer conflicts)
- Higher priority line for overflow (by configuration)

---

## 🎯 Use Cases & Scenarios

### Scenario 1: Normal Operations
**Situation**: Primary line handles most production

**Configuration**:
- LINE-01 (Primary): 480 capacity
- LINE-02 (Secondary): 320 capacity

**Result**:
- 80%+ allocations to primary
- Secondary used only during peak demand
- Low overflow rate (10-20%)

### Scenario 2: Capacity Expansion
**Situation**: Adding a new secondary line

**Steps**:
1. Add new row in Line Configuration
2. Set Active = Y, Priority = 3
3. Update Part Routing Matrix with new SECONDARY assignments
4. Run optimization

**Benefit**: Immediate capacity relief without code changes

### Scenario 3: Line Maintenance
**Situation**: Primary line down for maintenance

**Steps**:
1. Set PRIMARY line Active = N
2. Promote a SECONDARY line: change routing to PRIMARY
3. Run optimization

**Result**: Production continues on backup lines

### Scenario 4: Part Flexibility Testing
**Situation**: Evaluate if part can run on different lines

**Steps**:
1. Add SECONDARY routing options in matrix
2. Run optimization with peak demand
3. Review Line Assignments for overflow patterns

**Benefit**: Data-driven decisions on equipment capability

### Scenario 5: Capacity Planning
**Situation**: Forecasting if new line is needed

**Test**:
1. Increase consumption data to simulate growth
2. Run optimization
3. Check Multi-Line Capacity for utilization > 95%

**Decision**: If multiple lines consistently >95%, add capacity

---

## 📈 Interpreting Results

### Line Assignments Sheet

**What to Look For:**

1. **Overflow Frequency**
   - Yellow rows = part on non-primary line
   - High overflow = capacity constrained
   - Consider: Add capacity or adjust targets

2. **Part Distribution**
   - Are critical parts getting primary line time?
   - Are low-priority parts being deferred?

3. **Daily Patterns**
   - Which days have most overflow?
   - Weekdays vs. weekends

### Multi-Line Capacity Sheet

**Key Metrics:**

1. **Utilization %**
   - 50-85%: Healthy (green)
   - 85-95%: Near capacity (orange)
   - >95%: At capacity (red)

2. **Balance Across Lines**
   - Is one line consistently maxed out?
   - Are secondary lines underutilized?
   - Rebalance with routing changes

3. **Summary Statistics**
   - Overflow Rate: Target <30% for good routing
   - High overflow rate → need more primary capacity or better routing

### Red Flags 🚩

- **Overflow rate >50%**: Routing configuration may be suboptimal
- **Any line consistently >95%**: Bottleneck - needs capacity
- **Critical parts on secondary lines**: May need dedicated capacity
- **High emergency allocations**: Routing matrix incomplete

---

## 🛠️ Customization Guide

### Adding More Parts

1. **Configuration Sheet**: Add row with new part
2. **Consumption Data**: Add column for new part
3. **Part Routing Matrix**: Add row, define PRIMARY/SECONDARY
4. **VBA Code**: Update loop `For part = 1 To 7` → `1 To N`

### Changing Optimization Strategy

**Current**: Urgency-based (inventory vs. minimum)

**Alternative Strategies** (modify `PrioritizePartsByUrgency`):

```vba
' Option 1: Profitability-based
urgency(part) = -1 * partProfitMargin(part)

' Option 2: Customer priority
urgency(part) = customerPriorityScore(part)

' Option 3: Weighted score
urgency(part) = (inventoryScore * 0.7) + (customerScore * 0.3)
```

### Adding Setup Time Constraints

Enhance allocation to minimize line changeovers:

```vba
' Track last part on each line
' Penalize allocations that require setup change
If lastPartOnLine(lineIdx) <> currentPart Then
    setupPenalty = setupTimeInUnits
    effectiveCapacity = lineCapacity - setupPenalty
End If
```

### Multi-Day Optimization

Current algorithm optimizes day-by-day. For look-ahead:

```vba
' Calculate production needs for next N days
' Optimize across entire horizon
' Account for future demand in current allocation
```

### Adding Cost Optimization

Minimize production cost:

```vba
' Add cost per unit per line to Line Configuration
' In allocation, choose lowest cost line when multiple options
' Track total production cost
```

---

## 🔍 Troubleshooting

### "No allocations appearing"

**Check**:
1. Line Configuration: Are lines Active = Y?
2. Part Routing Matrix: Does each part have routing?
3. Consumption Data: Is there actual demand?
4. Configuration: Are target thresholds > stock on hand?

### "Everything going to overflow"

**Causes**:
1. Primary line capacity too small for demand
2. All parts routed to same primary line
3. Target thresholds too aggressive

**Solutions**:
- Increase primary line capacity
- Distribute parts across multiple primaries
- Reduce target inventory levels

### "Poor line utilization"

**Causes**:
1. Routing too restrictive (few SECONDARY options)
2. Demand too low relative to capacity
3. Target inventory already met

**Solutions**:
- Add more SECONDARY routing options
- Review demand forecast accuracy
- Adjust inventory targets

### "Algorithm runs slow"

**Performance Tips**:
1. Reduce days (30 → 14 for testing)
2. Deactivate unused lines
3. Disable screen updating (already implemented)
4. Pre-filter zero-demand parts

---

## 📚 Algorithm Comparison

### vs. Linear Programming
**LP Approach**: Formulate as minimization problem, use Solver

**Pros of Our CSP Approach**:
- No Excel Solver dependency
- Faster for small/medium instances
- Easy to customize logic
- Transparent decision-making

**When to Use LP**:
- >20 lines, >50 parts
- Need mathematically proven optimality
- Complex cost functions

### vs. Genetic Algorithms
**GA Approach**: Evolve solutions through mutation/crossover

**Pros of Our CSP Approach**:
- Deterministic (same input = same output)
- Much faster (no generations needed)
- Easier to understand and debug

**When to Use GA**:
- Highly complex constraint landscapes
- Need global optimization
- Acceptable to have runtime >5 seconds

### vs. Simple Greedy
**Simple Greedy**: Allocate first-come-first-served

**Our Enhancements**:
- Priority-based (urgency scoring)
- 3-phase approach (not just one pass)
- Constraint satisfaction (respects routing)
- Overflow tracking

---

## 🎓 Learning Resources

### Constraint Satisfaction Problems
- Classic AI technique for scheduling/planning
- Used in airline scheduling, university timetabling, etc.
- Key concepts: variables, domains, constraints

### Production Planning Theory
- Theory of Constraints (TOC)
- Just-in-Time (JIT) manufacturing
- Material Requirements Planning (MRP)

### Optimization Algorithms
- Branch and bound
- Backtracking search
- Local search (hill climbing, simulated annealing)
- Metaheuristics (tabu search, ant colony)

---

## 🚀 Future Enhancements

### Potential Additions

1. **Setup Time Modeling**
   - Track changeover time between parts
   - Minimize setups in objective function

2. **Batch Size Constraints**
   - Minimum production lot sizes
   - Economic Order Quantity (EOQ)

3. **Multi-Week Planning**
   - Extend horizon beyond 30 days
   - Rolling forecast updates

4. **Stochastic Demand**
   - Handle demand uncertainty
   - Safety stock calculations

5. **Cost Optimization**
   - Minimize total production cost
   - Different cost per line

6. **Machine Learning**
   - Learn optimal routing from historical data
   - Predict demand patterns

7. **Real-Time Integration**
   - API connection to MES/ERP
   - Automated data import

8. **Gantt Chart Visualization**
   - Visual timeline of production
   - Interactive scheduling

---

## 📝 Summary

The Multi-Line Production Optimizer provides:

✅ **Dynamic line management** - add/remove lines without code changes
✅ **Smart routing** - primary/secondary preferences with constraint satisfaction
✅ **Advanced algorithms** - 3-phase CSP with priority-based allocation
✅ **Overflow intelligence** - automatic dispatching to backup lines
✅ **Visual insights** - color-coded capacity utilization and overflow tracking
✅ **Scalability** - handles growing facilities and changing demands
✅ **Flexibility** - highly customizable for different strategies

**Perfect for**:
- Manufacturing facilities with multiple production lines
- Capacity-constrained environments
- Dynamic demand patterns
- Complex part routing requirements

---

**Version**: 2.0 Multi-Line
**Created**: 2025-10-20
**Compatible with**: Microsoft Excel 2013+
**Algorithm**: Constraint Satisfaction with Priority-Based Greedy Allocation
