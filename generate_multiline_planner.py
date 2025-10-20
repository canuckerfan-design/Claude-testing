#!/usr/bin/env python3
"""
Multi-Line Production Planning Optimizer - Excel File Generator
Generates a VBA-enabled Excel workbook with advanced multi-line optimization
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from datetime import datetime, timedelta
import random

def create_multiline_production_planner():
    """Create the multi-line production planning Excel workbook"""

    wb = Workbook()

    # Remove default sheet
    if 'Sheet' in wb.sheetnames:
        wb.remove(wb['Sheet'])

    # Create worksheets in order
    create_multiline_dashboard(wb)
    create_line_configuration_sheet(wb)
    create_part_routing_matrix_sheet(wb)
    create_configuration_sheet(wb)
    create_consumption_sheet(wb)
    create_line_assignments_sheet(wb)
    create_multiline_capacity_sheet(wb)
    create_production_plan_sheet(wb)
    create_capacity_analysis_sheet(wb)

    # Save as .xlsx (will need to be saved as .xlsm manually after adding VBA)
    filename = 'MultiLine_Production_Planner.xlsx'
    wb.save(filename)
    print(f"Excel file '{filename}' created successfully!")
    print("\nNext steps:")
    print("1. Open the file in Excel")
    print("2. Press Alt+F11 to open VBA Editor")
    print("3. Insert > Module")
    print("4. Copy and paste the contents of 'MultiLineOptimizer.bas' into the module")
    print("5. Save as .xlsm (Excel Macro-Enabled Workbook)")
    print("6. Add a button on the Dashboard sheet linked to 'OptimizeMultiLineProduction' macro")
    print("\nNew Features:")
    print("- Dynamic multi-line configuration")
    print("- Primary/Secondary routing for parts")
    print("- Constraint satisfaction optimization")
    print("- Overflow detection and smart dispatching")

    return filename

def create_multiline_dashboard(wb):
    """Create enhanced dashboard with multi-line instructions"""
    ws = wb.create_sheet("Dashboard", 0)

    # Title
    ws.merge_cells('A1:G1')
    title_cell = ws.cell(row=1, column=1, value="Multi-Line Production Planning Optimizer")
    title_cell.font = Font(bold=True, size=22, color="FFFFFF")
    title_cell.fill = PatternFill(start_color="2E75B5", end_color="2E75B5", fill_type="solid")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 45

    # Instructions
    ws.merge_cells('A3:G3')
    ws.cell(row=3, column=1, value="Quick Start Guide:").font = Font(bold=True, size=14, color="2E75B5")

    instructions = [
        "",
        "STEP 1: Configure Production Lines",
        "  → Go to 'Line Configuration' sheet",
        "  → Define your production lines (Primary, Secondary, etc.)",
        "  → Set capacity for each line",
        "  → Mark lines as Active (Y/N)",
        "  → Set priority (1=highest, used for overflow allocation)",
        "",
        "STEP 2: Define Part Routing",
        "  → Go to 'Part Routing Matrix' sheet",
        "  → For each part, specify which lines it can run on",
        "  → Use: PRIMARY (preferred line), SECONDARY (overflow line)",
        "  → Parts will be routed to PRIMARY first, then SECONDARY if capacity exceeded",
        "",
        "STEP 3: Configure Parts & Inventory",
        "  → Go to 'Configuration' sheet",
        "  → Set Stock on Hand, Min/Target thresholds",
        "",
        "STEP 4: Enter Consumption Forecast",
        "  → Go to 'Consumption Data' sheet",
        "  → Enter 30 days of expected consumption per part",
        "",
        "STEP 5: Run Optimization",
        "  → Click 'Optimize Multi-Line Production' button below",
        "  → Algorithm uses constraint satisfaction to optimize line assignments",
        "",
        "STEP 6: Review Results",
        "  → 'Line Assignments': See which parts run on which lines each day",
        "  → 'Multi-Line Capacity': Capacity utilization per line",
        "  → Yellow highlighted = Overflow allocation (part on non-primary line)",
        "",
        "Advanced Features:",
        "• Constraint Satisfaction Algorithm: Intelligently assigns parts to lines",
        "• 3-Phase Allocation: Primary → Secondary → Best-fit emergency",
        "• Priority-based: Parts near minimum threshold get first priority",
        "• Overflow Detection: Identifies when parts can't run on primary line",
        "• Dynamic Line Management: Add/remove lines as needed",
    ]

    for i, instruction in enumerate(instructions, 4):
        ws.merge_cells(f'A{i}:G{i}')
        cell = ws.cell(row=i, column=1, value=instruction)

        if instruction.startswith("STEP"):
            cell.font = Font(bold=True, size=11, color="2E75B5")
        elif instruction.startswith("Advanced Features:"):
            cell.font = Font(bold=True, size=11, color="C55A11")
        elif instruction.startswith("  →"):
            cell.font = Font(size=10, italic=True)
        elif instruction.startswith("•"):
            cell.font = Font(size=10)
        else:
            cell.font = Font(size=11)

    # Button placeholder
    button_row = len(instructions) + 6
    button_cell = ws.cell(row=button_row, column=3, value="[Add Button Here]\nOptimize Multi-Line Production")
    button_cell.font = Font(bold=True, size=13, color="FFFFFF")
    button_cell.fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
    button_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(f'C{button_row}:E{button_row+1}')
    ws.row_dimensions[button_row].height = 35
    ws.row_dimensions[button_row+1].height = 35

    # Column width
    ws.column_dimensions['A'].width = 110

def create_line_configuration_sheet(wb):
    """Create dynamic line configuration sheet"""
    ws = wb.create_sheet("Line Configuration")

    # Title
    ws.merge_cells('A1:E1')
    title_cell = ws.cell(row=1, column=1, value="Production Line Configuration")
    title_cell.font = Font(bold=True, size=14, color="FFFFFF")
    title_cell.fill = PatternFill(start_color="2E75B5", end_color="2E75B5", fill_type="solid")
    title_cell.alignment = Alignment(horizontal="center")

    # Headers
    headers = ["Line ID", "Line Name", "Daily Capacity", "Active (Y/N)", "Priority"]
    header_descriptions = [
        "Unique identifier",
        "Descriptive name",
        "Max units per day",
        "Y to enable",
        "1=highest (for overflow)"
    ]

    for col, (header, desc) in enumerate(zip(headers, header_descriptions), 1):
        cell = ws.cell(row=2, column=col, value=header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        cell.alignment = Alignment(horizontal="center", wrap_text=True)

        # Add description in row 3
        desc_cell = ws.cell(row=3, column=col, value=desc)
        desc_cell.font = Font(size=9, italic=True)
        desc_cell.alignment = Alignment(horizontal="center")
        desc_cell.fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

    # Sample data - 3 lines (Primary + 2 Secondary)
    sample_lines = [
        ["LINE-01", "Primary Line A", 480, "Y", 1],
        ["LINE-02", "Secondary Line B", 320, "Y", 2],
        ["LINE-03", "Secondary Line C", 240, "Y", 3],
        ["LINE-04", "Backup Line D", 200, "N", 4],  # Inactive example
    ]

    for row, data in enumerate(sample_lines, 4):
        for col, value in enumerate(data, 1):
            cell = ws.cell(row=row, column=col, value=value)
            if col == 3:  # Capacity
                cell.number_format = '#,##0'
            if col == 4:  # Active Y/N
                cell.alignment = Alignment(horizontal="center")

    # Add instruction section
    ws.cell(row=10, column=1, value="Instructions:").font = Font(bold=True, size=11)
    instructions = [
        "• Add new lines by adding rows below",
        "• Line ID must be unique",
        "• Set Active = 'Y' to include in optimization, 'N' to exclude",
        "• Priority: Lower numbers = higher priority for overflow allocation",
        "• Total system capacity = sum of all active line capacities"
    ]
    for i, inst in enumerate(instructions, 11):
        ws.cell(row=i, column=1, value=inst).font = Font(size=10, italic=True)

    # Column widths
    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 25
    ws.column_dimensions['C'].width = 18
    ws.column_dimensions['D'].width = 15
    ws.column_dimensions['E'].width = 15

    # Borders
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    for row in range(2, 8):
        for col in range(1, 6):
            ws.cell(row=row, column=col).border = thin_border

def create_part_routing_matrix_sheet(wb):
    """Create part routing matrix with primary/secondary assignments"""
    ws = wb.create_sheet("Part Routing Matrix")

    # Title
    ws.merge_cells('A1:E1')
    title_cell = ws.cell(row=1, column=1, value="Part Routing Matrix - Define Primary & Secondary Lines")
    title_cell.font = Font(bold=True, size=14, color="FFFFFF")
    title_cell.fill = PatternFill(start_color="C55A11", end_color="C55A11", fill_type="solid")
    title_cell.alignment = Alignment(horizontal="center")

    # Column headers (Line IDs)
    ws.cell(row=2, column=1, value="Part Number").font = Font(bold=True)
    ws.cell(row=2, column=1).fill = PatternFill(start_color="F4B084", end_color="F4B084", fill_type="solid")
    ws.cell(row=2, column=1).alignment = Alignment(horizontal="center")

    line_ids = ["LINE-01", "LINE-02", "LINE-03"]
    line_names = ["Primary Line A", "Secondary Line B", "Secondary Line C"]

    for col, (line_id, line_name) in enumerate(zip(line_ids, line_names), 2):
        ws.cell(row=2, column=col, value=line_id).font = Font(bold=True)
        ws.cell(row=2, column=col).fill = PatternFill(start_color="F4B084", end_color="F4B084", fill_type="solid")
        ws.cell(row=2, column=col).alignment = Alignment(horizontal="center")

        # Add line name in row 3
        ws.cell(row=3, column=col, value=line_name).font = Font(size=9, italic=True)
        ws.cell(row=3, column=col).fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
        ws.cell(row=3, column=col).alignment = Alignment(horizontal="center", wrap_text=True)

    # Part numbers (rows)
    part_numbers = ["PART-001", "PART-002", "PART-003", "PART-004", "PART-005", "PART-006", "PART-007"]

    # Sample routing configuration
    # Routing strategy:
    # - Parts 1-4: Primary on LINE-01, Secondary on LINE-02
    # - Parts 5-7: Primary on LINE-01, Secondary on LINE-03
    routing_config = [
        ["PRIMARY", "SECONDARY", ""],           # PART-001
        ["PRIMARY", "SECONDARY", ""],           # PART-002
        ["PRIMARY", "SECONDARY", ""],           # PART-003
        ["PRIMARY", "", "SECONDARY"],           # PART-004
        ["PRIMARY", "", "SECONDARY"],           # PART-005
        ["", "PRIMARY", "SECONDARY"],           # PART-006 (primary on LINE-02)
        ["", "PRIMARY", "SECONDARY"],           # PART-007 (primary on LINE-02)
    ]

    for row, (part, routing) in enumerate(zip(part_numbers, routing_config), 4):
        ws.cell(row=row, column=1, value=part).font = Font(bold=True)
        ws.cell(row=row, column=1).fill = PatternFill(start_color="F4B084", end_color="F4B084", fill_type="solid")

        for col, route_type in enumerate(routing, 2):
            cell = ws.cell(row=row, column=col, value=route_type)
            cell.alignment = Alignment(horizontal="center")

            # Color code
            if route_type == "PRIMARY":
                cell.fill = PatternFill(start_color="A9D08E", end_color="A9D08E", fill_type="solid")
                cell.font = Font(bold=True, color="375623")
            elif route_type == "SECONDARY":
                cell.fill = PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid")
                cell.font = Font(color="7F6000")

    # Instructions
    ws.cell(row=13, column=1, value="Instructions:").font = Font(bold=True, size=11)
    instructions = [
        "• Enter 'PRIMARY' for the preferred production line",
        "• Enter 'SECONDARY' for overflow/backup lines",
        "• Leave blank if part cannot run on that line",
        "• Each part should have at least one PRIMARY line",
        "• Multiple SECONDARY lines allowed for flexibility",
        "• Optimizer will try PRIMARY first, then SECONDARY if capacity exceeded"
    ]
    for i, inst in enumerate(instructions, 14):
        ws.merge_cells(f'A{i}:D{i}')
        ws.cell(row=i, column=1, value=inst).font = Font(size=10, italic=True)

    # Legend
    ws.cell(row=22, column=1, value="Legend:").font = Font(bold=True, size=11)
    ws.cell(row=23, column=1, value="PRIMARY").fill = PatternFill(start_color="A9D08E", end_color="A9D08E", fill_type="solid")
    ws.cell(row=23, column=1).font = Font(bold=True)
    ws.cell(row=23, column=2, value="= Preferred line (optimizer tries this first)")

    ws.cell(row=24, column=1, value="SECONDARY").fill = PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid")
    ws.cell(row=24, column=1).font = Font(bold=True)
    ws.cell(row=24, column=2, value="= Overflow line (used when primary at capacity)")

    # Column widths
    ws.column_dimensions['A'].width = 15
    for col in range(2, 5):
        ws.column_dimensions[get_column_letter(col)].width = 18

def create_configuration_sheet(wb):
    """Create the configuration sheet with part numbers and thresholds"""
    ws = wb.create_sheet("Configuration")

    # Headers
    headers = ["Part Number", "Description", "Stock on Hand", "Minimum Threshold", "Target Threshold"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")

    # Sample data for 7 parts
    sample_data = [
        ["PART-001", "Widget A", 500, 200, 800],
        ["PART-002", "Widget B", 300, 150, 600],
        ["PART-003", "Widget C", 400, 180, 700],
        ["PART-004", "Widget D", 250, 100, 500],
        ["PART-005", "Widget E", 350, 160, 650],
        ["PART-006", "Widget F", 450, 200, 750],
        ["PART-007", "Widget G", 280, 120, 550],
    ]

    for row, data in enumerate(sample_data, 2):
        for col, value in enumerate(data, 1):
            cell = ws.cell(row=row, column=col, value=value)
            if col >= 3:  # Numeric columns
                cell.number_format = '#,##0'

    # Column widths
    ws.column_dimensions['A'].width = 15
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 18
    ws.column_dimensions['D'].width = 20
    ws.column_dimensions['E'].width = 18

def create_consumption_sheet(wb):
    """Create the consumption data sheet"""
    ws = wb.create_sheet("Consumption Data")

    # Headers
    ws.cell(row=1, column=1, value="Day").font = Font(bold=True)
    ws.cell(row=1, column=1).fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    ws.cell(row=1, column=1).font = Font(bold=True, color="FFFFFF")
    ws.cell(row=1, column=1).alignment = Alignment(horizontal="center")

    # Part number headers
    part_numbers = ["PART-001", "PART-002", "PART-003", "PART-004", "PART-005", "PART-006", "PART-007"]
    for col, part in enumerate(part_numbers, 2):
        cell = ws.cell(row=1, column=col, value=part)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")

    # Sample consumption data (30 days)
    random.seed(42)
    start_date = datetime.now()

    for day in range(1, 31):
        current_date = start_date + timedelta(days=day-1)
        ws.cell(row=day+1, column=1, value=day)

        is_weekend = current_date.weekday() >= 5

        for col in range(2, 9):
            if is_weekend:
                consumption = 0
            else:
                consumption = random.randint(20, 80)

            cell = ws.cell(row=day+1, column=col, value=consumption)
            cell.number_format = '#,##0'

            if is_weekend:
                cell.fill = PatternFill(start_color="E0E0E0", end_color="E0E0E0", fill_type="solid")

    # Column widths
    ws.column_dimensions['A'].width = 8
    for col in range(2, 9):
        ws.column_dimensions[get_column_letter(col)].width = 12

def create_line_assignments_sheet(wb):
    """Create the line assignments output sheet"""
    ws = wb.create_sheet("Line Assignments")

    # Headers
    headers = ["Day", "Part Number", "Line ID", "Line Name", "Quantity", "Type"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")

    # Column widths
    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['B'].width = 15
    ws.column_dimensions['C'].width = 12
    ws.column_dimensions['D'].width = 25
    ws.column_dimensions['E'].width = 12
    ws.column_dimensions['F'].width = 15

    # Add note
    ws.cell(row=3, column=1, value="Note: Yellow rows indicate overflow allocations (part assigned to non-primary line)")
    ws.cell(row=3, column=1).font = Font(italic=True, size=10)

def create_multiline_capacity_sheet(wb):
    """Create the multi-line capacity analysis sheet"""
    ws = wb.create_sheet("Multi-Line Capacity")

    # Headers
    ws.cell(row=1, column=1, value="Day").font = Font(bold=True)
    ws.cell(row=1, column=1).fill = PatternFill(start_color="2E75B5", end_color="2E75B5", fill_type="solid")
    ws.cell(row=1, column=1).font = Font(bold=True, color="FFFFFF")
    ws.cell(row=1, column=1).alignment = Alignment(horizontal="center")

    # Will be populated by VBA based on active lines
    # Column widths
    ws.column_dimensions['A'].width = 8

def create_production_plan_sheet(wb):
    """Create the production plan output sheet (legacy compatibility)"""
    ws = wb.create_sheet("Production Plan")

    ws.cell(row=1, column=1, value="This sheet is for compatibility with single-line optimizer")
    ws.cell(row=2, column=1, value="For multi-line results, see 'Line Assignments' and 'Multi-Line Capacity' sheets")

def create_capacity_analysis_sheet(wb):
    """Create the capacity analysis sheet (legacy compatibility)"""
    ws = wb.create_sheet("Capacity Analysis")

    ws.cell(row=1, column=1, value="This sheet is for compatibility with single-line optimizer")
    ws.cell(row=2, column=1, value="For multi-line results, see 'Multi-Line Capacity' sheet")

if __name__ == "__main__":
    print("Creating Multi-Line Production Planning Optimizer Excel Workbook...")
    print("=" * 70)
    create_multiline_production_planner()
