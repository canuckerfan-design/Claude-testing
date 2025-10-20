#!/usr/bin/env python3
"""
Production Planning Optimizer - Excel File Generator
Generates a VBA-enabled Excel workbook for optimizing production schedules
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from datetime import datetime, timedelta

def create_production_planner():
    """Create the production planning Excel workbook"""

    wb = Workbook()

    # Remove default sheet
    if 'Sheet' in wb.sheetnames:
        wb.remove(wb['Sheet'])

    # Create worksheets
    create_configuration_sheet(wb)
    create_consumption_sheet(wb)
    create_production_plan_sheet(wb)
    create_capacity_analysis_sheet(wb)
    create_dashboard_sheet(wb)

    # Save as .xlsx (will need to be saved as .xlsm manually after adding VBA)
    filename = 'Production_Planner.xlsx'
    wb.save(filename)
    print(f"Excel file '{filename}' created successfully!")
    print("\nNext steps:")
    print("1. Open the file in Excel")
    print("2. Press Alt+F11 to open VBA Editor")
    print("3. Insert > Module")
    print("4. Copy and paste the contents of 'ProductionOptimizer.bas' into the module")
    print("5. Save as .xlsm (Excel Macro-Enabled Workbook)")
    print("6. Add a button on the Dashboard sheet linked to 'OptimizeProductionPlan' macro")

    return filename

def create_configuration_sheet(wb):
    """Create the configuration sheet with part numbers and thresholds"""
    ws = wb.create_sheet("Configuration", 0)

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

    # Add production capacity info
    ws.cell(row=10, column=1, value="Daily Production Capacity:").font = Font(bold=True)
    ws.cell(row=10, column=2, value=480)
    ws.cell(row=10, column=2).number_format = '#,##0'

    # Column widths
    ws.column_dimensions['A'].width = 15
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 18
    ws.column_dimensions['D'].width = 20
    ws.column_dimensions['E'].width = 18

    # Add borders
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    for row in ws['A1:E8']:
        for cell in row:
            cell.border = thin_border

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
    import random
    random.seed(42)  # For reproducible sample data

    start_date = datetime.now()
    for day in range(1, 31):
        current_date = start_date + timedelta(days=day-1)
        ws.cell(row=day+1, column=1, value=day)

        # Check if weekend (reduce consumption to 0)
        is_weekend = current_date.weekday() >= 5

        for col in range(2, 9):
            if is_weekend:
                consumption = 0
            else:
                # Random consumption between 20-80 units per day per part
                consumption = random.randint(20, 80)

            cell = ws.cell(row=day+1, column=col, value=consumption)
            cell.number_format = '#,##0'

            # Highlight weekends
            if is_weekend:
                cell.fill = PatternFill(start_color="E0E0E0", end_color="E0E0E0", fill_type="solid")

    # Column widths
    ws.column_dimensions['A'].width = 8
    for col in range(2, 9):
        ws.column_dimensions[get_column_letter(col)].width = 12

def create_production_plan_sheet(wb):
    """Create the production plan output sheet"""
    ws = wb.create_sheet("Production Plan")

    # Headers - Projected Inventory
    ws.cell(row=1, column=1, value="Day").font = Font(bold=True)
    ws.merge_cells('B1:H1')
    ws.cell(row=1, column=2, value="Projected Inventory Levels").font = Font(bold=True, size=12)
    ws.cell(row=1, column=2).alignment = Alignment(horizontal="center")
    ws.cell(row=1, column=2).fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    ws.cell(row=1, column=2).font = Font(bold=True, color="FFFFFF", size=12)

    # Part headers for inventory
    part_numbers = ["PART-001", "PART-002", "PART-003", "PART-004", "PART-005", "PART-006", "PART-007"]
    for col, part in enumerate(part_numbers, 2):
        cell = ws.cell(row=2, column=col, value=part)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="B4C7E7", end_color="B4C7E7", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")

    # Headers - Production Needed (before capacity constraint)
    ws.merge_cells('I1:O1')
    ws.cell(row=1, column=9, value="Production Needed (Unconstrained)").font = Font(bold=True, size=12)
    ws.cell(row=1, column=9).alignment = Alignment(horizontal="center")
    ws.cell(row=1, column=9).fill = PatternFill(start_color="ED7D31", end_color="ED7D31", fill_type="solid")
    ws.cell(row=1, column=9).font = Font(bold=True, color="FFFFFF", size=12)

    for col, part in enumerate(part_numbers, 9):
        cell = ws.cell(row=2, column=col, value=part)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="F4B183", end_color="F4B183", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")

    # Headers - Allocated Production
    ws.merge_cells('P1:V1')
    ws.cell(row=1, column=16, value="Allocated Production (After Capacity)").font = Font(bold=True, size=12)
    ws.cell(row=1, column=16).alignment = Alignment(horizontal="center")
    ws.cell(row=1, column=16).fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
    ws.cell(row=1, column=16).font = Font(bold=True, color="FFFFFF", size=12)

    for col, part in enumerate(part_numbers, 16):
        cell = ws.cell(row=2, column=col, value=part)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="C5E0B4", end_color="C5E0B4", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")

    # Day numbers
    for day in range(1, 31):
        ws.cell(row=day+2, column=1, value=day)

    # Column widths
    ws.column_dimensions['A'].width = 8
    for col in range(2, 23):
        ws.column_dimensions[get_column_letter(col)].width = 11

def create_capacity_analysis_sheet(wb):
    """Create the capacity analysis sheet"""
    ws = wb.create_sheet("Capacity Analysis")

    # Headers
    headers = ["Day", "Total Needed", "Total Allocated", "Daily Capacity", "Remaining Capacity", "Overload Amount", "Utilization %"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        cell.alignment = Alignment(horizontal="center", wrap_text=True)

    # Day numbers
    for day in range(1, 31):
        ws.cell(row=day+1, column=1, value=day)

    # Column widths
    column_widths = [8, 15, 18, 16, 20, 18, 15]
    for col, width in enumerate(column_widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = width

    # Add summary section headers
    ws.cell(row=33, column=1, value="Summary:").font = Font(bold=True, size=14)

def create_dashboard_sheet(wb):
    """Create a dashboard/instructions sheet"""
    ws = wb.create_sheet("Dashboard", 0)

    # Title
    ws.merge_cells('A1:F1')
    title_cell = ws.cell(row=1, column=1, value="Production Planning Optimizer")
    title_cell.font = Font(bold=True, size=20, color="FFFFFF")
    title_cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 40

    # Instructions
    ws.merge_cells('A3:F3')
    ws.cell(row=3, column=1, value="Instructions:").font = Font(bold=True, size=14)

    instructions = [
        "",
        "1. Configure your part numbers and thresholds in the 'Configuration' sheet",
        "   - Set Stock on Hand, Minimum Threshold, and Target Threshold for each part",
        "   - Adjust Daily Production Capacity if needed (default: 480 units/day)",
        "",
        "2. Enter consumption data in the 'Consumption Data' sheet",
        "   - 30 days of daily consumption for each of the 7 part numbers",
        "   - Weekends typically show 0 consumption",
        "",
        "3. Click the 'Optimize Production Plan' button below to run the optimization",
        "",
        "4. Review results in:",
        "   - 'Production Plan' sheet: Shows projected inventory and production schedule",
        "   - 'Capacity Analysis' sheet: Shows capacity utilization and overload warnings",
        "",
        "Features:",
        "• Optimizes production to maintain inventory between Min and Target levels",
        "• Respects daily capacity constraint of 480 units shared across all parts",
        "• Prioritizes parts closest to minimum threshold",
        "• Identifies capacity overload situations",
        "• Highlights days where demand exceeds capacity",
        "",
        "Note: Add the 'Optimize Production Plan' button by:",
        "  Developer tab > Insert > Button > Link to 'OptimizeProductionPlan' macro"
    ]

    for i, instruction in enumerate(instructions, 4):
        ws.merge_cells(f'A{i}:F{i}')
        cell = ws.cell(row=i, column=1, value=instruction)
        if instruction.startswith("Features:") or instruction.startswith("Note:"):
            cell.font = Font(bold=True, size=11)
        else:
            cell.font = Font(size=11)

    # Column width
    ws.column_dimensions['A'].width = 100

    # Add a placeholder for the button (move to row 30 to avoid conflicts)
    button_cell = ws.cell(row=30, column=3, value="[Add Button Here]\nOptimize Production Plan")
    button_cell.font = Font(bold=True, size=12)
    button_cell.fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
    button_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells('C30:D31')
    ws.row_dimensions[30].height = 30
    ws.row_dimensions[31].height = 30

if __name__ == "__main__":
    print("Creating Production Planning Optimizer Excel Workbook...")
    print("=" * 60)
    create_production_planner()
