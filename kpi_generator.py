"""
KPI Report Generator
Author: Shivani Mishal
Purpose: Replaces a manual weekly KPI reporting process.
         Input: structured CSV of metrics, actuals, and targets
         Output: formatted two-sheet Excel workbook with RAG colouring
Business context: Finance operations teams spend 2+ hours weekly
building this report manually. This script produces it in seconds.
"""

import pandas as pd
import argparse
from openpyxl import Workbook                       # Create Excel workbooks
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter        # Converts col number to letter (1 → A)
from datetime import datetime
 
# ── COLOUR DEFINITIONS ────────────────────────────────────────
# PatternFill: sets the background colour of a cell in Excel
# fgColor: the hex colour code (6 digits, no #)
RED   = PatternFill('solid', fgColor='FFD7D7')   # Light red — breach
AMBER = PatternFill('solid', fgColor='FFF3CD')   # Light amber — at risk
GREEN = PatternFill('solid', fgColor='D4EDDA')   # Light green — on track
NAVY  = PatternFill('solid', fgColor='1A3C6E')   # Navy — header background
 
# Font definitions for different cell types
HDR_FONT = Font(color='FFFFFF', bold=True, name='Calibri', size=11)  # White bold for headers
BOLD     = Font(bold=True, name='Calibri', size=11)
NORMAL   = Font(name='Calibri', size=11)
CENTRE   = Alignment(horizontal='center', vertical='center')
# Border: thin lines on all 4 sides of each cell
THIN = Border(left=Side(style='thin'), right=Side(style='thin'),
              top=Side(style='thin'),  bottom=Side(style='thin'))
 
# ── RAG LOGIC ─────────────────────────────────────────────────
# Determines the colour for a given metric row based on its actual vs target
# direction controls whether higher or lower is better
def colour_for(row):
    if pd.isna(row['actual']):
        return None    # No colour if no data
    # pct: how close actual is to target (1.0 = exactly on target)
    pct = row['actual'] / row['target'] if row['target'] != 0 else 0
    if row['direction'] == 'higher_is_better':
        # e.g. SLO compliance %: higher is better
        # >= 95% of target = Green, 85-94% = Amber, <85% = Red
        if pct >= 0.95: return GREEN
        if pct >= 0.85: return AMBER
        return RED
    else:
        # e.g. days to approve: lower is better
        # <= 105% of target = Green, 106-115% = Amber, >115% = Red
        if pct <= 1.05: return GREEN
        if pct <= 1.15: return AMBER
        return RED
 
# ── REPORT GENERATOR ──────────────────────────────────────────
def generate_report(input_path, output_path):
    # Load and validate input
    df = pd.read_csv(input_path)
    required_cols = ['metric_name','region','actual','target','prior_period','direction']
    for col in required_cols:
        if col not in df.columns:
            raise ValueError(f'Missing required column: {col}')
 
    # Compute derived columns before writing to Excel
    # WoW change: how much did actual change vs prior period, as a %
    df['wow_change_pct'] = ((df['actual'] - df['prior_period'])
                            / df['prior_period'].abs() * 100).round(1)
    # vs target: how much above/below target is actual, as a %
    df['vs_target_pct'] = ((df['actual'] - df['target'])
                           / df['target'].abs() * 100).round(1)
 
    wb = Workbook()    # Create a new blank Excel workbook
 
    # ── SHEET 1: KPI SUMMARY ──────────────────────────────────
    ws = wb.active          # 'active' = first sheet by default
    ws.title = 'KPI Summary'
    # Set column widths for readability
    for col_letter, width in zip(['A','B','C','D','E','F','G'],
                                 [32, 14, 12, 12, 14, 16, 16]):
        ws.column_dimensions[col_letter].width = width
 
    # Title row: merged across all 7 columns
    ws.merge_cells('A1:G1')    # merge_cells: combines cells into one
    title = ws['A1']
    title.value = f'Weekly KPI Report  —  {datetime.today().strftime("%d %b %Y")}'
    title.font  = Font(bold=True, size=14, name='Calibri', color='1A3C6E')
    title.alignment = CENTRE
    ws.row_dimensions[1].height = 30
 
    # Header row: navy background, white bold text
    headers = ['Metric','Region','Actual','Target','Prior Period','WoW Change %','vs Target %']
    for col, h in enumerate(headers, 1):    # enumerate starts column count at 1
        cell = ws.cell(row=2, column=col, value=h)
        cell.fill      = NAVY
        cell.font      = HDR_FONT
        cell.alignment = CENTRE
        cell.border    = THIN
 
    # Data rows: one row per metric, with RAG colouring on numeric columns
    for i, row in df.iterrows():
        r    = i + 3    # Data starts at row 3 (row 1 = title, row 2 = headers)
        fill = colour_for(row)    # Get RAG colour for this metric
        values = [row['metric_name'], row['region'], row['actual'],
                  row['target'], row['prior_period'],
                  row['wow_change_pct'], row['vs_target_pct']]
        for col, val in enumerate(values, 1):
            cell = ws.cell(row=r, column=col, value=val)
            cell.font   = NORMAL
            cell.border = THIN
            # Left-align the metric name, centre everything else
            cell.alignment = CENTRE if col > 1 else Alignment(horizontal='left')
            # Apply RAG colour only to numeric columns (cols 3–7), not text cols
            if fill and col >= 3:
                cell.fill = fill
 
    # ── SHEET 2: BY REGION BREAKDOWN ──────────────────────────
    ws2 = wb.create_sheet('By Region')    # create_sheet: adds a second tab
    headers2 = ['Metric', 'Region', 'Actual', 'Target', 'Status']
    for col, h in enumerate(headers2, 1):
        cell = ws2.cell(row=1, column=col, value=h)
        cell.fill = NAVY
        cell.font = HDR_FONT
    for i, row in df.iterrows():
        fill   = colour_for(row)
        # Map fill colour to a plain-text status label
        status = 'ON TRACK' if fill == GREEN else ('AT RISK' if fill == AMBER else 'BREACH')
        ws2.cell(i+2, 1, row['metric_name'])
        ws2.cell(i+2, 2, row['region'])
        ws2.cell(i+2, 3, row['actual'])
        ws2.cell(i+2, 4, row['target'])
        ws2.cell(i+2, 5, status)
 
    # Save the workbook to the output path
    wb.save(output_path)
    print(f'Report saved to: {output_path}')
    # Print a summary of which metrics are in breach
    breach = [row for _, row in df.iterrows() if colour_for(row) == RED]
    print(f'Metrics requiring attention: {len(breach)}')
    for row in breach:
        print(f'  {row["metric_name"]} ({row["region"]}): {row["actual"]} vs target {row["target"]}')
 
# ── ENTRY POINT ───────────────────────────────────────────────
if __name__ == '__main__':
    parser = argparse.ArgumentParser(description='KPI Report Generator')
    parser.add_argument('--input',  default='kpi_data.csv',   help='Input CSV path')
    parser.add_argument('--output', default='KPI_Report.xlsx', help='Output Excel path')
    args = parser.parse_args()
    generate_report(args.input, args.output)
