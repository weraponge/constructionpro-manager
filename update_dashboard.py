#!/usr/bin/env python3
"""
ConstructionPro Dashboard Updater
==================================
Reads ConstructionPro-Data.xlsx and generates data.json
Open ConstructionPro-Dashboard.html in a browser to see the updated dashboard.

Usage:
    python update_dashboard.py

Both files (xlsx + html) must be in the same folder.
"""

import json
import os
import openpyxl

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
XLSX_PATH = os.path.join(SCRIPT_DIR, 'ConstructionPro-Data.xlsx')
JSON_PATH = os.path.join(SCRIPT_DIR, 'ConstructionPro-Data.json')

def read_sheet_data(wb, sheet_name, start_row=2, max_col=None):
    """Read all rows from a sheet starting at start_row."""
    ws = wb[sheet_name]
    rows = []
    for row in ws.iter_rows(min_row=start_row, max_col=max_col, values_only=True):
        if all(v is None for v in row):
            continue
        rows.append([v if v is not None else '' for v in row])
    return rows

def safe_num(val, default=0):
    """Convert value to number safely."""
    if val is None or val == '':
        return default
    try:
        return float(val)
    except (ValueError, TypeError):
        return default

def main():
    if not os.path.exists(XLSX_PATH):
        print(f"ERROR: {XLSX_PATH} not found!")
        return

    wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
    data = {}

    # --- Project Info ---
    ws = wb['Project Info']
    info = {}
    for row in ws.iter_rows(min_row=2, max_col=2, values_only=True):
        if row[0] and row[1]:
            info[str(row[0])] = row[1]
    data['project_info'] = info

    # --- Cost Estimate ---
    ws = wb['Cost Estimate']
    estimates = []
    for row in ws.iter_rows(min_row=2, max_col=7, values_only=True):
        if row[0] and row[1] and row[1] not in ('SUBTOTAL', 'Contingency (5%)', 'TOTAL ESTIMATED COST'):
            estimates.append({
                'division': str(row[0]),
                'description': str(row[1]),
                'cost': safe_num(row[2]),
                'pct': safe_num(row[3]),
                'confidence': str(row[4] or ''),
                'status': str(row[5] or ''),
            })
    data['cost_estimate'] = estimates
    data['cost_total'] = sum(e['cost'] for e in estimates)

    # --- Budget Tracking ---
    ws = wb['Budget Tracking']
    budget = []
    for row in ws.iter_rows(min_row=2, max_col=8, values_only=True):
        if row[0] and row[0] != 'TOTAL':
            budget.append({
                'month': str(row[0]),
                'budget': safe_num(row[1]),
                'actual': safe_num(row[2]),
                'cum_budget': safe_num(row[5]),
                'cum_actual': safe_num(row[6]),
            })
    data['budget'] = budget

    # --- Change Orders ---
    ws = wb['Change Orders']
    cos = []
    for row in ws.iter_rows(min_row=2, max_col=8, values_only=True):
        if row[0] and 'TOTAL' not in str(row[0]):
            cos.append({
                'id': str(row[0]),
                'description': str(row[1] or ''),
                'amount': safe_num(row[2]),
                'requested_by': str(row[3] or ''),
                'date': str(row[4] or ''),
                'impact': str(row[5] or ''),
                'status': str(row[6] or ''),
                'justification': str(row[7] or ''),
            })
    data['change_orders'] = cos

    # --- Resources: Workforce ---
    ws = wb['Resources']
    workforce = {}
    months_list = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']
    for row in ws.iter_rows(min_row=3, max_row=20, max_col=13, values_only=True):
        if row[0] and row[0] != 'TOTAL':
            trade = str(row[0])
            counts = [safe_num(row[i], 0) for i in range(1, 13)]
            workforce[trade] = counts
    data['workforce'] = workforce

    # Equipment
    equipment = []
    found_equip = False
    for row in ws.iter_rows(min_row=1, max_col=7, values_only=True):
        if row[0] == 'EQUIPMENT REGISTRY':
            found_equip = True
            continue
        if found_equip and row[0] and row[0] not in ('Equipment',):
            equipment.append({
                'name': str(row[0]),
                'id': str(row[1] or ''),
                'status': str(row[2] or ''),
                'operator': str(row[3] or ''),
                'hours': safe_num(row[4]),
                'next_service': str(row[5] or ''),
                'daily_rate': safe_num(row[6]),
            })
    data['equipment'] = equipment

    # --- Procurement ---
    ws = wb['Procurement']
    procurement = []
    for row in ws.iter_rows(min_row=2, max_col=9, values_only=True):
        if row[0] and 'TOTAL' not in str(row[0]):
            procurement.append({
                'material': str(row[0]),
                'supplier': str(row[1] or ''),
                'po': str(row[2] or ''),
                'quantity': str(row[3] or ''),
                'unit_cost': safe_num(row[4]),
                'total': safe_num(row[5]),
                'lead_time': str(row[6] or ''),
                'eta': str(row[7] or ''),
                'status': str(row[8] or ''),
            })
    data['procurement'] = procurement

    # --- Planning ---
    ws = wb['Planning']
    milestones = []
    for row in ws.iter_rows(min_row=2, max_col=7, values_only=True):
        if row[0]:
            milestones.append({
                'name': str(row[0]),
                'start': str(row[1] or ''),
                'end': str(row[2] or ''),
                'duration': safe_num(row[3]),
                'float': safe_num(row[4]),
                'status': str(row[5] or ''),
                'notes': str(row[6] or ''),
            })
    data['milestones'] = milestones

    # --- Risk Register ---
    ws = wb['Risk Register']
    risks = []
    for row in ws.iter_rows(min_row=2, max_col=8, values_only=True):
        if row[0]:
            risks.append({
                'id': str(row[0]),
                'description': str(row[1] or ''),
                'probability': str(row[2] or ''),
                'impact': str(row[3] or ''),
                'score': safe_num(row[4]),
                'mitigation': str(row[5] or ''),
                'owner': str(row[6] or ''),
                'status': str(row[7] or ''),
            })
    data['risks'] = risks

    # --- Contracts ---
    ws = wb['Contracts']
    contracts = []
    for row in ws.iter_rows(min_row=2, max_col=8, values_only=True):
        if row[0] and 'TOTAL' not in str(row[1] or ''):
            contracts.append({
                'id': str(row[0]),
                'contractor': str(row[1] or ''),
                'type': str(row[2] or ''),
                'value': safe_num(row[3]),
                'milestones_done': safe_num(row[4]),
                'milestones_total': safe_num(row[5]),
                'compliance': safe_num(row[6]),
                'status': str(row[7] or ''),
            })
    data['contracts'] = contracts

    # --- Financial ---
    ws = wb['Financial']
    draws = []
    for row in ws.iter_rows(min_row=3, max_col=6, values_only=True):
        if row[0] and 'TOTAL' not in str(row[1] or ''):
            draws.append({
                'number': safe_num(row[0]),
                'period': str(row[1] or ''),
                'requested': safe_num(row[2]),
                'approved': safe_num(row[3]),
                'retainage': safe_num(row[4]),
                'status': str(row[5] or ''),
            })
    data['draws'] = draws

    # --- After-Service ---
    ws = wb['After-Service']
    warranties = []
    for row in ws.iter_rows(min_row=3, max_row=20, max_col=6, values_only=True):
        if row[0] and row[0] != 'PUNCH LIST':
            warranties.append({
                'system': str(row[0]),
                'contractor': str(row[1] or ''),
                'start': str(row[2] or ''),
                'expiry': str(row[3] or ''),
                'duration': str(row[4] or ''),
                'claims': safe_num(row[5]),
            })
    data['warranties'] = warranties

    # Punch List
    punch_list = []
    found_pl = False
    for row in ws.iter_rows(min_row=1, max_col=6, values_only=True):
        if row[0] == 'PUNCH LIST':
            found_pl = True
            continue
        if found_pl and row[0] and row[0] not in ('Item',):
            punch_list.append({
                'item': str(row[0]),
                'location': str(row[1] or ''),
                'trade': str(row[2] or ''),
                'priority': str(row[3] or ''),
                'status': str(row[4] or ''),
            })
    data['punch_list'] = punch_list

    # --- Site Management ---
    ws = wb['Site Management']
    inspections = []
    for row in ws.iter_rows(min_row=3, max_row=20, max_col=6, values_only=True):
        if row[0] and row[0] not in ('SAFETY METRICS BY MONTH', 'Month'):
            inspections.append({
                'date': str(row[0]),
                'inspector': str(row[1] or ''),
                'area': str(row[2] or ''),
                'type': str(row[3] or ''),
                'findings': str(row[4] or ''),
                'result': str(row[5] or ''),
            })
    data['inspections'] = inspections

    # Safety metrics
    safety = []
    found_safety = False
    for row in ws.iter_rows(min_row=1, max_col=6, values_only=True):
        if row[0] == 'SAFETY METRICS BY MONTH':
            found_safety = True
            continue
        if found_safety and row[0] and row[0] != 'Month':
            safety.append({
                'month': str(row[0]),
                'near_misses': safe_num(row[1]),
                'recordable': safe_num(row[2]),
                'trir': safe_num(row[3]),
                'days_without_incident': safe_num(row[4]),
            })
    data['safety'] = safety

    # Write JSON
    with open(JSON_PATH, 'w', encoding='utf-8') as f:
        json.dump(data, f, indent=2, default=str)

    print(f"Dashboard data exported to: {JSON_PATH}")
    print(f"Sections: {len(data)} data groups")
    print(f"Open ConstructionPro-Dashboard.html in your browser to view.")

if __name__ == '__main__':
    main()
