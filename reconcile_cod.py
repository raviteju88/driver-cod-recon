#!/usr/bin/env python3
"""
Driver Cash Register Pending COD Reconciliation Pipeline
=========================================================
Automated generation of 7-Tab Comprehensive Workbooks:
  Tab 1: 'Periodic Summary' (Dynamic Period Snippet & Hub Breakdown)
  Tab 2: 'Vendor Summary'   (Executive Vendor Ledger with Hold Allocations)
  Tab 3: 'Dynamics Hold Tracker' (Master Live Hold, Release & Alert Dashboard)
  Tab 4: 'Non-Cat Hold Input'    (Dedicated Input Tab for Non-Cat Team)
  Tab 5: 'Driver Pending runsheets' (Itemized Driver Pendency Runsheets)
  Tab 6: 'Buyer Pending runsheets'  (Itemized Buyer Pendency Runsheets)
  Tab 7: 'Base Data'        (Filtered Raw Runsheets)

Features:
- Seamlessly ingests both .xlsx and .csv raw input files from input/
- Dynamic month bucketing: active month splits (1st-15th & 16th-end), past months accumulate (e.g. October 2026)
- Preserves Non-Cat team manual hold inputs across automated runs
- Strict get_effective_date matching original OFD priority logic
- Vendor Summary Column I links strictly to COD Hold at Payout
- Dynamics Hold Tracker totals row calculates all numeric columns (E through J)
- Dual export to local output/ and OneDrive 3PL Recon folder with safe lock handling
"""

import os
import sys
import glob
import csv
import shutil
import argparse
import datetime
import calendar
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Default Paths
PROJECT_DIR = os.path.dirname(os.path.abspath(__file__))
INPUT_DIR = os.path.join(PROJECT_DIR, 'input')
OUTPUT_DIR = os.path.join(PROJECT_DIR, 'output')
ARCHIVE_DIR = os.path.join(OUTPUT_DIR, 'archive')
DOWNLOADS_DIR = os.path.expanduser(r'~\Downloads')
ONEDRIVE_AR_DIR = os.path.expanduser(r'~\OneDrive - Hiveloop Technology Pvt Ltd\backup on 26-08-2024\3PL Recon Data\AR\Driver COD pending')

def parse_date_input(val):
    val = (val or '').strip()
    if not val:
        return None
    formats = [
        '%Y-%m-%d', '%d-%m-%Y', '%d/%m/%Y', '%Y/%m/%d',
        '%d-%b-%Y', '%d %b %Y', '%d-%B-%Y', '%d %B %Y',
        '%d-%b-%y', '%d %b %y'
    ]
    for fmt in formats:
        try:
            dt = datetime.datetime.strptime(val, fmt)
            return dt.strftime('%Y-%m-%d')
        except ValueError:
            pass
    return None

def get_default_payout_cutoff(today=None):
    """Calculates the standard bi-monthly payout cut-off date.
    - If today is on or before the 15th: cutoff is the last day of the previous month.
    - If today is after the 15th: cutoff is the 15th of the current month.
    """
    if today is None:
        today = datetime.date.today()
    if today.day <= 15:
        first_this_month = today.replace(day=1)
        prev_month_end = first_this_month - datetime.timedelta(days=1)
        return prev_month_end.strftime('%Y-%m-%d')
    else:
        return today.replace(day=15).strftime('%Y-%m-%d')

def prompt_for_cut_off_date(default_date=None):
    if default_date is None:
        default_date = get_default_payout_cutoff()

    if not sys.stdin.isatty():
        return default_date

    print("\n" + "=" * 60)
    print("RECONCILIATION CUT-OFF DATE SELECTION")
    print("=" * 60)
    while True:
        try:
            user_val = input(f"Enter Cut-off Date (YYYY-MM-DD or DD-MM-YYYY) [Press Enter for {default_date}]: ").strip()
            if not user_val:
                print(f"-> Using default cut-off date: {default_date}\n")
                return default_date
            parsed = parse_date_input(user_val)
            if parsed:
                print(f"-> Selected cut-off date: {parsed}\n")
                return parsed
            print(f"  [ERROR] Invalid date format '{user_val}'. Please enter like 2026-11-15 or 15-11-2026.")
        except (EOFError, KeyboardInterrupt):
            print(f"\n-> Defaulting to {default_date}\n")
            return default_date

def archive_existing_outputs(output_dir=OUTPUT_DIR):
    archive_dir = os.path.join(output_dir, 'archive')
    os.makedirs(archive_dir, exist_ok=True)

    existing_files = [f for f in os.listdir(output_dir) if f.endswith('.xlsx') and not f.startswith('~$')]
    if not existing_files:
        return

    print("\n" + "-" * 70)
    print(f"[ARCHIVE] Preserving {len(existing_files)} existing output file(s) into output/archive/")
    for fname in existing_files:
        src = os.path.join(output_dir, fname)
        try:
            mtime = os.path.getmtime(src)
            dt_stamp = datetime.datetime.fromtimestamp(mtime).strftime('%Y%m%d_%H%M%S')
            base, ext = os.path.splitext(fname)
            archived_name = f"{base}_{dt_stamp}{ext}"
            dst = os.path.join(archive_dir, archived_name)
            shutil.copy2(src, dst)
            print(f"  Archived: {fname} -> archive/{archived_name}")
        except Exception as e:
            print(f"  [WARNING] Could not archive {fname}: {e}")
    print("-" * 70 + "\n")

def find_latest_input_file(input_dir=INPUT_DIR, downloads_dir=DOWNLOADS_DIR):
    """Finds the most recent Cash Register input file (.xlsx or .csv) across input/ and Downloads/."""
    candidates = []
    if os.path.exists(input_dir):
        # Look for xlsx and csv in input/
        for pattern in ['*.xlsx', '*.csv']:
            for f in glob.glob(os.path.join(input_dir, pattern)):
                if not os.path.basename(f).startswith('~$') and os.path.getsize(f) > 50000:
                    candidates.append(f)
    
    if os.path.exists(downloads_dir):
        for pattern in ['_Cash_Register_V3*.csv', '_Cash_Register_V2*.csv', '*Cash_Register*.csv', '*Cash_Register*.xlsx', '*Cash register*.xlsx']:
            for f in glob.glob(os.path.join(downloads_dir, pattern)):
                if not os.path.basename(f).startswith('~$') and os.path.getsize(f) > 50000:
                    candidates.append(f)

    if not candidates:
        raise FileNotFoundError(f"No cash register input file found in {input_dir} or {downloads_dir}")
    
    candidates.sort(key=os.path.getmtime, reverse=True)
    return candidates[0]

def load_raw_input_data(file_path):
    """Reads raw input data from either .xlsx or .csv into list of dicts."""
    ext = os.path.splitext(file_path)[1].lower()
    raw_rows = []
    fieldnames = []

    if ext == '.xlsx':
        wb = openpyxl.load_workbook(file_path, data_only=True)
        ws = wb.active
        headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
        fieldnames = [str(h).strip() for h in headers if h is not None]

        for row in ws.iter_rows(min_row=2, values_only=True):
            r_dict = {}
            for h, val in zip(fieldnames, row):
                if val is None:
                    r_dict[h] = ''
                elif isinstance(val, (datetime.datetime, datetime.date)):
                    r_dict[h] = val.strftime('%Y-%m-%d %H:%M:%S') if isinstance(val, datetime.datetime) else val.strftime('%Y-%m-%d')
                else:
                    r_dict[h] = str(val)
            raw_rows.append(r_dict)
        wb.close()
    else:
        with open(file_path, 'r', encoding='utf-8') as f:
            reader = csv.DictReader(f)
            fieldnames = list(reader.fieldnames or [])
            raw_rows = list(reader)

    return fieldnames, raw_rows

def get_effective_date(r):
    """
    Extracts effective date using out_for_delivery_time with fallback to date_.
    Strictly preserves original reconciliation logic.
    """
    ofd = (r.get('out_for_delivery_time') or '').strip()
    d = (r.get('date_') or '').strip()
    if ofd and ofd >= '2000-01-01':
        return ofd[:10]
    return d[:10]

def load_existing_noncat_data(search_paths):
    """
    Loads existing Non-Cat hold inputs from prior workbooks.
    Returns: dict of pan -> { 'name': ..., 'total_hold': ..., 'ops_hold': ..., 'cod_hold': ..., 'notes': ... }
    """
    noncat_records = {}
    
    for path in search_paths:
        if not path or not os.path.exists(path):
            continue
        try:
            wb = openpyxl.load_workbook(path, data_only=True)
            if 'Non-Cat Hold Input' in wb.sheetnames:
                ws = wb['Non-Cat Hold Input']
                for row in ws.iter_rows(min_row=2, values_only=True):
                    if not row or not row[0]: continue
                    pan = str(row[0]).strip()
                    name = str(row[1] or '').strip()
                    tot = float(row[2] or 0.0) if row[2] not in (None, '') else 0.0
                    ops = float(row[3] or 0.0) if row[3] not in (None, '') else None
                    cod = float(row[4] or 0.0) if row[4] not in (None, '') else None
                    notes = str(row[5] or '').strip()
                    if pan and pan not in noncat_records:
                        noncat_records[pan] = {
                            'name': name,
                            'total_hold': tot,
                            'ops_hold': ops,
                            'cod_hold': cod,
                            'notes': notes
                        }
            elif 'Vendor Summary' in wb.sheetnames:
                ws = wb['Vendor Summary']
                for row in ws.iter_rows(min_row=5, values_only=True):
                    if not row or not row[2]: continue
                    name = str(row[1] or '').strip()
                    pan = str(row[2]).strip()
                    dnu = float(row[7] or 0.0) if row[7] not in (None, '') else 0.0
                    hold = float(row[8] or 0.0) if row[8] not in (None, '') else 0.0
                    if hold > 0 and pan not in noncat_records:
                        cod_hold = min(hold, dnu)
                        ops_hold = max(hold - dnu, 0.0) if hold > dnu else None
                        noncat_records[pan] = {
                            'name': name,
                            'total_hold': hold,
                            'ops_hold': ops_hold,
                            'cod_hold': cod_hold,
                            'notes': 'Baseline Oct-2026 Payout'
                        }
            wb.close()
            if noncat_records:
                print(f"[PRESERVE] Loaded {len(noncat_records)} Non-Cat hold records from {os.path.basename(path)}")
                break
        except Exception as e:
            print(f"[WARNING] Could not read existing holds from {path}: {e}")

    return noncat_records

def build_dynamic_period_buckets(cut_off_date_str):
    cod = datetime.datetime.strptime(cut_off_date_str, '%Y-%m-%d').date()
    
    month_buckets = []
    curr_y, curr_m = 2026, 10
    
    while (curr_y < cod.year) or (curr_y == cod.year and curr_m <= cod.month):
        m_name = calendar.month_abbr[curr_m]
        m_full = calendar.month_name[curr_m]
        days_in_m = calendar.monthrange(curr_y, curr_m)[1]
        
        is_cutoff_month = (curr_y == cod.year and curr_m == cod.month)
        
        if not is_cutoff_month:
            start_str = f"{curr_y:04d}-{curr_m:02d}-01"
            end_str = f"{curr_y:04d}-{curr_m:02d}-{days_in_m:02d}"
            label = f"{m_full} {str(curr_y)[2:]}" # e.g. 'October 26'
            month_buckets.append((label, start_str, end_str))
        else:
            if cod.day <= 15:
                start_str = f"{curr_y:04d}-{curr_m:02d}-01"
                end_str = f"{curr_y:04d}-{curr_m:02d}-15"
                label = f"1st to 15th {m_name}"
                month_buckets.append((label, start_str, end_str))
            else:
                start_1 = f"{curr_y:04d}-{curr_m:02d}-01"
                end_1 = f"{curr_y:04d}-{curr_m:02d}-15"
                label_1 = f"1st to 15th {m_name}"
                
                end_day = days_in_m if cod.day >= days_in_m - 1 else cod.day
                start_2 = f"{curr_y:04d}-{curr_m:02d}-16"
                end_2 = f"{curr_y:04d}-{curr_m:02d}-{days_in_m:02d}"
                suffix = "th"
                if end_day == 31 or end_day == 21: suffix = "st"
                label_2 = f"16th to {end_day}{suffix} {m_name}"
                
                month_buckets.append((label_1, start_1, end_1))
                month_buckets.append((label_2, start_2, end_2))
                
        if curr_m == 12:
            curr_y += 1
            curr_m = 1
        else:
            curr_m += 1
            
    res = list(reversed(month_buckets))
    res.append(('Apr 26 to Sep 26', '2026-04-01', '2026-09-30'))
    res.append(('till Mar 26', '1900-01-01', '2026-03-31'))
    return res

def run_reconciliation(input_path, cut_off_date, output_dir=OUTPUT_DIR, onedrive_dir=ONEDRIVE_AR_DIR):
    print("=" * 70)
    print("DRIVER CASH REGISTER PENDING COD RECONCILIATION")
    print("=" * 70)
    print(f"Source File   : {input_path}")
    print(f"Cut-off Date  : {cut_off_date}")
    
    os.makedirs(output_dir, exist_ok=True)
    if onedrive_dir and os.path.exists(os.path.dirname(onedrive_dir)):
        os.makedirs(onedrive_dir, exist_ok=True)

    hold_sources = [
        os.path.join(onedrive_dir, "cash_register_pending.xlsx") if onedrive_dir else None,
        os.path.join(onedrive_dir, "cash register pending as on 31st oct 26.xlsx") if onedrive_dir else None,
        os.path.join(output_dir, "cash_register_pending.xlsx"),
        os.path.join(DOWNLOADS_DIR, "cash register pending as on 31st oct 26 (1).xlsx"),
    ]
    noncat_master_records = load_existing_noncat_data(hold_sources)

    # 1. Read Raw Input (supports .xlsx and .csv)
    fieldnames, raw_rows = load_raw_input_data(input_path)
    print(f"Total Raw Runsheets in Source : {len(raw_rows):,}")

    filtered_rows = []
    for r in raw_rows:
        dt = get_effective_date(r)
        if dt <= cut_off_date:
            if not (r.get('current_dynamics_vendor_name') or '').strip():
                r['current_dynamics_vendor_name'] = (r.get('fwd_attempt_vendor') or r.get('vendor_legal_name') or 'Unmapped Vendor').strip()
                if not r['current_dynamics_vendor_name']:
                    r['current_dynamics_vendor_name'] = 'Unmapped Vendor'
            filtered_rows.append(r)

    print(f"Runsheets <= Cut-off ({cut_off_date}): {len(filtered_rows):,}")

    name_to_keys = defaultdict(set)
    for r in filtered_rows:
        v = r['current_dynamics_vendor_name'].strip()
        p = (r.get('vendor_pan') or r.get('dynamics_hlpl_code') or '').strip()
        name_to_keys[v.upper()].add((v, p))

    clash_names = {k for k, v in name_to_keys.items() if len(v) > 1}
    if clash_names:
        print(f"Disambiguating {len(clash_names)} vendor name clashes for Excel compatibility")
        for r in filtered_rows:
            v = r['current_dynamics_vendor_name'].strip()
            p = (r.get('vendor_pan') or r.get('dynamics_hlpl_code') or '').strip()
            if v.upper() in clash_names and p:
                r['current_dynamics_vendor_name'] = f"{v} ({p})"

    def sort_key(r):
        b = (r.get('dynamics_vendor_open_balance') or '').strip()
        val = float(b) if b else 0.0
        return (0 if val != 0.0 else 1)

    filtered_rows.sort(key=sort_key)

    period_buckets_def = build_dynamic_period_buckets(cut_off_date)
    period_order = [b[0] for b in period_buckets_def]

    def get_period_bucket(dt_str):
        d = (dt_str or '')[:10]
        for label, s_date, e_date in period_buckets_def:
            if s_date <= d <= e_date:
                return label
        return 'Recent Runsheets'

    vendor_period_data = defaultdict(lambda: defaultdict(lambda: {'tot': 0.0, 'dnu': 0.0, 'buyer': 0.0, 'cnt': 0}))
    period_vendors = defaultdict(set)
    vendor_balances_map = {}

    vendor_data = defaultdict(lambda: {
        'total_pending': 0.0,
        'driver_dnu_pending': 0.0,
        'other_pending': 0.0,
        'runsheet_count': 0,
        'hubs': defaultdict(float),
        'pans': set(),
        'hlpl_codes': set(),
        'nlpl_codes': set(),
        'hlpl_balances': set(),
        'nlpl_balances': set(),
        'dyn_balances': set(),
    })

    hub_stats = defaultdict(lambda: {
        'city': '',
        'type': '',
        'vendors': set(),
        'cnt': 0,
        'tot': 0.0,
        'dnu': 0.0,
        'buyer': 0.0,
        'hold': 0.0
    })
    hub_vendor_dnu = defaultdict(lambda: defaultdict(float))

    tot_pending = 0.0
    tot_dnu = 0.0
    tot_buyer = 0.0

    for r in filtered_rows:
        vname = r['current_dynamics_vendor_name'].strip()
        amt = float(r.get('expected_in_rs') or 0.0)
        rem = (r.get('remarks') or '').strip()
        dt = get_effective_date(r)
        p_bucket = get_period_bucket(dt)

        tot_pending += amt
        if rem == "Driver didn't turn up":
            tot_dnu += amt
        else:
            tot_buyer += amt

        vd = vendor_data[vname]
        vd['total_pending'] += amt
        vd['runsheet_count'] += 1

        if rem == "Driver didn't turn up":
            vd['driver_dnu_pending'] += amt
        else:
            vd['other_pending'] += amt

        hub = (r.get('hub_name') or 'Unspecified Hub').strip()
        city = (r.get('hub_city') or '').strip()
        htype = (r.get('hub_type') or '').strip()
        vd['hubs'][hub] += amt

        for fld, st in [('vendor_pan', 'pans'), ('dynamics_hlpl_code', 'hlpl_codes'),
                        ('dynamics_nlpl_code', 'nlpl_codes'), ('dynamics_hlpl_open_balance', 'hlpl_balances'),
                        ('dynamics_nlpl_open_balance', 'nlpl_balances'), ('dynamics_vendor_open_balance', 'dyn_balances')]:
            val = (r.get(fld) or '').strip()
            if val and val != 'null':
                vd[st].add(val)

        vp = vendor_period_data[vname][p_bucket]
        vp['tot'] += amt
        vp['cnt'] += 1
        if rem == "Driver didn't turn up":
            vp['dnu'] += amt
        else:
            vp['buyer'] += amt
        period_vendors[p_bucket].add(vname)

        hs = hub_stats[hub]
        hs['city'] = city
        hs['type'] = htype
        hs['vendors'].add(vname)
        hs['cnt'] += 1
        hs['tot'] += amt
        if rem == "Driver didn't turn up":
            hs['dnu'] += amt
            hub_vendor_dnu[hub][vname] += amt
        else:
            hs['buyer'] += amt

    print(f"Unique Vendors Aggregated     : {len(vendor_data):,}")
    print(f"Operating Hubs Aggregated     : {len(hub_stats):,}")

    tot_cod_hold_payout = 0.0
    for vname, d in vendor_data.items():
        pan_str = ", ".join(sorted(d['pans'])) if d['pans'] else ""
        nc = noncat_master_records.get(pan_str) or {}
        tot_h = nc.get('total_hold') or 0.0
        ops_h = nc.get('ops_hold')
        cod_h = nc.get('cod_hold')
        calc_cod_h = cod_h if (cod_h is not None and cod_h > 0) else (max(tot_h - (ops_h or 0.0), 0.0) if tot_h > 0 else 0.0)
        tot_cod_hold_payout += calc_cod_h

    held_runsheets = []
    buyer_runsheets = []

    for r_raw in filtered_rows:
        rem = (r_raw.get('remarks') or '').strip()
        amt = float(r_raw.get('expected_in_rs') or 0.0)
        dt = get_effective_date(r_raw)
        p_bucket = get_period_bucket(dt)
        vname = r_raw.get('current_dynamics_vendor_name', '').strip()

        item = {
            'rs_no': (r_raw.get('runsheet_id') or '').strip(),
            'dt': dt,
            'period': p_bucket,
            'hub_name': (r_raw.get('hub_name') or '').strip(),
            'hub_city': (r_raw.get('hub_city') or '').strip(),
            'hub_type': (r_raw.get('hub_type') or '').strip(),
            'vname': vname,
            'pan': (r_raw.get('vendor_pan') or '').strip(),
            'hlpl_code': (r_raw.get('dynamics_hlpl_code') or '').strip(),
            'nlpl_code': (r_raw.get('dynamics_nlpl_code') or '').strip(),
            'remarks': rem,
            'amt': amt,
            'fwd_vendor': (r_raw.get('fwd_attempt_vendor') or '').strip(),
            'del_exec': (r_raw.get('fwd_attempt_del_executive') or '').strip(),
            'veh_no': (r_raw.get('fwd_attempt_vehicle_num') or '').strip(),
        }

        if rem == "Driver didn't turn up":
            held_runsheets.append(item)
        else:
            buyer_runsheets.append(item)

    held_runsheets.sort(key=lambda x: (x['dt'], x['amt']), reverse=True)
    buyer_runsheets.sort(key=lambda x: (x['dt'], x['amt']), reverse=True)

    print(f"Driver Pending Runsheets Count: {len(held_runsheets):,}")
    print(f"Buyer Pending Runsheets Count : {len(buyer_runsheets):,}")

    def build_workbook(is_formula_version=False):
        wb = openpyxl.Workbook()
        if is_formula_version:
            wb.calculation.fullCalcOnLoad = True

        today_str = datetime.date.today().strftime('%d-%b-%Y')
        base_sheet_title = f'Base Data (Till {cut_off_date})'
        base_sheet_ref = f"'{base_sheet_title}'"

        # Styling
        font_snippet_title = Font(name='Calibri', size=14, bold=True, color='1F4E78')
        font_snippet_subtitle = Font(name='Calibri', size=10, italic=True, color='595959')
        font_snippet_head = Font(name='Calibri', size=11, bold=True, color='000000')
        font_snippet_data = Font(name='Calibri', size=11)
        font_snippet_total = Font(name='Calibri', size=11, bold=True, color='000000')

        font_hub_header = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
        font_hub_data = Font(name='Calibri', size=10)
        font_hub_total = Font(name='Calibri', size=11, bold=True)

        fill_snippet_head = PatternFill(start_color='BDD7EE', end_color='BDD7EE', fill_type='solid')
        fill_snippet_total = PatternFill(start_color='BDD7EE', end_color='BDD7EE', fill_type='solid')
        fill_header_navy = PatternFill(start_color='1F4E78', end_color='1F4E78', fill_type='solid')
        fill_header_blue = PatternFill(start_color='2F5597', end_color='2F5597', fill_type='solid')
        fill_header_teal = PatternFill(start_color='0E5C6A', end_color='0E5C6A', fill_type='solid')
        fill_zebra = PatternFill(start_color='F9FAFC', end_color='F9FAFC', fill_type='solid')
        fill_total = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
        fill_hold_head = PatternFill(start_color='276A3C', end_color='276A3C', fill_type='solid')
        fill_driver_dnu = PatternFill(start_color='203764', end_color='203764', fill_type='solid')
        fill_input_head = PatternFill(start_color='385723', end_color='385723', fill_type='solid')

        grid_border = Border(left=Side(border_style='thin', color='A6A6A6'),
                             right=Side(border_style='thin', color='A6A6A6'),
                             top=Side(border_style='thin', color='A6A6A6'),
                             bottom=Side(border_style='thin', color='A6A6A6'))
        total_grid_border = Border(left=Side(border_style='thin', color='A6A6A6'),
                                  right=Side(border_style='thin', color='A6A6A6'),
                                  top=Side(border_style='thin', color='000000'),
                                  bottom=Side(border_style='double', color='000000'))
        thin_border = Border(left=Side(border_style='thin', color='D9D9D9'),
                             right=Side(border_style='thin', color='D9D9D9'),
                             top=Side(border_style='thin', color='D9D9D9'),
                             bottom=Side(border_style='thin', color='D9D9D9'))
        total_border = Border(top=Side(border_style='thin', color='000000'),
                              bottom=Side(border_style='double', color='000000'))

        # =================================================================
        # TAB 1: Periodic Summary
        # =================================================================
        ws_snippet = wb.active
        ws_snippet.title = 'Periodic Summary'

        ws_snippet['A1'] = 'Driver Cash Register Pending COD Reconciliation - Periodic Summary'
        ws_snippet['A1'].font = font_snippet_title
        ws_snippet['A2'] = f'Cut-off Date: as on {cut_off_date} | Cash Register Pending Live Balance: as on {today_str} | Freight Hold Rule: Applicable strictly to Driver Pendency'
        ws_snippet['A2'].font = font_snippet_subtitle

        snippet_headers = [
            'Period of COD pending', 'Vendors Count', 'No. of Runsheets',
            'Total COD Pendency (Rs)', 'Buyer Pendency (Rs)', 'Driver Pendency (Rs)',
            'Hold Amount (Rs)', 'Balance COD Exposure (Rs)'
        ]
        sn_head_row = 4
        ws_snippet.row_dimensions[sn_head_row].height = 28
        for c_idx, h in enumerate(snippet_headers, start=1):
            cell = ws_snippet.cell(row=sn_head_row, column=c_idx, value=h)
            cell.font = font_snippet_head
            cell.fill = fill_snippet_head
            cell.border = grid_border
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

        sn_row_num = sn_head_row
        for p_label in period_order:
            sn_row_num += 1
            ws_snippet.row_dimensions[sn_row_num].height = 20

            p_vcnt = len(period_vendors[p_label])
            p_rcnt = sum(vp['cnt'] for vname in vendor_period_data for p, vp in vendor_period_data[vname].items() if p == p_label)
            p_tot = sum(vp['tot'] for vname in vendor_period_data for p, vp in vendor_period_data[vname].items() if p == p_label)
            p_dnu = sum(vp['dnu'] for vname in vendor_period_data for p, vp in vendor_period_data[vname].items() if p == p_label)
            p_buyer = sum(vp['buyer'] for vname in vendor_period_data for p, vp in vendor_period_data[vname].items() if p == p_label)

            if is_formula_version:
                f_tot = f'=E{sn_row_num}+F{sn_row_num}'
                f_hold = 0.0
                f_bal = f'=D{sn_row_num}-G{sn_row_num}'
                p_vals = [p_label, p_vcnt, p_rcnt, f_tot, p_buyer, p_dnu, f_hold, f_bal]
            else:
                p_vals = [p_label, p_vcnt, p_rcnt, p_tot, p_buyer, p_dnu, 0.0, p_tot]

            for c_idx, val in enumerate(p_vals, start=1):
                cell = ws_snippet.cell(row=sn_row_num, column=c_idx, value=val)
                cell.font = font_snippet_data
                cell.border = grid_border
                if c_idx == 1:
                    cell.alignment = Alignment(horizontal='left', vertical='center')
                elif c_idx in [2, 3]:
                    cell.alignment = Alignment(horizontal='right', vertical='center')
                    cell.number_format = '#,##0'
                else:
                    cell.alignment = Alignment(horizontal='right', vertical='center')
                    cell.number_format = '#,##0.00;[Red](#,##0.00);"-";@'

        sn_start_row = sn_head_row + 1
        sn_end_row = sn_row_num
        sn_row_num += 1
        ws_snippet.row_dimensions[sn_row_num].height = 24
        ws_snippet.cell(row=sn_row_num, column=1, value='Grand Total').font = font_snippet_total
        ws_snippet.cell(row=sn_row_num, column=1).fill = fill_snippet_total
        ws_snippet.cell(row=sn_row_num, column=1).border = total_grid_border
        ws_snippet.cell(row=sn_row_num, column=1).alignment = Alignment(horizontal='left', vertical='center')

        vendor_total_row = len(vendor_data) + 5
        if not is_formula_version:
            g_vals = {
                2: len(vendor_data),
                3: len(filtered_rows),
                4: tot_pending,
                5: tot_buyer,
                6: tot_dnu,
                7: tot_cod_hold_payout,
                8: max(tot_pending - tot_cod_hold_payout, 0.0)
            }
            for c_idx, val in g_vals.items():
                cell = ws_snippet.cell(row=sn_row_num, column=c_idx, value=val)
                cell.font = font_snippet_total
                cell.fill = fill_snippet_total
                cell.border = total_grid_border
                cell.alignment = Alignment(horizontal='right', vertical='center')
                cell.number_format = '#,##0' if c_idx in [2, 3] else '#,##0.00;[Red](#,##0.00);"-";@'
        else:
            c2 = ws_snippet.cell(row=sn_row_num, column=2, value="=COUNTA('Vendor Summary'!$B:$B)-2")
            c2.font, c2.fill, c2.border = font_snippet_total, fill_snippet_total, total_grid_border
            c2.alignment, c2.number_format = Alignment(horizontal='right', vertical='center'), '#,##0'

            for c_idx in [3, 4, 5, 6]:
                ltr = get_column_letter(c_idx)
                cell = ws_snippet.cell(row=sn_row_num, column=c_idx, value=f'=SUM({ltr}{sn_start_row}:{ltr}{sn_end_row})')
                cell.font, cell.fill, cell.border = font_snippet_total, fill_snippet_total, total_grid_border
                cell.alignment = Alignment(horizontal='right', vertical='center')
                cell.number_format = '#,##0' if c_idx == 3 else '#,##0.00;[Red](#,##0.00);"-";@'

            cell_hold = ws_snippet.cell(row=sn_row_num, column=7, value=f"='Vendor Summary'!$I${vendor_total_row}")
            cell_hold.font, cell_hold.fill, cell_hold.border = font_snippet_total, fill_snippet_total, total_grid_border
            cell_hold.alignment, cell_hold.number_format = Alignment(horizontal='right', vertical='center'), '#,##0.00;[Red](#,##0.00);"-";@'

            cell_bal = ws_snippet.cell(row=sn_row_num, column=8, value=f"=D{sn_row_num}-G{sn_row_num}")
            cell_bal.font, cell_bal.fill, cell_bal.border = font_snippet_total, fill_snippet_total, total_grid_border
            cell_bal.alignment, cell_bal.number_format = Alignment(horizontal='right', vertical='center'), '#,##0.00;[Red](#,##0.00);"-";@'

        hub_title_row = sn_row_num + 3
        ws_snippet.cell(row=hub_title_row, column=1, value='Hub Level Summary').font = Font(name='Calibri', size=13, bold=True, color='1F4E78')
        ws_snippet.cell(row=hub_title_row+1, column=1, value='Hub-wise breakdown of COD pendency, driver pendency hold allocations, and net balance exposure').font = font_snippet_subtitle

        hub_headers = [
            'S.No', 'Hub Name', 'Hub City', 'Hub Type',
            'Vendors Count', 'No. of Runsheets', 'Total COD Pendency (Rs)',
            'Buyer Pendency (Rs)', 'Driver Pendency (Rs)', 'Hold Amount (Rs)',
            'Balance COD Exposure (Rs)'
        ]
        hub_head_row = hub_title_row + 3
        ws_snippet.row_dimensions[hub_head_row].height = 28
        for c_idx, h in enumerate(hub_headers, start=1):
            cell = ws_snippet.cell(row=hub_head_row, column=c_idx, value=h)
            cell.font = font_hub_header
            cell.fill = fill_header_navy
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

        sorted_hubs = sorted(hub_stats.items(), key=lambda x: -x[1]['tot'])
        h_row_num = hub_head_row
        h_start_row = hub_head_row + 1

        for idx, (h_name, hs) in enumerate(sorted_hubs, start=1):
            h_row_num += 1
            r_idx = h_row_num
            ws_snippet.row_dimensions[r_idx].height = 20
            row_fill = fill_zebra if idx % 2 == 0 else None

            v_count = len(hs['vendors'])
            r_count = hs['cnt']
            tot_cod = hs['tot']
            buyer_cod = hs['buyer']
            dnu_cod = hs['dnu']

            if is_formula_version:
                f_sno = idx
                f_hname = h_name
                f_city = hs['city']
                f_type = hs['type']
                f_vcnt = v_count
                f_rcnt = f'=COUNTIF({base_sheet_ref}!$E:$E, B{r_idx})'
                f_tot = f'=SUMIF({base_sheet_ref}!$E:$E, B{r_idx}, {base_sheet_ref}!$G:$G)'
                f_buyer = f'=SUMIFS({base_sheet_ref}!$G:$G, {base_sheet_ref}!$E:$E, B{r_idx}, {base_sheet_ref}!$V:$V, "<>Driver didn\'t turn up")'
                f_dnu = f'=SUMIFS({base_sheet_ref}!$G:$G, {base_sheet_ref}!$E:$E, B{r_idx}, {base_sheet_ref}!$V:$V, "Driver didn\'t turn up")'
                f_hold = 0.0
                f_net = f'=G{r_idx}-J{r_idx}'
                h_row_vals = [f_sno, f_hname, f_city, f_type, f_vcnt, f_rcnt, f_tot, f_buyer, f_dnu, f_hold, f_net]
            else:
                h_row_vals = [idx, h_name, hs['city'], hs['type'], v_count, r_count, tot_cod, buyer_cod, dnu_cod, 0.0, tot_cod]

            for c_idx, val in enumerate(h_row_vals, start=1):
                cell = ws_snippet.cell(row=r_idx, column=c_idx, value=val)
                cell.font = font_hub_data
                cell.border = thin_border
                if row_fill: cell.fill = row_fill
                if c_idx == 1:
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                    cell.number_format = '#,##0'
                elif c_idx in [2, 3, 4]:
                    cell.alignment = Alignment(horizontal='left', vertical='center')
                elif c_idx in [5, 6]:
                    cell.alignment = Alignment(horizontal='right', vertical='center')
                    cell.number_format = '#,##0'
                else:
                    cell.alignment = Alignment(horizontal='right', vertical='center')
                    cell.number_format = '#,##0.00;[Red](#,##0.00);"-";@'

        h_end_row = h_row_num
        h_tot_row = h_end_row + 1
        ws_snippet.row_dimensions[h_tot_row].height = 24
        ws_snippet.cell(row=h_tot_row, column=2, value='TOTAL').font = font_hub_total

        for c in range(1, len(hub_headers) + 1):
            cell = ws_snippet.cell(row=h_tot_row, column=c)
            cell.fill = fill_total
            cell.border = total_border
            cell.font = font_hub_total

        if not is_formula_version:
            h_totals = {
                5: len(vendor_data),
                6: sum(hs['cnt'] for hs in hub_stats.values()),
                7: sum(hs['tot'] for hs in hub_stats.values()),
                8: sum(hs['buyer'] for hs in hub_stats.values()),
                9: sum(hs['dnu'] for hs in hub_stats.values()),
                10: 0.0,
                11: sum(hs['tot'] for hs in hub_stats.values())
            }
            for c_idx, val in h_totals.items():
                cell = ws_snippet.cell(row=h_tot_row, column=c_idx, value=val)
                cell.number_format = '#,##0' if c_idx in [5, 6] else '#,##0.00;[Red](#,##0.00);"-";@'
                cell.alignment = Alignment(horizontal='right', vertical='center')
        else:
            c5 = ws_snippet.cell(row=h_tot_row, column=5, value="=COUNTA('Vendor Summary'!$B:$B)-2")
            c5.number_format = '#,##0'
            c5.alignment = Alignment(horizontal='right', vertical='center')

            for c_idx in [6, 7, 8, 9, 10, 11]:
                ltr = get_column_letter(c_idx)
                cell = ws_snippet.cell(row=h_tot_row, column=c_idx, value=f'=SUM({ltr}{h_start_row}:{ltr}{h_end_row})')
                cell.number_format = '#,##0' if c_idx == 6 else '#,##0.00;[Red](#,##0.00);"-";@'
                cell.alignment = Alignment(horizontal='right', vertical='center')

        ws_snippet.freeze_panes = 'C5'
        ws_snippet.column_dimensions['A'].width = 24
        ws_snippet.column_dimensions['B'].width = 34
        ws_snippet.column_dimensions['C'].width = 18
        ws_snippet.column_dimensions['D'].width = 24
        ws_snippet.column_dimensions['E'].width = 24
        ws_snippet.column_dimensions['F'].width = 24
        ws_snippet.column_dimensions['G'].width = 22
        ws_snippet.column_dimensions['H'].width = 26
        ws_snippet.column_dimensions['I'].width = 24
        ws_snippet.column_dimensions['J'].width = 20
        ws_snippet.column_dimensions['K'].width = 26

        # =================================================================
        # TAB 2: Vendor Summary
        # =================================================================
        ws_summary = wb.create_sheet(title='Vendor Summary')

        font_title = Font(name='Calibri', size=15, bold=True, color='1F4E78')
        font_subtitle = Font(name='Calibri', size=10, italic=True, color='595959')
        font_header = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
        font_data = Font(name='Calibri', size=10)
        font_total = Font(name='Calibri', size=11, bold=True)

        ws_summary['A1'] = 'Driver Cash Register Pending COD Reconciliation'
        ws_summary['A1'].font = font_title
        mode_label = 'Dynamic Full-Column Excel Formulas Linked to Base Data Sheet' if is_formula_version else 'Hardpasted Static Values (Frozen for Reporting)'
        ws_summary['A2'] = f'Cut-off Date: Runsheets pending as on {cut_off_date} | Cash Register Pending Live Balance: as on {today_str} | {mode_label}'
        ws_summary['A2'].font = font_subtitle

        headers_summary = [
            ('S.No', 'int'),
            ('Dynamics Vendor Name', 'text'),
            ('Vendor PAN', 'text'),
            ('Dynamics HLPL Code', 'text'),
            ('Dynamics NLPL Code', 'text'),
            ('Pending Runsheets Count', 'int'),
            ('Total COD Amount Pending (Rs)', 'currency'),
            ('COD Pending - Driver didn\'t turn up (Rs)', 'currency'),
            ('Hold as per dynamics as on date', 'currency'),
            ('Hub Count', 'int'),
            ('Hub-wise Pending COD Metadata [Hub Name (Rs Pending)]', 'text')
        ]

        header_row = 4
        ws_summary.row_dimensions[header_row].height = 36

        for col_idx, (h_name, _) in enumerate(headers_summary, start=1):
            cell = ws_summary.cell(row=header_row, column=col_idx, value=h_name)
            cell.font = font_header
            if 'Hold as per dynamics' in h_name:
                cell.fill = fill_hold_head
            elif 'Driver didn\'t turn up' in h_name:
                cell.fill = fill_driver_dnu
            else:
                cell.fill = fill_header_navy
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cell.border = thin_border

        sorted_vendors = sorted(vendor_data.items(), key=lambda x: -x[1]['total_pending'])
        row_num = header_row
        data_start = header_row + 1

        for s_no, (vname, d) in enumerate(sorted_vendors, start=1):
            row_num += 1
            r_idx = row_num
            ws_summary.row_dimensions[r_idx].height = 20
            row_fill = fill_zebra if s_no % 2 == 0 else None

            cod_pending = d['total_pending']
            dnu_cod = d['driver_dnu_pending']

            hub_sorted = sorted(d['hubs'].items(), key=lambda x: -x[1])
            hub_meta = "; ".join([f"{h} (Rs {a:,.2f})" for h, a in hub_sorted])

            pan_str = ", ".join(sorted(d['pans'])) if d['pans'] else ""
            hlpl_str = ", ".join(sorted(d['hlpl_codes'])) if d['hlpl_codes'] else ""
            nlpl_str = ", ".join(sorted(d['nlpl_codes'])) if d['nlpl_codes'] else ""

            nc_entry = noncat_master_records.get(pan_str) or {}
            tot_h = nc_entry.get('total_hold') or 0.0
            ops_h = nc_entry.get('ops_hold')
            cod_h = nc_entry.get('cod_hold')
            # Column I strictly takes COD Hold at Payout
            pres_cod_hold = cod_h if (cod_h is not None and cod_h > 0) else (max(tot_h - (ops_h or 0.0), 0.0) if tot_h > 0 else None)

            if is_formula_version:
                f_sno = s_no
                f_vname = vname
                f_pan = f'=IFERROR(VLOOKUP(B{r_idx}, {base_sheet_ref}!$W:$AF, 10, FALSE) & "", "")'
                f_hlpl_code = f'=IFERROR(VLOOKUP(B{r_idx}, {base_sheet_ref}!$W:$X, 2, FALSE) & "", "")'
                f_nlpl_code = f'=IFERROR(VLOOKUP(B{r_idx}, {base_sheet_ref}!$W:$Y, 3, FALSE) & "", "")'
                f_runsheet_cnt = f'=COUNTIF({base_sheet_ref}!$W:$W, B{r_idx})'
                f_total_cod = f'=SUMIF({base_sheet_ref}!$W:$W, B{r_idx}, {base_sheet_ref}!$G:$G)'
                f_dnu_cod = f'=SUMIFS({base_sheet_ref}!$G:$G, {base_sheet_ref}!$W:$W, B{r_idx}, {base_sheet_ref}!$V:$V, "Driver didn\'t turn up")'
                # Formula linking strictly to Col E ('COD Hold at Payout') of Non-Cat Hold Input
                f_hold_input = f'=IFERROR(XLOOKUP(C{r_idx}, \'Non-Cat Hold Input\'!$A:$A, \'Non-Cat Hold Input\'!$E:$E), "")'

                row_values = [
                    f_sno, f_vname, f_pan, f_hlpl_code, f_nlpl_code,
                    f_runsheet_cnt, f_total_cod, f_dnu_cod,
                    f_hold_input,
                    len(d['hubs']), hub_meta
                ]
            else:
                row_values = [
                    s_no, vname, pan_str, hlpl_str, nlpl_str,
                    d['runsheet_count'], cod_pending, dnu_cod,
                    pres_cod_hold,
                    len(d['hubs']), hub_meta
                ]

            for col_idx, (val, (_, vtype)) in enumerate(zip(row_values, headers_summary), start=1):
                cell = ws_summary.cell(row=r_idx, column=col_idx, value=val)
                cell.font = font_data
                cell.border = thin_border
                if row_fill: cell.fill = row_fill

                if vtype == 'currency':
                    cell.alignment = Alignment(horizontal='right', vertical='center')
                    cell.number_format = '#,##0.00;[Red](#,##0.00);"-";@'
                elif vtype == 'int':
                    cell.alignment = Alignment(horizontal='center' if col_idx == 1 else 'right', vertical='center')
                    cell.number_format = '#,##0'
                elif col_idx in [3, 4, 5]:
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                else:
                    cell.alignment = Alignment(horizontal='left', vertical='center')

        data_end = row_num

        row_num += 1
        ws_summary.row_dimensions[row_num].height = 24
        ws_summary.cell(row=row_num, column=2, value='TOTAL').font = font_total

        for c in range(1, len(headers_summary) + 1):
            cell = ws_summary.cell(row=row_num, column=c)
            cell.fill = fill_total
            cell.border = total_border
            cell.font = font_total

        if not is_formula_version:
            sum_totals = {
                6: sum(d['runsheet_count'] for d in vendor_data.values()),
                7: tot_pending,
                8: tot_dnu,
                9: tot_cod_hold_payout
            }
            for col_idx, tot_val in sum_totals.items():
                cell = ws_summary.cell(row=row_num, column=col_idx, value=tot_val)
                cell.number_format = '#,##0' if col_idx == 6 else '#,##0.00;[Red](#,##0.00);"-";@'
                cell.alignment = Alignment(horizontal='right', vertical='center')
        else:
            for col_idx in [6, 7, 8, 9]:
                col_letter = get_column_letter(col_idx)
                cell = ws_summary.cell(row=row_num, column=col_idx, value=f"=SUM({col_letter}{data_start}:{col_letter}{data_end})")
                cell.number_format = '#,##0' if col_idx == 6 else '#,##0.00;[Red](#,##0.00);"-";@'
                cell.alignment = Alignment(horizontal='right', vertical='center')

        ws_summary['I3'] = f"=SUM(I{data_start}:I{data_end})" if is_formula_version else ws_summary.cell(row=row_num, column=9).value
        ws_summary['I3'].font = Font(name='Calibri', size=11, bold=True)
        ws_summary['I3'].number_format = '#,##0.00;[Red](#,##0.00);"-";@'
        ws_summary['I3'].alignment = Alignment(horizontal='right', vertical='center')

        ws_summary.freeze_panes = 'C5'
        ws_summary.auto_filter.ref = f'A4:{get_column_letter(len(headers_summary))}{data_end}'

        for col in ws_summary.columns:
            col_letter = get_column_letter(col[0].column)
            max_len = max(len(str(cell.value or '')) for cell in list(col)[:60] if cell.row >= 4)
            if col_letter in ['B']:
                ws_summary.column_dimensions[col_letter].width = max(max_len + 3, 32)
            elif col_letter in ['G', 'H', 'I']:
                ws_summary.column_dimensions[col_letter].width = 24
            else:
                ws_summary.column_dimensions[col_letter].width = max(max_len + 3, 14)

        # =================================================================
        # TAB 3: Dynamics Hold Tracker (MASTER DASHBOARD)
        # =================================================================
        ws_hold_tracker = wb.create_sheet(title='Dynamics Hold Tracker')
        ws_hold_tracker['A1'] = 'Vendor Dynamics Hold vs Driver COD Hold Tracker'
        ws_hold_tracker['A1'].font = font_title
        ws_hold_tracker['A2'] = f'Cut-off Date: as on {cut_off_date} | Cash Register Pending Live Balance: as on {today_str} | Automatic Release vs Hold Recommendations'
        ws_hold_tracker['A2'].font = font_subtitle

        hold_tracker_headers = [
            ('Dynamics Vendor Name', 'text', fill_header_navy),
            ('Vendor PAN', 'text', fill_header_navy),
            ('Dynamics HLPL Code', 'text', fill_header_navy),
            ('Dynamics NLPL Code', 'text', fill_header_navy),
            ('Total Dynamics Hold', 'currency', fill_hold_head),
            ('Confirmed Ops Hold', 'currency', fill_header_teal),
            ('Last COD Hold', 'currency', fill_driver_dnu),
            ('Current Live COD Pending (Cutoff Status as on Run Date)', 'currency', fill_driver_dnu),
            ('Release Excess Hold to Driver', 'currency', PatternFill(start_color='385723', end_color='385723', fill_type='solid')),
            ('Additional COD Hold Needed', 'currency', PatternFill(start_color='C00000', end_color='C00000', fill_type='solid')),
            ('Action Category', 'text', PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')),
            ('Action Recommended', 'text', PatternFill(start_color='203764', end_color='203764', fill_type='solid'))
        ]
        ht_head_row = 4
        ws_hold_tracker.row_dimensions[ht_head_row].height = 36
        for c_idx, (h_name, _, h_fill) in enumerate(hold_tracker_headers, start=1):
            cell = ws_hold_tracker.cell(row=ht_head_row, column=c_idx, value=h_name)
            cell.font = font_header
            cell.fill = h_fill
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cell.border = thin_border

        ht_row = ht_head_row
        ht_start_row = ht_head_row + 1

        for s_no, (vname, d) in enumerate(sorted_vendors, start=1):
            ht_row += 1
            r_idx = ht_row
            row_fill = fill_zebra if s_no % 2 == 0 else None

            pan_str = ", ".join(sorted(d['pans'])) if d['pans'] else ""
            hlpl_str = ", ".join(sorted(d['hlpl_codes'])) if d['hlpl_codes'] else ""
            nlpl_str = ", ".join(sorted(d['nlpl_codes'])) if d['nlpl_codes'] else ""

            nc = noncat_master_records.get(pan_str) or {}
            tot_h = nc.get('total_hold') or 0.0
            ops_h = nc.get('ops_hold')
            cod_h = nc.get('cod_hold')
            curr_cod = d['driver_dnu_pending']

            if is_formula_version:
                f_vname = vname
                f_pan = f'=IFERROR(VLOOKUP(A{r_idx}, {base_sheet_ref}!$W:$AF, 10, FALSE) & "", "")'
                f_hlpl = f'=IFERROR(VLOOKUP(A{r_idx}, {base_sheet_ref}!$W:$X, 2, FALSE) & "", "")'
                f_nlpl = f'=IFERROR(VLOOKUP(A{r_idx}, {base_sheet_ref}!$W:$Y, 3, FALSE) & "", "")'
                
                f_dyn_hold = f'=IFERROR(XLOOKUP(B{r_idx}, \'Non-Cat Hold Input\'!$A:$A, \'Non-Cat Hold Input\'!$C:$C), 0)'
                f_ops_hold = f'=IFERROR(XLOOKUP(B{r_idx}, \'Non-Cat Hold Input\'!$A:$A, \'Non-Cat Hold Input\'!$D:$D), "")'
                f_last_cod = f'=IF(E{r_idx}=0, 0, IF(AND(F{r_idx}<>"", F{r_idx}>0), MAX(E{r_idx}-F{r_idx}, 0), IF(AND(XLOOKUP(B{r_idx}, \'Non-Cat Hold Input\'!$A:$A, \'Non-Cat Hold Input\'!$E:$E)<>"", XLOOKUP(B{r_idx}, \'Non-Cat Hold Input\'!$A:$A, \'Non-Cat Hold Input\'!$E:$E)>0), XLOOKUP(B{r_idx}, \'Non-Cat Hold Input\'!$A:$A, \'Non-Cat Hold Input\'!$E:$E), E{r_idx})))'
                f_curr_cod = f'=IF(B{r_idx}<>"", SUMIFS(\'Driver Pending runsheets\'!$M:$M, \'Driver Pending runsheets\'!$I:$I, B{r_idx}), SUMIFS(\'Driver Pending runsheets\'!$M:$M, \'Driver Pending runsheets\'!$H:$H, A{r_idx}))'
                f_release = f'=IF(G{r_idx}>H{r_idx}, G{r_idx}-H{r_idx}, 0)'
                f_add_hold = f'=IF(H{r_idx}>G{r_idx}, H{r_idx}-G{r_idx}, 0)'
                f_category = f'=IF(E{r_idx}=0, IF(H{r_idx}>0, "Hold Required in Next Payout", "Clean - No Hold Needed"), IF(I{r_idx}>0, "Action: Release to Driver (COD Cleared)", IF(J{r_idx}>0, "Alert: Fresh COD Pending - Increase Hold", "Hold Fully Backed by COD")))'
                f_action = f'=IF(E{r_idx}=0, IF(H{r_idx}>0, "Hold Required in Next Payout: " & TEXT(H{r_idx}, "₹#,##0"), "Clean - No Hold Needed"), IF(I{r_idx}>0, "Action: Release " & TEXT(I{r_idx}, "₹#,##0") & " to Driver (COD Cleared)", IF(J{r_idx}>0, "Alert: Fresh COD Pending (+" & TEXT(J{r_idx}, "₹#,##0") & ") - Increase Hold", "Hold Fully Backed by COD")))'

                ht_row_vals = [f_vname, f_pan, f_hlpl, f_nlpl, f_dyn_hold, f_ops_hold, f_last_cod, f_curr_cod, f_release, f_add_hold, f_category, f_action]
            else:
                calc_last_cod = cod_h if (cod_h is not None and cod_h > 0) else (max(tot_h - (ops_h or 0.0), 0.0) if tot_h > 0 else 0.0)
                calc_release = max(calc_last_cod - curr_cod, 0.0) if calc_last_cod > curr_cod else 0.0
                calc_add_hold = max(curr_cod - calc_last_cod, 0.0) if curr_cod > calc_last_cod else 0.0
                if tot_h == 0:
                    category_str = "Hold Required in Next Payout" if curr_cod > 0 else "Clean - No Hold Needed"
                    action_str = f"Hold Required in Next Payout: ₹{curr_cod:,.0f}" if curr_cod > 0 else "Clean - No Hold Needed"
                elif calc_release > 0:
                    category_str = "Action: Release to Driver (COD Cleared)"
                    action_str = f"Action: Release ₹{calc_release:,.0f} to Driver (COD Cleared)"
                elif calc_add_hold > 0:
                    category_str = "Alert: Fresh COD Pending - Increase Hold"
                    action_str = f"Alert: Fresh COD Pending (+₹{calc_add_hold:,.0f}) - Increase Hold"
                else:
                    category_str = "Hold Fully Backed by COD"
                    action_str = "Hold Fully Backed by COD"

                ht_row_vals = [vname, pan_str, hlpl_str, nlpl_str, tot_h, ops_h, calc_last_cod, curr_cod, calc_release, calc_add_hold, category_str, action_str]

            for c_idx, val in enumerate(ht_row_vals, start=1):
                cell = ws_hold_tracker.cell(row=r_idx, column=c_idx, value=val)
                cell.font = font_data
                cell.border = thin_border
                if row_fill: cell.fill = row_fill

                if c_idx in [5, 6, 7, 8, 9, 10]:
                    cell.alignment = Alignment(horizontal='right', vertical='center')
                    cell.number_format = '#,##0.00;[Red](#,##0.00);"-";@'
                elif c_idx in [2, 3, 4]:
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                else:
                    cell.alignment = Alignment(horizontal='left', vertical='center')

        ht_end_row = ht_row
        ht_tot_row = ht_end_row + 1
        ws_hold_tracker.row_dimensions[ht_tot_row].height = 24
        ws_hold_tracker.cell(row=ht_tot_row, column=1, value='TOTAL').font = font_total

        for c in range(1, len(hold_tracker_headers) + 1):
            cell = ws_hold_tracker.cell(row=ht_tot_row, column=c)
            cell.fill = fill_total
            cell.border = total_border
            cell.font = font_total

        if not is_formula_version:
            sum_dyn = sum(nc.get('total_hold', 0.0) for nc in noncat_master_records.values())
            sum_ops = sum(nc.get('ops_hold', 0.0) for nc in noncat_master_records.values() if nc.get('ops_hold'))
            sum_cod_h = tot_cod_hold_payout
            sum_release = 0.0
            sum_addl = 0.0
            for vname, d in vendor_data.items():
                pan_str = ", ".join(sorted(d['pans'])) if d['pans'] else ""
                nc = noncat_master_records.get(pan_str) or {}
                tot_h = nc.get('total_hold') or 0.0
                ops_h = nc.get('ops_hold')
                cod_h = nc.get('cod_hold')
                curr_cod = d['driver_dnu_pending']
                l_cod = cod_h if (cod_h is not None and cod_h > 0) else (max(tot_h - (ops_h or 0.0), 0.0) if tot_h > 0 else 0.0)
                if l_cod > curr_cod: sum_release += (l_cod - curr_cod)
                if curr_cod > l_cod: sum_addl += (curr_cod - l_cod)

            tot_mapping = {
                5: sum_dyn,
                6: sum_ops,
                7: sum_cod_h,
                8: tot_dnu,
                9: sum_release,
                10: sum_addl
            }
            for col_idx, tot_val in tot_mapping.items():
                cell = ws_hold_tracker.cell(row=ht_tot_row, column=col_idx, value=tot_val)
                cell.number_format = '#,##0.00;[Red](#,##0.00);"-";@'
                cell.alignment = Alignment(horizontal='right', vertical='center')
        else:
            for c_idx in [5, 6, 7, 8, 9, 10]:
                ltr = get_column_letter(c_idx)
                cell = ws_hold_tracker.cell(row=ht_tot_row, column=c_idx, value=f"=SUM({ltr}{ht_start_row}:{ltr}{ht_end_row})")
                cell.number_format = '#,##0.00;[Red](#,##0.00);"-";@'
                cell.alignment = Alignment(horizontal='right', vertical='center')

        ws_hold_tracker.freeze_panes = 'C5'
        ws_hold_tracker.auto_filter.ref = f'A4:{get_column_letter(len(hold_tracker_headers))}{ht_end_row}'

        ws_hold_tracker.column_dimensions['A'].width = 34
        ws_hold_tracker.column_dimensions['B'].width = 18
        ws_hold_tracker.column_dimensions['C'].width = 16
        ws_hold_tracker.column_dimensions['D'].width = 16
        ws_hold_tracker.column_dimensions['E'].width = 24
        ws_hold_tracker.column_dimensions['F'].width = 22
        ws_hold_tracker.column_dimensions['G'].width = 22
        ws_hold_tracker.column_dimensions['H'].width = 32
        ws_hold_tracker.column_dimensions['I'].width = 28
        ws_hold_tracker.column_dimensions['J'].width = 26
        ws_hold_tracker.column_dimensions['K'].width = 38
        ws_hold_tracker.column_dimensions['L'].width = 48

        # =================================================================
        # TAB 4: Non-Cat Hold Input (DEDICATED INPUT SHEET FOR NON-CAT)
        # =================================================================
        ws_input = wb.create_sheet(title='Non-Cat Hold Input')

        input_headers = [
            'Vendor PAN',
            'Dynamics Vendor Name',
            'Total Dynamics Hold as on date',
            'Confirmed Ops Hold (Damage/Shortage/Penalty)',
            'COD Hold at Payout',
            'Payout Cycle / Notes'
        ]
        ws_input.row_dimensions[1].height = 28
        for c_idx, h in enumerate(input_headers, start=1):
            cell = ws_input.cell(row=1, column=c_idx, value=h)
            cell.font = font_header
            cell.fill = fill_input_head
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cell.border = thin_border

        in_row = 1
        for s_no, (vname, d) in enumerate(sorted_vendors, start=1):
            pan_str = ", ".join(sorted(d['pans'])) if d['pans'] else ""
            if not pan_str: continue

            nc = noncat_master_records.get(pan_str) or {}
            tot_h = nc.get('total_hold')
            ops_h = nc.get('ops_hold')
            cod_h = nc.get('cod_hold')
            notes = nc.get('notes', '')

            if tot_h or d['driver_dnu_pending'] > 0:
                in_row += 1
                ws_input.row_dimensions[in_row].height = 20
                row_vals = [pan_str, vname, tot_h, ops_h, cod_h, notes]
                for c_idx, val in enumerate(row_vals, start=1):
                    cell = ws_input.cell(row=in_row, column=c_idx, value=val)
                    cell.font = font_data
                    cell.border = thin_border
                    if c_idx in [3, 4, 5]:
                        cell.alignment = Alignment(horizontal='right', vertical='center')
                        cell.number_format = '#,##0.00;[Red](#,##0.00);"-";@'
                    elif c_idx == 1:
                        cell.alignment = Alignment(horizontal='center', vertical='center')
                    else:
                        cell.alignment = Alignment(horizontal='left', vertical='center')

        ws_input.freeze_panes = 'C2'
        ws_input.auto_filter.ref = f'A1:{get_column_letter(len(input_headers))}{in_row}'
        ws_input.column_dimensions['A'].width = 18
        ws_input.column_dimensions['B'].width = 34
        ws_input.column_dimensions['C'].width = 28
        ws_input.column_dimensions['D'].width = 32
        ws_input.column_dimensions['E'].width = 24
        ws_input.column_dimensions['F'].width = 28

        # =================================================================
        # TAB 5: Driver Pending runsheets
        # =================================================================
        ws_held = wb.create_sheet(title='Driver Pending runsheets')

        font_held_header = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
        font_held_data = Font(name='Calibri', size=10)
        font_held_total = Font(name='Calibri', size=11, bold=True)
        fill_held_header = PatternFill(start_color='1E4D2B', end_color='1E4D2B', fill_type='solid')
        fill_held_amount_head = PatternFill(start_color='276A3C', end_color='276A3C', fill_type='solid')
        fill_held_total = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')

        headers_held = [
            ('S.No', 'int'),
            ('Runsheet ID', 'text'),
            ('Effective Date', 'date'),
            ('Period Bucket', 'text'),
            ('Hub Name', 'text'),
            ('Hub City', 'text'),
            ('Hub Type', 'text'),
            ('Dynamics Vendor Name', 'text'),
            ('Vendor PAN', 'text'),
            ('Dynamics HLPL Code', 'text'),
            ('Dynamics NLPL Code', 'text'),
            ('Remarks', 'text'),
            ('Runsheet Expected COD (Rs)', 'currency'),
            ('Forward Attempt Vendor', 'text'),
            ('Delivery Executive', 'text'),
            ('Vehicle Number', 'text')
        ]

        ws_held.row_dimensions[1].height = 30
        for col_idx, (h_name, _) in enumerate(headers_held, start=1):
            cell = ws_held.cell(row=1, column=col_idx, value=h_name)
            cell.font = font_held_header
            cell.fill = fill_held_amount_head if col_idx == 13 else fill_held_header
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center' if col_idx not in [2, 5, 8] else 'left', vertical='center', wrap_text=True)

        for s_no, hr in enumerate(held_runsheets, start=1):
            r_idx = s_no + 1
            ws_held.row_dimensions[r_idx].height = 20
            row_fill = fill_zebra if s_no % 2 == 0 else None

            row_vals = [
                s_no, hr['rs_no'], hr['dt'], hr['period'], hr['hub_name'],
                hr['hub_city'], hr['hub_type'], hr['vname'], hr['pan'],
                hr['hlpl_code'], hr['nlpl_code'], hr['remarks'], hr['amt'],
                hr['fwd_vendor'], hr['del_exec'], hr['veh_no']
            ]

            for col_idx, (val, (_, vtype)) in enumerate(zip(row_vals, headers_held), start=1):
                cell = ws_held.cell(row=r_idx, column=col_idx, value=val)
                cell.font = font_held_data
                cell.border = thin_border
                if row_fill: cell.fill = row_fill

                if vtype == 'currency':
                    cell.alignment = Alignment(horizontal='right', vertical='center')
                    cell.number_format = '#,##0.00;[Red](#,##0.00);"-";@'
                elif vtype == 'int':
                    cell.alignment = Alignment(horizontal='center' if col_idx == 1 else 'right', vertical='center')
                    cell.number_format = '#,##0'
                elif col_idx in [3, 7, 9, 10, 11]:
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                else:
                    cell.alignment = Alignment(horizontal='left', vertical='center')

        held_end_row = len(held_runsheets) + 1
        held_tot_row = held_end_row + 1
        ws_held.row_dimensions[held_tot_row].height = 26
        ws_held.cell(row=held_tot_row, column=2, value='TOTAL').font = font_held_total

        for c in range(1, len(headers_held) + 1):
            cell = ws_held.cell(row=held_tot_row, column=c)
            cell.fill = fill_held_total
            cell.border = total_border
            cell.font = font_held_total

        if not is_formula_version:
            c1 = ws_held.cell(row=held_tot_row, column=1, value=len(held_runsheets))
            c1.number_format = '#,##0'
            c1.alignment = Alignment(horizontal='center', vertical='center')
            c13 = ws_held.cell(row=held_tot_row, column=13, value=sum(hr['amt'] for hr in held_runsheets))
            c13.number_format = '#,##0.00;[Red](#,##0.00);"-";@'
            c13.alignment = Alignment(horizontal='right', vertical='center')
        else:
            c1 = ws_held.cell(row=held_tot_row, column=1, value=f'=COUNTA(B2:B{held_end_row})')
            c1.number_format = '#,##0'
            c1.alignment = Alignment(horizontal='center', vertical='center')
            c13 = ws_held.cell(row=held_tot_row, column=13, value=f'=SUM(M2:M{held_end_row})')
            c13.number_format = '#,##0.00;[Red](#,##0.00);"-";@'
            c13.alignment = Alignment(horizontal='right', vertical='center')

        ws_held.freeze_panes = 'C2'
        ws_held.auto_filter.ref = f'A1:{get_column_letter(len(headers_held))}{held_end_row}'

        for col in ws_held.columns:
            col_letter = get_column_letter(col[0].column)
            max_len = max(len(str(cell.value or '')) for cell in list(col)[:60] if cell.row >= 1)
            if col_letter in ['E', 'H', 'N']:
                ws_held.column_dimensions[col_letter].width = max(max_len + 3, 30)
            elif col_letter in ['M']:
                ws_held.column_dimensions[col_letter].width = 24
            elif col_letter in ['A', 'D', 'G', 'I', 'J', 'K']:
                ws_held.column_dimensions[col_letter].width = max(max_len + 3, 16)
            else:
                ws_held.column_dimensions[col_letter].width = max(max_len + 3, 18)

        # =================================================================
        # TAB 6: Buyer Pending runsheets
        # =================================================================
        ws_buyer = wb.create_sheet(title='Buyer Pending runsheets')
        fill_buyer_header = PatternFill(start_color='7030A0', end_color='7030A0', fill_type='solid')
        fill_buyer_amt = PatternFill(start_color='4C1B70', end_color='4C1B70', fill_type='solid')

        ws_buyer.row_dimensions[1].height = 30
        for col_idx, (h_name, _) in enumerate(headers_held, start=1):
            cell = ws_buyer.cell(row=1, column=col_idx, value=h_name)
            cell.font = font_held_header
            cell.fill = fill_buyer_amt if col_idx == 13 else fill_buyer_header
            cell.border = thin_border
            cell.alignment = Alignment(horizontal='center' if col_idx not in [2, 5, 8] else 'left', vertical='center', wrap_text=True)

        for s_no, br in enumerate(buyer_runsheets, start=1):
            r_idx = s_no + 1
            ws_buyer.row_dimensions[r_idx].height = 20
            row_fill = fill_zebra if s_no % 2 == 0 else None

            row_vals = [
                s_no, br['rs_no'], br['dt'], br['period'], br['hub_name'],
                br['hub_city'], br['hub_type'], br['vname'], br['pan'],
                br['hlpl_code'], br['nlpl_code'], br['remarks'], br['amt'],
                br['fwd_vendor'], br['del_exec'], br['veh_no']
            ]

            for col_idx, (val, (_, vtype)) in enumerate(zip(row_vals, headers_held), start=1):
                cell = ws_buyer.cell(row=r_idx, column=col_idx, value=val)
                cell.font = font_held_data
                cell.border = thin_border
                if row_fill: cell.fill = row_fill

                if vtype == 'currency':
                    cell.alignment = Alignment(horizontal='right', vertical='center')
                    cell.number_format = '#,##0.00;[Red](#,##0.00);"-";@'
                elif vtype == 'int':
                    cell.alignment = Alignment(horizontal='center' if col_idx == 1 else 'right', vertical='center')
                    cell.number_format = '#,##0'
                elif col_idx in [3, 7, 9, 10, 11]:
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                else:
                    cell.alignment = Alignment(horizontal='left', vertical='center')

        buyer_end_row = len(buyer_runsheets) + 1
        buyer_tot_row = buyer_end_row + 1
        ws_buyer.row_dimensions[buyer_tot_row].height = 26
        ws_buyer.cell(row=buyer_tot_row, column=2, value='TOTAL').font = font_held_total

        for c in range(1, len(headers_held) + 1):
            cell = ws_buyer.cell(row=buyer_tot_row, column=c)
            cell.fill = fill_held_total
            cell.border = total_border
            cell.font = font_held_total

        if not is_formula_version:
            c1 = ws_buyer.cell(row=buyer_tot_row, column=1, value=len(buyer_runsheets))
            c1.number_format = '#,##0'
            c1.alignment = Alignment(horizontal='center', vertical='center')
            c13 = ws_buyer.cell(row=buyer_tot_row, column=13, value=sum(br['amt'] for br in buyer_runsheets))
            c13.number_format = '#,##0.00;[Red](#,##0.00);"-";@'
            c13.alignment = Alignment(horizontal='right', vertical='center')
        else:
            c1 = ws_buyer.cell(row=buyer_tot_row, column=1, value=f'=COUNTA(B2:B{buyer_end_row})')
            c1.number_format = '#,##0'
            c1.alignment = Alignment(horizontal='center', vertical='center')
            c13 = ws_buyer.cell(row=buyer_tot_row, column=13, value=f'=SUM(M2:M{buyer_end_row})')
            c13.number_format = '#,##0.00;[Red](#,##0.00);"-";@'
            c13.alignment = Alignment(horizontal='right', vertical='center')

        ws_buyer.freeze_panes = 'C2'
        ws_buyer.auto_filter.ref = f'A1:{get_column_letter(len(headers_held))}{buyer_end_row}'

        for col in ws_buyer.columns:
            col_letter = get_column_letter(col[0].column)
            max_len = max(len(str(cell.value or '')) for cell in list(col)[:60] if cell.row >= 1)
            if col_letter in ['E', 'H', 'N']:
                ws_buyer.column_dimensions[col_letter].width = max(max_len + 3, 30)
            elif col_letter in ['M']:
                ws_buyer.column_dimensions[col_letter].width = 24
            elif col_letter in ['A', 'D', 'G', 'I', 'J', 'K']:
                ws_buyer.column_dimensions[col_letter].width = max(max_len + 3, 16)
            else:
                ws_buyer.column_dimensions[col_letter].width = max(max_len + 3, 18)

        # =================================================================
        # TAB 7: Base Data Sheet
        # =================================================================
        ws_base = wb.create_sheet(title=base_sheet_title)
        ws_base.row_dimensions[1].height = 26
        for col_idx, col_name in enumerate(fieldnames, start=1):
            cell = ws_base.cell(row=1, column=col_idx, value=col_name)
            cell.font = font_header
            cell.fill = fill_header_blue
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

        numeric_cols = {'expected_in_rs', 'actual_in_rs', 'billable_amount_in_rs', 'total_bill_amount_in_rs', 
                        'dynamics_hlpl_open_balance', 'dynamics_nlpl_open_balance', 'dynamics_vendor_open_balance'}

        for row_idx, r in enumerate(filtered_rows, start=2):
            ws_base.row_dimensions[row_idx].height = 18
            for col_idx, col_name in enumerate(fieldnames, start=1):
                raw_val = r.get(col_name)
                cell = ws_base.cell(row=row_idx, column=col_idx)
                cell.font = font_data
                if col_name in numeric_cols and raw_val:
                    try:
                        val_num = float(raw_val)
                        cell.value = val_num
                        cell.number_format = '#,##0.00;[Red](#,##0.00);"-";@'
                        cell.alignment = Alignment(horizontal='right', vertical='center')
                    except ValueError:
                        cell.value = raw_val
                        cell.alignment = Alignment(horizontal='left', vertical='center')
                else:
                    cell.value = raw_val
                    cell.alignment = Alignment(horizontal='left', vertical='center')

        ws_base.freeze_panes = 'B2'
        ws_base.auto_filter.ref = f'A1:{get_column_letter(len(fieldnames))}{len(filtered_rows)+1}'

        for col in list(ws_base.columns)[:15]:
            col_letter = get_column_letter(col[0].column)
            max_len = max(len(str(cell.value or '')) for cell in list(col)[:40] if cell.row >= 1)
            ws_base.column_dimensions[col_letter].width = min(max(max_len + 3, 14), 40)

        return wb

    print("\nGenerating Hardpasted Numbers Workbook (Values)...")
    wb_values = build_workbook(is_formula_version=False)

    print("Generating Live Formulas Workbook (Full-Column References)...")
    wb_formulas = build_workbook(is_formula_version=True)

    def safe_save(wb, target_path, label="Report"):
        try:
            wb.save(target_path)
            print(f"[SUCCESS] {label:<28}: {target_path}")
            return target_path
        except PermissionError:
            base, ext = os.path.splitext(target_path)
            fallback = f"{base} (New){ext}"
            print(f"[INFO] {label} locked by Excel: {os.path.basename(target_path)} -> Saving to fallback")
            wb.save(fallback)
            print(f"[SUCCESS] {label:<28} (Fallback): {fallback}")
            return fallback

    std_values_name = "cash_register_pending.xlsx"
    std_formula_name = "cash_register_pending_Live_Formulas.xlsx"

    out_values = os.path.join(output_dir, std_values_name)
    out_formula = os.path.join(output_dir, std_formula_name)
    safe_save(wb_values, out_values, "Local Output (Values)")
    safe_save(wb_formulas, out_formula, "Local Output (Formulas)")

    if onedrive_dir and os.path.exists(onedrive_dir):
        ar_values = os.path.join(onedrive_dir, std_values_name)
        ar_formula = os.path.join(onedrive_dir, std_formula_name)
        safe_save(wb_values, ar_values, "AR Primary Report (Values)")
        safe_save(wb_formulas, ar_formula, "AR Formula Report (Formulas)")

    print("\nSummary Metrics:")
    print(f"  Total Pending COD                    : Rs {tot_pending:,.2f}")
    print(f"  Driver Pendency Runsheets Identified : {len(held_runsheets):,} runsheets (Rs {tot_dnu:,.2f})")
    print(f"  Buyer Pendency Runsheets Identified  : {len(buyer_runsheets):,} runsheets (Rs {tot_buyer:,.2f})")
    print(f"  Total COD Hold at Payout             : Rs {tot_cod_hold_payout:,.2f}")
    print("=" * 70)

if __name__ == '__main__':
    parser = argparse.ArgumentParser(description="Driver Cash Register Pending COD Reconciliation")
    parser.add_argument('--input-file', '-i', help="Path to input file (.xlsx or .csv)")
    parser.add_argument('--cut-off-date', '-c', help="Cut-off date YYYY-MM-DD")
    parser.add_argument('--output-dir', '-o', default=OUTPUT_DIR, help="Local output directory")
    args = parser.parse_args()

    cut_off_date = args.cut_off_date
    if not cut_off_date:
        cut_off_date = prompt_for_cut_off_date()

    input_file = args.input_file or find_latest_input_file()
    run_reconciliation(input_file, cut_off_date, args.output_dir)
