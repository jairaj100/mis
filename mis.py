#@title MIS-Report : Jairaj Ispat Ltd {display-mode: "form"}
import io
import re
import math
import base64
import warnings
import datetime
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import ipywidgets as widgets
from IPython.display import display, HTML, clear_output
from google.colab import files

warnings.filterwarnings("ignore")

# =========================================================
# 0. UPLOAD MAIN EXCEL FILE (Issue.xlsx)
# =========================================================
print("Select Issue.xlsx containing 'Material_Issue_Report':")
uploaded = files.upload()
clear_output(wait=True)

EXCEL_BYTES = None
SOURCE_SHEET = 'Material_Issue_Report'
latest_report_bytes = None
latest_report_filename = "MIS_Report_Output.xlsx"

def _validate_issue_upload(uploaded_dict):
    if not uploaded_dict:
        return None, "No file uploaded. Please upload the 'Issue' Excel sheet (e.g., Issue.xlsx) containing 'Material_Issue_Report'."
    fname, fbytes = next(iter(uploaded_dict.items()))
    if 'ISSUE' not in str(fname or '').upper():
        return None, f"Invalid main file '{fname}'. Please upload the 'Issue' Excel sheet (filename should contain 'Issue')."
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = openpyxl.load_workbook(io.BytesIO(fbytes), read_only=True)
        sheets = wb.sheetnames
        wb.close()
    except Exception as exc:
        return None, f"Could not read '{fname}' as an Excel file ({exc}). Please upload a valid 'Issue' Excel sheet."
    if SOURCE_SHEET not in sheets:
        return None, f"'{fname}' does not contain sheet '{SOURCE_SHEET}'. Please upload the 'Issue' Excel sheet."
    return bytes(fbytes), None

EXCEL_BYTES, _issue_err = _validate_issue_upload(uploaded)

if _issue_err:
    display(HTML(f"""
    <div style="margin:12px 0;padding:14px 18px;background:#fef2f2;border:1.5px solid #dc2626;border-radius:12px;color:#991b1b;font-family:'Segoe UI',Arial,sans-serif;max-width:760px;">
        <div style="font-size:15px;font-weight:700;margin-bottom:6px;">Error: Issue Excel Sheet Required</div>
        <div style="font-size:13.5px;">{_issue_err}</div>
        <div style="font-size:13px;margin-top:8px;color:#7f1d1d;"><b>Suggestion:</b> Re-run this cell and upload the <b>Issue</b> Excel file (e.g., <code>Issue.xlsx</code>) before opening the form.</div>
    </div>
    """))
else:
    # =========================================================
    # 1. HELPER FUNCTIONS
    # =========================================================
    def normalize(v):
        return str("" if v is None else v).strip().upper()

    def to_number(v):
        if v is None or v == '' or isinstance(v, (datetime.date, datetime.datetime)):
            return 0.0
        if isinstance(v, (int, float)):
            return float(v) if math.isfinite(v) else 0.0

        s = str(v).strip()
        if not s or s == '-':
            return 0.0

        neg = False
        if re.match(r'^\(.*\)$', s):
            neg = True
            s = s[1:-1]

        s = re.sub(r'[₹$€£¥\s\u00A0,\']', '', s)
        s = re.sub(r'[^\d.\-+eE]', '', s)
        if not s or s in ('-', '.', '-.'):
            return 0.0

        try:
            n = float(s)
            if not math.isfinite(n):
                n = 0.0
        except ValueError:
            m = re.search(r'-?\d+(?:\.\d+)?', s)
            n = float(m.group(0)) if m else 0.0

        return -abs(n) if neg else n

    def fmt_inr(num, decimals=2):
        if num is None or not isinstance(num, (int, float)) or not math.isfinite(num):
            return ""
        sign = "-" if num < 0 else ""
        val = abs(float(num))
        if decimals > 0:
            formatted = f"{val:.{decimals}f}"
            int_part, dec_part = formatted.split(".")
            dec_suffix = f".{dec_part}"
        else:
            int_part = f"{round(val)}"
            dec_suffix = ""

        if len(int_part) <= 3:
            grouped = int_part
        else:
            last3 = int_part[-3:]
            rem = int_part[:-3]
            rem_groups = []
            while len(rem) > 2:
                rem_groups.append(rem[-2:])
                rem = rem[:-2]
            if rem:
                rem_groups.append(rem)
            rem_groups.reverse()
            grouped = ",".join(rem_groups) + "," + last3

        return f"{sign}{grouped}{dec_suffix}"

    def fmt_dd_mmm_yy(d):
        if isinstance(d, (datetime.date, datetime.datetime)):
            return d.strftime("%d-%b-%y")
        return str(d or "")

    def parse_date(v):
        if not v:
            return None
        if isinstance(v, datetime.datetime):
            return v.date()
        if isinstance(v, datetime.date):
            return v

        s = str(v).strip()
        if not s:
            return None

        months = {
            'jan': 1, 'feb': 2, 'mar': 3, 'apr': 4, 'may': 5, 'jun': 6,
            'jul': 7, 'aug': 8, 'sep': 9, 'oct': 10, 'nov': 11, 'dec': 12
        }
        m = re.match(r'^(\d{1,2})[-\/\s]([A-Za-z]{3,})[-\/\s](\d{2,4})$', s)
        if m:
            day = int(m.group(1))
            mon = months.get(m.group(2)[:3].lower())
            year = int(m.group(3))
            if year < 100:
                year += 2000 if year < 50 else 1900
            if mon:
                try:
                    return datetime.date(year, mon, day)
                except ValueError:
                    return None

        parsed = pd.to_datetime(s, dayfirst=True, errors='coerce')
        return parsed.date() if pd.notna(parsed) else None

    def in_period(d, p_from, p_to):
        if not d or (not p_from and not p_to):
            return False
        if p_from and d < p_from:
            return False
        if p_to and d > p_to:
            return False
        return True

    def get_divn_from_docno(doc_no):
        s = normalize(doc_no)
        if not s:
            return ''
        first_char = s[0]
        if first_char == 'R':
            return 'RMD'
        elif first_char == 'F':
            return 'FD'
        elif first_char == 'B':
            return 'BELLARY'
        return ''

    def get_divn_prefix(divn_choice):
        d = normalize(divn_choice)
        if d == 'RMD':
            return 'R'
        elif d == 'FD':
            return 'F'
        elif d == 'BELLARY':
            return 'B'
        return d[:1]

    def validate_mis_divn_match(divn_choice, sort_by):
        d = normalize(divn_choice)
        if sort_by == 'R_MIS' and d != 'RMD':
            raise ValueError(f"Mismatch error: R-Mis requires Divn = RMD (selected: {divn_choice}).")
        if sort_by == 'F_MIS' and d != 'FD':
            raise ValueError(f"Mismatch error: F-Mis requires Divn = FD (selected: {divn_choice}).")

    def extract_upload_bytes(file_widget):
        if file_widget is None:
            return None, None
        val = file_widget.value
        if not val:
            return None, None
        if isinstance(val, dict):
            first_name, first_meta = next(iter(val.items()))
            content = first_meta.get('content') if isinstance(first_meta, dict) else first_meta
            return bytes(content), first_name
        if isinstance(val, (list, tuple)) and len(val) > 0:
            item = val[0]
            if isinstance(item, dict):
                name = item.get('name', 'uploaded.xlsx')
                content = item.get('content')
                return bytes(content), name
            name = getattr(item, 'name', 'uploaded.xlsx')
            content = getattr(item, 'content', None)
            if content is not None:
                return bytes(content), name
        return None, None

    def validate_mis_trial_files(divn_choice, sort_by, mis_name, trial_bytes, trial_name, p_trial_bytes, p_trial_name, show_more):
        d = normalize(divn_choice)
        mis_u = normalize(mis_name)

        if d == 'FD':
            if sort_by == 'F_MIS' and 'FMIS' not in mis_u:
                raise ValueError(f"For FD, the Mis file must be 'FMis' only (uploaded: '{mis_name}'). Suggestion: upload an FMis Excel file.")
            if trial_bytes and 'TFD' not in normalize(trial_name):
                raise ValueError(f"For FD, the Trial Excel file must be 'TFD' only (uploaded: '{trial_name}').")
            valid_p_trial = (p_trial_bytes if (show_more and p_trial_bytes and 'P-TFD' in normalize(p_trial_name)) else None)
            return valid_p_trial

        if d == 'RMD':
            if sort_by == 'R_MIS' and 'RMIS' not in mis_u:
                raise ValueError(f"For RMD, the Mis file must be 'RMis' only (uploaded: '{mis_name}'). Suggestion: upload an RMis Excel file.")
            if trial_bytes and 'TRMD' not in normalize(trial_name):
                raise ValueError(f"For RMD, the Trial Excel file must be 'TRMD' only (uploaded: '{trial_name}').")
            valid_p_trial = (p_trial_bytes if (show_more and p_trial_bytes and 'P-TRMD' in normalize(p_trial_name)) else None)
            return valid_p_trial

        return p_trial_bytes if show_more else None

    def load_trial_map(trial_bytes):
        t_map = {}
        if not trial_bytes:
            return t_map
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            trial_wb = openpyxl.load_workbook(io.BytesIO(trial_bytes), data_only=True)
        trial_ws = trial_wb['Trial'] if 'Trial' in trial_wb.sheetnames else trial_wb[trial_wb.sheetnames[0]]
        if trial_ws.max_row >= 7:
            for r in range(7, trial_ws.max_row + 1):
                code = normalize(trial_ws.cell(row=r, column=2).value)
                if not code:
                    continue
                val = to_number(trial_ws.cell(row=r, column=5).value)
                t_map[code] = t_map.get(code, 0.0) + val
        return t_map

    # =========================================================
    # 2A. R-MIS / F-MIS APPS SCRIPT PORT (updateListSummary + Prev)
    # =========================================================
    FMIS_SUBTOTAL_RULES = {
        11: [8, 9, 10],
        23: list(range(14, 23)),
        25: [23, 24],
        29: [27, 28],
        38: list(range(32, 38)),
        43: [41, 42],
        63: list(range(47, 63)),
        76: list(range(66, 76)),
        81: [79, 80],
        86: [84, 85],
        90: [88, 89],
        92: [90, 91],
        96: [94, 95],
        103: list(range(99, 103)),
        109: [106, 107, 108],
        111: [109, 110],
        119: list(range(114, 119)),
        122: [119, 120, 121],
        128: [125, 126, 127],
        131: [128, 129, 130],
        143: list(range(134, 143)),
        168: list(range(146, 168)),
        181: list(range(171, 181)),
        188: list(range(184, 188)),
        205: list(range(193, 205)),
        207: [
            11, 25, 29, 38, 43, 63, 76, 81, 86, 92, 96,
            103, 111, 122, 131, 143, 168, 181, 188, 205,
        ],
    }

    # Heading rows in FMis B-column (blank Qty/Value/Rate/P-Value/P-Rate/Diff + bold)
    FMIS_HEADING_ROWS = {
        7, 13, 31, 45, 46, 65, 78, 83, 98, 105, 113, 124, 133, 145, 170, 183, 192
    }

    # Blank E, F, G cells in downloaded FD-FMis Excel sheet (plus F1 = None)
    FMIS_BLANK_EFG_ROWS = {
        12, 26, 30, 39, 44, 64, 77, 82, 87, 93, 97, 104, 112, 123,
        132, 144, 169, 182, 189, 191, 206, 208, 209, 210
    }

    K_CODE_RE = re.compile(r'\bK([1-9]|[1-9][0-9]|1[0-1][0-9]|120)\b')

    def item_matches(raw_item, prefix):
        item = normalize(raw_item)
        code = normalize(prefix)
        if not item or not code or not item.startswith(code):
            return False
        return len(item) == len(code) or item[len(code)] == '-'

    def get_code_lists(input_str):
        codes = [normalize(c) for c in str(input_str or '').split(';') if normalize(c) != '']
        include, seen_inc = [], set()
        exclude, seen_exc = [], set()
        for c in codes:
            if c.startswith('N:'):
                ex = normalize(c[2:])
                if ex and ex not in seen_exc:
                    seen_exc.add(ex)
                    exclude.append(ex)
            else:
                if c not in seen_inc:
                    seen_inc.add(c)
                    include.append(c)
        return {'include': include, 'exclude': exclude}

    def _is_coal_freight_record(rec):
        desc = normalize(rec.get('extra'))
        item = normalize(rec.get('item'))
        cc = normalize(rec.get('cc'))
        combined = f"{desc} {item} {cc}"
        has_coal = 'COAL' in combined
        has_frt = bool(re.search(r'\b(FRT|FREIGHT)\b', combined))
        return has_coal and has_frt

    def _compute_list_period_values(list_ws, period_records, production, trial_map, use_trial, skip_rows):
        special_ccs = {"RD-125", "RD-130", "RD-102", "RD-105", "RD-106"}
        roll_ccs = {"RD-32", "RD-96", "RD-95"}
        special_item_prefix = "P016-1602-001"
        included_raw_indices = set()
        grand_raw_value = sum(rec['value'] for rec in period_records)

        project_totals = {cc: {'qty': 0.0, 'value': 0.0} for cc in special_ccs}
        for rec in period_records:
            if rec['cc'] in special_ccs:
                project_totals[rec['cc']]['qty'] += rec['qty']
                project_totals[rec['cc']]['value'] += rec['value']

        total_rolls_val = 0.0
        coal_freight_val = 0.0
        for rec in period_records:
            if rec['cc'] not in special_ccs and rec['cc'] in roll_ccs and item_matches(rec['item'], special_item_prefix):
                total_rolls_val += rec['value']
            if rec['cc'] not in special_ccs and _is_coal_freight_record(rec):
                coal_freight_val += rec['value']

        row_qty = {}
        row_val = {}
        row_rate = {}

        for idx in range(83):
            sheet_row = idx + 7
            if sheet_row in skip_rows:
                continue

            cc_input = normalize(list_ws.cell(row=sheet_row, column=1).value)
            item_input = str(list_ws.cell(row=sheet_row, column=3).value or '').strip()

            qty_total = 0.0
            value_total = 0.0

            if cc_input == "ADD":
                if use_trial and item_input != "":
                    code_lists = get_code_lists(item_input)
                    exclude_set = set(code_lists['exclude'])
                    for key in code_lists['include']:
                        if key in exclude_set:
                            continue
                        if key in trial_map:
                            value_total += trial_map[key]

            elif sheet_row in (85, 86):
                if re.match(r'^K\d+$', cc_input):
                    if item_input != "":
                        code_lists = get_code_lists(item_input)
                        include_prefixes = code_lists['include']
                        exclude_codes = set(code_lists['exclude'])
                        is_special_item = any(
                            item_matches(special_item_prefix, p) or item_matches(p, special_item_prefix)
                            for p in include_prefixes
                        )
                        for rec in period_records:
                            if rec['cc'] in special_ccs:
                                continue
                            if rec['item'] in exclude_codes:
                                continue
                            if not any(item_matches(rec['item'], p) for p in include_prefixes):
                                continue
                            if is_special_item and rec['cc'] not in roll_ccs:
                                continue
                            qty_total += rec['qty']
                            value_total += rec['value']
                            included_raw_indices.add(rec['rawIndex'])
                elif cc_input.startswith("RD-"):
                    if cc_input in special_ccs:
                        qty_total = project_totals[cc_input]['qty']
                        value_total = project_totals[cc_input]['value']
                        for rec in period_records:
                            if rec['cc'] == cc_input:
                                included_raw_indices.add(rec['rawIndex'])

            elif 87 <= sheet_row <= 89:
                if cc_input in special_ccs:
                    qty_total = project_totals[cc_input]['qty']
                    value_total = project_totals[cc_input]['value']
                    for rec in period_records:
                        if rec['cc'] == cc_input:
                            included_raw_indices.add(rec['rawIndex'])

            elif item_input != "":
                code_lists = get_code_lists(item_input)
                include_prefixes = code_lists['include']
                exclude_codes = set(code_lists['exclude'])
                is_special_item = any(
                    item_matches(special_item_prefix, p) or item_matches(p, special_item_prefix)
                    for p in include_prefixes
                )
                for rec in period_records:
                    if rec['cc'] in special_ccs:
                        continue
                    if rec['item'] in exclude_codes:
                        continue
                    if not any(item_matches(rec['item'], p) for p in include_prefixes):
                        continue
                    if is_special_item:
                        if rec['cc'] not in roll_ccs:
                            continue
                        if cc_input and rec['cc'] != cc_input:
                            continue
                    qty_total += rec['qty']
                    value_total += rec['value']
                    included_raw_indices.add(rec['rawIndex'])

            row_qty[sheet_row] = qty_total
            row_val[sheet_row] = value_total
            row_rate[sheet_row] = (value_total / production) if production > 0 else 0.0

        def calc_sub(target_row, source_rows):
            q_tot = sum(row_qty.get(r, 0.0) for r in source_rows)
            v_tot = sum(row_val.get(r, 0.0) for r in source_rows)
            r_val = (v_tot / production) if production > 0 else 0.0
            row_qty[target_row] = q_tot
            row_val[target_row] = v_tot
            row_rate[target_row] = r_val

        calc_sub(11, [9, 10])
        calc_sub(27, [24, 25, 26])
        calc_sub(41, [39, 40])

        main_subtotal_rows = [r for r in range(7, 55) if r not in {10, 11, 27, 40, 41}]
        calc_sub(55, main_subtotal_rows)
        calc_sub(56, [10, 40])
        calc_sub(57, [55, 56])
        calc_sub(77, list(range(60, 77)))
        calc_sub(79, [57, 77])
        calc_sub(83, [81, 82])
        calc_sub(90, [85, 86, 87, 88, 89])
        calc_sub(92, [79, 83, 90])

        unconsidered = [
            [rec['issueNo'], rec['date'], rec['item'], rec['extra'], rec['qty'], rec['value'], rec['cc']]
            for rec in period_records if rec['rawIndex'] not in included_raw_indices
        ]
        unconsidered_total = sum(to_number(u[5]) for u in unconsidered)

        store_materials = row_val.get(55, 0.0)
        coal_purchases = row_val.get(81, 0.0)
        coal_freight_val = row_val.get(82, 0.0)
        capital_purchases = row_val.get(90, 0.0)
        total_materials = store_materials + coal_purchases + capital_purchases + unconsidered_total
        services_val = row_val.get(56, 0.0) + row_val.get(77, 0.0) + row_val.get(82, 0.0)
        total_purchase_cost = total_materials + services_val

        mtrls_without_rolls_val = store_materials - total_rolls_val
        mtrls_w_rolls_per_ton = (mtrls_without_rolls_val / production) if production > 100.5 else 0.0
        rolls_per_ton = (total_rolls_val / production) if production > 100.5 else 0.0
        coal_incl_frt_per_ton = ((coal_purchases) / production) if production > 100.5 else 0.0
        coal_frt_per_ton = ((coal_freight_val) / production) if production > 100.5 else 0.0
        coal_with_frt_per_ton = ((coal_purchases + coal_freight_val) / production) if production > 100.5 else 0.0
        cap_pur_per_ton = (capital_purchases / production) if production > 100.5 else 0.0
        services_ex_coal_frt = services_val - coal_freight_val
        services_excl_coal_frt_per_ton = (services_ex_coal_frt / production) if production > 100.5 else 0.0
        service_per_ton = (services_ex_coal_frt / production) if production > 100.5 else 0.0
        total_cost_per_ton = (total_purchase_cost / production) if production > 100.5 else 0.0

        metrics = {
            'mode': 'R_MIS',
            'grand_raw': grand_raw_value,
            'unconsidered': unconsidered_total,
            'unconsidered_count': len(unconsidered),
            'store_materials': store_materials,
            'coal_purchases': coal_purchases,
            'capital_purchases': capital_purchases,
            'total_materials': total_materials,
            'services': services_val,
            'coal_freight': coal_freight_val,
            'total_purchase_cost': total_purchase_cost,
            'mtrls_w_rolls_per_ton': mtrls_w_rolls_per_ton,
            'rolls_per_ton': rolls_per_ton,
            'coal_incl_frt_per_ton': coal_incl_frt_per_ton,
            'coal_frt_per_ton': coal_frt_per_ton,
            'coal_with_frt_per_ton': coal_with_frt_per_ton,
            'cap_pur_per_ton': cap_pur_per_ton,
            'services_excl_coal_frt_per_ton': services_excl_coal_frt_per_ton,
            'service_per_ton': service_per_ton,
            'total_cost_per_ton': total_cost_per_ton,
            'production': production
        }

        return row_qty, row_val, row_rate, unconsidered, metrics

    def _compute_fmis_period_values(fmis_ws, period_records, production, trial_map, use_trial):
        skip_rows = set(FMIS_SUBTOTAL_RULES.keys())
        included_raw_indices = set()
        grand_raw_value = sum(rec['value'] for rec in period_records)

        row_qty = {}
        row_val = {}
        row_rate = {}

        max_r = max(210, fmis_ws.max_row)
        for r in range(6, max_r + 1):
            if r in skip_rows or r in FMIS_HEADING_ROWS:
                continue
            col_a = normalize(fmis_ws.cell(row=r, column=1).value)
            item_input = str(fmis_ws.cell(row=r, column=3).value or '').strip()
            cc_filter = normalize(fmis_ws.cell(row=r, column=4).value)

            qty_total = 0.0
            value_total = 0.0

            if 'ADD' in col_a:
                if use_trial and item_input:
                    code_lists = get_code_lists(item_input)
                    exc_set = set(code_lists['exclude'])
                    for key in code_lists['include']:
                        if key not in exc_set and key in trial_map:
                            value_total += trial_map[key]
            elif item_input:
                code_lists = get_code_lists(item_input)
                inc_prefixes = code_lists['include']
                exc_codes = set(code_lists['exclude'])
                for rec in period_records:
                    if rec['item'] in exc_codes:
                        continue
                    if not any(item_matches(rec['item'], p) for p in inc_prefixes):
                        continue
                    if cc_filter and rec['cc'] != cc_filter:
                        continue
                    qty_total += rec['qty']
                    value_total += rec['value']
                    included_raw_indices.add(rec['rawIndex'])

            row_qty[r] = qty_total
            row_val[r] = value_total
            row_rate[r] = (value_total / production) if production > 0 else 0.0

        subtotal_order = [r for r in sorted(FMIS_SUBTOTAL_RULES.keys()) if r != 207] + [207]
        for target_row in subtotal_order:
            srcs = FMIS_SUBTOTAL_RULES[target_row]
            q_tot = sum(row_qty.get(s, 0.0) for s in srcs)
            v_tot = sum(row_val.get(s, 0.0) for s in srcs)
            row_qty[target_row] = q_tot
            row_val[target_row] = v_tot
            row_rate[target_row] = (v_tot / production) if production > 0 else 0.0

        materials_sum = 0.0
        services_sum = 0.0
        for r in range(6, 211):
            if r in skip_rows or r in FMIS_HEADING_ROWS:
                continue
            col_a = normalize(fmis_ws.cell(row=r, column=1).value)
            if K_CODE_RE.search(col_a):
                materials_sum += row_val.get(r, 0.0)
            elif 'ADD' in col_a:
                services_sum += row_val.get(r, 0.0)

        total_val = row_val.get(207, 0.0)
        if abs(total_val) < 1e-9:
            total_val = materials_sum + services_sum

        unconsidered = [
            [rec['issueNo'], rec['date'], rec['item'], rec['extra'], rec['qty'], rec['value'], rec['cc']]
            for rec in period_records if rec['rawIndex'] not in included_raw_indices
        ]

        mtrl_per_ton = (materials_sum / production) if production > 0 else 0.0
        ser_per_ton = (services_sum / production) if production > 0 else 0.0
        total_per_ton = (total_val / production) if production > 0 else 0.0

        metrics = {
            'mode': 'F_MIS',
            'grand_raw': grand_raw_value,
            'materials': materials_sum,
            'services': services_sum,
            'total': total_val,
            'total_cost': total_val,
            'mtrl_rate_per_ton': mtrl_per_ton,
            'ser_per_ton': ser_per_ton,
            'svc_rate_per_ton': ser_per_ton,
            'total_cost_per_ton': total_per_ton,
            'unconsidered_count': len(unconsidered),
            'production': production,
        }

        return row_qty, row_val, row_rate, unconsidered, metrics

    def run_mis_list_summary(
        divn_choice, sort_by, p1_from, p1_to, production,
        mis_bytes, trial_bytes=None, show_more=False, p2_from=None, p2_to=None, p2_prod=0.0, p_trial_bytes=None,
        mis_name='', trial_name='', p_trial_name=''
    ):
        validate_mis_divn_match(divn_choice, sort_by)

        if not mis_bytes:
            raise ValueError('Please select the "Mis" Excel file containing the "List" / "FMis" sheet.')
        if not p1_from or not p1_to:
            raise ValueError('Please select both From and To dates.')

        division = get_divn_prefix(divn_choice)
        if division not in ('R', 'F', 'B'):
            raise ValueError('Division must be FD (F), RMD (R), or BELLARY (B).')

        valid_p_trial_bytes = validate_mis_trial_files(
            divn_choice, sort_by, mis_name, trial_bytes, trial_name, p_trial_bytes, p_trial_name, show_more
        )

        use_trial = bool(trial_bytes)
        use_p_trial = bool(valid_p_trial_bytes)

        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            mis_wb = openpyxl.load_workbook(io.BytesIO(mis_bytes))

        if sort_by == 'F_MIS':
            sheet_name = 'FMis' if 'FMis' in mis_wb.sheetnames else ('List' if 'List' in mis_wb.sheetnames else None)
        else:
            sheet_name = 'List' if 'List' in mis_wb.sheetnames else ('FMis' if 'FMis' in mis_wb.sheetnames else None)

        if not sheet_name:
            raise ValueError(f'Sheet "List"/"FMis" not found in Mis file. Sheets found: {mis_wb.sheetnames}')

        list_ws = mis_wb[sheet_name]
        list_ws['C1'] = division
        list_ws['C2'] = p1_from
        list_ws['C3'] = p1_to
        list_ws['C4'] = production
        list_ws['F1'] = 'Y' if use_trial else 'N'

        trial_map = load_trial_map(trial_bytes) if use_trial else {}
        p_trial_map = load_trial_map(valid_p_trial_bytes) if use_p_trial else {}

        all_div_records = []
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            issue_wb = openpyxl.load_workbook(io.BytesIO(EXCEL_BYTES), data_only=True)

        if SOURCE_SHEET in issue_wb.sheetnames:
            src_ws = issue_wb[SOURCE_SHEET]
            for idx, row in enumerate(src_ws.iter_rows(min_row=7, values_only=True)):
                if len(row) < 16 or not row[2]:
                    continue
                d = parse_date(row[2])
                if not d:
                    continue
                issue_no = normalize(row[3])
                if not issue_no.startswith(division):
                    continue
                item = normalize(row[11])
                extra = str(row[12] or '').strip()
                qty = to_number(row[14])
                val = to_number(row[15])
                cc = normalize(row[18] if len(row) > 18 else '')
                all_div_records.append({
                    'rawIndex': idx,
                    'date': d,
                    'issueNo': issue_no,
                    'item': item,
                    'extra': extra,
                    'qty': qty,
                    'value': val,
                    'cc': cc
                })
        elif 'Raw' in mis_wb.sheetnames:
            raw_ws = mis_wb['Raw']
            for idx, row in enumerate(raw_ws.iter_rows(min_row=2, max_col=11, values_only=True)):
                d = parse_date(row[0])
                if not d:
                    continue
                issue_no = normalize(row[1])
                if not issue_no.startswith(division):
                    continue
                item = normalize(row[5])
                extra = str(row[6] or '').strip()
                qty = to_number(row[8])
                val = to_number(row[9])
                cc = normalize(row[10])
                all_div_records.append({
                    'rawIndex': idx,
                    'date': d,
                    'issueNo': issue_no,
                    'item': item,
                    'extra': extra,
                    'qty': qty,
                    'value': val,
                    'cc': cc
                })
        else:
            raise ValueError(f'Neither "{SOURCE_SHEET}" nor "Raw" sheet found.')

        p1_records = [rec for rec in all_div_records if in_period(rec['date'], p1_from, p1_to)]
        p2_records = [rec for rec in all_div_records if in_period(rec['date'], p2_from, p2_to)] if (show_more and (p2_from or p2_to)) else []

        if sort_by == 'F_MIS':
            skip_rows = set(FMIS_SUBTOTAL_RULES.keys())
            row_qty, row_val, row_rate, unconsidered, summary_data = _compute_fmis_period_values(
                list_ws, p1_records, production, trial_map, use_trial
            )
            p2_row_val, p2_row_rate = {}, {}
            if show_more and (p2_from or p2_to):
                _, p2_row_val, p2_row_rate, _, _ = _compute_fmis_period_values(
                    list_ws, p2_records, p2_prod, p_trial_map, use_p_trial
                )
            end_row = 210
        else:
            skip_rows = {11, 27, 41, 55, 56, 57, 77, 79, 83, 90, 92}
            row_qty, row_val, row_rate, unconsidered, summary_data = _compute_list_period_values(
                list_ws, p1_records, production, trial_map, use_trial, skip_rows
            )
            p2_row_val, p2_row_rate = {}, {}
            if show_more and (p2_from or p2_to):
                _, p2_row_val, p2_row_rate, _, _ = _compute_list_period_values(
                    list_ws, p2_records, p2_prod, p_trial_map, use_p_trial, skip_rows
                )
            end_row = 92

        if sort_by == 'R_MIS':
            for r in range(7, 93):
                for c in (5, 6, 7):
                    list_ws.cell(row=r, column=c).value = None
            list_ws['H6'].value = None
            list_ws['H92'].value = None
            for r in range(94, 98):
                list_ws.cell(row=r, column=4).value = None
            list_ws['E95'].value = None

            clear_last_row = max(112, list_ws.max_row)
            for r in range(99, clear_last_row + 1):
                for c in range(1, 9):
                    list_ws.cell(row=r, column=c).value = None

            for r in range(7, 93):
                list_ws.cell(row=r, column=5, value=row_qty.get(r, 0.0))
                list_ws.cell(row=r, column=6, value=row_val.get(r, 0.0))
                list_ws.cell(row=r, column=7, value=(row_rate.get(r, 0.0) if production > 100 else None))

            list_ws['E6'] = 'Qty'
            list_ws['F6'] = 'Value'
            list_ws['G6'] = "Rate/Ton"
            list_ws['H6'] = summary_data['grand_raw']
            list_ws['H6'].number_format = "#,##0.00"
            list_ws['G92'] = (row_val.get(92, 0.0) / production) if production > 100 else None

            unconsidered_headers = ["Isu-no", "Date", "Code", "Desc", "qty", "Value", "CC"]
            for c_idx, h_text in enumerate(unconsidered_headers, start=1):
                list_ws.cell(row=99, column=c_idx, value=h_text)

            for idx, u_row in enumerate(unconsidered):
                r_num = 100 + idx
                for c_idx, val in enumerate(u_row, start=1):
                    cell = list_ws.cell(row=r_num, column=c_idx, value=val)
                    if c_idx == 2 and isinstance(val, datetime.date):
                        cell.number_format = "dd-mmm-yy"
                    elif c_idx in (5, 6):
                        cell.number_format = "#,##0.00"

            last_uncons_row = max(100, 99 + len(unconsidered))
            list_ws['H99'] = f"=SUM(F100:F{last_uncons_row})"
            list_ws['H99'].number_format = "#,##0.00"

            list_ws['D94'] = "=F55+F81+F90"
            list_ws['D95'] = "=H99"
            list_ws['C95'] = '=IF(H99>1,"Details Below","")'
            list_ws['H98'] = '=IF(H99>1,"Un-considered Value","")'
            list_ws['E95'] = '=IF(D94>1,"Total-Purchase:","")'
            list_ws['F95'] = "=D94+D95"
            list_ws['D96'] = "=F56+F77+F82"
            list_ws['D97'] = "=D94+D95+D96"

            for r in range(7, 93):
                for c in (5, 6, 7):
                    list_ws.cell(row=r, column=c).number_format = "#,##0.00"
            for r in range(94, 98):
                list_ws.cell(row=r, column=4).number_format = "#,##0.00"
        else:
            list_ws['E6'] = 'Qty'
            list_ws['F6'] = 'Value'
            list_ws['G6'] = 'Rate/Ton'
            for c in (5, 6, 7):
                list_ws.cell(row=6, column=c).font = Font(bold=True)
            for r in range(7, 211):
                if r in FMIS_HEADING_ROWS:
                    for c in (5, 6, 7):
                        list_ws.cell(row=r, column=c).value = None
                    b_cell = list_ws.cell(row=r, column=2)
                    b_cell.font = Font(bold=True)
                    continue
                list_ws.cell(row=r, column=5, value=row_qty.get(r, 0.0))
                list_ws.cell(row=r, column=6, value=row_val.get(r, 0.0))
                list_ws.cell(row=r, column=7, value=(row_rate.get(r, 0.0) if production > 0 else None))
                for c in (5, 6, 7):
                    list_ws.cell(row=r, column=c).number_format = "#,##0.00"

        preview_rows = []
        for r in range(6, end_row + 1):
            if sort_by == 'F_MIS' and r == 6:
                continue

            c_a = str(list_ws.cell(row=r, column=1).value or '').strip()
            c_b = str(list_ws.cell(row=r, column=2).value or '').strip()
            c_c = str(list_ws.cell(row=r, column=3).value or '').strip()
            c_d = str(list_ws.cell(row=r, column=4).value or '').strip()

            is_heading = (sort_by == 'F_MIS' and r in FMIS_HEADING_ROWS)

            if is_heading:
                q_v = None
                v_v = None
                r_v = None
                pv_v = None
                pr_v = None
                diff_v = None
            else:
                q_v = row_qty.get(r, 0.0)
                v_v = row_val.get(r, 0.0)
                r_v = (v_v / production) if production > 0 else 0.0
                pv_v = p2_row_val.get(r, 0.0) if show_more else None
                pr_v = ((pv_v / p2_prod) if (show_more and p2_prod > 0) else 0.0) if show_more else None
                diff_v = ((r_v - pr_v) if show_more else None)

            has_p2 = show_more and (abs(pv_v or 0.0) > 1e-9)
            if is_heading or any([c_a, c_b, c_c, c_d, abs(q_v or 0.0) > 1e-9, abs(v_v or 0.0) > 1e-9, has_p2]):
                preview_rows.append({
                    'link': '' if is_heading else c_a,
                    'particulars': c_b or c_d or c_c,
                    'qty': q_v,
                    'val': v_v,
                    'rate': r_v,
                    'p_val': pv_v,
                    'p_rate': pr_v,
                    'diff': diff_v,
                    'is_sub': r in skip_rows,
                    'is_heading': is_heading
                })

        if sort_by == 'R_MIS':
            for r in range(6, 91):
                for c in (3, 4):
                    list_ws.cell(row=r, column=c).value = None
                if normalize(list_ws.cell(row=r, column=1).value) == 'ADD':
                    list_ws.cell(row=r, column=1).value = 'Ser'
            for ref in ('F1', 'H6', 'E54', 'F54', 'G54', 'E58', 'F58', 'G58', 'E59', 'F59', 'G59', 'E78', 'F78', 'G78', 'E84', 'F84', 'G84', 'E91', 'F91', 'G91'):
                list_ws[ref].value = None
            list_ws['E6'].value = 'Qty'
            list_ws['F6'].value = 'Value'
            list_ws['G6'].value = 'Rate/Ton'
            for r in range(7, 91):
                list_ws.cell(row=r, column=3).value = None
            a100_val = list_ws['A100'].value
            if a100_val is None or str(a100_val).strip() == '':
                for c in range(1, 9):
                    list_ws.cell(row=99, column=c).value = None

        if sort_by == 'F_MIS':
            for row_cells in list_ws["C6:D90"]:
                for cell in row_cells:
                    cell.value = None
            for r in range(7, 211):
                list_ws.cell(row=r, column=3).value = None
            if normalize(divn_choice) == 'FD':
                list_ws['F1'].value = None
                for r in FMIS_BLANK_EFG_ROWS:
                    for c in (5, 6, 7):
                        list_ws.cell(row=r, column=c).value = None

        buf = io.BytesIO()
        mis_wb.save(buf)
        report_bytes = buf.getvalue()

        safe_divn = re.sub(r'[^A-Za-z0-9_-]+', '_', divn_choice)
        out_name = f"MIS_Report_{safe_divn}_{sort_by}.xlsx"
        with open(out_name, "wb") as f:
            f.write(report_bytes)

        return preview_rows, summary_data, unconsidered, report_bytes, out_name

    # =========================================================
    # 2B. STANDARD REPORT GENERATION LOGIC (GROUP / SUB / COST-CEN)
    # =========================================================
    def run_report(divn_choice, sort_by, p1_from, p1_to, production, show_more, p2_from, p2_to, p2_prod=0.0):
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            src_wb = openpyxl.load_workbook(io.BytesIO(EXCEL_BYTES), data_only=True)

        if SOURCE_SHEET not in src_wb.sheetnames:
            raise ValueError(
                f'Sheet "{SOURCE_SHEET}" not found. Available sheets: {src_wb.sheetnames}'
            )

        src_ws = src_wb[SOURCE_SHEET]
        target_divn = divn_choice.strip().upper()
        show_avg_rate = production >= 50

        raw_rows = list(src_ws.iter_rows(min_row=7, values_only=True))

        code_name_map = {}
        for row in raw_rows:
            if len(row) < 19:
                continue
            k = str(row[18] or '').strip()
            name = str(row[5] or '').strip()
            if k and name and k not in code_name_map:
                code_name_map[k] = name

        def key_of(row):
            if sort_by == 'G':
                return str(row[8] or '').strip()
            elif sort_by == 'S':
                return str(row[9] or '').strip()
            else:
                return str(row[18] or '').strip()

        buckets = {}
        for row in raw_rows:
            if len(row) < 16 or not row[2]:
                continue

            if get_divn_from_docno(row[3]) != target_divn:
                continue

            key = key_of(row)
            if not key:
                continue

            if key not in buckets:
                buckets[key] = {'qty1': 0.0, 'val1': 0.0, 'qty2': 0.0, 'val2': 0.0}

            d = parse_date(row[2])
            qty = to_number(row[14])
            value = to_number(row[15])

            if in_period(d, p1_from, p1_to):
                buckets[key]['qty1'] += qty
                buckets[key]['val1'] += value
            if show_more and (p2_from or p2_to):
                if in_period(d, p2_from, p2_to):
                    buckets[key]['qty2'] += qty
                    buckets[key]['val2'] += value

        rows = []
        for k, b in buckets.items():
            if abs(b['qty1'] + b['qty2']) < 1e-9 and abs(b['val1'] + b['val2']) < 1e-9:
                continue
            label = f"{code_name_map[k]} ({k})" if (sort_by == 'C' and k in code_name_map) else k
            rows.append({'label': label, **b})

        rows.sort(key=lambda x: [int(t) if t.isdigit() else t.lower() for t in re.split(r'(\d+)', x['label'])])

        data_rows = []
        tB = tC = tD = tF = tG = tH = 0.0

        for r in rows:
            avg_rate = (r['val1'] / production) if (show_avg_rate and production > 0) else None
            diff = (r['val1'] - r['val2']) if show_more else None
            incr = (((diff / r['val2']) * 100.0) if (show_more and r['val2'] != 0) else None)

            data_rows.append([
                r['label'],
                r['qty1'],
                r['val1'],
                avg_rate,
                '',
                r['qty2'] if show_more else None,
                r['val2'] if show_more else None,
                diff,
                incr
            ])

            tB += r['qty1']
            tC += r['val1']
            if avg_rate is not None:
                tD += avg_rate
            if show_more:
                tF += r['qty2']
                tG += r['val2']
                tH += diff

        sort_label = {'G': 'Group', 'S': 'Sub Group', 'C': 'Cost Centre'}[sort_by]

        out_wb = openpyxl.Workbook()
        rpt_ws = out_wb.active
        rpt_ws.title = 'Report'

        rpt_ws['A1'] = 'Divn'
        rpt_ws['B1'] = divn_choice
        rpt_ws['A2'] = 'Sort'
        rpt_ws['B2'] = sort_label
        rpt_ws['A3'] = 'Given From'
        rpt_ws['B3'] = p1_from
        rpt_ws['A4'] = 'Given To'
        rpt_ws['B4'] = p1_to
        rpt_ws['A5'] = 'Production'
        rpt_ws['B5'] = production
        if show_more:
            rpt_ws['G3'] = 'Prev From'
            rpt_ws['H3'] = p2_from
            rpt_ws['G4'] = 'Prev To'
            rpt_ws['H4'] = p2_to
            rpt_ws['G5'] = 'Prev Prod'
            rpt_ws['H5'] = p2_prod

        max_col = 9 if show_more else 4

        rpt_ws.column_dimensions['A'].width = 35
        for col_letter in ['B', 'C', 'D', 'F', 'G', 'H', 'I']:
            rpt_ws.column_dimensions[col_letter].width = 15

        rpt_ws['A9'] = f"Report by {sort_label}  |  Divn: {divn_choice}"
        rpt_ws.merge_cells('B9:D9')
        rpt_ws['B9'] = 'Given Period'
        if show_more:
            rpt_ws.merge_cells('F9:H9')
            rpt_ws['F9'] = 'Prev Period'

        fill_r9 = PatternFill(start_color="CFE2F3", end_color="CFE2F3", fill_type="solid")
        for c in range(1, max_col + 1):
            cell = rpt_ws.cell(row=9, column=c)
            cell.font = Font(bold=True)
            cell.fill = fill_r9
            cell.alignment = Alignment(horizontal='left' if c == 1 else 'center', vertical='center')

        headers = [
            'Group/Sub/C-Cent',
            'Sum-Qty',
            'Sum-Value',
            'Avg-Rate' if show_avg_rate else '',
            '',
            'Sum-Qty' if show_more else '',
            'Sum-Value' if show_more else '',
            'Difference' if show_more else '',
            '% Increase' if show_more else ''
        ]
        fill_r10 = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
        for c in range(1, max_col + 1):
            cell = rpt_ws.cell(row=10, column=c, value=headers[c - 1])
            cell.font = Font(bold=True)
            cell.fill = fill_r10
            cell.alignment = Alignment(horizontal='center', vertical='center')

        for idx, d_row in enumerate(data_rows):
            r_num = 11 + idx
            for c_idx in range(1, max_col + 1):
                val = d_row[c_idx - 1]
                cell = rpt_ws.cell(row=r_num, column=c_idx, value=val)
                if c_idx == 1:
                    cell.font = Font(bold=True)
                elif c_idx in [2, 3, 4, 6, 7, 8] and val is not None:
                    cell.number_format = '#,##0.00'
                elif c_idx == 9 and val is not None and show_more:
                    cell.number_format = '0.0"%"'
                    cell.alignment = Alignment(horizontal='right')
                    if val > 1.0:
                        cell.font = Font(color="FF0000")

        total_row_idx = 11 + len(data_rows) + 1
        totals = [
            'TOTAL',
            tB,
            tC,
            tD if show_avg_rate else None,
            '',
            tF if show_more else None,
            tG if show_more else None,
            tH if show_more else None,
            None
        ]
        fill_tot = PatternFill(start_color="F3F3F3", end_color="F3F3F3", fill_type="solid")
        for c_idx in range(1, max_col + 1):
            val = totals[c_idx - 1]
            cell = rpt_ws.cell(row=total_row_idx, column=c_idx, value=val)
            cell.font = Font(bold=True)
            cell.fill = fill_tot
            if c_idx in [2, 3, 4, 6, 7, 8] and val is not None:
                cell.number_format = '#,##0.00'

        buf = io.BytesIO()
        out_wb.save(buf)
        report_bytes = buf.getvalue()

        safe_divn = re.sub(r'[^A-Za-z0-9_-]+', '_', divn_choice)
        out_name = f"MIS_Report_{safe_divn}_{sort_by}.xlsx"

        with open(out_name, "wb") as f:
            f.write(report_bytes)

        return data_rows, totals, headers, sort_label, report_bytes, out_name

    # =========================================================
    # 2C. SEARCH REPORT LOGIC (COST-CEN / MIS / ITEM)
    # =========================================================
    def _find_mis_row_mapping(mis_bytes, search_code):
        if not mis_bytes:
            return None
        target = normalize(search_code)
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            mis_wb = openpyxl.load_workbook(io.BytesIO(mis_bytes), data_only=True)
        sheet_name = 'List' if 'List' in mis_wb.sheetnames else ('FMis' if 'FMis' in mis_wb.sheetnames else None)
        if not sheet_name:
            return None
        list_ws = mis_wb[sheet_name]
        max_r = 210 if sheet_name == 'FMis' else 92
        for r in range(6 if sheet_name == 'FMis' else 7, max_r + 1):
            cc_input = normalize(list_ws.cell(row=r, column=1).value)
            if cc_input == target:
                particulars = str(
                    list_ws.cell(row=r, column=2).value
                    or list_ws.cell(row=r, column=4).value
                    or cc_input
                ).strip()
                item_input = str(list_ws.cell(row=r, column=3).value or '').strip()
                return {
                    'row': r,
                    'code': cc_input,
                    'particulars': particulars,
                    'item_input': item_input
                }
        return None

    def run_search_report(divn_choice, find_by, filter_text, p1_from, p1_to, mis_bytes=None, sort_mode='DATE'):
        if not p1_from or not p1_to:
            raise ValueError('Please select both From and To dates.')

        term = normalize(filter_text)
        if not term:
            raise ValueError('Please enter a Filter value to search.')

        target_divn = normalize(divn_choice)
        division = get_divn_prefix(divn_choice)

        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            src_wb = openpyxl.load_workbook(io.BytesIO(EXCEL_BYTES), data_only=True)

        if SOURCE_SHEET not in src_wb.sheetnames:
            raise ValueError(
                f'Sheet "{SOURCE_SHEET}" not found. Available sheets: {src_wb.sheetnames}'
            )

        src_ws = src_wb[SOURCE_SHEET]
        records = []
        cc_name_map = {}

        for row in src_ws.iter_rows(min_row=7, values_only=True):
            if len(row) < 16 or not row[2]:
                continue
            if get_divn_from_docno(row[3]) != target_divn:
                continue
            d = parse_date(row[2])
            if not in_period(d, p1_from, p1_to):
                continue

            doc_no = normalize(row[3])
            if division and not doc_no.startswith(division):
                continue

            item = normalize(row[11])
            desc = str(row[12] or '').strip()
            qty = to_number(row[14])
            val = to_number(row[15])
            cc = normalize(row[18] if len(row) > 18 else '')
            cc_name = str(row[5] or '').strip()
            if cc and cc_name and cc not in cc_name_map:
                cc_name_map[cc] = cc_name

            records.append({
                'doc_no': doc_no,
                'date': d,
                'item': item,
                'desc': desc,
                'qty': qty,
                'value': val,
                'cc': cc
            })

        matched = []
        search_label = term

        if find_by == 'CC':
            terms = [t.strip() for t in re.split(r'[;,]', term) if t.strip()]
            for rec in records:
                if any(rec['cc'] == t or t in rec['cc'] for t in terms):
                    matched.append(rec)
            if terms:
                labeled_terms = []
                for t in terms:
                    nm = cc_name_map.get(t)
                    if not nm:
                        for k, v in cc_name_map.items():
                            if t in k:
                                nm = v
                                break
                    labeled_terms.append(f"{t}    {nm}" if nm else t)
                search_label = ", ".join(labeled_terms)
        elif find_by == 'ITEM':
            terms = [t.strip() for t in re.split(r'[;,]', term) if t.strip()]
            for rec in records:
                if any(
                    item_matches(rec['item'], t) or rec['item'] == t or t in rec['item']
                    for t in terms
                ):
                    matched.append(rec)
            if terms:
                desc_map = {}
                for rec in matched:
                    if rec['item'] and rec['desc'] and rec['item'] not in desc_map:
                        desc_map[rec['item']] = rec['desc']
                labeled_terms = []
                for t in terms:
                    nm = desc_map.get(t)
                    if not nm:
                        for k, v in desc_map.items():
                            if item_matches(k, t) or t in k:
                                nm = v
                                break
                    labeled_terms.append(f"{t}    {nm}" if nm else t)
                search_label = ", ".join(labeled_terms)
        else:
            mapping = _find_mis_row_mapping(mis_bytes, term)
            if mapping and mapping['item_input']:
                part = mapping['particulars']
                if part and normalize(part) != mapping['code']:
                    search_label = f"{mapping['code']}    {part}"
                else:
                    search_label = mapping['code']
                special_ccs = {"RD-125", "RD-130", "RD-102", "RD-105", "RD-106"}
                roll_ccs = {"RD-32", "RD-96", "RD-95"}
                special_item_prefix = "P016-1602-001"
                code_lists = get_code_lists(mapping['item_input'])
                include_prefixes = code_lists['include']
                exclude_codes = set(code_lists['exclude'])
                is_special_item = any(
                    item_matches(special_item_prefix, p) or item_matches(p, special_item_prefix)
                    for p in include_prefixes
                )
                for rec in records:
                    if rec['cc'] in special_ccs:
                        continue
                    if rec['item'] in exclude_codes:
                        continue
                    if not any(item_matches(rec['item'], p) for p in include_prefixes):
                        continue
                    if is_special_item and rec['cc'] not in roll_ccs:
                        continue
                    matched.append(rec)
            else:
                if mapping:
                    part = mapping['particulars']
                    search_label = f"{mapping['code']}    {part}" if (part and normalize(part) != mapping['code']) else mapping['code']
                for rec in records:
                    if (
                        term in rec['cc']
                        or term in rec['item']
                        or term in normalize(rec['desc'])
                    ):
                        matched.append(rec)

        if sort_mode == 'ITEM':
            matched.sort(key=lambda r: (
                normalize(r['item']),
                normalize(r['desc']),
                r['date'] or datetime.date.min,
                r['doc_no']
            ))
        else:
            matched.sort(key=lambda r: (
                r['date'] or datetime.date.min,
                r['doc_no'],
                normalize(r['item'])
            ))

        total_qty = sum(r['qty'] for r in matched)
        total_val = sum(r['value'] for r in matched)

        return matched, total_qty, total_val, search_label

    # =========================================================
    # 3. STYLISH SINGLE-ROW FORM UI (INNER HTML FORM)
    # =========================================================
    display(HTML("""
    <style>
        .cr-card {
            background: linear-gradient(145deg, #f5f7ff 0%, #eef2ff 48%, #f8fafc 100%);
            border: 1.5px solid #000000;
            border-radius: 18px;
            padding: 22px 26px;
            max-width: 960px;
            box-shadow: 0 12px 28px rgba(30, 41, 59, 0.09), inset 0 1px 0 rgba(255, 255, 255, 0.9);
            font-family: 'Segoe UI', Arial, sans-serif;
        }
        .cr-header {
            background: linear-gradient(135deg, #0f172a 0%, #1e40af 55%, #2563eb 100%);
            color: #ffffff;
            padding: 14px 20px;
            border-radius: 14px;
            font-size: 18px;
            font-weight: 600;
            margin-bottom: 16px;
            letter-spacing: 0.4px;
            box-shadow: 0 6px 16px rgba(37, 99, 235, 0.25);
        }
        .cr-row-box {
            background: rgba(255, 255, 255, 0.88);
            border: 1px solid #dbeafe;
            border-radius: 12px;
            padding: 7px 14px;
            transition: all 0.2s ease;
            box-shadow: 0 2px 6px rgba(30, 64, 175, 0.04);
        }
        .cr-row-box:hover {
            background: #ffffff;
            border-color: #93c5fd;
            box-shadow: 0 4px 10px rgba(37, 99, 235, 0.08);
        }
        .cr-lbl {
            width: 108px;
            min-width: 108px;
            font-weight: 700;
            color: #1e293b;
            font-size: 13.5px;
        }
        .cr-sub-lbl {
            font-weight: 600;
            color: #334155;
            font-size: 13.5px;
            margin: 0 8px;
        }
        .cr-card input[type="date"],
        .cr-card input[type="number"],
        .cr-card input[type="text"] {
            background-color: #f8fafc !important;
            border: 1px solid #cbd5e1 !important;
            border-radius: 8px !important;
            padding: 4px 8px !important;
            color: #0f172a !important;
            font-size: 13px !important;
            transition: border-color 0.2s ease, box-shadow 0.2s ease;
        }
        .cr-card input[type="date"]:focus,
        .cr-card input[type="number"]:focus,
        .cr-card input[type="text"]:focus {
            outline: none !important;
            border-color: #2563eb !important;
            background-color: #ffffff !important;
            box-shadow: 0 0 0 3px rgba(37, 99, 235, 0.14) !important;
        }
        .cr-card .widget-radio-box {
            display: flex !important;
            flex-direction: row !important;
            flex-wrap: nowrap !important;
            align-items: center !important;
            gap: 16px !important;
        }
        .cr-card .widget-radio-box label {
            display: inline-flex !important;
            align-items: center !important;
            margin: 0 !important;
            padding: 3px 8px !important;
            border-radius: 8px !important;
            font-size: 13.5px !important;
            color: #0f172a !important;
            cursor: pointer;
            white-space: nowrap;
            transition: background-color 0.15s ease;
        }
        .cr-card .widget-radio-box label:hover {
            background-color: #eff6ff;
        }
        .cr-card .widget-radio-box input[type="radio"] {
            margin-right: 6px !important;
            accent-color: #2563eb;
        }
        .cr-card button.jupyter-button {
            border-radius: 10px !important;
            font-weight: 600 !important;
            box-shadow: 0 3px 8px rgba(15, 23, 42, 0.08) !important;
            transition: transform 0.12s ease, box-shadow 0.15s ease !important;
        }
        .cr-card button.jupyter-button:hover {
            transform: translateY(-1px) !important;
            box-shadow: 0 5px 12px rgba(15, 23, 42, 0.14) !important;
        }
        .code-running {
            margin-top: 14px;
            padding: 10px 18px;
            background: #eff6ff;
            border-left: 4px solid #2563eb;
            border-radius: 10px;
            color: #1e3a8a;
            font-family: 'Segoe UI', Arial, sans-serif;
            font-size: 14px;
            font-weight: 600;
            display: inline-block;
        }
        .rpt-table {
            border-collapse: separate;
            border-spacing: 0;
            width: 100%;
            max-width: 1080px;
            font-family: 'Segoe UI', Arial, sans-serif;
            font-size: 13px;
            margin-top: 14px;
            background: #ffffff;
            border-radius: 12px;
            overflow: hidden;
            border: 1px solid #cbd5e1;
            box-shadow: 0 4px 14px rgba(15, 23, 42, 0.06);
        }
        .rpt-table th, .rpt-table td {
            border-right: 1px solid #e2e8f0;
            border-bottom: 1px solid #e2e8f0;
            padding: 7px 10px;
        }
        .rpt-table th:last-child, .rpt-table td:last-child {
            border-right: none;
        }
        .rpt-table tr:last-child td {
            border-bottom: none;
        }
        .r9 { background-color: #dbeafe; font-weight: 700; color: #1e3a8a; }
        .r10 { background-color: #e2e8f0; font-weight: 700; text-align: center; color: #0f172a; }
        .tot { background-color: #f1f5f9; font-weight: 700; }
        .sub-row { background-color: #e0f2fe; font-weight: 700; }
        .hdr-row { background-color: #eef2ff; font-weight: 700; color: #0f172a; }
        .uncons-hdr { background-color: #fef3c7; font-weight: 700; color: #92400e; }
        .num { text-align: right; }
        .red { color: #dc2626; font-weight: 700; }
        .mis-sum-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(215px, 1fr));
            gap: 12px;
            margin-top: 14px;
            max-width: 1080px;
            font-family: 'Segoe UI', Arial, sans-serif;
        }
        .mis-sum-grid.fmis-grid {
            grid-template-columns: repeat(3, minmax(215px, 1fr));
        }
        .mis-sum-box {
            background: #ffffff;
            border: 1px solid #cbd5e1;
            border-radius: 12px;
            padding: 11px 14px;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
        }
        .mis-sum-box.hi {
            background: linear-gradient(135deg, #eff6ff 0%, #dbeafe 100%);
            border-color: #93c5fd;
        }
        .mis-sum-box.pton {
            background: linear-gradient(135deg, #fefce8 0%, #fef9c3 100%);
            border-color: #fde047;
        }
        .mis-sum-box .k { font-size: 12px; color: #475569; font-weight: 600; }
        .mis-sum-box .v { font-size: 14.5px; color: #0f172a; font-weight: 700; margin-top: 4px; }
    </style>
    """))

    w_divn = widgets.RadioButtons(
        options=['FD', 'RMD', 'BELLARY'],
        value='RMD',
        layout=widgets.Layout(width='auto')
    )

    w_sort = widgets.RadioButtons(
        options=[
            ('Group', 'G'),
            ('Sub', 'S'),
            ('Cost-Cen', 'C'),
            ('R-Mis', 'R_MIS'),
            ('F-Mis', 'F_MIS'),
            ('Search', 'SEARCH')
        ],
        value='G',
        layout=widgets.Layout(width='auto')
    )

    w_p1_from = widgets.DatePicker(layout=widgets.Layout(width='150px'))
    w_p1_to = widgets.DatePicker(layout=widgets.Layout(width='150px'))

    w_prod = widgets.FloatText(value=100.0, layout=widgets.Layout(width='120px'))
    w_more = widgets.RadioButtons(
        options=['Yes', 'No'],
        value='No',
        layout=widgets.Layout(width='auto')
    )

    w_find = widgets.RadioButtons(
        options=[
            ('Cost-Cen', 'CC'),
            ('Mis', 'MIS'),
            ('Item', 'ITEM')
        ],
        value='CC',
        layout=widgets.Layout(width='auto')
    )
    w_filter = widgets.Text(
        value='',
        placeholder='Enter filter...',
        layout=widgets.Layout(width='190px')
    )
    w_search_sort = widgets.RadioButtons(
        options=[
            ('Item-Wise', 'ITEM'),
            ('Date-Wise', 'DATE')
        ],
        value='DATE',
        layout=widgets.Layout(width='auto')
    )

    w_p2_from = widgets.DatePicker(layout=widgets.Layout(width='145px'))
    w_p2_to = widgets.DatePicker(layout=widgets.Layout(width='145px'))
    w_p2_prod = widgets.FloatText(value=100.0, layout=widgets.Layout(width='115px'))

    lbl_p2_prod = widgets.HTML("<span class='cr-sub-lbl'>Production</span>")

    prev_period_row = widgets.HBox([
        widgets.HTML("<div class='cr-lbl'>Date Range:</div>"),
        widgets.HTML("<span class='cr-sub-lbl' style='margin-left:0;'>From</span>"),
        w_p2_from,
        widgets.HTML("<span class='cr-sub-lbl'>To</span>"),
        w_p2_to,
        lbl_p2_prod,
        w_p2_prod
    ], layout=widgets.Layout(display='none', align_items='center', margin='6px 0'))
    prev_period_row.add_class('cr-row-box')

    search_sort_row = widgets.HBox([
        widgets.HTML("<div class='cr-lbl'>Sorting:</div>"),
        w_search_sort
    ], layout=widgets.Layout(display='none', align_items='center', margin='6px 0'))
    search_sort_row.add_class('cr-row-box')

    mis_files_row = widgets.HBox([], layout=widgets.Layout(display='none', align_items='center', margin='6px 0'))
    mis_files_row.add_class('cr-row-box')

    fu_mis = None
    fu_trial = None
    fu_p_trial = None
    lbl_mis_badge = None
    lbl_trial_badge = None
    lbl_p_trial_badge = None

    btn_submit = widgets.Button(
        description='Submit',
        button_style='primary',
        icon='check',
        layout=widgets.Layout(width='120px', height='36px')
    )
    btn_refresh = widgets.Button(
        description='Refresh',
        button_style='',
        icon='refresh',
        layout=widgets.Layout(width='120px', height='36px', margin='0 0 0 10px')
    )
    btn_close = widgets.Button(
        description='Close',
        button_style='danger',
        icon='times',
        layout=widgets.Layout(width='92px', height='36px', margin='0 0 0 10px')
    )
    btn_download = widgets.Button(
        description='Download',
        button_style='success',
        icon='download',
        layout=widgets.Layout(display='none', width='130px', height='36px', margin='0 0 0 10px')
    )
    dl_area = widgets.Output()
    out_area = widgets.Output()
    summary_cards_out = widgets.Output()
    table_out = widgets.Output()

    row_divn = widgets.HBox([widgets.HTML("<div class='cr-lbl'>Divn:</div>"), w_divn], layout=widgets.Layout(align_items='center', margin='6px 0'))
    row_divn.add_class('cr-row-box')

    row_sort = widgets.HBox([widgets.HTML("<div class='cr-lbl'>Sort:</div>"), w_sort], layout=widgets.Layout(align_items='center', margin='6px 0'))
    row_sort.add_class('cr-row-box')

    row_dates = widgets.HBox([
        widgets.HTML("<div class='cr-lbl'>Date Range:</div>"),
        widgets.HTML("<span class='cr-sub-lbl' style='margin-left:0;'>From</span>"),
        w_p1_from,
        widgets.HTML("<span class='cr-sub-lbl'>To</span>"),
        w_p1_to
    ], layout=widgets.Layout(align_items='center', margin='6px 0'))
    row_dates.add_class('cr-row-box')

    row_prod_controls = [
        widgets.HTML("<div class='cr-lbl'>Production:</div>"),
        w_prod,
        widgets.HTML("<span class='cr-sub-lbl' style='margin-left:22px;'>Compare:</span>"),
        w_more
    ]
    row_prod = widgets.HBox(row_prod_controls, layout=widgets.Layout(align_items='center', margin='6px 0'))
    row_prod.add_class('cr-row-box')

    def _mis_uploader_label():
        if w_sort.value == 'SEARCH' and w_find.value == 'MIS':
            return 'R-Mis / F-Mis'
        return 'Mis File'

    def build_mis_file_controls():
        global fu_mis, fu_trial, fu_p_trial, lbl_mis_badge, lbl_trial_badge, lbl_p_trial_badge

        def make_uploader(desc):
            return widgets.FileUpload(
                accept='.xlsx,.xls',
                multiple=False,
                description=desc,
                layout=widgets.Layout(width='135px', height='34px')
            )

        fu_mis = make_uploader(_mis_uploader_label())
        lbl_mis_badge = widgets.HTML(
            "<span style='margin-left:6px;margin-right:10px;font-size:12.5px;color:#b45309;font-weight:600;'>Required</span>"
        )

        fu_trial = make_uploader('Trial File')
        lbl_trial_badge = widgets.HTML(
            "<span style='margin-left:6px;margin-right:14px;font-size:12.5px;color:#475569;'>Optional</span>"
        )

        fu_p_trial = make_uploader('P-Trial File')
        lbl_p_trial_badge = widgets.HTML(
            "<span style='margin-left:6px;margin-right:14px;font-size:12.5px;color:#475569;'>Optional</span>"
        )

        def on_mis_chg(change):
            _, name = extract_upload_bytes(fu_mis)
            if name:
                lbl_mis_badge.value = f"<span style='margin-left:6px;margin-right:10px;font-size:12.5px;color:#15803d;font-weight:600;'>✔ {name}</span>"
            else:
                lbl_mis_badge.value = "<span style='margin-left:6px;margin-right:10px;font-size:12.5px;color:#b45309;font-weight:600;'>Required</span>"

        def on_trial_chg(change):
            _, name = extract_upload_bytes(fu_trial)
            if name:
                lbl_trial_badge.value = f"<span style='margin-left:6px;margin-right:14px;font-size:12.5px;color:#15803d;font-weight:600;'>✔ {name}</span>"
            else:
                lbl_trial_badge.value = "<span style='margin-left:6px;margin-right:14px;font-size:12.5px;color:#475569;'>Optional</span>"

        def on_ptrial_chg(change):
            _, name = extract_upload_bytes(fu_p_trial)
            if name:
                lbl_p_trial_badge.value = f"<span style='margin-left:6px;margin-right:14px;font-size:12.5px;color:#15803d;font-weight:600;'>✔ {name}</span>"
            else:
                lbl_p_trial_badge.value = "<span style='margin-left:6px;margin-right:14px;font-size:12.5px;color:#475569;'>Optional</span>"

        fu_mis.observe(on_mis_chg, names='value')
        fu_trial.observe(on_trial_chg, names='value')
        fu_p_trial.observe(on_ptrial_chg, names='value')

        mis_files_row.children = [
            widgets.HTML("<div class='cr-lbl'>MIS / Trial:</div>"),
            fu_mis,
            lbl_mis_badge,
            fu_trial,
            lbl_trial_badge,
            fu_p_trial,
            lbl_p_trial_badge
        ]

    build_mis_file_controls()

    def sync_mis_and_prev_controls():
        is_search = (w_sort.value == 'SEARCH')
        is_mis = w_sort.value in ('R_MIS', 'F_MIS')
        is_search_mis = is_search and (w_find.value == 'MIS')
        is_more = (w_more.value == 'Yes') and (not is_search)

        if fu_mis is not None:
            fu_mis.description = _mis_uploader_label()

        if w_find.value == 'ITEM':
            w_filter.placeholder = 'Enter item code...'
        elif w_find.value == 'MIS':
            w_filter.placeholder = 'Enter MIS code...'
        else:
            w_filter.placeholder = 'Enter filter...'

        if is_search:
            search_items = [
                widgets.HTML("<div class='cr-lbl'>Find:</div>"),
                w_find,
                widgets.HTML("<span class='cr-sub-lbl' style='margin-left:12px;'>Filter:</span>"),
                w_filter
            ]
            if is_search_mis and fu_mis is not None:
                search_items.extend([
                    widgets.HTML("<span class='cr-sub-lbl' style='margin-left:10px;'>{</span>"),
                    fu_mis,
                    lbl_mis_badge,
                    widgets.HTML("<span class='cr-sub-lbl' style='margin-left:0;'>}</span>")
                ])
            row_prod.children = search_items
            search_sort_row.layout.display = 'flex'
        else:
            row_prod.children = row_prod_controls
            search_sort_row.layout.display = 'none'

        if is_mis:
            mis_files_row.children = [
                widgets.HTML("<div class='cr-lbl'>MIS / Trial:</div>"),
                fu_mis,
                lbl_mis_badge,
                fu_trial,
                lbl_trial_badge,
                fu_p_trial,
                lbl_p_trial_badge
            ]
            mis_files_row.layout.display = 'flex'
        else:
            mis_files_row.layout.display = 'none'

        show_p_trial = is_mis and is_more
        if fu_p_trial is not None:
            fu_p_trial.layout.display = 'inline-flex' if show_p_trial else 'none'
        if lbl_p_trial_badge is not None:
            lbl_p_trial_badge.layout.display = 'inline' if show_p_trial else 'none'

        if is_more:
            prev_period_row.layout.display = 'flex'
            lbl_p2_prod.layout.display = 'inline' if is_mis else 'none'
            w_p2_prod.layout.display = 'inline-block' if is_mis else 'none'
        else:
            prev_period_row.layout.display = 'none'
            w_p2_from.value = None
            w_p2_to.value = None

    def on_more_change(change):
        sync_mis_and_prev_controls()

    def on_find_change(change):
        sync_mis_and_prev_controls()

    def on_sort_change(change):
        if change['new'] not in ('R_MIS', 'F_MIS'):
            with summary_cards_out:
                clear_output()
        if change['new'] == 'SEARCH':
            btn_download.layout.display = 'none'
            w_search_sort.value = 'DATE'
        sync_mis_and_prev_controls()

    w_more.observe(on_more_change, names='value')
    w_find.observe(on_find_change, names='value')
    w_sort.observe(on_sort_change, names='value')

    def render_html_table(divn, sort_label, headers, data_rows, totals, show_more):
        if show_more:
            top_banner = f"""
            <tr class="r9">
                <td style="text-align:left;">Report by {sort_label} | Divn: {divn}</td>
                <td colspan="3" style="text-align:center;">Given Period</td>
                <td></td>
                <td colspan="3" style="text-align:center;">Prev Period</td>
                <td></td>
            </tr>
            """
            visible_indices = [0, 1, 2, 3, 4, 5, 6, 7, 8]
        else:
            top_banner = f"""
            <tr class="r9">
                <td style="text-align:left;">Report by {sort_label} | Divn: {divn}</td>
                <td colspan="3" style="text-align:center;">Given Period</td>
            </tr>
            """
            visible_indices = [0, 1, 2, 3]

        header_cells = "".join(f"<th>{headers[i]}</th>" for i in visible_indices)

        html = f"""
        <table class="rpt-table">
            {top_banner}
            <tr class="r10">{header_cells}</tr>
        """

        for row in data_rows:
            html += "<tr>"
            for idx in visible_indices:
                val = row[idx]
                if idx == 0:
                    html += f"<td><b>{val}</b></td>"
                elif idx in [1, 2, 3, 5, 6, 7]:
                    txt = fmt_inr(val, 2) if isinstance(val, (int, float)) else ""
                    html += f"<td class='num'>{txt}</td>"
                elif idx == 8 and show_more:
                    if isinstance(val, (int, float)):
                        cls = "num red" if val > 1.0 else "num"
                        html += f"<td class='{cls}'>{val:.1f}%</td>"
                    else:
                        html += "<td></td>"
                else:
                    html += "<td></td>"
            html += "</tr>"

        html += "<tr class='tot'>"
        for idx in visible_indices:
            val = totals[idx]
            if idx == 0:
                html += f"<td>{val}</td>"
            elif idx in [1, 2, 3, 5, 6, 7]:
                txt = fmt_inr(val, 2) if isinstance(val, (int, float)) else ""
                html += f"<td class='num'>{txt}</td>"
            else:
                html += "<td></td>"
        html += "</tr></table>"
        return html

    def render_search_table(divn, find_by, search_label, p1_from, p1_to, matched, total_qty, total_val):
        find_lbl = {'CC': 'Cost-Cen', 'MIS': 'Mis', 'ITEM': 'Item'}.get(find_by, find_by)
        html = f"""
        <table class="rpt-table">
            <tr class="r9">
                <td colspan="7" style="text-align:left;">
                    =====Search=== | Divn: {divn} | Find: {find_lbl} ({search_label}) | {fmt_dd_mmm_yy(p1_from)} to {fmt_dd_mmm_yy(p1_to)} | Records: {len(matched)}
                </td>
            </tr>
            <tr class="r10">
                <th>Doc-no</th>
                <th>Date</th>
                <th>Item</th>
                <th>Desc</th>
                <th>Qty</th>
                <th>Value</th>
                <th>CC-Code</th>
            </tr>
        """

        if not matched:
            html += """
            <tr>
                <td colspan="7" style="text-align:center;color:#475569;">No matching records found.</td>
            </tr>
            """
        else:
            for r in matched:
                html += f"""
                <tr>
                    <td><b>{r['doc_no']}</b></td>
                    <td>{fmt_dd_mmm_yy(r['date'])}</td>
                    <td>{r['item']}</td>
                    <td>{r['desc']}</td>
                    <td class="num">{fmt_inr(r['qty'], 2)}</td>
                    <td class="num">{fmt_inr(r['value'], 2)}</td>
                    <td>{r['cc']}</td>
                </tr>
                """

        html += f"""
            <tr class="tot">
                <td colspan="4"><b>TOTAL</b></td>
                <td class="num"><b>{fmt_inr(total_qty, 2)}</b></td>
                <td class="num"><b>{fmt_inr(total_val, 2)}</b></td>
                <td></td>
            </tr>
        </table>
        """
        return html

    def render_mis_summary_cards(s):
        if s.get('mode') == 'F_MIS':
            return f"""
            <div class="mis-sum-grid fmis-grid">
                <div class="mis-sum-box hi"><div class="k">Materials:</div><div class="v">{fmt_inr(s['materials'], 2)}</div></div>
                <div class="mis-sum-box"><div class="k">Services:</div><div class="v">{fmt_inr(s['services'], 2)}</div></div>
                <div class="mis-sum-box hi"><div class="k">Total:</div><div class="v">{fmt_inr(s['total'], 2)}</div></div>
                <div class="mis-sum-box pton"><div class="k">Materials/Ton:</div><div class="v">{fmt_inr(s['mtrl_rate_per_ton'], 2)}</div></div>
                <div class="mis-sum-box pton"><div class="k">Ser per Ton:</div><div class="v">{fmt_inr(s['ser_per_ton'], 2)}</div></div>
                <div class="mis-sum-box hi"><div class="k">Total cost/Ton:</div><div class="v">{fmt_inr(s['total_cost_per_ton'], 2)}</div></div>
            </div>
            """

        return f"""
        <div class="mis-sum-grid">
            <div class="mis-sum-box"><div class="k">Store Materials:</div><div class="v">{fmt_inr(s['store_materials'], 2)}</div></div>
            <div class="mis-sum-box"><div class="k">Coal Purchases:</div><div class="v">{fmt_inr(s['coal_purchases'], 2)}</div></div>
            <div class="mis-sum-box"><div class="k">Capital Purchases:</div><div class="v">{fmt_inr(s['capital_purchases'], 2)}</div></div>
            <div class="mis-sum-box hi"><div class="k">Total Materials:</div><div class="v">{fmt_inr(s['total_materials'], 2)}</div></div>
            <div class="mis-sum-box"><div class="k">Services (incl Coal Frt):</div><div class="v">{fmt_inr(s['services'], 2)}</div></div>
            <div class="mis-sum-box hi"><div class="k">Total Purchase cost:</div><div class="v">{fmt_inr(s['total_purchase_cost'], 2)}</div></div>
            <div class="mis-sum-box pton"><div class="k">Mtrls(W/Rolls) Per Ton:</div><div class="v">{fmt_inr(s['mtrls_w_rolls_per_ton'], 2)}</div></div>
            <div class="mis-sum-box pton"><div class="k">Rolls per Ton:</div><div class="v">{fmt_inr(s['rolls_per_ton'], 2)}</div></div>
            <div class="mis-sum-box pton"><div class="k">Coal/Ton (Excl Frt):</div><div class="v">{fmt_inr(s['coal_incl_frt_per_ton'], 2)}</div></div>
            <div class="mis-sum-box pton"><div class="k">Coal-Freight/Ton:</div><div class="v">{fmt_inr(s['coal_frt_per_ton'], 2)}</div></div>
            <div class="mis-sum-box pton"><div class="k">Coal (with Frt) per Ton:</div><div class="v">{fmt_inr(s['coal_with_frt_per_ton'], 2)}</div></div>
            <div class="mis-sum-box pton"><div class="k">Services (excl Coal Frt) per Ton:</div><div class="v">{fmt_inr(s['services_excl_coal_frt_per_ton'], 2)}</div></div>
            <div class="mis-sum-box pton"><div class="k">Capital cost per Ton:</div><div class="v">{fmt_inr(s['cap_pur_per_ton'], 2)}</div></div>
            <div class="mis-sum-box pton"><div class="k">Cap Pur per Ton:</div><div class="v">{fmt_inr(s['cap_pur_per_ton'], 2)}</div></div>
            <div class="mis-sum-box pton"><div class="k">Service per Ton (Incl Coal Frt):</div><div class="v">{fmt_inr(s['service_per_ton'], 2)}</div></div>
            <div class="mis-sum-box hi"><div class="k">Total Cost per Ton:</div><div class="v">{fmt_inr(s['total_cost_per_ton'], 2)}</div></div>
        </div>
        """

    def render_unconsidered_table(unconsidered):
        if not unconsidered:
            return """
            <table class="rpt-table">
                <tr class="uncons-hdr">
                    <td colspan="7" style="text-align:left;">Unmapped / Unconsidered Items (0 records)</td>
                </tr>
                <tr><td colspan="7" style="text-align:center;color:#475569;">All items in this period are mapped.</td></tr>
            </table>
            """

        tot_qty = sum(to_number(u[4]) for u in unconsidered)
        tot_val = sum(to_number(u[5]) for u in unconsidered)

        html = f"""
        <table class="rpt-table">
            <tr class="uncons-hdr">
                <td colspan="7" style="text-align:left;">Unmapped / Unconsidered Items ({len(unconsidered)} records)</td>
            </tr>
            <tr class="r10">
                <th>Item</th>
                <th>Doc-No</th>
                <th>Date</th>
                <th>Desc</th>
                <th>Qty</th>
                <th>Value</th>
                <th>Cost-Code</th>
            </tr>
        """

        for u in unconsidered:
            doc_no, dt_val, item_cd, desc_txt, q_v, v_v, cc_cd = u
            html += f"""
            <tr>
                <td><b>{item_cd}</b></td>
                <td>{doc_no}</td>
                <td>{fmt_dd_mmm_yy(dt_val)}</td>
                <td>{desc_txt}</td>
                <td class="num">{fmt_inr(to_number(q_v), 2)}</td>
                <td class="num">{fmt_inr(to_number(v_v), 2)}</td>
                <td>{cc_cd}</td>
            </tr>
            """

        html += f"""
            <tr class="tot">
                <td colspan="4">TOTAL UNMAPPED</td>
                <td class="num">{fmt_inr(tot_qty, 2)}</td>
                <td class="num">{fmt_inr(tot_val, 2)}</td>
                <td></td>
            </tr>
        </table>
        """
        return html

    def render_mis_table(divn, sort_by, preview_rows, unconsidered, show_more=False):
        mode_lbl = "R-Mis" if sort_by == 'R_MIS' else "F-Mis"
        if show_more:
            cols = 8
            headers_html = """
                <th>Link</th>
                <th>Particulars</th>
                <th>Qty</th>
                <th>Value</th>
                <th>Rate/Ton</th>
                <th>P-Value</th>
                <th>P-Rate/Ton</th>
                <th>Diff</th>
            """
        else:
            cols = 5
            headers_html = """
                <th>Link</th>
                <th>Particulars</th>
                <th>Qty</th>
                <th>Value</th>
                <th>Rate/Ton</th>
            """

        html = f"""
        <table class="rpt-table">
            <tr class="r9">
                <td colspan="{cols}" style="text-align:left;">{mode_lbl} List Summary | Divn: {divn}</td>
            </tr>
            <tr class="r10">{headers_html}</tr>
        """

        for r in preview_rows:
            if sort_by == 'R_MIS' and normalize(r.get('link')) == 'CHK' and normalize(r.get('particulars')) == 'ITEM':
                continue

            is_heading = r.get('is_heading', False)
            if is_heading:
                tr_cls = " class='hdr-row'"
                q_str = ""
                v_str = ""
                r_str = ""
                pv_str = ""
                pr_str = ""
                diff_str = ""
                diff_cls = "num"
                part_html = f"<b>{r['particulars']}</b>"
            else:
                tr_cls = " class='sub-row'" if r['is_sub'] else ""
                q_str = fmt_inr(r['qty'], 2) if isinstance(r['qty'], (int, float)) else ""
                v_str = fmt_inr(r['val'], 2) if isinstance(r['val'], (int, float)) else ""
                r_str = fmt_inr(r['rate'], 2) if isinstance(r['rate'], (int, float)) else ""
                pv_str = fmt_inr(r['p_val'], 2) if isinstance(r['p_val'], (int, float)) else ""
                pr_str = fmt_inr(r['p_rate'], 2) if isinstance(r['p_rate'], (int, float)) else ""
                if isinstance(r['diff'], (int, float)):
                    diff_cls = "num red" if r['diff'] > 1.0 else "num"
                    diff_str = fmt_inr(r['diff'], 2)
                else:
                    diff_cls = "num"
                    diff_str = ""
                part_html = r['particulars']

            if show_more:
                html += f"""
                <tr{tr_cls}>
                    <td>{r['link']}</td>
                    <td>{part_html}</td>
                    <td class="num">{q_str}</td>
                    <td class="num">{v_str}</td>
                    <td class="num">{r_str}</td>
                    <td class="num">{pv_str}</td>
                    <td class="num">{pr_str}</td>
                    <td class="{diff_cls}">{diff_str}</td>
                </tr>
                """
            else:
                html += f"""
                <tr{tr_cls}>
                    <td>{r['link']}</td>
                    <td>{part_html}</td>
                    <td class="num">{q_str}</td>
                    <td class="num">{v_str}</td>
                    <td class="num">{r_str}</td>
                </tr>
                """
        html += "</table>"
        html += render_unconsidered_table(unconsidered)
        return html

    def wipe_all_output():
        global latest_report_bytes
        latest_report_bytes = None
        btn_download.layout.display = 'none'
        with dl_area:
            clear_output()
        with summary_cards_out:
            clear_output()
        with table_out:
            clear_output()
        with out_area:
            clear_output()

    def reset_uploaded_mis_files():
        build_mis_file_controls()
        sync_mis_and_prev_controls()

    def on_refresh_clicked(b):
        wipe_all_output()
        reset_uploaded_mis_files()

    def on_close_clicked(b):
        global EXCEL_BYTES, latest_report_bytes
        EXCEL_BYTES = None
        latest_report_bytes = None
        wipe_all_output()
        app_root.layout.display = 'none'
        with out_area:
            clear_output()
            display(HTML("""
            <div class="code-running" style="background:#fef2f2;border-left-color:#dc2626;color:#991b1b;">
                Session closed. Exiting...
            </div>
            <script>
                try { window.open('', '_self', ''); window.close(); } catch (e) {}
                setTimeout(function() {
                    try { window.top.location.replace('about:blank'); }
                    catch (e) { window.location.replace('about:blank'); }
                }, 150);
            </script>
            """))

    def on_submit_clicked(b):
        global latest_report_bytes, latest_report_filename
        btn_submit.disabled = True
        btn_refresh.disabled = True
        btn_close.disabled = True
        wipe_all_output()

        with out_area:
            clear_output()
            display(HTML("<div class='code-running'>Code Running</div>"))

        try:
            divn = w_divn.value
            sort_by = w_sort.value
            p1_f, p1_t = w_p1_from.value, w_p1_to.value

            if sort_by == 'SEARCH':
                mis_bytes, _ = extract_upload_bytes(fu_mis)
                matched, total_qty, total_val, search_label = run_search_report(
                    divn, w_find.value, w_filter.value, p1_f, p1_t,
                    mis_bytes=mis_bytes, sort_mode=w_search_sort.value
                )
                with out_area:
                    clear_output()
                with table_out:
                    clear_output()
                    display(HTML(render_search_table(
                        divn, w_find.value, search_label, p1_f, p1_t, matched, total_qty, total_val
                    )))
                return

            validate_mis_divn_match(divn, sort_by)
            prod = float(w_prod.value or 0)
            show_more = (w_more.value == 'Yes')
            p2_f, p2_t = (w_p2_from.value, w_p2_to.value) if show_more else (None, None)
            p2_prod = float(w_p2_prod.value or 0) if show_more else 0.0

            if sort_by in ('R_MIS', 'F_MIS'):
                mis_bytes, mis_name = extract_upload_bytes(fu_mis)
                trial_bytes, trial_name = extract_upload_bytes(fu_trial)
                p_trial_bytes, p_trial_name = extract_upload_bytes(fu_p_trial) if show_more else (None, None)
                preview_rows, summary_data, unconsidered, rep_bytes, rep_name = run_mis_list_summary(
                    divn, sort_by, p1_f, p1_t, prod, mis_bytes, trial_bytes,
                    show_more=show_more, p2_from=p2_f, p2_to=p2_t, p2_prod=p2_prod, p_trial_bytes=p_trial_bytes,
                    mis_name=mis_name or '', trial_name=trial_name or '', p_trial_name=p_trial_name or ''
                )
                latest_report_bytes = rep_bytes
                latest_report_filename = rep_name
                btn_download.layout.display = 'inline-flex'

                with out_area:
                    clear_output()
                with summary_cards_out:
                    clear_output()
                    display(HTML(render_mis_summary_cards(summary_data)))
                with table_out:
                    clear_output()
                    display(HTML(render_mis_table(divn, sort_by, preview_rows, unconsidered, show_more=show_more)))
            else:
                data_rows, totals, headers, sort_label, rep_bytes, rep_name = run_report(
                    divn, sort_by, p1_f, p1_t, prod, show_more, p2_f, p2_t, p2_prod=p2_prod
                )
                latest_report_bytes = rep_bytes
                latest_report_filename = rep_name
                btn_download.layout.display = 'inline-flex'

                with out_area:
                    clear_output()
                with table_out:
                    clear_output()
                    display(HTML(render_html_table(divn, sort_label, headers, data_rows, totals, show_more)))
        except Exception as e:
            latest_report_bytes = None
            btn_download.layout.display = 'none'
            with out_area:
                clear_output()
                display(HTML(f"<p style='color:#dc2626;margin-top:12px;font-family:Segoe UI,Arial;'><b>Error:</b> {e}</p>"))
        finally:
            btn_submit.disabled = False
            btn_refresh.disabled = False
            btn_close.disabled = False

    def on_download_clicked(b):
        if not latest_report_bytes:
            return
        with dl_area:
            clear_output()
            b64 = base64.b64encode(latest_report_bytes).decode("ascii")
            display(HTML(f"""
            <a id="auto_dl_link"
               href="data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,{b64}"
               download="{latest_report_filename}"
               style="display:none;">Download</a>
            <script>
                document.getElementById("auto_dl_link").click();
            </script>
            """))

    btn_submit.on_click(on_submit_clicked)
    btn_refresh.on_click(on_refresh_clicked)
    btn_close.on_click(on_close_clicked)
    btn_download.on_click(on_download_clicked)

    form_container = widgets.VBox([
        widgets.HTML("<div class='cr-header'>MIS-Report : Jairaj Ispat Ltd</div>"),
        row_divn,
        row_sort,
        mis_files_row,
        row_dates,
        row_prod,
        search_sort_row,
        prev_period_row,
        widgets.HBox([btn_submit, btn_refresh, btn_close, btn_download], layout=widgets.Layout(align_items='center', margin='14px 0 4px 108px')),
        dl_area
    ])
    form_container.add_class('cr-card')

    sync_mis_and_prev_controls()
    app_root = widgets.VBox([
        form_container,
        summary_cards_out,
        table_out
    ])
    display(widgets.VBox([
        app_root,
        out_area
    ]))
