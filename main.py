#!/usr/bin/env python3

import webview
import json
import os
import sys
from pathlib import Path

try:
    import openpyxl
except ImportError:
    print("Installing openpyxl...")
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl"])
    import openpyxl


LV_VSD_SIZES = [
    0.37, 0.55, 0.75, 1.1, 1.5, 2.2, 3.0, 4.0, 5.5, 7.5,
    11, 15, 18.5, 22, 30, 37, 45, 55, 75, 90,
    110, 132, 160, 200, 250, 315, 355, 400, 450, 500, 560, 630, 710, 800
]

MV_VSD_SIZES = [
    110, 132, 160, 200, 250, 315, 355, 400, 450, 500,
    560, 630, 710, 800, 900, 1000, 1120, 1250, 1400, 1600,
    1800, 2000, 2500, 3000, 3500, 4000, 5000
]

# Example indicative rates for demo / estimation only — not vendor quotations.
# Replace with project-specific rates before using for real estimates.
BUDGET_RATES = {
    'lv_vsd': 100,       # AUD per kW (example placeholder)
    'mv_vsd': 200,       # AUD per kW (example placeholder)
    'bypass_2c': 0.15,
    'bypass_3c': 0.30,
    'bypass_int': 0.25,
    'filter_lr': 0.05,
    'filter_dvdt': 0.10,
    'filter_sine': 0.15,
    'filter_emc': 0.08,
    'filter_12p': 0.35,
    'filter_18p': 0.50,
    'filter_afe': 0.60,
    'enclosure_ip54': 0.10,
    'enclosure_ip55': 0.15,
    'enclosure_ip65': 0.25,
    'enclosure_ip66': 0.30,
}


PACKAGE_KEYWORDS = [
    'package', 'vendor', 'supplier', 'oem', 'skid', 'by others',
    'mechanical', 'mech supply', 'not in scope', 'excluded',
    'pump package', 'compressor package', 'fan package'
]


def get_next_vsd_size(motor_kw, voltage=415):
    sizes = MV_VSD_SIZES if voltage > 1000 else LV_VSD_SIZES
    for size in sizes:
        if size >= motor_kw:
            return size
    return sizes[-1]


def get_default_enclosure(voltage):
    if voltage > 1000:
        return "IP42"
    return "IP54"


def _safe_float(val, default=0):
    try:
        return float(val)
    except (ValueError, TypeError):
        return default


def _safe_int(val, default=0):
    try:
        return int(float(str(val).replace('V', '').replace('v', '').strip()))
    except (ValueError, TypeError):
        return default


def _find_col_map(ws, max_scan=15):
    header_row = None
    col_map = {}
    for row_idx in range(1, min(max_scan + 1, ws.max_row + 1)):
        for cell in ws[row_idx]:
            val = str(cell.value).strip().lower() if cell.value else ""
            ci = cell.column - 1
            if val in ('tag no.', 'tag no', 'tag'):
                col_map['tag'] = ci
                header_row = row_idx
            elif val in ('service description', 'description', 'load description',
                         'equipment description', 'desc'):
                col_map['description'] = ci
            elif val in ('drive type', 'starter type', 'start method', 'starter'):
                col_map['drive_type'] = ci
            elif val in ('voltage (v)', 'voltage', 'supply voltage', 'rated voltage'):
                col_map['voltage'] = ci
            elif val in ('nameplate power \n(kw)', 'nameplate power (kw)',
                         'motor kw', 'rated kw', 'load kw'):
                col_map['motor_kw'] = ci
            elif 'calculated' in val and 'current' in val:
                col_map['current'] = ci
            elif val in ('nameplate power \nfactor', 'nameplate power factor',
                         'power factor', 'pf', 'cos phi'):
                col_map['pf'] = ci
            elif val in ('process area', 'area', 'plant area', 'zone'):
                col_map['area'] = ci
            elif val in ('switchboard', 'swb', 'mcc', 'fed from', 'supply board'):
                col_map['switchboard'] = ci
            elif val in ('equipment type', 'equip type', 'type'):
                col_map['equip_type'] = ci
    return header_row, col_map


def _check_package_supply(description, notes=""):
    text = (str(description) + " " + str(notes)).lower()
    for kw in PACKAGE_KEYWORDS:
        if kw in text:
            return True
    return False


def _estimate_cost(item):
    kw = item.get('vsd_kw', 0)
    voltage = item.get('voltage', 415)
    bypass = item.get('bypass', 'No')
    filt = item.get('filter', 'None')
    enclosure = item.get('enclosure', 'IP54')

    rate = BUDGET_RATES['mv_vsd'] if voltage > 1000 else BUDGET_RATES['lv_vsd']
    base = kw * rate

    multiplier = 1.0
    if bypass in ('Yes', '2-Contactor'):
        multiplier += BUDGET_RATES['bypass_2c']
    elif bypass in ('3-Contactor', 'Auto', '3-Contactor (Auto)'):
        multiplier += BUDGET_RATES['bypass_3c']
    elif bypass in ('Integrated',):
        multiplier += BUDGET_RATES['bypass_int']

    filt_lower = filt.lower()
    if 'line reactor' in filt_lower:
        multiplier += BUDGET_RATES['filter_lr']
    elif 'dv/dt' in filt_lower or 'dvdt' in filt_lower:
        multiplier += BUDGET_RATES['filter_dvdt']
    elif 'sine' in filt_lower:
        multiplier += BUDGET_RATES['filter_sine']
    elif 'emc' in filt_lower:
        multiplier += BUDGET_RATES['filter_emc']
    elif '12' in filt_lower and 'pulse' in filt_lower:
        multiplier += BUDGET_RATES['filter_12p']
    elif '18' in filt_lower and 'pulse' in filt_lower:
        multiplier += BUDGET_RATES['filter_18p']
    elif 'active' in filt_lower or 'afe' in filt_lower:
        multiplier += BUDGET_RATES['filter_afe']

    enc = enclosure.upper()
    if enc in ('IP54',):
        multiplier += BUDGET_RATES['enclosure_ip54']
    elif enc in ('IP55',):
        multiplier += BUDGET_RATES['enclosure_ip55']
    elif enc in ('IP65',):
        multiplier += BUDGET_RATES['enclosure_ip65']
    elif enc in ('IP66',):
        multiplier += BUDGET_RATES['enclosure_ip66']

    return round(base * multiplier, 0)


def _check_derating(vsd_kw, ambient_temp=40, altitude=0):
    derating = 1.0

    if ambient_temp > 55:
        derating *= 0.82
    elif ambient_temp > 50:
        derating *= 0.90
    elif ambient_temp > 45:
        derating *= 0.95
    elif ambient_temp > 40:
        derating *= 0.97

    if altitude > 3000:
        derating *= 0.90
    elif altitude > 2000:
        derating *= 0.95
    elif altitude > 1500:
        derating *= 0.97

    if derating < 1.0:
        required_kw = vsd_kw / derating
        return {
            'derating_factor': round(derating, 3),
            'effective_kw': round(vsd_kw * derating, 1),
            'required_kw': round(required_kw, 1),
            'needs_upsize': required_kw > vsd_kw
        }
    return {
        'derating_factor': 1.0,
        'effective_kw': vsd_kw,
        'required_kw': vsd_kw,
        'needs_upsize': False
    }


def _extract_vsd_rows(ws, header_row, col_map, source_sheet, item_id_start, abb_catalogue):
    fallback_map = {
        'tag': 7,
        'description': 9,
        'drive_type': 17,
        'voltage': 16,
        'motor_kw': 19,
        'current': 20,
        'pf': 18,
        'area': 3,
        'switchboard': 5,
        'equip_type': 10
    }
    if not header_row:
        header_row = 8
        col_map = fallback_map

    items = []
    item_id = item_id_start

    for row in ws.iter_rows(min_row=header_row + 1, max_row=ws.max_row, values_only=False):
        cells = [c.value for c in row]
        drive_col = col_map.get('drive_type', 17)
        if drive_col >= len(cells):
            continue
        drive_type = str(cells[drive_col] or "").strip().upper()
        if 'VSD' not in drive_type and 'VFD' not in drive_type:
            continue

        def gv(key, default=""):
            idx = col_map.get(key)
            if idx is not None and idx < len(cells):
                return cells[idx] if cells[idx] is not None else default
            return default

        tag = str(gv('tag', '')).strip()
        if not tag:
            continue

        motor_kw = _safe_float(gv('motor_kw', 0))
        voltage_num = _safe_int(gv('voltage', 415), 415)
        current = round(_safe_float(gv('current', 0)), 1)
        pf = _safe_float(gv('pf', 0.85), 0.85)
        description = str(gv('description', '')).strip()

        vsd_kw = get_next_vsd_size(motor_kw, voltage_num)
        vsd_type = "MV" if voltage_num > 1000 else "LV"

        abb = _match_abb(vsd_kw, voltage_num, abb_catalogue)

        is_package = _check_package_supply(description)

        item_id += 1
        items.append({
            "id": item_id,
            "tag": tag,
            "description": description,
            "area": str(gv('area', '')).strip(),
            "switchboard": str(gv('switchboard', '')).strip(),
            "voltage": voltage_num,
            "motor_kw": motor_kw,
            "motor_current": current,
            "pf": pf,
            "vsd_kw": vsd_kw,
            "vsd_type": vsd_type,
            "enclosure": abb.get('ip', get_default_enclosure(voltage_num)),
            "bypass": "No",
            "filter": "None",
            "brand": abb.get('brand', ''),
            "model": abb.get('part_no', ''),
            "abb_frame": abb.get('frame', ''),
            "abb_height": abb.get('height', ''),
            "abb_width": abb.get('width', ''),
            "abb_depth": abb.get('depth', ''),
            "abb_weight": abb.get('weight', ''),
            "abb_heat_loss": abb.get('heat_loss', ''),
            "notes": "PACKAGE SUPPLY?" if is_package else "",
            "source_sheet": source_sheet,
            "cable_length": 0,
            "ambient_temp": 40,
            "budget_cost": 0,
            "is_package": is_package,
            "selected": False
        })

    return items, item_id


def _match_abb(vsd_kw, voltage, catalogue):
    if not catalogue or voltage > 1000:
        return {}
    for entry in catalogue:
        if entry['motor_kw'] >= vsd_kw:
            return entry
    return {}


def _parse_abb_catalogue(ws):
    catalogue = []
    for row in ws.iter_rows(min_row=9, max_row=ws.max_row, values_only=False):
        cells = [c.value for c in row]
        if len(cells) < 44:
            continue
        motor_kw = cells[35]
        part_no = cells[36]
        if motor_kw is None or part_no is None:
            continue
        try:
            mkw = float(str(motor_kw).replace(',', '.'))
        except (ValueError, TypeError):
            continue

        ip_raw = cells[37]
        ip_str = f"IP{int(ip_raw)}" if ip_raw else ""

        catalogue.append({
            'motor_kw': mkw,
            'part_no': str(part_no),
            'brand': 'ABB',
            'ip': ip_str,
            'frame': str(cells[38] or ''),
            'height': _safe_float(cells[39]),
            'width': _safe_float(cells[40]),
            'depth': _safe_float(cells[41]),
            'weight': _safe_float(cells[42]),
            'heat_loss': _safe_float(cells[43])
        })
    return catalogue


def _parse_vsd_cabinet_sizes(ws):
    cabinets = []
    for row in ws.iter_rows(min_row=9, max_row=ws.max_row, values_only=False):
        cells = [c.value for c in row]
        if len(cells) < 34:
            continue
        design_kw = cells[29]
        if design_kw is None:
            continue
        try:
            dkw = float(design_kw)
        except (ValueError, TypeError):
            continue
        cabinets.append({
            'design_kw': dkw,
            'width': _safe_float(cells[30]),
            'height': _safe_float(cells[31]),
            'depth': _safe_float(cells[32])
        })
    return cabinets


def _parse_module_sizes(ws):
    mcc_data = []
    vsd_panel_data = []
    vsd_panel_abb = []

    for row in ws.iter_rows(min_row=4, max_row=8, values_only=False):
        cells = [c.value for c in row]
        if len(cells) < 2 or not cells[1]:
            continue
        swb = cells[1]
        mcc_data.append({
            'switchboard': str(swb),
            'substation': str(cells[2] or ''),
            'sum_modules': cells[3],
            'tiers_rounded': cells[5],
            'total_tiers': cells[13] if len(cells) > 13 else None,
            'total_length_mm': cells[15] if len(cells) > 15 else None,
            'total_weight_kg': cells[16] if len(cells) > 16 else None,
            'mcc_room_length_mm': cells[18] if len(cells) > 18 else None
        })

    for row in ws.iter_rows(min_row=17, max_row=25, values_only=False):
        cells = [c.value for c in row]
        if len(cells) < 3 or not cells[1]:
            continue
        sub = str(cells[1])
        if 'SUB' not in sub.upper() and 'sub' not in sub.lower():
            continue
        vsd_panel_data.append({
            'substation': sub,
            'vsd_count': str(cells[2] or ''),
            'biggest_vsd': str(cells[3] or ''),
            'total_width_mm': str(cells[4] or ''),
            'max_depth_mm': str(cells[5] or '') if len(cells) > 5 else ''
        })

    for row in ws.iter_rows(min_row=30, max_row=38, values_only=False):
        cells = [c.value for c in row]
        if len(cells) < 3 or not cells[1]:
            continue
        sub = str(cells[1])
        if 'SUB' not in sub.upper():
            continue
        vsd_panel_abb.append({
            'substation': sub,
            'vsd_count': str(cells[2] or ''),
            'biggest_vsd': str(cells[3] or ''),
            'width_le45kw': str(cells[4] or ''),
            'width_gt45kw': str(cells[5] or ''),
            'max_depth_mm': str(cells[6] or '') if len(cells) > 6 else '',
            'daisy_chain': str(cells[7] or '') if len(cells) > 7 else ''
        })

    return {
        'mcc': mcc_data,
        'vsd_panels': vsd_panel_data,
        'vsd_panels_abb': vsd_panel_abb,
        'notes': [
            'Trefoil arrangement for VSDs <= 45 kW, width factor = 0.78',
            '50 mm gap between VSDs (or panels)',
            'Consider 10% spare space for total'
        ]
    }


def _parse_total_loadings(ws):
    sections = []
    current_section = None

    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=False):
        cells = [c.value for c in row]
        if cells[0] and isinstance(cells[0], str) and ('Feeds' in cells[0] or 'Switchroom' in cells[0]):
            current_section = {'title': cells[0], 'rows': []}
            sections.append(current_section)
            continue

        if current_section is None:
            continue

        if cells[0] == 'Item' or cells[0] == 'Bus Distribution':
            continue

        if cells[0] is not None and (isinstance(cells[0], (int, float)) or cells[0] == 'Totals'):
            current_section['rows'].append({
                'item': str(cells[0]),
                'switchroom': str(cells[1] or ''),
                'switchboard': str(cells[2] or ''),
                'description': str(cells[3] or ''),
                'bus': str(cells[4] or ''),
                'conn_current': round(_safe_float(cells[5]), 1),
                'conn_kw': round(_safe_float(cells[6]), 1),
                'max_current': round(_safe_float(cells[7]), 1),
                'max_kw': round(_safe_float(cells[8]), 1),
                'max_kva': round(_safe_float(cells[9]), 1),
                'max_kvar': round(_safe_float(cells[10]), 1),
                'tx_arrangement': str(cells[11] or ''),
                'tx_number': str(cells[12] or ''),
                'tx_rating_kva': str(cells[13] or ''),
                'tx_loading_pct': round(_safe_float(cells[14]) * 100, 1) if _safe_float(cells[14]) <= 1 else round(_safe_float(cells[14]), 1)
            })

    return sections


def _parse_ancillary(ws, header_row, col_map):
    items = []
    for row in ws.iter_rows(min_row=header_row + 1, max_row=ws.max_row, values_only=False):
        cells = [c.value for c in row]
        def gv(key, default=""):
            idx = col_map.get(key)
            if idx is not None and idx < len(cells):
                return cells[idx] if cells[idx] is not None else default
            return default

        desc = str(gv('description', '')).strip()
        if not desc:
            continue

        items.append({
            'description': desc,
            'voltage': _safe_int(gv('voltage', 0), 0),
            'drive_type': str(gv('drive_type', '')).strip(),
            'kw': _safe_float(gv('motor_kw', 0))
        })
    return items


def _parse_motor_data(ws):
    motors = []
    for row in ws.iter_rows(min_row=6, max_row=ws.max_row, values_only=False):
        cells = [c.value for c in row]
        if not cells[0] or not isinstance(cells[0], (int, float)):
            continue
        motors.append({
            'kw': cells[0],
            'eff_50': _safe_float(cells[2]),
            'eff_75': _safe_float(cells[3]),
            'eff_100': _safe_float(cells[4]),
            'pf_50': _safe_float(cells[5]),
            'pf_75': _safe_float(cells[6]),
            'pf_100': _safe_float(cells[7])
        })
    return motors


def _parse_cover_page(ws):
    """Extract generic project metadata from a cover sheet (label-agnostic)."""
    import re
    info = {}
    for row in ws.iter_rows(min_row=1, max_row=55, values_only=False):
        for cell in row:
            val = cell.value
            if val is None:
                continue
            s = str(val).strip()
            if len(s) > 100:
                continue
            lower = s.lower()
            if 'client' not in info and re.search(r'\b(pty\.?\s*ltd|limited|inc\.?|llc)\b', s, re.I):
                info['client'] = s
            elif 'project_no' not in info and re.match(r'^[A-Z]{0,3}\d{2,}[A-Z0-9\-]*$', s) and len(s) < 24:
                info['project_no'] = s
            elif 'doc_no' not in info and re.search(r'\b(EL|DOC|DWG)[-_ ]?[A-Z0-9]+', s, re.I) and len(s) < 40:
                info['doc_no'] = s
            elif 'project_name' not in info and ('project' in lower or 'title' in lower) and len(s) > 8:
                # Prefer values that look like titles rather than labels alone
                if lower not in ('project', 'project name', 'project title', 'title'):
                    info['project_name'] = s
            elif s == 'Electrical Load List':
                info['doc_title'] = s
    return info


def _find_duplicates(items):
    tag_counts = {}
    for item in items:
        tag = item['tag']
        if tag:
            if tag not in tag_counts:
                tag_counts[tag] = []
            tag_counts[tag].append(item['id'])
    return {tag: ids for tag, ids in tag_counts.items() if len(ids) > 1}


class Api:
    def __init__(self):
        self.window = None
        self.current_file = None
        self.vsd_data = []
        self.abb_catalogue = []
        self.vsd_cabinets = []
        self.module_sizes = {}
        self.total_loadings = []
        self.ancillary_items = []
        self.motor_data = []
        self.project_info = {}
        self.sheet_summary = []
        self.cable_schedule = {}
        self.area_ip_map = {}
        self.previous_data = []

    def import_el_list(self):
        file_types = ('Excel Files (*.xlsx;*.xls)', 'CSV Files (*.csv)', 'All Files (*.*)')
        result = self.window.create_file_dialog(
            webview.OPEN_DIALOG,
            allow_multiple=False,
            file_types=file_types
        )
        if not result or len(result) == 0:
            return json.dumps({"status": "cancelled"})

        filepath = result[0]
        self.current_file = filepath
        return self._parse_el_list(filepath)

    def import_specific_file(self, filepath):
        self.current_file = filepath
        return self._parse_el_list(filepath)

    def _parse_el_list(self, filepath):
        try:
            wb = openpyxl.load_workbook(filepath, data_only=True)
            self.sheet_summary = []

            if self.vsd_data:
                self.previous_data = [dict(item) for item in self.vsd_data]

            self.vsd_data = []
            item_id = 0

            if 'Cover Page' in wb.sheetnames:
                self.project_info = _parse_cover_page(wb['Cover Page'])
                self.sheet_summary.append({
                    'name': 'Cover Page', 'type': 'Project Info',
                    'detail': f"{self.project_info.get('project_name', '')} ({self.project_info.get('project_no', '')})",
                    'vsd_items': 0
                })

            if 'Constants' in wb.sheetnames:
                ws_const = wb['Constants']
                self.abb_catalogue = _parse_abb_catalogue(ws_const)
                self.vsd_cabinets = _parse_vsd_cabinet_sizes(ws_const)
                self.sheet_summary.append({
                    'name': 'Constants', 'type': 'Reference Data',
                    'detail': f"ABB ACS880 catalogue ({len(self.abb_catalogue)} sizes), VSD cabinet dims ({len(self.vsd_cabinets)} sizes), motor constants, feeder sizes",
                    'vsd_items': 0
                })

            equipment_sheets = []
            for name in wb.sheetnames:
                if name in ('Cover Page', 'Constants', 'Total Loadings', 'Module Sizes',
                            'WEG motor info', 'Teco', "DON'T PRINT-->"):
                    continue
                ws = wb[name]
                hr, cm = _find_col_map(ws)
                if cm.get('drive_type') is not None:
                    equipment_sheets.append((name, ws, hr, cm))

            if not equipment_sheets:
                # Fallback: first non-reference sheet (generic workbooks without typed headers)
                skip = {'Cover Page', 'Constants', 'Total Loadings', 'Module Sizes',
                        'WEG motor info', 'Teco', "DON'T PRINT-->", 'Ancillary'}
                for name in wb.sheetnames:
                    if name not in skip:
                        equipment_sheets.append((name, wb[name], None, {}))
                        break

            for sheet_name, ws, hr, cm in equipment_sheets:
                items, item_id = _extract_vsd_rows(ws, hr, cm, sheet_name, item_id, self.abb_catalogue)
                self.vsd_data.extend(items)
                total_rows = ws.max_row - (hr or 7)
                self.sheet_summary.append({
                    'name': sheet_name, 'type': 'Equipment List',
                    'detail': f"{total_rows} equipment rows, {len(items)} VSD items extracted",
                    'vsd_items': len(items)
                })

            if 'Ancillary' in wb.sheetnames:
                ws_anc = wb['Ancillary']
                hr_anc, cm_anc = _find_col_map(ws_anc)
                if hr_anc:
                    self.ancillary_items = _parse_ancillary(ws_anc, hr_anc, cm_anc)
                if not any(s['name'] == 'Ancillary' for s in self.sheet_summary):
                    self.sheet_summary.append({
                        'name': 'Ancillary', 'type': 'Equipment List',
                        'detail': f"{len(self.ancillary_items)} items (all DOL, no VSDs)",
                        'vsd_items': 0
                    })

            if 'Module Sizes' in wb.sheetnames:
                self.module_sizes = _parse_module_sizes(wb['Module Sizes'])
                self.sheet_summary.append({
                    'name': 'Module Sizes', 'type': 'Panel Sizing',
                    'detail': f"VSD panel width calcs for {len(self.module_sizes.get('vsd_panels', []))} substations",
                    'vsd_items': 0
                })

            if 'Total Loadings' in wb.sheetnames:
                self.total_loadings = _parse_total_loadings(wb['Total Loadings'])
                total_rows = sum(len(s['rows']) for s in self.total_loadings)
                self.sheet_summary.append({
                    'name': 'Total Loadings', 'type': 'Transformer Loading',
                    'detail': f"{len(self.total_loadings)} sections, {total_rows} switchboard feeds",
                    'vsd_items': 0
                })

            if 'WEG motor info' in wb.sheetnames:
                self.motor_data = _parse_motor_data(wb['WEG motor info'])
                self.sheet_summary.append({
                    'name': 'WEG motor info', 'type': 'Reference Data',
                    'detail': f"WEG 4-pole IE2 motor data ({len(self.motor_data)} sizes)",
                    'vsd_items': 0
                })

            for name in wb.sheetnames:
                if not any(s['name'] == name for s in self.sheet_summary):
                    ws = wb[name]
                    self.sheet_summary.append({
                        'name': name, 'type': 'Other',
                        'detail': f"{ws.max_row} rows (not parsed — no relevant data)",
                        'vsd_items': 0
                    })

            wb.close()

            if self.cable_schedule:
                self._apply_cable_schedule()

            if self.area_ip_map:
                self._apply_area_ip_map()

            for item in self.vsd_data:
                item['budget_cost'] = _estimate_cost(item)

            duplicates = _find_duplicates(self.vsd_data)

            total_kw = sum(item['vsd_kw'] for item in self.vsd_data)
            lv_count = sum(1 for item in self.vsd_data if item['vsd_type'] == 'LV')
            mv_count = sum(1 for item in self.vsd_data if item['vsd_type'] == 'MV')
            areas = sorted(set(item['area'] for item in self.vsd_data if item['area']))
            sheets_with_vsds = [s['name'] for s in self.sheet_summary if s['vsd_items'] > 0]
            package_count = sum(1 for item in self.vsd_data if item.get('is_package'))
            total_cost = sum(item.get('budget_cost', 0) for item in self.vsd_data)

            comparison = None
            if self.previous_data:
                comparison = self._compare_revisions()

            return json.dumps({
                "status": "ok",
                "filename": os.path.basename(filepath),
                "sheets_parsed": len(self.sheet_summary),
                "sheets_with_vsds": sheets_with_vsds,
                "count": len(self.vsd_data),
                "lv_count": lv_count,
                "mv_count": mv_count,
                "total_vsd_kw": total_kw,
                "areas": areas,
                "items": self.vsd_data,
                "sheet_summary": self.sheet_summary,
                "project_info": self.project_info,
                "abb_catalogue_count": len(self.abb_catalogue),
                "duplicates": duplicates,
                "package_count": package_count,
                "total_budget_cost": total_cost,
                "comparison": comparison
            })

        except Exception as e:
            import traceback
            return json.dumps({"status": "error", "message": str(e), "trace": traceback.format_exc()})

    def _apply_cable_schedule(self):
        for item in self.vsd_data:
            tag = item['tag']
            if tag in self.cable_schedule:
                item['cable_length'] = self.cable_schedule[tag]
                length = item['cable_length']
                if length > 100 and item['filter'] == 'None':
                    item['filter'] = 'Sine'
                    item['notes'] = (item.get('notes', '') + f' Auto: Sine filter (cable {length}m >100m)').strip()
                elif length > 50 and item['filter'] == 'None':
                    item['filter'] = 'dV/dt'
                    item['notes'] = (item.get('notes', '') + f' Auto: dV/dt filter (cable {length}m >50m)').strip()

    def _apply_area_ip_map(self):
        for item in self.vsd_data:
            area = item['area']
            if area in self.area_ip_map:
                item['enclosure'] = self.area_ip_map[area]

    def _compare_revisions(self):
        prev_by_tag = {item['tag']: item for item in self.previous_data}
        curr_by_tag = {item['tag']: item for item in self.vsd_data}

        added = [tag for tag in curr_by_tag if tag not in prev_by_tag]
        removed = [tag for tag in prev_by_tag if tag not in curr_by_tag]
        changed = []

        for tag in curr_by_tag:
            if tag in prev_by_tag:
                curr = curr_by_tag[tag]
                prev = prev_by_tag[tag]
                diffs = []
                for field in ['motor_kw', 'voltage', 'vsd_kw', 'area', 'switchboard', 'description']:
                    if curr.get(field) != prev.get(field):
                        diffs.append({
                            'field': field,
                            'old': prev.get(field),
                            'new': curr.get(field)
                        })
                if diffs:
                    changed.append({'tag': tag, 'changes': diffs})

        return {
            'added': added,
            'removed': removed,
            'changed': changed,
            'added_count': len(added),
            'removed_count': len(removed),
            'changed_count': len(changed)
        }

    def import_cable_schedule(self):
        file_types = ('Excel Files (*.xlsx;*.xls)', 'CSV Files (*.csv)', 'All Files (*.*)')
        result = self.window.create_file_dialog(
            webview.OPEN_DIALOG,
            allow_multiple=False,
            file_types=file_types
        )
        if not result or len(result) == 0:
            return json.dumps({"status": "cancelled"})

        filepath = result[0]
        try:
            self.cable_schedule = {}
            if filepath.lower().endswith('.csv'):
                import csv
                with open(filepath, 'r') as f:
                    reader = csv.reader(f)
                    header = next(reader, None)
                    if not header:
                        return json.dumps({"status": "error", "message": "Empty CSV file"})
                    tag_col = None
                    len_col = None
                    for i, h in enumerate(header):
                        hl = h.strip().lower()
                        if 'tag' in hl:
                            tag_col = i
                        elif 'length' in hl or 'route' in hl or 'metres' in hl or 'meters' in hl:
                            len_col = i
                    if tag_col is None or len_col is None:
                        return json.dumps({"status": "error", "message": "Could not find Tag and Length columns. Ensure headers contain 'Tag' and 'Length'."})
                    for row in reader:
                        if len(row) > max(tag_col, len_col):
                            tag = row[tag_col].strip()
                            length = _safe_float(row[len_col], 0)
                            if tag and length > 0:
                                self.cable_schedule[tag] = length
            else:
                wb = openpyxl.load_workbook(filepath, data_only=True)
                ws = wb.active
                tag_col = None
                len_col = None
                header_row = 1
                for row_idx in range(1, min(10, ws.max_row + 1)):
                    for cell in ws[row_idx]:
                        val = str(cell.value or '').strip().lower()
                        if 'tag' in val:
                            tag_col = cell.column - 1
                            header_row = row_idx
                        elif 'length' in val or 'route' in val or 'metres' in val or 'meters' in val:
                            len_col = cell.column - 1
                if tag_col is None or len_col is None:
                    wb.close()
                    return json.dumps({"status": "error", "message": "Could not find Tag and Length columns in cable schedule."})
                for row in ws.iter_rows(min_row=header_row + 1, max_row=ws.max_row, values_only=False):
                    cells = [c.value for c in row]
                    if len(cells) > max(tag_col, len_col):
                        tag = str(cells[tag_col] or '').strip()
                        length = _safe_float(cells[len_col], 0)
                        if tag and length > 0:
                            self.cable_schedule[tag] = length
                wb.close()

            matched = 0
            if self.vsd_data:
                self._apply_cable_schedule()
                matched = sum(1 for item in self.vsd_data if item.get('cable_length', 0) > 0)
                for item in self.vsd_data:
                    item['budget_cost'] = _estimate_cost(item)

            return json.dumps({
                "status": "ok",
                "total_cables": len(self.cable_schedule),
                "matched": matched,
                "filename": os.path.basename(filepath)
            })

        except Exception as e:
            return json.dumps({"status": "error", "message": str(e)})

    def import_area_classification(self):
        file_types = ('Excel Files (*.xlsx;*.xls)', 'CSV Files (*.csv)', 'All Files (*.*)')
        result = self.window.create_file_dialog(
            webview.OPEN_DIALOG,
            allow_multiple=False,
            file_types=file_types
        )
        if not result or len(result) == 0:
            return json.dumps({"status": "cancelled"})

        filepath = result[0]
        try:
            self.area_ip_map = {}
            if filepath.lower().endswith('.csv'):
                import csv
                with open(filepath, 'r') as f:
                    reader = csv.reader(f)
                    header = next(reader, None)
                    if not header:
                        return json.dumps({"status": "error", "message": "Empty CSV file"})
                    area_col = None
                    ip_col = None
                    for i, h in enumerate(header):
                        hl = h.strip().lower()
                        if 'area' in hl or 'location' in hl or 'zone' in hl:
                            area_col = i
                        elif 'ip' in hl or 'enclosure' in hl or 'rating' in hl:
                            ip_col = i
                    if area_col is None or ip_col is None:
                        return json.dumps({"status": "error", "message": "Could not find Area and IP columns."})
                    for row in reader:
                        if len(row) > max(area_col, ip_col):
                            area = row[area_col].strip()
                            ip = row[ip_col].strip()
                            if area and ip:
                                self.area_ip_map[area] = ip
            else:
                wb = openpyxl.load_workbook(filepath, data_only=True)
                ws = wb.active
                area_col = None
                ip_col = None
                header_row = 1
                for row_idx in range(1, min(10, ws.max_row + 1)):
                    for cell in ws[row_idx]:
                        val = str(cell.value or '').strip().lower()
                        if 'area' in val or 'location' in val or 'zone' in val:
                            area_col = cell.column - 1
                            header_row = row_idx
                        elif 'ip' in val or 'enclosure' in val or 'rating' in val:
                            ip_col = cell.column - 1
                if area_col is None or ip_col is None:
                    wb.close()
                    return json.dumps({"status": "error", "message": "Could not find Area and IP columns."})
                for row in ws.iter_rows(min_row=header_row + 1, max_row=ws.max_row, values_only=False):
                    cells = [c.value for c in row]
                    if len(cells) > max(area_col, ip_col):
                        area = str(cells[area_col] or '').strip()
                        ip = str(cells[ip_col] or '').strip()
                        if area and ip:
                            self.area_ip_map[area] = ip
                wb.close()

            updated = 0
            if self.vsd_data:
                self._apply_area_ip_map()
                updated = sum(1 for item in self.vsd_data if item['area'] in self.area_ip_map)
                for item in self.vsd_data:
                    item['budget_cost'] = _estimate_cost(item)

            return json.dumps({
                "status": "ok",
                "areas_mapped": len(self.area_ip_map),
                "updated": updated,
                "map": self.area_ip_map,
                "filename": os.path.basename(filepath)
            })

        except Exception as e:
            return json.dumps({"status": "error", "message": str(e)})

    def set_area_ip(self, area, ip_rating):
        self.area_ip_map[area] = ip_rating
        updated = 0
        for item in self.vsd_data:
            if item['area'] == area:
                item['enclosure'] = ip_rating
                item['budget_cost'] = _estimate_cost(item)
                updated += 1
        return json.dumps({"status": "ok", "updated": updated})

    def calculate_derating(self, ambient_temp, altitude):
        try:
            temp = float(ambient_temp)
            alt = float(altitude)
        except (ValueError, TypeError):
            return json.dumps({"status": "error", "message": "Invalid temperature or altitude"})

        results = []
        needs_upsize = 0
        for item in self.vsd_data:
            item['ambient_temp'] = temp
            dr = _check_derating(item['vsd_kw'], temp, alt)
            result = {
                'id': item['id'],
                'tag': item['tag'],
                'vsd_kw': item['vsd_kw'],
                'derating_factor': dr['derating_factor'],
                'effective_kw': dr['effective_kw'],
                'required_kw': dr['required_kw'],
                'needs_upsize': dr['needs_upsize']
            }
            if dr['needs_upsize']:
                needs_upsize += 1
                voltage = item['voltage']
                new_size = get_next_vsd_size(dr['required_kw'], voltage)
                result['recommended_kw'] = new_size
            results.append(result)

        return json.dumps({
            "status": "ok",
            "ambient_temp": temp,
            "altitude": alt,
            "total_items": len(results),
            "needs_upsize": needs_upsize,
            "results": results
        })

    def apply_derating(self, ambient_temp, altitude):
        try:
            temp = float(ambient_temp)
            alt = float(altitude)
        except (ValueError, TypeError):
            return json.dumps({"status": "error", "message": "Invalid temperature or altitude"})

        upsized = 0
        for item in self.vsd_data:
            item['ambient_temp'] = temp
            dr = _check_derating(item['vsd_kw'], temp, alt)
            if dr['needs_upsize']:
                old_kw = item['vsd_kw']
                new_kw = get_next_vsd_size(dr['required_kw'], item['voltage'])
                item['vsd_kw'] = new_kw
                abb = _match_abb(new_kw, item['voltage'], self.abb_catalogue)
                if abb:
                    item['model'] = abb.get('part_no', '')
                    item['abb_frame'] = abb.get('frame', '')
                    item['abb_width'] = abb.get('width', '')
                    item['abb_depth'] = abb.get('depth', '')
                    item['abb_height'] = abb.get('height', '')
                    item['abb_weight'] = abb.get('weight', '')
                    item['abb_heat_loss'] = abb.get('heat_loss', '')
                item['notes'] = (item.get('notes', '') + f' Derated: {old_kw}->{new_kw}kW @ {temp}C').strip()
                item['budget_cost'] = _estimate_cost(item)
                upsized += 1

        return json.dumps({"status": "ok", "upsized": upsized, "items": self.vsd_data})

    def get_cost_summary(self):
        if not self.vsd_data:
            return json.dumps({"status": "empty"})

        for item in self.vsd_data:
            item['budget_cost'] = _estimate_cost(item)

        total = sum(item['budget_cost'] for item in self.vsd_data)
        lv_cost = sum(item['budget_cost'] for item in self.vsd_data if item['vsd_type'] == 'LV')
        mv_cost = sum(item['budget_cost'] for item in self.vsd_data if item['vsd_type'] == 'MV')
        package_cost = sum(item['budget_cost'] for item in self.vsd_data if item.get('is_package'))
        non_package_cost = total - package_cost

        by_area = {}
        for item in self.vsd_data:
            a = item['area'] or 'Unassigned'
            if a not in by_area:
                by_area[a] = {'count': 0, 'cost': 0, 'kw': 0}
            by_area[a]['count'] += 1
            by_area[a]['cost'] += item['budget_cost']
            by_area[a]['kw'] += item['vsd_kw']

        by_size = {}
        for item in self.vsd_data:
            key = f"{item['vsd_kw']}kW {item['voltage']}V"
            if key not in by_size:
                by_size[key] = {'qty': 0, 'unit_cost': item['budget_cost'], 'total_cost': 0}
            by_size[key]['qty'] += 1
            by_size[key]['total_cost'] += item['budget_cost']

        return json.dumps({
            "status": "ok",
            "total_cost": total,
            "lv_cost": lv_cost,
            "mv_cost": mv_cost,
            "package_cost": package_cost,
            "non_package_cost": non_package_cost,
            "by_area": dict(sorted(by_area.items(), key=lambda x: x[1]['cost'], reverse=True)),
            "by_size": dict(sorted(by_size.items())),
            "rates": BUDGET_RATES,
            "item_count": len(self.vsd_data)
        })

    def get_duplicates(self):
        dupes = _find_duplicates(self.vsd_data)
        result = []
        for tag, ids in dupes.items():
            items = [item for item in self.vsd_data if item['id'] in ids]
            result.append({
                'tag': tag,
                'count': len(ids),
                'items': [{
                    'id': i['id'],
                    'description': i['description'],
                    'motor_kw': i['motor_kw'],
                    'area': i['area'],
                    'source_sheet': i['source_sheet']
                } for i in items]
            })
        return json.dumps({"status": "ok", "duplicates": result, "total_duplicates": len(result)})

    def get_package_supply(self):
        packages = [item for item in self.vsd_data if item.get('is_package')]
        return json.dumps({
            "status": "ok",
            "count": len(packages),
            "items": [{
                'id': i['id'],
                'tag': i['tag'],
                'description': i['description'],
                'motor_kw': i['motor_kw'],
                'vsd_kw': i['vsd_kw'],
                'area': i['area'],
                'notes': i['notes']
            } for i in packages]
        })

    def toggle_package(self, item_id, is_package):
        for item in self.vsd_data:
            if item['id'] == item_id:
                item['is_package'] = bool(is_package)
                if is_package and 'PACKAGE SUPPLY' not in item.get('notes', ''):
                    item['notes'] = ('PACKAGE SUPPLY? ' + item.get('notes', '')).strip()
                elif not is_package:
                    item['notes'] = item.get('notes', '').replace('PACKAGE SUPPLY?', '').strip()
                return json.dumps({"status": "ok", "item": item})
        return json.dumps({"status": "error", "message": "Item not found"})

    def get_totals(self):
        if not self.vsd_data:
            return json.dumps({"status": "empty"})

        total_motor_kw = sum(item['motor_kw'] for item in self.vsd_data)
        total_vsd_kw = sum(item['vsd_kw'] for item in self.vsd_data)
        total_weight = sum(_safe_float(item.get('abb_weight', 0)) for item in self.vsd_data)
        total_heat = sum(_safe_float(item.get('abb_heat_loss', 0)) for item in self.vsd_data)
        total_cost = sum(item.get('budget_cost', 0) for item in self.vsd_data)
        lv_count = sum(1 for item in self.vsd_data if item['vsd_type'] == 'LV')
        mv_count = sum(1 for item in self.vsd_data if item['vsd_type'] == 'MV')
        package_count = sum(1 for item in self.vsd_data if item.get('is_package'))
        non_package_cost = sum(item.get('budget_cost', 0) for item in self.vsd_data if not item.get('is_package'))

        return json.dumps({
            "status": "ok",
            "count": len(self.vsd_data),
            "lv_count": lv_count,
            "mv_count": mv_count,
            "total_motor_kw": round(total_motor_kw, 1),
            "total_vsd_kw": round(total_vsd_kw, 1),
            "total_weight_kg": round(total_weight, 1),
            "total_heat_loss_w": round(total_heat, 1),
            "total_budget_cost": round(total_cost, 0),
            "package_count": package_count,
            "non_package_cost": round(non_package_cost, 0)
        })

    def update_item(self, item_id, field, value):
        for item in self.vsd_data:
            if item['id'] == item_id:
                if field in ('motor_kw', 'vsd_kw', 'motor_current', 'pf', 'voltage'):
                    try:
                        value = float(value)
                        if field == 'voltage':
                            value = int(value)
                    except (ValueError, TypeError):
                        pass
                item[field] = value
                if field == 'motor_kw':
                    item['vsd_kw'] = get_next_vsd_size(float(value), item['voltage'])
                    abb = _match_abb(item['vsd_kw'], item['voltage'], self.abb_catalogue)
                    if abb:
                        item['model'] = abb.get('part_no', '')
                        item['abb_frame'] = abb.get('frame', '')
                        item['abb_width'] = abb.get('width', '')
                        item['abb_depth'] = abb.get('depth', '')
                        item['abb_height'] = abb.get('height', '')
                        item['abb_weight'] = abb.get('weight', '')
                        item['abb_heat_loss'] = abb.get('heat_loss', '')
                if field == 'voltage':
                    item['vsd_kw'] = get_next_vsd_size(item['motor_kw'], int(value))
                    item['vsd_type'] = "MV" if int(value) > 1000 else "LV"
                    item['enclosure'] = get_default_enclosure(int(value))
                item['budget_cost'] = _estimate_cost(item)
                return json.dumps({"status": "ok", "item": item})
        return json.dumps({"status": "error", "message": "Item not found"})

    def add_item(self):
        new_id = max((item['id'] for item in self.vsd_data), default=0) + 1
        new_item = {
            "id": new_id, "tag": "", "description": "", "area": "", "switchboard": "",
            "voltage": 415, "motor_kw": 0, "motor_current": 0, "pf": 0.85,
            "vsd_kw": 0, "vsd_type": "LV", "enclosure": "IP54",
            "bypass": "No", "filter": "None", "brand": "", "model": "",
            "abb_frame": "", "abb_height": "", "abb_width": "", "abb_depth": "",
            "abb_weight": "", "abb_heat_loss": "",
            "notes": "", "source_sheet": "Manual Entry",
            "cable_length": 0, "ambient_temp": 40, "budget_cost": 0,
            "is_package": False, "selected": False
        }
        self.vsd_data.append(new_item)
        return json.dumps({"status": "ok", "item": new_item})

    def delete_items(self, item_ids):
        ids = json.loads(item_ids) if isinstance(item_ids, str) else item_ids
        self.vsd_data = [item for item in self.vsd_data if item['id'] not in ids]
        return json.dumps({"status": "ok", "remaining": len(self.vsd_data)})

    def bulk_update(self, item_ids, field, value):
        ids = json.loads(item_ids) if isinstance(item_ids, str) else item_ids
        count = 0
        for item in self.vsd_data:
            if item['id'] in ids:
                item[field] = value
                item['budget_cost'] = _estimate_cost(item)
                count += 1
        return json.dumps({"status": "ok", "updated": count})

    def export_csv(self):
        result = self.window.create_file_dialog(
            webview.SAVE_DIALOG,
            save_filename="VSD_MTO_Export.csv",
            file_types=('CSV Files (*.csv)',)
        )
        if not result:
            return json.dumps({"status": "cancelled"})

        filepath = result if isinstance(result, str) else result[0]
        try:
            import csv
            headers = [
                'Item', 'Tag', 'Description', 'Process Area', 'Switchboard',
                'Voltage (V)', 'Motor kW', 'Motor Current (A)', 'Power Factor',
                'VSD kW Rating', 'VSD Type', 'Enclosure', 'Bypass', 'Filter',
                'Brand', 'Model/Part No', 'Frame', 'Height (mm)', 'Width (mm)',
                'Depth (mm)', 'Weight (kg)', 'Heat Loss (W)',
                'Cable Length (m)', 'Budget Cost (AUD)',
                'Package Supply', 'Notes', 'Source Sheet'
            ]
            with open(filepath, 'w', newline='') as f:
                writer = csv.writer(f)
                writer.writerow(headers)
                for i, item in enumerate(self.vsd_data, 1):
                    writer.writerow([
                        i, item['tag'], item['description'], item['area'],
                        item['switchboard'], item['voltage'], item['motor_kw'],
                        item['motor_current'], item['pf'], item['vsd_kw'],
                        item['vsd_type'], item['enclosure'], item['bypass'],
                        item['filter'], item['brand'], item['model'],
                        item.get('abb_frame', ''), item.get('abb_height', ''),
                        item.get('abb_width', ''), item.get('abb_depth', ''),
                        item.get('abb_weight', ''), item.get('abb_heat_loss', ''),
                        item.get('cable_length', 0), item.get('budget_cost', 0),
                        'Yes' if item.get('is_package') else 'No',
                        item['notes'], item.get('source_sheet', '')
                    ])
            return json.dumps({"status": "ok", "filepath": filepath, "count": len(self.vsd_data)})
        except Exception as e:
            return json.dumps({"status": "error", "message": str(e)})

    def export_excel(self):
        result = self.window.create_file_dialog(
            webview.SAVE_DIALOG,
            save_filename="VSD_MTO_Export.xlsx",
            file_types=('Excel Files (*.xlsx)',)
        )
        if not result:
            return json.dumps({"status": "cancelled"})

        filepath = result if isinstance(result, str) else result[0]
        try:
            wb = openpyxl.Workbook()
            header_fill = openpyxl.styles.PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
            header_font = openpyxl.styles.Font(bold=True, color="FFFFFF", size=10)
            alt_fill = openpyxl.styles.PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")
            pkg_fill = openpyxl.styles.PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")
            total_fill = openpyxl.styles.PatternFill(start_color="E8E8E0", end_color="E8E8E0", fill_type="solid")
            total_font = openpyxl.styles.Font(bold=True, size=10)
            money_fmt = '#,##0'
            thin_border = openpyxl.styles.Border(
                left=openpyxl.styles.Side(style='thin'),
                right=openpyxl.styles.Side(style='thin'),
                top=openpyxl.styles.Side(style='thin'),
                bottom=openpyxl.styles.Side(style='thin')
            )

            def write_header(ws, row, headers):
                for col, h in enumerate(headers, 1):
                    cell = ws.cell(row=row, column=col, value=h)
                    cell.font = header_font
                    cell.fill = header_fill
                    cell.border = thin_border
                    cell.alignment = openpyxl.styles.Alignment(horizontal='center', wrap_text=True)

            def auto_width(ws):
                for col in ws.columns:
                    mx = 0
                    try:
                        cl = col[0].column_letter
                    except AttributeError:
                        continue
                    for cell in col:
                        try:
                            if cell.value:
                                mx = max(mx, len(str(cell.value)))
                        except AttributeError:
                            continue
                    ws.column_dimensions[cl].width = min(mx + 3, 40)

            ws = wb.active
            ws.title = "VSD MTO"
            ws.merge_cells('A1:Z1')
            ws['A1'] = 'VSD Material Take Off'
            ws['A1'].font = openpyxl.styles.Font(bold=True, size=14)
            if self.project_info:
                ws.merge_cells('A2:Z2')
                ws['A2'] = f"{self.project_info.get('project_name', '')} | {self.project_info.get('project_no', '')} | {self.project_info.get('doc_no', '')}"
            ws.merge_cells('A3:Z3')
            ws['A3'] = f'Source: {os.path.basename(self.current_file or "")}'

            headers = [
                'Item', 'Tag', 'Description', 'Process Area', 'Switchboard',
                'Voltage (V)', 'Motor kW', 'Motor Current (A)', 'Power Factor',
                'VSD kW Rating', 'VSD Type', 'Enclosure', 'Bypass', 'Filter',
                'Brand', 'Model/Part No', 'Frame', 'Height (mm)', 'Width (mm)',
                'Depth (mm)', 'Weight (kg)', 'Heat Loss (W)',
                'Cable (m)', 'Budget Cost (AUD)', 'Package', 'Notes', 'Source Sheet'
            ]
            write_header(ws, 5, headers)

            for i, item in enumerate(self.vsd_data, 1):
                row = i + 5
                is_pkg = item.get('is_package', False)
                values = [
                    i, item['tag'], item['description'], item['area'],
                    item['switchboard'], item['voltage'], item['motor_kw'],
                    item['motor_current'], item['pf'], item['vsd_kw'],
                    item['vsd_type'], item['enclosure'], item['bypass'],
                    item['filter'], item.get('brand', ''), item.get('model', ''),
                    item.get('abb_frame', ''), item.get('abb_height', ''),
                    item.get('abb_width', ''), item.get('abb_depth', ''),
                    item.get('abb_weight', ''), item.get('abb_heat_loss', ''),
                    item.get('cable_length', 0), item.get('budget_cost', 0),
                    'Yes' if is_pkg else '', item['notes'], item.get('source_sheet', '')
                ]
                for col, val in enumerate(values, 1):
                    cell = ws.cell(row=row, column=col, value=val)
                    cell.border = thin_border
                    if is_pkg:
                        cell.fill = pkg_fill
                    elif i % 2 == 0:
                        cell.fill = alt_fill
                    if col == 24:
                        cell.number_format = money_fmt

            totals_row = len(self.vsd_data) + 6
            total_motor = sum(item['motor_kw'] for item in self.vsd_data)
            total_vsd = sum(item['vsd_kw'] for item in self.vsd_data)
            total_weight = sum(_safe_float(item.get('abb_weight', 0)) for item in self.vsd_data)
            total_heat = sum(_safe_float(item.get('abb_heat_loss', 0)) for item in self.vsd_data)
            total_cost = sum(item.get('budget_cost', 0) for item in self.vsd_data)

            totals_data = {1: 'TOTALS', 7: total_motor, 10: total_vsd,
                           21: total_weight, 22: total_heat, 24: total_cost}
            for col in range(1, len(headers) + 1):
                cell = ws.cell(row=totals_row, column=col)
                cell.fill = total_fill
                cell.font = total_font
                cell.border = thin_border
                if col in totals_data:
                    cell.value = totals_data[col]
                if col == 24:
                    cell.number_format = money_fmt

            auto_width(ws)

            ws_sum = wb.create_sheet("Summary")
            ws_sum['A1'] = 'VSD MTO Summary'
            ws_sum['A1'].font = openpyxl.styles.Font(bold=True, size=14)

            ws_sum['A3'] = 'Overview'
            ws_sum['A3'].font = openpyxl.styles.Font(bold=True, size=11)
            overview = [
                ('Total VSDs', len(self.vsd_data)),
                ('LV Drives (415V)', sum(1 for i in self.vsd_data if i['vsd_type'] == 'LV')),
                ('MV Drives (11kV)', sum(1 for i in self.vsd_data if i['vsd_type'] == 'MV')),
                ('Total Motor kW', round(total_motor, 1)),
                ('Total VSD kW', round(total_vsd, 1)),
                ('Total Weight (kg)', round(total_weight, 1)),
                ('Total Heat Loss (W)', round(total_heat, 1)),
                ('Budget Estimate (AUD)', round(total_cost, 0)),
                ('Package Supply Items', sum(1 for i in self.vsd_data if i.get('is_package'))),
            ]
            for idx, (label, val) in enumerate(overview):
                ws_sum.cell(row=4 + idx, column=1, value=label).border = thin_border
                c = ws_sum.cell(row=4 + idx, column=2, value=val)
                c.border = thin_border
                c.font = openpyxl.styles.Font(bold=True)
                if 'AUD' in label:
                    c.number_format = money_fmt

            r = 4 + len(overview) + 1
            ws_sum.cell(row=r, column=1, value='By Process Area').font = openpyxl.styles.Font(bold=True, size=11)
            r += 1
            write_header(ws_sum, r, ['Area', 'Count', 'Total VSD kW', 'Budget Cost (AUD)'])
            r += 1
            areas = {}
            for item in self.vsd_data:
                a = item['area'] or 'Unassigned'
                if a not in areas:
                    areas[a] = {'count': 0, 'kw': 0, 'cost': 0}
                areas[a]['count'] += 1
                areas[a]['kw'] += item['vsd_kw']
                areas[a]['cost'] += item.get('budget_cost', 0)
            for a, d in sorted(areas.items()):
                ws_sum.cell(row=r, column=1, value=a).border = thin_border
                ws_sum.cell(row=r, column=2, value=d['count']).border = thin_border
                ws_sum.cell(row=r, column=3, value=d['kw']).border = thin_border
                c = ws_sum.cell(row=r, column=4, value=round(d['cost'], 0))
                c.border = thin_border
                c.number_format = money_fmt
                r += 1

            r += 1
            ws_sum.cell(row=r, column=1, value='By VSD Size (for procurement)').font = openpyxl.styles.Font(bold=True, size=11)
            r += 1
            write_header(ws_sum, r, ['VSD kW', 'Voltage', 'Qty', 'ABB Part No', 'Frame', 'Unit Cost (AUD)', 'Total Cost (AUD)'])
            r += 1
            sizes = {}
            for item in self.vsd_data:
                key = (item['vsd_kw'], item['voltage'])
                if key not in sizes:
                    sizes[key] = {'qty': 0, 'part': item.get('model', ''), 'frame': item.get('abb_frame', ''),
                                  'unit_cost': item.get('budget_cost', 0), 'total_cost': 0}
                sizes[key]['qty'] += 1
                sizes[key]['total_cost'] += item.get('budget_cost', 0)
            for (kw, v), d in sorted(sizes.items()):
                ws_sum.cell(row=r, column=1, value=kw).border = thin_border
                ws_sum.cell(row=r, column=2, value=v).border = thin_border
                ws_sum.cell(row=r, column=3, value=d['qty']).border = thin_border
                ws_sum.cell(row=r, column=4, value=d['part']).border = thin_border
                ws_sum.cell(row=r, column=5, value=d['frame']).border = thin_border
                c = ws_sum.cell(row=r, column=6, value=round(d['unit_cost'], 0))
                c.border = thin_border
                c.number_format = money_fmt
                c = ws_sum.cell(row=r, column=7, value=round(d['total_cost'], 0))
                c.border = thin_border
                c.number_format = money_fmt
                r += 1

            r += 1
            yellow_fill = openpyxl.styles.PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
            combined_title = ws_sum.cell(row=r, column=1, value='By VSD Size within Process Area')
            combined_title.font = openpyxl.styles.Font(bold=True, size=11)
            combined_title.fill = yellow_fill
            r += 1
            write_header(ws_sum, r, ['Area', 'VSD kW', 'Voltage', 'Qty', 'ABB Part No', 'Frame', 'Unit Cost (AUD)', 'Total Cost (AUD)'])
            r += 1
            combined = {}
            for item in self.vsd_data:
                a = item['area'] or 'Unassigned'
                key = (item['vsd_kw'], item['voltage'])
                if a not in combined:
                    combined[a] = {}
                if key not in combined[a]:
                    combined[a][key] = {'qty': 0, 'part': item.get('model', ''), 'frame': item.get('abb_frame', ''),
                                        'unit_cost': item.get('budget_cost', 0), 'total_cost': 0}
                combined[a][key]['qty'] += 1
                combined[a][key]['total_cost'] += item.get('budget_cost', 0)
            for area in sorted(combined.keys()):
                area_start = r
                for (kw, v), d in sorted(combined[area].items()):
                    ws_sum.cell(row=r, column=1, value=area).border = thin_border
                    ws_sum.cell(row=r, column=1).fill = yellow_fill
                    ws_sum.cell(row=r, column=2, value=kw).border = thin_border
                    ws_sum.cell(row=r, column=3, value=v).border = thin_border
                    ws_sum.cell(row=r, column=4, value=d['qty']).border = thin_border
                    ws_sum.cell(row=r, column=5, value=d['part']).border = thin_border
                    ws_sum.cell(row=r, column=6, value=d['frame']).border = thin_border
                    c = ws_sum.cell(row=r, column=7, value=round(d['unit_cost'], 0))
                    c.border = thin_border
                    c.number_format = money_fmt
                    c = ws_sum.cell(row=r, column=8, value=round(d['total_cost'], 0))
                    c.border = thin_border
                    c.number_format = money_fmt
                    r += 1
                area_total = sum(d['total_cost'] for d in combined[area].values())
                area_count = sum(d['qty'] for d in combined[area].values())
                for col in range(1, 9):
                    ws_sum.cell(row=r, column=col).fill = total_fill
                    ws_sum.cell(row=r, column=col).border = thin_border
                ws_sum.cell(row=r, column=1, value=f'{area} TOTAL').font = openpyxl.styles.Font(bold=True, size=9)
                ws_sum.cell(row=r, column=4, value=area_count).font = openpyxl.styles.Font(bold=True)
                c = ws_sum.cell(row=r, column=8, value=round(area_total, 0))
                c.font = openpyxl.styles.Font(bold=True)
                c.number_format = money_fmt
                r += 1
            r += 1

            r += 1
            ws_sum.cell(row=r, column=1, value='By Switchboard').font = openpyxl.styles.Font(bold=True, size=11)
            r += 1
            write_header(ws_sum, r, ['Switchboard', 'Count', 'Total VSD kW', 'Budget Cost (AUD)'])
            r += 1
            swbs = {}
            for item in self.vsd_data:
                s = item['switchboard'] or 'Unassigned'
                if s not in swbs:
                    swbs[s] = {'count': 0, 'kw': 0, 'cost': 0}
                swbs[s]['count'] += 1
                swbs[s]['kw'] += item['vsd_kw']
                swbs[s]['cost'] += item.get('budget_cost', 0)
            for s, d in sorted(swbs.items(), key=lambda x: x[1]['kw'], reverse=True):
                ws_sum.cell(row=r, column=1, value=s).border = thin_border
                ws_sum.cell(row=r, column=2, value=d['count']).border = thin_border
                ws_sum.cell(row=r, column=3, value=d['kw']).border = thin_border
                c = ws_sum.cell(row=r, column=4, value=round(d['cost'], 0))
                c.border = thin_border
                c.number_format = money_fmt
                r += 1

            r += 1
            ws_sum.cell(row=r, column=1, value='By Source Sheet').font = openpyxl.styles.Font(bold=True, size=11)
            r += 1
            write_header(ws_sum, r, ['Source Sheet', 'VSD Count'])
            r += 1
            sheets = {}
            for item in self.vsd_data:
                s = item.get('source_sheet', 'Unknown')
                sheets[s] = sheets.get(s, 0) + 1
            for s, c in sorted(sheets.items()):
                ws_sum.cell(row=r, column=1, value=s).border = thin_border
                ws_sum.cell(row=r, column=2, value=c).border = thin_border
                r += 1
            auto_width(ws_sum)

            if self.abb_catalogue:
                ws_abb = wb.create_sheet("ABB VSD Catalogue")
                ws_abb['A1'] = 'ABB ACS880 VSD Catalogue (from Constants sheet)'
                ws_abb['A1'].font = openpyxl.styles.Font(bold=True, size=12)
                write_header(ws_abb, 3, ['Motor kW', 'Part Number', 'IP Rating', 'Frame', 'Height (mm)', 'Width (mm)', 'Depth (mm)', 'Weight (kg)', 'Heat Loss (W)'])
                for i, e in enumerate(self.abb_catalogue, 1):
                    r = i + 3
                    for c, v in enumerate([e['motor_kw'], e['part_no'], e['ip'], e['frame'],
                                           e['height'], e['width'], e['depth'], e['weight'], e['heat_loss']], 1):
                        cell = ws_abb.cell(row=r, column=c, value=v)
                        cell.border = thin_border
                        if i % 2 == 0:
                            cell.fill = alt_fill
                auto_width(ws_abb)

            if self.total_loadings:
                ws_tl = wb.create_sheet("Transformer Loadings")
                ws_tl['A1'] = 'Switchboard / Transformer Loadings (from Total Loadings sheet)'
                ws_tl['A1'].font = openpyxl.styles.Font(bold=True, size=12)
                r = 3
                for section in self.total_loadings:
                    ws_tl.cell(row=r, column=1, value=section['title']).font = openpyxl.styles.Font(bold=True, size=11)
                    r += 1
                    write_header(ws_tl, r, ['Item', 'Switchroom', 'Switchboard', 'Description', 'Bus',
                                            'Conn Current (A)', 'Conn kW', 'Max Current (A)', 'Max kW',
                                            'Max kVA', 'Max kVAr', 'TX Arrangement', 'TX Number',
                                            'TX Rating (kVA)', 'TX Loading (%)'])
                    r += 1
                    for row_data in section['rows']:
                        for c, v in enumerate([
                            row_data['item'], row_data['switchroom'], row_data['switchboard'],
                            row_data['description'], row_data['bus'], row_data['conn_current'],
                            row_data['conn_kw'], row_data['max_current'], row_data['max_kw'],
                            row_data['max_kva'], row_data['max_kvar'], row_data['tx_arrangement'],
                            row_data['tx_number'], row_data['tx_rating_kva'], row_data['tx_loading_pct']
                        ], 1):
                            ws_tl.cell(row=r, column=c, value=v).border = thin_border
                        r += 1
                    r += 1
                auto_width(ws_tl)

            ws_cost = wb.create_sheet("Cost Estimate")
            ws_cost['A1'] = 'VSD Budget Cost Estimate'
            ws_cost['A1'].font = openpyxl.styles.Font(bold=True, size=14)
            ws_cost['A2'] = 'NOTE: Budget rates only - for estimation purposes. Not a quotation.'
            ws_cost['A2'].font = openpyxl.styles.Font(italic=True, color="FF0000")

            ws_cost['A4'] = 'Budget Rates (AUD)'
            ws_cost['A4'].font = openpyxl.styles.Font(bold=True, size=11)
            r = 5
            rate_labels = {
                'lv_vsd': 'LV VSD base rate ($/kW)',
                'mv_vsd': 'MV VSD base rate ($/kW)',
                'bypass_2c': '2-Contactor bypass adder',
                'bypass_3c': '3-Contactor auto bypass adder',
                'bypass_int': 'Integrated bypass adder',
                'filter_lr': 'Line reactor adder',
                'filter_dvdt': 'dV/dt filter adder',
                'filter_sine': 'Sine filter adder',
                'filter_emc': 'EMC filter adder',
                'filter_12p': '12-pulse adder',
                'filter_18p': '18-pulse adder',
                'filter_afe': 'Active Front End adder',
                'enclosure_ip54': 'IP54 enclosure adder',
                'enclosure_ip55': 'IP55 enclosure adder',
                'enclosure_ip65': 'IP65 enclosure adder',
                'enclosure_ip66': 'IP66 enclosure adder',
            }
            for key, label in rate_labels.items():
                ws_cost.cell(row=r, column=1, value=label).border = thin_border
                val = BUDGET_RATES[key]
                if key in ('lv_vsd', 'mv_vsd'):
                    c = ws_cost.cell(row=r, column=2, value=f"${val}/kW")
                else:
                    c = ws_cost.cell(row=r, column=2, value=f"+{int(val*100)}%")
                c.border = thin_border
                r += 1

            r += 1
            ws_cost.cell(row=r, column=1, value='Cost Summary').font = openpyxl.styles.Font(bold=True, size=11)
            r += 1
            summary_items = [
                ('Total VSD Budget', round(total_cost, 0)),
                ('LV Drives', round(sum(i.get('budget_cost', 0) for i in self.vsd_data if i['vsd_type'] == 'LV'), 0)),
                ('MV Drives', round(sum(i.get('budget_cost', 0) for i in self.vsd_data if i['vsd_type'] == 'MV'), 0)),
                ('Package Supply (excl.)', round(sum(i.get('budget_cost', 0) for i in self.vsd_data if i.get('is_package')), 0)),
                ('Net Cost (excl. package)', round(sum(i.get('budget_cost', 0) for i in self.vsd_data if not i.get('is_package')), 0)),
            ]
            for label, val in summary_items:
                ws_cost.cell(row=r, column=1, value=label).border = thin_border
                c = ws_cost.cell(row=r, column=2, value=val)
                c.border = thin_border
                c.number_format = money_fmt
                c.font = openpyxl.styles.Font(bold=True)
                r += 1
            auto_width(ws_cost)

            ws_idx = wb.create_sheet("Source Sheets Index")
            ws_idx['A1'] = f'Source File: {os.path.basename(self.current_file or "")}'
            ws_idx['A1'].font = openpyxl.styles.Font(bold=True, size=12)
            write_header(ws_idx, 3, ['Sheet Name', 'Type', 'Detail', 'VSD Items'])
            for i, s in enumerate(self.sheet_summary, 1):
                r = i + 3
                for c, v in enumerate([s['name'], s['type'], s['detail'], s['vsd_items']], 1):
                    ws_idx.cell(row=r, column=c, value=v).border = thin_border
                    if i % 2 == 0:
                        ws_idx.cell(row=r, column=c).fill = alt_fill
            auto_width(ws_idx)

            wb.save(filepath)
            wb.close()
            return json.dumps({"status": "ok", "filepath": filepath, "count": len(self.vsd_data)})
        except Exception as e:
            import traceback
            return json.dumps({"status": "error", "message": str(e), "trace": traceback.format_exc()})

    def export_pdf_report(self):
        result = self.window.create_file_dialog(
            webview.SAVE_DIALOG,
            save_filename="VSD_MTO_Report.html",
            file_types=('HTML Files (*.html)',)
        )
        if not result:
            return json.dumps({"status": "cancelled"})

        filepath = result if isinstance(result, str) else result[0]
        try:
            total_kw = sum(item['vsd_kw'] for item in self.vsd_data)
            total_cost = sum(item.get('budget_cost', 0) for item in self.vsd_data)
            lv_count = sum(1 for item in self.vsd_data if item['vsd_type'] == 'LV')
            mv_count = sum(1 for item in self.vsd_data if item['vsd_type'] == 'MV')
            total_weight = sum(_safe_float(item.get('abb_weight', 0)) for item in self.vsd_data)
            pkg_count = sum(1 for item in self.vsd_data if item.get('is_package'))

            html = f"""<!DOCTYPE html>
<html><head><meta charset="UTF-8">
<title>VSD MTO Report - {self.project_info.get('project_name', '')}</title>
<style>
body {{ font-family: Arial, sans-serif; font-size: 11px; margin: 20px; }}
h1 {{ color: #0a246a; font-size: 18px; border-bottom: 2px solid #0a246a; padding-bottom: 4px; }}
h2 {{ color: #0a246a; font-size: 14px; margin-top: 20px; }}
table {{ border-collapse: collapse; width: 100%; margin-bottom: 16px; }}
th {{ background: #1F4E79; color: white; padding: 4px 8px; text-align: left; font-size: 10px; }}
td {{ padding: 3px 8px; border-bottom: 1px solid #ddd; font-size: 10px; }}
tr:nth-child(even) {{ background: #f0f0f0; }}
.summary {{ display: flex; gap: 16px; margin: 16px 0; }}
.box {{ background: #f0f0f0; border: 1px solid #ccc; padding: 12px; min-width: 150px; }}
.box h3 {{ font-size: 10px; color: #666; margin: 0 0 4px; text-transform: uppercase; }}
.box .val {{ font-size: 20px; font-weight: bold; color: #0a246a; }}
.box .sub {{ font-size: 9px; color: #888; }}
.note {{ color: red; font-style: italic; font-size: 10px; }}
.pkg {{ background: #fff3cd; }}
@media print {{ body {{ margin: 10mm; }} }}
</style></head><body>
<h1>VSD Material Take Off Report</h1>
<p><b>Project:</b> {self.project_info.get('project_name', 'N/A')} |
<b>No:</b> {self.project_info.get('project_no', 'N/A')} |
<b>Client:</b> {self.project_info.get('client', 'N/A')}</p>
<p><b>Source:</b> {os.path.basename(self.current_file or '')} |
<b>Document:</b> {self.project_info.get('doc_no', 'N/A')}</p>

<div class="summary">
<div class="box"><h3>Total VSDs</h3><div class="val">{len(self.vsd_data)}</div><div class="sub">LV: {lv_count} | MV: {mv_count}</div></div>
<div class="box"><h3>Total Capacity</h3><div class="val">{total_kw/1000:.1f} MW</div></div>
<div class="box"><h3>Total Weight</h3><div class="val">{total_weight:,.0f} kg</div></div>
<div class="box"><h3>Budget Estimate</h3><div class="val">${total_cost:,.0f}</div><div class="sub">Package supply: {pkg_count} items</div></div>
</div>

<p class="note">Budget rates are indicative only — not a formal quotation. Confirm with vendor pricing.</p>

<h2>VSD Schedule</h2>
<table>
<tr><th>#</th><th>Tag</th><th>Description</th><th>Area</th><th>SWB</th><th>V</th><th>Motor kW</th><th>VSD kW</th><th>Type</th><th>IP</th><th>Bypass</th><th>Filter</th><th>Part No.</th><th>Cost</th><th>Notes</th></tr>
"""
            for i, item in enumerate(self.vsd_data, 1):
                cls = ' class="pkg"' if item.get('is_package') else ''
                html += f"""<tr{cls}><td>{i}</td><td>{item['tag']}</td><td>{item['description']}</td>
<td>{item['area']}</td><td>{item['switchboard']}</td><td>{item['voltage']}</td>
<td>{item['motor_kw']}</td><td>{item['vsd_kw']}</td><td>{item['vsd_type']}</td>
<td>{item['enclosure']}</td><td>{item['bypass']}</td><td>{item['filter']}</td>
<td>{item.get('model','')}</td><td>${item.get('budget_cost',0):,.0f}</td>
<td>{item['notes']}</td></tr>\n"""

            html += f"""<tr style="background:#e8e8e0;font-weight:bold">
<td colspan="6">TOTALS</td><td>{sum(i['motor_kw'] for i in self.vsd_data):,.1f}</td>
<td>{total_kw:,.1f}</td><td colspan="5"></td><td>${total_cost:,.0f}</td><td></td></tr>
</table>

<h2>By Process Area</h2>
<table><tr><th>Area</th><th>Count</th><th>VSD kW</th><th>Budget Cost</th></tr>
"""
            areas = {}
            for item in self.vsd_data:
                a = item['area'] or 'Unassigned'
                if a not in areas:
                    areas[a] = {'count': 0, 'kw': 0, 'cost': 0}
                areas[a]['count'] += 1
                areas[a]['kw'] += item['vsd_kw']
                areas[a]['cost'] += item.get('budget_cost', 0)
            for a, d in sorted(areas.items()):
                html += f"<tr><td>{a}</td><td>{d['count']}</td><td>{d['kw']}</td><td>${d['cost']:,.0f}</td></tr>\n"

            html += """</table>
<p style="margin-top:20px;font-size:9px;color:#888">Generated by VSD MTO Builder. Print this page or save as PDF using your browser's print function (Ctrl+P / Cmd+P).</p>
</body></html>"""

            with open(filepath, 'w') as f:
                f.write(html)

            return json.dumps({"status": "ok", "filepath": filepath})

        except Exception as e:
            return json.dumps({"status": "error", "message": str(e)})

    def get_summary(self):
        if not self.vsd_data:
            return json.dumps({"status": "empty"})

        total_kw = sum(item['vsd_kw'] for item in self.vsd_data)
        lv_count = sum(1 for item in self.vsd_data if item['vsd_type'] == 'LV')
        mv_count = sum(1 for item in self.vsd_data if item['vsd_type'] == 'MV')
        lv_kw = sum(item['vsd_kw'] for item in self.vsd_data if item['vsd_type'] == 'LV')
        mv_kw = sum(item['vsd_kw'] for item in self.vsd_data if item['vsd_type'] == 'MV')
        total_cost = sum(item.get('budget_cost', 0) for item in self.vsd_data)
        total_weight = sum(_safe_float(item.get('abb_weight', 0)) for item in self.vsd_data)
        total_heat = sum(_safe_float(item.get('abb_heat_loss', 0)) for item in self.vsd_data)
        package_count = sum(1 for item in self.vsd_data if item.get('is_package'))

        sizes = {}
        for item in self.vsd_data:
            key = f"{item['vsd_kw']}kW {item['voltage']}V"
            if key not in sizes:
                sizes[key] = {'qty': 0, 'part': item.get('model', ''), 'frame': item.get('abb_frame', '')}
            sizes[key]['qty'] += 1

        areas = {}
        for item in self.vsd_data:
            area = item['area'] or 'Unassigned'
            if area not in areas:
                areas[area] = {'count': 0, 'kw': 0}
            areas[area]['count'] += 1
            areas[area]['kw'] += item['vsd_kw']

        swbs = {}
        for item in self.vsd_data:
            swb = item['switchboard'] or 'Unassigned'
            if swb not in swbs:
                swbs[swb] = {'count': 0, 'kw': 0}
            swbs[swb]['count'] += 1
            swbs[swb]['kw'] += item['vsd_kw']

        source_sheets = {}
        for item in self.vsd_data:
            s = item.get('source_sheet', 'Unknown')
            source_sheets[s] = source_sheets.get(s, 0) + 1

        duplicates = _find_duplicates(self.vsd_data)

        return json.dumps({
            "status": "ok",
            "total": len(self.vsd_data),
            "lv_count": lv_count,
            "mv_count": mv_count,
            "total_kw": total_kw,
            "lv_kw": lv_kw,
            "mv_kw": mv_kw,
            "total_cost": total_cost,
            "total_weight": total_weight,
            "total_heat": total_heat,
            "package_count": package_count,
            "by_size": dict(sorted(sizes.items())),
            "by_area": dict(sorted(areas.items(), key=lambda x: x[1]['kw'], reverse=True)),
            "by_switchboard": dict(sorted(swbs.items(), key=lambda x: x[1]['kw'], reverse=True)),
            "by_source_sheet": source_sheets,
            "project_info": self.project_info,
            "sheet_summary": self.sheet_summary,
            "module_sizes": self.module_sizes,
            "total_loadings": self.total_loadings,
            "abb_catalogue_count": len(self.abb_catalogue),
            "duplicates": duplicates
        })

    def get_abb_catalogue(self):
        return json.dumps(self.abb_catalogue)

    def get_total_loadings(self):
        return json.dumps(self.total_loadings)

    def get_vsd_sizes(self):
        return json.dumps({"lv": LV_VSD_SIZES, "mv": MV_VSD_SIZES})


def get_html_path():
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), 'VSD-MTO-Builder.html')


if __name__ == '__main__':
    api = Api()

    initial_file = None
    if len(sys.argv) > 1:
        initial_file = sys.argv[1]

    window = webview.create_window(
        'VSD MTO',
        get_html_path(),
        js_api=api,
        width=1500,
        height=900,
        min_size=(1000, 600)
    )
    api.window = window

    if initial_file and os.path.exists(initial_file):
        def on_loaded():
            result = api.import_specific_file(initial_file)
            window.evaluate_js(f'handleImportResult({result})')
        window.events.loaded += on_loaded

    webview.start(debug=False)
