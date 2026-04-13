#!/usr/bin/env python3
from __future__ import annotations

import base64
import hashlib
import hmac
import json
import os
import shutil
from copy import copy
from datetime import date, datetime, timedelta
from functools import partial
from threading import Lock
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.platypus import KeepInFrame, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

ROOT = Path(__file__).resolve().parent
DATA_DIR = Path(os.getenv('HXE_DATA_DIR', str(ROOT / 'data'))).expanduser().resolve()
STATE_FILE = DATA_DIR / 'state.json'
BACKUP_DIR = DATA_DIR / 'backups'
MAX_BACKUPS = 20
WEEKDAY_ABBR = ['LUN', 'MAR', 'MIÉ', 'JUE', 'VIE', 'SÁB', 'DOM']
MONTH_SHORT = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic']
MONTH_LONG = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre']
LIMITS = {'DIURNA': 44, 'NOCTURNA': 36, 'MIXTA': 42}
XLSX_TEMPLATE = ROOT / 'excel_template.xlsx'
STATE_LOCK = Lock()
AUTH_PASSWORD = os.getenv('HXE_ADMIN_PASSWORD', '').strip()
AUTH_SECRET = os.getenv('HXE_AUTH_SECRET', '').strip() or AUTH_PASSWORD or 'horas-extras-dev-secret'
AUTH_TOKEN_TTL = int(os.getenv('HXE_AUTH_TOKEN_TTL', '86400') or '86400')
ALLOWED_ORIGIN = os.getenv('HXE_ALLOWED_ORIGIN', '*').strip() or '*'

DATA_DIR.mkdir(parents=True, exist_ok=True)
STATE_FILE.parent.mkdir(parents=True, exist_ok=True)
BACKUP_DIR.mkdir(parents=True, exist_ok=True)


def safe_text(v: Any) -> str:
    return ' '.join(str(v or '').replace('\r', '').split())


def norm(v: Any) -> str:
    return safe_text(v).lower()


def as_number(v: Any) -> float:
    s = safe_text(v).replace(',', '.')
    if not s or s in {'-', '—'}:
        return 0.0
    try:
        return float(s)
    except Exception:
        return 0.0


def round1(v: float) -> float:
    return round(float(v or 0), 1)


def fmt(v: Any) -> str:
    n = round1(as_number(v))
    if float(n).is_integer():
        return str(int(n))
    return ('%.1f' % n).rstrip('0').rstrip('.')


def parse_date(v: Any) -> date | None:
    s = safe_text(v)
    if not s:
        return None
    s = s.replace('.', '')
    try:
        if len(s) >= 10 and s[4] == '-' and s[7] == '-':
            y, m, d = map(int, s[:10].split('-'))
            return date(y, m, d)
    except Exception:
        pass
    if '/' in s:
        parts = s.split('/')
        if len(parts) == 3 and all(p.isdigit() for p in parts):
            a, b, y = map(int, parts)
            if y < 100:
                y += 2000
            # Default to day/month/year, but still resolve unambiguous cases.
            use_day_first = a > 12 or (a <= 12 and b <= 12)
            month = b if use_day_first else a
            day = a if use_day_first else b
            try:
                return date(y, month, day)
            except Exception:
                return None
    return None


def iso(d: date) -> str:
    return d.isoformat()


def short_date(d: date) -> str:
    return f'{d.day}-{MONTH_SHORT[d.month - 1]}'


def weekday_index(d: date) -> int:
    return (d.weekday() + 1) % 7


def weekday_abbr(d: date) -> str:
    return WEEKDAY_ABBR[weekday_index(d)]


def _auth_key() -> bytes:
    return AUTH_SECRET.encode('utf-8')


def _b64url_encode(raw: bytes) -> str:
    return base64.urlsafe_b64encode(raw).decode('ascii').rstrip('=')


def _b64url_decode(data: str) -> bytes:
    padded = data + '=' * (-len(data) % 4)
    return base64.urlsafe_b64decode(padded.encode('ascii'))


def issue_auth_token(user: str) -> str:
    now = int(datetime.now().timestamp())
    payload = {'user': safe_text(user) or 'admin', 'iat': now, 'exp': now + max(300, AUTH_TOKEN_TTL)}
    raw = json.dumps(payload, ensure_ascii=False, separators=(',', ':')).encode('utf-8')
    sig = hmac.new(_auth_key(), raw, hashlib.sha256).hexdigest()
    return f'{_b64url_encode(raw)}.{sig}'


def verify_auth_token(token: str | None) -> dict[str, Any] | None:
    token = safe_text(token)
    if not token or '.' not in token:
        return None
    try:
        payload_b64, sig = token.rsplit('.', 1)
        raw = _b64url_decode(payload_b64)
        expected = hmac.new(_auth_key(), raw, hashlib.sha256).hexdigest()
        if not hmac.compare_digest(expected, sig):
            return None
        payload = json.loads(raw.decode('utf-8'))
        exp = int(payload.get('exp') or 0)
        if exp and int(datetime.now().timestamp()) > exp:
            return None
        return payload if isinstance(payload, dict) else None
    except Exception:
        return None


def request_token(handler) -> dict[str, Any] | None:
    headers = getattr(handler, 'headers', {})
    token = safe_text(headers.get('X-HXE-Token') or headers.get('Authorization') or '')
    if token.lower().startswith('bearer '):
        token = token[7:].strip()
    return verify_auth_token(token)


def auth_required() -> bool:
    return bool(AUTH_PASSWORD)


def is_authorized(handler) -> bool:
    if not auth_required():
        return True
    return request_token(handler) is not None


def days_in_month(year: int, month: int) -> int:
    if month == 12:
        return 31
    return (date(year, month + 1, 1) - timedelta(days=1)).day


def period_dates(year: int, month: int, half: str) -> list[date]:
    start_day = 1 if half == 'first' else 16
    end_day = 15 if half == 'first' else days_in_month(year, month)
    return [date(year, month, day) for day in range(start_day, end_day + 1)]




def period_label(year: int, month: int, half: str) -> str:
    start_day = 1 if half == 'first' else 16
    end_day = 15 if half == 'first' else days_in_month(year, month)
    return f"{start_day:02d}-{end_day:02d} de {MONTH_LONG[month - 1]}_{str(year)[-2:]}"


def previous_period(year: int, month: int, half: str) -> tuple[int, int, str]:
    if half == 'first':
        if month == 1:
            return year - 1, 12, 'second'
        return year, month - 1, 'second'
    return year, month, 'first'


def period_key(year: int, month: int, half: str) -> str:
    return f'{int(year):04d}-{int(month):02d}-{half}'


def safe_sheet_name(name: str, fallback: str = 'Hoja') -> str:
    raw = safe_text(name) or fallback
    for ch in [':', '\\', '/', '?', '*', '[', ']']:
        raw = raw.replace(ch, ' ')
    raw = ' '.join(raw.split()).strip()
    if not raw:
        raw = fallback
    return raw[:31]


def week_sheet_title(wk: dict[str, Any]) -> str:
    dates = [parse_date(d) for d in (wk.get('dates') or []) if parse_date(d)]
    if dates:
        start = dates[0]
        end = dates[-1]
        base = f"{start.day:02d}-{end.day:02d} {MONTH_SHORT[start.month - 1]} {start.year}"
    else:
        base = wk.get('label') or wk.get('key') or 'Semana'
    return safe_sheet_name(base, 'Semana')


def clear_values(ws, min_row: int, max_row: int, min_col: int, max_col: int) -> None:
    for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        for cell in row:
            if isinstance(cell, MergedCell):
                continue
            cell.value = None



def set_font(cell, *, color: str = '000000', bold: bool | None = None, size: float | None = None, name: str | None = None) -> None:
    font = copy(cell.font)
    if color is not None:
        font.color = color
    if bold is not None:
        font.bold = bold
    if size is not None:
        font.sz = size
    if name is not None:
        font.name = name
    cell.font = font


def style_official_template(ws, start_row: int, end_row: int, day_start_col: int, day_end_col: int, extra_start_col: int, extra_end_col: int, summary_rows: tuple[int, ...] = ()) -> None:
    # Keep the official register visually neutral: black data text, bold overtime columns.
    for row in range(3, 5):
        for col in range(1, extra_end_col + 1):
            set_font(ws.cell(row, col), color='000000', bold=True)

    for col in range(extra_start_col, extra_end_col + 1):
        set_font(ws.cell(7, col), color='000000', bold=True)

    for row in range(start_row, end_row + 1):
        for col in range(1, 6):
            set_font(ws.cell(row, col), color='000000', bold=False)
        for col in range(day_start_col, day_end_col + 1):
            set_font(ws.cell(row, col), color='000000', bold=False)
        for col in range(extra_start_col, extra_end_col + 1):
            set_font(ws.cell(row, col), color='000000', bold=True)

    for row in summary_rows:
        for col in range(1, extra_end_col + 1):
            set_font(ws.cell(row, col), color='000000', bold=(col >= extra_start_col))



def populate_template_xlsx(ws, state: dict[str, Any], official: dict[str, Any], prev_official: dict[str, Any]) -> None:
    year = int(state['selectedYear'])
    month = int(state['selectedMonth'])
    half = state['selectedHalf']
    period = official['period']
    prev_rows = prev_official['rows'] if prev_official else []

    # Clear only the editable data cells. Keep the template formatting, merges and formulas.
    clear_values(ws, 8, 74, 1, 23)

    # Clear sample values in the lower summary section that are not provided by the app.
    for ref in ['U79', 'U84', 'Z78', 'AB78', 'AD78', 'AF78', 'AB79', 'AF79']:
        cell = ws[ref]
        if isinstance(cell, MergedCell):
            continue
        cell.value = None

    # Restore the exact labels and titles.
    ws['A1'] = state.get('companyName') or 'PLANTA DE ARROZ'
    ws['A3'] = '# EMPLEADO'
    ws['B3'] = 'NOMBRE'
    ws['C3'] = 'PUESTO DE TRABAJO'
    ws['D3'] = 'PATRONO'
    ws['E3'] = 'PROCESO'
    ws['U3'] = 'HORAS EXTRAS'
    for idx, d in enumerate(period, start=6):
        ws.cell(3, idx).value = weekday_abbr(d)
        ws.cell(4, idx).value = d.day

    # Percentage row under hours extras.
    ws['U7'] = 0.25
    ws['V7'] = 0.75
    ws['W7'] = 1

    # Data rows (8:74 in the template).
    start_row = 8
    end_row = 74
    max_rows = end_row - start_row + 1
    rows = official['rows'][:max_rows]
    for i, row in enumerate(rows, start=start_row):
        emp = row['employee']
        ws.cell(i, 1).value = safe_text(emp.get('code'))
        ws.cell(i, 2).value = safe_text(emp.get('name'))
        ws.cell(i, 3).value = safe_text(emp.get('job'))
        ws.cell(i, 4).value = safe_text(emp.get('patron'))
        ws.cell(i, 5).value = safe_text(emp.get('process'))
        for j, day in enumerate(row['days'], start=6):
            num = as_number(day.get('value'))
            ws.cell(i, j).value = num if num > 0 else None
        ws.cell(i, 21).value = round1(as_number(row.get('extra25')))
        ws.cell(i, 22).value = round1(as_number(row.get('extra75')))
        ws.cell(i, 23).value = round1(as_number(row.get('extra100')))

    # Keep the remaining unused rows clean.
    for i in range(start_row + len(rows), end_row + 1):
        for c in range(1, 24):
            ws.cell(i, c).value = None

    # Summary hours extras.
    set_print_layout(ws, title_rows='1:7', print_area='A1:W79')
    current_25 = round1(sum(as_number(r.get('extra25')) for r in official['rows']))
    current_75 = round1(sum(as_number(r.get('extra75')) for r in official['rows']))
    current_100 = round1(sum(as_number(r.get('extra100')) for r in official['rows']))
    prev_25 = round1(sum(as_number(r.get('extra25')) for r in prev_rows))
    prev_75 = round1(sum(as_number(r.get('extra75')) for r in prev_rows))
    prev_100 = round1(sum(as_number(r.get('extra100')) for r in prev_rows))

    ws['O75'] = 'H.E Quincena Actual'
    ws['U75'] = '=SUM(U8:U74)'
    ws['V75'] = '=SUM(V8:V74)'
    ws['W75'] = '=SUM(W8:W74)'

    ws['O76'] = 'H.E Quincena Anterior'
    ws['U76'] = prev_25
    ws['V76'] = prev_75
    ws['W76'] = prev_100

    # Keep the production section visible but error-free when those inputs are empty.
    ws['O78'] = 'KG Quincena Actual'
    ws['O79'] = 'KG Quincena Anterior'
    ws['U78'] = '=IF(COUNTA(Z78,AD78)=0,"",SUM(Z78,AD78))'
    ws['Z79'] = '=IF(COUNTA(AB78,AB79)=0,"",N(AB78)*N(AB79))'
    ws['AD79'] = '=IF(COUNTA(AF78,AF79)=0,"",N(AF78)*N(AF79))'
    ws['AA80'] = '=IFERROR(Z78/Z79,"")'
    ws['AE80'] = '=IFERROR(AD78/AD79,"")'
    ws['P83'] = ' Quincena Actual'
    ws['U83'] = '=IF(OR(SUM(U75:W75)=0,U78=""),"",U78/SUM(U75:W75))'
    ws['P84'] = 'Quincena Anterior'
    ws['Y76'] = 'TOTAL DE KILOGRAMOS PROCESADOS QUINCENAL'
    ws['Y77'] = 'Molino 1 kg'
    ws['AB77'] = 'Horas'
    ws['AC77'] = 'Molino 2 kg'
    ws['AF77'] = 'Horas'
    ws['Y78'] = 'Real'
    ws['AC78'] = 'Real'
    ws['Y79'] = 'Ideal'
    ws['AC79'] = 'Ideal'
    ws['Y80'] = '% de Cumplimiento'
    ws['AC80'] = '% de Cumplimiento'
    ws['Y83'] = 'KG/H'
    ws['Y84'] = 'KG/H'

    # Preserve the period/year marker.
    ws['L80'] = str(year)[-2:]

    # Normalize the typography in the visible register.
    style_official_template(ws, start_row, end_row, 6, 20, 21, 23, summary_rows=(75, 76))

    # Remove the invalid validation from the source template.
    try:
        ws.data_validations.dataValidation = []
    except Exception:
        pass

    ws.sheet_view.showGridLines = False
    ws.title = period_label(year, month, half)
    wb = ws.parent
    try:
        wb.calculation.calcMode = 'auto'
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
    except Exception:
        pass

def limit_for_jornada(jornada: str) -> int:
    j = norm(jornada)
    if 'noct' in j:
        return LIMITS['NOCTURNA']
    if 'mix' in j:
        return LIMITS['MIXTA']
    return LIMITS['DIURNA']


def jornada_short(jornada: str) -> str:
    j = norm(jornada)
    if 'noct' in j:
        return 'NOCTURNA'
    if 'mix' in j:
        return 'MIXTA'
    return 'DIURNA'


def journey_class(jornada: str) -> str:
    j = jornada_short(jornada)
    if j == 'NOCTURNA':
        return 'night'
    if j == 'MIXTA':
        return 'mixed'
    return 'day'


def load_state() -> dict[str, Any]:
    if not STATE_FILE.exists():
        return default_state()
    try:
        return json.loads(STATE_FILE.read_text(encoding='utf-8'))
    except Exception:
        return default_state()


def write_state(payload: dict[str, Any]) -> None:
    with STATE_LOCK:
        STATE_FILE.parent.mkdir(parents=True, exist_ok=True)
        payload = payload or default_state()
        payload = normalize_state(payload)
        payload['updated'] = datetime.now().isoformat(timespec='seconds')
        backup_state(payload)
        tmp = STATE_FILE.with_suffix('.json.tmp')
        tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding='utf-8')
        tmp.replace(STATE_FILE)


def default_state() -> dict[str, Any]:
    return {
        'version': 1,
        'updated': '',
        'employees': [],
        'weekRecords': [],
        'selectedYear': datetime.now().year,
        'selectedMonth': datetime.now().month,
        'selectedHalf': 'first' if datetime.now().day <= 15 else 'second',
        'companyName': 'PLANTA DE ARROZ',
        'companyLogo': '',
        'search': '',
        'processFilter': '',
        'showOfficialExtras': False,
        'lockedPeriods': [],
        'history': [],
        'appearance': {
            'extra25': '#eef1f4',
            'extra75': '#92D050',
            'extra100': '#f9e1b5',
            'sunday': '#ffe2b5',
            'diurna': '#ecf4ff',
            'nocturna': '#f0ecff',
            'mixta': '#eef8e9',
        },
    }


def normalize_employee(emp: dict[str, Any]) -> dict[str, Any]:
    active_value = emp.get('active', emp.get('ACTIVO', emp.get('activo')))
    return {
        'uid': safe_text(emp.get('uid') or emp.get('id') or ''),
        'code': safe_text(emp.get('code') or emp.get('CODIGO') or emp.get('codigo') or emp.get('# EMPLEADO') or emp.get('# Empleado')),
        'name': safe_text(emp.get('name') or emp.get('NOMBRE') or emp.get('nombre')),
        'job': safe_text(emp.get('job') or emp.get('PUESTO DE TRABAJO') or emp.get('puesto')),
        'patron': safe_text(emp.get('patron') or emp.get('PATRONO') or emp.get('patrono')),
        'process': safe_text(emp.get('process') or emp.get('PROCESO') or emp.get('proceso')),
        'salaryBase': as_number(emp.get('salaryBase') or emp.get('salario_base')),
        'active': True if active_value is None else not (
            active_value is False
            or str(active_value).lower() in {'false', '0'}
            or safe_text(active_value).lower() in {'inactivo', 'no', 'off'}
        ),
    }


def normalize_week_record(rec: dict[str, Any]) -> dict[str, Any]:
    dates = []
    for d in rec.get('dates') or []:
        dd = parse_date(d)
        if dd:
            dates.append(dd)
    dates = sorted(set(dates))

    rows = []
    for row in rec.get('rows') or []:
        hours = [as_number(v) for v in (row.get('hours') or [])]
        total = as_number(row.get('total')) or round1(sum(hours))
        normal = as_number(row.get('normal')) or limit_for_jornada(row.get('jornada', ''))
        extra25 = as_number(row.get('extra25'))
        extra75 = as_number(row.get('extra75'))
        extra100 = as_number(row.get('extra100'))
        diff = as_number(row.get('difference'))
        rows.append({
            'code': safe_text(row.get('code')),
            'name': safe_text(row.get('name')),
            'job': safe_text(row.get('job')),
            'patron': safe_text(row.get('patron')),
            'jornada': jornada_short(row.get('jornada')),
            'hours': hours,
            'total': total,
            'normal': normal,
            'extra25': extra25,
            'extra75': extra75,
            'extra100': extra100,
            'difference': diff if diff else round1(total - normal),
            'note': safe_text(row.get('note')),
            'rawJornada': safe_text(row.get('rawJornada') or row.get('jornada')),
        })
    return {
        'key': safe_text(rec.get('key') or ''),
        'weekNumber': rec.get('weekNumber'),
        'label': safe_text(rec.get('label') or ''),
        'start': safe_text(rec.get('start') or ''),
        'end': safe_text(rec.get('end') or ''),
        'dates': [iso(d) for d in dates],
        'rows': rows,
        'importedAt': safe_text(rec.get('importedAt') or ''),
        'sourceTitle': safe_text(rec.get('sourceTitle') or rec.get('title') or ''),
    }


def normalize_state(state: dict[str, Any]) -> dict[str, Any]:
    s = default_state()
    s.update({k: v for k, v in state.items() if k in s or k in {'version', 'updated', 'employees', 'weekRecords', 'selectedYear', 'selectedMonth', 'selectedHalf', 'companyName', 'companyLogo', 'search', 'processFilter', 'showOfficialExtras', 'lockedPeriods', 'history', 'appearance'}})
    s['employees'] = [normalize_employee(e) for e in (state.get('employees') or [])]
    weeks = state.get('weekRecords') or []
    if isinstance(weeks, dict):
        weeks = list(weeks.values())
    s['weekRecords'] = [normalize_week_record(w) for w in weeks if isinstance(w, dict)]
    s['selectedYear'] = int(state.get('selectedYear') or s['selectedYear'])
    s['selectedMonth'] = int(state.get('selectedMonth') or s['selectedMonth'])
    s['selectedHalf'] = state.get('selectedHalf') or s['selectedHalf']
    s['companyName'] = safe_text(state.get('companyName') or s['companyName'])
    s['companyLogo'] = safe_text(state.get('companyLogo') or '')
    s['search'] = safe_text(state.get('search') or '')
    s['showOfficialExtras'] = bool(state.get('showOfficialExtras', False))
    locked = state.get('lockedPeriods') or []
    if isinstance(locked, dict):
        locked = list(locked.values())
    s['lockedPeriods'] = [safe_text(x) for x in locked if safe_text(x)]
    history = state.get('history') or []
    if isinstance(history, dict):
        history = list(history.values())
    s['history'] = [
        {'at': safe_text(item.get('at')), 'action': safe_text(item.get('action')), 'detail': safe_text(item.get('detail'))}
        for item in history if isinstance(item, dict)
    ][-80:]
    s['appearance'] = {**s['appearance'], **(state.get('appearance') or {})}
    return s




def backup_state(payload: dict[str, Any]) -> None:
    try:
        BACKUP_DIR.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        backup_file = BACKUP_DIR / f'state_{stamp}.json'
        backup_file.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding='utf-8')
        backups = sorted(BACKUP_DIR.glob('state_*.json'), key=lambda p: p.stat().st_mtime, reverse=True)
        for old in backups[MAX_BACKUPS:]:
            try:
                old.unlink(missing_ok=True)
            except Exception:
                pass
    except Exception:
        pass


def set_print_layout(ws, *, title_rows: str = '1:4', print_area: str | None = None) -> None:
    try:
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    except Exception:
        pass
    try:
        ws.page_setup.orientation = 'landscape'
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1
    except Exception:
        pass
    try:
        ws.print_options.horizontalCentered = True
        ws.print_options.verticalCentered = False
        ws.sheet_view.showGridLines = False
        ws.page_margins.left = 0.2
        ws.page_margins.right = 0.2
        ws.page_margins.top = 0.35
        ws.page_margins.bottom = 0.35
        if title_rows:
            ws.print_title_rows = title_rows
        if print_area:
            ws.print_area = print_area
    except Exception:
        pass

def employee_match(emp: dict[str, Any], row: dict[str, Any]) -> bool:
    code_a = safe_text(emp.get('code')).replace(' ', '')
    code_b = safe_text(row.get('code')).replace(' ', '')
    if code_a and code_b and code_a == code_b:
        return True
    if norm(emp.get('name')) and norm(row.get('name')) and norm(emp.get('name')) == norm(row.get('name')):
        return True
    return False


def build_official(state: dict[str, Any]) -> dict[str, Any]:
    s = normalize_state(state)
    employees = s['employees']
    period = period_dates(int(s['selectedYear']), int(s['selectedMonth']), s['selectedHalf'])
    period_keys = [iso(d) for d in period]
    weeks = [w for w in s['weekRecords'] if w.get('rows')]
    rows = []
    for idx, emp in enumerate(employees, start=1):
        item = {
            'employee': emp,
            'order': idx,
            'days': [{'date': iso(d), 'value': '', 'jornada': '', 'weekLabel': '', 'fillClass': ''} for d in period],
            'totalHours': 0.0,
            'normalHours': 0.0,
            'extra25': 0.0,
            'extra75': 0.0,
            'extra100': 0.0,
            'difference': 0.0,
            'notes': [],
            'jornadaSet': set(),
        }
        for wk in weeks:
            wk_dates = wk.get('dates') or []
            for row in wk.get('rows') or []:
                if not employee_match(emp, row):
                    continue
                item['jornadaSet'].add(row.get('jornada') or '')
                item['totalHours'] += as_number(row.get('total'))
                item['normalHours'] += as_number(row.get('normal'))
                item['extra25'] += as_number(row.get('extra25'))
                item['extra75'] += as_number(row.get('extra75'))
                item['extra100'] += as_number(row.get('extra100'))
                item['difference'] += as_number(row.get('difference'))
                if row.get('note'):
                    item['notes'].append(row.get('note'))
                for d_idx, date_str in enumerate(wk_dates):
                    if date_str not in period_keys:
                        continue
                    p_idx = period_keys.index(date_str)
                    try:
                        val = as_number((row.get('hours') or [])[d_idx])
                    except Exception:
                        val = 0.0
                    if val <= 0:
                        continue
                    dt = parse_date(date_str)
                    item['days'][p_idx] = {
                        'date': date_str,
                        'value': fmt(val),
                        'jornada': row.get('jornada') or '',
                        'weekLabel': wk.get('label') or wk.get('key') or '',
                        'fillClass': 'fill-sunday' if dt and dt.weekday() == 6 else journey_class(row.get('jornada') or ''),
                    }
        jornada_set = [j for j in item['jornadaSet'] if j]
        item['jornadaLabel'] = ' / '.join(dict.fromkeys(jornada_set))
        item['note'] = ' | '.join(dict.fromkeys([n for n in item['notes'] if n]))
        rows.append(item)
    return {'period': period, 'periodKeys': period_keys, 'rows': rows, 'state': s}


def export_week_sheet(ws, wk: dict[str, Any], period: list[date] | None = None):
    # title
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6 + len(wk.get('dates') or []) + 7)
    ws.cell(1, 1).value = 'PLANTA DE ARROZ'
    ws.cell(1, 1).font = Font(bold=True, size=16)
    ws.cell(1, 1).alignment = Alignment(horizontal='center')
    ws.cell(2, 1).value = wk.get('label') or 'Semana'
    ws.cell(2, 1).font = Font(bold=True)

    dates = [parse_date(d) for d in (wk.get('dates') or []) if parse_date(d)]
    start_col = 7
    headers = ['Nº', 'CÓDIGO', 'NOMBRE', 'PUESTO DE TRABAJO', 'PATRONO', 'JORNADA'] + [short_date(d) for d in dates] + ['TOTAL HORAS', 'HORA TURNO NORMAL', '25%', '75%', '100%', 'DIFERENCIA', 'OBSERVACIONES']
    for c, h in enumerate(headers, start=1):
        ws.cell(3, c).value = h
        ws.cell(3, c).font = Font(bold=True)
        ws.cell(3, c).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(4, c).value = ''
    for i, d in enumerate(dates, start=start_col):
        ws.cell(4, i).value = weekday_abbr(d)
        ws.cell(4, i).alignment = Alignment(horizontal='center')
    rownum = 5
    for idx, r in enumerate(wk.get('rows') or [], start=1):
        vals = [
            idx, r.get('code', ''), r.get('name', ''), r.get('job', ''),
            r.get('patron', ''), r.get('jornada', ''),
        ] + [fmt(v) if as_number(v) > 0 else '' for v in (r.get('hours') or [])] + [
            fmt(r.get('total')), fmt(r.get('normal')), fmt(r.get('extra25')), fmt(r.get('extra75')), fmt(r.get('extra100')), fmt(r.get('difference')), r.get('note', '')
        ]
        for c, v in enumerate(vals, start=1):
            ws.cell(rownum, c).value = v
        rownum += 1

    widths = [6, 12, 34, 30, 20, 12] + [8] * len(dates) + [12, 14, 8, 8, 8, 10, 40]
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    thin = Side(style='thin', color='D9E2EC')
    for row in ws.iter_rows(min_row=3, max_row=rownum - 1, min_col=1, max_col=len(widths)):
        for cell in row:
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            cell.alignment = Alignment(vertical='center')



def export_final_sheet(ws, official: dict[str, Any], company: str):
    period = official['period']
    rows = official['rows']
    show_extras = bool(official.get('state', {}).get('showOfficialExtras', False))
    extra_cols = 3 + (3 if show_extras else 0)
    total_cols = 5 + len(period) + extra_cols
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    ws.cell(1, 1).value = company or 'PLANTA DE ARROZ'
    ws.cell(1, 1).font = Font(bold=True, size=16, color='FFFFFF')
    ws.cell(1, 1).alignment = Alignment(horizontal='center')
    ws.cell(1, 1).fill = PatternFill('solid', fgColor='F35A2B')

    headers1 = ['EMPLEADO', 'NOMBRE', 'PUESTO DE TRABAJO', 'PATRONO', 'PROCESO'] + [weekday_abbr(d) for d in period] + ['HORAS EXTRAS']
    headers2 = ['', '', '', '', ''] + [short_date(d) for d in period] + ['25%', '75%', '100%']
    if show_extras:
        headers1 += ['TOTAL HORAS', 'DIFERENCIA', 'OBSERVACIONES']
        headers2 += ['', '', '']

    for c, h in enumerate(headers1, start=1):
        cell = ws.cell(3, c)
        cell.value = h
        cell.font = Font(bold=True, color='000000')
        cell.alignment = Alignment(horizontal='center', vertical='center')
        if c <= 5:
            cell.fill = PatternFill('solid', fgColor='D9DDE3')
        elif 6 <= c <= 5 + len(period):
            cell.fill = PatternFill('solid', fgColor='F3F7FB')
        elif c == 6 + len(period):
            cell.fill = PatternFill('solid', fgColor='FBFECC')

    if len(period) > 0:
        ws.merge_cells(start_row=3, start_column=6 + len(period), end_row=3, end_column=8 + len(period))

    for c, h in enumerate(headers2, start=1):
        cell = ws.cell(4, c)
        cell.value = h
        cell.font = Font(bold=True, color='000000')
        cell.alignment = Alignment(horizontal='center', vertical='center')
        if 6 <= c <= 5 + len(period):
            cell.fill = PatternFill('solid', fgColor='F3F7FB')
        elif c == 6 + len(period):
            cell.fill = PatternFill('solid', fgColor='FBFECC')
        elif c == 7 + len(period):
            cell.fill = PatternFill('solid', fgColor='92D050')
        elif c == 8 + len(period):
            cell.fill = PatternFill('solid', fgColor='F37B2B')

    rownum = 5
    thin = Side(style='thin', color='D9E2EC')
    for row in rows:
        vals = [row['employee']['code'], row['employee']['name'], row['employee']['job'], row['employee']['patron'], row['employee']['process']]
        vals += [day['value'] for day in row['days']]
        vals += [fmt(row['extra25']), fmt(row['extra75']), fmt(row['extra100'])]
        if show_extras:
            vals += [fmt(row['totalHours']), fmt(row['difference']), row['note'] or row['jornadaLabel']]
        for c, v in enumerate(vals, start=1):
            cell = ws.cell(rownum, c)
            cell.value = v
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            cell.alignment = Alignment(horizontal='center' if c > 5 else 'left', vertical='center')
            if c <= 5:
                set_font(cell, color='000000', bold=False)
            elif c <= 5 + len(period):
                set_font(cell, color='000000', bold=False)
                day_idx = c - 6
                if 0 <= day_idx < len(row['days']) and row['days'][day_idx].get('fillClass') == 'fill-sunday':
                    cell.fill = PatternFill('solid', fgColor='F37B2B')
            else:
                set_font(cell, color='000000', bold=True)
        rownum += 1

    widths = [12, 34, 30, 20, 14] + [8] * len(period) + [10, 8, 8, 8]
    if show_extras:
        widths += [12, 10, 40]
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    set_print_layout(ws, title_rows='1:4', print_area=f'A1:{get_column_letter(total_cols)}{rownum - 1}')


def make_xlsx(state: dict[str, Any]) -> bytes:
    s = normalize_state(state)
    official = build_official(s)
    prev_year, prev_month, prev_half = previous_period(int(s['selectedYear']), int(s['selectedMonth']), s['selectedHalf'])
    prev_state = dict(s)
    prev_state['selectedYear'] = prev_year
    prev_state['selectedMonth'] = prev_month
    prev_state['selectedHalf'] = prev_half
    prev_official = build_official(prev_state)

    if not XLSX_TEMPLATE.exists():
        raise FileNotFoundError(f'No se encontró la plantilla XLSX: {XLSX_TEMPLATE.name}')

    wb = load_workbook(XLSX_TEMPLATE)
    ws = wb.active
    populate_template_xlsx(ws, s, official, prev_official)

    existing = {ws.title}
    for wk in (s.get('weekRecords') or []):
        if not isinstance(wk, dict) or not (wk.get('rows') or []):
            continue
        title = week_sheet_title(wk)
        base = title
        suffix = 2
        while title in existing:
            trimmed = base[:28].rstrip()
            title = safe_sheet_name(f'{trimmed} {suffix}', 'Semana')
            suffix += 1
        existing.add(title)
        wk_sheet = wb.create_sheet(title=title)
        export_week_sheet(wk_sheet, wk)

    out = BytesIO()
    wb.save(out)
    return out.getvalue()

def make_pdf(state: dict[str, Any]) -> bytes:
    s = normalize_state(state)
    official = build_official(s)
    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=landscape(A4), leftMargin=12, rightMargin=12, topMargin=12, bottomMargin=12)
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle('title', parent=styles['Title'], fontName='Helvetica-Bold', fontSize=13, leading=15, alignment=1)
    normal = ParagraphStyle('normal', parent=styles['BodyText'], fontName='Helvetica', fontSize=7.5, leading=8.5)
    show_extras = bool(official.get('state', {}).get('showOfficialExtras', False))
    header = ['EMPLEADO', 'NOMBRE', 'PUESTO', 'PATRONO', 'PROCESO'] + [short_date(d) for d in official['period']] + ['HORAS EXTRAS', '25%', '75%', '100%']
    if show_extras:
        header += ['TOTAL', 'DIF.', 'OBS.']
    width = len(header)
    data = []
    data.append([Paragraph(f"<b>{s['companyName'] or 'PLANTA DE ARROZ'}</b>", title_style)] + [''] * (width - 1))
    period_text = f"{s['selectedYear']} / {s['selectedMonth']} / {s['selectedHalf']}"
    data.append([Paragraph('Registro oficial quincenal', normal), Paragraph(period_text, normal)] + [''] * (width - 2))
    data.append(header)
    for row in official['rows']:
        r = [
            row['employee']['code'],
            row['employee']['name'],
            row['employee']['job'],
            row['employee']['patron'],
            row['employee']['process'],
        ] + [day['value'] for day in row['days']] + [fmt(row['extra25']), fmt(row['extra75']), fmt(row['extra100'])]
        if show_extras:
            r += [fmt(row['totalHours']), fmt(row['difference']), row['note'] or row['jornadaLabel']]
        data.append(r)

    table = Table(data, repeatRows=3)
    ncols = len(header)
    col_widths = [40, 95, 110, 78, 58] + [22] * len(official['period']) + [30, 28, 28, 28]
    if show_extras:
        col_widths += [36, 32, 120]
    table._argW = col_widths[:ncols]

    extra_start = len(official['period']) + 5
    extra_25 = extra_start + 1
    extra_75 = extra_start + 2
    extra_100 = extra_start + 3

    table.setStyle(TableStyle([
        ('FONT', (0, 0), (-1, 0), 'Helvetica-Bold', 9),
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#F35A2B')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),

        ('FONT', (0, 1), (-1, 1), 'Helvetica', 7.5),
        ('TEXTCOLOR', (0, 1), (-1, -1), colors.black),

        ('FONT', (0, 2), (4, 2), 'Helvetica-Bold', 8.5),
        ('BACKGROUND', (0, 2), (4, 2), colors.HexColor('#D9DDE3')),
        ('BACKGROUND', (5, 2), (4 + len(official['period']), 2), colors.HexColor('#F3F7FB')),
        ('BACKGROUND', (extra_start, 2), (extra_start, 2), colors.HexColor('#FBFECC')),
        ('BACKGROUND', (extra_25, 2), (extra_25, 2), colors.HexColor('#FBFECC')),
        ('BACKGROUND', (extra_75, 2), (extra_75, 2), colors.HexColor('#92D050')),
        ('BACKGROUND', (extra_100, 2), (extra_100, 2), colors.HexColor('#F37B2B')),

        ('FONT', (0, 3), (-1, -1), 'Helvetica', 7),
        ('FONT', (extra_start, 2), (extra_100, -1), 'Helvetica-Bold', 7.5),
        ('ALIGN', (0, 2), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('GRID', (0, 2), (-1, -1), 0.25, colors.HexColor('#bfcad8')),
        ('LEADING', (0, 0), (-1, -1), 8),
    ]))
    try:
        table.hAlign = 'LEFT'
        table.splitByRow = 1
        table.repeatRows = 3
    except Exception:
        pass
    available_width = doc.width
    available_height = doc.height

    wrapped_story = [
        Paragraph(f"<b>{s['companyName'] or 'PLANTA DE ARROZ'}</b>", title_style),
        Spacer(1, 3),
        Paragraph('Registro oficial quincenal', normal),
        Paragraph(period_text, normal),
        Spacer(1, 4),
        table,
    ]
    fit = KeepInFrame(available_width, available_height, wrapped_story, mode='shrink')
    doc.build([fit])
    return buffer.getvalue()


class Handler(SimpleHTTPRequestHandler):
    def end_headers(self):
        self.send_header('Access-Control-Allow-Origin', ALLOWED_ORIGIN)
        self.send_header('Access-Control-Allow-Methods', 'GET,POST,HEAD,OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type, Authorization, X-HXE-Token')
        self.send_header('Vary', 'Origin')
        super().end_headers()

    def do_OPTIONS(self):
        self.send_response(204)
        self.end_headers()

    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=str(ROOT), **kwargs)

    def _send_json(self, payload: Any, code: int = 200):
        raw = json.dumps(payload, ensure_ascii=False, indent=2).encode('utf-8')
        self.send_response(code)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Content-Length', str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)

    def _send_json_head(self, payload: Any, code: int = 200):
        raw = json.dumps(payload, ensure_ascii=False, indent=2).encode('utf-8')
        self.send_response(code)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Content-Length', str(len(raw)))
        self.end_headers()

    def _require_auth(self) -> bool:
        if is_authorized(self):
            return True
        self._send_json({'ok': False, 'error': 'Unauthorized'}, 401)
        return False

    def do_HEAD(self):
        parsed = urlparse(self.path)
        path = parsed.path
        if path == '/api/health':
            self._send_json_head({'ok': True, 'updated': load_state().get('updated', ''), 'authRequired': auth_required()})
            return
        if path == '/api/state':
            if not self._require_auth():
                return
            self._send_json_head(load_state())
            return
        if path == '/api/export.xlsx':
            if not self._require_auth():
                return
            try:
                raw = make_xlsx(load_state())
                self.send_response(200)
                self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                self.send_header('Content-Disposition', 'attachment; filename="Horas Extras Planta de Arroz.xlsx"')
                self.send_header('Content-Length', str(len(raw)))
                self.end_headers()
            except Exception as exc:
                self._send_json_head({'ok': False, 'error': str(exc)}, 500)
            return
        if path == '/api/export.pdf':
            if not self._require_auth():
                return
            try:
                raw = make_pdf(load_state())
                self.send_response(200)
                self.send_header('Content-Type', 'application/pdf')
                self.send_header('Content-Disposition', 'attachment; filename="Horas Extras Planta de Arroz.pdf"')
                self.send_header('Content-Length', str(len(raw)))
                self.end_headers()
            except Exception as exc:
                self._send_json_head({'ok': False, 'error': str(exc)}, 500)
            return
        return super().do_HEAD()

    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path
        if path == '/api/health':
            self._send_json({'ok': True, 'updated': load_state().get('updated', ''), 'authRequired': auth_required()})
            return
        if path == '/api/state':
            if not self._require_auth():
                return
            self._send_json(load_state())
            return
        if path == '/api/export.xlsx':
            if not self._require_auth():
                return
            try:
                raw = make_xlsx(load_state())
                self.send_response(200)
                self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                self.send_header('Content-Disposition', 'attachment; filename="Horas Extras Planta de Arroz.xlsx"')
                self.send_header('Content-Length', str(len(raw)))
                self.end_headers()
                self.wfile.write(raw)
            except Exception as exc:
                self._send_json({'ok': False, 'error': str(exc)}, 500)
            return
        if path == '/api/export.pdf':
            if not self._require_auth():
                return
            try:
                raw = make_pdf(load_state())
                self.send_response(200)
                self.send_header('Content-Type', 'application/pdf')
                self.send_header('Content-Disposition', 'attachment; filename="Horas Extras Planta de Arroz.pdf"')
                self.send_header('Content-Length', str(len(raw)))
                self.end_headers()
                self.wfile.write(raw)
            except Exception as exc:
                self._send_json({'ok': False, 'error': str(exc)}, 500)
            return
        return super().do_GET()

    def do_POST(self):
        parsed = urlparse(self.path)
        path = parsed.path
        if path == '/api/login':
            try:
                if not AUTH_PASSWORD:
                    self._send_json({'ok': False, 'error': 'HXE_ADMIN_PASSWORD no está configurada.'}, 503)
                    return
                length = int(self.headers.get('Content-Length', '0') or '0')
                raw = self.rfile.read(length) if length > 0 else b'{}'
                payload = json.loads(raw.decode('utf-8') or '{}')
                password = safe_text(payload.get('password'))
                username = safe_text(payload.get('username') or payload.get('user') or 'admin')
                if not hmac.compare_digest(password, AUTH_PASSWORD):
                    self._send_json({'ok': False, 'error': 'Credenciales inválidas.'}, 401)
                    return
                token = issue_auth_token(username)
                self._send_json({'ok': True, 'token': token, 'user': username, 'expiresIn': AUTH_TOKEN_TTL})
            except Exception as exc:
                self._send_json({'ok': False, 'error': str(exc)}, 500)
            return
        if path == '/api/state':
            if not self._require_auth():
                return
            try:
                length = int(self.headers.get('Content-Length', '0') or '0')
                raw = self.rfile.read(length) if length > 0 else b'{}'
                payload = json.loads(raw.decode('utf-8') or '{}')
                write_state(normalize_state(payload))
                self._send_json({'ok': True})
            except Exception as exc:
                self._send_json({'ok': False, 'error': str(exc)}, 500)
            return
        self.send_error(404, 'Not found')


def main():
    import argparse
    parser = argparse.ArgumentParser(description='Horas extras Planta de Arroz')
    parser.add_argument('--port', type=int, default=8000)
    args = parser.parse_args()
    STATE_FILE.parent.mkdir(parents=True, exist_ok=True)
    if not STATE_FILE.exists():
        write_state(default_state())
    server = ThreadingHTTPServer(('0.0.0.0', args.port), partial(Handler))
    print(f'Serving on http://127.0.0.1:{args.port}')
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == '__main__':
    main()
