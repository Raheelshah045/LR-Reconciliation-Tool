"""LR Reconciliation Tool - local Excel processing utility.
Requires: openpyxl (pip install openpyxl)
"""
import re, os, sys, traceback, threading
from collections import defaultdict
from copy import copy
from decimal import Decimal, InvalidOperation
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from openpyxl import load_workbook, Workbook
import xlrd
from pyxlsb import open_workbook as open_xlsb
from zipfile import BadZipFile
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


def norm(v):
    if v is None: return ''
    if isinstance(v, float) and v.is_integer(): v = int(v)
    return str(v).strip().replace("'", '')

def num(v):
    if v is None or v == '': return Decimal('0')
    try: return Decimal(str(v).replace(',', '').strip())
    except (InvalidOperation, ValueError): return Decimal('0')

def header_key(value):
    return re.sub(r'[^A-Z0-9]', '', str(value or '').strip().upper())

def header_map(ws, row=1):
    return {header_key(cell.value): cell.column for cell in ws[row] if cell.value is not None}

def required(h, names, label):
    for name in names:
        key = header_key(name)
        if key in h:
            return h[key]
    raise ValueError(f"{label}: required column not found. Expected one of: {', '.join(names)}")

def find_report_header(ws, required_columns, label, scan_rows=30):
    """Find report headers even when title/blank rows precede them."""
    for row in range(1, min(ws.max_row, scan_rows) + 1):
        mapping = header_map(ws, row)
        if all(any(header_key(alias) in mapping for alias in aliases)
               for aliases in required_columns.values()):
            columns = {
                name: required(mapping, aliases, label)
                for name, aliases in required_columns.items()
            }
            return row, columns
    expected = '; '.join(' / '.join(aliases) for aliases in required_columns.values())
    raise ValueError(
        f"{label}: could not locate a complete header row in the first {scan_rows} rows. "
        f"Expected columns: {expected}. Check the report's header names and row."
    )

def extract_tid(*texts):
    # Explicit TID token first; legacy EB references are a fallback.
    for value in texts:
        if not value: continue
        m = re.search(r'\bTID\s*[:#-]?\s*(\d{5,})', str(value), re.I)
        if m: return m.group(1)
    for value in texts:
        if not value: continue
        m = re.search(r'\bEB(\d{9})\b', str(value), re.I)
        if m: return m.group(1)
    return ''

def extract_tid_from_known(*texts, known_tids=()):
    """Find a report-known TID anywhere in narration/comments, not only after a TID label."""
    known = set(str(x) for x in known_tids if x)
    for value in texts:
        if value is None: continue
        for match in re.finditer(r'(?<!\d)(\d{5,20})(?!\d)', str(value)):
            if match.group(1) in known:
                return match.group(1)
    explicit = extract_tid(*texts)
    if explicit:
        return explicit
    # If no known ID or explicit TID label exists, retain a plausible 9-16 digit
    # reference as an unmatched TID so it appears in the outstanding report.
    for value in texts:
        if value is None: continue
        match = re.search(r'(?<!\d)(\d{9,16})(?!\d)', str(value))
        if match:
            return match.group(1)
    return ''


def copy_sheet(src, dest, title):
    out = dest.create_sheet(title)
    max_row, max_col = used_bounds(src)
    # Iterate only cells actually stored by openpyxl. iter_rows() over a sheet
    # whose formatting extends to Excel's final row can create millions of
    # empty cells and make the EXE appear permanently stuck.
    for cell in src._cells.values():
        if cell.row > max_row or cell.column > max_col:
            continue
        if cell.value is None and not cell.has_style:
            continue
        c = out.cell(cell.row, cell.column, cell.value)
        if cell.has_style:
            c.font = copy(cell.font); c.fill = copy(cell.fill); c.border = copy(cell.border)
            c.alignment = copy(cell.alignment); c.number_format = cell.number_format
            c.protection = copy(cell.protection)
    for k, d in src.column_dimensions.items():
        if src.column_dimensions.get(k) and d.width is not None:
            out.column_dimensions[k].width = d.width
            out.column_dimensions[k].hidden = d.hidden
    for k, d in src.row_dimensions.items():
        if d.height and d.index <= max_row:
            out.row_dimensions[k].height = d.height
    out.freeze_panes = src.freeze_panes
    out.sheet_view.showGridLines = src.sheet_view.showGridLines
    return out

def used_bounds(ws):
    """Return the last row/column containing an actual value, ignoring formatting-only ranges."""
    max_row = 0
    max_col = 0
    for cell in ws._cells.values():
        if cell.value is not None:
            if cell.row > max_row:
                max_row = cell.row
            if cell.column > max_col:
                max_col = cell.column
    return max_row, max_col


def style_header(ws, row=1):
    fill = PatternFill('solid', fgColor='117ABF')
    _, max_col = used_bounds(ws)
    for col in range(1, max_col + 1):
        c = ws.cell(row, col)
        if c.value is not None:
            c.fill = fill; c.font = Font(color='FFFFFF', bold=True)
            c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.row_dimensions[row].height = 30
    ws.freeze_panes = f'A{row+1}'
    max_row, max_col = used_bounds(ws)
    if max_row and max_col:
        ws.auto_filter.ref = f'A{row}:{get_column_letter(max_col)}{max_row}'


def load_input_workbook(path, data_only=False):
    """Load .xls (OLE/BIFF), .xlsx/.xlsm (OOXML ZIP), and .xlsb (BIFF12 ZIP) by content signature. XLSB is converted cell-by-cell for the common reconciliation read path; the packaged release includes the pyxlsb reader."""
    with open(path, 'rb') as fh:
        signature = fh.read(8)

    # Legacy Excel 97-2003 binary workbook (OLE Compound File).
    if signature == bytes.fromhex('D0CF11E0A1B11AE1'):
        try:
            legacy = xlrd.open_workbook(path, on_demand=True)
        except Exception as exc:
            raise ValueError(f"Invalid or unreadable .xls workbook: {os.path.basename(path)}. Details: {exc}") from exc

        wb = Workbook()
        wb.remove(wb.active)
        for old_sheet in legacy.sheets():
            ws = wb.create_sheet(old_sheet.name[:31])
            for r in range(old_sheet.nrows):
                for c in range(old_sheet.ncols):
                    cell = old_sheet.cell(r, c)
                    value = cell.value
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        try:
                            value = xlrd.xldate_as_datetime(value, legacy.datemode)
                        except Exception:
                            pass
                    elif cell.ctype == xlrd.XL_CELL_ERROR:
                        value = xlrd.error_text_from_code.get(value, 'Excel cell error')
                    elif cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                        value = None
                    ws.cell(r + 1, c + 1, value)
        legacy.release_resources()
        if not wb.sheetnames:
            raise ValueError(f"The .xls file contains no worksheets: {os.path.basename(path)}")
        return wb

    # XLSB is a ZIP container too. Detect it by its internal workbook.bin
    # part, not by filename extension (bank exports are sometimes misnamed).
    if signature[:2] == b'PK':
        try:
            from zipfile import ZipFile
            with ZipFile(path, 'r') as archive:
                members = set(archive.namelist())
        except BadZipFile as exc:
            raise ValueError(
                f"'{os.path.basename(path)}' is a damaged ZIP-based Excel file. "
                "The file may be incomplete or corrupt. Export it again from the source system."
            ) from exc

        if 'xl/workbook.bin' in members:
            try:
                wb = Workbook()
                wb.remove(wb.active)
                with open_xlsb(path) as binary_wb:
                    for sheet_name in binary_wb.sheets:
                        ws = wb.create_sheet(sheet_name[:31])
                        with binary_wb.get_sheet(sheet_name) as binary_sheet:
                            for row_idx, row in enumerate(binary_sheet.rows(), start=1):
                                for col_idx, cell in enumerate(row, start=1):
                                    ws.cell(row_idx, col_idx, cell.v)
                if not wb.sheetnames:
                    raise ValueError("The XLSB archive contains no worksheets.")
                return wb
            except Exception as exc:
                raise ValueError(
                    f"'{os.path.basename(path)}' is recognized as XLSB but could not be read. "
                    f"Details: {exc}"
                ) from exc

        # XLSX/XLSM are ZIP-based Office Open XML workbooks.
        if 'xl/workbook.xml' in members and '[Content_Types].xml' in members:
            try:
                return load_workbook(path, data_only=data_only)
            except (BadZipFile, OSError, ValueError, KeyError) as exc:
                raise ValueError(
                    f"'{os.path.basename(path)}' contains an XLSX/XLSM workbook structure "
                    f"but it could not be opened. It may be damaged or password protected. Details: {exc}"
                ) from exc

        # Do not pass arbitrary ZIP files to openpyxl: report exactly what is missing.
        raise ValueError(
            f"'{os.path.basename(path)}' is a ZIP file but does not contain the required "
            "Excel workbook parts (xl/workbook.xml for XLSX/XLSM or xl/workbook.bin for XLSB). "
            "The file may be a non-Excel export renamed with an .xlsx extension."
        )

    # Some exports use .csv/.txt extensions (or are incorrectly named).
    # Accept plain UTF-8/UTF-16 CSV/TSV as a single-sheet input workbook.
    if path.lower().endswith(('.csv', '.txt', '.tsv')) or b'\x00' in signature:
        import csv
        try:
            with open(path, 'r', encoding='utf-8-sig', newline='') as source:
                sample = source.read(8192)
                source.seek(0)
                dialect = csv.Sniffer().sniff(sample, delimiters=',;\\t|')
                wb = Workbook()
                ws = wb.active
                ws.title = os.path.splitext(os.path.basename(path))[0][:31] or 'Sheet1'
                for row in csv.reader(source, dialect):
                    ws.append(row)
                return wb
        except (UnicodeError, csv.Error, OSError) as exc:
            raise ValueError(
                f"'{os.path.basename(path)}' is not a readable CSV/TSV text export. Details: {exc}"
            ) from exc

    raise ValueError(
        f"'{os.path.basename(path)}' is not a supported Excel workbook. "
        "Supported formats: .xls (Excel 97-2003), .xlsb (Excel Binary Workbook), .xlsx and .xlsm. "
        "CSV, PDF, HTML, password-protected and renamed files are not supported."
    )

def clean_ref(value):
    """Canonical form used only for transaction-reference comparison."""
    return re.sub(r'[^A-Z0-9]', '', norm(value).upper())


class TidMatcher:
    """Aho-Corasick multi-pattern index: O(total ID chars) build, O(text + hits) scan."""
    def __init__(self, known_tids):
        self.goto = [{}]
        self.fail = [0]
        self.output = [[]]
        for tid in known_tids:
            token = clean_ref(tid)
            if not token:
                continue
            state = 0
            for char in token:
                nxt = self.goto[state].get(char)
                if nxt is None:
                    nxt = len(self.goto)
                    self.goto[state][char] = nxt
                    self.goto.append({})
                    self.fail.append(0)
                    self.output.append([])
                state = nxt
            self.output[state].append(tid)

        from collections import deque
        queue = deque()
        for state in self.goto[0].values():
            queue.append(state)
        while queue:
            state = queue.popleft()
            for char, nxt in self.goto[state].items():
                queue.append(nxt)
                fallback = self.fail[state]
                while fallback and char not in self.goto[fallback]:
                    fallback = self.fail[fallback]
                self.fail[nxt] = self.goto[fallback].get(char, 0)
                self.output[nxt].extend(self.output[self.fail[nxt]])

    def candidates(self, text):
        # Keep source offsets while removing separators, so a TID can span
        # punctuation but cannot be accepted as a substring of a longer ID.
        raw = str(text).upper()
        chars, offsets = [], []
        for index, char in enumerate(raw):
            if ('A' <= char <= 'Z') or ('0' <= char <= '9'):
                chars.append(char)
                offsets.append(index)
        found = set()
        state = 0
        for end, char in enumerate(chars):
            while state and char not in self.goto[state]:
                state = self.fail[state]
            state = self.goto[state].get(char, 0)
            if not self.output[state]:
                continue
            for tid in self.output[state]:
                start = end - len(clean_ref(tid)) + 1
                left_ok = start == 0 or not (('A' <= raw[offsets[start] - 1] <= 'Z') or ('0' <= raw[offsets[start] - 1] <= '9'))
                right_pos = offsets[end] + 1
                right_ok = right_pos >= len(raw) or not (('A' <= raw[right_pos] <= 'Z') or ('0' <= raw[right_pos] <= '9'))
                if left_ok and right_ok:
                    found.add(tid)
        return found



def locate_known_tid(texts, known_tids, matcher=None):
    """Find report IDs in narration using the prebuilt index."""
    combined = ' | '.join(str(v) for v in texts if v is not None and str(v).strip())
    if not combined: return '', 'TID NOT FOUND'
    matcher = matcher or TidMatcher(known_tids)
    matches = matcher.candidates(combined)
    if len(matches) == 1: return next(iter(matches)), ''
    if len(matches) > 1: return '', 'AMBIGUOUS TID'
    labelled = re.search(
        r'\b(?:TID|TXN|TRANSACTION|REF|REFERENCE)\s*[:#=-]?\s*([A-Z0-9][A-Z0-9./_-]{4,})',
        combined, re.I
    )
    if labelled:
        candidate = labelled.group(1).strip(' .,/_-')
        # Do not mistake descriptive words such as "reference" in ordinary
        # prose ("no matching transaction reference here") for an ID.
        if header_key(candidate) not in {
            'TID', 'TXN', 'TRANSACTION', 'REF', 'REFERENCE',
            'ID', 'NUMBER', 'NO'
        }:
            return candidate, ''
    return '', 'TID NOT FOUND'


def process(send_path, recv_path, stmt_path, out_path):
    swb = load_input_workbook(send_path, data_only=True)
    rwb = load_input_workbook(recv_path, data_only=True)
    stwb = load_input_workbook(stmt_path)
    send = swb[swb.sheetnames[0]]
    recv = rwb[rwb.sheetnames[0]]
    s_header_row, send_cols = find_report_header(send, {
        'key': ['LR_SEND_TXN_ID', 'LR SEND TXN ID'],
        'ag': ['AG_SEND_TXN_ID', 'AG SEND TXN ID'],
        'amount': ['LR_AMOUNT', 'LR AMOUNT', 'LR AMT', 'LR AMOUNT (PKR)',
                   'LR AMT (PKR)', 'LR_TXN_AMOUNT', 'LR_TRANSACTION_AMOUNT']
    }, 'Send report')
    r_header_row, recv_cols = find_report_header(recv, {
        'key': ['LR_SEND_TXN_ID', 'LR SEND TXN ID'],
        'ag': ['AG_RECV_TXN_ID', 'AG RECV TXN ID'],
        'amount': ['LR_AMOUNT', 'LR AMOUNT', 'LR AMT', 'LR AMOUNT (PKR)',
                   'LR AMT (PKR)', 'LR_TXN_AMOUNT', 'LR_TRANSACTION_AMOUNT']
    }, 'Receive report')
    s_key, s_ag, s_amt = send_cols['key'], send_cols['ag'], send_cols['amount']
    r_key, r_ag, r_amt = recv_cols['key'], recv_cols['ag'], recv_cols['amount']

    # Keep every candidate. Duplicate AG references are not silently resolved by
    # taking the first row: they are treated as ambiguous unless all rows agree.
    send_last_row, _ = used_bounds(send)
    recv_last_row, _ = used_bounds(recv)
    recv_by_send = {}
    for rr in range(r_header_row + 1, recv_last_row + 1):
        key = norm(recv.cell(rr, r_key).value)
        value = norm(recv.cell(rr, r_ag).value)
        if key and value:
            recv_by_send.setdefault(key, set()).add(value)

    send_by_key = {}
    for rr in range(s_header_row + 1, send_last_row + 1):
        key = norm(send.cell(rr, s_key).value)
        if key:
            send_by_key.setdefault(key, []).append({
                'ag': send.cell(rr, s_ag).value,
                'amount': send.cell(rr, s_amt).value
            })

    send_ag_by_key = {}
    for rr in range(s_header_row + 1, send_last_row + 1):
        key = norm(send.cell(rr, s_key).value)
        value = norm(send.cell(rr, s_ag).value)
        if key and value:
            send_ag_by_key.setdefault(key, set()).add(value)

    send_by_ag = {}
    for key, records in send_by_key.items():
        for record in records:
            tid = norm(record['ag'])
            if tid:
                send_by_ag.setdefault(tid, []).append((key, record['amount']))

    recv_by_ag = {}
    for rr in range(r_header_row + 1, recv_last_row + 1):
        tid = norm(recv.cell(rr, r_ag).value)
        key = norm(recv.cell(rr, r_key).value)
        if tid and key:
            recv_by_ag.setdefault(tid, []).append((key, recv.cell(rr, r_amt).value))

    known_tids = sorted(set(send_by_ag) | set(recv_by_ag), key=lambda x: len(clean_ref(x)), reverse=True)
    tid_matcher = TidMatcher(known_tids)
    debit_tid_matcher = TidMatcher(recv_by_ag.keys())
    credit_tid_matcher = TidMatcher(send_by_ag.keys())

    # Output workbook has exactly the three working input tabs, Summary and Reconciled.
    for title in ['Send_Report', 'Receive_Report', 'Summary', 'Reconciled', 'Exceptions', 'Outstanding_TIDs', 'Reconciliation_Summary']:
        if title in stwb.sheetnames:
            del stwb[title]
    out_send = copy_sheet(send, stwb, 'Send_Report')
    out_recv = copy_sheet(recv, stwb, 'Receive_Report')

    out_send.cell(s_header_row, s_ag).value = 'AG_SEND_TXN_ID'
    for rr in range(s_header_row + 1, send_last_row + 1):
        key = norm(out_send.cell(rr, s_key).value)
        values = recv_by_send.get(key, set()) if key else set()
        if len(values) == 1:
            out_send.cell(rr, s_ag).value = next(iter(values))
        elif len(values) > 1:
            out_send.cell(rr, s_ag).value = None

    recv_out_col = 13
    out_recv.cell(r_header_row, recv_out_col).value = 'AG_SEND_TXN_ID'
    for rr in range(r_header_row + 1, recv_last_row + 1):
        key = norm(out_recv.cell(rr, r_key).value)
        values = send_ag_by_key.get(key, set()) if key else set()
        out_recv.cell(rr, recv_out_col).value = next(iter(values)) if len(values) == 1 else None

    style_header(out_send, s_header_row)
    style_header(out_recv, r_header_row)

    ws = stwb[stwb.sheetnames[0]]
    header_row = None
    h = None
    for rr in range(1, min(ws.max_row, 20) + 1):
        hm = header_map(ws, rr)
        if 'NARRATION' in hm and 'DEBIT' in hm and 'CREDIT' in hm:
            header_row, h = rr, hm
            break
    if header_row is None:
        raise ValueError('Settlement statement: could not locate NARRATION, DEBIT and CREDIT headers.')

    # Place the sender/receiver reference columns immediately after their amount columns.
    ws.insert_cols(h['DEBIT'] + 1)
    h = header_map(ws, header_row)
    ws.cell(header_row, h['DEBIT'] + 1).value = 'SENDER ID'
    h = header_map(ws, header_row)
    ws.insert_cols(h['CREDIT'] + 1)
    h = header_map(ws, header_row)
    ws.cell(header_row, h['CREDIT'] + 1).value = 'RECEIVER ID'

    h = header_map(ws, header_row)
    narration_col = h['NARRATION']
    debit_col = h['DEBIT']
    credit_col = h['CREDIT']
    sender_col = h[header_key('SENDER ID')]
    receiver_col = h[header_key('RECEIVER ID')]
    comments_col = h.get('COMMENTS')
    start_row = header_row + 1

    extras = ['TID', 'MATCHED LR SEND TXN ID', 'REPORT AMOUNT', 'AMOUNT DIFFERENCE', 'MATCH STATUS']
    cols = {'SENDER ID': sender_col, 'RECEIVER ID': receiver_col}
    next_col = ws.max_column + 1
    for name in extras:
        cols[name] = next_col
        ws.cell(header_row, next_col).value = name
        next_col += 1

    statement_last_row, _ = used_bounds(ws)
    groups = defaultdict(lambda: {
        'debit': Decimal('0'), 'credit': Decimal('0'),
        'debit_rows': 0, 'credit_rows': 0, 'tids': set(),
        'variance': Decimal('0'), 'unmatched': 0, 'mismatches': 0
    })
    ambiguous_rows = []
    total_data_rows = 0

    for row in range(start_row, statement_last_row + 1):
        narration = ws.cell(row, narration_col).value
        comments = ws.cell(row, comments_col).value if comments_col else None
        debit = num(ws.cell(row, debit_col).value)
        credit = num(ws.cell(row, credit_col).value)
        if narration is None and comments is None and debit == 0 and credit == 0:
            continue
        total_data_rows += 1

        side = 'DEBIT' if debit != 0 else ('CREDIT' if credit != 0 else '')
        side_known_tids = recv_by_ag.keys() if side == 'DEBIT' else (send_by_ag.keys() if side == 'CREDIT' else known_tids)
        row_matcher = debit_tid_matcher if side == 'DEBIT' else (credit_tid_matcher if side == 'CREDIT' else tid_matcher)
        tid, tid_issue = locate_known_tid((narration, comments), side_known_tids, row_matcher)
        matched_key = None
        report_amount = None
        sender_id = None
        receiver_id = None
        status = 'NO AMOUNT SIDE' if not side else (tid_issue or 'LOOKUP NOT FOUND')

        if tid and side == 'DEBIT':
            candidates = recv_by_ag.get(tid, [])
            unique = {(key, str(num(amount))) for key, amount in candidates}
            if len(unique) == 1:
                matched_key, amount_text = next(iter(unique))
                report_amount = num(amount_text)
                sender_id = matched_key
                status = 'MATCHED' if debit == report_amount else 'AMOUNT MISMATCH'
            elif len(unique) > 1:
                status = 'AMBIGUOUS REPORT ID'
        elif tid and side == 'CREDIT':
            candidates = send_by_ag.get(tid, [])
            unique = {(key, str(num(amount))) for key, amount in candidates}
            if len(unique) == 1:
                matched_key, amount_text = next(iter(unique))
                report_amount = num(amount_text)
                receiver_id = matched_key
                status = 'MATCHED' if credit == report_amount else 'AMOUNT MISMATCH'
            elif len(unique) > 1:
                status = 'AMBIGUOUS REPORT ID'

        statement_amount = debit if side == 'DEBIT' else credit
        difference = statement_amount - report_amount if report_amount is not None else None
        ws.cell(row, sender_col).value = sender_id
        ws.cell(row, receiver_col).value = receiver_id
        ws.cell(row, cols['TID']).value = tid or None
        ws.cell(row, cols['MATCHED LR SEND TXN ID']).value = matched_key
        ws.cell(row, cols['REPORT AMOUNT']).value = float(report_amount) if report_amount is not None else None
        ws.cell(row, cols['AMOUNT DIFFERENCE']).value = float(difference) if difference is not None else None
        ws.cell(row, cols['MATCH STATUS']).value = status

        if matched_key:
            group_key = matched_key
        elif tid:
            group_key = 'UNMATCHED TID: ' + tid
        else:
            group_key = 'UNMATCHED STATEMENT ROW: ' + str(row)

        item = groups[group_key]
        if tid:
            item['tids'].add(tid)
        if side == 'DEBIT':
            item['debit'] += debit
            item['debit_rows'] += 1
        elif side == 'CREDIT':
            item['credit'] += credit
            item['credit_rows'] += 1
        if difference is not None and difference != 0:
            item['variance'] += abs(difference)
            item['mismatches'] += 1
        if not matched_key:
            item['unmatched'] += 1
        if status in ('AMBIGUOUS TID', 'AMBIGUOUS REPORT ID'):
            ambiguous_rows.append([row, tid, side, float(statement_amount), status, narration, comments])

    # Debit first, then Credit, then zero/blank-side rows. Stable sorting retains
    # the original order within each section and leaves no blank separator rows.
    _, max_col = used_bounds(ws)
    ordered_rows = []
    for row in range(start_row, statement_last_row + 1):
        values = [ws.cell(row, col).value for col in range(1, max_col + 1)]
        if not any(value is not None for value in values):
            continue
        d = num(values[debit_col - 1])
        c = num(values[credit_col - 1])
        rank = 0 if d != 0 else (1 if c != 0 else 2)
        ordered_rows.append((rank, row, values))
    ordered_rows.sort(key=lambda item: (item[0], item[1]))
    for offset, (_, _, values) in enumerate(ordered_rows, start=start_row):
        for col, value in enumerate(values, start=1):
            ws.cell(offset, col).value = value
    for row in range(start_row + len(ordered_rows), statement_last_row + 1):
        for col in range(1, max_col + 1):
            ws.cell(row, col).value = None

    summary = stwb.create_sheet('Summary')
    reconciled = stwb.create_sheet('Reconciled')
    summary_headers = [
        'LR_SEND_TXN_ID / REFERENCE', 'TID(S)', 'TOTAL DEBIT', 'TOTAL CREDIT',
        'NET DIFFERENCE (CREDIT - DEBIT)', 'AMOUNT VARIANCE', 'OUTSTANDING AMOUNT',
        'DEBIT ROWS', 'CREDIT ROWS', 'STATUS'
    ]
    summary.append(summary_headers)
    reconciled.append(summary_headers)
    summary_count = 0
    reconciled_count = 0

    for key, item in sorted(groups.items()):
        net = item['credit'] - item['debit']
        unmatched_exposure = item['debit'] + item['credit'] if item['unmatched'] else Decimal('0')
        outstanding = max(abs(net), item['variance'], unmatched_exposure)
        is_reconciled = bool(
            item['debit_rows'] and item['credit_rows']
            and net == 0 and item['variance'] == 0 and item['unmatched'] == 0
        )
        tids = ', '.join(sorted(item['tids']))
        result_row = [
            key, tids, float(item['debit']), float(item['credit']), float(net),
            float(item['variance']), float(outstanding), item['debit_rows'],
            item['credit_rows'], 'RECONCILED' if is_reconciled else (
                'AMOUNT MISMATCH' if item['mismatches'] else 'OUTSTANDING'
            )
        ]
        if is_reconciled:
            reconciled.append(result_row)
            reconciled_count += 1
        else:
            summary.append(result_row)
            summary_count += 1

    style_header(summary)
    style_header(reconciled)
    widths = [30, 28, 16, 16, 30, 20, 22, 14, 14, 20]
    for sheet in (summary, reconciled):
        for col, width in enumerate(widths, 1):
            sheet.column_dimensions[get_column_letter(col)].width = width

    # Only create a separate Exceptions tab when ambiguity is material.
    # A handful of isolated uncertain rows remain visibly flagged in the statement
    # and Summary; a large ambiguous batch gets a dedicated diagnostic tab.
    ambiguity_threshold = max(5, (total_data_rows * 2 + 99) // 100)
    if len(ambiguous_rows) >= ambiguity_threshold:
        ex = stwb.create_sheet('Exceptions')
        ex.append(['STATEMENT ROW', 'TID', 'SIDE', 'STATEMENT AMOUNT', 'REASON', 'NARRATION', 'COMMENTS'])
        for entry in ambiguous_rows:
            ex.append(entry)
        style_header(ex)
        for col, width in enumerate([15, 22, 12, 20, 24, 75, 50], 1):
            ex.column_dimensions[get_column_letter(col)].width = width

    # Style statement headers and set useful widths.
    for name, col in cols.items():
        cell = ws.cell(header_row, col)
        cell.fill = PatternFill('solid', fgColor='117ABF')
        cell.font = Font(color='FFFFFF', bold=True)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.column_dimensions[get_column_letter(col)].width = max(18, len(name) + 3)
    ws.freeze_panes = f'A{start_row}'
    ws.auto_filter.ref = f'A{header_row}:{get_column_letter(max_col)}{start_row + max(0, len(ordered_rows) - 1)}'
    stwb.save(out_path)
    return len(groups), summary_count, reconciled_count, len(ambiguous_rows)

class App:
    def __init__(self, root):
        self.root = root; root.title('LR Reconciliation Tool'); root.geometry('650x390'); root.resizable(False, False)
        self.paths = {}
        tk.Label(root, text='LR RECONCILIATION TOOL', font=('Segoe UI', 17, 'bold'), fg='#117ABF').pack(pady=(18,4))
        tk.Label(root, text='Select the two LR reports and the raw settlement statement', font=('Segoe UI', 9)).pack(pady=(0,15))
        frame = tk.Frame(root); frame.pack(fill='x', padx=24)
        for key, label in [('send','LR Send Report'),('receive','LR Receive Report'),('statement','Raw Settlement Statement')]:
            row = tk.Frame(frame); row.pack(fill='x', pady=7)
            tk.Label(row, text=label, width=25, anchor='w', font=('Segoe UI', 10, 'bold')).pack(side='left')
            v = tk.StringVar(value='No file selected'); self.paths[key] = v
            tk.Label(row, textvariable=v, width=35, anchor='w', fg='#555').pack(side='left', padx=5)
            tk.Button(row, text='Browse', command=lambda k=key: self.pick(k), width=9).pack(side='right')
        self.status = tk.StringVar(value='Ready. Files are processed locally on this computer.')
        tk.Label(root, textvariable=self.status, wraplength=590, fg='#444').pack(pady=12)
        self.progress = ttk.Progressbar(root, mode='indeterminate', length=360)
        self.progress.pack(pady=(0, 5))
        self.process_button = tk.Button(root, text='PROCESS & SAVE OUTPUT', command=self.run, bg='#117ABF', fg='white', font=('Segoe UI', 11, 'bold'), padx=18, pady=9)
        self.process_button.pack(pady=8)
        tk.Label(root, text='Original raw statement is preserved; reports and summary are added as separate sheets.', fg='#666', font=('Segoe UI', 8)).pack(side='bottom', pady=12)
    def pick(self, key):
        p = filedialog.askopenfilename(filetypes=[('Excel workbooks','*.xls *.xlsb *.xlsx *.xlsm')])
        if p: self.paths[key].set(p)
    def run(self):
        vals = {k:v.get() for k,v in self.paths.items()}
        if any(v == 'No file selected' for v in vals.values()):
            messagebox.showwarning('Missing file','Please select all three Excel files.'); return
        out = filedialog.asksaveasfilename(defaultextension='.xlsx', initialfile='LR_Reconciliation_Output.xlsx', filetypes=[('Excel workbook','*.xlsx')])
        if not out: return
        self.process_button.config(state='disabled')
        self.status.set('Loading workbooks and building transaction index...')
        self.progress.start(12)
        threading.Thread(target=self._process_worker, args=(vals, out), daemon=True).start()

    def _process_worker(self, vals, out):
        try:
            result = process(vals['send'], vals['receive'], vals['statement'], out)
            self.root.after(0, self._process_finished, out, result, None)
        except Exception as exc:
            self.root.after(0, self._process_finished, out, None, (str(exc), traceback.format_exc()))

    def _process_finished(self, out, result, error):
        self.progress.stop()
        self.process_button.config(state='normal')
        if error:
            self.status.set('Processing failed. See error details.')
            messagebox.showerror('Processing error', error[0] + '\n\n' + error[1])
            return
        groups, outstanding, reconciled, ambiguous = result
        self.status.set(f'Completed. Groups: {groups} | Summary: {outstanding} | Reconciled: {reconciled} | Ambiguous: {ambiguous}')
        messagebox.showinfo('Completed', f'Output saved:\n{out}\n\nTransaction groups: {groups}\nSummary (outstanding): {outstanding}\nReconciled: {reconciled}\nAmbiguous rows: {ambiguous}')

if __name__ == '__main__':
    # CI validation: execute the complete reconciliation pipeline inside the frozen EXE.
    if len(sys.argv) == 6 and sys.argv[1] == '--self-test-reconciliation':
        output_path = sys.argv[5]
        try:
            process(sys.argv[2], sys.argv[3], sys.argv[4], output_path)
            with open(output_path + '.selftest-ok', 'w', encoding='utf-8') as marker_file:
                marker_file.write('Frozen EXE reconciliation completed')
            sys.exit(0)
        except Exception:
            with open(output_path + '.selftest-error.txt', 'w', encoding='utf-8') as error_file:
                error_file.write(traceback.format_exc())
            sys.exit(1)

    # CI/runtime smoke test: open a real XLSB workbook inside the frozen EXE.
    # Exit code 0 means pyxlsb was bundled and the workbook parsed successfully.
    if len(sys.argv) == 3 and sys.argv[1] == '--self-test-workbook':
        test_path = sys.argv[2]
        result_path = test_path + '.selftest-ok'
        error_path = test_path + '.selftest-error.txt'
        try:
            test_wb = load_input_workbook(test_path, data_only=True)
            if not test_wb.sheetnames:
                raise RuntimeError('Workbook has no worksheets.')
            nonempty = any(
                cell.value is not None
                for sheet in test_wb.worksheets
                for row in sheet.iter_rows()
                for cell in row
            )
            if not nonempty:
                raise RuntimeError('Workbook contains no readable cell values.')
            with open(result_path, 'w', encoding='utf-8') as marker:
                marker.write('Workbook parsed successfully')
            sys.exit(0)
        except Exception:
            with open(error_path, 'w', encoding='utf-8') as error_file:
                error_file.write(traceback.format_exc())
            sys.exit(1)
    root = tk.Tk(); App(root); root.mainloop()
