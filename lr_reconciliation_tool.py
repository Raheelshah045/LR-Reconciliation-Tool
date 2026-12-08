"""LR Reconciliation Tool - local Excel processing utility.
Requires: openpyxl (pip install openpyxl)
"""
import re, os, sys, traceback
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

def header_map(ws, row=1):
    return {str(c.value).strip().upper(): c.column for c in ws[row] if c.value is not None}

def required(h, names, label):
    for n in names:
        if n.upper() in h: return h[n.upper()]
    raise ValueError(f"{label}: required column not found. Expected one of: {', '.join(names)}")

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
        match = re.search(r'(?<!\\d)(\\d{9,16})(?!\\d)', str(value))
        if match:
            return match.group(1)
    return ''


def copy_sheet(src, dest, title):
    out = dest.create_sheet(title)
    for row in src.iter_rows():
        for cell in row:
            c = out.cell(cell.row, cell.column, cell.value)
            if cell.has_style:
                c.font = copy(cell.font); c.fill = copy(cell.fill); c.border = copy(cell.border)
                c.alignment = copy(cell.alignment); c.number_format = cell.number_format
                c.protection = copy(cell.protection)
    for k, d in src.column_dimensions.items():
        out.column_dimensions[k].width = d.width
        out.column_dimensions[k].hidden = d.hidden
    for k, d in src.row_dimensions.items():
        if d.height: out.row_dimensions[k].height = d.height
    out.freeze_panes = src.freeze_panes
    out.sheet_view.showGridLines = src.sheet_view.showGridLines
    return out

def style_header(ws, row=1):
    fill = PatternFill('solid', fgColor='117ABF')
    for c in ws[row]:
        if c.value is not None:
            c.fill = fill; c.font = Font(color='FFFFFF', bold=True)
            c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.row_dimensions[row].height = 30
    ws.freeze_panes = f'A{row+1}'
    ws.auto_filter.ref = ws.dimensions


def load_input_workbook(path, data_only=False):
    """Load modern Excel files with openpyxl and legacy binary .xls with xlrd."""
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

    # XLSB is Excel's binary workbook format (BIFF12 inside a ZIP container).
    if path.lower().endswith('.xlsb'):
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
                raise ValueError(f"The .xlsb file contains no worksheets: {os.path.basename(path)}")
            return wb
        except Exception as exc:
            raise ValueError(f"Invalid or unreadable .xlsb workbook: {os.path.basename(path)}. Details: {exc}") from exc

    # XLSX/XLSM are ZIP-based Office Open XML workbooks.
    if signature[:2] == b'PK':
        try:
            return load_workbook(path, data_only=data_only)
        except (BadZipFile, OSError, ValueError, KeyError) as exc:
            raise ValueError(
                f"'{os.path.basename(path)}' has an Excel ZIP signature but is not a valid "
                f"XLSX/XLSM workbook. Re-save it from Excel as .xlsx. Details: {exc}"
            ) from exc

    raise ValueError(
        f"'{os.path.basename(path)}' is not a supported Excel workbook. "
        "Supported formats: .xls (Excel 97-2003), .xlsb (Excel Binary Workbook), .xlsx and .xlsm. "
        "CSV, PDF, HTML, password-protected and renamed files are not supported."
    )

def process(send_path, recv_path, stmt_path, out_path):
    swb = load_input_workbook(send_path, data_only=True)
    rwb = load_input_workbook(recv_path, data_only=True)
    stwb = load_input_workbook(stmt_path)
    send = swb[swb.sheetnames[0]]; recv = rwb[rwb.sheetnames[0]]
    sh = header_map(send); rh = header_map(recv)
    s_key = required(sh, ['LR_SEND_TXN_ID'], 'Send report')
    s_ag = required(sh, ['AG_SEND_TXN_ID'], 'Send report')
    s_amt = required(sh, ['LR_AMOUNT'], 'Send report')
    r_key = required(rh, ['LR_SEND_TXN_ID'], 'Receive report')
    r_ag = required(rh, ['AG_RECV_TXN_ID'], 'Receive report')
    r_amt = required(rh, ['LR_AMOUNT'], 'Receive report')

    # VLOOKUP equivalent: Send AG_SEND_TXN_ID <- Receive AG_RECV_TXN_ID using LR_SEND_TXN_ID.
    recv_by_send = {}
    for row in range(2, recv.max_row + 1):
        key = norm(recv.cell(row, r_key).value)
        if key and key not in recv_by_send: recv_by_send[key] = recv.cell(row, r_ag).value
    send_by_send = {}
    for row in range(2, send.max_row + 1):
        key = norm(send.cell(row, s_key).value)
        if key and key not in send_by_send:
            # Preserve the original Send AG_SEND_TXN_ID for credit-side TID matching.
            send_by_send[key] = {'ag': send.cell(row, s_ag).value, 'amount': send.cell(row, s_amt).value}

    # Receive's blank column M <- Send column R (AG_SEND_TXN_ID), keyed by LR_SEND_TXN_ID.
    send_ag_by_key = {}
    for row in range(2, send.max_row + 1):
        key = norm(send.cell(row, s_key).value)
        if key and key not in send_ag_by_key: send_ag_by_key[key] = send.cell(row, s_ag).value

    # Build transaction-ID indexes from the report-side AG IDs.
    send_by_ag = {}
    for key, obj in send_by_send.items():
        ag = norm(obj['ag'])
        if ag and ag not in send_by_ag: send_by_ag[ag] = (key, obj['amount'])
    recv_by_ag = {}
    for row in range(2, recv.max_row + 1):
        ag = norm(recv.cell(row, r_ag).value)
        key = norm(recv.cell(row, r_key).value)
        if ag and key and ag not in recv_by_ag: recv_by_ag[ag] = (key, recv.cell(row, r_amt).value)
    known_tids = set(send_by_ag) | set(recv_by_ag)

    # Preserve source files as tabs in the output statement workbook.
    for title in ['Send_Report', 'Receive_Report']:
        if title in stwb.sheetnames: del stwb[title]
    out_send = copy_sheet(send, stwb, 'Send_Report')
    out_recv = copy_sheet(recv, stwb, 'Receive_Report')
    # Write the two lookup results into the output copies (values, exact-match logic).
    out_send.cell(1, s_ag).value = 'AG_SEND_TXN_ID'
    for rr in range(2, out_send.max_row + 1):
        k = norm(out_send.cell(rr, s_key).value)
        out_send.cell(rr, s_ag).value = (recv_by_send.get(k) or out_send.cell(rr, s_ag).value) if k else None
    recv_out_col = 13  # Column M, the blank lookup column in the supplied Receive report.
    out_recv.cell(1, recv_out_col).value = 'AG_SEND_TXN_ID'
    for rr in range(2, out_recv.max_row + 1):
        k = norm(out_recv.cell(rr, r_key).value)
        out_recv.cell(rr, recv_out_col).value = send_ag_by_key.get(k) if k else None
    style_header(out_send); style_header(out_recv)
    ws = stwb[stwb.sheetnames[0]]
    # Raw statement header may be row 9 (bank export) or row 1 (processed format).
    header_row = None; h = None
    for rr in range(1, min(ws.max_row, 20) + 1):
        hm = header_map(ws, rr)
        if 'NARRATION' in hm and ('DEBIT' in hm or 'CREDIT' in hm): header_row, h = rr, hm; break
    if header_row is None: raise ValueError('Settlement statement: could not locate NARRATION / DEBIT / CREDIT headers.')
    narration_col = h['NARRATION']; credit_col = required(h, ['CREDIT'], 'Settlement statement')
    debit_col = required(h, ['DEBIT'], 'Settlement statement')
    comments_col = h.get('COMMENTS')
    start_row = header_row + 1
    # Add working fields at the end; do not overwrite original statement columns.
    extras = ['TID', 'SENDER TXN ID', 'RECEIVER TXN ID', 'MATCHED LR SEND TXN ID', 'REPORT AMOUNT', 'AMOUNT DIFFERENCE', 'MATCH STATUS']
    start_col = ws.max_column + 1
    existing = {str(c.value).strip().upper(): c.column for c in ws[header_row] if c.value}
    cols = {}
    for i, name in enumerate(extras):
        col = existing.get(name, start_col + i)
        cols[name] = col
        ws.cell(header_row, col).value = name
    summary = defaultdict(lambda: {'debit': Decimal('0'), 'credit': Decimal('0'), 'debit_rows': 0, 'credit_rows': 0, 'tids': set(), 'amount_variance': Decimal('0'), 'unmatched_rows': 0, 'mismatch_rows': 0})
    exceptions = []
    for row in range(start_row, ws.max_row + 1):
        narr = ws.cell(row, narration_col).value
        comm = ws.cell(row, comments_col).value if comments_col else None
        if narr is None and comm is None and ws.cell(row, credit_col).value is None and ws.cell(row, debit_col).value is None: continue
        tid = extract_tid_from_known(narr, comm, known_tids=known_tids)
        cr = num(ws.cell(row, credit_col).value); dr = num(ws.cell(row, debit_col).value)
        side = 'DEBIT' if dr != 0 else ('CREDIT' if cr != 0 else '')
        sender_id = receiver_id = matched_key = report_amt = None
        status = 'NO AMOUNT SIDE' if not side else 'TID NOT FOUND' if not tid else 'LOOKUP NOT FOUND'
        if tid and side == 'DEBIT':
            # Debit-side TID is the receiver AG transaction reference; map to LR_SEND_TXN_ID.
            found = recv_by_ag.get(tid)
            if found:
                matched_key, report_amt = found
                sender_id = matched_key
                status = 'MATCHED' if dr == num(report_amt) else 'AMOUNT MISMATCH'
        elif tid and side == 'CREDIT':
            # Credit-side TID is the sender AG transaction reference; map to LR_SEND_TXN_ID.
            found = send_by_ag.get(tid)
            if found:
                matched_key, report_amt = found
                receiver_id = matched_key
                status = 'MATCHED' if cr == num(report_amt) else 'AMOUNT MISMATCH'
        diff = (dr if side == 'DEBIT' else cr) - num(report_amt) if report_amt is not None else None
        vals = {'TID': tid or None, 'SENDER TXN ID': sender_id, 'RECEIVER TXN ID': receiver_id,
                'MATCHED LR SEND TXN ID': matched_key, 'REPORT AMOUNT': float(num(report_amt)) if report_amt is not None else None,
                'AMOUNT DIFFERENCE': float(diff) if diff is not None else None, 'MATCH STATUS': status}
        for name, value in vals.items(): ws.cell(row, cols[name]).value = value
        # Matched rows group by LR transaction ID. Unmatched rows stay visible under their TID.
        group_key = matched_key if matched_key else (f'UNMATCHED TID: {tid}' if tid else f'NO TID - ROW {row}')
        x = summary[group_key]
        if tid: x['tids'].add(tid)
        if side == 'DEBIT':
            x['debit'] += dr; x['debit_rows'] += 1
        elif side == 'CREDIT':
            x['credit'] += cr; x['credit_rows'] += 1
        if report_amt is not None and diff is not None and diff != 0:
            x['amount_variance'] += abs(diff)
            x['mismatch_rows'] += 1
        if not matched_key:
            x['unmatched_rows'] += 1
        if status != 'MATCHED': exceptions.append([row, tid, side, float(dr if side=='DEBIT' else cr), matched_key, status, narr])

    # Create/update summary and exception tabs.
    for name in ['Reconciliation_Summary', 'Exceptions']:
        if name in stwb.sheetnames: del stwb[name]
    sm = stwb.create_sheet('Reconciliation_Summary')
    headers = ['RECONCILIATION KEY', 'TID(S)', 'TOTAL DEBIT', 'TOTAL CREDIT', 'NET DIFFERENCE (CREDIT - DEBIT)', 'AMOUNT VARIANCE', 'OUTSTANDING AMOUNT', 'DEBIT ROWS', 'CREDIT ROWS', 'STATUS']
    sm.append(headers)
    outstanding_rows = []
    balanced_count = 0
    for key, x in sorted(summary.items()):
        net = x['credit'] - x['debit']
        unmatched_exposure = (x['debit'] + x['credit']) if x['unmatched_rows'] else Decimal('0')
        outstanding = max(abs(net), x['amount_variance'], unmatched_exposure)
        is_balanced = bool(x['debit_rows'] and x['credit_rows'] and net == 0 and x['amount_variance'] == 0 and x['unmatched_rows'] == 0)
        state = 'RECONCILED' if is_balanced else ('AMOUNT MISMATCH' if x['mismatch_rows'] else 'OUTSTANDING')
        if is_balanced: balanced_count += 1
        tids = ', '.join(sorted(x['tids']))
        sm.append([key, tids, float(x['debit']), float(x['credit']), float(net), float(x['amount_variance']), float(outstanding), x['debit_rows'], x['credit_rows'], state])
        if not is_balanced:
            outstanding_rows.append([key, tids, float(x['debit']), float(x['credit']), float(net), float(outstanding), state])
    style_header(sm)
    for col, width in enumerate([28,28,16,16,30,20,22,14,14,20],1): sm.column_dimensions[get_column_letter(col)].width = width
    sm.auto_filter.ref = sm.dimensions
    # Filter-ready pivot-style list of non-zero / unreconciled transaction IDs.
    ot = stwb.create_sheet('Outstanding_TIDs')
    ot.append(['RECONCILIATION KEY', 'TID(S)', 'TOTAL DEBIT', 'TOTAL CREDIT', 'NET DIFFERENCE', 'OUTSTANDING AMOUNT', 'STATUS'])
    for item in outstanding_rows: ot.append(item)
    style_header(ot)
    for col, width in enumerate([28,28,16,16,20,22,20],1): ot.column_dimensions[get_column_letter(col)].width = width
    ex = stwb.create_sheet('Exceptions')
    ex.append(['STATEMENT ROW', 'TID', 'SIDE', 'STATEMENT AMOUNT', 'LR_SEND_TXN_ID', 'EXCEPTION', 'NARRATION'])
    for item in exceptions: ex.append(item)
    style_header(ex)
    for col, width in enumerate([15,16,12,20,20,22,75],1): ex.column_dimensions[get_column_letter(col)].width = width
    # Style working headers and widths.
    for name, col in cols.items():
        c = ws.cell(header_row, col); c.fill = PatternFill('solid', fgColor='117ABF'); c.font = Font(color='FFFFFF', bold=True)
        ws.column_dimensions[get_column_letter(col)].width = max(18, len(name)+3)
    ws.freeze_panes = f'A{start_row}'
    stwb.save(out_path)
    return len(summary), len(exceptions), balanced_count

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
        tk.Button(root, text='PROCESS & SAVE OUTPUT', command=self.run, bg='#117ABF', fg='white', font=('Segoe UI', 11, 'bold'), padx=18, pady=9).pack(pady=8)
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
        try:
            self.status.set('Processing... please wait.'); self.root.update_idletasks()
            groups, exc, balanced = process(vals['send'], vals['receive'], vals['statement'], out)
            self.status.set(f'Completed. Groups: {groups} | Balanced groups: {balanced} | Exceptions: {exc}')
            messagebox.showinfo('Completed', f'Output saved:\n{out}\n\nTransaction groups: {groups}\nBalanced groups: {balanced}\nExceptions: {exc}')
        except Exception as e:
            self.status.set('Processing failed. See error details.')
            messagebox.showerror('Processing error', f'{e}\n\n{traceback.format_exc()}')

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
