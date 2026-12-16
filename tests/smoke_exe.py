import argparse
import os
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import Workbook, load_workbook
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import lr_reconciliation_tool as tool


def make_workbooks(folder, credit_amount=250.50, receive_rows=None, statement_rows=None):
    folder = Path(folder)
    send_path = folder / "send.xlsx"
    receive_path = folder / "receive.xlsx"
    statement_path = folder / "statement.xlsx"
    output_path = folder / "output.xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = "Send"
    ws.append(["LR_SEND_TXN_ID", "AG_SEND_TXN_ID", "LR_AMOUNT"])
    ws.append(["LR001", "TXNCR-10001", 250.50])
    wb.save(send_path)

    wb = Workbook()
    ws = wb.active
    ws.title = "Receive"
    ws.append(["LR_SEND_TXN_ID", "AG_RECV_TXN_ID", "LR_AMOUNT"])
    for row in (receive_rows or [["LR001", "TIDDB-20002", 250.50]]):
        ws.append(row)
    wb.save(receive_path)

    wb = Workbook()
    ws = wb.active
    ws.title = "Settlement"
    ws.append(["DATE", "NARRATION", "DEBIT", "CREDIT", "COMMENTS"])
    if statement_rows is None:
        statement_rows = [
            ["2026-12-01", "Settlement reference TXNCR-10001", 0, credit_amount, ""],
            ["2026-12-01", "random narration TIDDB-20002 in the middle", 250.50, 0, ""],
        ]
    for row in statement_rows:
        ws.append(row)
    wb.save(statement_path)
    return send_path, receive_path, statement_path, output_path


def run_tool(executable, paths):
    send_path, receive_path, statement_path, output_path = paths
    if executable:
        command = [
            str(executable), "--self-test-reconciliation",
            str(send_path), str(receive_path), str(statement_path), str(output_path)
        ]
        result = subprocess.run(command, capture_output=True, text=True, timeout=90)
        if result.returncode != 0:
            error_file = Path(str(output_path) + ".selftest-error.txt")
            detail = error_file.read_text(encoding="utf-8") if error_file.exists() else result.stderr
            raise AssertionError("Frozen EXE reconciliation failed: " + detail)
    else:
        from lr_reconciliation_tool import process
        process(str(send_path), str(receive_path), str(statement_path), str(output_path))
    if not output_path.exists():
        raise AssertionError("The reconciliation output workbook was not created.")
    return load_workbook(output_path, data_only=True)


def assert_balanced_output(wb):
    expected = ["Settlement", "Send_Report", "Receive_Report", "Summary", "Reconciled"]
    if wb.sheetnames != expected:
        raise AssertionError(f"Expected five normal output sheets {expected}, got {wb.sheetnames}")
    statement = wb["Settlement"]
    headers = {str(cell.value).upper(): cell.column for cell in statement[1] if cell.value is not None}
    if headers["SENDER ID"] != headers["DEBIT"] + 1:
        raise AssertionError("SENDER ID is not immediately after DEBIT.")
    if headers["RECEIVER ID"] != headers["CREDIT"] + 1:
        raise AssertionError("RECEIVER ID is not immediately after CREDIT.")
    if statement.cell(2, headers["DEBIT"]).value != 250.50:
        raise AssertionError("Debit row was not sorted before Credit rows.")
    if statement.cell(3, headers["CREDIT"]).value != 250.50:
        raise AssertionError("Credit row is missing after Debit rows.")
    if statement.cell(2, headers["SENDER ID"]).value != "LR001":
        raise AssertionError("Debit Sender ID lookup is incorrect.")
    if statement.cell(3, headers["RECEIVER ID"]).value != "LR001":
        raise AssertionError("Credit Receiver ID lookup is incorrect.")
    if wb["Summary"].max_row != 1:
        raise AssertionError("A fully reconciled group must not appear in Summary.")
    if wb["Reconciled"].max_row != 2:
        raise AssertionError("The balanced group is missing from Reconciled.")


def test_indexed_tid_matcher():
    references = [f"TXN{number:09d}" for number in range(1, 3001)]
    matcher = tool.TidMatcher(references)
    for number in (1, 77, 1499, 3000):
        expected = f"TXN{number:09d}"
        actual, issue = tool.locate_known_tid(
            (f"settlement narration contains {expected} in the middle", ""),
            references,
            matcher,
        )
        assert actual == expected and not issue, (expected, actual, issue)
    actual, issue = tool.locate_known_tid(
        ("no matching transaction reference here", ""), references, matcher
    )
    assert not actual and issue == "TID NOT FOUND"


def main():
    test_indexed_tid_matcher()
    parser = argparse.ArgumentParser()
    parser.add_argument("--exe", help="Path to the frozen Windows executable; omit to test Python source.")
    args = parser.parse_args()
    executable = Path(args.exe) if args.exe else None

    with tempfile.TemporaryDirectory(prefix="lr_recon_test_") as temp:
        root = Path(temp)

        # Input-format detection: CSV text intake and rejection of non-Excel ZIPs.
        csv_path = root / "bank_export.csv"
        csv_path.write_text("DATE,NARRATION,DEBIT,CREDIT\n2026-12-01,Test,10,0\n", encoding="utf-8-sig")
        csv_wb = tool.load_input_workbook(str(csv_path))
        assert csv_wb.active.max_row == 2 and csv_wb.active.cell(2, 3).value == "10"
        csv_wb.close()

        fake_xlsx = root / "misnamed.xlsx"
        with ZipFile(fake_xlsx, "w") as archive:
            archive.writestr("readme.txt", "not an Excel workbook")
        try:
            tool.load_input_workbook(str(fake_xlsx))
        except ValueError as exc:
            assert "does not contain the required Excel workbook parts" in str(exc)
        else:
            raise AssertionError("A non-Excel ZIP was accepted as an XLSX workbook.")

        # Test 1: no-label TID extraction, exact amount matching, debit-first sorting and five tabs.
        case = root / "balanced"
        case.mkdir()
        paths = make_workbooks(case)
        wb = run_tool(executable, paths)
        assert_balanced_output(wb)
        wb.close()

        # Test 1A: formatting-only cells far below real data must not make
        # the frozen application scan/copy tens of thousands of empty rows.
        case = root / "inflated_dimensions"
        case.mkdir()
        paths = make_workbooks(case)
        from openpyxl.styles import PatternFill
        for workbook_path in paths[:3]:
            formatted = load_workbook(workbook_path)
            formatted.active.cell(100000, 20).fill = PatternFill("solid", fgColor="EEEEEE")
            formatted.save(workbook_path)
            formatted.close()
        wb = run_tool(executable, paths)
        assert_balanced_output(wb)
        wb.close()

        # Test 1B: report headers may have title rows and common spacing/label variants.
        case = root / "header_variants"
        case.mkdir()
        paths = make_workbooks(case)
        for report_path in (paths[0], paths[1]):
            report_wb = load_workbook(report_path)
            report_ws = report_wb.active
            report_ws.insert_rows(1, 2)
            for cell in report_ws[3]:
                if str(cell.value).strip().upper() == "LR_AMOUNT":
                    cell.value = "LR Amount (PKR)"
                elif str(cell.value).strip().upper() == "LR_SEND_TXN_ID":
                    cell.value = "LR Send Txn ID"
                elif str(cell.value).strip().upper() in ("AG_SEND_TXN_ID", "AG_RECV_TXN_ID"):
                    cell.value = str(cell.value).replace("_", " ")
            report_wb.save(report_path)
            report_wb.close()
        wb = run_tool(executable, paths)
        assert_balanced_output(wb)
        wb.close()

        # Test 2: non-zero amount difference must be in Summary, never Reconciled.
        case = root / "mismatch"
        case.mkdir()
        paths = make_workbooks(case, credit_amount=251.00)
        wb = run_tool(executable, paths)
        if wb["Summary"].max_row != 2 or wb["Reconciled"].max_row != 1:
            raise AssertionError("Amount mismatch was not separated into Summary.")
        if wb["Summary"].cell(2, 10).value != "AMOUNT MISMATCH":
            raise AssertionError("Amount mismatch status is incorrect.")
        wb.close()

        # Test 3: a random unlabelled number must not be guessed as a TID.
        case = root / "unknown_number"
        case.mkdir()
        rows = [["2026-12-01", "payment transfer 123456789012", 25, 0, ""]]
        paths = make_workbooks(case, statement_rows=rows)
        wb = run_tool(executable, paths)
        statement = wb["Settlement"]
        headers = {str(cell.value).upper(): cell.column for cell in statement[1] if cell.value is not None}
        if statement.cell(2, headers["MATCH STATUS"]).value != "TID NOT FOUND":
            raise AssertionError("Unknown number was incorrectly treated as a TID.")
        if "Exceptions" in wb.sheetnames:
            raise AssertionError("A separate Exceptions tab should not be created for an isolated case.")
        wb.close()

        # Test 4: material duplicate-reference ambiguity creates a conditional Exceptions tab.
        case = root / "ambiguous"
        case.mkdir()
        duplicate_receives = [
            ["LR001", "TIDDB-20002", 250.50],
            ["LR002", "TIDDB-20002", 250.50],
        ]
        rows = [
            ["2026-12-01", f"debit row {i} TIDDB-20002", 10, 0, ""]
            for i in range(5)
        ]
        paths = make_workbooks(case, receive_rows=duplicate_receives, statement_rows=rows)
        wb = run_tool(executable, paths)
        if "Exceptions" not in wb.sheetnames:
            raise AssertionError("Material ambiguity did not create the conditional Exceptions tab.")
        if wb["Exceptions"].max_row != 6:
            raise AssertionError("The Exceptions tab does not contain all ambiguous rows.")
        wb.close()

    print("PASS: balanced, mismatch, no-guess TID extraction, conditional ambiguity and workbook layout.")


if __name__ == "__main__":
    main()
