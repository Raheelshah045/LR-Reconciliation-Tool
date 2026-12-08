"""Synthetic end-to-end regression test for LR reconciliation business mapping."""
import os
import tempfile
import sys
import subprocess
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from openpyxl import Workbook, load_workbook
from lr_reconciliation_tool import process


def make_book(path, rows):
    wb = Workbook()
    ws = wb.active
    for row in rows:
        ws.append(row)
    wb.save(path)


def main():
    exe_path = sys.argv[1] if len(sys.argv) > 1 else None
    with tempfile.TemporaryDirectory() as tmp:
        send_path = os.path.join(tmp, "send.xlsx")
        receive_path = os.path.join(tmp, "receive.xlsx")
        statement_path = os.path.join(tmp, "statement.xlsx")
        output_path = os.path.join(tmp, "output.xlsx")

        make_book(send_path, [
            ["LR_SEND_TXN_ID", "AG_SEND_TXN_ID", "LR_AMOUNT"],
            ["LR001", "11111111111", 100.00],
        ])
        make_book(receive_path, [
            ["LR_SEND_TXN_ID", "AG_RECV_TXN_ID", "LR_AMOUNT"],
            ["LR001", "22222222222", 100.00],
        ])
        make_book(statement_path, [
            ["NARRATION", "CREDIT", "DEBIT", "COMMENTS"],
            ["IBFT settlement processed - ref 22222222222 - batch posted successfully", None, 100.00, None],
            ["Customer transfer accepted / reference 11111111111 / settlement complete", 100.00, None, None],
            ["Other bank credit narration 33333333333 end of transaction", 25.00, None, None],
        ])

        groups, exceptions, balanced = process(
            send_path, receive_path, statement_path, output_path
        )
        assert (groups, exceptions, balanced) == (2, 1, 1), (
            f"Unexpected totals: groups={groups}, exceptions={exceptions}, balanced={balanced}"
        )

        out = load_workbook(output_path, data_only=True)
        raw = out[out.sheetnames[0]]
        headers = {str(c.value).strip().upper(): c.column for c in raw[1] if c.value}
        assert raw.cell(2, headers["SENDER TXN ID"]).value == "LR001"
        assert raw.cell(3, headers["RECEIVER TXN ID"]).value == "LR001"
        assert raw.cell(2, headers["MATCH STATUS"]).value == "MATCHED"
        assert raw.cell(3, headers["MATCH STATUS"]).value == "MATCHED"
        assert raw.cell(4, headers["MATCH STATUS"]).value == "LOOKUP NOT FOUND"
        assert raw.cell(2, headers["AMOUNT DIFFERENCE"]).value == 0
        assert raw.cell(3, headers["AMOUNT DIFFERENCE"]).value == 0

        send_out = out["Send_Report"]
        receive_out = out["Receive_Report"]
        assert send_out["B2"].value == "22222222222", "Send lookup must return Receive AG_RECV_TXN_ID"
        assert receive_out["M2"].value == "11111111111", "Receive M lookup must return original Send AG_SEND_TXN_ID"

        summary = out["Reconciliation_Summary"]
        assert summary["J2"].value == "RECONCILED"
        assert summary["A3"].value == "UNMATCHED TID: 33333333333"
        assert summary["G3"].value == 25
        outstanding = out["Outstanding_TIDs"]
        assert outstanding.max_row == 2
        assert outstanding["B2"].value == "33333333333"
        assert outstanding["F2"].value == 25
        exception_sheet = out["Exceptions"]
        assert exception_sheet.max_row == 2
        assert exception_sheet["F2"].value == "LOOKUP NOT FOUND"

        print("PASS: Send/Receive exact-match lookups")
        print("PASS: debit maps to sender LR transaction ID")
        print("PASS: credit maps to receiver LR transaction ID")
        print("PASS: amount differences and balanced summary")
        print("PASS: TID is extracted from the middle of narration without a TID label")
        print("PASS: unmatched TID and amount appear in Outstanding_TIDs")
        print("PASS: zero-balance reconciled groups are excluded from Outstanding_TIDs")

        if exe_path:
            exe_output = os.path.join(tmp, "frozen_exe_output.xlsx")
            ok_marker = exe_output + ".selftest-ok"
            error_file = exe_output + ".selftest-error.txt"
            result = subprocess.run(
                [exe_path, "--self-test-reconciliation", send_path, receive_path, statement_path, exe_output],
                timeout=90,
                check=False
            )
            if not os.path.exists(ok_marker):
                details = open(error_file, encoding="utf-8").read() if os.path.exists(error_file) else f"Exit code: {result.returncode}"
                raise AssertionError("Frozen EXE end-to-end reconciliation failed: " + details)
            frozen = load_workbook(exe_output, data_only=True)
            assert frozen["Outstanding_TIDs"].max_row == 2
            assert frozen["Outstanding_TIDs"]["F2"].value == 25
            print("PASS: frozen Windows EXE completed full reconciliation and generated outstanding TID summary")


if __name__ == "__main__":
    main()
