# LR Reconciliation Tool

A lightweight Windows desktop utility for reconciling LR Send, LR Receive and settlement-statement Excel data. Processing is performed locally; transaction data is not uploaded to a server.

The project is packaged as a **standalone Windows EXE**. Python is required only on the build computer/CI runner, not on the target computer.

## Input workbooks

Select these three files:

1. LR Send Report
2. LR Receive Report
3. Raw Settlement Statement

Supported formats: .xls, .xlsb, .xlsx, .xlsm.

The first worksheet of each LR report is used. LR report headers are detected within the first 30 rows, so title/blank rows above the table are allowed. Header matching ignores spaces, underscores and punctuation. The amount column accepts LR_AMOUNT, LR AMOUNT, LR AMT and the documented LR transaction-amount variants. The statement header is detected in the first 20 rows and must contain NARRATION, DEBIT and CREDIT. COMMENTS is optional.

## Core matching logic

The common link between the two LR reports is LR_SEND_TXN_ID.

### 1. Prepare the report-side reference indexes

For each LR Send row, use its LR_SEND_TXN_ID to look up the matching Receive row's AG_RECV_TXN_ID.

For each LR Receive row, use its LR_SEND_TXN_ID to look up the matching Send row's AG_SEND_TXN_ID. The result is written to column M of the output Receive Report.

The output Send Report's AG_SEND_TXN_ID is populated from the matching Receive Report AG_RECV_TXN_ID only when the LR key resolves to one unique value. Conflicting values are left blank rather than selecting the first record. The Receive Report column-M lookup follows the same unique-value rule.

### 2. Identify TID / transaction reference in narration

The tool builds its reference lists from:
- Send Report: AG_SEND_TXN_ID
- Receive Report: AG_RECV_TXN_ID

It searches both NARRATION and COMMENTS. A reference can be anywhere in the text; it does not need a TID or TXN label. Spaces and punctuation between characters are tolerated, and comparison is case-insensitive for alphanumeric references.

The search is side-aware:
- Debit row → search only Receive Report AG_RECV_TXN_ID values.
- Credit row → search only Send Report AG_SEND_TXN_ID values.

This prevents unrelated numeric values such as amounts, dates, account numbers or other references from being selected as TIDs. The tool does not pick an arbitrary 9–16 digit number as a TID. If no known reference is found, an explicitly labelled TID, TXN, TRANSACTION, REF or REFERENCE value may be retained as an unmatched reference.

If more than one known report reference is found in the same statement row, the row is marked AMBIGUOUS TID; the tool does not guess which one is correct.

### 3. Debit-side matching

A Debit-side reference is looked up in Receive Report AG_RECV_TXN_ID.

    Statement TID = Receive_Report[AG_RECV_TXN_ID]
    Matched LR ID = Receive_Report[LR_SEND_TXN_ID]
    Report amount = Receive_Report[LR_AMOUNT]
    Sender ID = Matched LR ID

### 4. Credit-side matching

A Credit-side reference is looked up in Send Report AG_SEND_TXN_ID.

    Statement TID = Send_Report[AG_SEND_TXN_ID]
    Matched LR ID = Send_Report[LR_SEND_TXN_ID]
    Report amount = Send_Report[LR_AMOUNT]
    Receiver ID = Matched LR ID

If one AG reference points to multiple different LR-ID/amount combinations, the row is marked AMBIGUOUS REPORT ID. Duplicate records that resolve to the same LR ID and same amount do not create a false conflict.

### 5. Exact amount validation

For each matched statement row:

    AMOUNT DIFFERENCE = STATEMENT SIDE AMOUNT - LR_REPORT_AMOUNT

The row is amount-matched only when the transaction reference matches and AMOUNT DIFFERENCE equals zero.

No tolerance is applied. Amounts are compared using Python Decimal, not binary floating-point arithmetic. Commas in formatted amounts are removed before conversion.

Row statuses include:
- MATCHED — known reference and exact amount match.
- AMOUNT MISMATCH — known reference but amount difference is non-zero.
- LOOKUP NOT FOUND — reference exists but no side-specific report lookup exists.
- TID NOT FOUND — no known or explicitly labelled reference could be extracted.
- AMBIGUOUS TID — multiple known references appear in the same row.
- AMBIGUOUS REPORT ID — one reference maps to multiple different report records.
- NO AMOUNT SIDE — both Debit and Credit are blank/zero.

## Statement arrangement

The statement data is arranged without blank separator rows:
1. All Debit rows first.
2. All Credit rows second.
3. Rows with no non-zero amount side last.

The original order is retained within each group. SENDER ID is inserted immediately after the Debit column, and RECEIVER ID immediately after the Credit column. Additional working columns show the extracted TID, matched LR ID, report amount, amount difference and row status.

## Group-level reconciliation

Statement rows with a valid report match are grouped by LR_SEND_TXN_ID. Unmatched rows remain separate so they cannot accidentally offset a valid transaction group.

For each group, define:
- D = total statement Debit.
- C = total statement Credit.
- V = sum of absolute non-zero amount differences for rows with a report amount.
- U = total Debit plus total Credit for the group when it contains an unmatched row; otherwise zero.

Formulas:

    NET DIFFERENCE = C - D

    AMOUNT VARIANCE = SUM(ABS(AMOUNT DIFFERENCE))
                      for matched rows where AMOUNT DIFFERENCE != 0

    OUTSTANDING AMOUNT = MAX(ABS(NET DIFFERENCE),
                             AMOUNT VARIANCE,
                             UNMATCHED EXPOSURE)

    UNMATCHED EXPOSURE = D + C, if the group contains an unmatched row
                         0,     otherwise

A group is moved to Reconciled only if every condition below is true:

    At least one Debit row exists
    AND at least one Credit row exists
    AND NET DIFFERENCE = 0
    AND AMOUNT VARIANCE = 0
    AND there are no unmatched rows

Every other group is placed in Summary. A zero net balance by itself is not enough to mark a transaction reconciled.

## Output workbook

The normal output contains five worksheets:

| Worksheet | Contents |
|---|---|
| Original settlement statement | Statement rows arranged Debit-first/Credit-second, with Sender ID, Receiver ID and reconciliation working columns |
| Send_Report | Copy of the LR Send Report with the Receive-side lookup applied |
| Receive_Report | Copy of the LR Receive Report with Send AG_SEND_TXN_ID populated in column M |
| Summary | Only non-reconciled groups, including non-zero differences, missing matches and outstanding items |
| Reconciled | Only groups that satisfy all reconciliation conditions and have zero outstanding amount |

### Conditional Exceptions worksheet

An Exceptions worksheet is not created for normal isolated cases. If ambiguous rows reach the materiality threshold (at least 5 rows and at least 2% of statement data rows, whichever is higher), an additional Exceptions worksheet is created to show those ambiguous rows for investigation.

Ambiguous/unmatched rows are also reflected in the statement's MATCH STATUS and in Summary; they are never silently marked reconciled.

## Build the standalone EXE

Every source update is regression-tested and packaged by the Windows GitHub Actions workflow before the EXE artifact is used.

The GitHub Actions Windows build packages the application with PyInstaller. The target computer does not need Python or pip installed.

The application keeps runtime dependencies focused on Excel handling and the standard Python GUI/runtime libraries. The EXE is built on the Windows runner because a Windows executable must be packaged on Windows.

## Important accuracy note

The tool deliberately avoids guessing when a row contains multiple possible references or when a report reference maps to conflicting records. A reconciliation result is only as reliable as the source identifiers and amounts supplied in the three workbooks. Before using results for posting or accounting decisions, review all rows/groups in Summary and any conditionally generated Exceptions worksheet.


## Release build verification

The Windows release workflow validates the packaged executable against real `.xls` and `.xlsb` fixtures plus generated `.xlsx` and `.xlsm` workbooks, then runs the end-to-end reconciliation regression suite before publishing the artifact.
