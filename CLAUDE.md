# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What This Is

VBA macro modules for an Excel-based SAP Accounts Receivable automation tool. The macros run inside an Excel workbook (not standalone) and automate SAP GUI scripting, data import, filtering, and Outlook email generation.

## No Build System

These are `.bas` files imported into an Excel workbook's VBA editor (Alt+F11). There is no compiler, test runner, or linter. Changes are made in the VBA IDE or by editing `.bas` files and re-importing them into the workbook.

## Architecture

Two parallel pipelines share the same destination sheet (`"0001"`) but use different SAP reports and column widths:

| Pipeline | SAP Report | Columns | Entry Point |
|---|---|---|---|
| V1 (Payment) | `ZDSO_PMT_REP` | A:N (14) | `Masterall_Report()` |
| V2 (Aging) | `ZRFARDUEITEM_02` | A:BD (56) | `Masterversion2()` |

Email sending is independent of which pipeline ran: `Master_Email_sender()`.

**Data flow:**
```
Sheet "0001" cells A3:D3 (params)
    → ISP.bas: SAP GUI automation → exports to C:\temp\
    → Coloring.bas: imports newest *.xls* from C:\temp\ ("DATA" sheet) → sheet "0001" row 4+
    → Coloring.bas: delete rows where column K ≠ "OPEN"
    → Email.bas: reads "0001" + sheet "Emails" → Outlook .Display (not auto-send)
    → Email.bas: color_row() marks sent rows light red, timestamps column N
```

## Key Sheet Structure

**Sheet `"0001"`** — main data sheet:
- Row 3: parameter inputs — A3=company code, B3=date low, C3=date high, D3=fiscal year
- Row 4: header row (colored yellow after import)
- Row 5+: data rows

**Sheet `"Emails"`** — recipient lookup:
- Column A: company code
- Column B: recipient email address

## Column Mappings (Sheet "0001", used by Email.bas)

| Col | Field |
|---|---|
| E | Company code |
| F | Business partner name |
| J | Invoice number |
| K | Status (filter: keep only "OPEN") |
| N | Email timestamp (written by `color_row()`) |
| R | Posting date |
| S | Days past due |
| T | Net due date |
| U | Amount |
| V | Currency |

## Sender Address Mapping (Email.bas)

`GetSenderByCompanyCode()` reads `A3` and sets `.SentOnBehalfOfName` on every email. Requires the Outlook profile to have send-as/delegate permission for the address. Returns `""` (no sender override) if the code is not in the list.

| Company Code(s) | Sender |
|---|---|
| 0086, 0087 | ar.ksa@sap.com |
| 0284, 0285, 0390 | ar.southafrica@sap.com |
| 0340 | ar.egypt@sap.com |
| 0434, 0323 | ar.om.bh@sap.com |
| 0088 | ar.uae@sap.com |
| 0400 | ar.400@sap.com |
| 0202, 0377 | ar.africa@sap.com |
| 0394 | ar.morocco@sap.com |
| 0001 | ar.volume.globalcc@sap.com |

## Outlook Launch Behaviour

Both email subs use `GetObject` first to reuse a running Outlook instance. If Outlook is closed, `CreateObject` launches it and waits 5 seconds before creating emails. If 5 seconds is insufficient on a slow machine, increase `TimeValue("00:00:05")`.

## Known Hardcoded Values to Watch

- `ISP.bas` line 140: year `"2026"` for `ZRFARDUEITEM_02` — must be updated each year or made dynamic
- SAP layouts: `"/TEAM ARIBA"` (v1) and `"/001AGING"` (v2) — environment-specific
- Export path: `C:\temp\` — must exist on the machine running the macros
- Source sheet name in temp files: `"DATA"` — must match SAP export sheet name
