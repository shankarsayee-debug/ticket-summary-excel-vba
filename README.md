# Ticket Summary Excel Macro (VBA)

An Excel VBA automation that converts a monthly ticket export into a formatted summary sheet with client, ticket-owner, and issue-type breakdowns.

## Features

- **Tickets by Client and Issue Type** — cross-tabulation with row totals and grand totals.
- **Tickets by Ticket Owner** — ranked owner counts and a column chart.
- **Tickets by Issue Type** — a bar chart showing the distribution of ticket categories.
- **Flexible input layout** — locates the source columns by header name instead of fixed column positions.
- **Data handling** — ignores blank ticket IDs, groups blank client/owner values, and classifies unrecognised issue reasons as `Others`.
- **Formatting** — applies readable headers, totals, borders, column widths, and conditional formatting.

## Expected source headers

The macro looks for these column names:

- `Ticket Id` (required to identify the source sheet and count tickets)
- `Ticket Owner`
- `Client Name`
- `Issue Reason`
- `Created Time (Ticket)` (optional; used to display the ticket date range)

The issue categories are: Bank Config Bug, Batch Status, Feature Bug, File Rejection, NSF/OD, Others, Product Question, and User Access.

## Requirements

- Microsoft Excel desktop with VBA/macros enabled.
- A workbook containing the monthly ticket export.
- The source headers listed above (the created-time column is optional).

## Installation and usage

1. Download `Ticket_Summary_Excel_Macro.bas` from this repository.
2. Open the ticket-export workbook in Excel.
3. Press **Alt + F11** to open the Visual Basic Editor.
4. Choose **File → Import File…** and select the downloaded `.bas` module.
5. Return to Excel and press **Alt + F8**.
6. Select **CreateTicketSummary** and click **Run**.

The macro creates (or replaces) a worksheet named **Summary** in the active workbook. Save a copy of your source workbook before running it.

## Repository structure

```text
ticket-summary-excel-vba/
├── Ticket_Summary_Excel_Macro.bas
├── README.md
└── LICENSE
```

## Notes

- The macro operates on the active workbook.
- It replaces an existing worksheet named `Summary`.
- Only run VBA macros from sources you trust. Review the code before enabling macros.
- This project is provided as-is; validate the output against your source export before using it for operational reporting.

## License

MIT — see [LICENSE](LICENSE).
