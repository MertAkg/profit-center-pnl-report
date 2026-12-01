# Profit Center P&L Report

🇬🇧 **English** · 🇹🇷 [Türkçe](README.tr.md)

A web application that loads accounting transactions exported from an ERP (SAP) via Excel and turns them into a **profitability (P&L) report by profit center**. Data is versioned per period, managers only see the profit centers they're responsible for, and every figure drills down to the underlying journal entries in one click.

![ASP.NET](https://img.shields.io/badge/ASP.NET%20Web%20Forms-512BD4?logo=dotnet&logoColor=white)
![C#](https://img.shields.io/badge/C%23-239120?logo=csharp&logoColor=white)
![SQL Server](https://img.shields.io/badge/SQL%20Server-CC2927?logo=microsoftsqlserver&logoColor=white)
![JavaScript](https://img.shields.io/badge/JavaScript-F7DF1E?logo=javascript&logoColor=black)
![AG Grid](https://img.shields.io/badge/AG%20Grid-Community-0f5bb5)
![SheetJS](https://img.shields.io/badge/SheetJS-Excel-217346)

> **Note:** This repository is an **anonymized** version of work built for a corporate client. Company, people, profit center and amount data have been removed, and account mappings have been replaced with sample values. All data in the demo is synthetic. The user interface and code comments are in Turkish.

**🔗 Live demo** (no database required; runs on synthetic data):
- [Viewer page](https://mertakg.github.io/profit-center-pnl-report/demo/): explore the report, expand main accounts, and click a cell to drill down to the transactions.
- [Data upload page](https://mertakg.github.io/profit-center-pnl-report/demo/veri-yukleme.html): download the [sample Excel file](https://mertakg.github.io/profit-center-pnl-report/demo/ornek-hareketler.xlsx) and load it with **Excel İçe Aktar** (Import Excel). Re-uploading the same period increases the version, and ticking *Final* locks the period. Uploaded data is kept only in the browser tab.

![Summary report](docs/ozet-rapor.png)

## The Problem

<!-- TODO (Mert): Describe the previous state and the gain with your own numbers. E.g.:
     "The finance team merged reports for N profit centers by hand in Excel every month (~X hours).
      Uploading now takes a few minutes, and M managers view the report themselves." -->

In companies with many profit centers (branches, sites, facilities), the monthly profitability report is usually prepared like this: a transaction dump is pulled from the ERP, pivoted in Excel, grouped into main accounts by hand, and sent to each manager as a separate file. The result:

- The same manual work is repeated every month, and the process is prone to grouping errors.
- When a period's data is corrected and re-sent, it's unclear which version is current.
- Managers can't see the entries behind a figure, so every question goes back to finance.
- Files circulate by email, so there's no control over who can see which profit center.

## The Solution

Two pages:

| Page | Who uses it | What it does |
|---|---|---|
| **Data Upload** (`KarlilikRaporu_VeriYukleme.aspx`) | Finance / reporting team | Imports the Excel file, asks for the period, writes to the database, versions it, and can lock the period as *Final*. Sees the full report. |
| **Viewer** (`KarlilikRaporu_Goruntuleme.aspx`) | Profit center owners and managers | Read-only. Each user only sees the profit centers where they're defined as owner or manager. |

![Detailed report with transaction drill-down](docs/detayli-rapor.png)

![Excel import](docs/veri-yukleme.png)

## How It Works

```mermaid
flowchart LR
    A[SAP transaction export<br/>Excel] -->|parsed in browser<br/>SheetJS| B[Data Upload page]
    B -->|account code → main account<br/>mapping| B
    B -->|JSON POST| C[(SQL Server)]
    C -->|single transaction:<br/>delete period + bulk insert<br/>+ version +1| C
    C -->|filtered by permission<br/>on the server| D[Viewer page]
    D --> E[AG Grid pivot<br/>main / sub account]
    E -->|click a cell| F[Transaction detail]
    E --> G[Export to Excel]
```

### Report structure

| Row | Source |
|---|---|
| a) Normalized unit count | Sheet 2 of the Excel file: the profit center's volume (unit count) for the period |
| b) Total revenue | Main account (600-series accounts) |
| c) Raw material cost | Main account |
| d) Personnel cost | Main account |
| e) Other expenses | Main account |
| f) Depreciation | Main account |
| **g) CONTRIBUTION** | **= b + c + d + e + f** |
| h) Revenue rebates | Main account |
| i) Provision for doubtful receivables | Main account |
| **j) GROSS PROFIT** | **= g + h + i** |

Expanding a main account row shows the account codes beneath it. Clicking any cell loads the journal entries for that line, profit center and period into the detail table below.

### Key business rules

- **Account mapping (priority order):** Each sub-account code is assigned to a main account group. The lookup checks, in order:
  1. A list of special mappings: exceptions reported by the business
  2. The sub-account definition table
  3. The value stored in the database
  4. A rule based on the account code prefix (e.g. `740.01*` → Raw material)

  The special list is applied on every upload and every view, so rows previously saved under the wrong group are regrouped correctly without re-importing.
- **Sign convention:** In the ERP, revenue comes in as credit (−) and expenses as debit (+). For readability, the report multiplies all amounts by −1 (revenue positive, expenses negative). The unit count row and the raw amounts in the detail table are not affected. Calculated rows use the values shown on screen, so the formulas can be checked by eye from the report.
- **Two pivot modes:**
  - If one profit center and several periods are selected, periods become the columns (trend view).
  - If several profit centers are selected, only one period can be selected and profit centers become the columns (comparison view).
- **Versioning and locking:** When a period is re-uploaded, its old rows are deleted, the new ones are inserted, and the version number increases. The delete, the bulk insert (`SqlBulkCopy`, batches of 5,000) and the version update run in a single transaction, so nothing is left half-done on failure. A period marked *Final* is locked and can't receive new data.
- **Row-level security (server-side):** The signed-in user name is first resolved to a user Id. Then the app finds the profit centers where that user appears as *Owner*, *1st Manager* or *2nd Manager* in the profit center owners table. The filter is applied in the SQL query, so data for unauthorized profit centers never reaches the browser. A diagnostic endpoint (`?action=yetki`) helps verify the setup.

### An interesting bug that was fixed: the decimal separator

In the first version, some amounts were saved to the database **100 times too large**. The cause: the number was first converted to text using the server's Turkish culture (`16382.07` → `"16382,07"`), then parsed back with InvariantCulture, which treated the comma as a thousands separator (`1638207`). On rows with mixed signs, this could even flip the direction of a total. The fix converts numeric values without ever turning them into text. When a value really does arrive as text, both `1234.56` and `1.234,56` formats are parsed correctly (see `DCell()`).

## Tech Stack

- **Server:** ASP.NET Web Forms (single-file `.aspx` with inline C#), ADO.NET, `SqlBulkCopy`, parameterized queries
- **Database:** Microsoft SQL Server
- **Client:** Vanilla JavaScript, [AG Grid Community](https://www.ag-grid.com/) (pivot and detail grids), [SheetJS](https://sheetjs.com/) (Excel read/write)
- Endpoints return JSON from the same page via `?action=load | isletmeler | import | yetki` query parameters; no ScriptManager/WebMethod needed.

## File Structure

| Path | Contents |
|---|---|
| `src/KarlilikRaporu_VeriYukleme.aspx` | Admin page: Excel import, versioning, report |
| `src/KarlilikRaporu_Goruntuleme.aspx` | Read-only report page, filtered by permission |
| `src/web.config.example` | Sample connection string and request size settings |
| `sql/schema.sql` | Table definitions |
| `demo/index.html` | Demo of the viewer page that runs without a database |
| `demo/veri-yukleme.html` | Demo of the data upload page (import runs in browser memory) |
| `demo/mock-data.js` | Script that mimics the server endpoints (`load`, `isletmeler`, `import`) with synthetic data |
| `demo/ornek-hareketler.xlsx` | Sample of the Excel format expected for import |

## Setup

1. Create the tables with `sql/schema.sql`. The report tables are also created automatically on the first import.
2. Add the `KarlilikDb` connection string and the request size settings from `src/web.config.example` to your application's `web.config`.
3. Copy the two `.aspx` files into the application folder on IIS.
4. For the viewer page, open `?action=yetki` to check that the user and their authorized profit centers resolve correctly.
5. Upload a file in the format of `demo/ornek-hareketler.xlsx` from the data upload page.

**Expected Excel format:**
- Sheet 1: `Hesap adı` (account name, e.g. `740.01.01.01 - Hammadde kullanımı`), `Profit Center (Kâr merkezi)`, `Tarih` (date), `Hareket metni` (line text), `Fiş` (document no.), `Tutar` (amount), `Deftere nakleden` (posted by)
- Sheet 2 (`normalize`): `PROFITCENTER`, `BIRIMSAYISI` (unit count)

## Known Limitations and Ideas

- The data upload page has no role check of its own. Access must be restricted at the IIS / portal level.
- The account mapping list lives in client code. Moving it to a table would let the finance team update it without code changes.
- The list of importable periods is hard-coded. It would be better fed from a period table.
- Libraries are loaded from a CDN. Networks without internet access need local copies.

## Developer

<!-- TODO (Mert): Clarify your role. E.g. "Analysis, development, testing and go-live" -->

**Mert Akgündüz** · [LinkedIn](https://www.linkedin.com/in/mert-akg%C3%BCnd%C3%BCz-350b02149/) · [GitHub](https://github.com/MertAkg)
