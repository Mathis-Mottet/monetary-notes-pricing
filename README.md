# Monetary Notes Pricing (VBA / SQL / Access)

Excel tool that values floating-rate monetary notes in USD, EUR and GBP every day. It loads the rate fixings into an Access database, computes the value of each note and produces a client file with a chart, ready to send by Outlook.

Academic project, BSc Applied Economics (Economics and Financial Engineering), Université Paris-Dauphine - PSL, 2026. Ranked 1st in the class.

## What it does

1. **Access database.** A settings sheet in Excel creates, fills, cleans or drops the tables with SQL queries (ADO).
2. **Daily valuation.** You choose a note and a pricing date. The code reads the fixings, applies the spread and rate resets and stores each daily value in Access. Values are always computed from the issue date, and shown from the pricing date onwards.
3. **Client file.** It contains the note terms, the daily values and a chart showing the resets. It is saved without macros and attached to an Outlook email, which opens as a draft and is never sent automatically.

## How to run it

Requires Windows with desktop Excel and the Access database engine (ACE 16). Outlook is only needed for the email. It does not run on Mac.

1. Clone the repository to a folder on your computer, not a cloud-synced one: the database must be reached through a local path. If you download the ZIP instead, right-click it, open Properties and tick Unblock before extracting.
2. Open `app/NOTE_TEMPLATE.xls` and enable macros. The database is already filled.
3. Click **PRINT**, then choose a note and a pricing date. The daily values and the chart are created in the workbook.
4. Optional: click **MAIL** to create the client file in `app/Fichiers client/` and open a draft email in Outlook. Nothing is sent automatically. The email address in the sheet is a placeholder, so replace it first.

To rebuild the database, open `app/MACROS.xls` and use its buttons to create, fill, clean or drop the tables. Both workbooks use the database in the `app/` folder. When filling, select the matching file from `app/data/`.

## Method

The notes pay no coupon: interest is added to the value of the note every day.

```
V(t) = V(t-1) × (1 + (reference rate + spread) × calendar days / basis)
```

| Item | Treatment |
|---|---|
| Reference rates | EONIA, €STR, SONIA and Fed Funds (daily fixings, 2016-2024). SOFR is also loaded, but none of the four notes uses it |
| Day count | ACT/365 for GBP, ACT/360 for USD and EUR |
| Weekends | Calendar days are counted, so a Monday value includes three days of interest |
| Resets | The latest spread and reference rate apply from each reset date, including the switch from EONIA to €STR |
| Fixing | Each day's fixing and spread apply until the next valuation date, as in the term sheets. When a fixing is missing, the last available one is used |

## Results

Values run from the issue date to 31 December 2024, except for Note D, which matured after one year.

| Note | ISIN | Terms | Issue | Final value |
|---|---|---|---|---|
| A | XS1357953725 | USD, Fed Funds + spread | Feb. 2016 | 124.94 |
| B | XS1570214780 | GBP, SONIA + spread | Mar. 2017 | 115.05 |
| C | XS1846551528 | EUR, EONIA then €STR + spread | Jan. 2020 | 106.75 |
| D | XS1652780625 | EUR, fixed -22.9 bp | Sept. 2017 | 99.77 |

Charts produced by the tool. The red points are the spread and rate resets; Note D has none. The scales differ from one chart to the next.

| Note A (USD) | Note B (GBP) |
|---|---|
| ![Value of Note A](docs/note_value_XS1357953725.png) | ![Value of Note B](docs/note_value_XS1570214780.png) |

| Note C (EUR) | Note D (EUR) |
|---|---|
| ![Value of Note C](docs/note_value_XS1846551528.png) | ![Value of Note D](docs/note_value_XS1652780625.png) |

## Limits

- **Accrual value, not a market price.** Credit risk, liquidity and discounting are not taken into account.
- **Fed Funds series.** The data holds the upper bound of the Fed target range, not the effective rate, which is slightly lower. Note A is therefore a little overvalued.
- **Calendar.** Weekends are skipped, but public holidays are treated as business days.

## Repository

```
app/               Working files: macro workbooks, Access database
  data/            Input files: rate fixings, note terms, spread and rate resets
  Fichiers client/ Where the generated client files are saved
src/               VBA code exported as text, to read it on GitHub
src/database/      Create, fill, clean and drop the Access tables
src/client-file/   Pricing, chart, client file and Outlook email
  */forms/         Code behind the user forms
docs/              Charts
```

The main pricing functions, `Fonction_prix` and `Fonction_rate`, are in [`e_Fonctions_ACCESS_tiers.bas`](src/client-file/e_Fonctions_ACCESS_tiers.bas). Code and comments are in French.

## Credits

The rate fixings, the note term sheets and the spread resets were provided by the course instructor. The term sheets are not published.
