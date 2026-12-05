# CleanCar Site Finance Dashboard


A Progressive Web App that turns one CleanCar location's site workbook into a financial statement analysis dashboard:

- **Cost of capital**: CAPM cost of equity with a pure-play beta (Hamada unlevering and relevering), yield to maturity on the site's allocated debt, target capital-structure weights for a private site, and a WACC sensitivity table.
- **Forecast and EFN**: a 1 to 5 year integrated income statement, balance sheet and cash flow statement, with external funds needed (EFN) as the balancing plug and free cash flow to the firm. Revenue is driven by unlimited passes, revenue per pass and car counts from the workbook.
- **Short-term asset management**: DSO, DIO, DPO and the cash conversion cycle for both years, gaps against Mister Car Wash (MCW) in days and dollars, and a credit-policy change scenario.
- **Data checks**: which sheets were read, balance checks, and notes on data issues (allocated balances, negative equity).

**Live app:** https://cooper1890.github.io/cleancar-dashboard/

## Privacy

The workbook is read with the browser's FileReader and parsed on the device with SheetJS. There is no server and no analytics. The page's Content-Security-Policy (`connect-src 'self'`) blocks any connection to another site, so the data cannot be sent anywhere. You can confirm this in the browser's DevTools Network tab: after the page loads, opening a workbook makes no requests. The service worker caches only the app's own files, never the workbook.

## How to use it

1. Open the live app (or run it locally, below).
2. Click **Open workbook** and choose the site workbook, for example `CleanCar - Salem - Site Financials FY2025-FY2026.xlsx`. You can also drag the file onto the page.
3. Optional: select `MCW Financials and Ratios.xlsx` at the same time to refresh the MCW benchmark. A built-in copy of the FY2025 figures is used otherwise.
4. Change any input on the left of each tab. Every table and chart updates immediately. **Reset to defaults** restores the values derived from the workbook.
5. **Download forecast (.xlsx)** saves the forecast, WACC and working-capital results as a spreadsheet, built in the browser.

### Install it (PWA)

- Laptop (Chrome or Edge): click the install icon in the address bar, or menu > Install app.
- iPhone (Safari): Share > Add to Home Screen.
- Android (Chrome): menu > Install app.

Once installed, it opens and runs offline.

## Next year's workbook

Nothing in the code points to a fixed cell. The app finds each sheet, column and row by its label:

| Data | How it is found |
| --- | --- |
| Income statement | Sheet with "Gross Profit" and "Net Income" rows. The two period columns are the headers that contain a year, without "%" or "Change". Lines are matched by name with the GL account number removed, for example "Total - Cost Of Sales". |
| Balance sheet | Sheet with "TOTAL ASSETS" and "TOTAL LIABILITIES & EQUITY". The columns are the two date headers (for example 9/30/2025 and 9/30/2026). A line it does not recognize is kept as "other" in its section, so the balance sheet still balances. |
| Car counts and passes | Header row containing "Site car count". Months such as "Oct 2025" are mapped to fiscal years ending September 30. |
| Allocation support | Row "Site share of fixed assets". |
| Data_PL / Data_BS (hidden) | Header rows with "Treatment" and "Balance sheet line". These give site-coded vs. allocated amounts. |

When CleanCar sends FY2026-FY2027, the app uses FY2027 as the base year and forecasts from FY2028. It also reads a workbook with added or removed account rows. `testing/` in the project (not in this repo) holds a shifted FY2026-FY2027 test workbook with an inserted row, used to check this.

## Method and default inputs

| Input | Default | Source |
| --- | --- | --- |
| Risk-free rate | 4.93% | 10-year US Treasury par yield, close Nov 30, 2026 (U.S. Treasury daily yield curve) |
| Market risk premium | 5.5% | Middle of the 5% to 6% range used by Kroll and Damodaran for the US |
| Comparable: Mister Car Wash (MCW) | beta 1.29, debt $1.75B, equity $2.34B | stockanalysis.com 5-year beta and last-trade market data (MCW went private in 2026) |
| Cross-check: Driven Brands (DRVN), off by default | beta 0.96, debt $2.22B, equity $1.94B | stockanalysis.com, Oct 23, 2026 |
| Tax rate | 25% | 21% federal + about 4.5% Utah owner-level rate (the site is held in pass-through LLCs) |
| Cost of debt | YTM on a 5-year loan at par with the site's effective rate (interest on allocated debt ÷ average allocated debt) | Site workbook |
| Capital structure | Comparables' market D/(D+E) | Site book equity is negative, so book weights are not meaningful |
| Working-capital benchmark | MCW FY2025 | MCW Financials and Ratios.xlsx |

Forecast drivers default to the latest year in the workbook: pass growth, revenue per pass, car growth, labor and chemicals per car, opex and G&A as a share of revenue, depreciation as a share of prior net PP&E, implied capex, the effective interest rate, and working-capital days or percentages. EFN = total assets − (liabilities before the plug + equity). Free cash flow = EBIT × (1 − t) when EBIT is positive + depreciation − capex − the increase in operating working capital.

## Run it locally

The app is static HTML, CSS and JavaScript. It needs a local web server, because service workers do not run from `file://`:

```bash
cd cleancar-dashboard
python3 -m http.server 8000
# open http://localhost:8000
```

## Host it on GitHub Pages

1. Create a public repository and upload every file in this folder, keeping the folder structure (`index.html` at the top level).
2. Settings > Pages > Build and deployment: Source "Deploy from a branch", branch `main`, folder `/ (root)`.
3. The site appears at `https://<user>.github.io/<repo>/` within a minute or two. All paths are relative, so it works under that subpath.
4. After uploading new files, reload the page twice: the first load fetches the new service worker and the second shows the new version.

## Files

```
index.html             Page layout and Content-Security-Policy
app.css                Styles (light and dark)
js/parse.js            Finds and reads the sheets, columns and rows by label
js/model.js            WACC, forecast with EFN, cash flow, FCF, working-capital math (pure functions)
js/app.js              Inputs, tabs, tables, charts, export
vendor/xlsx.full.min.js     SheetJS 0.18.5 (reads .xlsx in the browser)
vendor/chart.umd.min.js     Chart.js 4.4.1
manifest.webmanifest   PWA manifest (name, icons, standalone display)
sw.js                  Service worker: caches the app's own files for offline use
pwa.js                 Registers the service worker
icons/                 App icons
```

The client workbooks are confidential and are not part of this repository.
