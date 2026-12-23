<div align="center">

# 🏛️ Donation & Monthwise Balance Tracker

### *Zero-Server, Mobile-First & Senior-Friendly Donation Management Powered by Google Sheets + Apps Script*

[![Google Apps Script](https://img.shields.io/badge/Google%20Apps%20Script-V8%20Runtime-4285F4?style=for-the-badge&logo=google&logoColor=white)](https://developers.google.com/apps-script)
[![Google Sheets](https://img.shields.io/badge/Database-Google%20Sheets%20%2F%20Excel-0F9D58?style=for-the-badge&logo=googlesheets&logoColor=white)](#spreadsheet-schema)
[![Chart.js](https://img.shields.io/badge/Charts-Chart.js%204.4.7-FF6384?style=for-the-badge&logo=chartdotjs&logoColor=white)](https://www.chartjs.org/)
[![Accessibility](https://img.shields.io/badge/Accessibility-Senior--Friendly%20UI-6366F1?style=for-the-badge)](#highlights--accessibility)
[![License: GPL-3.0](https://img.shields.io/badge/License-GPL--3.0-F59E0B?style=for-the-badge)](LICENSE)

<p align="center">
  <a href="#-architecture">Architecture</a> •
  <a href="#-highlights--accessibility">Features</a> •
  <a href="#-5-minute-deployment">Quick Start</a> •
  <a href="#-spreadsheet-schema">Sheet Schema</a> •
  <a href="#-production-security--guardrails">Security</a> •
  <a href="#-automated-test-suite">Tests</a>
</p>

</div>

---

## Live public demo

**[Explore the Donation & Balance Tracker](https://asish312.github.io/Donation-Monthwise-Balance-Tracker-project/)** — available once GitHub Pages is activated. Explore 48 fictional contributions across six months, search and filter the ledger, inspect cash/bank and donor-type breakdowns, and try privacy, theme and text-size controls. The preview uses the actual frontend and existing pure analytics function, not your workbook. It is read-only; saving, deleting and server PDF export require a private installation.

Local preview: `node --test tests/public-demo.test.mjs && node scripts/build-demo.mjs`, then `python -m http.server 8000 --directory dist/donation-demo`. To publish, select GitHub Actions under Settings → Pages. The workflow publishes only generated preview files, not the sample workbook or Apps Script source.

## ✨ Why This Project?

Managing temple, community, or trust donations across paper ledgers and spreadsheets is error-prone and intimidating for non-technical volunteers. **Donation & Monthwise Balance Tracker** turns a standard Google Sheet into a fast, accessible, mobile-first web application with **zero hosting cost**, **instant PDF statements**, and **real-time cumulative analytics**.

---

## 🗺️ Architecture

```mermaid
flowchart LR
    U["📱 Mobile / Desktop User<br/>(Senior-Friendly Web App)"] -->|google.script.run| B["⚙️ src/Code.gs Backend<br/>(Apps Script V8)"]
    B -->|LockService + Sl No Guard| V["🛡️ Validation & Sanitization<br/>(Date, Bounds, Formula Injection)"]
    V -->|Read / Write| S[("📗 Google Sheets<br/>Donations Entry & Analytics")]
    B -->|HTML-to-PDF Engine| P["📄 A4 Monthly/Daily PDF Statement"]
    P -->|Base64 Download| U
```

## 📁 Project Structure

```text
├── src/
│   ├── Code.gs                                    # Apps Script backend (auth, CRUD, analytics, A4 PDF)
│   ├── Index.html                                 # Senior-friendly web app UI, 6 charts & print export
│   └── appsscript.json                            # Apps Script manifest
├── templates/
│   └── Donation & Monthwise Balance Tracker.xlsx  # Starter Google Sheets / Excel workbook
├── scripts/
│   ├── build-demo.mjs                             # Builds read-only GitHub Pages demo
│   ├── demo-adapter.js                            # Client mock adapter for public demo
│   └── demo-fixture.mjs                           # Fictional reconciled dataset generator
├── tests/
│   ├── public-demo.test.mjs                       # Automated Node tests for demo aggregation & guardrails
│   └── apps-script/
│       └── test.gs                                # Apps Script live CRUD, auth & PDF test suites
├── .github/workflows/public-demo.yml              # GitHub Pages build & deploy workflow
├── LICENSES/previous-MIT.txt                      # Prior MIT release notice
├── LICENSE                                        # GPL-3.0-only
└── README.md
```

---

## 🌟 Highlights & Accessibility

| Feature | What It Does |
| :--- | :--- |
| **👵 Senior-Friendly UX** | High-contrast dark/light themes, **A+ Large Text** toggle, 44px+ touch targets, instant rendering (zero auto-typing lag), local timezone date defaults, and clear **Back** buttons in every view & modal. |
| **📅 Daily & Monthly Views** | Segmented **Monthly / Daily** toggles in both **Entries** and **View** tabs, with a quick date picker + **Today** button for daily checking and statements. |
| **🔒 Email OTP Allowlist Login** | Works cleanly even with **multiple Gmail accounts** signed into Chrome/Firefox — zero Sheet sharing, zero unverified-app popups! Listed `ALLOWED_USERS` verify via a 6-digit email OTP and stay signed in for **30 days** using HMAC-SHA256 tokens re-checked against `ALLOWED_USERS` on every request. |
| **👁️ One-Tap Privacy Mask** | Click the eye icon in the header to mask all rupee figures (`Rs. ••••`) when viewing the tracker in public. Print modal warns if masking is active so magazines never publish hidden amounts by accident. |
| **📊 6 Publication-Ready Graphs** | Scoped **Overall** or **Monthly** Chart.js analytics with direct print-readable labels & pill halos, data-driven palette, and refined gridlines: Collections & Balance Trend (monthly or daily), Donor Type Share, Cash vs Bank/UPI Split, Donor Count & Avg Gift / Weekly Breakdown, Mode by Donor Type, and Contribution Size Distribution. |
| **🖨️ Magazine Print & High-Res PNG Export** | **Print for Magazine** modal with A4 Portrait/Landscape, custom title/subtitle, section/chart checkboxes, and Grayscale mode, plus per-chart and batch **white-background PNG** downloads and **CSV** exports. |
| **📄 Compact A4 PDF Statement** | Generates tight, chronologically sorted A4 monthly or daily PDF statements with KPI share/avg summary, `—` for zero cells, and a compact Donor Type summary table directly from Apps Script. |
| **⚡ Smooth Loading & Graceful Errors** | Animated top progress bar, skeleton cards, deferred `requestAnimationFrame` chart rendering, offline/online banner, Chart.js fallback notice, and plain-language error dialogs with **Try Again**. |
| **🛡️ Smart Concurrency Control** | Uses `LockService` + optimistic `Sl No` verification to prevent simultaneous edits from overwriting each other. |
| **📗 Dual Excel + Sheets Template** | Included `.xlsx` template uses 100% native `SUMIFS`/`COUNTIFS` formulas—zero broken `__xludf.DUMMYFUNCTION` errors. |

---

## 🚀 5-Minute Deployment

<details open>
<summary><strong>Step 1: Import the Spreadsheet Template</strong></summary>

1. Upload `templates/Donation & Monthwise Balance Tracker.xlsx` to Google Drive.
2. Open it in Google Sheets and click **File → Save as Google Sheets**.
3. Copy the **Spreadsheet ID** from the URL:
   ```text
   https://docs.google.com/spreadsheets/d/YOUR_SPREADSHEET_ID_HERE/edit
   ```

</details>

<details>
<summary><strong>Step 2: Set Up Google Apps Script</strong></summary>

1. In your Google Sheet, click **Extensions → Apps Script**.
2. Replace `Code.gs` with `src/Code.gs` from this repository.
3. Add a new HTML file named `Index` (`Index.html`) and paste the contents of `src/Index.html`.
4. Add a new script file named `test` (`test.gs`) and paste the contents of `tests/apps-script/test.gs`.
5. *(Optional)* Enable **Project Settings → Show "appsscript.json" manifest file** and paste `src/appsscript.json`.

</details>

<details>
<summary><strong>Step 3: Configure Script Properties (Zero Hardcoded Secrets)</strong></summary>

Go to **Project Settings → Script Properties → Add script property** and set:

| Property | Example Value | Description |
| :--- | :--- | :--- |
| `SPREADSHEET_ID` | `1abcDEF...xyz` | Your Google Sheet ID from Step 1 |
| `SHEET_ENTRIES` | `Donations Entry` | Exact name of the ledger tab |
| `DATA_START_ROW` | `2` | First data row below headers (`>= 2`) |
| `DONOR_TYPES` | `Individual,Organization / Business,Hundi,Anonymous` | Comma-separated donor categories |
| `ALLOWED_USERS` | `test@gmail.com,test2@gmail.com` | Comma-separated authorized Google account emails (case-insensitive). Unauthorized users see an Access Denied message directing them to the Jai Jagannath Admin Team. |
| `ENABLE_EMAIL_OTP` | `false` *(default)* or `true` | Optional boolean flag (defaults to `false`). Script owner opens with zero popup automatically; for others, `false` = simple one-step email allowlist login (no email sent) and `true` = 6-digit Email OTP verification. |
| `OWNER_EMAIL` | `owner@gmail.com` | Optional override for silent owner auto-open (defaults to the Apps Script effective owner automatically). |

</details>

<details>
<summary><strong>Step 4: Run Tests & Deploy Web App</strong></summary>

1. Open `test.gs`, select **`runAllTests`** in the toolbar, and click **Run** to verify live CRUD, validation, concurrency guards, PDF export, and security checks.
2. Click **Deploy → New deployment → Web app**.
3. Set **Execute as:** `Me` and **Who has access:** `Anyone` *(visitors authenticate with the built-in Email OTP screen against `ALLOWED_USERS` — no Google Sheet sharing or multi-account Chrome profile issues!)*.
4. In the Apps Script editor toolbar, select **`authorizeApp`** and click **Run** once to approve `spreadsheets` and `script.send_mail` permissions.
4. Open the Web App URL on mobile or desktop and bookmark it to your home screen!

</details>

---

## 📗 Spreadsheet Schema

<details>
<summary><strong>Click to view all 4 tabs in <code>templates/Donation &amp; Monthwise Balance Tracker.xlsx</code></strong></summary>

1. **`Donations Entry`** — Master ledger (`B1:I1`):
   - `Sl No` | `Date` (`YYYY-MM-DD`) | `Name of the Donor with Address` | `Cash Donated` | `Through Bank / UPI/ Net Banking` | `Total Donated` | `Remarks` | `Donor Type`
2. **`Donation View`** — Interactive Month & Donor Type filter dashboard with native `SUMIFS`/`COUNTIFS` KPI cards.
3. **`Monthly Summary & Analytics`** — Configurable 12-month rolling breakdown (`C13` start month), cumulative balance, `% Share`, Donor Type breakdown, and an embedded Stacked Bar Chart.
4. **`Form Responses`** — Clean, deduplicated intake sheet for optional Google Forms receipt uploads.

</details>

---

## 🛡️ Production Security & Guardrails

- **Fail-Closed Email Allowlist (`ALLOWED_USERS`):** Every server entry point (`doGet`, `getAppData`, `exportDonationViewPdf`, `addDonation`, `updateDonation`, `deleteDonation`) validates the caller's email via `requireAuthorizedUser_()`. If `ALLOWED_USERS` is unset, only the script owner is allowed.
- **Formula Injection Defense:** `sanitizeCellText_()` (server) and `csvCell()` (client CSV export) neutralize leading `=`, `+`, `-`, `@`, `\t`, and `\r` characters.
- **Strict Calendar & Numeric Validation:** Rejects impossible dates (e.g., `2026-02-31`), malformed month keys, negative/NaN/Infinity values, and oversized text payloads (`>200` chars name, `>500` chars remarks).
- **Optimistic Concurrency Control:** `LockService.getScriptLock()` + `slNo` mismatch detection prevents stale updates or accidental deletions.
- **XSS-Hardened UI & Pinned Dependencies:** All user-supplied values and Access Denied email badges are HTML/XML escaped (`&`, `<`, `>`, `"`, `'`), and Chart.js is pinned to `v4.4.7`.
- **Zero Secrets in Source:** Spreadsheet IDs, sheet names, and `ALLOWED_USERS` live exclusively in Apps Script **Script Properties**.

---

## 🧪 Automated Test Suite

Run **`runAllTests()`** directly inside the Apps Script Editor. All test rows are automatically cleaned up in `finally` blocks:

| Suite | Coverage |
| :--- | :--- |
| `testAccessControl` | Validates `ALLOWED_USERS` parsing, case-insensitive matching, unlisted rejection, and XSS-escaped Access Denied page |
| `testLiveCrudLifecycle` | End-to-end Create → Read → Update → Formula check → Delete & baseline restoration |
| `testValidationErrors` | Invalid date formats, blank donor names, zero totals, and header-row protection |
| `testStaleSlNoRejection` | Verifies mismatched `Sl No` blocks stale updates and deletes without modifying data |
| `testPdfExport` | Validates `%PDF` binary header, compact daily PDF filter (`dateFilter`), empty-filter, and invalid-date (`2026-02-31`) rejection |
| `testSecurityAndEdgeCases` | Formula injection neutralization, impossible calendar dates (`2026-02-31`), negative amounts, and length bounds |

---

## ❓ Troubleshooting FAQ

<details>
<summary><strong>Why do I see "Missing Script Properties in Project Settings"?</strong></summary>

Add all four required keys (`SPREADSHEET_ID`, `SHEET_ENTRIES`, `DATA_START_ROW`, `DONOR_TYPES`) under **Apps Script → Project Settings → Script Properties**.
</details>

<details>
<summary><strong>Can I use the Excel file offline without Google Sheets?</strong></summary>

Yes! All formulas in `templates/Donation & Monthwise Balance Tracker.xlsx` use standard `SUMIFS`, `COUNTIFS`, `EDATE`, and `EOMONTH`—no Google-Sheets-only `ARRAYFORMULA` or broken `__xludf.DUMMYFUNCTION` wrappers.
</details>

---

<div align="center">
  <sub>Built with care for transparent community &amp; temple fund stewardship • Licensed under <a href="LICENSE">GPL-3.0</a></sub>
</div>

## License

Current project releases are licensed under [GNU GPL-3.0-only](LICENSE). Earlier MIT-licensed releases retain their original permissions; their copyright and permission notice is preserved in [LICENSES/previous-MIT.txt](LICENSES/previous-MIT.txt). Separately licensed third-party components retain their own terms.
