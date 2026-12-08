# Fleet & Driver Trip Management System (100% Free Stack)

Role-separated, zero-cost cab fleet management built for non-technical drivers and corporate office dispatch teams. Runs **100% free** on Google Sheets, Google Apps Script, Google Drive, and static hosting (GitHub Pages / Netlify Drop) with **zero API bills**.

## Architecture & Role Separation
- **`driver.html`** *(Share directly with drivers via WhatsApp)*
  - Ultra-simple 4-step mobile form with big tap targets, auto-selected `Car Model` from `Car Number`, auto-prefilled `Start km`, live distance preview (no billing rates or revenue shown), real-time meter warnings, photo compression, and an offline sync queue.
  - Zero access to Office Dashboard, other drivers' trips, approvals, or company billing.
- **`office.html`** *(Office Staff & Billing Desk — Staff PIN Protected)*
  - Locked behind a **Staff PIN** (default `1234`, editable in Google Sheet `Rate Card & Lists -> J5`).
  - Includes KPI summary cards, multi-filter Trip Audit & Approval Ledger, odometer continuity gap alerts, Photo Proof modal, live Rate Card Manager, Month-End Billing & Driver Utilization (Approved trips only), CSV/TSV export, and one-click **"Copy Driver WhatsApp Link"**.
- **`index.html`** — Portal launcher linking to `driver.html` and `office.html`.
- **`Code.gs`** — Google Apps Script backend (`setupFormAndSheet()`, `onFormSubmit(e)`, role-separated `doGet(e)`/`doPost(e)` with free Google Drive photo storage, and `sendMonthlyPDFSummary()`).
- **`server.mjs`** — Zero-dependency Node.js live preview server simulating the Google Apps Script `/api` locally so you can test `driver.html` → `office.html` live in real time.

## Run Live Locally
```bash
node server.mjs
```
Then open:
- **Driver Portal:** `http://127.0.0.1:3000/driver.html`
- **Office Desk (PIN `1234`):** `http://127.0.0.1:3000/office.html`

## Run Automated Tests
```bash
node --test tests/apps-script.test.mjs tests/webapp.test.mjs tests/live-server.test.mjs
```
