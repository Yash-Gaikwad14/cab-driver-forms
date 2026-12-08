# Office Staff Dispatch & Billing Guide

This guide is for cab office dispatchers, auditors, and accounts staff using **`office.html`** and the Google Sheet backend.

---

## 1. Logging In (Staff PIN Protection)
1. Open `office.html`.
2. Enter your **Staff PIN** (default `1234` in demo mode; configured in Google Sheet `Rate Card & Lists` cell `J5`).
3. Enter your deployed Apps Script Web App URL (`/exec`), or leave blank for Offline Demo mode.
4. Click **Unlock Office Dashboard**.
5. Always click **Lock** when stepping away from a shared desk computer.

---

## 2. Daily Trip Audit Workflow

Every trip submitted by a driver arrives with status **`Pending`**. Before it counts toward corporate billing, audit it:

1. **Check Audit Badges:**
   - **✅ Normal:** Distance is `1–300 km`.
   - **⚠️ High km (>300):** Outstation or long trip exceeding `300 km`—verify route and toll receipts.
   - **⚠️ Invalid km:** `End km <= Start km` (typo by driver)—correct in Google Sheet or click **Flag**.
   - **⚠️ km gap (+X / -X):** The trip's `Start km` does not match the vehicle's previous `End km`. Ask the driver about missing trips or personal usage.
2. **Verify Photo Proof & Change Timings:**
   - Click **Photo** on any row to inspect the odometer photo or toll/parking receipt (stored in Google Drive folder `Cab Trip Photo Proofs` when connected to Google Sheets).
   - Click **⏱️ Change Time** on any row to open the **⏱️ Change Trip & Home Timing** panel. Staff can view or update **1. Left Home**, **2. Pickup Time**, **3. Drop Time**, and **4. Back Home**, and inspect the live difference between **With Passenger**, **Home to Home**, and **Empty Travel**.
3. **Approve or Flag:**
   - Click **Approve** to include the trip in **Approved Total km**, **Verified Billable Revenue**, and **Month-End Billing**.
   - Click **Flag** to hold a disputed trip out of billing.

---

## 3. Filtering & Exporting Reports
- Filter the ledger by **Company / Client**, **Driver**, **Approval Status** (`Pending`, `Approved`, `Flagged`), **Date From / Date To**, or free-text search (`Trip ID`, passenger, pickup/drop, remarks).
- **Export CSV:** Downloads a spreadsheet-ready `.csv` file of the currently filtered trips.
- **Copy for Sheets (TSV):** Copies tab-separated rows to your clipboard so you can paste directly into Google Sheets or Excel.

---

## 4. Rate Card Manager & Month-End Billing
- **Rate Card Manager:** Edit the per-km rate (`₹/km`) for any Car Model (`Swift Dzire`, `Toyota Innova`, `Maruti Ertiga`, `Honda City`, `Mahindra Scorpio`). All trip amounts and company totals recalculate immediately. Click **Save Rates** to push updated rates to `Rate Card & Lists` in Google Sheets.
- **Month-End Billing Summary:** Counts **only `Approved` trips** per Company/Client and per Driver.
- **PDF Statements:** In Google Sheets/Apps Script, run `sendMonthlyPDFSummary()` (or set a monthly trigger) to email one PDF billing statement per company to the configured `Admin Email`.

---

## 5. How Staff Can Edit Driver Form Options (Add/Remove Drivers, Cars, Companies)
1. In `office.html`, click **⚙️ Edit Form Lists** in the top bar (or **⚙️ Edit Driver Form Dropdowns** under the Rate Card Manager).
2. Add or remove any:
   - **Drivers** (e.g., add a new driver name)
   - **Companies / Clients** (e.g., add a new corporate client)
   - **Fleet Cars & Auto-Mapped Model** (e.g., `MH12 XY 9999` → `Swift Dzire`)
   - **Trip Purposes** (e.g., `VIP Pickup`)
3. Click **Save Form Lists**. Both `driver.html` (next time a driver opens/refreshes it) and the `Rate Card & Lists` tab in Google Sheets update automatically.

---

## 6. Sharing the Form with New Drivers
- Click **Copy Driver WhatsApp Link** in the top bar of `office.html` and paste it into WhatsApp. Drivers will only see `driver.html` and cannot access `office.html` without the Staff PIN.
