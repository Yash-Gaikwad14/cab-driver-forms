# Setup & 100% Free Hosting Guide

Follow these steps to take the Cab Office system live with **zero monthly cost** and **zero API bills**.

---

## Step 1: Set Up Google Sheets + Apps Script (Free Backend)

1. Go to [Google Sheets](https://sheets.google.com) and create a **Blank spreadsheet** (e.g., `Cab Fleet Trip Ledger`).
2. Click **Extensions → Apps Script**.
3. Delete any default code in `Code.gs`, paste the entire contents of `Code.gs` from this project, and click **Save**.
4. In the top toolbar, select **`setupFormAndSheet`** from the function dropdown and click **Run**.
5. Grant permissions when Google asks for authorization (if Google shows an "unverified app" warning for your personal script, click **Advanced → Go to ... (unsafe) → Allow**).
6. Check **Execution Log** to view:
   - Your **Google Sheet URL** (now has 3 tabs: `Trip Log`, `Rate Card & Lists`, `Month-End Billing`)
   - Your **Driver Share URL** (Google Form backup link)
   - Your **Form Edit URL**

---

## Step 2: Set Your Private Staff PIN & Admin Email

Open the **`Rate Card & Lists`** tab in your Google Sheet:
- **Cell `J2` (`Admin Email`):** Enter the office email address that should receive monthly PDF billing reports.
- **Cell `J5` (`Staff PIN`):** Change the default `1234` to a private PIN known only to office dispatch and accounts staff.
- **Columns `A:B` (`Car Model` & `Rate/km`):** Update per-km rates if needed.
- **Columns `D:H`:** Add or edit your Drivers, Car Numbers, Companies, Trip Purposes, and Mapped Car Models.

---

## Step 3: Deploy the Apps Script Web App (Free API Endpoint)

1. In Apps Script, click **Deploy → New deployment**.
2. Click the gear icon next to *Select type* and choose **Web app**.
3. Configure:
   - **Description:** `FleetLedger API v1`
   - **Execute as:** `Me`
   - **Who has access:** `Anyone` *(Note: Office endpoints are protected by your Staff PIN in `J5`; drivers can only read dropdown lists and submit `Pending` trips.)*
4. Click **Deploy** and copy the **Web app URL** (it ends with `/exec`).

---

## Step 4: Host `driver.html` and `office.html` for Free

Pick either free option:

### Option A — Netlify Drop (Fastest, 30 seconds)
1. Put `index.html`, `driver.html`, and `office.html` in a folder.
2. Go to [app.netlify.com/drop](https://app.netlify.com/drop) and drag-and-drop the folder.
3. Netlify gives you a free HTTPS URL (e.g., `https://your-cab-office.netlify.app`).

### Option B — GitHub Pages (Free Forever)
1. Push `index.html`, `driver.html`, and `office.html` to a GitHub repository.
2. Go to **Settings → Pages → Deploy from branch (`main`)**.
3. Your live URLs will be:
   - `https://<username>.github.io/<repo>/driver.html`
   - `https://<username>.github.io/<repo>/office.html`

> **Tip:** Before uploading `driver.html`, you can optionally paste your `/exec` URL into `DEFAULT_API_URL` near the top of the `<script>` in `driver.html` so the link stays short.

---

## Step 5: Share the Driver Link on WhatsApp

1. Open `office.html` in your browser.
2. Enter your **Staff PIN** and paste your Apps Script **`/exec` URL**, then click **Unlock Office Dashboard**.
3. Click **Copy Driver WhatsApp Link** in the top bar.
4. Send that link to your drivers on WhatsApp and tell them to tap **Add to Home Screen** on their phone.

---

## Step 6: Automate Monthly PDF Billing Emails (Optional)

1. In Apps Script, click the **Triggers** (clock icon) on the left sidebar.
2. Click **+ Add Trigger**:
   - **Function:** `sendMonthlyPDFSummary`
   - **Event source:** `Time-driven`
   - **Type:** `Month timer` → `1st of month` → `8am to 9am`
3. Save. Every month, `Code.gs` will generate one PDF statement per company (counting **Approved** trips only) and email them to your `Admin Email`.
