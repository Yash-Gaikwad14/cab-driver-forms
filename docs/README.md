# Project Documentation — Fleet & Driver Trip Management System

Welcome to the documentation folder for the **FleetLedger** Cab Office & Driver Trip Management System. This system runs on a **100% free stack** (Google Sheets, Google Apps Script, Google Drive, and free static web hosting) with zero paid APIs.

## Documentation Index

| Document | Audience | What It Covers |
| :--- | :--- | :--- |
| [**Setup & Free Hosting Guide**](./SETUP_AND_FREE_HOSTING.md) | Office Owner / Admin | Setting up Google Sheets, `Code.gs`, Staff PIN, Web App deployment, and free hosting on GitHub Pages or Netlify Drop. |
| [**Driver Quick Guide**](./DRIVER_GUIDE.md) | Cab Drivers | Simple 4-step instructions to log trips on a phone, take meter photos, and handle offline trips. |
| [**Office Staff & Billing Guide**](./OFFICE_STAFF_GUIDE.md) | Dispatch & Accounts Team | PIN login, auditing flagged/gap trips, viewing photo proofs, updating per-km rates, and monthly PDF billing. |
| [**Technical Architecture & API**](./TECHNICAL_ARCHITECTURE.md) | Developers / Maintainers | 15-field schema, Google Sheet formulas, role-separated API endpoints, local preview server, and automated tests. |

## Project File Map
- `driver.html` — Mobile-first Driver Trip Entry form (shareable link; no access to billing or office controls).
- `office.html` — PIN-protected Office Dispatch, Audit & Month-End Billing Dashboard.
- `index.html` — Portal launcher linking to `driver.html` and `office.html`.
- `Code.gs` — Google Apps Script backend (Google Form builder, 3-tab Sheet setup, Web App API, Drive photo upload, Monthly PDF emailer).
- `server.mjs` — Local Node.js live preview server for testing `driver.html` ↔ `office.html` without external setup.
- `tests/` — Automated unit, DOM, and live HTTP server test suite.
