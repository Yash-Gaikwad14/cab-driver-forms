# Technical Architecture & API Reference

## 1. Core Data Schema (15 Driver Inputs + 6 System Columns)

| # | Field | Sheet Column | Type / Validation |
|---:|---|---|---|
| 1 | Date | `B` | Date (`dd-mmm-yyyy`) |
| 2 | Trip start time | `C` | Time (`hh:mm`) |
| 3 | Trip end time | `D` | Time (`hh:mm`) |
| 4 | Driver name | `E` | Dropdown (`Rate Card & Lists!D2:D`) |
| 5 | Car number | `F` | Dropdown (`Rate Card & Lists!E2:E`) |
| 6 | Car model | `G` | Auto-mapped from Car number (`Rate Card & Lists!H2:H`) |
| 7 | Company / client | `H` | Dropdown (`Rate Card & Lists!F2:F`) |
| 8 | Officer / passenger name | `I` | Short text |
| 9 | Pickup location | `J` | Short text |
| 10 | Drop location | `K` | Short text |
| 11 | Start km | `L` | Number (`> 0`) |
| 12 | End km | `M` | Number (`> 0`) |
| 13 | Purpose | `O` | Dropdown (`Rate Card & Lists!G2:G`) |
| 14 | Photo proof | `U` | Google Drive file link or image URL |
| 15 | Remarks | `T` | Optional text |

### System-Calculated & Extended Timing Columns (`Trip Log`)
- `A` (`Trip ID`): Sequential `TRP-YYYY-XXX`
- `N` (`Total km`): `=M{row}-L{row}`
- `P` (`Rate/km (₹)`): `=IFERROR(VLOOKUP(G{row},'Rate Card & Lists'!$A$2:$B$50,2,FALSE),0)`
- `Q` (`Trip Amount (₹)`): `=IF(N{row}<=0,0,N{row}*P{row})`
- `R` (`Audit Flag`): `=IF(N{row}<=0,"⚠️ Invalid km",IF(N{row}>300,"⚠️ High km (>300)","✅ Normal"))`
- `S` (`Approval Status`): Data-validated list (`Pending`, `Approved`, `Flagged`)
- `V` (`Leave Home Time`): Time driver left home/garage for booking
- `W` (`Return Home Time`): Time driver returned home/garage after drop
- `X` (`Trip Duration (hrs)`): Client pickup-to-drop duration formula (`TIMEVALUE(D) - TIMEVALUE(C)`)
- `Y` (`Total Duty (hrs)`): Home-to-home duty duration formula (`TIMEVALUE(W) - TIMEVALUE(V)`)

---

## 2. Google Sheet Tabs (`Code.gs`)
1. **`Trip Log`** — Master ledger with conditional formatting and live formulas.
2. **`Rate Card & Lists`** — Car Model rates (`A:B`), Drivers (`D`), Fleet Vehicles (`E`), Companies (`F`), Purposes (`G`), Mapped Models (`H`), and Settings (`I:J`: `Admin Email`, `High km Threshold`, `Currency Symbol`, `Staff PIN`).
3. **`Month-End Billing`** — Uses `COUNTIFS` and `SUMIFS` filtered by Company (`B3` or `"All"`), Date Range (`D3:F3`), and `Approval Status = "Approved"`, plus a Driver Utilization summary table.

---

## 3. Role-Separated Web App API (`Code.gs` & `server.mjs`)

### Public / Driver Endpoints (Zero Billing Exposure)
- `GET ?action=ping` — Health check.
- `GET ?action=driverConfig` — Returns dropdown `lists` and `latestKmByVehicle` only. Never exposes trips, rates, or billing data.
- `POST` `{ action: "submitTrip", trip: {...} }` — Appends trip row, forces `approvalStatus = "Pending"` when no Staff PIN is provided, and uploads base64 `data:image/...` photos to Google Drive folder `"Cab Trip Photo Proofs"` (in `Code.gs`).

### Staff PIN-Protected Office Endpoints
- `GET ?action=getTrips&pin=<PIN>` — Returns `trips`, `rateCard`, and `lists` (rejects invalid PIN with unauthorized error / HTTP `401` in `server.mjs`).
- `POST` `{ action: "verifyPin", pin: "<PIN>" }` — Validates Staff PIN.
- `POST` `{ action: "updateStatus", pin: "<PIN>", tripId: "TRP-...", approvalStatus: "Approved" | "Flagged" | "Pending" }`
- `POST` `{ action: "updateTiming", pin: "<PIN>", tripId: "TRP-...", leaveHomeTime, startTime, endTime, returnHomeTime }`
- `POST` `{ action: "updateRates", pin: "<PIN>", rateCard: { "Swift Dzire": 16, ... } }`
- `POST` `{ action: "updateLists", pin: "<PIN>", lists: { drivers, vehicles, vehicleModels, companies, purposes } }`

> **CORS Note:** Both `driver.html` and `office.html` send `POST` requests with `Content-Type: text/plain;charset=utf-8` so browsers do not trigger preflight `OPTIONS` requests against Google Apps Script `/exec` URLs.

---

## 4. Local Live Test Server (`server.mjs`) & Automated Tests

### Run Local Live Server
```bash
node server.mjs
```
- Serves `index.html`, `driver.html`, `office.html`, and `/api` on `http://127.0.0.1:3000/`.
- Persists state to `data/live-ledger.json` (seeded with 7 realistic sample trips).

### Automated Test Suite
```bash
node --test tests/apps-script.test.mjs tests/webapp.test.mjs tests/live-server.test.mjs
```
- `tests/apps-script.test.mjs` — Tests `Code.gs` inside a Node `vm` with mocked Google Apps Script services.
- `tests/webapp.test.mjs` — Verifies role isolation, `driver.html` form logic/offline queue, and `office.html` PIN lock, gap detection, and billing math.
- `tests/live-server.test.mjs` — Runs live HTTP tests against `server.mjs`.
