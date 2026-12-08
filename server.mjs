import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const HIGH_KM_THRESHOLD = 300;
const STAFF_PIN = process.env.STAFF_PIN || '1234';

function makeSvgProof(title, subtitle, reading) {
  const svg =
    '<svg xmlns="http://www.w3.org/2000/svg" width="420" height="240" viewBox="0 0 420 240">' +
    '<rect width="420" height="240" rx="16" fill="#0f172a"/>' +
    '<rect x="18" y="18" width="384" height="204" rx="12" fill="#1e293b" stroke="#334155"/>' +
    '<text x="36" y="54" fill="#94a3b8" font-family="Arial" font-size="13" font-weight="bold">' + title + '</text>' +
    '<text x="36" y="78" fill="#cbd5e1" font-family="Arial" font-size="12">' + subtitle + '</text>' +
    '<rect x="36" y="102" width="348" height="72" rx="10" fill="#020617" stroke="#475569"/>' +
    '<text x="210" y="148" text-anchor="middle" fill="#34d399" font-family="monospace" font-size="30" font-weight="bold">' + reading + '</text>' +
    '<text x="36" y="202" fill="#64748b" font-family="Arial" font-size="11">Verified Digital Trip Attachment</text>' +
    '</svg>';
  return 'data:image/svg+xml;utf8,' + encodeURIComponent(svg);
}

function createInitialStore() {
  const rateCard = {
    'Swift Dzire': 14,
    'Toyota Innova': 18,
    'Maruti Ertiga': 16,
    'Honda City': 15,
    'Mahindra Scorpio': 19
  };

  const lists = {
    drivers: ['Ramesh', 'Suresh', 'Mahesh', 'Vikram', 'Rajesh'],
    vehicles: ['MH12 AB 1234', 'MH12 CD 5678', 'MH12 EF 9012', 'MH14 GH 3456', 'MH12 IJ 7890'],
    vehicleModels: {
      'MH12 AB 1234': 'Swift Dzire',
      'MH12 CD 5678': 'Toyota Innova',
      'MH12 EF 9012': 'Maruti Ertiga',
      'MH14 GH 3456': 'Honda City',
      'MH12 IJ 7890': 'Mahindra Scorpio'
    },
    models: Object.keys(rateCard),
    companies: ['Company A', 'Company B', 'Company C', 'TechCorp India', 'Apex Logistics'],
    purposes: ['Office visit', 'Airport', 'Client meeting', 'Outstation', 'Site inspection']
  };

  const trips = [
    {
      tripId: 'TRP-2026-001', date: '2026-11-03',
      leaveHomeTime: '08:50', startTime: '09:30', endTime: '11:45', returnHomeTime: '12:25',
      driverName: 'Ramesh', carNumber: 'MH12 AB 1234', carModel: 'Swift Dzire',
      company: 'Company A', passenger: 'Mr. Sharma',
      pickupLocation: 'Company gate', dropLocation: 'Airport',
      startKm: 45200, endKm: 45265, purpose: 'Airport',
      photoProof: makeSvgProof('ODOMETER PROOF — MH12 AB 1234', '03-Nov-2026 • Airport Drop', '045265 km'),
      remarks: 'Airport pickup lane parking ₹120', approvalStatus: 'Approved'
    },
    {
      tripId: 'TRP-2026-002', date: '2026-11-04',
      leaveHomeTime: '07:30', startTime: '08:15', endTime: '19:30', returnHomeTime: '20:30',
      driverName: 'Suresh', carNumber: 'MH12 CD 5678', carModel: 'Toyota Innova',
      company: 'Company B', passenger: 'Ms. Deshmukh',
      pickupLocation: 'Hinjewadi Phase 2', dropLocation: 'Mumbai BKC',
      startKm: 61400, endKm: 61742, purpose: 'Outstation',
      photoProof: makeSvgProof('EXPRESSWAY TOLL RECEIPT', '04-Nov-2026 • Pune-Mumbai', '342 km | ₹650 Toll'),
      remarks: 'Mumbai Expressway toll ₹650; waiting 2 hrs', approvalStatus: 'Pending'
    },
    {
      tripId: 'TRP-2026-003', date: '2026-11-05',
      leaveHomeTime: '13:30', startTime: '14:00', endTime: '15:10', returnHomeTime: '15:45',
      driverName: 'Mahesh', carNumber: 'MH12 EF 9012', carModel: 'Maruti Ertiga',
      company: 'Company A', passenger: 'Mr. Kulkarni',
      pickupLocation: 'Corporate Park', dropLocation: 'Chakan MIDC',
      startKm: 28900, endKm: 28850, purpose: 'Site inspection',
      photoProof: '', remarks: 'End km lower than start km — verify odometer', approvalStatus: 'Pending'
    },
    {
      tripId: 'TRP-2026-004', date: '2026-11-06',
      leaveHomeTime: '09:30', startTime: '10:00', endTime: '12:30', returnHomeTime: '13:05',
      driverName: 'Vikram', carNumber: 'MH14 GH 3456', carModel: 'Honda City',
      company: 'TechCorp India', passenger: 'Mrs. Nair',
      pickupLocation: 'Baner Office', dropLocation: 'Magarpatta City',
      startKm: 19320, endKm: 19362, purpose: 'Client meeting',
      photoProof: makeSvgProof('ODOMETER PROOF — MH14 GH 3456', '06-Nov-2026 • Client Meeting', '019362 km'),
      remarks: 'Client gate pass verified', approvalStatus: 'Approved'
    },
    {
      tripId: 'TRP-2026-005', date: '2026-11-08',
      leaveHomeTime: '07:00', startTime: '07:45', endTime: '10:00', returnHomeTime: '10:40',
      driverName: 'Ramesh', carNumber: 'MH12 AB 1234', carModel: 'Swift Dzire',
      company: 'Company A', passenger: 'Mr. Sharma',
      pickupLocation: 'Airport', dropLocation: 'Company gate',
      startKm: 45265, endKm: 45331, purpose: 'Airport',
      photoProof: makeSvgProof('ODOMETER PROOF — MH12 AB 1234', '08-Nov-2026 • Return Pickup', '045331 km'),
      remarks: 'Flight delayed 30 mins', approvalStatus: 'Approved'
    },
    {
      tripId: 'TRP-2026-006', date: '2026-11-12',
      leaveHomeTime: '10:15', startTime: '11:00', endTime: '16:40', returnHomeTime: '17:30',
      driverName: 'Rajesh', carNumber: 'MH12 IJ 7890', carModel: 'Mahindra Scorpio',
      company: 'Apex Logistics', passenger: 'Mr. Verma',
      pickupLocation: 'Headquarters', dropLocation: 'Ranjangaon Plant',
      startKm: 53100, endKm: 53218, purpose: 'Site inspection',
      photoProof: '', remarks: 'Plant security check-in', approvalStatus: 'Pending'
    },
    {
      tripId: 'TRP-2026-007', date: '2026-11-15',
      leaveHomeTime: '08:30', startTime: '09:00', endTime: '11:15', returnHomeTime: '11:50',
      driverName: 'Suresh', carNumber: 'MH12 CD 5678', carModel: 'Toyota Innova',
      company: 'Company B', passenger: 'Mr. Mehta',
      pickupLocation: 'Hotel Marriott', dropLocation: 'EON IT Park',
      startKm: 61742, endKm: 61770, purpose: 'Office visit',
      photoProof: '', remarks: 'Flagged for missing toll receipt', approvalStatus: 'Flagged'
    }
  ];

  return { trips, rateCard, lists };
}

function sendJson(res, statusCode, payload) {
  res.writeHead(statusCode, {
    'Content-Type': 'application/json; charset=utf-8',
    'Access-Control-Allow-Origin': '*',
    'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
    'Access-Control-Allow-Headers': 'Content-Type'
  });
  res.end(JSON.stringify(payload));
}

export function createAppServer({ persistFile = path.join(__dirname, 'data', 'live-ledger.json'), staffPin = STAFF_PIN } = {}) {
  let store;
  if (persistFile && fs.existsSync(persistFile)) {
    store = JSON.parse(fs.readFileSync(persistFile, 'utf8'));
  } else {
    store = createInitialStore();
    if (persistFile) {
      fs.mkdirSync(path.dirname(persistFile), { recursive: true });
      fs.writeFileSync(persistFile, JSON.stringify(store, null, 2));
    }
  }

  function saveStore() {
    if (persistFile) {
      fs.mkdirSync(path.dirname(persistFile), { recursive: true });
      fs.writeFileSync(persistFile, JSON.stringify(store, null, 2));
    }
  }

  const staticFiles = {
    '/': 'index.html',
    '/index.html': 'index.html',
    '/driver.html': 'driver.html',
    '/office.html': 'office.html'
  };

  const server = http.createServer(async (req, res) => {
    const reqUrl = new URL(req.url, 'http://127.0.0.1');

    if (req.method === 'OPTIONS') {
      res.writeHead(204, {
        'Access-Control-Allow-Origin': '*',
        'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
        'Access-Control-Allow-Headers': 'Content-Type'
      });
      res.end();
      return;
    }

    if (reqUrl.pathname === '/api' || reqUrl.pathname === '/api/') {
      if (req.method === 'GET') {
        const action = reqUrl.searchParams.get('action') || 'getTrips';
        if (action === 'ping') {
          return sendJson(res, 200, { ok: true, status: 'healthy', timestamp: new Date().toISOString() });
        }
        if (action === 'driverConfig') {
          const latestKmByVehicle = {};
          store.trips.forEach((t) => {
            if (t.carNumber && Number(t.endKm) > 0) {
              latestKmByVehicle[t.carNumber] = Number(t.endKm);
            }
          });
          return sendJson(res, 200, {
            ok: true,
            lists: store.lists,
            latestKmByVehicle
          });
        }
        const pin = reqUrl.searchParams.get('pin') || '';
        if (pin !== staffPin) {
          return sendJson(res, 401, { ok: false, unauthorized: true, error: 'Unauthorized: Invalid Staff PIN.' });
        }
        return sendJson(res, 200, {
          ok: true,
          trips: store.trips,
          rateCard: store.rateCard,
          lists: store.lists
        });
      }

      if (req.method === 'POST') {
        let raw = '';
        for await (const chunk of req) raw += chunk;
        try {
          const payload = JSON.parse(raw || '{}');
          const action = payload.action || 'submitTrip';

          if (action === 'verifyPin') {
            const valid = String(payload.pin || '') === staffPin;
            return sendJson(res, valid ? 200 : 401, {
              ok: valid,
              authorized: valid,
              error: valid ? '' : 'Incorrect Staff PIN.'
            });
          }

          if (action === 'submitTrip' || action === 'createTrip') {
            const incoming = payload.trip || payload;
            const year = (incoming.date && String(incoming.date).slice(0, 4)) || String(new Date().getFullYear());
            const seq = store.trips.length + 1;
            const tripId = 'TRP-' + year + '-' + String(seq).padStart(3, '0');
            const startKm = Number(incoming.startKm) || 0;
            const endKm = Number(incoming.endKm) || 0;
            const totalKm = endKm - startKm;
            const carNumber = String(incoming.carNumber || '');
            const carModel = String(incoming.carModel || store.lists.vehicleModels[carNumber] || '');
            const rate = Number(store.rateCard[carModel]) || 0;
            const created = {
              tripId,
              date: String(incoming.date || ''),
              leaveHomeTime: String(incoming.leaveHomeTime || ''),
              startTime: String(incoming.startTime || ''),
              endTime: String(incoming.endTime || ''),
              returnHomeTime: String(incoming.returnHomeTime || ''),
              driverName: String(incoming.driverName || ''),
              carNumber,
              carModel,
              company: String(incoming.company || ''),
              passenger: String(incoming.passenger || ''),
              pickupLocation: String(incoming.pickupLocation || ''),
              dropLocation: String(incoming.dropLocation || ''),
              startKm,
              endKm,
              totalKm,
              ratePerKm: rate,
              tripAmount: totalKm > 0 ? totalKm * rate : 0,
              auditFlag: totalKm <= 0 ? '⚠️ Invalid km' : (totalKm > HIGH_KM_THRESHOLD ? '⚠️ High km (>300)' : '✅ Normal'),
              approvalStatus: String(payload.pin || '') === staffPin && ['Pending', 'Approved', 'Flagged'].includes(incoming.approvalStatus)
                ? incoming.approvalStatus
                : 'Pending',
              remarks: String(incoming.remarks || ''),
              photoProof: String(incoming.photoProof || '')
            };
            store.trips.push(created);
            saveStore();
            return sendJson(res, 200, { ok: true, action, trip: created });
          }

          if (String(payload.pin || '') !== staffPin) {
            return sendJson(res, 401, { ok: false, unauthorized: true, error: 'Unauthorized: Invalid Staff PIN.' });
          }

          if (action === 'updateStatus') {
            const target = store.trips.find((t) => t.tripId === payload.tripId);
            if (!target) return sendJson(res, 404, { ok: false, error: 'Trip not found' });
            if (!['Pending', 'Approved', 'Flagged'].includes(payload.approvalStatus)) {
              return sendJson(res, 400, { ok: false, error: 'Invalid approvalStatus' });
            }
            target.approvalStatus = payload.approvalStatus;
            saveStore();
            return sendJson(res, 200, { ok: true, trip: target });
          }

          if (action === 'updateTiming') {
            const target = store.trips.find((t) => t.tripId === payload.tripId);
            if (!target) return sendJson(res, 404, { ok: false, error: 'Trip not found' });
            if (payload.leaveHomeTime !== undefined) target.leaveHomeTime = String(payload.leaveHomeTime);
            if (payload.startTime !== undefined) target.startTime = String(payload.startTime);
            if (payload.endTime !== undefined) target.endTime = String(payload.endTime);
            if (payload.returnHomeTime !== undefined) target.returnHomeTime = String(payload.returnHomeTime);
            saveStore();
            return sendJson(res, 200, { ok: true, trip: target });
          }

          if (action === 'updateRates') {
            Object.entries(payload.rateCard || {}).forEach(([model, rate]) => {
              const val = Number(rate);
              if (val > 0) store.rateCard[model] = val;
            });
            saveStore();
            return sendJson(res, 200, { ok: true, rateCard: store.rateCard });
          }

          if (action === 'updateLists') {
            const incoming = payload.lists || {};
            const cleanArr = (arr, fallback) =>
              Array.isArray(arr) && arr.length ? arr.map((s) => String(s).trim()).filter(Boolean) : fallback;
            store.lists.drivers = cleanArr(incoming.drivers, store.lists.drivers);
            store.lists.vehicles = cleanArr(incoming.vehicles, store.lists.vehicles);
            store.lists.companies = cleanArr(incoming.companies, store.lists.companies);
            store.lists.purposes = cleanArr(incoming.purposes, store.lists.purposes);
            if (incoming.vehicleModels && typeof incoming.vehicleModels === 'object') {
              store.lists.vehicleModels = { ...incoming.vehicleModels };
            }
            store.lists.models = Object.keys(store.rateCard);
            saveStore();
            return sendJson(res, 200, { ok: true, lists: store.lists });
          }

          return sendJson(res, 400, { ok: false, error: 'Unknown action: ' + action });
        } catch (err) {
          return sendJson(res, 400, { ok: false, error: err.message });
        }
      }
    }

    const fileName = staticFiles[reqUrl.pathname];
    if (fileName) {
      const fullPath = path.join(__dirname, fileName);
      if (fs.existsSync(fullPath)) {
        res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
        fs.createReadStream(fullPath).pipe(res);
        return;
      }
    }

    res.writeHead(404, { 'Content-Type': 'text/plain' });
    res.end('Not Found');
  });

  return server;
}

if (process.argv[1] && path.resolve(process.argv[1]) === path.resolve(fileURLToPath(import.meta.url))) {
  const port = Number(process.env.PORT || 3000);
  const server = createAppServer();
  server.listen(port, '127.0.0.1', () => {
    console.log(`FleetLedger Live Server running at http://127.0.0.1:${port}/`);
    console.log(`  Driver Form (Share with Drivers): http://127.0.0.1:${port}/driver.html`);
    console.log(`  Office Staff Desk (PIN: ${STAFF_PIN}):    http://127.0.0.1:${port}/office.html`);
  });
}
