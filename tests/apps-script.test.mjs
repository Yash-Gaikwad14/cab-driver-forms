import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';

const CODE_GS_PATH = path.resolve('Code.gs');

function a1ToRowCol(a1) {
  const m = String(a1).toUpperCase().match(/^([A-Z]+)(\d+)$/);
  if (!m) throw new Error('Invalid A1 ref: ' + a1);
  let col = 0;
  for (let i = 0; i < m[1].length; i++) {
    col = col * 26 + (m[1].charCodeAt(i) - 64);
  }
  return { row: Number(m[2]), col };
}

function createGasMock() {
  const logs = [];
  const scriptProps = new Map();
  const triggers = [];
  const sentEmails = [];
  const forms = [];

  class MockRange {
    constructor(sheet, r1, c1, numRows, numCols) {
      this.sheet = sheet;
      this.r1 = r1;
      this.c1 = c1;
      this.numRows = numRows;
      this.numCols = numCols;
    }
    _eachCell(fn) {
      for (let r = 0; r < this.numRows; r++) {
        for (let c = 0; c < this.numCols; c++) {
          fn(this.r1 + r, this.c1 + c, r, c);
        }
      }
    }
    setValue(val) {
      this._eachCell((row, col) => this.sheet._setCell(row, col, val));
      return this;
    }
    setValues(matrix) {
      this._eachCell((row, col, r, c) => {
        if (matrix[r] && matrix[r][c] !== undefined) {
          this.sheet._setCell(row, col, matrix[r][c]);
        }
      });
      return this;
    }
    getValues() {
      const out = [];
      for (let r = 0; r < this.numRows; r++) {
        const rowArr = [];
        for (let c = 0; c < this.numCols; c++) {
          rowArr.push(this.sheet._getCell(this.r1 + r, this.c1 + c));
        }
        out.push(rowArr);
      }
      return out;
    }
    setFormula(f) { return this.setValue(f); }
    clearContent() { return this.setValue(''); }
    setNumberFormat() { return this; }
    setBackground() { return this; }
    setFontColor() { return this; }
    setFontWeight() { return this; }
    setFontSize() { return this; }
    setWrap() { return this; }
    setDataValidation() { return this; }
    merge() { return this; }
  }

  class MockSheet {
    constructor(name) {
      this.name = name;
      this.cells = new Map();
      this.maxRow = 0;
      this.frozenRows = 0;
      this.cfRules = [];
    }
    getName() { return this.name; }
    _setCell(r, c, v) {
      this.cells.set(r + ':' + c, v);
      if (v !== '' && v !== null && v !== undefined) {
        this.maxRow = Math.max(this.maxRow, r);
      }
    }
    _getCell(r, c) {
      const val = this.cells.get(r + ':' + c);
      return val === undefined ? '' : val;
    }
    getLastRow() { return this.maxRow; }
    getRange(a, b, c, d) {
      if (typeof a === 'string') {
        const parts = a.split(':');
        const start = a1ToRowCol(parts[0]);
        const end = parts[1] ? a1ToRowCol(parts[1]) : start;
        return new MockRange(this, start.row, start.col, end.row - start.row + 1, end.col - start.col + 1);
      }
      return new MockRange(this, a, b, c || 1, d || 1);
    }
    setFrozenRows(n) { this.frozenRows = n; }
    autoResizeColumns() {}
    setConditionalFormatRules(rules) { this.cfRules = rules; }
  }

  class MockSpreadsheet {
    constructor(id, url) {
      this.id = id;
      this.url = url;
      this.sheets = [new MockSheet('Sheet1')];
    }
    getId() { return this.id; }
    getUrl() { return this.url; }
    getSheets() { return this.sheets; }
    getSheetByName(name) {
      return this.sheets.find((s) => s.name === name) || null;
    }
    insertSheet(name) {
      const s = new MockSheet(name);
      this.sheets.push(s);
      return s;
    }
    deleteSheet(sheet) {
      this.sheets = this.sheets.filter((s) => s !== sheet);
    }
  }

  class MockFormItem {
    constructor(type, title) {
      this.type = type;
      this.title = title;
      this.required = false;
      this.choices = [];
      this.validation = null;
      this.helpText = '';
    }
    setTitle(t) { this.title = t; return this; }
    getTitle() { return this.title; }
    setRequired(b) { this.required = b; return this; }
    setChoiceValues(arr) { this.choices = arr; return this; }
    setValidation(v) { this.validation = v; return this; }
    setHelpText(h) { this.helpText = h; return this; }
  }

  class MockForm {
    constructor(title) {
      this.id = 'form_' + (forms.length + 1);
      this.title = title;
      this.items = [];
      this.description = '';
      forms.push(this);
    }
    getId() { return this.id; }
    getPublishedUrl() { return 'https://docs.google.com/forms/d/' + this.id + '/viewform'; }
    getEditUrl() { return 'https://docs.google.com/forms/d/' + this.id + '/edit'; }
    setDescription(d) { this.description = d; }
    setCollectEmail() {}
    setShowLinkToRespondAgain() {}
    addDateItem() { const it = new MockFormItem('DATE', ''); this.items.push(it); return it; }
    addTimeItem() { const it = new MockFormItem('TIME', ''); this.items.push(it); return it; }
    addListItem() { const it = new MockFormItem('LIST', ''); this.items.push(it); return it; }
    addTextItem() { const it = new MockFormItem('TEXT', ''); this.items.push(it); return it; }
    addParagraphTextItem() { const it = new MockFormItem('PARAGRAPH', ''); this.items.push(it); return it; }
  }

  const ss = new MockSpreadsheet('sheet_123', 'https://docs.google.com/spreadsheets/d/sheet_123/edit');

  const chainableBuilder = () => {
    const b = {
      requireValueInList: () => b,
      setAllowInvalid: () => b,
      whenTextContains: () => b,
      whenTextEqualTo: () => b,
      setBackground: () => b,
      setFontColor: () => b,
      setRanges: () => b,
      setHelpText: () => b,
      requireNumberGreaterThan: (n) => { b._gt = n; return b; },
      build: () => ({ ...b })
    };
    return b;
  };

  const sandbox = {
    Logger: { log: (m) => logs.push(String(m)) },
    Session: { getActiveUser: () => ({ getEmail: () => 'admin@fleetcompany.com' }) },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (k) => scriptProps.get(k) || null,
        setProperty: (k, v) => scriptProps.set(k, String(v))
      })
    },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ss,
      openById: (id) => (id === ss.id ? ss : null),
      newDataValidation: chainableBuilder,
      newConditionalFormatRule: chainableBuilder
    },
    FormApp: {
      create: (title) => new MockForm(title),
      openById: (id) => forms.find((f) => f.id === id) || null,
      createTextValidation: chainableBuilder
    },
    ScriptApp: {
      getProjectTriggers: () => triggers.slice(),
      deleteTrigger: (t) => {
        const idx = triggers.indexOf(t);
        if (idx !== -1) triggers.splice(idx, 1);
      },
      newTrigger: (fnName) => ({
        forForm: (form) => ({
          onFormSubmit: () => ({
            create: () => {
              const trig = { getHandlerFunction: () => fnName, formId: form.getId() };
              triggers.push(trig);
              return trig;
            }
          })
        })
      })
    },
    ContentService: {
      MimeType: { JSON: 'application/json' },
      createTextOutput: (txt) => ({
        _txt: txt,
        _mime: 'text/plain',
        setMimeType(m) { this._mime = m; return this; },
        getContent() { return this._txt; }
      })
    },
    Utilities: {
      newBlob: (content, contentType, name) => ({
        _content: content,
        _contentType: contentType,
        _name: name,
        getAs: (mime) => ({
          _content: content,
          _mime: mime,
          _name: name,
          setName(n) { this._name = n; return this; },
          getName() { return this._name; },
          getContentType() { return this._mime; },
          getDataAsString() { return this._content; }
        })
      })
    },
    MailApp: {
      sendEmail: (opts) => sentEmails.push(opts)
    },
    Date, Math, JSON, Number, String, Array, Object, Error, Boolean
  };

  const code = fs.readFileSync(CODE_GS_PATH, 'utf8');
  vm.createContext(sandbox);
  vm.runInContext(code, sandbox);

  return { sandbox, ss, forms, triggers, sentEmails, logs, scriptProps };
}

test('setupFormAndSheet creates 15-field Driver Trip Log form, 3 tabs, formulas, and idempotent trigger', () => {
  const { sandbox, ss, forms, triggers, logs } = createGasMock();

  const res = sandbox.setupFormAndSheet();
  assert.equal(res.tabs.length, 3);
  assert.ok(res.driverShareUrl.includes('/viewform'));
  assert.ok(res.formEditUrl.includes('/edit'));
  assert.equal(forms.length, 1);
  assert.equal(forms[0].items.length, 17, 'Google Form must have 15 core questions + Leave/Return home timings');

  const expectedTitles = [
    'Date', 'Leave home time', 'Trip start time', 'Trip end time', 'Return home time',
    'Driver name', 'Car number', 'Car model', 'Company / client', 'Officer / passenger name',
    'Pickup location', 'Drop location', 'Start km', 'End km',
    'Purpose', 'Photo proof', 'Remarks'
  ];
  assert.deepEqual(forms[0].items.map((i) => i.title), expectedTitles);

  const startKmItem = forms[0].items[12];
  const endKmItem = forms[0].items[13];
  assert.equal(startKmItem.validation._gt, 0);
  assert.equal(endKmItem.validation._gt, 0);

  // Verify 3 tabs and default Sheet1 cleanup
  assert.ok(ss.getSheetByName('Trip Log'));
  assert.ok(ss.getSheetByName('Rate Card & Lists'));
  assert.ok(ss.getSheetByName('Month-End Billing'));
  assert.equal(ss.getSheetByName('Sheet1'), null);

  // Verify Rate Card defaults
  const rateSheet = ss.getSheetByName('Rate Card & Lists');
  const rates = rateSheet.getRange('A2:B6').getValues();
  assert.deepEqual(rates, [
    ['Swift Dzire', 14],
    ['Toyota Innova', 18],
    ['Maruti Ertiga', 16],
    ['Honda City', 15],
    ['Mahindra Scorpio', 19]
  ]);
  assert.equal(rateSheet.getRange('J5').getValues()[0][0], '1234', 'Default Staff PIN should be stored');

  // Verify Month-End Billing uses SUMIFS/COUNTIFS and Approved filter
  const billingSheet = ss.getSheetByName('Month-End Billing');
  const kpiFormula = billingSheet.getRange('C6').getValues()[0][0];
  assert.ok(kpiFormula.includes('SUMIFS'));
  assert.ok(kpiFormula.includes('"Approved"'));

  // Verify idempotent trigger when setupFormAndSheet runs twice
  sandbox.setupFormAndSheet();
  assert.equal(triggers.length, 1);
  assert.ok(logs.some((l) => l.includes('Driver Share URL')));
});

test('onFormSubmit maps both FormResponse events and Drive file IDs into Trip Log with live formulas', () => {
  const { sandbox, ss } = createGasMock();
  sandbox.setupFormAndSheet();

  const mockResponseEvent = {
    response: {
      getItemResponses: () => [
        { getItem: () => ({ getTitle: () => 'Date' }), getResponse: () => '2026-11-03' },
        { getItem: () => ({ getTitle: () => 'Trip start time' }), getResponse: () => '09:30' },
        { getItem: () => ({ getTitle: () => 'Trip end time' }), getResponse: () => '11:45' },
        { getItem: () => ({ getTitle: () => 'Driver name' }), getResponse: () => 'Ramesh' },
        { getItem: () => ({ getTitle: () => 'Car number' }), getResponse: () => 'MH12 AB 1234' },
        { getItem: () => ({ getTitle: () => 'Car model' }), getResponse: () => 'Swift Dzire' },
        { getItem: () => ({ getTitle: () => 'Company / client' }), getResponse: () => 'Company A' },
        { getItem: () => ({ getTitle: () => 'Officer / passenger name' }), getResponse: () => 'Mr. Sharma' },
        { getItem: () => ({ getTitle: () => 'Pickup location' }), getResponse: () => 'Company gate' },
        { getItem: () => ({ getTitle: () => 'Drop location' }), getResponse: () => 'Airport' },
        { getItem: () => ({ getTitle: () => 'Start km' }), getResponse: () => '45200' },
        { getItem: () => ({ getTitle: () => 'End km' }), getResponse: () => '45265' },
        { getItem: () => ({ getTitle: () => 'Purpose' }), getResponse: () => 'Airport' },
        { getItem: () => ({ getTitle: () => 'Photo proof' }), getResponse: () => ['driveFileId999'] },
        { getItem: () => ({ getTitle: () => 'Remarks' }), getResponse: () => 'Toll paid' }
      ]
    }
  };

  const created = sandbox.onFormSubmit(mockResponseEvent);
  assert.equal(created.tripId, 'TRP-2026-001');
  assert.equal(created.totalKm, 65);
  assert.equal(created.ratePerKm, 14);
  assert.equal(created.tripAmount, 910);
  assert.equal(created.auditFlag, '✅ Normal');
  assert.equal(created.photoProof, 'https://drive.google.com/file/d/driveFileId999/view');

  const tripSheet = ss.getSheetByName('Trip Log');
  const row2 = tripSheet.getRange('A2:Y2').getValues()[0];
  assert.equal(row2[13], '=M2-L2');
  assert.ok(String(row2[15]).includes('VLOOKUP(G2'));
  assert.equal(row2[16], '=IF(N2<=0,0,N2*P2)');
  assert.ok(String(row2[17]).includes('High km (>300)'));
  assert.ok(String(row2[23]).includes('TIMEVALUE(D2)-TIMEVALUE(C2)'));
  assert.ok(String(row2[24]).includes('TIMEVALUE(W2)-TIMEVALUE(V2)'));
});

test('doPost and doGet enforce Staff PIN separation and support submitTrip, updateStatus, updateRates, driverConfig', () => {
  const { sandbox } = createGasMock();
  sandbox.setupFormAndSheet();

  // 1. driverConfig returns dropdowns only (no trips or rates)
  const driverCfg = JSON.parse(sandbox.doGet({ parameter: { action: 'driverConfig' } }).getContent());
  assert.equal(driverCfg.ok, true);
  assert.ok(Array.isArray(driverCfg.lists.drivers));
  assert.equal(driverCfg.trips, undefined);
  assert.equal(driverCfg.rateCard, undefined);

  // 2. submitTrip via doPost (driver cannot self-approve without PIN)
  const postSubmit = sandbox.doPost({
    postData: {
      contents: JSON.stringify({
        action: 'submitTrip',
        trip: {
          date: '2026-11-04',
          startTime: '08:00',
          endTime: '18:00',
          driverName: 'Suresh',
          carNumber: 'MH12 CD 5678',
          carModel: 'Toyota Innova',
          company: 'Company B',
          passenger: 'Ms. Deshmukh',
          pickupLocation: 'Pune',
          dropLocation: 'Mumbai',
          startKm: 61400,
          endKm: 61742,
          purpose: 'Outstation',
          remarks: 'Expressway',
          approvalStatus: 'Approved'
        }
      })
    }
  });

  const submitRes = JSON.parse(postSubmit.getContent());
  assert.equal(submitRes.ok, true);
  assert.equal(submitRes.trip.totalKm, 342);
  assert.equal(submitRes.trip.auditFlag, '⚠️ High km (>300)');
  assert.equal(submitRes.trip.approvalStatus, 'Pending', 'Driver submit must force Pending status');

  // 3. Unauthorized getTrips & updateStatus without PIN must be rejected
  const unauthGet = JSON.parse(sandbox.doGet({ parameter: { action: 'getTrips', pin: '0000' } }).getContent());
  assert.equal(unauthGet.ok, false);
  assert.equal(unauthGet.unauthorized, true);

  const unauthApprove = JSON.parse(sandbox.doPost({
    postData: {
      contents: JSON.stringify({ action: 'updateStatus', tripId: submitRes.trip.tripId, approvalStatus: 'Approved', pin: '9999' })
    }
  }).getContent());
  assert.equal(unauthApprove.ok, false);

  // 4. updateStatus via doPost with valid PIN
  const postApprove = sandbox.doPost({
    postData: {
      contents: JSON.stringify({
        action: 'updateStatus',
        pin: '1234',
        tripId: submitRes.trip.tripId,
        approvalStatus: 'Approved'
      })
    }
  });
  assert.equal(JSON.parse(postApprove.getContent()).trip.approvalStatus, 'Approved');

  // 5. updateTiming via doPost with valid PIN
  const postTiming = sandbox.doPost({
    postData: {
      contents: JSON.stringify({
        action: 'updateTiming',
        pin: '1234',
        tripId: submitRes.trip.tripId,
        leaveHomeTime: '07:15',
        startTime: '08:00',
        endTime: '18:15',
        returnHomeTime: '19:10'
      })
    }
  });
  const timingRes = JSON.parse(postTiming.getContent());
  assert.equal(timingRes.ok, true);
  assert.equal(timingRes.trip.leaveHomeTime, '07:15');
  assert.equal(timingRes.trip.returnHomeTime, '19:10');

  // 6. updateRates via doPost with valid PIN
  const postRates = sandbox.doPost({
    postData: {
      contents: JSON.stringify({
        action: 'updateRates',
        pin: '1234',
        rateCard: { 'Toyota Innova': 20 }
      })
    }
  });
  assert.equal(JSON.parse(postRates.getContent()).rateCard['Toyota Innova'], 20);

  // 7. doGet with valid PIN returns updated trips, timings, and rates
  const getRes = JSON.parse(sandbox.doGet({ parameter: { action: 'getTrips', pin: '1234' } }).getContent());
  assert.equal(getRes.ok, true);
  assert.equal(getRes.trips.length, 1);
  assert.equal(getRes.trips[0].approvalStatus, 'Approved');
  assert.equal(getRes.trips[0].leaveHomeTime, '07:15');
  assert.equal(getRes.trips[0].returnHomeTime, '19:10');
  assert.equal(getRes.rateCard['Toyota Innova'], 20);

  // 8. updateLists via doPost adds a new driver, car, and company, reflected in driverConfig
  const postLists = sandbox.doPost({
    postData: {
      contents: JSON.stringify({
        action: 'updateLists',
        pin: '1234',
        lists: {
          drivers: ['Ramesh', 'Amit'],
          vehicles: ['MH12 AB 1234', 'MH12 XY 9999'],
          vehicleModels: { 'MH12 AB 1234': 'Swift Dzire', 'MH12 XY 9999': 'Toyota Innova' },
          companies: ['Company A', 'Tata Motors'],
          purposes: ['Airport', 'VIP Pickup']
        }
      })
    }
  });
  const listsRes = JSON.parse(postLists.getContent());
  assert.equal(listsRes.ok, true);
  assert.ok(listsRes.lists.drivers.includes('Amit'));
  assert.ok(listsRes.lists.companies.includes('Tata Motors'));
  assert.equal(listsRes.lists.vehicleModels['MH12 XY 9999'], 'Toyota Innova');

  const updatedDriverCfg = JSON.parse(sandbox.doGet({ parameter: { action: 'driverConfig' } }).getContent());
  assert.ok(updatedDriverCfg.lists.drivers.includes('Amit'));
  assert.ok(updatedDriverCfg.lists.companies.includes('Tata Motors'));
});

test('sendMonthlyPDFSummary emails per-company PDFs only for Approved trips in target month', () => {
  const { sandbox, sentEmails } = createGasMock();
  sandbox.setupFormAndSheet();

  // Add 1 Approved trip in Nov 2026 (Company A), 1 Pending trip in Nov 2026 (Company B), 1 Approved in Nov 2026 (Company C)
  sandbox.doPost({
    postData: {
      contents: JSON.stringify({
        action: 'submitTrip',
        pin: '1234',
        trip: {
          date: '2026-11-03', startTime: '09:30', endTime: '11:45',
          driverName: 'Ramesh', carNumber: 'MH12 AB 1234', carModel: 'Swift Dzire',
          company: 'Company A', passenger: 'Mr. Sharma',
          pickupLocation: 'Gate', dropLocation: 'Airport',
          startKm: 45200, endKm: 45265, purpose: 'Airport', approvalStatus: 'Approved'
        }
      })
    }
  });

  sandbox.doPost({
    postData: {
      contents: JSON.stringify({
        action: 'submitTrip',
        pin: '1234',
        trip: {
          date: '2026-11-04', startTime: '10:00', endTime: '12:00',
          driverName: 'Suresh', carNumber: 'MH12 CD 5678', carModel: 'Toyota Innova',
          company: 'Company B', passenger: 'Ms. Rao',
          pickupLocation: 'Office', dropLocation: 'Plant',
          startKm: 1000, endKm: 1100, purpose: 'Site inspection', approvalStatus: 'Pending'
        }
      })
    }
  });

  sandbox.doPost({
    postData: {
      contents: JSON.stringify({
        action: 'submitTrip',
        pin: '1234',
        trip: {
          date: '2026-11-10', startTime: '14:00', endTime: '16:00',
          driverName: 'Vikram', carNumber: 'MH14 GH 3456', carModel: 'Honda City',
          company: 'Company C', passenger: 'Mr. Patel',
          pickupLocation: 'HQ', dropLocation: 'Client',
          startKm: 2000, endKm: 2050, purpose: 'Client meeting', approvalStatus: 'Approved'
        }
      })
    }
  });

  const summary = sandbox.sendMonthlyPDFSummary(2026, 11);
  assert.equal(summary.sent, true);
  assert.equal(summary.companies, 2, 'Only Company A and Company C had Approved trips');
  assert.equal(summary.approvedTrips, 2);
  assert.equal(summary.grandTotalKm, 115);
  assert.equal(sentEmails.length, 1);
  assert.equal(sentEmails[0].to, 'admin@fleetcompany.com');
  assert.equal(sentEmails[0].attachments.length, 2);
  assert.ok(sentEmails[0].attachments[0].getName().endsWith('.pdf'));

  // Month with no approved trips should not send email
  const emptySummary = sandbox.sendMonthlyPDFSummary(2026, 12);
  assert.equal(emptySummary.sent, false);
});
