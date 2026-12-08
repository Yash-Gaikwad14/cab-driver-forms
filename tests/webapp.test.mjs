import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';

const driverHtml = fs.readFileSync(path.resolve('driver.html'), 'utf8');
const officeHtml = fs.readFileSync(path.resolve('office.html'), 'utf8');
const indexHtml = fs.readFileSync(path.resolve('index.html'), 'utf8');

function extractInlineScript(htmlContent) {
  const matches = [...htmlContent.matchAll(/<script>([\s\S]*?)<\/script>/g)];
  assert.ok(matches.length >= 1, 'Expected inline script block');
  return matches[matches.length - 1][1];
}

function createDomStub(htmlContent, url = 'http://127.0.0.1:3000/') {
  const elements = new Map();
  const storage = new Map();

  function makeEl(id) {
    return {
      id,
      value: '',
      textContent: '',
      innerHTML: '',
      className: '',
      src: '',
      href: '',
      disabled: false,
      options: [],
      children: [],
      files: [],
      listeners: {},
      classList: {
        _set: new Set(),
        add(...cls) { cls.forEach((c) => this._set.add(c)); },
        remove(...cls) { cls.forEach((c) => this._set.delete(c)); },
        toggle(c) { if (this._set.has(c)) this._set.delete(c); else this._set.add(c); },
        contains(c) { return this._set.has(c); }
      },
      addEventListener(evt, fn) {
        this.listeners[evt] = this.listeners[evt] || [];
        this.listeners[evt].push(fn);
      },
      dispatchEvent(evt) {
        const eventObj = { target: this, preventDefault: () => {}, ...evt };
        (this.listeners[eventObj.type] || []).forEach((fn) => fn(eventObj));
      },
      appendChild(child) {
        this.children.push(child);
        if (child && child.value !== undefined) this.options.push(child);
      },
      remove() {},
      scrollIntoView() {},
      click() {},
      querySelectorAll() { return []; },
      getAttribute() { return ''; }
    };
  }

  // Pre-seed all element IDs found in htmlContent
  for (const m of htmlContent.matchAll(/id="([^"]+)"/g)) {
    elements.set(m[1], makeEl(m[1]));
  }

  const parsedUrl = new URL(url);
  const windowObj = {
    location: {
      href: url,
      search: parsedUrl.search,
      protocol: parsedUrl.protocol,
      hostname: parsedUrl.hostname,
      origin: parsedUrl.origin
    },
    localStorage: {
      getItem: (k) => (storage.has(k) ? storage.get(k) : null),
      setItem: (k, v) => storage.set(k, String(v))
    },
    document: {
      readyState: 'complete',
      body: makeEl('body'),
      getElementById: (id) => {
        if (!elements.has(id)) elements.set(id, makeEl(id));
        return elements.get(id);
      },
      createElement: (tag) => makeEl(tag + '_' + Math.random()),
      addEventListener: () => {}
    },
    navigator: { clipboard: { writeText: async () => {} } },
    URL: { createObjectURL: () => 'blob:mock', revokeObjectURL: () => {} },
    Blob: class MockBlob {},
    URLSearchParams,
    addEventListener: () => {},
    fetch: async () => ({ json: async () => ({ ok: false }) }),
    setTimeout: () => 0,
    encodeURIComponent,
    Number, String, Array, Object, Math, Date, JSON, Boolean, Error, Set
  };
  windowObj.window = windowObj;

  const ctx = vm.createContext(windowObj);
  vm.runInContext(
    'var document = window.document; var localStorage = window.localStorage; var navigator = window.navigator; var URL = window.URL; var Blob = window.Blob; var fetch = window.fetch; var URLSearchParams = window.URLSearchParams;',
    ctx
  );
  vm.runInContext(extractInlineScript(htmlContent), ctx);

  return { window: ctx.window, elements, storage };
}

test('Portal separation: driver.html contains no office billing, rates, or staff login links', () => {
  assert.ok(indexHtml.includes('driver.html'));
  assert.ok(indexHtml.includes('office.html'));

  // Driver page must NOT contain office dashboard elements, rate cards, or revenue UI
  assert.equal(driverHtml.includes('office.html'), false);
  assert.equal(driverHtml.includes('Rate Card Manager'), false);
  assert.equal(driverHtml.includes('Billable Revenue'), false);
  assert.equal(driverHtml.includes('Approval Status'), false);

  const requiredDriverIds = [
    'd-driver', 'd-car-number', 'd-car-model', 'd-date', 'd-leave-home-time',
    'd-start-time', 'd-end-time', 'd-return-home-time', 'd-company', 'd-passenger',
    'd-pickup', 'd-drop', 'd-start-km', 'd-end-km', 'd-purpose',
    'd-photo-file', 'd-photo-url', 'd-remarks'
  ];
  requiredDriverIds.forEach((id) => {
    assert.ok(driverHtml.includes('id="' + id + '"'), 'Missing driver field id: ' + id);
  });
});

test('driver.html auto-selects Car Model from Car Number, calculates Home-to-Home vs Trip timing, and saves offline queue', async () => {
  const { window, elements } = createDomStub(driverHtml);
  const DriverApp = window.DriverApp;

  // Timing panel: Leave Home 08:30, Pickup 09:00, Drop 11:00 (2h), Return Home 11:45 (3h 15m -> 1h 15m diff)
  elements.get('d-leave-home-time').value = '08:30';
  elements.get('d-start-time').value = '09:00';
  elements.get('d-end-time').value = '11:00';
  elements.get('d-return-home-time').value = '11:45';
  DriverApp.updateLiveTiming();
  assert.equal(elements.get('d-live-trip-dur').textContent, '2h 0m');
  assert.equal(elements.get('d-live-duty-dur').textContent, '3h 15m');
  assert.equal(elements.get('d-live-transit-dur').textContent, '1h 15m');

  // Selecting MH12 CD 5678 auto-selects Toyota Innova
  elements.get('d-car-number').value = 'MH12 CD 5678';
  elements.get('d-car-number').dispatchEvent({ type: 'change' });
  assert.equal(elements.get('d-car-model').value, 'Toyota Innova');
  assert.equal(elements.get('d-model-label').textContent, 'Toyota Innova');

  // Invalid km warning (End <= Start)
  elements.get('d-start-km').value = '500';
  elements.get('d-end-km').value = '450';
  elements.get('d-end-km').dispatchEvent({ type: 'input' });
  assert.equal(elements.get('d-live-km').textContent, '-50 km');
  assert.ok(elements.get('d-km-warning').textContent.includes('Check meter'));

  // High km (>300) warning
  elements.get('d-end-km').value = '850';
  elements.get('d-end-km').dispatchEvent({ type: 'input' });
  assert.equal(elements.get('d-live-km').textContent, '350 km');
  assert.ok(elements.get('d-km-warning').textContent.includes('300 km'));

  // Submit valid trip while offline -> saved to offline queue & pre-fills next Start km
  elements.get('d-date').value = '2026-11-25';
  elements.get('d-start-time').value = '09:00';
  elements.get('d-end-time').value = '11:00';
  elements.get('d-driver').value = 'Ramesh';
  elements.get('d-company').value = 'Company A';
  elements.get('d-passenger').value = 'Mr. Sharma';
  elements.get('d-pickup').value = 'Gate';
  elements.get('d-drop').value = 'Airport';
  elements.get('d-start-km').value = '1000';
  elements.get('d-end-km').value = '1065';
  elements.get('d-purpose').value = 'Airport';

  elements.get('driver-form').dispatchEvent({ type: 'submit' });
  await new Promise((r) => setTimeout(r, 20));

  assert.equal(elements.get('offline-queue-count').textContent, '1');
  assert.equal(elements.get('success-screen').classList.contains('hidden'), false);
  DriverApp.startNextTrip();
  assert.equal(elements.get('d-start-km').value, 1065);
});

test('office.html stays PIN-locked, unlocks with PIN 1234, detects odometer gaps, and calculates billing', async () => {
  const { window, elements } = createDomStub(officeHtml, 'file:///C:/office.html');
  const OfficeApp = window.OfficeApp;

  assert.equal(OfficeApp.getState().unlocked, false);

  // Wrong PIN in demo mode keeps locked
  elements.get('login-pin').value = '9999';
  elements.get('login-api-url').value = '';
  elements.get('staff-login-form').dispatchEvent({ type: 'submit' });
  await new Promise((r) => setTimeout(r, 20));
  assert.equal(OfficeApp.getState().unlocked, false);
  assert.equal(elements.get('login-error').classList.contains('hidden'), false);

  // Correct PIN 1234 unlocks dashboard
  elements.get('login-pin').value = '1234';
  elements.get('staff-login-form').dispatchEvent({ type: 'submit' });
  await new Promise((r) => setTimeout(r, 20));
  assert.equal(OfficeApp.getState().unlocked, true);
  assert.equal(String(elements.get('kpi-total-trips').textContent), '7');
  assert.equal(String(elements.get('kpi-pending-audits').textContent), '3');
  assert.equal(elements.get('kpi-approved-km').textContent, '173 km');
  assert.ok(elements.get('kpi-revenue').textContent.includes('2,464.00'));

  // Odometer continuity gap check
  const gaps = OfficeApp.computeOdometerGaps([
    { tripId: 'T1', carNumber: 'MH12 AB 1234', startKm: 100, endKm: 150 },
    { tripId: 'T2', carNumber: 'MH12 AB 1234', startKm: 175, endKm: 200 }
  ]);
  assert.equal(gaps.T2, 25);

  // Approve pending high-km trip TRP-2026-002 (+342 km * 18 = +6156)
  await OfficeApp.setStatus('TRP-2026-002', 'Approved');
  assert.equal(elements.get('kpi-approved-km').textContent, '515 km');
  assert.ok(elements.get('kpi-revenue').textContent.includes('8,620.00'));

  // Staff edits timing on TRP-2026-001 via Timing Edit Modal
  OfficeApp.openTimingModal('TRP-2026-001');
  assert.equal(elements.get('timing-modal').classList.contains('hidden'), false);
  elements.get('tm-leave-home').value = '08:30';
  elements.get('tm-start').value = '09:30';
  elements.get('tm-end').value = '12:00';
  elements.get('tm-return-home').value = '13:00';
  elements.get('timing-edit-form').dispatchEvent({ type: 'submit' });
  await new Promise((r) => setTimeout(r, 20));
  assert.equal(elements.get('timing-modal').classList.contains('hidden'), true);
  const edited = OfficeApp.getState().trips.find((t) => t.tripId === 'TRP-2026-001');
  assert.equal(edited.leaveHomeTime, '08:30');
  assert.equal(edited.returnHomeTime, '13:00');
  const tm = OfficeApp.computeTimingMetrics(edited);
  assert.equal(tm.tripMins, 150);
  assert.equal(tm.dutyMins, 270);
  assert.equal(tm.transitMins, 120);

  // Staff edits Driver Form dropdown lists (adds driver, company, and car)
  OfficeApp.openListsModal();
  assert.equal(elements.get('lists-modal').classList.contains('hidden'), false);
  elements.get('lm-new-driver').value = 'Amit';
  OfficeApp.addListItem('drivers');
  elements.get('lm-new-company').value = 'Tata Motors';
  OfficeApp.addListItem('companies');
  elements.get('lm-new-car-number').value = 'MH12 XY 9999';
  elements.get('lm-new-car-model').value = 'Toyota Innova';
  OfficeApp.addListItem('vehicles');
  await OfficeApp.saveListsToServer();
  assert.equal(elements.get('lists-modal').classList.contains('hidden'), true);
  assert.ok(OfficeApp.getState().lists.drivers.includes('Amit'));
  assert.ok(OfficeApp.getState().lists.companies.includes('Tata Motors'));
  assert.equal(OfficeApp.getState().lists.vehicleModels['MH12 XY 9999'], 'Toyota Innova');
});
