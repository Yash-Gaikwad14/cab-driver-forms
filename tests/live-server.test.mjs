import test from 'node:test';
import assert from 'node:assert/strict';
import { createAppServer } from '../server.mjs';

test('Live HTTP Server end-to-end flow: Driver submits trip -> PIN-protected Office audits & updates rates', async () => {
  const server = createAppServer({ persistFile: null, staffPin: '1234' });
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  const { port } = server.address();
  const baseUrl = `http://127.0.0.1:${port}`;

  try {
    // 1. HTML pages are served cleanly
    const [rIndex, rDriver, rOffice] = await Promise.all([
      fetch(`${baseUrl}/`),
      fetch(`${baseUrl}/driver.html`),
      fetch(`${baseUrl}/office.html`)
    ]);
    assert.equal(rIndex.status, 200);
    assert.equal(rDriver.status, 200);
    assert.equal(rOffice.status, 200);

    // 2. Driver fetches public config (lists + latestKmByVehicle, no sensitive trips/rates)
    const cfgRes = await fetch(`${baseUrl}/api?action=driverConfig`);
    assert.equal(cfgRes.status, 200);
    const cfg = await cfgRes.json();
    assert.equal(cfg.ok, true);
    assert.ok(cfg.lists.drivers.includes('Ramesh'));
    assert.equal(cfg.latestKmByVehicle['MH12 AB 1234'], 45331);
    assert.equal(cfg.trips, undefined);
    assert.equal(cfg.rateCard, undefined);

    // 3. Unauthorized access to getTrips is blocked with 401
    const unauthTrips = await fetch(`${baseUrl}/api?action=getTrips&pin=0000`);
    assert.equal(unauthTrips.status, 401);

    // 4. Driver submits a new trip (attempting self-approval is stripped to Pending)
    const submitRes = await fetch(`${baseUrl}/api`, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({
        action: 'submitTrip',
        trip: {
          date: '2026-11-28',
          leaveHomeTime: '08:20',
          startTime: '09:00',
          endTime: '11:30',
          returnHomeTime: '12:15',
          driverName: 'Ramesh',
          carNumber: 'MH12 AB 1234',
          carModel: 'Swift Dzire',
          company: 'Company A',
          passenger: 'Mr. Rao',
          pickupLocation: 'HQ Gate',
          dropLocation: 'Airport',
          startKm: 45331,
          endKm: 45401,
          purpose: 'Airport',
          remarks: 'Toll Rs 100',
          approvalStatus: 'Approved'
        }
      })
    });
    assert.equal(submitRes.status, 200);
    const created = await submitRes.json();
    assert.equal(created.ok, true);
    assert.equal(created.trip.tripId, 'TRP-2026-008');
    assert.equal(created.trip.totalKm, 70);
    assert.equal(created.trip.leaveHomeTime, '08:20');
    assert.equal(created.trip.returnHomeTime, '12:15');
    assert.equal(created.trip.approvalStatus, 'Pending');

    // 5. Office verifies PIN and pulls live trips including TRP-2026-008
    const officeRes = await fetch(`${baseUrl}/api?action=getTrips&pin=1234`);
    assert.equal(officeRes.status, 200);
    const officeData = await officeRes.json();
    assert.equal(officeData.trips.length, 8);
    assert.equal(officeData.trips[7].tripId, 'TRP-2026-008');

    // 6. Office approves TRP-2026-008, edits timing, and updates rate card
    const approveRes = await fetch(`${baseUrl}/api`, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({
        action: 'updateStatus',
        pin: '1234',
        tripId: 'TRP-2026-008',
        approvalStatus: 'Approved'
      })
    });
    assert.equal((await approveRes.json()).trip.approvalStatus, 'Approved');

    const timingRes = await fetch(`${baseUrl}/api`, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({
        action: 'updateTiming',
        pin: '1234',
        tripId: 'TRP-2026-008',
        leaveHomeTime: '08:15',
        startTime: '09:00',
        endTime: '11:45',
        returnHomeTime: '12:30'
      })
    });
    const timingJson = await timingRes.json();
    assert.equal(timingJson.ok, true);
    assert.equal(timingJson.trip.leaveHomeTime, '08:15');
    assert.equal(timingJson.trip.returnHomeTime, '12:30');

    const rateRes = await fetch(`${baseUrl}/api`, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({
        action: 'updateRates',
        pin: '1234',
        rateCard: { 'Swift Dzire': 16 }
      })
    });
    assert.equal((await rateRes.json()).rateCard['Swift Dzire'], 16);

    // 7. Office updates Driver Form lists (adds Amit & Tata Motors) -> Driver Config reflects immediately
    const listsRes = await fetch(`${baseUrl}/api`, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({
        action: 'updateLists',
        pin: '1234',
        lists: {
          drivers: ['Ramesh', 'Suresh', 'Amit'],
          vehicles: ['MH12 AB 1234', 'MH12 XY 9999'],
          vehicleModels: { 'MH12 AB 1234': 'Swift Dzire', 'MH12 XY 9999': 'Toyota Innova' },
          companies: ['Company A', 'Tata Motors'],
          purposes: ['Airport', 'VIP Pickup']
        }
      })
    });
    assert.equal((await listsRes.json()).ok, true);

    const cfgAfter = await (await fetch(`${baseUrl}/api?action=driverConfig`)).json();
    assert.ok(cfgAfter.lists.drivers.includes('Amit'));
    assert.ok(cfgAfter.lists.companies.includes('Tata Motors'));
    assert.equal(cfgAfter.lists.vehicleModels['MH12 XY 9999'], 'Toyota Innova');
  } finally {
    server.close();
  }
});
