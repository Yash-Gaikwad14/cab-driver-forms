/**
 * ============================================================================
 * Fleet & Driver Trip Management System — Google Apps Script Backend (Code.gs)
 * ============================================================================
 * 100% Free Stack (Google Forms + Google Sheets + Google Drive + MailApp)
 * Zero paid APIs or external billing required.
 *
 * Functions:
 *  1. setupFormAndSheet()       - Creates "Driver Trip Log" Google Form (15 fields
 *                                 + >0 km validation), 3 Google Sheet tabs, and
 *                                 an idempotent onFormSubmit trigger.
 *  2. onFormSubmit(e)           - Syncs Google Form submissions to "Trip Log"
 *                                 with sequential Trip IDs & live formulas.
 *  3. doGet(e) / doPost(e)      - Role-separated Web App API:
 *                                  * Drivers: ?action=driverConfig (dropdowns &
 *                                    last km only — NO billing/rates/trips) and
 *                                    POST submitTrip (with free Google Drive
 *                                    photo upload).
 *                                  * Office Staff (PIN-protected): getTrips,
 *                                    updateStatus, updateRates, verifyPin.
 *  4. sendMonthlyPDFSummary()   - Emails per-company PDF statements for
 *                                 Approved trips only.
 * ============================================================================
 */

var SHEET_TABS = {
  TRIP_LOG: 'Trip Log',
  RATE_CARD: 'Rate Card & Lists',
  BILLING: 'Month-End Billing'
};

var FORM_TITLE = 'Driver Trip Log';
var PHOTO_FOLDER_NAME = 'Cab Trip Photo Proofs';
var DEFAULT_STAFF_PIN = '1234';

var DEFAULT_RATE_CARD = [
  ['Swift Dzire', 14],
  ['Toyota Innova', 18],
  ['Maruti Ertiga', 16],
  ['Honda City', 15],
  ['Mahindra Scorpio', 19]
];

var DEFAULT_DRIVERS = ['Ramesh', 'Suresh', 'Mahesh', 'Vikram', 'Rajesh'];
var DEFAULT_VEHICLES = [
  'MH12 AB 1234',
  'MH12 CD 5678',
  'MH12 EF 9012',
  'MH14 GH 3456',
  'MH12 IJ 7890'
];
var DEFAULT_VEHICLE_MODELS = {
  'MH12 AB 1234': 'Swift Dzire',
  'MH12 CD 5678': 'Toyota Innova',
  'MH12 EF 9012': 'Maruti Ertiga',
  'MH14 GH 3456': 'Honda City',
  'MH12 IJ 7890': 'Mahindra Scorpio'
};
var DEFAULT_COMPANIES = [
  'Company A',
  'Company B',
  'Company C',
  'TechCorp India',
  'Apex Logistics'
];
var DEFAULT_PURPOSES = [
  'Office visit',
  'Airport',
  'Client meeting',
  'Outstation',
  'Site inspection'
];

var APPROVAL_STATUSES = ['Pending', 'Approved', 'Flagged'];
var HIGH_KM_THRESHOLD = 300;

/**
 * Main setup entry point.
 * Configures the 3 Google Sheet tabs, creates the "Driver Trip Log" Google Form
 * with all 15 questions, logs URLs, and installs the onFormSubmit trigger.
 *
 * @return {Object} Created/updated resource URLs and IDs.
 */
function setupFormAndSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('No active spreadsheet found. Run this script bound to a Google Sheet.');
  }

  var rateSheet = setupRateCardTab_(ss);
  var tripSheet = setupTripLogTab_(ss);
  setupMonthEndBillingTab_(ss);

  var defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 3 && defaultSheet.getLastRow() === 0) {
    ss.deleteSheet(defaultSheet);
  }

  var form = createOrUpdateDriverForm_();
  installFormSubmitTrigger_(form);

  var props = PropertiesService.getScriptProperties();
  props.setProperty('SPREADSHEET_ID', ss.getId());
  props.setProperty('FORM_ID', form.getId());

  var driverUrl = form.getPublishedUrl();
  var editUrl = form.getEditUrl();

  Logger.log('=== Fleet & Driver Trip Management Setup Complete ===');
  Logger.log('Spreadsheet URL: ' + ss.getUrl());
  Logger.log('Driver Share URL (Google Form): ' + driverUrl);
  Logger.log('Form Edit URL: ' + editUrl);
  Logger.log('Default Office Staff PIN: ' + getStaffPin_(ss) + ' (change in Rate Card & Lists -> J5)');

  return {
    spreadsheetId: ss.getId(),
    spreadsheetUrl: ss.getUrl(),
    formId: form.getId(),
    driverShareUrl: driverUrl,
    formEditUrl: editUrl,
    tabs: [tripSheet.getName(), rateSheet.getName(), SHEET_TABS.BILLING]
  };
}

/**
 * Sets up the "Rate Card & Lists" tab with Car Model rates, Drivers,
 * Fleet Vehicles + Mapped Models, Companies, Purposes, and Staff PIN.
 * @private
 */
function setupRateCardTab_(ss) {
  var sheet = getOrCreateSheet_(ss, SHEET_TABS.RATE_CARD);
  if (sheet.getLastRow() > 0) {
    return sheet;
  }

  sheet.getRange('A1:B1').setValues([['Car Model', 'Rate/km (₹)']]);
  sheet.getRange('D1:H1').setValues([
    ['Driver Name', 'Car Number', 'Company / Client', 'Purpose', 'Mapped Car Model']
  ]);
  sheet.getRange('I1:J1').setValues([['Setting', 'Value']]);

  ['A1:B1', 'D1:H1', 'I1:J1'].forEach(function (rng) {
    sheet
      .getRange(rng)
      .setBackground('#0f172a')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
  });

  sheet.getRange(2, 1, DEFAULT_RATE_CARD.length, 2).setValues(DEFAULT_RATE_CARD);
  sheet.getRange(2, 2, 20, 1).setNumberFormat('₹#,##0.00');

  writeColumnList_(sheet, 4, 2, DEFAULT_DRIVERS);
  writeColumnList_(sheet, 5, 2, DEFAULT_VEHICLES);
  writeColumnList_(sheet, 6, 2, DEFAULT_COMPANIES);
  writeColumnList_(sheet, 7, 2, DEFAULT_PURPOSES);
  writeColumnList_(
    sheet,
    8,
    2,
    DEFAULT_VEHICLES.map(function (v) {
      return DEFAULT_VEHICLE_MODELS[v] || DEFAULT_RATE_CARD[0][0];
    })
  );

  var adminEmail = '';
  try {
    adminEmail = Session.getActiveUser().getEmail() || '';
  } catch (err) {
    adminEmail = '';
  }

  sheet.getRange(2, 9, 4, 2).setValues([
    ['Admin Email', adminEmail || 'fleet-admin@example.com'],
    ['High km Threshold', HIGH_KM_THRESHOLD],
    ['Currency Symbol', '₹'],
    ['Staff PIN', DEFAULT_STAFF_PIN]
  ]);
  sheet.getRange('J5').setNumberFormat('@');

  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, 10);
  return sheet;
}

/**
 * Sets up the "Trip Log" tab with 25 columns (15 core + audit/billing + home-to-home timing).
 * @private
 */
function setupTripLogTab_(ss) {
  var sheet = getOrCreateSheet_(ss, SHEET_TABS.TRIP_LOG);
  var headers = [
    'Trip ID',
    'Date',
    'Start Time',
    'End Time',
    'Driver Name',
    'Car Number',
    'Car Model',
    'Company / Client',
    'Passenger / Officer',
    'Pickup Location',
    'Drop Location',
    'Start km',
    'End km',
    'Total km',
    'Purpose',
    'Rate/km (₹)',
    'Trip Amount (₹)',
    'Audit Flag',
    'Approval Status',
    'Remarks',
    'Photo Proof',
    'Leave Home Time',
    'Return Home Time',
    'Trip Duration (hrs)',
    'Total Duty (hrs)'
  ];

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }

  sheet
    .getRange(1, 1, 1, headers.length)
    .setBackground('#0f172a')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setWrap(true);

  sheet.setFrozenRows(1);

  sheet.getRange('B2:B1000').setNumberFormat('dd-mmm-yyyy');
  sheet.getRange('L2:N1000').setNumberFormat('#,##0');
  sheet.getRange('P2:Q1000').setNumberFormat('₹#,##0.00');
  sheet.getRange('X2:Y1000').setNumberFormat('0.00');

  var statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(APPROVAL_STATUSES, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange('S2:S1000').setDataValidation(statusRule);

  var rules = [];
  var flagRange = sheet.getRange('R2:R1000');
  var statusRange = sheet.getRange('S2:S1000');

  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextContains('Invalid km')
      .setBackground('#fee2e2')
      .setFontColor('#991b1b')
      .setRanges([flagRange])
      .build()
  );
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextContains('High km')
      .setBackground('#fef3c7')
      .setFontColor('#92400e')
      .setRanges([flagRange])
      .build()
  );
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextContains('Normal')
      .setBackground('#dcfce7')
      .setFontColor('#166534')
      .setRanges([flagRange])
      .build()
  );
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Approved')
      .setBackground('#dcfce7')
      .setFontColor('#166534')
      .setRanges([statusRange])
      .build()
  );
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Flagged')
      .setBackground('#fee2e2')
      .setFontColor('#991b1b')
      .setRanges([statusRange])
      .build()
  );
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Pending')
      .setBackground('#e0f2fe')
      .setFontColor('#075985')
      .setRanges([statusRange])
      .build()
  );

  sheet.setConditionalFormatRules(rules);
  sheet.autoResizeColumns(1, headers.length);
  return sheet;
}

/**
 * Sets up the "Month-End Billing" tab using SUMIFS and COUNTIFS filtered by
 * Company and Date Range, counting ONLY "Approved" trips, plus Driver Utilization.
 * @private
 */
function setupMonthEndBillingTab_(ss) {
  var sheet = getOrCreateSheet_(ss, SHEET_TABS.BILLING);
  if (sheet.getLastRow() > 0) {
    return sheet;
  }

  sheet.getRange('A1:F1').merge().setValue('MONTH-END BILLING & DRIVER UTILIZATION SUMMARY');
  sheet
    .getRange('A1:F1')
    .setBackground('#0f172a')
    .setFontColor('#ffffff')
    .setFontSize(13)
    .setFontWeight('bold');

  sheet.getRange('A3').setValue('Company Filter:').setFontWeight('bold');
  sheet.getRange('B3').setValue('All');
  var companyFilterRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['All'].concat(DEFAULT_COMPANIES), true)
    .setAllowInvalid(true)
    .build();
  sheet.getRange('B3').setDataValidation(companyFilterRule).setBackground('#f8fafc');

  sheet.getRange('C3').setValue('Start Date:').setFontWeight('bold');
  sheet
    .getRange('D3')
    .setFormula('=EOMONTH(TODAY(),-1)+1')
    .setNumberFormat('dd-mmm-yyyy')
    .setBackground('#f8fafc');

  sheet.getRange('E3').setValue('End Date:').setFontWeight('bold');
  sheet
    .getRange('F3')
    .setFormula('=EOMONTH(TODAY(),0)')
    .setNumberFormat('dd-mmm-yyyy')
    .setBackground('#f8fafc');

  sheet.getRange('A5:D5').setValues([
    ['Approved Trips (Filtered)', 'Approved Total km', 'Billable Revenue (₹)', 'Pending Audits (In Range)']
  ]);
  sheet
    .getRange('A5:D5')
    .setBackground('#1e293b')
    .setFontColor('#ffffff')
    .setFontWeight('bold');

  var companyCriteria = 'IF($B$3="All","*",$B$3)';
  sheet
    .getRange('A6')
    .setFormula(
      '=COUNTIFS(\'Trip Log\'!$H$2:$H,' +
        companyCriteria +
        ',\'Trip Log\'!$B$2:$B,">="&$D$3,\'Trip Log\'!$B$2:$B,"<="&$F$3,\'Trip Log\'!$S$2:$S,"Approved")'
    )
    .setNumberFormat('#,##0');

  sheet
    .getRange('B6')
    .setFormula(
      '=SUMIFS(\'Trip Log\'!$N$2:$N,\'Trip Log\'!$H$2:$H,' +
        companyCriteria +
        ',\'Trip Log\'!$B$2:$B,">="&$D$3,\'Trip Log\'!$B$2:$B,"<="&$F$3,\'Trip Log\'!$S$2:$S,"Approved")'
    )
    .setNumberFormat('#,##0');

  sheet
    .getRange('C6')
    .setFormula(
      '=SUMIFS(\'Trip Log\'!$Q$2:$Q,\'Trip Log\'!$H$2:$H,' +
        companyCriteria +
        ',\'Trip Log\'!$B$2:$B,">="&$D$3,\'Trip Log\'!$B$2:$B,"<="&$F$3,\'Trip Log\'!$S$2:$S,"Approved")'
    )
    .setNumberFormat('₹#,##0.00');

  sheet
    .getRange('D6')
    .setFormula(
      '=COUNTIFS(\'Trip Log\'!$H$2:$H,' +
        companyCriteria +
        ',\'Trip Log\'!$B$2:$B,">="&$D$3,\'Trip Log\'!$B$2:$B,"<="&$F$3,\'Trip Log\'!$S$2:$S,"Pending")'
    )
    .setNumberFormat('#,##0');

  sheet.getRange('A8').setValue('COMPANY-WISE APPROVED BILLING').setFontWeight('bold');
  sheet.getRange('A9:E9').setValues([
    ['Company / Client', 'Approved Trips', 'Approved km', 'Billable Amount (₹)', 'Pending Trips']
  ]);
  sheet
    .getRange('A9:E9')
    .setBackground('#0f172a')
    .setFontColor('#ffffff')
    .setFontWeight('bold');

  var companyStartRow = 10;
  var maxCompanies = 10;
  for (var i = 0; i < maxCompanies; i++) {
    var row = companyStartRow + i;
    var rateRow = 2 + i;
    sheet.getRange(row, 1).setFormula('=IF(\'Rate Card & Lists\'!F' + rateRow + '="","",\'Rate Card & Lists\'!F' + rateRow + ')');
    sheet
      .getRange(row, 2)
      .setFormula(
        '=IF(A' +
          row +
          '="","",COUNTIFS(\'Trip Log\'!$H$2:$H,A' +
          row +
          ',\'Trip Log\'!$B$2:$B,">="&$D$3,\'Trip Log\'!$B$2:$B,"<="&$F$3,\'Trip Log\'!$S$2:$S,"Approved"))'
      )
      .setNumberFormat('#,##0');
    sheet
      .getRange(row, 3)
      .setFormula(
        '=IF(A' +
          row +
          '="","",SUMIFS(\'Trip Log\'!$N$2:$N,\'Trip Log\'!$H$2:$H,A' +
          row +
          ',\'Trip Log\'!$B$2:$B,">="&$D$3,\'Trip Log\'!$B$2:$B,"<="&$F$3,\'Trip Log\'!$S$2:$S,"Approved"))'
      )
      .setNumberFormat('#,##0');
    sheet
      .getRange(row, 4)
      .setFormula(
        '=IF(A' +
          row +
          '="","",SUMIFS(\'Trip Log\'!$Q$2:$Q,\'Trip Log\'!$H$2:$H,A' +
          row +
          ',\'Trip Log\'!$B$2:$B,">="&$D$3,\'Trip Log\'!$B$2:$B,"<="&$F$3,\'Trip Log\'!$S$2:$S,"Approved"))'
      )
      .setNumberFormat('₹#,##0.00');
    sheet
      .getRange(row, 5)
      .setFormula(
        '=IF(A' +
          row +
          '="","",COUNTIFS(\'Trip Log\'!$H$2:$H,A' +
          row +
          ',\'Trip Log\'!$B$2:$B,">="&$D$3,\'Trip Log\'!$B$2:$B,"<="&$F$3,\'Trip Log\'!$S$2:$S,"Pending"))'
      )
      .setNumberFormat('#,##0');
  }

  var companyTotalRow = companyStartRow + maxCompanies;
  sheet.getRange(companyTotalRow, 1).setValue('TOTAL (ALL COMPANIES)').setFontWeight('bold');
  sheet
    .getRange(companyTotalRow, 2)
    .setFormula('=SUM(B' + companyStartRow + ':B' + (companyTotalRow - 1) + ')')
    .setNumberFormat('#,##0')
    .setFontWeight('bold');
  sheet
    .getRange(companyTotalRow, 3)
    .setFormula('=SUM(C' + companyStartRow + ':C' + (companyTotalRow - 1) + ')')
    .setNumberFormat('#,##0')
    .setFontWeight('bold');
  sheet
    .getRange(companyTotalRow, 4)
    .setFormula('=SUM(D' + companyStartRow + ':D' + (companyTotalRow - 1) + ')')
    .setNumberFormat('₹#,##0.00')
    .setFontWeight('bold');
  sheet
    .getRange(companyTotalRow, 5)
    .setFormula('=SUM(E' + companyStartRow + ':E' + (companyTotalRow - 1) + ')')
    .setNumberFormat('#,##0')
    .setFontWeight('bold');

  var driverHeaderTitleRow = companyTotalRow + 2;
  var driverHeaderRow = driverHeaderTitleRow + 1;
  var driverStartRow = driverHeaderRow + 1;
  var maxDrivers = 10;

  sheet.getRange(driverHeaderTitleRow, 1).setValue('DRIVER UTILIZATION (APPROVED TRIPS)').setFontWeight('bold');
  sheet.getRange(driverHeaderRow, 1, 1, 5).setValues([
    ['Driver Name', 'Approved Trips', 'Total Approved km', 'Generated Revenue (₹)', 'Pending / Flagged Trips']
  ]);
  sheet
    .getRange(driverHeaderRow, 1, 1, 5)
    .setBackground('#0f172a')
    .setFontColor('#ffffff')
    .setFontWeight('bold');

  for (var d = 0; d < maxDrivers; d++) {
    var dRow = driverStartRow + d;
    var dRateRow = 2 + d;
    sheet.getRange(dRow, 1).setFormula('=IF(\'Rate Card & Lists\'!D' + dRateRow + '="","",\'Rate Card & Lists\'!D' + dRateRow + ')');
    sheet
      .getRange(dRow, 2)
      .setFormula(
        '=IF(A' +
          dRow +
          '="","",COUNTIFS(\'Trip Log\'!$E$2:$E,A' +
          dRow +
          ',\'Trip Log\'!$H$2:$H,' +
          companyCriteria +
          ',\'Trip Log\'!$B$2:$B,">="&$D$3,\'Trip Log\'!$B$2:$B,"<="&$F$3,\'Trip Log\'!$S$2:$S,"Approved"))'
      )
      .setNumberFormat('#,##0');
    sheet
      .getRange(dRow, 3)
      .setFormula(
        '=IF(A' +
          dRow +
          '="","",SUMIFS(\'Trip Log\'!$N$2:$N,\'Trip Log\'!$E$2:$E,A' +
          dRow +
          ',\'Trip Log\'!$H$2:$H,' +
          companyCriteria +
          ',\'Trip Log\'!$B$2:$B,">="&$D$3,\'Trip Log\'!$B$2:$B,"<="&$F$3,\'Trip Log\'!$S$2:$S,"Approved"))'
      )
      .setNumberFormat('#,##0');
    sheet
      .getRange(dRow, 4)
      .setFormula(
        '=IF(A' +
          dRow +
          '="","",SUMIFS(\'Trip Log\'!$Q$2:$Q,\'Trip Log\'!$E$2:$E,A' +
          dRow +
          ',\'Trip Log\'!$H$2:$H,' +
          companyCriteria +
          ',\'Trip Log\'!$B$2:$B,">="&$D$3,\'Trip Log\'!$B$2:$B,"<="&$F$3,\'Trip Log\'!$S$2:$S,"Approved"))'
      )
      .setNumberFormat('₹#,##0.00');
    sheet
      .getRange(dRow, 5)
      .setFormula(
        '=IF(A' +
          dRow +
          '="","",COUNTIFS(\'Trip Log\'!$E$2:$E,A' +
          dRow +
          ',\'Trip Log\'!$H$2:$H,' +
          companyCriteria +
          ',\'Trip Log\'!$B$2:$B,">="&$D$3,\'Trip Log\'!$B$2:$B,"<="&$F$3,\'Trip Log\'!$S$2:$S,"<>Approved"))'
      )
      .setNumberFormat('#,##0');
  }

  sheet.autoResizeColumns(1, 6);
  return sheet;
}

/**
 * Creates the "Driver Trip Log" Google Form with all 15 questions and validation.
 * @private
 */
function createOrUpdateDriverForm_() {
  var props = PropertiesService.getScriptProperties();
  var existingFormId = props.getProperty('FORM_ID');
  var form = null;

  if (existingFormId) {
    try {
      form = FormApp.openById(existingFormId);
    } catch (err) {
      form = null;
    }
  }

  if (!form) {
    form = FormApp.create(FORM_TITLE);
    form.setDescription(
      'Log every completed corporate cab trip accurately. Start km and End km must be positive odometer readings.'
    );
    form.setCollectEmail(false);
    form.setShowLinkToRespondAgain(true);

    form.addDateItem().setTitle('Date').setRequired(true);
    form.addTimeItem().setTitle('Leave home time').setRequired(false);
    form.addTimeItem().setTitle('Trip start time').setRequired(true);
    form.addTimeItem().setTitle('Trip end time').setRequired(true);
    form.addTimeItem().setTitle('Return home time').setRequired(false);
    form.addListItem().setTitle('Driver name').setChoiceValues(DEFAULT_DRIVERS).setRequired(true);
    form.addListItem().setTitle('Car number').setChoiceValues(DEFAULT_VEHICLES).setRequired(true);
    form.addListItem().setTitle('Car model').setChoiceValues(DEFAULT_RATE_CARD.map(function (r) { return r[0]; })).setRequired(true);
    form.addListItem().setTitle('Company / client').setChoiceValues(DEFAULT_COMPANIES).setRequired(true);
    form.addTextItem().setTitle('Officer / passenger name').setRequired(true);
    form.addTextItem().setTitle('Pickup location').setRequired(true);
    form.addTextItem().setTitle('Drop location').setRequired(true);

    var kmValidation = FormApp.createTextValidation()
      .setHelpText('Enter a valid odometer reading greater than 0.')
      .requireNumberGreaterThan(0)
      .build();

    form.addTextItem().setTitle('Start km').setValidation(kmValidation).setRequired(true);
    form.addTextItem().setTitle('End km').setValidation(kmValidation).setRequired(true);
    form.addListItem().setTitle('Purpose').setChoiceValues(DEFAULT_PURPOSES).setRequired(true);

    form
      .addTextItem()
      .setTitle('Photo proof')
      .setHelpText('Paste odometer / toll / parking receipt image URL (or Drive link).')
      .setRequired(false);

    form
      .addParagraphTextItem()
      .setTitle('Remarks')
      .setHelpText('Optional notes for toll, parking, or waiting time.')
      .setRequired(false);
  }

  return form;
}

/**
 * Installs an idempotent onFormSubmit trigger for the Driver Trip Log form.
 * @private
 */
function installFormSubmitTrigger_(form) {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'onFormSubmit') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger('onFormSubmit').forForm(form).onFormSubmit().create();
}

/**
 * Trigger handler for Google Form submissions.
 */
function onFormSubmit(e) {
  if (!e) {
    throw new Error('onFormSubmit called without event payload.');
  }

  var map = {};
  if (e.response) {
    var itemResponses = e.response.getItemResponses();
    for (var i = 0; i < itemResponses.length; i++) {
      var ir = itemResponses[i];
      var title = ir.getItem().getTitle();
      var resp = ir.getResponse();
      if (Array.isArray(resp)) {
        resp = resp
          .map(function (id) {
            return id.indexOf('http') === 0 ? id : 'https://drive.google.com/file/d/' + id + '/view';
          })
          .join(', ');
      }
      map[title] = resp;
    }
  } else if (e.namedValues) {
    Object.keys(e.namedValues).forEach(function (key) {
      var val = e.namedValues[key];
      map[key] = Array.isArray(val) ? val[0] : val;
    });
  } else {
    throw new Error('Unsupported form submit event structure.');
  }

  var tripPayload = {
    date: map['Date'] || '',
    leaveHomeTime: map['Leave home time'] || '',
    startTime: map['Trip start time'] || '',
    endTime: map['Trip end time'] || '',
    returnHomeTime: map['Return home time'] || '',
    driverName: map['Driver name'] || '',
    carNumber: map['Car number'] || '',
    carModel: map['Car model'] || '',
    company: map['Company / client'] || '',
    passenger: map['Officer / passenger name'] || '',
    pickupLocation: map['Pickup location'] || '',
    dropLocation: map['Drop location'] || '',
    startKm: Number(map['Start km'] || 0),
    endKm: Number(map['End km'] || 0),
    purpose: map['Purpose'] || '',
    photoProof: map['Photo proof'] || '',
    remarks: map['Remarks'] || '',
    approvalStatus: 'Pending'
  };

  return appendTripToSheet_(tripPayload);
}

/**
 * HTTP GET endpoint with role separation:
 *  - ?action=ping         -> health check
 *  - ?action=driverConfig -> public dropdowns & latest vehicle end-km ONLY (no trips, no rates)
 *  - ?action=getTrips     -> REQUIRES valid ?pin= matching Staff PIN
 */
function doGet(e) {
  try {
    var params = (e && e.parameter) ? e.parameter : {};
    var action = params.action ? String(params.action) : 'getTrips';

    if (action === 'ping') {
      return jsonResponse_({ ok: true, status: 'healthy', timestamp: new Date().toISOString() });
    }

    var ss = getTargetSpreadsheet_();
    var master = readRateCardAndLists_(ss);

    if (action === 'driverConfig') {
      var tripsForKm = readAllTrips_(ss);
      var latestKmByVehicle = {};
      tripsForKm.forEach(function (t) {
        if (t.carNumber && Number(t.endKm) > 0) {
          latestKmByVehicle[t.carNumber] = Number(t.endKm);
        }
      });
      return jsonResponse_({
        ok: true,
        lists: master.lists,
        latestKmByVehicle: latestKmByVehicle
      });
    }

    // Office-only data requires Staff PIN
    if (!isAuthorizedPin_(ss, params.pin)) {
      return jsonResponse_({ ok: false, unauthorized: true, error: 'Unauthorized: Invalid Staff PIN.' });
    }

    var trips = readAllTrips_(ss);
    return jsonResponse_({
      ok: true,
      trips: trips,
      rateCard: master.rateCard,
      lists: master.lists
    });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message || String(err) });
  }
}

/**
 * HTTP POST endpoint with role separation:
 *  - submitTrip / createTrip : Driver-safe action (always forces Pending status,
 *                              uploads base64 photos to Google Drive for free)
 *  - verifyPin               : Validates Staff PIN
 *  - updateStatus            : PIN-protected Office action
 *  - updateRates             : PIN-protected Office action
 */
function doPost(e) {
  try {
    var rawBody = '';
    if (e && e.postData && e.postData.contents) {
      rawBody = e.postData.contents;
    } else if (e && e.parameter && e.parameter.payload) {
      rawBody = e.parameter.payload;
    }

    if (!rawBody) {
      return jsonResponse_({ ok: false, error: 'Empty request payload.' });
    }

    var payload = JSON.parse(rawBody);
    var action = payload.action || 'submitTrip';
    var ss = getTargetSpreadsheet_();

    if (action === 'verifyPin') {
      var valid = isAuthorizedPin_(ss, payload.pin);
      return jsonResponse_({ ok: valid, authorized: valid, error: valid ? '' : 'Incorrect Staff PIN.' });
    }

    if (action === 'submitTrip' || action === 'createTrip') {
      var incomingTrip = Object.assign({}, payload.trip || payload);
      // Security: public driver submissions can never self-approve unless authorized staff PIN is provided
      if (!isAuthorizedPin_(ss, payload.pin)) {
        incomingTrip.approvalStatus = 'Pending';
      }
      if (incomingTrip.photoProof && String(incomingTrip.photoProof).indexOf('data:image/') === 0) {
        incomingTrip.photoProof = savePhotoDataUrlToDrive_(incomingTrip.photoProof, incomingTrip.carNumber);
      }
      var created = appendTripToSheet_(incomingTrip);
      return jsonResponse_({ ok: true, action: action, trip: created });
    }

    // All management actions require Staff PIN
    if (!isAuthorizedPin_(ss, payload.pin)) {
      return jsonResponse_({ ok: false, unauthorized: true, error: 'Unauthorized: Invalid Staff PIN.' });
    }

    if (action === 'updateStatus') {
      var updated = updateTripStatus_(payload.tripId, payload.approvalStatus, payload.remarks);
      return jsonResponse_({ ok: true, action: action, trip: updated });
    }

    if (action === 'updateTiming') {
      var updatedTiming = updateTripTiming_(payload.tripId, payload);
      return jsonResponse_({ ok: true, action: action, trip: updatedTiming });
    }

    if (action === 'updateRates') {
      var updatedRates = updateRateCard_(payload.rateCard || {});
      return jsonResponse_({ ok: true, action: action, rateCard: updatedRates });
    }

    if (action === 'updateLists') {
      var updatedLists = updateLists_(payload.lists || {});
      return jsonResponse_({ ok: true, action: action, lists: updatedLists });
    }

    return jsonResponse_({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message || String(err) });
  }
}

/**
 * Generates a monthly PDF billing summary per company (Approved trips only)
 * and emails all PDFs to the office admin configured in "Rate Card & Lists".
 */
function sendMonthlyPDFSummary(optYear, optMonth) {
  var ss = getTargetSpreadsheet_();
  var now = new Date();
  var targetYear = optYear;
  var targetMonth = optMonth;

  if (!targetYear || !targetMonth) {
    var refDate = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    if (refDate.getDate() <= 5) {
      refDate = new Date(refDate.getFullYear(), refDate.getMonth() - 1, 1);
    }
    targetYear = refDate.getFullYear();
    targetMonth = refDate.getMonth() + 1;
  }

  var trips = readAllTrips_(ss);
  var monthNames = [
    'January', 'February', 'March', 'April', 'May', 'June',
    'July', 'August', 'September', 'October', 'November', 'December'
  ];
  var monthLabel = monthNames[targetMonth - 1] + ' ' + targetYear;

  var approvedForMonth = trips.filter(function (t) {
    if (t.approvalStatus !== 'Approved') return false;
    var dt = parseFlexibleDate_(t.date);
    if (!dt) return false;
    return dt.getFullYear() === targetYear && dt.getMonth() + 1 === targetMonth;
  });

  if (approvedForMonth.length === 0) {
    Logger.log('No approved trips found for ' + monthLabel + '. No billing email sent.');
    return { sent: false, month: monthLabel, companies: 0, reason: 'No approved trips found' };
  }

  var byCompany = {};
  approvedForMonth.forEach(function (t) {
    var comp = t.company || 'Unassigned';
    if (!byCompany[comp]) byCompany[comp] = [];
    byCompany[comp].push(t);
  });

  var pdfAttachments = [];
  var summaryLines = [];
  var grandTotalKm = 0;
  var grandTotalAmt = 0;

  Object.keys(byCompany).sort().forEach(function (company) {
    var list = byCompany[company];
    var companyKm = 0;
    var companyAmt = 0;

    var rowsHtml = list
      .map(function (t) {
        var totalKm = Number(t.totalKm) || Math.max(0, Number(t.endKm) - Number(t.startKm));
        var amt = Number(t.tripAmount) || totalKm * (Number(t.ratePerKm) || 0);
        companyKm += totalKm;
        companyAmt += amt;
        return (
          '<tr>' +
          '<td>' + escapeHtml_(t.tripId) + '</td>' +
          '<td>' + escapeHtml_(t.dateDisplay || t.date) + '</td>' +
          '<td>' + escapeHtml_(t.driverName) + '</td>' +
          '<td>' + escapeHtml_(t.carNumber + ' (' + t.carModel + ')') + '</td>' +
          '<td>' + escapeHtml_(t.passenger) + '</td>' +
          '<td>' + escapeHtml_(t.pickupLocation + ' -> ' + t.dropLocation) + '</td>' +
          '<td style="text-align:right;">' + totalKm + '</td>' +
          '<td style="text-align:right;">₹' + Number(t.ratePerKm || 0).toFixed(2) + '</td>' +
          '<td style="text-align:right;font-weight:bold;">₹' + amt.toFixed(2) + '</td>' +
          '</tr>'
        );
      })
      .join('');

    grandTotalKm += companyKm;
    grandTotalAmt += companyAmt;
    summaryLines.push(
      '• ' + company + ': ' + list.length + ' trips | ' + companyKm + ' km | ₹' + companyAmt.toFixed(2)
    );

    var html =
      '<!DOCTYPE html><html><head><meta charset="utf-8"><style>' +
      'body{font-family:Arial,Helvetica,sans-serif;color:#0f172a;font-size:11px;padding:20px;}' +
      'h1{font-size:18px;margin:0 0 4px 0;color:#0f172a;}' +
      '.meta{color:#475569;margin-bottom:16px;font-size:12px;}' +
      'table{width:100%;border-collapse:collapse;margin-top:10px;}' +
      'th,td{border:1px solid #cbd5e1;padding:6px 8px;text-align:left;}' +
      'th{background:#0f172a;color:#ffffff;font-size:10px;text-transform:uppercase;}' +
      '.totals{margin-top:14px;padding:10px;background:#f1f5f9;border-radius:6px;font-size:12px;}' +
      '</style></head><body>' +
      '<h1>Monthly Fleet Billing Statement — ' + escapeHtml_(company) + '</h1>' +
      '<div class="meta">Billing Period: <strong>' + escapeHtml_(monthLabel) + '</strong> | Status: <strong>Approved Trips Only</strong></div>' +
      '<table><thead><tr>' +
      '<th>Trip ID</th><th>Date</th><th>Driver</th><th>Vehicle</th><th>Officer</th><th>Route</th><th>Total km</th><th>Rate/km</th><th>Amount</th>' +
      '</tr></thead><tbody>' + rowsHtml + '</tbody></table>' +
      '<div class="totals">' +
      '<strong>Company Total:</strong> ' + list.length + ' Approved Trips | ' +
      '<strong>' + companyKm + ' km</strong> | ' +
      '<strong>₹' + companyAmt.toFixed(2) + '</strong>' +
      '</div></body></html>';

    var safeName = company.replace(/[^a-zA-Z0-9_-]+/g, '_');
    var pdfBlob = Utilities.newBlob(html, 'text/html', safeName + '.html')
      .getAs('application/pdf')
      .setName('Fleet_Billing_' + safeName + '_' + targetYear + '_' + pad2_(targetMonth) + '.pdf');

    pdfAttachments.push(pdfBlob);
  });

  var adminEmail = getAdminEmail_(ss);
  var subject = 'Monthly Fleet Billing PDFs — ' + monthLabel + ' (' + Object.keys(byCompany).length + ' Companies)';
  var body =
    'Hello Admin,\n\n' +
    'Attached are the monthly Approved Trip PDF billing statements for ' + monthLabel + '.\n\n' +
    'Company Summary:\n' + summaryLines.join('\n') + '\n\n' +
    'Grand Total: ' + approvedForMonth.length + ' trips | ' + grandTotalKm + ' km | ₹' + grandTotalAmt.toFixed(2) + '\n\n' +
    'Generated automatically by Fleet & Driver Trip Management System.';

  MailApp.sendEmail({
    to: adminEmail,
    subject: subject,
    body: body,
    attachments: pdfAttachments
  });

  Logger.log('Sent ' + pdfAttachments.length + ' PDF billing summaries to ' + adminEmail);

  return {
    sent: true,
    to: adminEmail,
    month: monthLabel,
    companies: Object.keys(byCompany).length,
    approvedTrips: approvedForMonth.length,
    grandTotalKm: grandTotalKm,
    grandTotalAmount: grandTotalAmt
  };
}

/* ============================================================================
 * Internal Helpers
 * ============================================================================ */

function getTargetSpreadsheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) return ss;
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  throw new Error('Spreadsheet reference not found. Run setupFormAndSheet() first.');
}

function getOrCreateSheet_(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  return sheet;
}

function writeColumnList_(sheet, colIndex, startRow, items) {
  if (!items || !items.length) return;
  var values = items.map(function (item) {
    return [item];
  });
  sheet.getRange(startRow, colIndex, values.length, 1).setValues(values);
}

/**
 * Saves an uploaded base64 image data URL into Google Drive for free (no paid storage API)
 * and returns a viewable Drive URL. Falls back cleanly if DriveApp is unavailable.
 * @private
 */
function savePhotoDataUrlToDrive_(dataUrl, carNumber) {
  try {
    if (typeof DriveApp === 'undefined') return '';
    var match = String(dataUrl).match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,(.+)$/);
    if (!match) return '';
    var mimeType = match[1];
    var base64Data = match[2];
    var ext = mimeType.indexOf('png') !== -1 ? 'png' : 'jpg';
    var bytes = Utilities.base64Decode(base64Data);
    var fileName = 'trip_proof_' + (carNumber || 'cab').replace(/[^a-zA-Z0-9]/g, '') + '_' + Date.now() + '.' + ext;
    var blob = Utilities.newBlob(bytes, mimeType, fileName);

    var folders = DriveApp.getFoldersByName(PHOTO_FOLDER_NAME);
    var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(PHOTO_FOLDER_NAME);
    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  } catch (err) {
    return '';
  }
}

function appendTripToSheet_(trip) {
  var ss = getTargetSpreadsheet_();
  var sheet = getOrCreateSheet_(ss, SHEET_TABS.TRIP_LOG);
  if (sheet.getLastRow() === 0) {
    setupTripLogTab_(ss);
  }

  var nextRow = sheet.getLastRow() + 1;
  var parsedDate = parseFlexibleDate_(trip.date) || new Date();
  var year = parsedDate.getFullYear();
  var seqNum = nextRow - 1;
  var tripId = trip.tripId || ('TRP-' + year + '-' + pad3_(seqNum));

  var startKm = Number(trip.startKm);
  var endKm = Number(trip.endKm);
  if (isNaN(startKm)) startKm = 0;
  if (isNaN(endKm)) endKm = 0;

  var master = readRateCardAndLists_(ss);
  var carNumber = String(trip.carNumber || '');
  var carModel = String(trip.carModel || master.lists.vehicleModels[carNumber] || '');
  var status = APPROVAL_STATUSES.indexOf(trip.approvalStatus) !== -1 ? trip.approvalStatus : 'Pending';

  var rowValues = [
    tripId,
    parsedDate,
    String(trip.startTime || ''),
    String(trip.endTime || ''),
    String(trip.driverName || ''),
    carNumber,
    carModel,
    String(trip.company || ''),
    String(trip.passenger || ''),
    String(trip.pickupLocation || ''),
    String(trip.dropLocation || ''),
    startKm,
    endKm,
    '=M' + nextRow + '-L' + nextRow,
    String(trip.purpose || ''),
    '=IFERROR(VLOOKUP(G' + nextRow + ',\'Rate Card & Lists\'!$A$2:$B$50,2,FALSE),0)',
    '=IF(N' + nextRow + '<=0,0,N' + nextRow + '*P' + nextRow + ')',
    '=IF(N' + nextRow + '<=0,"⚠️ Invalid km",IF(N' + nextRow + '>' + HIGH_KM_THRESHOLD + ',"⚠️ High km (>300)","✅ Normal"))',
    status,
    String(trip.remarks || ''),
    String(trip.photoProof || ''),
    String(trip.leaveHomeTime || ''),
    String(trip.returnHomeTime || ''),
    '=IF(OR(C' + nextRow + '="",D' + nextRow + '=""),0,ROUND((TIMEVALUE(D' + nextRow + ')-TIMEVALUE(C' + nextRow + ')+(TIMEVALUE(D' + nextRow + ')<TIMEVALUE(C' + nextRow + ')))*24,2))',
    '=IF(OR(V' + nextRow + '="",W' + nextRow + '=""),0,ROUND((TIMEVALUE(W' + nextRow + ')-TIMEVALUE(V' + nextRow + ')+(TIMEVALUE(W' + nextRow + ')<TIMEVALUE(V' + nextRow + ')))*24,2))'
  ];

  sheet.getRange(nextRow, 1, 1, rowValues.length).setValues([rowValues]);
  sheet.getRange(nextRow, 2).setNumberFormat('dd-mmm-yyyy');
  sheet.getRange(nextRow, 12, 1, 3).setNumberFormat('#,##0');
  sheet.getRange(nextRow, 16, 1, 2).setNumberFormat('₹#,##0.00');
  sheet.getRange(nextRow, 24, 1, 2).setNumberFormat('0.00');

  var rate = master.rateCard[carModel] || 0;
  var totalKm = endKm - startKm;
  var auditFlag = totalKm <= 0 ? '⚠️ Invalid km' : (totalKm > HIGH_KM_THRESHOLD ? '⚠️ High km (>300)' : '✅ Normal');

  return {
    tripId: tripId,
    date: formatIsoDate_(parsedDate),
    dateDisplay: formatDisplayDate_(parsedDate),
    leaveHomeTime: String(trip.leaveHomeTime || ''),
    startTime: String(trip.startTime || ''),
    endTime: String(trip.endTime || ''),
    returnHomeTime: String(trip.returnHomeTime || ''),
    driverName: String(trip.driverName || ''),
    carNumber: carNumber,
    carModel: carModel,
    company: String(trip.company || ''),
    passenger: String(trip.passenger || ''),
    pickupLocation: String(trip.pickupLocation || ''),
    dropLocation: String(trip.dropLocation || ''),
    startKm: startKm,
    endKm: endKm,
    totalKm: totalKm,
    purpose: String(trip.purpose || ''),
    ratePerKm: rate,
    tripAmount: totalKm > 0 ? totalKm * rate : 0,
    auditFlag: auditFlag,
    approvalStatus: status,
    remarks: String(trip.remarks || ''),
    photoProof: String(trip.photoProof || '')
  };
}

function updateTripTiming_(tripId, payload) {
  if (!tripId) throw new Error('tripId is required.');
  var ss = getTargetSpreadsheet_();
  var sheet = ss.getSheetByName(SHEET_TABS.TRIP_LOG);
  if (!sheet || sheet.getLastRow() < 2) {
    throw new Error('Trip Log has no records.');
  }

  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 25).getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]) === String(tripId)) {
      var targetRow = i + 2;
      var startTime = payload.startTime !== undefined ? String(payload.startTime) : formatTimeCell_(data[i][2]);
      var endTime = payload.endTime !== undefined ? String(payload.endTime) : formatTimeCell_(data[i][3]);
      var leaveHomeTime = payload.leaveHomeTime !== undefined ? String(payload.leaveHomeTime) : formatTimeCell_(data[i][21]);
      var returnHomeTime = payload.returnHomeTime !== undefined ? String(payload.returnHomeTime) : formatTimeCell_(data[i][22]);

      sheet.getRange(targetRow, 3, 1, 2).setValues([[startTime, endTime]]);
      sheet.getRange(targetRow, 22, 1, 2).setValues([[leaveHomeTime, returnHomeTime]]);

      return {
        tripId: tripId,
        leaveHomeTime: leaveHomeTime,
        startTime: startTime,
        endTime: endTime,
        returnHomeTime: returnHomeTime
      };
    }
  }
  throw new Error('Trip ID not found: ' + tripId);
}

function updateTripStatus_(tripId, approvalStatus, optRemarks) {
  if (!tripId) throw new Error('tripId is required.');
  if (APPROVAL_STATUSES.indexOf(approvalStatus) === -1) {
    throw new Error('Invalid approvalStatus: ' + approvalStatus);
  }

  var ss = getTargetSpreadsheet_();
  var sheet = ss.getSheetByName(SHEET_TABS.TRIP_LOG);
  if (!sheet || sheet.getLastRow() < 2) {
    throw new Error('Trip Log has no records.');
  }

  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 21).getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]) === String(tripId)) {
      var targetRow = i + 2;
      sheet.getRange(targetRow, 19).setValue(approvalStatus);
      if (typeof optRemarks === 'string') {
        sheet.getRange(targetRow, 20).setValue(optRemarks);
      }
      return {
        tripId: tripId,
        approvalStatus: approvalStatus,
        remarks: typeof optRemarks === 'string' ? optRemarks : String(data[i][19] || '')
      };
    }
  }
  throw new Error('Trip ID not found: ' + tripId);
}

function updateRateCard_(rateUpdates) {
  var ss = getTargetSpreadsheet_();
  var sheet = getOrCreateSheet_(ss, SHEET_TABS.RATE_CARD);
  if (sheet.getLastRow() < 2) {
    setupRateCardTab_(ss);
  }

  var lastRow = Math.max(sheet.getLastRow(), 2);
  var rows = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  var modelIndex = {};
  for (var i = 0; i < rows.length; i++) {
    var model = String(rows[i][0] || '').trim();
    if (model) {
      modelIndex[model] = i + 2;
    }
  }

  Object.keys(rateUpdates).forEach(function (modelName) {
    var rateVal = Number(rateUpdates[modelName]);
    if (isNaN(rateVal) || rateVal <= 0) return;
    if (modelIndex[modelName]) {
      sheet.getRange(modelIndex[modelName], 2).setValue(rateVal);
    } else {
      var appendRow = sheet.getLastRow() + 1;
      sheet.getRange(appendRow, 1, 1, 2).setValues([[modelName, rateVal]]);
    }
  });

  return readRateCardAndLists_(ss).rateCard;
}

/**
 * Updates Drivers, Fleet Cars (+ Mapped Models), Companies, and Purposes
 * in "Rate Card & Lists" and syncs Google Form dropdown choices if linked.
 * @private
 */
function updateLists_(listsPayload) {
  var ss = getTargetSpreadsheet_();
  var sheet = getOrCreateSheet_(ss, SHEET_TABS.RATE_CARD);
  if (sheet.getLastRow() < 1) {
    setupRateCardTab_(ss);
  }

  var current = readRateCardAndLists_(ss).lists;
  var drivers = Array.isArray(listsPayload.drivers) && listsPayload.drivers.length ? listsPayload.drivers : current.drivers;
  var vehicles = Array.isArray(listsPayload.vehicles) && listsPayload.vehicles.length ? listsPayload.vehicles : current.vehicles;
  var companies = Array.isArray(listsPayload.companies) && listsPayload.companies.length ? listsPayload.companies : current.companies;
  var purposes = Array.isArray(listsPayload.purposes) && listsPayload.purposes.length ? listsPayload.purposes : current.purposes;
  var vehicleModels = listsPayload.vehicleModels || current.vehicleModels || {};
  var defaultModel = (current.models && current.models[0]) || 'Swift Dzire';

  var clearRows = Math.max(sheet.getLastRow(), 50);
  sheet.getRange(2, 4, clearRows, 5).clearContent();

  writeColumnList_(sheet, 4, 2, drivers);
  writeColumnList_(sheet, 5, 2, vehicles);
  writeColumnList_(sheet, 6, 2, companies);
  writeColumnList_(sheet, 7, 2, purposes);
  writeColumnList_(
    sheet,
    8,
    2,
    vehicles.map(function (v) {
      return vehicleModels[v] || defaultModel;
    })
  );

  var updated = readRateCardAndLists_(ss).lists;
  syncGoogleFormDropdowns_(updated);
  return updated;
}

function syncGoogleFormDropdowns_(lists) {
  try {
    var formId = PropertiesService.getScriptProperties().getProperty('FORM_ID');
    if (!formId || typeof FormApp === 'undefined') return;
    var form = FormApp.openById(formId);
    if (!form || typeof form.getItems !== 'function') return;
    var items = form.getItems();
    for (var i = 0; i < items.length; i++) {
      var title = items[i].getTitle();
      if (title === 'Driver name' && items[i].asListItem) {
        items[i].asListItem().setChoiceValues(lists.drivers);
      } else if (title === 'Car number' && items[i].asListItem) {
        items[i].asListItem().setChoiceValues(lists.vehicles);
      } else if (title === 'Company / client' && items[i].asListItem) {
        items[i].asListItem().setChoiceValues(lists.companies);
      } else if (title === 'Purpose' && items[i].asListItem) {
        items[i].asListItem().setChoiceValues(lists.purposes);
      }
    }
  } catch (err) {
    // Ignore if Form is not attached or mock doesn't implement asListItem
  }
}

function readAllTrips_(ss) {
  var sheet = ss.getSheetByName(SHEET_TABS.TRIP_LOG);
  if (!sheet || sheet.getLastRow() < 2) return [];

  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 25).getValues();
  var trips = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0]) continue;
    var parsedDate = r[1] instanceof Date ? r[1] : parseFlexibleDate_(r[1]);
    var startKm = Number(r[11]) || 0;
    var endKm = Number(r[12]) || 0;
    var totalKm = r[13] !== '' && !isNaN(Number(r[13])) ? Number(r[13]) : (endKm - startKm);
    var rate = Number(r[15]) || 0;
    var amount = r[16] !== '' && !isNaN(Number(r[16])) ? Number(r[16]) : (totalKm > 0 ? totalKm * rate : 0);

    trips.push({
      tripId: String(r[0]),
      date: parsedDate ? formatIsoDate_(parsedDate) : String(r[1]),
      dateDisplay: parsedDate ? formatDisplayDate_(parsedDate) : String(r[1]),
      leaveHomeTime: formatTimeCell_(r[21]),
      startTime: formatTimeCell_(r[2]),
      endTime: formatTimeCell_(r[3]),
      returnHomeTime: formatTimeCell_(r[22]),
      driverName: String(r[4] || ''),
      carNumber: String(r[5] || ''),
      carModel: String(r[6] || ''),
      company: String(r[7] || ''),
      passenger: String(r[8] || ''),
      pickupLocation: String(r[9] || ''),
      dropLocation: String(r[10] || ''),
      startKm: startKm,
      endKm: endKm,
      totalKm: totalKm,
      purpose: String(r[14] || ''),
      ratePerKm: rate,
      tripAmount: amount,
      auditFlag: String(r[17] || (totalKm <= 0 ? '⚠️ Invalid km' : (totalKm > HIGH_KM_THRESHOLD ? '⚠️ High km (>300)' : '✅ Normal'))),
      approvalStatus: String(r[18] || 'Pending'),
      remarks: String(r[19] || ''),
      photoProof: String(r[20] || '')
    });
  }
  return trips;
}

function readRateCardAndLists_(ss) {
  var sheet = ss.getSheetByName(SHEET_TABS.RATE_CARD);
  var rateCard = {};
  DEFAULT_RATE_CARD.forEach(function (pair) {
    rateCard[pair[0]] = pair[1];
  });

  if (!sheet || sheet.getLastRow() < 2) {
    return {
      rateCard: rateCard,
      lists: {
        drivers: DEFAULT_DRIVERS,
        vehicles: DEFAULT_VEHICLES,
        vehicleModels: Object.assign({}, DEFAULT_VEHICLE_MODELS),
        models: Object.keys(rateCard),
        companies: DEFAULT_COMPANIES,
        purposes: DEFAULT_PURPOSES
      }
    };
  }

  var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 8).getValues();
  var customRates = {};
  var drivers = [];
  var vehicles = [];
  var vehicleModels = {};
  var companies = [];
  var purposes = [];

  values.forEach(function (row) {
    if (row[0] && !isNaN(Number(row[1]))) {
      customRates[String(row[0]).trim()] = Number(row[1]);
    }
    if (row[3]) drivers.push(String(row[3]).trim());
    if (row[4]) {
      var carNo = String(row[4]).trim();
      vehicles.push(carNo);
      if (row[7]) {
        vehicleModels[carNo] = String(row[7]).trim();
      } else if (DEFAULT_VEHICLE_MODELS[carNo]) {
        vehicleModels[carNo] = DEFAULT_VEHICLE_MODELS[carNo];
      }
    }
    if (row[5]) companies.push(String(row[5]).trim());
    if (row[6]) purposes.push(String(row[6]).trim());
  });

  if (Object.keys(customRates).length > 0) {
    rateCard = customRates;
  }

  return {
    rateCard: rateCard,
    lists: {
      drivers: drivers.length ? drivers : DEFAULT_DRIVERS,
      vehicles: vehicles.length ? vehicles : DEFAULT_VEHICLES,
      vehicleModels: Object.keys(vehicleModels).length ? vehicleModels : Object.assign({}, DEFAULT_VEHICLE_MODELS),
      models: Object.keys(rateCard),
      companies: companies.length ? companies : DEFAULT_COMPANIES,
      purposes: purposes.length ? purposes : DEFAULT_PURPOSES
    }
  };
}

function getStaffPin_(ss) {
  var sheet = ss.getSheetByName(SHEET_TABS.RATE_CARD);
  if (sheet && sheet.getLastRow() >= 2) {
    var settings = sheet.getRange(2, 9, sheet.getLastRow() - 1, 2).getValues();
    for (var i = 0; i < settings.length; i++) {
      if (String(settings[i][0]).trim() === 'Staff PIN' && settings[i][1]) {
        return String(settings[i][1]).trim();
      }
    }
  }
  return DEFAULT_STAFF_PIN;
}

function isAuthorizedPin_(ss, providedPin) {
  var expected = getStaffPin_(ss);
  return String(providedPin || '').trim() === String(expected);
}

function getAdminEmail_(ss) {
  var sheet = ss.getSheetByName(SHEET_TABS.RATE_CARD);
  if (sheet && sheet.getLastRow() >= 2) {
    var settings = sheet.getRange(2, 9, sheet.getLastRow() - 1, 2).getValues();
    for (var i = 0; i < settings.length; i++) {
      if (String(settings[i][0]).trim() === 'Admin Email' && settings[i][1]) {
        return String(settings[i][1]).trim();
      }
    }
  }
  return Session.getActiveUser().getEmail() || 'fleet-admin@example.com';
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function parseFlexibleDate_(val) {
  if (!val) return null;
  if (val instanceof Date && !isNaN(val.getTime())) return val;
  var s = String(val).trim();

  var m = s.match(/^(\d{1,2})-([A-Za-z]{3})-(\d{4})$/);
  if (m) {
    var months = {
      jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5,
      jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11
    };
    var mon = months[m[2].toLowerCase()];
    if (mon !== undefined) {
      return new Date(Number(m[3]), mon, Number(m[1]));
    }
  }

  var iso = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (iso) {
    return new Date(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]));
  }

  var parsed = new Date(s);
  return isNaN(parsed.getTime()) ? null : parsed;
}

function formatIsoDate_(d) {
  return d.getFullYear() + '-' + pad2_(d.getMonth() + 1) + '-' + pad2_(d.getDate());
}

function formatDisplayDate_(d) {
  var months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  return pad2_(d.getDate()) + '-' + months[d.getMonth()] + '-' + d.getFullYear();
}

function formatTimeCell_(val) {
  if (val instanceof Date) {
    return pad2_(val.getHours()) + ':' + pad2_(val.getMinutes());
  }
  return String(val || '');
}

function pad2_(n) {
  return (n < 10 ? '0' : '') + n;
}

function pad3_(n) {
  if (n < 10) return '00' + n;
  if (n < 100) return '0' + n;
  return String(n);
}

function escapeHtml_(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}
