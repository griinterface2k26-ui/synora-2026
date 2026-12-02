// =====================================================================
// SYNORA 2026 - National Level Inter-Collegiate Technical Symposium
// Google Sheets Backend API for Registration Form (v2026-4)
// =====================================================================
// SPREADSHEET: Website Registration Database
// SHEET TAB: Registrations
//
// 11 EXACT COLUMNS IN YOUR SPREADSHEET:
// A: Timestamp
// B: Full Name
// C: Gender
// D: Email
// E: Phone
// F: College
// G: Department
// H: Year
// I: Payment Date
// J: Transaction ID
// K: Event
// =====================================================================

var HEADERS = [
  'Timestamp',
  'Full Name',
  'Gender',
  'Email',
  'Phone',
  'College',
  'Department',
  'Year',
  'Payment Date',
  'Transaction ID',
  'Event'
];

function normalizePhone_(val) {
  var digits = String(val || '').replace(/^'/, '').replace(/\D/g, '');
  if (digits.length > 10) {
    return digits.slice(-10);
  }
  return digits;
}

function normalizeEmail_(val) {
  return String(val || '').trim().toLowerCase();
}

function normalizeTxn_(val) {
  return String(val || '').replace(/^'/, '').trim().toUpperCase().replace(/\s+/g, '');
}

function buildResponse_(payload, useJson) {
  if (useJson) {
    return ContentService
      .createTextOutput(JSON.stringify(payload))
      .setMimeType(ContentService.MimeType.JSON);
  }
  var jsonStr = JSON.stringify(payload);
  var html = '<!DOCTYPE html><html><body><script>' +
    'try { window.top.postMessage(' + jsonStr + ', "*"); } catch(e) {}' +
    'try { window.parent.postMessage(' + jsonStr + ', "*"); } catch(e) {}' +
    'try { if (window.parent && window.parent.parent) window.parent.parent.postMessage(' + jsonStr + ', "*"); } catch(e) {}' +
    '</script></body></html>';
  return HtmlService.createHtmlOutput(html)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  var useJson = false;
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var d = {};
    if (e && e.postData && e.postData.contents && (!e.parameter || Object.keys(e.parameter).length === 0)) {
      try {
        d = JSON.parse(e.postData.contents);
      } catch (err) {
        d = e.parameter || {};
      }
    } else if (e && e.parameter) {
      d = e.parameter;
    }

    useJson = (String(d._mode || '') === 'fetch');

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName("Registrations") || ss.getActiveSheet() || ss.getSheets()[0];

    // If sheet is completely empty, initialize the 11 headers in Row 1
    if (sh.getLastRow() === 0) {
      var headerRange = sh.getRange(1, 1, 1, HEADERS.length);
      headerRange.setValues([HEADERS]);
      headerRange.setBackground('#1c140e');
      headerRange.setFontColor('#fbbf24');
      headerRange.setFontWeight('bold');
      sh.setFrozenRows(1);
    }

    // Read existing row 1 headers to map each field to its exact column
    var lastCol = Math.max(sh.getLastColumn(), HEADERS.length);
    var sheetHeaders = sh.getRange(1, 1, 1, lastCol).getValues()[0];

    // Extract and sanitize all fields submitted by the website form
    var fullName = String(d.name || d.full_name || d.fullName || d['Full Name'] || '').trim();
    var gender = String(d.gender || d.Gender || '').trim();
    var email = String(d.email || d.email_address || d.Email || '').trim();
    var phone = String(d.phone || d.mobile || d.contact || d.Phone || '').trim();
    var college = String(d.college || d.institution || d.College || '').trim();
    var department = String(d.department || d.dept || d.Department || '').trim();
    var year = String(d.year || d.year_of_study || d.Year || '').trim();
    var paymentDate = String(d.payment_date || d.paymentDate || d.pay_date || d['Payment Date'] || '').trim();
    var transactionId = String(d.transaction_id || d.transactionId || d.txn_id || d.txnid || d.utr || d['Transaction ID'] || '').trim();

    // Event extraction with multi-select checkbox support
    var eventName = String(d.event || d.events || d['Event'] || '').trim();
    if (!eventName && e && e.parameters && e.parameters.event_choice) {
      eventName = e.parameters.event_choice.join(', ');
    } else if (!eventName && d.event_choice) {
      eventName = String(d.event_choice).trim();
    }

    var regId = String(d.registration_id || d.registrationId || d.id || d.reg_id || '').trim();
    if (!regId) {
      regId = 'SYN-2026-' + Math.floor(1000 + Math.random() * 9000);
    }
    var timestamp = Utilities.formatDate(new Date(), "Asia/Kolkata", "MM/dd/yyyy HH:mm:ss");

    // Basic required-field validation
    if (!fullName || !gender || !email || !phone || !paymentDate || !transactionId || !eventName) {
      return buildResponse_({
        type: 'registration_result',
        ok: false,
        success: false,
        code: 'MISSING_FIELDS',
        message: 'Please complete all required fields (Name, Gender, Email, Phone, Events, Payment Date, and Transaction ID).'
      }, useJson);
    }

    // Identify column indices from Row 1 for duplicate checks
    var emailCol = -1;
    var phoneCol = -1;
    var txnCol = -1;
    for (var c = 0; c < sheetHeaders.length; c++) {
      var hdr = String(sheetHeaders[c] || '').trim().toLowerCase();
      if (hdr === 'email' || hdr === 'email address' || hdr === 'gmail' || hdr === 'mail') emailCol = c;
      else if (hdr === 'phone' || hdr === 'mobile' || hdr === 'contact' || hdr === 'phone number') phoneCol = c;
      else if (hdr === 'transaction id' || hdr === 'transaction_id' || hdr === 'utr' || hdr === 'txn id') txnCol = c;
    }

    // Check existing rows for duplicates:
    // 1. Duplicate Transaction ID is NOT allowed
    // 2. Duplicate Mobile/Phone Number is NOT allowed
    // 3. Duplicate Email / Gmail is NOT allowed
    // (Duplicate Student Names ARE allowed)
    var incomingTxn = normalizeTxn_(transactionId);
    var incomingPhone = normalizePhone_(phone);
    var incomingEmail = normalizeEmail_(email);

    var lastRow = sh.getLastRow();
    if (lastRow > 1) {
      var existingValues = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
      for (var r = 0; r < existingValues.length; r++) {
        var rowData = existingValues[r];

        if (txnCol !== -1 && incomingTxn) {
          var existingTxn = normalizeTxn_(rowData[txnCol]);
          if (existingTxn && existingTxn === incomingTxn) {
            return buildResponse_({
              type: 'registration_result',
              ok: false,
              success: false,
              code: 'DUPLICATE_TXN',
              message: 'Duplicate Transaction ID ("' + transactionId + '") is not supported. Each Transaction ID can only be used once.'
            }, useJson);
          }
        }

        if (phoneCol !== -1 && incomingPhone) {
          var existingPhone = normalizePhone_(rowData[phoneCol]);
          if (existingPhone && existingPhone === incomingPhone) {
            return buildResponse_({
              type: 'registration_result',
              ok: false,
              success: false,
              code: 'DUPLICATE_PHONE',
              message: 'This mobile number (' + phone + ') is already registered. Mobile numbers cannot be repeated.'
            }, useJson);
          }
        }

        if (emailCol !== -1 && incomingEmail) {
          var existingEmail = normalizeEmail_(rowData[emailCol]);
          if (existingEmail && existingEmail === incomingEmail) {
            return buildResponse_({
              type: 'registration_result',
              ok: false,
              success: false,
              code: 'DUPLICATE_EMAIL',
              message: 'This email address (' + email + ') is already registered. Gmail/Email addresses cannot be repeated.'
            }, useJson);
          }
        }
      }
    }

    // Build the row data matching the sheet's exact columns in Row 1
    var row = [];
    var matchedAny = false;
    for (var i = 0; i < sheetHeaders.length; i++) {
      var h = String(sheetHeaders[i] || '').trim().toLowerCase();

      if (h === 'timestamp' || h === 'submission time' || h === 'date' || h === 'time') {
        row.push(timestamp);
        matchedAny = true;
      } else if (h === 'full name' || h === 'name' || h === 'participant name') {
        row.push(fullName);
        matchedAny = true;
      } else if (h === 'gender') {
        row.push(gender);
        matchedAny = true;
      } else if (h === 'email' || h === 'email address') {
        row.push(email);
        matchedAny = true;
      } else if (h === 'phone' || h === 'mobile' || h === 'contact' || h === 'phone number') {
        row.push(phone ? "'" + phone : '');
        matchedAny = true;
      } else if (h === 'college' || h === 'college / university' || h === 'institution') {
        row.push(college);
        matchedAny = true;
      } else if (h === 'department' || h === 'dept') {
        row.push(department);
        matchedAny = true;
      } else if (h === 'year' || h === 'year of study') {
        row.push(year);
        matchedAny = true;
      } else if (h === 'payment date' || h === 'pay date' || h === 'date of payment') {
        row.push(paymentDate ? "'" + paymentDate : '');
        matchedAny = true;
      } else if (h === 'transaction id' || h === 'transaction_id' || h === 'utr' || h === 'txn id') {
        row.push(transactionId ? "'" + transactionId : '');
        matchedAny = true;
      } else if (h === 'event' || h === 'events' || h === 'registered events' || h === 'arenas') {
        row.push(eventName);
        matchedAny = true;
      } else if (h === 'registration id' || h === 'reg id' || h === 'pass id' || h === 'id') {
        row.push(regId);
        matchedAny = true;
      } else {
        row.push('');
      }
    }

    // Fallback if header mapping didn't find expected headers
    if (!matchedAny || row.length === 0) {
      row = [
        timestamp,
        fullName,
        gender,
        email,
        phone ? "'" + phone : '',
        college,
        department,
        year,
        paymentDate ? "'" + paymentDate : '',
        transactionId ? "'" + transactionId : '',
        eventName
      ];
    }

    // Append the accurately mapped row
    sh.appendRow(row);

    return buildResponse_({
      type: 'registration_result',
      ok: true,
      success: true,
      registrationId: regId,
      name: fullName,
      transactionId: transactionId,
      message: 'Registration saved successfully!'
    }, useJson);

  } catch (err) {
    return buildResponse_({
      type: 'registration_result',
      ok: false,
      success: false,
      code: 'SERVER_ERROR',
      message: err.toString()
    }, useJson);
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({
      status: "active",
      version: "2026-v4",
      message: "SYNORA 2026 Registration API Active",
      headers: HEADERS
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Run this function inside Apps Script to test if your sheet inserts all 11 columns properly!
 */
function testSubmission() {
  var uniqueSuffix = String(new Date().getTime()).slice(-6);
  var res = doPost({
    parameter: {
      _mode: "fetch",
      name: "Test Delegate " + uniqueSuffix,
      gender: "Male",
      email: "test" + uniqueSuffix + "@example.com",
      phone: "9876" + uniqueSuffix,
      college: "GTN Arts & Science College",
      department: "Computer Science",
      year: "3rd Year",
      payment_date: "2026-12-02",
      transaction_id: "UPI-TEST-" + uniqueSuffix,
      event: "TechVista (Paper Presentation), PromptX (Prompt Engineering)",
      registration_id: "SYN-2026-" + uniqueSuffix.slice(-4)
    }
  });
  Logger.log("Test output: " + res.getContent());
}

/**
 * Run this function to clean, format, and align all 11 header columns in Row 1!
 */
function setupSheetHeaders() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName("Registrations") || ss.getActiveSheet() || ss.getSheets()[0];
  var range = sh.getRange(1, 1, 1, HEADERS.length);
  range.setValues([HEADERS]);
  range.setBackground('#1c140e');
  range.setFontColor('#fbbf24');
  range.setFontWeight('bold');
  range.setFontFamily('Arial');
  range.setHorizontalAlignment('center');
  sh.setFrozenRows(1);

  for (var i = 1; i <= HEADERS.length; i++) {
    sh.autoResizeColumn(i);
  }
  Logger.log("Headers formatted and aligned successfully in Row 1!");
}
