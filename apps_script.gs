// =====================================================================
// SYNORA 2026 - National Level Inter-Collegiate Technical Symposium
// Google Sheets Backend API for Registration Form
// =====================================================================
// SPREADSHEET: Website Registration Database
// SHEET TAB: Registrations
//
// COLUMNS IN YOUR SPREADSHEET (Exact Match):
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

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  lock.waitLock(25000);
  try {
    var d = {};
    if (e && e.postData && e.postData.contents) {
      try {
        d = JSON.parse(e.postData.contents);
      } catch (err) {
        d = e.parameter || {};
      }
    } else if (e && e.parameter) {
      d = e.parameter;
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    // Use the "Registrations" tab if present, otherwise the first tab
    var sh = ss.getSheetByName("Registrations") || ss.getSheets()[0];
    // Use the "Registrations" tab if present, otherwise the active/first tab
    var sh = ss.getSheetByName("Registrations") || ss.getActiveSheet() || ss.getSheets()[0];

    // If sheet is empty, create the 11 headers in Row 1
    // If sheet is completely empty, initialize the 11 headers in Row 1
    if (sh.getLastRow() === 0) {
      var headerRange = sh.getRange(1, 1, 1, HEADERS.length);
      headerRange.setValues([HEADERS]);
      headerRange.setBackground('#1c140e');
      headerRange.setFontColor('#fbbf24');
      headerRange.setFontWeight('bold');
      sh.setFrozenRows(1);
    }

    // Read existing row 1 headers to dynamically map into exact columns
    // Read existing row 1 headers to map each field to its exact column
    var lastCol = Math.max(sh.getLastColumn(), HEADERS.length);
    var sheetHeaders = sh.getRange(1, 1, 1, lastCol).getValues()[0];

    // Extract all field variations submitted by the website form
    var fullName = d.name || d.full_name || d.fullName || d['Full Name'] || '';
    var gender = d.gender || d.Gender || '';
    var email = d.email || d.email_address || d.Email || '';
    var phone = d.phone || d.mobile || d.contact || d.Phone || '';
    var college = d.college || d.institution || d.College || '';
    var department = d.department || d.dept || d.Department || '';
    var year = d.year || d.year_of_study || d.Year || '';
    var paymentDate = d.payment_date || d.paymentDate || d.pay_date || d['Payment Date'] || '';
    var transactionId = d.transaction_id || d.transactionId || d.txn_id || d.txnid || d.utr || d['Transaction ID'] || '';
    
    // Event extraction with multi-select checkbox support
    var eventName = d.event || d.events || d['Event'] || '';
    if (!eventName && e && e.parameters && e.parameters.event_choice) {
      eventName = e.parameters.event_choice.join(', ');
    } else if (!eventName && d.event_choice) {
      eventName = d.event_choice;
    }

    var regId = d.registration_id || d.registrationId || d.id || d.reg_id || ('SYN-2026-' + Math.floor(1000 + Math.random() * 9000));
    var timestamp = new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' });
    var timestamp = Utilities.formatDate(new Date(), "Asia/Kolkata", "MM/dd/yyyy HH:mm:ss");

    // Build the row data matching the sheet's actual columns in Row 1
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
        row.push(phone);
        row.push("'" + String(phone)); // Prefix single quote so Google Sheets treats as text and keeps leading zeros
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
        row.push(paymentDate);
        matchedAny = true;
      } else if (h === 'transaction id' || h === 'transaction_id' || h === 'utr' || h === 'txn id') {
        row.push(transactionId);
        row.push("'" + String(transactionId)); // Prefix single quote to keep alphanumeric/numeric codes intact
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

    // Fallback: If header mapping didn't find headers, append standard 11 columns
    if (!matchedAny || row.length === 0) {
      row = [
        timestamp,
        fullName,
        gender,
        email,
        "'" + String(phone),
        college,
        department,
        year,
        paymentDate,
        "'" + String(transactionId),
        eventName
      ];
    }

    // Append the accurately mapped row
    sh.appendRow(row);

    // Return HTML output with postMessage to notify website
    // Return HTML output with postMessage to notify website iframe
    var html = '<!DOCTYPE html><html><body><script>' +
      'window.parent.postMessage(' + JSON.stringify({
        type: 'registration_result',
        success: true,
        registrationId: regId,
        name: fullName,
        transactionId: transactionId
      }) + ', "*");' +
      '</script></body></html>';

    return HtmlService.createHtmlOutput(html).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);

  } catch (err) {
    var errHtml = '<!DOCTYPE html><html><body><script>' +
      'window.parent.postMessage(' + JSON.stringify({
        type: 'registration_result',
        success: false,
        message: err.toString()
      }) + ', "*");' +
      '</script></body></html>';

    return HtmlService.createHtmlOutput(errHtml).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  return ContentService.createTextOutput("SYNORA 2026 Registration API Active");
}

/**
 * Run this function inside Apps Script to test if your sheet inserts columns properly!
 * Click 'testSubmission' in the top toolbar and click 'Run'.
 */
function testSubmission() {
  doPost({
    parameter: {
      name: "Test Delegate",
      name: "Guru Test",
      gender: "Male",
      email: "test@example.com",
      email: "guru@example.com",
      phone: "9876543210",
      college: "National Engineering College",
      department: "CSE",
      college: "GTN Arts & Science College",
      department: "Computer Science",
      year: "3rd Year",
      payment_date: "2026-11-28",
      transaction_id: "UPI-TEST-123456",
      transaction_id: "UPI-TXN-9876543210",
      event: "TechVista (Paper Presentation), PromptX (Prompt Engineering)",
      registration_id: "SYN-2026-8888"
      registration_id: "SYN-2026-1001"
    }
  });
  Logger.log("Test submission inserted into sheet successfully!");
  Logger.log("✅ Test submission successfully inserted into sheet with all 11 columns!");
}

/**
 * Run this function to clean and format your 11 header columns in Row 1!
 * Run this function to clean, format, and align all 11 header columns in Row 1!
 */
function setupSheetHeaders() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName("Registrations") || ss.getSheets()[0];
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
  Logger.log("Headers formatted successfully!");
  Logger.log("✅ Headers formatted and aligned successfully in Row 1!");
}
