// =====================================================================
// SYNORA 2026 - The Gandhigram Rural Institute (Deemed to be University)
// Google Sheets Backend API (v2026-6)
// =====================================================================
// SHEET TAB 1: Registrations (12 Exact Columns)
// A: Timestamp
// B: Full Name
// C: Programme
// D: Email
// E: Phone
// F: College
// G: Department
// H: Year
// I: Payment Date
// J: Transaction ID
// K: Event
// L: Payment Proof (Google Drive clickable link to uploaded screenshot)
//
// SHEET TAB 2: Brochure_Downloads
// A: Timestamp | B: Entered Name on Brochure | C: Event
// =====================================================================

// Organizer notification email (set your email address here and redeploy Apps Script)
var ORGANIZER_EMAIL = 'YOUR_ORGANIZER_EMAIL@gmail.com';

var HEADERS = [
  'Timestamp',
  'Full Name',
  'Programme',
  'Email',
  'Phone',
  'College',
  'Department',
  'Year',
  'Payment Date',
  'Transaction ID',
  'Event',
  'Payment Proof'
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

function savePaymentProofToDrive_(base64Data, mimeType, origName, regId, fullName, txnId) {
  if (!base64Data) return '';
  var folderName = 'SYNORA_2026_Payment_Proofs';
  var folders = DriveApp.getFoldersByName(folderName);
  var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);

  var cleanBase64 = String(base64Data).replace(/^data:[^;]+;base64,/, '');
  var decoded = Utilities.base64Decode(cleanBase64);
  var safePrefix = (regId + '_' + fullName + '_' + txnId).replace(/[^a-zA-Z0-9_-]/g, '_').slice(0, 80);
  var ext = (mimeType && mimeType.indexOf('png') !== -1) ? '.png' : '.jpg';
  var blob = Utilities.newBlob(decoded, mimeType || 'image/jpeg', safePrefix + ext);

  var file = folder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (shareErr) {}
  return file.getUrl();
}

function ensureProofHeaderColumn_(sh, sheetHeaders) {
  for (var i = 0; i < sheetHeaders.length; i++) {
    var h = String(sheetHeaders[i] || '').trim().toLowerCase();
    if (h === 'payment proof' || h === 'proof' || h === 'screenshot' || h === 'payment screenshot') {
      return sheetHeaders;
    }
  }
  var newColIdx = sheetHeaders.length + 1;
  var cell = sh.getRange(1, newColIdx);
  cell.setValue('Payment Proof');
  cell.setBackground('#1c140e');
  cell.setFontColor('#fbbf24');
  cell.setFontWeight('bold');
  sheetHeaders.push('Payment Proof');
  return sheetHeaders;
}

function logPosterDownload_(ss, assetName) {
  var pSheet = ss.getSheetByName('Poster_Downloads');
  if (!pSheet) {
    pSheet = ss.insertSheet('Poster_Downloads');
    var hdr = pSheet.getRange(1, 1, 1, 3);
    hdr.setValues([['Timestamp', 'Asset', 'Total Downloads']]);
    hdr.setBackground('#1c140e');
    hdr.setFontColor('#fbbf24');
    hdr.setFontWeight('bold');
    pSheet.setFrozenRows(1);
  }
  var ts = Utilities.formatDate(new Date(), "Asia/Kolkata", "MM/dd/yyyy HH:mm:ss");
  var totalCount = Math.max(1, pSheet.getLastRow());
  pSheet.appendRow([ts, assetName || 'SYNORA 2026 Official Poster', totalCount]);
  return { timestamp: ts, total: totalCount };
}

function sendRegistrationEmails_(info, proofBase64, proofType, proofName) {
  var summaryLines = [
    'SYNORA 2026 — Registration & Payment Details',
    'The Gandhigram Rural Institute (Deemed to be University)',
    'Date: 21.12.2026',
    '--------------------------------------------------',
    'Reference / Pass ID : ' + info.regId,
    'Full Name           : ' + info.fullName,
    'Programme           : ' + info.programme,
    'Email               : ' + info.email,
    'Phone               : ' + info.phone,
    'College             : ' + info.college,
    'Department          : ' + info.department,
    'Year of Study       : ' + info.year,
    'Registered Event(s) : ' + info.eventName,
    'Fee Paid            : Rs. 200 per head',
    'Payment Date        : ' + info.paymentDate,
    'Transaction ID/UTR  : ' + info.transactionId,
    'Payment Proof Link  : ' + (info.proofUrl || 'Attached / Saved in Drive'),
    '--------------------------------------------------'
  ].join('\n');

  // 1) Confirmation copy to participant
  if (info.email && info.email.indexOf('@') !== -1) {
    try {
      MailApp.sendEmail({
        to: info.email,
        subject: 'SYNORA 2026 Registration Confirmed — Ref: ' + info.regId,
        body: 'Dear ' + info.fullName + ',\n\nThank you for registering for SYNORA 2026 (21.12.2026).\nHere is a copy of your submitted registration:\n\n' +
          summaryLines + '\n\nPlease bring your Official Pass / Reference ID (' + info.regId + ') on 21.12.2026.\n\nWarm regards,\nSYNORA 2026 Organizing Committee\nDepartment of Computer Science and Applications'
      });
    } catch (e1) {}
  }

  // 2) Full copy + proof attachment to organizer
  if (ORGANIZER_EMAIL && ORGANIZER_EMAIL.indexOf('@') !== -1 && ORGANIZER_EMAIL.indexOf('YOUR_ORGANIZER_EMAIL') === -1) {
    try {
      var mailOpts = {
        to: ORGANIZER_EMAIL,
        subject: '[SYNORA 2026] New Registration — ' + info.fullName + ' (' + info.regId + ')',
        body: 'New registration received for SYNORA 2026:\n\n' + summaryLines
      };
      if (proofBase64) {
        var cleanB64 = String(proofBase64).replace(/^data:[^;]+;base64,/, '');
        var decoded = Utilities.base64Decode(cleanB64);
        var ext = (proofType && proofType.indexOf('png') !== -1) ? '.png' : '.jpg';
        mailOpts.attachments = [Utilities.newBlob(decoded, proofType || 'image/jpeg', (info.regId + '_' + (proofName || 'proof' + ext)))];
      }
      MailApp.sendEmail(mailOpts);
    } catch (e2) {}
  }
}

function logBrochureDownload_(ss, brochureName) {
  var bSheet = ss.getSheetByName('Brochure_Downloads');
  if (!bSheet) {
    bSheet = ss.insertSheet('Brochure_Downloads');
    var hdr = bSheet.getRange(1, 1, 1, 3);
    hdr.setValues([['Timestamp', 'Entered Name on Brochure', 'Action']]);
    hdr.setBackground('#1c140e');
    hdr.setFontColor('#fbbf24');
    hdr.setFontWeight('bold');
    bSheet.setFrozenRows(1);
  }
  var ts = Utilities.formatDate(new Date(), "Asia/Kolkata", "MM/dd/yyyy HH:mm:ss");
  bSheet.appendRow([ts, brochureName || 'Visitor', 'Brochure Downloaded']);
  return ts;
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

    // Handle Poster Download count in Google Sheets
    if (String(d.action || '') === 'poster_download') {
      var pAsset = String(d.asset_name || 'SYNORA 2026 Official Poster').trim();
      var pRes = logPosterDownload_(ss, pAsset);
      return buildResponse_({
        type: 'poster_log',
        ok: true,
        success: true,
        timestamp: pRes.timestamp,
        totalDownloads: pRes.total
      }, useJson);
    }

    // Handle Brochure Download notification in Google Sheets
    if (String(d.action || '') === 'brochure_download') {
      var bName = String(d.brochure_name || 'Visitor').trim();
      var tsLogged = logBrochureDownload_(ss, bName);
      return buildResponse_({
        type: 'brochure_log',
        ok: true,
        success: true,
        timestamp: tsLogged
      }, useJson);
    }

    var sh = ss.getSheetByName("Registrations") || ss.getActiveSheet() || ss.getSheets()[0];

    // If sheet is completely empty, initialize the 12 headers in Row 1
    if (sh.getLastRow() === 0) {
      var headerRange = sh.getRange(1, 1, 1, HEADERS.length);
      headerRange.setValues([HEADERS]);
      headerRange.setBackground('#1c140e');
      headerRange.setFontColor('#fbbf24');
      headerRange.setFontWeight('bold');
      sh.setFrozenRows(1);
    }

    var lastCol = Math.max(sh.getLastColumn(), HEADERS.length);
    var sheetHeaders = sh.getRange(1, 1, 1, lastCol).getValues()[0];
    sheetHeaders = ensureProofHeaderColumn_(sh, sheetHeaders);
    lastCol = sheetHeaders.length;

    // Extract and sanitize all fields submitted by the website form
    var fullName = String(d.name || d.full_name || d.fullName || d['Full Name'] || '').trim();
    var programme = String(d.programme || d.program || d.Programme || '').trim();
    var email = String(d.email || d.email_address || d.Email || '').trim();
    var phone = String(d.phone || d.mobile || d.contact || d.Phone || '').trim();
    var college = String(d.college || d.institution || d.College || '').trim();
    var department = String(d.department || d.dept || d.Department || '').trim();
    var year = String(d.year || d.year_of_study || d.Year || '').trim();
    var paymentDate = String(d.payment_date || d.paymentDate || d.pay_date || d['Payment Date'] || '').trim();
    var transactionId = String(d.transaction_id || d.transactionId || d.txn_id || d.txnid || d.utr || d['Transaction ID'] || '').trim();
    var proofBase64 = String(d.payment_proof_base64 || '').trim();
    var proofType = String(d.payment_proof_type || 'image/jpeg').trim();
    var proofName = String(d.payment_proof_name || 'payment_proof.jpg').trim();

    var eventName = String(d.event || d.events || d['Event'] || '').trim();
    if (!eventName && e && e.parameters && e.parameters.event_choice) {
      eventName = e.parameters.event_choice.join(', ');
    } else if (!eventName && d.event_choice) {
      eventName = String(d.event_choice).trim();
    }

    var regId = String(d.registration_id || d.registrationId || d.id || d.reg_id || '').trim();
    if (!regId) {
      regId = 'INT-2026-' + Math.floor(1000 + Math.random() * 9000);
    }
    var timestamp = Utilities.formatDate(new Date(), "Asia/Kolkata", "MM/dd/yyyy HH:mm:ss");

    if (!fullName || !programme || !email || !phone || !paymentDate || !transactionId || !eventName) {
      return buildResponse_({
        type: 'registration_result',
        ok: false,
        success: false,
        code: 'MISSING_FIELDS',
        message: 'Please complete all required fields (Name, Programme, Email, Phone, Events, Payment Date, and Transaction ID).'
      }, useJson);
    }

    if (String(d._require_proof || '') === '1' && !proofBase64) {
      return buildResponse_({
        type: 'registration_result',
        ok: false,
        success: false,
        code: 'MISSING_PROOF',
        message: 'Please upload your Payment Proof Screenshot before completing registration.'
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

    // Save uploaded payment screenshot to Google Drive ONLY after duplicate checks pass
    var proofUrl = '';
    if (proofBase64) {
      try {
        proofUrl = savePaymentProofToDrive_(proofBase64, proofType, proofName, regId, fullName, transactionId);
      } catch (driveErr) {
        return buildResponse_({
          type: 'registration_result',
          ok: false,
          success: false,
          code: 'DRIVE_AUTH_REQUIRED',
          message: 'Payment proof storage requires Google Drive permission in Apps Script: ' + driveErr.toString()
        }, useJson);
      }
    }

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
      } else if (h === 'programme' || h === 'program' || h === 'gender') {
        row.push(programme);
        matchedAny = true;
      } else if (h === 'email' || h === 'email address' || h === 'gmail' || h === 'mail') {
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
      } else if (h === 'payment proof' || h === 'proof' || h === 'screenshot' || h === 'payment screenshot') {
        row.push(proofUrl || '');
        matchedAny = true;
      } else {
        row.push('');
      }
    }

    if (!matchedAny || row.length === 0) {
      row = [
        timestamp,
        fullName,
        programme,
        email,
        phone ? "'" + phone : '',
        college,
        department,
        year,
        paymentDate ? "'" + paymentDate : '',
        transactionId ? "'" + transactionId : '',
        eventName,
        proofUrl || ''
      ];
    }

    sh.appendRow(row);

    sendRegistrationEmails_({
      regId: regId,
      fullName: fullName,
      programme: programme,
      email: email,
      phone: phone,
      college: college,
      department: department,
      year: year,
      eventName: eventName,
      paymentDate: paymentDate,
      transactionId: transactionId,
      proofUrl: proofUrl
    }, proofBase64, proofType, proofName);

    return buildResponse_({
      type: 'registration_result',
      ok: true,
      success: true,
      registrationId: regId,
      name: fullName,
      transactionId: transactionId,
      proofUrl: proofUrl,
      message: 'Registration & payment proof saved successfully!'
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
  var params = (e && e.parameter) ? e.parameter : {};
  if (params.action === 'ping') {
    var cache = CacheService.getScriptCache();
    var sid = String(params.sid || 'anon').slice(0, 48);
    var now = new Date().getTime();
    var raw = cache.get('ACTIVE_VIEWERS_MAP');
    var map = {};
    if (raw) {
      try { map = JSON.parse(raw); } catch (err) { map = {}; }
    }
    map[sid] = now;
    var activeCount = 0;
    var cleanMap = {};
    for (var k in map) {
      if (now - map[k] <= 90000) {
        cleanMap[k] = map[k];
        activeCount++;
      }
    }
    cache.put('ACTIVE_VIEWERS_MAP', JSON.stringify(cleanMap), 300);
    return ContentService
      .createTextOutput(JSON.stringify({
        status: 'active',
        activeViewers: Math.max(1, activeCount)
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  return ContentService
    .createTextOutput(JSON.stringify({
      status: "active",
      version: "2026-v6",
      message: "SYNORA 2026 Registration API Active",
      headers: HEADERS
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

function testSubmission() {
  var uniqueSuffix = String(new Date().getTime()).slice(-6);
  var res = doPost({
    parameter: {
      _mode: "fetch",
      name: "Test Participant " + uniqueSuffix,
      programme: "MCA",
      email: "test" + uniqueSuffix + "@example.com",
      phone: "9876" + uniqueSuffix,
      college: "The Gandhigram Rural Institute",
      department: "Computer Science and Applications",
      year: "1st Year",
      payment_date: "2026-12-05",
      transaction_id: "UPI-TEST-" + uniqueSuffix,
      event: "Paper Presentation, Debugging",
      registration_id: "INT-2026-" + uniqueSuffix.slice(-4),
      payment_proof_base64: "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
      payment_proof_type: "image/png"
    }
  });
  Logger.log("Test output: " + res.getContent());
}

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

  var bSheet = ss.getSheetByName('Brochure_Downloads');
  if (!bSheet) {
    bSheet = ss.insertSheet('Brochure_Downloads');
    var hdr = bSheet.getRange(1, 1, 1, 3);
    hdr.setValues([['Timestamp', 'Entered Name on Brochure', 'Action']]);
    hdr.setBackground('#1c140e');
    hdr.setFontColor('#fbbf24');
    hdr.setFontWeight('bold');
    bSheet.setFrozenRows(1);
  }

  var folders = DriveApp.getFoldersByName('SYNORA_2026_Payment_Proofs');
  if (!folders.hasNext()) {
    DriveApp.createFolder('SYNORA_2026_Payment_Proofs');
  }
  Logger.log("Headers (12 cols), Brochure_Downloads tab & Drive folder ready!");
}
