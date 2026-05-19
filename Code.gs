// =========================================
// SKILLS INC. BOOKING SYSTEM
// Backend (Google Apps Script)
// =========================================

// ---------------------------------------------------------------------------
// ROUTING
// ---------------------------------------------------------------------------

/**
 * Entry point for GET requests.
 * - ?mode=public  → serves the public booking form (Public.html)
 * - (default)     → serves the admin dashboard (Index.html)
 */
function doGet(e) {
  if (e.parameter && e.parameter.mode === 'public') {
    return HtmlService.createHtmlOutputFromFile('Public')
      .setTitle('SKILLS Facility Booking Request')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=0');
  }

  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('SKILLS Admin Booking System')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ---------------------------------------------------------------------------
// PENDING REQUESTS — EXPIRY MANAGEMENT
// ---------------------------------------------------------------------------

/**
 * Marks any PENDING request older than 20 minutes as EXPIRED.
 * Called automatically before reading the schedule or pending queue.
 */
function cleanExpiredRequests() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Pending Approvals');
  if (!sheet) return;

  const data  = sheet.getDataRange().getValues();
  const now   = Date.now();
  const EXPIRY_MS = 20 * 60 * 1000; // 20 minutes

  for (let i = 1; i < data.length; i++) {
    if (data[i][13] === 'PENDING') {
      const reqTime = new Date(data[i][0]).getTime();
      if (now - reqTime > EXPIRY_MS) {
        sheet.getRange(i + 1, 14).setValue('EXPIRED');
      }
    }
  }
}

// ---------------------------------------------------------------------------
// SCHEDULE — READ
// ---------------------------------------------------------------------------

/**
 * Returns all confirmed and pending bookings for a given date string (yyyy-MM-dd).
 * Expired requests are cleaned first so they never appear on the grid.
 *
 * @param  {string} dateString  Date in "yyyy-MM-dd" format
 * @return {Object[]}           Array of booking objects
 */
function getBookingsForDate(dateString) {
  cleanExpiredRequests();

  const tz       = Session.getScriptTimeZone();
  const dbSheet  = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Master Database');
  const pSheet   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Pending Approvals');
  const bookings = [];

  // --- Confirmed bookings from Master Database ---
  if (dbSheet) {
    const dbData    = dbSheet.getDataRange().getValues();
    const dbDisplay = dbSheet.getDataRange().getDisplayValues();

    for (let i = 1; i < dbData.length; i++) {
      if (!dbData[i][3]) continue;

      try {
        const rowDate = new Date(dbData[i][3]);
        if (isNaN(rowDate.getTime())) continue;

        if (Utilities.formatDate(rowDate, tz, 'yyyy-MM-dd') === dateString) {
          bookings.push({
            court:     String(dbDisplay[i][4]),
            sport:     String(dbDisplay[i][5]),
            startTime: String(dbDisplay[i][6]),
            endTime:   String(dbDisplay[i][7]),
            bookingID: String(dbDisplay[i][17]),
            type:      'CONFIRMED',
          });
        }
      } catch (err) {
        // Skip malformed rows silently
      }
    }
  }

  // --- Temporary reservations from Pending Approvals ---
  if (pSheet) {
    const pData    = pSheet.getDataRange().getValues();
    const pDisplay = pSheet.getDataRange().getDisplayValues();

    for (let i = 1; i < pData.length; i++) {
      if (pData[i][13] !== 'PENDING') continue;

      const datesArr  = String(pDisplay[i][8]).split(' | ');
      const courtsArr = String(pDisplay[i][9]).split(' | ');
      const sportsArr = String(pDisplay[i][10]).split(' | ');
      const startsArr = String(pDisplay[i][11]).split(' | ');
      const endsArr   = String(pDisplay[i][12]).split(' | ');

      for (let j = 0; j < datesArr.length; j++) {
        if (datesArr[j].trim() === dateString) {
          bookings.push({
            court:     courtsArr[j].trim(),
            sport:     sportsArr[j] ? sportsArr[j].trim() : '',
            startTime: startsArr[j].trim(),
            endTime:   endsArr[j].trim(),
            bookingID: String(pDisplay[i][1]),
            type:      'PENDING',
          });
        }
      }
    }
  }

  return bookings;
}

// ---------------------------------------------------------------------------
// BOOKINGS — WRITE (Admin)
// ---------------------------------------------------------------------------

/**
 * Saves a fully-paid booking to the Master Database.
 * Performs conflict detection before writing.
 * Sends an email receipt if an email address is provided.
 * If approving a pending request, marks it as APPROVED in Pending Approvals.
 *
 * @param  {Object} bookingData  Booking payload from the frontend
 * @return {string}              "Success" on completion, or throws on conflict
 */
function saveBookingToDatabase(bookingData) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Master Database');

  const dates        = bookingData.dateOfEvent  || [];
  const courts       = bookingData.court        || [];
  const sports       = bookingData.sportType    || [];
  const timeStarts   = bookingData.timeStarted  || [];
  const timeEnds     = bookingData.timeEnded    || [];
  const totalHoursArr = bookingData.totalHours  || [];
  const basesArr     = bookingData.batchBases   || [];
  const totalsArr    = bookingData.batchTotals  || [];

  // --- Conflict detection ---
  for (let d = 0; d < dates.length; d++) {
    const existingBookings = getBookingsForDate(dates[d]);
    const newStart = parseTimeToNumberServer(timeStarts[d]);
    const newEnd   = parseTimeToNumberServer(timeEnds[d]);

    for (const b of existingBookings) {
      const sameCourt = b.court === courts[d] || courts[d] === 'Whole Gym' || b.court === 'Whole Gym';
      if (!sameCourt) continue;

      const exStart = parseTimeToNumberServer(b.startTime);
      const exEnd   = parseTimeToNumberServer(b.endTime);

      if (newStart < exEnd && newEnd > exStart) {
        // Allow conflict only when approving the same pending request
        const approvingOwn = b.type === 'PENDING'
          && bookingData.pendingReqId
          && b.bookingID === bookingData.pendingReqId;

        if (!approvingOwn) {
          throw new Error(
            `CONFLICT! ${b.court} is already booked or temporarily reserved on ` +
            `${dates[d]} between ${b.startTime} and ${b.endTime}.`
          );
        }
      }
    }
  }

  // --- Write rows to Master Database ---
  for (let d = 0; d < dates.length; d++) {
    sheet.appendRow([
      new Date(),
      bookingData.fullName,
      bookingData.organization,
      dates[d],
      courts[d],
      sports[d],
      timeStarts[d],
      timeEnds[d],
      totalHoursArr[d],
      bookingData.paymentMode,
      basesArr[d],
      bookingData.additionalChargesText,
      totalsArr[d],
      bookingData.address,
      bookingData.idType,
      bookingData.idNumber,
      bookingData.transactionRef,
      bookingData.bookingID,
      bookingData.emailAddress,
    ]);
  }

  // --- Mark pending request as APPROVED ---
  if (bookingData.pendingReqId) {
    const pSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Pending Approvals');
    if (pSheet) {
      const pData = pSheet.getDataRange().getValues();
      for (let i = 1; i < pData.length; i++) {
        if (pData[i][1] === bookingData.pendingReqId) {
          pSheet.getRange(i + 1, 14).setValue('APPROVED');
          break;
        }
      }
    }
  }

  // --- Send email receipt ---
  if (bookingData.emailAddress && bookingData.emailAddress.trim() !== '') {
    sendEmailReceipt(bookingData);
  }

  return 'Success';
}

// ---------------------------------------------------------------------------
// EMAIL
// ---------------------------------------------------------------------------

/**
 * Sends an HTML booking confirmation receipt to the client.
 *
 * @param {Object} data  Booking payload (same shape as saveBookingToDatabase input)
 */
function sendEmailReceipt(data) {
  const subject = `SKILLS Inc. Booking Confirmation - Ref: ${data.bookingID}`;

  // Build slot rows
  let slotsHtml = '';
  for (let i = 0; i < data.dateOfEvent.length; i++) {
    slotsHtml += `
      <div style="margin-bottom:10px;padding:10px;background-color:#f1f5f9;border-left:4px solid #3b82f6;">
        <strong>Date:</strong> ${data.dateOfEvent[i]}<br>
        <strong>Facility:</strong> ${data.court[i]}<br>
        <strong>Sport/Package:</strong> ${data.sportType[i]}<br>
        <strong>Time:</strong> ${data.timeStarted[i]} to ${data.timeEnded[i]} (${data.totalHours[i]} hrs)
      </div>`;
  }

  // Payment info
  let paymentHtml = `<strong>Payment Mode:</strong> ${data.paymentMode}`;
  if (data.paymentMode === 'Online Transfer' && data.transactionRef) {
    paymentHtml += `<br><strong>Transaction Ref #:</strong> ${data.transactionRef}`;
  }

  const totalBase    = data.batchBases.reduce((a, b) => a + b, 0);
  const addCharges   = data.dailyAdd ?? 0;
  const addLabel     = data.additionalChargesText !== '0' ? data.additionalChargesText : 'None';

  const htmlBody = `
    <div style="font-family:Arial,sans-serif;color:#1e293b;max-width:600px;margin:0 auto;
                border:1px solid #cbd5e1;padding:20px;border-radius:8px;">
      <div style="text-align:center;border-bottom:2px solid #1e293b;padding-bottom:15px;margin-bottom:20px;">
        <h1 style="color:#0f172a;margin:0;letter-spacing:1px;">SKILLS INC.</h1>
        <p style="margin:5px 0 0;color:#64748b;font-size:14px;">Facility Rental Receipt &amp; Pass</p>
        <p style="font-weight:bold;margin-top:10px;color:#3b82f6;">Booking Ref: ${data.bookingID}</p>
      </div>

      <p>Dear <strong>${data.fullName}</strong>,</p>
      <p>Thank you for booking with SKILLS Inc. Below are your confirmed reservation details:</p>

      <div style="margin-bottom:20px;">
        <strong>Client Information:</strong><br>
        Organization: ${data.organization || 'N/A'}<br>
        ID Provided: ${data.idType} - ${data.idNumber}
      </div>

      <h3 style="border-bottom:1px solid #cbd5e1;padding-bottom:5px;color:#0f172a;">Reserved Slots:</h3>
      ${slotsHtml}

      <div style="margin-top:20px;">
        <h3 style="border-bottom:1px solid #cbd5e1;padding-bottom:5px;color:#0f172a;">Payment Details:</h3>
        ${paymentHtml}<br><br>
        <strong>Total Base Amount:</strong> PHP ${totalBase.toFixed(2)}<br>
        <strong>Additional Charges:</strong> PHP ${addCharges.toFixed(2)} <em>(${addLabel})</em><br>
        <strong style="font-size:18px;color:#0f172a;display:block;margin-top:10px;">
          GRAND TOTAL PAID: PHP ${data.grandTotal.toFixed(2)}
        </strong>
      </div>

      <div style="margin-top:30px;padding:15px;background-color:#f8fafc;border:1px solid #cbd5e1;
                  font-size:11px;color:#475569;text-align:justify;line-height:1.5;">
        <h4 style="text-align:center;margin-top:0;text-transform:uppercase;">Waiver of Liability</h4>
        <p>I voluntarily assume all risks associated with using SKILLS Inc. gymnasium facilities.
           I release SKILLS Inc. from any liability for personal injury, property damage, or loss incurred.
           I agree to maintain proper decorum, understanding that disruptive behavior may result in expulsion.
           This waiver binds my family and representatives.</p>
        <p><em>By proceeding with this booking, you acknowledge that you have read, understood,
           and agreed to this waiver of liability.</em></p>
      </div>
    </div>`;

  MailApp.sendEmail({ to: data.emailAddress, subject, htmlBody });
}

// ---------------------------------------------------------------------------
// PENDING REQUESTS — PUBLIC SUBMISSION
// ---------------------------------------------------------------------------

/**
 * Saves a new booking request from the public form to Pending Approvals.
 * A unique REQ-XXXXX ID is generated and returned to the client.
 *
 * @param  {Object} reqData  Public form payload
 * @return {string}          Generated request ID (e.g. "REQ-48271")
 */
function submitPublicRequest(reqData) {
  const sheet  = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Pending Approvals');
  const reqID  = 'REQ-' + Math.floor(10000 + Math.random() * 90000);

  sheet.appendRow([
    new Date(),
    reqID,
    reqData.fullName,
    reqData.organization,
    reqData.emailAddress,
    reqData.address,
    reqData.idType,
    reqData.idNumber,
    reqData.dateOfEvent.join(' | '),
    reqData.court.join(' | '),
    reqData.sportType.join(' | '),
    reqData.timeStarted.join(' | '),
    reqData.timeEnded.join(' | '),
    'PENDING',
    reqData.paymentMode,
    reqData.transactionRef,
  ]);

  return reqID;
}

// ---------------------------------------------------------------------------
// PENDING REQUESTS — ADMIN READ & ACTIONS
// ---------------------------------------------------------------------------

/**
 * Returns all currently PENDING requests (newest first).
 * Expired requests are cleaned before fetching.
 *
 * @return {Object[]}  Array of pending request objects
 */
function getPendingRequests() {
  cleanExpiredRequests();

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Pending Approvals');
  if (!sheet) return [];

  const data     = sheet.getDataRange().getDisplayValues();
  const requests = [];

  for (let i = data.length - 1; i > 0; i--) {
    if (data[i][13] !== 'PENDING') continue;

    requests.push({
      reqID:          data[i][1],
      fullName:       data[i][2],
      organization:   data[i][3],
      emailAddress:   data[i][4],
      address:        data[i][5],
      idType:         data[i][6],
      idNumber:       data[i][7],
      dates:          data[i][8],
      courts:         data[i][9],
      sports:         data[i][10],
      starts:         data[i][11],
      ends:           data[i][12],
      paymentMode:    data[i][14] || 'Cash',
      transactionRef: data[i][15] || '',
    });
  }

  return requests;
}

/**
 * Marks a pending request as REJECTED and emails the client with a reason.
 *
 * @param  {string} reqID   Request ID to reject
 * @param  {string} reason  Rejection reason (emailed to the client)
 * @param  {string} email   Client email address
 * @param  {string} name    Client full name
 * @return {string}         "Success"
 */
function rejectRequest(reqID, reason, email, name) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Pending Approvals');
  const data  = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][1] === reqID) {
      sheet.getRange(i + 1, 14).setValue('REJECTED');
      break;
    }
  }

  MailApp.sendEmail({
    to: email,
    subject: `SKILLS Inc. Booking Request Update - ${reqID}`,
    htmlBody: `
      <div style="font-family:Arial,sans-serif;color:#1e293b;max-width:600px;margin:0 auto;
                  border:1px solid #cbd5e1;padding:20px;border-radius:8px;">
        <div style="text-align:center;border-bottom:2px solid #1e293b;padding-bottom:15px;margin-bottom:20px;">
          <h1 style="color:#0f172a;margin:0;letter-spacing:1px;">SKILLS INC.</h1>
          <p style="font-weight:bold;margin-top:10px;color:#dc2626;">Request Update: ${reqID}</p>
        </div>
        <p>Dear <strong>${name}</strong>,</p>
        <p>We regret to inform you that your recent facility booking request could not be accommodated at this time.</p>
        <div style="margin-bottom:20px;padding:15px;background-color:#fef2f2;border-left:4px solid #ef4444;">
          <strong>Reason provided by Administrator:</strong><br>${reason}
        </div>
        <p>If you would like to request alternative dates or times, please submit a new request through our portal.</p>
        <p>Thank you,</p>
        <p><strong>SKILLS Inc. Admin</strong></p>
      </div>`,
  });

  return 'Success';
}

// ---------------------------------------------------------------------------
// DATABASE — READ (Admin)
// ---------------------------------------------------------------------------

/**
 * Returns the full Master Database as display values (for the admin table view).
 *
 * @return {string[][]}  2-D array of display values including header row
 */
function getAllBookings() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Master Database');
  if (!sheet) return [];
  return sheet.getDataRange().getDisplayValues();
}

// ---------------------------------------------------------------------------
// ANALYTICS
// ---------------------------------------------------------------------------

/**
 * Aggregates booking data for the Analytics & Reporting dashboard.
 *
 * @return {Object|null}  Analytics payload, or null if the sheet is missing
 */
function getAnalyticsData() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Master Database');
  if (!sheet) return null;

  const data        = sheet.getDataRange().getValues();
  const displayData = sheet.getDataRange().getDisplayValues();

  let totalRevenue  = 0;
  let totalBookings = 0;
  let totalHours    = 0;

  const revenueBySport   = {};
  const courtUtilization = { 'Court 1': 0, 'Court 2': 0, 'Court 3': 0, 'Whole Gym': 0 };
  const peakDays = {
    Monday: 0, Tuesday: 0, Wednesday: 0, Thursday: 0,
    Friday: 0, Saturday: 0, Sunday: 0,
  };

  const timeLabels = [
    '6:00 AM','7:00 AM','8:00 AM','9:00 AM','10:00 AM','11:00 AM',
    '12:00 PM','1:00 PM','2:00 PM','3:00 PM','4:00 PM','5:00 PM',
    '6:00 PM','7:00 PM','8:00 PM','9:00 PM',
  ];
  const peakHours = {};
  timeLabels.forEach(t => (peakHours[t] = 0));

  const DAY_NAMES = ['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'];

  for (let i = 1; i < data.length; i++) {
    if (!data[i][3]) continue;

    totalBookings++;

    const court = String(data[i][4]);
    courtUtilization[court] = (courtUtilization[court] ?? 0) + 1;

    const sport   = String(data[i][5]);
    const hours   = parseFloat(data[i][8]) || 0;
    const revenue = parseFloat(data[i][12]) || 0;

    totalHours   += hours;
    totalRevenue += revenue;
    revenueBySport[sport] = (revenueBySport[sport] ?? 0) + revenue;

    try {
      const d = new Date(data[i][3]);
      if (!isNaN(d.getTime())) peakDays[DAY_NAMES[d.getDay()]]++;
    } catch (err) { /* skip */ }

    const startNum = parseTimeToNumberServer(displayData[i][6]);
    const endNum   = parseTimeToNumberServer(displayData[i][7]);

    for (let h = Math.floor(startNum); h < Math.ceil(endNum); h++) {
      const ampm    = h >= 12 && h < 24 ? 'PM' : 'AM';
      const hr      = h > 12 ? h - 12 : h === 0 ? 12 : h;
      const timeStr = `${hr}:00 ${ampm}`;
      if (peakHours[timeStr] !== undefined) peakHours[timeStr]++;
    }
  }

  return { totalRevenue, totalBookings, totalHours, revenueBySport, courtUtilization, peakDays, peakHours };
}

// ---------------------------------------------------------------------------
// UTILITIES
// ---------------------------------------------------------------------------

/**
 * Converts a 12-hour time string (e.g. "2:30 PM") to a decimal number
 * suitable for arithmetic comparisons (e.g. 14.5).
 *
 * @param  {string} timeStr  Time string in "h:mm AM/PM" format
 * @return {number}          Decimal hour value, or 0 on parse failure
 */
function parseTimeToNumberServer(timeStr) {
  if (!timeStr || typeof timeStr !== 'string') return 0;

  const parts = timeStr.split(' ');
  if (parts.length < 2) return 0;

  const timeParts = parts[0].split(':');
  let hours = parseInt(timeParts[0]) || 0;
  const mins  = parseInt(timeParts[1]) || 0;
  const ampm  = parts[1].toUpperCase();

  if (ampm === 'PM' && hours !== 12) hours += 12;
  if (ampm === 'AM' && hours === 12) hours  = 0;

  return hours + mins / 60;
}
