/**
 * Unified Google Workspace Backend for kumaratul.com
 * Creates SEPARATE Google Sheet tabs for EVERY page + Call Bookings, and emails hi@kumaratul.com:
 *   Tabs auto-created:
 *     1) Home Page
 *     2) Website & WebApp
 *     3) Zoho CRM
 *     4) Paid Ads
 *     5) Analytics & Tracking
 *     6) Contact Page
 *     7) Call Bookings (Google Calendar + Meet invite)
 *
 * SETUP / UPDATE INSTRUCTIONS:
 * 1. Open https://script.google.com (signed into hi@kumaratul.com) and open your existing project.
 * 2. Replace ALL code in Code.gs with this file and click Save (Ctrl/Cmd + S).
 *    - Optional: Paste an existing Google Sheet ID into SPREADSHEET_ID below, OR leave '' to auto-create
 *      "kumaratul.com — Leads & Call Bookings" in your Google Drive automatically on the first submission!
 *    - Optional for automatic Google Meet links: click "Services +" -> add "Google Calendar API".
 * 3. Click "Deploy" -> "Manage deployments" -> click the Pencil (Edit) icon -> Version: "New version" -> "Deploy".
 *    (Using "Manage deployments -> New version" keeps your exact same /exec URL!)
 */

const HOST_EMAIL = 'hi@kumaratul.com';
const HOST_NAME = 'Atul Kumar';
const SPREADSHEET_ID = ''; // Leave blank to auto-create & remember a Sheet in your Google Drive

const LEAD_HEADERS = [
  'Timestamp (IST)',
  'Form Source / Variant',
  'Full Name',
  'Work Email',
  'WhatsApp / Phone',
  'Service / Goal',
  'Project Notes / Planner / Audit',
  'Page URL'
];

const BOOKING_HEADERS = [
  'Timestamp (IST)',
  'Client Name',
  'Client Email',
  'WhatsApp / Phone',
  'Topic',
  'Call Start (IST)',
  'Client Timezone',
  'Google Meet Link',
  'Project Notes'
];

const PAGE_TABS = [
  'Home Page',
  'Website & WebApp',
  'Zoho CRM',
  'Paid Ads',
  'Analytics & Tracking',
  'Contact Page'
];

function jsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function formatIstNow(dateObj) {
  return Utilities.formatDate(dateObj || new Date(), 'Asia/Kolkata', 'yyyy-MM-dd HH:mm:ss') + ' IST';
}

function resolvePageTabName(source) {
  const s = String(source || '').toLowerCase();
  if (s.indexOf('home') !== -1) return 'Home Page';
  if (s.indexOf('web') !== -1) return 'Website & WebApp';
  if (s.indexOf('crm') !== -1 || s.indexOf('zoho') !== -1) return 'Zoho CRM';
  if (s.indexOf('ads') !== -1) return 'Paid Ads';
  if (s.indexOf('tracking') !== -1 || s.indexOf('analytics') !== -1) return 'Analytics & Tracking';
  if (s.indexOf('contact') !== -1) return 'Contact Page';
  return 'Other Leads';
}

function ensureSheetTab(ss, tabName, headers) {
  let sheet = ss.getSheetByName(tabName);
  if (!sheet) {
    sheet = ss.insertSheet(tabName);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#0f131c');
    headerRange.setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getOrCreateSpreadsheet() {
  let ss = null;
  if (SPREADSHEET_ID) {
    ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  } else {
    const props = PropertiesService.getScriptProperties();
    const savedId = props.getProperty('AUTO_SPREADSHEET_ID');
    if (savedId) {
      try {
        ss = SpreadsheetApp.openById(savedId);
      } catch (err) {
        ss = null;
      }
    }
    if (!ss) {
      ss = SpreadsheetApp.create('kumaratul.com — Leads & Call Bookings');
      props.setProperty('AUTO_SPREADSHEET_ID', ss.getId());
    }
  }

  // Ensure all per-page tabs + Call Bookings tab exist cleanly
  PAGE_TABS.forEach(tab => ensureSheetTab(ss, tab, LEAD_HEADERS));
  ensureSheetTab(ss, 'Call Bookings', BOOKING_HEADERS);

  // Remove empty default Sheet1 if present
  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && defaultSheet.getLastRow() === 0 && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }

  return ss;
}

// GET ?action=slots&date=YYYY-MM-DD -> returns busy intervals on Atul's calendar for that day
function doGet(e) {
  try {
    const dateStr = (e && e.parameter && e.parameter.date) || '';
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) {
      return jsonResponse({ ok: true, busy: [] });
    }
    const dayStart = new Date(dateStr + 'T00:00:00+05:30');
    const dayEnd = new Date(dateStr + 'T23:59:59+05:30');
    const events = CalendarApp.getDefaultCalendar().getEvents(dayStart, dayEnd);
    const busy = events
      .filter(ev => ev.getMyStatus() !== CalendarApp.GuestStatus.NO)
      .map(ev => ({
        start: ev.getStartTime().toISOString(),
        end: ev.getEndTime().toISOString()
      }));
    return jsonResponse({ ok: true, busy });
  } catch (err) {
    return jsonResponse({ ok: false, busy: [], error: err.message });
  }
}

// POST JSON body -> routes action === 'book' (Calendar + Call Bookings tab) or action === 'lead' (Per-Page tab + Email)
function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) || '{}';
    const data = JSON.parse(raw);
    const action = String(data.action || 'lead').toLowerCase();

    if (action === 'book') {
      return handleBookingPost(data);
    }
    return handleLeadPost(data);
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function handleLeadPost(data) {
  const name = String(data.name || '').trim();
  const email = String(data.email || '').trim();
  const phone = String(data.phone || '').trim();
  const service = String(data.service || 'General Inquiry').trim();
  const source = String(data.source || '#home').trim();
  const notes = String(data.notes || '').trim();
  const pageUrl = String(data.pageUrl || '').trim();

  if (!name || !email) {
    return jsonResponse({ ok: false, error: 'Name and email are required.' });
  }

  const ss = getOrCreateSpreadsheet();
  const tabName = resolvePageTabName(source);
  const sheet = ensureSheetTab(ss, tabName, LEAD_HEADERS);

  const timestamp = formatIstNow(new Date());
  sheet.appendRow([
    timestamp,
    source,
    name,
    email,
    phone || '-',
    service,
    notes || '-',
    pageUrl || '-'
  ]);

  const emailBody = [
    `New Lead Received on kumaratul.com`,
    ``,
    `Sheet Tab: ${tabName}`,
    `Time: ${timestamp}`,
    `Form / Source: ${source}`,
    `Name: ${name}`,
    `Email: ${email}`,
    `WhatsApp / Phone: ${phone || 'Not provided'}`,
    `Service / Goal: ${service}`,
    `Notes / Scope: ${notes || 'None'}`,
    ``,
    `Open Google Sheet: ${ss.getUrl()}`
  ].join('\n');

  MailApp.sendEmail({
    to: HOST_EMAIL,
    replyTo: email,
    subject: `New Lead [${tabName}]: ${name} — ${service}`,
    body: emailBody
  });

  return jsonResponse({
    ok: true,
    savedToSheet: true,
    tabName: tabName,
    sheetUrl: ss.getUrl()
  });
}

function handleBookingPost(data) {
  const name = String(data.name || '').trim();
  const email = String(data.email || '').trim();
  const phone = String(data.phone || '').trim();
  const topic = String(data.topic || 'Strategy Call').trim();
  const notes = String(data.notes || '').trim();
  const startIso = String(data.startIso || '');
  const endIso = String(data.endIso || '');
  const visitorTz = String(data.visitorTimezone || 'UTC');

  if (!name || !email || !startIso || !endIso) {
    return jsonResponse({ ok: false, error: 'Missing required fields.' });
  }

  const startTime = new Date(startIso);
  const endTime = new Date(endIso);
  if (isNaN(startTime.getTime()) || isNaN(endTime.getTime())) {
    return jsonResponse({ ok: false, error: 'Invalid time slot.' });
  }

  const conflicts = CalendarApp.getDefaultCalendar().getEvents(startTime, endTime)
    .filter(ev => ev.getMyStatus() !== CalendarApp.GuestStatus.NO);
  if (conflicts.length > 0) {
    return jsonResponse({ ok: false, conflict: true, error: 'This slot was just booked. Please pick another time.' });
  }

  const title = `20-Min Strategy Call: ${name} × ${HOST_NAME}`;
  const description = [
    `Topic: ${topic}`,
    `Client: ${name} (${email})`,
    phone ? `WhatsApp / Phone: ${phone}` : '',
    `Client Timezone: ${visitorTz}`,
    notes ? `Project Notes: ${notes}` : '',
    '',
    'Booked directly via kumaratul.com'
  ].filter(Boolean).join('\n');

  let meetLink = '';

  if (typeof Calendar !== 'undefined' && Calendar.Events && Calendar.Events.insert) {
    const resource = {
      summary: title,
      description: description,
      start: { dateTime: startTime.toISOString() },
      end: { dateTime: endTime.toISOString() },
      attendees: [{ email: email, displayName: name }],
      conferenceData: {
        createRequest: {
          requestId: 'kumaratul-' + Date.now(),
          conferenceSolutionKey: { type: 'hangoutsMeet' }
        }
      }
    };
    const created = Calendar.Events.insert(resource, 'primary', {
      conferenceDataVersion: 1,
      sendUpdates: 'all'
    });
    meetLink = created.hangoutLink || '';
  } else {
    CalendarApp.getDefaultCalendar().createEvent(title, startTime, endTime, {
      description: description,
      guests: email,
      sendInvites: true
    });
  }

  const ss = getOrCreateSpreadsheet();
  const sheet = ensureSheetTab(ss, 'Call Bookings', BOOKING_HEADERS);
  sheet.appendRow([
    formatIstNow(new Date()),
    name,
    email,
    phone || '-',
    topic,
    formatIstNow(startTime),
    visitorTz,
    meetLink || 'Calendar invite sent',
    notes || '-'
  ]);

  MailApp.sendEmail({
    to: HOST_EMAIL,
    replyTo: email,
    subject: `New 20-Min Call Booked: ${name} (${topic})`,
    body: description + (meetLink ? `\nGoogle Meet: ${meetLink}` : '') + `\n\nOpen Google Sheet: ${ss.getUrl()}`
  });

  return jsonResponse({
    ok: true,
    meetLink: meetLink,
    startIso: startTime.toISOString(),
    endIso: endTime.toISOString()
  });
}
