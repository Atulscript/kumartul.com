/**
 * Complete Google Sheets CRM + HTML Email Auto-Responder + Google Calendar Backend for kumaratul.com
 *
 * Tabs created automatically inside "CRM For Kumaratul.com":
 *   1) CRM Dashboard        -> Live KPIs & counts by stage and landing page
 *   2) CRM Pipeline         -> Master CRM view across all pages (Stage & Priority dropdowns + colors)
 *   3) Call Bookings        -> 20-min Strategy Calls booked via modal (Status dropdown + Meet link)
 *   4) Follow-Up Log        -> Log calls, WhatsApp, emails, and proposals per Lead ID
 *   5) Home Page            -> Leads from Home Growth Plan
 *   6) Website & WebApp     -> Leads from Website/WebApp Hero, Smart Planner & Lead Magnet
 *   7) Zoho CRM             -> Leads from Zoho CRM Hero, Scope Planner & Lead Magnet
 *   8) Paid Ads             -> Leads from Paid Ads Hero, Estimator & Lead Magnet
 *   9) Analytics & Tracking -> Leads from Tracking Hero, Readiness Check & Lead Magnet
 *  10) Contact Page         -> Leads from Contact Page
 *
 * SETUP / UPDATE INSTRUCTIONS:
 * 1. Open https://script.google.com (signed into hi@kumaratul.com) and create a new project named "CRM For Kumaratul.com"
 *    (or open Google Sheets as hi@kumaratul.com -> Blank sheet named "CRM For Kumaratul.com" -> Extensions -> Apps Script).
 * 2. Replace ALL code in Code.gs with this file and click Save (Ctrl/Cmd + S).
 * 3. Select getOrCreateSpreadsheet -> Run -> Review permissions -> Allow.
 * 4. Click "Deploy" -> "New deployment" -> Web app -> Execute as: Me (hi@kumaratul.com) -> Who has access: Anyone -> Deploy.
 */

const HOST_EMAIL = 'hi@kumaratul.com';
const HOST_NAME = 'Atul Kumar';
const SITE_URL = 'https://kumaratul.com';
const WHATSAPP_URL = 'https://wa.me/918010663137';
const GOOGLE_BOOKING_URL = 'https://calendar.google.com/calendar/appointments/schedules/AcZssZ3A5PCOhF-ECFM9HXii8BC9UCZ87wn733iW48_GsDXE1T-2fupSqaG5oBhqw5qCsEm0URonO1WG?gv=true';
const SPREADSHEET_ID = ''; // Leave '' to use bound Sheet or auto-create "CRM For Kumaratul.com" in hi@kumaratul.com Drive

const CRM_STAGES = ['New Lead', 'Contacted', 'Discovery Call', 'Proposal Sent', 'Won', 'Lost'];
const CRM_PRIORITIES = ['Hot', 'Warm', 'Normal'];
const BOOKING_STATUSES = ['Scheduled', 'Completed', 'Rescheduled', 'No-Show'];

const PIPELINE_HEADERS = [
  'Lead ID',
  'Created (IST)',
  'Page Tab',
  'Form Source / Variant',
  'Full Name',
  'Work Email',
  'WhatsApp / Phone',
  'Service / Goal',
  'Stage',
  'Priority',
  'Est. Deal Value ($)',
  'Next Follow-Up',
  'Owner',
  'Project Notes / Scope / Planner',
  'Page URL'
];

const PAGE_LEAD_HEADERS = [
  'Lead ID',
  'Timestamp (IST)',
  'Form Source / Variant',
  'Full Name',
  'Work Email',
  'WhatsApp / Phone',
  'Service / Goal',
  'Stage',
  'Project Notes / Scope / Planner',
  'Page URL'
];

const BOOKING_HEADERS = [
  'Booking ID',
  'Booked On (IST)',
  'Client Name',
  'Client Email',
  'WhatsApp / Phone',
  'Topic',
  'Call Start (IST)',
  'Client Timezone',
  'Call Status',
  'Google Meet Link',
  'Project Notes'
];

const FOLLOWUP_HEADERS = [
  'Date (IST)',
  'Lead ID',
  'Client Name',
  'Channel (Call / WhatsApp / Email)',
  'Outcome / Summary',
  'Next Action Date',
  'Logged By'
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

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function formatIstNow(dateObj) {
  return Utilities.formatDate(dateObj || new Date(), 'Asia/Kolkata', 'yyyy-MM-dd HH:mm:ss') + ' IST';
}

function nextSequentialId(prefix) {
  const props = PropertiesService.getScriptProperties();
  const key = 'SEQ_' + prefix;
  const current = Number(props.getProperty(key) || '1000') + 1;
  props.setProperty(key, String(current));
  return prefix + '-' + current;
}

function resolvePageTabName(source) {
  const s = String(source || '').toLowerCase();
  if (s.indexOf('home') !== -1) return 'Home Page';
  if (s.indexOf('web') !== -1) return 'Website & WebApp';
  if (s.indexOf('crm') !== -1 || s.indexOf('zoho') !== -1) return 'Zoho CRM';
  if (s.indexOf('ads') !== -1) return 'Paid Ads';
  if (s.indexOf('tracking') !== -1 || s.indexOf('analytics') !== -1) return 'Analytics & Tracking';
  if (s.indexOf('contact') !== -1) return 'Contact Page';
  return 'Home Page';
}

function inferPriority(source, notes) {
  const txt = (String(source || '') + ' ' + String(notes || '')).toLowerCase();
  if (txt.indexOf('asap') !== -1 || txt.indexOf('planner') !== -1 || txt.indexOf('call') !== -1) return 'Hot';
  if (txt.indexOf('lead magnet') !== -1 || txt.indexOf('blueprint') !== -1 || txt.indexOf('plan') !== -1) return 'Warm';
  return 'Normal';
}

function applyDropdownRule(sheet, colIndex, values) {
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(values, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, colIndex, 500, 1).setDataValidation(rule);
}

function ensureSheetTab(ss, tabName, headers, options) {
  let sheet = ss.getSheetByName(tabName);
  const isNew = !sheet;
  if (!sheet) {
    sheet = ss.insertSheet(tabName);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#070a10');
    headerRange.setFontColor('#ffffff');
    headerRange.setVerticalAlignment('middle');
    sheet.setRowHeight(1, 32);
    sheet.setFrozenRows(1);

    if (options && options.dropdowns) {
      options.dropdowns.forEach(d => applyDropdownRule(sheet, d.col, d.values));
    }
    if (options && options.stageColorsCol) {
      applyStageConditionalFormatting(sheet, options.stageColorsCol);
    }
  } else if (isNew && options && options.dropdowns) {
    options.dropdowns.forEach(d => applyDropdownRule(sheet, d.col, d.values));
  }
  return sheet;
}

function applyStageConditionalFormatting(sheet, colIndex) {
  const range = sheet.getRange(2, colIndex, 500, 1);
  const rules = [
    { text: 'New Lead', bg: '#e8f0fe', fg: '#1967d2' },
    { text: 'Contacted', bg: '#fef7e0', fg: '#b06000' },
    { text: 'Discovery Call', bg: '#f3e8fd', fg: '#7627bb' },
    { text: 'Proposal Sent', bg: '#e0f2fe', fg: '#0369a1' },
    { text: 'Won', bg: '#e6f4ea', fg: '#137333' },
    { text: 'Lost', bg: '#f1f3f4', fg: '#5f6368' }
  ].map(cfg =>
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo(cfg.text)
      .setBackground(cfg.bg)
      .setFontColor(cfg.fg)
      .setBold(true)
      .setRanges([range])
      .build()
  );
  sheet.setConditionalFormatRules(rules);
}

function ensureDashboardTab(ss) {
  let dash = ss.getSheetByName('CRM Dashboard');
  if (dash && dash.getLastRow() >= 10) return dash;
  if (!dash) dash = ss.insertSheet('CRM Dashboard', 0);

  dash.clear();
  dash.getRange('A1:C1').merge().setValue('CRM For Kumaratul.com — Live Dashboard')
    .setFontSize(14).setFontWeight('bold').setBackground('#070a10').setFontColor('#ffffff');
  dash.setRowHeight(1, 38);

  const rows = [
    ['Pipeline Overview', 'Count / Value', 'Notes'],
    ['Total Pipeline Leads', '=COUNTA(\'CRM Pipeline\'!A2:A)', 'All incoming website & LP leads'],
    ['New Leads (Needs Reply)', '=COUNTIF(\'CRM Pipeline\'!I2:I,"New Lead")', 'Target < 24h response'],
    ['Contacted', '=COUNTIF(\'CRM Pipeline\'!I2:I,"Contacted")', 'Active conversations'],
    ['Discovery Call Scheduled', '=COUNTIF(\'CRM Pipeline\'!I2:I,"Discovery Call")', 'Booked calls'],
    ['Proposals Sent', '=COUNTIF(\'CRM Pipeline\'!I2:I,"Proposal Sent")', 'Awaiting sign-off'],
    ['Closed Won Deals', '=COUNTIF(\'CRM Pipeline\'!I2:I,"Won")', 'Converted clients'],
    ['Total Won Deal Value ($)', '=SUMIF(\'CRM Pipeline\'!I2:I,"Won",\'CRM Pipeline\'!K2:K)', 'Sum of Est. Deal Value for Won'],
    ['', '', ''],
    ['Leads by Page', 'Total Leads', 'Tab Name'],
    ['Home Page', '=COUNTA(\'Home Page\'!A2:A)', 'Home Growth Plan'],
    ['Website & WebApp', '=COUNTA(\'Website & WebApp\'!A2:A)', 'Hero, Smart Planner & Lead Magnet'],
    ['Zoho CRM', '=COUNTA(\'Zoho CRM\'!A2:A)', 'CRM Hero, Scope & Lead Magnet'],
    ['Paid Ads', '=COUNTA(\'Paid Ads\'!A2:A)', 'Ads Hero, Estimator & Lead Magnet'],
    ['Analytics & Tracking', '=COUNTA(\'Analytics & Tracking\'!A2:A)', 'Tracking Hero, Readiness Check & Plan'],
    ['Contact Page', '=COUNTA(\'Contact Page\'!A2:A)', 'Direct Contact Form'],
    ['Call Bookings', '=COUNTA(\'Call Bookings\'!A2:A)', 'Popup Calendar Bookings']
  ];

  dash.getRange(2, 1, rows.length, 3).setValues(rows);
  dash.getRange('A2:C2').setFontWeight('bold').setBackground('#e8f0fe').setFontColor('#1967d2');
  dash.getRange('A11:C11').setFontWeight('bold').setBackground('#e6f4ea').setFontColor('#137333');
  dash.getRange('B3:B9').setFontWeight('bold');
  dash.getRange('B12:B18').setFontWeight('bold');
  dash.setColumnWidth(1, 240);
  dash.setColumnWidth(2, 140);
  dash.setColumnWidth(3, 280);
  return dash;
}

function getOrCreateSpreadsheet() {
  let ss = null;
  if (SPREADSHEET_ID) {
    ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  } else {
    try {
      ss = SpreadsheetApp.getActiveSpreadsheet();
    } catch (err) {
      ss = null;
    }
  }
  if (!ss) {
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
      ss = SpreadsheetApp.create('CRM For Kumaratul.com');
      props.setProperty('AUTO_SPREADSHEET_ID', ss.getId());
    }
  }

  ensureDashboardTab(ss);
  ensureSheetTab(ss, 'CRM Pipeline', PIPELINE_HEADERS, {
    dropdowns: [
      { col: 9, values: CRM_STAGES },
      { col: 10, values: CRM_PRIORITIES }
    ],
    stageColorsCol: 9
  });
  ensureSheetTab(ss, 'Call Bookings', BOOKING_HEADERS, {
    dropdowns: [{ col: 9, values: BOOKING_STATUSES }]
  });
  ensureSheetTab(ss, 'Follow-Up Log', FOLLOWUP_HEADERS);
  PAGE_TABS.forEach(tab => {
    ensureSheetTab(ss, tab, PAGE_LEAD_HEADERS, {
      dropdowns: [{ col: 8, values: CRM_STAGES }],
      stageColorsCol: 8
    });
  });

  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && defaultSheet.getLastRow() === 0 && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }

  return ss;
}

// Branded HTML Thank-You Email sent directly to the visitor who submitted a form
function buildVisitorThankYouHtml(params) {
  const firstName = escapeHtml((params.name || 'there').split(' ')[0]);
  const fullName = escapeHtml(params.name || '');
  const service = escapeHtml(params.service || 'Growth Consultation');
  const notes = escapeHtml(params.notes || 'None added');
  const leadId = escapeHtml(params.leadId || '');

  return `
  <!DOCTYPE html>
  <html>
  <body style="margin:0;padding:0;background-color:#f8fafd;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;color:#0f131c;">
    <table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="background-color:#f8fafd;padding:28px 12px;">
      <tr>
        <td align="center">
          <table role="presentation" width="600" cellspacing="0" cellpadding="0" style="max-width:600px;width:100%;background:#ffffff;border-radius:20px;overflow:hidden;border:1px solid #e2e8f0;box-shadow:0 8px 24px rgba(15,19,28,0.06);">
            <tr>
              <td style="background:#070a10;padding:28px 28px 24px 28px;color:#ffffff;">
                <div style="display:inline-block;padding:5px 12px;border-radius:999px;background:rgba(16,185,129,0.16);border:1px solid rgba(52,211,153,0.35);color:#6ee7b7;font-size:11px;font-weight:700;letter-spacing:0.6px;text-transform:uppercase;">
                  Request Received • Ref ${leadId}
                </div>
                <h1 style="margin:14px 0 6px 0;font-size:22px;line-height:1.25;font-weight:800;color:#ffffff;">
                  Thanks for reaching out, ${firstName}!
                </h1>
                <p style="margin:0;font-size:14px;line-height:1.5;color:#cbd5e1;">
                  I've received your details and will personally review everything and reply within <strong style="color:#ffffff;">24 hours</strong>.
                </p>
              </td>
            </tr>
            <tr>
              <td style="padding:24px 28px;">
                <table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="background:#f8fafd;border:1px solid #e2e8f0;border-radius:14px;padding:16px;">
                  <tr>
                    <td style="font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:0.6px;color:#1a73e8;padding-bottom:10px;">
                      Your Submitted Summary
                    </td>
                  </tr>
                  <tr>
                    <td style="font-size:13px;line-height:1.65;color:#334155;">
                      <div><strong>Name:</strong> ${fullName}</div>
                      <div><strong>Focus Area:</strong> ${service}</div>
                      <div><strong>Details:</strong> ${notes}</div>
                    </td>
                  </tr>
                </table>

                <div style="margin-top:22px;">
                  <div style="font-size:12px;font-weight:700;text-transform:uppercase;letter-spacing:0.5px;color:#64748b;margin-bottom:10px;">
                    What Happens Next
                  </div>
                  <div style="font-size:13px;line-height:1.6;color:#334155;">
                    <div style="margin-bottom:6px;"><strong style="color:#1a73e8;">1. Personal Review:</strong> I look over your goal, website, or workflow directly (no junior managers).</div>
                    <div style="margin-bottom:6px;"><strong style="color:#1e8e3e;">2. Clear Action Plan:</strong> You receive simple, practical options &amp; timeline tailored to your business.</div>
                    <div><strong style="color:#0f131c;">3. Zero Pressure:</strong> Quick 20-minute call if you'd like to talk through it live.</div>
                  </div>
                </div>

                <table role="presentation" cellspacing="0" cellpadding="0" style="margin-top:24px;">
                  <tr>
                    <td style="padding-right:10px;padding-bottom:8px;">
                      <a href="${GOOGLE_BOOKING_URL}" style="display:inline-block;padding:12px 20px;border-radius:999px;background:#1a73e8;color:#ffffff;font-size:13px;font-weight:700;text-decoration:none;">
                        Pick a 20-Min Call Slot &rarr;
                      </a>
                    </td>
                    <td style="padding-bottom:8px;">
                      <a href="${WHATSAPP_URL}?text=${encodeURIComponent('Hi Atul, I just submitted an inquiry (Ref ' + (params.leadId || '') + ') and wanted to connect.')}" style="display:inline-block;padding:12px 18px;border-radius:999px;background:#e6f4ea;color:#137333;font-size:13px;font-weight:700;text-decoration:none;">
                        WhatsApp +91 8010663137
                      </a>
                    </td>
                  </tr>
                </table>
              </td>
            </tr>
            <tr>
              <td style="background:#f1f5f9;padding:18px 28px;border-top:1px solid #e2e8f0;font-size:12px;line-height:1.5;color:#475569;">
                <strong style="color:#0f131c;">Atul Kumar</strong> • Independent Consultant &amp; Growth Architect<br>
                Websites &amp; WebApps • Zoho CRM • Paid Ads • GA4 &amp; Tracking<br>
                <a href="mailto:${HOST_EMAIL}" style="color:#1a73e8;text-decoration:none;">${HOST_EMAIL}</a> &nbsp;|&nbsp;
                <a href="${SITE_URL}" style="color:#1a73e8;text-decoration:none;">kumaratul.com</a>
              </td>
            </tr>
          </table>
        </td>
      </tr>
    </table>
  </body>
  </html>`;
}

// Branded HTML CRM Alert / Copy Email sent to Atul (hi@kumaratul.com)
function buildHostLeadCopyHtml(params, sheetUrl) {
  const cleanPhone = String(params.phone || '').replace(/[^\d+]/g, '');
  const waDirect = cleanPhone
    ? `https://wa.me/${cleanPhone.replace(/^\+/, '')}?text=${encodeURIComponent('Hi ' + (params.name || '') + ', thanks for reaching out via kumaratul.com!')}`
    : `${WHATSAPP_URL}`;

  return `
  <!DOCTYPE html>
  <html>
  <body style="margin:0;padding:0;background-color:#f1f5f9;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;color:#0f131c;">
    <table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="padding:24px 12px;">
      <tr>
        <td align="center">
          <table role="presentation" width="600" cellspacing="0" cellpadding="0" style="max-width:600px;width:100%;background:#ffffff;border-radius:18px;overflow:hidden;border:1px solid #cbd5e1;">
            <tr>
              <td style="background:#070a10;padding:20px 24px;color:#ffffff;">
                <div style="font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:0.6px;color:#60a5fa;">
                  CRM Alert • Tab: ${escapeHtml(params.tabName)} • ${escapeHtml(params.leadId)}
                </div>
                <h2 style="margin:8px 0 0 0;font-size:20px;font-weight:800;color:#ffffff;">
                  New Lead: ${escapeHtml(params.name)}
                </h2>
              </td>
            </tr>
            <tr>
              <td style="padding:22px 24px;">
                <table role="presentation" width="100%" cellspacing="0" cellpadding="6" style="font-size:13px;color:#1e293b;border-collapse:collapse;">
                  <tr><td style="width:140px;font-weight:700;color:#64748b;">Lead ID:</td><td><strong>${escapeHtml(params.leadId)}</strong> (${escapeHtml(params.priority)})</td></tr>
                  <tr><td style="font-weight:700;color:#64748b;">Sheet Tab:</td><td><strong>${escapeHtml(params.tabName)}</strong></td></tr>
                  <tr><td style="font-weight:700;color:#64748b;">Form Source:</td><td>${escapeHtml(params.source)}</td></tr>
                  <tr><td style="font-weight:700;color:#64748b;">Email:</td><td><a href="mailto:${escapeHtml(params.email)}" style="color:#1a73e8;text-decoration:none;">${escapeHtml(params.email)}</a></td></tr>
                  <tr><td style="font-weight:700;color:#64748b;">WhatsApp / Phone:</td><td>${escapeHtml(params.phone || 'Not provided')}</td></tr>
                  <tr><td style="font-weight:700;color:#64748b;">Service / Goal:</td><td><strong>${escapeHtml(params.service)}</strong></td></tr>
                  <tr><td style="font-weight:700;color:#64748b;vertical-align:top;">Notes / Scope:</td><td>${escapeHtml(params.notes || 'None')}</td></tr>
                  <tr><td style="font-weight:700;color:#64748b;">Time (IST):</td><td>${escapeHtml(params.timestamp)}</td></tr>
                </table>

                <div style="margin-top:16px;padding:10px 14px;border-radius:10px;background:#e6f4ea;color:#137333;font-size:12px;font-weight:600;">
                  &#10003; Branded HTML Thank-You email was automatically sent to ${escapeHtml(params.email)}.
                </div>

                <table role="presentation" cellspacing="0" cellpadding="0" style="margin-top:18px;">
                  <tr>
                    <td style="padding-right:8px;">
                      <a href="${sheetUrl}" style="display:inline-block;padding:10px 16px;border-radius:999px;background:#0f131c;color:#ffffff;font-size:12px;font-weight:700;text-decoration:none;">
                        Open CRM Sheet
                      </a>
                    </td>
                    <td style="padding-right:8px;">
                      <a href="mailto:${escapeHtml(params.email)}?subject=${encodeURIComponent('Re: Your inquiry at kumaratul.com (' + params.service + ')')}" style="display:inline-block;padding:10px 16px;border-radius:999px;background:#1a73e8;color:#ffffff;font-size:12px;font-weight:700;text-decoration:none;">
                        Reply by Email
                      </a>
                    </td>
                    ${cleanPhone ? `
                    <td>
                      <a href="${waDirect}" style="display:inline-block;padding:10px 16px;border-radius:999px;background:#1e8e3e;color:#ffffff;font-size:12px;font-weight:700;text-decoration:none;">
                        Message on WhatsApp
                      </a>
                    </td>` : ''}
                  </tr>
                </table>
              </td>
            </tr>
          </table>
        </td>
      </tr>
    </table>
  </body>
  </html>`;
}

// GET ?action=slots&date=YYYY-MM-DD -> returns busy intervals on Atul's calendar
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

// POST JSON body -> routes action === 'book' or action === 'lead'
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
  const leadId = nextSequentialId('AK');
  const timestamp = formatIstNow(new Date());
  const tabName = resolvePageTabName(source);
  const priority = inferPriority(source, notes);

  // 1) Append to Master CRM Pipeline tab
  const pipelineSheet = ensureSheetTab(ss, 'CRM Pipeline', PIPELINE_HEADERS, {
    dropdowns: [
      { col: 9, values: CRM_STAGES },
      { col: 10, values: CRM_PRIORITIES }
    ],
    stageColorsCol: 9
  });
  pipelineSheet.appendRow([
    leadId,
    timestamp,
    tabName,
    source,
    name,
    email,
    phone || '-',
    service,
    'New Lead',
    priority,
    '',
    '',
    HOST_NAME,
    notes || '-',
    pageUrl || '-'
  ]);

  // 2) Append to Page-Specific Tab
  const pageSheet = ensureSheetTab(ss, tabName, PAGE_LEAD_HEADERS, {
    dropdowns: [{ col: 8, values: CRM_STAGES }],
    stageColorsCol: 8
  });
  pageSheet.appendRow([
    leadId,
    timestamp,
    source,
    name,
    email,
    phone || '-',
    service,
    'New Lead',
    notes || '-',
    pageUrl || '-'
  ]);

  const mailParams = {
    leadId,
    timestamp,
    tabName,
    source,
    name,
    email,
    phone,
    service,
    notes,
    priority
  };

  // 3) Send Branded HTML Thank-You Email to the Visitor
  try {
    MailApp.sendEmail({
      to: email,
      name: HOST_NAME,
      replyTo: HOST_EMAIL,
      subject: `Thanks ${name.split(' ')[0]} — Received your ${service} request (Ref: ${leadId})`,
      body: `Hi ${name},\n\nThanks for reaching out via kumaratul.com regarding ${service}.\nI've received your request (Ref: ${leadId}) and will reply within 24 hours.\n\nBest,\nAtul Kumar\n${HOST_EMAIL} | +91 8010663137`,
      htmlBody: buildVisitorThankYouHtml(mailParams)
    });
  } catch (visitorMailErr) {
    // Continue cleanly even if visitor address rejects external mail
  }

  // 4) Send HTML CRM Copy & Alert Email to Atul (hi@kumaratul.com)
  MailApp.sendEmail({
    to: HOST_EMAIL,
    replyTo: email,
    subject: `New CRM Lead [${tabName}] ${leadId}: ${name} — ${service}`,
    body: `New Lead ${leadId} (${tabName})\nName: ${name}\nEmail: ${email}\nPhone: ${phone || '-'}\nService: ${service}\nNotes: ${notes || '-'}\nCRM Sheet: ${ss.getUrl()}`,
    htmlBody: buildHostLeadCopyHtml(mailParams, ss.getUrl())
  });

  return jsonResponse({
    ok: true,
    savedToSheet: true,
    leadId: leadId,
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

  const bookingId = nextSequentialId('CALL');
  const title = `20-Min Strategy Call: ${name} × ${HOST_NAME}`;
  const description = [
    `Booking Ref: ${bookingId}`,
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
  const nowIst = formatIstNow(new Date());
  const callStartIst = formatIstNow(startTime);

  // 1) Log to Call Bookings tab
  const bookingSheet = ensureSheetTab(ss, 'Call Bookings', BOOKING_HEADERS, {
    dropdowns: [{ col: 9, values: BOOKING_STATUSES }]
  });
  bookingSheet.appendRow([
    bookingId,
    nowIst,
    name,
    email,
    phone || '-',
    topic,
    callStartIst,
    visitorTz,
    'Scheduled',
    meetLink || 'Calendar invite sent',
    notes || '-'
  ]);

  // 2) Also add to Master CRM Pipeline as "Discovery Call" (Hot)
  const pipelineSheet = ensureSheetTab(ss, 'CRM Pipeline', PIPELINE_HEADERS, {
    dropdowns: [
      { col: 9, values: CRM_STAGES },
      { col: 10, values: CRM_PRIORITIES }
    ],
    stageColorsCol: 9
  });
  pipelineSheet.appendRow([
    bookingId,
    nowIst,
    'Call Bookings',
    '20-Min Strategy Call Modal',
    name,
    email,
    phone || '-',
    topic,
    'Discovery Call',
    'Hot',
    '',
    callStartIst.slice(0, 10),
    HOST_NAME,
    `Call: ${callStartIst} (${visitorTz})${meetLink ? ' | Meet: ' + meetLink : ''}${notes ? ' | ' + notes : ''}`,
    SITE_URL
  ]);

  // 3) Send HTML Thank-You Confirmation Email to Client + Copy to Atul
  const clientHtml = buildVisitorThankYouHtml({
    leadId: bookingId,
    name: name,
    service: `${topic} — Strategy Call (${callStartIst})`,
    notes: `${meetLink ? 'Google Meet: ' + meetLink + ' | ' : ''}Client Timezone: ${visitorTz}${notes ? ' | ' + notes : ''}`
  });

  try {
    MailApp.sendEmail({
      to: email,
      name: HOST_NAME,
      replyTo: HOST_EMAIL,
      subject: `Confirmed: 20-Min Strategy Call with Atul Kumar (${callStartIst})`,
      body: `Hi ${name},\n\nYour 20-minute strategy call is confirmed for ${callStartIst}.\n${meetLink ? 'Google Meet: ' + meetLink + '\n' : ''}A calendar invite has also been sent to ${email}.\n\nBest,\nAtul Kumar`,
      htmlBody: clientHtml
    });
  } catch (err) {
    // Calendar invite still handles delivery
  }

  MailApp.sendEmail({
    to: HOST_EMAIL,
    replyTo: email,
    subject: `New Call Booked [${bookingId}]: ${name} (${callStartIst})`,
    body: description + (meetLink ? `\nGoogle Meet: ${meetLink}` : '') + `\n\nCRM Sheet: ${ss.getUrl()}`,
    htmlBody: buildHostLeadCopyHtml({
      leadId: bookingId,
      timestamp: nowIst,
      tabName: 'Call Bookings',
      source: '20-Min Booking Popup',
      name: name,
      email: email,
      phone: phone,
      service: `${topic} (${callStartIst})`,
      notes: `${meetLink ? 'Google Meet: ' + meetLink + ' | ' : ''}${notes || 'None'}`,
      priority: 'Hot'
    }, ss.getUrl())
  });

  return jsonResponse({
    ok: true,
    bookingId: bookingId,
    meetLink: meetLink,
    startIso: startTime.toISOString(),
    endIso: endTime.toISOString()
  });
}
