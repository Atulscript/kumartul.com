/**
 * Google Calendar + Google Meet Booking Backend (Free for Google Workspace)
 * Target site: https://kumaratul.com
 *
 * 4-STEP SETUP (Takes ~3 minutes):
 * 1. Go to https://script.google.com (signed into hi@kumaratul.com Google Workspace) -> New project.
 * 2. Paste this entire file into Code.gs and click Save (Ctrl/Cmd + S).
 *    (Optional for automatic Google Meet links: click "Services +" on the left -> add "Google Calendar API".)
 * 3. Click "Deploy" -> "New deployment" -> Select type "Web app":
 *      - Execute as: Me (hi@kumaratul.com)
 *      - Who has access: Anyone
 *    Click "Deploy" and authorize Calendar + Mail access when prompted.
 * 4. Copy the Web App URL (ends with /exec) and paste it into `GOOGLE_APPS_SCRIPT_URL` inside index.html.
 */

const HOST_EMAIL = 'hi@kumaratul.com';
const HOST_NAME = 'Atul Kumar';
const CALL_DURATION_MINUTES = 20;

function jsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// GET ?date=YYYY-MM-DD -> returns busy intervals on Atul's calendar for that day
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

// POST JSON body -> creates Google Calendar event (+ Google Meet link if Calendar API enabled) and emails invite
function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) || '{}';
    const data = JSON.parse(raw);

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

    // Check slot conflict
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

    // Try Advanced Calendar API first so Google Meet link is generated automatically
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
      // Fallback to built-in CalendarApp if Advanced Calendar API service wasn't enabled
      CalendarApp.getDefaultCalendar().createEvent(title, startTime, endTime, {
        description: description,
        guests: email,
        sendInvites: true
      });
    }

    // Notify Atul immediately
    MailApp.sendEmail({
      to: HOST_EMAIL,
      replyTo: email,
      subject: `New 20-Min Call Booked: ${name} (${topic})`,
      body: description + (meetLink ? `\nGoogle Meet: ${meetLink}` : '')
    });

    return jsonResponse({
      ok: true,
      meetLink: meetLink,
      startIso: startTime.toISOString(),
      endIso: endTime.toISOString()
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}
