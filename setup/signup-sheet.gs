/**
 * Dragonova sign-ups → Google Sheet (free, no monthly limit)
 *
 * Every time someone submits the "Get event invites" form on the website,
 * this script adds (or updates) a row in your Google Sheet and emails you.
 *
 * ONE-TIME SETUP (about 5 minutes)
 *  1. Go to https://sheets.new and name the sheet "Dragonova sign-ups".
 *  2. In the sheet: Extensions → Apps Script. Delete what's there, paste this whole file, click Save.
 *  3. Click Deploy → New deployment → gear icon → "Web app".
 *       Description: Dragonova sign-ups
 *       Execute as:  Me
 *       Who has access: Anyone
 *     Click Deploy, then Authorize access (choose your Google account → Advanced → Go to project → Allow).
 *  4. Copy the "Web app URL" (it ends in /exec) and paste it into index.html:
 *       const SIGNUP_URL = 'https://script.google.com/macros/s/.../exec';
 *  5. Push the site. Submit the form once yourself to check a row appears.
 *
 * If you edit this script later: Deploy → Manage deployments → pencil → Version: "New version" → Deploy.
 * (The URL stays the same.)
 */

const SHEET_NAME = 'Sign-ups';
const HEADERS = ['Signed up', 'Name', 'Email', 'City / area', 'Interested as', 'Last updated', 'Times submitted'];
const NOTIFY = true; // set to false to stop the email you get for each sign-up
const ROLES = { attendee: 'Attendee', creative: 'Creative / teacher', venue: 'Café / venue' };

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (data._gotcha) return reply({ ok: true }); // spam bot filled the hidden field

    const clip = (v, n) => String(v || '').trim().slice(0, n);
    const email = clip(data.email, 200).toLowerCase();
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return reply({ ok: false, error: 'Please enter a valid email address.' });
    const name = clip(data.name, 100), city = clip(data.city, 100);
    const role = ROLES[data.role] || ROLES.attendee;

    lock.waitLock(10000);
    const sheet = getSheet();
    const now = new Date();
    const emails = sheet.getLastRow() > 1 ? sheet.getRange(2, 3, sheet.getLastRow() - 1, 1).getValues().map(r => String(r[0]).toLowerCase()) : [];
    const i = emails.indexOf(email);
    let repeat = false;
    if (i >= 0) {
      // Same email again: keep one row per person, refresh their details
      const row = i + 2, count = Number(sheet.getRange(row, 7).getValue()) || 1;
      sheet.getRange(row, 2, 1, 6).setValues([[name || sheet.getRange(row, 2).getValue(), email, city || sheet.getRange(row, 4).getValue(), role, now, count + 1]]);
      repeat = true;
    } else {
      sheet.appendRow([now, name, email, city, role, now, 1]);
    }
    lock.releaseLock();

    if (NOTIFY) {
      MailApp.sendEmail({
        to: Session.getEffectiveUser().getEmail(),
        replyTo: email,
        subject: `New Dragonova sign-up: ${role}${repeat ? ' (repeat)' : ''}`,
        body: `Name: ${name || '—'}\nEmail: ${email}\nCity / area: ${city || '—'}\nInterested as: ${role}\n\nReply to this email to write back to them.\nAll sign-ups: ${SpreadsheetApp.getActive().getUrl()}`
      });
    }
    return reply({ ok: true });
  } catch (err) {
    try { lock.releaseLock(); } catch (e2) {}
    return reply({ ok: false, error: 'Server error' });
  }
}

// Visiting the URL in a browser just confirms it's running
function doGet() { return reply({ ok: true, service: 'Dragonova sign-ups' }); }

function getSheet() {
  const ss = SpreadsheetApp.getActive();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME, 0);
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.getRange('A:A').setNumberFormat('mmm d, yyyy h:mm am/pm');
    sheet.getRange('F:F').setNumberFormat('mmm d, yyyy h:mm am/pm');
    const blank = ss.getSheetByName('Sheet1');
    if (blank && blank.getLastRow() === 0) ss.deleteSheet(blank);
  }
  return sheet;
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
