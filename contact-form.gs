// contact-form.gs
/**
 * DIYSEO website contact form: the website posts each message here; it is saved to the Sheet
 * "DIYSEO website messages" (made on first run, in My Drive) and emailed to you.
 * Its own Apps Script project (DIYSEO-website-form), separate from the client intake form.
 * Web app: Execute as Me, Who has access: Anyone. First time only: pick setup > Run > Allow.
 */

const MAX_PER_DAY = 30;

// First run: asks Google's permission and makes the Sheet
function setup() { messagesTab(); }

function doPost(e) {
  const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  try {
    const d = JSON.parse(e.postData.contents);
    const f = k => String(d[k] || '').trim().slice(0, k === 'message' ? 2000 : 200);
    if (!f('name') || !f('contact')) return out({ error: 'Name and phone or email are needed.' });
    if (!underDailyCap()) return out({ error: 'Messages are paused for today.' });
    const tab = messagesTab();
    // a leading = + - @ would run as a Sheet formula
    tab.appendRow([new Date(), f('name'), f('contact'), f('need'), f('message')].map(v => typeof v === 'string' ? v.replace(/^[=+\-@]/, "'$&") : v));
    const link = tab.getParent().getUrl();
    const esc = s => s.replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
    MailApp.sendEmail({
      to: 'DIYSEO.support@gmail.com', // already public on the site; avoids an extra Google permission
      subject: 'Website message: ' + f('name'),
      body: 'Name: ' + f('name') + '\nPhone or email: ' + f('contact') + '\nNeeds: ' + f('need') + '\n\n' + f('message') + '\n\nAll messages: ' + link,
      htmlBody: '<div style="font-family:Inter,Arial,sans-serif;color:#1c2d3d;max-width:520px">' +
        '<p style="font-weight:700;color:#446386">New message from your website</p>' +
        '<p><b>Name:</b> ' + esc(f('name')) + '<br><b>Phone or email:</b> ' + esc(f('contact')) + '<br><b>Needs:</b> ' + esc(f('need')) + '</p>' +
        '<p style="white-space:pre-wrap">' + esc(f('message')) + '</p><p><a href="' + link + '" style="color:#446386;font-weight:700">All website messages</a></p></div>'
    });
    return out({ ok: true });
  } catch (err) {
    return out({ error: 'Send failed: ' + err.message });
  }
}

// The Sheet's id is kept in Script Properties; made with a header row the first time
function messagesTab() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SHEET_ID');
  if (!id) {
    const ss = SpreadsheetApp.create('DIYSEO website messages');
    ss.getSheets()[0].setName('Messages').appendRow(['Date', 'Name', 'Phone or email', 'Needs', 'Message']);
    props.setProperty('SHEET_ID', id = ss.getId());
  }
  return SpreadsheetApp.openById(id).getSheets()[0];
}

// Stops strangers flooding the Sheet and your inbox
function underDailyCap() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const props = PropertiesService.getScriptProperties(), key = 'msgs:' + new Date().toISOString().slice(0, 10);
    const n = +props.getProperty(key) || 0;
    if (n >= MAX_PER_DAY) return false;
    props.setProperty(key, String(n + 1));
    return true;
  } finally { lock.releaseLock(); }
}
