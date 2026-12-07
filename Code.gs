/**
 * TEST MODE (beta). While TEST_MODE is true, every email the app sends (all of it goes through send_ below)
 * is limited to the addresses in TEST_ALLOWED. Anyone else (teachers, other admins, requesters) is not emailed.
 * A blocked mail is written to the Email log tab as "blocked (test mode)".
 * Set TEST_MODE = false when testing is finished.
 */
var TEST_MODE = true;
var TEST_ALLOWED = ['c.leslie@bisstockholm.se', 's.winters@bisstockholm.se'];
var TEST_NAMES = { 'c.leslie@bisstockholm.se': 'Calandra Leslie', 's.winters@bisstockholm.se': 'Sarah Ann Winters' };

// Keeps only the allowed addresses from a "a@b.se, Name <c@d.se>" list. Returns a comma-separated string.
function testAllowedList_(list) {
  return String(list || '')
    .split(/[,;]/)
    .map(function (s) { return s.trim(); })
    .filter(function (s) {
      if (!s) return false;
      var m = s.match(/<([^>]+)>/);               // "Name <a@b.se>"
      var addr = (m ? m[1] : s).toLowerCase();
      return TEST_ALLOWED.indexOf(addr) !== -1;
    })
    .join(',');
}

/**
 * Test helpers. Run from the editor, then open the Email log tab. Delete when testing is finished.
 */
function testGuardBlocked() {   // nothing is sent; the Email log shows "blocked (test mode)"
  send_('someone.else@bisstockholm.se', 'Guard test (should be blocked)', 'If you receive this, the guard is not working.', 'Guard test', 'TEST-BLOCK');
}
function testGuardAllowed() {   // one mail arrives at each allowed address
  TEST_ALLOWED.forEach(e => send_(e, 'Guard test (should arrive)', 'The guard let this through.', 'Guard test', 'TEST-ALLOW'));
}

/**
 * Digital learning subscriptions: request, forward, approve, activate, remind.
 *
 *  1. Anyone with the link opens "Request a subscription" (no point of contact to choose).
 *  2. The admin receives every request by email.
 *  3. The approver decides either in the web app (Approve / Deny) or right in the sheet:
 *     Requests tab, column "Decision" (dropdown: Approve / Decline).
 *     Approve: the row goes to "Keep (green)" in alphabetical order, the approver gets a confirmation
 *     email, and calandra.leslie@gmail.com (and the requester) get "approved, you will be contacted
 *     as soon as it is active".
 *  4. Anna marks it active in the web app: the Keep row gets its renewal date and the
 *     "now active until <date>" emails go out.
 *  5. A daily trigger emails 60, 30 and 15 days before a subscription expires.
 *
 * Setup once: paste this file and Index.html, run setup() and approve the permissions
 * (it asks for permission to send email), then Deploy > Manage deployments > New version.
 * Run setup() again after pasting a new version: it installs the sheet trigger for the Decision dropdown.
 */
const APP_VERSION = 'v72 beta: admin emails only';
const TZ = 'Europe/Stockholm';

const TAB = {
  REQ: 'Requests',
  REQUESTED: 'Requested (blue)',
  OLD_REQUESTED: 'New and requested (blue)',
  KEEP: 'Keep (green)',
  LOG: 'Email log',
  ADMINS: 'Admins',
  STATUS: ['Keep (green)', 'Requested (blue)', 'No status (white)', 'Should be cancelled (pink)', 'Already cancelled (grey)']
};

// Sign-in is the person's own BISS Google account (no password).
//   super admins = c.leslie@bisstockholm.se and a.berglund-ahlen@bisstockholm.se: approve and declines, sends reminders, and gives or removes admin rights for others
//   admin       = anyone the super admin adds on the "Admins" tab (or in the web app's Admins tab): approves, declines, sends reminders
const SUPER_ADMINS = [   // super admins: can give and remove admin rights. Add another line here to add one.
  { name: 'Calandra Leslie', email: 'c.leslie@bisstockholm.se' },
  { name: 'A. Berglund-Ahlen', email: 'a.berglund-ahlen@bisstockholm.se' }
];
const SUPER_ADMIN = SUPER_ADMINS[0];   // the first one is the default contact in messages
function superFor_(e) { return SUPER_ADMINS.filter(s => s.email === e)[0] || null; }
const ADMIN_DOMAIN = 'bisstockholm.se';
const USERS = [   // the default approver shown on new requests
  { name: SUPER_ADMIN.name, role: 'admin', email: SUPER_ADMIN.email }
];

const MAIL = {
  FROM_NAME: 'Digital Learning Subscriptions',
  // Always receives the "approved", "now active" and expiry emails.
  ALWAYS_NOTIFY: { name: 'Calandra Leslie', email: 'calandra.leslie@gmail.com' },
  // Also receives every expiry reminder (60, 30 and 15 days before), together with the person who made the request.
  ADMIN_REMINDER: { name: 'Calandra Leslie', email: 'c.leslie@bisstockholm.se' },
  ALSO_EMAIL_REQUESTER: false,      // BETA: requesters are not emailed. Set to true to also email the person who made the request
  EMAIL_ADMIN_ON_SUBMIT: true,      // tell the admin when a new request comes in
  REMIND_DAYS: [60, 30, 15]   // days before the end date
};

const REQ_HEADERS = ['ID', 'Submitted at', 'Requester name', 'Requester email', 'Department', 'Subscription',
  'Used for', 'Website', 'Price', 'Currency', 'Length', 'Start date', 'Approver', 'Status',
  'Decided by', 'Decided at', 'Decision note', 'Forwarded by', 'Activated on', 'Renewal date', 'Decision'];
const COL = {}; REQ_HEADERS.forEach((h, i) => COL[h] = i);
const DATE_ONLY = { 'Activated on': 1, 'Renewal date': 1 };

/* ================= logins ================= */

function myEmail_() {
  let e = '';
  try { e = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase(); } catch (x) {}
  return e;
}

function adminsSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(TAB.ADMINS);
  if (!sh) {
    sh = ss.insertSheet(TAB.ADMINS);
    sh.getRange(1, 1, 1, 6).setValues([['Email', 'Name', 'Added by', 'Added at', 'Status', 'Activated at']]).setFontWeight('bold').setBackground('#4a0f1f').setFontColor('#ffffff');
    sh.setFrozenRows(1); sh.setColumnWidths(1, 6, 200);
  } else if (sh.getRange(1, 5).getValue() !== 'Status') {
    sh.getRange(1, 5, 1, 2).setValues([['Status', 'Activated at']]).setFontWeight('bold').setBackground('#4a0f1f').setFontColor('#ffffff');
  }
  return sh;
}

function readAdmins_() {
  const sh = adminsSheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const f = d => d instanceof Date ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : String(d || '');
  return sh.getRange(2, 1, n, 6).getValues().filter(r => String(r[0]).trim()).map(r => ({
    email: String(r[0]).trim().toLowerCase(), name: String(r[1] || '').trim(), addedBy: String(r[2] || ''),
    addedAt: f(r[3]), status: String(r[4] || 'Active') || 'Active', activatedAt: f(r[5]) }));
}

// The address people open. Paste your web app link here (Deploy > Manage deployments > Web app URL, ending in /exec).
// If this stays empty the script guesses it, and the guess is a /dev link that only YOU can open when you are testing.
const WEB_APP_URL = 'https://script.google.com/a/macros/bisstockholm.se/s/AKfycbxuPkolrrcwvA_ng7T42DwnlCjMnJY6TOQ7eBS2gJ56QtHMbHciWCfK_ee9yqvcLsMRqg/exec';
function appUrl_() { if (WEB_APP_URL) return WEB_APP_URL; try { return ScriptApp.getService().getUrl(); } catch (e) { return ''; } }
function appUrlProblem_() {
  const u = appUrl_();
  if (!u) return 'The web app link could not be found. Paste it into WEB_APP_URL at the top of Code.gs.';
  if (/\/dev(\?|$)/.test(u)) return 'The invitation link points to the test version (/dev), which only you can open. Paste your web app link, the one ending in /exec, into WEB_APP_URL at the top of Code.gs, then press Resend.';
  return '';
}

// The email the new admin gets, with the link that activates the rights.
function mailAdminInvite_(a, by) {
  const link = appUrl_() + (appUrl_().indexOf('?') >= 0 ? '&' : '?') + 'activate=1';
  const text = 'Dear ' + (a.name || a.email) + ',\n\n' + by.name + ' has given you administrator rights in the Digital learning subscriptions app at BISStockholm.\n\n' +
    'As an admin you can approve or decline subscription requests and send reminders.\n\n' +
    'To activate your admin rights, open this link while signed in to your BISS Google account (' + a.email + '):\n' + link + SIGN;
  const html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1b1f27">' +
    '<p>Dear ' + esc_(a.name || a.email) + ',</p>' +
    '<p>' + esc_(by.name) + ' has given you <b>administrator rights</b> in the Digital learning subscriptions app at BISStockholm.</p>' +
    '<p>As an admin you can approve or decline subscription requests and send reminders.</p>' +
    '<p>To activate your admin rights, open the link below while signed in to your BISS Google account (' + esc_(a.email) + '):</p>' +
    '<p><a href="' + esc_(link) + '" style="display:inline-block;background:#4a0f1f;color:#ffffff;padding:12px 20px;border-radius:6px;text-decoration:none;font-weight:bold">Activate my admin rights</a></p>' +
    '<p style="font-size:12px;color:#555">Or copy this address into your browser: ' + esc_(link) + '</p>' +
    '<p>Kind regards,<br>Digital Learning Subscriptions<br>BISStockholm</p></div>';
  return send_(a.email, 'You have been given admin rights: Digital learning subscriptions', text, 'Admin invite', 'ADMIN:' + a.email + ':' + Date.now(), html);
}

// Called when the invited person opens the activation link (doGet). Returns a message for the page, or ''.
function activateSelf_() {
  const e = myEmail_(); if (!e) return '';
  const sh = adminsSheet_(), n = sh.getLastRow() - 1; if (n < 1) return '';
  const vals = sh.getRange(2, 1, n, 5).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim().toLowerCase() !== e) continue;
    if (String(vals[i][4] || 'Active') === 'Pending') {
      sh.getRange(i + 2, 5, 1, 2).setValues([['Active', new Date()]]);
      return 'Your admin rights are now active. Press "Admin sign in" to continue.';
    }
    return 'Your admin rights are already active. Press "Admin sign in" to continue.';
  }
  return 'No admin invitation was found for ' + e + '. Ask ' + SUPER_ADMIN.name + ' (' + SUPER_ADMIN.email + ').';
}
// The page asks this on load: true while the beta guard is on, so it can show "Beta: emails go to admins only".
function betaNotice() { return !!TEST_MODE; }
function activationNotice() {
  const c = CacheService.getUserCache(), k = 'actmsg', m = c.get(k) || '';
  if (m) c.remove(k);
  return m;
}

// Who is using the app right now? Reads the BISS Google account that opened the page.
function auth_() {
  const e = myEmail_();
  if (!e) throw new Error('Could not read your BISS Google account. Open the app while signed in to your @' + ADMIN_DOMAIN + ' account.');
  const sup = superFor_(e);
  if (sup) return { name: sup.name, email: e, role: 'admin', isSuper: true };
  const a = readAdmins_().find(x => x.email === e);
  if (a && a.status === 'Pending') throw new Error('Your admin rights are waiting to be activated. Open the activation link in the email ' + SUPER_ADMIN.name + ' sent you.');
  if (!a) throw new Error('The account ' + e + ' is not an administrator. Ask ' + SUPER_ADMIN.name + ' (' + SUPER_ADMIN.email + ') for access.');
  return { name: a.name || e, email: e, role: 'admin', isSuper: false };
}

function login() {
  try {
    const u = auth_();
    return { ok: true, name: u.name, email: u.email, role: u.role, isSuper: u.isSuper, version: APP_VERSION };
  } catch (e) { return { ok: false, error: e.message }; }
}

// Super admin only: give or take away admin rights.
function listAdmins() {
  const s = auth_(); if (!s.isSuper) throw new Error('Only a super admin can manage administrators.');
  return readAdmins_();
}
// Everyone in the BISStockholm Google directory, for the "add admin" picker. Needs the People API service (see the setup note).
function domainUsers_() {
  const cache = CacheService.getScriptCache();
  let people = null;
  try { const c = cache.get('domainUsers'); if (c) people = JSON.parse(c); } catch (e) {}
  if (!people) {
    if (typeof People === 'undefined') throw new Error('The People API service is not switched on. In Apps Script press + next to Services, add "People API", then deploy a New version.');
    people = []; let token = '';
    do {
      const res = People.People.listDirectoryPeople({ readMask: 'names,emailAddresses', pageSize: 1000, pageToken: token || undefined,
        sources: ['DIRECTORY_SOURCE_TYPE_DOMAIN_PROFILE'] });
      (res.people || []).forEach(p => {
        const em = ((p.emailAddresses || []).find(x => x.metadata && x.metadata.primary) || (p.emailAddresses || [])[0] || {}).value;
        const nm = ((p.names || [])[0] || {}).displayName || '';
        if (em && em.toLowerCase().split('@')[1] === ADMIN_DOMAIN) people.push({ email: em.toLowerCase(), name: nm });
      });
      token = res.nextPageToken || '';
    } while (token);
    people.sort((a, b) => (a.name || a.email).localeCompare(b.name || b.email));
    try { const j = JSON.stringify(people); if (j.length < 95000) cache.put('domainUsers', j, 3600); } catch (e) {}
  }
  return people;
}

// For the "add admin" picker (super admin only): everyone except people who are already admins.
function listDomainUsers() {
  const s = auth_(); if (!s.isSuper) throw new Error('Only a super admin can manage administrators.');
  const people = domainUsers_();
  const taken = {}; SUPER_ADMINS.forEach(s => taken[s.email] = 1); readAdmins_().forEach(a => taken[a.email] = 1);
  return people.filter(p => !taken[p.email]);
}

// For the "Send a reminder" address box (any admin): all BISS accounts.
function listAddressBook() {
  auth_();
  return domainUsers_();
}

function addAdmin(email, displayName) {
  const s = auth_(); if (!s.isSuper) throw new Error('Only a super admin can give admin rights.');
  email = String(email || '').trim().toLowerCase();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Enter a valid email address.');
  if (email.split('@')[1] !== ADMIN_DOMAIN) throw new Error('Admins must have a @' + ADMIN_DOMAIN + ' account.');
  if (superFor_(email)) throw new Error('That is a super admin already.');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (readAdmins_().some(a => a.email === email)) throw new Error(email + ' is already an admin.');
    adminsSheet_().appendRow([email, clean_(displayName), s.email, new Date(), 'Pending', '']);
  } finally { lock.releaseLock(); }
  const sent = mailAdminInvite_({ email: email, name: clean_(displayName) }, s);
  const list = readAdmins_();
  return { admins: list, warning: appUrlProblem_() || (sent ? '' : 'The admin was added, but the invitation email could not be sent. Press Resend.') };
}
function resendInvite(email) {
  const s = auth_(); if (!s.isSuper) throw new Error('Only a super admin can invite admins.');
  email = String(email || '').trim().toLowerCase();
  const a = readAdmins_().find(x => x.email === email);
  if (!a) throw new Error('That person is not on the Admins list.');
  const ok = mailAdminInvite_(a, s);
  return { warning: appUrlProblem_() || (ok ? '' : 'The email could not be sent.') };
}
function removeAdmin(email) {
  const s = auth_(); if (!s.isSuper) throw new Error('Only a super admin can remove admin rights.');
  email = String(email || '').trim().toLowerCase();
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = adminsSheet_(), n = sh.getLastRow() - 1;
    if (n >= 1) {
      const vals = sh.getRange(2, 1, n, 1).getValues();
      for (let i = vals.length - 1; i >= 0; i--) if (String(vals[i][0]).trim().toLowerCase() === email) sh.deleteRow(i + 2);
    }
  } finally { lock.releaseLock(); }
  return readAdmins_();
}

/* ================= sheets ================= */

function reqSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(TAB.REQ);
  if (!sh) { sh = ss.insertSheet(TAB.REQ); sh.setFrozenRows(1); }
  sh.getRange(1, 1, 1, REQ_HEADERS.length).setValues([REQ_HEADERS])   // also upgrades the older layout
    .setFontWeight('bold').setBackground('#1F3864').setFontColor('#FFFFFF');
  sh.getRange(2, COL.Decision + 1, 999, 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['Approve', 'Decline'], true).setAllowInvalid(false)
    .setHelpText('Choose Approve or Decline').build());
  return sh;
}

function requestedSheet_() {
  const ss = SpreadsheetApp.getActive();
  let n = ss.getSheetByName(TAB.REQUESTED);
  if (!n) {
    n = ss.getSheetByName(TAB.OLD_REQUESTED);
    if (n) n.setName(TAB.REQUESTED);
  }
  if (!n) {
    n = ss.insertSheet(TAB.REQUESTED);
    n.getRange(3, 1, 1, 15).setValues([['Subscription', 'Group (original tab)', 'Website', 'Published price (lookup)',
      'Price notes and source', 'Price amount', 'Currency', 'Approx. SEK', 'Teacher / manager',
      'Department', 'Status', 'Renewal date', 'Renewed / paid', 'Paid by', 'Used for']])
      .setFontWeight('bold').setBackground('#1F3864').setFontColor('#FFFFFF');
    n.setFrozenRows(3);
  }
  const h = n.getRange(3, 16);
  if (h.getValue() !== 'Request ID') h.setValue('Request ID').setFontWeight('bold').setBackground('#1F3864').setFontColor('#FFFFFF');
  return n;
}

function logSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(TAB.LOG);
  if (!sh) {
    sh = ss.insertSheet(TAB.LOG);
    sh.getRange(1, 1, 1, 6).setValues([['Sent at', 'To', 'Subject', 'Type', 'Key', 'Result']])
      .setFontWeight('bold').setBackground('#1F3864').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
  }
  return sh;
}

// Run once from the editor: creates the tabs, asks for email permission, installs the daily reminder trigger.
// Run this once from the editor: it makes Google ask for the permission to read the BISS address list.
function authorizeDirectory() {
  const r = People.People.listDirectoryPeople({ readMask: 'names,emailAddresses', pageSize: 5,
    sources: ['DIRECTORY_SOURCE_TYPE_DOMAIN_PROFILE'] });
  Logger.log('Directory works: ' + ((r.people || []).length) + ' accounts found in the first page.');
  try { SpreadsheetApp.getActive().toast('Directory permission works.', 'Subscriptions', 5); } catch (e) {}
}

function setup() {
  reqSheet_(); logSheet_(); adminsSheet_();
  try { authorizeDirectory(); } catch (e) { Logger.log('Directory list not ready: ' + e.message); }
  MailApp.getRemainingDailyQuota();
  installTriggers();
}

function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => {
    const h = t.getHandlerFunction();
    if (h === 'sendExpiryReminders' || h === 'onRequestsEdit') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendExpiryReminders').timeBased().everyDays(1).atHour(8).inTimezone(TZ).create();
  ScriptApp.newTrigger('onRequestsEdit').forSpreadsheet(SpreadsheetApp.getActive()).onEdit().create();
}

// Browser-tab icon (the school crest). If your browser tab still shows the default icon, replace this with
// the https link of favicon-256.png after uploading it somewhere public (see the instructions that came with this file).
// The tab icon. Apps Script needs a public https link to a picture (embedded data: images are ignored).
// This one is the books emoji (digital learning) from the free Twemoji set. To change it, swap the code at the end:
//   1f4da books | 1f4bb laptop | 1f393 graduation cap | 1f504 renewal arrows | 1f4c5 calendar
const FAVICON_URL = 'https://cdn.jsdelivr.net/gh/twitter/twemoji@14.0.2/assets/72x72/1f4da.png';

function doGet(e) {
  if (e && e.parameter && e.parameter.activate) { try { const m = activateSelf_(); if (m) CacheService.getUserCache().put('actmsg', m, 600); } catch (x) {} }
  const out = HtmlService.createHtmlOutputFromFile('Index').setTitle('Digital learning subscriptions');
  try { out.setFaviconUrl(FAVICON_URL); } catch (e) {}
  return out;
}

/* ================= helpers ================= */

// Text for the Keep column "Price notes and source".
function priceNote_(r) {
  // short on purpose, so it fits the cell without scrolling
  return r[COL.Price] + ' ' + r[COL.Currency] + (r[COL.Length] ? ' / ' + r[COL.Length] : '') + '. Source: request form';
}
function fmtDate_(d) { return Utilities.formatDate(d, TZ, 'd MMMM yyyy'); }
function parseDate_(s) {
  const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12) : null;
}
function dayNum_(d) {
  const p = Utilities.formatDate(d, TZ, 'yyyy-MM-dd').split('-').map(Number);
  return Date.UTC(p[0], p[1] - 1, p[2]) / 86400000;
}
function addLength_(start, length) {
  const m = String(length || '').match(/(\d+)\s*(year|yr|month|mo|week|day)/i);
  const n = m ? Number(m[1]) : 1, unit = m ? m[2].toLowerCase() : 'year';
  const d = new Date(start.getTime());
  if (unit.indexOf('y') === 0) d.setFullYear(d.getFullYear() + n);
  else if (unit.indexOf('m') === 0) d.setMonth(d.getMonth() + n);
  else if (unit.indexOf('w') === 0) d.setDate(d.getDate() + 7 * n);
  else d.setDate(d.getDate() + n);
  return d;
}
function esc_(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
function clean_(s) { return String(s || '').trim().slice(0, 500).replace(/^([=+\-@])/, "'$1"); }  // no formula injection
// Fixed rates (SEK per 1 unit, 19 Nov 2026). There is no live exchange-rate table on the sheet any more.
const FIXED_RATES = { SEK: 1, USD: 10.1551, GBP: 13.3543, EUR: 11.1542, AUD: 6.8036 };
function sekValue_(amount, currency) {
  const a = Number(String(amount).replace(/[\s,]/g, '')), rate = FIXED_RATES[String(currency || '').trim().toUpperCase()];
  return (isFinite(a) && String(amount) !== '' && rate) ? Math.round(a * rate) : '';
}

/* ================= email ================= */

let SENDER_ = null;   // set by sendReminder: the admin the reminder is sent on behalf of
function send_(to, subject, text, type, key, htmlOverride) {
  let result = 'sent';
  try {
    const html = htmlOverride || ('<div style="font-family:Arial,sans-serif;font-size:14px;color:#1b1f27">' +
      esc_(text).split('\n\n').map(p => '<p>' + p.replace(/\n/g, '<br>') + '</p>').join('') + '</div>');
    if (TEST_MODE && !testAllowedList_(to)) {
      result = 'blocked (test mode)';   // not 'sent', so the reminder is not marked as done and goes out once the beta is over
    } else {
      const opt = { to: to, subject: subject, body: text, htmlBody: html, name: SENDER_ ? SENDER_.name + ' (' + MAIL.FROM_NAME + ')' : MAIL.FROM_NAME };
      if (SENDER_) opt.replyTo = SENDER_.email;
      MailApp.sendEmail(opt);
    }
  } catch (e) { result = 'FAILED: ' + e.message; }
  try { logSheet_().appendRow([new Date(), to, subject, type, key || '', result]); } catch (e) {}
  return result === 'sent' || result === 'blocked (test mode)';   // a blocked mail is not an error
}

function recipients_(r) {
  const list = [{ name: MAIL.ALWAYS_NOTIFY.name, email: MAIL.ALWAYS_NOTIFY.email }];
  const em = String(r.email || '').trim();
  if (MAIL.ALSO_EMAIL_REQUESTER && em && em.toLowerCase() !== MAIL.ALWAYS_NOTIFY.email.toLowerCase())
    list.push({ name: r.name || em, email: em });
  return list;
}

const SIGN = '\n\nKind regards,\nDigital Learning Subscriptions\nBISStockholm';

function mailApproverConfirm_(approver, r) {
  return send_(approver.email, 'Subscription approved: ' + r.subscription,
    'Dear ' + approver.name + ',\n\nThank you for approving the subscription "' + r.subscription + '", requested by ' +
    r.name + ' (' + r.department + ').\n\nIt has been added to the Keep list and is now active. The requester has been informed.' + SIGN, 'Approval confirmation', r.id);
}

function mailApproved_(r) {
  return recipients_(r).map(p => send_(p.email, 'Subscription approved: ' + r.subscription,
    'Dear ' + p.name + ',\n\nI am pleased to let you know that the subscription "' + r.subscription + '" has been approved.' +
    '\n\nYou will be contacted as soon as the subscription is active.' + SIGN, 'Approved', r.id)).every(Boolean);
}

function mailActive_(r, start, end, justApproved) {
  return recipients_(r).map(p => send_(p.email, 'Subscription now active: ' + r.subscription,
    'Dear ' + p.name + ',\n\n' + (justApproved
      ? 'Your subscription "' + r.subscription + '" has been approved and is now active.'
      : 'This is to confirm that the subscription "' + r.subscription + '" is now active.') +
    ' It is active from ' + fmtDate_(start) + ' until ' + fmtDate_(end) + '.' +
    '\n\nYou will receive a reminder 60, 30 and 15 days before it expires.' + SIGN, 'Now active', r.id)).every(Boolean);
}

function mailNewRequest_(admin, r) {
  return send_(admin.email, 'New subscription request: ' + r.subscription,
    'Dear ' + admin.name + ',\n\nA new subscription request has been submitted for "' + r.subscription + '" by ' + r.name + ' (' + r.department +
    ').\n\nPlease sign in to the subscriptions app, or use the Decision column on the Requests tab, to approve or decline it.' + SIGN,
    'New request', r.id);
}

// Reminder recipients: the person who made the request, the admin (c.leslie@bisstockholm.se) and calandra.leslie@gmail.com.
// Automatic reminders go to the admins' BISS accounts only (the super admin and everyone added on the Admins tab).
// The admin then sends the reminder on to the subscriber from the app ("Send a reminder").
function reminderRecipients_(r) {
  if (TEST_MODE) return TEST_ALLOWED.map(e => ({ name: TEST_NAMES[e] || e, email: e }));   // BETA: only these two people, nobody else is listed or emailed
  const list = SUPER_ADMINS.map(s => ({ name: s.name, email: s.email }));
  try { readAdmins_().forEach(a => { if (a.status !== 'Pending' && !list.some(p => p.email === a.email)) list.push({ name: a.name || a.email, email: a.email }); }); } catch (e) {}
  return list;   // the super admin plus every admin who has activated their rights
}

// ---- TEST PERIOD: who gets the expiry emails ----
// Each subscriber gets their reminder on their own BISS address (see requestersFor_), and a copy goes to calandra.leslie@gmail.com
// (EXPIRY_GMAIL_COPY). The admins of the site get NOTHING while EXPIRY_COPY_TO is an empty list [].
// To send the daily summary to certain admins again, list them here, for example { name: 'Sarah Ann Winters', email: 's.winters@bisstockholm.se' }.
// Set EXPIRY_COPY_TO to null to send it to every admin.
const EXPIRY_COPY_TO = [   // BETA: the daily summary goes to these two people only
  { name: 'Calandra Leslie', email: 'c.leslie@bisstockholm.se' },
  { name: 'Sarah Ann Winters', email: 's.winters@bisstockholm.se' }
];
const EXPIRY_GMAIL_COPY = false;  // BETA: no copy to the gmail address (set to true to send it again)   // the copy of each subscriber's reminder that goes to MAIL.ALWAYS_NOTIFY (calandra.leslie@gmail.com)
// Subscriptions that end within this many days are emailed to their requester again, at most once every REPEAT_EVERY_DAYS days.
const REPEAT_WITHIN_DAYS = 30, REPEAT_EVERY_DAYS = 7;
function expiryRecipients_() { return EXPIRY_COPY_TO ? EXPIRY_COPY_TO.map(x => ({ name: x.name, email: x.email })) : reminderRecipients_({}); }

// ---- Requesters: the person who asked for a subscription is emailed too (switch off with false) ----
const NOTIFY_REQUESTERS = false;   // BETA: subscribers/requesters are not emailed (set to true when the beta is over)
const NOT_A_NAME = /^(not named|n\/a|none|unknown|tbc|tba|all|staff|teachers?|team|school|department|office|admin|it|-+|\?+)$/i;
function plain_(s) { return String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/ß/g, 'ss').replace(/æ/gi, 'ae').replace(/ø/gi, 'o').toLowerCase().trim(); }
// "Calandra Leslie" -> c.leslie@bisstockholm.se (first initial, a dot, last name). "Anna Berglund-Ahlén" -> a.berglund-ahlen@...
function nameToBiss_(name) {
  const parts = plain_(name).replace(/[^a-z\s-]/g, ' ').split(/\s+/).map(x => x.replace(/^-+|-+$/g, '')).filter(Boolean);
  if (parts.length < 2 || parts.length > 4 || parts.some(x => x.length < 2 || NOT_A_NAME.test(x))) return '';
  return parts[0][0] + '.' + parts[parts.length - 1] + '@' + ADMIN_DOMAIN;
}
// Works out who to email for a subscription. Uses the address on the request when there is one; otherwise it reads the
// names in the "Teacher / manager" column and finds their BISS address (checked against the BISS directory when it can be read,
// otherwise worked out from the name). Several names can be separated by comma, "and", "/" or "&".
function requestersFor_(r) {
  if (!NOTIFY_REQUESTERS) return [];
  const out = [], add = (name, email, how) => { email = String(email || '').trim().toLowerCase(); if (email && !out.some(o => o.email === email)) out.push({ name: name, email: email, how: how }); };
  if (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(r.email || '').trim())) { add(r.name, r.email, 'on the request'); return out; }
  let dir = null; try { dir = domainUsers_(); } catch (e) {}
  if (dir && !dir.length) dir = null;
  String(r.name || '').split(/\s*(?:,|;|&|\/|\+|\band\b|\boch\b)\s*/i).forEach(n => {
    n = n.trim(); if (!n) return;
    if (/^[^@\s]+@bisstockholm\.se$/i.test(n)) return add(n, n, 'in the sheet');
    if (NOT_A_NAME.test(n)) return;
    if (dir) {
      const key = plain_(n), hit = dir.find(p => plain_(p.name) === key);
      if (hit) return add(n, hit.email, 'BISS directory');
      const g = nameToBiss_(n), hit2 = g && dir.find(p => p.email.toLowerCase() === g);
      if (hit2) return add(n, hit2.email, 'BISS directory');
      return;   // the directory is known and this person is not in it: do not guess
    }
    const g = nameToBiss_(n); if (g) add(n, g, 'guessed from the name');
  });
  return out;
}
function reqNote_(x) {
  if (!NOTIFY_REQUESTERS) return '';
  const q = x.r.requesters || [];
  return q.length ? q.map(p => p.email + (p.how === 'guessed from the name' ? ' (guessed from the name)' : '')).join(', ') : 'nobody (no BISS address found for "' + (x.r.name || '') + '")';
}

// One email per admin each morning, listing every subscription that has reached 60, 30, 15 or 0 days.
// The subscriber version of each reminder still goes to calandra.leslie@gmail.com so you can see what the user would get.
function sendDigest_(due, done) {
  done = done || {};
  if (!due.length) return;
  due.sort((a, b) => a.days - b.days || String(a.r.subscription).localeCompare(String(b.r.subscription)));
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const when = d => d === 0 ? 'ENDS TODAY' : d === 1 ? '1 day left' : d + ' days left';
  const n = due.length;
  const head = n === 1 ? 'YOUR SUBSCRIPTION ENDS ' + (due[0].days === 0 ? 'TODAY' : 'IN ' + due[0].days + ' DAYS') : n + ' SUBSCRIPTIONS ARE ENDING SOON';
  const todo = (NOTIFY_REQUESTERS ? 'The requester has also been emailed this reminder automatically (see "Reminder sent to"). ' : '') + 'To send another reminder, or to reach anyone who was not emailed, open the Digital learning subscriptions app > Send a reminder and pick the subscription.';
  const line = x => x.r.subscription + ' | ' + (x.r.name || 'not named') + (x.r.department ? ' (' + x.r.department + ')' : '') +
    ' | ends ' + fmtDate_(x.end) + ' | ' + when(x.days) + (NOTIFY_REQUESTERS ? ' | reminder sent to: ' + reqNote_(x) : (x.r.email ? ' | ' + x.r.email : ''));
  const subject = (n === 1 ? head + ': ' + due[0].r.subscription : head + ' (' + today + ')');
  const digestTo = expiryRecipients_();
  let any = digestTo.length === 0;   // no summary recipients: still remember that this step was handled
  digestTo.forEach(p => {
    const text = 'Dear ' + p.name + ',\n\n' + head + '\n\n' + due.map(line).join('\n') + '\n\n' + todo + SIGN;
    const rows = due.map(x => '<tr><td style="padding:6px 10px;border-bottom:1px solid #e6e1d8"><b>' + esc_(x.r.subscription) + '</b></td>' +
      '<td style="padding:6px 10px;border-bottom:1px solid #e6e1d8">' + esc_(x.r.name || 'not named') + (x.r.department ? '<br><span style="color:#666">' + esc_(x.r.department) + '</span>' : '') + '</td>' +
      '<td style="padding:6px 10px;border-bottom:1px solid #e6e1d8;white-space:nowrap">' + esc_(fmtDate_(x.end)) + '</td>' +
      '<td style="padding:6px 10px;border-bottom:1px solid #e6e1d8;white-space:nowrap;color:#d00000;font-weight:bold">' + esc_(when(x.days)) + '</td>' +
      '<td style="padding:6px 10px;border-bottom:1px solid #e6e1d8">' + esc_(NOTIFY_REQUESTERS ? reqNote_(x) : (x.r.email || '')) + '</td></tr>').join('');
    const html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1b1f27"><p>Dear ' + esc_(p.name) + ',</p>' +
      '<p style="color:#d00000;font-size:18px;font-weight:bold;margin:14px 0">' + esc_(head) + '</p>' +
      '<table style="border-collapse:collapse;font-size:13px"><thead><tr style="background:#4a0f1f;color:#fff">' +
      '<th align="left" style="padding:6px 10px">Subscription</th><th align="left" style="padding:6px 10px">User</th><th align="left" style="padding:6px 10px">Ends on</th><th align="left" style="padding:6px 10px">Time left</th><th align="left" style="padding:6px 10px">Reminder sent to</th></tr></thead><tbody>' + rows + '</tbody></table>' +
      '<p style="color:#d00000;font-weight:bold;margin-top:16px">' + esc_(todo) + '</p>' +
      '<p>Kind regards,<br>Digital Learning Subscriptions<br>BISStockholm</p></div>';
    if (send_(p.email, subject, text, 'Expiry digest', 'DIGEST:' + today, html)) any = true;
  });
  if (any) {   // remember each subscription so it is not reported again at the same step
    const log = logSheet_();
    due.forEach(x => log.appendRow([new Date(), 'digest', 'Included in the daily digest: ' + x.r.subscription, x.type, x.key, 'sent']));
  }
  if (EXPIRY_GMAIL_COPY) due.forEach(x => reminderMail_({ name: MAIL.ALWAYS_NOTIFY.name, email: MAIL.ALWAYS_NOTIFY.email }, x.r, x.days, x.end, x.type + ' (user copy)', x.key + ':user', false));
  // The subscriber version of the reminder goes to the person who requested the subscription.
  if (NOTIFY_REQUESTERS) due.forEach(x => (x.r.requesters || []).forEach(q => {
    const k = x.key + ':req:' + q.email; if (done[k]) return;
    reminderMail_({ name: q.name || q.email, email: q.email }, x.r, x.days, x.end, x.type + ' (requester)', k, false);
  }));
}

// Sends the reminder to the admins' BISS accounts (admin version), plus the subscriber version to calandra.leslie@gmail.com,
// so you can see exactly what the user would get. The admin forwards it to the real subscriber from the app.
function sendReminderSet_(r, days, end, type, key) {
  reminderRecipients_(r).forEach(p => reminderMail_(p, r, days, end, type, key, true));
  reminderMail_({ name: MAIL.ALWAYS_NOTIFY.name, email: MAIL.ALWAYS_NOTIFY.email }, r, days, end, type + ' (user copy)', key + ':user', false);
}

function reminderMail_(p, r, days, end, type, key, adminView) {
  const ended = days < 0, n = Math.abs(days);
  const when = days === 0 ? 'TODAY' : n + ' DAY' + (n === 1 ? '' : 'S');
  const bold = ended ? 'YOUR SUBSCRIPTION ENDED ' + when + ' AGO' : days === 0 ? 'YOUR SUBSCRIPTION ENDS TODAY' : 'YOUR SUBSCRIPTION ENDS IN ' + when;
  const whenTxt = ended ? when.toLowerCase() + ' ago' : days === 0 ? 'today' : when.toLowerCase() + ' from today';
  const contact = 'For this subscription please contact ' + (SENDER_ ? SENDER_.email : MAIL.ADMIN_REMINDER.email) +
    ' with your information about payment (invoice, etc.).';
  const details = 'Subscription: ' + r.subscription + '\nUser: ' + r.name + (r.department ? ' (' + r.department + ')' : '') +
    '\n' + (ended ? 'Ended on: ' : 'Ends on: ') + fmtDate_(end) + ' (' + whenTxt + ')';
  const sub = r.email ? String(r.email) : 'no email on file';
  const todo = 'Subscriber: ' + (r.name || '') + ' <' + sub + '>. To warn them, open the Digital learning subscriptions app > Send a reminder and pick this subscription. It fills in the details and sends the reminder to ' + (r.email ? 'the subscriber' : 'the address you type') + '.';
  const text = adminView
    ? 'Dear ' + p.name + ',\n\n' + bold + '\n\n' + details + '\n\n' + todo + SIGN
    : 'Dear ' + p.name + ',\n\n' + bold + '\n\n' + details + '\n\n' + contact + SIGN;
  const html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1b1f27">' +
    '<p>Dear ' + esc_(p.name) + ',</p>' +
    '<p style="color:#d00000;font-size:18px;font-weight:bold;margin:14px 0">' + esc_(bold) + '</p>' +
    '<p><b>Subscription:</b> ' + esc_(r.subscription) + '<br><b>User:</b> ' + esc_(r.name) + (r.department ? ' (' + esc_(r.department) + ')' : '') +
    '<br><b>' + (ended ? 'Ended on:' : 'Ends on:') + '</b> ' + esc_(fmtDate_(end)) + ' (' + whenTxt + ')</p>' +
    (adminView ? '<p style="color:#d00000;font-weight:bold">' + esc_(todo) + '</p>' : '<p style="color:#d00000;font-weight:bold">' + esc_(contact) + '</p>') +
    '<p>Kind regards,<br>' + (SENDER_ ? esc_(SENDER_.name) + '<br>' : '') + 'Digital Learning Subscriptions<br>BISStockholm</p></div>';
  return send_(p.email, bold + ': ' + r.subscription, text, type || 'Expiry reminder', key, html);
}

// Daily trigger (installTriggers). Sends one reminder per threshold: 60, 30 and 15 days before expiry.
function dueList_() {
  const sh = reqSheet_();
  const rows = sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, REQ_HEADERS.length).getValues();
  const log = logSheet_(), done = {};
  if (log.getLastRow() > 1) log.getRange(2, 5, log.getLastRow() - 1, 2).getValues().forEach(x => { if (x[1] === 'sent') done[x[0]] = 1; });
  const today = dayNum_(new Date());
  const steps = MAIL.REMIND_DAYS.slice().sort((a, b) => a - b);
  const due = [];
  rows.forEach(row => {
    if (row[COL.Status] !== 'Active' || !(row[COL['Renewal date']] instanceof Date)) return;
    const end = row[COL['Renewal date']], days = dayNum_(end) - today;
    if (days < 0) return;
    const step = steps.find(t => days <= t);
    if (step === undefined) return;
    const key = row[COL.ID] + ':' + step;
    if (done[key]) return;
    const r = { id: row[COL.ID], name: row[COL['Requester name']], email: row[COL['Requester email']],
      subscription: row[COL.Subscription], department: row[COL.Department] };
    r.requesters = requestersFor_(r);
    due.push({ r: r, days: days, end: end, key: key, type: 'Expiry reminder' });
  });
  remindFromKeep_(done, today, steps, due);
  return { due: due, done: done };
}
function sendExpiryReminders() {
  const d = dueList_();
  sendDigest_(d.due, d.done);
  repeatRequesterReminders_();
}

// Every subscription that ends within REPEAT_WITHIN_DAYS days: the requester is emailed again, at most once every REPEAT_EVERY_DAYS days.
// (A reminder that went out today or this week for the same subscription counts, so nobody gets two emails close together.)
function upcomingList_(maxDays) {
  const today = dayNum_(new Date()), out = [], seen = {};
  const rq = reqSheet_();
  if (rq.getLastRow() >= 2) rq.getRange(2, 1, rq.getLastRow() - 1, REQ_HEADERS.length).getValues().forEach(row => {
    if (row[COL.Status] !== 'Active' || !(row[COL['Renewal date']] instanceof Date)) return;
    seen[String(row[COL.Subscription]).trim().toLowerCase()] = 1;
    const end = row[COL['Renewal date']], days = dayNum_(end) - today;
    if (days < 0 || days > maxDays) return;
    const r = { id: row[COL.ID], name: row[COL['Requester name']], email: row[COL['Requester email']], subscription: row[COL.Subscription], department: row[COL.Department] };
    r.requesters = requestersFor_(r); out.push({ r: r, days: days, end: end });
  });
  const keep = SpreadsheetApp.getActive().getSheetByName(TAB.KEEP);
  if (keep && keep.getLastRow() >= 4) keep.getRange(4, 1, keep.getLastRow() - 3, 15).getValues().forEach(row => {
    const name = String(row[0] || '').trim(); if (!name || seen[name.toLowerCase()]) return;
    const end = row[11] instanceof Date ? row[11] : parseDate_(row[11]); if (!end) return;
    const days = dayNum_(end) - today; if (days < 0 || days > maxDays) return;
    const r = { id: 'K:' + name, name: row[8] || 'not named', email: '', subscription: name, department: row[9] };
    r.requesters = requestersFor_(r); if (r.requesters.length) r.email = r.requesters[0].email;
    out.push({ r: r, days: days, end: end });
  });
  return out;
}
function repeatRequesterReminders_() {
  if (!NOTIFY_REQUESTERS) return 0;
  const log = logSheet_(), last = {};   // last time each address was sent a reminder about each subscription
  if (log.getLastRow() > 1) log.getRange(2, 1, log.getLastRow() - 1, 6).getValues().forEach(x => {
    if (x[5] !== 'sent' || !(x[0] instanceof Date)) return;
    const m = String(x[2]).match(/: (.*)$/); if (!m) return;
    const k = String(x[1]).toLowerCase() + '|' + m[1].trim().toLowerCase();
    if (!last[k] || x[0] > last[k]) last[k] = x[0];
  });
  const gap = (REPEAT_EVERY_DAYS - 0.5) * 86400000, today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  let n = 0;
  upcomingList_(REPEAT_WITHIN_DAYS).forEach(x => (x.r.requesters || []).forEach(q => {
    const k = q.email.toLowerCase() + '|' + String(x.r.subscription).trim().toLowerCase();
    if (last[k] && Date.now() - last[k].getTime() < gap) return;
    if (reminderMail_({ name: q.name || q.email, email: q.email }, x.r, x.days, x.end, 'Expiry reminder (repeat, ' + x.days + ' days left)', 'R30:' + x.r.id + ':' + q.email + ':' + today, false)) n++;
  }));
  return n;
}

// Shows who WOULD be emailed if the morning check ran right now. Sends nothing.
function previewRequesterNotices() {
  const d = dueList_();
  const lines = d.due.map(x => x.r.subscription + ' (' + (x.days === 0 ? 'ends today' : x.days + ' days left') + ') -> ' + reqNote_(x));
  const rep = upcomingList_(REPEAT_WITHIN_DAYS).map(x => x.r.subscription + ' (' + x.days + ' days left, repeat reminder if none was sent in the last ' + REPEAT_EVERY_DAYS + ' days) -> ' + reqNote_(x));
  SpreadsheetApp.getUi().alert('Requesters that would be emailed now', lines.concat(rep).length ? lines.concat(rep).join('\n') : 'Nothing is at 60, 30, 15 or 0 days, and nothing ends within ' + REPEAT_WITHIN_DAYS + ' days, so nobody would be emailed.', SpreadsheetApp.getUi().ButtonSet.OK);
}

// Subscriptions that are already on the Keep tab (not made through the app) with a renewal date written as yyyy-mm-dd.
// Only the admin addresses are told about these.
function remindFromKeep_(done, today, steps, due) {
  const fromApp = {};
  const rq = reqSheet_();
  if (rq.getLastRow() >= 2) rq.getRange(2, 1, rq.getLastRow() - 1, REQ_HEADERS.length).getValues().forEach(x => { if (x[COL.Status] === 'Active') fromApp[String(x[COL.Subscription]).trim().toLowerCase()] = 1; });
  const keep = SpreadsheetApp.getActive().getSheetByName(TAB.KEEP);
  if (!keep || keep.getLastRow() < 4) return;
  keep.getRange(4, 1, keep.getLastRow() - 3, 15).getValues().forEach(row => {
    const name = String(row[0] || '').trim();
    if (!name || fromApp[name.toLowerCase()]) return;      // app requests are handled above
    const end = row[11] instanceof Date ? row[11] : parseDate_(row[11]);
    if (!end) return;
    const days = dayNum_(end) - today;
    if (days < 0) return;
    const step = steps.find(t => days <= t);
    if (step === undefined) return;
    const key = 'K:' + name + ':' + Utilities.formatDate(end, TZ, 'yyyy-MM-dd') + ':' + step;
    if (done[key]) return;
    const r = { id: key, name: row[8] || 'not named', email: '', subscription: name, department: row[9] };
    r.requesters = requestersFor_(r); if (r.requesters.length) r.email = r.requesters[0].email;
    due.push({ r: r, days: days, end: end, key: key, type: 'Expiry reminder (Keep)' });
  });
}

// Shared by the preview and the send: checks the form and works out who sends it.
function reminderInput_(f, s) {
  const email = String(f.email || '').trim();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Enter a valid email address for the subscriber.');
  if (!String(f.subscription || '').trim()) throw new Error('Enter the name of the subscription.');
  const end = parseDate_(f.endDate);
  if (!end) throw new Error('Choose the date the subscription ends.');
  const days = dayNum_(end) - dayNum_(new Date());
  const r = { name: clean_(f.userName) || email, subscription: clean_(f.subscription), department: clean_(f.department) };
  const choices = reminderRecipients_({});
  const asEmail = String(f.sendAs || s.email).trim().toLowerCase();
  SENDER_ = choices.filter(p => p.email.toLowerCase() === asEmail)[0] || { name: s.name, email: s.email };
  return { email: email, end: end, days: days, r: r, choices: choices };
}

// The standard subscriber email as plain text, so the admin can read and edit it before it is sent.
function reminderDraft_(name, r, days, end) {
  const ended = days < 0, n = Math.abs(days);
  const when = days === 0 ? 'TODAY' : n + ' DAY' + (n === 1 ? '' : 'S');
  const bold = ended ? 'YOUR SUBSCRIPTION ENDED ' + when + ' AGO' : days === 0 ? 'YOUR SUBSCRIPTION ENDS TODAY' : 'YOUR SUBSCRIPTION ENDS IN ' + when;
  const whenTxt = ended ? when.toLowerCase() + ' ago' : days === 0 ? 'today' : when.toLowerCase() + ' from today';
  const contact = 'For this subscription please contact ' + (SENDER_ ? SENDER_.email : MAIL.ADMIN_REMINDER.email) + ' with your information about payment (invoice, etc.).';
  const details = 'Subscription: ' + r.subscription + '\nUser: ' + r.name + (r.department ? ' (' + r.department + ')' : '') +
    '\n' + (ended ? 'Ended on: ' : 'Ends on: ') + fmtDate_(end) + ' (' + whenTxt + ')';
  return { subject: bold + ': ' + r.subscription,
    body: 'Dear ' + name + ',\n\n' + bold + '\n\n' + details + '\n\n' + contact + '\n\nKind regards,\n' + (SENDER_ ? SENDER_.name + '\n' : '') + 'Digital Learning Subscriptions\nBISStockholm' };
}

// "Edit the email": returns the email the form would send, so the admin can change the wording first.
function previewReminder(f) {
  const s = auth_();
  if (s.role !== 'admin') throw new Error('Only the admin can send reminders.');
  const x = reminderInput_(f, s);
  const d = reminderDraft_(x.r.name, x.r, x.days, x.end);
  return { subject: d.subject, body: d.body, to: x.email };
}

// Admin types the subscriber's address and sends the reminder by hand.
// If the admin edited the email (f.customBody), exactly that text is sent instead of the standard one.
function sendReminder(f) {
  const s = auth_();
  if (s.role !== 'admin') throw new Error('Only the admin can send reminders.');
  const x = reminderInput_(f, s), email = x.email, end = x.end, days = x.days, r = x.r, choices = x.choices;
  const to = [{ name: r.name, email: email }];
  // The admin chooses who gets the copy (any active admin). Default: all admins.
  let want = Array.isArray(f.copyTo) ? f.copyTo.map(y => String(y).trim().toLowerCase()) : choices.map(p => p.email.toLowerCase());   // no choice made: every admin
  choices.forEach(p => { if (want.indexOf(p.email.toLowerCase()) >= 0 && p.email.toLowerCase() !== email.toLowerCase() && !to.some(t => t.email.toLowerCase() === p.email.toLowerCase())) to.push(p); });
  let ok;
  if (f.customBody !== undefined && f.customBody !== null && f.customBody !== '') {
    const subject = String(f.customSubject || '').replace(/[\r\n]+/g, ' ').trim(), body = String(f.customBody).replace(/\r\n?/g, '\n').trim();
    if (!subject || subject.length > 200) throw new Error('The subject must be between 1 and 200 characters.');
    if (!body || body.length > 6000) throw new Error('The email text must be between 1 and 6000 characters.');
    ok = to.map(p => send_(p.email, subject, body, 'Manual reminder (edited)', 'manual')).every(Boolean);
  } else {
    ok = to.map(p => reminderMail_(p, r, days, end, 'Manual reminder', 'manual')).every(Boolean);
  }
  return { ok: ok, days: days, copies: to.slice(1).map(p => p.email), warning: ok ? '' : 'An email could not be sent. See the Email log tab.' };
}

// Shows what the reminder looks like. Sends one sample (60 days) to c.leslie@bisstockholm.se and s.winters@bisstockholm.se (beta).
function sendTestReminder() {
  const end = new Date(Date.now() + 60 * 86400000);
  const to = TEST_MODE ? TEST_ALLOWED.map(e => ({ name: TEST_NAMES[e] || e, email: e })) : [{ name: 'Calandra Leslie', email: MAIL.ALWAYS_NOTIFY.email }];
  to.forEach(p => reminderMail_(p, { id: 'TEST', name: 'Sample User', subscription: 'Sample Program', department: 'Sample department' }, 60, end, 'Test reminder', 'TEST', false));
}

// Sends the "ends today" email as if a subscription reached its renewal date. Goes to the admin addresses only.
// Uses the first Active request on the Requests tab, or a sample if there is none.
function testDueDateEmail() {
  let r = { name: 'Sample User', subscription: 'Sample Program', department: 'Sample department' };
  const sh = reqSheet_();
  if (sh.getLastRow() >= 2) {
    const row = sh.getRange(2, 1, sh.getLastRow() - 1, REQ_HEADERS.length).getValues().filter(x => x[COL.Status] === 'Active')[0];
    if (row) r = { name: row[COL['Requester name']], subscription: row[COL.Subscription], department: row[COL.Department] };
  }
  const ok = expiryRecipients_().map(p => reminderMail_(p, r, 0, new Date(), 'Test due date', 'TEST-DUE', true)).every(Boolean);
  SpreadsheetApp.getActive().toast(ok ? 'Test due-date email sent for ' + r.subscription + '.' : 'Could not send. See the Email log tab.', 'Subscriptions', 8);
}

// The same check the trigger runs every morning at 08:00. Use it to see what would go out, right now.
function runMorningCheckNow() {
  const before = logSheet_().getLastRow();
  sendExpiryReminders();
  const n = logSheet_().getLastRow() - before;
  SpreadsheetApp.getActive().toast(n > 0 ? n + ' email(s) sent. See the Email log tab.' :
    'Nothing is due today (no subscription is at 60, 30, 15 or 0 days), or the reminders were already sent.', 'Subscriptions', 8);
}

// Wraps the text and fits every row to its text on the five subscription tabs, so nothing is cut off.
function makeEasyToRead() {
  const ss = SpreadsheetApp.getActive();
  const W = [230, 130, 230, 260, 340, 90, 80, 110, 170, 160, 90, 120, 120, 110, 380];
  TAB.STATUS.forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 4) return;
    W.forEach((w, i) => sh.setColumnWidth(i + 1, w));
    const n = sh.getLastRow() - 3;
    sh.getRange(4, 1, n, 15).setWrap(true).setVerticalAlignment('top');
    sh.autoResizeRows(4, n);
    const names = sh.getRange(4, 1, n, 1).getValues();
    names.forEach((x, i) => { if (!String(x[0]).trim()) sh.setRowHeight(4 + i, 10); });   // thin spacer rows
  });
  ss.toast('Done. All rows now fit their text.', 'Subscriptions', 6);
}

// Adds a "Subscriptions" menu to the sheet so you can check the setup without opening the script editor.
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Subscriptions')
    .addItem('Check setup', 'checkSetup')
    .addItem('Send sample reminder (to c.leslie and s.winters)', 'sendTestReminder')
    .addItem('Test the due-date email (admin)', 'testDueDateEmail')
    .addItem('Show who would be emailed now (sends nothing)', 'previewRequesterNotices')
    .addItem('Run the 08:00 reminder check now', 'runMorningCheckNow')
    .addItem('Make the sheets easy to read', 'makeEasyToRead')
    .addToUi();
}
function checkSetup() {
  const t = ScriptApp.getProjectTriggers().map(x => x.getHandlerFunction());
  SpreadsheetApp.getUi().alert('Version ' + APP_VERSION + '\nApproval dropdown trigger: ' + (t.indexOf('onRequestsEdit') >= 0 ? 'installed' : 'MISSING (run setup)') +
    '\nDaily reminder trigger: ' + (t.indexOf('sendExpiryReminders') >= 0 ? 'installed' : 'MISSING (run setup)') +
    '\nEmails left today: ' + MailApp.getRemainingDailyQuota());
}

/* ================= requests ================= */

function submitRequest(f) {
  ['name', 'email', 'department', 'subscription', 'usedFor', 'price', 'currency', 'length'].forEach(k => {
    if (!String(f[k] || '').trim()) throw new Error('Please fill in: ' + k);
  });
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(f.email)) throw new Error('Enter a valid email address.');
  const price = Number(String(f.price).replace(',', '.'));
  if (!isFinite(price) || price < 0) throw new Error('Price must be a number.');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = reqSheet_();
    const id = 'R' + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10);
    const row = REQ_HEADERS.map(() => '');
    const set = (h, v) => row[COL[h]] = v;
    set('ID', id); set('Submitted at', new Date()); set('Requester name', clean_(f.name)); set('Requester email', clean_(f.email));
    set('Department', clean_(f.department)); set('Subscription', clean_(f.subscription)); set('Used for', clean_(f.usedFor));
    set('Website', clean_(f.website)); set('Price', price); set('Currency', clean_(f.currency)); set('Length', clean_(f.length));
    set('Start date', clean_(f.startDate)); set('Status', 'New');
    // The requester can pick which admin receives the request (handy for testing). Empty = every admin.
    const all = reminderRecipients_({}), pick = String(f.sendTo || '').trim().toLowerCase();
    const chosen = pick ? all.filter(p => p.email.toLowerCase() === pick) : all;
    if (pick && !chosen.length) throw new Error('That admin was not found.');
    const admin = USERS.find(u => u.role === 'admin');
    set('Approver', pick ? chosen[0].name : admin.name);
    sh.appendRow(row);
    if (MAIL.EMAIL_ADMIN_ON_SUBMIT) chosen.forEach(p => mailNewRequest_(p, { id: id, name: clean_(f.name), department: clean_(f.department), subscription: clean_(f.subscription) }));
    return { id: id };
  } finally { lock.releaseLock(); }
}

// For the request form: the admins a request can be sent to.
function listRequestAdmins() { return reminderRecipients_({}); }

function readRequests_() {
  const sh = reqSheet_();
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, REQ_HEADERS.length).getValues().map((r, i) => {
    const o = {};
    REQ_HEADERS.forEach((h, c) => {
      const v = r[c];
      o[h] = v instanceof Date ? Utilities.formatDate(v, TZ, DATE_ONLY[h] ? 'yyyy-MM-dd' : 'yyyy-MM-dd HH:mm') : v;
    });
    if (o.Status === 'Pending') o.Status = 'New';   // older requests
    return o;
  }).filter(o => o.ID);
}

function getData() {
  const s = auth_();
  let reqs = readRequests_();
  const out = { user: { name: s.name, role: s.role, isSuper: s.isSuper, email: s.email }, requests: reqs.reverse(),
    adminEmail: s.email };
  if (s.isSuper) out.admins = readAdmins_();
  out.adminChoices = reminderRecipients_({});   // everyone an admin can send a copy to
  out.subscriptions = readSubscriptions_();
  const ss = SpreadsheetApp.getActive();
  out.sheetUrl = ss.getUrl();
  out.sheetTabs = [TAB.REQ, TAB.KEEP, TAB.REQUESTED, TAB.LOG].map(n => ss.getSheetByName(n))
    .filter(Boolean).map(sh => ({ name: sh.getName(), url: ss.getUrl() + '#gid=' + sh.getSheetId() }));
  return out;
}

function readSubscriptions_() {
  const ss = SpreadsheetApp.getActive(), out = [];
  TAB.STATUS.forEach(t => {
    const sh = ss.getSheetByName(t);
    if (!sh || sh.getLastRow() < 4) return;
    sh.getRange(4, 1, sh.getLastRow() - 3, 15).getValues().forEach((r, i) => {
      if (!r[0]) return;
      const rn = r[11];
      let renewal = '';
      if (rn instanceof Date) renewal = Utilities.formatDate(rn, TZ, 'yyyy-MM-dd');
      else if (/^\d{4}-\d{2}-\d{2}$/.test(String(rn || '').trim())) renewal = String(rn).trim();
      out.push({ sheet: t, row: 4 + i, tab: t.replace(/\s*\(.*\)/, ''), subscription: r[0], amount: r[5], currency: r[6],
        sek: r[7], manager: r[8], department: r[9], status: r[10], website: r[2], note: r[4], renewal: renewal, renewalText: rn instanceof Date ? '' : String(rn || '') });
    });
  });
  return out;
}

function findRequest_(sh, id) {
  const rows = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), REQ_HEADERS.length).getValues();
  const i = rows.findIndex(r => r[COL.ID] === id);
  if (i < 0) throw new Error('Request not found.');
  return { row: rows[i], line: i + 2 };
}

function asReq_(row) {
  return { id: row[COL.ID], name: row[COL['Requester name']], email: row[COL['Requester email']],
    department: row[COL.Department], subscription: row[COL.Subscription] };
}

// The standard "approved" email as plain text, so the admin can read and edit it before it is sent.
function approvalDraft_(q, start, end, approver) {
  return { subject: 'Subscription approved: ' + q.subscription,
    body: 'Dear ' + q.name + ',\n\nI am pleased to let you know that your request for the subscription "' + q.subscription + '" has been approved and is now active from ' + fmtDate_(start) + ' until ' + fmtDate_(end) + '.' +
      '\n\nYou will receive a reminder 60, 30 and 15 days before it expires.\n\nKind regards,\n' + approver.name + '\nDigital Learning Subscriptions\nBISStockholm' };
}

// "Approve": returns the email that would go to the requester, for the admin to edit in the overlay.
function previewApproval(id) {
  const s = auth_();
  if (s.role !== 'admin') throw new Error('Only the admin can approve requests.');
  const sh = reqSheet_(), f = findRequest_(sh, id), st = f.row[COL.Status];
  if (st !== 'New' && st !== 'Pending' && st !== 'Forwarded') throw new Error('This request has already been decided.');
  const q = asReq_(f.row), start = new Date(), end = addLength_(start, f.row[COL.Length]), d = approvalDraft_(q, start, end, s);
  return { subject: d.subject, body: d.body, to: q.email, copyTo: MAIL.ALWAYS_NOTIFY.email };
}

// The admin approves or denies a request (web app).
// mail (approve only): { subject, body } = send exactly this email to the requester, { skip: true } = send no email to the requester.
// A request that is already approved/active can also be declined: it is then removed from the Keep (green) sheet.
function decide(id, decision, note, mail) {
  const s = auth_();
  if (s.role !== 'admin') throw new Error('Only the admin can approve or deny requests.');
  if (decision !== 'Approved' && decision !== 'Denied') throw new Error('Bad decision.');
  if (decision === 'Approved' && mail && !mail.skip) {
    const sj = String(mail.subject || '').replace(/[\r\n]+/g, ' ').trim(), bd = String(mail.body || '').replace(/\r\n?/g, '\n').trim();
    if (!sj || sj.length > 200) throw new Error('The subject must be between 1 and 200 characters.');
    if (!bd || bd.length > 6000) throw new Error('The email text must be between 1 and 6000 characters.');
    mail = { subject: sj, body: bd, copyTo: Array.isArray(mail.copyTo) ? mail.copyTo.map(x => String(x).trim().toLowerCase()).slice(0, 20) : [] };
  }
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = reqSheet_(), f = findRequest_(sh, id);
    const st = f.row[COL.Status], waiting = (st === 'New' || st === 'Pending' || st === 'Forwarded'), live = (st === 'Active' || st === 'Approved');
    if (!waiting && !(decision === 'Denied' && live)) throw new Error('This request has already been decided.');
    return { ok: true, warning: finishDecision_(sh, f, s, decision, note, mail) };
  } finally { lock.releaseLock(); }
}

// Takes a copy that was added to Keep (green) away again (the item row and its spacer row). Returns how many items were removed.
function removeFromKeep_(r) {
  const keep = SpreadsheetApp.getActive().getSheetByName(TAB.KEEP);
  if (!keep || keep.getLastRow() < 4) return 0;
  const cells = keep.getRange(4, 1, keep.getLastRow() - 3, 10).getValues();
  const nm = String(r[COL.Subscription]).trim().toLowerCase(), dp = String(r[COL.Department]).trim().toLowerCase(), mg = String(r[COL['Requester name']]).trim().toLowerCase();
  let line = 0, loose = 0;
  for (let i = 0; i < cells.length; i++) {
    if (String(cells[i][0]).trim().toLowerCase() !== nm || String(cells[i][9]).trim().toLowerCase() !== dp) continue;
    if (String(cells[i][8]).trim().toLowerCase() === mg) { line = 4 + i; break; }
    if (!loose) loose = 4 + i;
  }
  line = line || loose;
  if (!line) return 0;
  const spacer = line - 3 < cells.length && !String(cells[line - 3][0]).trim();   // the thin empty row after the item
  keep.getRange(line, 1, spacer ? 2 : 1, 15).deleteCells(SpreadsheetApp.Dimension.ROWS);
  return 1;
}

// Undo: puts a decided request (approved, active or declined) back to "Waiting for approval".
// If it was approved, its copy is removed from the Keep (green) sheet. No emails are sent.
function undoDecision(id) {
  const s = auth_();
  if (s.role !== 'admin') throw new Error('Only the admin can undo a decision.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = reqSheet_(), f = findRequest_(sh, id), st = f.row[COL.Status];
    if (['Active', 'Approved', 'Denied'].indexOf(st) < 0) throw new Error('This request is already waiting for approval.');
    if (st === 'Active' || st === 'Approved') removeFromKeep_(f.row);
    sh.getRange(f.line, COL.Status + 1, 1, 4).setValues([['New', '', '', '']]);
    sh.getRange(f.line, COL['Activated on'] + 1, 1, 2).clearContent();
    return { ok: true, warning: '' };
  } finally { lock.releaseLock(); }
}

// Shared by the web app and the Decision dropdown in the sheet. Returns a warning text ('' if all went well).
// Approve: the row stays on Requests (status Active) AND a copy goes to Keep (green) in A-Z order with its renewal date.
function finishDecision_(sh, f, approver, decision, note, mail) {
  const was = f.row[COL.Status];
  sh.getRange(f.line, COL.Status + 1, 1, 4).setValues([[decision, approver.name, new Date(), String(note || '').slice(0, 500)]]);
  try { sh.getRange(f.line, COL.Decision + 1).clearDataValidations(); } catch (e) {}   // decided: no dropdown left on this row
  if (decision !== 'Approved') {   // declined: if it had been approved, take it away from Keep (green) too
    if (was === 'Active' || was === 'Approved') { removeFromKeep_(f.row); sh.getRange(f.line, COL['Activated on'] + 1, 1, 2).clearContent(); }
    return '';
  }
  const r = f.row, q = asReq_(r), price = r[COL.Price], cur = r[COL.Currency];
  const start = new Date(), end = addLength_(start, r[COL.Length]);
  insertIntoKeep_([r[COL.Subscription], 'Form request', r[COL.Website], price + ' ' + cur + ' (as submitted)',
    priceNote_(r),
    price, cur, '', r[COL['Requester name']], r[COL.Department], 'Keep', end, '', '', r[COL['Used for']]]);
  sh.getRange(f.line, COL.Status + 1).setValue('Active');
  sh.getRange(f.line, COL['Activated on'] + 1, 1, 2).setValues([[start, end]]);
  const a = mailApproverConfirm_(approver, q);
  let b = true;
  if (mail && mail.skip) b = true;   // the admin chose not to email the requester
  else if (mail && mail.body) { SENDER_ = { name: approver.name, email: approver.email }; const to = recipients_(q);   // the requester and the standing copy address
    reminderRecipients_({}).forEach(p => { if ((mail.copyTo || []).indexOf(p.email.toLowerCase()) >= 0 && !to.some(t => t.email.toLowerCase() === p.email.toLowerCase())) to.push(p); });   // plus the admins the approver ticked
    b = to.map(p => send_(p.email, mail.subject, mail.body, 'Approved (edited)', q.id)).every(Boolean); }
  else b = mailActive_(q, start, end, true);
  return (a && b) ? '' : 'Approved and added to Keep, but an email could not be sent. See the Email log tab.';
}

// Installable edit trigger (installed by setup): the Decision dropdown on the Requests tab.
function onRequestsEdit(e) {
  const rg = e.range, sh = rg.getSheet();
  if (sh.getName() !== TAB.REQ || rg.getColumn() !== COL.Decision + 1 || rg.getRow() < 2 || rg.getNumRows() !== 1) return;
  const v = String(e.value || '').trim();
  if (v !== 'Approve' && v !== 'Decline') return;
  const ss = SpreadsheetApp.getActive();
  const say = m => ss.toast(m, 'Subscriptions', 8);
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const f = { row: sh.getRange(rg.getRow(), 1, 1, REQ_HEADERS.length).getValues()[0], line: rg.getRow() };
    rg.clearContent();
    if (!f.row[COL.ID]) return;
    const st = f.row[COL.Status] === 'Pending' ? 'New' : f.row[COL.Status];
    if (st !== 'New' && st !== 'Forwarded') return say('This request has already been decided (' + st + ').');
    const approver = USERS.find(u => u.role === 'admin');
    let who = '';
    try { who = String(e.user && e.user.getEmail ? e.user.getEmail() : (e.user || '')).toLowerCase(); } catch (x) {}
    const allowed = [approver.email, MAIL.ALWAYS_NOTIFY.email].concat(readAdmins_().map(a => a.email)).map(x => String(x).toLowerCase());
    if (who && allowed.indexOf(who) < 0) return say('Only an administrator can decide this request.');
    const warn = finishDecision_(sh, f, approver, v === 'Approve' ? 'Approved' : 'Denied', '');
    say(warn || (v === 'Approve' ? 'Approved. It is now active, a copy was added to Keep, and emails were sent.' : 'Declined.'));
  } finally { lock.releaseLock(); }
}

/* ================= remove entries (any status) =================
   Every admin can remove a request (any status) or a row on any of the five subscription lists.
   A copy of the removed entry is first written to the "Removed entries" tab, so nothing is lost for good. */
const REMOVED_TAB = 'Removed entries';
function removedSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(REMOVED_TAB);
  if (!sh) {
    sh = ss.insertSheet(REMOVED_TAB);
    sh.getRange(1, 1, 1, 4).setValues([['Removed at', 'Removed by', 'From', 'Entry (all columns, separated by " | ")']])
      .setFontWeight('bold').setBackground('#1F3864').setFontColor('#FFFFFF');
    sh.setFrozenRows(1); sh.setColumnWidths(1, 3, 190); sh.setColumnWidth(4, 760);
  }
  return sh;
}
function archiveRemoved_(by, from, values) {
  const txt = values.map(v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm') : String(v == null ? '' : v)).join(' | ');
  removedSheet_().appendRow([new Date(), by, from, String(txt).slice(0, 4000).replace(/^([=+\-@])/, "'$1")]);
}

// Removes a request whatever its status (waiting, approved, active or declined). If it was approved or active it is also taken off the Keep (green) list.
function removeRequest(id) {
  const s = auth_();
  if (s.role !== 'admin') throw new Error('Only an admin can remove entries.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = reqSheet_(), f = findRequest_(sh, id), st = f.row[COL.Status];
    if (st === 'Active' || st === 'Approved') removeFromKeep_(f.row);
    archiveRemoved_(s.email, TAB.REQ + ' (' + st + ')', f.row);
    sh.deleteRow(f.line);
    try { logSheet_().appendRow([new Date(), s.email, 'Removed request: ' + f.row[COL.Subscription], 'Removed', id, 'removed']); } catch (e) {}
    return { ok: true, warning: '' };
  } finally { lock.releaseLock(); }
}

// Removes one row (and the thin spacer row under it) from one of the five subscription lists.
function removeSubscription(sheetName, row, name) {
  const s = auth_();
  if (s.role !== 'admin') throw new Error('Only an admin can remove entries.');
  if (TAB.STATUS.indexOf(sheetName) < 0) throw new Error('That list was not found.');
  row = Number(row);
  if (!(row >= 4)) throw new Error('That entry was not found.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(sheetName);
    if (!sh || row > sh.getLastRow()) throw new Error('That entry was not found. Reload the page and try again.');
    const width = sheetName === TAB.REQUESTED ? 16 : 15;
    const vals = sh.getRange(row, 1, 1, width).getValues()[0];
    if (String(vals[0]).trim().toLowerCase() !== String(name || '').trim().toLowerCase())
      throw new Error('The sheet changed while you were looking at it. Reload the page and try again.');
    const spacer = row < sh.getLastRow() && !String(sh.getRange(row + 1, 1).getValue()).trim();
    archiveRemoved_(s.email, sheetName, vals);
    sh.getRange(row, 1, spacer ? 2 : 1, width).deleteCells(SpreadsheetApp.Dimension.ROWS);
    try { logSheet_().appendRow([new Date(), s.email, 'Removed from ' + sheetName + ': ' + vals[0], 'Removed', 'REMOVED:' + sheetName + ':' + vals[0], 'removed']); } catch (e) {}
    return { ok: true, warning: '' };
  } finally { lock.releaseLock(); }
}

/* ================= edit dates (admins) =================
   An admin can change the start date and the renewal date of an active subscription (Requests tab and its Keep row),
   or the renewal date of any row on the five subscription lists. Reminders then follow the new date. */
function checkedDate_(s, label) {
  const d = parseDate_(s);
  if (!d) throw new Error('Choose a valid ' + label + '.');
  const y = d.getFullYear();
  if (y < 2000 || y > 2100) throw new Error('The ' + label + ' does not look right. Check the year.');
  return d;
}

// Changes the "Active from" and "Renewal date" of an active request. Also updates its row on Keep (green), and lets reminders start again for the new date.
function updateRequestDates(id, startStr, endStr) {
  const s = auth_();
  if (s.role !== 'admin') throw new Error('Only an admin can change dates.');
  const start = checkedDate_(startStr, 'start date'), end = checkedDate_(endStr, 'renewal date');
  if (dayNum_(end) <= dayNum_(start)) throw new Error('The renewal date must be after the start date.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = reqSheet_(), f = findRequest_(sh, id), r = f.row;
    if (r[COL.Status] !== 'Active') throw new Error('Only active subscriptions have dates to change. Approve and activate it first.');
    const old = (r[COL['Activated on']] instanceof Date ? Utilities.formatDate(r[COL['Activated on']], TZ, 'yyyy-MM-dd') : String(r[COL['Activated on']] || '-')) + ' to ' +
      (r[COL['Renewal date']] instanceof Date ? Utilities.formatDate(r[COL['Renewal date']], TZ, 'yyyy-MM-dd') : String(r[COL['Renewal date']] || '-'));
    sh.getRange(f.line, COL['Activated on'] + 1, 1, 2).setValues([[start, end]]).setNumberFormat('yyyy-mm-dd');
    const keep = SpreadsheetApp.getActive().getSheetByName(TAB.KEEP);
    if (keep && keep.getLastRow() >= 4) {
      const cells = keep.getRange(4, 1, keep.getLastRow() - 3, 10).getValues();
      const nm = String(r[COL.Subscription]).trim().toLowerCase(), dp = String(r[COL.Department]).trim().toLowerCase();
      for (let k = 0; k < cells.length; k++)
        if (String(cells[k][0]).trim().toLowerCase() === nm && String(cells[k][9]).trim().toLowerCase() === dp) { keep.getRange(4 + k, 12).setValue(end).setNumberFormat('yyyy-mm-dd'); break; }
    }
    // reminders already sent for the old date must not block the new date
    const log = logSheet_();
    if (log.getLastRow() > 1) {
      const rg = log.getRange(2, 5, log.getLastRow() - 1, 2), vals = rg.getValues(); let changed = false;
      vals.forEach(v => { if (String(v[0]).indexOf(id + ':') === 0 && v[1] === 'sent') { v[1] = 'reset (dates changed)'; changed = true; } });
      if (changed) rg.setValues(vals);
    }
    try { log.appendRow([new Date(), s.email, 'Dates changed: ' + r[COL.Subscription] + ' (was ' + old + ')', 'Dates changed', id, 'changed']); } catch (e) {}
    return { ok: true, warning: '' };
  } finally { lock.releaseLock(); }
}

// Changes (or clears) the renewal date of one row on one of the five subscription lists.
function updateSubscriptionRenewal(sheetName, row, name, endStr) {
  const s = auth_();
  if (s.role !== 'admin') throw new Error('Only an admin can change dates.');
  if (TAB.STATUS.indexOf(sheetName) < 0) throw new Error('That list was not found.');
  row = Number(row);
  if (!(row >= 4)) throw new Error('That entry was not found.');
  const blank = !String(endStr || '').trim();
  const end = blank ? null : checkedDate_(endStr, 'renewal date');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(sheetName);
    if (!sh || row > sh.getLastRow()) throw new Error('That entry was not found. Reload the page and try again.');
    if (String(sh.getRange(row, 1).getValue()).trim().toLowerCase() !== String(name || '').trim().toLowerCase())
      throw new Error('The sheet changed while you were looking at it. Reload the page and try again.');
    const cell = sh.getRange(row, 12), was = cell.getValue();
    if (end) cell.setValue(end).setNumberFormat('yyyy-mm-dd'); else cell.clearContent();
    const wasTxt = was instanceof Date ? Utilities.formatDate(was, TZ, 'yyyy-MM-dd') : String(was || '-');
    try { logSheet_().appendRow([new Date(), s.email, 'Renewal date changed on ' + sheetName + ': ' + name + ' (was ' + wasTxt + ', now ' + (end ? Utilities.formatDate(end, TZ, 'yyyy-MM-dd') : 'empty') + ')', 'Dates changed', 'DATES:' + sheetName + ':' + name, 'changed']); } catch (e) {}
    return { ok: true, warning: '' };
  } finally { lock.releaseLock(); }
}

// An admin edits the information of one row on the five subscription lists.
// f = { subscription, website, note, amount, currency, manager, department, status, renewal }. Approx. SEK is worked out again from amount and currency.
function updateSubscription(sheetName, row, origName, f) {
  const s = auth_();
  if (s.role !== 'admin') throw new Error('Only an admin can edit subscriptions.');
  if (TAB.STATUS.indexOf(sheetName) < 0) throw new Error('That list was not found.');
  row = Number(row);
  if (!(row >= 4)) throw new Error('That entry was not found.');
  f = f || {};
  const name = clean_(f.subscription);
  if (!name) throw new Error('The subscription needs a name.');
  const amtTxt = String(f.amount == null ? '' : f.amount).replace(/[\s,]/g, '.').replace(/\.(?=.*\.)/g, '');
  const amount = amtTxt === '' ? '' : Number(amtTxt);
  if (amount !== '' && (!isFinite(amount) || amount < 0)) throw new Error('The amount must be a number.');
  const cur = clean_(f.currency).toUpperCase().slice(0, 8);
  const end = String(f.renewal || '').trim() ? checkedDate_(f.renewal, 'renewal date') : null;
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(sheetName);
    if (!sh || row > sh.getLastRow()) throw new Error('That entry was not found. Reload the page and try again.');
    const before = sh.getRange(row, 1, 1, 12).getValues()[0];
    if (String(before[0]).trim().toLowerCase() !== String(origName || '').trim().toLowerCase())
      throw new Error('The sheet changed while you were looking at it. Reload the page and try again.');
    const put = (col, v) => sh.getRange(row, col).setValue(v);
    put(1, name); put(3, clean_(f.website)); put(5, clean_(f.note)); put(6, amount); put(7, cur);
    put(9, clean_(f.manager)); put(10, clean_(f.department)); put(11, clean_(f.status));
    const sek = sekValue_(amount, cur);
    if (sek !== '') put(8, sek); else if (amount === '') put(8, '');
    const cell = sh.getRange(row, 12);
    if (end) cell.setValue(end).setNumberFormat('yyyy-mm-dd'); else cell.clearContent();
    const lab = ['Subscription', '', 'Website', '', 'Note', 'Amount', 'Currency', 'Approx. SEK', 'Manager', 'Department', 'Status', 'Renewal date'];
    const after = sh.getRange(row, 1, 1, 12).getValues()[0], show = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v == null ? '' : v);
    const changes = [];
    after.forEach((v, k) => { if (lab[k] && show(v) !== show(before[k])) changes.push(lab[k] + ': ' + (show(before[k]) || '-') + ' > ' + (show(v) || '-')); });
    try { logSheet_().appendRow([new Date(), s.email, 'Edited on ' + sheetName + ': ' + String(before[0]) + (changes.length ? ' (' + changes.join('; ') + ')' : ' (no changes)'), 'Edited', 'EDIT:' + sheetName + ':' + name, 'changed']); } catch (e) {}
    return { ok: true, warning: '' };
  } finally { lock.releaseLock(); }
}

// An admin edits a request that is still waiting for a decision (New or Forwarded).
// f = { name, email, department, subscription, usedFor, website, price, currency, length, startDate }
function updateRequest(id, f) {
  const s = auth_();
  if (s.role !== 'admin') throw new Error('Only an admin can edit requests.');
  f = f || {};
  const need = { name: 'the requester name', email: 'the requester email', department: 'the department', subscription: 'the subscription name', usedFor: 'what it is used for', price: 'the price', currency: 'the currency', length: 'the length' };
  Object.keys(need).forEach(k => { if (!String(f[k] == null ? '' : f[k]).trim()) throw new Error('Please fill in ' + need[k] + '.'); });
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(f.email).trim())) throw new Error('Enter a valid email address.');
  const price = Number(String(f.price).replace(/\s/g, '').replace(',', '.'));
  if (!isFinite(price) || price < 0) throw new Error('The price must be a number.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = reqSheet_(), found = findRequest_(sh, id), st = found.row[COL.Status];
    if (st !== 'New' && st !== 'Pending' && st !== 'Forwarded') throw new Error('This request has already been decided, so it can no longer be edited. Use Undo first if you need to change it.');
    const vals = { 'Requester name': clean_(f.name), 'Requester email': clean_(f.email), 'Department': clean_(f.department), 'Subscription': clean_(f.subscription),
      'Used for': clean_(f.usedFor), 'Website': clean_(f.website), 'Price': price, 'Currency': clean_(f.currency).toUpperCase(), 'Length': clean_(f.length), 'Start date': clean_(f.startDate) };
    const changes = [];
    Object.keys(vals).forEach(h => {
      const was = found.row[COL[h]];
      if (String(was == null ? '' : was) !== String(vals[h])) changes.push(h + ': ' + (String(was == null ? '' : was) || '-') + ' > ' + (String(vals[h]) || '-'));
      sh.getRange(found.line, COL[h] + 1).setValue(vals[h]);
    });
    try { logSheet_().appendRow([new Date(), s.email, 'Request edited: ' + found.row[COL.Subscription] + (changes.length ? ' (' + changes.join('; ') + ')' : ' (no changes)'), 'Request edited', id, 'changed']); } catch (e) {}
    return { ok: true, warning: '' };
  } finally { lock.releaseLock(); }
}

/* ================= activate: Requested -> Keep (A to Z) ================= */

// Anna marks an approved subscription as active: the Keep row gets its renewal date and the emails go out.
function activate(id, startStr, endStr) {
  const s = auth_();
  if (s.role !== 'admin') throw new Error('Only the admin can mark a subscription active.');
  const start = parseDate_(startStr) || new Date();
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = reqSheet_(), f = findRequest_(sh, id), r = f.row;
    if (r[COL.Status] !== 'Approved') throw new Error('Only approved requests can be marked active.');
    const end = parseDate_(endStr) || addLength_(start, r[COL.Length]);
    if (dayNum_(end) <= dayNum_(start)) throw new Error('The renewal date must be after the start date.');

    const keep = SpreadsheetApp.getActive().getSheetByName(TAB.KEEP);
    if (!keep) throw new Error('The tab "Keep (green)" was not found.');
    let line = 0;
    if (keep.getLastRow() >= 4) {
      const cells = keep.getRange(4, 1, keep.getLastRow() - 3, 10).getValues();
      const nm = String(r[COL.Subscription]).trim().toLowerCase(), dp = String(r[COL.Department]).trim().toLowerCase();
      for (let i = 0; i < cells.length; i++)
        if (String(cells[i][0]).trim().toLowerCase() === nm && String(cells[i][9]).trim().toLowerCase() === dp) { line = 4 + i; break; }
    }
    if (line) {                                   // normal case: it is already on Keep since it was approved
      keep.getRange(line, 12).setValue(end).setNumberFormat('yyyy-mm-dd');
    } else {                                      // not on Keep yet (approved with an older version)
      const price = r[COL.Price], cur = r[COL.Currency];
      insertIntoKeep_([r[COL.Subscription], 'Form request', r[COL.Website], price + ' ' + cur + ' (as submitted)',
        priceNote_(r), price, cur, '', r[COL['Requester name']],
        r[COL.Department], 'Keep', end, '', '', r[COL['Used for']]]);
    }
    sh.getRange(f.line, COL.Status + 1).setValue('Active');
    sh.getRange(f.line, COL['Activated on'] + 1, 1, 2).setValues([[start, end]]);
    const ok = mailActive_(asReq_(r), start, end);
    return { ok: true, warning: ok ? '' : 'Marked active, but an email could not be sent. See the Email log tab.' };
  } finally { lock.releaseLock(); }
}

function insertIntoKeep_(vals) {
  const keep = SpreadsheetApp.getActive().getSheetByName(TAB.KEEP);
  if (!keep) throw new Error('The tab "Keep (green)" was not found.');
  const FIRST = 4, n = Math.max(keep.getLastRow() - FIRST + 1, 1);
  const names = keep.getRange(FIRST, 1, n, 1).getValues();
  const norm = x => String(x).trim().toLowerCase().replace(/^https?:\/\/(www\.)?/, '');
  const key = norm(vals[0]);
  let pos = null, lastItem = FIRST - 1;
  for (let i = 0; i < names.length; i++) {
    const nm = String(names[i][0]).trim();
    if (!nm) continue;
    lastItem = FIRST + i;
    if (norm(nm).localeCompare(key, 'sv') > 0) { pos = FIRST + i; break; }
  }
  let tpl;
  if (pos === null) {               // goes last: after the last item and its spacer row
    pos = lastItem + 2; tpl = lastItem;
    if (pos > keep.getMaxRows()) keep.insertRowsAfter(keep.getMaxRows(), 5);
  } else {                          // push this block of columns A:O down by two rows (item + spacer)
    keep.getRange(pos, 1, 2, 15).insertCells(SpreadsheetApp.Dimension.ROWS);
    tpl = pos + 2;
  }
  keep.getRange(tpl, 1, 2, 15).copyTo(keep.getRange(pos, 1, 2, 15), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  keep.getRange(pos, 1, 1, 15).setValues([vals]);
  keep.getRange(pos, 8).setValue(sekValue_(vals[5], vals[6]));
  keep.getRange(pos, 12).setNumberFormat('yyyy-mm-dd');
  try {                                   // make the new row easy to read: wrapped text, height fitted to the text
    keep.getRange(pos, 1, 1, 15).setWrap(true).setVerticalAlignment('top');
    keep.autoResizeRows(pos, 1);
    keep.setRowHeight(pos + 1, 10);
  } catch (e) {}
  return pos;
}


/* ================= password vault =================
   The BROWSER encrypts every login with AES-256-GCM, using a key made from a vault passphrase (PBKDF2, 600,000 rounds)
   PLUS a secret "pepper" that lives only in Script Properties. The sheet "Password vault" therefore holds ciphertext only:
   a copy of the spreadsheet is useless without the passphrase AND the script. The passphrase is never sent to Google or stored.
   Only admins can call these functions. Nothing secret is ever written to the Vault log or to any email. */
const VAULT_TAB = 'Password vault', VAULT_LOG = 'Vault log';
const VAULT_HEAD = ['ID', 'Subscription', 'Label', 'Encrypted data (unreadable without the passphrase)', 'Updated by', 'Updated at'];

function vaultProps_() { return PropertiesService.getScriptProperties(); }
function vaultMeta_() {
  const p = vaultProps_().getProperties();
  return p.VAULT_CHECK ? { salt: p.VAULT_SALT, pepper: p.VAULT_PEPPER, check: p.VAULT_CHECK, iter: Number(p.VAULT_ITER || 600000) } : null;
}
function lockSheet_(sh) {
  try { sh.hideSheet(); } catch (e) {}
  try {
    const pr = sh.protect().setDescription('Password vault: only the script may edit');
    const me = Session.getEffectiveUser();
    pr.addEditor(me); pr.removeEditors(pr.getEditors().filter(u => u.getEmail() !== me.getEmail()));
    if (pr.canDomainEdit()) pr.setDomainEdit(false);
  } catch (e) {}
}
function vaultSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(VAULT_TAB);
  if (!sh) {
    sh = ss.insertSheet(VAULT_TAB);
    sh.getRange(1, 1, 1, VAULT_HEAD.length).setValues([VAULT_HEAD]).setFontWeight('bold').setBackground('#1F3864').setFontColor('#FFFFFF');
    sh.setFrozenRows(1); sh.setColumnWidth(4, 420); sh.getRange(1, 1, 1, 1).setNote('Everything in column D is encrypted in the browser. Do not edit this sheet by hand.');
    lockSheet_(sh);
  }
  return sh;
}
function vaultLogSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(VAULT_LOG);
  if (!sh) {
    sh = ss.insertSheet(VAULT_LOG);
    sh.getRange(1, 1, 1, 5).setValues([['When', 'Admin', 'Action', 'Subscription', 'Label']]).setFontWeight('bold').setBackground('#1F3864').setFontColor('#FFFFFF');
    sh.setFrozenRows(1); lockSheet_(sh);
  }
  return sh;
}
function readVault_() {
  const sh = vaultSheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 6).getValues().filter(r => String(r[0]).trim()).map(r => ({
    id: String(r[0]), subscription: String(r[1]), label: String(r[2]), blob: String(r[3]), by: String(r[4]),
    at: r[5] instanceof Date ? Utilities.formatDate(r[5], TZ, 'yyyy-MM-dd HH:mm') : String(r[5]) }));
}
function vaultAudit_(who, action, subscription, label) {
  try { vaultLogSheet_().appendRow([new Date(), who, action, clean_(subscription).slice(0, 120), clean_(label).slice(0, 120)]); } catch (e) {}
}
function vaultB64_(s, max) {
  s = String(s || '');
  if (!s || s.length > max || !/^[A-Za-z0-9+\/=:.]+$/.test(s)) throw new Error('That data is not valid.');
  return s;
}

// Opens the vault tab: says whether it is set up and returns the encrypted entries. The pepper is only given to signed-in admins.
function vaultStatus() {
  const s = auth_(), meta = vaultMeta_();
  if (!meta) return { ready: false, isSuper: s.isSuper };
  return { ready: true, isSuper: s.isSuper, salt: meta.salt, pepper: meta.pepper, check: meta.check, iter: meta.iter, entries: readVault_() };
}
// Super admin, once: stores the random salt and pepper and the encrypted "check" value (used to tell a wrong passphrase).
function vaultSetup(m) {
  const s = auth_(); if (!s.isSuper) throw new Error('Only a super admin can set up the vault.');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (vaultMeta_()) throw new Error('The vault is already set up.');
    const pr = vaultProps_();
    pr.setProperties({ VAULT_SALT: vaultB64_(m.salt, 64), VAULT_PEPPER: vaultB64_(m.pepper, 96), VAULT_CHECK: vaultB64_(m.check, 400), VAULT_ITER: String(Math.max(300000, Math.min(2000000, Number(m.iter) || 600000))) });
    vaultSheet_(); vaultLogSheet_(); vaultAudit_(s.email, 'vault set up', '', '');
  } finally { lock.releaseLock(); }
  return vaultStatus();
}
// Any admin: add or change one login. 'blob' is already encrypted.
function vaultSave(e) {
  const s = auth_();
  if (!vaultMeta_()) throw new Error('The vault is not set up yet.');
  const sub = clean_(e.subscription).slice(0, 120), label = clean_(e.label).slice(0, 120), blob = vaultB64_(e.blob, 8000);
  if (!sub) throw new Error('Enter the subscription.');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = vaultSheet_(), now = new Date();
    const id = String(e.id || '').trim(); let row = 0;
    if (!/^V[0-9a-z]{8,40}$/.test(id)) throw new Error('That login is not valid.');
    const have = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues() : [];
    for (let i = 0; i < have.length; i++) if (String(have[i][0]) === id) { row = i + 2; break; }
    if (!row && !e.isNew) throw new Error('That login was not found.');
    if (row && e.isNew) throw new Error('That login already exists.');
    if (row) sh.getRange(row, 2, 1, 5).setValues([[sub, label, blob, s.email, now]]); else sh.appendRow([id, sub, label, blob, s.email, now]);
    vaultAudit_(s.email, row ? 'changed a login' : 'added a login', sub, label);
    return { id: id, subscription: sub, label: label, blob: blob, by: s.email, at: Utilities.formatDate(now, TZ, 'yyyy-MM-dd HH:mm') };
  } finally { lock.releaseLock(); }
}
function vaultDelete(id) {
  const s = auth_();
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = vaultSheet_(), n = sh.getLastRow() - 1; if (n < 1) throw new Error('That login was not found.');
    const v = sh.getRange(2, 1, n, 3).getValues();
    for (let i = 0; i < v.length; i++) if (String(v[i][0]) === String(id)) { sh.deleteRow(i + 2); vaultAudit_(s.email, 'deleted a login', v[i][1], v[i][2]); return { ok: true }; }
    throw new Error('That login was not found.');
  } finally { lock.releaseLock(); }
}
// The browser reports what the admin did (opened, copied, locked). No secrets are ever sent here.
function vaultLog(action, subscription, label) {
  const s = auth_();
  const ok = ['unlocked the vault', 'wrong passphrase', 'opened a login', 'copied a username', 'copied a password', 'showed a password', 'locked the vault'];
  if (ok.indexOf(action) < 0) return false;
  vaultAudit_(s.email, action, subscription, label); return true;
}
function vaultActivity() {
  const s = auth_(); if (!s.isSuper) throw new Error('Only a super admin can see the vault activity.');
  const sh = vaultLogSheet_(), n = Math.min(60, sh.getLastRow() - 1); if (n < 1) return [];
  return sh.getRange(sh.getLastRow() - n + 1, 1, n, 5).getValues().reverse().map(r => ({
    at: r[0] instanceof Date ? Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd HH:mm') : String(r[0]), who: String(r[1]), action: String(r[2]), subscription: String(r[3]), label: String(r[4]) }));
}
// Super admin: change the passphrase. The browser has already decrypted everything with the old one and re-encrypted it with the new one.
function vaultRotate(m) {
  const s = auth_(); if (!s.isSuper) throw new Error('Only a super admin can change the vault passphrase.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    if (!vaultMeta_()) throw new Error('The vault is not set up yet.');
    const sh = vaultSheet_(), cur = readVault_(), list = m.entries || [];
    if (list.length !== cur.length) throw new Error('The list changed while you were working. Unlock the vault again and retry.');
    const byId = {}; list.forEach(x => byId[String(x.id)] = vaultB64_(x.blob, 8000));
    cur.forEach(c => { if (!byId[c.id]) throw new Error('The list changed while you were working. Unlock the vault again and retry.'); });
    const col = cur.map(c => [byId[c.id]]);
    if (col.length) sh.getRange(2, 4, col.length, 1).setValues(col);
    vaultProps_().setProperties({ VAULT_SALT: vaultB64_(m.salt, 64), VAULT_PEPPER: vaultB64_(m.pepper, 96), VAULT_CHECK: vaultB64_(m.check, 400) });
    vaultAudit_(s.email, 'changed the passphrase', '', '');
  } finally { lock.releaseLock(); }
  return vaultStatus();
}
