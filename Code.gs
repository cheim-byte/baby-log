/*
  Baby log: shared storage in your own Google Sheet.

  Setup, about once:
  1. Make a new Google Sheet. Open Extensions > Apps Script.
  2. Replace everything there with this file and save.
  3. Pick "setup" in the function menu, press Run, and approve access.
     A "Setup" tab appears in the Sheet with your family code.
  4. Deploy > New deployment > Web app.
     Execute as: Me. Who has access: Anyone. Copy the link ending in /exec.
  5. Open the hosted Baby log page > Settings > Sharing.
     Paste the link and the family code, then send the invite link.

  Feed notifications (optional): pick "turnOnAlerts" in the function menu, press
  Run and approve. Then Deploy > Manage deployments > Edit > New version.

  Logins: the first person to sign in is the primary caregiver. Only a
  primary caregiver can add people, in the app under Settings > Caregivers.
  Each person gets a one-time invite link and picks a 4-digit PIN.
  - Roles decide what each person can see and change. Primary caregivers make
    and edit them in the app. This script enforces them, so hidden entries and
    dates are never sent to that person's phone.
  - Removing people, new invites and forgotten PINs are handled there too.
  - If a primary caregiver forgets their own PIN, clear their PIN cell in the
    People tab. The next PIN they enter is kept.
  - Changing the family code (Setup tab, cell B1) stops old links from
    working. It does not sign out people who are already in.
*/

const HEAD = ['id', 'rev', 'type', 'start', 'end', 'details', 'logged by', 'deleted', 'data'];

function setup() {
  const ss = SpreadsheetApp.getActive();
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());
  let log = ss.getSheetByName('Log');
  if (!log) {
    log = ss.insertSheet('Log');
    log.appendRow(HEAD);
    log.setFrozenRows(1);
  }
  peopleSheet(ss);
  let s = ss.getSheetByName('Setup');
  if (!s) {
    s = ss.insertSheet('Setup');
    s.getRange('B1').setNumberFormat('@');
    s.getRange('A1:B1').setValues([['Family code', Utilities.getUuid().replace(/-/g, '').slice(0, 16)]]);
  }
}

const PEOPLE = ['name', 'active', 'pin (scrambled)', 'sign-ins', 'role', 'invite (scrambled)'];

function peopleSheet(ss) {
  let p = ss.getSheetByName('People');
  if (!p) {
    p = ss.insertSheet('People');
    p.appendRow(PEOPLE);
    p.setFrozenRows(1);
  } else if (!p.getRange(1, 5).getValue()) {
    p.getRange(1, 1, 1, PEOPLE.length).setValues([PEOPLE]);
  }
  return p;
}

function hash(s) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s));
}

const isOff = r => /^(no|false|n)$/i.test(String(r[1]).trim());

// Finds the person a sign-in token belongs to, or null.
function personFor(people, token) {
  const h = 't' + hash(String(token || ''));
  return people.find(r => token && !isOff(r) && String(r[3]).split(' ').indexOf(h) >= 0) || null;
}

const same = (a, b) => String(a).trim().toLowerCase() === String(b).trim().toLowerCase();
const cleanName = v => String(v || '').trim().replace(/^[=+\-@']+/, '').slice(0, 40).trim();
const hasRole = r => same(r[4] || '', 'primary') && !isOff(r);
const saveRow = (sheet, people, r) => sheet.getRange(people.indexOf(r) + 2, 1, 1, PEOPLE.length).setValues([r]);

// With no role set yet, the first active person counts as the primary caregiver.
function isPrimary(people, r) {
  if (!r || isOff(r)) return false;
  return people.some(hasRole) ? hasRole(r) : r === people.find(x => x[0] && !isOff(x));
}

// Roles live in their own tab. Letters: h full history, c whole calendar,
// d change the calendar, e edit other people's entries and the baby's details.
const ROLE_HEAD = ['role', 'full history and reports', 'whole calendar', 'change calendar', "edit others' entries"];
const LETTERS = ['h', 'c', 'd', 'e'];

function rolesSheet(ss) {
  let s = ss.getSheetByName('Roles');
  if (!s) {
    s = ss.insertSheet('Roles');
    s.appendRow(ROLE_HEAD);
    s.appendRow(['Family', 'yes', 'yes', 'yes', 'yes']);
    s.appendRow(['Sitter', 'no', 'no', 'no', 'no']);
    s.setFrozenRows(1);
  }
  return s;
}

function readRoles(s) {
  const n = s.getLastRow() - 1;
  return (n > 0 ? s.getRange(2, 1, n, ROLE_HEAD.length).getValues() : []).filter(r => r[0])
    .map(r => ({ name: String(r[0]), access: LETTERS.filter((l, i) => same(r[i + 1], 'yes')).join('') }));
}

function writeRoles(s, roles) {
  const old = s.getLastRow() - 1;
  const rows = roles.map(r => [r.name].concat(LETTERS.map(l => r.access.indexOf(l) >= 0 ? 'yes' : 'no')));
  while (rows.length < old) rows.push(['', '', '', '', '']);
  s.getRange(2, 1, rows.length, ROLE_HEAD.length).setValues(rows);
}

// People from before roles existed count as Family. An unknown role gets the least access.
const roleName = r => String(r[4] || '').trim() || 'Family';
function accessOf(people, roles, r) {
  if (isPrimary(people, r)) return 'hcde';
  const role = roles.find(x => same(x.name, roleName(r)));
  return role ? role.access : '';
}

const RECENT = 2 * 86400000;
const isOpen = d => (d.t === 'sleep' && !d.end) || !!d.run;
function canSee(d, access, name) {
  if (d.t === 'cfg') return true;
  if (d.t === 'event') return access.indexOf('c') >= 0 || (d.share || []).some(n => same(n, name));
  return access.indexOf('h') >= 0 || Number(d.at) >= Date.now() - RECENT || (isOpen(d) && !d.del);
}

// Returns the entry to store, or null when this person may not make the change.
function allowed(c, was, access, name) {
  const can = l => access.indexOf(l) >= 0;
  if (was && !canSee(was, access, name)) return null;
  if (was && was.t !== c.t) return null;
  if (c.t === 'cfg') return can('e') ? c : null;
  if (c.t === 'event') {
    if (can('c') && can('d')) return c;
    // Someone with a shared date can only check it off.
    return was && !was.del ? Object.assign({}, was, { done: !!c.done }) : null;
  }
  c.by = was ? was.by : name;
  if (!was || can('e') || same(was.by || '', name)) return c;
  // Anyone can stop a timer that is still running, and undo that.
  if (!c.del && !was.del && (isOpen(was) || same(was.stopBy || '', name))) {
    c.stopBy = name;
    return c;
  }
  return null;
}

function newInvite(row) {
  const code = Utilities.getUuid() + Utilities.getUuid();
  row[5] = 'i' + hash(code) + ' ' + (Date.now() + 7 * 86400000);
  return code;
}

function login(sheet, people, req, props) {
  if (!/^\d{4}$/.test(String(req.pin))) return { ok: false, error: 'pin' };
  let row;
  let fresh = false;
  if (req.invite) {
    const h = 'i' + hash(String(req.invite));
    row = people.find(r => String(r[5] || '').split(' ')[0] === h);
    if (!row || Number(String(row[5]).split(' ')[1]) < Date.now()) return { ok: false, error: 'invite' };
    fresh = true;
  } else {
    const name = cleanName(req.name);
    if (!name) return { ok: false, error: 'name' };
    row = people.find(r => same(r[0], name));
    if (req.isNew && people.some(r => r[0])) return { ok: false, error: 'closed' };
    if (!row && !req.isNew) return { ok: false, error: 'name' };
    if (!row) {
      row = [name, 'yes', '', '', 'primary', ''];
      people.push(row);
    }
  }
  if (isOff(row)) return { ok: false, error: 'removed' };

  const key = 'tries:' + String(row[0]).trim().toLowerCase();
  if (!fresh) {
    const tries = JSON.parse(props.getProperty(key) || '{"n":0,"t":0}');
    if (Date.now() - tries.t > 15 * 60000) tries.n = 0;
    if (tries.n >= 5) return { ok: false, error: 'locked' };
    if (row[2]) {
      const parts = String(row[2]).split('.');
      if (hash(parts[0] + req.pin) !== parts.slice(1).join('.')) {
        props.setProperty(key, JSON.stringify({ n: tries.n + 1, t: Date.now() }));
        return { ok: false, error: 'pin' };
      }
    } else if (row[5] || !isPrimary(people, row)) {
      return { ok: false, error: 'needinvite' };
    }
  }
  if (fresh || !row[2]) {
    const salt = 's' + Utilities.getUuid().replace(/-/g, '');
    row[2] = salt + '.' + hash(salt + req.pin);
  }
  // An invite works once. Using one signs out that person's earlier phones.
  if (fresh) {
    row[3] = '';
    row[5] = '';
  }
  props.deleteProperty(key);
  const token = Utilities.getUuid() + Utilities.getUuid();
  // The newest five phones per person stay signed in.
  row[3] = String(row[3]).split(' ').filter(Boolean).concat('t' + hash(token)).slice(-5).join(' ');
  saveRow(sheet, people, row);
  return { ok: true, token: token, name: String(row[0]) };
}

// Caregiver changes, for primary caregivers only.
function manage(sheet, people, person, req, rSheet, roles) {
  if (!isPrimary(people, person)) return { ok: false, error: 'notprimary' };
  if (req.action === 'add') {
    const name = cleanName(req.name);
    if (!name) return { ok: false, error: 'name' };
    if (people.some(r => same(r[0], name))) return { ok: false, error: 'taken' };
    const role = roles.find(x => same(x.name, req.role || 'Sitter'));
    if (!role) return { ok: false, error: 'norole' };
    const row = [name, 'yes', '', '', role.name, ''];
    const code = newInvite(row);
    people.push(row);
    saveRow(sheet, people, row);
    return { ok: true, invite: code, name: name, team: team(people) };
  }
  const all = () => people.filter(r => r[0] && !(isPrimary(people, r)));
  if (req.action === 'saverole') {
    const name = cleanName(req.name);
    const access = LETTERS.filter(l => String(req.access || '').indexOf(l) >= 0 && (l !== 'd' || String(req.access).indexOf('c') >= 0)).join('');
    if (!name) return { ok: false, error: 'name' };
    if (same(name, 'primary') || same(name, 'primary caregiver')) return { ok: false, error: 'taken' };
    const old = req.old ? roles.find(x => same(x.name, req.old)) : null;
    if (req.old && !old) return { ok: false, error: 'norole' };
    if (roles.some(x => x !== old && same(x.name, name))) return { ok: false, error: 'taken' };
    if (old) {
      all().filter(r => same(roleName(r), old.name)).forEach(r => {
        r[4] = name;
        saveRow(sheet, people, r);
      });
      old.name = name;
      old.access = access;
    } else roles.push({ name: name, access: access });
    writeRoles(rSheet, roles);
    return { ok: true, team: team(people), roles: roles };
  }
  if (req.action === 'delrole') {
    const i = roles.findIndex(x => same(x.name, req.name || ''));
    if (i < 0) return { ok: false, error: 'norole' };
    if (all().some(r => same(roleName(r), roles[i].name))) return { ok: false, error: 'inuse' };
    roles.splice(i, 1);
    writeRoles(rSheet, roles);
    return { ok: true, team: team(people), roles: roles };
  }
  const row = people.find(r => same(r[0], req.who || ''));
  if (!row) return { ok: false, error: 'name' };
  if (req.action === 'setrole') {
    const role = roles.find(x => same(x.name, req.role || ''));
    if (!role) return { ok: false, error: 'norole' };
    if (isPrimary(people, row)) return { ok: false, error: 'last' };
    row[4] = role.name;
    saveRow(sheet, people, row);
    return { ok: true, name: String(row[0]), team: team(people) };
  }
  if (req.action === 'invite') {
    if (isOff(row)) return { ok: false, error: 'removed' };
    const code = newInvite(row);
    saveRow(sheet, people, row);
    return { ok: true, invite: code, name: String(row[0]), team: team(people) };
  }
  // Someone always has to be left in charge.
  if (!req.on && isPrimary(people, row) && !people.some(r => r !== row && hasRole(r))) return { ok: false, error: 'last' };
  if (!people.some(hasRole)) {
    person[4] = 'primary';
    saveRow(sheet, people, person);
  }
  if (req.action === 'role') {
    if (req.on && isOff(row)) return { ok: false, error: 'removed' };
    row[4] = req.on ? 'primary' : '';
  } else {
    row[1] = req.on ? 'yes' : 'no';
    if (!req.on) {
      row[3] = '';
      if (same(row[4] || '', 'primary')) row[4] = '';
      row[5] = '';
    }
  }
  // Someone who never set a PIN needs a fresh invite when access comes back.
  const code = req.action === 'active' && req.on && !row[2] ? newInvite(row) : undefined;
  saveRow(sheet, people, row);
  return { ok: true, name: String(row[0]), invite: code, team: team(people) };
}

const team = people => people.filter(r => r[0]).map(r => ({ name: String(r[0]), on: !isOff(r), primary: isPrimary(people, r), role: roleName(r), waiting: !r[2] && !!r[5] }));

// Renames a person and every entry they logged. People can rename themselves.
// A primary caregiver can rename anyone, including an old name that is only
// left on entries because the People tab was edited by hand.
function rename(pSheet, people, person, sheet, rows, req, props) {
  const boss = isPrimary(people, person);
  const from = String(req.from || person[0]).trim();
  const to = cleanName(req.to);
  if (!to) return { ok: false, error: 'name' };
  const target = people.find(r => same(r[0], from));
  if (target !== person && !boss) return { ok: false, error: 'notyou' };
  if (target && people.some(r => r !== target && same(r[0], to))) return { ok: false, error: 'taken' };
  let rev = rows.reduce((m, r) => Math.max(m, Number(r[1]) || 0), 0);
  let count = 0;
  rows.forEach(r => {
    try {
      const d = JSON.parse(r[8]);
      const mine = same(d.by || '', from);
      const shared = (d.share || []).some(n => same(n, from));
      const stopped = same(d.stopBy || '', from);
      if (!mine && !shared && !stopped) return;
      if (shared) d.share = d.share.map(n => same(n, from) ? to : n);
      if (stopped) d.stopBy = to;
      if (mine) d.by = to;
      r[8] = JSON.stringify(d);
      if (mine) r[6] = to;
      r[1] = ++rev;
      if (mine && !d.del && d.t !== 'cfg') count++;
    } catch (x) {}
  });
  // Only these three columns are rewritten, so typed details are left alone.
  if (rows.length) [1, 6, 8].forEach(c => sheet.getRange(2, c + 1, rows.length, 1).setValues(rows.map(r => [r[c]])));
  if (target) {
    props.deleteProperty('tries:' + String(target[0]).trim().toLowerCase());
    eachSub(props, (k, s) => { if (same(s.name, from)) props.setProperty(k, JSON.stringify(Object.assign(s, { name: to }))); });
    target[0] = to;
    pSheet.getRange(people.indexOf(target) + 2, 1).setValue(to);
  }
  SpreadsheetApp.flush();
  return { ok: true, count: count, name: String(person[0]) };
}

function doGet() {
  return ContentService.createTextOutput('Baby log storage is running.');
}

/* ---- Feed notifications ----
   Each phone that opts in gets a standard web push with no content in it. */

// Run once from the editor. It makes the signing key and checks every minute.
function turnOnAlerts() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('vapid')) {
    const d = BigInt('0x' + hex(Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid())) % (EC.n - B1) + B1;
    const p = ecMul(d);
    props.setProperty('vapid', JSON.stringify({ d: d.toString(16), pub: b64([4].concat(bytes32(p[0]), bytes32(p[1]))) }));
  }
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'feedCheck').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('feedCheck').timeBased().everyMinutes(1).create();
  // A harmless request, so Google asks for the permission to send now.
  UrlFetchApp.fetch('https://web.push.apple.com', { muteHttpExceptions: true });
}

// P-256 signing, which Apps Script does not have built in. The editor rejects
// number literals like 1n, so big numbers are made with BigInt().
const B0 = BigInt(0);
const B1 = BigInt(1);
const B2 = BigInt(2);
const B3 = BigInt(3);
const EC = {
  p: BigInt('0xffffffff00000001000000000000000000000000ffffffffffffffffffffffff'),
  n: BigInt('0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551'),
  g: [BigInt('0x6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296'), BigInt('0x4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5')]
};
const mod = (a, m) => ((a % m) + m) % m;
function inv(a, m) {
  let [r0, r1, s0, s1] = [mod(a, m), m, B1, B0];
  while (r1) { const k = r0 / r1; [r0, r1, s0, s1] = [r1, r0 - k * r1, s1, s0 - k * s1]; }
  return mod(s0, m);
}
function ecAdd(a, b) {
  if (!a) return b;
  if (!b) return a;
  const p = EC.p;
  if (a[0] === b[0] && mod(a[1] + b[1], p) === B0) return null;
  const s = a[0] === b[0] ? mod((B3 * a[0] * a[0] - B3) * inv(B2 * a[1], p), p) : mod((b[1] - a[1]) * inv(b[0] - a[0], p), p);
  const x = mod(s * s - a[0] - b[0], p);
  return [x, mod(s * (a[0] - x) - a[1], p)];
}
function ecMul(k) {
  let r = null;
  for (let q = EC.g; k > B0; k >>= B1, q = ecAdd(q, q)) if (k & B1) r = ecAdd(r, q);
  return r;
}
const hex = s => Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s).map(b => ((b + 256) % 256).toString(16).padStart(2, '0')).join('');
const bytes32 = v => v.toString(16).padStart(64, '0').match(/../g).map(x => parseInt(x, 16));
const b64 = v => Utilities.base64EncodeWebSafe(typeof v === 'string' ? v : v.map(b => (b > 127 ? b - 256 : b))).replace(/=+$/, '');

function vapidHeader(endpoint, key) {
  const head = b64(JSON.stringify({ typ: 'JWT', alg: 'ES256' }));
  const body = b64(JSON.stringify({ aud: endpoint.match(/^https:\/\/[^\/]+/)[0], exp: Math.floor(Date.now() / 1000) + 12 * 3600, sub: 'https://cheim-byte.github.io/baby-log/' }));
  const text = head + '.' + body;
  const d = BigInt('0x' + key.d);
  const z = BigInt('0x' + hex(text));
  let r = B0;
  let s = B0;
  while (!r || !s) {
    const k = BigInt('0x' + hex(key.d + text + Utilities.getUuid() + Utilities.getUuid())) % (EC.n - B1) + B1;
    r = mod(ecMul(k)[0], EC.n);
    s = mod(inv(k, EC.n) * (z + r * d), EC.n);
  }
  return 'vapid t=' + text + '.' + b64(bytes32(r).concat(bytes32(s))) + ', k=' + key.pub;
}

// Only real notification services are ever contacted.
const PUSH_HOST = /^https:\/\/([a-z0-9-]+\.)*(push\.apple\.com|fcm\.googleapis\.com|push\.services\.mozilla\.com|notify\.windows\.com)\//;
const subKey = endpoint => 'sub:' + hex(String(endpoint)).slice(0, 32);
function eachSub(props, fn) {
  const all = props.getProperties();
  Object.keys(all).filter(k => k.indexOf('sub:') === 0).forEach(k => fn(k, JSON.parse(all[k])));
}

function sendPush(props, k, sub) {
  const key = JSON.parse(props.getProperty('vapid'));
  const code = UrlFetchApp.fetch(sub.endpoint, {
    method: 'post', muteHttpExceptions: true,
    headers: { Authorization: vapidHeader(sub.endpoint, key), TTL: '1800', Urgency: 'high', Topic: 'feed' }
  }).getResponseCode();
  if (code === 404 || code === 410) props.deleteProperty(k);
  return code;
}

// Remembers when the last feeding began, so the minute check stays quick.
function noteFeed(props, rows) {
  let every = 0;
  let last = null;
  rows.forEach(r => {
    if (!/"t":"(breast|bottle|cfg)"/.test(r[8])) return;
    let d;
    try { d = JSON.parse(r[8]); } catch (x) { return; }
    if (d.t === 'cfg') every = Number(d.feedEvery) || 0;
    else if (!d.del && (!last || d.at > last.at)) last = d;
  });
  props.setProperty('feed', JSON.stringify({ every: every, id: last ? last.id + ':' + last.at : '', at: last ? last.at : 0, busy: !!(last && last.run) }));
}

function feedCheck() {
  const props = PropertiesService.getScriptProperties();
  const now = Date.now();
  // One-minute tests, asked for by a single phone and sent only to it.
  eachSub(props, (k, sub) => {
    if (!sub.testAt || now < sub.testAt) return;
    delete sub.testAt;
    props.setProperty(k, JSON.stringify(sub));
    try { sendPush(props, k, sub); } catch (x) {}
  });
  const f = JSON.parse(props.getProperty('feed') || '{}');
  if (!f.every || !f.at || f.busy) return;
  const due = f.at + f.every * 60000;
  if (now < due || now > due + 3 * 3600000) return;
  eachSub(props, (k, sub) => {
    if (sub.sent === f.id || now < (sub.snooze || 0)) return;
    // Marked first, so a slow or failed send can never repeat every minute.
    props.setProperty(k, JSON.stringify(Object.assign(sub, { sent: f.id })));
    try { sendPush(props, k, sub); } catch (x) {}
  });
}

function alerts(props, person, req) {
  const k = subKey(req.endpoint);
  if (req.action === 'unsub') { props.deleteProperty(k); return { ok: true }; }
  if (!props.getProperty('vapid')) return { ok: false, error: 'noalerts' };
  const old = JSON.parse(props.getProperty(k) || 'null');
  if (req.action === 'sub') {
    if (!PUSH_HOST.test(String(req.endpoint)) || String(req.endpoint).length > 1500) return { ok: false, error: 'server' };
    const f = JSON.parse(props.getProperty('feed') || '{}');
    // Turning alerts on after a feeding is already overdue should not fire at once.
    const late = f.every && Date.now() > f.at + f.every * 60000;
    props.setProperty(k, JSON.stringify(Object.assign({ sent: late ? f.id : '' }, old, { endpoint: String(req.endpoint), name: String(person[0]) })));
    return { ok: true };
  }
  if (!old || !same(old.name, person[0])) return { ok: false, error: 'nosub' };
  if (req.action === 'snooze') {
    old.snooze = Date.now() + Math.min(120, Math.max(1, Number(req.min) || 15)) * 60000;
    old.sent = '';
    props.setProperty(k, JSON.stringify(old));
    return { ok: true };
  }
  if (req.min) {
    old.testAt = Date.now() + 60000;
    props.setProperty(k, JSON.stringify(old));
    return { ok: true };
  }
  const code = sendPush(props, k, old);
  return code >= 200 && code < 300 ? { ok: true } : { ok: false, error: 'send', code: code };
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const req = JSON.parse(e.postData.contents);
    const props = PropertiesService.getScriptProperties();
    const ss = SpreadsheetApp.openById(props.getProperty('SHEET_ID'));
    const pSheet = peopleSheet(ss);
    const pn = pSheet.getLastRow() - 1;
    const people = pn > 0 ? pSheet.getRange(2, 1, pn, PEOPLE.length).getValues() : [];
    const sheet = ss.getSheetByName('Log');

    if (req.action === 'people' || req.action === 'login') {
      const code = String(ss.getSheetByName('Setup').getRange('B1').getValue()).trim();
      if (!code || String(req.code) !== code) return reply({ ok: false, error: 'code' });
      if (req.action === 'login') return reply(login(pSheet, people, req, props));
      return reply({ ok: true, open: !people.some(r => r[0]), people: people.filter(r => r[0] && !isOff(r) && (r[2] || !r[5])).map(r => String(r[0])) });
    }

    const person = personFor(people, req.token);
    if (!person) return reply({ ok: false, error: 'auth' });
    if (req.action === 'logout') {
      const h = 't' + hash(req.token);
      person[3] = String(person[3]).split(' ').filter(x => x !== h).join(' ');
      pSheet.getRange(people.indexOf(person) + 2, 1, 1, PEOPLE.length).setValues([person]);
      return reply({ ok: true });
    }

    if (['sub', 'unsub', 'snooze', 'testpush'].indexOf(req.action) >= 0) return reply(alerts(props, person, req));

    const rSheet = rolesSheet(ss);
    const roles = readRoles(rSheet);
    if (['add', 'invite', 'active', 'role', 'setrole', 'saverole', 'delrole'].indexOf(req.action) >= 0) {
      const res = manage(pSheet, people, person, req, rSheet, roles);
      if (res.ok && req.action === 'active' && !req.on) eachSub(props, (k, s) => { if (same(s.name, res.name)) props.deleteProperty(k); });
      return reply(res);
    }
    const access = accessOf(people, roles, person);
    const me = String(person[0]);

    const n = sheet.getLastRow() - 1;
    const rows = n > 0 ? sheet.getRange(2, 1, n, HEAD.length).getValues() : [];
    const at = {};
    let rev = 0;
    rows.forEach((r, i) => { at[r[0]] = i; rev = Math.max(rev, Number(r[1]) || 0); });

    if (req.action === 'rename') return reply(rename(pSheet, people, person, sheet, rows, req, props));

    const tz = ss.getSpreadsheetTimeZone();
    const when = t => t ? Utilities.formatDate(new Date(Number(t)), tz, 'yyyy-MM-dd HH:mm') : '';
    const safe = v => { const s = String(v == null ? '' : v).slice(0, 500); return /^[=+\-@']/.test(s) ? "'" + s : s; };
    const fresh = [];
    const denied = [];
    let fed = false;
    (req.changes || []).slice(0, 200).forEach(c => {
      if (!c || !/^[a-z0-9]{1,40}$/.test(c.id)) return;
      const id = c.id;
      // The role decides what is kept. New entries always carry the signed-in name.
      let was = null;
      if (c.id in at) { try { was = JSON.parse(rows[at[c.id]][8]); } catch (x) {} }
      c = allowed(c, was, access, me);
      if (!c) { denied.push(id); return; }
      c.id = id;
      if (/^(breast|bottle|cfg)$/.test(c.t)) fed = true;
      const data = JSON.stringify(c);
      if (data.length > 5000) return;
      const row = [c.id, ++rev, safe(c.t), when(c.at), when(c.end), safe(c.sum), safe(c.by), c.del ? 'yes' : '', data];
      if (c.id in at) {
        rows[at[c.id]] = row;
        if (at[c.id] < n) sheet.getRange(at[c.id] + 2, 1, 1, HEAD.length).setValues([row]);
      } else {
        at[c.id] = rows.length;
        rows.push(row);
      }
    });
    for (let i = Math.max(n, 0); i < rows.length; i++) fresh.push(rows[i]);
    if (fresh.length) sheet.getRange(Math.max(n, 0) + 2, 1, fresh.length, HEAD.length).setValues(fresh);
    SpreadsheetApp.flush();

    const read = r => { try { return JSON.parse(r[8]); } catch (x) { return null; } };
    if (fed || !props.getProperty('feed')) noteFeed(props, rows);
    const vapid = JSON.parse(props.getProperty('vapid') || 'null');
    const info = { ok: true, push: vapid ? vapid.pub : undefined, you: me, can: access, role: isPrimary(people, person) ? 'Primary caregiver' : roleName(person), boss: isPrimary(people, person), denied: denied };
    if (info.boss) { info.team = team(people); info.roles = roles; }
    if (access.indexOf('d') >= 0) info.limited = people.filter(r => r[0] && !isOff(r) && accessOf(people, roles, r).indexOf('c') < 0).map(r => String(r[0]));
    info.people = people.map(r => String(r[0])).filter(Boolean);
    if (access.indexOf('h') < 0 || access.indexOf('c') < 0) {
      // Limited roles get their whole visible set each time, so anything no longer shared disappears.
      info.full = true;
      info.rev = 0;
      info.rows = rows.map(read).filter(d => d && !d.del && canSee(d, access, me)).map(d => {
        if (d.t === 'event') d.share = undefined;
        return d;
      });
      return reply(info);
    }
    const since = Number(req.since) || 0;
    info.rev = rev;
    info.rows = rows.filter(r => Number(r[1]) > since || denied.indexOf(r[0]) >= 0).map(read).filter(Boolean);
    return reply(info);
  } catch (err) {
    return reply({ ok: false, error: 'server' });
  } finally {
    lock.releaseLock();
  }
}

function reply(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
