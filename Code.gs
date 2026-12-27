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

  Logins: each person opens the invite link, picks a name and a 4-digit PIN.
  - Remove someone: type no in the Active column of the People tab,
    and change the family code in the Setup tab (cell B1) so they can't rejoin.
  - Forgotten PIN: clear that person's PIN cell. The next PIN they enter is kept.
  - Rename someone: use Settings > Change a name in the app, so their old
    entries change too.
  - Changing the family code does not sign out people who are already in.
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

const PEOPLE = ['name', 'active', 'pin (scrambled)', 'sign-ins'];

function peopleSheet(ss) {
  let p = ss.getSheetByName('People');
  if (!p) {
    p = ss.insertSheet('People');
    p.appendRow(PEOPLE);
    p.setFrozenRows(1);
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

function login(sheet, people, req, props) {
  const name = String(req.name || '').trim().replace(/^[=+\-@']+/, '').slice(0, 40);
  if (!name) return { ok: false, error: 'name' };
  if (!/^\d{4}$/.test(String(req.pin))) return { ok: false, error: 'pin' };
  let i = people.findIndex(r => String(r[0]).trim().toLowerCase() === name.toLowerCase());
  if (req.isNew && i >= 0) return { ok: false, error: 'taken' };
  if (!req.isNew && i < 0) return { ok: false, error: 'name' };
  if (i < 0) {
    i = people.length;
    people.push([name, 'yes', '', '']);
  }
  const row = people[i];
  if (isOff(row)) return { ok: false, error: 'removed' };

  const key = 'tries:' + name.toLowerCase();
  const tries = JSON.parse(props.getProperty(key) || '{"n":0,"t":0}');
  if (Date.now() - tries.t > 15 * 60000) tries.n = 0;
  if (tries.n >= 5) return { ok: false, error: 'locked' };
  if (row[2]) {
    const parts = String(row[2]).split('.');
    if (hash(parts[0] + req.pin) !== parts.slice(1).join('.')) {
      props.setProperty(key, JSON.stringify({ n: tries.n + 1, t: Date.now() }));
      return { ok: false, error: 'pin' };
    }
  } else {
    const salt = 's' + Utilities.getUuid().replace(/-/g, '');
    row[2] = salt + '.' + hash(salt + req.pin);
  }
  props.deleteProperty(key);
  const token = Utilities.getUuid() + Utilities.getUuid();
  // The newest five phones per person stay signed in.
  row[3] = String(row[3]).split(' ').filter(Boolean).concat('t' + hash(token)).slice(-5).join(' ');
  sheet.getRange(i + 2, 1, 1, PEOPLE.length).setValues([row]);
  return { ok: true, token: token, name: String(row[0]) };
}

// Renames a person and every entry they logged. People can rename themselves.
// The first person in the People tab can rename anyone, including an old name
// that is only left on entries because the People tab was edited by hand.
function rename(pSheet, people, person, sheet, rows, req, props) {
  const same = (a, b) => String(a).trim().toLowerCase() === String(b).trim().toLowerCase();
  const boss = person === people[0];
  const from = String(req.from || person[0]).trim();
  const to = String(req.to || '').trim().replace(/^[=+\-@']+/, '').slice(0, 40);
  if (!to) return { ok: false, error: 'name' };
  const target = people.find(r => same(r[0], from));
  if (target !== person && !boss) return { ok: false, error: 'notyou' };
  if (target && people.some(r => r !== target && same(r[0], to))) return { ok: false, error: 'taken' };
  let rev = rows.reduce((m, r) => Math.max(m, Number(r[1]) || 0), 0);
  let count = 0;
  rows.forEach(r => {
    try {
      const d = JSON.parse(r[8]);
      if (!same(d.by || '', from)) return;
      d.by = to;
      r[8] = JSON.stringify(d);
      r[6] = to;
      r[1] = ++rev;
      if (!d.del && d.t !== 'cfg') count++;
    } catch (x) {}
  });
  // Only these three columns are rewritten, so typed details are left alone.
  if (rows.length) [1, 6, 8].forEach(c => sheet.getRange(2, c + 1, rows.length, 1).setValues(rows.map(r => [r[c]])));
  if (target) {
    props.deleteProperty('tries:' + String(target[0]).trim().toLowerCase());
    target[0] = to;
    pSheet.getRange(people.indexOf(target) + 2, 1).setValue(to);
  }
  SpreadsheetApp.flush();
  return { ok: true, count: count, name: String(person[0]) };
}

function doGet() {
  return ContentService.createTextOutput('Baby log storage is running.');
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
      return reply({ ok: true, people: people.filter(r => r[0] && !isOff(r)).map(r => String(r[0])) });
    }

    const person = personFor(people, req.token);
    if (!person) return reply({ ok: false, error: 'auth' });
    if (req.action === 'logout') {
      const h = 't' + hash(req.token);
      person[3] = String(person[3]).split(' ').filter(x => x !== h).join(' ');
      pSheet.getRange(people.indexOf(person) + 2, 1, 1, PEOPLE.length).setValues([person]);
      return reply({ ok: true });
    }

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
    (req.changes || []).slice(0, 200).forEach(c => {
      if (!c || !/^[a-z0-9]{1,40}$/.test(c.id)) return;
      // New entries carry the signed-in name. Edits keep the original name.
      if (c.id in at) { try { c.by = JSON.parse(rows[at[c.id]][8]).by; } catch (x) {} } else c.by = String(person[0]);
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

    const since = Number(req.since) || 0;
    const out = rows.filter(r => Number(r[1]) > since).map(r => { try { return JSON.parse(r[8]); } catch (x) { return null; } }).filter(Boolean);
    return reply({ ok: true, rev: rev, rows: out, you: String(person[0]), boss: person === people[0], people: people.map(r => String(r[0])).filter(Boolean) });
  } catch (err) {
    return reply({ ok: false, error: 'server' });
  } finally {
    lock.releaseLock();
  }
}

function reply(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
