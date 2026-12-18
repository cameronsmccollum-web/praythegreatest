/**
 * The Greatest: sign-ups, prayer groups and group emails.
 * Lives in a Google Sheet owned by praythegreatest@gmail.com.
 * Setup: paste into Extensions > Apps Script, run "setup" once, then
 * Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 */
const SITE = 'https://praythegreatest.com';
const SENDER_NAME = 'The Greatest';
const GROUP_COLS = ['Created', 'Code', 'Group name', 'Leader first', 'Leader last', 'Leader email', 'Leader phone', 'Day', 'Time', 'Time zone', 'Format', 'Location', 'Members'];
const MEMBER_COLS = ['Joined', 'First', 'Last', 'Email', 'Phone', 'Group code', 'Group name', 'Role'];

/* ---------- setup & menu ---------- */

function setup() {
  const ss = SpreadsheetApp.getActive();
  [['Groups', GROUP_COLS], ['Members', MEMBER_COLS]].forEach(function (t) {
    let sh = ss.getSheetByName(t[0]);
    if (!sh) sh = ss.insertSheet(t[0]);
    sh.getRange(1, 1, 1, t[1].length).setValues([t[1]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  const extra = ss.getSheetByName('Sheet1');
  if (extra && ss.getSheets().length > 2 && extra.getLastRow() === 0) ss.deleteSheet(extra);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('The Greatest')
    .addItem('Email a group…', 'openEmailPanel')
    .addToUi();
}

/* ---------- web endpoints ---------- */

function doGet(e) {
  const p = e.parameter || {};
  if (p.action === 'group') {
    const g = findGroup(p.code);
    if (!g) return json({ ok: false });
    return json({ ok: true, code: g.code, name: g.name, leader: g.leaderFirst, day: g.day, time: g.time, tz: g.tz, format: g.format });
  }
  return json({ ok: true });
}

function doPost(e) {
  const p = e.parameter || {};
  if (p.website) return json({ ok: true }); // spam trap
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (p.action === 'createGroup') return json(createGroup(p));
    if (p.action === 'join') return json(join(p));
    return json({ ok: false, error: 'unknown action' });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- actions ---------- */

function createGroup(p) {
  const f = clean(p, ['first', 'last', 'email', 'phone', 'groupName', 'day', 'time', 'tz', 'format', 'location']);
  if (!f.first || !f.groupName || !validEmail(f.email)) return { ok: false, error: 'missing fields' };
  const wanted = String(p.code || '').toUpperCase();
  const code = /^[ABCDEFGHJKMNPQRSTUVWXYZ2-9]{6}$/.test(wanted) && !findGroup(wanted) ? wanted : newCode();
  const now = new Date();
  addRow('Groups', [now, code, f.groupName, f.first, f.last, f.email, f.phone, f.day, f.time, f.tz, f.format, f.location, 1]);
  addRow('Members', [now, f.first, f.last, f.email, f.phone, code, f.groupName, 'Leader']);
  const link = SITE + '/?g=' + code;
  leaderEmail(f, code, link);
  return { ok: true, code: code, link: link };
}

function join(p) {
  const f = clean(p, ['first', 'last', 'email', 'phone', 'group']);
  if (!f.first || !validEmail(f.email)) return { ok: false, error: 'missing fields' };
  const g = f.group ? findGroup(f.group) : null;
  const code = g ? g.code : '';
  const members = sheet('Members');
  const rows = members.getDataRange().getValues();
  const dupe = rows.some(function (r, i) {
    return i > 0 && String(r[3]).toLowerCase() === f.email.toLowerCase() && String(r[5]) === code;
  });
  if (!dupe) {
    addRow('Members', [new Date(), f.first, f.last, f.email, f.phone, code, g ? g.name : '', 'Member']);
    if (g) sheet('Groups').getRange(g.row, GROUP_COLS.indexOf('Members') + 1).setValue(Number(g.members || 0) + 1);
    memberEmail(f, g);
    if (g) leaderNotice(f, g);
  }
  return { ok: true, group: g ? g.name : '' };
}

/* ---------- emails ---------- */

function leaderEmail(f, code, link) {
  const invite = inviteLink(f.first, link, f.groupName);
  const when = meetLine(f.day, f.time, f.tz, f.format, f.location);
  const P = [
    'Thank you for stepping up to lead <strong>' + esc(f.groupName) + '</strong>! We believe God does something special when His people pray together.',
    '<strong>Your group’s invite link</strong><br>Anyone who signs up through this link joins your group:<br><a href="' + link + '" style="color:#C9362D;font-weight:bold">' + link + '</a>',
    'The easiest way to share it: <a href="' + invite + '" style="color:#C9362D;font-weight:bold">invite your people by email</a>, or copy the link into a text or group chat.',
    (when ? '<strong>Your group:</strong> ' + esc(when) + '<br>' : '') + 'We’ll reach out soon with everything you need to lead well.',
    '<em>“For where two or three are gathered in my name, there am I among them.”</em> (Matthew 18:20, ESV)',
    'What might God do in our generation? Let’s find out!',
    signoff()
  ];
  send(f.email, 'Your prayer group is ready: ' + f.groupName, f.first, P, ' (send them the link above)');
}

function memberEmail(f, g) {
  const link = g ? SITE + '/?g=' + g.code : SITE;
  const invite = inviteLink(f.first, link, g ? g.name : '');
  const P = ['Thank you for joining <strong>The Greatest</strong>, a prayer movement to protect children and the most vulnerable among us.'];
  if (g) {
    const when = meetLine(g.day, g.time, g.tz, g.format, '');
    P.push('You’ve joined <strong>' + esc(g.name) + '</strong>, led by ' + esc(g.leaderFirst) + '.' + (when ? ' Your group meets ' + esc(when) + '.' : '') + ' ' + esc(g.leaderFirst) + ' will be in touch with details.');
  }
  P.push(
    'In 2027, we are rallying churches, ministries, families, and believers across the world to pray and fast together once a week on behalf of children who are being trafficked and exploited, asking God to protect, rescue, and restore them.',
    'We believe the Lord is leading us to pray <em>together</em>. In Matthew 18, Jesus says: “Again I say to you, if two of you agree on earth about anything they ask, it will be done for them by my Father in heaven. For where two or three are gathered in my name, there am I among them.” (Matthew 18:19–20, ESV)',
    'What a promise!',
    '<strong>So, what’s next?</strong>',
    'We’ll reach out soon with more details. For now, think about who else you’d love to pray with, whether that’s friends, family, or your church. Then <a href="' + invite + '" style="color:#C9362D;font-weight:bold">invite them to join you</a> so they can sign up too.',
    '<em>“If my people who are called by my name humble themselves, and pray and seek my face and turn from their wicked ways, then I will hear from heaven and will forgive their sin and heal their land.”</em> (2 Chronicles 7:14, ESV)',
    'What might God do in our generation? Let’s find out!',
    signoff()
  );
  send(f.email, 'You’re in: praying and fasting for children in 2027', f.first, P, ' (just forward them this email)');
}

function leaderNotice(f, g) {
  if (!validEmail(g.leaderEmail)) return;
  const roster = sheet('Members').getDataRange().getValues().slice(1).filter(function (r) { return String(r[5]) === g.code; });
  const name = (f.first + ' ' + f.last).trim();
  const P = [
    'Good news: <strong>' + esc(name) + '</strong> just joined <strong>' + esc(g.name) + '</strong>.',
    'Email: <a href="mailto:' + esc(f.email) + '" style="color:#C9362D">' + esc(f.email) + '</a>' + (f.phone ? '<br>Phone: ' + esc(f.phone) : ''),
    '<strong>Your group so far (' + roster.length + '):</strong><br>' + roster.map(function (r) {
      return esc((r[1] + ' ' + r[2]).trim()) + ' · ' + esc(r[3]) + (r[4] ? ' · ' + esc(r[4]) : '') + (r[7] === 'Leader' ? ' (you)' : '');
    }).join('<br>'),
    (function () {
      const others = roster.filter(function (r) { return r[7] !== 'Leader' && validEmail(String(r[3])); }).map(function (r) { return String(r[3]); });
      if (!others.length) return '';
      return '<a href="mailto:' + others.map(function (e) { return e.replace(/[^A-Za-z0-9.!#$%&*+\/=?^_`{|}~@-]/g, ''); }).join(',') + '?subject=' + encodeURIComponent(g.name + ': praying together') +
        '" style="display:inline-block;background:#C9362D;color:#ffffff;text-decoration:none;font-weight:bold;padding:10px 20px;border-radius:999px">Email your whole group</a>';
    })(),
    'Keep sharing your invite link: <a href="' + SITE + '/?g=' + g.code + '" style="color:#C9362D">' + SITE.replace('https://', '') + '/?g=' + g.code + '</a>',
    signoff()
  ].filter(Boolean);
  send(g.leaderEmail, 'New member in ' + g.name + ': ' + name, g.leaderFirst, P);
}

function inviteLink(first, link, groupName) {
  const body = 'Hi,\n\n' +
    'I just joined The Greatest, a movement of believers praying and fasting every week, together, for an entire year on behalf of children who are being trafficked and exploited.\n\n' +
    'Jesus promised, "where two or three are gathered in my name, there am I among them." Would you be one of my two or three and pray with me once a week in 2027?\n\n' +
    (groupName ? 'Join our group, ' + groupName + ', here: ' : 'You can join here: ') + link + '\n\n' + first;
  return 'mailto:?subject=' + encodeURIComponent('Will you pray with me in 2027?') + '&body=' + encodeURIComponent(body);
}

function signoff() {
  return 'Grateful to stand with you,<br><strong>The Greatest</strong><br><a href="' + SITE + '" style="color:#C9362D">praythegreatest.com</a>';
}

function send(to, subject, first, paragraphs, inviteNote) {
  const hi = first ? 'Hi ' + first + ',' : 'Hi there,';
  const html = '<div style="font-family:Georgia,serif;font-size:16px;line-height:1.6;color:#181818;max-width:560px"><p>' + esc(hi) + '</p>' +
    paragraphs.map(function (p) { return '<p>' + p + '</p>'; }).join('') + '</div>';
  const plain = [hi].concat(paragraphs.map(function (p) {
    return p.replace(/<a href="mailto:[^"]*"[^>]*>([^<]*)<\/a>/g, '$1' + (inviteNote || ''))
            .replace(/<br>/g, '\n').replace(/<[^>]+>/g, '');
  })).join('\n\n');
  MailApp.sendEmail({ to: to, subject: subject, body: plain, htmlBody: html, name: SENDER_NAME });
}

/* ---------- "Email a group" panel in the sheet ---------- */

function openEmailPanel() {
  const groups = readGroups();
  const opts = ['<option value="*ALL">Everyone who has signed up</option>', '<option value="*LEADERS">All group leaders</option>', '<option value="*NOGROUP">People not in a group yet</option>']
    .concat(groups.map(function (g) { return '<option value="' + esc(g.code) + '">' + esc(g.name) + ' (' + esc(g.code) + ', led by ' + esc(g.leaderFirst) + ')</option>'; }));
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;font-size:13px">' +
    '<p><b>Send to</b><br><select id="to" style="width:100%">' + opts.join('') + '</select></p>' +
    '<p><b>Subject</b><br><input id="subject" style="width:100%"></p>' +
    '<p><b>Message</b><br><textarea id="body" rows="12" style="width:100%"></textarea><br>' +
    '<span style="color:#666">Each email starts with “Hi [first name],” automatically.</span></p>' +
    '<button onclick="go()" style="background:#C9362D;color:#fff;border:0;padding:8px 16px;border-radius:16px">Send</button>' +
    '<p id="out"></p></div>' +
    '<script>function go(){var t=document.getElementById("to").value,s=document.getElementById("subject").value,b=document.getElementById("body").value;' +
    'if(!s||!b){document.getElementById("out").textContent="Add a subject and message.";return;}' +
    'document.getElementById("out").textContent="Sending…";' +
    'google.script.run.withSuccessHandler(function(r){document.getElementById("out").textContent=r;}).withFailureHandler(function(e){document.getElementById("out").textContent=e.message;}).sendToGroup(t,s,b);}</script>'
  ).setTitle('Email a group');
  SpreadsheetApp.getUi().showSidebar(html);
}

function sendToGroup(target, subject, body) {
  const rows = sheet('Members').getDataRange().getValues().slice(1);
  const seen = {};
  const list = rows.filter(function (r) {
    const email = String(r[3]).toLowerCase();
    let ok = target === '*ALL' || (target === '*LEADERS' && r[7] === 'Leader') || (target === '*NOGROUP' && !r[5]) || r[5] === target;
    if (!ok || seen[email]) return false;
    seen[email] = true;
    return true;
  });
  if (!list.length) return 'Nobody to send to.';
  const left = MailApp.getRemainingDailyQuota();
  if (list.length > left) return 'Not sent: that is ' + list.length + ' people, but Gmail only allows ' + left + ' more emails today. Try again tomorrow.';
  const paragraphs = String(body).split(/\n\s*\n/).map(function (p) { return esc(p).replace(/\n/g, '<br>'); });
  list.forEach(function (r) { send(r[3], subject, r[1], paragraphs.concat([signoff()])); });
  return 'Sent to ' + list.length + (list.length === 1 ? ' person.' : ' people.');
}

/* ---------- helpers ---------- */

function sheet(name) { return SpreadsheetApp.getActive().getSheetByName(name); }

// Text goes in as plain text, so Sheets never turns it into a formula, number or date.
function addRow(name, values) {
  sheet(name).appendRow(values.map(function (v) { return typeof v === 'string' && v !== '' ? "'" + v : v; }));
}

function readGroups() {
  const v = sheet('Groups').getDataRange().getValues();
  return v.slice(1).map(function (r, i) {
    return { row: i + 2, code: String(r[1]), name: r[2], leaderFirst: r[3], day: r[7], time: r[8], tz: r[9], format: r[10], members: r[12], leaderEmail: r[5] };
  }).filter(function (g) { return g.code; });
}

function findGroup(code) {
  code = String(code || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  if (!code) return null;
  return readGroups().filter(function (g) { return g.code === code; })[0] || null;
}

function newCode() {
  const A = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
  const used = {};
  readGroups().forEach(function (g) { used[g.code] = 1; });
  let c;
  do { c = ''; for (let i = 0; i < 6; i++) c += A.charAt(Math.floor(Math.random() * A.length)); } while (used[c]);
  return c;
}

function meetLine(day, time, tz, format, location) {
  const parts = [];
  if (day) parts.push(day + 's');
  if (time) parts.push('at ' + niceTime(time) + (tz ? ' ' + tz : ''));
  let s = parts.join(' ');
  if (format) s += (s ? ', ' : '') + String(format).toLowerCase();
  if (location) s += ' in ' + location;
  return s;
}

function niceTime(t) {
  const m = String(t).match(/^(\d{1,2}):(\d{2})/);
  if (!m) return String(t);
  let h = Number(m[1]);
  const ap = h >= 12 ? 'PM' : 'AM';
  h = h % 12 || 12;
  return h + ':' + m[2] + ' ' + ap;
}

function clean(p, keys) {
  const o = {};
  keys.forEach(function (k) {
    let v = String(p[k] || '').trim().slice(0, 200);
    o[k] = v;
  });
  return o;
}

function validEmail(e) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e || ''); }

function esc(s) {
  return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; });
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
