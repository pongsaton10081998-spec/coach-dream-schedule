/**
 * Coach Dream · ตารางนัดเทรน (แอปแยก ไม่ผูกกับรหัส PT / LINE OA)
 * ผูกกับไฟล์ Google Sheet "ตารางเวลาเทรน โค้ชดรีม" (ส่วนขยาย › Apps Script)
 * ลูกเทรนเข้าด้วยลิงก์ส่วนตัว (แท็บ ยืนยันนัด คอลัมน์ G–H) · โค้ชเข้าด้วยลิงก์โค้ช
 */
const TOKEN_COL = 7, LINK_COL = 8;   // G = Token, H = ลิงก์ตารางนัด

function onOpen() {
  SpreadsheetApp.getUi().createMenu('ตารางนัด App')
    .addItem('1) ตั้งลิงก์ระบบ (Web app + GitHub Pages)', 'setupLinks')
    .addItem('2) สร้างลิงก์ให้ลูกเทรนทุกคน', 'makeClientLinks')
    .addItem('3) ลิงก์ตารางนัด · โค้ช', 'showCoachApptLink')
    .addItem('4) ตั้งอีเมลรับแจ้งเตือน + ส่งทดสอบ', 'setupEmail')
    .addSeparator()
    .addItem('เปลี่ยนลิงก์โค้ช (ลิงก์เก่าใช้ไม่ได้)', 'resetCoachApptLink')
    .addItem('เปลี่ยนลิงก์ลูกเทรนที่เลือก (แถวที่เลือก)', 'resetClientLink')
    .addToUi();
}

function props_() { return PropertiesService.getScriptProperties(); }
function prop_(k) { return props_().getProperty(k) || ''; }
function newToken_() { return Utilities.getUuid().replace(/-/g, ''); }
function appUrl_() { return prop_('APP_URL'); }

function doGet() { return ContentService.createTextOutput('Coach Dream schedule API is running'); }
function doPost(e) {
  let out;
  try {
    const body = JSON.parse((e.postData && e.postData.contents) || '{}');
    const fn = { getAppt: getAppt, requestLeave: requestLeave, requestMove: requestMove, coachDecide: coachDecide, coachConfirm: coachConfirm }[body.fn];
    if (!fn) throw new Error('ไม่รู้จักคำสั่ง');
    out = { ok: true, data: fn.apply(null, Array.isArray(body.args) ? body.args : []) };
  } catch (err) { out = { ok: false, error: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function setupLinks() {
  const ui = SpreadsheetApp.getUi();
  const a = ui.prompt('ลิงก์ Web app', 'วางลิงก์ที่ได้จาก Deploy › Web app (ลงท้ายด้วย /exec)', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  const exec = a.getResponseText().trim();
  if (!/^https:\/\/script\.google\.com\/.+\/exec$/.test(exec)) return ui.alert('ลิงก์ต้องขึ้นต้น https://script.google.com และลงท้ายด้วย /exec');
  props_().setProperty('APP_URL', exec);
  const b = ui.prompt('ลิงก์หน้าแอป', 'วางลิงก์ GitHub Pages เช่น https://ชื่อบัญชี.github.io/coach-dream-schedule/', ui.ButtonSet.OK_CANCEL);
  if (b.getSelectedButton() === ui.Button.OK && /^https:\/\//.test(b.getResponseText().trim())) props_().setProperty('PAGE_URL', b.getResponseText().trim());
  ui.alert('ตั้งค่าเรียบร้อย · ถัดไปทำเมนู 2) สร้างลิงก์ให้ลูกเทรน');
}

function makeClientLinks() {
  const ui = SpreadsheetApp.getUi();
  if (!appUrl_()) return ui.alert('ทำเมนู 1) ก่อน');
  const sh = schedSS_().getSheetByName(SCH.CONFIRM); if (!sh) return ui.alert('ไม่พบแท็บ ' + SCH.CONFIRM);
  sh.getRange(5, TOKEN_COL, 1, 2).setValues([['Token (อย่าแก้)', 'ลิงก์ตารางนัด']]).setFontWeight('bold');
  const n = Math.max(sh.getLastRow() - 5, 0); if (!n) return ui.alert('ยังไม่มีรายชื่อลูกเทรน');
  const v = sh.getRange(6, 1, n, LINK_COL).getValues(); let made = 0;
  const out = v.map(r => {
    if (!r[0]) return [r[TOKEN_COL - 1], r[LINK_COL - 1]];
    let t = String(r[TOKEN_COL - 1]).trim(); if (!/^[a-f0-9]{32}$/.test(t)) { t = newToken_(); made++; }
    return [t, apptUrl_(t)];
  });
  sh.getRange(6, TOKEN_COL, n, 2).setValues(out);
  ui.alert('สร้างลิงก์ใหม่ ' + made + ' คน · ลิงก์อยู่คอลัมน์ H ก๊อปส่งให้ลูกเทรนครั้งเดียว แล้วให้กด "เพิ่มไปยังหน้าจอหลัก"');
}

function resetClientLink() {
  const sh = SpreadsheetApp.getActiveSheet(), ui = SpreadsheetApp.getUi();
  if (sh.getName() !== SCH.CONFIRM) return ui.alert('ไปที่แท็บ ' + SCH.CONFIRM + ' แล้วคลิกแถวของลูกเทรนก่อน');
  const r = sh.getActiveRange().getRow(); if (r < 6 || !sh.getRange(r, 1).getValue()) return ui.alert('เลือกแถวของลูกเทรน');
  const t = newToken_(); sh.getRange(r, TOKEN_COL, 1, 2).setValues([[t, apptUrl_(t)]]);
  ui.alert('เปลี่ยนลิงก์ของ ' + sh.getRange(r, 1).getValue() + ' แล้ว · ลิงก์เก่าใช้ไม่ได้ทันที');
}


// แจ้งโค้ชทางอีเมล (ค่าเริ่มต้น = อีเมลเจ้าของไฟล์ · เปลี่ยนได้ที่เมนู 4)
function coachEmail_() { return prop_('COACH_EMAIL') || Session.getEffectiveUser().getEmail(); }
function notify_(text) {
  const lines = String(text).split('\n'), subject = 'ตารางนัดเทรน · ' + lines[0];
  const esc = x => String(x).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const body = lines.map(l => {
    const m = l.match(/^(.*?)(https:\/\/\S+)$/);
    return m ? '<p style="margin:18px 0 0"><a href="' + esc(m[2]) + '" style="background:#D4AF37;color:#0B0B0B;text-decoration:none;font-weight:bold;padding:12px 20px;border-radius:10px;display:inline-block">เปิดตารางนัด</a></p>'
             : '<div style="margin:4px 0">' + esc(l) + '</div>';
  }).join('');
  try {
    MailApp.sendEmail({ to: coachEmail_(), subject: subject, body: text, name: 'Coach Dream · ตารางนัด',
      htmlBody: '<div style="font-family:sans-serif;font-size:15px;color:#111;max-width:480px"><div style="color:#B8901A;font-size:12px;letter-spacing:2px;font-weight:bold">COACH DREAM · SCHEDULE</div><h2 style="margin:6px 0 10px">' + esc(lines[0]) + '</h2>' + body.replace(/^<div[^>]*>[^<]*<\/div>/, '') + '</div>' });
  } catch (e) { console.error('ส่งอีเมลไม่สำเร็จ: ' + e); }
}

function setupEmail() {
  const ui = SpreadsheetApp.getUi();
  const a = ui.prompt('อีเมลรับแจ้งเตือน', 'อีเมลที่จะรับแจ้งลา / ขอเลื่อนนัด (เว้นว่าง = ' + Session.getEffectiveUser().getEmail() + ')', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  const em = a.getResponseText().trim();
  if (em && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(em)) return ui.alert('อีเมลไม่ถูกต้อง');
  if (em) props_().setProperty('COACH_EMAIL', em); else props_().deleteProperty('COACH_EMAIL');
  notify_('ทดสอบแจ้งเตือน ✓\nถ้าได้รับอีเมลนี้ แปลว่าระบบส่งแจ้งเตือนได้แล้ว\nเปิดแอป: ' + (coachApptUrl_() || ''));
  ui.alert('ส่งอีเมลทดสอบไปที่ ' + coachEmail_() + ' แล้ว · ถ้าไม่เห็นใน กล่องจดหมาย ให้ดูใน สแปม/โปรโมชัน');
}

// ═════════ ตารางนัดเทรน PT (ดึงจาก Sheet "ตารางเวลาเทรน โค้ชดรีม") ═════════
const SCH = { TABLE: 'ตารางเทรน', CONFIRM: 'ยืนยันนัด', LEAVE: 'ลาเทรน', MOVE: 'ขอเลื่อนนัด' };
const MOVE_HEAD = ['เวลาที่ขอ', 'ชื่อลูกเทรน', 'นัดเดิม · วันที่', 'นัดเดิม · เวลา', 'ขอย้ายไป · วันที่', 'ขอย้ายไป · เวลา', 'เหตุผล', 'สถานะ', 'หมายเหตุ'];
const MV = { WAIT: 'รอโค้ชอนุมัติ', OK: 'อนุมัติแล้ว', NO: 'ไม่อนุมัติ' };
const TH_DOW = ['อา.', 'จ.', 'อ.', 'พ.', 'พฤ.', 'ศ.', 'ส.'];

function schedSS_() { return SpreadsheetApp.openById(prop_('SS_ID') || SpreadsheetApp.getActive().getId()); }
function tz_() { return Session.getScriptTimeZone() || 'Asia/Bangkok'; }
function ymd_(d) { return Utilities.formatDate(d, tz_(), 'yyyy-MM-dd'); }
function dm_(d) { return Utilities.formatDate(d, tz_(), 'd/M'); }
function nickKey_(s) { return String(s || '').replace(/^คุณ\s*/, '').replace(/\s+/g, '').toLowerCase(); }
function splitNames_(s) { return String(s || '').split(/[,，、]/).map(x => x.trim()).filter(Boolean); }
function slotStart_(date, time) {
  const m = String(time).match(/^(\d{1,2})[.:](\d{2})/); if (!m) return null;
  const d = new Date(date.getTime()); d.setHours(Number(m[1]), Number(m[2]), 0, 0); return d;
}

// อ่านตารางสัปดาห์นี้: days[] + slots[] (ข้ามแถวพักกลางวัน)
function loadSched_() {
  const ss = schedSS_();
  const sh = ss.getSheetByName(SCH.TABLE); if (!sh) throw new Error('ไม่พบแท็บ ' + SCH.TABLE);
  const v = sh.getRange(1, 1, Math.min(sh.getLastRow(), 60), 9).getValues();
  const hr = v.findIndex(r => String(r[0]).trim() === 'เวลา'); if (hr < 0) throw new Error('ไม่พบแถวหัวตาราง "เวลา"');
  const dr = hr + 1, today = ymd_(new Date());
  const days = [];
  for (let c = 1; c <= 7; c++) {
    const d = v[dr][c];
    if (!(d instanceof Date)) continue;
    days.push({ col: c, name: String(v[hr][c]).trim(), date: d, ymd: ymd_(d), dow: TH_DOW[d.getDay()], dm: dm_(d), today: ymd_(d) === today });
  }
  const slots = [];
  for (let r = dr + 1; r < v.length; r++) {
    const t = String(v[r][0]).trim();
    if (!/^\d{1,2}[.:]\d{2}\s*-\s*\d{1,2}[.:]\d{2}$/.test(t)) { if (slots.length) break; continue; }
    if (/พัก/.test(String(v[r][1]))) continue;
    slots.push({ row: r + 1, time: t, cells: days.map(d => {
      const raw = String(v[r][d.col]).trim();
      return { col: d.col + 1, raw: raw, free: raw === 'ว่าง', names: raw === 'ว่าง' ? [] : splitNames_(raw) };
    }) });
  }
  return { ss: ss, sh: sh, days: days, slots: slots };
}

function leaves_(ss) {
  const sh = ss.getSheetByName(SCH.LEAVE); const out = {};
  if (!sh || sh.getLastRow() < 5) return out;
  sh.getRange(5, 1, sh.getLastRow() - 4, 8).getValues().forEach(r => {
    if (!(r[0] instanceof Date) || !r[1]) return;
    splitNames_(r[2]).forEach(n => { out[ymd_(r[0]) + '|' + String(r[1]).trim() + '|' + nickKey_(n)] = { type: String(r[3]), status: String(r[7]) }; });
  });
  return out;
}

function moveSheet_(ss) {
  let sh = ss.getSheetByName(SCH.MOVE);
  if (!sh) {
    sh = ss.insertSheet(SCH.MOVE);
    sh.getRange(1, 1, 1, MOVE_HEAD.length).setValues([MOVE_HEAD]).setBackground('#111111').setFontColor('#D4AF37').setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange(2, 8, sh.getMaxRows() - 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList([MV.WAIT, MV.OK, MV.NO], true).build());
    [130, 110, 110, 100, 110, 100, 200, 120, 160].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  }
  return sh;
}

function moveReqs_(ss) {
  const sh = ss.getSheetByName(SCH.MOVE); if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues().map((r, i) => ({
    row: i + 2, at: r[0] instanceof Date ? r[0].getTime() : 0, name: String(r[1]).trim(),
    fromYmd: r[2] instanceof Date ? ymd_(r[2]) : '', fromTime: String(r[3]).trim(),
    toYmd: r[4] instanceof Date ? ymd_(r[4]) : '', toTime: String(r[5]).trim(),
    reason: String(r[6]), status: String(r[7]).trim()
  })).filter(x => x.name);
}

function confirmStatus_(ss) {
  const sh = ss.getSheetByName(SCH.CONFIRM); const out = {};
  if (!sh || sh.getLastRow() < 6) return out;
  sh.getRange(6, 1, sh.getLastRow() - 5, 4).getValues().forEach((r, i) => { if (r[0]) out[nickKey_(r[0])] = { row: i + 6, status: String(r[3]).trim() }; });
  return out;
}

function dayOf_(S, ymd) { return S.days.find(d => d.ymd === ymd); }
function label_(day, time) { return day.dow + ' ' + day.dm + ' · ' + time; }

// ผู้ใช้: โค้ช (token พิเศษ) หรือ ลูกเทรน (token ในแท็บ ยืนยันนัด คอลัมน์ G)
function apptUser_(token) {
  if (!/^[a-f0-9]{32}$/.test(String(token))) throw new Error('ลิงก์ไม่ถูกต้อง');
  if (token === prop_('COACH_APP_TOKEN')) return { role: 'coach', name: 'โค้ชดรีม' };
  const sh = schedSS_().getSheetByName(SCH.CONFIRM);
  if (sh && sh.getLastRow() >= 6) {
    const v = sh.getRange(6, 1, sh.getLastRow() - 5, TOKEN_COL).getValues();
    for (const r of v) if (String(r[TOKEN_COL - 1]).trim() === token && r[0]) return { role: 'pt', name: String(r[0]).trim(), key: nickKey_(r[0]) };
  }
  throw new Error('ลิงก์นี้ใช้ไม่ได้แล้ว ขอลิงก์ใหม่จากโค้ชได้เลยครับ');
}

function getAppt(token) {
  const u = apptUser_(token);
  const S = loadSched_(), L = leaves_(S.ss), now = new Date();
  const reqs = moveReqs_(S.ss);
  const days = S.days.map(d => ({ ymd: d.ymd, dow: d.dow, dm: d.dm, name: d.name, today: d.today }));
  const cellInfo = (d, s, ci) => {
    const c = s.cells[ci], start = slotStart_(d.date, s.time);
    return { ymd: d.ymd, time: s.time, label: label_(d, s.time), past: !start || start <= now, free: c.free, raw: c.raw,
      names: c.names.map(n => ({ n: n, leave: !!L[d.ymd + '|' + s.time + '|' + nickKey_(n)] })) };
  };

  if (u.role === 'coach') {
    const conf = confirmStatus_(S.ss);
    const grid = S.days.map((d, di) => ({ ymd: d.ymd, slots: S.slots.map(s => {
      const x = cellInfo(d, s, di);
      x.names.forEach(o => { const c = conf[nickKey_(o.n)]; o.ok = !!c && c.status === 'ยืนยันแล้ว'; o.st = c ? c.status : ''; o.known = !!c; });
      return x;
    }) }));
    const pending = reqs.filter(q => q.status === MV.WAIT).map(q => {
      const fd = dayOf_(S, q.fromYmd), td = dayOf_(S, q.toYmd);
      return { row: q.row, name: q.name, reason: q.reason,
        from: fd ? label_(fd, q.fromTime) : q.fromYmd + ' · ' + q.fromTime, to: td ? label_(td, q.toTime) : q.toYmd + ' · ' + q.toTime };
    });
    let total = 0, free = 0;
    grid.forEach(g => g.slots.forEach(s => { total += s.names.length; if (s.free) free++; }));
    return { role: 'coach', name: u.name, days: days, grid: grid, pending: pending, total: total, free: free };
  }

  const mine = [], open = [];
  S.days.forEach((d, di) => S.slots.forEach(s => {
    const x = cellInfo(d, s, di);
    if (x.names.some(o => nickKey_(o.n) === u.key)) {
      x.leave = x.names.some(o => nickKey_(o.n) === u.key && o.leave);
      x.with = x.names.filter(o => nickKey_(o.n) !== u.key).map(o => o.n);
      x.pending = reqs.some(q => q.status === MV.WAIT && nickKey_(q.name) === u.key && q.fromYmd === x.ymd && q.fromTime === x.time);
      delete x.names; mine.push(x);
    } else if (x.free && !x.past) open.push({ ymd: x.ymd, time: x.time, label: x.label, dow: d.dow, dm: d.dm });
  }));
  const conf = confirmStatus_(S.ss)[u.key];
  return { role: 'pt', name: u.name, days: days, mine: mine, open: open, confirmed: !!conf && conf.status === 'ยืนยันแล้ว',
    history: reqs.filter(q => nickKey_(q.name) === u.key).slice(-5).reverse().map(q => {
      const td = dayOf_(S, q.toYmd); return { status: q.status, to: td ? label_(td, q.toTime) : q.toYmd + ' · ' + q.toTime };
    }) };
}

function findMine_(S, u, ymd, time) {
  const d = dayOf_(S, ymd); const s = S.slots.find(x => x.time === time);
  if (!d || !s) throw new Error('ไม่พบนัดนี้ในตารางสัปดาห์นี้ (โค้ชอาจอัปเดตตารางแล้ว) ลองเปิดหน้าใหม่');
  const cell = s.cells[S.days.indexOf(d)];
  if (!cell.names.some(n => nickKey_(n) === u.key)) throw new Error('นัดนี้ไม่ใช่ของคุณ ลองเปิดหน้าใหม่');
  return { d: d, s: s, cell: cell, start: slotStart_(d.date, s.time) };
}

function requestLeave(token, ymd, time, reason) {
  const u = apptUser_(token); if (u.role !== 'pt') throw new Error('ใช้ได้เฉพาะลูกเทรน');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const S = loadSched_(), m = findMine_(S, u, ymd, time);
    if (!m.start || m.start <= new Date()) throw new Error('นัดนี้เริ่มไปแล้ว ติดต่อโค้ชโดยตรงได้เลยครับ');
    if (leaves_(S.ss)[ymd + '|' + time + '|' + u.key]) throw new Error('แจ้งลานัดนี้ไปแล้ว');
    const type = ymd > ymd_(new Date()) ? 'ลาล่วงหน้า' : 'ลากะทันหัน';
    const sh = S.ss.getSheetByName(SCH.LEAVE); if (!sh) throw new Error('ไม่พบแท็บ ' + SCH.LEAVE);
    const colA = sh.getRange(5, 1, Math.max(sh.getMaxRows() - 4, 1), 1).getValues();
    let r = colA.findIndex(x => x[0] === '' || x[0] === null); r = r < 0 ? sh.getLastRow() + 1 : r + 5;
    const nm = m.cell.names.find(n => nickKey_(n) === u.key);
    sh.getRange(r, 1, 1, 5).setValues([[m.d.date, time, nm, type, String(reason || '').trim().slice(0, 300)]]);
    notify_(['แจ้งลาเทรน · ' + nm + ' (' + type + ')', label_(m.d, time), reason ? 'เหตุผล: ' + reason : '', 'ตารางนัด: ' + coachApptUrl_()].filter(Boolean).join('\n'));
    return { ok: true, type: type };
  } finally { lock.releaseLock(); }
}

function requestMove(token, ymd, time, toYmd, toTime, reason) {
  const u = apptUser_(token); if (u.role !== 'pt') throw new Error('ใช้ได้เฉพาะลูกเทรน');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const S = loadSched_(), m = findMine_(S, u, ymd, time), now = new Date();
    if (!m.start || m.start <= now) throw new Error('นัดนี้เริ่มไปแล้ว ติดต่อโค้ชโดยตรงได้เลยครับ');
    const td = dayOf_(S, toYmd), ts = S.slots.find(x => x.time === toTime);
    if (!td || !ts || !ts.cells[S.days.indexOf(td)].free) throw new Error('คิวนี้ไม่ว่างแล้ว เลือกคิวอื่นได้เลยครับ');
    const tStart = slotStart_(td.date, toTime); if (!tStart || tStart <= now) throw new Error('คิวนี้ผ่านไปแล้ว');
    if (moveReqs_(S.ss).some(q => q.status === MV.WAIT && nickKey_(q.name) === u.key && q.fromYmd === ymd && q.fromTime === time)) throw new Error('ส่งคำขอเลื่อนนัดนี้ไปแล้ว รอโค้ชตอบ' + ' ภายใน 24 ชม.');
    const nm = m.cell.names.find(n => nickKey_(n) === u.key);
    moveSheet_(S.ss).appendRow([now, nm, m.d.date, time, td.date, toTime, String(reason || '').trim().slice(0, 300), MV.WAIT, '']);
    const cf = confirmStatus_(S.ss)[u.key];
    if (cf) S.ss.getSheetByName(SCH.CONFIRM).getRange(cf.row, 4).setValue('ขอเลื่อน');
    const more = m.cell.names.length > 1 ? '\n(นัดนี้เทรนคู่กับ ' + m.cell.names.filter(n => n !== nm).join(', ') + ')' : '';
    notify_('ขอเลื่อนนัด · ' + nm + '\nจาก ' + label_(m.d, time) + '\nไป ' + label_(td, toTime) + (reason ? '\nเหตุผล: ' + reason : '') + more + '\nอนุมัติในแอป: ' + coachApptUrl_());
    return { ok: true };
  } finally { lock.releaseLock(); }
}

function coachDecide(token, row, approve) {
  const u = apptUser_(token); if (u.role !== 'coach') throw new Error('สำหรับโค้ชเท่านั้น');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const S = loadSched_(), q = moveReqs_(S.ss).find(x => x.row === Number(row));
    if (!q || q.status !== MV.WAIT) throw new Error('คำขอนี้จัดการไปแล้ว');
    const msh = S.ss.getSheetByName(SCH.MOVE);
    const fd = dayOf_(S, q.fromYmd), td = dayOf_(S, q.toYmd);
    if (approve) {
      const fs = S.slots.find(x => x.time === q.fromTime), ts = S.slots.find(x => x.time === q.toTime);
      if (!fd || !td || !fs || !ts) throw new Error('นัดนี้ไม่อยู่ในตารางสัปดาห์นี้แล้ว แก้ในชีตเองได้เลย');
      const fc = fs.cells[S.days.indexOf(fd)], tc = ts.cells[S.days.indexOf(td)];
      if (!tc.free) throw new Error('คิวปลายทางไม่ว่างแล้ว');
      const rest = fc.names.filter(n => nickKey_(n) !== nickKey_(q.name));
      S.sh.getRange(ts.row, tc.col).setValue(q.name);
      S.sh.getRange(fs.row, fc.col).setValue(rest.length ? rest.join(',') : 'ว่าง');
      msh.getRange(q.row, 8).setValue(MV.OK);
      const cf = confirmStatus_(S.ss)[nickKey_(q.name)];
      if (cf) S.ss.getSheetByName(SCH.CONFIRM).getRange(cf.row, 4).setValue('ยืนยันแล้ว');
      
    } else {
      msh.getRange(q.row, 8).setValue(MV.NO);
      const cf = confirmStatus_(S.ss)[nickKey_(q.name)];
      if (cf && cf.status === 'ขอเลื่อน') S.ss.getSheetByName(SCH.CONFIRM).getRange(cf.row, 4).setValue('ส่งแล้ว รอตอบ');
    }
    return { ok: true };
  } finally { lock.releaseLock(); }
}

function coachApptToken_() {
  let t = prop_('COACH_APP_TOKEN');
  if (!/^[a-f0-9]{32}$/.test(t)) { t = newToken_(); props_().setProperty('COACH_APP_TOKEN', t); }
  return t;
}
function apptUrl_(t) {
  const page = prop_('PAGE_URL'), api = appUrl_();
  if (!api) return '';
  return (page || api) + '?t=' + t + '&v=appt' + (page ? '&api=' + encodeURIComponent(api) : '');
}
function coachApptUrl_() { return apptUrl_(coachApptToken_()); }

// เมนูใน Sheet: ดูลิงก์ตารางนัดของโค้ช (เก็บไว้ในเครื่องโค้ช อย่าส่งต่อ)
function showCoachApptLink() {
  const ui = SpreadsheetApp.getUi(), url = coachApptUrl_();
  if (!url) return ui.alert('ยังไม่ได้ตั้งลิงก์ · ทำเมนู 1) ก่อน');
  const html = HtmlService.createHtmlOutput('<div style="font-family:sans-serif;font-size:14px">' +
    '<p>ลิงก์ตารางนัดสำหรับโค้ช · เปิดในมือถือแล้วกด "เพิ่มไปยังหน้าจอหลัก"<br><b>อย่าส่งลิงก์นี้ให้ใคร</b> (เปิดแล้วอนุมัติคำขอได้)</p>' +
    '<textarea style="width:100%;height:110px" onclick="this.select()">' + url + '</textarea>' +
    '<p style="color:#777">ถ้าลิงก์หลุด ใช้เมนู "เปลี่ยนลิงก์ตารางนัดโค้ช" ลิงก์เก่าจะใช้ไม่ได้ทันที</p></div>').setWidth(460).setHeight(260);
  ui.showModalDialog(html, 'ตารางนัด · โค้ช');
}
function resetCoachApptLink() {
  props_().setProperty('COACH_APP_TOKEN', newToken_());
  showCoachApptLink();
}

// โค้ชเป็นคนยืนยันนัดเท่านั้น: เปลี่ยนสถานะในแท็บ ยืนยันนัด คอลัมน์ D
const CONFIRM_LIST = ['ยังไม่ส่ง', 'ส่งแล้ว รอตอบ', 'ยืนยันแล้ว', 'ขอเลื่อน'];
function coachConfirm(token, name, status) {
  const u = apptUser_(token); if (u.role !== 'coach') throw new Error('สำหรับโค้ชเท่านั้น');
  if (CONFIRM_LIST.indexOf(status) < 0) throw new Error('สถานะไม่ถูกต้อง');
  const ss = schedSS_(), cf = confirmStatus_(ss)[nickKey_(name)];
  if (!cf) throw new Error('ไม่พบชื่อ ' + name + ' ในแท็บ ' + SCH.CONFIRM + ' (เพิ่มชื่อต่อท้ายรายชื่อก่อน)');
  ss.getSheetByName(SCH.CONFIRM).getRange(cf.row, 4).setValue(status);
  return { ok: true };
}
