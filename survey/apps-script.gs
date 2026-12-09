/**
 * แบบประเมินความพึงพอใจ CT OUTING 2026 AFTER HOURS
 * Google Apps Script สำหรับเก็บคำตอบลง Google Sheet และส่งผลให้หน้าเว็บแสดงแบบเรียลไทม์
 *
 * วิธีใช้ (สรุป):
 * 1) สร้าง Google Sheet ใหม่ > ส่วนขยาย (Extensions) > Apps Script
 * 2) ลบโค้ดเดิม แล้ววางไฟล์นี้ทั้งหมด > กดบันทึก
 * 3) เลือกฟังก์ชัน setup แล้วกด Run หนึ่งครั้ง (อนุญาตสิทธิ์) เพื่อสร้างหัวตาราง
 * 4) Deploy > New deployment > Web app
 *      Execute as: Me   |   Who has access: Anyone
 * 5) คัดลอก Web app URL (ลงท้ายด้วย /exec) ไปวางใน survey/index.html ที่ SCRIPT_URL
 */

const SHEET_ID = '1r3Uctvob52bsTt41l5N-C42PyPYljwreBkcE-y7T6Ag';
const SHEET_NAME = 'Responses';
const QUESTIONS = [
  "ความพึงพอใจในภาพรวม",
  "การประชาสัมพันธ์",
  "สถานที่และบรรยากาศ",
  "การลงทะเบียน",
  "ห้องพัก",
  "อาหาร เครื่องดื่ม ขนม และไอศครีม",
  "ความบันเทิง",
  "การจับรางวัลและของรางวัล",
  "การมอบรางวัลพนักงานดีเด่น",
  "การบริหารจัดการงาน",
  "การดูแลของทีมงาน",
  "การบริการจุดปฐมพยาบาล",
  "ประสบการณ์ของผู้ติดตาม",
  "ความผูกพันต่อองค์กร",
  "ความคาดหวังในอนาคต"
];
const N = QUESTIONS.length; // 15
// คำถามปลายเปิด YOUR VOICE MATTERS
const OPEN = [
  "ความประทับใจที่สุด",
  "สิ่งที่ควรคงไว้",
  "สิ่งที่ควรปรับปรุง",
  "ความคาดหวังในปีถัดไป",
  "ข้อความถึง CT"
];
const M = OPEN.length; // 5

function headers_() {
  const h = ['เวลาที่ส่ง', 'รหัสผู้ตอบ'];
  QUESTIONS.forEach((q, i) => h.push(`ข้อ ${i + 1} คะแนน: ${q}`));
  QUESTIONS.forEach((q, i) => h.push(`ข้อ ${i + 1} ความคิดเห็น`));
  OPEN.forEach((q, i) => h.push(`ความคิดเห็น ${i + 1}: ${q}`));
  return h;
}

function sheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    const h = headers_();
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#f9e0dc');
    sh.setFrozenRows(1);
  }
  return sh;
}

/** รันครั้งเดียวเพื่อสร้างชีตและหัวตาราง */
function setup() { sheet_(); }

/** รับคำตอบจากหน้าเว็บ — ถ้ารหัสผู้ตอบเดิมส่งซ้ำ จะอัปเดตแถวเดิม */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    const id = String(d.id || '').slice(0, 40);
    if (!id) return json_({ ok: false, error: 'no id' });
    const r = d.r || {}, c = d.c || {};
    const row = [new Date(), id];
    for (let i = 1; i <= N; i++) {
      const v = Number(r['q' + i]);
      row.push(v >= 1 && v <= 5 ? v : (v === 0 ? 'ไม่ได้ใช้' : ''));
    }
    for (let i = 1; i <= N; i++) row.push(clean_(c['q' + i], 1000));
    for (let i = 1; i <= M; i++) row.push(clean_(c['v' + i], 3000));

    const sh = sheet_();
    const last = sh.getLastRow();
    let target = 0;
    if (last > 1) {
      const ids = sh.getRange(2, 2, last - 1, 1).getValues();
      for (let k = 0; k < ids.length; k++) if (String(ids[k][0]) === id) { target = k + 2; break; }
    }
    if (target) sh.getRange(target, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
    return json_({ ok: true, updated: !!target });
  } finally {
    lock.releaseLock();
  }
}

/** ส่งผลทั้งหมด (ไม่มีชื่อผู้ตอบ) ให้หน้าเว็บคำนวณและแสดงผล */
function doGet(e) {
  const sh = sheet_();
  const last = sh.getLastRow();
  const rows = [];
  if (last > 1) {
    const vals = sh.getRange(2, 1, last - 1, 2 + N * 2 + M).getValues();
    vals.forEach(v => {
      const r = {}, c = {};
      for (let i = 1; i <= N; i++) {
        const x = v[1 + i];
        if (x === 'ไม่ได้ใช้') r['q' + i] = 0;
        else if (x !== '' && !isNaN(x)) r['q' + i] = Number(x);
        const t = v[1 + N + i];
        if (t) c['q' + i] = String(t);
      }
      for (let i = 1; i <= M; i++) if (v[1 + N * 2 + i]) c['v' + i] = String(v[1 + N * 2 + i]);
      rows.push({ r, c });
    });
  }
  return json_({ ok: true, count: rows.length, rows });
}

function clean_(s, max) {
  s = String(s || '').trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s; // กันข้อความถูกตีความเป็นสูตร
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
