/**
 * @OnlyCurrentDoc
 * Apps Script สำหรับแก้ไขข้อมูลหน้า โครงการ 1 ท้องถิ่น 1 สินค้าเกษตรมูลค่าสูง (local/index.html)
 * 1. สร้าง Google Sheet ใหม่ > ส่วนขยาย > Apps Script > วางโค้ดนี้แทนของเดิม แล้วบันทึก
 * 2. การตั้งค่าโปรเจ็กต์ > คุณสมบัติของสคริปต์ > เพิ่ม ADMIN_PIN (อย่างน้อย 8 ตัว)
 * 3. การทำให้ใช้งานได้ > รายการใหม่ > เว็บแอป: ดำเนินการในฐานะ = ฉัน, ผู้มีสิทธิ์เข้าถึง = ทุกคน
 *    ถ้าแก้โค้ดภายหลัง: จัดการการทำให้ใช้งานได้ > แก้ไข > เวอร์ชันใหม่ (URL จะเหมือนเดิม)
 * 4. นำ URL ที่ลงท้ายด้วย /exec ไปใส่ที่ API_URL ใน local/index.html
 * ชีต "กลุ่ม" และข้อมูลตั้งต้นจะถูกสร้างให้เองเมื่อเข้าโหมดแก้ไขครั้งแรก ห้ามใส่รหัสผ่านในรีโปนี้
 */
const SHEET = 'กลุ่ม';
const SALES = 3; // จำนวนรายการผลผลิต/ผลิตภัณฑ์สูงสุดต่อกลุ่ม
const PAINS = ['การลดต้นทุน', 'การเพิ่มผลผลิต', 'การเพิ่มรายได้', 'การบริหารจัดการ', 'การตลาด'];
const TEXT = ['name', 'type', 'head', 'addr', 'output', 'products'];
const HEAD = ['ลำดับ', 'ชื่อกลุ่ม', 'ประเภทกลุ่ม', 'ประธานกลุ่ม', 'ที่อยู่', 'ผลผลิต', 'ผลิตภัณฑ์', 'จำนวนสมาชิก'];
for (let i = 1; i <= SALES; i++) HEAD.push('รายการ ' + i, 'ปริมาณ ' + i, 'ต้นทุน ' + i, 'ยอดขายปี 2569 (บาท) ' + i, 'หมายเหตุ ' + i);
PAINS.forEach(p => HEAD.push('Pain Point ' + p));
HEAD.push('สรุปปัญหาหลัก', 'ตำแหน่ง (พิกัดหรือลิงก์ Google Maps)', 'รายได้สุทธิปี 2569 (บาท)');

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function num_(v) {
  const n = Number(String(v == null ? '' : v).replace(/,/g, ''));
  return isFinite(n) && n >= 0 ? n : 0;
}
// รายได้สุทธิติดลบได้ และเว้นว่างได้ถ้าไม่มีข้อมูล
function net_(v) {
  const s = String(v == null ? '' : v).replace(/,/g, '').trim();
  return s === '' || !isFinite(Number(s)) ? '' : Number(s);
}
// ตัดเครื่องหมายนำหน้าที่ชีตจะตีความเป็นสูตร
function text_(v) {
  return String(v == null ? '' : v).trim().replace(/^[=+]+\s*/, '').slice(0, 2000);
}
function toRow_(id, g) {
  const row = [id].concat(TEXT.map(k => text_(g[k])), num_(g.members));
  const sales = Array.isArray(g.sales) ? g.sales : [], pain = Array.isArray(g.pain) ? g.pain : [];
  for (let i = 0; i < SALES; i++) {
    const s = sales[i];
    if (s) row.push(text_(s[0]), text_(s[1]), text_(s[2]), num_(s[3]), text_(s[4]));
    else row.push('', '', '', '', '');
  }
  PAINS.forEach((p, i) => row.push(text_(pain[i])));
  row.push(text_(g.brief), text_(g.map), net_(g.net));
  return row;
}
function toGroup_(r) {
  const g = { id: num_(r[0]) };
  TEXT.forEach((k, i) => { g[k] = r[i + 1]; });
  g.members = num_(r[7]);
  g.sales = [];
  for (let i = 0; i < SALES; i++) {
    const c = 8 + i * 5;
    if (r[c]) g.sales.push([r[c], r[c + 1], r[c + 2], num_(r[c + 3]), r[c + 4]]);
  }
  g.pain = PAINS.map((p, i) => r[8 + SALES * 5 + i]);
  g.brief = r[HEAD.length - 3];
  g.map = r[HEAD.length - 2];
  g.net = net_(r[HEAD.length - 1]);
  return g;
}
function rows_(sh) {
  return !sh || sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, HEAD.length).getDisplayValues();
}
function groups_(sh) {
  return rows_(sh).filter(r => r[0] && r[1]).map(toGroup_);
}
// เขียนเป็นข้อความธรรมดา ชีตจะได้ไม่แปลงเลขที่บ้านหรือช่วงตัวเลขเป็นวันที่
function write_(sh, row, values) {
  const formats = values.map(r => r.map((v, i) => typeof r[i] === 'number' ? 'General' : '@'));
  sh.getRange(row, 1, values.length, HEAD.length).setNumberFormats(formats).setValues(values);
}

function doGet() {
  return json_({ ok: true, groups: groups_(SpreadsheetApp.getActive().getSheetByName(SHEET)) });
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'คำขอไม่ถูกต้อง' }); }
  const pin = String(PropertiesService.getScriptProperties().getProperty('ADMIN_PIN') || '').trim();
  if (pin.length < 8) return json_({ ok: false, error: 'ยังไม่ได้ตั้ง ADMIN_PIN อย่างน้อย 8 ตัวใน Apps Script' });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return json_({ ok: false, error: 'มีผู้บันทึกอยู่ กรุณาลองใหม่' });
  try {
    // กันการเดารหัส: ผิดครบ 10 ครั้ง ต้องรอ 10 นาที
    const cache = CacheService.getScriptCache(), fails = Number(cache.get('fails')) || 0;
    if (fails >= 10) return json_({ ok: false, auth: true, error: 'ใส่รหัสผิดหลายครั้ง กรุณารอ 10 นาทีแล้วลองใหม่' });
    if (String(b.pin || '').trim() !== pin) {
      cache.put('fails', String(fails + 1), 600);
      return json_({ ok: false, auth: true, error: 'รหัสผ่านไม่ถูกต้อง' });
    }
    cache.remove('fails');
    return handle_(b);
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function handle_(b) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET);
  const done = () => { SpreadsheetApp.flush(); return json_({ ok: true, groups: groups_(sh) }); };

  if (b.action === 'login') {
    // ครั้งแรกที่ชีตยังว่าง ใช้ข้อมูลที่มากับหน้าเว็บเป็นข้อมูลตั้งต้น
    if (!groups_(sh).length && Array.isArray(b.seed) && b.seed.length) {
      if (!sh) sh = ss.insertSheet(SHEET);
      sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
      sh.setFrozenRows(1);
      write_(sh, 2, b.seed.map((g, i) => toRow_(i + 1, g)));
    }
    return done();
  }
  if (b.action === 'update') {
    const rows = rows_(sh), i = rows.findIndex(r => r[0] && num_(r[0]) === Number(b.id));
    if (i < 0) return json_({ ok: false, error: 'ไม่พบกลุ่มนี้ในชีต' });
    if (JSON.stringify(toGroup_(rows[i])) !== JSON.stringify(b.before))
      return json_({ ok: false, error: 'ข้อมูลกลุ่มนี้ถูกแก้ไขไปแล้ว กรุณาโหลดหน้าใหม่ก่อนแก้ไข' });
    if (!b.group || !text_(b.group.name) || !text_(b.group.type)) return json_({ ok: false, error: 'กรุณากรอกชื่อกลุ่มและประเภทกลุ่ม' });
    write_(sh, i + 2, [toRow_(Number(b.id), b.group)]);
    return done();
  }
  return json_({ ok: false, error: 'ไม่รู้จักคำสั่ง' });
}
