/**
 * TADAInsure (พรบ555) — LINE OA → อ่านเอกสารด้วย OCR ของ Google Drive (ฟรี) → ยืนยันกับลูกค้า → Google Sheet → คิวให้บอทกรอกเว็บ 724
 *
 * ตั้งค่าใน Project Settings > Script Properties:
 *   LINE_TOKEN       Channel access token (long-lived) จาก LINE Developers
 *   WORKER_SECRET    รหัสลับยาวๆ ที่ตั้งเอง (ใส่ให้ตรงกับ .env ของบอทบนคอม)
 *   ADMIN_USER_ID    LINE userId ของพี่ (ทัก "myid" ไปที่ OA เพื่อดูค่า)
 *   REPLY_KEYWORD    (ไม่ใส่ก็ได้) "1" = ให้สคริปต์ตอบคำว่า พรบ555 เอง, ว่าง = ปล่อยให้ Auto-reply ของ OA Manager ตอบ
 * จากนั้นรันฟังก์ชัน setup() หนึ่งครั้ง
 */

const FOLDER_ID = '1SLJEus1rtwomsHtFc2-rCGSSV8eMPoiD';
const KEYWORD = 'พรบ555';
const PROPS = PropertiesService.getScriptProperties();
const cfg = (k, d) => PROPS.getProperty(k) || d;

const COLS = ['orderId', 'createdAt', 'updatedAt', 'status', 'lineUserId', 'displayName', 'docType',
  'vehicleType', 'ryType', 'plate', 'plateProvince', 'brand', 'model', 'year', 'cc', 'chassis', 'color',
  'title', 'firstName', 'lastName', 'idCard', 'birthDate', 'phone',
  'houseNo', 'moo', 'village', 'soi', 'road', 'subdistrict', 'district', 'province', 'zipcode',
  'startDate', 'insurer', 'packageName', 'premium', 'policyNo', 'note', 'imageFileId', 'fuel', 'ocrWarn', 'subModel', 'needField', 'needOptions'];

// สถานะ: NEW → CONFIRMED → PROCESSING → AWAIT_APPROVAL → APPROVED → PAID
//         (REJECTED / ERROR / CANCELLED)
const STATUS_TH = {
  NEW: 'รอลูกค้ายืนยัน', CONFIRMED: 'รอบอทกรอกเว็บ', PROCESSING: 'บอทกำลังกรอก',
  AWAIT_APPROVAL: 'รอพี่อนุมัติชำระ', APPROVED: 'อนุมัติแล้ว', PAID: 'ชำระแล้ว',
  REJECTED: 'ไม่อนุมัติ', ERROR: 'ผิดพลาด', CANCELLED: 'ยกเลิก', NEED_INFO: 'รอลูกค้าเลือกข้อมูลเพิ่ม'
};
const NEED_LABEL = { model: 'รุ่นรถ', brand: 'ยี่ห้อรถ', subModel: 'รุ่นย่อย', year: 'ปีที่จดทะเบียน', color: 'สีรถ', plateProvince: 'จังหวัดทะเบียน', title: 'คำนำหน้า' };

const EDIT_FIELDS = [
  ['plate', 'ทะเบียน', 'เช่น 1กจ 33'],
  ['plateProvince', 'จังหวัดทะเบียน', 'เช่น อุตรดิตถ์'],
  ['brand', 'ยี่ห้อรถ', 'เช่น HONDA'],
  ['model', 'รุ่นรถ', 'เช่น WAVE 110I'],
  ['year', 'ปีจดทะเบียน', 'ปี พ.ศ. เช่น 2561'],
  ['cc', 'ซีซี', 'ตัวเลข เช่น 125'],
  ['chassis', 'เลขตัวถัง', ''],
  ['color', 'สีรถ', ''],
  ['name', 'ชื่อ-นามสกุล', 'เช่น นายสมชาย ใจดี'],
  ['idCard', 'เลขบัตรประชาชน', '13 หลัก'],
  ['birthDate', 'วันเกิด', 'วว/ดด/ปปปป (พ.ศ.) เช่น 11/07/2524'],
  ['phone', 'เบอร์มือถือ', '10 หลัก'],
  ['address', 'ที่อยู่', 'บ้านเลขที่ หมู่ ตำบล อำเภอ จังหวัด']
];

/* ======================= Setup ======================= */

function setup() {
  const folder = DriveApp.getFolderById(FOLDER_ID);
  let sheetId = cfg('SHEET_ID');
  if (!sheetId) {
    const ss = SpreadsheetApp.create('พรบ555 - รายการลูกค้า');
    DriveApp.getFileById(ss.getId()).moveTo(folder);
    sheetId = ss.getId();
    PROPS.setProperty('SHEET_ID', sheetId);
  }
  const ss = SpreadsheetApp.openById(sheetId);
  let sh = ss.getSheetByName('Orders');
  if (!sh) {
    sh = ss.getSheets()[0];
    sh.setName('Orders');
  }
  sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.getRange('A:AZ').setNumberFormat('@'); // เก็บทุกช่องเป็นข้อความ กันเลข 0 หน้าหาย
  if (!cfg('IMAGE_FOLDER_ID')) {
    PROPS.setProperty('IMAGE_FOLDER_ID', folder.createFolder('เอกสารลูกค้า').getId());
  }
  if (!cfg('WORKER_SECRET')) PROPS.setProperty('WORKER_SECRET', Utilities.getUuid() + Utilities.getUuid());
  Logger.log('Sheet: ' + ss.getUrl());
  Logger.log('WORKER_SECRET: ' + cfg('WORKER_SECRET'));
}

/* ======================= Entry ======================= */

function doGet() {
  return ContentService.createTextOutput('พรบ555 OK');
}

function doPost(e) {
  let body = {};
  try { body = JSON.parse((e.postData && e.postData.contents) || '{}'); } catch (err) { return ok_(); }

  if (body.events) {
    body.events.forEach(ev => {
      try { handleEvent_(ev); } catch (err) {
        console.error(err && err.stack || err);
        notifyAdmin_('⚠️ สคริปต์ผิดพลาด: ' + err);
      }
    });
    return ok_();
  }
  if (body.secret) {
    if (body.secret !== cfg('WORKER_SECRET')) return json_({ ok: false, error: 'bad secret' });
    try { return json_(workerApi_(body)); } catch (err) { return json_({ ok: false, error: String(err) }); }
  }
  return ok_();
}

/* ======================= LINE events ======================= */

function handleEvent_(ev) {
  const userId = ev.source && ev.source.userId;
  if (!userId) return;

  if (ev.type === 'message') {
    const m = ev.message;
    if (m.type === 'text') return onText_(ev, userId, m.text.trim());
    if (m.type === 'image') return onDocument_(ev, userId, m.id);
    if (m.type === 'file' && /\.pdf$/i.test(m.fileName || '')) return onDocument_(ev, userId, m.id);
    return;
  }
  if (ev.type === 'postback') return onPostback_(ev, userId, ev.postback);
}

function onText_(ev, userId, text) {
  if (text.toLowerCase() === 'myid') return reply_(ev.replyToken, [txt_('userId ของคุณ:\n' + userId)]);

  if (text === KEYWORD) {
    if (cfg('REPLY_KEYWORD') === '1') {
      return reply_(ev.replyToken, [txt_('สวัสดีค่ะ 🙏 บริการต่อ พ.ร.บ.\nกรุณาส่ง "รูปเล่มทะเบียนรถ (หน้ารายการจดทะเบียน)" หรือ "ตารางกรมธรรม์ พ.ร.บ. ฉบับเดิม" มาในแชทนี้ได้เลยค่ะ')]);
    }
    return;
  }

  const edit = getEditState_(userId);
  if (!edit) return;
  const o = getOrder_(edit.id);
  if (o && o.status === 'NEED_INFO' && edit.field === '__need') {
    const opts = needOptions_(o), num = Number(text.trim());
    const pick = (num >= 1 && num <= opts.length) ? opts[num - 1]
      : (opts.find(x => x.toUpperCase() === text.trim().toUpperCase()) || opts.find(x => x.toUpperCase().indexOf(text.trim().toUpperCase()) >= 0) || text.trim());
    clearEditState_(userId);
    return applyNeed_(ev, o, pick);
  }
  if (!o || o.status !== 'NEW') { clearEditState_(userId); return; }

  const upd = {};
  const err = applyEdit_(edit.field, text, upd);
  if (err) return reply_(ev.replyToken, [txt_('❗ ' + err + '\nกรุณาพิมพ์ใหม่อีกครั้งค่ะ')]);
  clearEditState_(userId);
  updateOrder_(o.orderId, upd);
  const n = getOrder_(o.orderId), miss = missingKeys_(n);
  reply_(ev.replyToken, miss.length ? [summaryFlex_(n), missingPrompt_(n, miss)] : [summaryFlex_(n)]);
}

function onDocument_(ev, userId, messageId) {
  const blob = lineContent_(messageId);
  let data;
  try {
    data = ocr_(blob);
  } catch (err) {
    console.error(err);
    return reply_(ev.replyToken, [txt_('ขออภัยค่ะ ระบบอ่านเอกสารไม่สำเร็จ 🙏 กรุณาถ่ายรูปใหม่ให้ชัด ไม่เอียง ไม่มีแสงสะท้อน แล้วส่งมาอีกครั้งนะคะ')]);
  }
  if (!data || data.docType === 'other') {
    return reply_(ev.replyToken, [txt_('ขออภัยค่ะ ไม่พบข้อมูลรถในเอกสารนี้ 🙏 กรุณาส่งรูป "หน้ารายการจดทะเบียน" ในเล่มทะเบียน หรือ "ตารางกรมธรรม์ พ.ร.บ." ค่ะ')]);
  }

  const file = DriveApp.getFolderById(cfg('IMAGE_FOLDER_ID')).createFile(
    blob.setName(Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd-HHmmss') + '-' + (data.plate || 'doc')));

  const order = Object.assign({}, data, {
    orderId: 'P' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10),
    status: 'NEW',
    lineUserId: userId,
    displayName: profileName_(userId),
    imageFileId: file.getId()
  });
  // ยกเลิกใบเก่าที่ยังไม่ยืนยันของลูกค้าคนนี้
  findOrders_(r => r.lineUserId === userId && r.status === 'NEW').forEach(r => updateOrder_(r.orderId, { status: 'CANCELLED', note: 'ส่งเอกสารใหม่' }));
  insertOrder_(order);
  clearEditState_(userId);

  const saved = getOrder_(order.orderId), miss = missingKeys_(saved);
  const msgs = [txt_('ระบบอ่านข้อมูลจากเอกสารได้ดังนี้ค่ะ 👇\nกรุณาตรวจสอบข้อมูล แล้วกด "ยืนยัน" ค่ะ' +
    (saved.startDate ? '\n(วันเริ่มคุ้มครองตั้งให้อัตโนมัติ ' + saved.startDate + ' เปลี่ยนได้ที่ปุ่ม 📅)' : '')), summaryFlex_(saved)];
  if (miss.length) msgs.push(missingPrompt_(saved, miss));
  reply_(ev.replyToken, msgs);
}

function onPostback_(ev, userId, pb) {
  const p = parseQs_(pb.data);
  const isAdmin = userId === cfg('ADMIN_USER_ID');

  if (p.a === 'approve' || p.a === 'reject') {
    if (!isAdmin) return;
    const o = getOrder_(p.id);
    if (!o || o.status !== 'AWAIT_APPROVAL') return reply_(ev.replyToken, [txt_('รายการ ' + p.id + ' สถานะตอนนี้: ' + (o ? STATUS_TH[o.status] : 'ไม่พบ'))]);
    updateOrder_(p.id, { status: p.a === 'approve' ? 'APPROVED' : 'REJECTED' });
    return reply_(ev.replyToken, [txt_(p.a === 'approve' ? '✅ อนุมัติแล้ว บอทจะกดชำระให้ภายในไม่กี่วินาที' : '❌ ไม่อนุมัติ บอทจะหยุดรายการนี้')]);
  }

  const o = getOrder_(p.id);
  if (!o || o.lineUserId !== userId) return;
  if (p.a === 'need' || p.a === 'needtype') {
    if (o.status !== 'NEED_INFO') return reply_(ev.replyToken, [txt_('รายการนี้ ' + STATUS_TH[o.status] + ' แล้วค่ะ')]);
    if (p.a === 'needtype') {
      setEditState_(userId, { id: o.orderId, field: '__need' });
      return reply_(ev.replyToken, [txt_('กรุณาพิมพ์' + (NEED_LABEL[o.needField] || 'ข้อมูล') + ' หรือพิมพ์หมายเลขจากรายการค่ะ')]);
    }
    const v = needOptions_(o)[Number(p.i)];
    if (v == null) return;
    return applyNeed_(ev, o, v);
  }
  if (o.status !== 'NEW') return reply_(ev.replyToken, [txt_('รายการนี้ ' + STATUS_TH[o.status] + ' แล้วค่ะ')]);

  if (p.a === 'date') {
    const d = pb.params && pb.params.date; // yyyy-MM-dd (ค.ศ.)
    if (!d) return;
    const today = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
    if (d < today) return reply_(ev.replyToken, [txt_('❗ วันเริ่มคุ้มครองต้องไม่ย้อนหลังค่ะ กรุณาเลือกใหม่')]);
    const [y, mo, da] = d.split('-');
    updateOrder_(o.orderId, { startDate: da + '/' + mo + '/' + (Number(y) + 543) });
    const n = getOrder_(o.orderId), miss = missingKeys_(n);
    return reply_(ev.replyToken, miss.length ? [summaryFlex_(n), missingPrompt_(n, miss)] : [summaryFlex_(n)]);
  }

  if (p.a === 'edit') {
    return reply_(ev.replyToken, [{
      type: 'text', text: 'ต้องการแก้ไขข้อมูลส่วนไหนคะ?',
      quickReply: { items: EDIT_FIELDS.map(f => ({
        type: 'action', action: { type: 'postback', label: f[1].slice(0, 20), data: 'a=field&id=' + o.orderId + '&f=' + f[0], displayText: 'แก้ไข' + f[1] }
      })) }
    }]);
  }

  if (p.a === 'field') {
    const f = EDIT_FIELDS.find(x => x[0] === p.f);
    if (!f) return;
    setEditState_(userId, { id: o.orderId, field: f[0] });
    return reply_(ev.replyToken, [txt_('กรุณาพิมพ์ ' + f[1] + ' ที่ถูกต้องค่ะ' + (f[2] ? '\n(' + f[2] + ')' : ''))]);
  }

  if (p.a === 'confirm') {
    const miss = missingKeys_(o);
    if (miss.length) return reply_(ev.replyToken, [missingPrompt_(o, miss)]);
    updateOrder_(o.orderId, { status: 'CONFIRMED' });
    clearEditState_(userId);
    reply_(ev.replyToken, [txt_('ได้รับข้อมูลเรียบร้อยแล้วค่ะ 🙏\nกรุณารอสักครู่ ระบบอยู่ระหว่างดำเนินการให้ท่าน')]);
    notifyAdmin_('📥 งาน พ.ร.บ. ใหม่ ' + o.orderId + '\n' + o.plate + ' ' + o.plateProvince + '\n' + fullName_(o) + '\nเริ่มคุ้มครอง ' + o.startDate);
  }
}

/* ======================= Edit helpers ======================= */

function applyEdit_(field, text, upd) {
  const t = text.replace(/\s+/g, ' ').trim();
  switch (field) {
    case 'cc': {
      const n = t.replace(/[^\d]/g, '');
      if (!n) return 'ซีซีต้องเป็นตัวเลข';
      upd.cc = n; return;
    }
    case 'year': {
      let n = Number(t.replace(/[^\d]/g, ''));
      if (n > 1900 && n < 2400) n += 543;
      if (n < 2480 || n > 2700) return 'ปีจดทะเบียนไม่ถูกต้อง';
      upd.year = String(n); return;
    }
    case 'idCard': {
      const n = t.replace(/[^\d]/g, '');
      if (!validThaiId_(n)) return 'เลขบัตรประชาชนไม่ถูกต้อง';
      upd.idCard = n; return;
    }
    case 'phone': {
      const n = t.replace(/[^\d]/g, '');
      if (!/^0\d{9}$/.test(n)) return 'เบอร์มือถือต้องเป็นตัวเลข 10 หลัก ขึ้นต้นด้วย 0';
      upd.phone = n; return;
    }
    case 'birthDate': {
      const m = t.match(/^(\d{1,2})[\/\-. ](\d{1,2})[\/\-. ](\d{4})$/);
      if (!m) return 'รูปแบบวันเกิดไม่ถูกต้อง ตัวอย่าง 11/07/2524';
      let y = Number(m[3]); if (y < 2400) y += 543;
      upd.birthDate = pad2_(m[1]) + '/' + pad2_(m[2]) + '/' + y; return;
    }
    case 'name': {
      const m = t.match(/^(นาย|นางสาว|นาง|น\.ส\.|ด\.ช\.|ด\.ญ\.)?\s*(\S+)\s+(.+)$/);
      if (!m) return 'กรุณาพิมพ์ทั้งชื่อและนามสกุล';
      upd.title = m[1] === 'น.ส.' ? 'นางสาว' : (m[1] || '');
      upd.firstName = m[2]; upd.lastName = m[3]; return;
    }
    case 'plate': {
      const m = t.replace(/\s|-/g, '').match(/^(\d?[ก-ฮ]{1,3})(\d{1,4})$/);
      if (!m) return 'รูปแบบทะเบียนไม่ถูกต้อง ตัวอย่าง 1กข 1234 หรือ กข 1234';
      upd.plate = m[1] + ' ' + m[2]; return;
    }
    case 'chassis':
      upd.chassis = t.replace(/\s/g, '').toUpperCase(); return;
    case 'address': {
      const a = parseAddressText_(t);
      if (!a.province || !a.district || !a.subdistrict) return 'อ่านที่อยู่ไม่ออก กรุณาพิมพ์ให้มี ตำบล อำเภอ จังหวัด';
      ['houseNo', 'moo', 'village', 'soi', 'road', 'subdistrict', 'district', 'province', 'zipcode'].forEach(k => upd[k] = a[k] || '');
      return;
    }
    default:
      upd[field] = t;
  }
}

// [ช่องในชีต, ชื่อที่แสดง, ปุ่มแก้ไข]  (รถไฟฟ้าไม่ต้องมี ซีซี)
const NEED = [['startDate', 'วันเริ่มคุ้มครอง', 'startDate'], ['plate', 'ทะเบียน', 'plate'], ['plateProvince', 'จังหวัดทะเบียน', 'plateProvince'],
  ['brand', 'ยี่ห้อ', 'brand'], ['model', 'รุ่น', 'model'], ['year', 'ปีจดทะเบียน', 'year'], ['cc', 'ซีซี', 'cc'], ['chassis', 'เลขตัวถัง', 'chassis'],
  ['firstName', 'ชื่อ', 'name'], ['lastName', 'นามสกุล', 'name'], ['idCard', 'เลขบัตรประชาชน', 'idCard'], ['birthDate', 'วันเกิด', 'birthDate'],
  ['phone', 'เบอร์มือถือ', 'phone'], ['houseNo', 'บ้านเลขที่', 'address'], ['province', 'ที่อยู่ (จังหวัด)', 'address'], ['district', 'ที่อยู่ (อำเภอ)', 'address'], ['subdistrict', 'ที่อยู่ (ตำบล)', 'address']];

function missingKeys_(o) { return NEED.filter(n => !o[n[0]] && !(n[0] === 'cc' && o.fuel === 'ไฟฟ้า')); }
function missingFields_(o) { return missingKeys_(o).map(n => n[1]); }

// ข้อความบอกช่องที่ขาด + ปุ่มลัดให้กรอกทีละช่อง
function missingPrompt_(o, miss) {
  const seen = {}, items = [];
  miss.forEach(n => {
    if (seen[n[2]] || items.length >= 13) return; seen[n[2]] = 1;
    if (n[2] === 'startDate') {
      items.push({ type: 'action', action: { type: 'datetimepicker', label: '📅 วันเริ่มคุ้มครอง', data: 'a=date&id=' + o.orderId, mode: 'date',
        min: Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd') } });
    } else {
      const f = EDIT_FIELDS.find(x => x[0] === n[2]);
      items.push({ type: 'action', action: { type: 'postback', label: ('✏️ ' + f[1]).slice(0, 20), data: 'a=field&id=' + o.orderId + '&f=' + f[0], displayText: 'แก้ไข' + f[1] } });
    }
  });
  return { type: 'text', text: '⚠️ ระบบอ่านข้อมูลบางช่องไม่ได้ ยังขาด: ' + miss.map(n => n[1] + (warnOf_(o, n[0]) ? ' (อ่านได้ ' + warnOf_(o, n[0]) + ')' : '')).filter((v, i, a) => a.indexOf(v) === i).join(', ') +
    '\nกดปุ่มด้านล่างเพื่อกรอกทีละช่องได้เลยค่ะ แล้วค่อยกด "ยืนยัน"', quickReply: { items } };
}

function validThaiId_(id) {
  if (!/^\d{13}$/.test(id)) return false;
  let s = 0;
  for (let i = 0; i < 12; i++) s += Number(id[i]) * (13 - i);
  return (11 - (s % 11)) % 10 === Number(id[12]);
}

function getEditState_(u) { const v = CacheService.getScriptCache().get('edit_' + u); return v ? JSON.parse(v) : null; }
function setEditState_(u, v) { CacheService.getScriptCache().put('edit_' + u, JSON.stringify(v), 3600); }
function clearEditState_(u) { CacheService.getScriptCache().remove('edit_' + u); }

/* ======================= OCR (Google Drive, ภาษาไทย — แบบเดียวกับ eService ไม่ต้องใช้ API ภายนอก) ======================= */

// อัปโหลดรูป/PDF เป็น Google Doc พร้อม OCR ภาษาไทย → ดึงข้อความ → ลบไฟล์ชั่วคราว
function ocrThai_(blob) {
  const tok = ScriptApp.getOAuthToken(), bd = 'tadaBoundary' + Date.now(), mime = blob.getContentType() || 'image/jpeg';
  const pre = Utilities.newBlob('--' + bd + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' +
    JSON.stringify({ name: 'tada-ocr-tmp', mimeType: 'application/vnd.google-apps.document' }) +
    '\r\n--' + bd + '\r\nContent-Type: ' + mime + '\r\n\r\n').getBytes();
  const post = Utilities.newBlob('\r\n--' + bd + '--').getBytes();
  const up = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&ocrLanguage=th&fields=id', {
    method: 'post', contentType: 'multipart/related; boundary=' + bd, headers: { Authorization: 'Bearer ' + tok },
    payload: pre.concat(blob.getBytes()).concat(post), muteHttpExceptions: true
  });
  if (up.getResponseCode() !== 200) throw new Error('OCR upload ' + up.getResponseCode() + ' ' + up.getContentText().slice(0, 120));
  const id = JSON.parse(up.getContentText()).id;
  try {
    const ex = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '/export?mimeType=text/plain', { headers: { Authorization: 'Bearer ' + tok }, muteHttpExceptions: true });
    if (ex.getResponseCode() !== 200) throw new Error('OCR export ' + ex.getResponseCode());
    return ex.getContentText();
  } finally {
    try { UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id, { method: 'delete', headers: { Authorization: 'Bearer ' + tok }, muteHttpExceptions: true }); } catch (e) {}
  }
}

function ocr_(blob) {
  return parseVehicleDoc_(ocrThai_(blob));
}

const PROVINCES = ['กรุงเทพมหานคร', 'กระบี่', 'กาญจนบุรี', 'กาฬสินธุ์', 'กำแพงเพชร', 'ขอนแก่น', 'จันทบุรี', 'ฉะเชิงเทรา', 'ชลบุรี', 'ชัยนาท',
  'ชัยภูมิ', 'ชุมพร', 'เชียงราย', 'เชียงใหม่', 'ตรัง', 'ตราด', 'ตาก', 'นครนายก', 'นครปฐม', 'นครพนม', 'นครราชสีมา', 'นครศรีธรรมราช',
  'นครสวรรค์', 'นนทบุรี', 'นราธิวาส', 'น่าน', 'บึงกาฬ', 'บุรีรัมย์', 'ปทุมธานี', 'ประจวบคีรีขันธ์', 'ปราจีนบุรี', 'ปัตตานี',
  'พระนครศรีอยุธยา', 'พะเยา', 'พังงา', 'พัทลุง', 'พิจิตร', 'พิษณุโลก', 'เพชรบุรี', 'เพชรบูรณ์', 'แพร่', 'ภูเก็ต', 'มหาสารคาม',
  'มุกดาหาร', 'แม่ฮ่องสอน', 'ยโสธร', 'ยะลา', 'ร้อยเอ็ด', 'ระนอง', 'ระยอง', 'ราชบุรี', 'ลพบุรี', 'ลำปาง', 'ลำพูน', 'เลย', 'ศรีสะเกษ',
  'สกลนคร', 'สงขลา', 'สตูล', 'สมุทรปราการ', 'สมุทรสงคราม', 'สมุทรสาคร', 'สระแก้ว', 'สระบุรี', 'สิงห์บุรี', 'สุโขทัย', 'สุพรรณบุรี',
  'สุราษฎร์ธานี', 'สุรินทร์', 'หนองคาย', 'หนองบัวลำภู', 'อ่างทอง', 'อำนาจเจริญ', 'อุดรธานี', 'อุตรดิตถ์', 'อุทัยธานี', 'อุบลราชธานี'];
// ยาวก่อน กัน "นครพนม" ไปจับ "นคร..." ผิดตัว
const PROVINCES_BY_LEN = PROVINCES.slice().sort((a, b) => b.length - a.length);

const BRANDS = ['ROYAL ENFIELD', 'HARLEY-DAVIDSON', 'HARLEY DAVIDSON', 'MERCEDES-BENZ', 'MERCEDES BENZ', 'LAND ROVER', 'ALFA ROMEO',
  'HONDA', 'YAMAHA', 'SUZUKI', 'KAWASAKI', 'VESPA', 'PIAGGIO', 'DUCATI', 'TRIUMPH', 'BMW', 'KTM', 'BENELLI', 'GPX', 'STALLIONS', 'LAMBRETTA',
  'TOYOTA', 'ISUZU', 'NISSAN', 'MITSUBISHI', 'MAZDA', 'FORD', 'CHEVROLET', 'MG', 'HYUNDAI', 'KIA', 'SUBARU', 'VOLVO', 'AUDI',
  'VOLKSWAGEN', 'PEUGEOT', 'LEXUS', 'PORSCHE', 'MINI', 'BYD', 'GWM', 'HAVAL', 'ORA', 'NETA', 'TESLA', 'DFSK', 'FOTON', 'HINO', 'TATA'];

const TH_MONTHS_FULL = ['มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน', 'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'];
const TH_MONTHS_ABBR = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];
const COLORS = ['ขาว', 'ดำ', 'เทา', 'แดง', 'น้ำเงิน', 'ฟ้า', 'เขียว', 'เหลือง', 'ส้ม', 'ชมพู', 'ม่วง', 'น้ำตาล', 'บรอนซ์', 'บรอนซ์เงิน',
  'บรอนซ์ทอง', 'เงิน', 'ทอง', 'ครีม', 'บานเย็น', 'เลือดหมู', 'ทองแดง'];

// ทำความสะอาดข้อความจาก OCR: สระอำที่แยกเป็น ํ+า, ตัวหนา **, ช่องว่างซ้ำ
function normOcr_(t) {
  return String(t || '')
    .replace(/\u0E4D\u0E32/g, '\u0E33').replace(/\u0E4D\s*\u0E32/g, '\u0E33')
    .replace(/[*_\\]+/g, '').replace(/\r/g, '')
    .replace(/[ \t\u00A0]+/g, ' ');
}

// ชื่อเดือนที่ OCR อ่านตกหล่น เช่น "กราคม" → มกราคม
function monthIndex_(w) {
  let i = TH_MONTHS_FULL.indexOf(w); if (i >= 0) return i;
  i = TH_MONTHS_ABBR.indexOf(w); if (i >= 0) return i;
  if (w.length < 4) return -1;
  const hits = TH_MONTHS_FULL.map((m, k) => (m.endsWith(w) || m.startsWith(w) || w.endsWith(m.slice(-4))) ? k : -1).filter(k => k >= 0);
  return hits.length === 1 ? hits[0] : -1;
}

function findThaiDates_(text) {
  const re = /(\d{1,2})\s*([ก-๙]{2,4}\.[ก-๙]{1,2}\.|[ก-๙]{4,10})\s*(\d{4})/g;
  const out = []; let m;
  while ((m = re.exec(text))) {
    const mi = monthIndex_(m[2]); if (mi < 0 || Number(m[1]) < 1 || Number(m[1]) > 31) continue;
    let y = Number(m[3]); if (y < 2400) y += 543;
    out.push({ index: m.index, value: pad2_(m[1]) + '/' + pad2_(mi + 1) + '/' + y, year: y });
  }
  return out;
}

function findProvince_(s) {
  if (!s) return '';
  if (/กรุงเทพ|กทม/.test(s)) return 'กรุงเทพมหานคร';
  let best = '', bestIdx = -1;
  PROVINCES_BY_LEN.forEach(p => { const i = s.lastIndexOf(p); if (i > bestIdx) { bestIdx = i; best = p; } });
  return best;
}

// แยกที่อยู่ไทยเป็นช่องๆ (ใช้ทั้งตอน OCR และตอนลูกค้าพิมพ์แก้)
function parseAddressText_(raw) {
  const s = normOcr_(raw).replace(/\n+/g, ' ').trim();
  const g = re => { const m = s.match(re); return m ? m[1].trim() : ''; };
  const a = {
    houseNo: g(/บ้านเลขที่\s*([0-9][0-9\/\-]*)/) || g(/^([0-9][0-9\/\-]*)/),
    moo: g(/(?:หมู่ที่|หมู่|ม\.)\s*(\d{1,3})/),
    village: g(/(?:หมู่บ้าน|มบ\.)\s*([^\s]+(?:\s[^\s\d][^\s]*)?)/),
    soi: g(/(?:ซอย|ซ\.)\s*([^\s]+)/),
    road: g(/(?:ถนน|ถ\.)\s*([^\s]+)/),
    subdistrict: g(/(?:ตำบล|แขวง|ต\.)\s*([ก-๙]+)/),
    district: g(/(?:อำเภอ|เขต|อ\.)\s*([ก-๙]+)/),
    province: g(/(?:จังหวัด|จ\.)\s*([ก-๙]+)/),
    zipcode: g(/(?:^|\D)(\d{5})(?:\D|$)/)
  };
  if (a.houseNo.replace(/\D/g, '').length > 6) a.houseNo = ''; // กันเลขบัตร/เลขยาวๆ หลุดมาเป็นบ้านเลขที่
  if (!a.province || PROVINCES.indexOf(a.province) < 0) a.province = findProvince_(s) || fuzzyProvince_(s) || (PROVINCES.indexOf(a.province) >= 0 ? a.province : '');
  if (a.district === 'เมือง' + a.province) a.district = 'เมือง';
  return a;
}

// อ่านข้อมูลรถ + เจ้าของ จากข้อความ OCR ของ "รายการจดทะเบียน" หรือ "ตารางกรมธรรม์"
function parseVehicleDoc_(rawText) {
  const text = normOcr_(rawText);
  const lines = text.split('\n').map(l => l.trim()).filter(Boolean);
  const idxOf = re => { const m = text.search(re); return m < 0 ? -1 : m; };
  const d = { docType: 'other' };

  if (/รายการจดทะเบียน|ผู้ถือกรรมสิทธิ์|เจ้าของรถ/.test(text)) d.docType = 'registration';
  else if (/กรมธรรม์|ผู้เอาประกัน|ตารางประกันภัย|พ\.ร\.บ/.test(text)) d.docType = 'policy';

  // ทะเบียน: บรรทัดที่เป็น "1กจ 33" / "กข 1234"
  // ทะเบียน: "1กจ 33", "7 ขช 7211", "กข-1234" (บรรทัดเดี่ยว หรือหลังคำว่า เลขทะเบียน)
  const PLATE = /(?:^|[\s:])(\d?)\s?([ก-ฮ])\s?([ก-ฮ]?)\s?([ก-ฮ]?)\s?-?\s?(\d{1,4})(?=\s|$)/;
  const plateOf = s => { const m = s.match(PLATE); return m ? m[1] + m[2] + m[3] + m[4] + ' ' + m[5] : ''; };
  const plateLine = lines.find(l => /^\d?\s?[ก-ฮ]\s?[ก-ฮ]?\s?[ก-ฮ]?\s?-?\s?\d{1,4}$/.test(l));
  const lblIdx = text.search(/เลขทะเบียน|ทะเบียนรถ/);
  d.plate = plateLine ? plateOf(' ' + plateLine) : (lblIdx >= 0 ? plateOf(text.slice(lblIdx, lblIdx + 60).replace(/เลขทะเบียน|ทะเบียนรถ/, ' ')) : '');
  // อ่านได้แต่ตัวเลข (ตัวอักษรไทยหาย) → เก็บไว้เตือนให้ลูกค้าแก้
  const warn = [];
  if (!d.plate) {
    // ทะเบียนเขียนมือ/ขีดฆ่า: OCR อ่านตัวอักษรไทยเป็นตัวเลข เช่น "719 2040" → เตือนให้ลูกค้าพิมพ์เอง
    const near = (text.match(/(?:รายการจดทะเบียน\s{0,4}(\d{1,3}[ \t]\d{1,4}|\d{6,8})(?=\s))|(?:(?:^|\n)[ \t]*(\d{1,3}[ \t]\d{1,4}|\d{6,8})[ \t]*(?:\n[ \t]*)?รายการจดทะเบียน)/) || []);
    const pl = near[1] || near[2] || lines.find(l => /^\d{1,3}\s\d{1,4}$/.test(l));
    if (pl) warn.push('plate=' + pl);
  }

  // จังหวัดทะเบียน: จังหวัดแรกที่ตามหลังคำว่า "จังหวัด" (ก่อนส่วนเจ้าของรถ)
  const ownerIdx = idxOf(/ผู้ถือกรรมสิทธิ์|ผู้เอาประกันภัย|ชื่อผู้เอาประกัน|เจ้าของรถ/);
  const vehPart = ownerIdx > 0 ? text.slice(0, ownerIdx) : text;
  const jIdx = vehPart.search(/จังหวัด/);
  const afterPlate = d.plate ? text.slice(text.search(new RegExp(d.plate.replace(' ', '\\s?-?\\s?'))) + d.plate.length, text.search(new RegExp(d.plate.replace(' ', '\\s?-?\\s?'))) + d.plate.length + 40) : '';
  const nearPlate = afterPlate ? findFirstProvince_(afterPlate) : '';
  d.plateProvince = (jIdx >= 0 ? findFirstProvince_(vehPart.slice(jIdx)) : '') || nearPlate || findFirstProvince_(vehPart);

  // "(รย. 1)" — ตัวเลขต้องอยู่บรรทัดเดียวกัน หรือบรรทัด "12 ) ลักษณะ"; ไม่งั้นเดาจากประเภทรถ
  let ry = text.match(/รย\.?[ \t]*(\d{1,2})(?!\d)/) || (/รย\./.test(text) ? text.match(/(?:^|\n)[ \t]*(\d{1,2})[ \t]*\)/) : null);
  if (!ry) {
    const ryByType = [[/รถจักรยานยนต์/, '12'], [/รถยนต์นั่งส่วนบุคคลเกิน ?7/, '2'], [/รถยนต์บรรทุกส่วนบุคคล/, '3'], [/รถยนต์นั่งส่วนบุคคลไม่เกิน ?7|รถยนต์นั่งส่วนบุคคล/, '1']];
    const flat = text.replace(/\s+/g, '');
    const hit = ryByType.find(([re]) => re.test(flat.replace(/(\d)/g, ' $1')) || re.test(flat));
    if (hit) ry = [null, hit[1]];
  }
  d.ryType = ry ? 'รย.' + ry[1] : '';
  d.vehicleType = (ry && ry[1] === '12') || /จักรยานยนต์|1\.30[A-D]?/.test(text) ? 'motorcycle'
    : (ry || /รถยนต์|เก๋ง|กระบะ|1\.[124]0/.test(text) ? 'car' : '');
  const fu = text.match(/เชื้อเพลิง[\s\S]{0,40}?(ไฟฟ้า|เบนซิน|ดีเซล|ไฮบริด|LPG|NGV)/) || text.match(/(ไฟฟ้า|เบนซิน|ดีเซล|ไฮบริด)/);
  d.fuel = fu ? fu[1] : '';

  const upper = text.toUpperCase();
  d.brand = BRANDS.find(b => upper.indexOf(b) >= 0) || '';
  if (d.brand === 'HARLEY DAVIDSON') d.brand = 'HARLEY-DAVIDSON';
  if (d.brand === 'MERCEDES BENZ') d.brand = 'MERCEDES-BENZ';

  // เลขตัวถัง / เลขเครื่อง: ตัวอักษรผสมตัวเลข 10–20 ตัว
  // OCR ชอบใส่จุดกลางเลข เช่น "ML.HJA1680.J5005737" → ตัดจุดออกก่อน
  const upperNd = upper.replace(/([A-Z0-9])\.(?=[A-Z0-9])/g, '$1');
  const codes = (upperNd.match(/\b[A-Z0-9]{10,20}\b/g) || []).filter(c => /[A-Z]/.test(c) && /\d/.test(c));
  // เลขตัวรถที่อยู่หลังป้าย "เลขตัวรถ" บรรทัดเดียวกัน (รถเก่าอาจมีขีด เช่น SS40GC-950114)
  const chLbl = upperNd.match(/(?:เลขตัวรถ|เลขตวรถ|เลขตัวถัง)[ \t:]*([A-Z0-9][A-Z0-9\-]{7,22}[A-Z0-9])(?=\s|$)/);
  // เลขตัวถังปกติ 17 ตัว; ถ้าไม่มี ห้ามเอาเลขเครื่องยนต์/ถังแก๊สมาใช้แทน
  d.chassis = (chLbl && /[A-Z]/.test(chLbl[1]) && /\d/.test(chLbl[1]) ? chLbl[1] : '') || codes.find(c => c.length === 17) || codes.find(c => {
    const i = upperNd.indexOf(c); return !/เครื่องยนต์|มอเตอร์|ถังแก๊ส/.test(upperNd.slice(Math.max(0, i - 40), i));
  }) || '';

  // รุ่น: บรรทัดภาษาอังกฤษที่ไม่ใช่ยี่ห้อและไม่ใช่เลขตัวถัง/เครื่อง
  const brandWords = d.brand ? d.brand.split(/[\s\-]/) : [];
  // ตัดบรรทัดขยะ: ตัวพิมพ์เล็กล้วน (OCR ลายมือ เช่น "bbo"), บรรทัดที่มีป้ายเลขเครื่อง/ตัวรถ, สั้นกว่า 3 ตัว
  const modelLine = lines.map(l => /[A-Z]/.test(l) && !/ตัวรถ|ตวรถ|เครื่อง|ถังแก๊ส|ถุงแกส/.test(l) ? l : '')
    .map(l => l.replace(/[ก-๙().:]+/g, ' ').replace(/\s+/g, ' ').trim().toUpperCase())
    .find(l => /^[A-Z][A-Z0-9 .\-\/]{2,30}$/.test(l) && !/\/$/.test(l) && l !== d.brand && !brandWords.includes(l)
      && codes.indexOf(l) < 0 && !(l.replace(/[^A-Z0-9]/g, '').length >= 10 && /\d/.test(l)) && !/^(H|CC|KG|ID|BNA)$/.test(l)
      && !/INSURANCE|ASSURANCE|MSIG|TOKIO|CHUBB|AXA|ALLIANZ|DHIPAYA|VIRIYA|ERGO|SOMPO|AIOI|MITSUI|GENERALI|DEVES|INDARA|NAVAKIJ|BANK|LEASING|CO\.?,? ?LTD|PUBLIC/.test(l));
  const modelLabel = text.match(/(?:แบบ|รุ่น)\s*:?\s*([A-Z][A-Z0-9 .\-\/]{1,30})/);
  d.model = (modelLabel ? modelLabel[1] : modelLine || '').trim();

  // ซีซี (OCR มักอ่าน "ซีซี" เป็น ชช/ซซ)
  // "4 สูบ 1997 ซีซี" → ตัวเลขหน้าคำว่า ซีซี (บรรทัดเดียวกัน) ก่อน แล้วค่อยดูตัวเลขหลัง
  let cc = text.match(/(\d{2,4})(?:\.\d{1,2})?[ \t]*(?:\n[ \t]*){0,2}(?:ซีซี|ซีซ|ซซี|ชช|ซซ|cc|CC)/) || text.match(/(?:ซีซี|ซซ|ชช|ซีช|ชีซี|cc|CC)\s*\n*\s*(\d{2,4})(?!\d)/);
  if (!cc) { // ไม่มีป้าย ซีซี: เอาตัวเลขแรกหลังบรรทัด "สูบ" (OCR ลายมือ b=6, o=0)
    const sIdx = text.search(/(?:^|\n)[ \t]*(?:จำนวน[ \t]*)?(?:สูบ|สบ)[ \t]*(?=\n|$)/);
    if (sIdx >= 0) {
      const tok = text.slice(sIdx, sIdx + 120).split(/\s+/).map(t => t.replace(/\.\d{1,2}$/, ''))
        .map(t => /^[0-9bBoOlI]{3,4}$/.test(t) ? t.replace(/[bB]/g, '6').replace(/[oO]/g, '0').replace(/[lI]/g, '1') : t)
        .find(t => /^\d{3,4}$/.test(t) && Number(t) >= 50 && Number(t) <= 8000);
      if (tok) cc = [null, tok];
    }
  }
  d.cc = cc ? cc[1] : '';

  // สี
  const colorRe = new RegExp('^(?:สี\\s*)?((?:' + COLORS.join('|') + ')(?:\\s*[-/]\\s*(?:' + COLORS.join('|') + '))*)$');
  const colorLine = lines.map(l => l.replace(/^สี\s*:?\s*/, '')).find(l => colorRe.test(l));
  const colorInline = text.match(new RegExp('(?:^|\\s)สี\\s*:?\\s*(' + COLORS.join('|') + ')(?=\\s|$)', 'm'));
  const CAL = { 'ดา': 'ดำ', 'ขาร': 'ขาว', 'เา': 'เทา', 'บรอนช์': 'บรอนซ์' };
  const sLine = lines.find(l => /^สี[ \t:]+\S/.test(l));
  const sTokens = sLine ? sLine.replace(/^สี[ \t:]*/, '').split(/[\s\-\/]+/).map(t => CAL[t] || t) : [];
  const sColors = []; for (const t of sTokens) { if (COLORS.indexOf(t) >= 0) sColors.push(t); else break; }
  d.color = sColors.length ? sColors.join('') : colorLine ? colorLine.match(colorRe)[1].replace(/\s+/g, '') : (colorInline ? colorInline[1] : '');
  if (!d.color) { // OCR อ่านวรรณยุกต์/สระหาย เช่น "ดำ" → "ดา"
    const AL = { 'ดา': 'ดำ', 'ด': 'ดำ', 'ขาร': 'ขาว', 'ขา': 'ขาว', 'เทาา': 'เทา', 'บรอนช์': 'บรอนซ์', 'บรอนซ': 'บรอนซ์' };
    const al = lines.map(l => l.replace(/^สี\s*:?\s*/, '')).find(l => AL[l]);
    if (al) d.color = AL[al];
  }

  // วันที่: วันจดทะเบียน = วันแรกในส่วนรถ, วันเกิด = วันแรกหลังคำว่า "วันเกิด" ในส่วนเจ้าของ
  const dates = findThaiDates_(text);
  const regDate = dates.find(x => ownerIdx < 0 || x.index < ownerIdx);
  const modelYear = text.match(/รุ่นปี[^\d]{0,15}(\d{4})/) || text.match(/(?:^|\n)(20\d{2}|19\d{2})(?=\D)/);
  d.year = regDate ? String(regDate.year) : (modelYear ? String(Number(modelYear[1]) + 543) : '');
  // วันเริ่มคุ้มครอง = วันครบรอบวันจดทะเบียนครั้งถัดไป (ตรงกับวันสิ้นอายุภาษี) ลูกค้าเปลี่ยนได้
  if (regDate) d.startDate = nextAnniversary_(regDate.value);
  // รถติดไฟแนนซ์: ผู้ถือกรรมสิทธิ์เป็นบริษัท ให้ใช้ "ผู้ครอบครอง" เป็นผู้เอาประกัน
  const possIdx = text.search(/ผู้ครอบครอง\s*:?\s*(?:นางสาว|นาง|นาย|น\.ส\.)/);
  const personIdx = possIdx >= 0 ? possIdx : ownerIdx;
  const bIdx = text.indexOf('วันเกิด', Math.max(0, personIdx));
  const nowBE = Number(Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy')) + 543;
  const adults = dates.filter(x => x.year <= nowBE - 15 && x.year >= nowBE - 100);
  const birth = (bIdx >= 0 ? adults.find(x => x.index > bIdx) : null) || (possIdx >= 0 ? adults[adults.length - 1] : null);
  // สำรอง: วันที่ผู้ใหญ่ที่เก่าที่สุดหลังหัวข้อเจ้าของ (วันเกิดมักเก่ากว่าวันครอบครอง)
  const birth2 = birth || adults.filter(x => personIdx < 0 || x.index > personIdx).sort((a, b) => a.year - b.year)[0];
  d.birthDate = birth2 ? birth2.value : '';

  // ชื่อเจ้าของ: ชื่อแรกหลังหัวข้อเจ้าของ (ข้ามชื่อเจ้าหน้าที่ด้านบน)
  const nameRe = /(นางสาว|นาง|นาย|น\.ส\.)\s*([ก-๙]{2,})\s+([ก-๙]{2,})/g;
  let nm, owner = null;
  while ((nm = nameRe.exec(text))) { if (personIdx < 0 || nm.index >= personIdx) { owner = nm; break; } }
  if (owner) { d.title = owner[1] === 'น.ส.' ? 'นางสาว' : owner[1]; d.firstName = owner[2]; d.lastName = owner[3]; }

  // เลขบัตรประชาชน: 13 หลักที่ checksum ถูก
  // เลขบุคคล (ไม่เอาเลขนิติบุคคลที่ขึ้นต้นด้วย 0) เลือกตัวที่อยู่หลังหัวข้อผู้เอาประกันก่อน
  const idRe = /\d[\d \-]{11,20}\d/g; let im; const ids = [];
  while ((im = idRe.exec(text))) { const v = im[0].replace(/\D/g, ''); if (v.length === 13 && v[0] !== '0' && validThaiId_(v)) ids.push({ v, i: im.index }); }
  d.idCard = ((ids.find(x => x.i > personIdx) || ids[0]) || {}).v || '';
  if (!d.idCard) {
    const bad = (text.match(/\d[\d \-]{11,20}\d/g) || []).map(s => s.replace(/\D/g, '')).filter(v => v.length === 13 && v[0] !== '0');
    if (bad.length) warn.push('idCard=' + bad[bad.length - 1]);
  }

  // ที่อยู่: หลังคำว่า "ที่อยู่" ในส่วนเจ้าของ ถึง "โทร" / "ผู้ครอบครอง"
  const aIdx = text.indexOf('ที่อยู่', Math.max(0, personIdx));
  if (aIdx >= 0) {
    let seg = text.slice(aIdx + 'ที่อยู่'.length);
    const stop = seg.search(/โทร|ผู้ครอบครอง|สัญญาเช่าซื้อ|เลขที่บัตร|ระยะเวลา|ทะเบียนรถ/);
    if (stop >= 0) seg = seg.slice(0, stop);
    Object.assign(d, parseAddressText_(seg.slice(0, 200)));
  }
  if (!d.houseNo || !d.subdistrict || !d.province) {
    // สำรอง: หาบรรทัดที่ขึ้นด้วยบ้านเลขที่ ในส่วนเจ้าของ แล้วเก็บบรรทัด ต./อ./จังหวัด ที่ตามมา
    const own = text.slice(Math.max(0, personIdx)).split('\n').map(l => l.trim()).filter(Boolean);
    const ai = own.findIndex(l => /^(?:ที่อยู่[ \t]*)?\d{1,5}(?:\/\d{1,4})?[ \t]+(?:หมู่|ม\.|ถนน|ถ\.|ซอย|ซ\.|ต\.|ตำบล|แขวง|บ้าน)/.test(l));
    if (ai >= 0) {
      const parts = [own[ai].replace(/^ที่อยู่[ \t]*/, '')];
      for (const l of own.slice(ai + 1, ai + 6)) {
        if (/^โทร.*\d{6}|สัญญาเช่า/.test(l)) break; // "โทร." เปล่าๆ ข้ามไป
        if (/ต\.|ตำบล|แขวง|อ\.|อำเภอ|เขต|จ\.|จังหวัด/.test(l) || findProvince_(l) || fuzzyProvince_(l)) parts.push(l);
      }
      const a2 = parseAddressText_(parts.join(' '));
      Object.keys(a2).forEach(k => { if (!d[k] && a2[k]) d[k] = a2[k]; });
    }
  }

  const ph = text.match(/0[689]\d[\s\-]?\d{3}[\s\-]?\d{4}/);
  d.phone = ph ? ph[0].replace(/\D/g, '') : '';

  d.ocrWarn = warn.join(';');
  if (!d.vehicleType && d.cc) d.vehicleType = Number(d.cc) <= 750 ? 'motorcycle' : 'car';
  if (d.docType === 'other' && (d.plate || d.chassis)) d.docType = 'registration';
  Object.keys(d).forEach(k => { if (d[k] == null) d[k] = ''; });
  return d;
}

function nextAnniversary_(ddmmyyyy) {
  const p = ddmmyyyy.split('/').map(Number);
  const today = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
  let y = Number(today.slice(0, 4));
  const iso = yy => yy + '-' + pad2_(p[1]) + '-' + pad2_(Math.min(p[0], p[1] === 2 ? 28 : 31));
  if (iso(y) < today) y++;
  // ต่อภาษีล่วงหน้าได้ 90 วัน: ถ้าวันครบรอบยังไกลกว่านั้น แปลว่าเลยกำหนดแล้ว → เริ่มคุ้มครองวันนี้
  const days = (new Date(iso(y)) - new Date(today)) / 86400000;
  if (days > 90) return today.slice(8, 10) + '/' + today.slice(5, 7) + '/' + (Number(today.slice(0, 4)) + 543);
  return pad2_(Math.min(p[0], p[1] === 2 ? 28 : 31)) + '/' + pad2_(p[1]) + '/' + (y + 543);
}

// OCR อ่านต้นชื่อจังหวัดเพี้ยน เช่น "คงจะเชิงเทรา" → ฉะเชิงเทรา (เทียบท้ายชื่อ ≥ 5 ตัว)
function fuzzyProvince_(s) {
  for (const p of PROVINCES_BY_LEN) { if (p.length >= 6 && s.indexOf(p.slice(-Math.max(5, p.length - 2))) >= 0) return p; }
  return '';
}
function findFirstProvince_(s) {
  let best = '', bestIdx = Infinity;
  PROVINCES_BY_LEN.forEach(p => { const i = s.indexOf(p); if (i >= 0 && i < bestIdx) { bestIdx = i; best = p; } });
  return best;
}

/* ======================= Flex ======================= */

function fullName_(o) { return [o.title + o.firstName, o.lastName].filter(Boolean).join(' '); }
function fullAddr_(o) {
  return [o.houseNo, o.moo && 'หมู่ ' + o.moo, o.village, o.soi && 'ซ.' + o.soi, o.road && 'ถ.' + o.road,
    o.subdistrict && 'ต.' + o.subdistrict, o.district && 'อ.' + o.district, o.province && 'จ.' + o.province, o.zipcode].filter(Boolean).join(' ');
}
function warnOf_(o, key) { const m = String(o.ocrWarn || '').split(';').find(x => x.indexOf(key + '=') === 0); return m ? m.slice(key.length + 1) : ''; }
function maskId_(id) { return id ? id.slice(0, 1) + '-xxxx-xxxxx-' + id.slice(10, 12) + '-' + id.slice(12) : ''; }

function summaryFlex_(o) {
  const row = (label, val, key) => {
    const w = !val && key ? warnOf_(o, key) : '';
    return { type: 'box', layout: 'baseline', spacing: 'sm', contents: [
      { type: 'text', text: label, size: 'sm', color: '#888888', flex: 3 },
      { type: 'text', text: val || (w ? '⚠️ อ่านได้ ' + w + ' (ไม่ครบ/ไม่ถูกต้อง)' : '— ยังไม่มี —'), size: 'sm', wrap: true, flex: 6, color: val ? '#222222' : (w ? '#F57C00' : '#E53935'), weight: val ? 'regular' : 'bold' }
    ] };
  };
  const sep = { type: 'separator', margin: 'md' };
  return {
    type: 'flex', altText: 'ตรวจสอบข้อมูล พ.ร.บ. ' + (o.plate || ''),
    contents: {
      type: 'bubble',
      header: { type: 'box', layout: 'vertical', backgroundColor: '#06C755', contents: [
        { type: 'text', text: 'ตรวจสอบข้อมูล พ.ร.บ.', color: '#FFFFFF', weight: 'bold', size: 'lg' },
        { type: 'text', text: 'เลขที่รายการ ' + o.orderId, color: '#E8FFF0', size: 'xs' }] },
      body: { type: 'box', layout: 'vertical', spacing: 'sm', contents: [
        { type: 'text', text: '🚗 ข้อมูลรถ', weight: 'bold', size: 'sm' },
        row('ทะเบียน', o.plate ? o.plate + ' ' + (o.plateProvince || '') : '', 'plate'),
        row('จังหวัดทะเบียน', o.plateProvince),
        row('ประเภท', (o.vehicleType === 'motorcycle' ? 'รถจักรยานยนต์' : (o.vehicleType ? 'รถยนต์ ' + (o.ryType || '') : '')) + (o.fuel === 'ไฟฟ้า' ? ' (ไฟฟ้า)' : '')),
        row('ยี่ห้อ/รุ่น', [o.brand, o.model].filter(Boolean).join(' ')),
        row('ปีจดทะเบียน', o.year),
        row('ซีซี', o.cc),
        row('เลขตัวถัง', o.chassis),
        row('สี', o.color),
        sep,
        { type: 'text', text: '👤 ผู้เอาประกัน', weight: 'bold', size: 'sm', margin: 'md' },
        row('ชื่อ', fullName_(o)),
        row('เลขบัตร', maskId_(o.idCard), 'idCard'),
        row('วันเกิด', o.birthDate),
        row('มือถือ', o.phone),
        row('ที่อยู่', fullAddr_(o)),
        sep,
        { type: 'text', text: '📅 ความคุ้มครอง 1 ปี', weight: 'bold', size: 'sm', margin: 'md' },
        row('เริ่มคุ้มครอง', o.startDate)
      ] },
      footer: { type: 'box', layout: 'vertical', spacing: 'sm', contents: [
        { type: 'button', style: 'secondary', height: 'sm', action: { type: 'datetimepicker', label: '📅 เลือกวันเริ่มคุ้มครอง', data: 'a=date&id=' + o.orderId, mode: 'date',
          min: Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd') } },
        { type: 'box', layout: 'horizontal', spacing: 'sm', contents: [
          { type: 'button', style: 'secondary', height: 'sm', action: { type: 'postback', label: '✏️ แก้ไข', data: 'a=edit&id=' + o.orderId, displayText: 'แก้ไขข้อมูล' } },
          { type: 'button', style: 'primary', color: '#06C755', height: 'sm', action: { type: 'postback', label: '✅ ยืนยัน', data: 'a=confirm&id=' + o.orderId, displayText: 'ยืนยันข้อมูล' } }
        ] }
      ] }
    }
  };
}

function approvalFlex_(o) {
  return {
    type: 'flex', altText: 'อนุมัติชำระ พ.ร.บ. ' + o.plate,
    contents: { type: 'bubble',
      body: { type: 'box', layout: 'vertical', spacing: 'sm', contents: [
        { type: 'text', text: '💳 รออนุมัติชำระ', weight: 'bold', size: 'lg' },
        { type: 'text', text: o.orderId, size: 'xs', color: '#888888' },
        { type: 'text', wrap: true, size: 'sm', text:
          'ทะเบียน: ' + o.plate + ' ' + o.plateProvince + '\n' +
          'รถ: ' + o.brand + ' ' + o.model + ' ' + o.cc + 'cc\n' +
          'ตัวถัง: ' + o.chassis + '\n' +
          'ผู้เอาประกัน: ' + fullName_(o) + '\n' +
          'เริ่มคุ้มครอง: ' + o.startDate + '\n' +
          'บริษัท/แพ็กเกจ: ' + (o.insurer || '-') + ' ' + (o.packageName || '') + '\n' +
          'ยอดชำระ: ' + (o.premium || '-') + ' บาท' + (o.note ? '\nหมายเหตุ: ' + o.note : '') }
      ] },
      footer: { type: 'box', layout: 'horizontal', spacing: 'sm', contents: [
        { type: 'button', style: 'secondary', action: { type: 'postback', label: '❌ ไม่อนุมัติ', data: 'a=reject&id=' + o.orderId, displayText: 'ไม่อนุมัติ ' + o.orderId } },
        { type: 'button', style: 'primary', color: '#06C755', action: { type: 'postback', label: '✅ อนุมัติชำระ', data: 'a=approve&id=' + o.orderId, displayText: 'อนุมัติ ' + o.orderId } }
      ] } }
  };
}

/* ======================= Worker API (บอทบนคอมเรียก) ======================= */

function workerApi_(b) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (b.action === 'next') {
      const o = findOrders_(r => r.status === 'CONFIRMED')[0];
      if (!o) return { ok: true, order: null };
      updateOrder_(o.orderId, { status: 'PROCESSING', note: '' });
      return { ok: true, order: getOrder_(o.orderId) };
    }
    if (b.action === 'status') {
      const o = getOrder_(b.id);
      return { ok: true, status: o && o.status };
    }
    if (b.action === 'update') {
      const fields = Object.assign({}, b.fields || {});
      if (b.status) fields.status = b.status;
      updateOrder_(b.id, fields);
      const o = getOrder_(b.id);
      if (b.status === 'AWAIT_APPROVAL') pushAdmin_([approvalFlex_(o)]);
      if (b.status === 'NEED_INFO') {
        push_(o.lineUserId, [needPrompt_(o)]);
        notifyAdmin_('❓ ' + o.orderId + ' (' + o.plate + ') ส่งให้ลูกค้าเลือก' + (NEED_LABEL[o.needField] || o.needField) + ' แล้ว\n' + (o.note || ''));
      }
      if (b.status === 'ERROR') notifyAdmin_('⚠️ บอทกรอกไม่สำเร็จ ' + o.orderId + ' (' + o.plate + ')\n' + (o.note || ''));
      if (b.status === 'PAID') {
        push_(o.lineUserId, [txt_(thankYou_(o))]);
        notifyAdmin_('✅ ชำระแล้ว ' + o.orderId + ' ' + o.plate + (o.policyNo ? '\nกรมธรรม์ ' + o.policyNo : ''));
      }
      return { ok: true };
    }
    return { ok: false, error: 'unknown action' };
  } finally {
    lock.releaseLock();
  }
}

/* ======================= ถามข้อมูลเพิ่มจากลูกค้า (บอทหาตัวเลือกบนเว็บ 724 ไม่เจอ) ======================= */

function needOptions_(o) { try { return JSON.parse(o.needOptions || '[]'); } catch (e) { return []; } }

function needPrompt_(o) {
  const label = NEED_LABEL[o.needField] || 'ข้อมูล', opts = needOptions_(o);
  const items = opts.slice(0, 12).map((v, i) => ({ type: 'action', action: { type: 'postback', label: v.slice(0, 20), data: 'a=need&id=' + o.orderId + '&i=' + i, displayText: v.slice(0, 300) } }));
  items.push({ type: 'action', action: { type: 'postback', label: '✏️ พิมพ์เอง', data: 'a=needtype&id=' + o.orderId, displayText: 'พิมพ์' + label + 'เอง' } });
  const cur = o[o.needField] ? ' "' + o[o.needField] + '"' : '';
  return { type: 'text', quickReply: { items },
    text: 'ขออภัยค่ะ 🙏 ระบบไม่พบ' + label + cur + ' ในรายการของบริษัทประกัน\nกรุณาเลือก' + label + 'ของรถท่านจากปุ่มด้านล่าง หรือพิมพ์หมายเลขค่ะ\n\n' +
      opts.slice(0, 40).map((v, i) => (i + 1) + '. ' + v).join('\n') };
}

function applyNeed_(ev, o, value) {
  const f = o.needField, v = f === 'year' ? String(value).slice(0, 4) : String(value);
  const upd = { status: 'CONFIRMED', needField: '', needOptions: '', note: '' };
  upd[f] = v;
  if (f === 'model') upd.subModel = '';
  updateOrder_(o.orderId, upd);
  reply_(ev.replyToken, [txt_('ขอบคุณค่ะ 🙏 บันทึก' + (NEED_LABEL[f] || '') + ' "' + v + '" แล้ว\nระบบกำลังดำเนินการต่อให้ท่านค่ะ')]);
  notifyAdmin_('✅ ลูกค้าเลือก' + (NEED_LABEL[f] || f) + ' "' + v + '" แล้ว (' + o.orderId + ') บอทจะทำต่อ');
}

function thankYou_(o) {
  const end = o.startDate ? o.startDate.replace(/(\d+)$/, y => String(Number(y) + 1)) : '';
  return 'เรียน คุณ' + o.firstName + ' ' + o.lastName + '\n\n' +
    'ระบบได้ดำเนินการทำ พ.ร.บ. ให้ท่านเรียบร้อยแล้วค่ะ ✅\n\n' +
    '🚗 ทะเบียน: ' + o.plate + ' ' + o.plateProvince + '\n' +
    '🛵 รถ: ' + o.brand + ' ' + o.model + '\n' +
    (o.insurer ? '🏢 บริษัทประกัน: ' + o.insurer + '\n' : '') +
    (o.policyNo ? '📄 เลขที่กรมธรรม์: ' + o.policyNo + '\n' : '') +
    '📅 ระยะเวลาคุ้มครอง: ' + o.startDate + ' ถึง ' + end + '\n' +
    (o.premium ? '💰 เบี้ยประกัน: ' + o.premium + ' บาท\n' : '') +
    '\nขอบพระคุณที่ไว้วางใจใช้บริการค่ะ 🙏\nหากมีข้อสงสัยเพิ่มเติม สามารถสอบถามผ่านแชทนี้ได้ตลอดเวลานะคะ';
}

/* ======================= Sheet ======================= */

function sheet_() { return SpreadsheetApp.openById(cfg('SHEET_ID')).getSheetByName('Orders'); }

function readAll_() {
  const sh = sheet_();
  const n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, COLS.length).getDisplayValues().map((r, i) => {
    const o = { _row: i + 2 }; COLS.forEach((c, j) => o[c] = r[j]); return o;
  });
}
function findOrders_(fn) { return readAll_().filter(fn); }
function getOrder_(id) { return readAll_().find(r => r.orderId === id) || null; }

function insertOrder_(o) {
  const now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  o.createdAt = now; o.updatedAt = now;
  sheet_().appendRow(COLS.map(c => o[c] == null ? '' : String(o[c])));
}

function updateOrder_(id, fields) {
  const o = getOrder_(id);
  if (!o) throw new Error('order not found ' + id);
  fields.updatedAt = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  const row = COLS.map(c => c in fields ? String(fields[c] == null ? '' : fields[c]) : o[c]);
  sheet_().getRange(o._row, 1, 1, COLS.length).setValues([row]);
}

/* ======================= LINE API ======================= */

function lineFetch_(url, payload) {
  const res = UrlFetchApp.fetch(url, {
    method: payload ? 'post' : 'get', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + cfg('LINE_TOKEN') },
    payload: payload ? JSON.stringify(payload) : undefined
  });
  if (res.getResponseCode() >= 300) console.error('LINE ' + res.getResponseCode() + ' ' + res.getContentText());
  return res;
}
function reply_(token, messages) { lineFetch_('https://api.line.me/v2/bot/message/reply', { replyToken: token, messages }); }
function push_(to, messages) { if (to) lineFetch_('https://api.line.me/v2/bot/message/push', { to, messages }); }
function pushAdmin_(messages) { push_(cfg('ADMIN_USER_ID'), messages); }
function notifyAdmin_(text) { pushAdmin_([txt_(text)]); }
function lineContent_(id) { return lineFetch_('https://api-data.line.me/v2/bot/message/' + id + '/content').getBlob(); }
function profileName_(u) {
  try { return JSON.parse(lineFetch_('https://api.line.me/v2/bot/profile/' + u).getContentText()).displayName || ''; } catch (e) { return ''; }
}

/* ======================= utils ======================= */

function txt_(t) { return { type: 'text', text: t }; }
function pad2_(n) { return ('0' + n).slice(-2); }
function parseQs_(s) { const o = {}; (s || '').split('&').forEach(p => { const [k, v] = p.split('='); o[k] = decodeURIComponent(v || ''); }); return o; }
function ok_() { return ContentService.createTextOutput('OK'); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ======================= ตั้งค่า Webhook ของ LINE (รันครั้งเดียวจาก editor) ======================= */
const WEBAPP_URL = 'https://script.google.com/macros/s/AKfycbwlxZYfcugWyDlQXz7opUmyGt6FDjsCJCagooXg74AqOZg0QGVOGW5XyodIX-dGIfqO/exec';

function setupLineWebhook() {
  const h = { Authorization: 'Bearer ' + cfg('LINE_TOKEN') };
  const put = UrlFetchApp.fetch('https://api.line.me/v2/bot/channel/webhook/endpoint', {
    method: 'put', contentType: 'application/json', headers: h, muteHttpExceptions: true,
    payload: JSON.stringify({ endpoint: WEBAPP_URL })
  });
  Logger.log('ตั้ง Webhook URL: ' + put.getResponseCode() + ' ' + put.getContentText());
  const info = UrlFetchApp.fetch('https://api.line.me/v2/bot/channel/webhook/endpoint', { headers: h, muteHttpExceptions: true });
  Logger.log('สถานะ Webhook: ' + info.getContentText());
  const test = UrlFetchApp.fetch('https://api.line.me/v2/bot/channel/webhook/test', {
    method: 'post', contentType: 'application/json', headers: h, muteHttpExceptions: true, payload: JSON.stringify({ endpoint: WEBAPP_URL })
  });
  Logger.log('ทดสอบ Webhook: ' + test.getContentText());
  const bot = UrlFetchApp.fetch('https://api.line.me/v2/bot/info', { headers: h, muteHttpExceptions: true });
  Logger.log('บอท: ' + bot.getContentText());
}
/**
 * TADAInsure (พรบ555) — LINE OA → อ่านเอกสารด้วย OCR ของ Google Drive (ฟรี) → ยืนยันกับลูกค้า → Google Sheet → คิวให้บอทกรอกเว็บ 724
 *
 * ตั้งค่าใน Project Settings > Script Properties:
 *   LINE_TOKEN       Channel access token (long-lived) จาก LINE Developers
 *   WORKER_SECRET    รหัสลับยาวๆ ที่ตั้งเอง (ใส่ให้ตรงกับ .env ของบอทบนคอม)
 *   ADMIN_USER_ID    LINE userId ของพี่ (ทัก "myid" ไปที่ OA เพื่อดูค่า)
 *   REPLY_KEYWORD    (ไม่ใส่ก็ได้) "1" = ให้สคริปต์ตอบคำว่า พรบ555 เอง, ว่าง = ปล่อยให้ Auto-reply ของ OA Manager ตอบ
 * จากนั้นรันฟังก์ชัน setup() หนึ่งครั้ง
 */

const FOLDER_ID = '1SLJEus1rtwomsHtFc2-rCGSSV8eMPoiD';
const KEYWORD = 'พรบ555';
const PROPS = PropertiesService.getScriptProperties();
const cfg = (k, d) => PROPS.getProperty(k) || d;

const COLS = ['orderId', 'createdAt', 'updatedAt', 'status', 'lineUserId', 'displayName', 'docType',
  'vehicleType', 'ryType', 'plate', 'plateProvince', 'brand', 'model', 'year', 'cc', 'chassis', 'color',
  'title', 'firstName', 'lastName', 'idCard', 'birthDate', 'phone',
  'houseNo', 'moo', 'village', 'soi', 'road', 'subdistrict', 'district', 'province', 'zipcode',
  'startDate', 'insurer', 'packageName', 'premium', 'policyNo', 'note', 'imageFileId', 'fuel', 'ocrWarn', 'subModel', 'needField', 'needOptions'];

// สถานะ: NEW → CONFIRMED → PROCESSING → AWAIT_APPROVAL → APPROVED → PAID
//         (REJECTED / ERROR / CANCELLED)
const STATUS_TH = {
  NEW: 'รอลูกค้ายืนยัน', CONFIRMED: 'รอบอทกรอกเว็บ', PROCESSING: 'บอทกำลังกรอก',
  AWAIT_APPROVAL: 'รอพี่อนุมัติชำระ', APPROVED: 'อนุมัติแล้ว', PAID: 'ชำระแล้ว',
  REJECTED: 'ไม่อนุมัติ', ERROR: 'ผิดพลาด', CANCELLED: 'ยกเลิก', NEED_INFO: 'รอลูกค้าเลือกข้อมูลเพิ่ม'
};
const NEED_LABEL = { model: 'รุ่นรถ', brand: 'ยี่ห้อรถ', subModel: 'รุ่นย่อย', year: 'ปีที่จดทะเบียน', color: 'สีรถ', plateProvince: 'จังหวัดทะเบียน', title: 'คำนำหน้า' };

const EDIT_FIELDS = [
  ['plate', 'ทะเบียน', 'เช่น 1กจ 33'],
  ['plateProvince', 'จังหวัดทะเบียน', 'เช่น อุตรดิตถ์'],
  ['brand', 'ยี่ห้อรถ', 'เช่น HONDA'],
  ['model', 'รุ่นรถ', 'เช่น WAVE 110I'],
  ['year', 'ปีจดทะเบียน', 'ปี พ.ศ. เช่น 2561'],
  ['cc', 'ซีซี', 'ตัวเลข เช่น 125'],
  ['chassis', 'เลขตัวถัง', ''],
  ['color', 'สีรถ', ''],
  ['name', 'ชื่อ-นามสกุล', 'เช่น นายสมชาย ใจดี'],
  ['idCard', 'เลขบัตรประชาชน', '13 หลัก'],
  ['birthDate', 'วันเกิด', 'วว/ดด/ปปปป (พ.ศ.) เช่น 11/07/2524'],
  ['phone', 'เบอร์มือถือ', '10 หลัก'],
  ['address', 'ที่อยู่', 'บ้านเลขที่ หมู่ ตำบล อำเภอ จังหวัด']
];

/* ======================= Setup ======================= */

function setup() {
  const folder = DriveApp.getFolderById(FOLDER_ID);
  let sheetId = cfg('SHEET_ID');
  if (!sheetId) {
    const ss = SpreadsheetApp.create('พรบ555 - รายการลูกค้า');
    DriveApp.getFileById(ss.getId()).moveTo(folder);
    sheetId = ss.getId();
    PROPS.setProperty('SHEET_ID', sheetId);
  }
  const ss = SpreadsheetApp.openById(sheetId);
  let sh = ss.getSheetByName('Orders');
  if (!sh) {
    sh = ss.getSheets()[0];
    sh.setName('Orders');
  }
  sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.getRange('A:AZ').setNumberFormat('@'); // เก็บทุกช่องเป็นข้อความ กันเลข 0 หน้าหาย
  if (!cfg('IMAGE_FOLDER_ID')) {
    PROPS.setProperty('IMAGE_FOLDER_ID', folder.createFolder('เอกสารลูกค้า').getId());
  }
  if (!cfg('WORKER_SECRET')) PROPS.setProperty('WORKER_SECRET', Utilities.getUuid() + Utilities.getUuid());
  Logger.log('Sheet: ' + ss.getUrl());
  Logger.log('WORKER_SECRET: ' + cfg('WORKER_SECRET'));
}

/* ======================= Entry ======================= */

function doGet() {
  return ContentService.createTextOutput('พรบ555 OK');
}

function doPost(e) {
  let body = {};
  try { body = JSON.parse((e.postData && e.postData.contents) || '{}'); } catch (err) { return ok_(); }

  if (body.events) {
    body.events.forEach(ev => {
      try { handleEvent_(ev); } catch (err) {
        console.error(err && err.stack || err);
        notifyAdmin_('⚠️ สคริปต์ผิดพลาด: ' + err);
      }
    });
    return ok_();
  }
  if (body.secret) {
    if (body.secret !== cfg('WORKER_SECRET')) return json_({ ok: false, error: 'bad secret' });
    try { return json_(workerApi_(body)); } catch (err) { return json_({ ok: false, error: String(err) }); }
  }
  return ok_();
}

/* ======================= LINE events ======================= */

function handleEvent_(ev) {
  const userId = ev.source && ev.source.userId;
  if (!userId) return;

  if (ev.type === 'message') {
    const m = ev.message;
    if (m.type === 'text') return onText_(ev, userId, m.text.trim());
    if (m.type === 'image') return onDocument_(ev, userId, m.id);
    if (m.type === 'file' && /\.pdf$/i.test(m.fileName || '')) return onDocument_(ev, userId, m.id);
    return;
  }
  if (ev.type === 'postback') return onPostback_(ev, userId, ev.postback);
}

function onText_(ev, userId, text) {
  if (text.toLowerCase() === 'myid') return reply_(ev.replyToken, [txt_('userId ของคุณ:\n' + userId)]);

  if (text === KEYWORD) {
    if (cfg('REPLY_KEYWORD') === '1') {
      return reply_(ev.replyToken, [txt_('สวัสดีค่ะ 🙏 บริการต่อ พ.ร.บ.\nกรุณาส่ง "รูปเล่มทะเบียนรถ (หน้ารายการจดทะเบียน)" หรือ "ตารางกรมธรรม์ พ.ร.บ. ฉบับเดิม" มาในแชทนี้ได้เลยค่ะ')]);
    }
    return;
  }

  const edit = getEditState_(userId);
  if (!edit) return;
  const o = getOrder_(edit.id);
  if (o && o.status === 'NEED_INFO' && edit.field === '__need') {
    const opts = needOptions_(o), num = Number(text.trim());
    const pick = (num >= 1 && num <= opts.length) ? opts[num - 1]
      : (opts.find(x => x.toUpperCase() === text.trim().toUpperCase()) || opts.find(x => x.toUpperCase().indexOf(text.trim().toUpperCase()) >= 0) || text.trim());
    clearEditState_(userId);
    return applyNeed_(ev, o, pick);
  }
  if (!o || o.status !== 'NEW') { clearEditState_(userId); return; }

  const upd = {};
  const err = applyEdit_(edit.field, text, upd);
  if (err) return reply_(ev.replyToken, [txt_('❗ ' + err + '\nกรุณาพิมพ์ใหม่อีกครั้งค่ะ')]);
  clearEditState_(userId);
  updateOrder_(o.orderId, upd);
  const n = getOrder_(o.orderId), miss = missingKeys_(n);
  reply_(ev.replyToken, miss.length ? [summaryFlex_(n), missingPrompt_(n, miss)] : [summaryFlex_(n)]);
}

function onDocument_(ev, userId, messageId) {
  const blob = lineContent_(messageId);
  let data;
  try {
    data = ocr_(blob);
  } catch (err) {
    console.error(err);
    return reply_(ev.replyToken, [txt_('ขออภัยค่ะ ระบบอ่านเอกสารไม่สำเร็จ 🙏 กรุณาถ่ายรูปใหม่ให้ชัด ไม่เอียง ไม่มีแสงสะท้อน แล้วส่งมาอีกครั้งนะคะ')]);
  }
  if (!data || data.docType === 'other') {
    return reply_(ev.replyToken, [txt_('ขออภัยค่ะ ไม่พบข้อมูลรถในเอกสารนี้ 🙏 กรุณาส่งรูป "หน้ารายการจดทะเบียน" ในเล่มทะเบียน หรือ "ตารางกรมธรรม์ พ.ร.บ." ค่ะ')]);
  }

  const file = DriveApp.getFolderById(cfg('IMAGE_FOLDER_ID')).createFile(
    blob.setName(Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd-HHmmss') + '-' + (data.plate || 'doc')));

  const order = Object.assign({}, data, {
    orderId: 'P' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10),
    status: 'NEW',
    lineUserId: userId,
    displayName: profileName_(userId),
    imageFileId: file.getId()
  });
  // ยกเลิกใบเก่าที่ยังไม่ยืนยันของลูกค้าคนนี้
  findOrders_(r => r.lineUserId === userId && r.status === 'NEW').forEach(r => updateOrder_(r.orderId, { status: 'CANCELLED', note: 'ส่งเอกสารใหม่' }));
  insertOrder_(order);
  clearEditState_(userId);

  const saved = getOrder_(order.orderId), miss = missingKeys_(saved);
  const msgs = [txt_('ระบบอ่านข้อมูลจากเอกสารได้ดังนี้ค่ะ 👇\nกรุณาตรวจสอบข้อมูล แล้วกด "ยืนยัน" ค่ะ' +
    (saved.startDate ? '\n(วันเริ่มคุ้มครองตั้งให้อัตโนมัติ ' + saved.startDate + ' เปลี่ยนได้ที่ปุ่ม 📅)' : '')), summaryFlex_(saved)];
  if (miss.length) msgs.push(missingPrompt_(saved, miss));
  reply_(ev.replyToken, msgs);
}

function onPostback_(ev, userId, pb) {
  const p = parseQs_(pb.data);
  const isAdmin = userId === cfg('ADMIN_USER_ID');

  if (p.a === 'approve' || p.a === 'reject') {
    if (!isAdmin) return;
    const o = getOrder_(p.id);
    if (!o || o.status !== 'AWAIT_APPROVAL') return reply_(ev.replyToken, [txt_('รายการ ' + p.id + ' สถานะตอนนี้: ' + (o ? STATUS_TH[o.status] : 'ไม่พบ'))]);
    updateOrder_(p.id, { status: p.a === 'approve' ? 'APPROVED' : 'REJECTED' });
    return reply_(ev.replyToken, [txt_(p.a === 'approve' ? '✅ อนุมัติแล้ว บอทจะกดชำระให้ภายในไม่กี่วินาที' : '❌ ไม่อนุมัติ บอทจะหยุดรายการนี้')]);
  }

  const o = getOrder_(p.id);
  if (!o || o.lineUserId !== userId) return;
  if (p.a === 'need' || p.a === 'needtype') {
    if (o.status !== 'NEED_INFO') return reply_(ev.replyToken, [txt_('รายการนี้ ' + STATUS_TH[o.status] + ' แล้วค่ะ')]);
    if (p.a === 'needtype') {
      setEditState_(userId, { id: o.orderId, field: '__need' });
      return reply_(ev.replyToken, [txt_('กรุณาพิมพ์' + (NEED_LABEL[o.needField] || 'ข้อมูล') + ' หรือพิมพ์หมายเลขจากรายการค่ะ')]);
    }
    const v = needOptions_(o)[Number(p.i)];
    if (v == null) return;
    return applyNeed_(ev, o, v);
  }
  if (o.status !== 'NEW') return reply_(ev.replyToken, [txt_('รายการนี้ ' + STATUS_TH[o.status] + ' แล้วค่ะ')]);

  if (p.a === 'date') {
    const d = pb.params && pb.params.date; // yyyy-MM-dd (ค.ศ.)
    if (!d) return;
    const today = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
    if (d < today) return reply_(ev.replyToken, [txt_('❗ วันเริ่มคุ้มครองต้องไม่ย้อนหลังค่ะ กรุณาเลือกใหม่')]);
    const [y, mo, da] = d.split('-');
    updateOrder_(o.orderId, { startDate: da + '/' + mo + '/' + (Number(y) + 543) });
    const n = getOrder_(o.orderId), miss = missingKeys_(n);
    return reply_(ev.replyToken, miss.length ? [summaryFlex_(n), missingPrompt_(n, miss)] : [summaryFlex_(n)]);
  }

  if (p.a === 'edit') {
    return reply_(ev.replyToken, [{
      type: 'text', text: 'ต้องการแก้ไขข้อมูลส่วนไหนคะ?',
      quickReply: { items: EDIT_FIELDS.map(f => ({
        type: 'action', action: { type: 'postback', label: f[1].slice(0, 20), data: 'a=field&id=' + o.orderId + '&f=' + f[0], displayText: 'แก้ไข' + f[1] }
      })) }
    }]);
  }

  if (p.a === 'field') {
    const f = EDIT_FIELDS.find(x => x[0] === p.f);
    if (!f) return;
    setEditState_(userId, { id: o.orderId, field: f[0] });
    return reply_(ev.replyToken, [txt_('กรุณาพิมพ์ ' + f[1] + ' ที่ถูกต้องค่ะ' + (f[2] ? '\n(' + f[2] + ')' : ''))]);
  }

  if (p.a === 'confirm') {
    const miss = missingKeys_(o);
    if (miss.length) return reply_(ev.replyToken, [missingPrompt_(o, miss)]);
    updateOrder_(o.orderId, { status: 'CONFIRMED' });
    clearEditState_(userId);
    reply_(ev.replyToken, [txt_('ได้รับข้อมูลเรียบร้อยแล้วค่ะ 🙏\nกรุณารอสักครู่ ระบบอยู่ระหว่างดำเนินการให้ท่าน')]);
    notifyAdmin_('📥 งาน พ.ร.บ. ใหม่ ' + o.orderId + '\n' + o.plate + ' ' + o.plateProvince + '\n' + fullName_(o) + '\nเริ่มคุ้มครอง ' + o.startDate);
  }
}

/* ======================= Edit helpers ======================= */

function applyEdit_(field, text, upd) {
  const t = text.replace(/\s+/g, ' ').trim();
  switch (field) {
    case 'cc': {
      const n = t.replace(/[^\d]/g, '');
      if (!n) return 'ซีซีต้องเป็นตัวเลข';
      upd.cc = n; return;
    }
    case 'year': {
      let n = Number(t.replace(/[^\d]/g, ''));
      if (n > 1900 && n < 2400) n += 543;
      if (n < 2480 || n > 2700) return 'ปีจดทะเบียนไม่ถูกต้อง';
      upd.year = String(n); return;
    }
    case 'idCard': {
      const n = t.replace(/[^\d]/g, '');
      if (!validThaiId_(n)) return 'เลขบัตรประชาชนไม่ถูกต้อง';
      upd.idCard = n; return;
    }
    case 'phone': {
      const n = t.replace(/[^\d]/g, '');
      if (!/^0\d{9}$/.test(n)) return 'เบอร์มือถือต้องเป็นตัวเลข 10 หลัก ขึ้นต้นด้วย 0';
      upd.phone = n; return;
    }
    case 'birthDate': {
      const m = t.match(/^(\d{1,2})[\/\-. ](\d{1,2})[\/\-. ](\d{4})$/);
      if (!m) return 'รูปแบบวันเกิดไม่ถูกต้อง ตัวอย่าง 11/07/2524';
      let y = Number(m[3]); if (y < 2400) y += 543;
      upd.birthDate = pad2_(m[1]) + '/' + pad2_(m[2]) + '/' + y; return;
    }
    case 'name': {
      const m = t.match(/^(นาย|นางสาว|นาง|น\.ส\.|ด\.ช\.|ด\.ญ\.)?\s*(\S+)\s+(.+)$/);
      if (!m) return 'กรุณาพิมพ์ทั้งชื่อและนามสกุล';
      upd.title = m[1] === 'น.ส.' ? 'นางสาว' : (m[1] || '');
      upd.firstName = m[2]; upd.lastName = m[3]; return;
    }
    case 'plate': {
      const m = t.replace(/\s|-/g, '').match(/^(\d?[ก-ฮ]{1,3})(\d{1,4})$/);
      if (!m) return 'รูปแบบทะเบียนไม่ถูกต้อง ตัวอย่าง 1กข 1234 หรือ กข 1234';
      upd.plate = m[1] + ' ' + m[2]; return;
    }
    case 'chassis':
      upd.chassis = t.replace(/\s/g, '').toUpperCase(); return;
    case 'address': {
      const a = parseAddressText_(t);
      if (!a.province || !a.district || !a.subdistrict) return 'อ่านที่อยู่ไม่ออก กรุณาพิมพ์ให้มี ตำบล อำเภอ จังหวัด';
      ['houseNo', 'moo', 'village', 'soi', 'road', 'subdistrict', 'district', 'province', 'zipcode'].forEach(k => upd[k] = a[k] || '');
      return;
    }
    default:
      upd[field] = t;
  }
}

// [ช่องในชีต, ชื่อที่แสดง, ปุ่มแก้ไข]  (รถไฟฟ้าไม่ต้องมี ซีซี)
const NEED = [['startDate', 'วันเริ่มคุ้มครอง', 'startDate'], ['plate', 'ทะเบียน', 'plate'], ['plateProvince', 'จังหวัดทะเบียน', 'plateProvince'],
  ['brand', 'ยี่ห้อ', 'brand'], ['model', 'รุ่น', 'model'], ['year', 'ปีจดทะเบียน', 'year'], ['cc', 'ซีซี', 'cc'], ['chassis', 'เลขตัวถัง', 'chassis'],
  ['firstName', 'ชื่อ', 'name'], ['lastName', 'นามสกุล', 'name'], ['idCard', 'เลขบัตรประชาชน', 'idCard'], ['birthDate', 'วันเกิด', 'birthDate'],
  ['phone', 'เบอร์มือถือ', 'phone'], ['houseNo', 'บ้านเลขที่', 'address'], ['province', 'ที่อยู่ (จังหวัด)', 'address'], ['district', 'ที่อยู่ (อำเภอ)', 'address'], ['subdistrict', 'ที่อยู่ (ตำบล)', 'address']];

function missingKeys_(o) { return NEED.filter(n => !o[n[0]] && !(n[0] === 'cc' && o.fuel === 'ไฟฟ้า')); }
function missingFields_(o) { return missingKeys_(o).map(n => n[1]); }

// ข้อความบอกช่องที่ขาด + ปุ่มลัดให้กรอกทีละช่อง
function missingPrompt_(o, miss) {
  const seen = {}, items = [];
  miss.forEach(n => {
    if (seen[n[2]] || items.length >= 13) return; seen[n[2]] = 1;
    if (n[2] === 'startDate') {
      items.push({ type: 'action', action: { type: 'datetimepicker', label: '📅 วันเริ่มคุ้มครอง', data: 'a=date&id=' + o.orderId, mode: 'date',
        min: Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd') } });
    } else {
      const f = EDIT_FIELDS.find(x => x[0] === n[2]);
      items.push({ type: 'action', action: { type: 'postback', label: ('✏️ ' + f[1]).slice(0, 20), data: 'a=field&id=' + o.orderId + '&f=' + f[0], displayText: 'แก้ไข' + f[1] } });
    }
  });
  return { type: 'text', text: '⚠️ ระบบอ่านข้อมูลบางช่องไม่ได้ ยังขาด: ' + miss.map(n => n[1] + (warnOf_(o, n[0]) ? ' (อ่านได้ ' + warnOf_(o, n[0]) + ')' : '')).filter((v, i, a) => a.indexOf(v) === i).join(', ') +
    '\nกดปุ่มด้านล่างเพื่อกรอกทีละช่องได้เลยค่ะ แล้วค่อยกด "ยืนยัน"', quickReply: { items } };
}

function validThaiId_(id) {
  if (!/^\d{13}$/.test(id)) return false;
  let s = 0;
  for (let i = 0; i < 12; i++) s += Number(id[i]) * (13 - i);
  return (11 - (s % 11)) % 10 === Number(id[12]);
}

function getEditState_(u) { const v = CacheService.getScriptCache().get('edit_' + u); return v ? JSON.parse(v) : null; }
function setEditState_(u, v) { CacheService.getScriptCache().put('edit_' + u, JSON.stringify(v), 3600); }
function clearEditState_(u) { CacheService.getScriptCache().remove('edit_' + u); }

/* ======================= OCR (Google Drive, ภาษาไทย — แบบเดียวกับ eService ไม่ต้องใช้ API ภายนอก) ======================= */

// อัปโหลดรูป/PDF เป็น Google Doc พร้อม OCR ภาษาไทย → ดึงข้อความ → ลบไฟล์ชั่วคราว
function ocrThai_(blob) {
  const tok = ScriptApp.getOAuthToken(), bd = 'tadaBoundary' + Date.now(), mime = blob.getContentType() || 'image/jpeg';
  const pre = Utilities.newBlob('--' + bd + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' +
    JSON.stringify({ name: 'tada-ocr-tmp', mimeType: 'application/vnd.google-apps.document' }) +
    '\r\n--' + bd + '\r\nContent-Type: ' + mime + '\r\n\r\n').getBytes();
  const post = Utilities.newBlob('\r\n--' + bd + '--').getBytes();
  const up = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&ocrLanguage=th&fields=id', {
    method: 'post', contentType: 'multipart/related; boundary=' + bd, headers: { Authorization: 'Bearer ' + tok },
    payload: pre.concat(blob.getBytes()).concat(post), muteHttpExceptions: true
  });
  if (up.getResponseCode() !== 200) throw new Error('OCR upload ' + up.getResponseCode() + ' ' + up.getContentText().slice(0, 120));
  const id = JSON.parse(up.getContentText()).id;
  try {
    const ex = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id + '/export?mimeType=text/plain', { headers: { Authorization: 'Bearer ' + tok }, muteHttpExceptions: true });
    if (ex.getResponseCode() !== 200) throw new Error('OCR export ' + ex.getResponseCode());
    return ex.getContentText();
  } finally {
    try { UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + id, { method: 'delete', headers: { Authorization: 'Bearer ' + tok }, muteHttpExceptions: true }); } catch (e) {}
  }
}

function ocr_(blob) {
  return parseVehicleDoc_(ocrThai_(blob));
}

const PROVINCES = ['กรุงเทพมหานคร', 'กระบี่', 'กาญจนบุรี', 'กาฬสินธุ์', 'กำแพงเพชร', 'ขอนแก่น', 'จันทบุรี', 'ฉะเชิงเทรา', 'ชลบุรี', 'ชัยนาท',
  'ชัยภูมิ', 'ชุมพร', 'เชียงราย', 'เชียงใหม่', 'ตรัง', 'ตราด', 'ตาก', 'นครนายก', 'นครปฐม', 'นครพนม', 'นครราชสีมา', 'นครศรีธรรมราช',
  'นครสวรรค์', 'นนทบุรี', 'นราธิวาส', 'น่าน', 'บึงกาฬ', 'บุรีรัมย์', 'ปทุมธานี', 'ประจวบคีรีขันธ์', 'ปราจีนบุรี', 'ปัตตานี',
  'พระนครศรีอยุธยา', 'พะเยา', 'พังงา', 'พัทลุง', 'พิจิตร', 'พิษณุโลก', 'เพชรบุรี', 'เพชรบูรณ์', 'แพร่', 'ภูเก็ต', 'มหาสารคาม',
  'มุกดาหาร', 'แม่ฮ่องสอน', 'ยโสธร', 'ยะลา', 'ร้อยเอ็ด', 'ระนอง', 'ระยอง', 'ราชบุรี', 'ลพบุรี', 'ลำปาง', 'ลำพูน', 'เลย', 'ศรีสะเกษ',
  'สกลนคร', 'สงขลา', 'สตูล', 'สมุทรปราการ', 'สมุทรสงคราม', 'สมุทรสาคร', 'สระแก้ว', 'สระบุรี', 'สิงห์บุรี', 'สุโขทัย', 'สุพรรณบุรี',
  'สุราษฎร์ธานี', 'สุรินทร์', 'หนองคาย', 'หนองบัวลำภู', 'อ่างทอง', 'อำนาจเจริญ', 'อุดรธานี', 'อุตรดิตถ์', 'อุทัยธานี', 'อุบลราชธานี'];
// ยาวก่อน กัน "นครพนม" ไปจับ "นคร..." ผิดตัว
const PROVINCES_BY_LEN = PROVINCES.slice().sort((a, b) => b.length - a.length);

const BRANDS = ['ROYAL ENFIELD', 'HARLEY-DAVIDSON', 'HARLEY DAVIDSON', 'MERCEDES-BENZ', 'MERCEDES BENZ', 'LAND ROVER', 'ALFA ROMEO',
  'HONDA', 'YAMAHA', 'SUZUKI', 'KAWASAKI', 'VESPA', 'PIAGGIO', 'DUCATI', 'TRIUMPH', 'BMW', 'KTM', 'BENELLI', 'GPX', 'STALLIONS', 'LAMBRETTA',
  'TOYOTA', 'ISUZU', 'NISSAN', 'MITSUBISHI', 'MAZDA', 'FORD', 'CHEVROLET', 'MG', 'HYUNDAI', 'KIA', 'SUBARU', 'VOLVO', 'AUDI',
  'VOLKSWAGEN', 'PEUGEOT', 'LEXUS', 'PORSCHE', 'MINI', 'BYD', 'GWM', 'HAVAL', 'ORA', 'NETA', 'TESLA', 'DFSK', 'FOTON', 'HINO', 'TATA'];

const TH_MONTHS_FULL = ['มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน', 'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'];
const TH_MONTHS_ABBR = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];
const COLORS = ['ขาว', 'ดำ', 'เทา', 'แดง', 'น้ำเงิน', 'ฟ้า', 'เขียว', 'เหลือง', 'ส้ม', 'ชมพู', 'ม่วง', 'น้ำตาล', 'บรอนซ์', 'บรอนซ์เงิน',
  'บรอนซ์ทอง', 'เงิน', 'ทอง', 'ครีม', 'บานเย็น', 'เลือดหมู', 'ทองแดง'];

// ทำความสะอาดข้อความจาก OCR: สระอำที่แยกเป็น ํ+า, ตัวหนา **, ช่องว่างซ้ำ
function normOcr_(t) {
  return String(t || '')
    .replace(/\u0E4D\u0E32/g, '\u0E33').replace(/\u0E4D\s*\u0E32/g, '\u0E33')
    .replace(/[*_\\]+/g, '').replace(/\r/g, '')
    .replace(/[ \t\u00A0]+/g, ' ');
}

// ชื่อเดือนที่ OCR อ่านตกหล่น เช่น "กราคม" → มกราคม
function monthIndex_(w) {
  let i = TH_MONTHS_FULL.indexOf(w); if (i >= 0) return i;
  i = TH_MONTHS_ABBR.indexOf(w); if (i >= 0) return i;
  if (w.length < 4) return -1;
  const hits = TH_MONTHS_FULL.map((m, k) => (m.endsWith(w) || m.startsWith(w) || w.endsWith(m.slice(-4))) ? k : -1).filter(k => k >= 0);
  return hits.length === 1 ? hits[0] : -1;
}

function findThaiDates_(text) {
  const re = /(\d{1,2})\s*([ก-๙]{2,4}\.[ก-๙]{1,2}\.|[ก-๙]{4,10})\s*(\d{4})/g;
  const out = []; let m;
  while ((m = re.exec(text))) {
    const mi = monthIndex_(m[2]); if (mi < 0 || Number(m[1]) < 1 || Number(m[1]) > 31) continue;
    let y = Number(m[3]); if (y < 2400) y += 543;
    out.push({ index: m.index, value: pad2_(m[1]) + '/' + pad2_(mi + 1) + '/' + y, year: y });
  }
  return out;
}

function findProvince_(s) {
  if (!s) return '';
  if (/กรุงเทพ|กทม/.test(s)) return 'กรุงเทพมหานคร';
  let best = '', bestIdx = -1;
  PROVINCES_BY_LEN.forEach(p => { const i = s.lastIndexOf(p); if (i > bestIdx) { bestIdx = i; best = p; } });
  return best;
}

// แยกที่อยู่ไทยเป็นช่องๆ (ใช้ทั้งตอน OCR และตอนลูกค้าพิมพ์แก้)
function parseAddressText_(raw) {
  const s = normOcr_(raw).replace(/\n+/g, ' ').trim();
  const g = re => { const m = s.match(re); return m ? m[1].trim() : ''; };
  const a = {
    houseNo: g(/บ้านเลขที่\s*([0-9][0-9\/\-]*)/) || g(/^([0-9][0-9\/\-]*)/),
    moo: g(/(?:หมู่ที่|หมู่|ม\.)\s*(\d{1,3})/),
    village: g(/(?:หมู่บ้าน|มบ\.)\s*([^\s]+(?:\s[^\s\d][^\s]*)?)/),
    soi: g(/(?:ซอย|ซ\.)\s*([^\s]+)/),
    road: g(/(?:ถนน|ถ\.)\s*([^\s]+)/),
    subdistrict: g(/(?:ตำบล|แขวง|ต\.)\s*([ก-๙]+)/),
    district: g(/(?:อำเภอ|เขต|อ\.)\s*([ก-๙]+)/),
    province: g(/(?:จังหวัด|จ\.)\s*([ก-๙]+)/),
    zipcode: g(/(?:^|\D)(\d{5})(?:\D|$)/)
  };
  if (a.houseNo.replace(/\D/g, '').length > 6) a.houseNo = ''; // กันเลขบัตร/เลขยาวๆ หลุดมาเป็นบ้านเลขที่
  if (!a.province || PROVINCES.indexOf(a.province) < 0) a.province = findProvince_(s) || a.province;
  if (a.district === 'เมือง' + a.province) a.district = 'เมือง';
  return a;
}

// อ่านข้อมูลรถ + เจ้าของ จากข้อความ OCR ของ "รายการจดทะเบียน" หรือ "ตารางกรมธรรม์"
function parseVehicleDoc_(rawText) {
  const text = normOcr_(rawText);
  const lines = text.split('\n').map(l => l.trim()).filter(Boolean);
  const idxOf = re => { const m = text.search(re); return m < 0 ? -1 : m; };
  const d = { docType: 'other' };

  if (/รายการจดทะเบียน|ผู้ถือกรรมสิทธิ์|เจ้าของรถ/.test(text)) d.docType = 'registration';
  else if (/กรมธรรม์|ผู้เอาประกัน|ตารางประกันภัย|พ\.ร\.บ/.test(text)) d.docType = 'policy';

  // ทะเบียน: บรรทัดที่เป็น "1กจ 33" / "กข 1234"
  // ทะเบียน: "1กจ 33", "7 ขช 7211", "กข-1234" (บรรทัดเดี่ยว หรือหลังคำว่า เลขทะเบียน)
  const PLATE = /(?:^|[\s:])(\d?)\s?([ก-ฮ])\s?([ก-ฮ]?)\s?([ก-ฮ]?)\s?-?\s?(\d{1,4})(?=\s|$)/;
  const plateOf = s => { const m = s.match(PLATE); return m ? m[1] + m[2] + m[3] + m[4] + ' ' + m[5] : ''; };
  const plateLine = lines.find(l => /^\d?\s?[ก-ฮ]\s?[ก-ฮ]?\s?[ก-ฮ]?\s?-?\s?\d{1,4}$/.test(l));
  const lblIdx = text.search(/เลขทะเบียน|ทะเบียนรถ/);
  d.plate = plateLine ? plateOf(' ' + plateLine) : (lblIdx >= 0 ? plateOf(text.slice(lblIdx, lblIdx + 60).replace(/เลขทะเบียน|ทะเบียนรถ/, ' ')) : '');
  // อ่านได้แต่ตัวเลข (ตัวอักษรไทยหาย) → เก็บไว้เตือนให้ลูกค้าแก้
  const warn = [];
  if (!d.plate) { const pl = lines.find(l => /^\d{1,3}\s\d{1,4}$/.test(l)); if (pl) warn.push('plate=' + pl); }

  // จังหวัดทะเบียน: จังหวัดแรกที่ตามหลังคำว่า "จังหวัด" (ก่อนส่วนเจ้าของรถ)
  const ownerIdx = idxOf(/ผู้ถือกรรมสิทธิ์|ผู้เอาประกันภัย|ชื่อผู้เอาประกัน|เจ้าของรถ/);
  const vehPart = ownerIdx > 0 ? text.slice(0, ownerIdx) : text;
  const jIdx = vehPart.search(/จังหวัด/);
  const afterPlate = d.plate ? text.slice(text.search(new RegExp(d.plate.replace(' ', '\\s?-?\\s?'))) + d.plate.length, text.search(new RegExp(d.plate.replace(' ', '\\s?-?\\s?'))) + d.plate.length + 40) : '';
  const nearPlate = afterPlate ? findFirstProvince_(afterPlate) : '';
  d.plateProvince = (jIdx >= 0 ? findFirstProvince_(vehPart.slice(jIdx)) : '') || nearPlate || findFirstProvince_(vehPart);

  const ry = text.match(/รย\.?\s*(\d{1,2})/);
  d.ryType = ry ? 'รย.' + ry[1] : '';
  d.vehicleType = (ry && ry[1] === '12') || /จักรยานยนต์|1\.30[A-D]?/.test(text) ? 'motorcycle'
    : (ry || /รถยนต์|เก๋ง|กระบะ|1\.[124]0/.test(text) ? 'car' : '');
  const fu = text.match(/เชื้อเพลิง[\s\S]{0,40}?(ไฟฟ้า|เบนซิน|ดีเซล|ไฮบริด|LPG|NGV)/) || text.match(/(ไฟฟ้า|เบนซิน|ดีเซล|ไฮบริด)/);
  d.fuel = fu ? fu[1] : '';

  const upper = text.toUpperCase();
  d.brand = BRANDS.find(b => upper.indexOf(b) >= 0) || '';
  if (d.brand === 'HARLEY DAVIDSON') d.brand = 'HARLEY-DAVIDSON';
  if (d.brand === 'MERCEDES BENZ') d.brand = 'MERCEDES-BENZ';

  // เลขตัวถัง / เลขเครื่อง: ตัวอักษรผสมตัวเลข 10–20 ตัว
  const codes = (upper.match(/\b[A-Z0-9]{10,20}\b/g) || []).filter(c => /[A-Z]/.test(c) && /\d/.test(c));
  // เลขตัวถังปกติ 17 ตัว; ถ้าไม่มี ห้ามเอาเลขเครื่องยนต์/ถังแก๊สมาใช้แทน
  d.chassis = codes.find(c => c.length === 17) || codes.find(c => {
    const i = upper.indexOf(c); return !/เครื่องยนต์|มอเตอร์|ถังแก๊ส/.test(text.slice(Math.max(0, i - 40), i));
  }) || '';

  // รุ่น: บรรทัดภาษาอังกฤษที่ไม่ใช่ยี่ห้อและไม่ใช่เลขตัวถัง/เครื่อง
  const brandWords = d.brand ? d.brand.split(/[\s\-]/) : [];
  const modelLine = lines.map(l => l.replace(/[ก-๙().:]+/g, ' ').replace(/\s+/g, ' ').trim().toUpperCase())
    .find(l => /^[A-Z][A-Z0-9 .\-\/]{1,30}$/.test(l) && l !== d.brand && !brandWords.includes(l)
      && codes.indexOf(l) < 0 && !(l.replace(/[^A-Z0-9]/g, '').length >= 10 && /\d/.test(l)) && !/^(H|CC|KG|ID|BNA)$/.test(l)
      && !/INSURANCE|ASSURANCE|MSIG|TOKIO|CHUBB|AXA|ALLIANZ|DHIPAYA|VIRIYA|ERGO|SOMPO|AIOI|MITSUI|GENERALI|DEVES|INDARA|NAVAKIJ|BANK|LEASING|CO\.?,? ?LTD|PUBLIC/.test(l));
  const modelLabel = text.match(/(?:แบบ|รุ่น)\s*:?\s*([A-Z][A-Z0-9 .\-\/]{1,30})/);
  d.model = (modelLabel ? modelLabel[1] : modelLine || '').trim();

  // ซีซี (OCR มักอ่าน "ซีซี" เป็น ชช/ซซ)
  // "4 สูบ 1997 ซีซี" → ตัวเลขหน้าคำว่า ซีซี (บรรทัดเดียวกัน) ก่อน แล้วค่อยดูตัวเลขหลัง
  const cc = text.match(/(\d{2,4})[ \t]*(?:ซีซี|ซีซ|ชช|ซซ|cc|CC)/) || text.match(/(?:ซีซี|ซซ|ชช|ซีช|ชีซี|cc|CC)\s*\n*\s*(\d{2,4})(?!\d)/);
  d.cc = cc ? cc[1] : '';

  // สี
  const colorRe = new RegExp('^(?:สี\\s*)?((?:' + COLORS.join('|') + ')(?:\\s*[-/]\\s*(?:' + COLORS.join('|') + '))*)$');
  const colorLine = lines.map(l => l.replace(/^สี\s*:?\s*/, '')).find(l => colorRe.test(l));
  const colorInline = text.match(new RegExp('(?:^|\\s)สี\\s*:?\\s*(' + COLORS.join('|') + ')(?=\\s|$)', 'm'));
  d.color = colorLine ? colorLine.match(colorRe)[1].replace(/\s+/g, '') : (colorInline ? colorInline[1] : '');
  if (!d.color) { // OCR อ่านวรรณยุกต์/สระหาย เช่น "ดำ" → "ดา"
    const AL = { 'ดา': 'ดำ', 'ด': 'ดำ', 'ขาร': 'ขาว', 'ขา': 'ขาว', 'เทาา': 'เทา', 'บรอนช์': 'บรอนซ์', 'บรอนซ': 'บรอนซ์' };
    const al = lines.map(l => l.replace(/^สี\s*:?\s*/, '')).find(l => AL[l]);
    if (al) d.color = AL[al];
  }

  // วันที่: วันจดทะเบียน = วันแรกในส่วนรถ, วันเกิด = วันแรกหลังคำว่า "วันเกิด" ในส่วนเจ้าของ
  const dates = findThaiDates_(text);
  const regDate = dates.find(x => ownerIdx < 0 || x.index < ownerIdx);
  const modelYear = text.match(/รุ่นปี[^\d]{0,15}(\d{4})/) || text.match(/(?:^|\n)(20\d{2}|19\d{2})(?=\D)/);
  d.year = regDate ? String(regDate.year) : (modelYear ? String(Number(modelYear[1]) + 543) : '');
  // วันเริ่มคุ้มครอง = วันครบรอบวันจดทะเบียนครั้งถัดไป (ตรงกับวันสิ้นอายุภาษี) ลูกค้าเปลี่ยนได้
  if (regDate) d.startDate = nextAnniversary_(regDate.value);
  // รถติดไฟแนนซ์: ผู้ถือกรรมสิทธิ์เป็นบริษัท ให้ใช้ "ผู้ครอบครอง" เป็นผู้เอาประกัน
  const possIdx = text.search(/ผู้ครอบครอง\s*:?\s*(?:นางสาว|นาง|นาย|น\.ส\.)/);
  const personIdx = possIdx >= 0 ? possIdx : ownerIdx;
  const bIdx = text.indexOf('วันเกิด', Math.max(0, personIdx));
  const nowBE = Number(Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy')) + 543;
  const adults = dates.filter(x => x.year <= nowBE - 15 && x.year >= nowBE - 100);
  const birth = (bIdx >= 0 ? adults.find(x => x.index > bIdx) : null) || (possIdx >= 0 ? adults[adults.length - 1] : null);
  d.birthDate = birth ? birth.value : '';

  // ชื่อเจ้าของ: ชื่อแรกหลังหัวข้อเจ้าของ (ข้ามชื่อเจ้าหน้าที่ด้านบน)
  const nameRe = /(นางสาว|นาง|นาย|น\.ส\.)\s*([ก-๙]{2,})\s+([ก-๙]{2,})/g;
  let nm, owner = null;
  while ((nm = nameRe.exec(text))) { if (personIdx < 0 || nm.index >= personIdx) { owner = nm; break; } }
  if (owner) { d.title = owner[1] === 'น.ส.' ? 'นางสาว' : owner[1]; d.firstName = owner[2]; d.lastName = owner[3]; }

  // เลขบัตรประชาชน: 13 หลักที่ checksum ถูก
  // เลขบุคคล (ไม่เอาเลขนิติบุคคลที่ขึ้นต้นด้วย 0) เลือกตัวที่อยู่หลังหัวข้อผู้เอาประกันก่อน
  const idRe = /\d[\d \-]{11,20}\d/g; let im; const ids = [];
  while ((im = idRe.exec(text))) { const v = im[0].replace(/\D/g, ''); if (v.length === 13 && v[0] !== '0' && validThaiId_(v)) ids.push({ v, i: im.index }); }
  d.idCard = ((ids.find(x => x.i > personIdx) || ids[0]) || {}).v || '';
  if (!d.idCard) {
    const bad = (text.match(/\d[\d \-]{11,20}\d/g) || []).map(s => s.replace(/\D/g, '')).filter(v => v.length === 13 && v[0] !== '0');
    if (bad.length) warn.push('idCard=' + bad[bad.length - 1]);
  }

  // ที่อยู่: หลังคำว่า "ที่อยู่" ในส่วนเจ้าของ ถึง "โทร" / "ผู้ครอบครอง"
  const aIdx = text.indexOf('ที่อยู่', Math.max(0, personIdx));
  if (aIdx >= 0) {
    let seg = text.slice(aIdx + 'ที่อยู่'.length);
    const stop = seg.search(/โทร|ผู้ครอบครอง|สัญญาเช่าซื้อ|เลขที่บัตร|ระยะเวลา|ทะเบียนรถ/);
    if (stop >= 0) seg = seg.slice(0, stop);
    Object.assign(d, parseAddressText_(seg.slice(0, 200)));
  }

  const ph = text.match(/0[689]\d[\s\-]?\d{3}[\s\-]?\d{4}/);
  d.phone = ph ? ph[0].replace(/\D/g, '') : '';

  d.ocrWarn = warn.join(';');
  if (!d.vehicleType && d.cc) d.vehicleType = Number(d.cc) <= 750 ? 'motorcycle' : 'car';
  if (d.docType === 'other' && (d.plate || d.chassis)) d.docType = 'registration';
  Object.keys(d).forEach(k => { if (d[k] == null) d[k] = ''; });
  return d;
}

function nextAnniversary_(ddmmyyyy) {
  const p = ddmmyyyy.split('/').map(Number);
  const today = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
  let y = Number(today.slice(0, 4));
  const iso = yy => yy + '-' + pad2_(p[1]) + '-' + pad2_(Math.min(p[0], p[1] === 2 ? 28 : 31));
  if (iso(y) < today) y++;
  // ต่อภาษีล่วงหน้าได้ 90 วัน: ถ้าวันครบรอบยังไกลกว่านั้น แปลว่าเลยกำหนดแล้ว → เริ่มคุ้มครองวันนี้
  const days = (new Date(iso(y)) - new Date(today)) / 86400000;
  if (days > 90) return today.slice(8, 10) + '/' + today.slice(5, 7) + '/' + (Number(today.slice(0, 4)) + 543);
  return pad2_(Math.min(p[0], p[1] === 2 ? 28 : 31)) + '/' + pad2_(p[1]) + '/' + (y + 543);
}

function findFirstProvince_(s) {
  let best = '', bestIdx = Infinity;
  PROVINCES_BY_LEN.forEach(p => { const i = s.indexOf(p); if (i >= 0 && i < bestIdx) { bestIdx = i; best = p; } });
  return best;
}

/* ======================= Flex ======================= */

function fullName_(o) { return [o.title + o.firstName, o.lastName].filter(Boolean).join(' '); }
function fullAddr_(o) {
  return [o.houseNo, o.moo && 'หมู่ ' + o.moo, o.village, o.soi && 'ซ.' + o.soi, o.road && 'ถ.' + o.road,
    o.subdistrict && 'ต.' + o.subdistrict, o.district && 'อ.' + o.district, o.province && 'จ.' + o.province, o.zipcode].filter(Boolean).join(' ');
}
function warnOf_(o, key) { const m = String(o.ocrWarn || '').split(';').find(x => x.indexOf(key + '=') === 0); return m ? m.slice(key.length + 1) : ''; }
function maskId_(id) { return id ? id.slice(0, 1) + '-xxxx-xxxxx-' + id.slice(10, 12) + '-' + id.slice(12) : ''; }

function summaryFlex_(o) {
  const row = (label, val, key) => {
    const w = !val && key ? warnOf_(o, key) : '';
    return { type: 'box', layout: 'baseline', spacing: 'sm', contents: [
      { type: 'text', text: label, size: 'sm', color: '#888888', flex: 3 },
      { type: 'text', text: val || (w ? '⚠️ อ่านได้ ' + w + ' (ไม่ครบ/ไม่ถูกต้อง)' : '— ยังไม่มี —'), size: 'sm', wrap: true, flex: 6, color: val ? '#222222' : (w ? '#F57C00' : '#E53935'), weight: val ? 'regular' : 'bold' }
    ] };
  };
  const sep = { type: 'separator', margin: 'md' };
  return {
    type: 'flex', altText: 'ตรวจสอบข้อมูล พ.ร.บ. ' + (o.plate || ''),
    contents: {
      type: 'bubble',
      header: { type: 'box', layout: 'vertical', backgroundColor: '#06C755', contents: [
        { type: 'text', text: 'ตรวจสอบข้อมูล พ.ร.บ.', color: '#FFFFFF', weight: 'bold', size: 'lg' },
        { type: 'text', text: 'เลขที่รายการ ' + o.orderId, color: '#E8FFF0', size: 'xs' }] },
      body: { type: 'box', layout: 'vertical', spacing: 'sm', contents: [
        { type: 'text', text: '🚗 ข้อมูลรถ', weight: 'bold', size: 'sm' },
        row('ทะเบียน', o.plate ? o.plate + ' ' + (o.plateProvince || '') : '', 'plate'),
        row('จังหวัดทะเบียน', o.plateProvince),
        row('ประเภท', (o.vehicleType === 'motorcycle' ? 'รถจักรยานยนต์' : (o.vehicleType ? 'รถยนต์ ' + (o.ryType || '') : '')) + (o.fuel === 'ไฟฟ้า' ? ' (ไฟฟ้า)' : '')),
        row('ยี่ห้อ/รุ่น', [o.brand, o.model].filter(Boolean).join(' ')),
        row('ปีจดทะเบียน', o.year),
        row('ซีซี', o.cc),
        row('เลขตัวถัง', o.chassis),
        row('สี', o.color),
        sep,
        { type: 'text', text: '👤 ผู้เอาประกัน', weight: 'bold', size: 'sm', margin: 'md' },
        row('ชื่อ', fullName_(o)),
        row('เลขบัตร', maskId_(o.idCard), 'idCard'),
        row('วันเกิด', o.birthDate),
        row('มือถือ', o.phone),
        row('ที่อยู่', fullAddr_(o)),
        sep,
        { type: 'text', text: '📅 ความคุ้มครอง 1 ปี', weight: 'bold', size: 'sm', margin: 'md' },
        row('เริ่มคุ้มครอง', o.startDate)
      ] },
      footer: { type: 'box', layout: 'vertical', spacing: 'sm', contents: [
        { type: 'button', style: 'secondary', height: 'sm', action: { type: 'datetimepicker', label: '📅 เลือกวันเริ่มคุ้มครอง', data: 'a=date&id=' + o.orderId, mode: 'date',
          min: Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd') } },
        { type: 'box', layout: 'horizontal', spacing: 'sm', contents: [
          { type: 'button', style: 'secondary', height: 'sm', action: { type: 'postback', label: '✏️ แก้ไข', data: 'a=edit&id=' + o.orderId, displayText: 'แก้ไขข้อมูล' } },
          { type: 'button', style: 'primary', color: '#06C755', height: 'sm', action: { type: 'postback', label: '✅ ยืนยัน', data: 'a=confirm&id=' + o.orderId, displayText: 'ยืนยันข้อมูล' } }
        ] }
      ] }
    }
  };
}

function approvalFlex_(o) {
  return {
    type: 'flex', altText: 'อนุมัติชำระ พ.ร.บ. ' + o.plate,
    contents: { type: 'bubble',
      body: { type: 'box', layout: 'vertical', spacing: 'sm', contents: [
        { type: 'text', text: '💳 รออนุมัติชำระ', weight: 'bold', size: 'lg' },
        { type: 'text', text: o.orderId, size: 'xs', color: '#888888' },
        { type: 'text', wrap: true, size: 'sm', text:
          'ทะเบียน: ' + o.plate + ' ' + o.plateProvince + '\n' +
          'รถ: ' + o.brand + ' ' + o.model + ' ' + o.cc + 'cc\n' +
          'ตัวถัง: ' + o.chassis + '\n' +
          'ผู้เอาประกัน: ' + fullName_(o) + '\n' +
          'เริ่มคุ้มครอง: ' + o.startDate + '\n' +
          'บริษัท/แพ็กเกจ: ' + (o.insurer || '-') + ' ' + (o.packageName || '') + '\n' +
          'ยอดชำระ: ' + (o.premium || '-') + ' บาท' + (o.note ? '\nหมายเหตุ: ' + o.note : '') }
      ] },
      footer: { type: 'box', layout: 'horizontal', spacing: 'sm', contents: [
        { type: 'button', style: 'secondary', action: { type: 'postback', label: '❌ ไม่อนุมัติ', data: 'a=reject&id=' + o.orderId, displayText: 'ไม่อนุมัติ ' + o.orderId } },
        { type: 'button', style: 'primary', color: '#06C755', action: { type: 'postback', label: '✅ อนุมัติชำระ', data: 'a=approve&id=' + o.orderId, displayText: 'อนุมัติ ' + o.orderId } }
      ] } }
  };
}

/* ======================= Worker API (บอทบนคอมเรียก) ======================= */

function workerApi_(b) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (b.action === 'next') {
      const o = findOrders_(r => r.status === 'CONFIRMED')[0];
      if (!o) return { ok: true, order: null };
      updateOrder_(o.orderId, { status: 'PROCESSING', note: '' });
      return { ok: true, order: getOrder_(o.orderId) };
    }
    if (b.action === 'status') {
      const o = getOrder_(b.id);
      return { ok: true, status: o && o.status };
    }
    if (b.action === 'update') {
      const fields = Object.assign({}, b.fields || {});
      if (b.status) fields.status = b.status;
      updateOrder_(b.id, fields);
      const o = getOrder_(b.id);
      if (b.status === 'AWAIT_APPROVAL') pushAdmin_([approvalFlex_(o)]);
      if (b.status === 'NEED_INFO') {
        push_(o.lineUserId, [needPrompt_(o)]);
        notifyAdmin_('❓ ' + o.orderId + ' (' + o.plate + ') ส่งให้ลูกค้าเลือก' + (NEED_LABEL[o.needField] || o.needField) + ' แล้ว\n' + (o.note || ''));
      }
      if (b.status === 'ERROR') notifyAdmin_('⚠️ บอทกรอกไม่สำเร็จ ' + o.orderId + ' (' + o.plate + ')\n' + (o.note || ''));
      if (b.status === 'PAID') {
        push_(o.lineUserId, [txt_(thankYou_(o))]);
        notifyAdmin_('✅ ชำระแล้ว ' + o.orderId + ' ' + o.plate + (o.policyNo ? '\nกรมธรรม์ ' + o.policyNo : ''));
      }
      return { ok: true };
    }
    return { ok: false, error: 'unknown action' };
  } finally {
    lock.releaseLock();
  }
}

/* ======================= ถามข้อมูลเพิ่มจากลูกค้า (บอทหาตัวเลือกบนเว็บ 724 ไม่เจอ) ======================= */

function needOptions_(o) { try { return JSON.parse(o.needOptions || '[]'); } catch (e) { return []; } }

function needPrompt_(o) {
  const label = NEED_LABEL[o.needField] || 'ข้อมูล', opts = needOptions_(o);
  const items = opts.slice(0, 12).map((v, i) => ({ type: 'action', action: { type: 'postback', label: v.slice(0, 20), data: 'a=need&id=' + o.orderId + '&i=' + i, displayText: v.slice(0, 300) } }));
  items.push({ type: 'action', action: { type: 'postback', label: '✏️ พิมพ์เอง', data: 'a=needtype&id=' + o.orderId, displayText: 'พิมพ์' + label + 'เอง' } });
  const cur = o[o.needField] ? ' "' + o[o.needField] + '"' : '';
  return { type: 'text', quickReply: { items },
    text: 'ขออภัยค่ะ 🙏 ระบบไม่พบ' + label + cur + ' ในรายการของบริษัทประกัน\nกรุณาเลือก' + label + 'ของรถท่านจากปุ่มด้านล่าง หรือพิมพ์หมายเลขค่ะ\n\n' +
      opts.slice(0, 40).map((v, i) => (i + 1) + '. ' + v).join('\n') };
}

function applyNeed_(ev, o, value) {
  const f = o.needField, v = f === 'year' ? String(value).slice(0, 4) : String(value);
  const upd = { status: 'CONFIRMED', needField: '', needOptions: '', note: '' };
  upd[f] = v;
  if (f === 'model') upd.subModel = '';
  updateOrder_(o.orderId, upd);
  reply_(ev.replyToken, [txt_('ขอบคุณค่ะ 🙏 บันทึก' + (NEED_LABEL[f] || '') + ' "' + v + '" แล้ว\nระบบกำลังดำเนินการต่อให้ท่านค่ะ')]);
  notifyAdmin_('✅ ลูกค้าเลือก' + (NEED_LABEL[f] || f) + ' "' + v + '" แล้ว (' + o.orderId + ') บอทจะทำต่อ');
}

function thankYou_(o) {
  const end = o.startDate ? o.startDate.replace(/(\d+)$/, y => String(Number(y) + 1)) : '';
  return 'เรียน คุณ' + o.firstName + ' ' + o.lastName + '\n\n' +
    'ระบบได้ดำเนินการทำ พ.ร.บ. ให้ท่านเรียบร้อยแล้วค่ะ ✅\n\n' +
    '🚗 ทะเบียน: ' + o.plate + ' ' + o.plateProvince + '\n' +
    '🛵 รถ: ' + o.brand + ' ' + o.model + '\n' +
    (o.insurer ? '🏢 บริษัทประกัน: ' + o.insurer + '\n' : '') +
    (o.policyNo ? '📄 เลขที่กรมธรรม์: ' + o.policyNo + '\n' : '') +
    '📅 ระยะเวลาคุ้มครอง: ' + o.startDate + ' ถึง ' + end + '\n' +
    (o.premium ? '💰 เบี้ยประกัน: ' + o.premium + ' บาท\n' : '') +
    '\nขอบพระคุณที่ไว้วางใจใช้บริการค่ะ 🙏\nหากมีข้อสงสัยเพิ่มเติม สามารถสอบถามผ่านแชทนี้ได้ตลอดเวลานะคะ';
}

/* ======================= Sheet ======================= */

function sheet_() { return SpreadsheetApp.openById(cfg('SHEET_ID')).getSheetByName('Orders'); }

function readAll_() {
  const sh = sheet_();
  const n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, COLS.length).getDisplayValues().map((r, i) => {
    const o = { _row: i + 2 }; COLS.forEach((c, j) => o[c] = r[j]); return o;
  });
}
function findOrders_(fn) { return readAll_().filter(fn); }
function getOrder_(id) { return readAll_().find(r => r.orderId === id) || null; }

function insertOrder_(o) {
  const now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  o.createdAt = now; o.updatedAt = now;
  sheet_().appendRow(COLS.map(c => o[c] == null ? '' : String(o[c])));
}

function updateOrder_(id, fields) {
  const o = getOrder_(id);
  if (!o) throw new Error('order not found ' + id);
  fields.updatedAt = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  const row = COLS.map(c => c in fields ? String(fields[c] == null ? '' : fields[c]) : o[c]);
  sheet_().getRange(o._row, 1, 1, COLS.length).setValues([row]);
}

/* ======================= LINE API ======================= */

function lineFetch_(url, payload) {
  const res = UrlFetchApp.fetch(url, {
    method: payload ? 'post' : 'get', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + cfg('LINE_TOKEN') },
    payload: payload ? JSON.stringify(payload) : undefined
  });
  if (res.getResponseCode() >= 300) console.error('LINE ' + res.getResponseCode() + ' ' + res.getContentText());
  return res;
}
function reply_(token, messages) { lineFetch_('https://api.line.me/v2/bot/message/reply', { replyToken: token, messages }); }
function push_(to, messages) { if (to) lineFetch_('https://api.line.me/v2/bot/message/push', { to, messages }); }
function pushAdmin_(messages) { push_(cfg('ADMIN_USER_ID'), messages); }
function notifyAdmin_(text) { pushAdmin_([txt_(text)]); }
function lineContent_(id) { return lineFetch_('https://api-data.line.me/v2/bot/message/' + id + '/content').getBlob(); }
function profileName_(u) {
  try { return JSON.parse(lineFetch_('https://api.line.me/v2/bot/profile/' + u).getContentText()).displayName || ''; } catch (e) { return ''; }
}

/* ======================= utils ======================= */

function txt_(t) { return { type: 'text', text: t }; }
function pad2_(n) { return ('0' + n).slice(-2); }
function parseQs_(s) { const o = {}; (s || '').split('&').forEach(p => { const [k, v] = p.split('='); o[k] = decodeURIComponent(v || ''); }); return o; }
function ok_() { return ContentService.createTextOutput('OK'); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ======================= ตั้งค่า Webhook ของ LINE (รันครั้งเดียวจาก editor) ======================= */
const WEBAPP_URL = 'https://script.google.com/macros/s/AKfycbwlxZYfcugWyDlQXz7opUmyGt6FDjsCJCagooXg74AqOZg0QGVOGW5XyodIX-dGIfqO/exec';

function setupLineWebhook() {
  const h = { Authorization: 'Bearer ' + cfg('LINE_TOKEN') };
  const put = UrlFetchApp.fetch('https://api.line.me/v2/bot/channel/webhook/endpoint', {
    method: 'put', contentType: 'application/json', headers: h, muteHttpExceptions: true,
    payload: JSON.stringify({ endpoint: WEBAPP_URL })
  });
  Logger.log('ตั้ง Webhook URL: ' + put.getResponseCode() + ' ' + put.getContentText());
  const info = UrlFetchApp.fetch('https://api.line.me/v2/bot/channel/webhook/endpoint', { headers: h, muteHttpExceptions: true });
  Logger.log('สถานะ Webhook: ' + info.getContentText());
  const test = UrlFetchApp.fetch('https://api.line.me/v2/bot/channel/webhook/test', {
    method: 'post', contentType: 'application/json', headers: h, muteHttpExceptions: true, payload: JSON.stringify({ endpoint: WEBAPP_URL })
  });
  Logger.log('ทดสอบ Webhook: ' + test.getContentText());
  const bot = UrlFetchApp.fetch('https://api.line.me/v2/bot/info', { headers: h, muteHttpExceptions: true });
  Logger.log('บอท: ' + bot.getContentText());
}
