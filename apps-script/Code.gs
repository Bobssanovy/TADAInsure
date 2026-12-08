/**
 * พรบ555 — LINE OA → อ่านเอกสาร (Claude) → ยืนยันกับลูกค้า → Google Sheet → คิวให้บอทกรอกเว็บ 724
 *
 * ตั้งค่าใน Project Settings > Script Properties:
 *   LINE_TOKEN       Channel access token (long-lived) จาก LINE Developers
 *   CLAUDE_API_KEY   API key จาก console.anthropic.com
 *   WORKER_SECRET    รหัสลับยาวๆ ที่ตั้งเอง (ใส่ให้ตรงกับ .env ของบอทบนคอม)
 *   ADMIN_USER_ID    LINE userId ของพี่ (ทัก "myid" ไปที่ OA เพื่อดูค่า)
 *   CLAUDE_MODEL     (ไม่ใส่ก็ได้) ค่าเริ่มต้น claude-sonnet-5-5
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
  'startDate', 'insurer', 'packageName', 'premium', 'policyNo', 'note', 'imageFileId'];

// สถานะ: NEW → CONFIRMED → PROCESSING → AWAIT_APPROVAL → APPROVED → PAID
//         (REJECTED / ERROR / CANCELLED)
const STATUS_TH = {
  NEW: 'รอลูกค้ายืนยัน', CONFIRMED: 'รอบอทกรอกเว็บ', PROCESSING: 'บอทกำลังกรอก',
  AWAIT_APPROVAL: 'รอพี่อนุมัติชำระ', APPROVED: 'อนุมัติแล้ว', PAID: 'ชำระแล้ว',
  REJECTED: 'ไม่อนุมัติ', ERROR: 'ผิดพลาด', CANCELLED: 'ยกเลิก'
};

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
  if (!o || o.status !== 'NEW') { clearEditState_(userId); return; }

  const upd = {};
  const err = applyEdit_(edit.field, text, upd);
  if (err) return reply_(ev.replyToken, [txt_('❗ ' + err + '\nกรุณาพิมพ์ใหม่อีกครั้งค่ะ')]);
  clearEditState_(userId);
  updateOrder_(o.orderId, upd);
  reply_(ev.replyToken, [summaryFlex_(getOrder_(o.orderId))]);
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

  reply_(ev.replyToken, [
    txt_('ระบบอ่านข้อมูลจากเอกสารได้ดังนี้ค่ะ 👇\nกรุณาเลือกวันเริ่มคุ้มครอง ตรวจสอบข้อมูล แล้วกด "ยืนยัน" ค่ะ'),
    summaryFlex_(getOrder_(order.orderId))
  ]);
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
  if (o.status !== 'NEW') return reply_(ev.replyToken, [txt_('รายการนี้ ' + STATUS_TH[o.status] + ' แล้วค่ะ')]);

  if (p.a === 'date') {
    const d = pb.params && pb.params.date; // yyyy-MM-dd (ค.ศ.)
    if (!d) return;
    const today = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
    if (d < today) return reply_(ev.replyToken, [txt_('❗ วันเริ่มคุ้มครองต้องไม่ย้อนหลังค่ะ กรุณาเลือกใหม่')]);
    const [y, mo, da] = d.split('-');
    updateOrder_(o.orderId, { startDate: da + '/' + mo + '/' + (Number(y) + 543) });
    return reply_(ev.replyToken, [summaryFlex_(getOrder_(o.orderId))]);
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
    const missing = missingFields_(o);
    if (missing.length) {
      return reply_(ev.replyToken, [txt_('❗ ยังขาดข้อมูล: ' + missing.join(', ') + '\nกรุณากด "แก้ไข" หรือ "เลือกวันเริ่มคุ้มครอง" ก่อนยืนยันค่ะ')]);
    }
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
    case 'chassis':
      upd.chassis = t.replace(/\s/g, '').toUpperCase(); return;
    case 'address': {
      const a = parseAddress_(t);
      if (!a || !a.province) return 'อ่านที่อยู่ไม่ออก กรุณาพิมพ์ให้มี ตำบล อำเภอ จังหวัด';
      ['houseNo', 'moo', 'village', 'soi', 'road', 'subdistrict', 'district', 'province', 'zipcode'].forEach(k => upd[k] = a[k] || '');
      return;
    }
    default:
      upd[field] = t;
  }
}

function missingFields_(o) {
  const need = { startDate: 'วันเริ่มคุ้มครอง', plate: 'ทะเบียน', plateProvince: 'จังหวัดทะเบียน', brand: 'ยี่ห้อ', model: 'รุ่น',
    year: 'ปีจดทะเบียน', cc: 'ซีซี', chassis: 'เลขตัวถัง', firstName: 'ชื่อ', lastName: 'นามสกุล', idCard: 'เลขบัตรประชาชน',
    birthDate: 'วันเกิด', phone: 'เบอร์มือถือ', province: 'ที่อยู่ (จังหวัด)', district: 'ที่อยู่ (อำเภอ)', subdistrict: 'ที่อยู่ (ตำบล)' };
  return Object.keys(need).filter(k => !o[k]).map(k => need[k]);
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

/* ======================= Claude ======================= */

const OCR_PROMPT = `คุณคืองานอ่านเอกสารรถเพื่อทำ พ.ร.บ. รูปนี้อาจเป็น "รายการจดทะเบียน" ในเล่มทะเบียนรถ หรือ "ตารางกรมธรรม์ พ.ร.บ./ประกันภัย" ฉบับเดิม
ตอบเป็น JSON อย่างเดียว ไม่มีข้อความอื่น ตามรูปแบบนี้ (ช่องที่อ่านไม่ได้หรือไม่มี ให้เป็น "")
{
 "docType": "registration" | "policy" | "other",
 "vehicleType": "motorcycle" | "car",
 "ryType": "เช่น รย.1 / รย.2 / รย.3 / รย.12",
 "plate": "หมวดและเลขทะเบียน คั่นด้วยเว้นวรรค เช่น 1กจ 33",
 "plateProvince": "จังหวัดทะเบียน ไม่ต้องมีคำว่า จ.",
 "brand": "ยี่ห้อรถ ตัวพิมพ์ใหญ่",
 "model": "แบบ/รุ่น ตัวพิมพ์ใหญ่",
 "year": "ปี พ.ศ. ที่จดทะเบียน (จากวันจดทะเบียน) ถ้าไม่มีให้ใช้รุ่นปีแปลงเป็น พ.ศ.",
 "cc": "ซีซี ตัวเลขอย่างเดียว",
 "chassis": "เลขตัวถัง ไม่มีเว้นวรรค",
 "color": "สีรถ",
 "title": "คำนำหน้า เช่น นาย/นาง/นางสาว",
 "firstName": "", "lastName": "",
 "idCard": "เลขบัตรประชาชน 13 หลัก ตัวเลขอย่างเดียว",
 "birthDate": "วว/ดด/ปปปป เป็น พ.ศ.",
 "phone": "เบอร์โทร ตัวเลขอย่างเดียว",
 "houseNo": "", "moo": "เลขหมู่อย่างเดียว", "village": "", "soi": "", "road": "",
 "subdistrict": "ตำบล/แขวง ไม่ต้องมีคำนำหน้า", "district": "อำเภอ/เขต ไม่ต้องมีคำนำหน้า",
 "province": "จังหวัดตามที่อยู่ ไม่ต้องมีคำนำหน้า", "zipcode": ""
}
กติกา:
- เล่มทะเบียน: ผู้ถือกรรมสิทธิ์/ผู้เอาประกันคือ "เจ้าของรถ" ลำดับล่าสุดในหน้านั้น (ถ้ามีผู้ครอบครอง ให้ใช้ผู้ครอบครอง)
- ตัวย่อ ต. อ. จ. ให้แปลงเป็นชื่อเต็มตามช่อง เช่น "ต.หาดงิ้ว อ.เมือง อุตรดิตถ์" → subdistrict หาดงิ้ว, district เมือง, province อุตรดิตถ์
- ถ้าเลขใดอ่านไม่ชัด อย่าเดา ให้เว้นว่าง`;

function claude_(content, maxTokens) {
  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-api-key': cfg('CLAUDE_API_KEY'), 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({ model: cfg('CLAUDE_MODEL', 'claude-sonnet-5-5'), max_tokens: maxTokens || 1500, messages: [{ role: 'user', content }] })
  });
  if (res.getResponseCode() !== 200) throw new Error('Claude ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 300));
  const text = JSON.parse(res.getContentText()).content.map(c => c.text || '').join('');
  const s = text.indexOf('{'), e = text.lastIndexOf('}');
  return JSON.parse(text.slice(s, e + 1));
}

function ocr_(blob) {
  const mt = blob.getContentType() || 'image/jpeg';
  const source = { type: 'base64', media_type: mt, data: Utilities.base64Encode(blob.getBytes()) };
  const block = mt === 'application/pdf' ? { type: 'document', source } : { type: 'image', source };
  const d = claude_([block, { type: 'text', text: OCR_PROMPT }]);
  Object.keys(d).forEach(k => { d[k] = d[k] == null ? '' : String(d[k]).trim(); });
  if (d.idCard && !validThaiId_(d.idCard.replace(/\D/g, ''))) d.idCard = ''; // อ่านผิด → ให้ลูกค้าแก้
  else d.idCard = (d.idCard || '').replace(/\D/g, '');
  d.cc = (d.cc || '').replace(/\D/g, '');
  d.phone = (d.phone || '').replace(/\D/g, '');
  d.chassis = (d.chassis || '').replace(/\s/g, '').toUpperCase();
  return d;
}

function parseAddress_(text) {
  return claude_([{ type: 'text', text: 'แยกที่อยู่ไทยนี้เป็น JSON อย่างเดียว คีย์ houseNo, moo, village, soi, road, subdistrict, district, province, zipcode (ไม่ต้องมีคำนำหน้า ต./อ./จ.; ไม่มีให้เป็น ""):\n' + text }], 400);
}

/* ======================= Flex ======================= */

function fullName_(o) { return [o.title + o.firstName, o.lastName].filter(Boolean).join(' '); }
function fullAddr_(o) {
  return [o.houseNo, o.moo && 'หมู่ ' + o.moo, o.village, o.soi && 'ซ.' + o.soi, o.road && 'ถ.' + o.road,
    o.subdistrict && 'ต.' + o.subdistrict, o.district && 'อ.' + o.district, o.province && 'จ.' + o.province, o.zipcode].filter(Boolean).join(' ');
}
function maskId_(id) { return id ? id.slice(0, 1) + '-xxxx-xxxxx-' + id.slice(10, 12) + '-' + id.slice(12) : ''; }

function summaryFlex_(o) {
  const row = (label, val) => ({
    type: 'box', layout: 'baseline', spacing: 'sm', contents: [
      { type: 'text', text: label, size: 'sm', color: '#888888', flex: 3 },
      { type: 'text', text: val || '— ยังไม่มี —', size: 'sm', wrap: true, flex: 6, color: val ? '#222222' : '#E53935', weight: val ? 'regular' : 'bold' }
    ]
  });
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
        row('ทะเบียน', [o.plate, o.plateProvince].filter(Boolean).join(' ')),
        row('ประเภท', o.vehicleType === 'motorcycle' ? 'รถจักรยานยนต์' : (o.vehicleType ? 'รถยนต์ ' + (o.ryType || '') : '')),
        row('ยี่ห้อ/รุ่น', [o.brand, o.model].filter(Boolean).join(' ')),
        row('ปีจดทะเบียน', o.year),
        row('ซีซี', o.cc),
        row('เลขตัวถัง', o.chassis),
        row('สี', o.color),
        sep,
        { type: 'text', text: '👤 ผู้เอาประกัน', weight: 'bold', size: 'sm', margin: 'md' },
        row('ชื่อ', fullName_(o)),
        row('เลขบัตร', maskId_(o.idCard)),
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
