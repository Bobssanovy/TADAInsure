/**
 * พรบ555 Worker — รันบนคอมของพี่
 *   npm run start     ทำงานจริง (ดึงคิวจาก Google Sheet ทุก 20 วินาที)
 *   npm run inspect   ล็อกอินแล้วเปิดหน้าฟอร์ม เก็บรายชื่อช่องไว้ที่ inspect.json + รูป (ใช้ตอนปรับแต่ง)
 *   npm run dry       ทดลองกรอกด้วยข้อมูลตัวอย่าง sample-order.json แล้วหยุดก่อนชำระ (ไม่ตัดเงิน)
 */
require('dotenv').config();
const fs = require('fs');
const path = require('path');
const { chromium } = require('playwright');

const E = process.env;
const LOGIN_URL = 'https://ag.724.co.th/agent/login';
const FORM_URL = E.FORM_URL || 'https://ag.724.co.th/agent/order/compulsory/information';
const POLL_MS = Number(E.POLL_SECONDS || 20) * 1000;
const APPROVAL_TIMEOUT_MS = Number(E.APPROVAL_TIMEOUT_MINUTES || 60) * 60000;
const CODES = JSON.parse(fs.readFileSync(path.join(__dirname, 'vehicle-codes.json'), 'utf8'));
const SHOTS = path.join(__dirname, 'shots');
fs.mkdirSync(SHOTS, { recursive: true });

const MODE = process.argv[2] || 'run';
const CHROME = process.env.CHROME_PATH;
const log = (...a) => console.log(new Date().toLocaleTimeString('th-TH'), ...a);
const sleep = ms => new Promise(r => setTimeout(r, ms));

/* ---------------- Google Apps Script API ---------------- */
async function api(action, data = {}) {
  const r = await fetch(E.GAS_URL, {
    method: 'POST', headers: { 'Content-Type': 'application/json' }, redirect: 'follow',
    body: JSON.stringify({ secret: E.WORKER_SECRET, action, ...data })
  });
  const j = await r.json();
  if (!j.ok) throw new Error('GAS: ' + j.error);
  return j;
}

/* ---------------- Browser helpers ---------------- */
class StepError extends Error { constructor(step, msg) { super(`[${step}] ${msg}`); this.step = step; } }

async function step(name, fn) {
  try { log('  •', name); return await fn(); }
  catch (e) { throw e instanceof StepError ? e : new StepError(name, e.message.split('\n')[0]); }
}

// หา input ที่อยู่ถัดจาก label ที่มีข้อความนี้
function byLabel(page, label, nth = 0) {
  return page.locator(`xpath=//label[contains(normalize-space(.), "${label}")]`).nth(nth)
    .locator('xpath=following::input[not(@type="hidden") and not(@type="radio") and not(@type="checkbox")][1]');
}

async function typeInto(loc, value) {
  await loc.scrollIntoViewIfNeeded();
  await loc.click();
  await loc.press(process.platform === 'darwin' ? 'Meta+A' : 'Control+A');
  await loc.press('Backspace');
  await loc.pressSequentially(String(value), { delay: 30 });
}

// คลิกตัวเลือกใน dropdown ที่เปิดอยู่ (ตรงเป๊ะก่อน แล้วค่อยแบบมีคำนี้อยู่)
async function pickOption(page, text, { exact = false, first = false } = {}) {
  await page.waitForTimeout(600);
  const pools = [page.getByRole('option'), page.locator('[role=listbox] li, ul[role=listbox] > *, .MuiAutocomplete-option, .v-list-item, li')];
  for (const pool of pools) {
    const opts = pool.filter({ visible: true });
    const n = await opts.count();
    if (!n) continue;
    if (first) { await opts.first().click(); return; }
    const norm = s => s.replace(/\s+/g, ' ').trim().toUpperCase();
    const want = norm(text);
    let partial = -1;
    for (let i = 0; i < n; i++) {
      const t = norm(await opts.nth(i).innerText());
      if (t === want) { await opts.nth(i).click(); return; }
      if (partial < 0 && t.includes(want)) partial = i;
    }
    if (partial >= 0 && !exact) { await opts.nth(partial).click(); return; }
  }
  throw new Error(`ไม่พบตัวเลือก "${text}"`);
}

async function combo(page, loc, typed, pick = typed, opts) {
  await loc.scrollIntoViewIfNeeded();
  await loc.click();
  if (typed) await loc.pressSequentially(String(typed), { delay: 40 });
  await pickOption(page, pick, opts);
  await page.waitForTimeout(500);
}

async function check(page, name, value) {
  const sel = value == null ? `input[name="${name}"]` : `input[name="${name}"][value="${value}"]`;
  const box = page.locator(sel).first();
  if (await box.count() && !(await box.isChecked())) await box.check({ force: true });
}

async function exists(loc, ms = 1500) {
  try { await loc.first().waitFor({ state: 'visible', timeout: ms }); return true; } catch { return false; }
}

const TH_MONTHS = ['มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน', 'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'];

// ใส่วันที่รูปแบบ dd/mm/yyyy (พ.ศ.) — ลองพิมพ์ก่อน ถ้าไม่ติดใช้ปฏิทิน
async function setDate(page, input, ddmmyyyy) {
  const [d, m, y] = ddmmyyyy.split('/').map(Number);
  await input.scrollIntoViewIfNeeded();
  await input.click();
  await input.press(process.platform === 'darwin' ? 'Meta+A' : 'Control+A');
  await input.pressSequentially(ddmmyyyy.replace(/\//g, ''), { delay: 40 });
  await page.keyboard.press('Escape').catch(() => {});
  if ((await input.inputValue()) === ddmmyyyy) return;

  // ปฏิทิน: เลื่อนเดือนจนตรงแล้วคลิกวัน
  await input.click();
  for (let i = 0; i < 24; i++) {
    const header = await page.locator('body').innerText();
    if (header.includes(TH_MONTHS[m - 1]) && header.includes(String(y))) break;
    await page.locator('button:has-text(">"), button[aria-label*="next" i], [class*=next]').first().click();
    await page.waitForTimeout(250);
  }
  await page.locator(`xpath=//*[self::button or self::td or self::div or self::span][normalize-space(text())="${d}" and not(contains(@class,"disabled")) and not(contains(@class,"outside"))]`)
    .filter({ visible: true }).first().click();
  await page.waitForTimeout(400);
  const v = await input.inputValue();
  if (v !== ddmmyyyy) throw new Error(`ใส่วันที่ไม่ติด ได้ "${v}" ต้องการ "${ddmmyyyy}"`);
}

const num = s => Number(String(s || '').replace(/[^\d.]/g, '')) || 0;

/* ---------------- 724 flow ---------------- */
async function ensureLogin(page) {
  await page.goto(FORM_URL, { waitUntil: 'networkidle' });
  if (!page.url().includes('/login')) return;
  log('  • ล็อกอิน');
  const agentTab = page.getByRole('button', { name: 'สำหรับนายหน้า' });
  if (await exists(agentTab)) await agentTab.click();
  await page.fill('#username', E.AGENT_USER);
  await page.fill('#password', E.AGENT_PASS);
  await page.click('button[name="login-submit"]');
  await page.waitForURL(u => !String(u).includes('/login'), { timeout: 30000 });
  await page.goto(FORM_URL, { waitUntil: 'networkidle' });
  if (page.url().includes('/login')) throw new StepError('login', 'ล็อกอินไม่สำเร็จ ตรวจ AGENT_USER/AGENT_PASS ใน .env');
}

function vehicleCode(o) {
  if (o.vehicleType === 'motorcycle') {
    const cc = num(o.cc);
    return CODES.motorcycle.find(c => cc <= c.maxCc).code;
  }
  return CODES.car[o.ryType] || CODES.car.default;
}

async function choosePackage(page, o) {
  // กดปุ่มไปหน้าเลือกแพ็กเกจ ถ้ามี
  const goPkg = page.getByRole('button', { name: /เลือกแพ็?คเกจ|เลือกแพ็กเกจ|ดูแพ็?คเกจ|ถัดไป/ });
  if (await exists(goPkg)) { await goPkg.first().click(); await page.waitForLoadState('networkidle'); }

  // แบบ dropdown "เลือกบริษัทประกัน"
  const insurerLabel = page.locator('xpath=//label[contains(.,"บริษัทประกัน")]');
  let candidates;
  if (await exists(insurerLabel, 1000)) {
    const box = byLabel(page, 'บริษัทประกัน');
    await box.click();
    await page.waitForTimeout(800);
    candidates = page.getByRole('option').filter({ visible: true });
    if (!(await candidates.count())) candidates = page.locator('li').filter({ visible: true });
  } else {
    // แบบการ์ด: กล่องที่มีปุ่ม "เลือก"
    candidates = page.locator('xpath=//*[.//button[contains(.,"เลือก")] and (contains(.,"บาท") or contains(.,"ค่าส่งเสริม"))][not(.//*[.//button[contains(.,"เลือก")] and contains(.,"บาท")])]')
      .filter({ visible: true });
  }
  const n = await candidates.count();
  if (!n) throw new Error('ไม่พบแพ็กเกจ/บริษัทประกันให้เลือก');

  let best = 0, bestScore = -1;
  for (let i = 0; i < n; i++) {
    const t = await candidates.nth(i).innerText();
    const m = t.match(/ค่าส่งเสริมการขาย[^\d]*([\d,]+(?:\.\d+)?)/);
    const score = m ? num(m[1]) : -1;
    log(`    แพ็กเกจ ${i + 1}: ${t.replace(/\s+/g, ' ').slice(0, 90)}${m ? ` → ค่าส่งเสริม ${score}` : ''}`);
    if (score > bestScore) { bestScore = score; best = i; }
  }
  const chosen = candidates.nth(best);
  const text = (await chosen.innerText()).replace(/\s+/g, ' ').trim();
  const btn = chosen.locator('button:has-text("เลือก")');
  if (await btn.count()) await btn.first().click(); else await chosen.click();
  await page.waitForTimeout(800);
  return { packageName: text.slice(0, 120), commission: bestScore };
}

async function fillOrder(page, o) {
  await step('เปิดหน้าฟอร์ม', () => ensureLogin(page));

  await step('ประเภทการใช้งาน: ส่วนบุคคล', () => check(page, 'CarUse', 'PERSONAL'));

  if (o.vehicleType) await step('ประเภทรถ', async () => {
    const t = page.getByText(o.vehicleType === 'motorcycle' ? 'รถจักรยานยนต์' : 'รถยนต์', { exact: true }).filter({ visible: true });
    if (await exists(t, 800)) await t.first().click().catch(() => {});
  });

  await step('จังหวัดทะเบียนรถ', () => combo(page, page.getByPlaceholder('จังหวัดบนป้ายทะเบียนรถ'), o.plateProvince, o.plateProvince, { exact: true }));

  await step('รหัส/ขนาดรถ', async () => {
    const lbl = o.vehicleType === 'motorcycle' ? 'ขนาดรถ' : 'รหัสรถ';
    const box = (await exists(page.locator(`xpath=//label[contains(.,"${lbl}")]`), 800)) ? byLabel(page, lbl) : byLabel(page, 'ประเภทรถ');
    await combo(page, box, '', vehicleCode(o));
  });

  await step('ปีที่จดทะเบียน', () => combo(page, byLabel(page, 'ปีที่จดทะเบียน'), '', `${o.year} (`));
  await step('ยี่ห้อรถ', () => combo(page, byLabel(page, 'ยี่ห้อ'), o.brand.split(' ')[0], o.brand));
  await step('รุ่นรถ', async () => {
    const box = byLabel(page, 'รุ่นรถ');
    try { await combo(page, box, '', o.model); }
    catch { await combo(page, box, '', o.model.split(/[\s\-]/)[0]); }
  });
  await step('รุ่นย่อย', async () => {
    const box = byLabel(page, 'รุ่นย่อย');
    if (await exists(box, 800)) await combo(page, box, '', '', { first: true });
  });

  await step('คุ้มครอง 1 ปี', () => check(page, 'EffectiveType', 'FULLYEAR'));
  await step('วันเริ่มคุ้มครอง', () => setDate(page, page.getByPlaceholder('วัน/เดือน/ปี พ.ศ.').first(), o.startDate));

  const pkg = await step('เลือกแพ็กเกจ (ค่าส่งเสริมการขายสูงสุด)', () => choosePackage(page, o));

  const [plateA, plateB] = (() => { const m = o.plate.trim().match(/^(.*\D)\s*(\d+)$/); return m ? [m[1].trim(), m[2]] : [o.plate, '']; })();
  await step('เลขทะเบียน', async () => {
    await typeInto(page.getByPlaceholder('ตัวอย่าง : 1กข'), plateA);
    await typeInto(page.getByPlaceholder('ตัวอย่าง : 1234'), plateB);
  });
  await step('สีรถ', async () => {
    const box = page.getByPlaceholder('สีของรถ');
    if (!(await exists(box, 800)) || !o.color) return;
    try { await combo(page, box, o.color, o.color, { exact: true }); } catch { await combo(page, box, o.color, o.color); }
  });
  await step('เลขตัวถัง', () => typeInto(page.locator('input[placeholder^="ตัวอย่าง: 1FTLP"]'), o.chassis));
  await step('ซีซี', async () => {
    const cc = page.getByPlaceholder('ตัวอย่าง: 1XXX');
    if (await exists(cc, 800)) await typeInto(cc, o.cc);
  });
  await step('วิธีรับกรมธรรม์', () => check(page, 'FormatPolicyType', E.POLICY_FORMAT || 'pdf'));

  await step('ผู้เอาประกัน: คนไทย', async () => { await check(page, 'individualType', 'thai'); await page.waitForTimeout(600); });
  await step('คำนำหน้า', () => combo(page, page.getByPlaceholder('คำนำหน้า'), o.title || 'นาย', o.title || 'นาย', { exact: true }));
  await step('ชื่อ-นามสกุล', async () => {
    await typeInto(page.getByPlaceholder('ชื่อ', { exact: true }), o.firstName);
    await typeInto(page.getByPlaceholder('นามสกุล', { exact: true }), o.lastName);
  });
  await step('เลขบัตรประชาชน', () => typeInto(page.locator('input[name="IdCard"]'), o.idCard));
  await step('วันเกิด', async () => {
    const b = page.locator('input[name="BirthDay"]');
    await b.click(); await b.pressSequentially(o.birthDate.replace(/\//g, ''), { delay: 40 });
    const v = await b.inputValue();
    if (v !== o.birthDate) throw new Error(`ได้ "${v}"`);
  });
  await step('เบอร์มือถือ', () => typeInto(page.locator('input[name="PhoneNumber"]'), o.phone));

  await step('ที่อยู่', async () => {
    await check(page, 'addressType', 'house');
    await typeInto(page.getByPlaceholder('บ้านเลขที่', { exact: true }), o.houseNo || '-');
    if (o.village) await typeInto(page.getByPlaceholder('หมู่บ้าน', { exact: true }), o.village);
    if (o.moo) await typeInto(page.getByPlaceholder('หมู่ที่', { exact: true }), o.moo);
    if (o.soi) await typeInto(page.getByPlaceholder('ซอย', { exact: true }), o.soi);
    if (o.road) await typeInto(page.getByPlaceholder('ถนน', { exact: true }), o.road);
    await combo(page, page.getByPlaceholder('จังหวัด', { exact: true }), o.province, o.province, { exact: true });
    const dist = o.district.replace(/^(อำเภอ|เขต|อ\.)/, '');
    await combo(page, page.getByPlaceholder('เขต/อำเภอ'), dist, dist);
    const sub = o.subdistrict.replace(/^(ตำบล|แขวง|ต\.)/, '');
    await combo(page, page.getByPlaceholder('แขวง/ตำบล'), sub, sub);
  });

  const summary = await step('อ่านยอดชำระ', async () => {
    const body = await page.locator('body').innerText();
    const total = (body.match(/รวมยอดที่ต้องชำระ\s*([\d,]+\.\d{2})/) || body.match(/ราคา\s*([\d,]+\.\d{2})\s*บาท/) || [])[1] || '';
    const credit = (body.match(/มีวงเงินอยู่:?\s*([\d,]+\.\d{2})/) || [])[1] || '';
    const insurer = (body.match(/(?:บริษัท|กลาง)[^\n•]*?จำกัด(?:\s*\(มหาชน\))?/) || [])[0] || '';
    return { total, credit, insurer };
  });
  await page.screenshot({ path: path.join(SHOTS, `${o.orderId}-1-before-pay.png`), fullPage: true });

  const warn = summary.credit && summary.total && num(summary.credit) < num(summary.total)
    ? `วงเงินมัดจำคงเหลือ ${summary.credit} บาท น้อยกว่ายอด ${summary.total} บาท` : '';
  return { premium: summary.total, insurer: summary.insurer, packageName: pkg.packageName, note: warn };
}

async function pay(page, o) {
  await step('ติ๊กยืนยันความถูกต้อง', () => check(page, 'PDPA'));
  await step('กดทำรายการ', async () => {
    await page.getByRole('button', { name: 'ทำรายการ' }).click();
    const confirm = page.getByRole('button', { name: /^(ยืนยัน|ตกลง|ชำระเงิน|ยืนยันการชำระ)/ });
    if (await exists(confirm, 4000)) await confirm.first().click();
  });
  await page.waitForLoadState('networkidle').catch(() => {});
  await page.waitForTimeout(3000);
  await page.screenshot({ path: path.join(SHOTS, `${o.orderId}-2-after-pay.png`), fullPage: true });
  const body = await page.locator('body').innerText();
  if (/ไม่สำเร็จ|ผิดพลาด|ไม่เพียงพอ|error/i.test(body) && !/สำเร็จแล้ว/.test(body)) {
    throw new StepError('ผลการชำระ', body.match(/.*(ไม่สำเร็จ|ผิดพลาด|ไม่เพียงพอ).*/)?.[0] || 'ระบบแจ้งไม่สำเร็จ');
  }
  const policyNo = (body.match(/(?:เลขที่กรมธรรม์|เลขกรมธรรม์|Policy\s*No\.?)\s*[:：]?\s*([A-Z0-9][A-Z0-9\-\/]{5,})/i) || [])[1] || '';
  return { policyNo };
}

/* ---------------- main loops ---------------- */
async function waitApproval(id) {
  const until = Date.now() + APPROVAL_TIMEOUT_MS;
  while (Date.now() < until) {
    const { status } = await api('status', { id });
    if (status !== 'AWAIT_APPROVAL') return status;
    await sleep(8000);
  }
  return 'TIMEOUT';
}

async function processOrder(ctx, o) {
  log(`▶ ${o.orderId} ${o.plate} ${o.plateProvince} — ${o.firstName} ${o.lastName}`);
  const page = await ctx.newPage();
  try {
    const filled = await fillOrder(page, o);
    await api('update', { id: o.orderId, status: 'AWAIT_APPROVAL', fields: filled });
    log(`  ⏳ รออนุมัติใน LINE (ยอด ${filled.premium} บาท)`);
    const st = await waitApproval(o.orderId);
    if (st !== 'APPROVED') {
      log(`  ✋ ไม่ชำระ (${st})`);
      if (st === 'TIMEOUT') await api('update', { id: o.orderId, status: 'ERROR', fields: { note: 'รออนุมัติเกินเวลา ยังไม่ได้ชำระ' } });
      return;
    }
    const res = await pay(page, o);
    await api('update', { id: o.orderId, status: 'PAID', fields: res });
    log(`  ✅ ชำระแล้ว ${res.policyNo || ''}`);
  } catch (e) {
    log('  ❌', e.message);
    await page.screenshot({ path: path.join(SHOTS, `${o.orderId}-error.png`), fullPage: true }).catch(() => {});
    await api('update', { id: o.orderId, status: 'ERROR', fields: { note: e.message.slice(0, 300) } }).catch(() => {});
  } finally {
    if (E.KEEP_PAGES !== '1') await page.close().catch(() => {});
  }
}

async function launch() {
  return chromium.launchPersistentContext(path.join(__dirname, '.browser-profile'), {
    headless: E.HEADLESS === '1', executablePath: CHROME || undefined, viewport: { width: 1280, height: 900 }, locale: 'th-TH'
  });
}

async function main() {
  for (const k of ['AGENT_USER', 'AGENT_PASS'].concat(MODE === 'run' ? ['GAS_URL', 'WORKER_SECRET'] : [])) {
    if (!E[k]) { console.error(`ยังไม่ได้ตั้งค่า ${k} ในไฟล์ .env`); process.exit(1); }
  }
  const ctx = await launch();

  if (MODE === 'inspect') {
    const page = await ctx.newPage();
    await ensureLogin(page);
    await page.waitForTimeout(2000);
    const info = await page.evaluate(() => ({
      url: location.href,
      labels: [...document.querySelectorAll('label')].map(l => l.innerText.trim()).filter(Boolean),
      inputs: [...document.querySelectorAll('input,select,textarea')].map(i => ({ tag: i.tagName, name: i.name, type: i.type, placeholder: i.placeholder, value: i.value })),
      buttons: [...document.querySelectorAll('button')].map(b => b.innerText.trim()).filter(Boolean),
      text: document.body.innerText.slice(0, 5000)
    }));
    fs.writeFileSync(path.join(__dirname, 'inspect.json'), JSON.stringify(info, null, 2));
    await page.screenshot({ path: path.join(SHOTS, 'inspect.png'), fullPage: true });
    log('บันทึก inspect.json และ shots/inspect.png แล้ว — ปิดหน้าต่างเบราว์เซอร์เพื่อจบ');
    await page.waitForEvent('close', { timeout: 0 }).catch(() => {});
    return ctx.close();
  }

  if (MODE === 'dry') {
    const o = JSON.parse(fs.readFileSync(path.join(__dirname, 'sample-order.json'), 'utf8'));
    const page = await ctx.newPage();
    try {
      const r = await fillOrder(page, o);
      log('✅ กรอกครบ (ยังไม่ชำระ):', r);
    } catch (e) {
      log('❌', e.message);
      await page.screenshot({ path: path.join(SHOTS, 'dry-error.png'), fullPage: true });
    }
    log('ตรวจหน้าเว็บได้เลย — ปิดหน้าต่างเบราว์เซอร์เพื่อจบ (บอทไม่กดชำระในโหมดนี้)');
    await page.waitForEvent('close', { timeout: 0 }).catch(() => {});
    return ctx.close();
  }

  log(`🤖 พรบ555 worker เริ่มทำงาน — เช็กคิวทุก ${POLL_MS / 1000} วินาที (Ctrl+C เพื่อหยุด)`);
  for (;;) {
    try {
      const { order } = await api('next');
      if (order) { await processOrder(ctx, order); continue; }
    } catch (e) { log('เชื่อมต่อ Google Sheet ไม่ได้:', e.message); }
    await sleep(POLL_MS);
  }
}

if (require.main === module) main();
module.exports = { byLabel, combo, pickOption, setDate, choosePackage, check, typeInto };
