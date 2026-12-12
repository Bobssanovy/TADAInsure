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
  catch (e) {
    if (e instanceof StepError) throw e;
    const se = new StepError(name, e.message.split('\n')[0]); se.options = e.options; throw se;
  }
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

// ช่องแบบ mask ของ FormKit (เช่น วว/ดด/ปี พ.ศ.): ล้างให้หมด → ไปต้นช่อง → พิมพ์ทีละตัวช้าๆ → ตรวจค่าจริง (ลองซ้ำได้ 3 ครั้ง)
async function typeMask(page, loc, want) {
  const digits = want.replace(/\D/g, '');
  const fid = await loc.getAttribute('id').catch(() => null);
  let v = '';
  for (let attempt = 0; attempt < 3; attempt++) {
    await loc.scrollIntoViewIfNeeded();
    await loc.click();
    await loc.press(process.platform === 'darwin' ? 'Meta+A' : 'Control+A');
    await loc.press('Backspace');
    await loc.press('End').catch(() => {});
    for (let i = 0; i < 14; i++) await loc.press('Backspace');
    await page.waitForTimeout(250);
    await loc.press('Home').catch(() => {});
    await loc.pressSequentially(attempt === 2 ? want : digits, { delay: 90 + attempt * 60 });
    await page.waitForTimeout(300);
    await loc.press('Tab').catch(() => {});
    await page.waitForTimeout(300);
    v = (await loc.inputValue().catch(() => '')).replace(/\s/g, '');
    const empty = fid ? await page.locator(`[data-id="${fid}"]`).first().getAttribute('data-empty').catch(() => null) : null;
    if (v === want && empty !== 'true') return;
    log(`    ↻ ช่องได้ "${v}" ต้องการ "${want}" ลองใหม่ (${attempt + 1}/3)`);
  }
  throw new Error(`ได้ "${v}" ต้องการ "${want}"`);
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
  if (!(await box.count()) || (await box.isChecked())) return;
  await box.scrollIntoViewIfNeeded().catch(() => {});
  try { await box.check({ force: true, timeout: 5000 }); }
  catch { // ช่องเลือกถูกซ่อน/อยู่นอกจอ → คลิกผ่าน label หรือสั่งคลิกใน DOM ตรงๆ
    const id = await box.getAttribute('id');
    const lbl = id ? page.locator(`label[for="${id}"]`) : null;
    if (lbl && await lbl.count()) await lbl.first().click({ force: true });
    else await box.evaluate(el => el.click());
    if (!(await box.isChecked())) throw new Error(`เลือก ${name}=${value} ไม่ติด`);
  }
}

async function exists(loc, ms = 1500) {
  try { await loc.first().waitFor({ state: 'visible', timeout: ms }); return true; } catch { return false; }
}

const TH_MONTHS = ['มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน', 'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'];

// ใส่วันที่รูปแบบ dd/mm/yyyy (พ.ศ.) — ลองหลายวิธี: พิมพ์ตัวเลข, พิมพ์มี /, ตั้งค่าตรง, ปฏิทิน (คลิกเฉพาะในกล่องปฏิทิน)
async function setDate(page, input, ddmmyyyy) {
  const [d, m, y] = ddmmyyyy.split('/').map(Number);
  const ok = async () => {
    // FormKit: ตัวอักษรในช่องอาจขึ้น แต่ค่าจริงยังว่าง (data-empty="true") → ถือว่ายังไม่ติด
    const fid = await input.getAttribute('id').catch(() => null);
    if (fid && (await page.locator(`[data-id="${fid}"]`).first().getAttribute('data-empty').catch(() => null)) === 'true') return false;
    const v = (await input.inputValue().catch(() => '')).replace(/\s/g, '');
    return v === ddmmyyyy || v === `${d}/${m}/${y}` || v === `${String(d).padStart(2, '0')}/${String(m).padStart(2, '0')}/${y - 543}`;
  };
  await page.keyboard.press('Escape').catch(() => {}); // ปิดกล่องแจ้งเตือน/เมนูที่ค้างอยู่
  await input.scrollIntoViewIfNeeded();
  // เว็บ 724 ใช้ปฏิทิน FormKit: ช่องวันมี aria-label เช่น "13 มกราคม 2570" → เปิดปฏิทิน เลื่อนเดือน แล้วคลิกวันนั้นตรงๆ
  const id = await input.getAttribute('id').catch(() => null);
  if (id && (await page.locator(`#${id}_popover, #${id}.buddhist-datepicker__input`).count())) {
    const pop = page.locator(`#${id}_popover`);
    if (!(await pop.isVisible().catch(() => false))) { await input.click(); await page.waitForTimeout(400); }
    if (await pop.isVisible().catch(() => false)) {
      const want = y * 12 + m, label = `${d} ${TH_MONTHS[m - 1]} ${y}`;
      for (let i = 0; i < 40; i++) {
        const cell = pop.locator(`td.formkit-day-cell[aria-label="${label}"]:not([data-is-extra="true"])`);
        if (await cell.count()) {
          if ((await cell.first().getAttribute('data-disabled')) === 'true') throw new Error(`เว็บไม่ให้เลือกวันที่ ${ddmmyyyy} (วันที่นี้ถูกปิดไว้)`);
          await cell.first().click(); break;
        }
        const cm = TH_MONTHS.indexOf((await pop.locator(`#${id}_month_button`).innerText().catch(() => '')).trim()) + 1;
        const cy = Number((await pop.locator(`#${id}_year_button`).innerText().catch(() => '')).trim());
        const dir = cm && cy ? (cy * 12 + cm < want ? 'next' : 'prev') : 'next';
        await pop.locator(`#${id}_${dir}_button`).click(); await page.waitForTimeout(200);
      }
      await page.waitForTimeout(400);
      if (await ok()) { await page.keyboard.press('Escape').catch(() => {}); return; }
    }
  }
  const sel = process.platform === 'darwin' ? 'Meta+A' : 'Control+A';
  for (const txt of [ddmmyyyy.replace(/\//g, ''), ddmmyyyy]) {
    await input.click(); await input.press(sel).catch(() => {}); await input.press('Backspace').catch(() => {});
    await input.pressSequentially(txt, { delay: 40 });
    await input.press('Enter').catch(() => {});
    await page.waitForTimeout(300);
    if (await ok()) { await page.keyboard.press('Escape').catch(() => {}); return; }
  }
  // ตั้งค่าตรง (ช่องแบบ readonly ของ React/Vue)
  await input.evaluate((el, v) => {
    const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
    el.removeAttribute('readonly'); set.call(el, v);
    el.dispatchEvent(new Event('input', { bubbles: true })); el.dispatchEvent(new Event('change', { bubbles: true })); el.dispatchEvent(new Event('blur', { bubbles: true }));
  }, ddmmyyyy).catch(() => {});
  await page.waitForTimeout(300);
  if (await ok()) return;

  // ปฏิทิน: หากล่องปฏิทินที่เพิ่งเปิด แล้วเลื่อนเดือน/คลิกวันเฉพาะในกล่องนั้น
  await input.click();
  await page.waitForTimeout(500);
  const pop = page.locator('.react-datepicker, .MuiPickersPopper-root, .MuiDateCalendar-root, .ant-picker-dropdown, .flatpickr-calendar.open, .vdp-datepicker__calendar, .dp__menu, .datepicker, [class*="calendar" i]:not(body), [class*="picker" i][class*="popup" i], [role="dialog"]:has([role="grid"]), [role="grid"]')
    .filter({ visible: true }).last();
  if (!(await pop.count())) throw new Error(`ใส่วันที่ไม่ติด (ไม่พบปฏิทิน) ต้องการ "${ddmmyyyy}"`);
  const yCE = y - 543;
  for (let i = 0; i < 24; i++) {
    const head = await pop.innerText().catch(() => '');
    if (head.includes(TH_MONTHS[m - 1]) && (head.includes(String(y)) || head.includes(String(yCE)))) break;
    const next = pop.locator('button[aria-label*="next" i], [class*="next" i], button:has-text(">"), button:has-text("›"), button:has-text("»")').filter({ visible: true }).first();
    if (!(await next.count())) break;
    await next.click(); await page.waitForTimeout(250);
  }
  await pop.locator(`xpath=.//*[self::button or self::td or self::div or self::span][normalize-space(text())="${d}" and not(contains(@class,"disabled")) and not(contains(@class,"outside")) and not(contains(@class,"other"))]`)
    .filter({ visible: true }).first().click();
  await page.waitForTimeout(400);
  if (!(await ok())) throw new Error(`ใส่วันที่ไม่ติด ได้ "${await input.inputValue().catch(() => '')}" ต้องการ "${ddmmyyyy}"`);
}

const num = s => Number(String(s || '').replace(/[^\d.]/g, '')) || 0;

/* ---------------- 724 flow ---------------- */
async function ensureLogin(page) {
  await page.goto(FORM_URL, { waitUntil: 'networkidle' });
  if (!page.url().includes('/login')) {
    if (!(await sessionExpired(page))) return;
    await page.goto(LOGIN_URL, { waitUntil: 'networkidle' }); // หน้าแจ้งหมดเวลา → ไปหน้า login ตรงๆ
    if (!page.url().includes('/login')) return;
  }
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

// เว็บ 724 หมดเวลา (session expired): เด้งไปหน้า login หรือขึ้นกล่องข้อความให้เข้าสู่ระบบใหม่
async function sessionExpired(page) {
  if (page.url().includes('/login')) return true;
  // ดูเฉพาะกล่องแจ้งเตือน (ในฟอร์มมีคำว่า "หมดอายุ" ปกติอยู่แล้ว ห้ามอ่านทั้งหน้า)
  const dlg = page.locator('[role=dialog], [role=alertdialog], .modal.show, .swal2-popup, .ant-modal, .MuiDialog-root').filter({ visible: true });
  const n = await dlg.count().catch(() => 0);
  for (let i = 0; i < n; i++) {
    const t = await dlg.nth(i).innerText({ timeout: 2000 }).catch(() => '');
    if (/หมดเวลา|หมดอายุ|เซสชัน|session|token|เข้าสู่ระบบ(?:ใหม่|อีกครั้ง)|log\s*in again|unauthori[sz]ed/i.test(t)) return true;
  }
  return false;
}

// เข้าระบบใหม่ ถ้าหมดเวลา (กดปุ่มตกลงในกล่องแจ้งเตือนก่อน ถ้ามี)
async function relogin(page) {
  log('  ↻ เว็บ 724 หมดเวลา — เข้าสู่ระบบใหม่');
  const ok = page.getByRole('button', { name: /^(ตกลง|OK|เข้าสู่ระบบ)$/i });
  if (await exists(ok, 800)) await ok.first().click().catch(() => {});
  await page.context().clearCookies().catch(() => {});
  await ensureLogin(page);
}

// ประเภทรถ + ขนาดรถ ตามที่เว็บ 724 ใช้ (แก้ได้ใน vehicle-codes.json)
function vehicleSpec(o) {
  const isEV = /ไฟฟ้า|EV/i.test(o.fuel || '') || /\bEV\b/i.test(o.model || '');
  if (o.vehicleType === 'motorcycle') {
    const cc = num(o.cc) || 125;
    const m = CODES.motorcycle;
    return { type: m.type, ev: isEV, code: (isEV && m.evCode) || m.sizes.find(c => cc <= c.maxCc).code };
  }
  const c = CODES.car[o.ryType] || CODES.car.default;
  return { type: c.type, match: c.match ? new RegExp(c.match) : null, ev: isEV, code: (isEV && c.evCode) || c.code };
}

// คลิกตัวเลือกแรกใน dropdown ที่ตรงเงื่อนไข (ฟังก์ชันรับข้อความของตัวเลือก)
async function pickWhere(page, test, label) {
  await page.waitForTimeout(600);
  const opts = page.getByRole('option').filter({ visible: true });
  let n = await opts.count(), pool = opts;
  if (!n) { pool = page.locator('[role=listbox] li, li').filter({ visible: true }); n = await pool.count(); }
  const texts = [];
  for (let i = 0; i < n; i++) {
    const t = (await pool.nth(i).innerText()).replace(/\s+/g, ' ').trim();
    texts.push(t);
    if (test(t)) { await pool.nth(i).click(); await page.waitForTimeout(500); return t; }
  }
  const err = new Error(`ไม่พบตัวเลือก ${label} (มี: ${texts.slice(0, 8).join(' / ')})`);
  err.options = texts; // ส่งรายการให้ลูกค้าเลือกใน LINE
  throw err;
}

async function openCombo(page, label) {
  const box = byLabel(page, label);
  await box.scrollIntoViewIfNeeded();
  await box.click();
  return box;
}

async function choosePackage(page, o) {
  // หน้ากรอกข้อมูล → กด "ไปเลือกแพ็กเกจ"
  if (!page.url().includes('/packages')) {
    const goPkg = page.getByRole('button', { name: /^\s*(ไป)?เลือกแพ็?[กค]เกจ\s*$|ดูแพ็?[กค]เกจ/ });
    if (await exists(goPkg, 3000)) { await goPkg.first().click(); }
    await page.waitForURL(/\/packages/, { timeout: 30000 }).catch(() => {});
  }
  // รอการ์ดแพ็กเกจโหลด (ปุ่ม "เลือกแพ็กเกจนี้")
  const btns = page.locator('button').filter({ hasText: /เลือกแพ็?[กค]เกจนี้/ });
  await btns.first().waitFor({ state: 'visible', timeout: 45000 }).catch(() => {});
  const n = await btns.count();
  if (!n) throw new Error('ไม่พบแพ็กเกจให้เลือก (หน้าแพ็กเกจยังไม่โหลด หรือไม่มีบริษัทรับประกันรถคันนี้)');

  // อ่านค่าส่งเสริมการขายของแต่ละการ์ด เลือกค่าสูงสุด (ถ้าเท่ากันใช้ใบแรก)
  let best = 0, bestScore = -1, bestText = '';
  for (let i = 0; i < n; i++) {
    const card = btns.nth(i).locator('xpath=ancestor::*[contains(normalize-space(.),"ค่าส่งเสริมการขาย") and contains(normalize-space(.),"บริษัท")][1]');
    const t = ((await card.count()) ? await card.innerText() : await btns.nth(i).locator('xpath=ancestor::*[contains(.,"บาท")][1]').innerText().catch(() => '')).replace(/\s+/g, ' ');
    const m = t.match(/ค่าส่งเสริมการขาย[^\d]*([\d,]+(?:\.\d+)?)/);
    const score = m ? num(m[1]) : -1;
    log(`    แพ็กเกจ ${i + 1}: ${t.slice(0, 90)}${m ? ` → ค่าส่งเสริม ${score}` : ''}`);
    if (score > bestScore) { bestScore = score; best = i; bestText = t; }
  }
  await btns.nth(best).scrollIntoViewIfNeeded().catch(() => {});
  await btns.nth(best).click();
  await page.waitForTimeout(1000);

  // กด "ไปกรอกข้อมูลสั่งซื้อ" (ปุ่มจะกดได้หลังเลือกแพ็กเกจ)
  const next = page.getByRole('button', { name: /ไปกรอกข้อมูลสั่งซื้อ/ });
  for (let i = 0; i < 20 && (await next.count()) && !(await next.first().isEnabled()); i++) await page.waitForTimeout(500);
  if (await next.count()) {
    if (!(await next.first().isEnabled())) throw new Error('เลือกแพ็กเกจแล้ว แต่ปุ่ม "ไปกรอกข้อมูลสั่งซื้อ" ยังกดไม่ได้');
    await next.first().click();
    await page.waitForURL(u => !String(u).includes('/packages'), { timeout: 30000 }).catch(() => {});
    await page.waitForLoadState('networkidle').catch(() => {});
  }
  const name = (bestText.match(/(?:พ\.ร\.บ\.\s*)?บริษัท[^\d]*?(?:จำกัด(?:\s*\(มหาชน\))?)/) || [bestText.slice(0, 80)])[0];
  log(`    ✔ เลือก ${name} (ค่าส่งเสริม ${bestScore})`);
  return { packageName: name.slice(0, 120), commission: bestScore };
}

async function fillOrder(page, o) {
  await step('เปิดหน้าฟอร์ม', () => ensureLogin(page));
  const spec = vehicleSpec(o);

  await step('ประเภทการใช้งาน: ส่วนบุคคล', async () => {
    const radio = page.locator('input[name="CarUse"][value="PERSONAL"]');
    if (await radio.count()) return check(page, 'CarUse', 'PERSONAL');
    await page.getByText('ส่วนบุคคล', { exact: true }).first().click();
  });

  await step('จังหวัดทะเบียนรถ', async () => {
    const box = await openCombo(page, 'จังหวัดทะเบียนรถ');
    await box.pressSequentially(o.plateProvince, { delay: 40 });
    await pickWhere(page, t => t === o.plateProvince, o.plateProvince);
  });

  await step('ประเภทรถ', async () => {
    const lbl = page.locator('xpath=//label[contains(.,"ประเภทรถยนต์") or contains(.,"ประเภทรถจักรยานยนต์")]');
    if (!(await exists(lbl, 800))) return; // หน้า พ.ร.บ. จักรยานยนต์ไม่มีช่องนี้
    await openCombo(page, (await lbl.first().innerText()).replace(/[*\s]+$/, '').trim());
    // ข้อความในเว็บไม่ตรงกันทุกตัว ("7 คน" / "7 ที่นั่ง") จึงจับด้วย regex จาก vehicle-codes.json
    const okType = t => (spec.match ? spec.match.test(t) : t.includes(spec.type)) && !/น้ำมัน|แก๊ส|กรด/.test(t);
    await pickWhere(page, t => okType(t) && (spec.ev ? /ไฟฟ้า/.test(t) : !/ไฟฟ้า/.test(t)), spec.type + (spec.ev ? ' (ไฟฟ้า)' : ''));
  });

  await step('ขนาดรถ', async () => {
    await openCombo(page, 'ขนาดรถ');
    const re = new RegExp('^' + spec.code.replace('.', '\\.') + '\\s*\\|');
    await pickWhere(page, t => re.test(t), spec.code);
  });

  await step('ปีที่จดทะเบียน', async () => {
    await openCombo(page, 'ปีที่จดทะเบียน');
    await pickWhere(page, t => t.startsWith(o.year + ' '), o.year);
  });

  await step('ยี่ห้อรถ', async () => {
    const box = await openCombo(page, 'ยี่ห้อ');
    await box.pressSequentially(o.brand.split(' ')[0], { delay: 40 });
    const want = o.brand.toUpperCase();
    try { await pickWhere(page, t => t.toUpperCase() === want, o.brand); }
    catch { await pickWhere(page, t => t.toUpperCase().includes(want), o.brand); }
  });

  await step('รุ่นรถ', async () => {
    await openCombo(page, 'รุ่นรถ');
    const want = o.model.toUpperCase().replace(/\s+/g, ' ');
    const first = want.split(/[\s\-]/)[0];
    try { await pickWhere(page, t => t.toUpperCase() === want, o.model); }
    catch { await pickWhere(page, t => t.toUpperCase().includes(want) || t.toUpperCase().startsWith(first), o.model); }
  });

  await step('รุ่นย่อย', async () => {
    const lbl = page.locator('xpath=//label[contains(.,"รุ่นย่อย")]');
    if (!(await exists(lbl, 800))) return;
    await openCombo(page, 'รุ่นย่อย');
    if (o.subModel) return pickWhere(page, t => t === o.subModel, o.subModel); // ลูกค้าเลือกไว้แล้ว
    await page.waitForTimeout(600);
    // เลือกรุ่นย่อยที่ ซีซี ใกล้เคียงที่สุด (รถไฟฟ้าเลือกที่มีคำว่า EV)
    const opts = page.getByRole('option').filter({ visible: true });
    const n = await opts.count();
    let best = 0, bestScore = Infinity;
    for (let i = 0; i < n; i++) {
      const t = await opts.nth(i).innerText();
      const cc = (t.match(/\((\d+)\s*cc\)/i) || [])[1];
      let score = cc != null && num(o.cc) ? Math.abs(Number(cc) - num(o.cc)) : 5000;
      if (spec.ev && /EV/i.test(t)) score -= 10000;
      if (score < bestScore) { bestScore = score; best = i; }
    }
    if (n) await opts.nth(best).click(); else await pickWhere(page, () => true, 'รุ่นย่อย');
  });

  if (o.startDate) await step('คุ้มครอง 1 ปี + วันเริ่มคุ้มครอง', async () => {
    const full = page.locator('input[name="EffectiveType"][value="FULLYEAR"]');
    if (await full.count()) await check(page, 'EffectiveType', 'FULLYEAR');
    else { const t = page.getByText('คุ้มครอง 1 ปี', { exact: true }); if (await exists(t, 800)) await t.first().click(); }
    const d = page.getByPlaceholder('วัน/เดือน/ปี พ.ศ.').first();
    if (await exists(d, 1500)) await setDate(page, d, o.startDate);
  });

  const pkg = await step('เลือกแพ็กเกจ (ค่าส่งเสริมการขายสูงสุด)', () => choosePackage(page, o));

  // ถ้าวันคุ้มครองอยู่หลังหน้าเลือกแพ็กเกจ
  await step('วันเริ่มคุ้มครอง (หลังเลือกแพ็กเกจ)', async () => {
    const d = page.getByPlaceholder('วัน/เดือน/ปี พ.ศ.').first();
    if (await exists(d, 800) && (await d.inputValue()) !== o.startDate) {
      const full = page.locator('input[name="EffectiveType"][value="FULLYEAR"]');
      if (await full.count()) await check(page, 'EffectiveType', 'FULLYEAR');
      await setDate(page, d, o.startDate);
    }
  });

  const [plateA, plateB] = (() => { const m = o.plate.trim().match(/^(.*\D)\s*(\d+)$/); return m ? [m[1].trim(), m[2]] : [o.plate, '']; })();
  await step('เลขทะเบียน', async () => {
    await typeInto(page.getByPlaceholder('ตัวอย่าง : 1กข'), plateA);
    await typeInto(page.getByPlaceholder('ตัวอย่าง : 1234'), plateB);
  });
  await step('สีรถ', async () => {
    const box = page.getByPlaceholder('สีของรถ');
    if (!(await exists(box, 800))) return;
    await box.scrollIntoViewIfNeeded().catch(() => {});
    if (!o.color) { await box.click(); return pickWhere(page, () => false, 'สีรถ (เอกสารไม่มีสี)'); } // ส่งรายการสีให้ลูกค้าเลือกใน LINE
    await box.click(); await box.pressSequentially(o.color, { delay: 40 });
    try { await pickWhere(page, t => t === o.color, o.color); }
    catch {
      // สีสองสี (เช่น "ส้มดำ") ไม่มีในรายการ → ใช้สีหลักตัวแรก
      await box.fill('').catch(() => {}); await box.click();
      await pickWhere(page, t => t.includes(o.color) || (t.length >= 2 && o.color.startsWith(t)), o.color);
    }
  });
  await step('เลขตัวถัง', () => typeInto(page.locator('input[placeholder^="ตัวอย่าง: 1FTLP"]'), o.chassis));
  await step('ซีซี', async () => {
    const cc = page.getByPlaceholder('ตัวอย่าง: 1XXX');
    if (num(o.cc) && await exists(cc, 800)) await typeInto(cc, o.cc); // รถไฟฟ้าไม่มี ซีซี ปล่อยค่าที่เว็บใส่ให้
  });

  await step('วิธีรับกรมธรรม์: PDF', async () => {
    const radio = page.locator('input[name="FormatPolicyType"][value="pdf"]');
    if (await radio.count()) return check(page, 'FormatPolicyType', 'pdf');
    await page.getByText('รับเป็นไฟล์ PDF', { exact: true }).first().click();
  });

  await step('ผู้เอาประกัน: บุคคลธรรมดา / คนไทย', async () => {
    const ind = page.getByText('บุคคลธรรมดา', { exact: true });
    if (await exists(ind, 800)) await ind.first().click();
    const th = page.locator('input[name="individualType"][value="thai"]');
    if (await th.count()) await check(page, 'individualType', 'thai'); else await page.getByText('คนไทย', { exact: true }).first().click();
    await page.waitForTimeout(600);
  });
  await step('คำนำหน้า', async () => {
    const box = page.getByPlaceholder('คำนำหน้า');
    await box.click(); await box.pressSequentially(o.title || 'นาย', { delay: 40 });
    await pickWhere(page, t => t === (o.title || 'นาย'), o.title || 'นาย');
  });
  await step('ชื่อ-นามสกุล', async () => {
    await typeInto(page.getByPlaceholder('ชื่อ', { exact: true }), o.firstName);
    await typeInto(page.getByPlaceholder('นามสกุล', { exact: true }), o.lastName);
  });
  await step('เลขบัตรประชาชน', async () => {
    const a = page.locator('input[name="IdCard"]');
    await typeInto((await a.count()) ? a : byLabel(page, 'เลขบัตรประชาชน'), o.idCard);
  });
  await step('วันเกิด', async () => {
    const a = page.locator('input[name="BirthDay"]');
    const b = (await a.count()) ? a : byLabel(page, 'วันเดือนปีเกิด');
    const [d, m, y] = String(o.birthDate || '').split('/');
    if (!d || !m || !y) throw new Error(`วันเกิดในรายการไม่ครบ "${o.birthDate || ''}"`);
    const want = `${d.padStart(2, '0')}/${m.padStart(2, '0')}/${y}`;
    await typeMask(page, b, want);
  });
  await step('เบอร์มือถือ', async () => {
    const a = page.locator('input[name="PhoneNumber"]');
    await typeInto((await a.count()) ? a : byLabel(page, 'เบอร์มือถือ'), o.phone);
  });

  await step('ที่อยู่', async () => {
    const house = page.getByText('บ้านอาศัย', { exact: true });
    if (await exists(house, 800)) await house.first().click();
    await typeInto(page.getByPlaceholder('บ้านเลขที่', { exact: true }), o.houseNo || '-');
    if (o.village) await typeInto(page.getByPlaceholder('หมู่บ้าน', { exact: true }), o.village);
    if (o.moo) await typeInto(page.getByPlaceholder('หมู่ที่', { exact: true }), o.moo);
    if (o.soi) await typeInto(page.getByPlaceholder('ซอย', { exact: true }), o.soi);
    if (o.road) await typeInto(page.getByPlaceholder('ถนน', { exact: true }), o.road);
    const prov = page.getByPlaceholder('จังหวัด', { exact: true });
    await prov.click(); await prov.pressSequentially(o.province, { delay: 40 });
    await pickWhere(page, t => t === o.province, o.province);
    const dist = o.district.replace(/^(อำเภอ|เขต|อ\.)/, '');
    const db = page.getByPlaceholder('เขต/อำเภอ');
    await db.click(); await db.pressSequentially(dist, { delay: 40 });
    await pickWhere(page, t => t.replace(/^(อำเภอ|เขต)/, '').startsWith(dist), dist);
    const sub = o.subdistrict.replace(/^(ตำบล|แขวง|ต\.)/, '');
    const sb = page.getByPlaceholder('แขวง/ตำบล');
    await sb.click(); await sb.pressSequentially(sub, { delay: 40 });
    await pickWhere(page, t => t.replace(/^(ตำบล|แขวง)/, '').startsWith(sub), sub);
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
async function waitApproval(id, page) {
  const until = Date.now() + APPROVAL_TIMEOUT_MS;
  let lastPing = Date.now();
  while (Date.now() < until) {
    const { status } = await api('status', { id });
    if (status !== 'AWAIT_APPROVAL') return status;
    // กันเว็บ 724 หมดเวลาระหว่างรอพี่อนุมัติ: ยิงคำขอเบาๆ ไปที่เว็บทุก 3 นาที
    if (page && Date.now() - lastPing > 180000) {
      lastPing = Date.now();
      await page.evaluate(() => fetch(location.href, { credentials: 'include', cache: 'no-store' }).then(() => 1).catch(() => 0)).catch(() => {});
    }
    await sleep(8000);
  }
  return 'TIMEOUT';
}

// เปิดเบราว์เซอร์ใหม่อัตโนมัติ ถ้าหน้าต่างถูกปิดไป
let CTX = null;
async function getContext() {
  if (CTX) { try { await CTX.cookies(); return CTX; } catch { CTX = null; } }
  CTX = await launch();
  CTX.on('close', () => { CTX = null; });
  return CTX;
}

async function processOrder(_ctx, o) {
  log(`▶ ${o.orderId} ${o.plate} ${o.plateProvince} — ${o.firstName} ${o.lastName}`);
  let page;
  try {
    const c = await getContext();
    for (const p of c.pages().slice(1)) await p.close().catch(() => {}); // ปิดหน้าที่ค้างจากงานก่อน
    page = await c.newPage();
  }
  catch (e) {
    CTX = null;
    log('  ↻ เปิดเบราว์เซอร์ไม่ได้ จะลองใหม่รอบหน้า:', e.message.split('\n')[0]);
    await api('update', { id: o.orderId, status: 'CONFIRMED', fields: { note: '' } }).catch(() => {});
    return;
  }
  try {
    let filled;
    try { filled = await fillOrder(page, o); }
    catch (e) {
      if (!(await sessionExpired(page))) throw e;
      await relogin(page);
      filled = await fillOrder(page, o); // กรอกใหม่ทั้งหมดหลังเข้าระบบใหม่
    }
    await api('update', { id: o.orderId, status: 'AWAIT_APPROVAL', fields: filled });
    log(`  ⏳ รออนุมัติใน LINE (ยอด ${filled.premium} บาท)`);
    const st = await waitApproval(o.orderId, page);
    if (st !== 'APPROVED') {
      log(`  ✋ ไม่ชำระ (${st})`);
      if (st === 'TIMEOUT') await api('update', { id: o.orderId, status: 'ERROR', fields: { note: 'รออนุมัติเกินเวลา ยังไม่ได้ชำระ' } });
      return;
    }
    if (await sessionExpired(page)) { // หมดเวลาระหว่างรออนุมัติ → เข้าระบบใหม่แล้วกรอกใหม่ ยอดต้องเท่าเดิมถึงจะชำระ
      await relogin(page);
      const again = await fillOrder(page, o);
      if (num(again.premium) !== num(filled.premium)) {
        await api('update', { id: o.orderId, status: 'ERROR', fields: { note: `เว็บหมดเวลา กรอกใหม่แล้วยอดเปลี่ยน ${filled.premium} → ${again.premium} ยังไม่ได้ชำระ` } });
        log('  ✋ ยอดเปลี่ยนหลังกรอกใหม่ — ไม่ชำระ'); return;
      }
    }
    const res = await pay(page, o);
    await api('update', { id: o.orderId, status: 'PAID', fields: res });
    log(`  ✅ ชำระแล้ว ${res.policyNo || ''}`);
  } catch (e) {
    log('  ❌', e.message);
    await page.screenshot({ path: path.join(SHOTS, `${o.orderId}-error.png`), fullPage: true }).catch(() => {});
    fs.writeFileSync(path.join(SHOTS, `${o.orderId}-error.html`), await page.content().catch(() => ''));
    page.__keep = true; // เปิดหน้าค้างไว้ให้พี่ดูว่าติดตรงไหน (จะปิดเองตอนเริ่มงานถัดไป)
    // หาตัวเลือกบนเว็บไม่เจอ → ส่งรายการกลับไปให้ลูกค้าเลือกใน LINE แล้วค่อยทำต่อ
    const ASK = { 'รุ่นรถ': 'model', 'ยี่ห้อรถ': 'brand', 'รุ่นย่อย': 'subModel', 'ปีที่จดทะเบียน': 'year', 'สีรถ': 'color', 'จังหวัดทะเบียนรถ': 'plateProvince', 'คำนำหน้า': 'title' };
    // ช่องที่ไม่มีรายการให้เลือก → ให้ลูกค้าพิมพ์/เลือกใหม่ใน LINE
    const ASK_TYPE = { 'คุ้มครอง 1 ปี + วันเริ่มคุ้มครอง': 'startDate', 'วันเริ่มคุ้มครอง (หลังเลือกแพ็กเกจ)': 'startDate', 'เลขทะเบียน': 'plate', 'เลขตัวถัง': 'chassis', 'ซีซี': 'cc' };
    if (ASK_TYPE[e.step] && !(await sessionExpired(page))) {
      log(`  ❓ ส่งให้ลูกค้าแก้ ${e.step} ใน LINE`);
      await api('update', { id: o.orderId, status: 'NEED_INFO', fields: { needField: ASK_TYPE[e.step], needOptions: '[]', note: e.message.slice(0, 200) } }).catch(() => {});
      return;
    }
    const field = ASK[e.step];
    if (field && e.options && e.options.length) {
      log(`  ❓ ส่งให้ลูกค้าเลือก ${e.step} ใน LINE (${e.options.length} ตัวเลือก)`);
      await api('update', { id: o.orderId, status: 'NEED_INFO', fields: { needField: field, needOptions: JSON.stringify(e.options.slice(0, 60)), note: e.message.slice(0, 200) } }).catch(() => {});
      return;
    }
    await api('update', { id: o.orderId, status: 'ERROR', fields: { note: e.message.slice(0, 300) } }).catch(() => {});
  } finally {
    if (E.KEEP_PAGES !== '1' && !page.__keep) await page.close().catch(() => {});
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

  log('🆕 บอทรุ่น 12/12/2569 20:30 (แก้ช่องวันเกิด วว/ดด/ปี พ.ศ.)');
  log(`🤖 พรบ555 worker เริ่มทำงาน — เช็กคิวทุก ${POLL_MS / 1000} วินาที (Ctrl+C เพื่อหยุด)`);
  CTX = ctx; ctx.on('close', () => { CTX = null; });
  log('ถ้าเผลอปิดหน้าต่างเบราว์เซอร์ของบอท บอทจะเปิดใหม่เองตอนมีงานเข้า');
  let lastKeep = Date.now();
  for (;;) {
    try {
      const { order } = await api('next');
      if (order) { await processOrder(null, order); lastKeep = Date.now(); continue; }
    } catch (e) { log('เชื่อมต่อ Google Sheet ไม่ได้:', e.message); }
    // ไม่มีงาน: เปิดเว็บ 724 ทุก 10 นาที ให้ยังล็อกอินอยู่ (หมดเวลาก็เข้าระบบใหม่เอง)
    if (Date.now() - lastKeep > 600000) {
      lastKeep = Date.now();
      try {
        const c = await getContext(); const pg = c.pages()[0] || await c.newPage();
        await ensureLogin(pg);
      } catch (e) { log('  เช็กการล็อกอินไม่สำเร็จ:', e.message.split('\n')[0]); }
    }
    await sleep(POLL_MS);
  }
}

if (require.main === module) main();
module.exports = { byLabel, combo, pickOption, pickWhere, setDate, choosePackage, check, typeInto, vehicleSpec, fillOrder };
