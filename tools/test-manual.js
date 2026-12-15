// בדיקות פריטים ידניים (שאינם בקטלוג) והערות לפריטים: שרת, אתר, Excel, PDF, מייל, מסכי ניהול,
// והשוואה של הזמנה רגילה מול הגרסה הקודמת (8c93ec2) - חייבת להישאר זהה.
// דורש: node serve.js ברקע. הרצה: node test-manual.js [תיקייה-לצילומים]
const { chromium } = require('playwright-core');
const ExcelJS = require('exceljs'), JSZip = require('jszip');
const path = require('path'), fs = require('fs'), { execSync } = require('child_process');
const { makeEnv } = require('./mock-gas');
const ROOT = path.join(__dirname, '..'), OUT = process.argv[2] || path.join(__dirname, 'shots');
fs.mkdirSync(OUT, { recursive: true });
const PREV = f => execSync('git show 8c93ec2:' + f, { cwd: ROOT, maxBuffer: 1e8 }).toString();
let fails = 0;
const ok = (c, m) => { console.log((c ? 'PASS ' : 'FAIL ') + m); if (!c) fails++; };
const M = 'פריטים ידניים', I = 'פריטי הזמנה', O = 'הזמנות', MV = 'תנועות מלאי';
const recs = sh => sh.data.slice(1).map(r => Object.fromEntries(sh.data[0].map((h, i) => [h, r[i]])));
const cust = phone => ({ zimmer: 'צימר הגפן', town: 'מסעדה', contact: 'רות', phone, email: 'ruth@example.com', address: 'הגפן 3, מסעדה', day: '16.12.26' });
const poster = env => b => JSON.parse(env.ctx.doPost({ postData: { contents: JSON.stringify(b) } }).s);
const mkEnv = (opts = {}) => {
  const env = makeEnv(opts);
  env.ctx.setSetting_('פתוח להזמנות', 'כן'); env.ctx.setSetting_('נמעני מייל צוות', 'a@contrast.test');
  env.props.ADMIN_PASSWORD = 'Sod-2026!';
  return env;
};
const stockOf = env => JSON.stringify(recs(env.sheets['מוצרים']).map(p => p['יתרה']));
const r2 = n => Math.round(n * 100) / 100;
const MAN = [
  { type: 'manual', sku: '00123', desc: 'שידה מעץ אלון', price: 450, qty: 2 },
  { type: 'manual', sku: '12-5', desc: 'מנורת עמידה', price: 149.9, qty: 3, note: 'צבע שחור' },
  { type: 'manual', sku: '=1+1', desc: 'שטיח <b>צמר</b>', price: '320', qty: 1 }
];
const MAN_SUM = 900 + 449.7 + 320;
async function openXlsx(blob) {
  const z = new JSZip(); blob.entries.forEach(b => z.file(b.name, b.bytes));
  const wb = new ExcelJS.Workbook(); await wb.xlsx.load(await z.generateAsync({ type: 'nodebuffer' }));
  return wb.worksheets[0];
}
const txt = v => v && v.richText ? v.richText.map(x => x.text).join('') : v;
const rowsOf = ws => { const a = []; ws.eachRow(r => a.push(r.values.slice(1).map(txt))); return a; };

function serverRegression() {
  console.log('--- הזמנה רגילה: זהה לגרסה הקודמת');
  const run = src => {
    const env = mkEnv(src ? { src } : {}), P = poster(env), out = [];
    out.push(P({ action: 'submitOrder', customer: cust('0521000001'), overOk: true, lines: [{ type: 'item', id: 'MS-MT1', qty: 1, lid: 1 }, { type: 'table', leg: 'LG-LP2', top: 'TOP-P8', qty: 2, lid: 2 }, { type: 'item', id: 'CH-P1', qty: 4, lid: 3 }] }));
    out.push(P({ action: 'submitOrder', customer: cust('0521000001'), lines: [{ type: 'item', id: 'CH-P1', qty: 1 }] }));
    out.push(P({ action: 'submitOrder', customer: cust('0521000002'), lines: [{ type: 'item', id: 'AR-A6', qty: 50 }] }));
    out.push(P({ action: 'submitOrder', customer: cust('0521000003'), lines: [{ type: 'item', id: 'OD27', qty: 3 }] }));
    const id = out[0].orderId;
    P({ action: 'sendOrderEmail', orderId: id, phone: '0521000001' });
    const tk = P({ action: 'adminLogin', name: 'דפי', password: 'Sod-2026!' }).token;
    const ad = P({ action: 'adminData', token: tk });
    out.push(P({ action: 'setOrderStatus', token: tk, orderId: id, status: 'בוטלה' }));
    const scrub = s => s.replace(/\d\d\/\d\d\/\d{4} \d\d:\d\d/g, 'T').replace(/"\d{4}-\d\d-\d\dT[^"]+"/g, '"T"').replace(/"ts":\d+/g, '"ts":0')
      .replace(/,?"note":""/g, '').replace(/\{,/g, '{').replace(/,"manual":\[\]/, '');
    const moves = scrub(JSON.stringify(ad.moves)), strip = JSON.stringify({ ...ad, moves: 0 });
    const sheets = {};
    [O, I, MV, 'מוצרים'].forEach(n => { sheets[n] = env.sheets[n].data.map(r => n === I ? r.slice(0, 13) : r); });
    const xl = env.mails[0].attachments[0].entries.filter(e => /sheet1\.xml$|drawing1\.xml$/.test(e.name)).map(e => e.bytes.toString());
    return { resp: scrub(JSON.stringify(out)), sheets: scrub(JSON.stringify(sheets)), mail: scrub(env.mails[0].htmlBody), xl: scrub(xl.join()),
      admin: scrub(strip), moves, f: [env.sheets['ריכוז כמויות'].formula, env.sheets['סיכום לפי צימר'].formula].join(), env };
  };
  const a = run(PREV('apps-script.js')), b = run();
  ok(JSON.parse(a.resp)[0].ok && a.resp === b.resp, 'תשובות השרת (הצלחה, כפול, חוסר, חריגה, ביטול) זהות');
  ok(a.sheets === b.sheets, 'הזמנות, פריטי הזמנה (עמודות A-M), תנועות ומלאי זהים');
  ok(a.mail === b.mail, 'המייל זהה');
  ok(a.xl === b.xl, 'ה-Excel שהשרת בונה זהה');
  ok(a.admin === b.admin && a.moves === b.moves, 'נתוני מסכי הניהול זהים');
  ok(a.f === b.f, 'הנוסחאות של הריכוזים לא השתנו');
  ok(b.env.sheets[M].data.length === 1, 'שום שורה לא נכתבה ל"פריטים ידניים"');
  const h = b.env.sheets[I].data[0];
  ok(h.slice(0, 13).join() === a.env.sheets[I].data[0].join() && h[13] === 'הערה' && h.length === 14, '"הערה" היא העמודה האחרונה ב"פריטי הזמנה"');
}

async function serverManual() {
  console.log('--- מעבר: הקוד החדש פרוס, אבל ההקמה עוד לא רצה');
  let env = mkEnv(), P = poster(env);
  const strip = e => { delete e.sheets[M]; e.sheets[I].data.forEach(r => r.splice(13)); };
  strip(env);
  let r = P({ action: 'submitOrder', customer: cust('0522000001'), lines: [{ type: 'item', id: 'CH-P1', qty: 1 }] });
  ok(r.ok && P({ action: 'sendOrderEmail', orderId: r.orderId, phone: '0522000001' }).emailed, 'הזמנה רגילה + מייל עובדים בלי הלשונית ובלי העמודה');
  const tk = P({ action: 'adminLogin', name: 'דפי', password: 'Sod-2026!' }).token;
  ok(P({ action: 'adminData', token: tk }).ok && P({ action: 'setOrderStatus', token: tk, orderId: r.orderId, status: 'בוטלה' }).ok, 'מסכי הניהול וביטול עובדים');
  r = P({ action: 'submitOrder', customer: cust('0522000002'), lines: [{ type: 'item', id: 'CH-P1', qty: 1, note: 'x' }] });
  ok(r.ok && recs(env.sheets[I]).pop()['הערה'] === 'x', 'הערה נשמרת גם אם העמודה חסרה (נוצרת בסוף)');
  env = mkEnv(); P = poster(env); strip(env);
  P({ action: 'submitOrder', customer: cust('0522000003'), lines: [{ type: 'item', id: 'CH-P1', qty: 1 }] });
  const state = () => JSON.stringify([env.sheets[O].data, env.sheets[I].data.map(x => x.slice(0, 13)), env.sheets['מוצרים'].data, env.sheets[MV].data, env.sheets['ריכוז כמויות'].formula]);
  const snap = state();
  env.ctx.setupManualItems(); env.ctx.setupManualItems();
  ok(env.sheets[M].data.length === 1 && env.sheets[I].data[0][13] === 'הערה' && env.sheets[I].data[0].length === 14, 'setupManualItems (פעמיים): לשונית ועמודה - בלי כפילויות');
  ok(state() === snap, 'setupManualItems לא נגעה בהזמנות, במלאי ובנוסחאות');

  env = mkEnv(); P = poster(env);
  const T = 'ליאור';
  const ord = (phone, lines, staff) => P({ action: 'submitOrder', customer: cust(phone), overOk: true, lines, manualStaff: staff });
  for (const t of [undefined, ' ', 'א']) {
    r = ord('0523000001', MAN, t);
    ok(!r.ok && /איש הצוות/.test(r.error) && env.sheets[O].data.length === 1, 'בלי שם איש צוות (' + t + '): נדחה, שום דבר לא נכתב');
  }

  console.log('--- ולידציה');
  for (const [bad, n] of [[{ sku: ' ' }, 'מק"ט ריק'], [{ desc: '' }, 'תיאור ריק'], [{ price: 0 }, 'מחיר 0'], [{ price: -5 }, 'מחיר שלילי'], [{ price: 'abc' }, 'מחיר לא מספר'], [{ price: true }, 'מחיר true'], [{ price: 0.001 }, 'מחיר אפסי'], [{ qty: 0 }, 'כמות 0'], [{ qty: 1.5 }, 'כמות לא שלמה'], [{ qty: -1 }, 'כמות שלילית']]) {
    r = ord('0523000001', [MAN[0], { ...MAN[1], ...bad }], T);
    ok(!r.ok && r.code === 'invalid' && env.sheets[O].data.length === 1 && env.sheets[M].data.length === 1, n + ': נדחה');
  }

  console.log('--- הזמנה עם 3 פריטים ידניים + הערות');
  const before = stockOf(env);
  const NOTE = 'מזרן במידה 140x190 במקום 160x190';
  r = ord('0523000001', [{ type: 'item', id: 'MS-MT1', qty: 1, note: '  ' + NOTE + '\n', price: 1 }, { type: 'table', leg: 'LG-LP2', top: 'TOP-P8', qty: 1, note: 'ליד החלון' }, ...MAN, { type: 'item', id: 'CH-P1', qty: 1 }], T);
  const price = id => recs(env.sheets['מוצרים']).find(p => p['מזהה'] === id)['מחיר'];
  const total = r2(price('MS-MT1') + price('LG-LP2') + price('TOP-P8') + price('CH-P1') + MAN_SUM);
  ok(r.ok && r.total === total, `נקלטה ${r.orderId}, סה"כ ${r.total} כולל הידניים; מחיר קטלוג רק מהגיליון`);
  const id = r.orderId, oRow = recs(env.sheets[O]).pop();
  ok(oRow['סה"כ'] === total && oRow['חריגה'] === Math.max(0, r2(total - 9500)), 'סה"כ וחריגה בלשונית הזמנות כוללים ידניים');
  const mr = recs(env.sheets[M]);
  ok(mr.length === 3 && mr.map(x => x['מק"ט']).join('|') === '00123|12-5|=1+1', 'לשונית פריטים ידניים: 3 שורות, מק"ט נשמר בדיוק (אפסים, מקף, =)');
  ok(mr[1]['מחיר ליחידה'] === 149.9 && mr[1]['כמות'] === 3 && mr[1]['סה"כ שורה'] === 449.7 && mr[1]['הערה'] === 'צבע שחור' && mr.every(x => x['מספר הזמנה'] === id && x['שם הצימר'] === 'צימר הגפן' && x['סטטוס הזמנה'] === 'חדשה' && x['איש צוות'] === T && x['תאריך ושעה']) && oRow['הערות צוות'] === 'פריטים ידניים הוזנו ע"י ליאור', 'מחיר, כמות, סה"כ, הערה, צימר, סטטוס, תאריך ואיש צוות');
  const ir = recs(env.sheets[I]);
  ok(ir.length === 4 && ir[0]['הערה'] === NOTE && ir[1]['הערה'] === 'ליד החלון' && ir[2]['הערה'] === 'ליד החלון' && ir[3]['הערה'] === '', 'פריטי הזמנה: רק קטלוג, עם הערות (שולחן: אותה הערה לרגל ולפלטה)');
  ok(env.sheets[MV].data.length === 1 + 3 && recs(env.sheets[MV]).every(m => m['מזהה']), 'תנועות מלאי: רק רגל, פלטה וכיסא');

  P({ action: 'sendOrderEmail', orderId: id, phone: '0523000001' });
  const mail = env.mails[0];
  ok((mail.htmlBody.match(/פריט ידני ·/g) || []).length === 3 && mail.htmlBody.includes('00123') && mail.htmlBody.includes('₪149.90') && mail.htmlBody.includes('₪449.70'), 'מייל: 3 פריטים מסומנים, מק"ט ומחירים');
  ok([NOTE, 'ליד החלון', 'צבע שחור'].every(n => mail.htmlBody.split('הערה:</b> ' + n).length === 2), 'מייל: כל הערה מופיעה פעם אחת');
  ok(mail.htmlBody.includes('שטיח &lt;b&gt;צמר') && !mail.htmlBody.includes('<b>צמר'), 'מייל: טקסט חופשי לא הופך לקוד');
  const rows = rowsOf(await openXlsx(mail.attachments[0]));
  ok(rows.filter(x => x[1] === 'פריט ידני').length === 3 && rows.some(x => x[2] === '00123' && x[3] === 'שידה מעץ אלון' && x[6] === 2 && x[7] === 450 && x[8] === 900), 'Excel מהשרת: 3 פריטים ידניים מסומנים');
  ok(rows.some(x => String(x[3]).endsWith('\nהערה: ' + NOTE)) && rows.some(x => /^שולחן/.test(x[3]) && /הערה: ליד החלון$/.test(x[3])) && rows.some(x => x[7] === 'סה"כ הזמנה:' && x[8] === total), 'Excel מהשרת: הערות מתחת לשם הפריט, סה"כ נכון');

  console.log('--- הזמנה עם פריטים ידניים בלבד, וביטול');
  r = ord('0523000002', Array.from({ length: 240 }, (_, i) => ({ type: 'manual', sku: 'S' + i, desc: 'פריט ' + i, price: 10, qty: 1 })), T);
  ok(r.ok && r.total === 2400 && env.sheets[M].data.length === 1 + 3 + 240, '240 פריטים ידניים בהזמנה אחת, בלי פריט קטלוג');
  const tk2 = P({ action: 'adminLogin', name: 'דפי', password: 'Sod-2026!' }).token;
  let ad = P({ action: 'adminData', token: tk2 });
  ok(ad.manual.length === 243 && ad.orders.find(o => o.id === r.orderId).lines.length === 240, 'ניהול: כל הפריטים הידניים מוחזרים, גם בהזמנה בלי קטלוג');
  r = P({ action: 'setOrderStatus', token: tk2, orderId: id, status: 'בוטלה' });
  ok(r.ok && stockOf(env) === before, 'ביטול: המלאי חזר בדיוק לקודם');
  ok(recs(env.sheets[M]).every(x => x['סטטוס הזמנה'] === (x['מספר הזמנה'] === id ? 'בוטלה' : 'חדשה')), 'ביטול: סטטוס מתעדכן בפריטים הידניים של ההזמנה הזו בלבד');
  ad = P({ action: 'adminData', token: tk2 });
  ok(ad.products.every(p => !p.mismatch), 'אין מוצר "לא עקבי"');
}

async function openSite(browser, env, { width = 390, html, cart = [], phone = '0524000001' } = {}) {
  const ctx = await browser.newContext({ viewport: { width, height: 844 }, acceptDownloads: true, locale: 'he-IL' });
  const page = await ctx.newPage(), errors = [], posts = [];
  page.on('pageerror', e => errors.push(e.message));
  if (html) await page.route('http://localhost:8080/', r => r.fulfill({ status: 200, contentType: 'text/html; charset=utf-8', body: html }));
  await page.route(/script\.google\.com/, async route => {
    const q = route.request();
    if (q.method() === 'GET') return route.fulfill({ status: 200, contentType: 'application/json', body: env.ctx.doGet({ parameter: { action: 'catalog' } }).s });
    posts.push(JSON.parse(q.postData()));
    return route.fulfill({ status: 200, contentType: 'application/json', body: env.ctx.doPost({ postData: { contents: q.postData() } }).s });
  });
  await page.goto('http://localhost:8080/');
  await page.evaluate(([c, cart]) => localStorage.setItem('mh-orders-v1', JSON.stringify({ customer: c, cart, screen: 3, tab: null })), [cust(phone), cart]);
  await page.goto('http://localhost:8080/');
  await page.waitForFunction(() => S.live === true);
  return { ctx, page, errors, posts };
}
const CART = [{ lid: 1, type: 'item', id: 'MS-MT1', qty: 1 }, { lid: 2, type: 'table', leg: 'LG-LP2', top: 'TOP-P8', qty: 1 }];
const waitMail = page => page.waitForFunction(() => S.lastOrder && ['sent', 'failed'].includes(S.lastOrder.mail), null, { timeout: 40000 });

async function site(browser) {
  console.log('--- האתר הישן מול השרת החדש (זמן המעבר)');
  let env = mkEnv();
  let { ctx, page, errors, posts } = await openSite(browser, env, { html: PREV('index.html'), cart: CART });
  ok(await page.locator('[data-manual]').count() === 0, 'זה באמת האתר הישן');
  await page.click('#toSummary'); await page.click('#sendBtn'); await waitMail(page);
  ok(env.sheets[O].data.length === 2 && env.mails.length === 1 && !errors.length, 'הזמנה מהאתר הישן נקלטה והמייל נשלח');
  await ctx.close();

  console.log('--- האתר החדש: הזמנה רגילה');
  env = mkEnv();
  ({ ctx, page, errors, posts } = await openSite(browser, env, { cart: CART }));
  await page.click('#toSummary'); await page.click('#sendBtn'); await waitMail(page);
  ok(JSON.stringify(posts[0].lines) === JSON.stringify([{ type: 'item', id: 'MS-MT1', qty: 1, lid: 1 }, { type: 'table', leg: 'LG-LP2', top: 'TOP-P8', qty: 1, lid: 2 }]) && !('manualStaff' in posts[0]), 'בלי ידני ובלי הערות: לשרת נשלחים רק מזהים וכמויות');
  await ctx.close();

  for (const width of [390, 768]) {
    const W = `[${width}]`;
    console.log(`--- האתר החדש: פריטים ידניים והערות ${W}`);
    env = mkEnv();
    ({ ctx, page, errors, posts } = await openSite(browser, env, { width, cart: CART }));
    const fill = async (sku, desc, pr, q) => { await page.fill('#mf-sku', sku); await page.fill('#mf-desc', desc); await page.fill('#mf-price', pr); await page.fill('#mf-qty', q); };
    const base = await page.evaluate(() => cartTotal());
    await page.click('#s3 [data-manual="new"]');
    await page.click('#manualForm [type=submit]');
    ok(await page.locator('#manualForm .invalid').count() === 4 && posts.length === 0, `${W} טופס ריק: מק"ט, תיאור, מחיר ואיש צוות מסומנים`);
    await fill('00123', 'שידה מעץ אלון', '1,200', '1'); await page.fill('#mf-staff', 'ליאור');
    await page.waitForTimeout(350);
    await page.screenshot({ path: path.join(OUT, `manual-${width}-1-form.png`) });
    await page.click('[data-mfmore]');
    await page.waitForFunction(() => S.cart.length === 3);
    ok(await page.inputValue('#mf-staff') === 'ליאור' && await page.inputValue('#mf-sku') === '', `${W} הטופס נפתח ריק לפריט הבא, ושם איש הצוות כבר מלא`);
    await fill('M-2', 'מנורת עמידה', '149.90', '3'); await page.click('[data-mfmore]');
    await fill('M-3', 'שטיח צמר', '320', '2'); await page.click('#manualForm [type=submit]');
    ok(await page.evaluate(() => S.cart.filter(l => l.type === 'manual').length) === 3, `${W} 3 פריטים ידניים`);
    ok((await page.evaluate(() => cartTotal())) === r2(base + 1200 + 449.7 + 640), `${W} נספרים בתקציב`);
    await page.waitForTimeout(500);
    ok((await page.textContent('#bb-total')) === await page.evaluate(() => money(cartTotal())), `${W} פס התקציב מעודכן: ${await page.textContent('#bb-total')}`);
    await page.screenshot({ path: path.join(OUT, `manual-${width}-2-catalog.png`) });
    await page.reload(); await page.waitForFunction(() => S.live === true);
    ok(await page.evaluate(() => S.cart.filter(l => l.type === 'manual').length === 3 && S.manualStaff === 'ליאור'), `${W} אחרי רענון: הפריטים ושם איש הצוות נשמרו`);

    await page.click('#toSummary');
    const line = t => page.locator('.line', { hasText: t });
    ok(await page.locator('.man-badge').count() === 3 && await page.locator('.note-inp').count() === 5, `${W} סיכום: 3 מסומנים "פריט ידני", שדה הערה בכל שורה`);
    await line('שטיח').locator('[data-linc]').click();
    await line('שטיח').locator('[data-manual]').click();
    await page.fill('#mf-price', '300'); await page.click('#manualForm [type=submit]');
    ok(await page.evaluate(() => { const l = S.cart.find(x => x.sku === 'M-3'); return l.qty === 3 && l.price === 300; }), `${W} שינוי כמות ותיקון מחיר`);
    await page.click('#s4 > [data-manual="new"]'); await fill('DEL', 'למחיקה', '5', '1'); await page.click('#manualForm [type=submit]');
    await line('למחיקה').locator('[data-mdel]').click();
    ok(await page.evaluate(() => !S.cart.some(l => l.sku === 'DEL') && S.cart.length === 5), `${W} הוספה מהסיכום ומחיקה`);

    await line('מזרן מלונאי').locator('.note-inp').click(); await page.keyboard.type('מזרן במידה 140x190 ');
    await page.evaluate(() => loadLive(true)); // רענון מלאי באמצע הקלדה
    ok(await page.evaluate(() => document.activeElement.classList.contains('note-inp')), `${W} רענון מלאי ברקע לא קוטע הקלדת הערה`);
    await page.keyboard.type('במקום 160x190');
    await line('שולחן: רגל').locator('.note-inp').fill('ליד החלון');
    await line('מנורת').locator('.note-inp').fill('למחוק');
    await line('מנורת').locator('.note-inp').fill('');
    await line('שידה').locator('.note-inp').fill('עם 3 מגירות');
    await page.waitForTimeout(500);
    // עריכת שולחן לא מוחקת את ההערה
    await line('שולחן: רגל').locator('[data-editt]').click(); await page.click('[data-tq="1"]'); await page.click('[data-tsave]');
    ok(await page.evaluate(() => S.cart.find(l => l.type === 'table').note) === 'ליד החלון', `${W} עריכת שולחן שומרת את ההערה`);
    const lay = await page.evaluate(() => ({ over: document.documentElement.scrollWidth > document.documentElement.clientWidth + 1,
      tiny: [...document.querySelectorAll('#s4 button')].filter(b => b.offsetParent && !b.classList.contains('linkbtn') && b.getBoundingClientRect().height < 36).length }));
    ok(!lay.over && !lay.tiny, `${W} אין גלילה אופקית ואין כפתורים קטנים`);
    await page.waitForTimeout(3000);
    await page.screenshot({ path: path.join(OUT, `manual-${width}-3-summary.png`), fullPage: true });

    if (await page.locator('#overCheck').isVisible()) await page.check('#overOk');
    await page.evaluate(() => loadLibs().then(() => { const h = window.html2canvas; window.html2canvas = (el, o) => { window.__pdf = el.innerText; return h(el, o); }; }));
    const want = await page.evaluate(() => cartTotal()), dl = [];
    page.on('download', d => dl.push(d));
    await page.click('#sendBtn'); await waitMail(page);
    await page.waitForFunction(() => S.lastOrder.pdf, null, { timeout: 40000 }); await page.waitForTimeout(500);
    const o = recs(env.sheets[O])[0], man = recs(env.sheets[M]), it = recs(env.sheets[I]);
    ok(o['סה"כ'] === want && man.length === 3 && man[0]['מק"ט'] === '00123' && man[0]['הערה'] === 'עם 3 מגירות' && man[1]['הערה'] === '' && man.every(x => x['איש צוות'] === 'ליאור'), `${W} נקלטה ${o['מספר הזמנה']}: סה"כ ${want}, 3 פריטים ידניים בגיליון`);
    ok(it.find(x => x['מזהה'] === 'MS-MT1')['הערה'] === 'מזרן במידה 140x190 במקום 160x190', `${W} הערת המזרן נשמרה`);
    const NOTES = ['מזרן במידה 140x190 במקום 160x190', 'ליד החלון', 'עם 3 מגירות'];
    const pdf = await page.evaluate(() => window.__pdf);
    ok(NOTES.every(n => pdf.includes('הערה: ' + n)) && (pdf.match(/פריט ידני ·/g) || []).length === 3 && pdf.includes('149.90'), `${W} PDF: הערות, סימון פריט ידני ומחירים`);
    const fx = path.join(OUT, `manual-${width}.xlsx`); await dl.find(d => /xlsx$/.test(d.suggestedFilename())).saveAs(fx);
    await dl.find(d => /pdf$/.test(d.suggestedFilename())).saveAs(path.join(OUT, `manual-${width}.pdf`));
    const wb = new ExcelJS.Workbook(); await wb.xlsx.readFile(fx);
    const rows = rowsOf(wb.worksheets[0]);
    ok(NOTES.every(n => rows.some(x => String(x[3]).endsWith('\nהערה: ' + n))) && rows.filter(x => x[1] === 'פריט ידני').length === 3 && wb.worksheets[0].getImages().length === 2, `${W} Excel מהאתר: הערות, 3 ידניים בלי תמונה`);
    ok(NOTES.every(n => env.mails[0].htmlBody.includes(n)), `${W} מייל: כל ההערות`);
    ok(await page.evaluate(() => !S.manualStaff && !S.cart.length && !localStorage.getItem('mh-orders-v1')), `${W} אחרי שליחה: גם שם איש הצוות נמחק מהמכשיר`);
    ok(!errors.length, `${W} אין שגיאות JavaScript ${errors.join(' | ')}`);
    await ctx.close();
  }
  return env;
}

async function admin(browser, env) {
  for (const width of [1280, 390]) {
    const W = `[${width}]`;
    console.log(`--- מסכי ניהול ${W}`);
    const ctx = await browser.newContext({ viewport: { width, height: 900 }, locale: 'he-IL' }), page = await ctx.newPage(), errors = [];
    page.on('pageerror', e => errors.push(e.message));
    await page.route(/script\.google\.com/, r => r.fulfill({ status: 200, contentType: 'application/json', body: env.ctx.doPost({ postData: { contents: r.request().postData() } }).s }));
    await page.goto('http://localhost:8080/admin.html');
    await page.fill('#lName', 'דפי'); await page.fill('#lPass', 'Sod-2026!'); await page.click('#lBtn');
    await page.waitForSelector('.kpi');
    await page.click('[data-tab="manual"]');
    ok(await page.locator('#view tbody tr').count() === 3, `${W} מסך פריטים ידניים: 3 שורות`);
    await page.screenshot({ path: path.join(OUT, `manual-admin-${width}-list.png`) });
    await page.click('[data-f="nq"]'); await page.keyboard.type('מנורת');
    const t = await page.textContent('#view tbody');
    ok(await page.locator('#view tbody tr').count() === 1 && t.includes('M-2') && t.includes('ליאור') && t.includes('צימר הגפן') && t.includes('MH-'), `${W} חיפוש`);
    await page.click('[data-tab="orders"]'); await page.click('.order summary');
    const d = await page.textContent('.order details');
    ok(await page.locator('.order .p-man').count() === 3 && ['140x190', 'ליד החלון', 'עם 3 מגירות'].every(n => d.includes(n)), `${W} פירוט הזמנה: ידניים מסומנים וכל ההערות`);
    await page.screenshot({ path: path.join(OUT, `manual-admin-${width}-order.png`), fullPage: true });
    await page.click('[data-tab="zimmers"]');
    const total = recs(env.sheets[O])[0]['סה"כ'];
    ok((await page.textContent('#view')).includes(total.toLocaleString('he-IL', { minimumFractionDigits: 2 })), `${W} סיכום לפי צימר כולל ידניים (${total})`);
    ok(!await page.evaluate(() => document.documentElement.scrollWidth > document.documentElement.clientWidth + 1) && !errors.length, `${W} אין גלילה אופקית ואין שגיאות ${errors.join(' | ')}`);
    await ctx.close();
  }
}

(async () => {
  serverRegression();
  await serverManual();
  const browser = await chromium.launch({ executablePath: 'C:/Program Files/Google/Chrome/Application/chrome.exe' });
  await admin(browser, await site(browser));
  await browser.close();
  console.log(fails ? `\n${fails} בדיקות נכשלו` : '\nכל בדיקות הפריטים הידניים וההערות עברו');
  process.exit(fails ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
