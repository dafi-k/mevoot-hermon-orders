// תצוגה מקדימה מקומית: האתר + מסכי הניהול + קוד השרת החדש, מול הדמיה של Google בזיכרון.
// לא מתחבר לגיליון, למלאי או למייל האמיתיים. הכול נמחק כשעוצרים. הרצה: node preview.js
const http = require('http'), fs = require('fs'), path = require('path');
const { makeEnv } = require('./mock-gas');
const ROOT = path.resolve(__dirname, '..'), PORT = 8090;
const TYPES = { '.html': 'text/html; charset=utf-8', '.json': 'application/json', '.webp': 'image/webp', '.png': 'image/png', '.jpg': 'image/jpeg' };
const env = makeEnv();
env.props.ADMIN_PASSWORD = '1234';
env.ctx.setSetting_('פתוח להזמנות', 'כן');
env.ctx.setSetting_('נמעני מייל צוות', 'staff@example.com');
const html = f => fs.readFileSync(path.join(ROOT, f), 'utf8')
  .replace(/https:\/\/script\.google\.com\/macros\/s\/[^/]+\/exec/g, '/api')
  .replace(/mh-orders-v1|mh-catalog-cache-v1/g, 'preview-$&')
  .replace(/<body>/, '<body><div style="background:#B23A2E;color:#fff;text-align:center;padding:6px;font:700 14px Arial">תצוגה מקדימה - לא האתר האמיתי · <a style="color:#fff" href="/">אתר</a> · <a style="color:#fff" href="/admin.html">ניהול (סיסמה 1234)</a> · <a style="color:#fff" href="/mail">המייל האחרון</a></div>');
http.createServer((req, res) => {
  const p = decodeURIComponent(req.url.split('?')[0]);
  const send = (type, body) => { res.writeHead(200, { 'Content-Type': type, 'Cache-Control': 'no-store' }); res.end(body); };
  if (p === '/api') {
    if (req.method === 'GET') return send('application/json', env.ctx.doGet({ parameter: { action: 'catalog' } }).s);
    let b = ''; req.setEncoding('utf8'); req.on('data', d => { b += d; });
    return req.on('end', () => send('application/json', env.ctx.doPost({ postData: { contents: b } }).s));
  }
  if (p === '/mail') {
    const m = env.mails[env.mails.length - 1];
    if (!m) return send(TYPES['.html'], '<p dir="rtl">עוד לא נשלחה הזמנה בתצוגה המקדימה.</p>');
    return send(TYPES['.html'], m.htmlBody.replace(/cid:(img\d+)/g, (x, id) => 'data:image/jpeg;base64,' + m.inlineImages[id].bytes.toString('base64')));
  }
  if (p === '/' || p === '/index.html') return send(TYPES['.html'], html('index.html'));
  if (p === '/admin.html') return send(TYPES['.html'], html('admin.html'));
  const f = path.join(ROOT, p);
  if (!/^\/(pic|data)\//.test(p) || !f.startsWith(ROOT + path.sep) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { res.writeHead(404); return res.end(); }
  send(TYPES[path.extname(f)] || 'application/octet-stream', fs.readFileSync(f));
}).listen(PORT, '127.0.0.1', () => console.log('http://localhost:' + PORT));
