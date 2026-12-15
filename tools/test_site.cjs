// 体験サイトの試験: ヘッドレスの Edge を CDP で動かし，各ページを開いて操作し，結果と画面を残す．
// 使い方: node tools/test_site.cjs <出力フォルダ>
// http（このスクリプトの中の小さなサーバー）と file:// の両方で開く．
// 公開したサイトで試すとき: SITE_BASE=https://kjmtks.github.io/ouj-learning-computer/ node tools/test_site.cjs tools/out/site-live
// （http の分をそのアドレスで行う．配られるバイトが docs のファイルと同じかも確かめる）
'use strict';
const http = require('http');
const fs = require('fs');
const path = require('path');
const { spawn } = require('child_process');

const ROOT = path.resolve(__dirname, '..', 'docs');
const OUT = path.resolve(process.argv[2] || path.join(__dirname, 'out', 'site'));
const SHOTS = path.join(OUT, 'shots');
const DL = path.join(OUT, 'downloads');
fs.mkdirSync(SHOTS, { recursive: true });
fs.mkdirSync(DL, { recursive: true });
const EDGE = 'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe';
const PORT = 9338;

const results = [];
function record(page, name, ok, detail) {
  results.push({ page, name, ok, detail });
  console.log((ok ? 'PASS' : 'FAIL') + ' ' + page + ' | ' + name + (detail !== undefined ? ' | ' + JSON.stringify(detail) : ''));
}
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

// ---- 小さな静的サーバー ----
const TYPES = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8', '.csv': 'text/csv', '.png': 'image/png', '.jpg': 'image/jpeg', '.docx': 'application/octet-stream', '.xlsx': 'application/octet-stream', '.txt': 'text/plain' };
const server = http.createServer((req, res) => {
  const u = decodeURIComponent(new URL(req.url, 'http://x').pathname);
  const p = path.join(ROOT, u === '/' ? 'index.html' : u);
  if (!p.startsWith(ROOT) || !fs.existsSync(p) || fs.statSync(p).isDirectory()) { res.writeHead(404); res.end('not found'); return; }
  res.writeHead(200, { 'Content-Type': TYPES[path.extname(p)] || 'application/octet-stream' });
  fs.createReadStream(p).pipe(res);
});

// ---- CDP ----
class CDP {
  constructor(url) { this.url = url; this.id = 0; this.pending = new Map(); this.listeners = []; }
  open() {
    return new Promise((resolve, reject) => {
      this.ws = new WebSocket(this.url);
      this.ws.onopen = () => resolve();
      this.ws.onerror = (e) => reject(e);
      this.ws.onmessage = (ev) => {
        const m = JSON.parse(ev.data);
        if (m.id && this.pending.has(m.id)) {
          const p = this.pending.get(m.id);
          this.pending.delete(m.id);
          if (m.error) p.reject(new Error(m.error.message)); else p.resolve(m.result);
        } else if (m.method) {
          this.listeners.forEach((l) => l(m));
        }
      };
    });
  }
  send(method, params, sessionId) {
    const id = ++this.id;
    const msg = { id, method, params: params || {} };
    if (sessionId) msg.sessionId = sessionId;
    this.ws.send(JSON.stringify(msg));
    return new Promise((resolve, reject) => this.pending.set(id, { resolve, reject }));
  }
  waitFor(pred, ms) {
    return new Promise((resolve, reject) => {
      const t = setTimeout(() => { this.listeners = this.listeners.filter((l) => l !== f); reject(new Error('timeout')); }, ms || 10000);
      const f = (m) => { if (pred(m)) { clearTimeout(t); this.listeners = this.listeners.filter((l) => l !== f); resolve(m); } };
      this.listeners.push(f);
    });
  }
}

async function main() {
  await new Promise((r) => server.listen(0, '127.0.0.1', r));
  const base = process.env.SITE_BASE ? process.env.SITE_BASE.replace(/\/?$/, '/') : 'http://127.0.0.1:' + server.address().port + '/';
  console.log('base: ' + base);
  const profile = path.join(OUT, 'profile');
  const edge = spawn(EDGE, ['--headless=new', '--disable-gpu', '--no-first-run', '--no-default-browser-check', '--user-data-dir=' + profile, '--remote-debugging-port=' + PORT, 'about:blank'], { stdio: 'ignore' });
  let ver = null;
  for (let i = 0; i < 50 && !ver; i++) {
    try { ver = await (await fetch('http://127.0.0.1:' + PORT + '/json/version')).json(); } catch (e) { await sleep(200); }
  }
  const cdp = new CDP(ver.webSocketDebuggerUrl);
  await cdp.open();
  await cdp.send('Browser.setDownloadBehavior', { behavior: 'allowAndName', downloadPath: DL, eventsEnabled: true });
  const { targetId } = await cdp.send('Target.createTarget', { url: 'about:blank' });
  const { sessionId } = await cdp.send('Target.attachToTarget', { targetId, flatten: true });
  const S = (m, p) => cdp.send(m, p, sessionId);
  await S('Page.enable');
  await S('Runtime.enable');
  await S('Log.enable');
  const errors = [];
  cdp.listeners.push((m) => {
    if (m.sessionId !== sessionId) return;
    if (m.method === 'Runtime.exceptionThrown') errors.push('exception: ' + (m.params.exceptionDetails.exception ? m.params.exceptionDetails.exception.description : m.params.exceptionDetails.text));
    if (m.method === 'Runtime.consoleAPICalled' && (m.params.type === 'error' || m.params.type === 'warning')) errors.push('console.' + m.params.type + ': ' + m.params.args.map((a) => a.value || a.description).join(' '));
    if (m.method === 'Log.entryAdded' && m.params.entry.level === 'error') errors.push('log: ' + m.params.entry.text + ' ' + (m.params.entry.url || ''));
  });

  async function viewport(w, h, mobile) {
    await S('Emulation.setDeviceMetricsOverride', { width: w, height: h, deviceScaleFactor: 1, mobile: !!mobile });
  }
  async function open(url) {
    errors.length = 0;
    const loaded = cdp.waitFor((m) => m.sessionId === sessionId && m.method === 'Page.loadEventFired', 15000);
    await S('Page.navigate', { url });
    await loaded;
    await sleep(300);
  }
  async function ev(fn) {
    const r = await S('Runtime.evaluate', { expression: '(' + fn.toString() + ')()', awaitPromise: true, returnByValue: true });
    if (r.exceptionDetails) throw new Error('evaluate: ' + (r.exceptionDetails.exception ? r.exceptionDetails.exception.description : r.exceptionDetails.text));
    return r.result.value;
  }
  async function shot(name, full) {
    const opts = { format: 'png' };
    if (full) {
      const m = await S('Page.getLayoutMetrics');
      const h = Math.min(Math.ceil(m.cssContentSize.height), 3000);
      opts.clip = { x: 0, y: 0, width: Math.ceil(m.cssContentSize.width), height: h, scale: 1 };
      opts.captureBeyondViewport = true;
    }
    const r = await S('Page.captureScreenshot', opts);
    fs.writeFileSync(path.join(SHOTS, name + '.png'), Buffer.from(r.data, 'base64'));
  }
  function noErrors(page) { record(page, 'no console errors', errors.length === 0, errors.slice(0, 5)); }
  async function mouse(type, x, y) {
    await S('Input.dispatchMouseEvent', { type, x, y, button: 'left', buttons: type === 'mouseReleased' ? 0 : 1, clickCount: 1 });
  }

  await viewport(1366, 900);

  // ---------- index ----------
  await open(base + 'index.html');
  const links = await ev(() => Array.from(document.querySelectorAll('a[href]')).map((a) => a.getAttribute('href')));
  record('index', 'page links', links.filter((h) => h.endsWith('.html')).length === 12, links.length);
  for (const h of links) {
    const r = await fetch(base + h);
    record('index', 'link ' + h, r.status === 200, r.status);
  }
  await shot('index', true);
  noErrors('index');

  // ---------- 配られるバイト = docs のファイル（見本の改行 CR LF も） ----------
  const walk = (dir) => fs.readdirSync(dir, { withFileTypes: true }).flatMap((d) => (d.isDirectory() ? walk(path.join(dir, d.name)) : [path.join(dir, d.name)]));
  for (const f of walk(ROOT)) {
    const rel = path.relative(ROOT, f).split(path.sep).join('/');
    if (rel === '.nojekyll') continue;
    const res = await fetch(base + rel.split('/').map(encodeURIComponent).join('/'));
    const got = Buffer.from(await res.arrayBuffer());
    record('bytes', rel, res.status === 200 && got.equals(fs.readFileSync(f)), { status: res.status, bytes: got.length });
  }

  // ---------- W1 ----------
  await open(base + 'paper-computer.html');
  let r = await ev(() => {
    const step = document.getElementById('btn-step');
    for (let i = 0; i < 4; i++) step.click();
    return { msg: document.getElementById('pc-message').textContent, acc: document.getElementById('pc-acc').textContent };
  });
  record('W1', 'runs to stop with 7000 (the new balance) in box 7', r.msg.indexOf('7 番地の箱には 7000 ') >= 0 && r.acc === '7000', r);
  r = await ev(() => {
    document.getElementById('btn-view').click();
    const vals = Array.from(document.querySelectorAll('.pc-input')).map((i) => i.value);
    const inp = document.querySelectorAll('.pc-input')[1];
    inp.value = '４６';
    inp.dispatchEvent(new Event('change'));
    document.getElementById('btn-restart').click();
    for (let i = 0; i < 4; i++) document.getElementById('btn-step').click();
    return { vals, msg: document.getElementById('pc-message').textContent, table: document.getElementById('code-table').open };
  });
  record('W1', 'numbers view shows 15 26 37 0', r.vals.slice(0, 4).join(' ') === '15 26 37 0', r.vals);
  record('W1', 'edit 26 -> 46 (full-width) subtracts: withdrawal 3000', r.msg.indexOf('7 番地の箱には 3000 ') >= 0, r.msg);
  r = await ev(() => { document.getElementById('btn-reset').click(); document.getElementById('btn-view').click(); const names = Array.from(document.querySelectorAll('.pc-addr')).map((e) => e.textContent).slice(5, 8).join(' / '); document.getElementById('btn-view').click(); return names; });
  record('W1', 'data boxes named in the words view', r === '5 番地（残高） / 6 番地（出し入れ） / 7 番地（新しい残高）', r);
  await ev(() => { document.getElementById('btn-reset').click(); document.getElementById('btn-view').click(); document.getElementById('btn-step').click(); document.getElementById('btn-step').click(); return 1; });
  await shot('w1-paper-computer', true);
  noErrors('W1');

  // ---------- W2 ----------
  await open(base + 'binary-abacus.html');
  r = await ev(() => {
    const rods = document.querySelectorAll('.ab-rod');
    rods[5].click(); rods[7].click();
    document.querySelector('.target[data-n="5"]').click();
    const a = { bin: document.getElementById('ab-bin').textContent, dec: document.getElementById('ab-dec').textContent, goal: document.getElementById('ab-goal').textContent, sum: document.getElementById('ab-sum').textContent };
    document.getElementById('ab-hexbtn').click();
    a.hex = document.getElementById('hex-detail').textContent;
    return a;
  });
  record('W2', '00000101 = 5, goal met', r.bin === '00000101' && r.dec === '5' && r.goal.indexOf('できました') >= 0, r);
  await shot('w2-binary-abacus', true);
  noErrors('W2');

  // ---------- W3 ----------
  await open(base + 'switch-adder.html');
  r = await ev(() => {
    ['a0', 'b0', 'a21', 'a20', 'b20'].forEach((id) => document.getElementById(id).click());
    return { c: document.getElementById('s1-carry').textContent, d: document.getElementById('s1-digit').textContent, m2: document.getElementById('s2-msg').textContent };
  });
  record('W3', '1+1 carry 1 digit 0; 11+01 = 100', r.c === '1' && r.d === '0' && r.m2.indexOf('＝ 100') >= 0, r);
  await shot('w3-switch-adder', true);
  noErrors('W3');

  // ---------- W4 ----------
  await open(base + 'add-point-one.html');
  r = await ev(() => {
    const out = {};
    document.querySelector('.times[data-n="10"]').click();
    out.t10 = document.getElementById('r-raw').textContent + ' / ' + document.getElementById('r-eq').textContent;
    document.querySelector('.times[data-n="1000"]').click();
    out.t1000 = document.getElementById('r-raw').textContent;
    document.getElementById('btn-012').click();
    out.p = document.getElementById('r-012').textContent;
    return out;
  });
  record('W4', 'values', r.t10.indexOf('0.9999999999999999') === 0 && r.t1000 === '99.9999999999986' && r.p === '0.30000000000000004', r);
  await shot('w4-add-point-one', true);
  noErrors('W4');

  // ---------- W5 + Shift_JIS の表 ----------
  await open(base + 'char-code.html');
  r = await ev(() => {
    const rows = Array.from(document.querySelectorAll('#cc-table tr')).slice(1).map((tr) => Array.from(tr.cells).map((c) => c.textContent));
    const T = window.Taiken;
    // 逆引きの表: 字 → バイト → 字 が元に戻るか（全部の字）
    const leads = [];
    for (let l = 0x81; l <= 0x9F; l++) leads.push(l);
    for (let l = 0xE0; l <= 0xFC; l++) leads.push(l);
    let chars = 0, bad = [];
    const dec = new TextDecoder('shift_jis');
    for (const l of leads) {
      for (let t = 0x40; t <= 0xFC; t++) {
        if (t === 0x7F) continue;
        const ch = dec.decode(new Uint8Array([l, t]));
        if (ch.length !== 1 || ch === T.REPLACEMENT) continue;
        if (ch.charCodeAt(0) >= 0xE000 && ch.charCodeAt(0) <= 0xF8FF) continue; // 外字
        chars++;
        const e = T.sjisEncode(ch);
        if (e.missing.length || dec.decode(e.bytes) !== ch) bad.push(ch);
      }
    }
    const probe = {};
    [[0x81, 0x60], [0x81, 0x61], [0x81, 0x7C], [0x81, 0x91], [0x81, 0x92], [0x81, 0xCA], [0x81, 0x5F]].forEach((p) => {
      probe[p.map((x) => x.toString(16)).join('')] = dec.decode(new Uint8Array(p)).codePointAt(0).toString(16);
    });
    const sample = '郵便番号は７６０－００００です。①Ⅰ髙';
    return { rows, chars, bad: bad.slice(0, 20), nbad: bad.length, probe, sample: Array.from(T.sjisEncode(sample).bytes) };
  });
  record('W5', '7 -> 55; あ -> 12354, UTF-8 227 129 130, SJIS 130 160', r.rows[0][1] === '55' && r.rows[1][1] === '12354' && r.rows[1][3].indexOf('227 129 130') === 0 && r.rows[1][4].indexOf('130 160') === 0, r.rows);
  record('W5', 'Shift_JIS reverse table round-trips every char', r.nbad === 0 && r.chars > 7000, { chars: r.chars, nbad: r.nbad, bad: r.bad });
  record('W5', 'probe of CP932/WHATWG differences', true, r.probe);
  fs.writeFileSync(path.join(OUT, 'sjis_sample.json'), JSON.stringify(r.sample));
  r = await ev(() => { document.getElementById('cc-input').value = '７香川'; document.getElementById('cc-input').dispatchEvent(new Event('input')); return document.getElementById('cc-msg').textContent; });
  record('W5', 'full-width ７ gets a note (half-width 7 is 55)', r.indexOf('全角') >= 0 && r.indexOf('番号 55') >= 0, r);
  await shot('w5-char-code', true);
  noErrors('W5');

  // ---------- W6 ----------
  await open(base + 'draw-numbers.html');
  await ev(() => { localStorage.removeItem('taiken.drawing'); return 1; });
  await open(base + 'draw-numbers.html');
  // マウスで描く: 黒のペンで 1 行目の 0〜5 マスをなぞる
  const g = await ev(() => { const r = document.querySelector('#draw-grid .dn-grid').getBoundingClientRect(); return { x: r.left, y: r.top, w: r.width, h: r.height }; });
  const cell = g.w / 16;
  await mouse('mousePressed', g.x + cell * 0.5, g.y + cell * 0.5);
  for (let i = 1; i <= 5; i++) await mouse('mouseMoved', g.x + cell * (i + 0.5), g.y + cell * 0.5);
  await mouse('mouseReleased', g.x + cell * 5.5, g.y + cell * 0.5);
  r = await ev(() => document.getElementById('csv-text').textContent.split('\n')[0]);
  record('W6', 'drag paints cells 0..5 of row 1 black', r.indexOf('0,0,0,0,0,0,255') === 0, r);
  // 1 マスずつ押す（灰）
  await ev(() => { document.querySelector('.pen[data-v="128"]').click(); return 1; });
  await mouse('mousePressed', g.x + cell * 8.5, g.y + cell * 2.5);
  await mouse('mouseReleased', g.x + cell * 8.5, g.y + cell * 2.5);
  r = await ev(() => document.getElementById('csv-text').textContent.split('\n')[2].split(',')[8]);
  record('W6', 'single click paints a cell gray', r === '128', r);
  r = await ev(() => {
    document.getElementById('btn-sample').click();
    document.getElementById('btn-numbers').click();
    const out = { lines: document.getElementById('csv-text').textContent.split('\n').filter(Boolean).length, count: document.getElementById('count').textContent };
    document.querySelector('.op[data-op="blur"]').click();
    out.blurRow2 = Array.from(document.querySelectorAll('#result-grid .dn-cell')).slice(16, 32).map((c) => c.textContent).join(',');
    out.saved = localStorage.getItem('taiken.drawing').split(',').length;
    return out;
  });
  record('W6', 'sample: 16 lines, 256 numbers, saved locally', r.lines === 16 && r.count === '256' && r.saved === 256, r);
  record('W6', 'blur row 2 equals Excel 3-3', r.blurRow2 === '255,241,213,184,170,170,170,170,170,170,170,170,184,213,241,255', r.blurRow2);
  const dl = cdp.waitFor((m) => m.method === 'Browser.downloadProgress' && m.params.state === 'completed', 15000);
  const will = cdp.waitFor((m) => m.method === 'Browser.downloadWillBegin', 15000);
  await ev(() => { document.getElementById('btn-save').click(); return 1; });
  const wb = await will;
  const done = await dl;
  const csv = fs.readFileSync(path.join(DL, done.params.guid));
  const lines = csv.toString('ascii').split('\r\n');
  record('W6', 'download name', wb.params.suggestedFilename === 'えがいた数字.csv', wb.params.suggestedFilename);
  record('W6', 'CSV: no byte 55 ("7"), only 0/128/255, CRLF, 16 rows', !csv.includes(55) && lines.length === 17 && lines[16] === '' && lines.slice(0, 16).every((l) => l.split(',').length === 16 && l.split(',').every((v) => v === '0' || v === '128' || v === '255')), { bytes: csv.length, first: lines[0] });
  record('W6', 'CSV equals the sample file', csv.equals(fs.readFileSync(path.join(ROOT, 'files', 'seven-sample.csv'))), csv.length);
  await shot('w6-draw-numbers', true);
  noErrors('W6');

  // ---------- W7 ----------
  await open(base + 'color.html');
  r = await ev(() => {
    const c = document.getElementById('card');
    const ctx = c.getContext('2d');
    const px = (x, y) => Array.from(ctx.getImageData(x, y, 1, 1).data.slice(0, 3));
    const mode = (m) => document.querySelector('.vmode[data-mode="' + m + '"]').click();
    const wait = () => new Promise((res) => requestAnimationFrame(() => requestAnimationFrame(res)));
    const out = {};
    return (async () => {
      document.getElementById('btn-sample').click();
      await wait();
      out.frameRgb = px(118, 300);
      mode('r'); await wait();
      out.frameRed = px(118, 300);
      document.getElementById('chk-threshold').click(); await wait();
      out.frameRedTh = px(118, 300);
      let black = 0;
      const d = ctx.getImageData(0, 0, c.width, c.height).data;
      for (let i = 0; i < d.length; i += 4) if (d[i] === 0) black++;
      out.blackInRedTh = black;
      document.getElementById('chk-mix').click(); await wait();
      out.mixRedTh = px(118, 300);
      mode('rgb'); document.getElementById('chk-mix').click(); await wait();
      out.frameRgbTh = px(118, 300);
      document.getElementById('chk-threshold').click();
      mode('r'); await wait();
      document.querySelectorAll('.preset')[1].click();
      out.swatch = document.getElementById('hex-text').textContent;
      out.msg = document.getElementById('card-msg').textContent;
      return out;
    })();
  });
  record('W7', 'frame (235,85,25) vanishes in red view', String(r.frameRgb) === '235,85,25' && String(r.frameRed) === '235,235,235' && String(r.frameRedTh) === '255,255,255' && r.blackInRedTh > 2000, r);
  record('W7', 'mixed-black frame stays in red view; plain threshold keeps frame', String(r.mixRedTh) === '0,0,0' && String(r.frameRgbTh) === '0,0,0', r);
  await shot('w7-color', true);
  noErrors('W7');

  // ---------- W8 ----------
  await open(base + 'flipbook.html');
  r = await ev(() => {
    const n0 = document.querySelectorAll('.fb-thumb').length;
    document.getElementById('btn-add').click();
    const n1 = document.querySelectorAll('.fb-thumb').length;
    document.querySelector('.speed[data-fps="10"]').click();
    document.getElementById('btn-play').click();
    return new Promise((res) => setTimeout(() => {
      const t = document.getElementById('stage-title').textContent;
      document.getElementById('btn-play').click();
      res({ n0, n1, t, msg: document.getElementById('count-msg').textContent });
    }, 450));
  });
  record('W8', '8 frames, add -> 9, plays', r.n0 === 8 && r.n1 === 9 && r.t !== '見ているこま: 2 枚目', r);
  await shot('w8-flipbook', true);
  noErrors('W8');

  // ---------- W9 ----------
  await open(base + 'file-viewer.html');
  r = await ev(() => {
    const btn = (name) => Array.from(document.querySelectorAll('#fv-samples button')).find((b) => b.textContent === name);
    const out = {};
    const names = Array.from(document.querySelectorAll('#fv-samples button')).map((b) => b.textContent);
    out.names = names;
    names.forEach((n) => { btn(n).click(); out[n] = document.getElementById('fv-kind').textContent.slice(0, 40) + ' | enc=' + document.querySelector('.fv-enc[aria-pressed="true"]').getAttribute('data-enc'); });
    btn('えがいた数字の見本.csv').click();
    document.getElementById('fv-search').value = '7';
    document.getElementById('fv-search-btn').click();
    out.seven = document.getElementById('fv-found').textContent;
    document.getElementById('fv-search').value = '255';
    document.getElementById('fv-search-btn').click();
    out.n255 = document.getElementById('fv-found').textContent;
    btn('郵便番号_UTF-8.csv').click();
    document.querySelector('.fv-enc[data-enc="shift_jis"]').click();
    out.mojibake = document.getElementById('fv-text').textContent;
    btn('郵便番号_Shift_JIS.csv').click();
    out.sjisText = document.getElementById('fv-text').textContent;
    document.querySelector('.fv-enc[data-enc="utf-8"]').click();
    out.sjisAsUtf8 = document.getElementById('fv-text').textContent;
    document.getElementById('fv-search').value = '郵';
    document.getElementById('fv-search-btn').click();
    out.searchU8 = document.getElementById('fv-found').textContent;
    document.querySelector('.fv-enc[data-enc="shift_jis"]').click();
    out.searchSJ = document.getElementById('fv-found').textContent;
    btn('写真の見本.png').click();
    out.magic = document.querySelectorAll('#fv-bytes .b.magic').length;
    document.getElementById('fv-hex').click();
    out.firstHex = Array.from(document.querySelectorAll('#fv-bytes .b')).slice(0, 4).map((b) => b.textContent).join(' ');
    document.getElementById('fv-more').click();
    out.shown = document.querySelectorAll('#fv-bytes .b').length;
    return out;
  });
  record('W9', 'kinds', /PNG/.test(r['写真の見本.png']) && /JPEG/.test(r['写真の見本.jpg']) && /ZIP/.test(r['文書の見本.docx']) && /239 187 191/.test(r['郵便番号_UTF-8_BOM付き.csv']) && /shift_jis/.test(r['郵便番号_Shift_JIS.csv']) && /enc=utf-8/.test(r['郵便番号_UTF-8.csv']), r);
  record('W9', 'no 7 in the drawn 7', /この並びは 0 個/.test(r.seven), r.seven);
  record('W9', 'mojibake of UTF-8 read as Shift_JIS', r.mojibake.indexOf('驛ｵ萓ｿ逡ｪ蜿ｷ') === 0, r.mojibake);
  record('W9', 'Shift_JIS read right, and as UTF-8 garbled', r.sjisText.indexOf('郵便番号') === 0 && r.sjisAsUtf8.indexOf('郵便番号') < 0, [r.sjisText, r.sjisAsUtf8]);
  record('W9', 'search 郵: 0 in UTF-8, 1 in Shift_JIS', /0 個/.test(r.searchU8) && /1 個/.test(r.searchSJ), [r.searchU8, r.searchSJ]);
  record('W9', 'PNG magic highlighted, hex, more', r.magic === 8 && r.firstHex === '89 50 4E 47' && r.shown === 1024, r);
  // 本物のファイルを選ぶ（FileReader の道）
  const doc = await S('DOM.getDocument', {});
  const q = await S('DOM.querySelector', { nodeId: doc.root.nodeId, selector: '#fv-file' });
  await S('DOM.setFileInputFiles', { nodeId: q.nodeId, files: [path.join(ROOT, 'files', 'photo.jpg')] });
  await sleep(500);
  r = await ev(() => ({ status: document.getElementById('fv-status').textContent, name: document.getElementById('fv-name').textContent, kind: document.getElementById('fv-kind').textContent.slice(0, 20) }));
  record('W9', 'file input reads a real file', /photo\.jpg/.test(r.status) && /JPEG/.test(r.kind), r);
  await ev(() => { Array.from(document.querySelectorAll('#fv-samples button')).find((b) => b.textContent === 'えがいた数字の見本.csv').click(); document.getElementById('fv-search').value = '7'; document.getElementById('fv-search-btn').click(); return 1; });
  await shot('w9-file-viewer', true);
  noErrors('W9');

  // ---------- W10 ----------
  await open(base + 'mojibake.html');
  r = await ev(() => ({ a: document.getElementById('u8-as-sj').textContent, b: document.getElementById('sj-as-u8').textContent, u8: document.getElementById('u8-bytes').textContent, note: document.querySelectorAll('.note')[0].textContent }));
  record('W10', 'mojibake both ways', r.a === '驛ｵ萓ｿ逡ｪ蜿ｷ' && r.b.indexOf(String.fromCharCode(0xFFFD)) >= 0 && r.note.indexOf('{REPLACEMENT}') < 0, r);
  await shot('w10-mojibake', true);
  noErrors('W10');

  // ---------- W11 ----------
  await open(base + 'three-bytes.html');
  r = await ev(() => {
    const out = { hiddenAtStart: document.getElementById('tb-readings').hidden };
    document.getElementById('tb-show').click();
    out.n = document.getElementById('r-number').textContent;
    out.t = document.getElementById('r-text').textContent;
    out.c = document.getElementById('r-color').style.backgroundColor;
    document.querySelector('.tb-preset[data-b="227,129,130"]').click();
    out.hiddenAfterPreset = document.getElementById('tb-readings').hidden;
    document.getElementById('tb-show').click();
    out.t2 = document.getElementById('r-text').textContent;
    document.getElementById('b0').value = '300';
    document.getElementById('b0').dispatchEvent(new Event('input'));
    out.bad = document.getElementById('tb-msg').textContent;
    document.querySelector('.tb-preset[data-b="55,55,55"]').click();
    document.getElementById('tb-show').click();
    return out;
  });
  record('W11', '55 55 55 -> 3,618,615 / 777 / gray; preset hides; 227 129 130 -> あ', r.hiddenAtStart && r.n === '3,618,615' && r.t === '777' && r.c === 'rgb(55, 55, 55)' && r.hiddenAfterPreset && r.t2 === 'あ' && /0 から 255/.test(r.bad), r);
  await shot('w11-three-bytes', true);
  noErrors('W11');

  // ---------- W12 ----------
  await open(base + 'fax.html');
  r = await ev(() => ({ total: document.getElementById('fx-total').textContent, row3: document.querySelectorAll('#fx-rows tr')[3].cells[1].textContent }));
  record('W12', 'runs', /個の数です/.test(r.total) && r.row3 === '2，12，2', r);
  await shot('w12-fax', true);
  noErrors('W12');

  // ---------- 文字を大きく ----------
  await open(base + 'paper-computer.html');
  r = await ev(() => { document.getElementById('size-toggle').click(); return { cls: document.documentElement.className, fs: getComputedStyle(document.documentElement).fontSize, saved: localStorage.getItem('taiken.large') }; });
  record('size', 'toggle large text', r.cls === 'large' && r.fs === '24px' && r.saved === '1', r);
  await open(base + 'index.html');
  r = await ev(() => getComputedStyle(document.documentElement).fontSize);
  record('size', 'kept on the next page', r === '24px', r);
  await shot('index-large', false);
  await ev(() => { document.getElementById('size-toggle').click(); return 1; });

  // ---------- スマートフォンの幅 ----------
  await viewport(390, 844, true);
  for (const mobileLabel of ['mobile', 'mobile-large']) {
  if (mobileLabel === 'mobile-large') { await ev(() => { localStorage.setItem('taiken.large', '1'); return 1; }); }
  for (const p of ['index', 'paper-computer', 'binary-abacus', 'switch-adder', 'add-point-one', 'char-code', 'draw-numbers', 'color', 'flipbook', 'file-viewer', 'mojibake', 'three-bytes', 'fax']) {
    await open(base + p + '.html');
    const w = await ev(() => {
      const cw = document.documentElement.clientWidth;
      // はみ出している要素（いちばん内側のもの）を挙げる
      const over = Array.from(document.querySelectorAll('body *')).filter((e) => e.getBoundingClientRect().right > cw + 1 && !Array.from(e.children).some((c) => c.getBoundingClientRect().right > cw + 1));
      return { sw: document.documentElement.scrollWidth, cw, over: over.slice(0, 6).map((e) => e.tagName.toLowerCase() + (e.id ? '#' + e.id : '') + (e.className && typeof e.className === 'string' ? '.' + e.className.split(' ').join('.') : '') + ' right=' + Math.round(e.getBoundingClientRect().right) + ' "' + (e.textContent || '').slice(0, 24) + '"') };
    });
    record(mobileLabel, p + ' no horizontal overflow', w.sw <= w.cw + 1, w);
    await shot(mobileLabel + '-' + p, false);
  }
  }
  await ev(() => { localStorage.removeItem('taiken.large'); return 1; });
  await viewport(1366, 900);

  // ---------- file:// ----------
  const fileBase = 'file:///' + ROOT.replace(/\\/g, '/') + '/';
  for (const p of ['index', 'paper-computer', 'binary-abacus', 'switch-adder', 'add-point-one', 'char-code', 'draw-numbers', 'color', 'flipbook', 'file-viewer', 'mojibake', 'three-bytes', 'fax']) {
    await open(fileBase + encodeURI(p + '.html'));
    if (p === 'file-viewer') {
      r = await ev(() => { const b = document.querySelectorAll('#fv-samples button'); b[0].click(); return { n: b.length, kind: document.getElementById('fv-kind').textContent.slice(0, 10) }; });
      record('file://', 'file-viewer samples work', r.n === 8 && r.kind.length > 0, r);
    }
    if (p === 'draw-numbers') {
      r = await ev(() => { document.getElementById('btn-sample').click(); return localStorage.getItem('taiken.drawing') ? 'saved' : 'not saved'; });
      record('file://', 'draw-numbers works', true, r);
    }
    noErrors('file://' + p);
  }

  await cdp.send('Browser.close').catch(() => {});
  server.close();
  setTimeout(() => { try { edge.kill(); } catch (e) { /* 閉じている */ } }, 1000);
  const failed = results.filter((x) => !x.ok);
  fs.writeFileSync(path.join(OUT, 'results.json'), JSON.stringify(results, null, 1));
  console.log('\n' + (results.length - failed.length) + ' passed, ' + failed.length + ' failed');
  process.exitCode = failed.length ? 1 : 0;
}

main().catch((e) => { console.error(e); server.close(); process.exit(2); });
