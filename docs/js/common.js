/* 学習するコンピュータの基礎 体験ページ 共通の部品
   ES2015 までの書き方で，モジュールも fetch も使わない（file:// で開いても動くように）．
   head で読み込む: 文字の大きさの設定を，描く前に当てるため． */
(function () {
  'use strict';

  var root = document.documentElement;
  var T = {};

  /* ---- 保存（使えない環境では何もしない） ---- */
  T.load = function (key) {
    try { return window.localStorage.getItem(key); } catch (e) { return null; }
  };
  T.save = function (key, value) {
    try {
      if (value === null) window.localStorage.removeItem(key);
      else window.localStorage.setItem(key, value);
    } catch (e) { /* 保存できなくても体験は続けられる */ }
  };

  /* ---- 文字の大きさ ---- */
  var SIZE_KEY = 'taiken.large';
  if (T.load(SIZE_KEY) === '1') root.classList.add('large');
  function bindSizeToggle() {
    var b = document.getElementById('size-toggle');
    if (!b) return;
    var sync = function () {
      var on = root.classList.contains('large');
      b.textContent = on ? '文字をふつうに' : '文字を大きく';
    };
    b.addEventListener('click', function () {
      root.classList.toggle('large');
      T.save(SIZE_KEY, root.classList.contains('large') ? '1' : null);
      sync();
    });
    sync();
  }
  document.addEventListener('DOMContentLoaded', bindSizeToggle);

  /* ---- 要素 ---- */
  T.$ = function (sel, base) { return (base || document).querySelector(sel); };
  T.$$ = function (sel, base) {
    return Array.prototype.slice.call((base || document).querySelectorAll(sel));
  };
  T.el = function (tag, attrs, children) {
    var e = document.createElement(tag);
    if (attrs) {
      Object.keys(attrs).forEach(function (k) {
        var v = attrs[k];
        if (v === null || v === undefined || v === false) return;
        if (k === 'text') e.textContent = v;
        else if (k === 'class') e.className = v;
        else if (k.slice(0, 2) === 'on' && typeof v === 'function') e.addEventListener(k.slice(2), v);
        else e.setAttribute(k, v === true ? '' : String(v));
      });
    }
    if (children !== undefined && children !== null) {
      if (!Array.isArray(children)) children = [children];
      children.forEach(function (c) {
        if (c === null || c === undefined || c === false) return;
        e.appendChild(typeof c === 'object' ? c : document.createTextNode(String(c)));
      });
    }
    return e;
  };
  T.clear = function (e) { while (e.firstChild) e.removeChild(e.firstChild); return e; };

  /* ---- 数 ---- */
  T.fmt = function (n) {
    var s = String(n);
    var neg = s.charAt(0) === '-';
    if (neg) s = s.slice(1);
    var dot = s.indexOf('.');
    var head = dot < 0 ? s : s.slice(0, dot);
    var tail = dot < 0 ? '' : s.slice(dot);
    var out = '';
    while (head.length > 3) { out = ',' + head.slice(-3) + out; head = head.slice(0, -3); }
    return (neg ? '-' : '') + head + out + tail;
  };
  T.clamp = function (v, lo, hi) { return v < lo ? lo : (v > hi ? hi : v); };
  /* 全角の数字と記号を半角に */
  T.toHalf = function (s) {
    var out = '';
    for (var i = 0; i < s.length; i++) {
      var c = s.charCodeAt(i);
      if (c >= 0xFF01 && c <= 0xFF5E) out += String.fromCharCode(c - 0xFEE0);
      else if (c === 0x3000) out += ' ';
      else if (c === 0x2212) out += '-';
      else out += s.charAt(i);
    }
    return out;
  };
  /* 整数として読めなければ null */
  T.toInt = function (s) {
    var t = T.toHalf(String(s)).replace(/\s+/g, '');
    if (!/^-?\d+$/.test(t)) return null;
    return parseInt(t, 10);
  };
  T.hex2 = function (n) { var h = n.toString(16).toUpperCase(); return h.length < 2 ? '0' + h : h; };
  T.byteText = function (bytes, hex, sep) {
    var a = [];
    for (var i = 0; i < bytes.length; i++) a.push(hex ? T.hex2(bytes[i]) : String(bytes[i]));
    return a.join(sep === undefined ? ' ' : sep);
  };

  /* ---- 再現できる乱数（同じ種なら同じ並び） ---- */
  T.rng = function (seed) {
    var a = seed >>> 0;
    return function () {
      a = (a + 0x6D2B79F5) >>> 0;
      var t = a;
      t = Math.imul(t ^ (t >>> 15), t | 1);
      t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
  };

  /* ---- バイトと文字 ---- */
  T.REPLACEMENT = String.fromCharCode(0xFFFD);
  T.b64ToBytes = function (b64) {
    var bin = window.atob(b64);
    var out = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  };
  T.utf8Encode = function (s) { return new TextEncoder().encode(s); };
  /* enc: 'utf-8' か 'shift_jis'．BOM も文字として残す */
  T.decode = function (bytes, enc) {
    try { return new TextDecoder(enc || 'utf-8', { ignoreBOM: true }).decode(bytes); }
    catch (e) { return null; }
  };
  /* 正しい並びとして読めるか（読めなければ null） */
  T.decodeStrict = function (bytes, enc) {
    try { return new TextDecoder(enc || 'utf-8', { fatal: true, ignoreBOM: true }).decode(bytes); }
    catch (e) { return null; }
  };

  /* Shift_JIS に書く関数はブラウザにないので，読みの表を逆に引いて作る（最初に使うときに 1 回） */
  var sjisTable = null;
  function buildSjisTable() {
    var leads = [];
    var l;
    for (l = 0x81; l <= 0x9F; l++) leads.push(l);
    for (l = 0xE0; l <= 0xEC; l++) leads.push(l); /* 0xED〜0xEF は同じ字の別の番号，0xF0〜0xF9 は外字 */
    for (l = 0xFA; l <= 0xFC; l++) leads.push(l);
    var trails = [];
    var t;
    for (t = 0x40; t <= 0x7E; t++) trails.push(t);
    for (t = 0x80; t <= 0xFC; t++) trails.push(t);
    var buf = new Uint8Array(leads.length * trails.length * 3);
    var k = 0;
    leads.forEach(function (lead) {
      trails.forEach(function (trail) { buf[k++] = lead; buf[k++] = trail; buf[k++] = 0x0A; });
    });
    var text = new TextDecoder('shift_jis').decode(buf);
    var parts = text.split('\n');
    var map = Object.create(null);
    var i = 0;
    leads.forEach(function (lead) {
      trails.forEach(function (trail) {
        var ch = parts[i++];
        if (ch && ch.length === 1 && ch !== T.REPLACEMENT && !(ch in map)) map[ch] = [lead, trail];
      });
    });
    return map;
  }
  /* 返り値: { bytes, missing: Shift_JIS にない字の並び } */
  T.sjisEncode = function (s) {
    if (!sjisTable) sjisTable = buildSjisTable();
    var out = [];
    var missing = [];
    var chars = Array.from(s);
    chars.forEach(function (ch) {
      var c = ch.codePointAt(0);
      if (c <= 0x80) { out.push(c); return; }
      if (c === 0xA5) { out.push(0x5C); return; }
      if (c === 0x203E) { out.push(0x7E); return; }
      if (c >= 0xFF61 && c <= 0xFF9F) { out.push(c - 0xFF61 + 0xA1); return; }
      if (c === 0x2212) ch = String.fromCharCode(0xFF0D);
      var p = sjisTable[ch];
      if (p) { out.push(p[0], p[1]); return; }
      missing.push(ch);
      out.push(0x3F); /* ? */
    });
    return { bytes: new Uint8Array(out), missing: missing };
  };

  /* 見えない文字（改行とタブ以外の制御文字）を · に，改行の CR LF を 1 つの改行に */
  T.visibleText = function (s) {
    var out = '';
    for (var i = 0; i < s.length; i++) {
      var c = s.charCodeAt(i);
      if (c === 13) { if (s.charCodeAt(i + 1) !== 10) out += '\n'; continue; }
      if (c === 10 || c === 9) { out += s.charAt(i); continue; }
      if (c < 32 || c === 127) { out += '·'; continue; }
      out += s.charAt(i);
    }
    return out;
  };

  /* ---- ファイルに保存（ダウンロード） ---- */
  T.download = function (name, data, mime) {
    var blob = new Blob([data], { type: mime || 'application/octet-stream' });
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = name;
    a.style.display = 'none';
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { URL.revokeObjectURL(url); document.body.removeChild(a); }, 2000);
  };

  /* ---- 16 × 16 の見本の 7（# は 0 の黒，+ は 128 の灰，. は 255 の白）．
     演習ブックと見本の CSV もこの表から作る（tools/build_samples.py が読む） ---- */
  T.SEVEN = [
    '................',
    '................',
    '..+##########+..',
    '..###########+..',
    '..#.......+##+..',
    '..........###...',
    '.........+##+...',
    '.........###....',
    '........+##+....',
    '........###.....',
    '.......+##+.....',
    '.......###......',
    '......+##+......',
    '......###.......',
    '......+#+.......',
    '................'
  ];
  T.patternValues = function (rows) {
    var v = [];
    rows.forEach(function (r) {
      for (var i = 0; i < r.length; i++) {
        var c = r.charAt(i);
        v.push(c === '#' ? 0 : (c === '+' ? 128 : 255));
      }
    });
    return v;
  };
  /* 数の並び → CSV の文字（見出しの行なし，改行は CR LF） */
  T.gridCsv = function (values, size) {
    var lines = [];
    for (var y = 0; y < size; y++) lines.push(values.slice(y * size, (y + 1) * size).join(','));
    return lines.join('\r\n') + '\r\n';
  };

  /* ---- マス目（数で絵を描く，動画はパラパラ，ファクス で使う） ----
     opts: size, values, editable, numbers（マスに数を出す），pen()（塗る数を返す），onChange(values) */
  T.Grid = function (container, opts) {
    var size = opts.size || 16;
    var self = this;
    this.size = size;
    this.values = (opts.values || []).slice();
    while (this.values.length < size * size) this.values.push(255);
    this.numbers = !!opts.numbers;
    this.el = T.el('div', { class: 'dn-grid' + (opts.small ? ' small' : ''), role: 'img', 'aria-label': opts.label || '16 × 16 のマス目' });
    this.cells = [];
    for (var i = 0; i < size * size; i++) {
      var c = T.el('div', { class: 'dn-cell' });
      this.cells.push(c);
      this.el.appendChild(c);
    }
    container.appendChild(this.el);
    this.render();

    if (opts.editable) {
      var drawing = false;
      var last = -1;
      var at = function (ev) {
        var r = self.el.getBoundingClientRect();
        var x = Math.floor((ev.clientX - r.left) / r.width * size);
        var y = Math.floor((ev.clientY - r.top) / r.height * size);
        if (x < 0 || y < 0 || x >= size || y >= size) return -1;
        return y * size + x;
      };
      var paint = function (ev) {
        var i = at(ev);
        if (i < 0 || i === last) return;
        last = i;
        var v = opts.pen();
        if (self.values[i] === v) return;
        self.values[i] = v;
        self.paintCell(i);
        if (opts.onChange) opts.onChange(self.values);
      };
      var down = function (ev) {
        if (ev.button !== undefined && ev.button !== 0) return;
        drawing = true;
        last = -1;
        try { self.el.setPointerCapture(ev.pointerId); } catch (e) { /* 古いブラウザ */ }
        paint(ev);
        ev.preventDefault();
      };
      var move = function (ev) { if (drawing) paint(ev); };
      var up = function () { drawing = false; last = -1; };
      this.el.addEventListener('pointerdown', down);
      this.el.addEventListener('pointermove', move);
      this.el.addEventListener('pointerup', up);
      this.el.addEventListener('pointercancel', up);
    }
  };
  T.Grid.prototype.paintCell = function (i) {
    var v = T.clamp(Math.round(this.values[i]), 0, 255);
    var c = this.cells[i];
    c.style.backgroundColor = 'rgb(' + v + ',' + v + ',' + v + ')';
    c.style.color = v < 128 ? '#fff' : '#000';
    c.textContent = this.numbers ? String(v) : '';
  };
  T.Grid.prototype.render = function () {
    for (var i = 0; i < this.cells.length; i++) this.paintCell(i);
  };
  T.Grid.prototype.setValues = function (values) {
    this.values = values.slice();
    this.render();
  };
  T.Grid.prototype.setNumbers = function (on) {
    this.numbers = on;
    this.render();
  };

  window.Taiken = T;
})();
