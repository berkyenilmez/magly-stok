/* MAGLY STOK – ortak parçalar: veri, biçimlendirme, kalem seçici, satır listesi, kaydetme, yazdırma */
'use strict';

const S = {
  user: localStorage.getItem('ms_user') || '',
  items: {}, itemList: [], bom: {}, depots: [], firms: [], users: [], machines: [], docTypes: {},
  stock: null, ips: [], port: 8780,
};
const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => Array.from(r.querySelectorAll(s));
const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

function fmt(n, d = 3) {
  if (n == null || n === '' || isNaN(n)) return '';
  return Number(n).toLocaleString('tr-TR', { maximumFractionDigits: d });
}
function parseNum(s) {
  if (s == null) return 0;
  s = String(s).trim().replace(/\s/g, '');
  if (!s) return 0;
  if (s.includes(',')) s = s.replace(/\./g, '').replace(',', '.');
  else if (/^\d{1,3}(\.\d{3})+$/.test(s)) s = s.replace(/\./g, '');
  const v = parseFloat(s);
  return isNaN(v) ? NaN : v;
}
function todayISO() { const d = new Date(); return new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10); }
function addDays(iso, n) { const d = new Date(iso + 'T12:00:00'); d.setDate(d.getDate() + n); return d.toISOString().slice(0, 10); }
function trDate(iso) { if (!iso) return ''; const [y, m, d] = iso.slice(0, 10).split('-'); return `${d}.${m}.${y}`; }
function trTime(iso) { return iso && iso.length > 11 ? iso.slice(11, 16) : ''; }
function shiftNow() {
  const h = new Date().getHours();
  if (h < 8) return { date: addDays(todayISO(), -1), shift: 'GECE' };   // gece vardiyası başladığı güne yazılır
  return { date: todayISO(), shift: h >= 20 ? 'GECE' : 'GÜNDÜZ' };
}
const SHIFTS = [['GÜNDÜZ', '☀ Gündüz', '08:00-20:00'], ['GECE', '☾ Gece', '20:00-08:00']];

// Türkçe büyük/küçük harf ve şapka duyarsız arama
function norm(s) {
  return String(s || '').toLocaleUpperCase('tr-TR').replace(/[ÇĞİÖŞÜÂÎÛ]/g, (c) => ({ Ç: 'C', Ğ: 'G', İ: 'I', Ö: 'O', Ş: 'S', Ü: 'U', Â: 'A', Î: 'I', Û: 'U' }[c]));
}

async function api(path, body) {
  const opt = body === undefined ? {} : { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) };
  let r;
  try { r = await fetch(path, opt); } catch (e) { throw new Error('Sunucuya ulaşılamadı. Programın açık olduğu bilgisayarı ve Wi-Fi bağlantısını kontrol edin.'); }
  const j = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(j.error || ('Hata ' + r.status));
  return j;
}

let toastT;
function toast(msg, kind = '') {
  const t = $('#toast');
  t.className = 'toast ' + kind;
  t.textContent = msg;
  clearTimeout(toastT);
  toastT = setTimeout(() => t.classList.add('hidden'), kind === 'err' ? 6000 : 3000);
}

/* modal: buttons = [{label, cls, value}] → seçilen value ile çözülür (kapatılırsa null) */
function modal(title, html, buttons = [{ label: 'Tamam', cls: 'primary', value: true }], onOpen) {
  return new Promise((resolve) => {
    const m = $('#modal');
    m.innerHTML = `<div class="box"><h2>${title}</h2><div class="mb">${html}</div><div class="btns">${buttons.map((b, i) => `<button class="btn ${b.cls || ''}" data-i="${i}">${b.label}</button>`).join('')}</div></div>`;
    m.classList.remove('hidden');
    const close = (v) => { m.classList.add('hidden'); m.innerHTML = ''; document.removeEventListener('keydown', key); resolve(v); };
    const key = (e) => { if (e.key === 'Escape') close(null); };
    document.addEventListener('keydown', key);
    m.onclick = (e) => { if (e.target === m) close(null); };
    $$('.btns .btn', m).forEach((b) => b.onclick = async () => {
      const bt = buttons[+b.dataset.i];
      if (bt.check) { const ok = await bt.check(m); if (!ok) return; }
      close(typeof bt.value === 'function' ? bt.value(m) : bt.value);
    });
    if (onOpen) onOpen(m, close);
  });
}

/* ---------------- veri ---------------- */
async function loadBoot() {
  const b = await api('/api/boot');
  S.items = {};
  S.itemList = b.items.map(([code, name, grp, type, sub, unit, home, partner]) => {
    const it = { code, name, grp, type, sub, unit, home, partner, key: norm(code + ' ' + name + ' ' + (type || '') + ' ' + (sub || '')) };
    S.items[code] = it;
    return it;
  });
  S.bom = b.bom; S.depots = b.depots; S.firms = b.firms; S.users = b.users; S.machines = b.machines;
  S.docTypes = b.doc_types; S.ips = b.ips; S.port = b.port; S.hasDocs = b.has_docs;
}
async function loadStock() {
  const r = await api('/api/stock');
  S.stock = {};
  for (const [loc, code, q] of r.rows) { (S.stock[code] = S.stock[code] || {})[loc] = q; }
  return S.stock;
}
const stockAt = (loc, code) => (S.stock && S.stock[code] && S.stock[code][loc]) || 0;
function totalDepots(code) { let t = 0; const s = (S.stock && S.stock[code]) || {}; for (const k in s) if (!k.startsWith('F:')) t += s[k]; return t; }
function totalFason(code) { let t = 0; const s = (S.stock && S.stock[code]) || {}; for (const k in s) if (k.startsWith('F:')) t += s[k]; return t; }

const item = (c) => S.items[c];
function iname(c) { const it = S.items[c]; return it ? it.name : c; }
function shortName(c) { return iname(c).replace(/\s*\((MIKNATISLI|ULTRASONİKLİ)\)\s*/g, ' ').trim(); }
const unit = (c) => (S.items[c] && S.items[c].unit) || '';
const firm = (id) => S.firms.find((f) => f.id === +id);
const depot = (code) => S.depots.find((d) => d.code === code);
function locName(loc, short) {
  if (!loc) return '';
  if (loc.startsWith('F:')) { const f = firm(loc.slice(2)); return (short ? '' : 'Fason: ') + (f ? f.name : loc); }
  const d = depot(loc);
  return d ? (short ? d.code : d.name) : loc;
}
const activeDepots = () => S.depots.filter((d) => d.active);
const fasonFirms = () => S.firms.filter((f) => f.kind === 'FASON' && f.active);

/* kalem filtreleri (kod yapısına göre) */
const F = {
  all: () => true,
  stockable: (it) => true,
  injection: (it) => /^20[123]/.test(it.code),
  magnet: (it) => it.code.startsWith('205'),
  sonic: (it) => it.code.startsWith('204'),
  pack: (it) => it.code.startsWith('1') || /^20[6-9]/.test(it.code),
  purchase: (it) => it.code.startsWith('3'),
};
const GROUPS = [
  ['', 'Tümü', F.all],
  ['301', 'Hammadde', (it) => it.code.startsWith('301')],
  ['302', 'Yardımcı / Mıknatıs', (it) => it.code.startsWith('302')],
  ['303', 'Ambalaj', (it) => it.code.startsWith('303')],
  ['20123', 'Plastik (enjeksiyon)', F.injection],
  ['205', 'Mıknatıslı', F.magnet],
  ['204', 'Ultrasonikli', F.sonic],
  ['2069', 'Poşetli / Montajlı', (it) => /^20[6-9]/.test(it.code)],
  ['1', 'Mamul', (it) => it.code.startsWith('1')],
];

/* ---------------- kalem seçici ---------------- */
function itemPicker(host, opts = {}) {
  const st = { code: opts.value || '', filter: opts.filter || F.all };
  host.classList.add('picker');
  const draw = () => {
    if (st.code) {
      const it = item(st.code);
      host.innerHTML = `<div class="sel" tabindex="0"><div class="nm">${esc(opts.display ? opts.display(st.code) : iname(st.code))}<div class="cd">${esc(st.code)} · ${esc(it ? it.unit : '')}</div></div><span class="muted">değiştir ▾</span></div>`;
      $('.sel', host).onclick = () => { open(); };
    } else open(true);
  };
  const open = (noFocus) => {
    host.innerHTML = `<input type="search" placeholder="${esc(opts.placeholder || 'Kod ya da ad yazın… (ör. kare kırmızı)')}" autocomplete="off"><div class="dd hidden"></div>`;
    const inp = $('input', host);
    const dd = $('.dd', host);
    let act = 0, res = [];
    const search = () => {
      const words = norm(inp.value).split(/\s+/).filter(Boolean);
      const loc = opts.stockLoc ? opts.stockLoc() : null;
      let list = S.itemList.filter((it) => st.filter(it) && words.every((w) => it.key.includes(w)));
      if (opts.prefer) list.sort((a, b) => (opts.prefer(b) ? 1 : 0) - (opts.prefer(a) ? 1 : 0));
      if (loc) list.sort((a, b) => (stockAt(loc, b.code) > 0) - (stockAt(loc, a.code) > 0) || a.code.localeCompare(b.code));
      res = list.slice(0, 60);
      act = 0;
      dd.innerHTML = res.length ? res.map((it, i) => {
        const q = loc ? stockAt(loc, it.code) : null;
        return `<div class="opt ${i === 0 ? 'act' : ''}" data-c="${it.code}"><div class="n">${esc(opts.display ? opts.display(it.code) : it.name)}<span class="c">${it.code}${it.type ? ' · ' + esc(it.type) : ''}</span></div>${q ? `<div class="q">${fmt(q)} ${esc(it.unit)}</div>` : ''}</div>`;
      }).join('') + (list.length > 60 ? `<div class="empty">… ${list.length - 60} kalem daha, aramayı daraltın</div>` : '') : '<div class="empty">Bulunamadı</div>';
      dd.classList.remove('hidden');
    };
    const pick = (c) => { st.code = c; draw(); if (opts.onPick) opts.onPick(c); };
    inp.oninput = search;
    inp.onfocus = search;
    inp.onkeydown = (e) => {
      const os = $$('.opt', dd);
      if (e.key === 'ArrowDown') { act = Math.min(act + 1, os.length - 1); }
      else if (e.key === 'ArrowUp') { act = Math.max(act - 1, 0); }
      else if (e.key === 'Enter') { e.preventDefault(); if (res[act]) pick(res[act].code); return; }
      else if (e.key === 'Escape') { if (st.code) draw(); return; } else return;
      os.forEach((o, i) => o.classList.toggle('act', i === act));
      if (os[act]) os[act].scrollIntoView({ block: 'nearest' });
    };
    dd.onmousedown = (e) => { const o = e.target.closest('.opt'); if (o) { e.preventDefault(); pick(o.dataset.c); } };
    inp.onblur = () => setTimeout(() => { if (!host.contains(document.activeElement)) { if (st.code) draw(); else dd.classList.add('hidden'); } }, 150);
    if (!noFocus) inp.focus();
  };
  draw();
  return {
    get code() { return st.code; },
    set(c) { st.code = c || ''; draw(); },
    setFilter(fn) { st.filter = fn; },
  };
}

/* ---------------- çok satırlı kalem listesi ---------------- */
function linesEditor(host, opts = {}) {
  const rows = [];
  host.innerHTML = `<div class="lines"></div><button class="btn ghost" style="margin-top:8px">＋ Kalem ekle</button>`;
  const box = $('.lines', host);
  const info = (r) => {
    const el = $('.info', r.el);
    const c = r.picker.code;
    if (!c) { el.textContent = ''; return; }
    const parts = [];
    const loc = opts.stockLoc && opts.stockLoc();
    if (loc) {
      const have = stockAt(loc, c);
      const q = parseNum($('.qty input', r.el).value) || 0;
      const after = have - (opts.outgoing ? q : 0);
      parts.push(`${esc(locName(loc))}: <b>${fmt(have)}</b> ${esc(unit(c))}` + (opts.outgoing && q ? ` → kalacak <b class="${after < 0 ? 'neg' : ''}">${fmt(after)}</b>` : ''));
    } else {
      parts.push(`Toplam stok: <b>${fmt(totalDepots(c))}</b> ${esc(unit(c))}`);
    }
    if (opts.extraInfo) parts.push(opts.extraInfo(c));
    el.innerHTML = parts.join(' · ');
  };
  const add = (code, qty) => {
    const el = document.createElement('div');
    el.className = 'line';
    el.innerHTML = `<div class="p"></div><div class="qty"><input type="text" inputmode="decimal" placeholder="Miktar"></div><button class="x" title="Satırı sil">✕</button><div class="info"></div>`;
    box.appendChild(el);
    const r = { el };
    r.picker = itemPicker($('.p', el), {
      filter: opts.filter, stockLoc: opts.stockLoc, display: opts.display, prefer: opts.prefer, value: code,
      onPick: (c) => { info(r); $('.qty input', el).focus(); if (opts.onChange) opts.onChange(); },
    });
    if (qty) $('.qty input', el).value = qty;
    $('.qty input', el).oninput = () => { info(r); if (opts.onChange) opts.onChange(); };
    $('.x', el).onclick = () => { rows.splice(rows.indexOf(r), 1); el.remove(); if (!rows.length) add(); if (opts.onChange) opts.onChange(); };
    rows.push(r);
    info(r);
    return r;
  };
  $('.btn', host).onclick = () => add();
  add();
  return {
    add,
    refresh() { rows.forEach(info); },
    clear() { rows.splice(0).forEach((r) => r.el.remove()); add(); },
    lines() {
      return rows.map((r) => ({ code: r.picker.code, raw: $('.qty input', r.el).value, qty: parseNum($('.qty input', r.el).value) }))
        .filter((l) => l.code || l.raw);
    },
  };
}

/* ---------------- seçim düğmeleri ---------------- */
function choices(host, list, value, onChange, cls = '') {
  host.innerHTML = `<div class="choices ${cls}">${list.map(([v, l, s]) => `<button type="button" class="choice ${v === value ? 'on' : ''}" data-v="${esc(v)}">${l}${s ? `<small>${s}</small>` : ''}</button>`).join('')}</div>`;
  $$('.choice', host).forEach((b) => b.onclick = () => {
    $$('.choice', host).forEach((x) => x.classList.toggle('on', x === b));
    onChange(b.dataset.v);
  });
}
const depotChoices = (list) => (list || activeDepots()).map((d) => [d.code, esc(d.name), d.code]);

function depotSelect(value, withNone) {
  return `${withNone ? `<option value="">— düşme —</option>` : ''}${activeDepots().map((d) => `<option value="${d.code}" ${d.code === value ? 'selected' : ''}>${esc(d.code)} · ${esc(d.name)}</option>`).join('')}`;
}

/* ---------------- kaydetme akışı ---------------- */
function lineSummaryHtml(lines) {
  return `<div class="tbl-wrap"><table class="t"><thead><tr><th>Kalem</th><th class="num">Miktar</th><th>Nereden → Nereye</th></tr></thead><tbody>${lines.map((l) =>
    `<tr><td>${esc(iname(l.code))}<div class="muted" style="font-size:12px">${l.code}${l.role === 'TUKETIM' ? ' · tüketim' : l.role === 'ES_PARCA' ? ' · eş parça' : l.role === 'FIRE' ? ' · fire' : ''}</div></td><td class="num"><b>${fmt(l.qty)}</b> ${esc(unit(l.code))}${l.fire ? `<div class="muted">fire ${fmt(l.fire)}</div>` : ''}</td><td class="flow">${l.src ? `<b>${esc(locName(l.src, true))}</b>` : 'dışarıdan'} → ${l.dst ? `<b>${esc(locName(l.dst, true))}</b>` : (l.role === 'TUKETIM' ? 'tüketildi' : 'dışarı')}</td></tr>`).join('')}</tbody></table></div>`;
}

async function saveDoc(body, opts = {}) {
  if (!S.user) { await chooseUser(); if (!S.user) return null; }
  body.user = S.user;
  const lines = body.lines || [];
  // eksiye düşme kontrolü
  const out = {};
  for (const l of lines) if (l.src) { const k = l.src + '|' + l.code; out[k] = (out[k] || 0) + (+l.qty || 0); }
  const negs = [];
  for (const k in out) {
    const [loc, code] = k.split('|');
    const after = stockAt(loc, code) - out[k];
    if (after < -1e-6) negs.push(`<li><b>${esc(iname(code))}</b> – ${esc(locName(loc))}: mevcut ${fmt(stockAt(loc, code))}, çıkan ${fmt(out[k])} → <span class="neg">${fmt(after)}</span></li>`);
  }
  const html = (opts.summary || '') + (lines.length ? lineSummaryHtml(lines) : '') +
    (negs.length ? `<div class="box-note" style="margin-top:10px"><b>⚠ Stok eksiye düşecek:</b><ul style="margin:6px 0 0 18px;padding:0">${negs.join('')}</ul><div class="hint">Sayım yapılmadıysa normal olabilir. Yine de kaydedebilirsiniz.</div></div>` : '');
  const ok = await modal(opts.title || 'Kaydedilsin mi?', html, [{ label: 'Vazgeç', value: false }, { label: '✔ KAYDET', cls: 'green', value: true }]);
  if (!ok) return null;
  try {
    const r = await api('/api/doc', body);
    await loadStock().catch(() => {});
    const act = await modal('Kaydedildi ✔', `<div class="done"><div class="big">✅</div><div class="no">${esc(r.no)}</div><div class="muted">${esc(S.docTypes[body.type] || '')} · ${esc(S.user)}</div></div>`,
      [{ label: '🖨 Yazdır', value: 'print' }, { label: 'Yeni kayıt', cls: 'primary', value: 'new' }]);
    if (act === 'print') printDoc(r.id);
    return r;
  } catch (e) {
    toast(e.message, 'err');
    return null;
  }
}

/* ---------------- kullanıcı ---------------- */
async function chooseUser() {
  await loadBoot().catch(() => {});
  const list = S.users.filter((u) => u.active);
  const v = await modal('Kim kullanıyor?', `
    <p class="muted" style="margin-top:0">Yaptığınız her kayıtta isminiz görünür. Bu cihaz isminizi hatırlar.</p>
    ${list.length ? `<div class="users">${list.map((u) => `<button class="btn ${u.name === S.user ? 'primary' : ''}" data-u="${esc(u.name)}">${esc(u.name)}</button>`).join('')}</div>` : ''}
    <div class="f" style="margin-top:12px"><label>Listede yoksa adınızı yazın</label><input type="text" id="newUser" placeholder="Ad Soyad"></div>`,
  [{ label: 'Vazgeç', value: null }, { label: 'Devam', cls: 'primary', value: (m) => $('#newUser', m).value.trim() }],
  (m, close) => { $$('[data-u]', m).forEach((b) => b.onclick = () => close(b.dataset.u)); });
  if (v) {
    try { const r = await api('/api/user', { name: v }); S.user = r.name; } catch (e) { S.user = v.toUpperCase(); }
    localStorage.setItem('ms_user', S.user);
  }
  $('#userName').textContent = S.user || 'Seç';
  return S.user;
}

/* ---------------- yönetici şifresi ---------------- */
async function adminPw(force) {
  let pw = sessionStorage.getItem('ms_admin');
  if (pw && !force) return pw;
  pw = await modal('Yönetici şifresi', '<div class="f"><input type="password" id="apw" placeholder="Şifre" autocomplete="off"></div><div class="hint">İlk şifre: 1234 (Ayarlar\'dan değiştirin)</div>',
    [{ label: 'Vazgeç', value: null }, { label: 'Giriş', cls: 'primary', value: (m) => $('#apw', m).value }],
    (m, close) => { const i = $('#apw', m); i.focus(); i.onkeydown = (e) => { if (e.key === 'Enter') close(i.value); }; });
  if (!pw) return null;
  try { await api('/api/admin/check', { pw }); } catch (e) { toast(e.message, 'err'); return null; }
  sessionStorage.setItem('ms_admin', pw);
  return pw;
}

/* ---------------- belge yazdırma ---------------- */
async function printDoc(id) {
  const d = await api('/api/doc?id=' + id);
  const main = d.lines.filter((l) => l.role !== 'TUKETIM');
  const cons = d.lines.filter((l) => l.role === 'TUKETIM');
  const fasonForm = d.type === 'FSN_GIDEN' || d.type === 'FSN_GELEN';
  const rows = (ls) => ls.map((l, i) => `<tr><td>${i + 1}</td><td>${esc(l.code)}</td><td>${esc(fasonForm ? shortName(l.code) : l.name || iname(l.code))}</td><td class="num"><b>${fmt(l.qty)}</b></td><td>${esc(l.unit || '')}</td><td>${esc(l.src ? locName(l.src) : '—')} → ${esc(l.dst ? locName(l.dst) : '—')}</td></tr>`).join('');
  $('#print').innerHTML = `
    <h1>MAGLY – ${esc(S.docTypes[d.type] || d.type)}${d.subtype ? ' (' + esc(d.subtype) + ')' : ''}</h1>
    <div>Belge no: <b>${esc(d.no)}</b>${d.ref ? ' · Form / irsaliye: <b>' + esc(d.ref) + '</b>' : ''} · Tarih: <b>${trDate(d.date)}</b> · Kayıt: ${esc(d.created_at.replace('T', ' '))}</div>
    <div>${d.firm ? 'Firma: <b>' + esc(d.firm) + '</b> · ' : ''}${d.party ? 'Firma / kişi: <b>' + esc(d.party) + '</b> · ' : ''}${d.machine ? 'Makine: <b>' + esc(d.machine) + '</b> · ' : ''}${d.shift ? 'Vardiya: ' + esc(d.shift) + ' · ' : ''}${d.operator ? 'Operatör: ' + esc(d.operator) + ' · ' : ''}Kaydeden: <b>${esc(d.user)}</b></div>
    ${d.status !== 'OK' ? '<h2>İPTAL EDİLDİ</h2>' : ''}
    <table><thead><tr><th>#</th><th>Kod</th><th>Ürün</th><th>Miktar</th><th>Birim</th><th>Nereden → Nereye</th></tr></thead><tbody>${rows(main)}</tbody></table>
    ${cons.length && !fasonForm ? `<div style="margin-top:8px"><b>Tüketilenler</b></div><table><tbody>${rows(cons)}</tbody></table>` : ''}
    ${d.note ? `<p>Not: ${esc(d.note)}</p>` : ''}
    <div class="sig"><div>Teslim eden</div><div>Teslim alan</div></div>`;
  setTimeout(() => window.print(), 50);
}

/* ---------------- yönlendirme ---------------- */
const ROUTES = {};
function route(name, title, fn) { ROUTES[name] = { title, fn }; }
async function render() {
  const h = location.hash.replace(/^#\/?/, '');
  const [name, ...rest] = h.split('/');
  const r = ROUTES[name] || ROUTES[''];
  document.body.classList.toggle('home', !ROUTES[name] || name === '');
  $('#title').textContent = r.title || '';
  const app = $('#app');
  app.innerHTML = '<div class="loading">Yükleniyor…</div>';
  window.scrollTo(0, 0);
  try {
    await loadStock();   // her ekranda güncel stok (başka cihazlardan girilenler dahil)
    await r.fn(app, rest.map(decodeURIComponent));
  } catch (e) {
    app.innerHTML = `<div class="card"><b class="warn">Hata:</b> ${esc(e.message)}<div style="margin-top:10px"><button class="btn" onclick="location.reload()">Yenile</button></div></div>`;
  }
}
window.addEventListener('hashchange', render);

async function start() {
  $('#back').onclick = () => { if (history.length > 1 && location.hash) history.back(); else location.hash = '#/'; };
  $('#userBtn').onclick = chooseUser;
  $('#userName').textContent = S.user || 'Seç';
  try {
    await loadBoot();
  } catch (e) {
    $('#app').innerHTML = `<div class="card warn">${esc(e.message)}</div>`;
    return;
  }
  render();
  if (!S.user) setTimeout(chooseUser, 300);
}
document.addEventListener('DOMContentLoaded', start);
