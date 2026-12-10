/* MAGLY STOK – ekranlar */
'use strict';

/* ======================================================= ANA SAYFA */
route('', '', async (app) => {
  const h = await api('/api/home');
  const c = (t) => h.by_type[t] ? `<span class="badge">bugün ${h.by_type[t]}</span>` : '';
  const tile = (href, cls, ic, t, s, badge = '') => `<a class="tile ${cls}" href="${href}"><div class="ic">${ic}</div><div><div class="t">${t}</div><div class="s">${s}</div>${badge}</div></a>`;
  const urls = S.ips.map((ip) => `http://${ip}:${S.port}`);
  app.innerHTML = `
    <div class="section-title">Depo hareketleri</div>
    <div class="tiles">
      ${tile('#/giris', 'green', '📥', 'Mal Girişi', 'Tedarikçiden gelen, iade', c('GIRIS'))}
      ${tile('#/cikis', 'red', '📤', 'Mal Çıkışı', 'Sevkiyat, fire, numune', c('CIKIS'))}
      ${tile('#/transfer', 'blue', '🔁', 'Depo Transferi', 'Bir depodan diğerine', c('TRANSFER'))}
    </div>
    <div class="section-title">Üretim</div>
    <div class="tiles">
      ${tile('#/enjeksiyon', 'orange', '🏭', 'Enjeksiyon Üretimi', 'Makine · vardiya · adet', c('ENJ'))}
      ${tile('#/fason-gonder', 'purple', '🚚', 'Fasona Gönder', 'Kapak + gövde + mıknatıs', c('FSN_GIDEN'))}
      ${tile('#/fason-al', 'purple2', '📦', 'Fasondan Teslim Al', 'Mıknatıslı parça dönüşü', c('FSN_GELEN'))}
      ${tile('#/sonik', 'teal', '🔊', 'Ultrasonik', 'Mıknatıslı → ultrasonikli', c('SONIK'))}
      ${tile('#/paketleme', 'brown', '🎁', 'Paketleme', 'Mamul / poşet / montaj', c('PAKET'))}
    </div>
    <div class="section-title">Bilgi</div>
    <div class="tiles">
      ${tile('#/stok', 'navy', '📊', 'Stok Durumu', 'Hangi depoda ne var', h.negatives ? `<span class="badge">⚠ ${h.negatives} eksi stok</span>` : '')}
      ${tile('#/fason', 'purple', '🤝', 'Fason Durumu', 'Kimde ne kadar var', `<span class="badge">${fmt(h.fason_total, 0)} adet fasonda</span>`)}
      ${tile('#/hareketler', 'gray', '🧾', 'Hareketler', 'Kim, ne zaman, nereden nereye')}
      ${tile('#/sayim', 'light', '🧮', 'Sayım', 'Depo sayımı / açılış stoğu', c('SAYIM'))}
      ${tile('#/ayarlar', 'light', '⚙️', 'Ayarlar', 'Kullanıcı, firma, makine')}
    </div>
    <div class="card live ${h.live && h.live.error ? 'warn' : ''}" style="margin-top:14px">
      <b>📗 Kayıt Excel'i</b> — her kayıtta ve iptalde kendini yeniler.
      <div class="hint" style="word-break:break-all">Bilgisayarda: <b>${esc(h.live ? h.live.path : '')}</b></div>
      <div class="hint">${h.live && h.live.at ? 'Son güncelleme: ' + esc(h.live.at.replace('T', ' ')) : 'Hazırlanıyor…'}${h.live && h.live.error ? `<br><b style="color:#b00020">⚠ ${esc(h.live.error)}</b>` : ''}</div>
      <div class="row" style="margin-top:8px"><a class="btn green" href="/x/kayitlar.xlsx">⭳ Tüm kayıtları Excel olarak indir</a></div>
    </div>
    <div class="section-title">Son kayıtlar</div>
    <div id="recent"></div>
    ${urls.length ? `<div class="card" style="margin-top:14px"><b>💻📱 Diğer bilgisayarlardan / telefondan açmak için</b> (aynı ağda) tarayıcıya yazın:<div style="font-size:20px;font-weight:800;margin-top:4px">${urls.map(esc).join('<br>')}</div>
      <div class="hint">Programı yalnızca bu bilgisayar çalıştırır. Diğer bilgisayarlara program kurmayın; bu adresi açmaları yeterli.</div>` : '<div class="card" style="margin-top:14px">'}
      <div class="row" style="margin-top:8px"><a class="btn" href="/kisayol.url">🖥️ Bu bilgisayarın masaüstüne kısayol indir</a></div>
      <div class="hint">İnen "MAGLY STOK" dosyasını masaüstüne sürükleyin. Çift tıklayınca program açılır.</div></div>`;
  docList($('#recent'), h.recent, { compact: true });
  if (!S.hasDocs) {
    $('#recent').innerHTML = `<div class="box-note">Henüz kayıt yok. Başlamak için önce <a href="#/sayim">Sayım</a> ekranından depolardaki mevcut stokları girin (açılış stoğu). Excel şablonuyla toplu da girebilirsiniz.</div>`;
  }
});

/* ======================================================= ORTAK */
function collect(editor, { needLines = true } = {}) {
  const ls = editor.lines();
  for (const l of ls) {
    if (!l.code) throw new Error('Bir satırda kalem seçilmemiş.');
    if (isNaN(l.qty) || l.qty <= 0) throw new Error(`${iname(l.code)}: miktarı doğru yazın.`);
  }
  if (needLines && !ls.length) throw new Error('En az bir kalem ekleyin.');
  return ls;
}
function partyList(kind) { return S.firms.filter((f) => f.kind === kind && f.active).map((f) => `<option value="${esc(f.name)}">`).join(''); }
function userList() { return S.users.filter((u) => u.active).map((u) => `<option value="${esc(u.name)}">`).join(''); }
function fail(e) { toast(e.message || e, 'err'); }

function firmPicker(host, { value, onPick, balances } = {}) {
  const st = { q: '' };
  const pick = (id) => { value = id; onPick(+id); closed(); };
  // seçimden sonra liste kapanır, yalnız seçili firma görünür
  const closed = () => {
    const f = firm(value);
    host.innerHTML = `<div class="picker"><div class="sel"><div class="nm" style="font-size:20px">${esc(f ? f.name : '')}${balances && balances[value] ? `<div class="cd">firmada ${fmt(balances[value], 0)} adet</div>` : ''}</div><span class="muted">değiştir ▾</span></div></div>`;
    $('.sel', host).onclick = open;
  };
  const open = () => {
    host.innerHTML = `<input type="search" placeholder="Firma ara…" style="margin-bottom:8px"><div class="fl"></div><button class="btn ghost small" style="margin-top:8px" id="newFirm">＋ Yeni fasoncu ekle</button>`;
    const draw = () => {
      let list = fasonFirms().filter((f) => norm(f.name).includes(norm(st.q)));
      if (balances) list.sort((a, b) => (balances[b.id] || 0) - (balances[a.id] || 0) || a.name.localeCompare(b.name, 'tr'));
      choices($('.fl', host), list.map((f) => [String(f.id), esc(f.name), balances ? (balances[f.id] ? `firmada ${fmt(balances[f.id], 0)}` : '—') : '']), String(value || ''), (v) => pick(+v), 'grid');
    };
    $('input', host).oninput = (e) => { st.q = e.target.value; draw(); };
    $('#newFirm', host).onclick = async () => {
      const n = await modal('Yeni fasoncu', '<div class="f"><label>Firma / kişi adı</label><input type="text" id="fn"></div>', [{ label: 'Vazgeç', value: null }, { label: 'Ekle', cls: 'primary', value: (m) => $('#fn', m).value.trim() }],
        (m) => $('#fn', m).focus());
      if (!n) return;
      try { await api('/api/firm', { name: n.toUpperCase(), kind: 'FASON' }); await loadBoot(); const f = fasonFirms().find((x) => x.name === n.toUpperCase()); if (f) pick(f.id); } catch (e) { fail(e); }
    };
    draw();
  };
  if (value && firm(value)) closed(); else open();
}

/* ======================================================= MAL GİRİŞİ */
route('giris', '📥 Mal Girişi', async (app) => {
  const st = { sub: 'Satınalma', depot: 'KRN', touched: false };
  app.innerHTML = `
    <div class="card"><div class="step">1 · Giriş türü</div><div id="sub"></div></div>
    <div class="card"><div class="step">2 · Kimden geldi</div><div class="row">
      <div class="f"><label id="pl">Tedarikçi</label><input type="text" id="party" list="pList" autocomplete="off"><datalist id="pList"></datalist></div>
      <div class="f"><label>İrsaliye / fatura no</label><input type="text" id="ref"></div>
      <div class="f" style="flex:0 1 180px"><label>Tarih</label><input type="date" id="date" value="${todayISO()}"></div></div></div>
    <div class="card"><div class="step">3 · Hangi depoya girdi</div><div id="dep"></div>
      <div class="hint">Hammadde (granül) önce <b>Karantina</b>'ya girer. Kalite onayından sonra <a href="#/transfer/KRN/HMD">Transfer</a> ile Hammadde Depo'ya alınır.</div></div>
    <div class="card"><div class="step">4 · Gelen kalemler</div><div id="lines"></div></div>
    <div class="card"><div class="f"><label>Not (isteğe bağlı)</label><textarea id="note"></textarea></div></div>
    <div class="save-bar"><button class="btn green" id="save">✔ GİRİŞİ KAYDET</button></div>`;
  const subs = [['Satınalma', '🛒 Satınalma', 'tedarikçiden'], ['İade', '↩ Müşteri iadesi', ''], ['Diğer giriş', '➕ Diğer giriş', 'bulunan, düzeltme…']];
  const setSub = (v) => {
    st.sub = v;
    $('#pl').textContent = v === 'Satınalma' ? 'Tedarikçi' : v === 'İade' ? 'Müşteri' : 'Kimden (isteğe bağlı)';
    $('#pList').innerHTML = partyList(v === 'İade' ? 'MUSTERI' : 'TEDARIKCI');
  };
  choices($('#sub'), subs, st.sub, setSub);
  setSub(st.sub);
  const drawDep = () => choices($('#dep'), depotChoices(), st.depot, (v) => { st.depot = v; st.touched = true; ed.refresh(); }, 'grid');
  const ed = linesEditor($('#lines'), {
    filter: F.all, stockLoc: () => st.depot,
    onChange: () => {
      if (st.touched) return;
      const first = ed.lines().find((l) => l.code);
      if (first) { const it = item(first.code); const d = first.code.startsWith('301') ? 'KRN' : it.home; if (d && d !== st.depot) { st.depot = d; drawDep(); ed.refresh(); } }
    },
  });
  drawDep();
  $('#save').onclick = async () => {
    try {
      const ls = collect(ed);
      if (st.sub === 'Satınalma' && !$('#party').value.trim()) throw new Error('Tedarikçi adını yazın.');
      const r = await saveDoc({
        type: 'GIRIS', subtype: st.sub, date: $('#date').value, party: $('#party').value, ref: $('#ref').value, note: $('#note').value,
        lines: ls.map((l) => ({ code: l.code, qty: l.qty, src: null, dst: st.depot })),
      }, { title: `Giriş → ${esc(locName(st.depot))}` });
      if (r) { await loadBoot(); render(); }
    } catch (e) { fail(e); }
  };
});

/* ======================================================= MAL ÇIKIŞI */
route('cikis', '📤 Mal Çıkışı', async (app) => {
  const st = { sub: 'Satış / Sevkiyat', depot: 'MMD' };
  app.innerHTML = `
    <div class="card"><div class="step">1 · Çıkış türü</div><div id="sub"></div></div>
    <div class="card"><div class="step">2 · Kime / neden</div><div class="row">
      <div class="f"><label id="pl">Müşteri</label><input type="text" id="party" list="pList" autocomplete="off"><datalist id="pList">${partyList('MUSTERI')}</datalist></div>
      <div class="f"><label>İrsaliye / belge no</label><input type="text" id="ref"></div>
      <div class="f" style="flex:0 1 180px"><label>Tarih</label><input type="date" id="date" value="${todayISO()}"></div></div></div>
    <div class="card"><div class="step">3 · Hangi depodan çıktı</div><div id="dep"></div></div>
    <div class="card"><div class="step">4 · Çıkan kalemler</div><div id="lines"></div></div>
    <div class="card"><div class="f"><label>Not / açıklama</label><textarea id="note" placeholder="Fire ise nedeni…"></textarea></div></div>
    <div class="save-bar"><button class="btn red" id="save">✔ ÇIKIŞI KAYDET</button></div>`;
  const subs = [['Satış / Sevkiyat', '🚛 Satış / Sevkiyat', ''], ['Fire / Hurda', '🗑 Fire / Hurda', ''], ['Numune', '🎯 Numune', ''], ['Diğer çıkış', '➖ Diğer çıkış', '']];
  choices($('#sub'), subs, st.sub, (v) => { st.sub = v; $('#pl').textContent = v.startsWith('Satış') ? 'Müşteri' : 'Kime / kim için (isteğe bağlı)'; });
  const ed = linesEditor($('#lines'), { filter: F.all, stockLoc: () => st.depot, outgoing: true });
  choices($('#dep'), depotChoices(), st.depot, (v) => { st.depot = v; ed.refresh(); }, 'grid');
  $('#save').onclick = async () => {
    try {
      const ls = collect(ed);
      if (st.sub.startsWith('Satış') && !$('#party').value.trim()) throw new Error('Müşteri adını yazın.');
      if (st.sub.startsWith('Fire') && !$('#note').value.trim()) throw new Error('Fire nedenini not alanına yazın.');
      const r = await saveDoc({
        type: 'CIKIS', subtype: st.sub, date: $('#date').value, party: $('#party').value, ref: $('#ref').value, note: $('#note').value,
        lines: ls.map((l) => ({ code: l.code, qty: l.qty, src: st.depot, dst: null })),
      }, { title: `Çıkış ← ${esc(locName(st.depot))}` });
      if (r) { await loadBoot(); render(); }
    } catch (e) { fail(e); }
  };
});

/* ======================================================= TRANSFER */
route('transfer', '🔁 Depo Transferi', async (app, [from, to]) => {
  const st = { from: from || 'ENJ', to: to || 'FSN' };
  const presets = [['KRN', 'HMD', 'Kalite onayı: Karantina → Hammadde'], ['ENJ', 'FSN', 'Enjeksiyon → Fason depo'], ['FSN', 'MNT', 'Fason depo → Montaj'],
    ['MNT', 'SPP', 'Montaj → Sonik/Paketleme'], ['HMD', 'SPP', 'Ambalaj → Paketleme'], ['SPP', 'MMD', 'Paketleme → Mamul']];
  app.innerHTML = `
    <div class="card"><div class="step">Sık kullanılan</div><div class="chips" id="pre">${presets.map(([a, b, t], i) => `<button class="chip" data-i="${i}">${esc(t)}</button>`).join('')}</div></div>
    <div class="card"><div class="step">1 · Nereden</div><div id="from"></div></div>
    <div class="card"><div class="step">2 · Nereye</div><div id="to"></div></div>
    <div class="card"><div class="step">3 · Taşınan kalemler</div><div id="lines"></div>
      <div class="row" style="margin-top:8px"><div class="f" style="flex:0 1 180px"><label>Tarih</label><input type="date" id="date" value="${todayISO()}"></div>
      <div class="f"><label>Not</label><input type="text" id="note"></div></div></div>
    <div class="save-bar"><button class="btn primary" id="save">✔ TRANSFERİ KAYDET</button></div>`;
  const ed = linesEditor($('#lines'), { filter: F.all, stockLoc: () => st.from, outgoing: true });
  const draw = () => {
    choices($('#from'), depotChoices(), st.from, (v) => { st.from = v; ed.refresh(); }, 'grid');
    choices($('#to'), depotChoices(), st.to, (v) => { st.to = v; }, 'grid');
    $$('#pre .chip').forEach((c) => c.classList.toggle('on', presets[+c.dataset.i][0] === st.from && presets[+c.dataset.i][1] === st.to));
  };
  $$('#pre .chip').forEach((c) => c.onclick = () => { [st.from, st.to] = presets[+c.dataset.i]; draw(); ed.refresh(); });
  draw();
  $('#save').onclick = async () => {
    try {
      if (st.from === st.to) throw new Error('Nereden ve nereye aynı depo olamaz.');
      const ls = collect(ed);
      const r = await saveDoc({ type: 'TRANSFER', date: $('#date').value, note: $('#note').value, lines: ls.map((l) => ({ code: l.code, qty: l.qty, src: st.from, dst: st.to })) },
        { title: `${esc(locName(st.from))} → ${esc(locName(st.to))}` });
      if (r) render();
    } catch (e) { fail(e); }
  };
});

/* ======================================================= ÜRETİM (enjeksiyon / ultrasonik ortak) */
function consumptionOf(parts) {
  // parts: [{code, qty}] → {child: qty}
  const out = {};
  for (const p of parts) for (const [ch, q] of (S.bom[p.code] || [])) out[ch] = (out[ch] || 0) + q * p.qty;
  return out;
}
function consTable(host, cons, depFor, onDep) {
  const codes = Object.keys(cons);
  if (!codes.length) { host.innerHTML = '<div class="box-note">Bu kalemin ürün ağacında (BOM) alt malzeme tanımlı değil – stoktan bir şey düşülmeyecek.</div>'; return; }
  host.innerHTML = `<div class="tbl-wrap"><table class="t"><thead><tr><th>Düşülecek malzeme</th><th class="num">Miktar</th><th>Hangi depodan</th><th class="num">Depoda var</th></tr></thead><tbody>${codes.map((c) => {
    const d = depFor(c); const have = d ? stockAt(d, c) : 0;
    return `<tr><td class="nm">${esc(iname(c))}<div class="muted" style="font-size:12px">${c}</div></td><td class="num"><b>${fmt(cons[c])}</b> ${esc(unit(c))}</td><td><select data-c="${c}">${depotSelect(d, true)}</select></td><td class="num ${d && have < cons[c] ? 'neg' : ''}">${d ? fmt(have) : '—'}</td></tr>`;
  }).join('')}</tbody></table></div>`;
  $$('select', host).forEach((s) => s.onchange = () => onDep(s.dataset.c, s.value));
}

async function todayProduction(host, type, machine) {
  const r = await api(`/api/docs?type=${type}&from=${addDays(todayISO(), -1)}&limit=200`);
  if (!host.isConnected) return;
  const ds = r.docs.filter((d) => d.status === 'OK' && (!machine || d.machine === machine));
  host.innerHTML = ds.length ? '' : '<div class="muted">Bu makinede dün/bugün kayıt yok.</div>';
  if (ds.length) docList(host, ds, { compact: true });
}

function prodScreen(cfg) {
  return async (app, [preCode]) => {
    const sn = shiftNow();
    const mkey = 'ms_m_' + cfg.type;
    const machines = S.machines.filter((m) => m.process === cfg.proc && m.active);
    const st = { date: sn.date, shift: sn.shift, machine: localStorage.getItem(mkey) || '', code: preCode || '', dep: {}, partnerOn: true, dst: cfg.dst };
    app.innerHTML = `
      <div class="card"><div class="row"><div class="f" style="flex:0 1 190px"><label>Tarih</label><input type="date" id="date" value="${st.date}"></div><div class="f"><label>Vardiya</label><div id="shift"></div></div></div></div>
      ${machines.length ? `<div class="card"><div class="step">1 · Makine</div><div id="mach"></div></div>` : ''}
      <div class="card"><div class="step">2 · ${cfg.partLabel}</div><div id="recent" class="chips" style="margin-bottom:8px"></div><div id="part"></div><div id="partInfo" class="hint"></div></div>
      <div class="card"><div class="step">3 · Adet</div><div class="row">
        <div class="f"><label>✔ Sağlam adet</label><input type="text" inputmode="decimal" class="big" id="good" placeholder="0"></div>
        <div class="f"><label>✖ Fire adet</label><input type="text" inputmode="decimal" class="big" id="fire" placeholder="0"></div></div>
        <div id="partner"></div></div>
      <div class="card"><details id="consBox" open><summary>${cfg.consLabel}</summary><div id="cons" style="margin-top:8px"></div></details>
        <div class="row" style="margin-top:10px"><div class="f"><label>Üretilen hangi depoya girsin</label><select id="dst">${depotSelect(st.dst)}</select></div>
        <div class="f"><label>Operatör</label><input type="text" id="op" list="uList" value="${esc(S.user)}"><datalist id="uList">${userList()}</datalist></div></div>
        <div class="f" style="margin-top:10px"><label>Not / lot no</label><input type="text" id="note"></div></div>
      <div class="save-bar"><button class="btn ${cfg.btn}" id="save">✔ ÜRETİMİ KAYDET</button></div>
      <div class="section-title">Bu makinede son kayıtlar</div><div id="today"></div>`;
    choices($('#shift'), SHIFTS, st.shift, (v) => { st.shift = v; });
    $('#date').onchange = (e) => { st.date = e.target.value; };
    $('#dst').onchange = (e) => { st.dst = e.target.value; };
    const qty = () => ({ good: parseNum($('#good').value) || 0, fire: parseNum($('#fire').value) || 0 });
    const partnerOf = (c) => cfg.partner && item(c) && item(c).partner && item(item(c).partner) ? item(c).partner : null;
    const parts = () => {
      const { good, fire } = qty();
      if (!st.code) return [];
      const ps = [{ code: st.code, qty: good + fire }];
      const p = partnerOf(st.code);
      if (p && st.partnerOn) ps.push({ code: p, qty: (parseNum(($('#pq') || {}).value) || 0) + fire });
      return ps;
    };
    const depFor = (c) => (c in st.dep ? st.dep[c] : cfg.consDepot(c));
    const update = () => {
      const p = partnerOf(st.code);
      const ph = $('#partner');
      if (p) {
        if (!$('#pq')) {
          ph.innerHTML = `<div class="box-note" style="margin-top:10px"><label style="display:flex;gap:8px;align-items:center;font-weight:700"><input type="checkbox" id="pon" ${st.partnerOn ? 'checked' : ''} style="width:22px;height:22px"> Aynı kalıptan çıkan eş parça da stoğa girsin</label>
            <div style="margin:6px 0 4px"><b id="pn"></b></div><input type="text" inputmode="decimal" id="pq" placeholder="adet"><div class="hint">Varsayılan: sağlam adet kadar.</div></div>`;
          $('#pon').onchange = (e) => { st.partnerOn = e.target.checked; update(); };
          $('#pq').oninput = () => { $('#pq').dataset.touched = 1; update(); };
        }
        $('#pn').textContent = iname(p);
        if (!$('#pq').dataset.touched) $('#pq').value = $('#good').value;
      } else ph.innerHTML = '';
      consTable($('#cons'), consumptionOf(parts()), depFor, (c, v) => { st.dep[c] = v; update(); });
      if (st.code && cfg.partInfo) $('#partInfo').innerHTML = cfg.partInfo(st.code);
    };
    const picker = itemPicker($('#part'), { filter: cfg.filter, value: st.code, display: cfg.display, onPick: (c) => { st.code = c; update(); $('#good').focus(); } });
    $('#good').oninput = update;
    $('#fire').oninput = update;
    const recentFor = async () => {
      const box = $('#recent');
      try {
        const r = await api(`/api/docs?type=${cfg.type}&from=${addDays(todayISO(), -30)}&limit=400`);
        const seen = [];
        for (const d of r.docs) if (d.status === 'OK' && (!st.machine || d.machine === st.machine)) for (const l of d.lines) if (l.role === 'ANA' && !seen.includes(l.code)) seen.push(l.code);
        box.innerHTML = seen.slice(0, 8).map((c) => `<button class="chip" data-c="${c}">${esc(cfg.display ? cfg.display(c) : iname(c))}</button>`).join('');
        $$('.chip', box).forEach((b) => b.onclick = () => { st.code = b.dataset.c; picker.set(st.code); update(); $('#good').focus(); });
      } catch (e) { box.innerHTML = ''; }
      todayProduction($('#today'), cfg.type, st.machine);
    };
    if (machines.length) {
      choices($('#mach'), machines.map((m) => [m.code, esc(m.code.replace(/^(ENJ|ULT)_/, '')), '']), st.machine, (v) => { st.machine = v; localStorage.setItem(mkey, v); recentFor(); }, 'grid');
    }
    update();
    recentFor();
    $('#save').onclick = async () => {
      try {
        if (machines.length && !st.machine) throw new Error('Makine seçin.');
        if (!st.code) throw new Error(cfg.partLabel + ' seçin.');
        const { good, fire } = qty();
        if (isNaN(good) || isNaN(fire) || good < 0 || fire < 0) throw new Error('Adetleri doğru yazın.');
        if (!good && !fire) throw new Error('Sağlam ya da fire adedi yazın.');
        const lines = [{ code: st.code, qty: good, fire, src: null, dst: st.dst, role: 'ANA' }];
        const p = partnerOf(st.code);
        if (p && st.partnerOn) { const pq = parseNum($('#pq').value) || 0; if (pq > 0) lines.push({ code: p, qty: pq, src: null, dst: st.dst, role: 'ES_PARCA' }); }
        const cons = consumptionOf(parts());
        for (const c in cons) { const d = depFor(c); if (d && cons[c] > 0) lines.push({ code: c, qty: Math.round(cons[c] * 1e6) / 1e6, src: d, dst: null, role: 'TUKETIM' }); }
        const r = await saveDoc({ type: cfg.type, date: st.date, shift: st.shift, machine: st.machine, operator: $('#op').value, note: $('#note').value, lines },
          { title: `${cfg.title}: ${esc(st.machine || '')}`, summary: `<div class="kv" style="margin-bottom:10px"><div>Tarih</div><div><b>${trDate(st.date)}</b> · ${esc(st.shift)}</div><div>Sağlam</div><div><b>${fmt(good)}</b></div><div>Fire</div><div><b>${fmt(fire)}</b></div></div>` });
        if (r) { $('#good').value = ''; $('#fire').value = ''; if ($('#pq')) { $('#pq').value = ''; delete $('#pq').dataset.touched; } update(); recentFor(); }
      } catch (e) { fail(e); }
    };
  };
}

route('enjeksiyon', '🏭 Enjeksiyon Üretimi', prodScreen({
  type: 'ENJ', proc: 'ENJ', title: 'Enjeksiyon', btn: 'orange', dst: 'ENJ', partner: true,
  partLabel: 'Üretilen parça', filter: F.injection, consLabel: 'Hammadde tüketimi (ürün ağacından otomatik)',
  consDepot: () => 'HMD',
}));
route('sonik', '🔊 Ultrasonik Üretimi', prodScreen({
  type: 'SONIK', proc: 'SONIK', title: 'Ultrasonik', btn: 'teal', dst: 'SPP', partner: false,
  partLabel: 'Ultrasonikli ürün', filter: F.sonic, display: shortName, consLabel: 'Kullanılan mıknatıslı parça (otomatik)',
  consDepot: (c) => (c.startsWith('205') ? 'MNT' : item(c) ? item(c).home : 'SPP'),
  partInfo: (c) => (S.bom[c] || []).map(([ch]) => `Montaj depoda mıknatıslı: <b>${fmt(stockAt('MNT', ch))}</b>`).join(' · '),
}));

/* ======================================================= PAKETLEME */
route('paketleme', '🎁 Paketleme / Montaj', async (app, [preCode]) => {
  const st = { code: preCode || '', dep: {}, qtyOv: {}, pack: 'HMD' };
  app.innerHTML = `
    <div class="card"><div class="row"><div class="f" style="flex:0 1 190px"><label>Tarih</label><input type="date" id="date" value="${todayISO()}"></div>
      <div class="f"><label>Vardiya</label><div id="shift"></div></div></div></div>
    <div class="card"><div class="step">1 · Paketlenen ürün</div><div id="part"></div><div class="hint">Mamul (kutu/set), poşetli boru seti veya montajlı teker.</div></div>
    <div class="card"><div class="step">2 · Kaç adet</div><div class="f"><input type="text" inputmode="decimal" class="big" id="qty" placeholder="0"></div></div>
    <div class="card"><div class="step">3 · Kullanılan malzemeler (ürün ağacından)</div>
      <div class="row" style="margin-bottom:8px"><div class="f"><label>Ambalaj / yardımcı malzeme hangi depodan</label><select id="pack">${depotSelect(st.pack, true)}</select></div>
      <div class="f"><label>Ürün hangi depoya girsin</label><select id="dst"></select></div></div>
      <div id="cons"></div><div class="hint">Gerekirse miktarı ya da depoyu satırda değiştirebilirsiniz.</div></div>
    <div class="card"><div class="row"><div class="f"><label>Paketleyen / operatör</label><input type="text" id="op" list="uList" value="${esc(S.user)}"><datalist id="uList">${userList()}</datalist></div>
      <div class="f"><label>Not</label><input type="text" id="note"></div></div></div>
    <div class="save-bar"><button class="btn brown" id="save">✔ PAKETLEMEYİ KAYDET</button></div>
    <div class="section-title">Dün / bugün paketlenenler</div><div id="today"></div>`;
  const sn = shiftNow();
  st.shift = sn.shift;
  choices($('#shift'), SHIFTS, st.shift, (v) => { st.shift = v; });
  const defDst = (c) => (c && c.startsWith('1') ? 'MMD' : 'SPP');
  const depFor = (c) => (c in st.dep ? st.dep[c] : c.startsWith('3') ? st.pack : (item(c) ? item(c).home : 'SPP'));
  const cons = () => {
    const q = parseNum($('#qty').value) || 0;
    const base = consumptionOf(st.code ? [{ code: st.code, qty: q }] : []);
    for (const c in st.qtyOv) if (c in base) base[c] = st.qtyOv[c];
    return base;
  };
  const draw = () => {
    $('#dst').innerHTML = depotSelect(st.dst || defDst(st.code));
    const cs = cons();
    const codes = Object.keys(cs);
    if (!st.code) { $('#cons').innerHTML = '<div class="muted">Önce ürünü seçin.</div>'; return; }
    if (!codes.length) { $('#cons').innerHTML = '<div class="box-note">Bu ürünün ürün ağacı (BOM) tanımlı değil – malzeme düşülmeyecek.</div>'; return; }
    $('#cons').innerHTML = `<div class="tbl-wrap"><table class="t"><thead><tr><th>Malzeme</th><th class="num">Miktar</th><th>Depo</th><th class="num">Depoda var</th></tr></thead><tbody>${codes.map((c) => {
      const d = depFor(c); const have = d ? stockAt(d, c) : 0;
      return `<tr><td class="nm">${esc(iname(c))}<div class="muted" style="font-size:12px">${c}</div></td><td class="num" style="width:130px"><input type="text" inputmode="decimal" data-q="${c}" value="${fmt(cs[c], 4)}" style="text-align:right"></td><td><select data-d="${c}">${depotSelect(d, true)}</select></td><td class="num ${d && have < cs[c] ? 'neg' : ''}">${d ? fmt(have) : '—'}</td></tr>`;
    }).join('')}</tbody></table></div>`;
    $$('[data-d]', $('#cons')).forEach((s) => s.onchange = () => { st.dep[s.dataset.d] = s.value; draw(); });
    $$('[data-q]', $('#cons')).forEach((i) => i.onchange = () => { st.qtyOv[i.dataset.q] = parseNum(i.value) || 0; draw(); });
  };
  itemPicker($('#part'), { filter: F.pack, value: st.code, onPick: (c) => { st.code = c; st.dst = null; st.qtyOv = {}; draw(); $('#qty').focus(); } });
  $('#qty').oninput = () => { st.qtyOv = {}; draw(); };
  $('#pack').onchange = (e) => { st.pack = e.target.value; for (const c in st.dep) if (c.startsWith('3')) delete st.dep[c]; draw(); };
  $('#dst').onchange = (e) => { st.dst = e.target.value; };
  draw();
  const loadToday = () => todayProduction($('#today'), 'PAKET', null);
  loadToday();
  $('#save').onclick = async () => {
    try {
      if (!st.code) throw new Error('Paketlenen ürünü seçin.');
      const q = parseNum($('#qty').value);
      if (!q || q <= 0) throw new Error('Adet yazın.');
      const dst = $('#dst').value;
      const lines = [{ code: st.code, qty: q, src: null, dst, role: 'ANA' }];
      const cs = cons();
      for (const c in cs) { const d = depFor(c); if (d && cs[c] > 0) lines.push({ code: c, qty: Math.round(cs[c] * 1e6) / 1e6, src: d, dst: null, role: 'TUKETIM' }); }
      const r = await saveDoc({ type: 'PAKET', date: $('#date').value, shift: st.shift, operator: $('#op').value, note: $('#note').value, lines }, { title: 'Paketleme' });
      if (r) { $('#qty').value = ''; st.qtyOv = {}; draw(); loadToday(); }
    } catch (e) { fail(e); }
  };
});

/* ======================================================= FASONA GÖNDER */
route('fason-gonder', '🚚 Fasona Gönder', async (app, [preFirm]) => {
  const st = { firm: preFirm ? +preFirm : null, plastic: 'FSN', magnet: 'HMD', other: 'HMD' };
  app.innerHTML = `
    <div class="card"><div class="step">1 · Hangi fasoncuya</div><div id="firms"></div></div>
    <div class="card"><div class="step">2 · Gönderilen ürünler (mıknatıs takılacak parça)</div><div id="lines"></div>
      <div class="hint">Adet = takım sayısı. Örn. "KARE KIRMIZI 12.000" → 12.000 kapak + 12.000 gövde (+ mıknatıslar) gider.</div></div>
    <div class="card"><div class="step">3 · Depodan düşülecekler (otomatik)</div>
      <div class="row" style="margin-bottom:8px">
        <div class="f"><label>Kapak / gövde hangi depodan</label><select id="pdep">${depotSelect(st.plastic)}</select></div>
        <div class="f"><label>Mıknatıs hangi depodan</label><select id="mdep">${depotSelect(st.magnet, true)}</select></div></div>
      <div id="cons"></div></div>
    <div class="card"><div class="row">
      <div class="f"><label>Form no</label><input type="text" id="ref" placeholder="Boş bırakılırsa otomatik verilir"></div>
      <div class="f" style="flex:0 1 180px"><label>Tarih</label><input type="date" id="date" value="${todayISO()}"></div>
      <div class="f"><label>Götüren / teslim eden</label><input type="text" id="party" value="${esc(S.user)}" list="uList"><datalist id="uList">${userList()}</datalist></div></div>
      <div class="f" style="margin-top:10px"><label>Not</label><input type="text" id="note"></div></div>
    <div class="save-bar"><button class="btn purple" id="save">✔ GÖNDERİMİ KAYDET</button></div>`;
  firmPicker($('#firms'), { value: st.firm, onPick: (id) => { st.firm = id; } });
  const depFor = (c) => (/^20[123]/.test(c) ? st.plastic : c.startsWith('302010') ? st.magnet : st.other);
  // mıknatıslı (205) ürün: bileşenleri gider, firmada mıknatıslı karşılığı bekler.
  // diğerleri (ör. AHŞAP TOP): kalemin kendisi deposundan firmaya gider, aynı kalem geri döner.
  const assembled = (c) => c.startsWith('205') && (S.bom[c] || []).length > 0;
  const ed = linesEditor($('#lines'), {
    filter: (it) => /^(205|203|20[6-9]|3)/.test(it.code), prefer: (it) => it.code.startsWith('205'), display: shortName, onChange: () => draw(),
    extraInfo: (c) => assembled(c)
      ? (S.bom[c] || []).filter(([ch]) => /^20[123]/.test(ch)).map(([ch]) => `${esc(iname(ch).replace(/\s*\(PLASTİK\)\s*/, ' '))}: ${esc(st.plastic)}'da <b>${fmt(stockAt(st.plastic, ch))}</b>`).join(' · ') + (totalFason(c) ? ` · fasoncularda <b>${fmt(totalFason(c))}</b>` : '')
      : `Kendisi gider: ${esc(locName(item(c).home))}'da <b>${fmt(stockAt(item(c).home, c))}</b>`,
  });
  const parts = () => ed.lines().filter((l) => l.code && l.qty > 0 && assembled(l.code)).map((l) => ({ code: l.code, qty: l.qty }));
  const draw = () => { if (!parts().length) { $('#cons').innerHTML = '<div class="muted">Ürün ve adet yazınca kapak, gövde ve mıknatıs miktarları burada hesaplanır.</div>'; return; } consTable($('#cons'), consumptionOf(parts()), depFor, () => {}); };
  $('#pdep').onchange = (e) => { st.plastic = e.target.value; ed.refresh(); draw(); };
  $('#mdep').onchange = (e) => { st.magnet = e.target.value; draw(); };
  $('#cons').addEventListener('change', (e) => { /* tek tek depo değişimi: */ if (e.target.dataset.c) { const c = e.target.dataset.c; if (/^20[123]/.test(c)) st.plastic = e.target.value; else if (c.startsWith('302010')) st.magnet = e.target.value; else st.other = e.target.value; $('#pdep').value = st.plastic; $('#mdep').value = st.magnet; draw(); } });
  draw();
  $('#save').onclick = async () => {
    try {
      if (!st.firm) throw new Error('Fasoncu seçin.');
      const ls = collect(ed);
      const lines = ls.map((l) => ({ code: l.code, qty: l.qty, src: assembled(l.code) ? null : item(l.code).home, dst: 'F:' + st.firm, role: 'ANA' }));
      const cons = consumptionOf(ls.filter((l) => assembled(l.code)));
      for (const c in cons) { const d = depFor(c); if (d && cons[c] > 0) lines.push({ code: c, qty: Math.round(cons[c] * 1e6) / 1e6, src: d, dst: null, role: 'TUKETIM' }); }
      const r = await saveDoc({ type: 'FSN_GIDEN', firm_id: st.firm, date: $('#date').value, ref: $('#ref').value, party: $('#party').value, note: $('#note').value, lines },
        { title: `Fasona gönderim → ${esc(firm(st.firm).name)}` });
      if (r) { ed.clear(); $('#ref').value = ''; draw(); }
    } catch (e) { fail(e); }
  };
});

/* ======================================================= FASONDAN TESLİM AL */
route('fason-al', '📦 Fasondan Teslim Al', async (app, [preFirm]) => {
  const fs = await api('/api/fason');
  const bal = {};
  const byFirm = {};
  for (const f of fs.firms) { bal[f.id] = f.bal; byFirm[f.id] = f; }
  const st = { firm: preFirm ? +preFirm : null, dst: 'MNT' };
  app.innerHTML = `
    <div class="card"><div class="step">1 · Hangi fasoncudan</div><div id="firms"></div></div>
    <div class="card"><div class="step">2 · Gelen ürünler</div><div id="open"><div class="muted">Önce fasoncuyu seçin.</div></div>
      <details style="margin-top:10px"><summary>＋ Listede olmayan ürün geldi</summary><div id="extra" style="margin-top:8px"></div></details></div>
    <div class="card"><div class="step">3 · Nereye alındı</div><div id="dst"></div>
      <div class="row" style="margin-top:10px">
        <div class="f"><label>Form / irsaliye no</label><input type="text" id="ref"></div>
        <div class="f" style="flex:0 1 180px"><label>Tarih</label><input type="date" id="date" value="${todayISO()}"></div>
        <div class="f"><label>Getiren</label><input type="text" id="party"></div></div>
      <div class="f" style="margin-top:10px"><label>Not</label><input type="text" id="note"></div></div>
    <div class="save-bar"><button class="btn purple" id="save">✔ TESLİM ALMAYI KAYDET</button></div>`;
  choices($('#dst'), depotChoices(), st.dst, (v) => { st.dst = v; }, 'grid');
  const extra = linesEditor($('#extra'), { filter: (it) => /^(205|203|20[6-9]|3)/.test(it.code), prefer: (it) => it.code.startsWith('205'), display: shortName });
  const drawOpen = () => {
    const f = byFirm[st.firm];
    const rows = f ? f.rows.filter((r) => r.bal > 0.0001) : [];
    if (!st.firm) return;
    if (!rows.length) { $('#open').innerHTML = '<div class="box-note">Bu fasoncuda kayıtlı bekleyen ürün yok. Gelen ürünü aşağıdan "Listede olmayan ürün" ile ekleyin.</div>'; return; }
    $('#open').innerHTML = `<div class="tbl-wrap"><table class="t"><thead><tr><th>Ürün</th><th class="num">Firmada</th><th class="num">Gelen</th><th></th><th class="num">Fire / eksik</th></tr></thead><tbody>${rows.map((r) =>
      `<tr><td class="nm"><b>${esc(shortName(r.code))}</b><div class="muted" style="font-size:12px">${r.code}${r.oldest_days != null ? ` · ${r.oldest_days} gündür` : ''}</div></td><td class="num"><b>${fmt(r.bal)}</b></td>
       <td style="width:140px"><input type="text" inputmode="decimal" data-g="${r.code}" style="text-align:right;font-weight:700"></td>
       <td><button class="btn small" data-all="${r.code}" data-b="${r.bal}">Tamamı</button></td>
       <td style="width:120px"><input type="text" inputmode="decimal" data-f="${r.code}" style="text-align:right" placeholder="—"></td></tr>`).join('')}</tbody></table></div>
      <div class="hint">"Fire / eksik": fasoncunun kırdığı / kaybettiği ve artık gelmeyecek adet. Firmadaki bakiyeden düşer, depoya girmez.</div>`;
    $$('[data-all]').forEach((b) => b.onclick = () => { $(`[data-g="${b.dataset.all}"]`).value = fmt(+b.dataset.b); });
  };
  firmPicker($('#firms'), { value: st.firm, balances: bal, onPick: (id) => { st.firm = id; drawOpen(); $('#open').scrollIntoView({ behavior: 'smooth', block: 'start' }); } });
  drawOpen();
  $('#save').onclick = async () => {
    try {
      if (!st.firm) throw new Error('Fasoncu seçin.');
      const loc = 'F:' + st.firm;
      const lines = [];
      for (const i of $$('[data-g]')) { const q = parseNum(i.value); if (i.value.trim() && (isNaN(q) || q < 0)) throw new Error('Gelen adedi hatalı'); if (q > 0) lines.push({ code: i.dataset.g, qty: q, src: loc, dst: st.dst, role: 'ANA' }); }
      for (const l of collect(extra, { needLines: false })) lines.push({ code: l.code, qty: l.qty, src: loc, dst: st.dst, role: 'ANA' });
      for (const i of $$('[data-f]')) { const q = parseNum(i.value); if (q > 0) lines.push({ code: i.dataset.f, qty: q, src: loc, dst: null, role: 'FIRE' }); }
      if (!lines.length) throw new Error('Gelen adet yazın.');
      const r = await saveDoc({ type: 'FSN_GELEN', firm_id: st.firm, date: $('#date').value, ref: $('#ref').value, party: $('#party').value, note: $('#note').value, lines },
        { title: `Fasondan teslim alma ← ${esc(firm(st.firm).name)}` });
      if (r) render();
    } catch (e) { fail(e); }
  };
});

/* ======================================================= STOK DURUMU */
route('stok', '📊 Stok Durumu', async (app) => {
  await loadStock();
  const st = JSON.parse(sessionStorage.getItem('ms_stok_f') || '{}');
  st.q = st.q || ''; st.g = st.g || ''; st.d = st.d || ''; st.zero = !!st.zero; st.neg = !!st.neg;
  const deps = activeDepots();
  app.innerHTML = `
    <div class="card">
      <div class="row"><div class="f"><input type="search" id="q" placeholder="Ara: kod, ad, renk… (ör. kare mavi)" value="${esc(st.q)}"></div>
        <a class="btn" href="/x/stok.xlsx">⭳ Excel</a></div>
      <div class="chips" id="grp" style="margin-top:10px"></div>
      <div class="chips" id="dep" style="margin-top:8px"></div>
      <div class="chips" style="margin-top:8px"><button class="chip ${st.zero ? 'on' : ''}" id="zero">Stoğu olmayanları da göster</button><button class="chip ${st.neg ? 'on' : ''}" id="neg">⚠ Yalnız eksi stoklar</button></div>
    </div>
    <div id="cnt" class="muted" style="margin:0 4px 6px"></div>
    <div id="list"></div>`;
  const save = () => sessionStorage.setItem('ms_stok_f', JSON.stringify(st));
  const drawChips = () => {
    $('#grp').innerHTML = GROUPS.map(([k, l]) => `<button class="chip ${st.g === k ? 'on' : ''}" data-g="${k}">${esc(l)}</button>`).join('');
    $('#dep').innerHTML = [['', 'Tüm depolar']].concat(deps.map((d) => [d.code, d.name])).concat([['F', 'Fasoncular']]).map(([k, l]) => `<button class="chip ${st.d === k ? 'on' : ''}" data-d="${k}">${esc(l)}</button>`).join('');
    $$('#grp .chip').forEach((b) => b.onclick = () => { st.g = b.dataset.g; drawChips(); draw(); });
    $$('#dep .chip').forEach((b) => b.onclick = () => { st.d = b.dataset.d; drawChips(); draw(); });
  };
  const draw = () => {
    save();
    const gf = (GROUPS.find((g) => g[0] === st.g) || GROUPS[0])[2];
    const words = norm(st.q).split(/\s+/).filter(Boolean);
    const rows = [];
    for (const it of S.itemList) {
      if (!gf(it) || !words.every((w) => it.key.includes(w))) continue;
      const s = S.stock[it.code] || {};
      const fas = totalFason(it.code);
      const tot = totalDepots(it.code);
      const v = st.d === '' ? tot : st.d === 'F' ? fas : (s[st.d] || 0);
      const anyNeg = deps.some((d) => (s[d.code] || 0) < -1e-6);
      if (st.neg ? !anyNeg : (!st.zero && Math.abs(v) < 1e-9 && !(st.d === '' && fas))) continue;
      rows.push({ it, s, fas, tot, v });
    }
    $('#cnt').textContent = `${rows.length} kalem`;
    const show = rows.slice(0, 800);
    const cell = (q) => q ? `<span class="${q < 0 ? 'neg' : ''}">${fmt(q)}</span>` : '<span class="muted">·</span>';
    const one = st.d && st.d !== 'F' ? deps.filter((d) => d.code === st.d) : deps;
    $('#list').innerHTML = `
      <div class="tbl-wrap desk-only"><table class="t"><thead><tr><th>Kod</th><th>Kalem</th><th>Birim</th>${one.map((d) => `<th class="num" title="${esc(d.name)}">${esc(d.code)}</th>`).join('')}<th class="num">Fasonda</th><th class="num">TOPLAM</th></tr></thead>
      <tbody>${show.map((r) => `<tr class="click" data-c="${r.it.code}"><td>${r.it.code}</td><td class="nm">${esc(r.it.name)}</td><td>${esc(r.it.unit)}</td>${one.map((d) => `<td class="num">${cell(r.s[d.code] || 0)}</td>`).join('')}<td class="num">${cell(r.fas)}</td><td class="num"><b>${cell(r.tot)}</b></td></tr>`).join('')}</tbody></table></div>
      <div class="mobile-only">${show.map((r) => `<div class="card click" data-c="${r.it.code}" style="margin-bottom:8px;padding:10px 12px"><div style="display:flex;gap:8px"><div style="flex:1"><b>${esc(r.it.name)}</b><div class="muted" style="font-size:12px">${r.it.code}</div></div><div class="num" style="font-size:20px;font-weight:800">${cell(r.v)}<div class="muted" style="font-size:11px;font-weight:400">${esc(r.it.unit)}</div></div></div>
        <div class="chips" style="margin-top:6px">${deps.filter((d) => r.s[d.code]).map((d) => `<span class="tag">${d.code}: ${fmt(r.s[d.code])}</span>`).join('')}${r.fas ? `<span class="tag">Fason: ${fmt(r.fas)}</span>` : ''}</div></div>`).join('')}</div>
      ${rows.length > 800 ? '<div class="muted">İlk 800 kalem gösteriliyor, aramayı daraltın.</div>' : ''}
      ${!rows.length ? '<div class="card muted">Bu filtrede stok yok.</div>' : ''}`;
    $$('[data-c]', $('#list')).forEach((r) => r.onclick = () => { location.hash = '#/kalem/' + r.dataset.c; });
  };
  let t;
  $('#q').oninput = (e) => { st.q = e.target.value; clearTimeout(t); t = setTimeout(draw, 150); };
  $('#zero').onclick = (e) => { st.zero = !st.zero; e.target.classList.toggle('on', st.zero); draw(); };
  $('#neg').onclick = (e) => { st.neg = !st.neg; e.target.classList.toggle('on', st.neg); draw(); };
  drawChips();
  draw();
});

/* ======================================================= KALEM KARTI */
route('kalem', '📄 Kalem', async (app, [code]) => {
  const r = await api('/api/item?code=' + encodeURIComponent(code));
  const it = r.item;
  $('#title').textContent = it.name;
  const deps = activeDepots();
  const tot = deps.reduce((a, d) => a + (r.stock[d.code] || 0), 0);
  const fasLocs = Object.keys(r.stock).filter((k) => k.startsWith('F:'));
  const sign = (m) => (m.dst && !m.src ? '+' : !m.dst && m.src ? '−' : '⇄');
  app.innerHTML = `
    <div class="card"><div style="font-size:20px;font-weight:800">${esc(it.name)}</div><div class="muted">${it.code} · ${esc(it.grp || '')} · ${esc(it.type || '')} · birim: ${esc(it.unit || '')} · varsayılan depo: ${esc(locName(it.home))}</div></div>
    <div class="stats">
      <div class="stat"><div class="v">${fmt(tot)}</div><div class="l">TOPLAM (depolar)</div></div>
      ${deps.map((d) => `<div class="stat ${(r.stock[d.code] || 0) < 0 ? 'alert' : ''}"><div class="v">${fmt(r.stock[d.code] || 0)}</div><div class="l">${esc(d.name)}</div></div>`).join('')}
      ${fasLocs.length ? `<div class="stat"><div class="v">${fmt(fasLocs.reduce((a, k) => a + r.stock[k], 0))}</div><div class="l">Fasoncularda (${fasLocs.length} firma)</div></div>` : ''}
    </div>
    <div class="row" style="margin:12px 0"><a class="btn green small" href="#/giris">📥 Giriş</a><a class="btn red small" href="#/cikis">📤 Çıkış</a><a class="btn primary small" href="#/transfer">🔁 Transfer</a>
      ${/^20[123]/.test(it.code) ? `<a class="btn orange small" href="#/enjeksiyon/${it.code}">🏭 Üretim gir</a>` : ''}${it.code.startsWith('204') ? `<a class="btn teal small" href="#/sonik/${it.code}">🔊 Sonik gir</a>` : ''}${/^(1|20[6-9])/.test(it.code) ? `<a class="btn brown small" href="#/paketleme/${it.code}">🎁 Paketle</a>` : ''}</div>
    ${fasLocs.length ? `<div class="card"><h3>Hangi fasoncuda</h3>${fasLocs.sort((a, b) => r.stock[b] - r.stock[a]).map((k) => `<div style="display:flex;padding:4px 0;border-bottom:1px solid #eef1f4"><a href="#/fason-firma/${k.slice(2)}">${esc(locName(k, true))}</a><b style="margin-left:auto">${fmt(r.stock[k])}</b></div>`).join('')}</div>` : ''}
    ${r.children.length ? `<details class="card"><summary>İçindekiler (ürün ağacı) – ${r.children.length} kalem</summary>${r.children.map((c) => `<div style="display:flex;padding:3px 0"><a href="#/kalem/${c.code}">${esc(c.name || c.code)}</a><span style="margin-left:auto">${fmt(c.qty, 5)} ${esc(c.unit || '')}</span></div>`).join('')}</details>` : ''}
    ${r.used_in.length ? `<details class="card"><summary>Kullanıldığı ürünler – ${r.used_in.length}</summary>${r.used_in.map((c) => `<div style="display:flex;padding:3px 0"><a href="#/kalem/${c.code}">${esc(c.name || c.code)}</a><span style="margin-left:auto">× ${fmt(c.qty, 5)}</span></div>`).join('')}</details>` : ''}
    <div class="section-title">Hareket geçmişi (son 500)</div>
    <div class="tbl-wrap"><table class="t"><thead><tr><th>Tarih</th><th>Belge</th><th>İşlem</th><th>Nereden → Nereye</th><th class="num">Miktar</th><th>Kim</th></tr></thead><tbody>
    ${r.moves.map((m) => `<tr style="${m.status !== 'OK' ? 'text-decoration:line-through;opacity:.5' : ''}"><td>${trDate(m.date)}<div class="muted" style="font-size:12px">${trTime(m.created_at)}</div></td><td><a href="#/hareketler/no/${encodeURIComponent(m.no)}">${esc(m.no)}</a></td>
      <td>${esc(S.docTypes[m.type] || m.type)}${m.subtype ? ' · ' + esc(m.subtype) : ''}${m.role === 'TUKETIM' ? ' <span class="tag">tüketim</span>' : m.role === 'FIRE' ? ' <span class="tag">fire</span>' : ''}<div class="muted" style="font-size:12px">${esc([m.firm, m.party, m.machine, m.ref].filter(Boolean).join(' · '))}</div></td>
      <td class="flow">${m.src ? `<b>${esc(locName(m.src, true))}</b>` : 'dışarıdan'} → ${m.dst ? `<b>${esc(locName(m.dst, true))}</b>` : (m.role === 'TUKETIM' ? 'tüketim' : 'dışarı')}</td>
      <td class="num"><b>${sign(m)} ${fmt(m.qty)}</b>${m.fire ? `<div class="muted">fire ${fmt(m.fire)}</div>` : ''}</td><td>${esc(m.user)}${m.operator && m.operator !== m.user ? `<div class="muted" style="font-size:12px">op: ${esc(m.operator)}</div>` : ''}</td></tr>`).join('') || '<tr><td colspan="6" class="muted">Hareket yok</td></tr>'}
    </tbody></table></div>`;
});

/* ======================================================= FASON DURUMU */
route('fason', '🤝 Fason Durumu', async (app) => {
  const r = await api('/api/fason');
  const st = { all: false, q: '' };
  const total = r.firms.reduce((a, f) => a + Math.max(0, f.bal), 0);
  const withBal = r.firms.filter((f) => f.bal > 0.5);
  const late = withBal.filter((f) => f.oldest_days > 30);
  app.innerHTML = `
    <div class="stats">
      <div class="stat"><div class="v">${fmt(total, 0)}</div><div class="l">Fasoncularda bekleyen (adet)</div></div>
      <div class="stat"><div class="v">${withBal.length}</div><div class="l">Bakiyesi olan fasoncu</div></div>
      <div class="stat ${late.length ? 'alert' : ''}"><div class="v">${late.length}</div><div class="l">30 günden eski açığı olan</div></div>
    </div>
    <div class="row" style="margin:12px 0"><a class="btn purple" href="#/fason-gonder">🚚 Fasona Gönder</a><a class="btn purple" style="background:#5b2d91" href="#/fason-al">📦 Teslim Al</a><a class="btn" href="/x/fason.xlsx">⭳ Excel</a><a class="btn" href="#/fason-acilis">🧾 Açılış bakiyesi gir</a></div>
    <div class="card"><div class="row"><div class="f"><input type="search" id="q" placeholder="Fasoncu ara…"></div><button class="chip" id="all">Bakiyesi olmayanları da göster</button></div></div>
    <div class="firms" id="firms"></div>
    <div class="section-title">Ürün bazında: hangi ürün kimde</div><div id="byProd"></div>`;
  const draw = () => {
    const list = r.firms.filter((f) => (st.all || f.bal > 0.5) && norm(f.name).includes(norm(st.q)));
    $('#firms').innerHTML = list.map((f) => `<div class="firm ${f.oldest_days > 30 ? 'late' : ''}" data-id="${f.id}"><div class="n">${esc(f.name)}</div><div class="b">${fmt(f.bal, 0)}</div>
      <div class="m">${f.rows.filter((x) => x.bal > 0.5).length} üründe bakiye${f.oldest_days != null ? ` · en eski <b>${f.oldest_days} gün</b>` : ''}${f.undated > 0.5 ? ` · ${fmt(f.undated, 0)} tarihsiz açılış` : ''}</div>
      <div class="m">${f.forms.filter((x) => x.status !== 'KAPANDI').length} açık form</div></div>`).join('') || '<div class="muted">Kayıt yok.</div>';
    $$('.firm').forEach((c) => c.onclick = () => { location.hash = '#/fason-firma/' + c.dataset.id; });
  };
  const prod = {};
  for (const f of r.firms) for (const x of f.rows) if (x.bal > 0.5) (prod[x.code] = prod[x.code] || []).push([f, x.bal]);
  $('#byProd').innerHTML = `<div class="tbl-wrap"><table class="t"><thead><tr><th>Ürün</th><th class="num">Toplam fasonda</th><th>Kimde</th></tr></thead><tbody>${Object.keys(prod).sort().map((c) => {
    const l = prod[c].sort((a, b) => b[1] - a[1]);
    return `<tr><td class="nm"><a href="#/kalem/${c}">${esc(shortName(c))}</a></td><td class="num"><b>${fmt(l.reduce((a, x) => a + x[1], 0), 0)}</b></td><td style="font-size:13px">${l.map(([f, q]) => `${esc(f.name)} <b>${fmt(q, 0)}</b>`).join(' · ')}</td></tr>`;
  }).join('')}</tbody></table></div>`;
  $('#q').oninput = (e) => { st.q = e.target.value; draw(); };
  $('#all').onclick = (e) => { st.all = !st.all; e.target.classList.toggle('on', st.all); draw(); };
  draw();
});

route('fason-firma', '🤝 Fasoncu', async (app, [id]) => {
  const r = await api('/api/fason');
  const f = r.firms.find((x) => x.id === +id) || { id: +id, name: (firm(id) || {}).name || '?', sent: 0, recv: 0, fire: 0, bal: 0, rows: [], forms: [] };
  $('#title').textContent = '🤝 ' + f.name;
  const openForms = f.forms.filter((x) => x.status !== 'KAPANDI');
  app.innerHTML = `
    <div class="stats">
      <div class="stat"><div class="v">${fmt(f.bal, 0)}</div><div class="l">Şu an firmada</div></div>
      <div class="stat"><div class="v">${fmt(f.sent, 0)}</div><div class="l">Toplam giden (açılış dahil)</div></div>
      <div class="stat"><div class="v">${fmt(f.recv, 0)}</div><div class="l">Toplam gelen</div></div>
      <div class="stat"><div class="v">${fmt(f.fire, 0)}</div><div class="l">Fire / düzeltme</div></div>
      <div class="stat ${f.oldest_days > 30 ? 'alert' : ''}"><div class="v">${f.oldest_days != null ? f.oldest_days + ' gün' : '—'}</div><div class="l">En eski açık gönderi</div></div>
    </div>
    <div class="row" style="margin:12px 0"><a class="btn purple" href="#/fason-gonder/${f.id}">🚚 Bu firmaya gönder</a><a class="btn purple" style="background:#5b2d91" href="#/fason-al/${f.id}">📦 Bu firmadan teslim al</a>
      <a class="btn" href="#/hareketler/firm/${f.id}">🧾 Tüm hareketleri</a><a class="btn" href="#/sayim/F:${f.id}">🧮 Firmada sayım / düzeltme</a><a class="btn" href="#/fason-acilis/${f.id}">🧾 Açılış bakiyesi ekle</a></div>
    <div class="section-title">Ürün bazında</div>
    <div class="tbl-wrap"><table class="t"><thead><tr><th>Ürün</th><th class="num">Giden</th><th class="num">Gelen</th><th class="num">Fire</th><th class="num">FİRMADA</th><th>En eski açık</th><th>Son giden / gelen</th></tr></thead><tbody>
      ${f.rows.map((x) => `<tr><td class="nm"><a href="#/kalem/${x.code}">${esc(shortName(x.code))}</a></td><td class="num">${fmt(x.sent, 0)}</td><td class="num">${fmt(x.recv, 0)}</td><td class="num">${fmt(x.fire, 0)}</td>
        <td class="num"><b class="${x.bal < 0 ? 'neg' : ''}">${fmt(x.bal, 0)}</b></td><td>${x.oldest ? `${trDate(x.oldest)} <span class="${x.oldest_days > 30 ? 'neg' : 'muted'}">(${x.oldest_days} gün)</span>` : '—'}${x.undated > 0.5 ? `<div class="muted" style="font-size:12px">${fmt(x.undated, 0)} adet tarihi bilinmeyen açılış</div>` : ''}</td><td class="muted">${trDate(x.last_sent)} / ${trDate(x.last_recv)}</td></tr>`).join('') || '<tr><td colspan="7" class="muted">Kayıt yok</td></tr>'}
    </tbody></table></div>
    <div class="section-title">Açık formlar (${openForms.length})</div>
    <div class="tbl-wrap"><table class="t"><thead><tr><th>Belge</th><th>Form no</th><th>Gönderim</th><th class="num">Giden</th><th class="num">Gelmeyen</th><th>Durum</th></tr></thead><tbody>
      ${openForms.map((x) => `<tr><td><a href="#/hareketler/no/${encodeURIComponent(x.no)}">${esc(x.no)}</a>${x.type === 'DEVIR' ? ' <span class="tag">açılış</span>' : ''}</td><td>${esc(x.ref || '')}</td><td>${x.date ? `${trDate(x.date)} <span class="${x.days > 30 ? 'neg' : 'muted'}">(${x.days} gün)</span>` : '<span class="muted">bilinmiyor</span>'}</td><td class="num">${fmt(x.sent, 0)}</td><td class="num"><b>${fmt(x.open, 0)}</b></td>
        <td><span class="tag ${x.status === 'AÇIK' ? 'open' : 'part'}">${x.status}</span></td></tr>`).join('') || '<tr><td colspan="6" class="muted">Açık form yok</td></tr>'}
    </tbody></table></div>
    <div class="hint">Gelenler, firmanın en eski açık gönderisinden düşülür (ilk giren ilk çıkar).</div>`;
});

/* ======================================================= FASON AÇILIŞ BAKİYESİ */
route('fason-acilis', '🧾 Fason Açılış Bakiyesi', async (app, [preFirm]) => {
  const pw = await adminPw();
  if (!pw) { app.innerHTML = '<div class="card">Bu ekran için yönetici şifresi gerekir. <a href="#/fason-acilis">Tekrar dene</a></div>'; return; }
  const fs = await api('/api/fason');
  const bal = {};
  for (const f of fs.firms) bal[f.id] = f.bal;
  const st = { firm: preFirm ? +preFirm : null };
  app.innerHTML = `
    <div class="box-note">Fasoncularda <b>şu an</b> bekleyen ürünleri buradan girin. Bu kayıt depodan bir şey düşmez, yalnızca fasoncunun bakiyesini açar.
      Sonra gelen teslimatlar bu bakiyeden düşülür (en eski gönderiden başlayarak).</div>
    <div class="card"><div class="step">A · Excel ile toplu giriş (bütün fasoncular tek dosyada)</div>
      <div class="row"><a class="btn green" href="/x/fason-acilis.xlsx">⭳ Boş şablonu indir</a>
        <label class="btn orange" style="cursor:pointer">⭱ Doldurulmuş şablonu yükle<input type="file" id="fo" accept=".xlsx" hidden></label></div>
      <div class="hint">Her satır: fasoncu + ürün + adet (+ biliyorsanız gönderim tarihi ve form no). Yüklerken önce kontrol edilir ve özet gösterilir. Onaylamadan kaydedilmez.</div>
      <div id="foRes"></div></div>
    <div class="section-title">B · Ya da tek tek fasoncu fasoncu girin</div>
    <div class="card"><div class="step">1 · Fasoncu</div><div id="firms"></div></div>
    <div class="card"><div class="step">2 · Firmada bekleyen ürünler</div><div id="lines"></div>
      <div class="hint">Mıknatıslı ürünü (205…) yazın. Adet = firmada bekleyen takım sayısı.</div></div>
    <div class="card"><div class="row">
      <div class="f" style="flex:0 1 220px"><label>Gönderim tarihi (biliyorsanız)</label><input type="date" id="date" max="${todayISO()}"></div>
      <div class="f"><label>Form no (biliyorsanız)</label><input type="text" id="ref"></div></div>
      <div class="hint">Tarih yazarsanız "kaç gündür firmada" hesaplanır. Bilmiyorsanız boş bırakın; ürün "tarihi bilinmeyen açılış" olarak görünür.
        Farklı tarihlerde gönderilmiş partiler varsa her tarihi ayrı kaydedin.</div>
      <div class="f" style="margin-top:10px"><label>Not</label><input type="text" id="note" placeholder="ör. Aralık sayımı – telefonla teyit edildi"></div></div>
    <div class="save-bar"><button class="btn purple" id="save">✔ AÇILIŞ BAKİYESİNİ KAYDET</button></div>`;
  firmPicker($('#firms'), { value: st.firm, balances: bal, onPick: (id) => { st.firm = id; } });
  const ed = linesEditor($('#lines'), {
    filter: (it) => /^(205|203|20[6-9])/.test(it.code), prefer: (it) => it.code.startsWith('205'), display: shortName,
    extraInfo: (c) => (st.firm && stockAt('F:' + st.firm, c) ? `bu firmada zaten <b>${fmt(stockAt('F:' + st.firm, c))}</b> kayıtlı` : ''),
  });
  $('#save').onclick = async () => {
    try {
      if (!st.firm) throw new Error('Fasoncu seçin.');
      const ls = collect(ed);
      if (!S.user) await chooseUser();
      if (!S.user) return;
      const d = $('#date').value;
      const ok = await modal(`Açılış bakiyesi → ${esc(firm(st.firm).name)}`, `${lineSummaryHtml(ls.map((l) => ({ code: l.code, qty: l.qty, dst: 'F:' + st.firm })))}
        <p>${d ? `Gönderim tarihi: <b>${trDate(d)}</b>` : '<b>Gönderim tarihi bilinmiyor</b> (bekleme günü hesaplanmaz)'}${$('#ref').value ? ` · Form: <b>${esc($('#ref').value)}</b>` : ''}</p>
        ${bal[st.firm] ? `<div class="box-note">Bu firmada zaten <b>${fmt(bal[st.firm], 0)}</b> adet kayıtlı. Yazdıklarınız <b>üstüne eklenir</b>.</div>` : ''}`,
      [{ label: 'Vazgeç', value: false }, { label: '✔ KAYDET', cls: 'green', value: true }]);
      if (!ok) return;
      const r = await api('/api/fason/opening', { pw, user: S.user, firm_id: st.firm, date: d, ref: $('#ref').value, note: $('#note').value, lines: ls.map((l) => ({ code: l.code, qty: l.qty })) });
      toast(`Kaydedildi: ${r.no}`, 'ok');
      await loadStock();
      const again = await modal('Kaydedildi ✔', `<div class="done"><div class="big">✅</div><div class="no">${esc(r.no)}</div><div class="muted">${esc(firm(st.firm).name)}</div></div>`,
        [{ label: 'Bu firmanın durumuna git', value: 'firm' }, { label: 'Sıradaki fasoncu', cls: 'primary', value: 'next' }]);
      if (again === 'firm') location.hash = '#/fason-firma/' + st.firm; else if (location.hash === '#/fason-acilis') render(); else location.hash = '#/fason-acilis';
    } catch (e) { fail(e); }
  };
  $('#fo').onchange = async (e) => {
    const file = e.target.files[0];
    e.target.value = '';
    if (!file) return;
    const buf = await file.arrayBuffer();
    const send = async (dry) => {
      const r = await fetch('/api/fason/opening-upload' + (dry ? '?dry=1' : ''), { method: 'POST', body: buf,
        headers: { 'X-Admin-Pw': encodeURIComponent(pw), 'X-User': encodeURIComponent(S.user || '') } });
      const j = await r.json();
      if (!r.ok) throw new Error(j.error);
      return j;
    };
    $('#foRes').innerHTML = '<div class="muted">Kontrol ediliyor…</div>';
    try {
      const j = await send(true);
      const tot = j.summary.reduce((a, x) => a + x.qty, 0);
      const already = j.summary.filter((x) => Math.abs(x.current) > 0.5);
      const table = `<div class="tbl-wrap"><table class="t"><thead><tr><th>Fasoncu</th><th class="num">Ürün</th><th class="num">Adet</th><th class="num">Tarihsiz</th><th class="num">Şu an kayıtlı</th></tr></thead><tbody>${j.summary.map((x) =>
        `<tr><td>${esc(x.firm)}</td><td class="num">${x.lines}</td><td class="num"><b>${fmt(x.qty, 0)}</b></td><td class="num">${x.undated ? fmt(x.undated, 0) : ''}</td><td class="num ${Math.abs(x.current) > 0.5 ? 'neg' : 'muted'}">${fmt(x.current, 0)}</td></tr>`).join('')}</tbody></table></div>`;
      $('#foRes').innerHTML = '';
      if (!S.user) await chooseUser();
      if (!S.user) return;
      const ok = await modal('Fason açılış bakiyeleri kaydedilsin mi?', `<p><b>${j.summary.length}</b> fasoncu, toplam <b>${fmt(tot, 0)}</b> adet.</p>${table}
        ${already.length ? `<div class="box-note" style="margin-top:8px"><b>⚠ ${already.length} fasoncuda zaten bakiye var.</b> Dosyadakiler onların <b>üstüne eklenir</b>. Baştan girmek istiyorsanız önce Ayarlar'dan "Fasonda bekleyenleri sıfırla" yapın.</div>` : ''}`,
      [{ label: 'Vazgeç', value: false }, { label: '✔ KAYDET', cls: 'green', value: true }]);
      if (!ok) return;
      const r = await send(false);
      $('#foRes').innerHTML = `<div class="box-note" style="margin-top:10px">✅ ${r.docs.length} açılış belgesi kaydedildi (${esc(r.docs[0])} … ${esc(r.docs[r.docs.length - 1])}). <a href="#/fason">Fason Durumu'na git</a></div>`;
      toast('Fason açılış bakiyeleri kaydedildi', 'ok');
      await loadStock();
    } catch (err) { $('#foRes').innerHTML = `<div class="warn" style="white-space:pre-line;margin-top:10px">${esc(err.message)}</div>`; }
  };
});

/* ======================================================= HAREKETLER */
function docSummary(d) {
  const main = d.lines.filter((l) => l.role !== 'TUKETIM');
  const cons = d.lines.filter((l) => l.role === 'TUKETIM');
  const fl = (l) => `<span class="flow">${l.src ? `<b>${esc(locName(l.src, true))}</b>` : 'dışarıdan'} → ${l.dst ? `<b>${esc(locName(l.dst, true))}</b>` : (l.role === 'FIRE' ? 'fire' : 'dışarı')}</span>`;
  return main.slice(0, 8).map((l) => `<div class="ln"><span>${esc(d.type.startsWith('FSN') ? shortName(l.code) : (l.name || iname(l.code)))}${l.role === 'ES_PARCA' ? ' <span class="tag">eş parça</span>' : ''}${l.role === 'FIRE' ? ' <span class="tag">fire</span>' : ''} ${fl(l)}${l.note ? ` <span class="muted">(${esc(l.note)})</span>` : ''}</span><span class="q">${fmt(l.qty)} ${esc(l.unit || '')}${l.fire ? ` <span class="muted">+${fmt(l.fire)} fire</span>` : ''}</span></div>`).join('')
    + (main.length > 8 ? `<div class="muted">… ${main.length - 8} satır daha</div>` : '')
    + (cons.length ? `<details><summary class="muted" style="font-weight:600;font-size:13px">Düşülen malzeme: ${cons.length} kalem</summary>${cons.map((l) => `<div class="ln"><span>${esc(l.name || iname(l.code))} ${fl(l)}</span><span class="q">${fmt(l.qty)} ${esc(l.unit || '')}</span></div>`).join('')}</details>` : '');
}
function docList(host, docs, opts = {}) {
  host.innerHTML = docs.map((d) => `<div class="doc ${d.type} ${d.status !== 'OK' ? 'IPTAL' : ''}" data-id="${d.id}">
    <div class="h"><span class="no">${esc(d.no)}</span><span class="ty">${esc(S.docTypes[d.type] || d.type)}${d.subtype ? ' · ' + esc(d.subtype) : ''}</span>${d.status !== 'OK' ? '<span class="tag iptal">İPTAL</span>' : ''}
      <span class="when">${trDate(d.date)} · ${trTime(d.created_at)} · <b>${esc(d.user || '')}</b></span></div>
    <div class="meta">${esc([d.firm, d.party, d.ref ? 'No: ' + d.ref : '', d.machine, d.shift, d.operator && d.operator !== d.user ? 'op: ' + d.operator : ''].filter(Boolean).join(' · '))}${d.note ? ` · <i>${esc(d.note)}</i>` : ''}</div>
    ${d.status !== 'OK' ? `<div class="meta warn">İptal: ${esc(d.cancel_by)} – ${esc(d.cancel_reason || '')}</div>` : ''}
    <div class="sum">${docSummary(d)}</div>
    ${opts.compact ? '' : `<div class="acts"><button class="btn small" data-print="${d.id}">🖨 Yazdır</button>${d.status === 'OK' ? `<button class="btn small ghost" data-cancel="${d.id}">✖ İptal et</button>` : ''}</div>`}
  </div>`).join('') || '<div class="card muted">Kayıt bulunamadı.</div>';
  $$('[data-print]', host).forEach((b) => b.onclick = () => printDoc(+b.dataset.print));
  $$('[data-cancel]', host).forEach((b) => b.onclick = () => cancelDoc(docs.find((d) => d.id === +b.dataset.cancel), opts.reload));
}
async function cancelDoc(d, reload) {
  if (!S.user) await chooseUser();
  const own = d.user === S.user && d.created_at.slice(0, 10) === todayISO();
  const v = await modal(`${esc(d.no)} iptal edilsin mi?`, `<p>İptal edilen kayıt silinmez, üstü çizili görünür ve stoğa etkisi geri alınır.</p>
    <div class="f"><label>İptal nedeni</label><input type="text" id="rsn" placeholder="ör. yanlış adet girildi"></div>
    ${own ? '' : `<div class="f" style="margin-top:8px"><label>Yönetici şifresi (başkasının ya da eski günün kaydı)</label><input type="password" id="cpw"></div>`}`,
  [{ label: 'Vazgeç', value: null }, { label: 'İptal et', cls: 'red', value: (m) => ({ reason: $('#rsn', m).value, pw: own ? '' : $('#cpw', m).value }) }], (m) => $('#rsn', m).focus());
  if (!v) return;
  try {
    await api('/api/cancel', { id: d.id, user: S.user, reason: v.reason, pw: v.pw });
    toast('İptal edildi', 'ok');
    await loadStock();
    if (reload) reload(); else render();
  } catch (e) { fail(e); }
}

route('hareketler', '🧾 Hareketler', async (app, args) => {
  const st = JSON.parse(sessionStorage.getItem('ms_har_f') || 'null') || { from: addDays(todayISO(), -6), to: todayISO(), type: '', user: '', q: '' };
  let firmF = '';
  if (args[0] === 'firm') { firmF = args[1]; st.from = ''; st.to = ''; st.q = ''; }
  if (args[0] === 'no') { st.q = args[1]; st.from = ''; st.to = ''; st.type = ''; }
  app.innerHTML = `
    <div class="card"><div class="row">
      <div class="f" style="flex:0 1 160px"><label>Başlangıç</label><input type="date" id="from" value="${st.from}"></div>
      <div class="f" style="flex:0 1 160px"><label>Bitiş</label><input type="date" id="to" value="${st.to}"></div>
      <div class="f"><label>İşlem</label><select id="type"><option value="">Tümü</option>${Object.entries(S.docTypes).map(([k, v]) => `<option value="${k}" ${st.type === k ? 'selected' : ''}>${esc(v)}</option>`).join('')}</select></div>
      <div class="f"><label>Kullanıcı</label><select id="user"><option value="">Herkes</option>${S.users.map((u) => `<option ${st.user === u.name ? 'selected' : ''}>${esc(u.name)}</option>`).join('')}</select></div></div>
      <div class="row" style="margin-top:8px"><div class="f"><input type="search" id="q" placeholder="Ara: belge no, firma, ürün, irsaliye…" value="${esc(st.q)}"></div><a class="btn" id="xl">⭳ Excel</a></div>
      <div class="chips" style="margin-top:8px"><button class="chip" data-r="0">Bugün</button><button class="chip" data-r="1">Dün</button><button class="chip" data-r="7">Son 7 gün</button><button class="chip" data-r="30">Son 30 gün</button><button class="chip" data-r="all">Tümü</button></div>
      ${firmF ? `<div class="box-note" style="margin-top:8px">Yalnızca <b>${esc((firm(firmF) || {}).name || '')}</b> firmasının kayıtları. <a href="#/hareketler">Filtreyi kaldır</a></div>` : ''}</div>
    <div id="cnt" class="muted" style="margin:0 4px 6px"></div><div id="list"></div>`;
  const qs = () => new URLSearchParams(Object.entries({ from: st.from, to: st.to, type: st.type, user: st.user, q: st.q, firm: firmF, limit: 400 }).filter(([, v]) => v)).toString();
  const load = async () => {
    if (!args.length) sessionStorage.setItem('ms_har_f', JSON.stringify(st));
    $('#xl').href = '/x/hareketler.xlsx?' + qs().replace('limit=400', 'limit=3000');
    const r = await api('/api/docs?' + qs());
    $('#cnt').textContent = `${r.docs.length} kayıt${r.docs.length >= 400 ? ' (ilk 400)' : ''}`;
    docList($('#list'), r.docs, { reload: load });
  };
  ['from', 'to', 'type', 'user'].forEach((k) => $('#' + k).onchange = (e) => { st[k] = e.target.value; load(); });
  let t;
  $('#q').oninput = (e) => { st.q = e.target.value; clearTimeout(t); t = setTimeout(load, 300); };
  $$('[data-r]').forEach((b) => b.onclick = () => {
    const r = b.dataset.r;
    if (r === 'all') { st.from = ''; st.to = ''; } else if (r === '1') { st.from = st.to = addDays(todayISO(), -1); } else { st.from = addDays(todayISO(), -(+r === 0 ? 0 : +r - 1)); st.to = todayISO(); }
    $('#from').value = st.from; $('#to').value = st.to; load();
  });
  await load();
});

/* ======================================================= SAYIM */
route('sayim', '🧮 Sayım', async (app, [preLoc]) => {
  await loadStock();
  const st = { depot: preLoc || 'HMD', g: '', q: '', all: false, counts: {} };
  const isF = () => st.depot.startsWith('F:');
  app.innerHTML = `
    <div class="card"><div class="step">1 · Sayılan depo</div><div id="dep"></div>${preLoc && preLoc.startsWith('F:') ? `<div class="box-note" style="margin-top:8px">Fasoncu sayımı: <b>${esc(locName(preLoc))}</b> – firmada saydığınız gerçek adetleri yazın.</div>` : ''}</div>
    <div class="card"><div class="step">2 · Sayılan miktarları yazın</div>
      <div class="row"><div class="f"><input type="search" id="q" placeholder="Kalem ara…"></div>
        <a class="btn" id="tpl">⭳ Excel şablonu</a><label class="btn" style="cursor:pointer">⭱ Excel'den yükle<input type="file" id="file" accept=".xlsx" hidden></label></div>
      <div class="chips" id="grp" style="margin-top:8px"></div>
      <div class="chips" style="margin-top:8px"><button class="chip" id="all">Tüm kalemleri göster</button></div>
      <div class="hint">Yalnızca yazdığınız satırlar kaydedilir. Sistemdekinden farkı kadar düzeltme hareketi oluşur. Boş bıraktıklarınıza dokunulmaz.</div>
      <div id="list" style="margin-top:10px"></div></div>
    <div class="card"><label style="display:flex;gap:8px;align-items:center"><input type="checkbox" id="zero" style="width:22px;height:22px"> <span><b>Tam depo sayımı:</b> listede sayılmayan (boş bırakılan) kalemleri bu depoda <b>SIFIRLA</b></span></label>
      <div class="f" style="margin-top:10px"><label>Not</label><input type="text" id="note" placeholder="ör. Aralık ayı sonu sayımı"></div>
      <div class="f" style="margin-top:10px;max-width:200px"><label>Sayım tarihi</label><input type="date" id="date" value="${todayISO()}"></div></div>
    <div class="save-bar"><button class="btn primary" id="save">✔ SAYIMI KAYDET</button></div>`;
  const drawDep = () => {
    const list = depotChoices();
    if (isF()) list.push([st.depot, esc(locName(st.depot)), 'fasoncu']);
    choices($('#dep'), list, st.depot, (v) => { st.depot = v; st.counts = {}; draw(); }, 'grid');
  };
  const drawChips = () => {
    $('#grp').innerHTML = GROUPS.map(([k, l]) => `<button class="chip ${st.g === k ? 'on' : ''}" data-g="${k}">${esc(l)}</button>`).join('');
    $$('#grp .chip').forEach((b) => b.onclick = () => { st.g = b.dataset.g; drawChips(); draw(); });
  };
  const draw = () => {
    $('#tpl').href = '/x/sayim.xlsx?depot=' + encodeURIComponent(st.depot) + (st.all ? '&all=1' : '');
    const gf = (GROUPS.find((g) => g[0] === st.g) || GROUPS[0])[2];
    const words = norm(st.q).split(/\s+/).filter(Boolean);
    const rows = S.itemList.filter((it) => gf(it) && words.every((w) => it.key.includes(w)) &&
      (st.all || (isF() ? it.code.startsWith('205') && (stockAt(st.depot, it.code) || 0) !== 0 || st.counts[it.code] != null : it.home === st.depot || stockAt(st.depot, it.code) || st.counts[it.code] != null)));
    const show = rows.slice(0, 500);
    $('#list').innerHTML = `<div class="tbl-wrap"><table class="t"><thead><tr><th>Kalem</th><th>Birim</th><th class="num">Sistemde</th><th class="num">Sayılan</th><th class="num">Fark</th></tr></thead><tbody>${show.map((it) => {
      const s = stockAt(st.depot, it.code); const c = st.counts[it.code];
      const diff = c == null || c === '' ? null : parseNum(c) - s;
      return `<tr><td class="nm">${esc(it.name)}<div class="muted" style="font-size:12px">${it.code}</div></td><td>${esc(it.unit)}</td><td class="num">${fmt(s)}</td>
        <td style="width:150px"><input type="text" inputmode="decimal" data-c="${it.code}" value="${c == null ? '' : esc(c)}" style="text-align:right;font-weight:700"></td>
        <td class="num ${diff < 0 ? 'neg' : diff > 0 ? 'ok' : ''}" data-d="${it.code}">${diff == null || isNaN(diff) ? '' : (diff > 0 ? '+' : '') + fmt(diff)}</td></tr>`;
    }).join('') || '<tr><td colspan="5" class="muted">Bu depoda kalem yok. "Tüm kalemleri göster" ile arayın.</td></tr>'}</tbody></table></div>${rows.length > 500 ? '<div class="muted">İlk 500 gösteriliyor, arayarak daraltın.</div>' : ''}`;
    $$('[data-c]', $('#list')).forEach((i) => i.oninput = () => {
      const c = i.dataset.c;
      if (i.value.trim() === '') delete st.counts[c]; else st.counts[c] = i.value;
      const diff = i.value.trim() === '' ? null : parseNum(i.value) - stockAt(st.depot, c);
      const td = $(`[data-d="${c}"]`);
      td.className = 'num ' + (diff < 0 ? 'neg' : diff > 0 ? 'ok' : '');
      td.textContent = diff == null || isNaN(diff) ? '' : (diff > 0 ? '+' : '') + fmt(diff);
    });
  };
  $('#q').oninput = (e) => { st.q = e.target.value; draw(); };
  $('#all').onclick = (e) => { st.all = !st.all; e.target.classList.toggle('on', st.all); draw(); };
  $('#file').onchange = async (e) => {
    const f = e.target.files[0];
    if (!f) return;
    try {
      const r = await fetch('/api/sayim/upload', { method: 'POST', body: await f.arrayBuffer() });
      const j = await r.json();
      if (!r.ok) throw new Error(j.error);
      let n = 0, unk = 0;
      for (const x of j.rows) { if (S.items[x.code]) { st.counts[x.code] = fmt(x.counted, 4); n++; } else unk++; }
      toast(`${n} satır yüklendi${unk ? `, ${unk} bilinmeyen kod atlandı` : ''}. Kontrol edip kaydedin.`, 'ok');
      draw();
    } catch (err) { fail(err); }
    e.target.value = '';
  };
  drawDep(); drawChips(); draw();
  $('#save').onclick = async () => {
    try {
      const counts = Object.entries(st.counts).map(([code, v]) => ({ code, counted: parseNum(v) }));
      if (counts.some((c) => isNaN(c.counted) || c.counted < 0)) throw new Error('Sayılan miktarlardan biri hatalı.');
      const zero = $('#zero').checked;
      if (!counts.length && !zero) throw new Error('En az bir kalemin sayılan miktarını yazın.');
      if (!S.user) await chooseUser();
      const diffs = counts.map((c) => [c.code, c.counted - stockAt(st.depot, c.code)]).filter(([, d]) => Math.abs(d) > 1e-9);
      const ok = await modal('Sayım kaydedilsin mi?', `<p><b>${esc(locName(st.depot))}</b> – ${counts.length} kalem sayıldı, <b>${diffs.length}</b> kalemde fark var.${zero ? '<br><b class="warn">Listede olmayan kalemler bu depoda SIFIRLANACAK.</b>' : ''}</p>
        ${diffs.length ? `<div class="tbl-wrap"><table class="t"><tbody>${diffs.slice(0, 40).map(([c, d]) => `<tr><td>${esc(iname(c))}</td><td class="num ${d < 0 ? 'neg' : 'ok'}">${d > 0 ? '+' : ''}${fmt(d)}</td></tr>`).join('')}</tbody></table></div>${diffs.length > 40 ? `<div class="muted">… ${diffs.length - 40} kalem daha</div>` : ''}` : ''}`,
      [{ label: 'Vazgeç', value: false }, { label: '✔ KAYDET', cls: 'green', value: true }]);
      if (!ok) return;
      const r = await api('/api/doc', { type: 'SAYIM', user: S.user, depot: st.depot, counts, zero_others: zero, note: $('#note').value, date: $('#date').value });
      toast(`Sayım kaydedildi: ${r.no}`, 'ok');
      st.counts = {};
      await loadStock();
      draw();
    } catch (e) { fail(e); }
  };
});

/* ======================================================= AYARLAR */
route('ayarlar', '⚙️ Ayarlar', async (app) => {
  const urls = S.ips.map((ip) => `http://${ip}:${S.port}`);
  app.innerHTML = `
    <div class="card"><h3>📱 Telefon / tabletten bağlanma</h3>
      <div>Programın açık olduğu bilgisayarla <b>aynı Wi-Fi</b>'daki telefon ya da tablette tarayıcıya şunu yazın:</div>
      <div style="font-size:22px;font-weight:800;margin:6px 0">${urls.map(esc).join('<br>') || 'Ağ adresi bulunamadı'}</div>
      <div class="hint">Telefonda açınca tarayıcı menüsünden "Ana ekrana ekle" derseniz uygulama gibi açılır.</div></div>
    <div id="admin"><div class="card"><button class="btn primary" id="login">🔒 Yönetici olarak aç</button><div class="hint">Kullanıcı, firma, makine, depo ve Excel ayarları için yönetici şifresi gerekir.</div></div></div>`;
  $('#login').onclick = async () => { const pw = await adminPw(true); if (pw) drawAdmin(pw); };
  const pw0 = sessionStorage.getItem('ms_admin');
  if (pw0) drawAdmin(pw0);

  async function drawAdmin(pw) {
    await loadBoot();
    const kinds = [['FASON', 'Fasoncular'], ['TEDARIKCI', 'Tedarikçiler'], ['MUSTERI', 'Müşteriler']];
    $('#admin').innerHTML = `
      <div class="card"><h3>👤 Kullanıcılar</h3><div class="chips" id="ul">${S.users.filter((u) => u.active).map((u) => `<span class="chip">${esc(u.name)} <a href="#" data-del="${esc(u.name)}" title="Kaldır">✕</a></span>`).join('') || '<span class="muted">Henüz yok</span>'}</div>
        <div class="row" style="margin-top:8px"><div class="f"><input type="text" id="nu" placeholder="Yeni kullanıcı adı"></div><button class="btn primary" id="addU">Ekle</button></div></div>
      <div class="card"><h3>🏢 Firmalar</h3><div class="chips" id="fk">${kinds.map(([k, l], i) => `<button class="chip ${i === 0 ? 'on' : ''}" data-k="${k}">${l}</button>`).join('')}</div><div id="fl" style="margin-top:10px"></div>
        <div class="row" style="margin-top:8px"><div class="f"><input type="text" id="nf" placeholder="Yeni firma adı"></div><button class="btn primary" id="addF">Ekle</button></div></div>
      <div class="card"><h3>🏭 Makineler</h3><div id="ml"></div>
        <div class="row" style="margin-top:8px"><div class="f"><input type="text" id="nm" placeholder="ör. ENJ_FANUC10"></div><div class="f" style="flex:0 1 180px"><select id="np"><option value="ENJ">Enjeksiyon</option><option value="SONIK">Ultrasonik</option></select></div><button class="btn primary" id="addM">Ekle</button></div></div>
      <div class="card"><h3>🏬 Depolar</h3><div class="tbl-wrap"><table class="t"><thead><tr><th>Kod</th><th>Adı</th><th>Sıra</th><th>Aktif</th><th></th></tr></thead><tbody>${S.depots.map((d) => `<tr><td><b>${esc(d.code)}</b></td><td><input type="text" value="${esc(d.name)}" data-dn="${d.code}"></td><td style="width:80px"><input type="text" value="${d.sort}" data-ds="${d.code}"></td><td><input type="checkbox" ${d.active ? 'checked' : ''} data-da="${d.code}" style="width:22px;height:22px"></td><td><button class="btn small" data-dsave="${d.code}">Kaydet</button></td></tr>`).join('')}
        <tr><td><input type="text" id="ndc" placeholder="KOD" maxlength="6"></td><td><input type="text" id="ndn" placeholder="Yeni depo adı"></td><td><input type="text" id="nds" value="99"></td><td></td><td><button class="btn small primary" id="addD">Ekle</button></td></tr></tbody></table></div></div>
      <div class="card"><h3>📦 Yeni kalem ekle</h3><div class="row"><div class="f" style="flex:0 1 170px"><input type="text" id="ic" placeholder="Kod (12 hane)" inputmode="numeric"></div><div class="f"><input type="text" id="in" placeholder="Kalem adı"></div>
        <div class="f" style="flex:0 1 110px"><select id="iu"><option>adet</option><option>kg</option><option>m</option><option>lt</option></select></div><button class="btn primary" id="addI">Ekle</button></div>
        <div class="hint">Kod listesinin tamamı Excel'den gelir; buradan yalnız acil eksik kalem eklenir.</div></div>
      <div class="card"><h3>📘 Tanım Excel'i (kod listesi, ürün ağacı, makine, firma)</h3>
        <div class="hint" style="margin-bottom:8px">Programdaki bütün kalemleri, ürün ağacını, makineleri ve firmaları sade bir Excel olarak indirin. Excel'de düzeltin ya da yeni satır ekleyin, sonra geri yükleyin. Satır silmek programdan silmez; kullanılmayacak kayda "Aktif" sütununda H yazın.</div>
        <div class="row"><a class="btn green" href="/x/tanimlar.xlsx">⭳ Tanım Excel'ini indir</a>
          <label class="btn orange" style="cursor:pointer">⭱ Düzenlenmiş Excel'i yükle<input type="file" id="tf" accept=".xlsx" style="display:none"></label></div>
        <div class="hint">Yüklemeden önce otomatik yedek alınır. Dosyada hata varsa hiçbir şey değişmez, hatalı satırlar listelenir.</div><div id="tfRes"></div></div>
      <div class="card"><h3>📑 Excel'den kod listesi ve ürün ağacını güncelle</h3>
        <div class="f"><label>Kod listesi dosyası</label><input type="text" id="p1" placeholder="Masaüstü\\Yeni Microsoft Excel Çalışma Sayfası.xlsx"></div>
        <div class="f" style="margin-top:8px"><label>MRP dosyası (BOM, fason, makine)</label><input type="text" id="p2" placeholder="Masaüstü\\magly plan v28 GÜNCEL STOK.xlsx"></div>
        <label style="display:flex;gap:8px;align-items:center;margin-top:8px"><input type="checkbox" id="pf" style="width:22px;height:22px"> Fasoncu açılış bakiyelerini de Excel'den yeniden al (öncekiler silinir)</label>
        <button class="btn orange" id="imp" style="margin-top:10px">Excel'den güncelle</button>
        <div class="hint">Boş bırakılırsa Masaüstündeki dosyalar kullanılır. Stok hareketlerine dokunulmaz; önce otomatik yedek alınır.</div><div id="impRes"></div></div>
      <div class="card warn"><h3>🧹 Sıfırlama / yeni başlangıç</h3>
        <div class="hint" style="margin-bottom:8px">Her sıfırlamadan önce veritabanının ve kayıt Excel'inin yedeği otomatik alınır (veriler klasöründe yedek ve excel_arsiv).</div>
        <div class="row" style="align-items:flex-start">
          <div class="f"><button class="btn purple" data-reset="fason">🤝 Fasonda bekleyenleri sıfırla</button>
            <div class="hint">Bütün fasoncuların bakiyesi 0 olur, fason takibi baştan başlar. Geçmiş kayıtlar silinmez (Hareketler'de görünür).</div></div>
          <div class="f"><button class="btn" data-reset="depo">🏬 Depo stoklarını sıfırla</button>
            <div class="hint">Bütün depolar 0 olur. Geçmiş kayıtlar silinmez.</div></div>
          <div class="f"><button class="btn red" data-reset="hepsi">🧨 TAM SIFIRLAMA</button>
            <div class="hint">Bütün hareket kayıtları (deneme kayıtları dahil) silinir; depolar ve fasoncular 0'dan başlar. Kalemler, ürün ağacı, firmalar, makineler ve kullanıcılar kalır.</div></div></div>
        <div class="box-note" style="margin-top:10px"><b>Sıfırdan başlama sırası:</b> 1) Tam sıfırlama → 2) <a href="#/sayim">Sayım</a>'dan her deponun stoğunu girin (Excel şablonu ile toplu da olur)
          → 3) <a href="#/fason-acilis">Fason açılış bakiyesi</a>'nden fasoncularda bekleyenleri girin → 4) Bundan sonra her gönderim "Fasona Gönder", her dönüş "Fasondan Teslim Al" ile girilir.</div>
        <div id="rsRes"></div></div>
      <div class="card"><h3>🔑 Yönetici şifresi</h3><div class="row"><div class="f"><input type="password" id="npw" placeholder="Yeni şifre"></div><button class="btn" id="chpw">Değiştir</button></div></div>`;
    const reload = async () => { await loadBoot(); drawAdmin(pw); };
    const call = async (path, body, msg) => { try { await api(path, Object.assign({ pw }, body)); toast(msg || 'Kaydedildi', 'ok'); await reload(); } catch (e) { fail(e); } };
    $$('[data-del]').forEach((a) => a.onclick = (e) => { e.preventDefault(); call('/api/user', { name: a.dataset.del, delete: true }, 'Kaldırıldı'); });
    $('#addU').onclick = () => call('/api/user', { name: $('#nu').value });
    let kind = 'FASON';
    const drawF = () => {
      $('#fl').innerHTML = `<div class="chips">${S.firms.filter((f) => f.kind === kind).map((f) => `<button class="chip ${f.active ? '' : 'muted'}" data-f="${f.id}" title="Tıkla: aktif/pasif">${esc(f.name)}${f.active ? '' : ' (pasif)'}</button>`).join('') || '<span class="muted">Yok</span>'}</div>`;
      $$('[data-f]').forEach((b) => b.onclick = () => { const f = firm(b.dataset.f); call('/api/firm', { id: f.id, name: f.name, kind: f.kind, active: !f.active }); });
    };
    $$('#fk .chip').forEach((b) => b.onclick = () => { kind = b.dataset.k; $$('#fk .chip').forEach((x) => x.classList.toggle('on', x === b)); drawF(); });
    drawF();
    $('#addF').onclick = () => call('/api/firm', { name: $('#nf').value.toUpperCase(), kind });
    $('#ml').innerHTML = ['ENJ', 'SONIK'].map((p) => `<div style="margin-bottom:6px"><b>${p === 'ENJ' ? 'Enjeksiyon' : 'Ultrasonik'}:</b> <span class="chips" style="display:inline-flex">${S.machines.filter((m) => m.process === p).map((m) => `<button class="chip" data-m="${esc(m.code)}" data-p="${p}" data-a="${m.active}" title="Tıkla: aktif/pasif">${esc(m.code)}${m.active ? '' : ' (pasif)'}</button>`).join('')}</span></div>`).join('');
    $$('[data-m]').forEach((b) => b.onclick = () => call('/api/machine', { code: b.dataset.m, process: b.dataset.p, active: b.dataset.a !== '1' }));
    $('#addM').onclick = () => call('/api/machine', { code: $('#nm').value.trim().toUpperCase(), process: $('#np').value });
    $$('[data-dsave]').forEach((b) => b.onclick = () => { const c = b.dataset.dsave; call('/api/depot', { code: c, name: $(`[data-dn="${c}"]`).value, sort: $(`[data-ds="${c}"]`).value, active: $(`[data-da="${c}"]`).checked }); });
    $('#addD').onclick = () => call('/api/depot', { code: $('#ndc').value, name: $('#ndn').value, sort: $('#nds').value });
    $('#addI').onclick = () => call('/api/item', { code: $('#ic').value.trim(), name: $('#in').value.trim().toUpperCase(), unit: $('#iu').value });
    $('#chpw').onclick = async () => { try { await api('/api/admin/password', { pw, new: $('#npw').value }); sessionStorage.setItem('ms_admin', $('#npw').value); toast('Şifre değişti', 'ok'); drawAdmin($('#npw').value); } catch (e) { fail(e); } };
    $$('[data-reset]').forEach((b) => b.onclick = async () => {
      const scope = b.dataset.reset;
      const what = { fason: 'Bütün fasoncuların bakiyesi 0 yapılacak. Geçmiş kayıtlar kalır.',
        depo: 'Bütün depoların stoğu 0 yapılacak. Geçmiş kayıtlar kalır.',
        hepsi: '<b class="warn">Bütün hareket kayıtları SİLİNECEK.</b> Depolar ve fasoncular 0 olacak. Kalemler, ürün ağacı, firmalar, makineler ve kullanıcılar kalır. Yedekten geri dönülebilir.' }[scope];
      const v = await modal(b.textContent.trim() + ' – emin misiniz?', `<p>${what}</p><p>Önce otomatik yedek alınır.</p>
        <div class="f"><label>Onaylamak için kutuya <b>SIFIRLA</b> yazın</label><input type="text" id="rsc" autocomplete="off"></div>`,
      [{ label: 'Vazgeç', value: null }, { label: 'Sıfırla', cls: 'red', value: (m) => $('#rsc', m).value }], (m) => $('#rsc', m).focus());
      if (v == null) return;
      try {
        const r = await api('/api/admin/reset', { pw, scope, confirm: v, user: S.user });
        $('#rsRes').innerHTML = `<div class="kv" style="margin-top:10px">${Object.entries(r.report).map(([k, x]) => `<div>${esc(k)}</div><div><b>${esc(x)}</b></div>`).join('')}</div>`;
        toast('Sıfırlandı', 'ok');
        await loadBoot(); await loadStock();
      } catch (e) { fail(e); }
    });
    $('#tf').onchange = async (e) => {
      const f = e.target.files[0];
      if (!f) return;
      $('#tfRes').innerHTML = '<div class="muted">Yükleniyor…</div>';
      try {
        const r = await fetch('/api/admin/tanim', { method: 'POST', headers: { 'X-Admin-Pw': encodeURIComponent(pw) }, body: await f.arrayBuffer() });
        const j = await r.json();
        if (!r.ok) throw new Error(j.error);
        $('#tfRes').innerHTML = `<div class="kv" style="margin-top:10px">${Object.entries(j.report).map(([k, v]) => `<div>${esc(k)}</div><div><b>${esc(v)}</b></div>`).join('')}</div>${j.warnings.map((w) => `<div class="warn">⚠ ${esc(w)}</div>`).join('')}`;
        toast('Tanımlar güncellendi', 'ok');
        await loadBoot(); await loadStock();
      } catch (err) { $('#tfRes').innerHTML = `<div class="warn" style="white-space:pre-line">${esc(err.message)}</div>`; }
      e.target.value = '';
    };
    $('#imp').onclick = async () => {
      $('#imp').disabled = true; $('#impRes').innerHTML = '<div class="muted">Okunuyor… (büyük dosyada 1 dakika sürebilir)</div>';
      try {
        const r = await api('/api/admin/import', { pw, code_list: $('#p1').value.trim(), mrp: $('#p2').value.trim(), fason: $('#pf').checked, user: S.user });
        $('#impRes').innerHTML = `<div class="kv" style="margin-top:10px">${Object.entries(r.report).map(([k, v]) => `<div>${esc(k)}</div><div><b>${esc(v)}</b></div>`).join('')}</div>${r.warnings.map((w) => `<div class="warn">⚠ ${esc(w)}</div>`).join('')}`;
        await loadBoot(); await loadStock();
      } catch (e) { $('#impRes').innerHTML = `<div class="warn">${esc(e.message)}</div>`; }
      $('#imp').disabled = false;
    };
  }
});
