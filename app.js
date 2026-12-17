'use strict';
/* Veli Randevu Listesi — tüm işlem cihaz içinde; ağa veri gönderilmez.
   Her randevu otomatik olarak cihazdaki arşive (IndexedDB "randevular") yazılır. */

const GUNLER = ['Pazar', 'Pazartesi', 'Salı', 'Çarşamba', 'Perşembe', 'Cuma', 'Cumartesi'];
const AYLAR = ['Ocak', 'Şubat', 'Mart', 'Nisan', 'Mayıs', 'Haziran', 'Temmuz', 'Ağustos', 'Eylül', 'Ekim', 'Kasım', 'Aralık'];
const $ = (id) => document.getElementById(id);

/* ---------- Depolama (IndexedDB) ---------- */
const rowKey = (r) => `${r.ogretmen}|${r.ogrenci}|${r.bas}`;
const db = new Promise((res, rej) => {
  const r = indexedDB.open('veli-randevu', 2);
  r.onupgradeneeded = (e) => {
    const d = r.result;
    if (e.oldVersion < 1) { d.createObjectStore('kv'); d.createObjectStore('arsiv', { keyPath: 'id' }); }
    if (e.oldVersion < 2) {
      // Sürüm 2: randevu bazlı otomatik arşiv. Eski elle kaydedilmiş listeler buraya taşınır.
      const store = d.createObjectStore('randevular', { keyPath: 'key' });
      const t = r.transaction;
      const put = (row) => { const { id, onceki, ...x } = row; x.key = rowKey(x); store.put(x); };
      t.objectStore('arsiv').openCursor().onsuccess = (ev) => {
        const c = ev.target.result;
        if (c) { (c.value.rows || []).forEach(put); c.continue(); }
      };
      t.objectStore('kv').get('son').onsuccess = (ev) => (ev.target.result || []).forEach(put);
    }
  };
  r.onsuccess = () => res(r.result);
  r.onerror = () => rej(r.error);
});
async function tx(store, mode, fn) {
  const d = await db;
  return new Promise((res, rej) => {
    const t = d.transaction(store, mode);
    const req = fn(t.objectStore(store));
    t.oncomplete = () => res(req && req.result);
    t.onerror = () => rej(t.error);
  });
}
const kvGet = (k) => tx('kv', 'readonly', (s) => s.get(k));
const kvSet = (k, v) => tx('kv', 'readwrite', (s) => s.put(v, k));
const strip = ({ id, ...r }) => ({ ...r, key: rowKey(r) });
const putRows = (rows) => tx('randevular', 'readwrite', (s) => rows.forEach((r) => s.put(strip(r))));
const delRow = (key) => tx('randevular', 'readwrite', (s) => s.delete(key));
// Silinen randevu aynı MEB dosyası tekrar yüklenince geri gelmesin.
async function forget(key) {
  const set = new Set((await kvGet('silinen')) || []);
  set.add(key); await kvSet('silinen', [...set]);
}

/* ---------- Durum ---------- */
let settings = { okul: '', logo: null };
let allRows = [];   // arşivdeki tüm randevular (bellekte)
let skipped = 0;
let nextId = 1;

/* ---------- Yardımcılar ---------- */
const pad = (n) => String(n).padStart(2, '0');
const isoDay = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const trDay = (d) => `${pad(d.getDate())}.${pad(d.getMonth() + 1)}.${d.getFullYear()}`;
const hm = (d) => `${pad(d.getHours())}:${pad(d.getMinutes())}`;
const trCmp = (a, b) => a.localeCompare(b, 'tr');

function toDate(v) {
  if (v instanceof Date) return v;
  if (typeof v === 'number') return new Date(Math.round((v - 25569) * 864e5) + new Date().getTimezoneOffset() * 6e4);
  if (typeof v === 'string' && v.trim()) {
    const s = v.trim();
    let m = s.match(/^(\d{4})-(\d{2})-(\d{2})[T ](\d{2}):(\d{2})/);
    if (m) return new Date(+m[1], m[2] - 1, +m[3], +m[4], +m[5]);
    m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})\s+(\d{1,2}):(\d{2})/);
    if (m) return new Date(+m[3], m[2] - 1, +m[1], +m[4], +m[5]);
  }
  return null;
}
const norm = (s) => String(s || '').toLocaleUpperCase('tr').replace(/\s+/g, ' ').trim();

/* ---------- Excel okuma (MEB çıktısı veya bu uygulamanın yedeği) ---------- */
function parseWorkbook(buf) {
  const wb = XLSX.read(buf, { type: 'array', cellDates: true });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const raw = XLSX.utils.sheet_to_json(ws, { defval: '', raw: true });
  if (!raw.length) throw new Error('Dosyada satır bulunamadı.');
  const keys = Object.keys(raw[0]);
  const col = (name) => keys.find((k) => norm(k) === norm(name));
  const need = ['Öğretmen', 'Öğrenci', 'Başlangıç'];
  const miss = need.filter((n) => !col(n));
  if (miss.length) throw new Error('Beklenen sütun(lar) yok: ' + miss.join(', ') + '. MEB Excel çıktısı olduğundan emin olun.');
  const C = {};
  ['Öğretmen', 'Ders', 'Görüşme Konusu', 'Görüşme Yeri', 'Öğrenci', 'Veli', 'Başlangıç', 'Bitiş', 'Durum', 'Not', 'Düzenlendi']
    .forEach((n) => (C[n] = col(n)));
  const out = [];
  skipped = 0;
  for (const r of raw) {
    const bas = toDate(r[C['Başlangıç']]);
    if (!bas) { skipped++; continue; }
    // Durum sütunu varsa yalnızca 1 (onaylı) alınır.
    if (C['Durum'] && String(r[C['Durum']]).trim() !== '' && String(r[C['Durum']]).trim() !== '1') { skipped++; continue; }
    const row = {
      id: nextId++,
      ogretmen: norm(r[C['Öğretmen']]),
      ders: String(r[C['Ders']] || '').trim(),
      konu: String(r[C['Görüşme Konusu']] || '').trim(),
      yer: String(r[C['Görüşme Yeri']] || '').trim(),
      ogrenci: norm(r[C['Öğrenci']]),
      veli: norm(r[C['Veli']]),
      bas: bas.getTime(),
      bit: (toDate(r[C['Bitiş']]) || new Date(bas.getTime() + 20 * 6e4)).getTime(),
    };
    if (C['Not'] && String(r[C['Not']]).trim()) row.not = String(r[C['Not']]).trim();
    if (C['Düzenlendi'] && norm(r[C['Düzenlendi']]) === 'EVET') row.duzenlendi = true;
    out.push(row);
  }
  return out;
}

/* ---------- Filtre ---------- */
function sortRows() { allRows.sort((a, b) => a.bas - b.bas || trCmp(a.ogretmen, b.ogretmen)); }
function filtered() {
  const f = $('dFrom').value, t = $('dTo').value;
  return allRows.filter((r) => {
    const d = isoDay(new Date(r.bas));
    return (!f || d >= f) && (!t || d <= t);
  });
}
function rangeText(rows) {
  if (!rows.length) return '';
  const a = new Date(rows[0].bas), b = new Date(rows[rows.length - 1].bas);
  return isoDay(a) === isoDay(b) ? trDay(a) : `${trDay(a)} – ${trDay(b)}`;
}
const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const lastDay = () => (allRows.length ? isoDay(new Date(allRows[allRows.length - 1].bas)) : '');
// Varsayılan görünüm: bugünden itibaren (gelecek randevu yoksa son haftanın başı).
function defaultRange() {
  const today = isoDay(new Date()), last = lastDay();
  $('dFrom').value = last >= today ? today : weekStart(new Date(allRows[allRows.length - 1].bas));
  $('dTo').value = last;
}
function weekStart(d) {
  const x = new Date(d.getFullYear(), d.getMonth(), d.getDate());
  x.setDate(x.getDate() - ((x.getDay() + 6) % 7));
  return isoDay(x);
}

function render() {
  $('work').classList.toggle('hidden', !allRows.length);
  const rows = filtered();
  const noVeli = rows.filter((r) => !r.veli).length;
  const ogr = new Set(rows.map((r) => r.ogretmen)).size;
  const gun = new Set(rows.map((r) => isoDay(new Date(r.bas)))).size;
  $('stats').innerHTML =
    `<div class="stat"><b>${rows.length}</b>randevu</div>` +
    `<div class="stat"><b>${gun}</b>gün</div>` +
    `<div class="stat"><b>${ogr}</b>öğretmen</div>` +
    `<div class="stat ${noVeli ? 'warn' : ''}"><b>${noVeli}</b>veli adı boş</div>`;
  $('tbl').innerHTML =
    '<tr><th>Tarih</th><th>Saat</th><th>Öğretmen</th><th>Öğrenci</th><th>Veli</th><th>Yer</th></tr>' +
    rows.map((r) => {
      const d = new Date(r.bas);
      const mark = r.duzenlendi ? ' <span class="ed">düzenlendi</span>' : '';
      const not = r.not ? `<br><span class="muted">Not: ${esc(r.not)}</span>` : '';
      return `<tr data-id="${r.id}" class="${r.veli ? '' : 'noveli'}"><td>${trDay(d)} ${GUNLER[d.getDay()]}${mark}</td><td>${hm(d)}–${hm(new Date(r.bit))}</td>` +
        `<td>${esc(r.ogretmen)}</td><td>${esc(r.ogrenci)}${not}</td><td>${esc(r.veli || '—')}</td><td>${esc(r.yer)}</td></tr>`;
    }).join('') +
    (rows.length ? '' : '<tr><td colspan="6" class="muted">Bu tarih aralığında randevu yok.</td></tr>');
  ['pdfGuv', 'pdfOgr'].forEach((id) => ($(id).disabled = !rows.length));
  $('tbl').querySelectorAll('tr[data-id]').forEach((tr) => (tr.onclick = () => openEditor(+tr.dataset.id)));
}

/* ---------- Düzenleme (her değişiklik anında arşive yazılır) ---------- */
let editId = null;
function fillLists() {
  const set = (id, key) => {
    $(id).innerHTML = [...new Set(allRows.map((r) => r[key]).filter(Boolean))].sort(trCmp)
      .map((v) => `<option value="${esc(v)}">`).join('');
  };
  set('lOgr', 'ogretmen'); set('lDers', 'ders'); set('lKonu', 'konu'); set('lYer', 'yer');
}
function openEditor(id) {
  editId = id;
  const f = $('dlgForm').elements;
  const r = allRows.find((x) => x.id === id);
  fillLists();
  if (r) {
    const d = new Date(r.bas);
    f.tarih.value = isoDay(d); f.bas.value = hm(d); f.bit.value = hm(new Date(r.bit));
    ['ogretmen', 'ogrenci', 'veli', 'ders', 'konu', 'yer', 'not'].forEach((k) => (f[k].value = r[k] || ''));
  } else {
    $('dlgForm').reset();
    f.tarih.value = $('dFrom').value || isoDay(new Date());
    f.yer.value = 'Görüşme Odası';
  }
  $('dlgTitle').textContent = r ? 'Randevuyu düzenle' : 'Yeni randevu';
  $('dlgDel').classList.toggle('hidden', !r);
  $('dlg').showModal();
}
$('dlgForm').addEventListener('submit', async (e) => {
  const f = e.target.elements;
  const at = (t) => { const [y, m, d] = f.tarih.value.split('-'); const [h, mi] = t.split(':'); return new Date(+y, m - 1, +d, +h, +mi).getTime(); };
  const bas = at(f.bas.value), bit = at(f.bit.value);
  if (bit <= bas) { e.preventDefault(); alert('Bitiş saati başlangıçtan sonra olmalı.'); return; }
  const data = { bas, bit, duzenlendi: true };
  ['ogretmen', 'ogrenci', 'veli'].forEach((k) => (data[k] = norm(f[k].value)));
  ['ders', 'konu', 'yer', 'not'].forEach((k) => (data[k] = f[k].value.trim()));
  let r = allRows.find((x) => x.id === editId);
  if (r) {
    const old = rowKey(r);
    Object.assign(r, data);
    if (rowKey(r) !== old) { await delRow(old); await forget(old); }
  } else {
    r = { id: nextId++, ...data };
    allRows.push(r);
  }
  await putRows([r]);
  sortRows();
  // Yeni tarih filtre dışında kalıyorsa aralığı genişlet ki satır kaybolmasın.
  if (f.tarih.value < $('dFrom').value) $('dFrom').value = f.tarih.value;
  if (f.tarih.value > $('dTo').value) $('dTo').value = f.tarih.value;
  render(); refreshArchive();
});
$('dlgCancel').onclick = () => $('dlg').close();
$('dlgDel').onclick = async () => {
  const r = allRows.find((x) => x.id === editId);
  if (!r || !confirm(`${r.ogrenci} — ${r.ogretmen} randevusu arşivden de silinsin mi?`)) return;
  allRows = allRows.filter((x) => x.id !== editId);
  await delRow(rowKey(r)); await forget(rowKey(r));
  $('dlg').close(); render(); refreshArchive();
};

/* ---------- PDF ---------- */
const COLOR = '#1f3a5f', WARN = '#fff1dc', HEAD = '#e8eef5';

function header(title, rows) {
  const left = [];
  if (settings.logo) left.push({ image: settings.logo, fit: [46, 46], width: 50 });
  left.push({
    stack: [
      { text: settings.okul || 'Okul adı (Ayarlar\'dan girin)', bold: true, fontSize: 13, color: COLOR },
      { text: title, fontSize: 11, margin: [0, 2, 0, 0] },
      { text: 'Tarih aralığı: ' + rangeText(rows), fontSize: 9, color: '#555', margin: [0, 2, 0, 0] },
    ],
    margin: [settings.logo ? 8 : 0, 2, 0, 0],
  });
  return [
    { columns: left, columnGap: 0 },
    { canvas: [{ type: 'line', x1: 0, y1: 6, x2: 2000, y2: 6, lineWidth: 1.2, lineColor: COLOR }], margin: [0, 0, 0, 10] },
  ];
}
function footer(cur, total) {
  return { text: `Sayfa ${cur} / ${total}`, alignment: 'right', fontSize: 7, color: '#777', margin: [30, 8, 30, 0] };
}
function byDay(rows) {
  const m = new Map();
  rows.forEach((r) => {
    const k = isoDay(new Date(r.bas));
    if (!m.has(k)) m.set(k, []);
    m.get(k).push(r);
  });
  return m;
}
const tableLayout = {
  hLineWidth: (i) => (i === 0 || i === 1 ? 0.8 : 0.4), vLineWidth: () => 0.4,
  hLineColor: () => '#9aa8b8', vLineColor: () => '#c5ced8',
  paddingTop: () => 4, paddingBottom: () => 4,
};

function guvenlikDoc(rows) {
  const content = [];
  content.push({
    text: [
      { text: `${rows.length} randevu`, bold: true }, '  ·  ',
      `${new Set(rows.map((r) => r.ogretmen)).size} öğretmen`,
    ], fontSize: 9, margin: [0, 0, 0, 8],
  });
  let first = true;
  for (const [k, list] of byDay(rows)) {
    const d = new Date(list[0].bas);
    const body = [[
      '#', 'Saat', 'Veli', 'Öğrenci', 'Öğretmen', 'Görüşme Yeri', 'Kimlik', 'Giriş', 'Çıkış',
    ].map((t) => ({ text: t, bold: true, fillColor: HEAD, fontSize: 8.5 }))];
    list.forEach((r, i) => {
      const fill = r.veli ? null : WARN;
      const yerFarkli = r.yer && norm(r.yer) !== 'GÖRÜŞME ODASI';
      body.push([
        { text: i + 1, fillColor: fill, color: '#666' },
        { text: `${hm(new Date(r.bas))}–${hm(new Date(r.bit))}`, bold: true, fillColor: fill, noWrap: true },
        { stack: [{ text: r.veli || '(belirtilmemiş)', italics: !r.veli, color: r.veli ? '#000' : '#8a4b00' }, ...(r.not ? [{ text: 'Not: ' + r.not, fontSize: 7.5, color: '#1e3a8a', margin: [0, 1, 0, 0] }] : [])], fillColor: fill },
        { text: r.ogrenci, fillColor: fill },
        { text: r.ogretmen, fillColor: fill },
        { text: r.yer, bold: yerFarkli, fillColor: fill },
        { canvas: [{ type: 'rect', x: 9, y: 1, w: 9, h: 9, lineWidth: 0.8, lineColor: '#333' }], fillColor: fill },
        { text: '', fillColor: fill }, { text: '', fillColor: fill },
      ]);
    });
    content.push({
      table: { widths: ['*'], body: [[{ text: `${trDay(d)}  ${GUNLER[d.getDay()]}     ${list.length} randevu`, bold: true, fontSize: 10.5, color: '#fff', fillColor: COLOR, margin: [4, 2, 0, 2] }]] },
      layout: 'noBorders', margin: [0, first ? 0 : 14, 0, 0], headlineLevel: 1,
    });
    content.push({
      table: { headerRows: 1, dontBreakRows: true, widths: [14, 54, '*', '*', '*', 80, 34, 40, 40], body },
      layout: tableLayout, fontSize: 9,
    });
    first = false;
  }
  return {
    pageSize: 'A4', pageOrientation: 'landscape', pageMargins: [30, 30, 30, 34],
    defaultStyle: { font: 'Roboto', fontSize: 9 },
    content: [...header('Veli Görüşmeleri — Güvenlik Giriş Listesi', rows), ...content],
    footer, pageBreakBefore: (node, following) => node.headlineLevel === 1 && following.length === 0,
    info: { title: 'Veli Görüşmeleri - Güvenlik ' + rangeText(rows) },
  };
}

function ogretmenDoc(rows) {
  const groups = new Map();
  rows.forEach((r) => {
    if (!groups.has(r.ogretmen)) groups.set(r.ogretmen, []);
    groups.get(r.ogretmen).push(r);
  });
  const names = [...groups.keys()].sort(trCmp);

  // Fihrist: öğretmen → randevu sayısı (iki/üç sütun)
  const idx = names.map((n) => ({
    text: [{ text: n, linkToDestination: 'o-' + n }, { text: `  (${groups.get(n).length})`, color: '#777' }],
    fontSize: 8.5, margin: [0, 1, 0, 1],
  }));
  const per = Math.ceil(idx.length / 3);
  const content = [
    { text: 'Öğretmen fihristi — adınıza tıklayarak bölümünüze gidebilirsiniz', fontSize: 9, bold: true, color: COLOR, margin: [0, 0, 0, 4] },
    { columns: [0, 1, 2].map((c) => ({ stack: idx.slice(c * per, (c + 1) * per) })), margin: [0, 0, 0, 12] },
  ];
  for (const n of names) {
    const list = groups.get(n);
    const ders = [...new Set(list.map((r) => r.ders).filter(Boolean))].join(', ');
    const body = [['Tarih', 'Saat', 'Öğrenci', 'Veli', 'Konu', 'Yer']
      .map((t) => ({ text: t, bold: true, fillColor: HEAD, fontSize: 8.5 }))];
    list.forEach((r) => {
      const d = new Date(r.bas);
      body.push([
        { text: `${trDay(d)}\n${GUNLER[d.getDay()]}`, fontSize: 8.5 },
        { text: `${hm(d)}–${hm(new Date(r.bit))}`, bold: true, noWrap: true },
        r.ogrenci,
        { text: r.veli || '—', color: r.veli ? '#000' : '#999' },
        { stack: [{ text: r.konu, fontSize: 8.5 }, ...(r.not ? [{ text: 'Not: ' + r.not, fontSize: 7.5, color: '#1e3a8a' }] : [])] },
        { text: r.yer, fontSize: 8.5 },
      ]);
    });
    content.push({
      unbreakable: list.length <= 12,
      stack: [
        {
          table: { widths: ['*', 'auto'], body: [[
            { text: n, bold: true, fontSize: 10.5, color: '#fff', fillColor: COLOR, margin: [4, 2, 0, 2], id: 'o-' + n },
            { text: `${ders}   ·   ${list.length} randevu`, fontSize: 8.5, color: '#fff', fillColor: COLOR, alignment: 'right', margin: [0, 3, 4, 2] },
          ]] },
          layout: 'noBorders',
        },
        { table: { headerRows: 1, dontBreakRows: true, widths: [52, 54, '*', '*', 90, 70], body }, layout: tableLayout, fontSize: 9 },
      ],
      margin: [0, 0, 0, 12],
    });
  }
  return {
    pageSize: 'A4', pageMargins: [30, 30, 30, 34],
    defaultStyle: { font: 'Roboto', fontSize: 9 },
    content: [...header('Veli Görüşmeleri — Öğretmen Listesi', rows), ...content],
    footer,
    info: { title: 'Veli Görüşmeleri - Öğretmenler ' + rangeText(rows) },
  };
}

function fileName(kind, rows) {
  const a = new Date(rows[0].bas), b = new Date(rows[rows.length - 1].bas);
  const f = (d) => `${pad(d.getDate())}.${pad(d.getMonth() + 1)}`;
  return `Veli_Gorusme_${kind}_${f(a)}-${f(b)}.${b.getFullYear()}.pdf`;
}

async function makePdf(kind, rows) {
  const def = kind === 'Guvenlik' ? guvenlikDoc(rows) : ogretmenDoc(rows);
  const blob = await new Promise((res) => pdfMake.createPdf(def).getBlob(res));
  const name = fileName(kind, rows);
  const file = new File([blob], name, { type: 'application/pdf' });
  // iPhone/iPad: paylaşım menüsü (WhatsApp, Mail, Dosyalar...). Masaüstü: indir.
  const mobile = /iPhone|iPad|Android/i.test(navigator.userAgent) || (navigator.maxTouchPoints > 1 && /Mac/.test(navigator.userAgent));
  if (mobile && navigator.canShare && navigator.canShare({ files: [file] })) {
    try { await navigator.share({ files: [file], title: name }); return; } catch (e) { if (e.name === 'AbortError') return; }
  }
  shareOrDownload(blob, name);
}

/* ---------- Arşiv görünümü ---------- */
function weeks() {
  const m = new Map();
  allRows.forEach((r) => {
    const k = weekStart(new Date(r.bas));
    if (!m.has(k)) m.set(k, []);
    m.get(k).push(r);
  });
  return [...m.entries()].sort((a, b) => b[0].localeCompare(a[0]));
}
function weekTitle(startIso) {
  const [y, mo, d] = startIso.split('-').map(Number);
  const a = new Date(y, mo - 1, d), b = new Date(y, mo - 1, d + 6);
  return a.getMonth() === b.getMonth()
    ? `${a.getDate()}–${b.getDate()} ${AYLAR[b.getMonth()]} ${b.getFullYear()}`
    : `${a.getDate()} ${AYLAR[a.getMonth()]} – ${b.getDate()} ${AYLAR[b.getMonth()]} ${b.getFullYear()}`;
}
function refreshArchive() { if (!$('tab-arsiv').classList.contains('hidden')) renderArchive(); }
function renderArchive() {
  const el = $('archList');
  $('archInfo').textContent = allRows.length
    ? `Arşivde toplam ${allRows.length} randevu (${rangeText(allRows)}).` : '';
  const q = norm($('archSearch').value);
  if (!allRows.length) { el.innerHTML = '<span class="muted">Arşiv boş. Excel yüklediğinizde randevular otomatik olarak buraya kaydedilir.</span>'; return; }
  el.innerHTML = '';
  if (q) {
    const hits = allRows.filter((r) => [r.ogrenci, r.veli, r.ogretmen].some((v) => v && v.includes(q))).reverse();
    el.innerHTML = hits.length
      ? `<div class="tablewrap"><table><tr><th>Tarih</th><th>Saat</th><th>Öğretmen</th><th>Öğrenci</th><th>Veli</th></tr>` +
        hits.map((r) => { const d = new Date(r.bas); return `<tr data-id="${r.id}" style="cursor:pointer"><td>${trDay(d)} ${GUNLER[d.getDay()]}</td><td>${hm(d)}</td><td>${esc(r.ogretmen)}</td><td>${esc(r.ogrenci)}</td><td>${esc(r.veli || '—')}</td></tr>`; }).join('') +
        '</table></div>'
      : '<span class="muted">Eşleşen randevu yok.</span>';
    el.querySelectorAll('tr[data-id]').forEach((tr) => (tr.onclick = () => openEditor(+tr.dataset.id)));
    return;
  }
  const today = weekStart(new Date());
  for (const [start, rows] of weeks()) {
    const div = document.createElement('div');
    div.className = 'arch';
    const tag = start === today ? ' <span class="ed">bu hafta</span>' : start > today ? ' <span class="ed">ileri tarihli</span>' : '';
    div.innerHTML = `<div><b>${weekTitle(start)}</b>${tag}<br><span class="muted">${rows.length} randevu · ${new Set(rows.map((r) => r.ogretmen)).size} öğretmen</span></div>`;
    const btns = document.createElement('div');
    btns.className = 'row';
    const mk = (t, cls, fn) => { const b = document.createElement('button'); b.className = 'btn sm ' + cls; b.textContent = t; b.onclick = fn; btns.appendChild(b); };
    mk('Güvenlik PDF', '', () => makePdf('Guvenlik', rows));
    mk('Öğretmen PDF', '', () => makePdf('Ogretmen', rows));
    mk('Göster / düzenle', 'sec', () => {
      const [y, m, d] = start.split('-').map(Number);
      $('dFrom').value = start; $('dTo').value = isoDay(new Date(y, m - 1, d + 6));
      document.querySelector('nav button[data-tab=yeni]').click();
      render();
    });
    div.appendChild(btns);
    el.appendChild(div);
  }
}

/* Yedek: arşivin tamamını Excel olarak indir. Aynı dosya "Excel seç" ile geri yüklenebilir. */
function exportBackup() {
  if (!allRows.length) return;
  const data = allRows.map((r) => ({
    'Öğretmen': r.ogretmen, 'Ders': r.ders, 'Görüşme Konusu': r.konu, 'Görüşme Yeri': r.yer,
    'Öğrenci': r.ogrenci, 'Veli': r.veli,
    'Başlangıç': `${isoDay(new Date(r.bas))}T${hm(new Date(r.bas))}:00`,
    'Bitiş': `${isoDay(new Date(r.bit))}T${hm(new Date(r.bit))}:00`,
    'Durum': 1, 'Not': r.not || '', 'Düzenlendi': r.duzenlendi ? 'Evet' : '',
  }));
  const ws = XLSX.utils.json_to_sheet(data);
  ws['!cols'] = [22, 22, 20, 18, 26, 22, 20, 20, 6, 30, 10].map((w) => ({ wch: w }));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Randevular');
  const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  const name = `Veli_Randevu_Arsiv_Yedek_${isoDay(new Date())}.xlsx`;
  shareOrDownload(new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), name);
}

/* ---------- Ayarlar ---------- */
/* ---------- Ayarlar ---------- */
function applySettings() {
  $('hTitle').textContent = settings.okul ? settings.okul + ' · Veli Randevu' : 'Veli Randevu Listesi';
  $('sName').value = settings.okul || '';
  ['hLogo', 'logoPrev'].forEach((id) => { $(id).classList.toggle('hidden', !settings.logo); if (settings.logo) $(id).src = settings.logo; });
  $('logoDel').classList.toggle('hidden', !settings.logo);
}
function readLogo(file) {
  return new Promise((res, rej) => {
    const img = new Image();
    img.onload = () => {
      // pdfmake için PNG'ye çevir, en fazla 300px.
      const s = Math.min(1, 300 / Math.max(img.width, img.height));
      const c = document.createElement('canvas');
      c.width = Math.round(img.width * s); c.height = Math.round(img.height * s);
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
      res(c.toDataURL('image/png'));
    };
    img.onerror = () => rej(new Error('Logo okunamadı'));
    img.src = URL.createObjectURL(file);
  });
}

/* ---------- UI ---------- */
function flash(id, text, err) {
  const m = $(id); m.textContent = text; m.classList.toggle('err', !!err); m.style.display = 'block';
}

/* Yeni Excel: randevular arşive eklenir/güncellenir; elle düzenlenmiş olanlar korunur. */
async function loadFile(f) {
  try {
    const fresh = parseWorkbook(await f.arrayBuffer());
    if (!fresh.length) throw new Error('Onaylı randevu bulunamadı.');
    const silinen = new Set((await kvGet('silinen')) || []);
    const byKey = new Map(allRows.map((r) => [rowKey(r), r]));
    let yeni = 0, guncel = 0, ayni = 0, atlanan = 0;
    const toSave = [];
    for (const r of fresh) {
      const k = rowKey(r);
      if (silinen.has(k) && !r.duzenlendi) { atlanan++; continue; }
      const old = byKey.get(k);
      if (!old) { allRows.push(r); byKey.set(k, r); toSave.push(r); yeni++; continue; }
      if (old.duzenlendi && !r.duzenlendi) { ayni++; continue; } // elle yapılan değişiklik kalsın
      const changed = ['ders', 'konu', 'yer', 'veli', 'bit', 'not'].some((x) => (old[x] || '') !== (r[x] || ''));
      if (changed) { Object.assign(old, { ...r, id: old.id }); toSave.push(old); guncel++; } else ayni++;
    }
    await putRows(toSave);
    sortRows();
    defaultRange();
    flash('msg', `${f.name}: ${yeni} yeni randevu arşive eklendi` +
      (guncel ? `, ${guncel} güncellendi` : '') + (ayni ? `, ${ayni} zaten arşivdeydi` : '') +
      (atlanan ? `, daha önce sildiğiniz ${atlanan} randevu eklenmedi` : '') +
      (skipped ? `, ${skipped} onaysız/hatalı satır atlandı` : '') + '.');
    render(); refreshArchive();
  } catch (e) {
    flash('msg', 'Hata: ' + e.message, true);
  }
}

function shareOrDownload(blob, name) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = name;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 10000);
}

document.querySelectorAll('nav button').forEach((b) => (b.onclick = () => {
  document.querySelectorAll('nav button').forEach((x) => x.classList.toggle('on', x === b));
  ['yeni', 'arsiv', 'ayar'].forEach((t) => $('tab-' + t).classList.toggle('hidden', t !== b.dataset.tab));
  if (b.dataset.tab === 'arsiv') renderArchive();
}));
const drop = $('drop');
drop.onclick = () => $('file').click();
$('file').onchange = async (e) => {
  if (e.target.files[0]) await loadFile(e.target.files[0]);
  e.target.value = ''; // aynı dosya tekrar seçilebilsin
};
drop.ondragover = (e) => { e.preventDefault(); drop.classList.add('over'); };
drop.ondragleave = () => drop.classList.remove('over');
drop.ondrop = (e) => { e.preventDefault(); drop.classList.remove('over'); e.dataTransfer.files[0] && loadFile(e.dataTransfer.files[0]); };
$('dFrom').onchange = $('dTo').onchange = render;
$('fromToday').onclick = () => { $('dFrom').value = isoDay(new Date()); $('dTo').value = lastDay(); render(); };
$('allDates').onclick = () => { $('dFrom').value = isoDay(new Date(allRows[0].bas)); $('dTo').value = lastDay(); render(); };
$('pdfGuv').onclick = () => makePdf('Guvenlik', filtered());
$('pdfOgr').onclick = () => makePdf('Ogretmen', filtered());
$('addRow').onclick = () => openEditor(null);
$('archSearch').oninput = renderArchive;
$('backup').onclick = exportBackup;

let pendingLogo;
$('sLogo').onchange = async (e) => {
  if (!e.target.files[0]) return;
  pendingLogo = await readLogo(e.target.files[0]);
  $('logoPrev').src = pendingLogo; $('logoPrev').classList.remove('hidden');
};
$('logoDel').onclick = async () => { settings.logo = null; pendingLogo = undefined; await kvSet('settings', settings); applySettings(); };
$('sSave').onclick = async () => {
  settings.okul = $('sName').value.trim();
  if (pendingLogo !== undefined) settings.logo = pendingLogo;
  await kvSet('settings', settings); applySettings();
  flash('sMsg', 'Ayarlar kaydedildi.');
};

(async () => {
  settings = (await kvGet('settings')) || settings;
  applySettings();
  allRows = ((await tx('randevular', 'readonly', (s) => s.getAll())) || []).map((r) => ({ ...r, id: nextId++ }));
  sortRows();
  if (allRows.length) defaultRange();
  render();
  if (navigator.storage && navigator.storage.persist) navigator.storage.persist();
  if ('serviceWorker' in navigator && location.protocol !== 'file:') navigator.serviceWorker.register('sw.js');
})();
