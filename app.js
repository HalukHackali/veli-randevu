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
  const multi = multiInfo();
  updateDayLabels();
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
      const m = multi.get(r.id);
      const mark = (r.duzenlendi ? ' <span class="ed">düzenlendi</span>' : '') +
        (m ? ` <span class="multi">aynı gün ${m.n} görüşme (${m.i}/${m.n})</span>` : '');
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
  const multi = multiInfo();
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
        { stack: [{ text: r.ogrenci }, ...(multi.get(r.id) ? [{
          text: (() => { const m = multi.get(r.id); return `Aynı gün ${m.n} görüşme (${m.i}/${m.n}) · ` +
            m.list.filter((x) => x !== r).map((x) => `${hm(new Date(x.bas))} ${soyad(x.ogretmen)}`).join(', '); })(),
          fontSize: 7.5, bold: true, color: '#b42318', margin: [0, 1, 0, 0] }] : [])], fillColor: fill },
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
  const span = isoDay(a) === isoDay(b) ? f(b) : `${f(a)}-${f(b)}`;
  return `Veli_Gorusme_${kind}_${span}.${b.getFullYear()}.pdf`;
}

async function makePdf(kind, rows) {
  const def = kind === 'Guvenlik' ? guvenlikDoc(rows) : kind === 'Ozet' ? summaryDoc() : ogretmenDoc(rows);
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

/* ---------- Aynı gün birden çok görüşme ---------- */
// Anahtar: gün + öğrenci (veli adı çoğu kayıtta boş olduğundan öğrenci esas alınır).
function multiInfo() {
  const g = new Map();
  allRows.forEach((r) => {
    const k = isoDay(new Date(r.bas)) + '|' + r.ogrenci;
    if (!g.has(k)) g.set(k, []);
    g.get(k).push(r);
  });
  const info = new Map();
  for (const list of g.values()) {
    if (list.length < 2) continue;
    list.sort((a, b) => a.bas - b.bas);
    list.forEach((r, i) => info.set(r.id, { n: list.length, i: i + 1, list }));
  }
  return info;
}
const tc = (s) => String(s || '').toLocaleLowerCase('tr').replace(/(^|[\s-])(\S)/g, (m, a, b) => a + b.toLocaleUpperCase('tr'));
const soyad = (s) => tc(String(s).split(' ').pop());

/* ---------- Günlük güvenlik listesi ---------- */
function nextSchoolDay() {
  const d = new Date();
  do d.setDate(d.getDate() + 1); while (d.getDay() === 0 || d.getDay() === 6);
  return d;
}
function updateDayLabels() {
  const t = new Date(), n = nextSchoolDay();
  const cnt = (d) => allRows.filter((r) => isoDay(new Date(r.bas)) === isoDay(d)).length;
  $('dayTodayLbl').textContent = `${trDay(t)} ${GUNLER[t.getDay()]} · ${cnt(t)} randevu`;
  $('dayNext').firstChild.textContent = n.getDate() === new Date(t.getTime() + 864e5).getDate() ? 'Yarının güvenlik listesi' : `${GUNLER[n.getDay()]} günün güvenlik listesi`;
  $('dayNextLbl').textContent = `${trDay(n)} ${GUNLER[n.getDay()]} · ${cnt(n)} randevu`;
}
async function dayPdf(d) {
  const k = isoDay(d);
  $('dFrom').value = k; $('dTo').value = k; render();
  const rows = filtered();
  if (!rows.length) { flash('msg', `${trDay(d)} ${GUNLER[d.getDay()]} için randevu yok.`); return; }
  await makePdf('Guvenlik', rows);
}
$('dayToday').onclick = () => dayPdf(new Date());
$('dayNext').onclick = () => dayPdf(nextSchoolDay());

/* ---------- Öğretmene hazır mesaj ---------- */
function teacherMessage(name, rows) {
  const lines = rows.map((r) => {
    const d = new Date(r.bas);
    let t = `• ${pad(d.getDate())}.${pad(d.getMonth() + 1)} ${GUNLER[d.getDay()]} ${hm(d)}–${hm(new Date(r.bit))} · ${tc(r.ogrenci)}`;
    if (r.veli) t += ` (Veli: ${tc(r.veli)})`;
    if (r.yer) t += ` · ${r.yer}`;
    if (r.konu) t += ` · ${r.konu}`;
    if (r.not) t += `\n   Not: ${r.not}`;
    return t;
  });
  const range = rangeText(rows);
  return `Sayın ${tc(name)},\n${range.includes('–') ? range + ' tarihleri arasındaki' : range + ' tarihli'} veli görüşme randevularınız:\n\n` +
    lines.join('\n') + '\n\nİyi çalışmalar.' + (settings.okul ? `\n${settings.okul} İdaresi` : '');
}
function openMessages() {
  const rows = filtered();
  const groups = new Map();
  rows.forEach((r) => { if (!groups.has(r.ogretmen)) groups.set(r.ogretmen, []); groups.get(r.ogretmen).push(r); });
  $('msgRange').textContent = `${rangeText(rows)} · ${groups.size} öğretmen. "Paylaş" ile WhatsApp/Mesajlar'dan kişiyi seçin.`;
  const list = $('msgList');
  list.innerHTML = '';
  for (const name of [...groups.keys()].sort(trCmp)) {
    const text = teacherMessage(name, groups.get(name));
    const box = document.createElement('div');
    box.className = 'tmsg';
    box.innerHTML = `<b>${esc(tc(name))}</b> <span class="muted">· ${groups.get(name).length} randevu</span>`;
    const ta = document.createElement('textarea');
    ta.rows = Math.min(8, groups.get(name).length + 4); ta.value = text;
    const row = document.createElement('div'); row.className = 'row';
    const mk = (t, cls, fn) => { const b = document.createElement('button'); b.className = 'btn sm ' + cls; b.textContent = t; b.onclick = fn; row.appendChild(b); };
    if (navigator.share) mk('Paylaş', '', async () => { try { await navigator.share({ text: ta.value }); } catch (e) { /* vazgeçildi */ } });
    mk('Kopyala', 'sec', async (e) => {
      try { await navigator.clipboard.writeText(ta.value); } catch { ta.select(); document.execCommand('copy'); }
      e.target.textContent = 'Kopyalandı ✓'; setTimeout(() => (e.target.textContent = 'Kopyala'), 1500);
    });
    box.append(ta, row);
    list.appendChild(box);
  }
  $('msgDlg').showModal();
}
$('msgOpen').onclick = openMessages;
$('msgClose').onclick = () => $('msgDlg').close();

/* ---------- Dönem özeti ---------- */
function schoolYearPresets() {
  const now = new Date();
  const y = now.getMonth() >= 8 ? now.getFullYear() : now.getFullYear() - 1; // eğitim yılı Eylül'de başlar
  const P = (label, a, b) => ({ label, a, b });
  const out = [
    P(`${y}-${y + 1} 1. dönem`, `${y}-09-01`, `${y + 1}-01-31`),
    P(`${y}-${y + 1} 2. dönem`, `${y + 1}-02-01`, `${y + 1}-06-30`),
    P(`${y}-${y + 1} eğitim yılı`, `${y}-09-01`, `${y + 1}-08-31`),
    P(`${y - 1}-${y} eğitim yılı`, `${y - 1}-09-01`, `${y}-08-31`),
    P('Bu ay', isoDay(new Date(now.getFullYear(), now.getMonth(), 1)), isoDay(new Date(now.getFullYear(), now.getMonth() + 1, 0))),
  ];
  if (allRows.length) out.push(P('Tüm arşiv', isoDay(new Date(allRows[0].bas)), lastDay()));
  out.push(P('Özel aralık', '', ''));
  return out;
}
function initSummary() {
  const sel = $('oPreset');
  const ps = schoolYearPresets();
  const cur = sel.value;
  sel.innerHTML = ps.map((p, i) => `<option value="${i}">${p.label}</option>`).join('');
  if (cur !== '' && cur < ps.length) sel.value = cur;
  else {
    // Bugünün düştüğü dönemi seç.
    const t = isoDay(new Date());
    sel.value = String(Math.max(0, ps.findIndex((p) => p.a <= t && t <= p.b)));
    applyPreset();
  }
  renderSummary();
}
function applyPreset() {
  const p = schoolYearPresets()[+$('oPreset').value];
  if (p && p.a) { $('oFrom').value = p.a; $('oTo').value = p.b; }
}
function summaryData() {
  const f = $('oFrom').value, t = $('oTo').value;
  const rows = allRows.filter((r) => { const d = isoDay(new Date(r.bas)); return (!f || d >= f) && (!t || d <= t); });
  const count = (keyFn) => {
    const m = new Map();
    rows.forEach((r) => { const k = keyFn(r) || '(belirtilmemiş)'; m.set(k, (m.get(k) || 0) + 1); });
    return [...m.entries()].sort((a, b) => b[1] - a[1] || trCmp(a[0], b[0]));
  };
  const teachers = new Map();
  rows.forEach((r) => {
    const x = teachers.get(r.ogretmen) || { n: 0, ders: new Set(), ogr: new Set() };
    x.n++; if (r.ders) x.ders.add(r.ders); x.ogr.add(r.ogrenci);
    teachers.set(r.ogretmen, x);
  });
  const months = new Map();
  rows.forEach((r) => {
    const d = new Date(r.bas), k = `${d.getFullYear()}-${pad(d.getMonth() + 1)}`;
    months.set(k, (months.get(k) || 0) + 1);
  });
  return {
    f, t, rows,
    ogrenci: new Set(rows.map((r) => r.ogrenci)).size,
    veliBos: rows.filter((r) => !r.veli).length,
    teachers: [...teachers.entries()].sort((a, b) => b[1].n - a[1].n || trCmp(a[0], b[0])),
    konu: count((r) => r.konu),
    ders: count((r) => r.ders),
    months: [...months.entries()].sort((a, b) => a[0].localeCompare(b[0]))
      .map(([k, n]) => { const [y, m] = k.split('-'); return [`${AYLAR[+m - 1]} ${y}`, n]; }),
    students: count((r) => r.ogrenci).filter(([, n]) => n >= 3),
  };
}
function renderSummary() {
  const S = summaryData();
  const out = $('oOut');
  if (!S.rows.length) { out.innerHTML = '<div class="card muted">Bu aralıkta arşivde randevu yok.</div>'; $('oPdf').disabled = true; return; }
  $('oPdf').disabled = false;
  const pct = (n) => `<span class="pct">%${Math.round((n / S.rows.length) * 100)}</span>`;
  const tbl = (head, rows) => `<table><tr>${head.map((h) => `<th>${h}</th>`).join('')}</tr>${rows.map((r) => `<tr>${r.map((c) => `<td>${c}</td>`).join('')}</tr>`).join('')}</table>`;
  out.innerHTML =
    `<div class="card"><div class="stats" style="margin:0">
      <div class="stat"><b>${S.rows.length}</b>görüşme</div>
      <div class="stat"><b>${S.teachers.length}</b>öğretmen</div>
      <div class="stat"><b>${S.ogrenci}</b>öğrenci</div>
      <div class="stat"><b>${S.months.length}</b>ay</div>
      <div class="stat ${S.veliBos ? 'warn' : ''}"><b>%${Math.round((S.veliBos / S.rows.length) * 100)}</b>veli adı boş</div>
    </div><p class="muted" style="margin:8px 0 0">${rangeText(S.rows)}</p></div>
    <div class="ogrid">
      <div class="card"><h3>Öğretmenlere göre</h3>${tbl(['Öğretmen', 'Ders', 'Görüşme', 'Öğrenci'],
        S.teachers.map(([n, x]) => [esc(n), esc([...x.ders].join(', ')), `${x.n} ${pct(x.n)}`, x.ogr.size]))}</div>
      <div class="card"><h3>Görüşme konusuna göre</h3>${tbl(['Konu', 'Görüşme'], S.konu.map(([k, n]) => [esc(k), `${n} ${pct(n)}`]))}
        <h3 style="margin-top:16px">Aylara göre</h3>${tbl(['Ay', 'Görüşme'], S.months.map(([k, n]) => [k, n]))}</div>
      <div class="card"><h3>Derse göre</h3>${tbl(['Ders', 'Görüşme'], S.ders.map(([k, n]) => [esc(k), `${n} ${pct(n)}`]))}</div>
      <div class="card"><h3>3 ve daha fazla görüşmesi olan öğrenciler</h3>${S.students.length
        ? tbl(['Öğrenci', 'Görüşme'], S.students.map(([k, n]) => [esc(k), n])) : '<span class="muted">Yok.</span>'}</div>
    </div>`;
}
function summaryDoc() {
  const S = summaryData();
  const pct = (n) => `%${Math.round((n / S.rows.length) * 100)}`;
  const T = (title, head, body, widths) => ({
    unbreakable: body.length < 25,
    stack: [
      { text: title, bold: true, fontSize: 11, color: COLOR, margin: [0, 10, 0, 4] },
      { table: { headerRows: 1, widths, body: [head.map((h) => ({ text: h, bold: true, fillColor: HEAD })), ...body] }, layout: tableLayout },
    ],
  });
  const preset = schoolYearPresets()[+$('oPreset').value];
  return {
    pageSize: 'A4', pageMargins: [30, 30, 30, 34],
    defaultStyle: { font: 'Roboto', fontSize: 9 },
    content: [
      ...header('Veli Görüşmeleri — Dönem Özeti' + (preset && preset.a ? ` (${preset.label})` : ''), S.rows),
      { columns: [
        ['Toplam görüşme', S.rows.length], ['Öğretmen', S.teachers.length], ['Öğrenci', S.ogrenci],
        ['Veli adı boş', `${S.veliBos} (${pct(S.veliBos)})`],
      ].map(([k, v]) => ({ stack: [{ text: String(v), bold: true, fontSize: 16, color: COLOR }, { text: k, color: '#555' }] })) },
      T('Öğretmenlere göre', ['Öğretmen', 'Ders', 'Görüşme', 'Pay', 'Öğrenci'],
        S.teachers.map(([n, x]) => [n, [...x.ders].join(', '), x.n, pct(x.n), x.ogr.size]), ['*', '*', 50, 40, 45]),
      { columns: [
        T('Görüşme konusuna göre', ['Konu', 'Görüşme', 'Pay'], S.konu.map(([k, n]) => [k, n, pct(n)]), ['*', 45, 35]),
        T('Aylara göre', ['Ay', 'Görüşme'], S.months.map(([k, n]) => [k, n]), ['*', 45]),
      ], columnGap: 16 },
      { columns: [
        T('Derse göre', ['Ders', 'Görüşme', 'Pay'], S.ders.map(([k, n]) => [k, n, pct(n)]), ['*', 45, 35]),
        S.students.length
          ? T('3+ görüşmesi olan öğrenciler', ['Öğrenci', 'Görüşme'], S.students.map(([k, n]) => [k, n]), ['*', 45])
          : { text: '' },
      ], columnGap: 16 },
    ],
    footer,
    info: { title: 'Veli Görüşmeleri - Özet ' + rangeText(S.rows) },
  };
}
$('oPreset').onchange = () => { applyPreset(); renderSummary(); };
$('oFrom').onchange = $('oTo').onchange = () => { $('oPreset').value = String(schoolYearPresets().length - 1); renderSummary(); };
$('oPdf').onclick = () => makePdf('Ozet', summaryData().rows);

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
  ['yeni', 'arsiv', 'ozet', 'ayar'].forEach((t) => $('tab-' + t).classList.toggle('hidden', t !== b.dataset.tab));
  if (b.dataset.tab === 'arsiv') renderArchive();
  if (b.dataset.tab === 'ozet') initSummary();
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
