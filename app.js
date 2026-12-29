/* فارماکوپه شرکت نفت — جستجوی دارو */
'use strict';

const DATA_URL = 'data/pharmacopoeia.dat';
const PAGE = 60;

const state = {
  tab: 'main',
  mode: 'name',
  query: '',
  lists: {},
  shown: PAGE,
};

const $ = id => document.getElementById(id);

/* ---------- کمک‌یارها ---------- */

function clean(v) {
  return String(v == null ? '' : v)
    .replace(/_x000D_/g, ' ')
    .replace(/\r/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

const faDigits = '۰۱۲۳۴۵۶۷۸۹';
const arDigits = '٠١٢٣٤٥٦٧٨٩';
function normDigits(s) {
  return String(s).replace(/[۰-۹]/g, d => faDigits.indexOf(d))
    .replace(/[٠-٩]/g, d => arDigits.indexOf(d));
}
function faNum(n) {
  return String(n).replace(/\d/g, d => faDigits[d]);
}
function normText(s) {
  return clean(s).toLowerCase().replace(/ي/g, 'ی').replace(/ك/g, 'ک');
}
function esc(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
function field(label, value, numeric) {
  return '<span>' + label + ': <b class="' + (numeric ? 'num' : '') + '">' + esc(value || '—') + '</b></span>';
}

/* ---------- خواندن ZIP و XLSX در مرورگر ---------- */

async function readZip(bytes) {
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let eocd = -1;
  for (let i = bytes.length - 22; i >= 0; i--) {
    if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('فایل ZIP معتبر نیست');
  const count = dv.getUint16(eocd + 10, true);
  let off = dv.getUint32(eocd + 16, true);
  const entries = [];
  const dec = new TextDecoder('utf-8');
  for (let i = 0; i < count; i++) {
    if (dv.getUint32(off, true) !== 0x02014b50) break;
    const entry = {
      method: dv.getUint16(off + 10, true),
      csize: dv.getUint32(off + 20, true),
      name: dec.decode(bytes.subarray(off + 46, off + 46 + dv.getUint16(off + 28, true))),
      lho: dv.getUint32(off + 42, true),
    };
    entries.push(entry);
    off += 46 + dv.getUint16(off + 28, true) + dv.getUint16(off + 30, true) + dv.getUint16(off + 32, true);
  }
  return { bytes, dv, entries, dec };
}

async function entryBytes(zip, entry) {
  const { bytes, dv } = zip;
  const nl = dv.getUint16(entry.lho + 26, true);
  const el = dv.getUint16(entry.lho + 28, true);
  const start = entry.lho + 30 + nl + el;
  const comp = bytes.subarray(start, start + entry.csize);
  if (entry.method === 0) return comp;
  const stream = new Blob([comp]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

function parseSharedStrings(xml) {
  const out = [];
  const re = /<si[^>]*>([\s\S]*?)<\/si>/g;
  let m;
  while ((m = re.exec(xml))) {
    let text = '';
    const tre = /<t[^>]*>([\s\S]*?)<\/t>/g;
    let t;
    while ((t = tre.exec(m[1]))) text += t[1];
    out.push(decodeXml(text));
  }
  return out;
}

function decodeXml(s) {
  return s
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(+n))
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"').replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function colIndex(ref) {
  let n = 0;
  for (const ch of ref) {
    if (ch >= 'A' && ch <= 'Z') n = n * 26 + (ch.charCodeAt(0) - 64);
    else break;
  }
  return n - 1;
}

function parseSheet(xml, shared) {
  const rows = [];
  const rre = /<row[^>]*r="(\d+)"[^>]*>([\s\S]*?)<\/row>/g;
  let m;
  while ((m = rre.exec(xml))) {
    const arr = [];
    const cre = /<c\s[^>]*?(?:\/>|>([\s\S]*?)<\/c>)/g;
    let c;
    while ((c = cre.exec(m[2]))) {
      const tag = c[0];
      const ref = tag.match(/r="([A-Z]+)\d+"/);
      if (!ref) continue;
      const body = c[1] || '';
      const v = body.match(/<v>([\s\S]*?)<\/v>/);
      let value = '';
      if (v) {
        value = /t="s"/.test(tag) ? (shared[+v[1]] || '') : decodeXml(v[1]);
      } else {
        const inline = body.match(/<t[^>]*>([\s\S]*?)<\/t>/);
        if (inline) value = decodeXml(inline[1]);
      }
      arr[colIndex(ref[1])] = clean(value);
    }
    rows[+m[1] - 1] = arr;
  }
  return rows;
}

async function readXlsx(zip, entry) {
  const bytes = await entryBytes(zip, entry);
  const inner = await readZip(bytes);
  const sheet = inner.entries.find(e => e.name === 'xl/worksheets/sheet1.xml');
  const strings = inner.entries.find(e => e.name === 'xl/sharedStrings.xml');
  const dec = new TextDecoder('utf-8');
  const shared = strings ? parseSharedStrings(dec.decode(await entryBytes(inner, strings))) : [];
  return parseSheet(dec.decode(await entryBytes(inner, sheet)), shared);
}

/* ---------- تبدیل ردیف‌های اکسل به دارو ---------- */

function row(r, cols) {
  const obj = {};
  for (const key of Object.keys(cols)) obj[key] = clean(r[cols[key]]);
  return obj;
}

function buildList(id, title, source, rows, notes) {
  return {
    id,
    title,
    source,
    notes: notes || [],
    drugs: rows.filter(d => d.inn).map((d, i) => {
      d.uid = id + '-' + i;
      d.nameL = normText(d.inn);
      d.brandL = normText(d.brand);
      d.codeL = normDigits(d.code);
      d.genL = normDigits(d.gen);
      return d;
    }),
  };
}

function buildLists(sheets) {
  const mainSheet = sheets.find(s => s.name.endsWith('فارماکوپه نهایی 01-1405.xlsx'));
  const vetSheet = sheets.find(s => s.name.includes('جانبازان'));
  const momSheet = sheets.find(s => s.name.includes('مامایی'));

  const mainCols = { code: 0, cond: 1, level: 2, spec: 3, gen: 4, inn: 5, ref: 6 };
  const main = buildList('main', 'فارماکوپه اصلی', 'فارماکوپه نهایی 01-1405',
    mainSheet.rows.slice(2).map(r => row(r, mainCols)));

  const vetCols = { cond: 0, level: 1, spec: 2, code: 3, gen: 3, inn: 4, brand: 5, ref: 6 };
  const vets = buildList('vets', 'جانبازان', 'فارماکوپه جانبازان 01-1405',
    vetSheet.rows.slice(5).map(r => row(r, vetCols)),
    vetSheet.rows.slice(1, 4).map(r => clean(r[0])).filter(t => t.includes('تبصره')));

  // فایل مامایی دو بخش دارد: لیست مامایی و لیست مراکز پزشکیاری (با جابجایی ستون)
  const momDrugs = [];
  let section = 'مامایی';
  for (const r of momSheet.rows.slice(2)) {
    const text = r.map(clean).join(' ');
    if (text.includes('فهرست اقلام دارویی مراکز پزشکیاری')) { section = 'مراکز پزشکیاری'; continue; }
    if (text.includes('کد سیستم جامع نفت')) continue;
    const cols = section === 'مامایی'
      ? { code: 0, cond: 1, level: 3, spec: 4, gen: 5, inn: 6, ref: 7 }
      : { code: 1, cond: 2, level: 3, spec: 4, gen: 5, inn: 6, ref: 7 };
    const d = row(r, cols);
    d.section = section;
    momDrugs.push(d);
  }
  const moms = buildList('moms', 'مامایی و پزشکیاری', 'فارماکوپه مامایی و پزشکیاری 01-1405', momDrugs);

  return { main, vets, moms };
}

/* ---------- جستجو ---------- */

function search(list) {
  const q = clean(state.query);
  if (!q) return [];
  if (state.mode === 'code') {
    const code = normDigits(q).replace(/\D/g, '');
    if (!code) return [];
    const exact = [], starts = [], part = [];
    for (const d of list.drugs) {
      const fields = [d.codeL, d.genL].filter(Boolean);
      if (!fields.length) continue;
      if (fields.some(f => f === code)) exact.push(d);
      else if (fields.some(f => f.startsWith(code))) starts.push(d);
      else if (fields.some(f => f.includes(code))) part.push(d);
    }
    return exact.concat(starts, part);
  }
  const tokens = normText(q).split(' ').filter(Boolean);
  if (!tokens.length) return [];
  const starts = [], part = [];
  for (const d of list.drugs) {
    const hay = d.nameL + ' ' + d.brandL;
    if (!tokens.every(t => hay.includes(t))) continue;
    if (tokens.every(t => d.nameL.startsWith(t) || d.nameL.includes(' ' + t) || d.brandL.startsWith(t))) starts.push(d);
    else part.push(d);
  }
  return starts.concat(part);
}

/* ---------- نمایش ---------- */

function highlight(text, query) {
  const safe = esc(text);
  if (!query) return safe;
  if (state.mode === 'code') {
    const code = normDigits(query).replace(/\D/g, '');
    if (!code) return safe;
    return safe.split(code).join('<mark>' + code + '</mark>');
  }
  let out = safe;
  const tokens = normText(query).split(' ').filter(Boolean).sort((a, b) => b.length - a.length);
  for (const t of tokens) {
    const rx = new RegExp('(' + t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + ')', 'ig');
    out = out.replace(/(<[^>]*>)|([^<]+)/g, (m, tag, chunk) =>
      tag ? tag : chunk.replace(rx, '<mark>$1</mark>'));
  }
  return out;
}

function card(d, query) {
  const badges = [];
  if (d.level) badges.push('<span class="badge level">' + esc(d.level) + '</span>');
  if (d.cond) badges.push('<span class="badge cond">' + esc(d.cond) + '</span>');
  if (d.spec) badges.push('<span class="badge">' + esc(d.spec) + '</span>');
  if (d.section) badges.push('<span class="badge">' + esc(d.section) + '</span>');
  const meta = [];
  if (d.code) meta.push(field(state.tab === 'vets' ? 'کد' : 'کد سیستم جامع نفت', highlight(d.code, query), true));
  if (state.tab !== 'vets' && d.gen) meta.push(field('کد ژنریک', highlight(d.gen, query), true));
  if (d.ref) meta.push(field('ردیف', d.ref, true));
  return '<article class="card">' +
    '<h3 class="drug-name">' + highlight(d.inn, query) + '</h3>' +
    (d.brand ? '<p class="drug-brand">' + highlight(d.brand, query) + '</p>' : '') +
    (badges.length ? '<div class="badges">' + badges.join('') + '</div>' : '') +
    '<div class="meta-row">' + meta.join('') + '</div>' +
    '</article>';
}

function render() {
  const list = state.lists[state.tab];
  const results = search(list);
  const shown = results.slice(0, state.shown);
  $('results').innerHTML = shown.length
    ? shown.map(d => card(d, state.query)).join('')
    : '<p class="empty">' + (clean(state.query)
        ? 'دارویی با این مشخصات در این لیست یافت نشد.'
        : 'نام یا کد دارو را وارد کنید تا شرایط آن نمایش داده شود.') + '</p>';
  $('meta').textContent = clean(state.query)
    ? faNum(results.length) + ' نتیجه برای «' + clean(state.query) + '» در ' + list.title
    : faNum(list.drugs.length) + ' دارو در ' + list.title;
  $('more').hidden = results.length <= state.shown;
  $('clear').hidden = !state.query;
}

function renderTabs() {
  $('tabs').innerHTML = Object.values(state.lists).map(l =>
    '<button type="button" data-tab="' + l.id + '" class="' + (l.id === state.tab ? 'active' : '') + '">' +
    l.title + ' <span class="count">(' + faNum(l.drugs.length) + ')</span></button>').join('');
}

function switchTab(id) {
  state.tab = id;
  state.shown = PAGE;
  renderTabs();
  const list = state.lists[id];
  const isVets = id === 'vets';
  $('q').placeholder = state.mode === 'code'
    ? (isVets ? 'کد دارو را وارد کنید (مثلاً 7392)' : 'کد سیستم جامع نفت یا ژنریک (مثلاً 9185011422)')
    : (isVets ? 'نام دارو یا نام تجاری (مثلاً ACUAISS)' : 'نام دارو به انگلیسی (مثلاً ACETAMINOPHEN)');
  const notes = $('notes');
  if (list.notes.length) {
    $('notes-body').innerHTML = list.notes.map(n => '<p>' + esc(n) + '</p>').join('');
    notes.hidden = false;
  } else notes.hidden = true;
  render();
}

/* ---------- اجرا ---------- */

async function init() {
  $('loading').hidden = false;
  $('error').hidden = true;
  try {
    const res = await fetch(DATA_URL);
    if (!res.ok) throw new Error('HTTP ' + res.status);
    const zip = await readZip(new Uint8Array(await res.arrayBuffer()));
    const sheets = [];
    for (const entry of zip.entries) {
      if (!entry.name.endsWith('.xlsx') || entry.name.includes('~$') || entry.name.includes('تغییرات')) continue;
      sheets.push({ name: entry.name, rows: await readXlsx(zip, entry) });
    }
    state.lists = buildLists(sheets);
    $('loading').hidden = true;
    $('app').hidden = false;
    switchTab('main');
    $('q').focus();
  } catch (err) {
    $('loading').hidden = true;
    $('error').hidden = false;
    $('error-text').textContent = 'بارگذاری داده‌های فارماکوپه ممکن نشد. اتصال اینترنت را بررسی کنید. (' + err.message + ')';
  }
}

let timer;
$('q').addEventListener('input', e => {
  clearTimeout(timer);
  timer = setTimeout(() => {
    state.query = e.target.value;
    state.shown = PAGE;
    render();
  }, 130);
});
$('clear').addEventListener('click', () => {
  $('q').value = '';
  state.query = '';
  state.shown = PAGE;
  render();
  $('q').focus();
});
$('mode').addEventListener('click', e => {
  const btn = e.target.closest('button[data-mode]');
  if (!btn) return;
  clearTimeout(timer);
  state.mode = btn.dataset.mode;
  state.query = $('q').value;
  $('q').inputMode = state.mode === 'code' ? 'numeric' : 'text';
  [...$('mode').children].forEach(b => b.classList.toggle('active', b === btn));
  switchTab(state.tab);
  $('q').focus();
});
$('tabs').addEventListener('click', e => {
  const btn = e.target.closest('button[data-tab]');
  if (btn) switchTab(btn.dataset.tab);
});
$('more').addEventListener('click', () => {
  state.shown += PAGE;
  render();
});
$('retry').addEventListener('click', init);

init();
