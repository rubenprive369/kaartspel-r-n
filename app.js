'use strict';
/* Kaartspel: 6 dekken, 3 soorten kaarten, 4 levels. Alles blijft op het toestel. */
const SLOTS = 6;
const TYPES = ['gesprek', 'uitdaging', 'aanraken'];
const LABEL = { gesprek: 'Gesprek', uitdaging: 'Uitdaging', aanraken: 'Aanraken' };
const KEY = 'kaartspel-v1';

const $ = id => document.getElementById(id);
function el(tag, cls, text) {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  if (text != null) e.textContent = text;
  return e;
}

/* ---------- opslag ---------- */
function loadStore() {
  try {
    const s = JSON.parse(localStorage.getItem(KEY));
    if (s && s.uploaded && s.games) return s;
  } catch (e) { /* leeg beginnen */ }
  return { uploaded: {}, games: {} };
}
let store = loadStore();
function save() {
  try { localStorage.setItem(KEY, JSON.stringify(store)); }
  catch (e) { toast('Opslaan op dit toestel lukt niet. Je voortgang blijft niet bewaard.'); }
}

let toastTimer;
function toast(msg, ms) {
  const t = $('toast');
  t.textContent = msg;
  t.classList.add('on');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => t.classList.remove('on'), ms || 4000);
}
$('toast').addEventListener('click', () => $('toast').classList.remove('on'));

/* ---------- bestanden inlezen ---------- */
function decodeText(buf) {
  try { return new TextDecoder('utf-8', { fatal: true }).decode(buf); }
  catch (e) { return new TextDecoder('windows-1252').decode(buf); }
}

function parseCSV(text) {
  text = text.replace(/^﻿/, '');
  const first = text.split(/\r?\n/, 1)[0] || '';
  const count = c => first.split(c).length - 1;
  const delim = [';', '\t', ','].sort((a, b) => count(b) - count(a))[0];
  const rows = [];
  let row = [], cell = '', q = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (q) {
      if (c === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else q = false; }
      else cell += c;
    } else if (c === '"') q = true;
    else if (c === delim) { row.push(cell); cell = ''; }
    else if (c === '\n' || c === '\r') {
      if (c === '\r' && text[i + 1] === '\n') i++;
      row.push(cell); cell = '';
      rows.push(row); row = [];
    } else cell += c;
  }
  row.push(cell);
  if (row.some(x => x !== '')) rows.push(row);
  return rows;
}

/* Excel (.xlsx) = zip met XML. Zonder externe bibliotheek, via de ingebouwde DecompressionStream. */
async function unzip(buf) {
  const dv = new DataView(buf), u8 = new Uint8Array(buf);
  let e = -1;
  for (let i = u8.length - 22; i >= Math.max(0, u8.length - 70000); i--) {
    if (dv.getUint32(i, true) === 0x06054b50) { e = i; break; }
  }
  if (e < 0) throw new Error('Dit is geen geldig Excel-bestand.');
  const n = dv.getUint16(e + 10, true);
  let p = dv.getUint32(e + 16, true);
  const files = {};
  for (let k = 0; k < n; k++) {
    if (dv.getUint32(p, true) !== 0x02014b50) break;
    const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true);
    const nl = dv.getUint16(p + 28, true), xl = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true);
    const off = dv.getUint32(p + 42, true);
    const name = new TextDecoder().decode(u8.subarray(p + 46, p + 46 + nl));
    const ds = off + 30 + dv.getUint16(off + 26, true) + dv.getUint16(off + 28, true);
    files[name] = { method, data: u8.subarray(ds, ds + csize) };
    p += 46 + nl + xl + cl;
  }
  return files;
}
async function fileText(f) {
  if (!f) return null;
  if (f.method === 0) return new TextDecoder().decode(f.data);
  const ds = new DecompressionStream('deflate-raw');
  const w = ds.writable.getWriter();
  w.write(f.data); w.close();
  return new TextDecoder().decode(await new Response(ds.readable).arrayBuffer());
}
async function parseXLSX(buf) {
  if (typeof DecompressionStream === 'undefined') throw new Error('Deze browser kan geen Excel lezen. Sla het bestand op als CSV.');
  const files = await unzip(buf);
  const xml = async name => {
    const t = await fileText(files[name]);
    return t ? new DOMParser().parseFromString(t, 'application/xml') : null;
  };
  const sst = await xml('xl/sharedStrings.xml');
  const strings = sst ? [...sst.getElementsByTagName('si')].map(si =>
    [...si.getElementsByTagName('t')].map(t => t.textContent).join('')) : [];
  let sheetName = 'xl/worksheets/sheet1.xml';
  if (!files[sheetName]) sheetName = Object.keys(files).filter(n => /^xl\/worksheets\/[^/]+\.xml$/.test(n)).sort()[0];
  const sheet = await xml(sheetName);
  if (!sheet) throw new Error('Geen werkblad gevonden in het Excel-bestand.');
  const rows = [];
  for (const r of sheet.getElementsByTagName('row')) {
    const row = [];
    for (const c of r.getElementsByTagName('c')) {
      const m = /^([A-Z]+)/.exec(c.getAttribute('r') || '');
      let col = 0;
      if (m) for (const ch of m[1]) col = col * 26 + ch.charCodeAt(0) - 64;
      col = m ? col - 1 : row.length;
      const t = c.getAttribute('t');
      let val = '';
      if (t === 's') val = strings[+(c.getElementsByTagName('v')[0] || {}).textContent] || '';
      else if (t === 'inlineStr') val = [...c.getElementsByTagName('t')].map(x => x.textContent).join('');
      else { const v = c.getElementsByTagName('v')[0]; val = v ? v.textContent : ''; }
      row[col] = val;
    }
    rows.push(Array.from(row, x => x == null ? '' : x));
  }
  return rows;
}

/* rijen -> dek. Geeft { title, cards, errors } of { error } */
function rowsToDeck(rows) {
  rows = rows.filter(r => r.some(x => String(x).trim() !== ''));
  if (!rows.length) return { error: 'Het bestand is leeg.' };
  const head = rows[0].map(h => String(h).trim().toLowerCase());
  const find = (...names) => head.findIndex(h => names.includes(h));
  const ti = find('titel', 'dek', 'dektitel'), tx = find('tekst', 'kaart', 'inhoud');
  const lv = find('level', 'niveau'), ty = find('type', 'soort');
  if (tx < 0 || lv < 0 || ty < 0) {
    return { error: 'Ik vind de kolommen niet. De eerste rij moet bevatten: titel, tekst, level, type.' };
  }
  let title = '';
  const cards = [], errors = [];
  rows.slice(1).forEach((r, i) => {
    const nr = i + 2;
    if (!title && ti >= 0) title = String(r[ti] || '').trim();
    const text = String(r[tx] || '').trim();
    const level = parseInt(String(r[lv] || '').trim(), 10);
    const type = String(r[ty] || '').trim().toLowerCase();
    if (!text) { errors.push('rij ' + nr + ': tekst ontbreekt'); return; }
    if (!(level >= 1 && level <= 4)) { errors.push('rij ' + nr + ': level moet 1 tot 4 zijn'); return; }
    if (!TYPES.includes(type)) { errors.push('rij ' + nr + ': type moet gesprek, uitdaging of aanraken zijn'); return; }
    cards.push({ text, level, type });
  });
  if (!cards.length) return { error: 'Geen enkele geldige kaart gevonden.\n' + errors.slice(0, 5).join('\n') };
  return { title, cards, errors };
}

async function readFile(file) {
  const buf = await file.arrayBuffer();
  const isXlsx = /\.xlsx$/i.test(file.name) || new Uint8Array(buf, 0, 2).join() === '80,75';
  const rows = isXlsx ? await parseXLSX(buf) : parseCSV(decodeText(buf));
  return rowsToDeck(rows);
}

/* ---------- dekken ---------- */
const decks = [];   // index 0..5
async function loadDecks() {
  for (let i = 0; i < SLOTS; i++) {
    let d = store.uploaded[i];
    if (!d) {
      try {
        const r = await fetch('decks/dek' + (i + 1) + '.csv');
        if (r.ok) {
          const parsed = rowsToDeck(parseCSV(decodeText(await r.arrayBuffer())));
          if (!parsed.error) d = parsed;
        }
      } catch (e) { /* geen standaarddek */ }
    }
    decks[i] = d ? { title: d.title || 'Dek ' + (i + 1), cards: d.cards, own: !!store.uploaded[i] }
                 : { title: 'Dek ' + (i + 1), cards: [], own: false };
  }
}

function game(i) {
  let g = store.games[i];
  const n = decks[i].cards.length;
  if (!g || !Array.isArray(g.drawn)) g = store.games[i] = { level: 1, drawn: [] };
  g.drawn = g.drawn.filter(x => x >= 0 && x < n);
  g.level = Math.min(4, Math.max(1, g.level | 0));
  return g;
}
function remaining(i, type) {
  const g = game(i);
  return decks[i].cards.reduce((a, c, k) =>
    a + (c.type === type && c.level === g.level && !g.drawn.includes(k) ? 1 : 0), 0);
}

/* ---------- schermen ---------- */
let cur = -1, openOld = -1;

function show(view) {
  $('home').classList.toggle('on', view === 'home');
  $('game').classList.toggle('on', view === 'game');
}

function renderHome() {
  const g = $('grid');
  g.textContent = '';
  decks.forEach((d, i) => {
    const t = el('div', 'tile');
    t.append(el('div', 't', d.title));
    t.append(el('div', 'n', d.cards.length ? d.cards.length + ' kaarten' : 'Nog geen kaarten'));
    const play = el('button', 'play', 'Spelen');
    play.disabled = !d.cards.length;
    play.onclick = () => openDeck(i);
    t.append(play);
    const small = el('div', 'small');
    const up = el('button', null, d.cards.length ? 'Ander bestand' : 'Dek uploaden');
    up.onclick = () => pickFile(i);
    small.append(up);
    if (d.own) {
      const rs = el('button', null, 'Standaard');
      rs.title = 'Terug naar het meegeleverde dek';
      rs.onclick = async () => {
        if (!confirm('Je eigen dek vervangen door het standaarddek?')) return;
        delete store.uploaded[i]; delete store.games[i]; save();
        await loadDecks(); renderHome();
      };
      small.append(rs);
    }
    t.append(small);
    g.append(t);
  });
  g.append(el('div', 'hint', 'Upload per dek een Excel- of CSV-bestand met de kolommen: titel, tekst, level (1 tot 4) en type (gesprek, uitdaging of aanraken).'));
}

let uploadSlot = -1;
function pickFile(i) { uploadSlot = i; $('file').value = ''; $('file').click(); }
$('file').addEventListener('change', async e => {
  const f = e.target.files[0];
  if (!f || uploadSlot < 0) return;
  try {
    const d = await readFile(f);
    if (d.error) { toast(d.error, 7000); return; }
    store.uploaded[uploadSlot] = { title: d.title, cards: d.cards };
    delete store.games[uploadSlot];
    save();
    await loadDecks();
    renderHome();
    let msg = '"' + decks[uploadSlot].title + '" geladen: ' + d.cards.length + ' kaarten.';
    if (d.errors.length) msg += '\n' + d.errors.length + ' rij(en) overgeslagen:\n' + d.errors.slice(0, 6).join('\n');
    toast(msg, d.errors.length ? 9000 : 4000);
  } catch (err) {
    toast('Dit bestand kon ik niet lezen. ' + (err.message || ''), 7000);
  }
});

function openDeck(i) {
  cur = i; openOld = -1;
  $('gtitle').textContent = decks[i].title;
  show('game');
  renderGame(true);
}

function renderGame(scroll) {
  const g = game(cur), deck = decks[cur];
  $('lvl').textContent = 'Level ' + g.level + (g.level < 4 ? ' ▲' : '');
  $('lvl').disabled = g.level >= 4;

  const pile = $('pile');
  pile.textContent = '';
  if (!g.drawn.length) {
    pile.append(el('div', 'empty', 'Kies hieronder een soort kaart om te beginnen.'));
  }
  g.drawn.forEach((k, pos) => {
    const c = deck.cards[k];
    const isNew = pos === g.drawn.length - 1;
    const card = el('div', 'card ' + c.type + (isNew ? ' new' : ' old' + (openOld === k ? ' open' : '')));
    const h = el('div', 'h');
    h.append(el('span', null, LABEL[c.type]), el('span', null, 'Level ' + c.level));
    card.append(h, el('div', 'x', c.text));
    if (!isNew) card.onclick = () => { openOld = openOld === k ? -1 : k; renderGame(false); };
    pile.append(card);
  });
  if (scroll) pile.scrollTop = pile.scrollHeight;

  const act = $('actions');
  act.textContent = '';
  TYPES.forEach(type => {
    const n = remaining(cur, type);
    const b = el('button', type);
    b.append(LABEL[type]);
    b.append(el('small', null, n ? n + ' over' : 'op'));
    b.disabled = n === 0;
    b.onclick = () => draw(type);
    act.append(b);
  });
}

function draw(type) {
  const g = game(cur);
  const pool = [];
  decks[cur].cards.forEach((c, k) => {
    if (c.type === type && c.level === g.level && !g.drawn.includes(k)) pool.push(k);
  });
  if (!pool.length) { toast('Geen ' + LABEL[type].toLowerCase() + 'kaarten meer op level ' + g.level + '.'); return; }
  g.drawn.push(pool[Math.floor(Math.random() * pool.length)]);
  openOld = -1;
  save();
  renderGame(true);
}

$('back').onclick = () => { show('home'); renderHome(); };
$('lvl').onclick = () => {
  const g = game(cur);
  if (g.level < 4) { g.level++; save(); renderGame(false); toast('Level ' + g.level, 1500); }
};
$('newgame').onclick = () => {
  if (!confirm('Nieuw spel starten? Alle kaarten gaan terug in de stapel en je begint opnieuw op level 1.')) return;
  store.games[cur] = { level: 1, drawn: [] };
  openOld = -1;
  save();
  renderGame(true);
};

/* ---------- start ---------- */
(async function init() {
  await loadDecks();
  renderHome();
  if ('serviceWorker' in navigator && /^https?:$/.test(location.protocol)) {
    navigator.serviceWorker.register('sw.js').catch(() => {});
  }
})();
