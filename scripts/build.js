const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');

const ROOT       = path.resolve(__dirname, '..');
const EXCEL_PATH = path.join(ROOT, 'data', 'ochagi.xlsx');
const TEMPLATE   = path.join(ROOT, 'templates', 'index.template.html');
const DIST_DIR   = path.join(ROOT, 'dist');
const DIST_FILE  = path.join(DIST_DIR, 'index.html');

const sleep = ms => new Promise(r => setTimeout(r, ms));

// ---------- Утилиты ----------
function parseCoords(raw) {
  if (raw == null) return null;
  const s = String(raw).trim();
  if (!s) return null;
  const m = s.match(/-?\d+(?:[.,]\d+)?/g);
  if (!m || m.length < 2) return null;
  let a = parseFloat(m[0].replace(',', '.'));
  let b = parseFloat(m[1].replace(',', '.'));
  if (!isFinite(a) || !isFinite(b)) return null;
  let lat, lon;
  if (Math.abs(a) > 90 && Math.abs(b) <= 90) { lat = b; lon = a; }
  else { lat = a; lon = b; }
  if (Math.abs(lat) > 90 || Math.abs(lon) > 180) return null;
  return [lat, lon];
}

function fmtDate(v) {
  if (v == null || v === '') return '';
  if (v instanceof Date && !isNaN(v)) return v.toLocaleDateString('ru-RU');
  const s = String(v).trim();
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return `${m[3]}.${m[2]}.${m[1]}`;
  return s;
}

const COLS = [
  { key: 'coords',     test: h => /координат/i.test(h) },
  { key: 'district',   test: h => /район/i.test(h) },
  { key: 'org',        test: h => /учрежден/i.test(h) },
  { key: 'nosology',   test: h => /нозолог/i.test(h) },
  { key: 'total',      test: h => /всего/i.test(h) },
  { key: 'active',     test: h => /действующ/i.test(h) },
  { key: 'openDate',   test: h => /открыт/i.test(h) },
  { key: 'classClose', test: h => /закрыт/i.test(h) && /класс/i.test(h) },
  { key: 'closeDate',  test: h => /закрыт/i.test(h) && !/класс/i.test(h) },
  { key: 'classes',    test: h => /задействован/i.test(h) },
  { key: 'decode',     test: h => /расшифровк/i.test(h) },
  { key: 'samples',    test: h => /отбор\s*проб/i.test(h) }
];

function mapColumns(header) {
  const idx = {};
  header.forEach((h, i) => {
    if (!h) return;
    for (const c of COLS) {
      if (idx[c.key] != null) continue;
      if (c.test(h)) { idx[c.key] = i; break; }
    }
  });
  return idx;
}

// ---------- Геокодирование ----------
const BBOX_PHOTON   = '36.5,43.5,42.0,47.0';
const VIEWBOX_NOMIN = '36.5,47.0,42.0,43.5';

async function queryPhoton(q, bounded) {
  let url = 'https://photon.komoot.io/api/?limit=1&lang=ru&q=' + encodeURIComponent(q);
  if (bounded) url += '&bbox=' + BBOX_PHOTON;
  try {
    const res = await fetch(url);
    if (!res.ok) return null;
    const data = await res.json();
    const f = data && data.features && data.features[0];
    if (!f || !f.geometry) return null;
    const [lon, lat] = f.geometry.coordinates;
    if (bounded && (lat < 43.5 || lat > 47 || lon < 36.5 || lon > 42)) return null;
    return { lat, lon };
  } catch (e) { return null; }
}

async function queryNominatim(q, bounded) {
  let url = 'https://nominatim.openstreetmap.org/search?format=json&limit=1&accept-language=ru&q=' + encodeURIComponent(q);
  if (bounded) url += '&viewbox=' + VIEWBOX_NOMIN + '&bounded=1';
  try {
    const res = await fetch(url, {
      headers: {
        'Accept': 'application/json',
        'User-Agent': 'map-ochagov-build/1.0 (github-actions)'
      }
    });
    if (!res.ok) return null;
    const data = await res.json();
    if (!Array.isArray(data) || !data.length) return null;
    return { lat: parseFloat(data[0].lat), lon: parseFloat(data[0].lon) };
  } catch (e) { return null; }
}

async function geocodeInstitution(inst, district) {
  const tries = [
    { q: `${inst}, ${district} район, Краснодарский край, Россия`, bounded: true },
    { q: `${inst}, Краснодарский край, Россия`,                    bounded: true }
  ];
  for (const t of tries) {
    let r = await queryPhoton(t.q, t.bounded);
    if (!r) r = await queryNominatim(t.q, t.bounded);
    if (r) return r;
    await sleep(1100);
  }
  return null;
}

async function geocodeDistrict(district) {
  if (!district) return null;
  const q = `${district} район, Краснодарский край, Россия`;
  let r = await queryPhoton(q, true);
  if (!r) r = await queryNominatim(q, true);
  return r;
}

// ---------- Сборка ----------
async function main() {
  if (!fs.existsSync(EXCEL_PATH)) {
    throw new Error('Не найден data/ochagi.xlsx — положите Excel в папку data/');
  }

  const buf = fs.readFileSync(EXCEL_PATH);
  const wb = XLSX.read(buf, { type: 'buffer', cellDates: true });
  const ws = wb.Sheets[wb.SheetNames[0]];
  if (!ws) throw new Error('Не найден первый лист');

  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true, blankrows: false });
  if (!rows.length) throw new Error('Лист пустой');

  let hIdx = rows.findIndex(r => r.some(c => /координат/i.test(String(c || ''))));
  if (hIdx < 0) hIdx = 0;
  const header = rows[hIdx].map(c => String(c == null ? '' : c).trim());
  const idx = mapColumns(header);
  console.log('Колонки:', idx);

  const records = [];
  let skipped = 0, geocoded = 0, geoFailed = 0;

  for (let i = hIdx + 1; i < rows.length; i++) {
    const r = rows[i] || [];
    const get = k => (idx[k] != null ? r[idx[k]] : '');

    const district  = String(get('district') || '').trim();
    const nosology  = String(get('nosology') || '').trim();
    const org       = String(get('org') || '').trim();

    if (!district && !nosology && !org) continue; // пустая строка

    let ll = parseCoords(get('coords'));

    if (!ll && org) {
      console.log(`  Геокодирую: ${org}...`);
      const g = await geocodeInstitution(org, district);
      if (g) { ll = [g.lat, g.lon]; geocoded++; console.log(`    → ${ll[0].toFixed(5)}, ${ll[1].toFixed(5)}`); }
      else   { geoFailed++; console.log('    → не найдено'); }
      await sleep(1100);
    }

    if (!ll && district && !org) {
      // Нет ни координат, ни учреждения — пробуем центр района
      const d = await geocodeDistrict(district);
      if (d) { ll = [d.lat + (Math.random()-0.5)*0.01, d.lon + (Math.random()-0.5)*0.01]; geocoded++; }
      else geoFailed++;
      await sleep(1100);
    }

    if (!ll) { skipped++; continue; }

    records.push({
      ll,
      district:  district  || 'Район не указан',
      nosology:  nosology  || 'Нозология не указана',
      org,
      total:     get('total'),
      active:    get('active'),
      openDate:  fmtDate(get('openDate')),
      closeDate: fmtDate(get('closeDate')),
      classes:   get('classes'),
      decode:    get('decode'),
      classClose: fmtDate(get('classClose')),
      samples:   get('samples')
    });
  }

  if (!records.length) throw new Error('Не найдено ни одной записи с координатами');

  const meta = {
    builtAt: new Date().toISOString(),
    source: 'data/ochagi.xlsx',
    total: records.length,
    skipped,
    geocoded,
    geoFailed
  };

  console.log(`\nИтого: записей ${records.length}, геокодировано ${geocoded}, ` +
              `не найдено ${geoFailed}, пропущено ${skipped}`);

  const template = fs.readFileSync(TEMPLATE, 'utf8');
  const injection = `window.__DATA__ = ${JSON.stringify(records)};\nwindow.__META__ = ${JSON.stringify(meta)};`;
  const html = template.replace('/*__DATA__*/', injection);

  fs.mkdirSync(DIST_DIR, { recursive: true });
  fs.writeFileSync(DIST_FILE, html, 'utf8');
  console.log(`Собрано: ${DIST_FILE}`);
}

main().catch(err => {
  console.error(err);
  process.exit(1);
});