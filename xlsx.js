// Чтение .xlsx без библиотек (zip + XML) и разбор таблицы программы от тренера.
// Работает и в браузере, и в Node 18+ (нужны Blob, Response, DecompressionStream).

export async function unzip(buf) {
  const u8 = new Uint8Array(buf);
  const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
  let eocd = -1;
  for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) {
    if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('Файл не похож на .xlsx');
  const count = dv.getUint16(eocd + 10, true);
  let p = dv.getUint32(eocd + 16, true);
  const dec = new TextDecoder();
  const files = {};
  for (let k = 0; k < count; k++) {
    if (dv.getUint32(p, true) !== 0x02014b50) throw new Error('Повреждённый .xlsx');
    const method = dv.getUint16(p + 10, true);
    const csize = dv.getUint32(p + 20, true);
    const nlen = dv.getUint16(p + 28, true), elen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true);
    const off = dv.getUint32(p + 42, true);
    files[dec.decode(u8.subarray(p + 46, p + 46 + nlen))] = { method, csize, off };
    p += 46 + nlen + elen + clen;
  }
  return {
    async text(name) {
      const f = files[name];
      if (!f) return null;
      const start = f.off + 30 + dv.getUint16(f.off + 26, true) + dv.getUint16(f.off + 28, true);
      const data = u8.subarray(start, start + f.csize);
      if (f.method === 0) return dec.decode(data);
      if (f.method !== 8) throw new Error('Неподдерживаемое сжатие в .xlsx');
      const stream = new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
      return new Response(stream).text();
    },
  };
}

const unesc = (s) => s
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
  .replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16)))
  .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(+d))
  .replace(/&amp;/g, '&');

const textRuns = (xml) => [...xml.matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map((m) => unesc(m[1])).join('');
const attr = (tag, name) => (new RegExp(`\\s${name}="([^"]*)"`).exec(tag) || [])[1];
const colNum = (letters) => [...letters].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);

function parseCells(xml, shared) {
  const rows = new Map();
  for (const m of xml.matchAll(/<c\s([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
    const ref = /r="([A-Z]+)(\d+)"/.exec(m[1]);
    if (!ref) continue;
    const t = attr(' ' + m[1], 't');
    const body = m[2] || '';
    let v = null;
    if (t === 'inlineStr') v = textRuns(body);
    else {
      const vm = /<v>([\s\S]*?)<\/v>/.exec(body);
      if (vm) {
        v = unesc(vm[1]);
        if (t === 's') v = shared[+v];
        else if (!t || t === 'n') v = v !== '' && !isNaN(+v) ? +v : v;
      }
    }
    if (v == null || (typeof v === 'string' && !v.trim())) continue;
    const r = +ref[2];
    if (!rows.has(r)) rows.set(r, new Map());
    rows.get(r).set(colNum(ref[1]), v);
  }
  return [...rows.entries()].sort((a, b) => a[0] - b[0]).map(([, cells]) => cells);
}

/** Возвращает массив листов; лист = массив строк; строка = Map(колонка → значение). */
export async function readXlsx(buf) {
  const zip = await unzip(buf);
  const ssXml = await zip.text('xl/sharedStrings.xml');
  const shared = ssXml ? [...ssXml.matchAll(/<si>([\s\S]*?)<\/si>/g)].map((m) => textRuns(m[1])) : [];
  const wb = (await zip.text('xl/workbook.xml')) || '';
  const rels = (await zip.text('xl/_rels/workbook.xml.rels')) || '';
  const target = {};
  for (const m of rels.matchAll(/<Relationship\s[^>]*>/g)) target[attr(m[0], 'Id')] = attr(m[0], 'Target');
  const sheets = [];
  for (const m of wb.matchAll(/<sheet\s[^>]*>/g)) {
    let path = target[attr(m[0], 'r:id')];
    if (!path) continue;
    path = path.startsWith('/') ? path.slice(1) : 'xl/' + path;
    const xml = await zip.text(path);
    if (xml) sheets.push(parseCells(xml, shared));
  }
  if (!sheets.length) {
    const xml = await zip.text('xl/worksheets/sheet1.xml');
    if (xml) sheets.push(parseCells(xml, shared));
  }
  return sheets;
}

// ---------- разбор программы ----------

export const clean = (s) => String(s ?? '').replace(/\s+/g, ' ').replace(/\(\s+/g, '(').replace(/\s+\)/g, ')').trim();
export const slug = (s) => clean(s).toLowerCase().replace(/ё/g, 'е').replace(/[^a-zа-я0-9]+/g, '-').replace(/^-|-$/g, '');

function range(v) {
  if (v == null) return null;
  if (typeof v === 'number') return [v, v];
  const m = /(\d+)\s*[-–—]\s*(\d+)/.exec(v);
  if (m) return [+m[1], +m[2]];
  const one = /(\d+)/.exec(v);
  return one ? [+one[1], +one[1]] : null;
}

export function parseItem(name, setsV, repsV, restV) {
  name = clean(name);
  const all = [setsV, repsV].map((v) => (v == null ? '' : String(v))).join(' ');
  const min = /(\d+)\s*мин/i.exec(all);
  if (min) return { exId: slug(name), name, kind: 'time', minutes: +min[1] };
  const s = setsV == null ? '' : String(setsV);
  const sets = /^\s*(\d+)/.exec(s);
  const rir = /RIR\s*([\d\s\-–]+)/i.exec(s);
  return {
    exId: slug(name), name, kind: 'strength',
    sets: sets ? +sets[1] : 2,
    rir: rir ? rir[1].replace(/\s/g, '').replace('–', '-') : null,
    reps: range(repsV) || [8, 12],
    rest: range(restV) || [90, 120],
  };
}

/** Ищет блоки «заголовок дня → строка шапки (Упражнение/Подходы/Повторы/Отдых) → упражнения». */
export function parseProgram(sheets) {
  const days = [], notes = [];
  for (const rows of sheets) {
    let cols = null, title = null, day = null;
    for (const row of rows) {
      const entries = [...row.entries()];
      const header = entries.find(([, v]) => typeof v === 'string' && /^упражнени/i.test(v.trim()));
      if (header) {
        const find = (re) => (entries.find(([, v]) => typeof v === 'string' && re.test(v)) || [])[0];
        cols = { name: header[0], sets: find(/подход/i), reps: find(/повтор/i), rest: find(/отдых/i) };
        const used = new Set(Object.values(cols));
        for (const [c, v] of entries) if (!used.has(c) && typeof v === 'string' && !/^\s*№\s*$/.test(v)) notes.push(clean(v));
        day = { id: 'd' + (days.length + 1), name: clean(title) || `День ${days.length + 1}`, items: [] };
        days.push(day);
        title = null;
        continue;
      }
      const nameV = cols && row.get(cols.name);
      if (day && typeof nameV === 'string' && clean(nameV)) {
        day.items.push(parseItem(nameV, row.get(cols.sets), row.get(cols.reps), row.get(cols.rest)));
        continue;
      }
      const texts = entries.filter(([, v]) => typeof v === 'string');
      if (texts.length) { title = texts[0][1]; day = null; cols = null; }
    }
  }
  const filled = days.filter((d) => d.items.length);
  if (!filled.length) throw new Error('Не нашёл в таблице блоков с колонкой «Упражнение»');
  let stepsGoal = null;
  for (const n of notes) {
    const k = /(\d+(?:[.,]\d+)?)\s*к\s*шаг/i.exec(n);
    const full = /(\d{4,})\s*шаг/i.exec(n.replace(/\s(?=\d{3}\b)/g, ''));
    if (k) stepsGoal = Math.round(parseFloat(k[1].replace(',', '.')) * 1000);
    else if (full) stepsGoal = +full[1];
  }
  return { name: 'Программа тренера', notes, stepsGoal, days: filled };
}
