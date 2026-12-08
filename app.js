import { readXlsx, parseProgram, slug, clean } from './xlsx.js';

// ================= хранилище =================
const KEY = 'zal.v1';
const PERIOD = () => ({ on: false, hardWeeks: 2, lightWeeks: 1, start: null, startIndex: 0, mode: 'weight', weightDrop: 25, repsDrop: 2 });
const fresh = () => ({ v: 1, program: null, ex: {}, sessions: [], active: null, steps: {}, settings: { sound: true, vibrate: true, wake: false, theme: 'auto', lastExport: null, periodization: PERIOD() } });
function normalize(j) {
  const b = fresh();
  const s = { ...b, ...j, settings: { ...b.settings, ...(j.settings || {}) } };
  const per = { ...PERIOD(), ...(j.settings?.periodization || {}) };
  per.on = !!per.on;
  per.hardWeeks = Math.max(1, Math.round(+per.hardWeeks) || 2);
  per.lightWeeks = Math.max(1, Math.round(+per.lightWeeks) || 1);
  per.startIndex = Math.max(0, Math.round(+per.startIndex) || 0);
  per.start = per.start == null ? null : (+per.start || null);
  per.mode = per.mode === 'reps' ? 'reps' : 'weight';
  per.weightDrop = Math.min(50, Math.max(10, Math.round((+per.weightDrop || 25) / 5) * 5));
  per.repsDrop = Math.min(6, Math.max(1, Math.round(+per.repsDrop) || 2));
  s.settings.periodization = per;
  return s;
}
let S = load();
function load() {
  try {
    const j = JSON.parse(localStorage.getItem(KEY));
    if (j && j.v === 1) return normalize(j);
  } catch (e) { /* пусто или повреждено */ }
  return fresh();
}
let saveTimer;
function save() { clearTimeout(saveTimer); saveTimer = setTimeout(saveNow, 250); }
function saveNow() {
  clearTimeout(saveTimer);
  try { localStorage.setItem(KEY, JSON.stringify(S)); } catch (e) { toast('Не удалось сохранить: ' + e.message); }
}
addEventListener('pagehide', saveNow);
document.addEventListener('visibilitychange', () => { if (document.hidden) saveNow(); else tickRest(); });
navigator.storage?.persist?.().catch(() => {});

// ================= утилиты =================
const $ = (s, r = document) => r.querySelector(s);
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const num = (v) => { if (v === '' || v == null) return null; const n = parseFloat(String(v).replace(',', '.')); return Number.isFinite(n) ? n : null; };
const r2 = (x) => Math.round(x * 100) / 100;
const fmtN = (x) => (x == null ? '' : String(r2(x)).replace('.', ','));
const fmtW = (x) => (x == null ? '—' : fmtN(x));
const dShort = (t) => new Date(t).toLocaleDateString('ru-RU', { day: 'numeric', month: 'short' }).replace('.', '');
const dLong = (t) => new Date(t).toLocaleDateString('ru-RU', { weekday: 'short', day: 'numeric', month: 'long' });
const dFull = (t) => new Date(t).toLocaleDateString('ru-RU', { day: '2-digit', month: '2-digit', year: 'numeric' });
const hhmm = (t) => { const d = new Date(t); return `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`; };
const dayKey = (d = new Date()) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
const startOfDay = (t) => { const d = new Date(t); d.setHours(0, 0, 0, 0); return d.getTime(); };
const weekStart = (t) => { const d = new Date(startOfDay(t)); const wd = (d.getDay() + 6) % 7; d.setDate(d.getDate() - wd); return d.getTime(); };
const monthStart = (t) => { const d = new Date(t); return new Date(d.getFullYear(), d.getMonth(), 1).getTime(); };
const clamp = (v, lo, hi) => Math.min(hi, Math.max(lo, v));
const PHASE_LABEL = { hard: 'Отказная', light: 'Лёгкая' };
const phaseLabel = (p) => PHASE_LABEL[p] || '—';
function ago(t) {
  const n = Math.round((startOfDay(Date.now()) - startOfDay(t)) / 864e5);
  return n === 0 ? 'сегодня' : n === 1 ? 'вчера' : `${n} дн. назад`;
}
const mins = (ms) => Math.max(0, Math.round(ms / 60000));
function elapsed(s) {
  const m = mins((s.end || Date.now()) - s.start);
  if (m > 6 * 60) return s.end ? 'длительность не учтена' : 'больше 6 ч';
  return m < 60 ? `${m} мин` : `${Math.floor(m / 60)} ч ${m % 60} мин`;
}
const rng = (r) => (!r ? '' : r[0] === r[1] ? `${r[0]}` : `${r[0]}–${r[1]}`);
function restTxt(r) {
  if (!r) return '';
  if (r[0] >= 120 && r[0] % 60 === 0 && r[1] % 60 === 0) return `${rng([r[0] / 60, r[1] / 60])} мин`;
  return `${rng(r)} с`;
}
const e1rm = (w, r) => (w && r ? (r === 1 ? w : w * (1 + r / 30)) : null);
const clock = (sec) => { const a = Math.abs(Math.round(sec)); return `${Math.floor(a / 60)}:${String(a % 60).padStart(2, '0')}`; };

let toastT;
function toast(msg) {
  const t = $('#toast'); t.textContent = msg; t.hidden = false;
  clearTimeout(toastT); toastT = setTimeout(() => { t.hidden = true; }, 2600);
}

// Нижний лист с кнопками. Возвращает ключ нажатой кнопки (или null) и корневой элемент.
function sheet({ title, text = '', body = '', buttons = [], focus = true }) {
  return new Promise((resolve) => {
    const bg = document.createElement('div');
    bg.className = 'sheet-bg';
    bg.innerHTML = `<div class="sheet" role="dialog" aria-label="${esc(title)}"><h3>${esc(title)}</h3>${text ? `<p>${text}</p>` : ''}${body}
      ${buttons.map((b) => `<button class="btn ${b.cls || ''}" data-k="${b.key}">${esc(b.label)}</button>`).join('')}
      <button class="btn" data-k="">Отмена</button></div>`;
    const done = (k) => { bg.remove(); resolve({ key: k, el: bg }); };
    bg.addEventListener('click', (e) => {
      if (e.target === bg) return done(null);
      const b = e.target.closest('[data-k]');
      if (b) done(b.dataset.k || null);
    });
    document.body.append(bg);
    bg._resolve = done;
    if (focus) {
      const f = bg.querySelector('input,textarea');
      if (f) setTimeout(() => f.focus(), 50);
    }
  });
}

// ================= модель =================
const finished = () => S.sessions.filter((s) => s.end).sort((a, b) => b.start - a.start);
const activeSession = () => S.sessions.find((s) => s.id === S.active && !s.end) || null;
const sessionById = (id) => S.sessions.find((s) => s.id === id);
const findDay = (id) => S.program?.days.find((d) => d.id === id);

function cyclePhases() {
  const p = S.settings.periodization;
  const h = Math.max(1, Math.round(+p.hardWeeks) || 1);
  const l = Math.max(1, Math.round(+p.lightWeeks) || 1);
  return [...Array(h).fill('hard'), ...Array(l).fill('light')];
}

/** Фаза следующей тренировки: недели без тренировок цикл не сдвигают. */
function phaseForNow(t = Date.now()) {
  const p = S.settings.periodization;
  if (!p.on) return null;
  const phases = cyclePhases();
  const start = +p.start || 0;
  const last = finished().find((s) => s.phaseIndex != null && s.start >= start && s.start <= t);
  let idx;
  if (!last) idx = +p.startIndex || 0;
  else idx = weekStart(last.start) === weekStart(t) ? +last.phaseIndex : +last.phaseIndex + 1;
  idx = ((idx % phases.length) + phases.length) % phases.length;
  return { phase: phases[idx], index: idx };
}

function phaseOptionLabel(phases, i) {
  const ph = phases[i];
  const total = phases.filter((x) => x === ph).length;
  if (total < 2) return phaseLabel(ph);
  const pos = phases.slice(0, i + 1).filter((x) => x === ph).length;
  return `${phaseLabel(ph)} · неделя ${pos}`;
}

function guessStep(name) { return /гантел/i.test(name) ? 2 : 2.5; }
function ensureEx(exId, name) {
  if (!S.ex[exId]) S.ex[exId] = { name, step: guessStep(name), note: '' };
  else S.ex[exId].name = name;
  return S.ex[exId];
}

/** Последнее завершённое выполнение упражнения до момента before. phase='hard' пропускает лёгкие. */
function lastPerf(exId, before = Infinity, skipId = null, phase = null) {
  for (const s of finished()) {
    if (s.start >= before || s.id === skipId) continue;
    if (phase === 'hard' && s.phase === 'light') continue;
    const it = s.items.find((i) => i.exId === exId && i.sets.some((x) => x.done));
    if (it) return { s, it };
  }
  return null;
}

/** Для отказной — последняя отказная; если её нет, последняя любая с пометкой fallback. */
function findLastFor(exId, before, skipId, phase) {
  let last = lastPerf(exId, before, skipId, phase === 'hard' ? 'hard' : null);
  let fallback = false;
  if (phase === 'hard' && !last) {
    last = lastPerf(exId, before, skipId, null);
    fallback = !!last;
  }
  return { last, fallback };
}
function history(exId) {
  return finished().filter((s) => s.items.some((i) => i.exId === exId && i.sets.some((x) => x.done)))
    .map((s) => ({ s, it: s.items.find((i) => i.exId === exId) })).reverse();
}

/**
 * Двойная прогрессия: если в прошлый раз все рабочие подходы добрали верх диапазона —
 * вес + шаг, повторы с низа диапазона; иначе тот же вес и цель добрать повторы.
 */
function suggest(plan, last, step) {
  const lw = last ? last.it.sets.filter((x) => x.type === 'work' && x.done) : [];
  const n = plan.sets || 2, [lo, hi] = plan.reps || [8, 12];
  if (!lw.length) return { sets: Array.from({ length: n }, () => ({ w: null, r: lo })), hint: null };
  const allTop = lw.length >= n && lw.every((x) => (x.r || 0) >= hi);
  const weighted = lw.some((x) => x.w);
  const sets = Array.from({ length: n }, (_, i) => {
    const src = lw[Math.min(i, lw.length - 1)];
    return allTop && weighted ? { w: src.w ? r2(src.w + step) : src.w, r: lo } : { w: src.w, r: src.r || lo };
  });
  let hint;
  const top = Math.max(...lw.map((x) => x.w || 0));
  if (allTop) hint = weighted ? { up: true, text: `↑ +${fmtN(step)} кг: в прошлый раз все рабочие подходы на ${hi}+ повторов` } : { up: true, text: `↑ Все подходы на ${hi}+ — пора усложнять` };
  else if (lw.some((x) => (x.r || 0) < lo)) hint = { text: `В прошлый раз меньше ${lo} повторов — вес оставить или снизить` };
  else hint = { text: `Добирай повторы до ${hi}${top ? ` на ${fmtN(top)} кг` : ''}` };
  return { sets, hint };
}

function roundToStep(w, step) {
  const s = +step || 2.5;
  return r2(Math.round(w / s) * s);
}

function copySets(plan, lw, n) {
  const [lo] = plan.reps || [8, 12];
  return Array.from({ length: n }, (_, i) => {
    const src = lw[Math.min(i, lw.length - 1)];
    return { w: src.w, r: src.r || lo };
  });
}

function fallbackSuggest(plan, last) {
  const n = plan.sets || 2, [lo] = plan.reps || [8, 12];
  const lw = last.it.sets.filter((x) => x.type === 'work' && x.done);
  if (!lw.length) return { sets: Array.from({ length: n }, () => ({ w: null, r: lo })), hint: { text: 'Нет прошлой отказной — заполните веса вручную' } };
  const src = last.s.phase === 'light' ? 'лёгкая' : 'последняя';
  return { sets: copySets(plan, lw, n), hint: { text: `Нет прошлой отказной — взята ${src} ${dShort(last.s.start)}` } };
}

function lightSuggest(plan, last, step, per) {
  const n = plan.sets || 2, [lo] = plan.reps || [8, 12];
  const lw = last ? last.it.sets.filter((x) => x.type === 'work' && x.done) : [];
  if (!lw.length) return { sets: Array.from({ length: n }, () => ({ w: null, r: lo })), hint: { text: 'Нет прошлой тренировки — заполните веса вручную' }, scale: 1 };
  const srcName = last.s.phase === 'hard' ? 'отказной' : last.s.phase === 'light' ? 'лёгкой' : 'последней';
  if (last.s.phase === 'light') return { sets: copySets(plan, lw, n), hint: { text: `Лёгкая неделя: по прошлой лёгкой ${dShort(last.s.start)}` }, scale: 1 };

  const hasWeight = lw.some((x) => x.w != null && x.w > 0);
  if ((per.mode || 'weight') === 'weight' && hasWeight) {
    const drop = clamp(Math.round((+per.weightDrop || 25) / 5) * 5, 10, 50);
    const k = 1 - drop / 100;
    const sets = Array.from({ length: n }, (_, i) => {
      const src = lw[Math.min(i, lw.length - 1)];
      return { w: src.w != null ? roundToStep(src.w * k, step) : null, r: src.r || lo };
    });
    const from = lw[0]?.w, to = sets[0]?.w;
    return { sets, scale: k, hint: { text: `Лёгкая неделя: −${drop}% от ${srcName} ${dShort(last.s.start)}${from != null && to != null ? ` (${fmtN(from)} → ${fmtN(to)} кг)` : ''}` } };
  }

  const drop = clamp(Math.round(+per.repsDrop) || 2, 1, 6);
  const sets = Array.from({ length: n }, (_, i) => {
    const src = lw[Math.min(i, lw.length - 1)];
    return { w: src.w, r: Math.max(1, (src.r || lo) - drop) };
  });
  return { sets, scale: 1, hint: { text: `Лёгкая неделя: −${drop} повт. от ${srcName} ${dShort(last.s.start)}` } };
}

function warmFrom(last, step, scale = 1) {
  if (!last) return [];
  return last.it.sets.filter((x) => x.type === 'warmup' && x.done).map((x) => ({
    type: 'warmup',
    w: x.w != null ? (scale === 1 ? x.w : roundToStep(x.w * scale, step)) : x.w,
    r: x.r, fail: false, done: false,
  }));
}

function planItem(p, before = Date.now(), phase = null) {
  const ex = ensureEx(p.exId, p.name);
  if (p.kind === 'time') return { exId: p.exId, name: p.name, kind: 'time', plan: { minutes: p.minutes }, sets: [{ type: 'time', min: p.minutes ?? null, done: false }] };
  const plan = { sets: p.sets, reps: p.reps, rir: p.rir, rest: p.rest };
  const found = findLastFor(p.exId, before, null, phase);
  const last = found.last;
  let sg;
  if (phase === 'light') sg = lightSuggest(plan, last, ex.step, S.settings.periodization);
  else if (phase === 'hard' && found.fallback && last) sg = fallbackSuggest(plan, last);
  else sg = suggest(plan, last, ex.step);
  const warm = warmFrom(last, ex.step, sg.scale ?? 1);
  return { exId: p.exId, name: p.name, kind: 'strength', plan, hint: sg.hint, sets: [...warm, ...sg.sets.map((x) => ({ type: 'work', w: x.w, r: x.r, fail: false, done: false }))] };
}

function startSession(day) {
  const now = Date.now();
  const ph = phaseForNow(now);
  const s = { id: uid(), dayId: day.id, dayName: day.name, start: now, end: null, phase: ph?.phase || null, phaseIndex: ph?.index ?? null, items: day.items.map((p) => planItem(p, now, ph?.phase)) };
  S.sessions.push(s); S.active = s.id; save();
  location.hash = '#/w/' + s.id;
}

function nextDay() {
  const days = S.program?.days || [];
  if (!days.length) return null;
  const last = finished().find((s) => days.some((d) => d.id === s.dayId));
  if (!last) return days[0];
  return days[(days.findIndex((d) => d.id === last.dayId) + 1) % days.length];
}

const doneSets = (s) => s.items.reduce((n, i) => n + i.sets.filter((x) => x.done && x.type !== 'time').length, 0);
function stats(s) {
  let work = 0, ton = 0, fails = 0;
  for (const i of s.items) for (const x of i.sets) if (x.done && x.type === 'work') { work++; ton += (x.w || 0) * (x.r || 0); if (x.fail) fails++; }
  return { work, ton: Math.round(ton), fails };
}

function setsSummary(it) {
  const d = it.sets.filter((x) => x.done);
  if (it.kind === 'time') return d.map((x) => `${fmtW(x.min)} мин`).join(', ') || '—';
  const f = (x) => `${fmtW(x.w)}×${x.r ?? '—'}${x.fail ? '<i class="fl">отк</i>' : ''}`;
  const wu = d.filter((x) => x.type === 'warmup'), wk = d.filter((x) => x.type === 'work');
  return (wu.length ? `<span class="wu">разм. ${wu.map(f).join(', ')} · </span>` : '') + (wk.map(f).join(', ') || '—');
}

// ================= таймер отдыха =================
let REST = null, restIv = null, audio = null;
function unlockAudio() {
  if (audio || !S.settings.sound) return;
  try { audio = new (window.AudioContext || window.webkitAudioContext)(); } catch (e) { audio = null; }
}
function beep() {
  if (!audio || !S.settings.sound) return;
  try {
    audio.resume?.();
    [0, 0.25, 0.5].forEach((d) => {
      const o = audio.createOscillator(), g = audio.createGain();
      o.frequency.value = 880; o.connect(g); g.connect(audio.destination);
      const t = audio.currentTime + d;
      g.gain.setValueAtTime(0.0001, t); g.gain.exponentialRampToValueAtTime(0.3, t + 0.02); g.gain.exponentialRampToValueAtTime(0.0001, t + 0.18);
      o.start(t); o.stop(t + 0.2);
    });
  } catch (e) { /* без звука */ }
}
function startRest(sec, label) {
  REST = { end: Date.now() + sec * 1000, total: sec, label, fired: false };
  clearInterval(restIv); restIv = setInterval(tickRest, 250); tickRest();
}
function stopRest() { REST = null; clearInterval(restIv); $('#rest').hidden = true; }
function tickRest() {
  const box = $('#rest');
  if (!REST) { box.hidden = true; return; }
  const left = (REST.end - Date.now()) / 1000;
  if (left <= 0 && !REST.fired) {
    REST.fired = true;
    if (S.settings.vibrate) navigator.vibrate?.([250, 120, 250]);
    beep();
  }
  if (left < -600) return stopRest();
  const over = left <= 0;
  box.hidden = false;
  box.innerHTML = `<div class="bar ${over ? 'over' : ''}"><div class="fill" style="width:${over ? 100 : (1 - left / REST.total) * 100}%"></div>
    <div class="lbl">${over ? 'Отдых окончен' : 'Отдых'}<br><small style="color:inherit;opacity:.7">${esc(REST.label)}</small></div>
    <div class="clock">${over ? '+' : ''}${clock(left)}</div>
    <button data-rest="add">+30</button><button data-rest="stop">✕</button></div>`;
}
$('#rest').addEventListener('click', (e) => {
  const b = e.target.closest('[data-rest]');
  if (!b) return;
  if (b.dataset.rest === 'add' && REST) { REST.end += 30000; REST.total += 30; REST.fired = Date.now() > REST.end; tickRest(); }
  else stopRest();
});

let wakeLock = null;
async function keepAwake(on) {
  try {
    if (on && S.settings.wake && 'wakeLock' in navigator && !wakeLock) wakeLock = await navigator.wakeLock.request('screen');
    if (!on && wakeLock) { await wakeLock.release(); wakeLock = null; }
  } catch (e) { wakeLock = null; }
}

// ================= экраны =================
const app = $('#app');
let route = { name: 'home' };
const ui = { metric: 'w' };

function parseRoute() {
  const h = location.hash.replace(/^#\/?/, '').split('/');
  if (h[0] === 'w' && h[1]) return { name: 'work', id: h[1] };
  if (h[0] === 'hist') return { name: 'hist' };
  if (h[0] === 'prog') return { name: 'prog', ex: h[1] ? decodeURIComponent(h[1]) : null };
  if (h[0] === 'set') return { name: 'set' };
  if (h[0] === 'edit') return { name: 'edit' };
  return { name: 'home' };
}

function render(keepScroll = false) {
  const y = scrollY;
  route = parseRoute();
  const tab = { home: 'home', work: 'home', hist: 'hist', prog: 'prog', set: 'set', edit: 'set' }[route.name];
  document.querySelectorAll('#tabs a').forEach((a) => a.classList.toggle('on', a.dataset.tab === tab));
  let html;
  if (route.name === 'work') {
    const s = sessionById(route.id);
    html = s ? vWork(s) : vHome();
    keepAwake(!!s && !s.end);
  } else {
    keepAwake(false);
    html = { home: vHome, hist: vHist, prog: vProg, set: vSettings, edit: vEdit }[route.name]();
  }
  app.innerHTML = html;
  if (route.name === 'prog') drawChart();
  scrollTo(0, keepScroll ? y : 0);
}
addEventListener('hashchange', () => render());

// ---------- главная ----------
function vHome() {
  const a = activeSession();
  let h = '<h1>Тренировка</h1>';
  const ph = phaseForNow();
  if (ph) h += `<div class="cyclebar"><span class="phase ${ph.phase}">${phaseLabel(ph.phase)}</span><small>неделя ${ph.index + 1} из ${cyclePhases().length}</small></div>`;
  if (a) h += `<a class="card hero" href="#/w/${a.id}"><small>Идёт тренировка · ${elapsed(a)} · подходов: ${doneSets(a)}</small><b>${esc(a.dayName)}</b><span class="go">Продолжить →</span></a>`;
  if (!S.program) {
    h += `<div class="card"><b>Загрузите программу</b><small>Таблица Excel от тренера (.xlsx) — дни и упражнения подхватятся автоматически. Или создайте программу вручную.</small>
      <div class="row" style="margin-top:12px"><button class="btn primary" data-act="importXlsx">Импорт из Excel</button><button class="btn" data-act="newProgram">Вручную</button></div></div>`;
  } else {
    const nx = a ? null : nextDay();
    h += '<h2>Дни программы</h2>';
    for (const d of S.program.days) {
      const last = finished().find((s) => s.dayId === d.id);
      h += `<button class="card day ${nx && nx.id === d.id ? 'next' : ''}" data-act="start" data-day="${d.id}">
        <b>${esc(d.name)}</b><small>${d.items.length} упр. · ${last ? 'была ' + ago(last.start) : 'ещё не было'}</small>
        ${nx && nx.id === d.id ? '<span class="tag">Следующая по очереди — начать</span>' : ''}</button>`;
    }
    h += `<button class="btn wide" data-act="startFree">Свободная тренировка</button>`;
  }
  const goal = S.program?.stepsGoal || 8000;
  const today = S.steps[dayKey()] ?? null;
  const week = [...Array(7)].map((_, i) => S.steps[dayKey(new Date(Date.now() - i * 864e5))]).filter((v) => v != null);
  const avg = week.length ? Math.round(week.reduce((a, b) => a + b, 0) / week.length) : null;
  h += `<h2>Шаги</h2><div class="card"><div class="steps"><input class="field" data-f="steps" inputmode="numeric" placeholder="сегодня" value="${today ?? ''}">
    <small>цель ${goal.toLocaleString('ru-RU')}${avg != null ? `<br>среднее за 7 дн.: ${avg.toLocaleString('ru-RU')}` : ''}</small></div>
    <div class="progress"><i style="width:${Math.min(100, ((today || 0) / goal) * 100)}%"></i></div></div>`;
  const notes = (S.program?.notes || []).filter((n) => !/шаг/i.test(n));
  if (notes.length) h += `<h2>Заметки тренера</h2><div class="card"><small>${notes.map(esc).join('<br>')}</small></div>`;
  return h;
}

// ---------- тренировка ----------
function vWork(s) {
  const fin = !!s.end;
  const ph = s.phase ? `<span class="phase ${s.phase}">${phaseLabel(s.phase)}</span> · ` : '';
  let h = `<div class="top"><a class="icon" href="#/${fin ? 'hist' : ''}" aria-label="Назад">‹</a>
    <div class="tt"><b>${esc(s.dayName)}</b><small>${ph}${fin ? `<button class="when" data-act="editWhen">${dLong(s.start)} · ${elapsed(s)}<span class="pencil">✎</span></button>` : `<span id="wclock">идёт · ${elapsed(s)}</span>`}</small></div>
    <button class="icon" data-act="wmenu" aria-label="Меню тренировки">⋯</button></div>`;
  h += s.items.map((it, i) => vItem(s, it, i)).join('');
  h += `<button class="btn wide" data-act="addEx">+ Добавить упражнение</button>`;
  h += fin ? `<a class="btn wide primary" href="#/hist">Готово</a>` : `<button class="btn wide primary" data-act="finish">Завершить тренировку</button>`;
  return h;
}

function vItem(s, it, i) {
  const ex = S.ex[it.exId] || {};
  const p = it.plan || {};
  const complete = it.sets.length > 0 && it.sets.every((x) => x.done);
  const meta = it.kind === 'time' ? (p.minutes ? `${p.minutes} мин` : '')
    : [p.sets ? `${p.sets} × ${rng(p.reps)}` : '', p.rir ? `RIR ${p.rir}` : '', p.rest ? `отдых ${restTxt(p.rest)}` : ''].filter(Boolean).join(' · ');
  const { last, fallback } = it.kind === 'time' ? { last: lastPerf(it.exId, s.start, s.id), fallback: false } : findLastFor(it.exId, s.start, s.id, s.phase);
  let n = { warmup: 0, work: 0 };
  const rows = it.sets.map((x, j) => vSet(x, j, x.type === 'time' ? 0 : ++n[x.type], s.phase)).join('');
  return `<section class="ex ${complete ? 'complete' : ''}" data-i="${i}">
    <header><h3>${esc(it.name)}</h3><button class="icon" data-act="exmenu" aria-label="Меню упражнения">⋯</button></header>
    ${meta ? `<div class="meta">${meta}</div>` : ''}
    ${last ? `<div class="last"><span>${dShort(last.s.start)}${last.s.phase ? ' · ' + phaseLabel(last.s.phase) : ''}:</span> ${setsSummary(last.it)}${fallback ? ' <i class="muted">(нет прошлой отказной)</i>' : ''}</div>` : ''}
    ${!s.end && it.hint ? `<div class="hint ${it.hint.up ? 'up' : ''}">${esc(it.hint.text)}</div>` : ''}
    ${ex.note ? `<div class="note">📌 ${esc(ex.note)}</div>` : ''}
    <div class="sets">${rows}</div>
    ${it.kind === 'time' ? '' : `<div class="adds"><button class="btn" data-act="add" data-t="warmup">+ подводящий</button><button class="btn" data-act="add" data-t="work">+ рабочий</button></div>`}
  </section>`;
}

function vSet(x, j, k, phase) {
  if (x.type === 'time') {
    return `<div class="set time ${x.done ? 'done' : ''}" data-s="${j}"><span class="badge" style="display:flex;align-items:center;justify-content:center">⏱</span>
      <input data-f="min" inputmode="decimal" value="${fmtN(x.min)}" placeholder="мин" aria-label="Минуты"><span class="u">мин</span><span></span>
      <button class="chk" data-act="done" aria-label="Выполнено">✓</button></div>`;
  }
  const warm = x.type === 'warmup';
  return `<div class="set ${warm ? 'warm' : ''} ${x.done ? 'done' : ''}" data-s="${j}">
    <button class="badge" data-act="setmenu" aria-label="${warm ? 'Подводящий' : 'Рабочий'} подход ${k}, меню">${warm ? 'П' : 'Р'}${k}</button>
    <input data-f="w" inputmode="decimal" value="${fmtN(x.w)}" placeholder="кг" aria-label="Вес, кг">
    <span class="u">×</span>
    <input data-f="r" inputmode="numeric" value="${x.r ?? ''}" placeholder="повт" aria-label="Повторы">
    ${warm || phase === 'light' ? '<span></span>' : `<button class="fail ${x.fail ? 'on' : ''}" data-act="fail" aria-pressed="${!!x.fail}">Отказ</button>`}
    <button class="chk" data-act="done" aria-label="Выполнен">✓</button></div>`;
}

function rerenderItem(s, i) {
  const el = app.querySelector(`.ex[data-i="${i}"]`);
  if (el) el.outerHTML = vItem(s, s.items[i], i);
}

// ---------- история ----------
function vHist() {
  const list = finished();
  let h = '<div class="histhead"><h1>История</h1><button class="btn" data-act="export">Экспорт</button></div>';
  if (!list.length) return h + '<div class="card"><small>Пока нет завершённых тренировок.</small></div>';
  let month = '';
  for (const s of list) {
    const m = new Date(s.start).toLocaleDateString('ru-RU', { month: 'long', year: 'numeric' });
    if (m !== month) { h += `<h2>${m}</h2>`; month = m; }
    const st = stats(s);
    h += `<a class="card" href="#/w/${s.id}"><b>${esc(s.dayName)}</b><small>${dLong(s.start)} · ${elapsed(s)}${s.phase ? ` · ${phaseLabel(s.phase)}` : ''}</small>
      <small>рабочих подходов: ${st.work}${st.fails ? ` · в отказ: ${st.fails}` : ''}${st.ton ? ` · тоннаж ${st.ton.toLocaleString('ru-RU')} кг` : ''}</small></a>`;
  }
  return h;
}

// ---------- прогресс ----------
function progressPoints(exId) {
  return history(exId).map(({ s, it }) => {
    const d = it.sets.filter((x) => x.done);
    if (it.kind === 'time') return { t: s.start, v: d.reduce((a, x) => a + (x.min || 0), 0), it, s };
    const wk = d.filter((x) => x.type === 'work');
    const v = ui.metric === 'e' ? Math.max(0, ...wk.map((x) => e1rm(x.w, x.r) || 0)) : Math.max(0, ...wk.map((x) => x.w || 0));
    return { t: s.start, v: r2(v), it, s };
  }).filter((p) => p.v > 0);
}

function vProg() {
  const ids = Object.keys(S.ex).filter((id) => history(id).length)
    .sort((a, b) => (history(b).at(-1)?.s.start || 0) - (history(a).at(-1)?.s.start || 0));
  let h = '<h1>Прогресс</h1>';
  if (!ids.length) return h + '<div class="card"><small>Здесь появятся графики, когда вы завершите первые тренировки.</small></div>';
  const cur = ids.includes(route.ex) ? route.ex : ids[0];
  route.ex = cur;
  const isTime = history(cur).at(-1)?.it.kind === 'time';
  h += `<select class="field" data-f="pex" aria-label="Упражнение">${ids.map((id) => `<option value="${esc(id)}" ${id === cur ? 'selected' : ''}>${esc(S.ex[id].name)}</option>`).join('')}</select>`;
  if (!isTime) h += `<div class="seg" style="margin-top:10px"><button data-act="metric" data-m="w" class="${ui.metric === 'w' ? 'on' : ''}">Рабочий вес</button><button data-act="metric" data-m="e" class="${ui.metric === 'e' ? 'on' : ''}">Расчётный 1ПМ</button></div>`;
  const pts = progressPoints(cur);
  const unit = isTime ? 'мин' : 'кг';
  if (pts.length) {
    const lastV = pts.at(-1).v, best = Math.max(...pts.map((p) => p.v)), d = lastV - pts[0].v;
    h += `<div class="tiles"><div class="tile"><small>Последний</small><b>${fmtN(lastV)}</b></div><div class="tile"><small>Лучший</small><b>${fmtN(best)}</b></div>
      <div class="tile"><small>С начала</small><b>${d > 0 ? '+' : ''}${fmtN(d)}</b></div></div>`;
  }
  h += `<div class="chart" id="chart" data-unit="${unit}"></div>`;
  h += `<h2>Все тренировки</h2><table class="log">${history(cur).reverse().map(({ s, it }) => `<tr><td>${dShort(s.start)}</td><td>${setsSummary(it)}</td></tr>`).join('')}</table>`;
  return h;
}

function niceTicks(lo, hi, n = 4) {
  if (lo === hi) { lo -= 1; hi += 1; }
  const raw = (hi - lo) / n, mag = 10 ** Math.floor(Math.log10(raw));
  const step = [1, 2, 2.5, 5, 10].map((m) => m * mag).find((s) => s >= raw);
  const a = Math.floor(lo / step) * step, b = Math.ceil(hi / step) * step;
  const out = []; for (let v = a; v <= b + step / 2; v += step) out.push(r2(v));
  return out;
}

function drawChart() {
  const el = $('#chart');
  if (!el) return;
  const pts = progressPoints(route.ex), unit = el.dataset.unit;
  if (pts.length < 2) { el.innerHTML = `<div class="empty">${pts.length ? 'Нужно хотя бы 2 тренировки для графика' : 'Нет данных'}</div>`; return; }
  const W = el.clientWidth - 8, H = 210, m = { l: 38, r: 14, t: 14, b: 26 };
  const ticks = niceTicks(Math.min(...pts.map((p) => p.v)), Math.max(...pts.map((p) => p.v)));
  const t0 = pts[0].t, t1 = pts.at(-1).t;
  const x = (t) => m.l + ((t - t0) / (t1 - t0 || 1)) * (W - m.l - m.r);
  const y = (v) => H - m.b - ((v - ticks[0]) / (ticks.at(-1) - ticks[0])) * (H - m.t - m.b);
  const xl = [pts[0], pts[Math.floor((pts.length - 1) / 2)], pts.at(-1)].filter((p, i, a) => a.indexOf(p) === i);
  el.innerHTML = `<svg viewBox="0 0 ${W} ${H}" height="${H}" role="img" aria-label="График: ${esc(S.ex[route.ex]?.name)}">
    ${ticks.map((v) => `<line x1="${m.l}" x2="${W - m.r}" y1="${y(v)}" y2="${y(v)}" stroke="var(--grid)" stroke-width="1"/><text x="${m.l - 6}" y="${y(v) + 4}" text-anchor="end" font-size="11" fill="var(--muted)">${fmtN(v)}</text>`).join('')}
    ${xl.map((p, i) => `<text x="${x(p.t)}" y="${H - 8}" text-anchor="${i === 0 ? 'start' : i === xl.length - 1 ? 'end' : 'middle'}" font-size="11" fill="var(--muted)">${dShort(p.t)}</text>`).join('')}
    <path d="${pts.map((p, i) => `${i ? 'L' : 'M'}${x(p.t).toFixed(1)},${y(p.v).toFixed(1)}`).join('')}" fill="none" stroke="var(--accent)" stroke-width="2" stroke-linejoin="round" stroke-linecap="round"/>
    <line id="cx" y1="${m.t}" y2="${H - m.b}" stroke="var(--muted)" stroke-width="1" stroke-dasharray="3 3" visibility="hidden"/>
    ${pts.map((p, i) => `<circle data-p="${i}" cx="${x(p.t)}" cy="${y(p.v)}" r="4" fill="${p.s?.phase === 'light' ? 'var(--warm)' : 'var(--accent)'}" stroke="var(--surface)" stroke-width="2"/>`).join('')}
    <rect x="0" y="0" width="${W}" height="${H}" fill="transparent" id="hit"/></svg><div class="tip" hidden></div>`;
  const tip = el.querySelector('.tip'), cx = el.querySelector('#cx'), svg = el.querySelector('svg');
  const show = (e) => {
    const r = svg.getBoundingClientRect(), px = ((e.clientX - r.left) / r.width) * W;
    let bi = 0; pts.forEach((p, i) => { if (Math.abs(x(p.t) - px) < Math.abs(x(pts[bi].t) - px)) bi = i; });
    const p = pts[bi];
    cx.setAttribute('x1', x(p.t)); cx.setAttribute('x2', x(p.t)); cx.setAttribute('visibility', 'visible');
    svg.querySelectorAll('circle').forEach((c) => c.setAttribute('r', +c.dataset.p === bi ? 6 : 4));
    tip.hidden = false;
    tip.innerHTML = `<b>${fmtN(p.v)} ${unit}</b> · ${dShort(p.t)}${p.s?.phase ? ' · ' + phaseLabel(p.s.phase) : ''}<br>${setsSummary(p.it).replace(/<span class="wu">.*?<\/span>/, '')}`;
    const left = Math.min(Math.max((x(p.t) / W) * r.width, 70), r.width - 70);
    tip.style.left = left + 4 + 'px';
  };
  const hide = () => { tip.hidden = true; cx.setAttribute('visibility', 'hidden'); svg.querySelectorAll('circle').forEach((c) => c.setAttribute('r', 4)); };
  svg.addEventListener('pointermove', show); svg.addEventListener('pointerdown', show); svg.addEventListener('pointerleave', hide);
}

// ---------- настройки ----------
function vSettings() {
  const st = S.settings, p = S.program, per = st.periodization;
  const lastExp = st.lastExport ? ago(st.lastExport) : 'ни разу';
  const items = p ? p.days.reduce((a, d) => a + d.items.length, 0) : 0;
  const ph = phaseForNow(), cyc = cyclePhases();
  const nowText = ph ? `${phaseLabel(ph.phase)} · неделя ${ph.index + 1} из ${cyc.length}` : '';
  const perCard = `<h2>Периодизация</h2><div class="card" style="padding:0 14px">
    <label class="set-row" ${per.on ? '' : 'style="border:0"'}><span>Цикл недель</span><input type="checkbox" data-f="per" data-k="on" ${per.on ? 'checked' : ''}></label>
    ${per.on ? `
      <label class="set-row"><span>Отказных недель</span><input class="field" style="width:84px" type="number" min="1" max="12" data-f="per" data-k="hardWeeks" value="${per.hardWeeks}"></label>
      <label class="set-row"><span>Лёгких недель</span><input class="field" style="width:84px" type="number" min="1" max="12" data-f="per" data-k="lightWeeks" value="${per.lightWeeks}"></label>
      <label class="set-row"><span>Лёгкая неделя: что снижать</span><select data-f="per" data-k="mode"><option value="weight" ${per.mode !== 'reps' ? 'selected' : ''}>вес</option><option value="reps" ${per.mode === 'reps' ? 'selected' : ''}>повторы</option></select></label>
      <label class="set-row"><span>Снижение веса, %</span><input class="field" style="width:84px" type="number" min="10" max="50" step="5" data-f="per" data-k="weightDrop" value="${per.weightDrop}"></label>
      <label class="set-row"><span>Снижение повторов</span><input class="field" style="width:84px" type="number" min="1" max="6" data-f="per" data-k="repsDrop" value="${per.repsDrop}"></label>
      <div class="row" style="margin:10px 0"><button class="btn" data-act="per-reset">Начать цикл с текущей недели</button></div>
      <small style="display:block;padding-bottom:10px">Сейчас: ${nowText}. Пропущенная неделя цикл не сдвигает; если текущая фаза другая — «Начать цикл с текущей недели».</small>
    ` : `<small style="display:block;padding:0 0 12px">Цикл: отказных недель — ${per.hardWeeks}, лёгких — ${per.lightWeeks}. Лёгкая неделя не смешивается с отказной в рекомендациях.</small>`}
  </div>`;
  return `<h1>Настройки</h1>
  <h2>Программа</h2><div class="card">${p ? `<b>${esc(p.name)}</b><small>${p.days.length} дн. · ${items} упражнений</small>` : '<small>Программа не загружена</small>'}
    <div class="row" style="margin-top:12px"><button class="btn primary" data-act="importXlsx">Импорт из Excel</button><a class="btn" href="#/edit">${p ? 'Редактировать' : 'Создать'}</a></div></div>
  <h2>Данные</h2><div class="card"><small>Всё хранится только на этом телефоне. Делайте резервную копию раз в неделю — последняя: <b style="display:inline;font-size:inherit">${lastExp}</b>.</small>
    <button class="btn wide primary" data-act="exportJson">Сохранить резервную копию</button>
    <div class="row" style="margin-top:8px"><button class="btn" data-act="importJson">Восстановить</button><button class="btn" data-act="export">Выгрузить историю</button></div></div>
  <h2>Тренировка</h2><div class="card" style="padding:0 14px">
    <label class="set-row"><span>Звук в конце отдыха</span><input type="checkbox" data-f="opt" data-k="sound" ${st.sound ? 'checked' : ''}></label>
    <label class="set-row"><span>Вибрация в конце отдыха</span><input type="checkbox" data-f="opt" data-k="vibrate" ${st.vibrate ? 'checked' : ''}></label>
    <label class="set-row"><span>Не гасить экран во время тренировки</span><input type="checkbox" data-f="opt" data-k="wake" ${st.wake ? 'checked' : ''}></label>
    <label class="set-row" style="border:0"><span>Тема</span><select data-f="theme"><option value="auto" ${st.theme === 'auto' ? 'selected' : ''}>как в системе</option><option value="light" ${st.theme === 'light' ? 'selected' : ''}>светлая</option><option value="dark" ${st.theme === 'dark' ? 'selected' : ''}>тёмная</option></select></label></div>
  ${perCard}
  <h2>Как пользоваться</h2><div class="card"><small>
    <b style="display:inline;font-size:inherit">П</b> — подводящий подход, <b style="display:inline;font-size:inherit">Р</b> — рабочий. Нажмите на метку, чтобы сменить тип, повторить или удалить подход.<br>
    <b style="display:inline;font-size:inherit">Отказ</b> — подход до отказа (сразу отмечает его выполненным). В лёгкую неделю отказных подходов нет.<br>
    <b style="display:inline;font-size:inherit">✓</b> — подход сделан, запускается таймер отдыха.<br>
    Вес и повторы заранее подставлены из прошлой тренировки; если все рабочие подходы добрали верх диапазона, вес увеличивается на шаг упражнения (меню ⋯ упражнения).<br>
    Дату завершённой тренировки можно изменить в меню ⋯ или нажатием на дату. Экспорт истории — кнопка «Экспорт» на вкладке «История».</small></div>
  <button class="btn wide danger" data-act="wipe">Стереть все данные</button>`;
}

// ---------- редактор программы ----------
function vEdit() {
  if (!S.program) S.program = { name: 'Моя программа', notes: [], stepsGoal: 8000, days: [] };
  const p = S.program;
  let h = `<div class="top"><a class="icon" href="#/set" aria-label="Назад">‹</a><div class="tt"><b>Редактор программы</b><small>изменения сохраняются сразу</small></div></div>
    <label class="muted" style="font-size:13px">Название<input class="field" data-pe="name" value="${esc(p.name)}"></label>
    <label class="muted" style="font-size:13px;display:block;margin-top:8px">Цель по шагам<input class="field" data-pe="stepsGoal" inputmode="numeric" value="${p.stepsGoal ?? ''}"></label>`;
  p.days.forEach((d, di) => {
    h += `<h2>День ${di + 1}</h2><div class="pe" data-d="${di}"><input class="field dayname" data-pe="day" value="${esc(d.name)}" aria-label="Название дня">
      <div class="tools"><button class="icon" data-act="pe-day-up" aria-label="Выше">↑</button><button class="icon" data-act="pe-day-down" aria-label="Ниже">↓</button><button class="icon" data-act="pe-day-del" aria-label="Удалить день">🗑</button></div></div>`;
    d.items.forEach((it, ii) => {
      const t = it.kind === 'time';
      h += `<div class="pe" data-d="${di}" data-it="${ii}"><input class="field" data-pe="iname" value="${esc(it.name)}" aria-label="Упражнение">
        <div class="grid">
          <label>Тип<select data-pe="kind"><option value="strength" ${!t ? 'selected' : ''}>вес</option><option value="time" ${t ? 'selected' : ''}>время</option></select></label>
          ${t ? `<label>Минут<input data-pe="minutes" inputmode="numeric" value="${it.minutes ?? ''}"></label>` : `
          <label>Подходы<input data-pe="sets" inputmode="numeric" value="${it.sets ?? ''}"></label>
          <label>Повторы<input data-pe="reps" value="${rng(it.reps)}"></label>
          <label>RIR<input data-pe="rir" value="${esc(it.rir ?? '')}"></label>
          <label>Отдых, с<input data-pe="rest" value="${rng(it.rest)}"></label>`}
        </div>
        <div class="tools"><button class="icon" data-act="pe-up" aria-label="Выше">↑</button><button class="icon" data-act="pe-down" aria-label="Ниже">↓</button><button class="icon" data-act="pe-del" aria-label="Удалить">🗑</button></div></div>`;
    });
    h += `<button class="btn wide" data-act="pe-add" data-d="${di}">+ упражнение в «${esc(d.name)}»</button>`;
  });
  h += `<button class="btn wide primary" data-act="pe-add-day">+ день</button>`;
  return h;
}
const parseRange = (v) => { const m = /(\d+)\s*[-–—]\s*(\d+)/.exec(v); if (m) return [+m[1], +m[2]]; const o = /(\d+)/.exec(v); return o ? [+o[1], +o[1]] : null; };
const move = (arr, i, d) => { const j = i + d; if (j < 0 || j >= arr.length) return; [arr[i], arr[j]] = [arr[j], arr[i]]; };

// ================= события =================
app.addEventListener('input', (e) => {
  const f = e.target.dataset.f, pe = e.target.dataset.pe;
  if (pe) return onProgramEdit(e.target, pe);
  if (f === 'steps') { const v = num(e.target.value); if (v == null) delete S.steps[dayKey()]; else S.steps[dayKey()] = Math.round(v); save(); return; }
  if (f === 'w' || f === 'r' || f === 'min') {
    const s = sessionById(route.id); if (!s) return;
    const i = +e.target.closest('[data-i]').dataset.i, j = +e.target.closest('[data-s]').dataset.s;
    const it = s.items[i], x = it.sets[j], v = num(e.target.value);
    const old = x[f]; x[f] = f === 'r' && v != null ? Math.round(v) : v;
    // каскад: следующие невыполненные подходы того же типа с тем же значением меняются вместе
    if (f !== 'min') it.sets.forEach((y, k) => {
      if (k > j && !y.done && y.type === x.type && y[f] === old) {
        y[f] = x[f];
        const inp = app.querySelector(`.ex[data-i="${i}"] [data-s="${k}"] [data-f="${f}"]`);
        if (inp) inp.value = f === 'w' ? fmtN(y.w) : y.r ?? '';
      }
    });
    save();
  }
});
app.addEventListener('change', (e) => {
  const f = e.target.dataset.f;
  if (f === 'pex') { location.hash = '#/prog/' + encodeURIComponent(e.target.value); }
  if (f === 'opt') { S.settings[e.target.dataset.k] = e.target.checked; save(); if (e.target.dataset.k === 'sound') unlockAudio(); }
  if (f === 'per') onPeriodEdit(e.target);
  if (f === 'theme') { S.settings.theme = e.target.value; applyTheme(); save(); }
  if (e.target.dataset.pe === 'kind') { onProgramEdit(e.target, 'kind'); render(true); }
});
app.addEventListener('keydown', (e) => {
  if (e.key === 'Enter' && e.target.matches('.set input')) { e.preventDefault(); e.target.blur(); }
});

function onProgramEdit(el, pe) {
  const p = S.program, d = p.days[+el.closest('[data-d]')?.dataset.d], ii = el.closest('[data-it]')?.dataset.it;
  const it = ii != null ? d.items[+ii] : null, v = el.value;
  if (pe === 'name') p.name = v;
  else if (pe === 'stepsGoal') p.stepsGoal = num(v);
  else if (pe === 'day') d.name = clean(v);
  else if (pe === 'iname') { it.name = clean(v); if (S.ex[it.exId]) S.ex[it.exId].name = it.name; }
  else if (pe === 'kind') { it.kind = v; if (v === 'time') it.minutes ??= 20; else { it.sets ??= 2; it.reps ??= [8, 12]; it.rest ??= [90, 120]; } }
  else if (pe === 'sets' || pe === 'minutes') it[pe] = num(v);
  else if (pe === 'reps' || pe === 'rest') it[pe] = parseRange(v) || it[pe];
  else if (pe === 'rir') it.rir = v.trim() || null;
  save();
}

function onPeriodEdit(el) {
  const p = S.settings.periodization, k = el.dataset.k;
  if (k === 'on') {
    const was = p.on;
    p.on = el.checked;
    if (p.on && !was) { p.start = Date.now(); p.startIndex = 0; }
  } else if (k === 'hardWeeks' || k === 'lightWeeks') {
    p[k] = clamp(Math.round(+el.value) || 1, 1, 12);
  } else if (k === 'weightDrop') {
    p[k] = clamp(Math.round((+el.value || 25) / 5) * 5, 10, 50);
  } else if (k === 'repsDrop') {
    p[k] = clamp(Math.round(+el.value) || 2, 1, 6);
  } else if (k === 'mode') {
    p.mode = el.value === 'reps' ? 'reps' : 'weight';
  }
  save();
  render(true);
}

app.addEventListener('click', async (e) => {
  const b = e.target.closest('[data-act]');
  if (!b) return;
  unlockAudio();
  const act = b.dataset.act;
  const s = route.name === 'work' ? sessionById(route.id) : null;
  const iEl = b.closest('[data-i]'), sEl = b.closest('[data-s]');
  const i = iEl ? +iEl.dataset.i : null, j = sEl ? +sEl.dataset.s : null;
  const it = s && i != null ? s.items[i] : null, x = it && j != null ? it.sets[j] : null;

  switch (act) {
    case 'start': {
      const day = findDay(b.dataset.day), a = activeSession();
      if (a) {
        const r = await sheet({ title: 'Есть незавершённая тренировка', text: esc(a.dayName), buttons: [{ key: 'go', label: 'Продолжить её', cls: 'primary' }, { key: 'new', label: 'Удалить её и начать новую', cls: 'danger' }] });
        if (r.key === 'go') location.hash = '#/w/' + a.id;
        if (r.key === 'new') { S.sessions = S.sessions.filter((z) => z.id !== a.id); startSession(day); }
        return;
      }
      return startSession(day);
    }
    case 'startFree': {
      const a = activeSession();
      if (a) { location.hash = '#/w/' + a.id; return toast('Сначала завершите текущую тренировку'); }
      return startSession({ id: 'free', name: 'Свободная тренировка', items: [] });
    }
    case 'done': case 'fail': {
      if (act === 'fail' && s.phase === 'light') return toast('В лёгкой фазе нет отказных подходов');
      const was = x.done;
      if (act === 'fail') { x.fail = !x.fail; if (x.fail) x.done = true; }
      else x.done = !x.done;
      if (x.done) { if (!x.doneAt && !s.end) x.doneAt = Date.now(); }
      else delete x.doneAt;
      save(); rerenderItem(s, i);
      if (x.done && !was && !s.end) {
        const rest = x.type === 'warmup' ? Math.min(60, it.plan?.rest?.[0] || 60) : it.plan?.rest?.[0] || 90;
        if (x.type !== 'time') startRest(rest, it.name);
      }
      return;
    }
    case 'add': {
      const t = b.dataset.t, same = it.sets.filter((y) => y.type === t);
      const src = same.at(-1) || (t === 'warmup' ? null : it.sets.at(-1));
      const nx = { type: t, w: src ? src.w : null, r: src ? src.r : it.plan?.reps?.[0] ?? null, fail: false, done: !!s.end };
      if (t === 'warmup') it.sets.splice(it.sets.filter((y) => y.type === 'warmup').length ? it.sets.findLastIndex((y) => y.type === 'warmup') + 1 : 0, 0, nx);
      else it.sets.push(nx);
      save(); return rerenderItem(s, i);
    }
    case 'setmenu': {
      const warm = x.type === 'warmup';
      const r = await sheet({ title: `${warm ? 'Подводящий' : 'Рабочий'} подход`, text: `${fmtW(x.w)} кг × ${x.r ?? '—'}`, buttons: [
        { key: 'type', label: warm ? 'Сделать рабочим' : 'Сделать подводящим' }, { key: 'dup', label: 'Повторить подход' }, { key: 'del', label: 'Удалить подход', cls: 'danger' }] });
      if (r.key === 'type') { x.type = warm ? 'work' : 'warmup'; if (!warm) x.fail = false; }
      if (r.key === 'dup') { const copy = { ...x, done: !!s.end, fail: false }; delete copy.doneAt; it.sets.splice(j + 1, 0, copy); }
      if (r.key === 'del') it.sets.splice(j, 1);
      if (r.key) { save(); rerenderItem(s, i); }
      return;
    }
    case 'exmenu': {
      const ex = S.ex[it.exId];
      const r = await sheet({ title: it.name, buttons: [
        { key: 'note', label: ex.note ? 'Изменить заметку' : 'Заметка (настройки тренажёра и т.п.)' },
        ...(it.kind === 'time' ? [] : [{ key: 'step', label: `Шаг прибавки веса: ${fmtN(ex.step)} кг` }]),
        { key: 'chart', label: 'График прогресса' },
        { key: 'up', label: 'Переместить выше' }, { key: 'down', label: 'Переместить ниже' },
        { key: 'del', label: 'Убрать из этой тренировки', cls: 'danger' }] });
      if (r.key === 'note') {
        const n = await sheet({ title: 'Заметка', text: 'Видна при каждой тренировке с этим упражнением', body: `<textarea id="nt">${esc(ex.note)}</textarea>`, buttons: [{ key: 'ok', label: 'Сохранить', cls: 'primary' }] });
        if (n.key === 'ok') ex.note = n.el.querySelector('#nt').value.trim();
      }
      if (r.key === 'step') {
        const steps = [0.5, 1, 1.25, 2, 2.5, 5];
        const n = await sheet({ title: 'Шаг прибавки веса', text: 'На сколько увеличивать вес, когда добран верх диапазона', body: `<div class="chips">${steps.map((v) => `<button class="btn ${v === ex.step ? 'on' : ''}" data-k="s${v}">${fmtN(v)}</button>`).join('')}</div>` });
        if (n.key?.startsWith('s')) ex.step = +n.key.slice(1);
      }
      if (r.key === 'chart') { location.hash = '#/prog/' + encodeURIComponent(it.exId); return; }
      if (r.key === 'up') move(s.items, i, -1);
      if (r.key === 'down') move(s.items, i, 1);
      if (r.key === 'del') s.items.splice(i, 1);
      if (r.key) { save(); render(true); }
      return;
    }
    case 'addEx': return addExercise(s);
    case 'wmenu': {
      const buttons = [];
      if (s.end) buttons.push({ key: 'when', label: 'Дата и время' });
      if (S.settings.periodization.on || s.phase) buttons.push({ key: 'phase', label: `Фаза: ${phaseLabel(s.phase)}` });
      buttons.push({ key: 'del', label: 'Удалить тренировку', cls: 'danger' });
      const r = await sheet({ title: s.dayName, buttons });
      if (r.key === 'when') return editWhen(s);
      if (r.key === 'phase') return editPhase(s);
      if (r.key === 'del') {
        const c = await sheet({ title: 'Удалить тренировку?', text: 'Все подходы этой тренировки будут удалены без возможности восстановления.', buttons: [{ key: 'y', label: 'Удалить', cls: 'danger' }] });
        if (c.key === 'y') { S.sessions = S.sessions.filter((z) => z.id !== s.id); if (S.active === s.id) S.active = null; save(); stopRest(); location.hash = '#/'; }
      }
      return;
    }
    case 'finish': return finish(s);
    case 'metric': ui.metric = b.dataset.m; return render(true);
    case 'importXlsx': return pickFile('.xlsx', importXlsx);
    case 'importJson': return pickFile('.json,application/json', importJson);
    case 'exportJson': return exportJson();
    case 'export': case 'exportCsv': return openExport();
    case 'editWhen': return editWhen(s);
    case 'per-reset': {
      const phases = cyclePhases(), cur = phaseForNow();
      const r = await sheet({ title: 'Текущая неделя цикла', text: 'Цикл начнётся заново с текущей недели.', buttons: phases.map((ph, i) => ({ key: 'p' + i, label: `${cur?.index === i ? '✓ ' : ''}${phaseOptionLabel(phases, i)}` })) });
      if (!r.key) return;
      S.settings.periodization.start = Date.now();
      S.settings.periodization.startIndex = +r.key.slice(1);
      save(); render(true); toast('Цикл начат с текущей недели');
      return;
    }
    case 'newProgram': location.hash = '#/edit'; return;
    case 'wipe': {
      const c = await sheet({ title: 'Стереть все данные?', text: 'Программа, история и шаги будут удалены с этого телефона. Сначала сохраните резервную копию.', buttons: [{ key: 'y', label: 'Стереть', cls: 'danger' }] });
      if (c.key === 'y') { S = fresh(); saveNow(); stopRest(); location.hash = '#/'; render(); }
      return;
    }
    // редактор программы
    case 'pe-up': case 'pe-down': case 'pe-del': {
      const d = S.program.days[+b.closest('[data-d]').dataset.d], k = +b.closest('[data-it]').dataset.it;
      if (act === 'pe-del') d.items.splice(k, 1); else move(d.items, k, act === 'pe-up' ? -1 : 1);
      save(); return render(true);
    }
    case 'pe-day-up': case 'pe-day-down': case 'pe-day-del': {
      const k = +b.closest('[data-d]').dataset.d;
      if (act === 'pe-day-del') {
        const c = await sheet({ title: `Удалить день «${S.program.days[k].name}»?`, text: 'История тренировок останется.', buttons: [{ key: 'y', label: 'Удалить', cls: 'danger' }] });
        if (c.key !== 'y') return;
        S.program.days.splice(k, 1);
      } else move(S.program.days, k, act === 'pe-day-up' ? -1 : 1);
      save(); return render(true);
    }
    case 'pe-add': {
      const r = await sheet({ title: 'Новое упражнение', body: '<input class="field" id="nn" placeholder="Название">', buttons: [{ key: 'ok', label: 'Добавить', cls: 'primary' }] });
      const name = clean(r.el.querySelector('#nn').value);
      if (r.key === 'ok' && name) { S.program.days[+b.dataset.d].items.push({ exId: slug(name) || uid(), name, kind: 'strength', sets: 2, reps: [8, 12], rir: null, rest: [90, 120] }); save(); render(true); }
      return;
    }
    case 'pe-add-day': S.program.days.push({ id: uid(), name: `День ${S.program.days.length + 1}`, items: [] }); save(); return render(true);
  }
});

async function addExercise(s) {
  const known = Object.entries(S.ex).sort((a, b) => a[1].name.localeCompare(b[1].name, 'ru'));
  const r = sheet({ title: 'Добавить упражнение', body: `<input class="field" id="q" placeholder="Название или поиск">
    <div id="ql">${known.map(([id, e]) => `<button class="pick" data-k="ex:${esc(id)}">${esc(e.name)}</button>`).join('')}</div>`, buttons: [{ key: 'new', label: 'Создать новое', cls: 'primary' }] });
  const bg = document.querySelector('.sheet-bg:last-of-type');
  bg.querySelector('#q').addEventListener('input', (e) => {
    const q = e.target.value.toLowerCase();
    bg.querySelectorAll('.pick').forEach((p) => { p.hidden = !p.textContent.toLowerCase().includes(q); });
  });
  const res = await r;
  let tpl = null;
  if (res.key?.startsWith('ex:')) {
    const id = res.key.slice(3);
    tpl = S.program?.days.flatMap((d) => d.items).find((p) => p.exId === id);
    if (!tpl) {
      const lp = lastPerf(id);
      tpl = lp?.it.kind === 'time' ? { exId: id, name: S.ex[id].name, kind: 'time', minutes: lp.it.sets[0]?.min }
        : { exId: id, name: S.ex[id].name, kind: 'strength', ...(lp?.it.plan || { sets: 2, reps: [8, 12], rest: [90, 120] }) };
    }
  } else if (res.key === 'new') {
    const name = clean(res.el.querySelector('#q').value);
    if (!name) return toast('Введите название');
    tpl = { exId: slug(name) || uid(), name, kind: 'strength', sets: 2, reps: [8, 12], rir: null, rest: [90, 120] };
  }
  if (!tpl) return;
  const item = planItem(tpl, s.start, s.phase);
  if (s.end) item.sets.forEach((x) => { x.done = true; });
  s.items.push(item); save(); render(true);
  app.querySelector(`.ex[data-i="${s.items.length - 1}"]`)?.scrollIntoView({ behavior: 'smooth', block: 'center' });
}

async function finish(s) {
  const pending = s.items.reduce((n, it) => n + it.sets.filter((x) => !x.done).length, 0);
  if (pending) {
    const r = await sheet({ title: 'Завершить тренировку?', text: `Не отмечено подходов: ${pending}. Если вы их сделали, сохраните как выполненные.`, buttons: [
      { key: 'drop', label: 'Удалить неотмеченные', cls: 'primary' }, { key: 'keep', label: 'Сохранить как выполненные' }] });
    if (!r.key) return;
    s.items.forEach((it) => { it.sets = r.key === 'keep' ? it.sets.filter((x) => x.w != null || x.r != null || x.min != null).map((x) => ({ ...x, done: true })) : it.sets.filter((x) => x.done); });
  }
  s.items = s.items.filter((it) => it.sets.length);
  s.end = Date.now(); S.active = null; save(); stopRest();
  const st = stats(s);
  toast(`Тренировка сохранена: ${st.work} рабочих подходов${st.fails ? `, в отказ ${st.fails}` : ''}`);
  location.hash = '#/hist';
}

function moveSession(s, ns) {
  const delta = ns - s.start;
  s.start = ns;
  if (s.end) s.end += delta;
  for (const it of s.items) for (const x of it.sets) if (x.doneAt) x.doneAt += delta;
}

async function editWhen(s) {
  if (!s || !s.end) return;
  const old = new Date(s.start);
  const r = await sheet({
    focus: false,
    title: 'Дата и время',
    text: 'Длительность и фактический отдых сохранятся. Фаза не изменится.',
    body: `<label class="muted" style="display:block;font-size:13px;margin-top:8px">Дата<input class="field" type="date" id="wd" max="${dayKey()}" value="${dayKey(new Date(s.start))}"></label>
      <label class="muted" style="display:block;font-size:13px;margin-top:8px">Время<input class="field" type="time" id="wt" value="${hhmm(s.start)}"></label>`,
    buttons: [{ key: 'ok', label: 'Сохранить', cls: 'primary' }],
  });
  if (r.key !== 'ok') return;
  const dv = r.el.querySelector('#wd').value;
  const tv = r.el.querySelector('#wt').value;
  if (!dv) return toast('Выберите дату');
  const [y, m, d] = dv.split('-').map(Number);
  const [hh, mm] = (tv || hhmm(s.start)).split(':').map(Number);
  if (!y || !m || !d) return toast('Неверная дата');
  const ns = new Date(y, m - 1, d, hh, mm, old.getSeconds(), old.getMilliseconds()).getTime();
  if (!Number.isFinite(ns)) return toast('Неверная дата');
  if (ns > Date.now()) return toast('Дата и время не могут быть в будущем');
  if (ns === s.start) return toast('Дата не изменилась');
  moveSession(s, ns);
  saveNow(); render(true); toast('Дата изменена');
}

async function editPhase(s) {
  if (!s) return;
  const phases = cyclePhases(), cur = s.phaseIndex;
  const r = await sheet({
    title: 'Фаза тренировки',
    text: 'От фазы зависит, из какой тренировки брать рекомендации. Тренировки без фазы считаются отказными.',
    buttons: phases.map((ph, i) => ({ key: 'p' + i, label: `${cur === i ? '✓ ' : ''}${phaseOptionLabel(phases, i)}` })),
  });
  if (!r.key) return;
  const idx = +r.key.slice(1), ph = phases[idx];
  if (s.phase === ph && s.phaseIndex === idx) return;
  if (ph === 'light' && s.items.some((it) => it.sets.some((x) => x.fail))) {
    const c = await sheet({ title: 'В лёгкой фазе нет отказа', text: 'В тренировке уже отмечены отказные подходы. Сбросить отметки?', buttons: [{ key: 'y', label: 'Сбросить и сделать лёгкой', cls: 'danger' }] });
    if (c.key !== 'y') return;
    s.items.forEach((it) => it.sets.forEach((x) => { x.fail = false; }));
  }
  s.phase = ph; s.phaseIndex = idx;
  if (!s.end) s.items.forEach((it) => { if (it.kind !== 'time' && it.hint) it.hint = { text: 'Фаза изменена — веса не пересчитаны, проверьте вручную.' }; });
  save(); render(true);
  if (!s.end) toast('Фаза изменена. Веса не пересчитаны.');
}

// ================= импорт / экспорт =================
function pickFile(accept, cb) {
  const f = $('#file');
  f.accept = accept; f.value = '';
  f.onchange = () => { if (f.files[0]) cb(f.files[0]); };
  f.click();
}

async function importXlsx(file) {
  let prog;
  try { prog = parseProgram(await readXlsx(await file.arrayBuffer())); } catch (e) { return toast('Не удалось прочитать файл: ' + e.message); }
  return applyProgram(prog, file.name);
}
async function applyProgram(prog, from = '') {
  const list = prog.days.map((d) => `<b style="display:block;margin-top:8px">${esc(d.name)}</b>${d.items.map((it) => `• ${esc(it.name)} — ${it.kind === 'time' ? it.minutes + ' мин' : `${it.sets}×${rng(it.reps)}${it.rir ? ' RIR ' + esc(it.rir) : ''}`}`).join('<br>')}`).join('');
  const r = await sheet({ title: 'Загрузить программу?', text: `${esc(from)}${S.program ? '<br>Текущая программа будет заменена, история тренировок сохранится.' : ''}`,
    body: `<div style="font-size:14px;max-height:45vh;overflow:auto">${list}</div>`, buttons: [{ key: 'ok', label: `Загрузить (${prog.days.length} дн.)`, cls: 'primary' }] });
  if (r.key !== 'ok') return;
  const old = S.program?.days || [];
  // тот же день (по названию) сохраняет id, чтобы не сбилась очерёдность и «была N дн. назад»
  prog.days.forEach((d) => { d.id = old.find((o) => o.name === d.name)?.id || d.id + '-' + uid(); });
  for (const d of prog.days) for (const it of d.items) ensureEx(it.exId, it.name);
  S.program = prog; save();
  toast('Программа загружена');
  location.hash = '#/'; render();
}

async function importJson(file) {
  let j;
  try { j = JSON.parse(await file.text()); } catch (e) { return toast('Это не JSON-файл'); }
  if (j && j.v === 1 && Array.isArray(j.sessions)) {
    const r = await sheet({ title: 'Восстановить из копии?', text: `Тренировок в файле: ${j.sessions.filter((s) => s.end).length}. Текущие данные на телефоне будут заменены.`, buttons: [{ key: 'ok', label: 'Восстановить', cls: 'danger' }] });
    if (r.key !== 'ok') return;
    S = normalize(j); saveNow(); applyTheme(); toast('Данные восстановлены'); location.hash = '#/'; return render();
  }
  if (j && Array.isArray(j.days)) return applyProgram(j, file.name);
  toast('Не узнаю формат файла');
}

async function shareOrDownload(name, text, type) {
  const blob = new Blob([text], { type });
  const file = new File([blob], name, { type });
  if (navigator.canShare?.({ files: [file] }) && /Android|iPhone|iPad/i.test(navigator.userAgent)) {
    try { await navigator.share({ files: [file], title: name }); return true; } catch (e) { if (e.name === 'AbortError') return false; }
  }
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = name; document.body.append(a); a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
  return true;
}
async function exportJson() {
  saveNow();
  if (await shareOrDownload(`zal-backup-${dayKey()}.json`, JSON.stringify(S), 'application/json')) { S.settings.lastExport = Date.now(); save(); render(true); }
}
const TYPE_LABEL = { warmup: 'подводящий', work: 'рабочий', time: 'время' };

function parseDay(v) {
  const [y, m, d] = String(v || '').split('-').map(Number);
  if (!y || !m || !d) return NaN;
  return new Date(y, m - 1, d).getTime();
}

function periodRange(kind, d1, d2) {
  if (kind === 'all') return { from: -Infinity, to: Infinity, label: 'Всё время' };
  if (kind === 'day') {
    const a = parseDay(d1);
    if (!Number.isFinite(a)) return null;
    return { from: a, to: a + 864e5, label: dFull(a) };
  }
  if (kind === 'week') {
    const a = weekStart(parseDay(d1));
    if (!Number.isFinite(a)) return null;
    return { from: a, to: a + 7 * 864e5, label: `${dShort(a)}–${dShort(a + 6 * 864e5)}` };
  }
  if (kind === 'month') {
    const a = monthStart(parseDay(d1));
    if (!Number.isFinite(a)) return null;
    const d = new Date(a), b = new Date(d.getFullYear(), d.getMonth() + 1, 1).getTime();
    return { from: a, to: b, label: d.toLocaleDateString('ru-RU', { month: 'long', year: 'numeric' }) };
  }
  let a = parseDay(d1), b = parseDay(d2);
  if (!Number.isFinite(a) || !Number.isFinite(b)) return null;
  if (a > b) [a, b] = [b, a];
  return { from: a, to: b + 864e5, label: `${dFull(a)}–${dFull(b)}` };
}

function rangeFile(kind, range) {
  if (kind === 'all') return 'vse';
  if (kind === 'day') return dayKey(new Date(range.from));
  if (kind === 'week') return 'week-' + dayKey(new Date(range.from));
  if (kind === 'month') {
    const d = new Date(range.from);
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
  }
  return `${dayKey(new Date(range.from))}_${dayKey(new Date(range.to - 864e5))}`;
}

function restActual(it, j) {
  const x = it.sets[j];
  if (!x?.doneAt || x.type === 'time') return null;
  for (let k = j - 1; k >= 0; k--) {
    const y = it.sets[k];
    if (y.doneAt && y.type !== 'time') {
      const sec = Math.round((x.doneAt - y.doneAt) / 1000);
      return sec >= 0 && sec <= 6 * 3600 ? sec : null;
    }
  }
  return null;
}

function durationMin(s) {
  if (!s.end) return '';
  const m = mins(s.end - s.start);
  return m > 6 * 60 ? '' : m;
}

function sessionRestValues(s) {
  const out = [];
  for (const it of s.items) {
    if (it.kind === 'time') continue;
    it.sets.forEach((x, j) => { if (x.type === 'work') { const r = restActual(it, j); if (r != null) out.push(r); } });
  }
  return out;
}

function groupPhase(list) {
  const set = new Set(list.map((s) => s.phase).filter(Boolean));
  return set.size === 1 ? phaseLabel([...set][0]) : set.size ? 'смешанная' : '';
}

function summaryMetrics(list) {
  let work = 0, fails = 0, ton = 0, cardio = 0, dur = 0;
  const ex = new Set(), rests = [];
  for (const s of list) {
    const st = stats(s);
    work += st.work; fails += st.fails; ton += st.ton;
    s.items.forEach((it) => {
      ex.add(it.exId);
      for (const x of it.sets) if (x.done && x.type === 'time') cardio += x.min || 0;
    });
    const d = durationMin(s);
    if (d !== '') dur += d;
    rests.push(...sessionRestValues(s));
  }
  return { work, fails, ton: Math.round(ton), cardio: Math.round(cardio), dur, ex: ex.size, rest: rests.length ? Math.round(rests.reduce((a, b) => a + b, 0) / rests.length) : '' };
}

function detailRows(list) {
  const rows = [['Дата', 'Время', 'Неделя', 'Месяц', 'Тренировка', 'Фаза', 'Упражнение', '№', 'Тип', 'Вес, кг', 'Повторы', 'Отказ', 'Минуты', 'RIR', 'Отдых план', 'Отдых факт, с', 'Тоннаж, кг']];
  for (const s of list) for (const it of s.items) {
    let n = { warmup: 0, work: 0, time: 0 };
    it.sets.forEach((x, j) => {
      if (!x.done) return;
      const type = x.type || 'work';
      const ton = type === 'work' && x.w != null && x.r != null ? fmtN(r2(x.w * x.r)) : '';
      rows.push([
        dFull(s.start), hhmm(s.start), `${dShort(weekStart(s.start))}–${dShort(weekStart(s.start) + 6 * 864e5)}`,
        new Date(s.start).toLocaleDateString('ru-RU', { month: 'long', year: 'numeric' }),
        s.dayName, phaseLabel(s.phase), it.name, ++n[type], TYPE_LABEL[type] || type,
        fmtN(x.w), x.r ?? '', x.fail ? 'да' : '', fmtN(x.min), it.plan?.rir ?? '',
        restTxt(it.plan?.rest), restActual(it, j) ?? '', ton,
      ]);
    });
  }
  return rows;
}

function summaryRows(list) {
  const rows = [['Уровень', 'Период', 'Фаза', 'Тренировок', 'Упражнений', 'Рабочих подходов', 'В отказ', 'Тоннаж, кг', 'Кардио, мин', 'Средний отдых, с', 'Длительность, мин']];
  for (const s of list) {
    const m = summaryMetrics([s]);
    rows.push(['Тренировка', `${dFull(s.start)} ${hhmm(s.start)} · ${s.dayName}`, phaseLabel(s.phase), 1, m.ex, m.work, m.fails, m.ton, m.cardio, m.rest, durationMin(s)]);
  }
  const weeks = new Map();
  for (const s of list) { const k = weekStart(s.start); if (!weeks.has(k)) weeks.set(k, []); weeks.get(k).push(s); }
  for (const [k, group] of [...weeks.entries()].sort((a, b) => a[0] - b[0])) {
    const m = summaryMetrics(group);
    rows.push(['Неделя', `${dShort(k)}–${dShort(k + 6 * 864e5)}`, groupPhase(group), group.length, m.ex, m.work, m.fails, m.ton, m.cardio, m.rest, m.dur]);
  }
  const months = new Map();
  for (const s of list) { const k = monthStart(s.start); if (!months.has(k)) months.set(k, []); months.get(k).push(s); }
  for (const [k, group] of [...months.entries()].sort((a, b) => a[0] - b[0])) {
    const m = summaryMetrics(group);
    rows.push(['Месяц', new Date(k).toLocaleDateString('ru-RU', { month: 'long', year: 'numeric' }), groupPhase(group), group.length, m.ex, m.work, m.fails, m.ton, m.cardio, m.rest, m.dur]);
  }
  return rows;
}

function csvRows(rows) {
  return '\uFEFF' + rows.map((r) => r.map((c) => `"${String(c ?? '').replace(/"/g, '""')}"`).join(';')).join('\r\n');
}

async function openExport() {
  const today = dayKey();
  const p = sheet({
    focus: false,
    title: 'Экспорт истории',
    text: 'Выберите период и тип файла. CSV откроется в Excel.',
    body: `<label class="muted" style="display:block;font-size:13px;margin-top:8px">Период
        <select class="field" id="expKind"><option value="week" selected>Неделя</option><option value="day">День</option><option value="month">Месяц</option><option value="range">Диапазон</option><option value="all">Всё время</option></select></label>
      <label class="muted" id="expD1L" style="display:block;font-size:13px;margin-top:8px"><span id="expD1T">Любая дата недели</span>
        <input class="field" type="date" id="expD1" value="${today}"></label>
      <label class="muted" id="expD2L" hidden style="display:block;font-size:13px;margin-top:8px">По
        <input class="field" type="date" id="expD2" value="${today}"></label>
      <label class="muted" style="display:block;font-size:13px;margin-top:8px">Что выгрузить
        <select class="field" id="expView"><option value="sets">Подробно — подходы</option><option value="summary">Сводка — тренировки, недели, месяцы</option></select></label>
      <small id="expPrev" style="display:block;margin-top:10px"></small>`,
    buttons: [{ key: 'go', label: 'Скачать CSV', cls: 'primary' }],
  });
  const bg = document.querySelector('.sheet-bg:last-of-type');
  const q = (sel) => bg.querySelector(sel);
  const upd = () => {
    const kind = q('#expKind').value;
    q('#expD1L').hidden = kind === 'all';
    q('#expD2L').hidden = kind !== 'range';
    q('#expD1T').textContent = kind === 'month' ? 'Любая дата месяца' : kind === 'week' ? 'Любая дата недели' : 'Дата';
    const r = periodRange(kind, q('#expD1').value, q('#expD2').value);
    q('#expPrev').textContent = r ? `Период: ${r.label}` : 'Выберите дату';
  };
  ['#expKind', '#expD1', '#expD2'].forEach((sel) => { q(sel).addEventListener('input', upd); q(sel).addEventListener('change', upd); });
  upd();
  const r = await p;
  if (r.key !== 'go') return;
  await exportHistory(r.el.querySelector('#expView').value, r.el.querySelector('#expKind').value, r.el.querySelector('#expD1').value, r.el.querySelector('#expD2').value);
}

async function exportHistory(view, kind, d1, d2) {
  const range = periodRange(kind, d1, d2);
  if (!range) return toast('Выберите корректный период');
  const list = finished().filter((s) => s.start >= range.from && s.start < range.to).sort((a, b) => a.start - b.start);
  if (!list.length) return toast('За выбранный период нет тренировок');
  const rows = view === 'summary' ? summaryRows(list) : detailRows(list);
  await shareOrDownload(`zal-${rangeFile(kind, range)}_${view === 'summary' ? 'svodka' : 'podrobno'}.csv`, csvRows(rows), 'text/csv');
}

// ================= старт =================
function applyTheme() {
  if (S.settings.theme === 'auto') delete document.documentElement.dataset.theme;
  else document.documentElement.dataset.theme = S.settings.theme;
}
applyTheme();
render();
setInterval(() => { if (route.name === 'work' && !document.hidden) { const el = app.querySelector('#wclock'); const s = sessionById(route.id); if (el && s && !s.end) el.textContent = 'идёт · ' + elapsed(s); } }, 20000);
if ('serviceWorker' in navigator && location.protocol !== 'file:') navigator.serviceWorker.register('sw.js').catch(() => {});

// для отладки и тестов
window.__zal = { get state() { return S; }, applyProgramDirect(p) { S.program = p; for (const d of p.days) for (const it of d.items) ensureEx(it.exId, it.name); saveNow(); render(); } };
