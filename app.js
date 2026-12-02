import { write, readAll } from './db.js';
import { lecturesToXlsx } from './xlsx.js';

const $ = s => document.querySelector(s);
const view = $('#view'), sheet = $('#sheet');
const MIN = 60000, LONG = 3 * 60 * MIN;
let lectures = [], classes = [], tab = 'lecture';
let draft = { className: '', topic: '' };
let busy = false, guardUntil = 0, toastTimer;

const esc = s => String(s).replace(/[&<>"']/g, c => `&#${c.charCodeAt(0)};`);
const pad = n => String(n).padStart(2, '0');
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 9);
const floorMin = t => Math.floor(t / MIN) * MIN;
const dateKey = t => { const d = new Date(t); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
const monthKey = t => dateKey(t).slice(0, 7);
const timeKey = t => { const d = new Date(t); return `${pad(d.getHours())}:${pad(d.getMinutes())}`; };
const usDate = t => { const [y, m, d] = dateKey(t).split('-'); return `${m}/${d}/${y.slice(2)}`; };
const clock = t => new Date(t).toLocaleTimeString('en-US', { hour: 'numeric', minute: '2-digit' });
const dur = ms => { const m = Math.floor(ms / MIN); return `${Math.floor(m / 60)}:${pad(m % 60)}`; };
const elapsed = ms => { const s = Math.max(0, Math.floor(ms / 1000)); return `${Math.floor(s / 3600)}:${pad(Math.floor(s / 60) % 60)}:${pad(s % 60)}`; };
const active = () => lectures.find(l => !l.end);
const done = () => lectures.filter(l => l.end).sort((a, b) => a.start - b.start);
const inMonth = m => done().filter(l => monthKey(l.start) === m);
const sum = ls => ls.reduce((n, l) => n + l.end - l.start, 0);
let month = null; // null follows the latest month that has lectures
const monthName = k => { const [y, m] = k.split('-').map(Number); return new Date(y, m - 1, 1).toLocaleDateString('en-US', { month: 'long', year: 'numeric' }); };
const latestMonth = () => { const d = done(); return d.length ? monthKey(d[d.length - 1].start) : monthKey(Date.now()); };
const dayName = t => new Date(t).toLocaleDateString('en-US', { weekday: 'long', month: 'long', day: 'numeric' });

async function refresh() {
  ({ lectures, classes } = await readAll());
  classes.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }));
}
// Saves, reloads and redraws. Returns false when nothing was saved.
async function save(ops) {
  try { await write(ops); await refresh(); render(); return true; }
  catch (e) { console.error(e); toast('Could not save. Free up iPhone storage and try again.'); return false; }
}
function toast(msg, label, fn) {
  const t = $('#toast');
  t.innerHTML = `<span>${esc(msg)}</span>${label ? `<button>${esc(label)}</button>` : ''}`;
  if (label) t.querySelector('button').onclick = () => { t.className = ''; fn(); };
  t.className = 'on';
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { t.className = ''; }, label ? 8000 : 4000);
}
const rowHtml = l => `<button class="row" data-edit="${esc(l.id)}"><span class="when">${clock(l.start)}<br>${clock(l.end)}</span><span class="what"><b>${l.topic ? esc(l.topic) : '<span class="missing">Add topic</span>'}</b><span class="soft">${esc(l.className)}</span></span><span class="dur">${dur(l.end - l.start)}</span></button>`;

function render() {
  document.querySelectorAll('nav button').forEach(b => b.dataset.tab === tab ? b.setAttribute('aria-current', 'page') : b.removeAttribute('aria-current'));
  ({ lecture: renderLecture, month: renderMonth, settings: renderSettings })[tab]();
  view.querySelectorAll('[data-edit]').forEach(b => { b.onclick = () => openLecture(lectures.find(l => l.id === b.dataset.edit)); });
}

function renderLecture() {
  const a = active(), today = done().filter(l => dateKey(l.start) === dateKey(Date.now()));
  const installed = navigator.standalone || matchMedia('(display-mode: standalone)').matches;
  const install = !installed && /iPhone|iPad|Macintosh.*Mobile/.test(navigator.userAgent)
    ? '<div class="banner">Before you record anything: tap Share, then Add to Home Screen, and use the app from its icon.</div>' : '';
  const list = today.length ? `<section><h2>Today, ${dur(sum(today))} total</h2><div class="register">${today.reverse().map(rowHtml).join('')}</div></section>` : '';

  if (a) {
    view.innerHTML = `<div class="home">${install}
      <div><h1>${esc(a.className)}</h1><p class="soft">Started at ${clock(a.start)}${dateKey(a.start) !== dateKey(Date.now()) ? ` on ${usDate(a.start)}` : ''} <button class="link" id="fix">Edit</button></p></div>
      <div class="clock" id="clock"></div>
      <div class="banner" id="long" hidden>Running for over 3 hours. <button id="setend">Set the real end time</button></div>
      <input id="topic" aria-label="Topic" placeholder="Topic" maxlength="300" value="${esc(a.topic)}" autocomplete="off">
      <button class="big end" id="end">End<small>lecture</small></button>${list}</div>`;
    tick();
    $('#topic').oninput = e => { a.topic = e.target.value; write([['lectures', 'put', { ...a }]]).catch(() => toast('Could not save the topic.')); };
    $('#end').onclick = endLecture;
    $('#fix').onclick = $('#setend').onclick = () => openLecture(a);
    return;
  }
  if (draft.className && !classes.some(c => c.name === draft.className)) draft.className = '';
  view.innerHTML = `<div class="home">${install}
    <h1>${classes.length ? 'Which class?' : 'Add your first class'}</h1>
    <div class="chips" id="chips">${classes.map(c => `<button class="chip" data-c="${esc(c.name)}" aria-pressed="${c.name === draft.className}">${esc(c.name)}</button>`).join('')}${classes.length ? '' : '<button class="chip" id="add">Add a class</button>'}</div>
    <input id="topic" aria-label="Topic" placeholder="Topic" maxlength="300" value="${esc(draft.topic)}" autocomplete="off">
    <div class="recent" id="recent"></div>
    <button class="big start" id="start">Start<small id="startfor"></small></button>${list}</div>`;
  const sync = () => {
    view.querySelectorAll('[data-c]').forEach(b => b.setAttribute('aria-pressed', b.dataset.c === draft.className));
    $('#startfor').textContent = draft.className || 'lecture';
    const topics = draft.className ? [...new Set(done().reverse().filter(l => l.className === draft.className && l.topic).map(l => l.topic))].slice(0, 4) : [];
    $('#recent').hidden = !topics.length;
    $('#recent').style.display = topics.length ? '' : 'none';
    $('#recent').innerHTML = topics.map(t => `<button>${esc(t)}</button>`).join('');
    [...$('#recent').children].forEach((b, i) => { b.onclick = () => { draft.topic = $('#topic').value = topics[i]; }; });
  };
  view.querySelectorAll('[data-c]').forEach(b => { b.onclick = () => { draft.className = b.dataset.c; sync(); }; });
  if ($('#add')) $('#add').onclick = () => openClass();
  $('#topic').oninput = e => { draft.topic = e.target.value; };
  $('#start').onclick = startLecture;
  sync();
}

function tick() {
  const a = active();
  if (!a || !$('#clock')) return;
  $('#clock').textContent = elapsed(Date.now() - a.start);
  $('#long').hidden = Date.now() - a.start < LONG;
}

async function startLecture() {
  if (busy || Date.now() < guardUntil) return;
  if (!classes.length) return openClass();
  if (!draft.className) { view.scrollTo(0, 0); return toast('Choose a class first.'); }
  const now = Date.now();
  busy = true;
  try {
    await refresh();
    if (active()) return render();
    if (await save([['lectures', 'put', { id: uid(), className: draft.className, topic: draft.topic.trim(), start: now, end: null }]])) {
      draft = { className: '', topic: '' };
      guardUntil = Date.now() + 1500; // a double tap must not hit the button that replaces this one
    }
  } finally { busy = false; }
}

async function endLecture() {
  if (busy || Date.now() < guardUntil) return;
  const a = active(), now = Date.now();
  if (!a) return render();
  // Whole minutes, so the sheet duration always equals end minus start.
  const start = floorMin(a.start), end = floorMin(now);
  if (end <= start) {
    if (now >= a.start && !confirm('This lecture has run for less than a minute. Discard it?')) return;
    if (now < a.start) return toast('The phone clock is earlier than the start time. Tap Edit to fix it.');
    await save([['lectures', 'delete', a.id]]);
    return;
  }
  busy = true;
  try {
    const l = { ...a, topic: a.topic.trim(), start, end };
    if (!await save([['lectures', 'put', l]])) return;
    guardUntil = Date.now() + 1500;
    toast(`Saved, ${dur(end - start)}`, 'Undo', async () => {
      if (active()) return toast('Another lecture is already running.');
      const cur = lectures.find(x => x.id === l.id);
      if (cur) await save([['lectures', 'put', { ...cur, start: a.start, end: null }]]);
    });
    if (!l.topic) openLecture(l, true);
  } finally { busy = false; }
}

function renderMonth() {
  const shown = month || latestMonth();
  const ls = inMonth(shown), missing = ls.filter(l => !l.topic).length;
  const name = monthName(shown);
  const months = [...new Set([shown, monthKey(Date.now()), ...done().map(l => monthKey(l.start))])].sort().reverse();
  const keys = [...new Set(ls.map(l => dateKey(l.start)))].reverse();
  const body = keys.map(k => { const d = ls.filter(l => dateKey(l.start) === k).reverse(); return `<h2 class="day"><span>${dayName(d[0].start)}</span><span>${dur(sum(d))}</span></h2><div class="register">${d.map(rowHtml).join('')}</div>`; }).join('');
  view.innerHTML = `<div class="page"><select id="pick" class="title" aria-label="Month">${months.map(k => `<option value="${k}" ${k === shown ? 'selected' : ''}>${monthName(k)}</option>`).join('')}</select>
    <p class="soft">${ls.length} ${ls.length === 1 ? 'lecture' : 'lectures'}, ${dur(sum(ls))} total</p>
    ${missing ? `<p class="missing">${missing} ${missing === 1 ? 'lecture has' : 'lectures have'} no topic</p>` : ''}
    ${active() && monthKey(active().start) === shown ? '<p class="soft">The lecture running now is left out until you end it.</p>' : ''}
    <button class="action" id="export">Export ${name}</button>
    <button class="action alt" id="addl">Add a missed lecture</button>
    ${body || '<p class="soft">No lectures in this month.</p>'}</div>`;
  $('#pick').onchange = e => { month = e.target.value; render(); };
  $('#addl').onclick = () => classes.length ? openLecture(null) : openClass();
  $('#export').onclick = () => {
    const rows = inMonth(shown);
    if (!rows.length) return toast('There are no lectures to export in this month.');
    if (rows.some(l => !l.topic) && !confirm('Some lectures have no topic. Export anyway?')) return;
    share(lecturesToXlsx(rows, name), `Lectures ${name}.xlsx`);
  };
}

async function share(blob, filename) {
  const file = new File([blob], filename, { type: blob.type });
  if (/iPhone|iPad|Macintosh.*Mobile/.test(navigator.userAgent) || navigator.maxTouchPoints > 1) {
    if (navigator.canShare?.({ files: [file] })) {
      try { await navigator.share({ files: [file] }); } catch (e) { if (e.name !== 'AbortError') toast('Could not open the share sheet. Tap the button again.'); }
      return;
    }
  }
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = filename;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 60000);
}

function renderSettings() {
  view.innerHTML = `<div class="page"><h1>Classes</h1>
    ${classes.map(c => `<button class="row" data-class="${esc(c.id)}"><span class="what"><b>${esc(c.name)}</b></span><span class="soft">Edit</span></button>`).join('') || '<p class="soft">No classes yet. Add one, such as Grade 8-B.</p>'}
    <button class="action" id="addc">Add a class</button>
    <h2>Backup</h2><p class="soft">Lectures are stored only on this phone. Deleting the app can delete them, so save a backup to iCloud Drive each month.</p>
    <button class="action alt" id="backup">Save a backup</button>
    <button class="action alt" id="restore">Restore a backup</button>
    <input type="file" id="file" accept=".json,application/json" hidden></div>`;
  view.querySelectorAll('[data-class]').forEach(b => { b.onclick = () => openClass(classes.find(c => c.id === b.dataset.class)); });
  $('#addc').onclick = () => openClass();
  $('#backup').onclick = () => share(new Blob([JSON.stringify({ app: 'lecture-log', version: 1, lectures, classes })], { type: 'application/json' }), `Lecture_backup_${dateKey(Date.now())}.json`);
  $('#restore').onclick = () => $('#file').click();
  $('#file').onchange = async e => {
    let d;
    try {
      d = JSON.parse(await e.target.files[0].text());
      const text = v => typeof v === 'string', when = v => Number.isFinite(v) && v > 0 && v < 4e12;
      if (d.app !== 'lecture-log' || !d.lectures.every(l => text(l.id) && text(l.className) && text(l.topic) && when(l.start) && (l.end === null || (when(l.end) && l.end > l.start))) || !d.classes.every(c => text(c.id) && text(c.name) && c.name)) throw 0;
    } catch { return toast('That file is not a Lecture Log backup.'); }
    let running = !!active();
    const add = d.lectures.filter(l => {
      if (lectures.some(x => x.id === l.id)) return false;
      if (!l.end) { if (running) return false; running = true; }
      return true;
    });
    const addC = d.classes.filter(c => !classes.some(x => x.id === c.id || x.name === c.name));
    const ops = [...add.map(({ id, className, topic, start, end }) => ['lectures', 'put', { id, className, topic, start, end }]), ...addC.map(({ id, name }) => ['classes', 'put', { id, name }])];
    if (await save(ops)) toast(`Restored ${add.length} ${add.length === 1 ? 'lecture' : 'lectures'}`);
  };
}

function openClass(c) {
  sheet.innerHTML = `<form><h1>${c ? 'Edit class' : 'Add a class'}</h1>
    <label>Class name<input id="cname" maxlength="60" placeholder="Grade 8-B" value="${esc(c?.name || '')}" autocomplete="off"></label>
    ${c ? '<p class="soft">Renaming also updates past lectures.</p>' : ''}<p class="err" id="err" role="alert"></p>
    <button class="action">Save class</button><button type="button" class="action alt" id="cancel">Cancel</button>
    ${c ? '<button type="button" class="action alt danger" id="del">Remove class</button>' : ''}</form>`;
  sheet.showModal();
  $('#cancel').onclick = () => sheet.close();
  sheet.querySelector('form').onsubmit = async e => {
    e.preventDefault();
    const name = $('#cname').value.trim();
    if (!name) return void ($('#err').textContent = 'Enter a class name.');
    if (classes.some(x => x.id !== c?.id && x.name.toLowerCase() === name.toLowerCase())) return void ($('#err').textContent = 'You already have this class.');
    const ops = [['classes', 'put', { id: c?.id || uid(), name }]];
    if (c) lectures.filter(l => l.className === c.name).forEach(l => ops.push(['lectures', 'put', { ...l, className: name }]));
    if (!c && tab === 'lecture') draft.className = name;
    if (await save(ops)) sheet.close();
  };
  if (c) $('#del').onclick = async () => {
    if (confirm(`Remove ${c.name}? Past lectures are kept.`) && await save([['classes', 'delete', c.id]])) sheet.close();
  };
}

// l = null adds a lecture; a running lecture has no end until one is filled in.
function openLecture(l, justEnded) {
  if (l === undefined) return;
  const running = l && !l.end;
  const names = [...new Set([...classes.map(c => c.name), ...(l ? [l.className] : [])])];
  const day0 = l ? dateKey(l.start) : (!month || month === monthKey(Date.now()) ? dateKey(Date.now()) : month + '-01');
  const init = { date: day0, start: l ? timeKey(l.start) : '', end: l?.end ? timeKey(l.end) : '' };
  sheet.innerHTML = `<form><h1>${justEnded ? 'What was the topic?' : l ? 'Edit lecture' : 'Add a missed lecture'}</h1>
    <label>Topic<input id="ftopic" maxlength="300" value="${esc(l?.topic || '')}" autocomplete="off"></label>
    <label>Class<select id="fclass">${names.map(n => `<option ${n === l?.className ? 'selected' : ''}>${esc(n)}</option>`).join('')}</select></label>
    <label>Date<input id="fdate" type="date" value="${init.date}" required></label>
    <div class="two"><label>Start<input id="fstart" type="time" value="${init.start}" required></label><label>End<input id="fend" type="time" value="${init.end}" ${running ? '' : 'required'}></label></div>
    ${running ? '<p class="soft">Leave End empty to keep the lecture running.</p>' : ''}
    <p class="err" id="err" role="alert"></p><button class="action">Save lecture</button>
    <button type="button" class="action alt" id="cancel">${justEnded ? 'Add topic later' : 'Cancel'}</button>
    ${l ? '<button type="button" class="action alt danger" id="del">Delete lecture</button>' : ''}</form>`;
  sheet.showModal();
  const fail = m => { $('#err').textContent = m; };
  $('#cancel').onclick = () => sheet.close();
  sheet.querySelector('form').onsubmit = async e => {
    e.preventDefault();
    const topic = $('#ftopic').value.trim(), date = $('#fdate').value, s = $('#fstart').value, en = $('#fend').value;
    if (!topic && !running) return fail('Enter the topic.');
    const changed = !l || date !== init.date || s !== init.start || en !== init.end;
    let start = l?.start, end = l?.end ?? null;
    if (changed) {
      if (!date || !s) return fail('Enter the date and start time.');
      if (!en && !running) return fail('Enter the end time.');
      start = running && date === init.date && s === init.start && !en ? l.start : new Date(`${date}T${s}`).getTime();
      end = en ? new Date(`${date}T${en}`).getTime() : null;
      if (start > Date.now() || (end && end > Date.now())) return fail('That time is in the future.');
      if (end && end <= start) return fail('The end time must be after the start time, on the same date.');
      const clash = lectures.find(x => x.id !== l?.id && start < (x.end ?? Date.now()) && (end ?? Date.now()) > x.start);
      if (clash && !confirm(`This overlaps ${clash.className}, ${clock(clash.start)}. Save anyway?`)) return;
    }
    if (end && !topic) return fail('Enter the topic.');
    if (end) month = monthKey(start);
    if (await save([['lectures', 'put', { id: l?.id || uid(), className: $('#fclass').value, topic, start, end }]])) { sheet.close(); toast('Lecture saved'); }
  };
  if (l) $('#del').onclick = async () => {
    if (confirm('Delete this lecture?') && await save([['lectures', 'delete', l.id]])) { sheet.close(); toast('Lecture deleted'); }
  };
}

document.querySelectorAll('nav button').forEach(b => { b.onclick = () => { tab = b.dataset.tab; view.scrollTo(0, 0); render(); }; });
setInterval(tick, 1000);
let lastDay = dateKey(Date.now());
document.addEventListener('visibilitychange', async () => {
  if (document.visibilityState !== 'visible') return;
  tick();
  if (sheet.open || document.activeElement?.tagName === 'INPUT') return;
  const today = dateKey(Date.now());
  if (today !== lastDay) { lastDay = today; month = null; }
  try { await refresh(); render(); } catch (e) { console.error(e); }
});
refresh().then(render, e => { console.error(e); view.innerHTML = '<div class="banner">Your lectures could not be opened. Close the app fully and open it again. If you are in Private Browsing, turn it off.</div>'; });
navigator.storage?.persist?.().catch(() => {});
if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(console.error);
