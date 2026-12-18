'use strict';
const $ = s => document.querySelector(s);
const el = (tag, props = {}, ...kids) => {
  const n = Object.assign(document.createElement(tag), props);
  n.append(...kids.filter(k => k != null && k !== false));
  return n;
};
const icon = (name, cls = 'i') => {
  const ns = 'http://www.w3.org/2000/svg', s = document.createElementNS(ns, 'svg'), u = document.createElementNS(ns, 'use');
  s.setAttribute('class', cls); s.setAttribute('aria-hidden', 'true'); u.setAttribute('href', '#' + name); s.append(u);
  return s;
};
const tag = (text, kind = '') => el('div', {className: 'tag ' + kind}, icon(kind === 'good' ? 'check' : 'alert'), el('span', {textContent: text}));
let cfg, job = null, manual = {}, periods = {}, opened = new Set(), periodTouched = false, busy = false;

async function api(url, opts = {}) {
  if (opts.json) { opts.body = JSON.stringify(opts.json); opts.headers = {'Content-Type': 'application/json'}; }
  let res;
  try { res = await fetch(url, opts); }
  catch { throw new Error('Proqram cavab vermir. start.bat pəncərəsinin açıq olduğunu yoxlayın.'); }
  const data = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error(data.error || 'Əməliyyat alınmadı. Səhifəni yeniləyib təkrar cəhd edin.');
  return data;
}
function say(text) { $('#msg span').textContent = text || ''; $('#msg').hidden = !text; if (text) $('#msg').scrollIntoView({block: 'nearest'}); }
$('#msg button').onclick = () => say('');
const guard = fn => async (...a) => { try { await fn(...a); } catch (e) { say(e.message); } };

// Sətrin açarı aktın (yoxdursa hesabın) id-sidir: sıra və ya cüt dəyişsə də əl ilə yazılan itmir
const keyOf = r => (r.akt || r.hesab).id;
const ids = r => [r.akt, r.hesab].filter(Boolean).map(d => d.id);
const int = v => /^\d+$/.test(String(v).trim()) ? Number(v) : null;

// ---------- dövr və sayğac düymələri ----------
const month = () => Number($('#months input:checked').value);
const setMonth = m => { $(`#months input[value="${m}"]`).checked = true; };
const lastDay = (y, m) => new Date(y || 2000, m, 0).getDate();
const daysIn = () => lastDay(int($('#year').value), month());
// Sətrin öz tarixi, yoxdursa yuxarıda seçilən ümumi tarix
const periodOf = r => periods[keyOf(r)] || {day: int($('#day').value), month: month(), year: int($('#year').value)};
const sayPeriod = (p, withDay) => `${withDay ? p.day + ' ' : ''}${cfg.months[p.month - 1]} ${p.year ?? ''}`;

document.querySelectorAll('[data-step]').forEach(b => b.onclick = () => {
  const [id, by] = b.dataset.step.split(','), f = $('#' + id);
  const [low, high] = id === 'day' ? [1, daysIn()] : id === 'year' ? [2000, 2099] : [0, 9999999];
  f.value = Math.max(low, Math.min(high, (int(f.value) ?? low) + Number(by)));
  if (id === 'year') periodTouched = true;
  refresh();
});

// ---------- nömrələr ----------
function numbering() {
  const start = int($('#start').value);
  const rows = (job?.rows || []).map((r, i) => {
    const m = manual[keyOf(r)], auto = start === null ? null : start + i + 1;
    return {r, auto, manual: m !== undefined, number: m !== undefined ? int(m) : auto};
  });
  const seen = {};
  for (const x of rows) if (x.number) (seen[x.number] ??= []).push(x);
  for (const list of Object.values(seen)) if (list.length > 1) list.forEach(x => x.dup = true);
  return rows;
}

const inputs = new Map();
const removeDocs = list => guard(async () => {
  job = await api(`/api/jobs/${job.id}/remove`, {method: 'POST', json: {ids: list}}); drawRows();
});
const labelled = (node, text) => { node.setAttribute('aria-label', text); node.title = text; return node; };

// Faylın qarşı tərəfini seçmək: başqa cütdə olan fayl seçilsə, yerlərini dəyişirlər
function drawMatch(r) {
  const kind = r.akt ? 'hesab' : 'akt', now = r.akt && r.hesab;
  const option = x => el('option', {value: x[kind].id, textContent: `${x[kind].name} (${x[kind].company || 'adsız'})`, selected: x === r});
  const having = job.rows.filter(x => x[kind]), other = kind === 'akt' ? 'hesab' : 'akt';
  const free = having.filter(x => x === r || !x[other]), taken = having.filter(x => x !== r && x[other]);
  const select = el('select', {className: now ? '' : 'none', disabled: !having.length},
    el('option', {value: '', textContent: kind === 'hesab' ? 'Hesab yoxdur' : 'Akt yoxdur', selected: !now}),
    free.length > 0 && el('optgroup', {label: now ? 'Hazırkı və sərbəst' : 'Sərbəst'}, ...free.map(option)),
    taken.length > 0 && el('optgroup', {label: 'Başqa cütdə olanlar'}, ...taken.map(option)));
  select.onchange = guard(async () => {
    const pick = select.value || null;
    const json = kind === 'hesab' ? {akt: r.akt.id, hesab: pick} : {akt: pick, hesab: r.hesab.id};
    try { job = await api(`/api/jobs/${job.id}/match`, {method: 'POST', json}); }
    finally { drawRows(); }
  });
  labelled(select, `${r.company || r.old || 'Adsız'}: ${kind === 'hesab' ? 'hesabı' : 'aktı'} seç`);
  return el('div', {className: 'file match'}, icon(kind), select,
    now && labelled(el('button', {type: 'button', className: 'x', onclick: removeDocs([r.hesab.id])}, icon('close')), `${r.hesab.name}: siyahıdan çıxar`));
}

// Sətrin öz tarixi: gün yalnız hesabda var
function drawEditor(r, reset) {
  const key = keyOf(r), p = periodOf(r);
  const day = el('input', {type: 'number', min: 1, max: 31, value: p.day});
  const mon = el('select', {}, ...cfg.months.map((m, i) => el('option', {value: i + 1, textContent: m, selected: i + 1 === p.month})));
  const year = el('input', {type: 'number', min: 2000, max: 2099, value: p.year});
  const save = () => {
    const y = Math.max(2000, Math.min(2099, int(year.value) || p.year)), m = Number(mon.value);
    const d = Math.max(1, Math.min(lastDay(y, m), int(day.value) || 1));
    Object.assign(day, {value: d}); Object.assign(year, {value: y});
    periods[key] = {day: d, month: m, year: y};
    refresh();
  };
  for (const f of [day, mon, year]) f.onchange = save;
  return el('div', {className: 'editor'},
    r.hesab && el('label', {}, 'Hesabın günü', day), el('label', {}, 'Ay', mon), el('label', {}, 'İl', year), reset);
}

function drawRow(r) {
  const who = r.company || r.old || 'Adsız', key = keyOf(r);
  const input = el('input', {className: 'new', inputMode: 'numeric', autocomplete: 'off', maxLength: 8});
  input.setAttribute('aria-label', `${who}: yeni nömrə`);
  const auto = () => { delete manual[key]; refresh(); };
  input.oninput = () => { manual[key] = input.value; refresh(); };
  input.onblur = () => { if (!input.value.trim()) auto(); };
  const back = labelled(el('button', {type: 'button', className: 'sq undo', onclick: auto}, icon('undo')), `${who}: avtomatik nömrəyə qaytar`);
  const pen = icon('pencil'), note = tag('Nömrə təkrarlanır', 'bad');

  const d = [r.akt, r.hesab].filter(Boolean), tags = [];
  if (r.mismatch) tags.push(`Şirkət adları fərqlidir: ${r.akt.company} / ${r.hesab.company}`);
  if (r.akt && r.hesab && r.akt.old !== r.hesab.old) tags.push(`Köhnə nömrələr fərqlidir: akt ${r.akt.old ?? 'yoxdur'}, hesab ${r.hesab.old ?? 'yoxdur'}`);
  d.forEach(x => x.problems.forEach(p => tags.push(`${x.kind === 'akt' ? 'Akt' : 'Hesab'}: ${p}`)));

  const first = r.akt || r.hesab;
  const file = el('div', {className: 'file'}, icon(first.kind), el('span', {textContent: first.name}),
    r.akt && r.hesab && labelled(el('button', {type: 'button', className: 'x', onclick: removeDocs([first.id])}, icon('close')), `${first.name}: siyahıdan çıxar`));
  const now = [...new Set(d.map(x => x.month ? `${cfg.months[x.month - 1]} ${x.year}` : 'tapılmadı'))].join(', ');
  const when = el('b');
  const reset = el('button', {type: 'button', className: 'link', onclick: () => { delete periods[key]; drawRows(); }}, icon('undo'), 'Ümumi tarixə qaytar');
  const toggle = el('button', {type: 'button', className: 'when', onclick: () => { opened.has(key) ? opened.delete(key) : opened.add(key); drawRows(); }},
    el('small', {textContent: `${now} →`}), when, icon('pencil'));
  toggle.setAttribute('aria-expanded', opened.has(key)); toggle.title = 'Bu sətrin tarixini dəyiş';
  const rm = labelled(el('button', {type: 'button', className: 'rm', onclick: removeDocs(ids(r))}, icon('trash')), `${who}: siyahıdan çıxar`);
  inputs.set(key, {input, back, pen, note, when, reset});

  return el('li', {className: 'row'},
    el('span', {className: 'old', textContent: r.old ?? '?', title: 'Köhnə nömrə'}), icon('arrow'),
    el('div', {className: 'newbox'}, input, pen, back, note),
    el('div', {className: 'info'}, el('div', {className: 'co', textContent: r.company || 'Adsız'}), file, drawMatch(r), ...tags.map(t => tag(t))),
    toggle, rm, opened.has(key) && drawEditor(r, reset));
}
function drawRows() {
  inputs.clear();
  $('#rows').replaceChildren(...(job?.rows || []).map(drawRow));
  refresh();
}

function used() {
  const s = new Set();
  for (const r of job?.rows || []) for (const d of [r.akt, r.hesab]) if (d) { d.signers.forEach(k => s.add(k)); s.add('seal'); }
  return cfg.stamps.filter(x => s.has(x.key));
}
const needed = () => used().filter(x => !x.version && !off.has(x.key));

function refresh() {
  const rows = numbering(), has = rows.length > 0;
  $('#empty').hidden = has; $('#list').hidden = !has; $('#bar').hidden = !has;
  for (const k of ['akt', 'hesab']) {
    const n = rows.filter(x => x.r[k]).length;
    $(`.paper[data-kind=${k}] [data-count]`).textContent = n ? `${n} fayl əlavə olunub` : 'Hələ fayl yoxdur';
  }
  $('#leafTop').textContent = `${cfg.months[month() - 1]} ${$('#year').value}`;
  if (int($('#day').value) > daysIn()) $('#day').value = daysIn();

  const start = int($('#start').value), autos = rows.filter(x => !x.manual && x.auto);
  $('#startNote').replaceChildren(...(start === null ? [el('small', {textContent: 'Nömrəni yazın'})]
    : [el('small', {textContent: autos.length > 1 ? 'Yeni nömrələr' : 'İlk yeni nömrə'}),
       autos.length > 1 ? `${autos[0].auto}–${autos.at(-1).auto}` : String(autos[0]?.auto ?? start + 1)]));
  for (const x of rows) {
    const {input, back, pen, note, when, reset} = inputs.get(keyOf(x.r));
    if (document.activeElement !== input || !x.manual) input.value = x.manual ? manual[keyOf(x.r)] : (x.auto ?? '');
    input.className = 'new' + (x.dup ? ' dup' : x.manual ? ' manual' : '');
    input.disabled = busy; back.hidden = !x.manual || busy; note.hidden = !x.dup;
    pen.toggleAttribute('hidden', x.manual);
    const own = keyOf(x.r) in periods;
    when.textContent = sayPeriod(periodOf(x.r), !!x.r.hesab);
    when.parentElement.classList.toggle('own', own); reset.hidden = !own;
  }
  const count = f => rows.filter(x => f(x.r)).length;
  $('#summary').textContent = [[count(r => r.akt && r.hesab), 'cüt'], [count(r => !r.hesab), 'tək akt'], [count(r => !r.akt), 'tək hesab']]
    .filter(([n]) => n).map(([n, t]) => `${n} ${t}`).join(', ');
  $('#rematch').hidden = !count(r => r.manual);
  $('.tools').inert = $('#list').inert = busy;
  drawSeals();
  for (const id of ['#press', '#prog']) $(id).toggleAttribute('hidden', !busy);
  if (busy || !has) return;
  const dup = rows.some(x => x.dup), blank = rows.some(x => !x.number), miss = needed();
  const skip = used().filter(x => off.has(x.key)), names = list => list.map(s => s.label).join(', ');
  $('#go').disabled = dup || blank;
  $('#status').textContent = dup ? 'Təkrarlanan nömrələri düzəldin.'
    : blank ? 'Son istifadə olunan nömrəni yazın və ya hər sətrə nömrə verin.'
    : miss.length || skip.length ? [miss.length && `İmza və ya möhür şəkli yüklənməyib: ${names(miss)}. Sənədlərə vurulmayacaq.`, skip.length && `İmza və ya möhür söndürülüb: ${names(skip)}. Sənədlərə vurulmayacaq.`].filter(Boolean).join(' ')
    : `${rows.length} PDF hazırlanacaq` + (rows.some(x => keyOf(x.r) in periods) ? ', bəzilərinin öz tarixi var.' : `: ${sayPeriod(periodOf(rows[0].r), false)}.`);
}

// ---------- imza və möhür ----------
// Söndürülən imzalar brauzerdə yadda qalır
let off = new Set();
try { off = new Set(JSON.parse(localStorage.getItem('off') || '[]')); } catch {}
function toggle(key, on) {
  on ? off.delete(key) : off.add(key);
  try { localStorage.setItem('off', JSON.stringify([...off])); } catch {}
  refresh();
}
function drawSeals() {
  const need = new Set(needed().map(s => s.key));
  const sig = JSON.stringify([cfg.stamps, [...need], [...off], busy]);
  if (drawSeals.sig === sig) return;
  drawSeals.sig = sig;
  $('#seals').replaceChildren(...cfg.stamps.map(s => {
    const file = el('input', {type: 'file', accept: 'image/png,image/jpeg,image/webp'});
    file.onchange = guard(async () => {
      if (!file.files[0]) return;
      const body = new FormData(); body.append('file', file.files[0]);
      const r = await api(`/api/stamps/${s.key}`, {method: 'POST', body});
      cfg.stamps = r.stamps; say(r.warning && `${s.label}: ${r.warning}`); refresh();
    });
    const pic = el('span', {className: 'pic'}, !s.version && icon(s.key === 'seal' ? 'stamp' : 'sign'));
    if (s.version) pic.style.backgroundImage = `url(/api/stamps/${s.key}?v=${s.version})`;
    const on = !off.has(s.key);
    const box = el('input', {type: 'checkbox', checked: on, disabled: busy, onchange: () => toggle(s.key, box.checked)});
    box.setAttribute('role', 'switch'); box.setAttribute('aria-label', `${s.label}: sənədlərə vurulsun`);
    return el('li', {className: on ? '' : 'off'}, el('label', {className: 'seal' + (s.version ? '' : ' none') + (need.has(s.key) ? ' need' : '')}, file, pic, s.label,
      el('small', {textContent: s.version ? 'Dəyiş' : need.has(s.key) ? 'Lazımdır, yükləyin' : 'Şəkil yüklə'}),
      s.version && on && el('span', {className: 'ok'}, icon('check'))),
      el('label', {className: 'switch'}, box, el('i'), el('span', {textContent: on ? 'Vurulur' : 'Vurulmur'})));
  }));
}

// ---------- fayllar ----------
async function upload(kind, files) {
  files = [...files];
  if (!files.length || busy) return;
  say('');
  if (!job) job = await api('/api/jobs', {method: 'POST'});
  const errors = [];
  for (let i = 0; i < files.length; i += 20) {
    const body = new FormData(); body.append('kind', kind);
    files.slice(i, i + 20).forEach(f => body.append('files', f));
    const r = await api(`/api/jobs/${job.id}/files`, {method: 'POST', body});
    errors.push(...r.errors); job = r;
  }
  if (!periodTouched) suggestPeriod();
  drawRows();
  if (errors.length) say(errors.join('\n'));
}
// Sənədlərdə ən çox rast gələn aydan sonrakı ay
function suggestPeriod() {
  const n = {};
  for (const r of job.rows) for (const d of [r.akt, r.hesab]) if (d?.month) { const k = d.year * 12 + d.month; n[k] = (n[k] || 0) + 1; }
  const top = Object.entries(n).sort((a, b) => b[1] - a[1])[0];
  if (top) { setMonth(top[0] % 12 + 1); $('#year').value = Math.floor(top[0] / 12); }
}

document.querySelectorAll('.paper input').forEach(input => {
  input.onchange = guard(async () => { const f = [...input.files]; input.value = ''; await upload(input.parentElement.dataset.kind, f); });
});
// Fayl hara düşsə qəbul olunur; akt və ya hesab olduğunu server sənədin içindən tanıyır
const over = t => document.querySelectorAll('.paper').forEach(p => p.classList.toggle('over', p === t));
addEventListener('dragover', e => { e.preventDefault(); over(e.target.closest?.('.paper')); });
addEventListener('dragleave', e => { if (!e.relatedTarget) over(null); });
addEventListener('drop', guard(async e => {
  e.preventDefault(); over(null);
  await upload(e.target.closest?.('.paper')?.dataset.kind || 'akt', e.dataTransfer.files);
}));

$('#start').oninput = () => { $('#start').value = $('#start').value.replace(/\D/g, ''); refresh(); };
$('#day').onchange = () => { if (!int($('#day').value)) $('#day').value = 1; refresh(); };
$('#year').oninput = () => { periodTouched = true; refresh(); };
$('#months').onchange = () => { periodTouched = true; refresh(); };
$('#rematch').onclick = guard(async () => {
  job = await api(`/api/jobs/${job.id}/match`, {method: 'POST', json: {reset: true}}); drawRows();
});
$('#clear').onclick = guard(async () => {
  if (busy) return;
  job = await api(`/api/jobs/${job.id}/remove`, {method: 'POST', json: {ids: job.rows.flatMap(ids)}});
  manual = {}; periods = {}; opened.clear(); periodTouched = false; $('#results').hidden = true; drawRows();
});

// ---------- hazırlama ----------
$('#go').onclick = guard(async () => {
  say('');
  const rows = numbering().map(x => ({ids: ids(x.r), number: x.number, ...periodOf(x.r)}));
  job = await api(`/api/jobs/${job.id}/run`, {method: 'POST', json: {rows, stamps: cfg.stamps.map(s => s.key).filter(k => !off.has(k)), year: int($('#year').value), month: month(), day: int($('#day').value)}});
  busy = true; $('#go').disabled = true; $('#results').hidden = true;
  try {
    refresh();
    while (job.run.state === 'running') {
      $('#prog').max = job.run.total; $('#prog').value = job.run.done;
      $('#status').textContent = job.run.done ? `${job.run.done} / ${job.run.total} hazırdır. İndi: ${job.run.current}`
        : 'Sənədlər hazırlanır…';
      await new Promise(r => setTimeout(r, 600));
      job = await api(`/api/jobs/${job.id}`);
    }
  } finally { busy = false; drawRows(); }
  if (job.run.error) say(job.run.error);
  drawResults();
});

// Hər sənəd üçün nə dəyişib, neçə imza vurulub
const WHAT = {number: 'Nömrə', date: 'Sənədin tarixi', period: 'Xidmət ayı'};
function drawLog(r) {
  const docs = r.logs.map(d => {
    const name = d.kind === 'akt' ? 'Akt' : 'Hesab';
    if (d.error) return el('div', {className: 'logdoc'}, el('h3', {}, icon(d.kind), `${name}: hazırlanmadı`), el('p', {textContent: d.error}));
    const rows = d.changes.map(c => el('tr', {}, el('th', {scope: 'row', textContent: WHAT[c.what]}),
      el('td', {}, ...(c.old === c.new ? [`${c.old} (eyni qalıb)`] : [el('s', {textContent: c.old}), ' ', icon('arrow'), ' ', el('b', {textContent: c.new})]))));
    d.kept.forEach(k => rows.push(el('tr', {}, el('th', {scope: 'row', textContent: 'Müqavilə tarixi'}), el('td', {textContent: `${k} (toxunulmayıb)`}))));
    const stamps = d.stamps.map(s => s.count > 1 ? `${s.label} (${s.count} dəfə)` : s.label).join(', ') || 'yoxdur';
    rows.push(el('tr', {}, el('th', {scope: 'row', textContent: 'Vurulub'}), el('td', {textContent: stamps})));
    if (d.skipped.length) rows.push(el('tr', {}, el('th', {scope: 'row', textContent: 'Vurulmayıb'}), el('td', {textContent: d.skipped.map(s => `${s.label} (${s.why})`).join(', ')})));
    return el('div', {className: 'logdoc'},
      el('h3', {}, icon(d.kind), `${name}: ${d.counts.dates} tarix dəyişib, ${d.counts.signs} imza, ${d.counts.seals} möhür vurulub`),
      el('table', {}, el('tbody', {}, ...rows)));
  });
  return el('details', {className: 'log'}, el('summary', {}, icon('log'), 'Nə dəyişib?'), el('div', {className: 'logs'}, ...docs));
}

function drawResults() {
  const run = job.run, ok = run.results.filter(r => r.file);
  if (!run.results.length) return;
  const bad = run.results.length - ok.length;
  $('#results').replaceChildren(
    el('div', {className: 'head'},
      el('h2', {textContent: `${ok.length} PDF hazırdır` + (bad ? `, ${bad} sənəd alınmadı` : '')}),
      el('div', {className: 'acts'},
        ok.length > 0 && el('a', {className: 'btn', href: `/api/jobs/${job.id}/download/pdf`}, icon('down'), ok.length > 1 ? 'Bütün PDF-lər' : 'PDF'),
        ok.some(r => r.word) && el('a', {className: 'btn', href: `/api/jobs/${job.id}/download/docx`}, icon('word'), ok.length > 1 ? 'Bütün Word-lər' : 'Word'),
        el('a', {className: 'btn plain', href: `/api/jobs/${job.id}/log`}, icon('log'), 'Jurnal (Excel)'))),
    el('ul', {className: 'rows'}, ...run.results.map(r => {
      const url = r.file && `/api/jobs/${job.id}/pdf/${encodeURIComponent(r.file)}`;
      const link = (name, text, href, target) => {
        const a = el('a', {className: 'open', href, target}, icon(name), text);
        a.setAttribute('aria-label', `${r.number}: ${text}${name === 'down' || name === 'word' ? ' endir' : ''}`);
        return a;
      };
      const see = r.file && el('div', {className: 'acts'}, link('eye', 'Bax', url, '_blank'), link('down', 'PDF', `${url}?download`, ''),
        r.word && link('word', 'Word', `/api/jobs/${job.id}/docx/${encodeURIComponent(r.word)}`, ''));
      return el('li', {className: 'done'}, r.file ? icon('pdf', 'pdf') : icon('alert'),
        el('span', {className: 'no', textContent: r.number}),
        el('div', {className: 'info'}, el('div', {className: 'co', textContent: r.company || 'Adsız'}),
          ...(r.warnings.length ? r.warnings.map(w => tag(w, r.failed ? 'bad' : '')) : [tag('İmzalanıb və birləşdirilib', 'good')])),
        see, drawLog(r));
    })));
  $('#results').hidden = false;
  $('#results').scrollIntoView({block: 'center'});
}

guard(async () => {
  cfg = await api('/api/config');
  $('#months').append(...cfg.months.map((m, i) => el('label', {}, el('input', {type: 'radio', name: 'month', value: i + 1}), el('span', {textContent: m}))));
  const now = new Date(); setMonth(now.getMonth() + 1); $('#year').value = now.getFullYear();
  if (cfg.last_number) $('#start').value = cfg.last_number;
  refresh();
})();
