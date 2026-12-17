'use strict';
const $ = s => document.querySelector(s);
const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
let toastTimer;

function toast(msg) {
  const t = $('#toast'); t.textContent = msg; t.classList.add('show');
  clearTimeout(toastTimer); toastTimer = setTimeout(() => t.classList.remove('show'), 3500);
}

async function api(method, path, body, raw) {
  const r = await fetch('api/' + path, {
    method, credentials: 'same-origin',
    headers: body && !raw ? { 'Content-Type': 'application/json' } : {},
    body: raw ? body : body ? JSON.stringify(body) : undefined,
  });
  if (r.status === 401) { showLogin(); throw new Error('auth'); }
  const j = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(typeof j.detail === 'string' ? j.detail : 'Что-то пошло не так');
  return j;
}

function showLogin() { $('#app').hidden = true; $('#login').hidden = false; }
function showApp() { $('#login').hidden = true; $('#app').hidden = false; }

async function boot() {
  try {
    const r = await fetch('api/me', { credentials: 'same-origin' });
    r.ok ? showApp() : showLogin();
  } catch { showLogin(); $('#login-err').textContent = 'Сервер недоступен.'; }
}

$('#login-form').addEventListener('submit', async e => {
  e.preventDefault(); $('#login-err').textContent = '';
  try { await api('POST', 'login', { password: $('#pw').value }); $('#pw').value = ''; showApp(); }
  catch (err) { if (err.message !== 'auth') $('#login-err').textContent = err.message === 'Wrong password' ? 'Неверный пароль' : err.message; }
});
$('#logout').addEventListener('click', async () => { try { await api('POST', 'logout'); } catch {} showLogin(); });

const dateOf = name => {
  const m = /(?<!\d)(20\d{2})(\d{2})(\d{2})(?!\d)/.exec(name);
  return m ? `${m[3]}.${m[2]}.${m[1]}` : null;
};

async function putFile(f, sid) {
  const q = sid ? '?sid=' + sid : '';
  return api('PUT', 'summary/' + encodeURIComponent(f.name) + q, f, true);
}

$('#go').addEventListener('click', async () => {
  const files = [...$('#file').files];
  if (!files.length) { toast('Сначала выберите .xlsx файл(ы)'); return; }
  // файлы с одной датой в имени — одна таблица
  const groups = new Map();
  files.forEach(f => { const k = dateOf(f.name) || 'без даты: ' + f.name; (groups.get(k) || groups.set(k, []).get(k)).push(f); });
  $('#go').disabled = true; $('#groups').innerHTML = '';
  try {
    let n = 0;
    for (const [key, fs] of groups) {
      $('#msg').textContent = `Считаю ${++n} из ${groups.size}: ${key}…`;
      let sid = '';
      for (const f of fs) sid = (await putFile(f, sid)).sid;
      const d = await api('POST', `summary/${sid}/build`, { marks: [] });
      const el = document.createElement('div');
      $('#groups').appendChild(el);
      render(el, d);
    }
    $('#msg').textContent = groups.size > 1 ? `Готово: таблиц ${groups.size} (по датам)` : 'Готово';
  } catch (e) {
    $('#msg').textContent = '';
    if (e.message !== 'auth') toast(e.message === 'Failed to fetch' ? 'Нет связи с сервером' : e.message);
  } finally { $('#go').disabled = false; }
});

// Правый столбец одной колонкой: вставляется в Excel сверху вниз.
// Сайт открыт по http, где navigator.clipboard недоступен, поэтому есть запасной способ.
async function copyValues(values) {
  const text = values.join('\n');
  try {
    if (navigator.clipboard && window.isSecureContext) await navigator.clipboard.writeText(text);
    else {
      const ta = document.createElement('textarea');
      ta.value = text; ta.style.position = 'fixed'; ta.style.opacity = '0';
      document.body.appendChild(ta); ta.select();
      const ok = document.execCommand('copy'); ta.remove();
      if (!ok) throw new Error();
    }
    toast('Скопировано: ' + values.length + ' строк');
  } catch { toast('Не получилось скопировать — скачайте .xlsx'); }
}

const KIND_LABEL = { main: 'Обращения', eta: 'Дата доставки', esc: 'Эскалации' };

function render(el, d) {
  const marks = new Map();   // ключ строки -> значение
  const key = p => `${p.f}|${p.sheet}|${p.row}`;
  const title = d.date ? `Итог за ${d.date}` : 'Итог';
  const rowsHtml = d.rows.map(([label, value, kind]) => kind === 'head'
    ? `<tr class="head"><td>${esc(label)}</td><td>${esc(value ?? '')}</td></tr>`
    : `<tr class="${kind}"><td>${esc(label)}</td><td>${value ?? ''}</td></tr>`).join('');
  const w = [];
  (d.notes || []).forEach(n => w.push(n));
  if (d.unknown.length) w.push(`Непонятный комментарий: ${d.unknown.slice(0, 10).join('; ')}. Проверьте написание.`);
  if (d.pending_count) w.push(`Без комментария: ${d.pending_count}. Они вошли в «Итого», но не в Корректно / Ошибка. Проставьте ниже.`);
  const pend = d.pending.map(p => `<tr data-k="${esc(key(p))}">
      <td>${esc(p.ticket)}</td><td class="small">${esc(KIND_LABEL[p.kind] || '')}<br>${esc(p.type)}</td>
      <td class="small">${esc(p.result)}</td><td class="small txt">${esc(p.text)}</td>
      <td class="choices">${d.choices[p.kind].map(c => `<button type="button" class="chip" data-v="${esc(c)}">${esc(c)}</button>`).join('')}</td></tr>`).join('');
  const files = d.files.map((n, i) => `<a class="btn small" href="api/summary/${d.id}/file/${i}">${esc(n)} с отметками</a>`).join(' ');
  el.className = 'card';
  el.innerHTML = `
    <div class="row between"><h2>${esc(title)}</h2><span><button class="btn js-copy">Скопировать цифры</button> <a class="btn" href="api/summary/${d.id}">Скачать итог .xlsx</a></span></div>
    <p class="muted small">Файлы: ${d.files.map(esc).join(', ')}</p>
    ${w.map(t => `<div class="warn">${esc(t)}</div>`).join('')}
    <table class="sum"><tbody>${rowsHtml}</tbody></table>
    ${d.pending_count ? `<h3>Проставить вручную (${d.pending_count}${d.pending_count > d.pending.length ? `, показано ${d.pending.length}` : ''})</h3>
      <div class="table-wrap"><table class="pend"><thead><tr><th>Заявка</th><th>Тип</th><th>Итог ИИ</th><th>Запрос</th><th>Оценка</th></tr></thead><tbody>${pend}</tbody></table></div>
      <div class="row"><button class="btn primary js-apply" disabled>Применить отметки и пересчитать</button><span class="muted small js-count"></span></div>` : ''}
    <div class="row">${files}</div>`;
  const values = d.rows.map(([, value]) => value ?? '');
  el.querySelector('.js-copy').addEventListener('click', () => copyValues(values));
  const apply = el.querySelector('.js-apply');
  if (!apply) return;
  const byKey = new Map(d.pending.map(p => [key(p), p]));
  el.querySelectorAll('tr[data-k]').forEach(tr => tr.addEventListener('click', e => {
    const b = e.target.closest('.chip'); if (!b) return;
    const k = tr.dataset.k, v = b.dataset.v;
    if (marks.get(k) === v) marks.delete(k); else marks.set(k, v);
    tr.querySelectorAll('.chip').forEach(c => c.classList.toggle('on', marks.get(k) === c.dataset.v));
    apply.disabled = !marks.size;
    el.querySelector('.js-count').textContent = marks.size ? `Выбрано: ${marks.size}` : '';
  }));
  apply.addEventListener('click', async () => {
    apply.disabled = true;
    try {
      const body = [...marks].map(([k, value]) => { const p = byKey.get(k); return { f: p.f, sheet: p.sheet, row: p.row, kind: p.kind, value }; });
      const nd = await api('POST', `summary/${d.id}/build`, { marks: body });
      render(el, nd);
      toast('Отметки сохранены, таблица пересчитана');
    } catch (e) { apply.disabled = false; if (e.message !== 'auth') toast(e.message); }
  });
}

boot();
