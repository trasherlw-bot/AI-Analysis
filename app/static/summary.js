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

$('#go').addEventListener('click', async () => {
  const f = $('#file').files[0];
  if (!f) { toast('Сначала выберите .xlsx файл'); return; }
  $('#go').disabled = true; $('#msg').textContent = 'Считаю…';
  try {
    const d = await api('PUT', 'summary/' + encodeURIComponent(f.name), f, true);
    render(d);
    $('#msg').textContent = 'Готово: ' + f.name;
  } catch (e) {
    $('#msg').textContent = '';
    if (e.message !== 'auth') toast(e.message === 'Failed to fetch' ? 'Нет связи с сервером' : e.message);
  } finally { $('#go').disabled = false; }
});

let lastValues = [];

// Правый столбец одной колонкой: вставляется в Excel сверху вниз.
// Сайт открыт по http, где navigator.clipboard недоступен, поэтому есть запасной способ.
$('#copy').addEventListener('click', async () => {
  const text = lastValues.join('\n');
  try {
    if (navigator.clipboard && window.isSecureContext) await navigator.clipboard.writeText(text);
    else {
      const ta = document.createElement('textarea');
      ta.value = text; ta.style.position = 'fixed'; ta.style.opacity = '0';
      document.body.appendChild(ta); ta.select();
      const ok = document.execCommand('copy'); ta.remove();
      if (!ok) throw new Error();
    }
    toast('Скопировано: ' + lastValues.length + ' строк');
  } catch { toast('Не получилось скопировать — скачайте .xlsx'); }
});

function render(d) {
  $('#rows').innerHTML = d.rows.map(([label, value, kind]) => kind === 'head'
    ? `<tr class="head"><td>${esc(label)}</td><td>${esc(value ?? '')}</td></tr>`
    : `<tr class="${kind}"><td>${esc(label)}</td><td>${value ?? ''}</td></tr>`).join('');
  const w = [];
  if (d.no_comment_count) w.push(`Без комментария строк: ${d.no_comment_count} (например: ${d.no_comment.slice(0, 10).join(', ')}). Они вошли в «Итого», но не в Корректно / Ошибка / Убрал.`);
  (d.notes || []).forEach(n => w.push(n));
  if (d.unknown.length) w.push(`Непонятный комментарий в строках: ${d.unknown.slice(0, 10).join(', ')}. Проверьте написание.`);
  $('#warns').innerHTML = w.map(t => `<div class="warn">${esc(t)}</div>`).join('');
  $('#dl').href = 'api/summary/' + d.id;
  lastValues = d.rows.map(([, value]) => value ?? '');
  $('#result').hidden = false;
}

boot();
