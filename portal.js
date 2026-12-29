// Shared helpers for admin.html and student.html
const $ = s => document.querySelector(s);
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const when = iso => new Date(iso).toLocaleString('en-IN', {dateStyle:'medium', timeStyle:'short'});
const KEY = 'maa_' + ROLE;
let token = sessionStorage.getItem(KEY) || '';

function toast(text){
  const m = $('#msg'); m.textContent = text; m.style.display = 'block';
  clearTimeout(toast.t); toast.t = setTimeout(() => m.style.display = 'none', 4000);
}
async function api(action, data = {}){
  if(!API_URL) throw new Error('Portal is not connected yet (config.js is empty).');
  // text/plain avoids a CORS preflight, which Apps Script cannot answer
  const res = await fetch(API_URL, {method:'POST', headers:{'Content-Type':'text/plain;charset=utf-8'},
    body: JSON.stringify({...data, action, token})});
  const out = await res.json();
  if(!out.ok){
    if(out.error === 'SESSION_EXPIRED'){ logout(); throw new Error('Please login again'); }
    throw new Error(out.error);
  }
  return out.data;
}
// Runs a task, shows errors, and blocks double clicks
async function run(fn, button){
  if(button) button.disabled = true;
  try { await fn(); } catch(e){ toast(e.message); }
  finally { if(button) button.disabled = false; }
}
function logout(){ sessionStorage.removeItem(KEY); sessionStorage.removeItem('maa_must'); token = ''; location.reload(); }
async function doLogin(e){
  e.preventDefault();
  await run(async () => {
    const out = await api('login', {role: ROLE, user: $('#user').value, password: $('#pass').value});
    token = out.token; sessionStorage.setItem(KEY, token); sessionStorage.setItem('maa_name', out.name);
    if(out.mustChange) sessionStorage.setItem('maa_must', '1'); else sessionStorage.removeItem('maa_must');
    $('#pass').value = ''; start();
  }, e.submitter);
}
function start(){
  $('#login').hidden = !!token; $('#app').hidden = !token;
  if(token) show(document.querySelector('nav.tabs button'));
  menuState(!!token);
}
// ☰ slide-in menu, shown only after login
function menuState(inside){
  if(!$('#burger')){
    document.querySelector('header').insertAdjacentHTML('afterbegin', '<button id="burger" aria-label="Menu">☰</button>');
    document.body.insertAdjacentHTML('beforeend', '<div id="shade"></div>');
    $('#burger').onclick = () => { if(!$('nav.tabs').hidden) document.body.classList.add('menu'); };
    $('#shade').onclick = () => document.body.classList.remove('menu');
  }
  $('#burger').hidden = !inside;
  document.body.classList.toggle('in', inside);
}
const openTab = tab => show(document.querySelector(`[data-tab=${tab}]`));
const tiles = list => `<div class="tiles">${list.map(([tab, icon, title, sub]) =>
  `<button onclick="openTab('${tab}')"><span>${icon}</span>${title}<small>${sub}</small></button>`).join('')}</div>`;
function show(btn){
  document.body.classList.remove('menu');
  document.querySelectorAll('nav.tabs button').forEach(b => b.classList.toggle('on', b === btn));
  $('#view').innerHTML = '<p class="muted">Loading...</p>';
  run(() => VIEWS[btn.dataset.tab]());
}
const reload = () => show(document.querySelector('nav.tabs button.on'));

async function download(id, button){
  await run(async () => {
    const f = await api('download', {id});
    const bytes = Uint8Array.from(atob(f.data), c => c.charCodeAt(0));
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([bytes], {type: f.mime})); a.download = f.fileName;
    a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 5000);
  }, button);
}

// Month calendar + list of events
let calMonth = new Date(); calMonth.setDate(1);
function calendarHTML(events){
  const y = calMonth.getFullYear(), m = calMonth.getMonth();
  const onDay = d => events.filter(e => new Date(e.start).toDateString() === new Date(y, m, d).toDateString());
  let cells = ['Su','Mo','Tu','We','Th','Fr','Sa'].map(d => `<div class="h">${d}</div>`).join('');
  cells += '<div class="off"></div>'.repeat(new Date(y, m, 1).getDay());
  for(let d = 1; d <= new Date(y, m + 1, 0).getDate(); d++){
    const list = onDay(d);
    cells += list.length
      ? `<div class="ev" title="${esc(list.map(e => e.title).join(', '))}" onclick="toast(this.title)">${d}</div>`
      : `<div>${d}</div>`;
  }
  return `<div class="card"><div class="row"><button class="sec" onclick="moveMonth(-1)">‹</button>
    <h3>${calMonth.toLocaleString('en-IN', {month:'long', year:'numeric'})}</h3>
    <button class="sec" onclick="moveMonth(1)">›</button></div><div class="cal">${cells}</div></div>`;
}
function moveMonth(n){ calMonth.setMonth(calMonth.getMonth() + n); reload(); }
// The class link travels inside the notes, so the backend needs no change
const linkIn = text => (String(text || '').match(/https:\/\/\S+/) || [''])[0];
function joinButton(e){
  const url = linkIn(e.notes);
  if(Date.now() > new Date(e.start).getTime() + e.duration * 60000) return '<span class="muted">Class over</span>';
  return url ? `<button data-url="${esc(url)}" onclick="window.open(this.dataset.url, '_blank', 'noopener')">Join</button>`
    : '<span class="muted">Join link not added</span>';
}
function eventRows(events, canDelete, action){
  const sorted = [...events].sort((a, b) => new Date(b.start) - new Date(a.start));
  return sorted.map(e => {
    const notes = String(e.notes || '').replace(linkIn(e.notes), '').trim();
    const main = action ? action(e) : e.type === 'class' ? joinButton(e) : '';
    const cancel = canDelete && !e.examId ? `<button class="del" onclick="delEvent('${esc(e.id)}',this)">Cancel</button>` : '';
    return `<div class="row"><div><b>${e.type === 'exam' ? '📝' : '📘'} ${esc(e.title)}</b>
      <div class="muted">${when(e.start)} · ${e.duration} min${e.count ? ' · ' + e.count + ' students' : ''}</div>
      ${notes ? `<div class="muted">${esc(notes)}</div>` : ''}</div><div>${main}${cancel}</div></div>`;
  }).join('') || '<p class="muted">Nothing scheduled yet.</p>';
}
function paperHTML(p){
  return `<div class="card"><h2>${esc(p.title)}</h2><h3>Score: ${p.score} / ${p.total}</h3>` +
    p.questions.map((q, i) => `<div class="row" style="display:block"><b>${i+1}. ${esc(q.q)}</b>` +
      q.options.map((o, j) => `<div class="${j === q.answer ? 'right' : j === q.yours ? 'wrong' : ''}">${esc(o)}
        ${j === q.answer ? ' ✅ Correct answer' : ''}${j === q.yours ? ' (your answer)' : ''}</div>`).join('') +
      (q.yours === -1 ? '<div class="muted">Not answered</div>' : '') + '</div>').join('') +
    '<button onclick="reload()">Back</button></div>';
}
