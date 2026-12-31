import { rpc, signIn, signOut, signedIn, configured, url, key } from './api.js';
import { readBook, writeBook, book, periodOf } from './xlsx.js';
const $ = q => document.querySelector(q), app = $('#app'), dlg = $('#dlg');
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
const won = n => n == null ? '금액 미입력' : Number(n).toLocaleString('ko-KR') + '원';
const today = () => new Date().toLocaleDateString('sv-SE', { timeZone: 'Asia/Seoul' });
const dayName = d => `${+d.slice(5, 7)}월 ${+d.slice(8)}일 ${'일월화수목금토'[new Date(d + 'T00:00:00Z').getUTCDay()]}요일`;
const short = d => `${+d.slice(0, 4)}.${+d.slice(5, 7)}.${+d.slice(8)}`;
let st, tab = 'home', cur, tx = [], daily = [], hints = [], found = null, q = '', cat = '', cal = false, day = '';
let tt; const toast = m => { $('#toast').textContent = m; clearTimeout(tt); tt = setTimeout(() => $('#toast').textContent = '', 3500); };
// 버튼 동작: 처리 중 중복 클릭 방지 + 오류 표시
const run = async (fn, btn) => { if (btn) btn.disabled = true; try { await fn(); } catch (e) { if (e.auth && !signedIn()) { dlg.open && dlg.close(); login(); } toast(e instanceof TypeError && /fetch/i.test(e.message) ? '인터넷 연결을 확인해 주세요.' : e.message); } finally { if (btn) btn.disabled = false; } };
const on = (root, map) => root.querySelectorAll('[data-a]').forEach(b => b.onclick = e => { e.preventDefault(); run(() => map[b.dataset.a](b), b); });
const majors = () => st.settings.categories.map(c => c[0]), minorsOf = m => st.settings.categories.find(c => c[0] === m)?.[1] || [];
const opts = (a, v, none) => (none != null ? [['', none]] : []).concat([...new Set([...a, ...(v ? [v] : [])])].map(x => [x, x])).map(([k, t]) => `<option value="${esc(k)}"${k === (v || '') ? ' selected' : ''}>${esc(t)}</option>`).join('');

function login() {
  app.innerHTML = `<form class="login"><h1>우리집 가계부</h1><p class="sub">${configured ? '등록된 두 사람만 볼 수 있습니다.' : 'config.js에 Supabase 주소와 키를 먼저 넣어 주세요.'}</p>
  <label>이메일<input name="email" type="email" autocomplete="username" required></label><label>비밀번호<input name="pw" type="password" autocomplete="current-password" required></label>
  <button class="btn pri" ${configured ? '' : 'disabled'}>로그인</button></form>`;
  $('form').onsubmit = e => { e.preventDefault(); const f = e.target; run(async () => { await signIn(f.email.value.trim(), f.pw.value); await start(); }, f.querySelector('button')); };
}
async function start() { st = await rpc('app_state'); const p = periodOf(st.settings.start, today()); cur = { o: p.book.offset, m: p.month.sheet }; await load(); getHints(); await takeShared(); }
const getHints = () => rpc('app_hints').then(h => hints = h).catch(() => {});
const period = (c = cur) => { const b = book(st.settings.start, c.o); return { ...b.months[c.m - 1], label: b.label }; };
const shift = n => { const k = cur.o * 12 + cur.m - 1 + n; return { o: Math.floor(k / 12), m: ((k % 12) + 12) % 12 + 1 }; };
async function load() { const p = period();[st, tx, daily] = await Promise.all([rpc('app_state'), rpc('app_list', { p_from: p.from, p_to: p.to }), rpc('app_daily', { p_from: period(shift(-12)).from, p_to: p.to })]); draw(); }
// 휴대폰의 공유 메뉴로 받은 카드 알림 넣기
async function takeShared() { if (!/[?&]share/.test(location.search)) return; history.replaceState(null, '', location.pathname); const c = await caches.open('share'), r = await c.match('text'); if (r) { const v = await r.text(); await c.delete('text'); await paste(v); } }
async function paste(v) { const r = await rpc('app_paste', { p_text: v }); await load(); toast({ saved: `${r.content || '가맹점 미확인'} ${won(r.amount)} 저장${r.review ? ' (확인 필요)' : ''}`, duplicate: '이미 저장된 내역입니다.', canceled: '취소된 결제를 삭제했습니다.', failed: '읽지 못한 알림으로 보관했습니다.', ignored: '카드 사용 내역으로 보이지 않습니다.' }[r.status]); }
const total = f => tx.filter(f).reduce((a, t) => a + (t.amount || 0), 0), counted = t => !!(t.major && t.minor), // 엑셀과 같은 규칙: 대분류/소분류가 비면 합계에서 제외
  spend = t => counted(t) && t.major !== '수입' && t.major !== '저축', income = t => counted(t) && t.major === '수입', saving = t => counted(t) && t.major === '저축';

const LOCAL = () => { const d = today(), p = period(); return d >= p.from && d <= p.to; };
const daysBetween = (a, b) => Math.round((Date.parse(b) - Date.parse(a)) / 864e5);
const plus = (d, n) => new Date(Date.parse(d) + n * 864e5).toISOString().slice(0, 10);
const budgets = () => st.settings.budgets || {};
const budgetTotal = () => Object.entries(budgets()).filter(([k]) => k !== '수입' && k !== '저축').reduce((a, [, v]) => a + v, 0);
const isSpend = m => m !== '수입' && m !== '저축';
const daySum = (from, to, f = isSpend) => daily.reduce((a, [d, m, v]) => a + (d >= from && d <= to && f(m) ? v : 0), 0);

function draw() {
  const p = period(), head = `<div class="top"><button class="icon" data-a="prev" aria-label="이전 달">‹</button><button class="period" data-a="now" title="이번 달로"><h1>${p.label}년 ${p.sheet}월</h1><span class="sub">${short(p.from)} ~ ${short(p.to)}</span></button><button class="icon" data-a="next" aria-label="다음 달">›</button></div>`;
  const body = { home, list, stat: stats, set: settings }[tab]();
  app.innerHTML = `<main>${tab === 'set' ? '' : head}${body}</main><nav>${[['home', '홈'], ['list', '내역'], ['add', '입력'], ['stat', '통계'], ['set', '설정']].map(([k, n]) => k === 'add' ? '<button class="plus" data-a="add" aria-label="내역 입력">+</button>' : `<button data-a="tab" data-k="${k}"${tab === k ? ' aria-current="page"' : ''}>${n}</button>`).join('')}</nav>`;
  on(app, acts); if (tab === 'home') wireRows(app, tx); if (tab === 'list') wireList();
}
const row = t => `<button class="tx" data-id="${t.id}"><span>${esc(t.content || '내용 없음')}${t.status === 'review' ? '<span class="tag">확인 필요</span>' : ''}</span><span class="num ${t.major === '수입' ? 'in' : ''}">${t.major === '수입' && t.amount > 0 ? '+' : ''}${won(t.amount)}</span><span class="sub">${esc([t.major ? t.major + (t.minor ? ' > ' + t.minor : '') : '미분류', t.method, t.time, t.memo, t.source === 'auto' ? t.who + ' 자동' : ''].filter(Boolean).join(' · '))}</span></button>`;
const meter = (v, max) => { const o = v > max; return `<div class="meter${o ? ' over' : ''}" role="img" aria-label="예산의 ${Math.round(v / max * 100)}% 사용"><i style="width:${Math.min(100, Math.max(0, v / max * 100))}%"></i></div>`; };
const missing = () => { const m = tx.filter(t => t.amount && !counted(t)); return m.length ? `<button class="alert" data-a="uncat">분류가 비어 합계에서 빠진 내역 ${m.length}건, ${won(m.reduce((a, t) => a + t.amount, 0))} 보기</button>` : ''; };

function home() {
  const p = period(), pp = period(shift(-1)), sp = total(spend), inc = total(income), sav = total(saving), B = budgetTotal(), d = today(), live = LOCAL();
  const till = live ? daysBetween(p.from, d) : 99, before = daySum(pp.from, till >= daysBetween(pp.from, pp.to) ? pp.to : plus(pp.from, till)), diff = sp - before, left = live ? daysBetween(d, p.to) + 1 : 0;
  const rv = tx.filter(t => t.status === 'review').slice(-3).reverse(), rows = [...tx].reverse().slice(0, 6);
  const cats = Object.entries(budgets()).filter(([k, v]) => v && isSpend(k)).map(([k, v]) => [k, v, total(t => counted(t) && t.major === k)]).sort((a, b) => b[2] / b[1] - a[2] / a[1]);
  if (!st.max) return `<section style="margin-top:16px"><h2>기존 가계부부터 가져오세요</h2><p>엑셀 파일을 가져오면 분류와 결제 수단, 지난 내역이 함께 들어옵니다.</p><button class="btn pri" data-a="import">엑셀 파일 가져오기</button></section>`;
  return `<div class="hero"><span class="sub">${live ? '이번 달 지출' : '지출'}</span><b class="num">${won(sp)}</b>${before ? `<span class="sub">${live ? '지난달 이맘때' : '지난달'}보다 <strong class="${diff > 0 ? 'bad' : 'good'}">${won(Math.abs(diff))} ${diff > 0 ? '더' : '덜'}</strong> 썼어요</span>` : ''}
    ${B ? `${meter(sp, B)}<div class="split"><span>${sp > B ? `예산을 <strong class="bad">${won(sp - B)}</strong> 넘었어요` : `예산 ${won(B - sp)} 남음`}</span><span class="sub">${live && sp < B ? `남은 ${left}일, 하루 ${won(Math.floor((B - sp) / left))}` : `예산 ${won(B)}`}</span></div>` : '<button class="btn" data-a="budget">한 달 예산 정하기</button>'}</div>
  <div class="sum"><div><span class="sub">수입</span><b class="num in">${won(inc)}</b></div><div><span class="sub">저축</span><b class="num">${won(sav)}</b></div><div><span class="sub">저축률</span><b class="num">${inc > 0 ? Math.round(sav / inc * 100) + '%' : '-'}</b></div></div>
  ${st.failed ? `<button class="alert" data-a="inbox">자동으로 읽지 못한 알림 ${st.failed}건 보기</button>` : ''}${missing()}
  ${!tx.some(t => t.fixed) ? '<button class="alert calm" data-a="copyFixed">이번 달 고정비가 비어 있어요. 지난달 고정비 불러오기</button>' : ''}
  ${rv.length ? `<section><div class="split"><h2>맞게 들어왔나요?</h2>${st.review > rv.length ? `<button class="link" data-a="review">${st.review}건 모두 보기</button>` : ''}</div>${rv.map(approveRow).join('')}</section>` : st.review ? `<button class="alert" data-a="review">확인이 필요한 내역 ${st.review}건 보기</button>` : ''}
  <div class="cols">${cats.length ? `<section><div class="split"><h2>분류별 예산</h2><button class="link" data-a="budget">수정</button></div>${cats.map(([k, v, s]) => `<div class="cat"><div class="split"><span>${esc(k)}</span><span class="num">${won(s)} <span class="sub">/ ${won(v)}</span></span></div>${meter(s, v)}${s > v ? `<span class="sub bad">${won(s - v)} 초과</span>` : ''}</div>`).join('')}</section>` : ''}
  <section><div class="split"><h2>최근 내역</h2><button class="link" data-a="tab" data-k="list">전체 보기</button></div>${rows.map(t => `<div class="sub" style="padding-top:8px">${dayName(t.date)}</div>${row(t)}`).join('') || '<p class="empty">아직 이 달의 내역이 없습니다.</p>'}</section></div>`;
}
const approveRow = t => `<div class="ap">${row(t)}${counted(t) && t.method ? `<button class="btn pri" data-a="approve" data-id="${t.id}">맞아요</button>` : ''}</div>`;

function match() { return (found || tx).filter(t => (!cat || (cat === '-' ? !counted(t) : t.major === cat)) && (!q || (t.content + ' ' + t.memo + ' ' + t.minor + ' ' + t.method + ' ' + t.tag + ' ' + t.raw_merchant).toLowerCase().includes(q.toLowerCase()))); }
function rows() {
  const f = match(), more = q && !found ? '<p style="margin-top:14px"><button class="btn" id="all">모든 기간에서 찾기</button></p>' : '';
  if (!f.length) return `<p class="empty">${tx.length || q ? '조건에 맞는 내역이 없습니다.' : '아직 이 달의 내역이 없습니다.'}</p>${more}`;
  let h = q || cat ? `<p class="sub">${found ? '모든 기간 ' : ''}${f.length}건, 합계 ${won(f.reduce((a, t) => a + (t.amount || 0), 0))}</p>` : '', d = '';
  for (const t of [...f].reverse()) { if (t.date !== d) { d = t.date; h += `<div class="day"><span>${found ? short(d) : dayName(d)}</span><span class="num">지출 ${won(f.filter(x => x.date === d && spend(x)).reduce((a, x) => a + (x.amount || 0), 0))}</span></div>`; } h += row(t); }
  return h + more;
}
const list = () => `<div class="seg"><button data-a="view" data-k="0" aria-pressed="${!cal}">목록</button><button data-a="view" data-k="1" aria-pressed="${cal}">달력</button></div>` + (cal ? calendar() : `
  <div class="tools"><input type="search" placeholder="가게, 메모, 카드로 검색" aria-label="검색" value="${esc(q)}"><select aria-label="대분류">${opts(majors(), cat === '-' ? '' : cat, '전체 분류')}<option value="-"${cat === '-' ? ' selected' : ''}>미분류</option></select></div><div id="rows">${rows()}</div>`);
const wireRows = (root, src) => root.querySelectorAll('.tx').forEach(b => b.onclick = () => edit(src.find(t => t.id == b.dataset.id)));
function wireList() {
  if (cal) return wireRows(app, tx);
  const r = () => { $('#rows').innerHTML = rows(); wireRows($('#rows'), found || tx); const a = $('#all'); if (a) a.onclick = () => run(async () => { found = await rpc('app_search', { p_q: q }); r(); }, a); };
  r(); $('.tools input').oninput = e => { q = e.target.value; found = null; r(); }; $('.tools select').onchange = e => { cat = e.target.value; r(); };
}
const man = v => v >= 1e6 ? Math.round(v / 1e4) + '만' : v >= 1e4 ? (v / 1e4).toFixed(1).replace('.0', '') + '만' : v.toLocaleString('ko-KR');
function calendar() {
  const p = period(), d0 = today(), lead = (new Date(p.from + 'T00:00:00Z').getUTCDay() + 6) % 7; let h = '<span></span>'.repeat(lead), none = 0;
  if (!(day >= p.from && day <= p.to)) day = LOCAL() ? d0 : p.from;
  for (let d = p.from; d <= p.to; d = plus(d, 1)) {
    const s = daySum(d, d), i = daySum(d, d, m => m === '수입'), free = d <= d0 && !daySum(d, d, m => isSpend(m) && m !== '고정비'); if (free) none++;
    h += `<button class="${free ? 'free' : ''}" data-a="day" data-d="${d}" aria-pressed="${d === day}" aria-label="${dayName(d)} 지출 ${won(s)}"><span${d === d0 ? ' class="today"' : ''}>${+d.slice(8) === 1 || d === p.from ? +d.slice(5, 7) + '/' : ''}${+d.slice(8)}</span>${s ? `<small>${man(s)}</small>` : ''}${i ? `<small class="in">+${man(i)}</small>` : ''}</button>`;
  }
  const t = tx.filter(x => x.date === day);
  return `<p class="sub">무지출 데이 <strong>${none}일</strong> (색이 칠해진 날, 고정비 제외)</p><div class="cal">${[...'월화수목금토일'].map(x => `<b class="sub">${x}</b>`).join('')}${h}</div><div class="day"><span>${dayName(day)}</span><button class="link" data-a="add" data-d="${day}">이 날짜에 입력</button></div>${t.map(row).join('') || '<p class="empty">내역이 없습니다.</p>'}`;
}

function stats() {
  const sp = total(spend), inc = total(income), sav = total(saving), pp = period(shift(-1)), g = {}, m = {}, shop = {};
  for (const t of tx.filter(spend)) { const a = t.amount || 0, x = g[t.major] ??= { s: 0, c: {} }; x.s += a; x.c[t.minor] = (x.c[t.minor] || 0) + a; m[t.method || '미지정'] = (m[t.method || '미지정'] || 0) + a; if (t.major !== '고정비') { const y = shop[t.content] ??= [0, 0]; y[0] += a; y[1]++; } }
  const by = o => Object.entries(o).sort((a, b) => b[1] - a[1]), top = Math.max(1, ...Object.values(g).map(x => x.s));
  const tr = Array.from({ length: 12 }, (_, i) => { const p = period(shift(i - 11)); return { i: i - 11, p, v: daySum(p.from, p.to) }; }), mx = Math.max(1, ...tr.map(x => x.v)), done = tr.filter(x => x.v && x.p.to < today()), avg = done.length ? done.reduce((a, x) => a + x.v, 0) / done.length : 0;
  return `<section style="margin-top:14px"><h2>월별 지출</h2><p class="sub">${avg ? `끝난 달 평균 ${won(Math.round(avg))}. ` : ''}막대를 누르면 그 달로 이동합니다.</p><div class="trend">${tr.map(x => `<button data-a="go" data-i="${x.i}" title="${x.p.label}년 ${x.p.sheet}월 ${won(x.v)}" aria-label="${x.p.label}년 ${x.p.sheet}월 지출 ${won(x.v)}"${x.i ? '' : ' aria-current="true"'}><small>${x.v && (!x.i || x.v === mx) ? man(x.v) : ''}</small><i style="height:${Math.max(0, x.v / mx * 110)}px"></i><span>${x.p.sheet}</span></button>`).join('')}</div></section>
  <div class="cols"><section><h2>분류별 지출</h2>${Object.entries(g).sort((a, b) => b[1].s - a[1].s).map(([k, v]) => { const b = daySum(pp.from, pp.to, x => x === k), df = v.s - b; return `<details class="cat"><summary><div class="split"><span>${esc(k)} <span class="sub">${sp > 0 ? Math.round(v.s / sp * 100) : 0}%</span></span><span class="num">${won(v.s)}</span></div><div class="bar"><i style="width:${Math.max(0, v.s / top * 100)}%"></i></div><span class="sub">지난달보다 ${won(Math.abs(df))} ${df > 0 ? '많음' : '적음'}</span></summary><table>${by(v.c).map(([n, a]) => `<tr class="minor"><td>${esc(n)}</td><td class="num">${won(a)}</td></tr>`).join('')}</table><button class="link" data-a="pick" data-k="${esc(k)}">내역 보기</button></details>`; }).join('') || '<p class="empty">내역이 없습니다.</p>'}</section><div>
  <section><h2>이달의 정리</h2><table>${[['총 수입', won(inc)], ['총 지출', won(sp)], ['총 저축', won(sav)], ['저축률', inc > 0 ? (sav / inc * 100).toFixed(1) + '%' : '-']].map(([a, b]) => `<tr><td>${a}</td><td class="num">${b}</td></tr>`).join('')}</table></section>
  <section><h2>결제 수단별 지출</h2><table>${by(m).map(([k, v]) => `<tr><td>${esc(k)}</td><td class="num">${won(v)}</td></tr>`).join('') || '<tr><td>내역 없음</td></tr>'}</table></section>
  <section><h2>많이 쓴 곳</h2><table>${Object.entries(shop).sort((a, b) => b[1][0] - a[1][0]).slice(0, 8).map(([k, v]) => `<tr><td>${esc(k || '내용 없음')} <span class="sub">${v[1]}번</span></td><td class="num">${won(v[0])}</td></tr>`).join('') || '<tr><td>내역 없음</td></tr>'}</table></section></div></div>`;
}
const books = () => { const s = st.settings.start, a = st.min ? periodOf(s, st.min).book.offset : 0, b = Math.max(periodOf(s, today()).book.offset, st.max ? periodOf(s, st.max).book.offset : 0); return Array.from({ length: b - a + 1 }, (_, i) => book(s, b - i)); };
const settings = () => `<div class="top" style="margin-bottom:14px"><h1>설정</h1><button class="btn" data-a="out">로그아웃</button></div><div class="cols"><div>
  <section><h2>엑셀</h2><p class="sub">${st.template ? `양식: ${esc(st.template)}` : '먼저 기존 가계부 파일을 가져와야 같은 모양으로 내려받을 수 있습니다.'}</p>
  ${st.template ? `<div class="row"><select id="year" style="width:auto" aria-label="연도">${books().map(b => `<option value="${b.offset}">${b.label}년 (${short(b.from)} ~ ${short(b.to)})</option>`).join('')}</select><button class="btn pri" data-a="export">엑셀로 다운로드</button></div><p class="sub" style="margin-top:8px">파일을 연 뒤 상단에 노란 줄이 보이면 [편집 사용]을 눌러야 합계와 차트가 계산됩니다.</p>` : ''}
  <button class="btn" data-a="import">엑셀 파일 가져오기</button></section>
  <section><h2>예산</h2><button class="btn" data-a="budget">한 달 예산 정하기</button></section>
  <section><h2>카드 구분 규칙</h2><p class="sub">알림에 왼쪽 단어가 들어 있으면 오른쪽 결제 수단으로 기록합니다. 위에서부터 먼저 맞는 규칙을 씁니다. '확인'을 켠 규칙은 '확인 필요'로 표시합니다. 한 번 고치거나 확인한 카드번호는 앱이 기억해 다음부터 그대로 씁니다.</p><div id="rules">${st.settings.cardRules.map(rule).join('')}</div><div class="row"><button class="btn" data-a="ruleAdd">규칙 추가</button><button class="btn pri" data-a="ruleSave">규칙 저장</button></div></section>
  <section><h2>분류</h2><p class="sub">엑셀의 '설정' 시트에서 가져온 분류입니다.</p>${st.settings.categories.map(c => `<p><b>${esc(c[0])}</b> <span class="sub">${esc(c[1].join(', '))}</span></p>`).join('')}</section></div><div>
  <section><h2>휴대폰 자동 입력</h2>${st.devices.map(d => `<div class="row" style="justify-content:space-between;margin-bottom:8px"><span>${esc(d.name)}<br><span class="sub">${d.last_seen ? '마지막 수신 ' + new Date(d.last_seen).toLocaleString('ko-KR') : '아직 받은 알림 없음'}</span></span><span class="row"><button class="btn" data-a="guide" data-id="${d.id}">연결 방법</button><button class="btn bad" data-a="devDel" data-id="${d.id}">해제</button></span></div>`).join('')}<button class="btn pri" data-a="devAdd">휴대폰 추가</button></section>
  <section><h2>카드 문자 붙여넣기</h2><p class="sub">놓친 문자를 넣거나, 내 카드 문자가 제대로 읽히는지 시험할 때 쓰세요.</p><textarea id="paste" aria-label="카드 문자"></textarea><div class="row end"><button class="btn" data-a="inbox">받은 알림 기록</button><button class="btn pri" data-a="paste">가계부에 넣기</button></div></section></div></div>`;
const rule = r => `<div class="row rule" style="flex-wrap:nowrap;margin-bottom:8px"><input aria-label="알림에 들어 있는 단어" value="${esc(r.keyword)}"><select aria-label="결제 수단">${opts(st.settings.methods, r.method, '선택')}</select><label class="chk" title="결제 수단을 확신할 수 없는 규칙"><input type="checkbox"${r.check ? ' checked' : ''}>확인</label><button class="icon" aria-label="규칙 삭제" onclick="this.parentNode.remove()">×</button></div>`;

function modal(html, map = {}) { dlg.innerHTML = html; on(dlg, { close: () => dlg.close(), ...map }); if (!dlg.open) dlg.showModal(); }
const ask = (msg, yes) => new Promise(r => { let v = false; modal(`<p>${esc(msg)}</p><div class="row end"><button class="btn" data-a="close">취소</button><button class="btn pri" data-a="yes">${yes}</button></div>`, { yes: () => { v = true; dlg.close(); } }); dlg.addEventListener('close', () => r(v), { once: true }); });
const chips = (name, list, v) => list.map(x => `<label class="chip"><input type="radio" name="${name}" value="${esc(x)}"${x === v ? ' checked' : ''}><span>${esc(x)}</span></label>`).join('');
function edit(t, date) {
  const p = period(), d = today(), n = t || { date: date || (d >= p.from && d <= p.to ? d : p.to), method: localStorage.getItem('ledger-method') || '', major: '', minor: '', amount: null, content: '' };
  let kind = ['수입', '저축'].includes(n.major) ? n.major : '지출';
  modal(`<form autocomplete="off"><div class="split"><h2>${t ? '내역 수정' : '내역 입력'}</h2><button type="button" class="icon" data-a="close" aria-label="닫기">×</button></div>
  <div class="seg">${['지출', '수입', '저축'].map(k => `<button type="button" data-kind="${k}">${k}</button>`).join('')}</div>
  <label class="money"><input name="amount" inputmode="numeric" aria-label="금액" placeholder="0" value="${n.amount == null ? '' : Number(n.amount).toLocaleString('ko-KR')}"><span>원</span></label>
  <label>내용<input name="content" required value="${esc(n.content)}" placeholder="예: 쿠팡"></label><div class="chips" id="hint"></div>
  ${t?.raw_merchant ? `<p class="sub">카드 알림의 이름: ${esc(t.raw_merchant)}. 여기서 고친 내용은 다음 알림부터 자동으로 적용됩니다.</p>` : ''}
  <div id="majorBox"><p class="lab">대분류</p><div class="chips" id="major"></div></div><p class="lab">소분류</p><div class="chips" id="minor"></div>
  <div id="methodBox"><p class="lab">결제 수단</p><div class="chips">${chips('method', [...new Set([...st.settings.methods, ...(n.method ? [n.method] : [])])], n.method)}</div></div>
  <label>날짜<input name="date" type="date" required value="${n.date}"></label>
  <details${n.memo || n.tag || n.fixed ? ' open' : ''}><summary class="sub">메모, 태그, 고정비</summary><label>메모 (앱에서만 보임)<input name="memo" value="${esc(n.memo)}"></label><label>태그<select name="tag">${opts(st.settings.tags || [], n.tag, '없음')}</select></label><label class="chk"><input type="checkbox" name="fixed"${n.fixed ? ' checked' : ''}>매달 반복되는 고정비 표에 넣기</label></details>
  <div class="row end sticky">${t ? '<button type="button" class="btn bad" data-a="del" style="margin-right:auto">삭제</button>' : '<button class="btn" value="more">저장하고 계속</button>'}<button class="btn pri" value="one">저장</button></div></form>`,
    { del: async () => { if (await ask(`'${t.content}' 내역을 삭제할까요?`, '삭제')) { await rpc('app_delete', { p_id: t.id }); await load(); toast('삭제했습니다.'); } } });
  const f = dlg.querySelector('form'), val = k => f.querySelector(`[name=${k}]:checked`)?.value || '', M = f.querySelector('#major'), N = f.querySelector('#minor'), H = f.querySelector('#hint');
  const minor = v => N.innerHTML = chips('minor', minorsOf(kind === '지출' ? val('major') : kind), v) || '<span class="sub">대분류를 먼저 고르세요.</span>';
  const setKind = (k, mj, mn) => { kind = k; f.querySelectorAll('[data-kind]').forEach(b => b.setAttribute('aria-pressed', b.dataset.kind === k)); f.querySelector('#majorBox').hidden = k !== '지출'; f.querySelector('#methodBox').hidden = k !== '지출'; M.innerHTML = chips('major', majors().filter(isSpend), mj); minor(mn); };
  setKind(kind, n.major, n.minor); f.querySelectorAll('[data-kind]').forEach(b => b.onclick = () => setKind(b.dataset.kind));
  M.onchange = () => minor(); f.amount.oninput = () => { const neg = f.amount.value.trim().startsWith('-'), v = f.amount.value.replace(/\D/g, ''); f.amount.value = (neg ? '-' : '') + (v ? Number(v).toLocaleString('ko-KR') : ''); };
  // 예전에 쓴 내용을 누르면 분류와 결제 수단까지 채운다
  const hint = () => { const v = f.content.value.trim().toLowerCase(), l = hints.filter(h => !v || (h.content.toLowerCase().includes(v) && h.content.toLowerCase() !== v)).slice(0, 8); H.innerHTML = l.map(h => `<button type="button" class="chip b">${esc(h.content)}</button>`).join(''); H.querySelectorAll('button').forEach((b, i) => b.onclick = () => use(l[i])); };
  const use = h => { f.content.value = h.content; setKind(isSpend(h.major) ? '지출' : h.major, h.major, h.minor); const r = [...f.querySelectorAll('[name=method]')].find(x => x.value === h.method); if (r) r.checked = true; hint(); };
  f.content.oninput = () => { hint(); const h = hints.find(x => x.content === f.content.value.trim()); if (h && !val('minor')) use(h); };
  if (!t) { hint(); f.amount.focus(); }
  f.onsubmit = e => { e.preventDefault(); const b = e.submitter || f.querySelector('.pri'); run(async () => {
    const a = f.amount.value.replace(/,/g, ''), major = kind === '지출' ? val('major') : kind, method = kind === '지출' ? val('method') : '';
    if (!t && !a) throw new Error('금액을 입력해 주세요.'); if (a && !/^-?\d+$/.test(a)) throw new Error('금액은 숫자로 입력해 주세요.');
    if (!major || !val('minor')) throw new Error('분류를 골라 주세요. 분류가 없으면 합계에서 빠집니다.'); if (kind === '지출' && !method) throw new Error('결제 수단을 골라 주세요.');
    await rpc('app_save', { p: { id: t?.id, date: f.date.value, amount: a === '' ? null : +a, content: f.content.value.trim(), major, minor: val('minor'), method, tag: f.tag.value, memo: f.memo.value.trim(), fixed: f.fixed.checked } });
    if (method) localStorage.setItem('ledger-method', method); const dt = f.date.value; found = null; dlg.close(); await load(); toast('저장했습니다.'); getHints(); if (b.value === 'more') edit(null, dt);
  }, b); };
}
function budgetForm() {
  const b = budgets(), ref = Array.from({ length: 3 }, (_, i) => period(shift(-1 - i))), avg = k => Math.round(ref.reduce((a, p) => a + daySum(p.from, p.to, m => m === k), 0) / 3 / 1000) * 1000;
  modal(`<form><h2>한 달 예산</h2><p class="sub">비워 두면 예산이 없는 것으로 봅니다. 엑셀의 예산과 목표 칸에도 이번 달부터 들어갑니다.</p>${majors().map(k => `<label>${esc(k)}${k === '수입' || k === '저축' ? ' 목표' : ''} <span>최근 3개월 평균 ${won(avg(k))}</span><input name="${esc(k)}" inputmode="numeric" data-avg="${avg(k)}" value="${b[k] ? b[k].toLocaleString('ko-KR') : ''}"></label>`).join('')}
  <div class="row end sticky"><button type="button" class="btn" data-a="fill" style="margin-right:auto">평균으로 채우기</button><button type="button" class="btn" data-a="close">취소</button><button class="btn pri">저장</button></div></form>`, { fill: () => f.querySelectorAll('input').forEach(i => { if (!i.value && +i.dataset.avg > 0) i.value = (+i.dataset.avg).toLocaleString('ko-KR'); }) });
  const f = dlg.querySelector('form'); f.onsubmit = e => { e.preventDefault(); run(async () => { const o = {}; f.querySelectorAll('input').forEach(i => { const v = +i.value.replace(/\D/g, ''); if (v) o[i.name] = v; }); await rpc('app_settings', { p: { budgets: o, budgetFrom: st.settings.budgetFrom || periodOf(st.settings.start, today()).month.from } }); dlg.close(); await load(); toast('예산을 저장했습니다.'); }, f.querySelector('.pri')); };
}
const b64 = u => { let s = ''; for (let i = 0; i < u.length; i += 32768) s += String.fromCharCode(...u.subarray(i, i + 32768)); return btoa(s); };
const unb64 = s => Uint8Array.from(atob(s), c => c.charCodeAt(0));
const copyBox = v => `<div class="copy"><code>${esc(v)}</code><button class="btn" data-a="copy">복사</button></div>`;
function guide(d) {
  const base = `${url}/rest/v1/rpc/`, copy = async b => { await navigator.clipboard.writeText(b.previousElementSibling.textContent); toast('복사했습니다.'); };
  const show = kind => modal(`<h2>${esc(d.name)} 연결</h2><p class="sub">아래 기기 토큰은 이 휴대폰 전용 비밀번호입니다. 다른 사람에게 보내지 마세요.</p><div class="row" style="margin-bottom:12px"><button class="btn ${kind === 'a' ? 'pri' : ''}" data-a="and">안드로이드</button><button class="btn ${kind === 'i' ? 'pri' : ''}" data-a="ios">아이폰</button></div>` + (kind === 'a' ? `<ol>
    <li>Play 스토어에서 <b>MacroDroid</b>를 설치하고 새 매크로를 만듭니다.</li>
    <li>트리거: <b>알림 &gt; 알림 수신</b>을 고르고 앱은 <b>카카오톡</b>과 <b>문자 메시지 앱</b>만 선택합니다. 내용 조건은 "포함: 승인"으로 둡니다. 안내에 따라 알림 접근 권한을 허용하세요.</li>
    <li>동작: <b>웹 &gt; HTTP 요청</b>을 고르고 방식은 <b>POST</b>, URL은 아래 주소를 넣습니다.${copyBox(base + 'ingest_raw')}</li>
    <li>헤더(Header) 3개를 추가합니다.<br>Content-Type${copyBox('text/plain')}apikey${copyBox(key)}x-device-token${copyBox(d.token)}</li>
    <li>본문(Body)의 콘텐츠 유형은 <b>text/plain</b>으로 하고, 내용은 [...] 버튼에서 <b>알림 제목</b>과 <b>알림 내용</b>을 차례로 골라 줄을 바꿔 넣습니다. 긴 내용(확장 텍스트) 항목이 있으면 그것을 고르세요.</li>
    <li>저장한 뒤 휴대폰 설정에서 MacroDroid의 배터리 사용을 <b>제한 없음</b>으로 바꿉니다.</li></ol><p class="sub">놓친 알림은 메시지를 길게 눌러 공유 &gt; 가계부를 고르면 들어갑니다. 홈 화면에 설치한 앱에서만 보입니다.</p>` : `<ol>
    <li><b>단축어</b> 앱 &gt; 자동화 &gt; + &gt; <b>메시지</b>를 고릅니다.</li>
    <li>"메시지에 포함된 내용"에 <b>승인</b>을 넣고 <b>즉시 실행</b>을 선택한 뒤 다음을 누릅니다.</li>
    <li>새로운 빈 자동화에서 <b>URL 콘텐츠 가져오기</b>를 추가하고 아래 주소를 넣습니다.${copyBox(base + 'ingest_sms')}</li>
    <li>펼치기 &gt; 방법을 <b>POST</b>로 바꾸고 헤더 2개를 추가합니다.<br>apikey${copyBox(key)}x-device-token${copyBox(d.token)}</li>
    <li>요청 본문은 <b>JSON</b>, 새 필드 추가 &gt; <b>텍스트</b>, 키는 아래 값, 텍스트는 <b>단축어 입력</b>을 고릅니다.${copyBox('message')}</li></ol><h2>카톡으로 오는 카드 알림</h2><p class="sub">아이폰은 다른 앱이 카톡 알림을 읽지 못하게 막아 둡니다. 가능하면 카드사 앱에서 문자 수신으로 바꾸세요. 바꿀 수 없으면 아래처럼 두 번 두드려 넣을 수 있습니다.</p><ol><li>단축어를 새로 만들어 <b>클립보드 가져오기</b>를 넣고, 위 3~5번과 같은 <b>URL 콘텐츠 가져오기</b>를 추가합니다. message 값에는 <b>클립보드</b>를 고릅니다.</li><li>설정 &gt; 손쉬운 사용 &gt; 터치 &gt; <b>뒷면 탭</b> &gt; 이중 탭에서 이 단축어를 고릅니다.</li><li>카톡 알림 메시지를 길게 눌러 <b>복사</b>한 뒤 휴대폰 뒷면을 두 번 두드립니다.</li></ol>`) + '<div class="row end"><button class="btn" data-a="close">닫기</button></div>', { and: () => show('a'), ios: () => show('i'), copy });
  show(/iPhone/.test(navigator.userAgent) || /아이폰/.test(d.name) ? 'i' : 'a');
}
const STAT = { saved: '저장됨', duplicate: '중복이라 건너뜀', canceled: '취소 처리', failed: '읽지 못함', done: '확인함' };
const acts = {
  now: () => { const p = periodOf(st.settings.start, today()); cur = { o: p.book.offset, m: p.month.sheet }; return load(); }, view: b => { cal = b.dataset.k === '1'; draw(); }, day: b => { day = b.dataset.d; draw(); }, go: b => { cur = shift(+b.dataset.i); return load(); }, budget: () => budgetForm(),
  pick: b => { tab = 'list'; cal = false; cat = b.dataset.k; q = ''; found = null; scrollTo(0, 0); draw(); },
  approve: async b => { await rpc('app_approve', { p_id: +b.dataset.id }); await load(); toast('확인했습니다.'); if (dlg.open) await acts.review(); },
  tab: b => { tab = b.dataset.k; if (b.dataset.k !== 'list') { q = cat = ''; } found = null; scrollTo(0, 0); return load(); }, prev: () => { found = null; cur = shift(-1); return load(); }, next: () => { found = null; cur = shift(1); return load(); }, add: b => edit(null, b?.dataset.d), out: () => { signOut(); login(); },
  review: async () => { const r = await rpc('app_review'); modal(`<h2>확인이 필요한 내역</h2><p class="sub">맞으면 [맞아요], 다르면 내역을 눌러 고치세요.</p>${r.map(t => `<div class="sub" style="padding-top:8px">${dayName(t.date)}</div>${approveRow(t)}`).join('') || '<p class="empty">모두 확인했습니다.</p>'}<div class="row end"><button class="btn" data-a="close">닫기</button></div>`, { approve: acts.approve }); wireRows(dlg, r); },
  inbox: async () => { const r = await rpc('app_inbox'); modal(`<h2>받은 알림 기록</h2>${r.map(i => `<div class="raw"><b>${STAT[i.status]}</b> <span class="sub">${esc(i.who)} ${new Date(i.created_at).toLocaleString('ko-KR')}</span>\n${i.status !== 'canceled' && i.note ? esc(i.note) + '\n' : ''}${esc(i.text)}${i.status === 'failed' ? `\n<button class="btn" data-a="done" data-id="${i.id}">직접 입력했음</button>` : ''}</div>`).join('') || '<p class="empty">받은 알림이 없습니다.</p>'}<div class="row end"><button class="btn" data-a="close">닫기</button></div>`, { done: async b => { await rpc('app_inbox_done', { p_id: +b.dataset.id }); await load(); await acts.inbox(); } }); },
  uncat: () => { tab = 'list'; cal = false; cat = '-'; draw(); },
  copyFixed: async () => { const a = period(shift(-1)), b = period(), n = await rpc('app_copy_fixed', { p_from: a.from, p_to: a.to, p_target: b.from }); await load(); toast(n ? `고정비 ${n}건을 불러왔습니다. 금액이 바뀐 항목은 수정해 주세요.` : '지난달에 등록된 고정비가 없습니다.'); },
  import: () => { const i = Object.assign(document.createElement('input'), { type: 'file', accept: '.xlsx,.xlsm' }); i.onchange = () => run(async () => {
    const u = new Uint8Array(await i.files[0].arrayBuffer()), r = readBook(u);
    if (!await ask(`${short(r.from)} ~ ${short(r.to)} 내역 ${r.rows.length}건을 가져옵니다. 이 기간에 전에 엑셀에서 가져온 내역이 있으면 새 파일 내용으로 바뀝니다.${r.skipped.length ? ` 날짜가 잘못된 ${r.skipped.length}건은 제외됩니다: ${r.skipped.slice(0, 5).join(', ')}` : ''}`, '가져오기')) return;
    toast('가져오는 중입니다...');
    // 첫 가계부보다 나중 연도의 파일을 넣어도 시작 연도는 가장 이른 값을 유지
    const first = st.max ? { ...r.start, year: Math.min(r.start.year, st.settings.start.year) } : r.start;
    const n = await rpc('app_import', { p_rows: r.rows, p_from: r.from, p_to: r.to, p_settings: { start: first, methods: r.methods, categories: r.categories, tags: r.tags }, p_filename: i.files[0].name, p_data: b64(u) });
    await start(); toast(`${n}건을 가져왔습니다.`); }); i.click(); },
  export: async () => { const b = book(st.settings.start, +$('#year').value); toast('엑셀 파일을 만드는 중입니다...');
    const [t, all] = await Promise.all([rpc('app_template', { p_from: b.from }), rpc('app_list', { p_from: b.from, p_to: b.to })]), un = all.filter(x => !x.major || !x.minor).length, w = writeBook(unb64(t.data), b, all, budgets(), st.settings.budgetFrom);
    const a = Object.assign(document.createElement('a'), { href: URL.createObjectURL(new Blob([w.bytes])), download: `가계부_${b.label}.${w.ext}` }); a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 60000);
    toast(un ? `다운로드했습니다. 분류가 없는 ${un}건은 엑셀 합계에 들어가지 않으니 분류를 정해 주세요.` : '다운로드했습니다.'); },
  ruleAdd: () => $('#rules').insertAdjacentHTML('afterbegin', rule({ keyword: '', method: '' })),
  ruleSave: async () => { const cardRules = [...document.querySelectorAll('.rule')].map(r => ({ keyword: r.querySelector('input').value.trim(), method: r.querySelector('select').value, check: r.querySelector('[type=checkbox]').checked })).filter(r => r.keyword && r.method); await rpc('app_settings', { p: { cardRules } }); await load(); toast('규칙을 저장했습니다.'); },
  devAdd: () => { modal(`<form><h2>휴대폰 추가</h2><label>이름<input name="n" required maxlength="30" placeholder="예: 내 갤럭시, 배우자 아이폰"></label><div class="row end"><button type="button" class="btn" data-a="close">취소</button><button class="btn pri">추가</button></div></form>`); const f = dlg.querySelector('form'); f.onsubmit = e => { e.preventDefault(); run(async () => { const d = await rpc('app_device_add', { p_name: f.n.value.trim() }); await load(); guide(d); }, f.querySelector('.pri')); }; },
  guide: b => guide(st.devices.find(d => d.id == b.dataset.id)),
  devDel: async b => { const d = st.devices.find(d => d.id == b.dataset.id); if (await ask(`'${d.name}' 연결을 해제할까요? 이 휴대폰의 알림은 더 이상 저장되지 않습니다.`, '해제')) { await rpc('app_device_delete', { p_id: d.id }); await load(); } },
  paste: async () => { const v = $('#paste').value.trim(); if (v) await paste(v); },
};
// 다른 휴대폰에서 바뀐 내용 반영: 앱으로 돌아올 때 새로 불러오기
navigator.serviceWorker?.register('sw.js').catch(() => {});
document.addEventListener('visibilitychange', () => { if (!document.hidden && st && signedIn() && !dlg.open && tab !== 'set') run(load); });
signedIn() && configured ? run(async () => { try { await start(); } catch (e) { if (signedIn()) app.innerHTML = '<p class="empty">연결하지 못했습니다. <button class="btn" onclick="location.reload()">다시 시도</button></p>'; throw e; } }) : login();
