// 원본 가계부 엑셀을 그대로 양식으로 쓰면서 내역 칸만 읽고 채운다.
import { unzipSync, zipSync, strFromU8, strToU8 } from './vendor/fflate.js';

const pad = n => String(n).padStart(2, '0');
export const iso = d => `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
const utc = s => new Date(s + 'T00:00:00Z');
export const addDays = (s, n) => iso(new Date(+utc(s) + n * 864e5));
const toSerial = s => Math.round(+utc(s) / 864e5) + 25569;
const fromSerial = n => iso(new Date((Math.floor(n) - 25569) * 864e5));

// 가계부 시작일(예: 25일) 기준의 기간. 엑셀 월별시트의 기간 계산식과 같은 규칙
function monthStart(y, m, day) { // m: 1~12를 벗어나도 됨
  const t = new Date(Date.UTC(y, m - 1, 1)), last = new Date(Date.UTC(y, m, 0)).getUTCDate();
  return iso(last < day ? new Date(Date.UTC(y, m, 1)) : new Date(Date.UTC(t.getUTCFullYear(), t.getUTCMonth(), day)));
}
export function book(start, offset = 0) { // offset: 첫 가계부에서 몇 년 뒤인지
  const y = start.year + offset, months = [];
  for (let i = 0; i < 12; i++) months.push({ sheet: i + 1, from: monthStart(y, start.month + i, start.day), to: addDays(monthStart(y, start.month + i + 1, start.day), -1) });
  return { offset, startYear: y, label: start.month === 1 ? y : y + 1, months, from: months[0].from, to: months[11].to };
}
export function periodOf(start, date) {
  let o = +date.slice(0, 4) - start.year - 1;
  for (; ; o++) { const b = book(start, o); if (date <= b.to) return { book: b, month: b.months.find(m => date >= m.from && date <= m.to) }; }
}

const dec = s => s.replace(/&#(x?)([0-9a-fA-F]+);/g, (_, h, n) => String.fromCodePoint(parseInt(n, h ? 16 : 10)))
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
const enc = s => String(s).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const texts = x => [...x.replace(/<rPh[\s\S]*?<\/rPh>/g, '').matchAll(/<t(?: [^>]*)?>([\s\S]*?)<\/t>/g)].map(m => dec(m[1])).join('');
const CELL = /<c r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;

function open(bytes) {
  let z; try { z = unzipSync(bytes); } catch { throw new Error('엑셀 파일을 열 수 없습니다. 암호가 걸려 있는지 확인해 주세요.'); }
  if (!z['xl/workbook.xml']) throw new Error('엑셀 파일(.xlsx, .xlsm)이 아닙니다.');
  const read = p => strFromU8(z[p]), rels = {}, sheets = {};
  for (const m of read('xl/_rels/workbook.xml.rels').matchAll(/<Relationship [^>]*>/g)) rels[m[0].match(/ Id="([^"]+)"/)[1]] = m[0].match(/ Target="([^"]+)"/)[1];
  for (const m of read('xl/workbook.xml').matchAll(/<sheet [^>]*>/g)) {
    const t = rels[m[0].match(/r:id="([^"]+)"/)[1]]; sheets[dec(m[0].match(/ name="([^"]+)"/)[1])] = t.startsWith('/') ? t.slice(1) : 'xl/' + t;
  }
  for (const n of ['설정', ...Array.from({ length: 12 }, (_, i) => String(i + 1))]) if (!sheets[n]) throw new Error(`가계부 양식이 아닙니다. '${n}' 시트가 없습니다.`);
  return { z, read, sheets };
}
function cells(xml, ss) {
  const o = {};
  for (const [, c, r, at, body] of xml.matchAll(CELL)) {
    if (!body) continue;
    const t = at.match(/ t="(\w+)"/)?.[1], v = body.match(/<v>([\s\S]*?)<\/v>/)?.[1];
    const val = t === 'inlineStr' ? texts(body) : v === undefined || t === 'e' ? '' : t === 's' ? ss[+v] : dec(v);
    if (val !== '') o[c + r] = val;
  }
  return o;
}
const FIXED = [7, 22], GENERAL = [26, 325];
const rowsOf = ([a, b]) => Array.from({ length: b - a + 1 }, (_, i) => a + i);

const strings = (z, read) => z['xl/sharedStrings.xml'] ? [...read('xl/sharedStrings.xml').matchAll(/<si>([\s\S]*?)<\/si>|<si\/>/g)].map(m => texts(m[1] || '')) : [];
export function readBook(bytes) {
  const { z, read, sheets } = open(bytes);
  const ss = strings(z, read);
  const s = cells(read(sheets['설정']), ss), start = { year: +s.C3, month: +s.E3, day: +s.G3 };
  if (!start.year || !start.month || !start.day) throw new Error("'설정' 시트에서 가계부 시작 연도/월/일을 찾을 수 없습니다.");
  const methods = [...'CDEFGHIJ'].map(c => s[c + 2]).filter(Boolean), categories = [];
  for (let r = 6; r <= 29; r++) if (s['B' + r]) categories.push([s['B' + r], [...'CDEFGHIJKL'].map(c => s[c + r]).filter(Boolean)]);
  const rows = [], skipped = [], tags = [], b = book(start);
  for (let i = 1; i <= 12; i++) {
    const c = cells(read(sheets[i]), ss);
    for (let r = 15; r <= 22; r++) if (c['E' + r] && !tags.includes(c['E' + r])) tags.push(c['E' + r]);
    for (const [range, fixed] of [[FIXED, true], [GENERAL, false]]) for (const r of rowsOf(range)) {
      const g = k => (c[k + r] ?? '').trim();
      if (!g('U') && !g('V')) continue;
      const amount = g('V') === '' ? null : Math.round(+g('V'));
      if (!(+g('T') > 0) || Number.isNaN(amount)) { skipped.push(`${i}월 ${r}행 ${g('U')}`); continue; }
      const date = fromSerial(+g('T'));
      if (date < b.from || date > b.to) { skipped.push(`${i}월 ${r}행 ${g('U')} (기간 밖 날짜)`); continue; }
      rows.push({ date, content: g('U'), amount, major: g('W'), minor: g('X'), method: g('Y'), tag: g('Z'), fixed });
    }
  }
  return { start, methods, categories, tags, rows, skipped, from: b.from, to: b.to };
}

export function writeBook(template, b, tx, budgets = {}, budgetFrom = '9999') {
  const { z, read, sheets } = open(template), ss = strings(z, read);
  const src = +cells(read(sheets['설정']), []).C3, moved = src !== b.startYear;
  for (const m of b.months) {
    const list = tx.filter(t => t.date >= m.from && t.date <= m.to), fx = list.filter(t => t.fixed), put = {};
    const general = [...fx.splice(FIXED[1] - FIXED[0] + 1), ...list.filter(t => !t.fixed)].sort((x, y) => x.date < y.date ? -1 : x.date > y.date ? 1 : 0);
    if (general.length > 300) throw new Error(`${m.sheet}월 내역이 ${general.length}건이라 엑셀 양식의 300줄을 넘습니다.`);
    fx.forEach((t, i) => put[FIXED[0] + i] = t); general.forEach((t, i) => put[GENERAL[0] + i] = t);
    const s = (v, a) => v ? `${a} t="inlineStr"><is><t xml:space="preserve">${enc(v)}</t></is></c>` : a + '/>';
    // 앱에서 정한 예산을 '목표 관리'(수입/저축/지출)와 주간별 표의 예산 칸에 넣는다
    const goal = {};
    if (m.to >= budgetFrom) {
      const lab = cells(read(sheets[m.sheet]), ss), all = Object.entries(budgets).filter(([k]) => k !== '수입' && k !== '저축').reduce((a, [, v]) => a + v, 0);
      for (let r = 26; r < 200; r++) { const k = lab['B' + r], v = k === '지출' && r < 46 ? all : budgets[k]; if (v && (r < 46) === ['수입', '저축', '지출'].includes(k)) goal['C' + r] = v; }
    }
    const xml = read(sheets[m.sheet]).replace(CELL, (all, c, r, at) => {
      const blank = `<c r="${c}${r}"${at.replace(/ t="\w+"/, '')}`; r = +r;
      if (goal[c + r]) return `${blank}><v>${goal[c + r]}</v></c>`;
      if (moved && /^[HIJ]$/.test(c) && r >= 16 && r <= 22) return blank + '/>'; // 다른 해의 '이달의 이벤트'
      if (!/^[T-Z]$/.test(c) || !((r >= FIXED[0] && r <= FIXED[1]) || (r >= GENERAL[0] && r <= GENERAL[1]))) return all;
      const t = put[r];
      if (!t) return c === 'W' && r <= FIXED[1] ? s('고정비', blank) : blank + '/>';
      if (c === 'T') return `${blank}><v>${toSerial(t.date)}</v></c>`;
      if (c === 'V') return t.amount == null ? blank + '/>' : `${blank}><v>${+t.amount}</v></c>`;
      return s({ U: t.content, W: t.major, X: t.minor, Y: t.method, Z: t.tag }[c], blank);
    });
    z[sheets[m.sheet]] = strToU8(xml);
  }
  if (moved) {
    z[sheets['설정']] = strToU8(read(sheets['설정']).replace(CELL, (all, c, r, at) => c + r === 'C3' ? `<c r="C3"${at}><v>${b.startYear}</v></c>` : all));
    // 자산관리의 월별 잔액은 그 해의 값이므로 새해 파일에서는 비운다
    if (sheets['자산관리']) z[sheets['자산관리']] = strToU8(read(sheets['자산관리']).replace(CELL, (all, c, r, at, body) =>
      /^[E-P]$/.test(c) && ((+r >= 4 && +r <= 32) || +r === 41) && body && (+r === 41 || !body.includes('<f')) ? `<c r="${c}${r}"${at.replace(/ t="\w+"/, '')}/>` : all));
  }
  // 양식에 남아 있던 예전 계산 결과를 지우고, 엑셀이 열 때 전부 다시 계산하게 한다
  for (const p of Object.values(sheets)) z[p] = strToU8(read(p).replace(CELL, (all, c, r, at, body) =>
    body && body.includes('<f') ? `<c r="${c}${r}"${at.replace(/ t="\w+"/, '')}>${body.replace(/<v>[\s\S]*?<\/v>|<v\/>/, '')}</c>` : all));
  z['xl/workbook.xml'] = strToU8(read('xl/workbook.xml').replace(/<calcPr[^>]*\/>/, m => m.replace(/ fullCalcOnLoad="\d"/, '').replace('/>', ' fullCalcOnLoad="1"/>')));
  // 계산 순서 목록은 엑셀이 다시 만든다. 남겨두면 비운 수식과 어긋나 파일이 열리지 않는다
  delete z['xl/calcChain.xml'];
  z['xl/_rels/workbook.xml.rels'] = strToU8(read('xl/_rels/workbook.xml.rels').replace(/<Relationship [^>]*calcChain[^>]*\/>/, ''));
  z['[Content_Types].xml'] = strToU8(read('[Content_Types].xml').replace(/<Override [^>]*calcChain[^>]*\/>/, ''));
  const macro = !!z['xl/vbaProject.bin'];
  if (!macro) z['[Content_Types].xml'] = strToU8(read('[Content_Types].xml').replace('application/vnd.ms-excel.sheet.macroEnabled.main+xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'));
  return { bytes: zipSync(z, { level: 6 }), ext: macro ? 'xlsm' : 'xlsx' };
}
