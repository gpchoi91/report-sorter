import { loadJSZip } from './zip';
import { ISealImage, SEAL_FILE, base64Bytes, sealAnchors, sealCell, sealManifest } from './hwpxSeal';
import { IRosterName, IVol, clsOf, endOf, hoursOf, numOf, okHours, sameVolStudent, uniq } from './volunteer';

/**
 * '학생 봉사활동 기록표(관리대장)' 채우기(사용자 요청 2026-12-24): 학교 양식(hwpx)을 그대로 두고 빈칸만 채운다.
 * 학생 한 명에 한 쪽, 15줄이 넘으면 같은 양식의 다음 쪽으로(연번·누계 시간은 이어짐). 학생과 확인자 (인) 자리는 비워 두고,
 * 지도교사 (인)에는 올려 둔 직인이 있을 때만 찍는다(사용자 요청 2026-12-25).
 * 두 번째 양식(반 전체를 한 표에, 학생마다 활동 수만큼 줄)은 fillClassXml. 받을 때 고른다.
 * 브라우저 안에서만 만든다(학생 정보가 밖으로 나가지 않음).
 */
export interface IRegAct {
  name: string;
  from: string;
  to: string;
  place: string;
  kind: string;
  what: string;
  h: number;
}
export interface IRegStudent {
  num: number;
  name: string;
  acts: IRegAct[];
}
export interface IRegInput {
  year: number;
  grade: number;
  cls: number;
  teacher: string;
  /** 지도교사 (인)에 찍을 직인(없으면 비워 둠) */
  seal?: ISealImage;
  students: IRegStudent[];
}

/** 양식: page = 학생마다 한 쪽, class = 반 전체를 한 표에 */
export type RegForm = 'page' | 'class';

export const REG_ROWS = 15;
/** 한 쪽에서 줄이 늘어나도 되는 높이(HWPUNIT) */
const SPARE = 5600;
export const HWPX_TYPE = 'application/hwp+zip';

const esc = (s: string): string =>
  String(s)
    // eslint-disable-next-line no-control-regex
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');

/** 글자 폭 어림(한글 1000, 영문·숫자 520) */
const widthOf = (t: string): number => t.split('').reduce((a, c) => a + (/[ -~]/.test(c) ? 520 : 1000), 0);
const linesIn = (t: string, width: number): number => Math.max(1, Math.ceil(widthOf(t) / (width * 0.93)));

function joinNames(list: string[], max: number = 60000): string {
  let k = list.length;
  const text = (n: number): string => list.slice(0, n).join(', ') + (n < list.length ? ` 외 ${list.length - n}개` : '');
  while (k > 1 && widthOf(text(k)) * 1.1 > max) k--;
  return text(k);
}

const long = (d: string): string => `${Number(d.slice(0, 4))}년 ${Number(d.slice(5, 7))}월 ${Number(d.slice(8, 10))}일`;
const short = (d: string, year: number): string => `${Number(d.slice(0, 4)) === year ? '' : `${Number(d.slice(0, 4))}.`}${Number(d.slice(5, 7))}.${Number(d.slice(8, 10))}.`;
/** 활동 날짜 칸: 3.9.~12.18. */
export const regWhen = (a: Pick<IRegAct, 'from' | 'to'>, year: number): string => short(a.from, year) + (a.to && a.to !== a.from ? `~${short(a.to, year)}` : '');
/** 장소 칸: (학교)대진고등학교. 이미 '(학교)'가 적혀 있으면 그대로 */
export const regPlace = (a: Pick<IRegAct, 'kind' | 'place'>): string => (/^\s*\((학교|개인)\)/.test(a.place) ? a.place.trim() : `(${a.kind})${a.place.trim()}`);

interface IRow extends IRegAct {
  when: string;
  where: string;
  more: number;
}

/** 열다섯 줄이 차거나 줄이 길어 높이가 넘치면 다음 쪽 */
export function planRegPages(acts: IRegAct[], year: number): IRow[][] {
  const pages: IRow[][] = [[]];
  let spare = SPARE;
  acts.forEach((a) => {
    const when = regWhen(a, year);
    const where = regPlace(a);
    const n = Math.max(linesIn(a.what, 17069), linesIn(where, 9711), linesIn(when, 8296));
    const more = Math.max(0, n - 2) * 1300;
    if (pages[pages.length - 1].length >= REG_ROWS || (more > spare && pages[pages.length - 1].length > 0)) {
      pages.push([]);
      spare = SPARE;
    }
    spare -= more;
    pages[pages.length - 1].push({ ...a, when, where, more });
  });
  return pages;
}

/** 맨 바깥 문단들 */
function topParas(s: string): string[] {
  const out: string[] = [];
  const re = /<(\/?)hp:p(?=[ >])[^>]*>/g;
  let depth = 0;
  let start = 0;
  let m = re.exec(s);
  while (m) {
    if (!m[1]) {
      if (!depth++) start = m.index;
    } else if (!--depth) out.push(s.slice(start, re.lastIndex));
    m = re.exec(s);
  }
  return out;
}

const setPara = (p: string, t: string): string =>
  p.replace(/<hp:run charPrIDRef="(\d+)"(?:\/>|>[\s\S]*?<\/hp:run>)/, (_, c: string) => `<hp:run charPrIDRef="${c}"><hp:t>${esc(t)}</hp:t></hp:run>`);

/**
 * 활동 줄의 글자·문단 모양. 양식 첫 줄만 날짜·장소·내용이 가는 글꼴(굴림)이라, 둘째 줄 같은 칸의 모양으로 열다섯 줄을 모두 맞춘다.
 * 번호를 적어 두지 않고 양식에서 읽는다. 둘째 줄을 못 찾으면 그대로 둔다
 */
function rowLook(table: string): (tc: string, c: number) => string {
  const cells = table.match(/<hp:tc [\s\S]*?<\/hp:tc>/g) || [];
  const REF = /\b(paraPrIDRef|styleIDRef|charPrIDRef)="\d+"/g;
  const looks: { [ref: string]: string }[] = [];
  cells.forEach((tc) => {
    const m = /colAddr="(\d+)" rowAddr="6"/.exec(tc);
    if (!m) return;
    const look: { [ref: string]: string } = {};
    (tc.match(REF) || []).forEach((r) => {
      const k = r.slice(0, r.indexOf('='));
      if (!look[k]) look[k] = r;
    });
    looks[Number(m[1])] = look;
  });
  return (tc, c) => (looks[c] ? tc.replace(REF, (r, k: string) => looks[c][k] || r) : tc);
}

/** 양식 본문(section0.xml)에 채운다 */
export function fillRegisterXml(form: string, o: IRegInput): { xml: string; pages: number } {
  const src = form.replace(/<hp:linesegarray>[\s\S]*?<\/hp:linesegarray>/g, '');
  const top = topParas(src);
  const table = top.filter((p) => p.indexOf('<hp:tbl') >= 0)[0];
  const again = top.filter((p, i) => i > 0 && p.indexOf('기록표(관리대장)') >= 0)[0];
  if (!table || !again) throw new Error('관리대장 양식의 모양이 달라 채우지 못했습니다. 관리자에게 알려 주세요.');
  const look = rowLook(table);
  let out = src.slice(0, src.indexOf(top[0]));
  let n = 0;
  o.students.forEach((s) => {
    const acts = s.acts.slice().sort((a, b) => (a.from < b.from ? -1 : a.from > b.from ? 1 : 0));
    const sum = (k?: string): number => acts.filter((a) => !k || a.kind === k).reduce((t, a) => t + a.h, 0);
    let run = 0;
    let done = 0;
    const last = acts.map((a) => a.to || a.from).sort();
    planRegPages(acts, o.year).forEach((pg) => {
      const head = (n ? again.replace('pageBreak="0"', 'pageBreak="1"') : top[0]).replace(/\d{4}학년도/, `${o.year}학년도`);
      const cell = (tc: string, t: string[]): string => {
        let i = 0;
        return tc.replace(/<hp:p [\s\S]*?<\/hp:p>/g, (p) => (i < t.length ? setPara(p, t[i++]) : p));
      };
      const body = table.replace(/(<hp:tbl id=")\d+/, (_, a: string) => a + (1281418184 + n)).replace(/<hp:tc [\s\S]*?<\/hp:tc>/g, (raw) => {
        const m = /colAddr="(\d+)" rowAddr="(\d+)"/.exec(raw);
        const c = m ? Number(m[1]) : -1;
        const row = m ? Number(m[2]) : -1;
        const tc = row >= 5 && row < 5 + REG_ROWS ? look(raw, c) : raw;
        if (row === 0 && c === 2)
          return cell(tc, [
            acts.length ? `${long(acts[0].from)} ~ ${long(last[last.length - 1])}` : `${o.year}년    월    일 ~        년    월    일`,
            `- 학교 봉사활동 시간 : ${sum('학교')}시간`,
            `- 개인 봉사활동 시간 : ${sum('개인')}시간`,
            `총 ( ${sum()} )시간`
          ]);
        if (row === 1 && c === 2) return cell(tc, [joinNames(uniq(acts.map(regPlace)))]);
        if (row === 2 && c === 2) return cell(tc, [joinNames(uniq(acts.map((a) => a.name)))]);
        if (row >= 5 && row < 5 + REG_ROWS) {
          const a = pg[row - 5];
          if (c === 0) return cell(tc, [String(done + row - 4)]);
          if (!a) return tc;
          if (c === 5) return cell(tc, [String((run += a.h))]);
          return cell(tc, [['', a.when, a.where, a.what, String(a.h)][c] || '']);
        }
        if (row === 20 && c === 2) return cell(tc, [`학생 서명 : ${o.grade}학년     ${o.cls}반       ${s.num}번 ${s.name}     (인)`]);
        if (row === 21) {
          const text = `지도교사 서명 :    ${o.teacher}   (인)`;
          const done = cell(tc, [text]);
          return o.seal ? sealCell(done, o.seal, { text, size: 1000, gap: 1.6, align: 'RIGHT', n }) : done;
        }
        return tc;
      });
      out += head + body;
      n++;
      done += pg.length;
    });
  });
  return { xml: `${out}</hs:sec>`, pages: n };
}

/** 두 번째 양식의 활동 한 줄 */
export interface IClassRow {
  name: string;
  when: string;
  h: number;
}
/** 일자 칸: 10/21~12/23. 학년도(3월~다음 해 2월) 밖의 날짜만 연도를 붙인다 */
const slash = (d: string, year: number): string => {
  const y = Number(d.slice(0, 4));
  const m = Number(d.slice(5, 7));
  return `${y === (m < 3 ? year + 1 : year) ? '' : `${y}/`}${m}/${Number(d.slice(8, 10))}`;
};
/** 같은 이름(학교·개인도 같은) 활동은 한 줄로: 일자를 이어 적고 시간을 더한다 */
export function classRows(acts: IRegAct[], year: number): IClassRow[] {
  const by: { [key: string]: { name: string; when: string[]; h: number } } = {};
  const keys: string[] = [];
  acts
    .slice()
    .sort((a, b) => (a.from < b.from ? -1 : a.from > b.from ? 1 : 0))
    .forEach((a) => {
      const k = `${a.kind}|${a.name.trim()}`;
      if (!by[k]) {
        by[k] = { name: a.name.trim(), when: [], h: 0 };
        keys.push(k);
      }
      by[k].when.push(slash(a.from, year) + (a.to && a.to !== a.from ? `~${slash(a.to, year)}` : ''));
      by[k].h += a.h;
    });
  return keys.map((k) => ({ name: by[k].name, when: uniq(by[k].when).join(', '), h: by[k].h }));
}

const CELL = /<hp:tc [\s\S]*?<\/hp:tc>/g;
const colOf = (tc: string): number => Number((/colAddr="(\d+)"/.exec(tc) || ['', '-1'])[1]);
/** 칸의 문단을 t의 줄 수만큼 채운다(첫 문단 모양으로) */
const setCell = (tc: string, t: string[]): string => {
  const p = (tc.match(/<hp:p [\s\S]*?<\/hp:p>/) || [''])[0] || '';
  if (!p) return tc;
  const at = tc.indexOf(p);
  const end = tc.lastIndexOf('</hp:p>') + 7;
  return tc.slice(0, at) + t.map((x) => setPara(p, x)).join('') + tc.slice(end);
};
const sizeCell = (tc: string, row: number, span: number, h: number): string =>
  tc
    .replace(/rowAddr="\d+"/, `rowAddr="${row}"`)
    .replace(/rowSpan="\d+"/, `rowSpan="${span}"`)
    .replace(/(<hp:cellSz width="\d+" height=")\d+/, (_, a: string) => a + h);
/** 학생 줄의 칸 폭(양식에서 읽는다) */
const cellWidth = (tc: string): number => Number((/<hp:cellSz width="(\d+)"/.exec(tc) || ['', '0'])[1]) - 282;
/** 확인란: 한 줄로 칸 가운데(사용자 요청 2026-12-25). 이름이 길어 줄이 나뉠 것 같으면 사이를 좁힌다 */
const signLine = (teacher: string, width: number): string => {
  const t = (a: number, b: number): string => `지도교사 성명${' '.repeat(a)}${teacher}${' '.repeat(b)}(인)`;
  return linesIn(t(9, 6), width) > 1 ? t(2, 1) : t(9, 6);
};
const EACH_ROW = [5, 6, 8];
/** 맨 아래 확인란과 맞닿는 줄의 테두리(양식 header의 borderFill: 아래가 두 줄) */
const lastBorder = (c: number): string => (c === 0 ? '10' : c === 10 ? '11' : '14');

/** 두 번째 양식 본문(section0.xml)에 채운다: 위 여섯 줄 그대로, 견본 줄을 학생·활동 수만큼, 맨 아래 확인란 */
export function fillClassXml(form: string, o: IRegInput): string {
  // 학년도는 채우기 전 양식 글에서만 바꾼다(활동 이름에 적힌 'NNNN학년도'는 그대로)
  const src = form.replace(/<hp:linesegarray>[\s\S]*?<\/hp:linesegarray>/g, '').replace(/\d{4}학년도/g, `${o.year}학년도`);
  const trs = src.match(/<hp:tr>[\s\S]*?<\/hp:tr>/g) || [];
  if (trs.length !== 8) throw new Error('관리대장 양식의 모양이 달라 채우지 못했습니다. 관리자에게 알려 주세요.');
  const all = o.students.reduce((l: IRegAct[], s) => l.concat(s.acts), []).sort((a, b) => (a.from < b.from ? -1 : a.from > b.from ? 1 : 0));
  const last = all.map((a) => a.to || a.from).sort();
  const dots = (d: string): string => `${Number(d.slice(0, 4))}. ${Number(d.slice(5, 7))}. ${Number(d.slice(8, 10))}.`;
  const places = joinNames(uniq(all.map((a) => a.place.trim().replace(/^\((학교|개인)\)\s*/, '')).filter((x) => x)), 88000);
  const names = joinNames(uniq(all.map((a) => a.name.trim())), 88000);
  const top: { [row: number]: { [col: number]: string } } = {
    0: { 7: `${o.grade}학년    ${o.cls}반` },
    1: { 5: all.length ? `${dots(all[0].from)} ~ ${dots(last[last.length - 1])}` : `${o.year}.    .    . ~            .    .    .` },
    2: { 5: places },
    3: { 5: names }
  };
  let sum = 0;
  const heightOf = (tr: string): number => Number((/<hp:cellSz width="\d+" height="(\d+)"/.exec(tr) || ['', '0'])[1]);
  const head = trs.slice(0, 6).map((tr, i) => {
    const text = (top[i] || {})[5];
    // 장소·활동 이름이 길면 줄 수만큼 높게(11pt, 줄 간격 160%)
    const h = Math.max(heightOf(tr), (i === 2 || i === 3) && text ? linesIn(text, 28800) * 1760 + 300 : 0);
    sum += h;
    return tr.replace(CELL, (tc) => {
      const t = (top[i] || {})[colOf(tc)];
      return sizeCell(t === undefined ? tc : setCell(tc, [t]), i, 1, h);
    });
  });
  const proto = trs[6].match(CELL) || [];
  const wide = (c: number): number => cellWidth(proto.filter((tc) => colOf(tc) === c)[0] || '');
  const out: string[] = [];
  const list = o.students.slice().sort((a, b) => a.num - b.num);
  list.forEach((s, si) => {
    const rows = classRows(s.acts, o.year);
    const n = Math.max(1, rows.length);
    const hs = (rows.length ? rows : [{ name: '', when: '', h: 0 }]).map((r) => {
      const l = Math.max(linesIn(r.name, wide(5)), linesIn(r.when, wide(6)));
      return Math.max(n > 1 ? 1600 : 2000, l > 1 ? l * 1000 + 600 : 0);
    });
    // 이름(11pt)이 길면 두 줄
    const need = linesIn(s.name, wide(3) / 1.1) * 1100 + 400;
    const total = hs.reduce((a, b) => a + b, 0);
    if (total < need) hs[0] += need - total;
    const block = Math.max(total, need);
    sum += block;
    hs.forEach((h, k) => {
      const r = rows[k];
      const row = 6 + out.length;
      const cells = proto.map((tc) => {
        const c = colOf(tc);
        const each = EACH_ROW.indexOf(c) >= 0;
        if (!each && k) return '';
        const text: { [col: number]: string[] } = {
          0: [String(o.grade)],
          1: [String(o.cls)],
          2: [String(s.num)],
          3: [s.name],
          4: [r ? '참가' : ''],
          5: [r ? r.name : ''],
          6: [r ? r.when : ''],
          8: [r ? `${r.h}시간` : ''],
          10: n > 1 ? ['누적', `${rows.reduce((a, x) => a + x.h, 0)}시간`] : ['']
        };
        const ends = si === list.length - 1 && (!each || k === n - 1);
        const cell = sizeCell(setCell(tc, text[c] || ['']), row, each ? 1 : n, each ? h : block);
        return ends ? cell.replace(/borderFillIDRef="\d+"/, `borderFillIDRef="${lastBorder(c)}"`) : cell;
      });
      out.push(`<hp:tr>${cells.join('')}</hp:tr>`);
    });
  });
  const count = 7 + out.length;
  const foot = trs[7].replace(CELL, (tc) => {
    const text = signLine(o.teacher, cellWidth(tc));
    const t = sizeCell(colOf(tc) === 5 ? setCell(tc, [text]) : tc, count - 1, 1, heightOf(trs[7]));
    return o.seal && colOf(tc) === 5 ? sealCell(t, o.seal, { text, size: 1000, gap: 1, align: 'CENTER' }) : t;
  });
  sum += heightOf(trs[7]);
  const a = src.indexOf('<hp:tr>');
  const b = src.lastIndexOf('</hp:tr>') + 8;
  return (src.slice(0, a) + head.join('') + out.join('') + foot + src.slice(b))
    .replace(/rowCnt="\d+"/, `rowCnt="${count}"`)
    .replace(/(<hp:sz width="\d+" widthRelTo="ABSOLUTE" height=")\d+/, (_, x: string) => x + sum);
}

/** 양식 파일에 채워 hwpx로. pages는 쪽 수를 미리 아는 첫 번째 양식만 */
export async function fillRegister(o: IRegInput, kind: RegForm = 'page'): Promise<{ data: ArrayBuffer; pages?: number }> {
  if (!o.students.length) throw new Error('관리대장에 넣을 학생이 없습니다.');
  const JSZip = await loadJSZip();
  const base64 =
    kind === 'class'
      ? (await import(/* webpackChunkName: 'volunteer-class-form' */ './volunteerClassForm')).CLASS_REGISTER_FORM
      : (await import(/* webpackChunkName: 'volunteer-form' */ './volunteerForm')).REGISTER_FORM;
  const form = await JSZip.loadAsync(base64, { base64: true });
  const section = await form.file('Contents/section0.xml')!.async('string');
  const r: { xml: string; pages?: number } = kind === 'class' ? { xml: fillClassXml(section, o) } : fillRegisterXml(section, o);
  const filled = sealAnchors(await form.file('Contents/header.xml')!.async('string'), r.xml);
  const out = new JSZip();
  const title = `${o.year}학년도 학생 봉사활동 기록표(관리대장)`;
  const names = Object.keys(form.files).filter((f) => !form.files[f].dir);
  // mimetype은 압축하지 않은 첫 항목이어야 한글이 연다
  names.sort((a, b) => (a === 'mimetype' ? -1 : b === 'mimetype' ? 1 : 0));
  for (const f of names) {
    let body: string | Uint8Array = await form.files[f].async('uint8array');
    if (f === 'Contents/section0.xml') body = filled.xml;
    else if (f === 'Contents/header.xml') body = filled.header;
    else if (f === 'Preview/PrvText.txt') body = title;
    else if (f === 'Contents/content.hpf') {
      const hpf = (await form.files[f].async('string')).replace(/\d{4}학년도/g, `${o.year}학년도`);
      body = o.seal ? sealManifest(hpf) : hpf;
    }
    out.file(f, body, { compression: f === 'mimetype' ? 'STORE' : 'DEFLATE', createFolders: false });
  }
  if (o.seal) out.file(SEAL_FILE, base64Bytes(o.seal.png), { compression: 'STORE', createFolders: false });
  return { data: await out.generateAsync({ type: 'arraybuffer', mimeType: HWPX_TYPE }), pages: r.pages };
}

/**
 * 활동 목록 → 반 학생별 관리대장 줄(확정된 활동만). left = 확정되지 않아 빠진 활동,
 * gone = 확정된 활동에 있지만 지금 명단과 번호·이름이 맞지 않아 빠지는 학생(개명·번호 바뀜·전출)
 */
export function registerStudents(
  vols: IVol[],
  cls: string,
  roster: IRosterName[]
): { students: IRegStudent[]; left: { vol: IVol; count: number }[]; gone: { num: number; name: string; acts: { name: string; h?: number }[] }[] } {
  const gone: { num: number; name: string; acts: { name: string; h?: number }[] }[] = [];
  vols.forEach((v) => {
    if (!v.fixedAt) return;
    v.students.forEach((s) => {
      if (clsOf(s.id) !== cls || roster.some((r) => sameVolStudent(s, r))) return;
      const num = numOf(s.id);
      let g = gone.filter((x) => x.num === num && x.name === s.name)[0];
      if (!g) gone.push((g = { num, name: s.name, acts: [] }));
      g.acts.push({ name: v.name, h: hoursOf(v, s) });
    });
  });
  gone.sort((a, b) => a.num - b.num);
  const left: { vol: IVol; count: number }[] = [];
  vols.forEach((v) => {
    const n = v.students.filter((s) => clsOf(s.id) === cls).length;
    if (!v.fixedAt && n) left.push({ vol: v, count: n });
  });
  const students = roster.map((r) => {
    const acts: IRegAct[] = [];
    vols.forEach((v) => {
      const s = v.fixedAt ? v.students.filter((x) => sameVolStudent(x, r))[0] : undefined;
      const h = s && hoursOf(v, s);
      if (s && okHours(h)) acts.push({ name: v.name, from: v.from, to: endOf(v), place: v.place, kind: v.kind, what: v.what, h });
    });
    return { num: numOf(r.id), name: r.name, acts };
  });
  return { students, left, gone };
}
