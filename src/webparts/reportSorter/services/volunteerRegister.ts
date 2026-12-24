import { loadJSZip } from './zip';
import { IRosterName, IVol, clsOf, endOf, hoursOf, numOf, okHours, sameVolStudent, uniq } from './volunteer';

/**
 * '학생 봉사활동 기록표(관리대장)' 채우기(사용자 요청 2026-12-24): 학교 양식(hwpx)을 그대로 두고 빈칸만 채운다.
 * 학생 한 명에 한 쪽, 15줄이 넘으면 같은 양식의 다음 쪽으로(연번·누계 시간은 이어짐). (인) 자리는 비워 둔다.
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
  students: IRegStudent[];
}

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

function joinNames(list: string[]): string {
  let k = list.length;
  const text = (n: number): string => list.slice(0, n).join(', ') + (n < list.length ? ` 외 ${list.length - n}개` : '');
  while (k > 1 && widthOf(text(k)) * 1.1 > 60000) k--;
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
        if (row === 21) return cell(tc, [`지도교사 서명 :    ${o.teacher}   (인)`]);
        return tc;
      });
      out += head + body;
      n++;
      done += pg.length;
    });
  });
  return { xml: `${out}</hs:sec>`, pages: n };
}

/** 양식 파일에 채워 hwpx로 */
export async function fillRegister(o: IRegInput): Promise<{ data: ArrayBuffer; pages: number }> {
  if (!o.students.length) throw new Error('관리대장에 넣을 학생이 없습니다.');
  const JSZip = await loadJSZip();
  const { REGISTER_FORM } = await import(/* webpackChunkName: 'volunteer-form' */ './volunteerForm');
  const form = await JSZip.loadAsync(REGISTER_FORM, { base64: true });
  const r = fillRegisterXml(await form.file('Contents/section0.xml')!.async('string'), o);
  const out = new JSZip();
  const title = `${o.year}학년도 학생 봉사활동 기록표(관리대장)`;
  const names = Object.keys(form.files).filter((f) => !form.files[f].dir);
  // mimetype은 압축하지 않은 첫 항목이어야 한글이 연다
  names.sort((a, b) => (a === 'mimetype' ? -1 : b === 'mimetype' ? 1 : 0));
  for (const f of names) {
    let body: string | Uint8Array = await form.files[f].async('uint8array');
    if (f === 'Contents/section0.xml') body = r.xml;
    else if (f === 'Preview/PrvText.txt') body = title;
    else if (f === 'Contents/content.hpf') body = (await form.files[f].async('string')).replace(/\d{4}학년도/g, `${o.year}학년도`);
    out.file(f, body, { compression: f === 'mimetype' ? 'STORE' : 'DEFLATE', createFolders: false });
  }
  return { data: await out.generateAsync({ type: 'arraybuffer', mimeType: HWPX_TYPE }), pages: r.pages };
}

/** 활동 목록 → 반 학생별 관리대장 줄(확정된 활동만). left = 확정되지 않아 빠진 활동 */
export function registerStudents(vols: IVol[], cls: string, roster: IRosterName[]): { students: IRegStudent[]; left: { vol: IVol; count: number }[] } {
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
  return { students, left };
}
