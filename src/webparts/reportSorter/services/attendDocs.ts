import { AttendDoc, DOC_NAME, FORM_WHATS, IAttend, SICK_HOWS, SICK_PROOFS, byDate, docOf, edgeName, missedPeriods, whatObj, whatsOf } from './attend';
import { ISealImage, SEAL_FILE, base64Bytes, putPic, sealAnchors, sealCell, sealManifest, sealPic } from './hwpxSeal';
import { HWPX_TYPE } from './volunteerRegister';
import { loadJSZip } from './zip';

/**
 * 출결 서류 채우기(사용자 요청 2026-12-25): 2026학년도 학교 양식(hwpx)을 그대로 두고 빈칸만 채운다.
 * 결재 칸·학생 (인)·보호자 이름과 (인)은 늘 비워 두고, 담임 (인)에는 올려 둔 직인이 있을 때만 찍는다.
 * 브라우저 안에서만 만든다(학생 정보가 밖으로 나가지 않음).
 */
export interface IDocInfo {
  grade: number;
  cls: number;
  num: number;
  teacher: string;
  /** 담임 (인)에 찍을 직인(없으면 비워 둠) */
  seal?: ISealImage;
}

const esc = (s: string): string =>
  String(s)
    // eslint-disable-next-line no-control-regex
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');

const y = (d: string): number => Number(d.slice(0, 4));
const md = (d: string): string => `${Number(d.slice(5, 7))}월 ${Number(d.slice(8, 10))}일`;
const long = (d: string): string => `${y(d)}년 ${md(d)}`;

const spanLine = (a: IAttend): string =>
  a.what === '결석'
    ? `${long(a.from)}  ~  ${y(a.to) === y(a.from) ? md(a.to) : long(a.to)} ( ${a.days} 일간 )`
    : edgeName(a)
      ? `${long(a.from)} ( ${edgeName(a)} )${a.what === '지각' ? '까지' : '부터'}`
      : `${long(a.from)} ( ${a.what === '결과' ? missedPeriods(a).join(', ') : a.p < 0 ? '   ' : a.p} )교시${a.what === '지각' ? '까지' : a.what === '조퇴' ? '부터' : ''}`;
/** 기간 네 칸의 글(같은 종류가 여러 건이면 여러 줄. 없는 종류는 연도만 맞춘 빈칸) */
export function periodTexts(l: IAttend[]): { [what: string]: string[] } {
  const blank = `${y(l[0].from)}년    월    일`;
  const out: { [what: string]: string[] } = {
    결석: [`${blank}  ~     월    일 (   일간 )`],
    지각: [`${blank} (     )교시까지`],
    조퇴: [`${blank} (     )교시부터`],
    결과: [`${blank} (     )교시`]
  };
  whatsOf(l).forEach((w) => (out[w] = byDate(l.filter((a) => a.what === w)).map(spanLine)));
  return out;
}

/** 글자 11pt·줄 간격 160% 칸의 높이(HWPUNIT): n줄 + 위아래 여백 */
const linesHeight = (n: number): number => n * 1100 + (n - 1) * 660 + 282;
/** 양식의 기간 줄 높이와, 여러 줄이 될 때 높이를 덜어 올 줄(그 줄은 두 줄 글이 들어갈 만큼 남긴다) */
const ROOM: { [k in AttendDoc]: { row: number; from: [number, number][] } } = {
  sick: { row: 2331, from: [[4, 3929], [5, 3991], [7, 4274]] },
  excused: { row: 2614, from: [[4, 10155], [5, 6255]] }
};
/** '기타' 괄호에 글을 적은 줄은 세 줄이 될 수 있어 높이를 덜지 않는다 */
const donors = (doc: AttendDoc, a: IAttend): [number, number][] =>
  ROOM[doc].from
    .filter(([r]) => doc === 'excused' || !((r === 5 && a.proofText.trim() && a.proofs.indexOf('기타') >= 0) || (r === 7 && a.howText.trim() && a.hows.indexOf('기타') >= 0)))
    .map(([r, h]): [number, number] => [r, h - linesHeight(2)]);
const growth = (doc: AttendDoc, l: IAttend[]): { [what: string]: number } => {
  const t = periodTexts(l);
  const out: { [what: string]: number } = {};
  FORM_WHATS.forEach((w) => (out[w] = Math.max(0, linesHeight(t[w].length) - ROOM[doc].row)));
  return out;
};
const sum = (l: number[]): number => l.reduce((n, x) => n + x, 0);
/**
 * 한 장에 들어가는 만큼씩 나눈다(사용자 결정 2026-12-25: 같은 종류는 한 칸에 여러 줄, 넘치면 같은 신고서를 한 장 더).
 * 늘어난 높이만큼 다른 줄에서 덜어 내 표 전체 높이를 그대로 두므로, 아래 서명 자리가 밀리지 않는다
 */
export function attendPages(l: IAttend[]): IAttend[][] {
  const doc = docOf(l[0].code);
  if (!doc) return [byDate(l)];
  const room = sum(donors(doc, l[0]).map((d) => d[1]));
  const pages: IAttend[][] = [];
  byDate(l).forEach((a) => {
    const cur = pages[pages.length - 1];
    const g = cur && growth(doc, cur.concat(a));
    if (g && sum(FORM_WHATS.map((w) => g[w])) <= room) cur.push(a);
    else pages.push([a]);
  });
  return pages;
}

const SIGN: { [k in AttendDoc]: (teacher: string) => string } = {
  sick: (t) => `위와 같이 확인하였습니다.  담임교사   ${t}   (인)`,
  excused: (t) => `담임 :   ${t}   (인)`
};

/** 문단의 첫 run에 글을 넣는다(글자 모양은 그대로) */
const setPara = (p: string, t: string): string =>
  p.replace(/<hp:run charPrIDRef="(\d+)"(?:\/>|>[\s\S]*?<\/hp:run>)/, (_, c: string) => `<hp:run charPrIDRef="${c}"><hp:t>${esc(t)}</hp:t></hp:run>`);
const setCell = (tc: string, ...t: string[]): string => tc.replace(/<hp:p [\s\S]*?<\/hp:p>/, (p) => t.map((x) => setPara(p, x)).join(''));
const addHeight = (tc: string, d: number): string => (d ? tc.replace(/(<hp:cellSz [^>]*height=")(\d+)/, (_, h: string, n: string) => h + (Number(n) + d)) : tc);
const at = (tc: string): string => {
  const m = /colAddr="(\d+)" rowAddr="(\d+)"/.exec(tc);
  return m ? `${m[2]},${m[1]}` : '';
};
/** □ 앞에 표시하고, '기타( )'면 괄호 안을 채운다 */
function check(xml: string, all: { key: string; form: string }[], on: string[], etc: string): string {
  return all.reduce((s, c) => {
    if (on.indexOf(c.key) < 0) return s;
    if (c.key !== '기타') return s.replace(`□ ${c.form}`, `☑ ${c.form}`);
    return s.replace(/□ 기타(<hp:(?:fw|nb)Space\/>)?\(\s*\)/, (_, sp?: string) => `☑ 기타${sp || ''}(${etc.trim() ? ` ${esc(etc.trim())} ` : '          '})`);
  }, xml);
}

/** 그 날짜의 학년도(1·2월은 앞 해) */
export const schoolYearOf = (d: string): number => (Number(d.slice(5, 7)) < 3 ? y(d) - 1 : y(d));
/** 양식 왼쪽 위 '2026서식'을 그 학년도로(사용자 요청 2026-12-25: 학년도가 바뀌면 받는 파일의 연도도 바뀌게) */
const formYear = (xml: string, d: string): string => xml.replace(/>\d{4}서식</g, `>${schoolYearOf(d)}서식<`);

/** 양식 본문(section0.xml) 한 장에 채운다. l = 이 장에 넣을 건들(사유·서류·확인은 모두 같다), n = 몇 번째 장(0부터) */
function fillPage(form: string, l: IAttend[], o: IDocInfo, n: number): string {
  const a = l[0];
  const kinds = whatsOf(l);
  const last = l.reduce((d, x) => (x.to > d ? x.to : d), a.to);
  const doc = docOf(a.code);
  if (!doc) throw new Error('이 구분은 학교 서식이 없습니다.');
  const bad = (): Error => new Error(`${DOC_NAME[doc]} 양식의 모양이 달라 채우지 못했습니다. 관리자에게 알려 주세요.`);
  let hit = 0;
  const times = periodTexts(l);
  // 여러 줄이 된 칸은 높이고, 그만큼 다른 줄에서 덜어 낸다
  const grow = growth(doc, l);
  const more: number[] = FORM_WHATS.map((w) => grow[w]);
  let owe = sum(more);
  donors(doc, a).forEach(([r, h]) => {
    more[r] = -Math.min(h, owe);
    owe += more[r];
  });
  const rowsHeight = (from: number, to: number): number => sum(Array.from({ length: to - from + 1 }, (_, i) => more[from + i] || 0));
  const teacher = SIGN[doc](o.teacher);
  let xml = formYear(form.replace(/<hp:linesegarray>[\s\S]*?<\/hp:linesegarray>/g, ''), a.from);
  // 제목의 □
  kinds.forEach((w) => {
    xml = xml.replace(`□${w}`, () => {
      hit++;
      return `☑${w}`;
    });
  });
  xml = xml.replace(/<hp:tbl [\s\S]*?<\/hp:tbl>/g, (tbl) => {
    if (tbl.indexOf('인적사항') >= 0)
      return tbl.replace(/<hp:tc [\s\S]*?<\/hp:tc>/g, (tc) => {
        const c = at(tc);
        const v: { [at: string]: string } = { '0,2': String(o.grade), '0,4': String(o.cls), '0,6': String(o.num) };
        if (v[c]) hit++;
        if (v[c]) return setCell(tc, v[c]);
        return c === '1,1' ? tc.replace(/성명 :\s*/, () => (hit++, `성명 :  ${esc(a.name)}`)) : tc;
      });
    if (tbl.indexOf('☐ 결석') < 0) return tbl;
    return tbl.replace(/<hp:tc [\s\S]*?<\/hp:tc>/g, (raw) => {
      const [r, c] = at(raw).split(',').map(Number);
      const span = Number((/rowSpan="(\d+)"/.exec(raw) || [])[1]) || 1;
      const tc = addHeight(raw, rowsHeight(r, r + span - 1));
      if (r < 4 && c === 1) return kinds.indexOf(FORM_WHATS[r]) >= 0 ? tc.replace('☐', () => (hit++, '☑')) : tc;
      if (r < 4 && c === 2) {
        hit++;
        return setCell(tc, ...times[FORM_WHATS[r]].map((t) => ` ${t}`));
      }
      if (r === 4 && c === 1) {
        hit++;
        return setCell(tc, ` ${a.reason.trim()}`);
      }
      if (r === 5 && c === 1) {
        hit++;
        return doc === 'sick' ? check(tc, SICK_PROOFS, a.proofs, a.proofText) : setCell(tc, ` ${a.proofText.trim()}`);
      }
      if (doc === 'excused') return tc;
      if (r === 6 && c === 2) {
        hit++;
        return setCell(tc, a.seen ? `  ${long(a.seen)}` : `  ${y(a.from)}년    월      일`);
      }
      if (r === 7 && c === 2) {
        hit++;
        return check(tc, SICK_HOWS, a.hows, a.howText);
      }
      if (r !== 8 || c !== 1) return tc;
      hit++;
      const signed = setCell(tc, teacher);
      return o.seal ? sealCell(signed, o.seal, { text: teacher, size: 1100, gap: 1.6, n, align: 'CENTER' }) : signed;
    });
  });
  // 표 아래 줄들
  const end = xml.lastIndexOf('</hp:tbl>');
  let tail = xml.slice(end).replace(/\d{4}년\s+월\s+일\s*(?=<\/hp:t>)/, () => (hit++, long(a.wrote || last)));
  if (doc === 'sick') tail = tail.replace(/학 {2}생 :\s*\(인\)/, () => (hit++, `학  생 :    ${esc(a.name)}     (인)`));
  else tail = tail.replace(/<hp:p (?:(?!<hp:p )[\s\S])*?담임 :(?:(?!<hp:p )[\s\S])*?<\/hp:p>/, (p) => {
      hit++;
      const q = setPara(p, teacher);
      return o.seal ? putPic(q, sealPic(o.seal, { text: teacher, size: 1200, n, align: 'CENTER' })) : q;
    });
  let head = xml.slice(0, end);
  if (doc === 'sick') head = head.replace('(결석 · 지각 · 조퇴 · 결과)을(를)', () => (hit++, whatObj(l)));
  // 종류마다 제목·종류 칸 1씩, 인적사항 4, 기간 4, 사유·서류 2, 날짜 1, 담임 1 (질병은 확인 일시·방법, 학생 이름, 본문 글이 더 있음)
  if (hit !== (doc === 'sick' ? 16 : 12) + kinds.length * 2) throw bad();
  return head + tail;
}

/** 한 서류에 넣을 건들과 그 학생(여러 학생 신고서를 한 파일로 받을 때 여러 벌) */
export interface IDocSet {
  list: IAttend[];
  info: IDocInfo;
}
export const fillAttendXml = (form: string, l: IAttend[], o: IDocInfo): string => fillAttendXmls(form, [{ list: l, info: o }]);
/** 여러 장이면 같은 신고서를 이어 붙인다(둘째 장부터는 새 쪽에서 시작하고 쪽 설정은 첫 장 것을 쓴다) */
export function fillAttendXmls(form: string, sets: IDocSet[]): string {
  const pages = ([] as { l: IAttend[]; o: IDocInfo }[]).concat(...sets.map((s) => attendPages(s.list).map((l) => ({ l, o: s.info })))).map((p, n) => fillPage(form, p.l, p.o, n));
  const start = pages[0].indexOf('<hp:p ');
  const end = pages[0].lastIndexOf('</hs:sec>');
  if (pages.length > 1 && (start < 0 || end < 0)) throw new Error('양식의 모양이 달라 여러 장으로 만들지 못했습니다. 관리자에게 알려 주세요.');
  const rest = pages.slice(1).map((p, n) =>
    p
      .slice(start, p.lastIndexOf('</hs:sec>'))
      .replace(/<hp:secPr [\s\S]*?<\/hp:secPr>/, '')
      .replace(/<hp:ctrl>\s*<hp:colPr [^>]*\/>\s*<\/hp:ctrl>/, '')
      .replace('pageBreak="0"', 'pageBreak="1"')
      .replace(/(<hp:tbl id=")(\d+)/g, (_, t: string, id: string) => t + (Number(id) + (n + 1) * 1000))
  );
  return rest.length ? pages[0].slice(0, end) + rest.join('') + pages[0].slice(end) : pages[0];
}

/** 채운 서류 파일 이름: '질병 신고서 1-3 4번 노을찬 12월 28일 조퇴.hwpx', 여러 건이면 '… 12월 28일 지각·조퇴' 또는 '… 12월 21일 조퇴 외 2건' */
export function attendFileName(set: IAttend[], o: Pick<IDocInfo, 'grade' | 'cls' | 'num'>): string {
  const l = byDate(set);
  const a = l[0];
  const same = l.every((x) => x.from === a.from);
  return `${DOC_NAME[docOf(a.code) || 'sick']} ${o.grade}-${o.cls} ${o.num}번 ${a.name} ${md(a.from)} ${same ? whatsOf(l).join('·') : `${a.what} 외 ${l.length - 1}건`}.hwpx`;
}

/** 양식 파일의 본문만 바꿔 다시 묶는다 */
async function repack(base64: string, name: string, body: (xml: string) => string, seal?: ISealImage): Promise<ArrayBuffer> {
  const JSZip = await loadJSZip();
  const form = await JSZip.loadAsync(base64, { base64: true });
  const out = new JSZip();
  const names = Object.keys(form.files).filter((f) => !form.files[f].dir);
  // mimetype은 압축하지 않은 첫 항목이어야 한글이 연다
  names.sort((p, q) => (p === 'mimetype' ? -1 : q === 'mimetype' ? 1 : 0));
  const HEAD = 'Contents/header.xml';
  const BODY = 'Contents/section0.xml';
  const filled = sealAnchors(await form.files[HEAD].async('string'), body(await form.files[BODY].async('string')));
  for (const f of names) {
    let data: string | Uint8Array = await form.files[f].async('uint8array');
    if (f === BODY) data = filled.xml;
    else if (f === HEAD) data = filled.header;
    else if (f === 'Preview/PrvText.txt') data = name;
    else if (f === 'Contents/content.hpf' && seal) data = sealManifest(await form.files[f].async('string'));
    out.file(f, data, { compression: f === 'mimetype' ? 'STORE' : 'DEFLATE', createFolders: false });
  }
  if (seal) out.file(SEAL_FILE, base64Bytes(seal.png), { compression: 'STORE', createFolders: false });
  return out.generateAsync({ type: 'arraybuffer', mimeType: HWPX_TYPE });
}

/** 서류를 채워 hwpx로 */
export const fillAttendDoc = (l: IAttend[], o: IDocInfo): Promise<ArrayBuffer> => fillAttendDocs([{ list: l, info: o }]);
/** 같은 신고서 여러 벌을 파일 하나로(벌마다 새 쪽). 직인은 모두 같은 것 */
export async function fillAttendDocs(sets: IDocSet[]): Promise<ArrayBuffer> {
  const forms = await import(/* webpackChunkName: 'attend-forms' */ './attendFillForms');
  const doc = docOf(sets[0].list[0].code);
  if (sets.some((s) => s.list.some((a) => docOf(a.code) !== doc))) throw new Error('질병 신고서와 출석인정 신고서는 한 파일에 섞을 수 없습니다.');
  const excused = doc === 'excused';
  return repack(excused ? forms.EXCUSED_FORM : forms.SICK_FORM, DOC_NAME[excused ? 'excused' : 'sick'], (xml) => fillAttendXmls(xml, sets), sets[0].info.seal);
}

/** 채우지 않고 주는 양식(연도만 받는 해로) */
export type BlankForm = 'parent' | 'trip';
export const BLANK_FORMS: { key: BlankForm; name: string }[] = [
  { key: 'parent', name: '보호자 의견서' },
  { key: 'trip', name: '교외체험학습 신청서·보고서' }
];
/** 양식에 박힌 '2026년   월   일'을 받는 날의 연도로(빈칸은 그대로) */
export const blankFormXml = (xml: string, today: string): string =>
  formYear(xml.replace(/<hp:linesegarray>[\s\S]*?<\/hp:linesegarray>/g, ''), today).replace(/\d{4}년(?=\s+월)/g, `${y(today)}년`);
export async function blankForm(k: BlankForm, today: string): Promise<ArrayBuffer> {
  const f = await import(/* webpackChunkName: 'attend-blank-forms' */ './attendBlankForms');
  return repack(k === 'parent' ? f.PARENT_FORM : f.TRIP_FORM, (BLANK_FORMS.filter((x) => x.key === k)[0] || BLANK_FORMS[0]).name, (xml) => blankFormXml(xml, today));
}
