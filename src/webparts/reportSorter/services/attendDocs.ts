import { AttendDoc, DOC_NAME, IAttend, SICK_HOWS, SICK_PROOFS, WHAT_OBJ, docOf, missedPeriods } from './attend';
import { ISealImage, SEAL_FILE, SEAL_IN_CELL, base64Bytes, putPic, sealManifest, sealPic } from './hwpxSeal';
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

/** 기간 네 줄의 글(고른 줄만 채우고, 나머지는 연도만 맞춘 빈칸) */
export function periodTexts(a: IAttend): { [what: string]: string } {
  const blank = `${y(a.from)}년    월    일`;
  const out: { [what: string]: string } = {
    결석: `${blank}  ~     월    일 (   일간 )`,
    지각: `${blank} (     )교시까지`,
    조퇴: `${blank} (     )교시부터`,
    결과: `${blank} (     )교시`
  };
  if (a.what === '결석') out.결석 = `${long(a.from)}  ~  ${y(a.to) === y(a.from) ? md(a.to) : long(a.to)} ( ${a.days} 일간 )`;
  else if (a.what === '지각') out.지각 = `${long(a.from)} ( ${a.p} )교시까지`;
  else if (a.what === '조퇴') out.조퇴 = `${long(a.from)} ( ${a.p} )교시부터`;
  else out.결과 = `${long(a.from)} ( ${missedPeriods(a).join(', ')} )교시`;
  return out;
}

const ROWS = ['결석', '지각', '조퇴', '결과'];
const SIGN: { [k in AttendDoc]: (teacher: string) => string } = {
  sick: (t) => `위와 같이 확인하였습니다.  담임교사   ${t}   (인)`,
  excused: (t) => `담임 :   ${t}   (인)`
};

/** 문단의 첫 run에 글을 넣는다(글자 모양은 그대로) */
const setPara = (p: string, t: string): string =>
  p.replace(/<hp:run charPrIDRef="(\d+)"(?:\/>|>[\s\S]*?<\/hp:run>)/, (_, c: string) => `<hp:run charPrIDRef="${c}"><hp:t>${esc(t)}</hp:t></hp:run>`);
const setCell = (tc: string, t: string): string => tc.replace(/<hp:p [\s\S]*?<\/hp:p>/, (p) => setPara(p, t));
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

/** 양식 본문(section0.xml)에 채운다 */
export function fillAttendXml(form: string, a: IAttend, o: IDocInfo): string {
  const doc = docOf(a.code);
  if (!doc) throw new Error('이 구분은 학교 서식이 없습니다.');
  const bad = (): Error => new Error(`${DOC_NAME[doc]} 양식의 모양이 달라 채우지 못했습니다. 관리자에게 알려 주세요.`);
  let hit = 0;
  const times = periodTexts(a);
  const teacher = SIGN[doc](o.teacher);
  const sign = (p: string, size: number): string => {
    hit++;
    const q = setPara(p, teacher);
    return o.seal ? putPic(q, sealPic(o.seal, { text: teacher, size, align: 'CENTER', max: doc === 'sick' ? SEAL_IN_CELL : undefined })) : q;
  };
  let xml = formYear(form.replace(/<hp:linesegarray>[\s\S]*?<\/hp:linesegarray>/g, ''), a.from);
  // 제목의 □
  xml = xml.replace(`□${a.what}`, () => (hit++, `☑${a.what}`));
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
    return tbl.replace(/<hp:tc [\s\S]*?<\/hp:tc>/g, (tc) => {
      const [r, c] = at(tc).split(',').map(Number);
      if (r < 4 && c === 1) return ROWS[r] === a.what ? tc.replace('☐', () => (hit++, '☑')) : tc;
      if (r < 4 && c === 2) {
        hit++;
        return setCell(tc, ` ${times[ROWS[r]]}`);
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
      return r === 8 && c === 1 ? tc.replace(/<hp:p [\s\S]*?<\/hp:p>/, (p) => sign(p, 1100)) : tc;
    });
  });
  // 표 아래 줄들
  const end = xml.lastIndexOf('</hp:tbl>');
  let tail = xml.slice(end).replace(/\d{4}년\s+월\s+일\s*(?=<\/hp:t>)/, () => (hit++, long(a.wrote || a.to)));
  if (doc === 'sick') tail = tail.replace(/학 {2}생 :\s*\(인\)/, () => (hit++, `학  생 :    ${esc(a.name)}     (인)`));
  else tail = tail.replace(/<hp:p (?:(?!<hp:p )[\s\S])*?담임 :(?:(?!<hp:p )[\s\S])*?<\/hp:p>/, (p) => sign(p, 1200));
  let head = xml.slice(0, end);
  if (doc === 'sick') head = head.replace('(결석 · 지각 · 조퇴 · 결과)을(를)', () => (hit++, WHAT_OBJ[a.what]));
  // 제목 1, 인적사항 4, 종류 1, 기간 4, 사유·서류 2, 날짜 1, 담임 1 (질병은 확인 일시·방법, 학생 이름, 본문 글이 더 있음)
  if (hit !== (doc === 'sick' ? 18 : 14)) throw bad();
  return head + tail;
}

/** 채운 서류 파일 이름: 질병 신고서 1-3 4번 노을찬 12월 28일 조퇴.hwpx */
export const attendFileName = (a: IAttend, o: Pick<IDocInfo, 'grade' | 'cls' | 'num'>): string =>
  `${DOC_NAME[docOf(a.code) || 'sick']} ${o.grade}-${o.cls} ${o.num}번 ${a.name} ${md(a.from)} ${a.what}.hwpx`;

/** 양식 파일의 본문만 바꿔 다시 묶는다 */
async function repack(base64: string, name: string, body: (xml: string) => string, seal?: ISealImage): Promise<ArrayBuffer> {
  const JSZip = await loadJSZip();
  const form = await JSZip.loadAsync(base64, { base64: true });
  const out = new JSZip();
  const names = Object.keys(form.files).filter((f) => !form.files[f].dir);
  // mimetype은 압축하지 않은 첫 항목이어야 한글이 연다
  names.sort((p, q) => (p === 'mimetype' ? -1 : q === 'mimetype' ? 1 : 0));
  for (const f of names) {
    let data: string | Uint8Array = await form.files[f].async('uint8array');
    if (f === 'Contents/section0.xml') data = body(await form.files[f].async('string'));
    else if (f === 'Preview/PrvText.txt') data = name;
    else if (f === 'Contents/content.hpf' && seal) data = sealManifest(await form.files[f].async('string'));
    out.file(f, data, { compression: f === 'mimetype' ? 'STORE' : 'DEFLATE', createFolders: false });
  }
  if (seal) out.file(SEAL_FILE, base64Bytes(seal.png), { compression: 'STORE', createFolders: false });
  return out.generateAsync({ type: 'arraybuffer', mimeType: HWPX_TYPE });
}

/** 서류를 채워 hwpx로 */
export async function fillAttendDoc(a: IAttend, o: IDocInfo): Promise<ArrayBuffer> {
  const forms = await import(/* webpackChunkName: 'attend-forms' */ './attendFillForms');
  const excused = docOf(a.code) === 'excused';
  return repack(excused ? forms.EXCUSED_FORM : forms.SICK_FORM, DOC_NAME[excused ? 'excused' : 'sick'], (xml) => fillAttendXml(xml, a, o), o.seal);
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
